# -*- coding: utf-8 -*-
"""NNWW AMI – design documents (mirror of the SCv2 design set):
Solution Design, BPD Catalogue, BPD Workshop Pack + pre-workshop questionnaires, SAFe backlog, BPD drafts (Nammiai
template), Configuration Guide + CDD drafts (Nammiai template), Development Specifications, Security & Roles Design,
Data Migration Design.

Usage: python build_nnww_ami_design_docs.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_ami_master as M
import nnww_ami_figs as F
import nnww_ami_sapref as R
from nnww_ami_common import new_doc, doc_control, xlsx, devs_of, bpd_procs, FIT
from nnww_ami_templates import BPDDraft, CDDDraft
import nnww_enrich as EN

OUT = M.OUT
BACKLOG = M.build_backlog()
ARCH = F.architecture_png()
IMAP = F.interface_map_png()
for p in M.PROC:
    F.flow_png(p)
written = []


def save(D, name):
    path = os.path.join(OUT, name)
    try:
        D.save(path)
        written.append(path)
    except PermissionError:
        print("SKIPPED (open in Word):", path)


INTERFACES = [  # interface catalogue (E2E design v1.4 ids)
    ("AMI-01", "Device replication (SMDS bulk) and confirmation", "S/4 → Sentryx", "Async bulk, 15 min delta", "AM-I01"),
    ("AMI-02", "Device location / POD replication", "S/4 → Sentryx", "Folded into AMI-01 by SMDS", "AM-I01"),
    ("AMI-03", "Endpoint registered notification", "Sentryx → S/4", "Async, event", "AM-I01"),
    ("AMI-04", "Daily midnight register reads (MNRR)", "Sentryx → S/4", "Daily 06:00 bulk, 133,500 reads", "AM-I02"),
    ("AMI-05", "MR orders and cancellations", "S/4 → Sentryx", "Async bulk per portion", "AM-I03"),
    ("AMI-06", "MR order results", "Sentryx → S/4", "Async bulk", "AM-I03"),
    ("AMI-07", "On-demand read", "S/4 ↔ Sentryx", "Async in S/4; near-real-time call to Sentryx; result ≤ 60 s", "AM-I04"),
    ("AMI-08", "Connection status change request (valve close / open)", "S/4 → Sentryx", "Async, idempotent", "AM-I05"),
    ("AMI-09", "Connection status change confirmation", "Sentryx → S/4", "Poll 60 s × 30 min / webhook", "AM-I05"),
    ("AMI-10", "Connection status change cancellation", "S/4 → Sentryx", "Async", "AM-I05"),
    ("AMI-11", "Corrected reads", "S/4 → Sentryx", "Async", "AM-I03"),
    ("AMI-12", "Leak and high-usage alerts", "Sentryx → SEW + S/4", "Event, JMS", "AM-I06"),
    ("AMI-13", "Meter and network events", "Sentryx → S/4", "Daily + continuous for tamper / valve", "AM-I07"),
    ("AMI-14", "Operational state query", "S/4 ↔ Sentryx", "Async query / response", "AM-I04"),
    ("AMI-15", "Reconciliation extract", "Sentryx ↔ S/4", "Daily 04:00", "AM-I08"),
    ("AMI-16", "Manual valve state notification", "S/4 → Sentryx", "Async", "AM-I05"),
    ("AMI-17", "Interval data to analytics", "Sentryx → Datasphere", "Deferred (reduced scope)", "—"),
    ("AMI-18", "Clevest work orders (existing)", "S/4 ↔ Clevest", "Existing interface, re-pointed to S/4", "—"),
]
DECISIONS = [
    ("D3", "No hourly interval data in SAP; hourly usage stays in Sentryx and is shown by mashup / portal"),
    ("D13", "Single command authority: only S/4 issues valve commands after go-live; Sentryx UI commands restricted to emergencies and logged"),
    ("D17", "SAP Integration Suite is the only BTP service; AI agent, Event Mesh and Datasphere deferred"),
    ("B-1", "Two-tier: Sentryx is the MDUS / operational tier, S/4 AMI the commercial tier"),
    ("B-3", "Event Mesh not licensed – asynchronous legs use Cloud Integration JMS queues"),
    ("B-5", "AMI cockpit built as S/4 Fiori (RAP / CDS), not on BTP"),
    ("B-6", "Reconciliation logic in ABAP (ZAMI_RECON) with a thin Cloud Integration flow"),
    ("B-8", "Valve-command approvals by an approval record checked before EAMIDISCSEND01 sends (SAP Business Workflow is not available for remote AMI activities; not BTP Process Automation)"),
]
KPIS = [("Daily read completeness", "≥ 98.5 % of meters with a posted midnight read by 06:30", "AM-R01"),
        ("Remote command success", "≥ 95 % confirmed within 30 minutes; median < 5 minutes", "AM-R01"),
        ("Crosswalk quality", "< 0.1 % reconciliation discrepancies", "AM-X01"),
        ("Fallback rate", "< 5 % of remote commands go to Clevest", "AM-R01"),
        ("Integration backlog", "0 failed messages older than 24 h at 07:00", "AM-E02"),
        ("Leak follow-up", "≥ 90 % of high-severity leak cases acknowledged within 48 h", "AM-R01")]


# ================================================================== 1 Solution Design
def solution_design():
    D = new_doc("NNWW AMI Solution Design", "Processes, developments and integration – Mueller Sentryx with SAP S/4HANA Utilities")
    doc_control(D)
    D.h("1. Executive summary")
    D.body("NNWW operates 133,500 Mueller water meters on the Mi.Net LoRaWAN network with more than 120,000 remote disconnect (RDM) valves. Today the Sentryx platform is integrated with ECC IS-U through a custom AMI layer "
           "(AMI-BR3 tools and Sentryx billing request / response programs). With the move to S/4HANA Utilities, NNWW adopts the SAP standard AMI framework and a two-tier model: Sentryx remains the operational meter data "
           "and command platform, S/4HANA becomes the commercial system of record, and SAP Integration Suite connects them.")
    for b in ["30 AMI processes in 5 business process documents (BPDs), 22 developments (8 enhancements, 8 interfaces, 2 extensions, 1 workflow, 1 report, 2 conversions)",
              "SAP standard first: SMDS master data synchronisation, standard AMI meter reading, disconnection and event management services",
              "Parallel track with the SCv2 programme on the same 26 sprints; AMI build in PI 1–2, joint testing in PI 3, one combined cutover on the S/4 conversion weekend",
              "Over 40 legacy AMI objects retire (AMI-BR3 tools #79–#105, Sentryx programs #1–#13, meter reading tools #106–#110)"]:
        D.bullet(b)
    D.h("2. Target architecture")
    D.figure(ARCH, "Figure 1 – NNWW AMI two-tier target architecture", 6.8)
    D.table(["Id", "Decision"], DECISIONS, [0.8, 6.2])
    D.h("3. Process scope")
    for b in M.CONS:
        D.h(f"{b[0]} {b[1]}", 2)
        D.body(f"Owner: {b[3]}; co-owner: {b[4]}; wave {b[5]} (PI {b[5]}). {b[6]}.")
        for ch in b[2]:
            D.body(M.CH[ch][3])
        D.table(["Process", "Name", "Fit", "SAP standard solution", "Developments", "Legacy"],
                [(p, M.PROC[p][1], FIT[M.PROC[p][2]], M.PROC[p][3], M.PROC[p][4], M.PROC[p][5]) for p in bpd_procs(b[0])], [0.5, 1.4, 0.9, 2.6, 0.9, 0.7], size=7.5)
    D.h("4. Developments")
    D.table(["Id", "Type", "Title", "Technology", "Complexity", "BPD"], [(d[0], M.TYPE_NAME[d[1]], d[2], d[4], d[5], d[7]) for d in M.DEVS.values()], [0.7, 0.9, 2.0, 2.0, 0.7, 0.8], size=7.5, bold_col=4)
    D.h("5. Integration")
    D.figure(IMAP, "Figure 2 – AMI interfaces by development object", 6.8)
    D.table(["Interface", "Name", "Direction", "Pattern", "Development"], INTERFACES, [0.7, 2.4, 1.2, 1.8, 0.9], size=7.5)
    D.h("SAP standard services used", 2)
    D.body("All S/4 interfaces use SAP standard AMI enterprise services (namespace http://sap.com/xi/IS-U/Global2); the full list with web service definitions, mapping BAdIs and FEH "
           "is in the NNWW AMI SAP Standard Service Catalogue v1.0.")
    D.table(["Area", "Services", "Count"], [("Device / SMDS / registration", "Replication bulk, registered notification, cancellation, location, PoD, operational state", len(R.DEVICE_SERVICES) - 1),
             ("Meter reading", "Smart meter MR document request / cancellation / result; result create / change", len(R.MR_SERVICES)),
             ("Connection status", "Smart meter connection status change request / confirmation / cancellation / notification", len(R.DISC_SERVICES) - 1), ("Events", "Smart meter event bulk create", 1)], [1.8, 4.4, 0.8], size=8)
    D.h("Integration principles", 2)
    for b in ["Every command carries a correlation id; Integration Suite keeps an idempotency store (90 days) so a repeated request never causes a second physical valve action",
              "Asynchronous legs use JMS queues with retry (3 × 10 min) and dead-letter handling; SAP inbound errors use FEH / PPO (AM-E02)",
              "No automatic retry of valve commands after timeout: state becomes UNKNOWN, a status query runs and a BPEM case is created",
              "Emergency-stop flag in Integration Suite blocks all valve commands (cutover, incidents); storm mode suppresses mass communication-loss cases",
              "Separate OAuth clients for read and device-control scopes; certificates rotated quarterly; no customer PII sent to Sentryx beyond ids and service address"]:
        D.bullet(b)
    D.h("AMI capability model", 2)
    D.body("AMS SENTRYX supports capabilities 1, 2, 3, 5, 6; a capability is operational only if relevant for the AMS and the device's capability group and active in its activation group.")
    D.table(["AMCG", "Meter", "Capabilities", "Device categories"], [(g[0], g[1], g[2], g[3]) for g in M.AMI_BASIC["AMCG"]], [0.6, 2.4, 1.8, 2.2], size=7.5)
    D.table(["Activation group", "Active capabilities", "Used for"], M.AMI_BASIC["ACT_GROUPS"], [1.1, 2.0, 3.9], size=7.5)
    D.h("Remote disconnection operating model", 2)
    D.table(["Rule", "Design", "Configured in"], M.RCD_MODEL, [1.3, 4.3, 1.4], size=7)
    D.h("Reconciliation mismatch categories", 2)
    D.table(["Code", "Mismatch", "Action"], M.RECON_CATEGORIES, [0.6, 3.4, 3.0], size=7.5)
    D.h("6. Volumes and service levels")
    D.table(["Flow", "Volume", "Window / SLA"], [("Midnight reads", "133,500 / day", "Export 05:30, posted by 06:30"), ("SMDS delta", "≈ 300 changes / day", "Every 15 min"),
             ("Valve commands", "≈ 150–400 / day (peaks after dunning runs)", "≥ 95 % in 30 min"), ("On-demand reads", "≈ 500 / day", "60 s sync"), ("Events and alerts", "≈ 2,000 / day; storms up to 30,000", "Daily 06:00 + continuous")], [1.8, 2.6, 2.6])
    D.h("7. KPIs")
    D.table(["KPI", "Target", "Measured by"], KPIS, [1.8, 4.0, 1.2])
    D.h("8. Transition and delivery")
    for b in ["Build: iterations 1–4 (PI 1) for device lifecycle and reading; iterations 6–9 (PI 2) for connection management, events, operations and conversions",
              "Test: SIT with Sentryx sandbox in PI 3 (sprints 16–19), UAT for the 5 AMI BPDs in sprints 20–21, joint E2E with SCv2",
              "Cutover: crosswalk freeze T-7, emergency stop Friday 17:30, SMDS delta check, iFlows re-pointed ECC → S/4, command authority switch Sunday, first MNRR in S/4 on go-live Monday",
              "Open vendor items: Installation API upsert (F10), MNRR delivery mode (F05), command state model (F04), event catalogue (F06)"]:
        D.bullet(b)
    D.h("9. Process impact vs ECC today")
    D.body("NNWW runs standard IS-U device management in ECC today, with Sentryx connected through custom programs instead of the SAP AMI framework. "
           "The table rates the change per process area; details, as-is and to-be flows are in the AMI Process Impact Assessment v1.0.")
    D.figure(F.heatmap_png(), "Figure 3 – Change impact by area and dimension", 6.4)
    D.table(["Area", "Biggest change", "BPD"], [(f"{a['id']} {a['name']}", max(a["changes"], key=lambda c: "LMH".index(c[3]))[2], a["bpd"]) for a in M.IMPACT_AREAS], [2.0, 4.0, 1.0], size=8)
    D.h("10. SAP references")
    for c in M.CH:
        for r in M.SAPREF[c]:
            D.bullet(r, f"{c}:")
    save(D, "NNWW_AMI_Solution_Design_v1.0.docx")


# ================================================================== 2 BPD Catalogue
def catalogue():
    D = new_doc("NNWW AMI BPD Catalogue", "Five business process documents for the AMI track")
    doc_control(D)
    D.h("1. Catalogue")
    D.table(["BPD", "Title", "Owner", "Co-owner", "Wave", "Processes", "Developments"],
            [(b[0], b[1], b[3], b[4], f"PI {b[5]}", len(bpd_procs(b[0])), ", ".join(sorted(d for d in M.DEVS if M.DEVS[d][7] == b[0]))) for b in M.CONS], [0.9, 1.6, 1.1, 1.0, 0.5, 0.6, 1.3], size=7.5)
    D.h("2. Consolidation rationale")
    for b in M.CONS:
        D.bullet(b[6], f"{b[0]}:")
    D.h("3. BPD details")
    for b in M.CONS:
        e = BACKLOG[b[0]]["epic"]
        D.h(f"{b[0]} {b[1]}", 2)
        D.body(M.hyp_text(e["hyp"]))
        D.table(["Process", "Name", "Fit", "SAP object", "Legacy objects"], [(p, M.PROC[p][1], FIT[M.PROC[p][2]], M.SAP_OBJ[p], M.PROC[p][5]) for p in bpd_procs(b[0])], [0.5, 1.8, 1.0, 2.8, 0.9], size=7.5)
        D.body("Decisions to confirm: " + "; ".join(M.CH[c][5] for c in b[2]) + ".")
    D.h("4. Change impact")
    D.body("Each BPD carries a change-impact section (ECC today vs S/4HANA with SAP AMI) from the Sprint 1 process impact workshop: "
           + "; ".join(f"{a['id']} {a['name']} → {a['bpd']}" for a in M.IMPACT_AREAS) + ".")
    D.h("5. Sign-off path")
    D.table(["Step", "When", "Who"], [("Pre-workshop questionnaire", "Sprint 1–2", "Key users"), ("Fit-to-standard / design workshops", "Sprints 2–4", "Owners, key users, Mueller"),
             ("Playback", "Sprints 3–5", "Owner + co-owner"), ("BPD v1.0 sign-off", "Sprint 5 (wave 1) / sprint 5 (wave 2)", "Owner, co-owner, programme lead")], [2.2, 2.2, 2.6])
    save(D, "NNWW_AMI_BPD_Catalogue_v1.0.docx")


# ================================================================== 3 Workshop Pack + questionnaires
def workshop_pack():
    D = new_doc("NNWW AMI BPD Workshop Pack", "Fit-to-standard and design workshops per AMI BPD with the pre-workshop questions")
    doc_control(D)
    D.h("1. Approach")
    D.body("Each BPD runs one or more fit-to-standard / design workshops followed by a playback. The questions come from the NNWW AMI Discovery Workshop Questionnaire (A01–F12) and are grouped by workshop, "
           "so answers from discovery are confirmed rather than asked again. Mueller joins the workshops where the Sentryx side of a process is decided.")
    rows = []
    D.h("Process impact workshop (Sprint 1)", 1)
    D.body(f"{M.IMPACT_WS[0]} – {M.IMPACT_WS[3]}; participants: {M.IMPACT_WS[4]}. Held before the fit-to-standard workshops so every BPD workshop starts from an agreed as-is and change impact.")
    D.table(["Area", "ECC today", "S/4HANA with SAP AMI", "BPD"], [(f"{a['id']} {a['name']}", "; ".join(c[1] for c in a["changes"][:2]), "; ".join(c[2] for c in a["changes"][:2]), a["bpd"]) for a in M.IMPACT_AREAS], [1.4, 2.4, 2.4, 0.8], size=7.5)
    D.table(["Q", "As-is question"], list(M.IMPACT_Q.items()), [0.6, 6.4], size=8)
    rows += [("All", "Process impact workshop", q, t, "", "", "") for q, t in M.IMPACT_Q.items()]
    for b in M.CONS:
        D.h(f"{b[0]} {b[1]}", 1)
        D.table(["#", "Workshop", "Format", "Processes", "Duration", "Participants"], [(i + 1, *w) for i, w in enumerate(M.WS[b[0]])], [0.3, 2.0, 1.2, 1.1, 0.6, 1.8], size=7.5)
        for i, w in enumerate(M.WS[b[0]]):
            if w[1] == "Playback":
                continue
            D.h(f"Workshop {i + 1}: {w[0]}", 2)
            D.bullet("Demo: SAP standard flow for " + w[2] + " in the S/4 sandbox with Sentryx sandbox responses")
            D.bullet("Decide: " + "; ".join(M.CH[c][5] for c in b[2]))
            qs = M.QMAP[b[0]][i]
            D.table(["Q", "Question (discovery questionnaire)"], [(q, M.QTEXT.get(q, "[see questionnaire]")) for q in qs], [0.6, 6.4], size=8)
            rows += [(b[0], f"WS{i + 1} {w[0]}", q, M.QTEXT.get(q, ""), "", "", "") for q in qs]
    save(D, "NNWW_AMI_BPD_Workshop_Pack_v1.0.docx")
    xlsx(os.path.join(OUT, "NNWW_AMI_BPD_PreWorkshop_Questionnaires_v1.0.xlsx"),
         [("Questions", ["BPD", "Workshop", "Q", "Question", "NNWW answer", "Answered by", "Decision / follow-up"], rows)],
         {"Question": 60, "NNWW answer": 40, "Decision / follow-up": 30})


# ================================================================== 4 SAFe backlog
def safe_backlog():
    ep = [(v["epic_id"], b, v["epic"]["name"], M.hyp_text(v["epic"]["hyp"]), "; ".join(v["epic"]["outcomes"]), "; ".join(v["epic"]["leading"]), v["epic"]["mvp"], "; ".join(v["epic"]["nfr"])) for b, v in BACKLOG.items()]
    fe = [(f["id"], v["epic_id"], f["name"], f["type"], f["chapter"]) for v in BACKLOG.values() for f in v["features"]]
    st = [(s["id"], s["feature"], s["type"], s["ref"], s["text"], M.gwt(s["ac"]), "; ".join(M.DOD_STORY)) for v in BACKLOG.values() for s in v["stories"]]
    xlsx(os.path.join(OUT, "NNWW_AMI_SAFe_Backlog_v1.0.xlsx"), [("Epics", ["Epic", "BPD", "Name", "Hypothesis", "Outcomes", "Leading indicators", "MVP", "NFRs"], ep),
                                                               ("Features", ["Feature", "Epic", "Name", "Type", "Chapter"], fe),
                                                               ("Stories", ["Story", "Feature", "Type", "Process / development", "Story", "Acceptance criteria", "Definition of done"], st)],
         {"Hypothesis": 60, "Story": 60, "Acceptance criteria": 60, "Definition of done": 30})


# ================================================================== 5 BPD drafts
PAIN = {
    "AMI-BPD-01": ["Device and endpoint data are pushed to Sentryx by custom AMI-BR3 upload tools and the built-in Sentryx sync (#3, #79, #92)", "Crosswalk errors between serial, endpoint and premise are fixed manually (#80, #98)", "Device creation relies on custom programs (#320, #321)"],
    "AMI-BPD-02": ["Billing reads come through custom Sentryx billing request / response programs (#1, #2)", "Meter reading exceptions are monitored with custom tools (#106–#110)", "On-demand reads depend on a custom API program (#85)"],
    "AMI-BPD-03": ["Disconnect and reconnect commands are sent by custom programs with custom status repair (#5–#8, #10–#13, #96, #102, #103)", "Fallback to the field is manual (#83, #89, #90)", "No dual approval or command hold"],
    "AMI-BPD-04": ["Sentryx alerts arrive in a daily file (#4) and are not linked to cases", "Leak follow-up is manual", "No protection against event floods"],
    "AMI-BPD-05": ["AMI exceptions are tracked in a custom dashboard (#97)", "No end-to-end command audit across SAP and Sentryx", "KPIs are compiled manually"],
}
RULES = {
    "AMI-BPD-01": ["S/4 is the system of record for device, installation and POD; Sentryx is updated only via SMDS", "A meter is AMI active only after the registered notification", "Crosswalk changes outside SMDS are prohibited after go-live"],
    "AMI-BPD-02": ["Hourly data stays in Sentryx (D3)", "Billing uses the midnight read of the MR due date", "Only billing-relevant corrections go back to Sentryx"],
    "AMI-BPD-03": ["No command without a completed notification work item (non-payment)", "Protected customers, moratorium days and holds block remote disconnects", "Only S/4 issues valve commands (D13); emergency stop blocks all", "Approver ≠ requester for dual approval"],
    "AMI-BPD-04": ["Every event maps to one SAP category and rule", "Storm mode replaces individual cases with one summary case", "Tamper and valve mismatch set a command hold"],
    "AMI-BPD-05": ["Every command is traceable by correlation id across S/4, Integration Suite and Sentryx", "Failed messages are reprocessed within one business day", "Audit data retained 7 years"],
}
LEGAL = {"AMI-BPD-03": ["NNWW disconnection and notice policy; weather and holiday moratoria [confirm applicable Virginia requirements]", "Protected / medical-need customers"],
         "AMI-BPD-05": ["City records retention for command audit (7 years proposed) [confirm]"]}
EXC = {
    "AMI-BPD-01": [("SMDS replication item failed", "Confirmation with error", "Auto – FEH / BPEM MD_AMI_CREATE"), ("Endpoint not registered after 48 h", "Monitoring job", "Auto – BPEM AMI_NOT_REGISTERED"), ("Reconciliation discrepancy", "04:00 comparison", "Auto – BPEM by category")],
    "AMI-BPD-02": [("Missing midnight read", "MNRR completeness", "Auto – estimation / on-demand"), ("Implausible read", "Validation", "Auto – MR monitoring / BPEM"), ("Unmatched Sentryx row", "Crosswalk validation", "Auto – quarantine")],
    "AMI-BPD-03": [("Command timeout / UNKNOWN state", "No confirmation in 30 min", "Auto – status query + BPEM"), ("Remote failure", "Negative result after retry", "Auto – Clevest service order"), ("Cancellation after execution", "Race detected", "Auto – immediate reconnect")],
    "AMI-BPD-04": [("Unmapped event code", "Classification", "Auto – integration case"), ("Storm", "Mass comm loss", "Auto – summary case")],
    "AMI-BPD-05": [("Dead-letter message", "JMS DLQ", "Auto – alert e-mail"), ("Emergency stop active", "Flag set", "Manual – supervisor")],
}
TX = {"C": "SEW portal / phone", "A": "Fiori app / SCv2 UI", "I": "Cloud Integration iFlow", "P": "Sentryx API / platform", "F": "Clevest mobile"}
TERMS = [("AMI", "Advanced Metering Infrastructure"), ("AMS", "Advanced metering system (S/4 AMI configuration object)"), ("BPEM", "Business Process Exception Management"), ("FEH / PPO", "Forward error handling / post-processing office"),
         ("MDUS", "Meter data unification and synchronisation system (here Mueller Sentryx)"), ("MNRR", "Midnight register read"), ("NNWW", "Newport News Waterworks"), ("POD", "Point of delivery"),
         ("RDM", "Remote disconnect meter (valve)"), ("SMDS", "Simplified Master Data Synchronization (ISU_AMI_5)"), ("SEW", "Customer portal and notifications"), ("SCv2", "SAP Service Cloud Version 2")]


def bpd_drafts():
    od = os.path.join(OUT, "BPD Drafts"); os.makedirs(od, exist_ok=True)
    for b in M.CONS:
        bid, title = b[0], b[1]
        B = BACKLOG[bid]; e = B["epic"]
        procs = bpd_procs(bid)
        dr = BPDDraft()
        fname = f"{bid} {title} v0.1"
        dr.cover({"[Insert Client Name]": "Newport News Waterworks", "[Insert Project Description]": "SAP S/4HANA Utilities – Mueller Sentryx AMI Integration",
                  "[Insert Project Code Name (if applicable)]": "AMI track – two-tier, reduced scope",
                  "[BPML Process ID]  –  [Business Process Name]": f"{bid}  –  {title}", "[Functional Area, e.g. Billing]": "Advanced Metering Infrastructure"}, fname, f"{bid} {title}", M.DATE)
        dr.h("Business Process Overview", 1)
        dr.p(f"This BPD describes how Newport News Waterworks (NNWW) will run {title.lower()} with SAP S/4HANA Utilities AMI and Mueller Sentryx. It covers {len(procs)} processes.")
        dr.p(M.hyp_text(e["hyp"]))
        ENR = EN.get(bid)
        for t in ENR.get("overview_additions", []):
            dr.p(t)
        dr.h("Current Pain Points for NNWW", 2)
        for t in PAIN[bid]:
            dr.bullet(t)
        dr.h("Key Process Steps Covered", 2)
        for p in procs:
            dr.bullet(f"{p} {M.PROC[p][1]}")
        dr.h("Associated SAP Standard Processes", 3)
        dr.table("code", [(p, M.SAP_OBJ[p]) for p in procs], header=["Process", "SAP standard object / process"])
        dr.h(f"Benefits of {title}", 2)
        for o in e["outcomes"]:
            dr.bullet(o)
        dr.h("Responsible Parties", 2)
        dr.table("resp", [("NNWW Business Process Owner", f"[Name] – {b[3]}"), ("NNWW Lead", f"[Name] – co-approver: {b[4]}"), ("Nammiai Functional Lead", "[Name] – AMI"),
                          ("Subject Matter Experts", "[NNWW, Mueller and Nammiai SMEs]"), ("Key User Group", ", ".join(sorted({w[4] for w in M.WS[bid]})))])
        dr.h("Document Control", 2)
        dr.table("ctrl", [("0.1", "Draft for NNWW review – AMI BPD Catalogue v1.0, design package and reference-adapted IS-U device management / meter reading detail", M.DATE, "Nammiai"), ("1.0", "[Final – approved]", "[Date]", "[Author]")])
        dr.h("Terminology", 2)
        dr.table("term", TERMS)
        dr.h("Business Process Design", 1)
        for c in b[2]:
            ch = M.CH[c]
            dr.h(ch[1], 2)
            dr.p(ch[3])
            for p in ch[4]:
                pr = M.PROC[p]
                dr.h(f"{p} {pr[1]}", 3)
                dr.p(f"{pr[3]}. Fit to standard: {FIT[pr[2]]}" + (f"; development {pr[4]}." if pr[4] != "—" else ".") + (f" Replaces legacy objects {pr[5]}." if pr[5] != "—" else ""))
                dr.p("SAP reference: " + "; ".join(M.sapref(p)), italic=True)
            dr.p(f"Key design decisions to confirm: {ch[5]}.", italic=True)
        dr.h("Business Process Flows", 1)
        st = {s["ref"]: s for s in B["stories"] if s["type"] == "User story"}
        for p in procs:
            dr.h(f"{p} {M.PROC[p][1]}", 2)
            dr.p(st[p]["text"])
            dr.h("Process Flow Diagram", 3)
            dr.picture(F.flow_png(p), f"Figure – {p} {M.PROC[p][1]} (SAP standard flow with NNWW lanes)")
            dr.h("Process Flow Steps", 3)
            dr.table("flow", [(str((i + 1) * 10), txt, M.SAP_OBJ[p] if l == "S" else TX[l], M.LANES[l]) for i, (l, txt) in enumerate(M.FLOWS[p])])
            er = EN.flow_rows(bid, p)
            if er:
                dr.h("Detailed Procedure Steps", 3)
                dr.p("Step-level procedure for NNWW (S/4HANA IS-U device management / meter reading transactions and the Sentryx and Integration Suite touchpoints).", italic=True)
                dr.table("flow", er)
        dr.h("Business Process Controls", 1)
        dr.h("Business Rules", 2)
        for t in RULES[bid] + ENR.get("business_rules", []):
            dr.bullet(t)
        dr.h("Legal / Regulatory Requirements", 2)
        for t in LEGAL.get(bid, ["N/A – to be confirmed in workshop"]):
            dr.bullet(t)
        dr.h("Audit Control Points", 2)
        dr.bullet("Completeness: SMDS confirmations, MNRR completeness and reconciliation reports")
        dr.bullet("Accuracy: S/4 is system of record; daily reconciliation against Sentryx")
        dr.bullet("Restricted access: AMI roles " + ", ".join(r[0] for r in M.ROLES))
        if ENR.get("controls"):
            dr.h("Key Process Controls", 2)
            dr.table("code", [(c["control"], f"{c.get('type', '')} – {c.get('description', '')}") for c in ENR["controls"]], header=["Control", "Type and description"])
        if ENR.get("reports"):
            dr.h("Reports and Monitoring", 2)
            dr.table("code", [(r["report"], f"{r.get('purpose', '')}\nFrequency: {r.get('frequency', '')} | Audience: {r.get('audience', '')}") for r in ENR["reports"]], header=["Report / monitor", "Purpose, frequency and audience"])
        if ENR.get("data_notes"):
            dr.h("Master Data Considerations", 2)
            for t in ENR["data_notes"]:
                dr.bullet(t)
        dr.h("Business Process Impacts", 1)
        dr.h("FRICE-W Inventory", 2)
        used = sorted({d for p in procs for d in devs_of(p)} | {d for d in M.DEVS if M.DEVS[d][7] == bid})
        dr.table("frice", [(M.DEVS[d][1], f"{d} {M.DEVS[d][2]} – {M.DEVS[d][3]}", M.DEVS[d][5][0], "Owned here" if M.DEVS[d][7] == bid else f"Owned by {M.DEVS[d][7]}") for d in used])
        dr.h("Change Impact – ECC Today vs S/4HANA with SAP AMI", 2)
        dr.p("NNWW runs this process in ECC today without the SAP AMI framework (custom Sentryx programs). The table shows what changes; ratings and owners were proposed in the AMI process impact workshop.")
        for aid in M.IMPACT_BY_BPD.get(bid, []):
            a = M.IMPACT_BY_ID[aid]
            dr.h(f"{a['id']} {a['name']}", 3)
            dr.picture(F.impact_png(aid, "asis"), f"Figure – {a['name']}: ECC today (without SAP AMI)")
            dr.table("code", [(c[0], f"ECC today: {c[1]}\nS/4HANA with SAP AMI: {c[2]}\nImpact: {M.LEVEL[c[3]]} – {c[4]}") for c in a["changes"]], header=["Aspect", "Change"])
        if bid == "AMI-BPD-03":
            dr.h("Remote Disconnection Operating Model", 2)
            dr.p("Operating rules for remote disconnection and reconnection, based on proven patterns from earlier AMI remote-disconnect programmes and adapted to water valves. Values are proposals for NNWW to confirm.")
            dr.table("code", [(t, f"{d}\nConfigured in: {c}") for t, d, c in M.RCD_MODEL], header=["Rule", "Design"])
        if bid == "AMI-BPD-01":
            BA = M.AMI_BASIC
            dr.h("AMI Capability Model", 2)
            dr.p("A capability is operational only when it is relevant for both the advanced metering system (AMS) and the device's capability group (AMCG), and active in its activation group.")
            dr.table("code", [(c[0], f"{c[1]} – {c[2]}") for c in BA["CAPABILITIES"]], header=["Capability", "SAP standard capability – NNWW use"])
            dr.table("code", [(g[0], f"{g[1]} – capabilities {g[2]} – {g[3]}") for g in BA["AMCG"]] + [(a[0], f"Activation group – capabilities {a[1]} – {a[2]}") for a in BA["ACT_GROUPS"]],
                     header=["Code", "Capability group / activation group"])
            dr.h("Reconciliation Mismatch Categories", 2)
            dr.table("code", [(c, f"{t} – action: {a}") for c, t, a in M.RECON_CATEGORIES], header=["Code", "Mismatch and action"])
        dr.h("Exception Management Impacts", 2)
        dr.table("exc", EXC[bid] + [(x["exception"], x.get("trigger", ""), x.get("handling", "") + (f" (owner: {x['owner']})" if x.get("owner") else "")) for x in ENR.get("exceptions", [])])
        dr.h("Design Decisions / Assumptions", 2)
        dr.table("dec", [("Decision", f"{i} – {t}") for i, t in DECISIONS[:4]] + [("To confirm", M.CH[c][5]) for c in b[2]])
        dr.h("Appendix A – Agile Backlog (SAFe 6)", 1)
        dr.table("code", [("Epic", f"{B['epic_id']} {e['name']}"), ("Outcomes", "; ".join(e["outcomes"])), ("Leading indicators", "; ".join(e["leading"])), ("MVP", e["mvp"]), ("NFRs", "; ".join(e["nfr"]))], header=["Element", "Content"])
        dr.table("code", [(f"{s['id']}\n({s['ref']})", s["text"] + "\nAcceptance criteria:\n" + M.gwt(s["ac"])) for s in B["stories"]], header=["Story", "User / enabler story and acceptance criteria"])
        dr.h("Appendix B – Open Questions for NNWW", 1)
        dr.table("code", [(q, M.QTEXT.get(q, "")) for ws in M.QMAP[bid] for q in ws] + [(f"{bid[-2:]}.R{i + 1}", q) for i, q in enumerate(ENR.get("open_questions", []))], header=["Q", "Question"])
        path = os.path.join(od, fname + ".docx")
        if dr.save(path):
            written.append(path)


# ================================================================== 6 Configuration Guide + CDDs
def config_guide():
    D = new_doc("NNWW AMI Configuration Guide", "S/4HANA Utilities AMI and Integration Suite configuration")
    doc_control(D)
    D.h("1. Overview")
    D.table(["CDD", "Area", "Team", "Activities"], [(c[0], c[1], c[3], len(c[4])) for c in M.CONFIG], [0.8, 3.4, 1.6, 1.0])
    for i, c in enumerate(M.CONFIG, 2):
        D.h(f"{i}. {c[1]}")
        D.table(["#", "Activity", "Where", "NNWW setting", "Reference"], [(k + 1, *a) for k, a in enumerate(c[4])], [0.3, 1.4, 1.8, 2.3, 1.2], size=7.5)
    D.h(f"{len(M.CONFIG) + 2}. AMI background job schedule")
    D.table(["Job", "Program / transaction", "Frequency", "Depends on"], M.JOBS, [1.6, 2.4, 1.6, 1.4], size=8)
    save(D, "NNWW_AMI_Configuration_Guide_v1.0.docx")
    od = os.path.join(OUT, "CDD Drafts"); os.makedirs(od, exist_ok=True)
    ALL = ["Billing (BI)", "Customer Service (CS)", "Device Management (DM)", "Contract Account Receivables (FICA)", "Work Management (WM)", "Business Warehouse (BW)", "Technical", "Basis"]
    for cid, title, areas, team, acts in M.CONFIG:
        dr = CDDDraft()
        fname = f"{cid} {title} v0.1"
        dr.cover({"[Insert Client Name]": "Newport News Waterworks", "[Insert Project Description]": "SAP S/4HANA Utilities – Mueller Sentryx AMI Integration",
                  "[Insert Project Code Name (if applicable)]": "AMI track – two-tier, reduced scope",
                  "[BPML Process ID]  –  [Configuration Area]": f"{cid}  –  {title}", "[Functional Area, e.g. General]": "Advanced Metering Infrastructure"}, fname, f"{cid} {title}", M.DATE)
        dr.h("Configuration Overview", 1)
        dr.p(f"This CDD documents the configuration for {title.lower()} at NNWW: {len(acts)} activities from the NNWW AMI Configuration Guide v1.0. Values are proposals until confirmed in the AMI BPD workshops.")
        ENR = EN.get(cid)
        for t in ENR.get("overview_additions", []):
            dr.p(t)
        used = set()
        dr.h("Impacted Functional Area(s)", 2)
        dr.table("areas", [(a, "X" if a in areas else "") for a in ALL])
        dr.h("Configurator Details", 2)
        dr.table("confg", [("Date", "[MM/DD/YYYY]"), ("Name", "[Name of Configurator]"), ("Team", f"Nammiai – {team}")])
        dr.h("Impacted Transport(s)", 2)
        dr.table("trans", [("[S/4 transport]", "S/4 DEV [client]", "[Owner]", f"{title} customizing")] + ([("[CPI package]", "Integration Suite DEV", "[Owner]", "NNWW AMI package")] if team == "AMI Integration" else []))
        dr.h("Change Log(s)", 2)
        dr.table("change", [("Change Date", "[MM/DD/YYYY]"), ("Change Made By", "[Name]"), ("Change Authorized", "[Name]"), ("Change Details", "Initial configuration per CDD v0.1")])
        for act, where, setting, ref in acts:
            dr.h(f"Configuration Details – {act}", 1)
            dr.h("Configuration Value", 3)
            dr.table("code", [(str(i + 1), s.strip()) for i, s in enumerate(setting.split(";")) if s.strip()] + [("Ref", ref)])
            dr.h("Configuration Location", 3)
            dr.p(where.replace("›", "→"), key="path")
            mb = EN.match_block(cid, act, used)
            if mb:
                dr.h("Detailed Values (NNWW proposal)", 3)
                if EN.value_rows(mb):
                    dr.table("code", EN.value_rows(mb))
                if mb.get("notes"):
                    dr.p(mb["notes"], italic=True)
        for b in [b for i, b in enumerate(ENR.get("blocks", [])) if i not in used]:
            dr.h(f"Configuration Details – {b['title']}", 1)
            if b.get("purpose"):
                dr.p(b["purpose"])
            dr.h("Configuration Value", 3)
            if EN.value_rows(b):
                dr.table("code", EN.value_rows(b))
            if b.get("notes"):
                dr.p(b["notes"], italic=True)
            dr.h("Configuration Location", 3)
            dr.p(b.get("path", "").replace("›", "→") + (f"  (Transaction: {b['transaction']})" if b.get("transaction") else ""), key="path")
        path = os.path.join(od, fname + ".docx")
        if dr.save(path):
            written.append(path)


# ================================================================== 7 Development Specifications
def dev_specs():
    D = new_doc("NNWW AMI Development Specifications", "Specification summary for the 22 AMI developments")
    doc_control(D)
    D.h("1. Inventory")
    D.table(["Id", "Type", "Title", "Complexity", "Legacy", "BPD"], [(d[0], M.TYPE_NAME[d[1]], d[2], d[5], d[6], d[7]) for d in M.DEVS.values()], [0.7, 0.9, 2.6, 0.8, 1.1, 0.9], size=7.5)
    for i, (k, t) in enumerate([("E", "Enhancements"), ("I", "Interfaces"), ("X", "Extensions"), ("W", "Workflow"), ("R", "Reports"), ("C", "Conversions")], 2):
        D.h(f"{i}. {t}")
        for d in [x for x in M.DEVS.values() if x[1] == k]:
            s = M.SPEC[d[0]]
            D.h(f"{d[0]} {d[2]}", 2)
            D.body(d[3])
            D.table(["Aspect", "Specification"], [("Technology", d[4]), ("Trigger", s["trigger"]), ("Inputs", s["inputs"]), ("Logic", "\n".join(f"{j + 1}. {l}" for j, l in enumerate(s["logic"]))),
                                                  ("Outputs", s["outputs"]), ("Error handling", s["errors"]), ("Security", s["security"]), ("Dependencies", s["deps"]),
                                                  ("Processes", ", ".join(p for p in M.PROC if d[0] in devs_of(p)) or "Cutover / migration"), ("Replaces", d[6]), ("Open points", "; ".join(s["open"]) or "None")], [1.3, 5.7], size=8)
    save(D, "NNWW_AMI_Development_Specifications_v1.0.docx")


# ================================================================== 8 Security & Roles
def security():
    D = new_doc("NNWW AMI Security and Roles Design", "Business roles, segregation of duties and integration security")
    doc_control(D)
    D.h("1. Business roles")
    D.table(["Role", "Name", "Users", "Scope", "Count"], M.ROLES, [1.3, 1.5, 1.5, 2.3, 0.5], size=8)
    D.h("2. Role to process matrix")
    hdr = ["Process"] + [r[0].replace("Z_", "") for r in M.ROLES]
    acc = {"A1": ["Z_MD_AMI", "Z_METERING", "Z_AMI_OPS"], "A2": ["Z_METERING", "Z_CSR"], "A3": ["Z_COLLECTIONS", "Z_AMI_SUPERVISOR", "Z_CSR"], "A4": ["Z_METERING", "Z_CSR", "Z_AMI_OPS"], "A5": ["Z_AMI_OPS", "Z_AMI_SUPERVISOR", "Z_AMI_INTEGRATION"]}
    D.table(hdr, [(p, *["X" if r[0] in acc[p.split(".")[0]] else "" for r in M.ROLES]) for p in M.PROC], [0.7] + [0.9] * len(M.ROLES), size=7)
    D.h("SAP standard AMI authorization objects", 2)
    D.table(["Object", "Protects"], M.AUTH_OBJECTS, [1.5, 5.5], size=8)
    D.h("3. Segregation of duties")
    for b in ["Requester and approver of a valve command (dual approval) must differ – enforced in AM-W01", "CSR role can request on-demand reads but not valve commands",
              "Emergency stop and command-hold release only for Z_AMI_SUPERVISOR", "Integration administrators have no business data access; AMI operations cannot post billing or FI-CA documents"]:
        D.bullet(b)
    D.h("4. Integration security")
    D.table(["Area", "Design"], [("Authentication to Sentryx", "OAuth 2.0 client credentials via API Management; separate clients for read and device-control scopes"),
             ("S/4 connectivity", "Cloud Connector, principal propagation not required (technical users per interface, least privilege)"),
             ("Certificates", "Rotated quarterly; expiry alert 30 days"), ("Data protection", "Only device, POD and account ids plus service address to Sentryx; no bank or ID data"),
             ("Audit", "Correlation id end to end; command audit 7 years; Integration Suite message store 30 days")], [1.8, 5.2])
    save(D, "NNWW_AMI_Security_Roles_Design_v1.0.docx")


# ================================================================== 9 Data Migration
def migration():
    D = new_doc("NNWW AMI Data Migration Design", "Device AMI attributes, crosswalk, SMDS initial load and open disconnection documents")
    doc_control(D)
    D.h("1. Approach")
    D.body("AMI data moves with the S/4HANA conversion (devices, installations, disconnection documents convert in place). The AMI track adds attribute corrections, the identifier crosswalk freeze and "
           "reconciliation, the SMDS initial synchronisation to Sentryx and the switch of command authority. Interval data and Sentryx history stay in Sentryx.")
    D.h("2. Migration objects")
    D.table(["Id", "Object", "Source", "Target", "Method", "Volume", "Note"], M.MIG, [0.4, 1.6, 0.9, 1.0, 1.3, 0.8, 1.0], size=7.5)
    D.h("3. Reconciliation")
    D.table(["Check", "Method", "Target"], M.RECON, [1.5, 3.8, 1.7])
    D.h("4. Mock cycles")
    D.table(["Mock", "Sprint", "AMI scope", "Exit"], [("Mock 1", "S15", "Attribute load, crosswalk reconciliation on full volume", "≥ 99 % match"),
             ("Mock 2", "S19", "+ SMDS initial load to Sentryx sandbox, open documents", "≥ 99.9 %; timings"), ("Mock 3", "S24", "Dress rehearsal incl. command authority switch on test meters", "100 %; within window")], [0.8, 0.7, 3.8, 1.7])
    D.h("5. Developments")
    for d in ("AM-C01", "AM-C02"):
        D.bullet(M.DEVS[d][3], f"{d} {M.DEVS[d][2]}:")
    save(D, "NNWW_AMI_Data_Migration_Design_v1.0.docx")


def service_catalogue():
    D = new_doc("NNWW AMI SAP Standard Service Catalogue", "SAP standard AMI enterprise services, BAdIs, transactions and customizing used by the NNWW design")
    doc_control(D, ["SAP AMI reference library: service-operation documentation, message WSDL / XML, SAP Help S/4HANA 2023 AMI (reference edition; target S/4HANA 2025), Device Management AMI Services, SAP course material"])
    D.h("1. How to read this catalogue")
    D.body("Every NNWW AMI interface uses an SAP standard enterprise service. This catalogue lists the services, their web service definitions, mapping BAdIs and forward error handling, "
           "and the SAP standard behaviour the design relies on. SAP documents are cited by title; nothing is reproduced.")
    groups = [("2. Device, SMDS, registration and events", R.DEVICE_SERVICES), ("3. Meter reading", R.MR_SERVICES), ("4. Remote disconnection and reconnection", R.DISC_SERVICES)]
    for t, rows in groups:
        D.h(t)
        D.table(["Service operation", "Direction / mode", "Web service def.", "Mapping BAdI", "FEH / PPO", "Purpose", "NNWW"], [(x[0], f"{x[1]}; {x[2]}", x[3], x[4], x[5], x[6], x[7]) for x in rows],
                [1.9, 0.8, 0.8, 1.2, 0.6, 1.2, 0.5], size=6.5)
    D.h("5. SAP standard behaviour relied on")
    for t, rows in [("Device and SMDS", R.DEVICE_FACTS), ("Meter reading services", R.MR_FACTS), ("Meter reading flow and monitoring", R.MR_FLOW_FACTS),
                    ("Disconnection and reconnection", R.DISC_FACTS), ("Event management", R.EVENT_FACTS)]:
        D.h(t, 2)
        D.table(["Topic", "SAP standard", "Source"], rows, [1.3, 4.3, 1.4], size=7)
    D.h("6. Meter reading result – message element mapping")
    D.table(["SAP element", "Sentryx field", "Rule"], R.MR_RESULT_MAPPING, [2.8, 1.6, 2.6], size=7.5)
    D.h("7. Authorization objects and background jobs")
    D.table(["Object", "Protects"], M.AUTH_OBJECTS, [1.5, 5.5], size=8)
    D.table(["Job", "Program / transaction", "Frequency", "Depends on"], M.JOBS, [1.6, 2.4, 1.6, 1.4], size=8)
    D.h("8. References")
    D.table(["SAP document", "Used for"], R.SAP_REFS, [4.0, 3.0], size=8)
    save(D, "NNWW_AMI_SAP_Standard_Service_Catalogue_v1.0.docx")
    rows = [(g, *x) for g, lst in (("Device / events", R.DEVICE_SERVICES), ("Meter reading", R.MR_SERVICES), ("Connection status", R.DISC_SERVICES)) for x in lst]
    xlsx(os.path.join(OUT, "NNWW_AMI_SAP_Standard_Service_Catalogue_v1.0.xlsx"),
         [("Services", ["Area", "Service operation", "Direction", "Mode", "Web service definition", "Mapping BAdI", "FEH / PPO", "Purpose", "NNWW development", "SOAMANAGER status"], [r + ("To configure",) for r in rows]),
          ("Facts", ["Area", "Topic", "SAP standard", "Source"], [(a, *f) for a, lst in (("Device", R.DEVICE_FACTS), ("MR", R.MR_FACTS + R.MR_FLOW_FACTS), ("Disconnection", R.DISC_FACTS), ("Events", R.EVENT_FACTS)) for f in lst]),
          ("Jobs", ["Job", "Program / transaction", "Frequency", "Depends on"], M.JOBS)])


def impact_doc():
    D = new_doc("NNWW AMI Process Impact Assessment", "ECC device management today (without SAP AMI) vs SAP S/4HANA Utilities with SAP AMI integration")
    doc_control(D, ["SAP S/4HANA AMI use-case documentation (cited)"])
    D.h("1. Summary")
    D.body("NNWW runs standard IS-U device management in ECC today. Sentryx is connected through custom programs – Sentryx billing request / response, AMI-BR3 upload, "
           "connection-status and repair tools – not through the SAP AMI framework. With S/4HANA the same processes run on the SAP standard AMI services with SAP Integration Suite. "
           "This assessment compares both for five areas and rates the impact on process, people, technology and data. The as-is is taken from the RICEFW register and discovery "
           "and is confirmed in the Sprint 1 process impact workshop (questions I01–I12).")
    D.figure(F.heatmap_png(), "Figure 1 – Change impact by area and dimension", 6.4)
    D.h("What stays, what changes, what retires", 2)
    D.table(["Stays the same", "Retires"], [(a, b) for a, b in zip(M.IMPACT_SAME, M.IMPACT_RETIRE)], [3.5, 3.5], size=8)
    for i, a in enumerate(M.IMPACT_AREAS, 2):
        D.page_break()
        D.h(f"{i}. {a['id']} {a['name']}")
        D.body(f"BPD: {a['bpd']}. Processes: " + ", ".join(f"{p} {M.PROC[p][1]}" for p in a["procs"]) + ".")
        D.h("ECC today (without SAP AMI)", 2)
        D.figure(F.impact_png(a["id"], "asis"), f"Figure – {a['name']}: ECC today", 6.8)
        D.h("S/4HANA with SAP AMI integration", 2)
        D.figure(F.impact_png(a["id"], "tobe"), f"Figure – {a['name']}: S/4HANA with SAP AMI", 6.8)
        D.h("Changes and impact", 2)
        D.table(["Aspect", "ECC today", "S/4HANA with SAP AMI", "Impact", "Who"], [(c[0], c[1], c[2], M.LEVEL[c[3]], c[4]) for c in a["changes"]], [1.0, 1.9, 2.4, 0.6, 1.1], size=7.5, bold_col=3, bold_vals=("High",))
        D.body("Ratings – " + ", ".join(f"{d}: {M.LEVEL[v]}" for d, v in zip(M.IMPACT_DIM, M.IMPACT_HEAT[a["id"]])) + ".")
        D.body("SAP reference: " + "; ".join(M.sapref(a["procs"][0])))
    n = len(M.IMPACT_AREAS) + 2
    D.page_break()
    D.h(f"{n}. People and change management")
    D.table(["Training module", "What changes for users"], [(f"{m[0]} {m[1]}", M.TRAIN_IMPACT[m[0]]) for m in M.TRAIN], [2.6, 4.4], size=8)
    for b in ["New AMI operations role (Z_AMI_OPS) owns monitoring, reprocessing and reconciliation – to confirm (I12)",
              "Collections releases remote commands; supervisors approve above threshold and hold the emergency stop",
              "Customer Service requests on-demand reads and sees hourly usage in SCv2 instead of the Sentryx portal",
              "Communications: customer notices for leak alerts and remote disconnection wording to be reviewed"]:
        D.bullet(b)
    D.h(f"{n + 1}. Test and cutover consequences")
    D.table(["Area", "Test focus", "Scenarios"], [(t[0], t[1], t[2]) for t in M.IMPACT_TEST], [0.6, 4.8, 1.6], size=8)
    for t in M.IMPACT_CUTOVER:
        D.bullet(t[3], f"Cutover D{t[1]:+d}:")
    D.h(f"{n + 2}. Questions for the impact workshop")
    D.table(["Q", "Question", "NNWW answer"], [(q, t, "") for q, t in M.IMPACT_Q.items()], [0.5, 4.5, 2.0], size=8)
    save(D, "NNWW_AMI_Process_Impact_Assessment_v1.0.docx")


if __name__ == "__main__":
    for f in (service_catalogue, impact_doc, solution_design, catalogue, workshop_pack, safe_backlog, bpd_drafts, config_guide, dev_specs, security, migration):
        f()
    for w in written:
        print(w)
