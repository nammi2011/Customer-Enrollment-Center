# -*- coding: utf-8 -*-
"""Compress the 132-workshop SCv2 programme (SAFe-era Workshop Materials index) into the minimum set of business
workshops for the current scope: Service Cloud V2 only (no AMI / MDUS, no Sentryx), standard first, developments
D1–D9 / G10 / G11, agile build with four business playbacks.

Output: Utility_Client_SCv2_Compressed_Workshop_Plan_v1.2.docx / .xlsx (old-to-new traceability for all 132).
Usage: python build_uc_scv2_workshop_compression.py [path to NNWW_SCv2_Workshop_Materials_Index.xlsx]
"""
import os, sys, datetime
from collections import Counter, OrderedDict
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_alignment as _AL; _AL.hook_saves()  # SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_client_alias as CA

ROOT = os.path.dirname(HERE)
OUTDIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Workshop Plan Compressed")
os.makedirs(OUTDIR, exist_ok=True)
DATE = datetime.date.today().strftime("%d %B %Y")
IDX = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.expanduser("~"), "OneDrive", "Documents", "NewPort NewWater works",
                                                          "Solution Design", "Service Cloud", "Workshop Materials", "NNWW_SCv2_Workshop_Materials_Index.xlsx")
OLD = [r for r in list(openpyxl.load_workbook(IDX, read_only=True).active.iter_rows(values_only=True))[1:] if r[0]]
assert len(OLD) == 132, len(OLD)

# ------------------------------------------------------------ compressed programme
# id, phase, sprint(s), duration, title, BPDs, what is decided / covered, developments, client attendees
NEW = [
    ("K1", "Discover", "S2", "3 h", "Programme kickoff and Service Cloud V2 standard show-and-tell", "All",
     "Goals, scope (Service Cloud V2 only), ways of working, questionnaires; live demo of the standard add-on so later sessions start from the system", "—", "Sponsor, all process owners, key users"),
    ("FD1", "Discover", "S2", "1 day", "Customer and account: business partner, addresses, contract account, payment methods, extension fields", "BPD-01",
     "Customer model, identification, relationships and duplicates; addresses and USPS approach; contract-account defaults and locks; City extension fields", "G10", "Master-data owner, CSR leads"),
    ("FD2", "Discover", "S2–S3", "1 day", "Move-in, move-out and transfer end to end", "BPD-02",
     "Guided move with dry run, deposit, final account; transfers, date changes, reversals; sewer and solid-waste services; order-type, refund and dunning rules; mass and portal moves; links to S/4HANA", "D1, D2", "Move / account services owner, billing lead"),
    ("FD3", "Discover", "S3", "1 day", "Contact centre and case management", "BPD-03",
     "Channels and Zoom hand-off; identification, timeline, knowledge and AI; case types, statuses, service levels, routing, escalation; complaints and business alerts; notes and attachments; supervision and analytics", "D8 (if needed), G12", "Contact-centre manager, supervisors, CSR leads"),
    ("FD4", "Discover", "S4", "½ day", "Billing inquiries, corrections and back-office exceptions", "BPD-04",
     "Bill inquiry and high-bill investigation by link to S/4HANA; corrections and adjustments; BPEM follow-up; which back-office events reach the agent", "D4, D9 (option)", "Billing lead, back-office lead"),
    ("FD5", "Discover", "S4", "½ day", "Payments, collections, deposits and refunds", "BPD-05",
     "Payments and arrangements, PromisePay view, dunning / disconnection / reconnection, deposits, write-offs, refunds, third parties; card payment approach", "D6, G11 (options)", "Collections lead, cashiering"),
    ("FD6", "Discover", "S5", "1 day", "Field service, meter inquiries, water quality and backflow", "BPD-06, BPD-07",
     "Service orders to S/4HANA Service / PM and Clevest; chargeable work and new service; main breaks; meter-reading reasons and meter inquiries (no AMI); Cityworks; water-quality, LCRR and backflow case types", "D5", "Field operations, metering, water quality / regulatory leads"),
    ("FD7", "Discover", "S5", "½ day", "Correspondence, letters and self-service", "BPD-08",
     "Letter catalogue and output (Datamatx, e-mail); notifications; SEW portal and IVR self-service via standard APIs", "D3, D7 (option)", "Communications owner, web / IVR owner"),
    ("DM1", "Discover", "S5", "3 h", "Data migration scope, cleansing and interaction-history mapping", "BPD-01, BPD-03",
     "Objects to load, cleansing rules, what history moves vs read-only CRM, CRM category to Service Cloud mapping sign-off", "—", "Data owner, master-data owner, contact-centre manager"),
    ("DW1", "Design", "S6", "3 h", "Development design review – S/4HANA-side builds", "BPD-01, BPD-02, BPD-03",
     "Walk through and accept the FDD / TDD for D1 move rules, D2 mass / portal programs, G10 address validation, G12 customer alerts", "D1, D2, G10, G12", "Process owners BPD-01 / 02 / 03, City IT"),
    ("DW2", "Design", "S7", "3 h", "Development design review – integrations", "BPD-03, BPD-04, BPD-06",
     "Accept FDD / TDD for D4 S/4HANA events to timeline, D5 Cityworks; decide D8 Zoom adapter from the vendor answer", "D4, D5, D8", "Process owners, City IT, integration owners"),
    ("DW3", "Design", "S7", "2 h", "Development design review – letters and optional items", "BPD-04, BPD-05, BPD-08",
     "Accept D3 letters; go / no-go for each optional item (D6 PromisePay view, D7 one-click letter, D9 approval, G11 card page) – default is defer to after go-live", "D3, D6, D7, D9, G11", "Process owners, sponsor delegate"),
    ("SO1", "Design", "S9", "1 day", "Design sign-off day (all BPDs and the solution design)", "All",
     "45-minute slot per BPD to confirm the design and open points; solution design and WRICEF inventory accepted – input to the Design gate (G4)", "All", "All process owners, sponsor"),
    ("PB1", "Design", "S9", "3 h", "Playback 1 – foundation increment", "BPD-01, 02, 03, 05",
     "Customer and account model, move wizard with City rules, contact-centre and case framework, core payments", "D1, G12", "Process owners, key users"),
    ("PB2", "Deliver", "S11", "3 h", "Playback 2 – SOW sprint 1 increment", "All",
     "Wave-1 features end to end with S/4HANA; billing inquiries and corrections; first integrations on stubs", "D2, D4", "All process owners, key users"),
    ("PB3", "Deliver", "S13", "3 h", "Playback 3 – SOW sprint 2 increment", "All",
     "Service orders and field service, regulatory cases, communications and letters, partner integrations", "D3, D5, D8", "All process owners, key users"),
    ("PB4", "Deliver", "S15", "½ day", "Playback 4 – complete solution on mock-1 data (build complete)", "All",
     "Every BPD as an end-to-end business scenario on migrated data; build complete (G5), SIT1 go", "All", "Steering committee, all process owners"),
    ("DM2", "Deliver", "S16, S19", "2 h", "Mock reconciliation review (after mock 1 and mock 2)", "BPD-01, BPD-03",
     "Load counts, reconciliation, defects and cleansing actions", "—", "Data owner, master-data owner"),
    ("T1", "Deliver", "S16", "3 h", "SIT scenario walkthrough", "All",
     "End-to-end scenarios and business validation points for SIT1 / SIT2", "—", "Key users, City IT"),
    ("T2", "Deliver", "S19", "2 h", "SIT and non-functional results review", "All",
     "SIT1 / SIT2 partner results, performance and security results; UAT entry", "—", "Process owners, City IT, security"),
    ("U1", "Deliver", "S19", "1 day", "UAT script walkthrough and UAT kickoff", "All",
     "Script walkthrough by BPD (slots), testers, data, defect process", "—", "UAT testers, process owners"),
    ("U2", "Deliver", "S22", "3 h", "UAT acceptance and sign-off", "All",
     "Results per BPD, open defects and workarounds, acceptance", "—", "All process owners, sponsor"),
    ("TT1", "Deliver", "S21", "1 day", "Train-the-trainer – contact centre (CSR and supervisor)", "BPD-01, 02, 03, 08",
     "Agent desktop, moves, cases, supervision and analytics", "—", "City trainers, super-users"),
    ("TT2", "Deliver", "S21", "1 day", "Train-the-trainer – back office (billing, collections, metering, field)", "BPD-04, 05, 06, 07",
     "Inquiries and links to S/4HANA, collections, service orders, regulatory cases", "—", "City trainers, super-users"),
    ("C1", "Deploy", "S24", "3 h", "Cutover rehearsal review and go / no-go for cutover", "All",
     "Rehearsal (mock 3) results, runbook, business cutover tasks", "—", "Steering committee, process owners"),
    ("C2", "Deploy", "S25", "2 h", "Business readiness review and final go / no-go", "All",
     "Training complete, users and roles, support model, decision", "—", "Steering committee"),
    ("C3", "Deploy", "S26", "2 h", "Go-live briefing and hypercare kickoff", "All",
     "Command centre, issue triage, hypercare cadence", "—", "Process owners, super-users, support"),
]
NIDS = [n[0] for n in NEW]

# ------------------------------------------------------------ disposition of the 133
TEAM = "Team ceremony (not a business workshop)"
DROP = "Dropped – out of scope (AMI / Sentryx)"
DELIV = "Delivery activity per Training Plan (not a workshop)"
STATUS = "Weekly status / steering item (not a workshop)"
MAP = {
    "WS-S01-01": "K1", "WS-S01-02": "K1",
    "WS-S02-01": "FD1", "WS-S02-04": "FD1", "WS-S02-07": "FD1", "WS-S06-03": "FD1", "WS-S06-04": "FD1",
    "WS-S02-02": "FD2", "WS-S02-05": "FD2", "WS-S03-01": "FD2", "WS-S03-05": "FD2", "WS-S07-01": "FD2", "WS-S07-03": "FD2", "WS-S08-01": "FD2", "WS-S11-02": "FD2",
    "WS-S02-03": "FD3", "WS-S02-06": "FD3", "WS-S02-08": "FD3", "WS-S02-09": "FD3", "WS-S03-02": "FD3", "WS-S03-06": "FD3", "WS-S03-09": "FD3",
    "WS-S07-02": "FD3", "WS-S08-02": "FD3", "WS-S08-03": "FD3", "WS-S13-02": "FD3",
    "WS-S03-03": "FD4", "WS-S03-07": "FD4", "WS-S03-11": "FD4", "WS-S11-06": "FD4", "WS-S12-03": "FD4",
    "WS-S03-04": "FD5", "WS-S03-08": "FD5", "WS-S03-12": "FD5", "WS-S13-01": "FD5",
    "WS-S03-10": "FD6", "WS-S03-14": "FD6", "WS-S04-01": "FD6", "WS-S04-05": "FD6", "WS-S11-03": "FD6", "WS-S11-05": "FD6", "WS-S04-02": "FD6", "WS-S04-06": "FD6",
    "WS-S04-03": "FD7", "WS-S04-07": "FD7", "WS-S11-04": "FD7", "WS-S11-07": "FD7", "WS-S12-02": "FD7",
    "WS-S11-01": "DM1", "WS-S11-08": "DM1", "WS-S12-01": "DM1", "WS-S12-04": "DM1",
    "WS-S03-13": DROP, "WS-S06-02": DROP,
    "WS-S04-04": "SO1", "WS-S04-08": "SO1", "WS-S04-09": "SO1", "WS-S04-10": "SO1", "WS-S04-11": "SO1",
    "WS-S05-01": "SO1", "WS-S05-02": "SO1", "WS-S05-03": "SO1", "WS-S05-04": "SO1",
    "WS-S05-05": TEAM, "WS-S10-02": TEAM, "WS-S15-03": TEAM, "WS-S21-09": TEAM,
    "WS-S06-06": "PB1", "WS-S07-05": "PB1", "WS-S08-05": "PB1", "WS-S09-02": "PB1",
    "WS-S10-01": "PB2", "WS-S11-10": "PB2",
    "WS-S12-06": "PB3", "WS-S13-04": "PB3",
    "WS-S14-01": "PB4", "WS-S15-01": "PB4",
    "WS-S15-02": "DM2", "WS-S19-05": "DM2",
    "WS-S16-01": "T1", "WS-S17-01": "T2", "WS-S18-05": "T2", "WS-S19-06": "T2",
    "WS-S20-01": "U1",
    "WS-S20-02": "TT1", "WS-S20-03": "TT1", "WS-S20-04": "TT2", "WS-S21-01": "TT2", "WS-S21-02": "TT2", "WS-S21-03": "TT2",
    "WS-S21-08": "C1", "WS-S24-01": "C1", "WS-S24-02": "C1",
    "WS-S25-01": "C2", "WS-S25-02": "C2",
    "WS-S26-01": "C3", "WS-S26-02": "C3",
    "WS-S22-01": STATUS, "WS-S22-05": STATUS, "WS-S23-04": STATUS, "WS-S24-03": STATUS, "WS-S25-03": STATUS,
}
for r in OLD:
    i, typ = r[0], r[3]
    if i in MAP:
        continue
    if typ == "Backlog refinement":
        MAP[i] = TEAM
    elif typ == "UAT preparation":
        MAP[i] = "U1"
    elif typ == "UAT sign-off":
        MAP[i] = "U2"
    elif typ == "Training" and "End-user" in r[4]:
        MAP[i] = DELIV
    elif typ == "Design walkthrough":
        d = r[6] or ""
        MAP[i] = {"SC-E01": "DW1", "SC-E02": "DW1", "SC-E07": "DW1", "SC-I05": "DW1", "SC-E04": "DW1", "SC-C02": "DM1", "SC-C01": "DM1",
                  "SC-I01": "DW2", "SC-I04": "DW2", "SC-I03": "DW2", "SC-I02": "DW2", "SC-I06": "DW2",
                  "SC-X01": "DW3", "SC-W01": "DW3", "SC-F01": "DW3", "SC-E03": "DW2", "SC-E05": "DW1",
                  "SC-X02": "DW2", "SC-X03": "DW1", "SC-X04": "DW2", "SC-R01": "DW2"}.get(d, "DW2")
missing = [r[0] for r in OLD if r[0] not in MAP]
assert not missing, missing
# design walkthroughs already folded into a fit-to-standard session keep that mapping; the dev review picks up the gap
NOTE = {"WS-S02-05": "AMI valve rule removed; deposit and order determination kept", "WS-S03-10": "AMI inquiries removed; meter inquiries by link kept",
        "WS-S03-13": "AMI alerts / implausible reads are S/4HANA back office or AMI scope", "WS-S06-02": "Sentryx removed from scope",
        "WS-S11-03": "Meter-reading reasons are S/4HANA customising", "WS-S11-05": "Standard service-order integration (SAP-delivered)",
        "WS-S11-04": "Standard APIs – no custom build", "WS-S12-02": "Standard APIs – no custom build"}

disp = Counter("Merged" if MAP[r[0]] in NIDS else MAP[r[0]] for r in OLD)
per_new = OrderedDict((n, [r[0] for r in OLD if MAP[r[0]] == n]) for n in NIDS)
HRS = {"3 h": 3, "2 h": 2, "½ day": 4, "1 day": 7}
sessions = sum(2 if n[0] == "DM2" else 1 for n in NEW)
hours = sum(HRS[n[3]] * (2 if n[0] == "DM2" else 1) for n in NEW)

# ------------------------------------------------------------ document
D = BrandedDoc("Utility Client  |  SCv2 Compressed Workshop Plan", f"v1.2  |  {DATE}")
D.title("Service Cloud V2 – Compressed Workshop Plan", f"From {len(OLD)} workshops to {len(NEW)} business workshops for the Service Cloud V2 scope",
        "Utility Client – S/4HANA Migration Project, Service Cloud V2 scope")
D.h("1. Summary", 1)
D.body(f"The current workshop materials hold {len(OLD)} sessions planned under a SAFe programme with AMI in scope and 20 developments. "
       f"For the agreed scope – Service Cloud V2 only, standard first, twelve remaining developments and an agile build with four business playbacks – "
       f"{len(NEW)} business workshops ({sessions} sessions, about {hours} hours per core attendee group in total) cover every decision and sign-off.")
D.table([f"What happened to the {len(OLD)}", "Count"], [
    ["Merged into one of the compressed workshops", disp["Merged"]],
    [TEAM, disp[TEAM]], [STATUS, disp[STATUS]], [DELIV, disp[DELIV]], [DROP, disp[DROP]], ["Total", len(OLD)]], [5.0, 2.0], size=8)
D.h("How the compression works", 2)
for lead, t in [
    ("Fit-to-standard and design in one session per process area. ", "Most processes are standard, so each session demos the system and records decisions in the same sitting (7 sessions instead of 14 fit-to-standard and 16 design)."),
    ("Development reviews only for real gaps. ", "Three reviews accept the FDD / TDD for D1–D9 and G10–G12 instead of 22 walkthroughs of the old SC-xxx register."),
    ("One design sign-off day. ", "Eight BPD playbacks and the solution-design walkthrough become one day with a slot per BPD before the Design gate."),
    ("Playbacks replace sprint reviews and PI events. ", "Four playbacks (PB1–PB4) replace eight sprint reviews, two system demos and four PI planning events; sprint planning and backlog refinement stay inside the team with the product owners."),
    ("Consolidated test, training and deploy sessions. ", "UAT preparation and sign-off per BPD become one session each with slots; six train-the-trainer sessions become two; cutover decisions become three meetings."),
    ("AMI and Sentryx content removed. ", "AMI alerts, implausible reads and Sentryx determination are out of scope; meter inquiries remain by link to S/4HANA.")]:
    D.bullet(t, lead)

D.h("2. Compressed programme", 1)
for ph in ["Discover", "Design", "Deliver", "Deploy"]:
    D.h(ph, 2)
    D.table(["ID", "Sprint", "Length", "Workshop", "BPDs", "Developments"],
            [[n[0], n[2], n[3], n[4], n[5], n[7]] for n in NEW if n[1] == ph], [0.45, 0.65, 0.55, 3.35, 1.05, 0.95], size=7.4)

D.h("3. Workshop details", 1)
for n in NEW:
    D.h(f"{n[0]} – {n[4]}", 3)
    D.table(["Item", "Detail"], [["When / length", f"Sprint {n[2]} – {n[3]}"], ["Covers and decides", n[6]], ["Developments", n[7]],
                                 ["Client attendees", n[8]], ["Replaces", ", ".join(per_new[n[0]]) or "—"]], [1.4, 5.6], size=7.4)

D.h("4. Calendar by sprint", 1)
cal = OrderedDict()
for n in NEW:
    for s in n[2].replace("–", ",").replace(" ", "").split(","):
        cal.setdefault(int(s[1:]), []).append(n[0])
D.table(["Sprint", "Weeks", "Workshops"], [[f"S{k}", f"W{2 * k}–W{2 * k + 1}", ", ".join(v)] for k, v in sorted(cal.items())], [0.8, 1.2, 5.0], size=8)

D.h("5. What is not a business workshop any more", 1)
D.table(["Old sessions", "Now"], [
    ["Backlog refinement (7), PI planning (4)", "Sprint planning and refinement inside the build team; product owners attend; scope changes through change control"],
    ["Parallel-run kickoff and reviews (5)", "Weekly status item in the steering / cutover meeting, if a parallel run is kept"],
    ["End-user training sessions (6)", "Delivered by City trainers per the Training Plan after train-the-trainer"],
    ["AMI alerts / implausible reads / meter tests, Sentryx walkthrough (2)", "Out of the Service Cloud V2 scope"]], [2.6, 4.4], size=7.6)
D.h("6. Assumptions", 1)
for t in ["Process owners take pre-reads (questionnaires, demo recordings) before each session so time is spent on decisions.",
          "Detailed configuration questions are answered offline through the open-points log, not in extra workshops.",
          "Sprint numbers follow the v1.1 plan (2-week sprints, S2 = W4–W5, go-live in Sprint 26); dates move with the plan.",
          "If D8 is not needed (Zoom delivers an adapter), DW2 is shorter; optional items deferred at DW3 need no further sessions."]:
    D.bullet(t)
p = os.path.join(OUTDIR, "Utility_Client_SCv2_Compressed_Workshop_Plan_v1.2.docx")
D.save(p); CA.alias_docx(p)

T = lambda s: CA._sub(s) if isinstance(s, str) else s
xp = os.path.join(OUTDIR, "Utility_Client_SCv2_Compressed_Workshop_Plan_v1.2.xlsx")
xlsx(xp, [
    ("Compressed plan", ["ID", "Phase", "Sprint", "Length", "Workshop", "BPDs", "Covers and decides", "Developments", "Client attendees", "Replaces (old IDs)", "# old"],
     [[*n, ", ".join(per_new[n[0]]), len(per_new[n[0]])] for n in NEW]),
    ("Old to new mapping", ["Old ID", "Old sprint", "Type", "Old workshop", "BPD", "Processes / development", "New", "Note"],
     [[r[0], r[1], r[3], T(r[4]), r[5], r[6], MAP[r[0]], NOTE.get(r[0], "")] for r in OLD]),
])
print(p); print(xp); print(len(NEW), "workshops,", sessions, "sessions,", hours, "h;", dict(disp))
