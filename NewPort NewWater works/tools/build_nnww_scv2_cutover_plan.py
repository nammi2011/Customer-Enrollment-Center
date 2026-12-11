# -*- coding: utf-8 -*-
"""NNWW - Cutover Plan (v1.2) for the SAP Service Cloud V2 go-live on the S/4HANA conversion weekend, plus an Excel
cutover runbook with task dates calculated from the go-live date.

Sources: Data Migration Design (cutover timeline, load sequence, reconciliation, mocks), Conversion Technical Design
(run sheet), Deploy increment plan (go / no-go, rollback), interface / extension TDDs (partner switch-over),
Security & Roles Design, Training Plan, Test Strategy. Values in [brackets] are confirmed in mock 3.

Day offsets are relative to go-live Monday (day 0): cutover weekend = Fri -3, Sat -2, Sun -1.

Usage: python build_nnww_scv2_cutover_plan.py
"""
import os, sys, collections
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_alignment as _AL; _AL.hook_saves(legacy_data=True)  # planning data per earlier work item; SC IDs → master list D1–D9, G10–G12 in every saved file
DATE, DATE11, DATE12 = "26 September 2026", "9 December 2026", "10 December 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SP = load("build_nnww_scv2_sprint_plan.py", "# ------------------------------------------------------------------ figures")
DM = load("build_nnww_scv2_data_migration_design.py", "\n# ================================================================== document")
GD = load("build_nnww_scv2_data_migration_step_guide.py", "# ---------------------------------------------------------------- document")
BrandedDoc, SC = SP["BrandedDoc"], SP["SC"]
OUT = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Cutover_Plan_v1.3.docx")
OUT_X = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Cutover_Runbook_v1.3.xlsx")
FIG = os.path.join(SC, "figures_scv2", "fig_cutover_timeline.png")

# ------------------------------------------------------------------ runbook
# (id, phase, day offset, time, task, system, owner, duration, predecessor, verification)
PH = ["Preparation", "Freeze", "Final preparation", "Cutover weekend", "Go-live", "Stabilisation"]
T = []


def t(phase, day, time, task, system, owner, dur, pred, check, gs=""):
    T.append(dict(id=f"C{len(T) + 1:03d}", phase=phase, day=day, time=time, task=task, system=system, owner=owner, dur=dur, pred=pred, check=check, gs=gs))
    return T[-1]["id"]


# preparation (T-8 weeks … T-2 weeks)
a1 = t("Preparation", -56, "—", "Cutover plan v1.2 approved; roles and contact list confirmed", "—", "Cutover manager", "—", "—", "Signed by steering")
a2 = t("Preparation", -49, "—", "Production tenants ready: SCv2 PRD, Integration Suite PRD, API Management PRD, Cloud Connector PRD", "SCv2 / BTP", "Integration lead", "[x] d", a1, "Tenant checklist complete")
a3 = t("Preparation", -42, "—", "Security material, OAuth clients and certificates created per production system", "Integration Suite", "Integration lead", "[x] d", a2, "Connectivity tests green")
am = t("Preparation", -42, "—", "Migration users and staging ready: ZMIG_EXTRACT (CRM), ZMIG_LOAD (S/4), SCv2 business role ZMIG_DATA_IMPORT with service sap.crm.service.dataImpexService; staging schema MIG_SC; SFTP", "CRM / S/4 / SCv2 / staging", "Data migration lead", "[x] d", a2, "Log-on per user; SFTP test file", gs="A2, A3")
ao = t("Preparation", -38, "—", "Enable ID mapping; import org units and employees into PRD (Data Import, simulation first)", "SCv2", "SCv2 functional lead", "[x] h", am, "Org tree and employee assignments checked", gs="C1–C3")
a4 = t("Preparation", -35, "—", "Business users and roles provisioned in PRD (IAS federation with City Entra ID)", "SCv2 / IAS", "NNWW IT + integrator", "[x] d", ao, "Test log-on per role", gs="C4")
a5 = t("Preparation", -28, "—", "Mock 3 dress rehearsal; timings recorded; cutover go / no-go checkpoint CP1 (M7)", "All", "Data migration lead", "[x] d", a3, "Within cutover window; reconciliation 100 %", gs="All – Run Sheet copy 'Mock 3'")
a6 = t("Preparation", -28, "—", "Bulk interaction history extracted (ZSC_MIG_IR_EXTRACT, 24 months → cut-off D1), loaded to staging and transformed (rules T01–T11); import only after BPs exist in PRD – decision C-D1", "CRM / staging", "Data migration lead", "[x] h", a5, "MIG_IR_RAW = MIG_IR_TGT + MIG_IR_ERR", gs="D1, D2, D4, D5")
ar = t("Preparation", -21, "—", "Rejects from the bulk transformation decided (mainly 'BP not in SCv2'): link to another BP or archive only", "Staging", "NNWW Customer Service", "[x] d", a6, "Every MIG_IR_ERR row has a decision", gs="D6")
a7 = t("Preparation", -21, "—", "Partner go-live windows confirmed: contact centre, SEW, IVR, Sentryx, Clevest, Datamatx, MUNIS, PromisePay, HRSD", "Partners", "Integration lead", "—", a5, "Written confirmations")
a8 = t("Preparation", -21, "—", "Customer and staff communications approved (go-live notice, portal banner, IVR message)", "—", "NNWW Communications", "—", a1, "Approved texts")
a9 = t("Preparation", -14, "—", "End-user training ≥ [95] % complete; floor-support roster published", "—", "Change lead", "—", "—", "Training Tracker")
# freeze (T-2 weeks … T-1 week)
f1 = t("Freeze", -14, "18:00", "Configuration and transport freeze (SCv2, Integration Suite, S/4 customising) – emergency changes via CAB only", "All", "Release manager", "—", a5, "Freeze notice sent")
f2 = t("Freeze", -10, "—", "Production transports imported and verified: SCv2 tenant transport, TMS (iFlows, API proxies), CTS (S/4 objects)", "All", "Release manager", "[x] d", f1, "Transport log; smoke test in PRD")
f3 = t("Freeze", -10, "—", "Custom logic (SC-X04) re-keyed in PRD and four-eyes checked; custom services and extension fields published", "SCv2", "SCv2 functional lead", "[x] h", f2, "Re-key checklist signed")
f4 = t("Freeze", -9, "—", "Code lists, value mappings, service catalogs and case types verified in PRD; migration extension fields, note type ZMIG and link type ZLFC present", "SCv2 / Integration Suite", "SCv2 functional lead", "[x] h", f2, "Checklist; download one import template to confirm the fields", gs="A4, A6, C5")
f4b = t("Freeze", -9, "—", "Integration settings verified in PRD: Communication System Determination has no active rules (single S/4HANA system U03 – an active rule with no or wrong systems silently stops outbound messages); Standard Events: only the event types agreed for NNWW enabled, 'Send Events to External Systems' copy points to the production iFlow, Event Hub off; External Link hosts point to production S/4HANA (not test) and one link per object opens the right record with single sign-on", "SCv2", "Integration lead", "1 h", f2, "Screenshots of the three screens filed; Integration Guide v1.13 sections 4.10, 4.12A, 4.14 and 15")
f5 = t("Freeze", -7, "—", "Final go / no-go checkpoint CP2 (steering): readiness, parallel run, training, partners", "—", "Steering committee", "1 h", f4, "Decision minutes")
f6 = t("Freeze", -7, "—", "Open CRM activities closed or flagged for migration as open cases (M10)", "CRM 7.0", "NNWW supervisors", "[x] d", f5, "Open-item report", gs="D3")
# final preparation (T-1 week)
p1 = t("Final preparation", -5, "—", "Final cleansing-check runs (addresses, locks, technical master data, Z-fields); zero open mandatory findings", "S/4", "Data migration lead", "[x] h", f6, "ZSC_MIG_CHK_* reports clean", gs="B0.1–B0.6")
p2 = t("Final preparation", -4, "—", "Command centre set up; bridge line and status reporting schedule published", "—", "Cutover manager", "—", f5, "Bridge tested")
p3 = t("Final preparation", -4, "17:00", "CRM master-data freeze: no new customers / moves in CRM from this point (urgent requests logged manually)", "CRM 7.0", "NNWW Customer Service", "—", f6, "Freeze notice to agents")
# cutover weekend
w1 = t("Cutover weekend", -3, "18:00", "Cutover start; CRM set to read-only; SEW portal and IVR self-service in maintenance mode", "CRM / SEW / IVR", "Cutover manager", "0.5 h", p3, "Read-only confirmed; maintenance pages live")
w2 = t("Cutover weekend", -3, "18:30", "S/4HANA conversion completed and handed over by the S/4 programme (dependency)", "S/4", "S/4 programme", "[x] h", w1, "S/4 go-live confirmation")
w3 = t("Cutover weekend", -2, "06:00", "Code lists / value mappings verified against S/4 PRD", "Integration Suite", "Integration lead", "0.5 h", w2, "Report ISU_C4C_V2_CODE_LIST_MAPPING", gs="A6")
for obj, dur, g in (("Contract accounts (M03) – DRFOUT, model ZSC_INIT_CA", "[x] h", "B1"), ("Premises and connection objects (M04) – ISU_C4C_V2_TECH_OBJECTS_REPL", "[x] h", "B2"),
                    ("Points of delivery (M05) – same report, after premises", "[x] h", "B3"), ("Business partners and relationships (M01, M02, M13) – DRFOUT, model ZSC_INIT_BP", "[x] h", "B4"), ("Products (M06)", "[x] h", "B5")):
    w3 = t("Cutover weekend", -2, "—", f"Initial load: {obj}", "S/4 → SCv2", "Data migration lead", dur, w3, "No failed messages in Integration Suite / SCv2 monitoring; counts match", gs=g)
w4 = t("Cutover weekend", -2, "—", "ZSC_MIG_RECON and External ID Mapping export; load MIG_IDMAP; activate deltas (FQEVENTS 1031, SWE2, DRF)", "S/4 / SCv2", "Data migration lead", "[x] h", w3, "100 % ID mapping; delta test per object type", gs="B6, B7")
w5 = t("Cutover weekend", -2, "—", "Interaction history import: bulk (24 months → D1, already transformed) and delta extract (D1 → freeze, P_DELTA) – phone calls → tasks → e-mails → notes (Initial Load switch on; one file per month; parallel tasks)", "Staging → SCv2", "Data migration lead", "[x] h", w4, "Each import task Completed; error rows re-imported", gs="D7–D10, D13")
w5 = t("Cutover weekend", -2, "—", "Open CRM follow-ups imported as open cases (M10) with notes; attachment links to the archive (link type ZLFC)", "Staging → SCv2", "Data migration lead", "[x] h", w5, "Open-case count = agreed list; archive link opens", gs="D11, D12")
w5 = t("Cutover weekend", -2, "—", "Live check of S/4 transactional data in SCv2 on 10 customers: contracts, balances, meter reads, locks, test service order", "SCv2 / S/4", "Test lead + NNWW key users", "[x] h", w5, "Matches S/4 (EC60, FPL9, EL31)", gs="E1–E6")
w5 = t("Cutover weekend", -2, "—", "External ID Mapping reconciliation per entity (accounts, individual customers, contacts, contract accounts, premises, points of delivery): export from SCv2 Integration › External ID Mapping and compare with ZSC_MIG_RECON / MIG_IDMAP – no unmapped S/4 IDs, no duplicates, no orphans; migrated interactions and open cases on mapped customers; fix and reprocess, log manual changes", "SCv2 / S/4 / staging", "Data migration lead", "[x] h", w5, "100 % mapped; 0 duplicates; 0 orphans; fix log signed", gs="R3a")
w6 = t("Cutover weekend", -2, "20:00", "Checkpoint CP3: technical reconciliation complete", "—", "Cutover manager", "0.5 h", w5, "Reconciliation report signed by data migration lead", gs="R1–R4")
w7 = t("Cutover weekend", -1, "08:00", "Integration switch-over and connectivity tests (see partner switch-over table)", "Integration Suite / partners", "Integration lead", "[x] h", w6, "Test message per interface")
w8 = t("Cutover weekend", -1, "10:00", "Smoke tests: 25 E2E scenario checkpoints in PRD with test customers (no customer impact)", "All", "Test lead", "[x] h", w7, "Smoke-test checklist passed")
w9 = t("Cutover weekend", -1, "13:00", "Business verification: 50 customers compared CRM vs. SCv2 (history, balances, premises)", "SCv2", "NNWW data owner", "[x] h", w8, "Signed verification", gs="R5")
w10 = t("Cutover weekend", -1, "16:00", "Checkpoint CP4: go-live decision (point of no return)", "—", "Steering committee", "0.5 h", w9, "Go-live decision minutes")
w11 = t("Cutover weekend", -1, "17:00", "Switch channels: CTI routing to SCv2, shared-mailbox forwarding, SEW / IVR out of maintenance", "Contact centre / M365 / SEW / IVR", "Integration lead + City IT", "1 h", w10, "Test call, test e-mail, portal request")
w12 = t("Cutover weekend", -1, "18:00", "Go-live communications: staff message, customer notice, portal banner updated", "—", "NNWW Communications", "0.5 h", w11, "Messages sent")
# go-live
g1 = t("Go-live", 0, "07:00", "Command centre open; floor walkers (validators, super-users) in place", "—", "Cutover manager", "—", w12, "Roster attendance")
g2 = t("Go-live", 0, "08:00", "Go-live (M8): agents work in SCv2; hypercare desk live", "SCv2", "NNWW Customer Service", "—", g1, "First calls handled in SCv2")
g3 = t("Go-live", 0, "12:00", "Status call 1: incidents, integration monitoring, queues", "—", "Cutover manager", "0.5 h", g2, "Status report")
g4 = t("Go-live", 0, "17:00", "End-of-day review; overnight monitoring handover", "—", "Cutover manager", "0.5 h", g3, "Daily report")
# stabilisation
s1 = t("Stabilisation", 1, "—", "Daily hypercare stand-up and status report (first [4] weeks)", "—", "Hypercare lead", "—", g4, "Daily report")
s1b = t("Stabilisation", 1, "—", "Migration evidence filed: import task logs and error files (SCv2 keeps them about one month), recon reports, sign-offs; Run Sheet closed", "SCv2 / staging", "Data migration lead", "[x] h", g4, "Evidence folder complete", gs="R6")
s1c = t("Stabilisation", 1, "—", "External ID Mapping in hypercare: repair procedure handed to integration support (correct the external ID or merge the duplicate, then reprocess the message); edit rights on External ID Mapping limited to integration administrators; duplicate / unmapped check repeated weekly for the first [4] weeks", "SCv2", "Hypercare lead + integration lead", "[x] h", g4, "Procedure in the support runbook; weekly check results in the daily report", gs="R3a")
s2 = t("Stabilisation", 5, "—", "First billing / dunning / payment runs after go-live checked end to end", "S/4 / SCv2", "Billing and collections leads", "—", g2, "Run results reviewed")
s3 = t("Stabilisation", 28, "—", "Refresher training based on top issues", "—", "Change lead", "—", s1, "Attendance")
s4 = t("Stabilisation", 60, "—", "CRM read-only period ends; archive extract (M17, M12) completed; CRM decommission approved (M9)", "CRM 7.0", "NNWW IT + integrator", "[x] d", s1, "Archive reconciled; decommission sign-off; staging data deleted (≤90 days)", gs="D12")

CHECKPOINTS = [
    ("CP1", "T-4 weeks (mock 3)", "Mock 3 within cutover window; reconciliation 100 %; parallel run on track", "Steering committee"),
    ("CP2", "T-1 week", "UAT sign-offs; no open P1 / P2; training ≥ [95] %; partners confirmed; transports in PRD", "Steering committee"),
    ("CP3", "Sat 20:00", "All initial loads and history imports reconciled; External ID Mapping 100 % with no duplicates or orphans (R3a); deltas active", "Cutover manager"),
    ("CP4", "Sun 16:00", "Smoke tests passed; business verification signed; channels ready – point of no return", "Steering committee"),
]
FREEZE = [
    ("Configuration / transport freeze", "T-14 18:00", "Go-live + [2] weeks", "Emergency changes via CAB with cutover manager approval"),
    ("CRM master-data freeze", "T-4 17:00", "Go-live", "Urgent requests logged on paper / spreadsheet and keyed in SCv2 after go-live"),
    ("CRM read-only", "Fri 18:00 (T-3)", "T+60", "Reference only; archive extract before decommission"),
    ("SEW portal / IVR self-service maintenance", "Fri 18:00", "Sun 17:00", "Maintenance pages; outage message on IVR"),
    ("Partner change freeze", "T-7", "Go-live + [1] week", "Partners confirm no releases in the window"),
]
SWITCH = [
    ("Contact centre / CTI (SC-I01)", "Route calls to SCv2 live-activity widget", "Sun 17:00", "Contact-centre vendor", "Test call with screen-pop", "Route back to CRM desktop"),
    ("E-mail (shared mailboxes)", "Forward shared mailboxes to SCv2 e-mail channel", "Sun 17:00", "City IT", "Test e-mail creates case", "Remove forwarding"),
    ("SEW portal (SC-I06, SC-F01)", "Switch SEW endpoints to API Management PRD; end maintenance", "Sun 17:00", "SEW", "Test portal request", "Keep maintenance mode"),
    ("IVR self-service (SC-I02)", "Switch IVR to API Management PRD", "Sun 17:00", "IVR vendor", "Test balance call", "IVR transfers to agent"),
    ("Sentryx AMI", "Confirm S/4 AMI services and usage mashup in PRD", "Sun 08:00", "Mueller / Sentryx", "Ping and usage test", "Manual valve orders"),
    ("Clevest (via PM orders)", "Confirm PM order flow with S/4 PRD; service-order integration (SC-I03) active", "Sun 08:00", "Clevest admin", "Test order round trip", "Orders created in S/4 directly"),
    ("Datamatx / letters (SC-X01)", "Correspondence print output to Datamatx PRD", "Sun 08:00", "Integration lead", "Test letter file", "Hold print run"),
    ("MUNIS, PromisePay, HRSD", "Confirm existing S/4 interfaces after conversion", "Sun 08:00", "S/4 programme", "Interface test messages", "S/4 programme rollback"),
]
COMMS = [
    ("Steering committee", "Checkpoints CP1–CP4; exceptions", "Meeting / call", "At checkpoints"),
    ("Command centre", "Status every [2] h during the weekend", "Bridge line", "Fri 18:00 – Mon 18:00"),
    ("Agents and supervisors", "Freeze, go-live readiness, what changes Monday", "E-mail, team huddles", "T-7, T-3, T-0"),
    ("Customers", "Portal / IVR maintenance, new experience", "Portal banner, IVR message, website", "T-7, Fri, Mon"),
    ("Partners", "Windows, switch-over times, contacts", "E-mail, bridge line", "T-21, T-7, weekend"),
]
ROLLBACK = [
    ("Decision", "Rollback only before CP4 (point of no return); after CP4 issues are fixed forward in hypercare"),
    ("Trigger", "CP3 or CP4 criteria not met and cannot be fixed within [x] h of the window"),
    ("Steps", "Keep CTI, e-mail and SEW / IVR on CRM / maintenance; restore CRM read-write; reset SCv2 PRD data (initial load repeated at next attempt)"),
    ("S/4 alignment", "SCv2 rollback aligned with the S/4 programme's conversion rollback and latest point of return"),
    ("Communication", "Staff and customers informed by NNWW Communications with pre-approved texts"),
]
ROLES_C = [("Cutover manager", "Integrator", "Runs the plan, chairs command centre, calls checkpoints"), ("Steering committee", "NNWW executives + integrator partner", "Go / no-go at CP1, CP2, CP4; rollback decision"),
           ("Data migration lead", "Integrator", "Loads, reconciliation, CP3"), ("Integration lead", "Integrator", "Transports, connectivity, partner switch-over"),
           ("Test lead", "Integrator", "Smoke tests"), ("NNWW data owner", "NNWW", "Business verification (50 customers)"), ("NNWW IT / City IT", "NNWW", "Identity, e-mail, network, CRM read-only"),
           ("NNWW Customer Service", "NNWW", "Freeze discipline, floor support, go-live operations"), ("Hypercare lead", "Integrator", "From Monday: incidents, monitoring, daily report")]
RISKS = [("S/4 conversion weekend moves or overruns", "Joint plan with S/4 programme; SCv2 steps start only after S/4 hand-over (" + [x["id"] for x in T if "S/4HANA conversion completed" in x["task"]][0] + ")"),
         ("Initial loads exceed the window", "Timings from mock 3; chunked loads; bulk history before the weekend if decision C-D1 allows"),
         ("Partner switch-over fails", "Tested in mock 3; fallback per interface (switch-over table)"),
         ("Data discrepancies found in business verification", "Fix-forward list agreed at CP4; critical ones block go-live"),
         ("Freeze breaches (config / CRM data)", "CAB control; freeze notices; urgent requests logged for later entry")]

# ------------------------------------------------------------------ figure
BP_ = [(-56, 0), (-14, 12), (-3, 26), (0, 38), (1, 41), (60, 54)]


def X(d):
    for (d0, x0), (d1, x1) in zip(BP_, BP_[1:]):
        if d <= d1:
            return x0 + (d - d0) * (x1 - x0) / (d1 - d0)
    return BP_[-1][1]


fig, ax = plt.subplots(figsize=(13, 3.6), dpi=170)
bars = [("Preparation", -56, -14, "#2F5F8F"), ("Freeze", -14, -5, "#C07A12"), ("Final prep.", -5, -3, "#8E44AD"), ("Cutover weekend", -3, 0, "#0F5132"),
        ("Go-live", 0, 1, "#1B8A4C"), ("Stabilisation / hypercare", 1, 60, "#6B716D")]
for i, (n, a, b, c) in enumerate(bars):
    ax.barh(0, X(b) - X(a), left=X(a), color=c, height=0.5)
    ax.text((X(a) + X(b)) / 2, -0.45 if i % 2 == 0 else 0.45, n, ha="center", va="center", fontsize=8.5, color=c, fontweight="bold")
for cp, d in (("CP1", -28), ("CP2", -7), ("CP3 Sat", -2), ("CP4 Sun", -1)):
    ax.plot([X(d), X(d)], [-0.25, 0.25], color="#1C1F1D", lw=1.2)
    ax.text(X(d), 0.75, cp, ha="center", fontsize=8, color="#1C1F1D")
ax.set_ylim(-0.8, 0.95); ax.set_yticks([])
ticks = [(-56, "T-56"), (-28, "T-28"), (-14, "T-14"), (-7, "T-7"), (-3, "Fri"), (-2, "Sat"), (-1, "Sun"), (0, "Mon\ngo-live"), (14, "T+14"), (60, "T+60")]
ax.set_xticks([X(d) for d, _ in ticks]); ax.set_xticklabels([l for _, l in ticks], fontsize=8)
ax.set_xlim(-0.5, 54.5)
for sp in ("top", "right", "left"):
    ax.spines[sp].set_visible(False)
ax.set_title("Cutover timeline (days relative to go-live Monday; scale expanded around the weekend) and checkpoints", fontsize=10.5, fontweight="bold", loc="left")
fig.savefig(FIG, bbox_inches="tight", facecolor="white"); plt.close(fig)


def dlabel(d):
    return {-3: "Fri", -2: "Sat", -1: "Sun", 0: "Mon (go-live)"}.get(d, f"T{d:+d}")


# ------------------------------------------------------------------ document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Cutover Plan", f"v1.3  |  11 December 2026")
D.title("Cutover Plan – SAP Service Cloud V2 Go-Live", "Timeline, runbook, checkpoints, switch-over, communications and rollback",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Version", "Description", "Date", "Author"], [["1.0", "Cutover plan aligned with Data Migration Design, Conversion TDD and Deploy plan", DATE, "Nammiai"],
                                                      ["1.1", "Migration steps from the Data Migration Step-by-Step Guide v1.0 and Run Sheet v1.0: guide step IDs on every migration task; migration users, org / employee import, bulk transformation and reject decisions, split weekend loads (B1–B7), history / open-case imports, live S/4 checks, evidence filing; section 5 rewritten", DATE11, "Nammiai"],
                                                      ["1.2", "External ID Mapping reconciliation per entity on the cutover weekend (guide step R3a, part of CP3) and in hypercare (repair procedure, restricted edit rights, weekly duplicate check); references to Data Migration Step-by-Step Guide and Run Sheet v1.1; freeze task to verify Communication System Determination (no active rules) and Standard Events (agreed events only, Event Hub off) and External Link hosts (production S/4) in PRD", DATE12, "Nammiai"],
                                                      ["1.3", "Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)", "11 December 2026", "Nammiai"],
                                                      ["1.4", "[Timings from mock 3]", "[Date]", "[Author]"]], [0.8, 3.6, 1.3, 1.3], size=8)
D.h("1. Purpose and Strategy", 1)
D.body("This plan moves NNWW's front office from CRM 7.0 to SAP Service Cloud V2 on the S/4HANA conversion weekend. It lists every task from eight weeks before go-live to CRM decommission, with owners, predecessors, checks and the go / no-go checkpoints, and is the basis for mock 3 (dress rehearsal) and the production cutover.")
D.table(["Item", "Approach"], [
    ["Strategy", "Big-bang go-live of SCv2 on the S/4HANA conversion weekend; all users and channels switch together"],
    ["Window", "Friday 18:00 (CRM read-only) to Monday 08:00 (go-live); point of no return at CP4 on Sunday 16:00"],
    ["Data", "Initial load from S/4 (CA → premises / PoDs → BPs → products), ID mapping, deltas; 24-month interaction history and open cases"],
    ["Fallback", "CRM 7.0 read-only for 60 days as reference; rollback only before CP4"],
    ["Rehearsal", "Mock 3 at T-4 weeks with production-like volumes and this runbook; timings replace the [x] values"],
    ["Runbook", f"{len(T)} tasks in {len(PH)} phases (Excel runbook with dates from the go-live date)"],
], [1.4, 5.6], size=8)
D.figure(FIG, "Figure 1 – Cutover timeline and checkpoints", width=7.0)

D.h("2. Checkpoints and Go / No-Go", 1)
D.table(["Checkpoint", "When", "Criteria", "Decision by"], [list(c) for c in CHECKPOINTS], [0.8, 1.1, 3.8, 1.3], size=7.8)
D.table(["Go / no-go criterion (CP2)", "Owner", "Status"], [["UAT sign-offs for all 8 BPDs (M6)", "BPD approvers", "[ ]"], ["Mock 3 within window; reconciliation 100 %", "Data migration lead", "[ ]"],
                                                           ["No open P1 / P2; parallel run clean for [4] weeks", "Test lead", "[ ]"], ["Training ≥ [95] %; floor support rostered", "Change lead", "[ ]"],
                                                           ["Partners confirmed for the window", "Integration lead", "[ ]"], ["Rollback plan approved; support model ready", "Steering committee", "[ ]"]], [3.8, 2.0, 1.2], size=7.8)

D.h("3. Freeze Periods", 1)
D.table(["Freeze", "From", "Until", "Rule"], [list(f) for f in FREEZE], [2.0, 1.2, 1.3, 2.5], size=7.8)

D.h("4. Cutover Runbook", 1)
D.body("Day offsets are relative to go-live Monday; weekend tasks show the day and time. Durations in [brackets] come from mock 3. The Excel runbook holds the same tasks with calculated dates, status and actual times.")
for ph in PH:
    D.h(f"4.{PH.index(ph) + 1} {ph}", 2)
    D.table(["ID", "When", "Task", "System", "Owner", "Dur.", "After", "Check"], [[x["id"], dlabel(x["day"]) + ("" if x["time"] == "—" else " " + x["time"]), x["task"], x["system"], x["owner"], x["dur"], x["pred"], x["check"]]
                                                                              for x in T if x["phase"] == ph], [0.45, 0.75, 2.2, 0.8, 0.9, 0.4, 0.45, 1.05], size=6.8)

D.h("5. Data Migration in the Cutover", 1)
D.body("Each migration task in the runbook carries the step ID from the Data Migration Step-by-Step Guide v1.1 (parts A–F), where the transactions, settings and checks are described. The data migration lead tracks the detail in the Data Migration Run Sheet v1.1 (one copy per mock and one for go-live) and reports progress at each checkpoint from its Summary sheet.")
D.table(["Guide part", "What", "When in the cutover"], [
    ["A Preparation", "Migration users, staging, extension fields, integration, code lists, mapping tables", "T-8 to T-2 weeks; code lists re-checked Saturday 06:00"],
    ["B S/4 master data", "Cleansing checks, then replication CA → premises → PoDs → BPs → products; ID mapping; deltas", "Cleansing T-5 days; loads Saturday; deltas on before history import"],
    ["C SCv2 master data", "ID mapping, org units, employees, users, catalogs", "T-6 to T-5 weeks in PRD; catalogs verified T-9 days"],
    ["D CRM transactional data", "Extract, transform, reject decisions; import calls, tasks, e-mails, notes, open cases; archive links; delta", "Bulk transform T-4 weeks; imports Saturday after B7"],
    ["E S/4 transactional data", "Nothing loaded – live check of contracts, balances, reads, locks, service orders", "Saturday after the imports"],
    ["F Reconciliation", "Counts, field sample, integrity, messages (R1–R4); business validation (R5); evidence (R6)", "CP3 Saturday 20:00; R5 Sunday 13:00; R6 Monday + 1"],
], [1.4, 3.5, 2.1], size=7.6)
D.h("Migration tasks in the runbook", 2)
D.table(["Task", "When", "Guide step", "Activity", "Owner"], [[x["id"], dlabel(x["day"]) + ("" if x["time"] == "—" else " " + x["time"]), x["gs"], x["task"], x["owner"]] for x in T if x["gs"]],
        [0.5, 0.9, 0.9, 3.5, 1.2], size=7.0)
D.h("Reconciliation targets", 2)
D.table(["Step", "Check", "Method", "Target"], [list(r) for r in GD["RECON"]], [0.4, 1.3, 3.7, 1.6], size=7.4)
D.body("Decision C-D1 (open, from the Conversion Technical Design): the bulk history import needs the business partners in SCv2 PRD. Option A – replicate BPs to PRD about T-5 weeks with deltas active and import the bulk history at T-4 weeks (the guide's preferred timing: shorter weekend). Option B – import bulk and delta history on the weekend (current plan, task " + [x["id"] for x in T if x["gs"] == "D7–D10, D13"][0] + "; mock 3 must prove it fits the window).", bold_lead="Note:")

D.h("6. Technical Cutover", 1)
for x in ["Production tenants and connectivity: SCv2, Integration Suite (Cloud Integration, API Management), Cloud Connector, IAS (C002–C004)",
          "Transports: SCv2 tenant transport, SAP Cloud Transport Management (iFlows, API proxies, value mappings), CTS for S/4 (BRFplus, BAdIs, proxies, forms)",
          "Items that are not transported and must be set up manually in PRD: custom logic (SC-X04), security material, OAuth clients, API keys, communication users",
          "Background jobs in S/4: delta replication, correspondence print run, event outbox (SC-I04), cleansing checks switched off after go-live",
          "Monitoring: Integration Suite alerts, API analytics and application logs active before CP4"]:
    D.bullet(x)

D.h("7. Integration and Partner Switch-Over", 1)
D.table(["Interface", "Action", "When", "Owner", "Verification", "Fallback"], [list(s) for s in SWITCH], [1.4, 1.9, 0.6, 1.0, 1.0, 1.1], size=7.2)

D.h("8. Business Cutover", 1)
for x in ["Open CRM activities closed; remaining open items migrated as SCv2 cases (M10)",
          "CRM master-data freeze from Thursday 17:00; urgent requests logged and keyed in SCv2 on Monday",
          "Floor walkers (validators, super-users) on the floor from Monday 07:00; hypercare desk and escalation path published",
          "First business runs after go-live (billing, dunning, payment runs) checked end to end in week 1",
          "Supervisors monitor queues and SLAs hourly on day 1"]:
    D.bullet(x)

D.h("9. Communications", 1)
D.table(["Audience", "Content", "Channel", "When"], [list(c) for c in COMMS], [1.5, 2.6, 1.6, 1.3], size=7.8)

D.h("10. Rollback Plan", 1)
D.table(["Item", "Plan"], [list(r) for r in ROLLBACK], [1.3, 5.7], size=7.8)

D.h("11. Roles and Contacts", 1)
D.table(["Role", "From", "Responsibility", "Name / phone"], [[*r, "[ ]"] for r in ROLES_C], [1.6, 1.6, 2.6, 1.2], size=7.6)

D.h("12. Risks", 1)
D.table(["Risk", "Mitigation"], [list(r) for r in RISKS], [2.8, 4.2], size=7.8)

D.h("13. Handover to Hypercare", 1)
D.body("Hypercare starts at go-live (up to 6 months, RFP §2.2.8): daily stand-up for the first [4] weeks, 24 × 7 integration alerting, weekly steering report, exit at M10 when KPIs are stable, no P1 / P2 is open and knowledge transfer to NNWW support is signed.")
D.table(["Role", "Name", "Signature", "Date"], [["NNWW IT lead", "", "", ""], ["NNWW Customer Service director", "", "", ""], ["Cutover manager", "", "", ""]], [2.5, 1.8, 1.6, 1.1], size=8)
D.save(OUT)
print(OUT)

# ------------------------------------------------------------------ Excel runbook
wb = openpyxl.Workbook()
HF, HFONT, BF = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10), Font(name="Segoe UI", size=10)
ws0 = wb.active; ws0.title = "Start"
ws0["A1"] = "NNWW SCv2 – Cutover Runbook v1.2"; ws0["A1"].font = Font(name="Segoe UI", size=14, bold=True, color="0F5132")
ws0["A3"] = "Go-live date (Monday):"; ws0["B3"] = "[enter date]"
ws0["A6"] = "Column 'Guide step' points to the Data Migration Step-by-Step Guide v1.1; detail is tracked in the Data Migration Run Sheet v1.1."
ws0["A5"] = "Enter the go-live Monday in B3 (as a date); task dates on the Runbook sheet are calculated from it (Fri = -3, Sat = -2, Sun = -1)."
ws0.column_dimensions["A"].width = 60; ws0.column_dimensions["B"].width = 18
wb.defined_names.add(openpyxl.workbook.defined_name.DefinedName("GoLive", attr_text="Start!$B$3"))
ws = wb.create_sheet("Runbook")
hdr = ["ID", "Phase", "Day offset", "Date", "Planned time", "Task", "Guide step", "System", "Owner", "Planned duration", "Predecessor", "Verification", "Status", "Actual start", "Actual end", "Comment"]
for j, (h, wd) in enumerate(zip(hdr, [8, 16, 10, 14, 11, 60, 12, 18, 22, 12, 11, 36, 12, 12, 12, 30]), start=1):
    c = ws.cell(row=1, column=j, value=h); c.fill, c.font = HF, HFONT; c.alignment = Alignment(wrap_text=True)
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = wd
for i, x in enumerate(T, start=2):
    vals = [x["id"], x["phase"], x["day"], f'=IF(ISNUMBER(GoLive),GoLive+C{i},"")', x["time"], x["task"], x["gs"], x["system"], x["owner"], x["dur"], x["pred"], x["check"], "Planned", "", "", ""]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(row=i, column=j, value=v); c.font = BF; c.alignment = Alignment(wrap_text=True, vertical="top")
    ws[f"D{i}"].number_format = "ddd dd-mmm-yyyy"
dv = openpyxl.worksheet.datavalidation.DataValidation(type="list", formula1='"Planned,In progress,Done,Blocked,Skipped"', allow_blank=True)
ws.add_data_validation(dv); dv.add(f"M2:M{len(T) + 1}")
ws.freeze_panes = "F2"; ws.auto_filter.ref = f"A1:P{len(T) + 1}"
for name, rows, hdr2, wid in (("Checkpoints", CHECKPOINTS, ["Checkpoint", "When", "Criteria", "Decision by", "Result", "Decision time"], [11, 18, 70, 22, 12, 14]),
                              ("Switch-over", SWITCH, ["Interface", "Action", "When", "Owner", "Verification", "Fallback", "Status"], [30, 50, 10, 20, 28, 28, 12]),
                              ("Contacts", [[r[0], r[1], r[2], "", "", ""] for r in ROLES_C], ["Role", "From", "Responsibility", "Name", "Phone", "Backup"], [24, 26, 50, 22, 16, 22]),
                              ("Issue log", [["", "", "", "", "", "", ""] for _ in range(20)], ["Issue", "Raised (time)", "Task", "Severity", "Owner", "Resolution", "Status"], [40, 14, 8, 10, 18, 40, 10])):
    w2 = wb.create_sheet(name)
    for j, (h, wd) in enumerate(zip(hdr2, wid), start=1):
        c = w2.cell(row=1, column=j, value=h); c.fill, c.font = HF, HFONT
        w2.column_dimensions[openpyxl.utils.get_column_letter(j)].width = wd
    for i, r in enumerate(rows, start=2):
        for j, v in enumerate(list(r) + [""] * (len(hdr2) - len(r)), start=1):
            c = w2.cell(row=i, column=j, value=v); c.font = BF; c.alignment = Alignment(wrap_text=True, vertical="top")
    w2.freeze_panes = "A2"
wb.save(OUT_X)
print(OUT_X, len(T), "tasks")
