# -*- coding: utf-8 -*-
"""NNWW - SAP Service Cloud V2 Implementation Project Plan (SAFe cadence within the 12–15 month RFP window).

Uses: BPD catalogue (consolidated BPDs), Workshop Pack workshop plan, development master data, test
strategy phases. Month 1 = project start (contract award). Values in [brackets] are proposals.

Usage: python build_nnww_scv2_project_plan.py
"""
import os, sys, collections
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_SCv2_Project_Plan_v1.0.docx")
FIG = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2", "fig_project_gantt.png")


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
CAT = load("build_nnww_scv2_bpd_catalogue.py", "# ---------------------------------------------------------------- SAFe backlog")
WP = load("build_nnww_scv2_bpd_workshop_pack.py", "# ------------------------------------------------------------------ legacy objects per BPD")
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
CONS = CAT["CONSOLIDATED"]
WS = WP["WS"]

# ---------------------------------------------------------------- plan data
PIS = [
    ("PI 0", "Discover and design", 1.0, 3.5, "Mobilise, tenants, fit-to-standard workshops, BPD and design package sign-off, foundation configuration"),
    ("PI 1", "Build – foundation and wave 1", 3.5, 6.0, "Customer model, moves, contact center and case framework, payments; SAP integration packages; wave-1 developments"),
    ("PI 2", "Build – wave 2 and integrations", 6.0, 8.5, "Billing, metering / field service orders, regulatory, communications; partner integrations; mock 1"),
    ("PI 3", "Test and harden", 8.5, 11.0, "SIT 1 / SIT 2, performance, security, mock 2, UAT and BPD acceptance"),
    ("Deploy", "Parallel run and cutover", 11.0, 13.0, "Validator parallel run, mock 3 dress rehearsal, cutover, go-live"),
    ("Hypercare", "Stabilise", 13.0, 19.0, "Up to 6 months hypercare (RFP §2.2.8); CRM decommission after 60 days"),
]
DEV_PI = {
    "PI 1": ["SC-E01", "SC-E02", "SC-E03", "SC-E06", "SC-E07", "SC-X02", "SC-X03", "SC-X04", "SC-I01", "SC-I05"],
    "PI 2": ["SC-E04", "SC-E05", "SC-I02", "SC-I03", "SC-I04", "SC-I06", "SC-X01", "SC-W01", "SC-F01", "SC-R01", "SC-C01", "SC-C02"],
}
assert sorted(sum(DEV_PI.values(), [])) == sorted(DEV), set(DEV) ^ set(sum(DEV_PI.values(), []))
GANTT = [
    # workstream, start, end, colour key
    ("Mobilise & tenant provisioning", 1.0, 1.75, "mgmt"),
    ("Fit-to-standard workshops – wave 1 BPDs", 1.5, 2.75, "design"),
    ("Fit-to-standard workshops – wave 2 BPDs", 2.25, 3.25, "design"),
    ("BPD sign-offs + design package", 2.75, 3.5, "design"),
    ("Foundation configuration", 2.0, 4.0, "build"),
    ("Build PI 1 (wave 1 + devs)", 3.5, 6.0, "build"),
    ("Build PI 2 (wave 2 + devs, partners)", 6.0, 8.5, "build"),
    ("S/4 conversion + CVI (S/4 programme)", 1.0, 11.0, "ext"),
    ("Data migration – mock 1 / 2 / 3", 7.5, 12.5, "data"),
    ("SIT 1 → SIT 2", 8.5, 10.0, "test"),
    ("Performance & security testing", 9.25, 10.5, "test"),
    ("UAT & BPD acceptance", 10.0, 11.0, "test"),
    ("Training & change management", 8.0, 13.0, "change"),
    ("Parallel run (validators)", 11.0, 12.75, "deploy"),
    ("Cutover & go-live", 12.5, 13.0, "deploy"),
    ("Hypercare", 13.0, 19.0, "deploy"),
]
MILESTONES = [
    ("M1", 1.0, "Project start; tenants requested"),
    ("M2", 3.5, "BPD sign-offs (8) and design package signed; PI 1 planning"),
    ("M3", 6.0, "Wave-1 features demonstrated (system demo); PI 2 planning"),
    ("M4", 8.5, "Build complete; mock 1 passed; SIT start"),
    ("M5", 10.0, "SIT 2 exit; performance and security tests passed"),
    ("M6", 11.0, "UAT sign-offs (8 BPDs); go / no-go for parallel run"),
    ("M7", 12.5, "Mock 3 dress rehearsal passed; cutover go / no-go"),
    ("M8", 13.0, "Go-live with S/4HANA; CRM 7.0 read-only"),
    ("M9", 15.0, "CRM 7.0 decommissioned (after 60-day read-only)"),
    ("M10", 19.0, "Hypercare exit; handover to support"),
]
TEAMS = [
    ("Business Owners", "NNWW Customer Service director, Finance, IT", "Approve BPDs, priorities, go / no-go"),
    ("Product Management", "NNWW Customer Service lead + integrator product manager", "ART backlog, WSJF, acceptance"),
    ("Release Train Engineer", "Integrator", "PI planning, cadence, impediments"),
    ("System / Solution Architect", "Integrator (SCv2 + S/4 Utilities + Integration Suite)", "Architecture runway, design authority"),
    ("Team A – Customer & Moves", "SCv2 + IS-U consultants, ABAP / BRFplus developer", "BPD-01, BPD-02"),
    ("Team B – Contact Center & Cases", "SCv2 consultants, CTI specialist", "BPD-03, BPD-08"),
    ("Team C – Billing & Collections", "SCv2 + FI-CA consultants", "BPD-04, BPD-05"),
    ("Team D – Field & Metering", "SCv2 service-order, S/4HANA Service / PM, AMI consultants", "BPD-06, BPD-07"),
    ("Integration team", "Integration Suite developers, API Management", "SAP packages, NNWW iFlows, partner interfaces"),
    ("Data migration team", "Migration lead, ETL developer, NNWW data owner", "SC-C01, SC-C02, mocks"),
    ("Test & quality team", "Test lead, automation, performance, security", "SIT, NFR, regression, UAT support"),
    ("Change & training", "Change lead, trainers, WalkMe author", "Training, communications, adoption"),
    ("NNWW key users", "[1–2] per BPD", "Workshops, questionnaires, UAT, validators"),
]
GOV = [
    ("Steering committee", "Monthly", "NNWW executives, integrator partner, SAP", "Scope, budget, risks, go / no-go decisions"),
    ("PI planning", "Every PI (≈10–12 weeks)", "ART, Business Owners", "Plan features and objectives for the PI"),
    ("Iteration review / system demo", "Every 2 weeks / end of PI", "Teams, Product Management, key users", "Demonstrate working increments"),
    ("Design authority", "Weekly", "Architects, NNWW IT", "Design decisions, clean-core compliance, deviations"),
    ("Change advisory board", "Weekly from SIT", "NNWW IT, integrator", "Transports and releases to QA / PRD"),
    ("RAID review", "Weekly", "PMO, RTE", "Risks, assumptions, issues, dependencies"),
]
DELIV = [
    ("BPD Catalogue v1.4 (8 BPDs)", "Integrator", 3.5, "8 BPD sign-offs"),
    ("SDD-01 design package (Solution Design + annexes)", "Integrator", 3.5, "1 package sign-off"),
    ("SDD-02 Configuration Guide", "Integrator", 4.0, "Information"),
    ("SDD-03 Test Strategy + test cases", "Integrator", 4.0, "NNWW test lead"),
    ("Pre-workshop questionnaires (answered)", "NNWW", 2.0, "—"),
    ("SAFe backlog in tool (epics, features, stories)", "Integrator", 3.5, "Product Management"),
    ("Configured SCv2 tenants + developments", "Integrator", 8.5, "System demos"),
    ("Test evidence (SIT, NFR, security, UAT)", "Integrator / NNWW", 11.0, "UAT sign-offs"),
    ("Training material, WalkMe content", "Integrator", 11.0, "NNWW Customer Service"),
    ("Cutover plan and runbook", "Integrator", 11.5, "Go / no-go"),
    ("Hypercare exit report", "Integrator", 19.0, "Steering committee"),
]
RAID = [
    ("R", "S/4 conversion or CVI slips, delaying SCv2 initial load and go-live", "Joint plan with S/4 programme; CVI as critical-path milestone"),
    ("R", "Contact-centre / IVR vendor not selected by month 3", "Escalate to steering; CTI stub for SIT 1"),
    ("R", "S/4HANA Service licence or configuration not ready for service-order build", "Confirm licence in PI 0; S/4 Service configuration in PI 1"),
    ("R", "Sewer / solid-waste services not visible in move wizard", "SAP confirmation in PI 0; SC-E04 in PI 2 if needed"),
    ("R", "Partner test environments (Sentryx, Clevest, SEW, PromisePay, HRSD) unavailable for SIT 2", "Book in PI 1; interface contracts signed"),
    ("R", "Initial-load integration message volume against the licensed budget", "Plan with SAP; chunked loads in mock 1"),
    ("R", "50 SCv2 licences insufficient for the user population", "Role / user count in PI 0; licence change request if needed"),
    ("A", "NNWW key users available [x] days per week during workshops and UAT", "—"),
    ("A", "SAP enables custom logic and service orders on request in PI 0", "—"),
    ("A", "Go-live of SCv2 on the S/4 conversion weekend", "—"),
    ("D", "S/4HANA 2025 target release (above the IS-UT 808 FPS1 minimum; notes re-validated) available in DEV by month 2", "S/4 programme"),
    ("D", "City identity (AD / Entra ID) federation with IAS", "NNWW IT"),
    ("D", "SEW API specifications and hosted payment page", "SEW"),
]

# ---------------------------------------------------------------- gantt figure
COL = {"mgmt": "#6B716D", "design": "#1B8A4C", "build": "#2F5F8F", "ext": "#B7B7B7", "data": "#C07A12", "test": "#8E44AD", "change": "#6E9F2A", "deploy": "#0F5132"}
fig, ax = plt.subplots(figsize=(15, 7.8), dpi=170)
n = len(GANTT)
for i, (name, s, e, k) in enumerate(GANTT):
    y = n - i
    ax.add_patch(FancyBboxPatch((s, y - 0.32), e - s, 0.64, boxstyle="round,pad=0,rounding_size=0.08", fc=COL[k], ec="none", alpha=0.9))
    ax.text(0.9, y, name, ha="right", va="center", fontsize=8.2, color="#1C1F1D")
for k, (pi, _nm, s, e, _c) in enumerate(PIS):
    ax.axvspan(s, e, ymin=0, ymax=1, color="#EEF6F0" if k % 2 == 0 else "white", zorder=-2)
    ax.text((s + e) / 2, n + 1.1, pi, ha="center", fontsize=8.5, fontweight="bold", color="#0F5132")
for mid, m, txt in MILESTONES:
    ax.plot(m, 0.2, marker="D", color="#B03A2E", markersize=7)
    ax.text(m, -0.35, mid, ha="center", fontsize=7, color="#B03A2E")
ax.set_xlim(-6.2, 19.5)
ax.set_ylim(-0.8, n + 1.6)
ax.set_xticks(range(1, 20))
ax.set_xticklabels([str(i) for i in range(1, 20)], fontsize=7.5)
ax.set_xlabel("Month from project start", fontsize=8)
ax.set_yticks([])
for sp in ("top", "right", "left"):
    ax.spines[sp].set_visible(False)
ax.axvline(13.0, color="#B03A2E", lw=1.2, ls="--")
ax.text(13.05, n + 0.6, "Go-live", fontsize=8, color="#B03A2E")
ax.set_title("Figure 1 – NNWW SCv2 implementation plan (months from project start; ◆ milestones M1–M10)", fontsize=11, fontweight="bold", loc="left", color="#1C1F1D")
fig.savefig(FIG, bbox_inches="tight", facecolor="white")
plt.close(fig)

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Project Plan", "v1.0  |  26 September 2026")
D.title("SAP Service Cloud V2 – Implementation Project Plan", "Phases, Program Increments, workshops, build, test, migration, cutover and hypercare",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Project Plan v1.0 – baseline for the steering committee"],
    ["Basis", "RFP §2.1 (12–15 months), §2.2.4 (testing), §2.2.8 (hypercare); BPD Catalogue v1.4; BPD Workshop Pack v1.1; Development Specifications v1.0; Test Strategy v1.0; Data Migration Design v1.0"],
    ["Assumptions", "Month 1 = contract award; SCv2 goes live with the S/4HANA conversion; SAFe cadence with 2-week iterations"],
], [1.5, 5.5], size=8.5)

D.h("1. Summary", 1)
D.body(f"SCv2 is delivered in {len(PIS)} stages across about 13 months to go-live, followed by up to 6 months of hypercare: a discover-and-design PI with {sum(len(v) for v in WS.values())} fit-to-standard workshops and the 10 client sign-offs, two build PIs delivering the {len(CONS)} BPDs and {len(DEV)} developments, a test-and-harden PI, and a parallel run before a joint go-live with S/4HANA in month 13.")
D.figure(FIG, "Figure 1 – Implementation plan", 7.0)

D.h("2. Phases and Program Increments", 1)
D.table(["Stage", "Name", "Months", "Content"], [[p[0], p[1], f"{p[2]:g}–{p[3]:g}", p[4]] for p in PIS], [0.8, 1.5, 0.8, 3.9], size=7.8)

D.h("3. Milestones", 1)
D.table(["ID", "Month", "Milestone"], [[m[0], f"{m[1]:g}", m[2]] for m in MILESTONES], [0.5, 0.7, 5.8], size=8)

D.h("4. PI 0 – Workshops and Sign-offs", 1)
rows = []
for x in CONS:
    rows.append([x[0], x[1], len(WS[x[0]]), f"{sum(float(w[3].split()[0]) for w in WS[x[0]]):g} h", "Wave 1 (months 1.5–2.75)" if x[5] == 1 else "Wave 2 (months 2.25–3.25)", x[3]])
D.table(["BPD", "Title", "Workshops", "Hours", "Schedule", "Approver"], rows, [0.6, 2.4, 0.7, 0.6, 1.5, 1.2], size=7.6)
for txt in [
    "Questionnaires sent two weeks before each BPD's first workshop; answers due one week before.",
    "Each BPD ends with a playback and one sign-off; the design package (SDD-01 with annexes) and the test strategy are signed at the end of PI 0.",
    "In parallel: tenant provisioning (SCv2 DEV / TEST / PRD, Integration Suite, IAS), SAP enablement tickets (custom logic, service orders, GenAI), foundation configuration.",
]:
    D.bullet(txt)

D.h("5. Build Plan by PI", 1)
for pi in ("PI 1", "PI 2"):
    stage = next(p for p in PIS if p[0] == pi)
    D.h(f"{pi} – {stage[1]} (months {stage[2]:g}–{stage[3]:g})", 2)
    D.table(["Development", "Type", "Name", "Complexity"], [[d, DEV[d][1], DEV[d][2], DEV[d][5]] for d in DEV_PI[pi]], [1.0, 0.6, 4.2, 1.2], size=7.6, bold_col=3, bold_vals=("High",))
D.table(["PI", "BPD features built"], [
    ["PI 1", "BPD-01 customer and account master; BPD-02 moves; BPD-03 contact center and case framework; BPD-05 payments and collections (core); SAP utilities integration packages; initial-load rehearsal"],
    ["PI 2", "BPD-04 billing and corrections; BPD-06 metering, AMI and service orders (S/4HANA Service → PM → Clevest); BPD-07 regulatory cases; BPD-08 communications and self-service; partner integrations; interaction-history migration"],
], [0.6, 6.4], size=7.8)

D.h("6. Test, Migration and Deployment Timeline", 1)
D.table(["Activity", "Months", "Exit"], [
    ["Story acceptance and system demos", "3.5–8.5", "Every iteration / PI"],
    ["Mock 1", "7.5–8.5", "Load runs end to end"],
    ["SIT 1 (SAP internal)", "8.5–9.25", "No open P1 / P2"],
    ["SIT 2 (partners)", "9.25–10", "All E2E scenarios pass"],
    ["Performance and security / penetration testing", "9.25–10.5", "NFRs met; no high findings"],
    ["Mock 2", "9.5–10", "100 % counts reconciled"],
    ["UAT and 8 BPD sign-offs", "10–11", "No open P1 / P2"],
    ["Parallel run with validators", "11–12.75", "No P1 for [4] weeks"],
    ["Mock 3 dress rehearsal", "12–12.5", "Within cutover window"],
    ["Cutover and go-live", "12.5–13", "Smoke tests pass"],
    ["Hypercare", "13–19", "Exit criteria met"],
], [3.2, 1.2, 2.6], size=7.8)

D.h("7. Team Structure (Agile Release Train)", 1)
D.table(["Role / team", "Staffing", "Responsibility"], [list(t) for t in TEAMS], [1.9, 2.8, 2.3], size=7.6)

D.h("8. Governance", 1)
D.table(["Forum", "Frequency", "Participants", "Purpose"], [list(g) for g in GOV], [1.5, 1.3, 2.0, 2.2], size=7.8)

D.h("9. Deliverables", 1)
D.table(["Deliverable", "Owner", "Due (month)", "Approval"], [[d[0], d[1], f"{d[2]:g}", d[3]] for d in DELIV], [3.1, 1.2, 0.9, 1.8], size=7.8)

D.h("10. Training and Change Management", 1)
for txt in [
    "Change impact assessment per BPD in PI 1; communications plan for CSRs, back office and customers.",
    "Train-the-trainer from month 10; end-user training by role (CSR, supervisor, billing, collections, metering, field) in months 11–12 before the parallel run.",
    "WalkMe in-app guidance (licensed) for the top processes: moves, payment arrangements, cases, service orders.",
    "Validator group (parallel run) becomes floor support at go-live.",
]:
    D.bullet(txt)

D.h("11. RAID Log (initial)", 1)
D.table(["Type", "Item", "Mitigation / owner"], [list(r) for r in RAID], [0.5, 3.6, 2.9], size=7.6)
D.body("R = risk, A = assumption, D = dependency. Maintained weekly by the PMO and the RTE.")
D.save(OUT)
print(OUT)
