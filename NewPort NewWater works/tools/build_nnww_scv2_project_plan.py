# -*- coding: utf-8 -*-
"""NNWW - SAP Service Cloud V2 Implementation Project Plan v1.1, aligned to the SOW (hybrid: gated phases, build sprints in Deliver).

Uses: BPD catalogue (consolidated BPDs), Workshop Pack workshop plan, development master data, test
strategy phases. Month 1 = project start (19 October 2026, SOW). Values in [brackets] are proposals.

Usage: python build_nnww_scv2_project_plan.py
"""
import os, sys, collections, datetime
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as _AL; _AL.hook_saves(legacy_data=True)  # planning data per earlier work item; SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Project_Plan_v1.2.docx")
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

# ---------------------------------------------------------------- plan data (SOW: hybrid – gated phases, build sprints in Deliver)
START = datetime.date(2026, 10, 19)                       # expected project start (SOW)


def cal(m):
    """Month value (1.0 = project start) -> calendar month text."""
    return (START + datetime.timedelta(days=round((m - 1.0) * 30.44))).strftime("%b %Y")


PHASES = [
    ("Preparation", "M1", 1.0, 2.0, "Project charter, project plan, kick-off, workshop schedule; SvC, Integration Suite and Identity Services tenants requested; team onboarding"),
    ("Discover", "M2–M3", 2.0, 4.0, "Solution workshops and BPD fit-to-standard workshops in two waves; functional requirements traceability matrix; interface testing register and cases; technical and functional assessment; OCM strategy; S/4HANA 2025 sandbox conversion (Track 1)"),
    ("Design", "M4–M5", 4.0, 6.0, "BPD sign-offs; configuration design (CDD-01 … CDD-09); integration architecture and design framework; security, data protection and maintenance strategy; WRICEF inventory with the agreed SvC extensions; change impact, training strategy, analytics design; Service Cloud foundation build starts"),
    ("Deliver", "M6–M12", 6.0, 13.0, "SIT setup and SSO; build sprints 1–3 planned from the WRICEF inventory; SIT1 (4 weeks), SIT2 (4 weeks) and UAT (5 weeks) after the QAS conversion and dry runs DR1 / DR2; training materials; cutover plan; business readiness and mock cutover"),
    ("Deploy", "M13", 13.0, 14.0, "Production conversion to S/4HANA 2025, freeze period, cutover and go-live; train the trainer and end-user training support"),
    ("Hypercare", "M14–M16", 14.0, 17.0, "Stabilisation, performance tuning, open issues transitioned to the support organisation, knowledge transfer, final system acceptance; CRM decommissioned after the read-only period"),
]
STAGES = {"Foundation build": (4.0, 6.0), "Sprints 1–3": (6.0, 8.75)}

# Agile build: 2-week sprints; every sprint ends with a sprint review (demo) to key users, every SOW sprint (and the foundation) with a business playback
W2M = lambda w: round(1.0 + (w - 1) / 4.345, 2)          # project week -> month value
BUILD_SPRINTS = []
for k in range(4):
    BUILD_SPRINTS.append((f"F{k + 1}", "Foundation (Design phase)", 14 + 2 * k, 15 + 2 * k, "Playback 1 – foundation increment (Design gate input)" if k == 3 else "Sprint review"))
for k in range(6):
    sow = 1 + k // 2
    BUILD_SPRINTS.append((f"{sow}{'ab'[k % 2]}", f"SOW build sprint {sow} (Deliver)", 22 + 2 * k, 23 + 2 * k,
                          (f"Playback {sow + 1} – SOW sprint {sow} increment" + (" and build complete (G5)" if sow == 3 else "")) if k % 2 else "Sprint review"))
PLAYBACKS = [
    ("Playback 1", "F4", "Foundation increment: customer and account model, move wizard with City rules, contact-centre and case framework, core payments, SAP integration packages", "BPD-01, 02, 03, 05 owners", "Foundation accepted; input to the Design gate (G4)"),
    ("Playback 2", "1b", "SOW sprint 1: wave-1 features complete end to end with S/4HANA; billing inquiries and corrections; first partner flows on stubs", "All BPD owners", "Sprint-1 stories accepted; backlog re-prioritised"),
    ("Playback 3", "2b", "SOW sprint 2: metering, AMI and service orders; regulatory cases; communications; partner integrations", "All BPD owners", "Sprint-2 stories accepted; SIT scope confirmed"),
    ("Playback 4", "3b", "SOW sprint 3: complete solution on mock-1 data – every BPD walked through as an end-to-end business scenario", "Steering committee, all BPD owners", "Build complete (G5); SIT1 go"),
]
CEREMONIES = [
    ("Sprint planning", "Day 1 of each 2-week sprint (2 h)", "Build team, product owner(s)", "Commit sprint goal and stories from the prioritised backlog; check Definition of Ready"),
    ("Daily stand-up", "Daily, 15 min", "Build team, scrum master", "Progress, plan for the day, impediments"),
    ("Backlog refinement", "Mid-sprint (1–2 h)", "Product owners, key users, leads", "Refine next sprint's stories, acceptance criteria and test data"),
    ("Sprint review (demo)", "Last day of each sprint (2 h)", "Product owners, key users of the BPDs in the sprint", "Demonstrate working configuration in the SvC tenant; accept or reject stories"),
    ("Business playback", "End of the foundation and of each SOW sprint (3 h)", "BPD owners, steering-committee delegate, key users", "Walk the increment through end-to-end business scenarios; formal acceptance; change requests to the backlog"),
    ("Retrospective", "Last day of each sprint (1 h)", "Build team, scrum master", "Improve the way of working"),
    ("Scrum of scrums", "Twice a week (30 min)", "Team leads, integration lead, project managers", "Cross-team dependencies (SvC, S/4HANA, Integration Suite, partners)"),
]
AGILE_ROLES = [
    ("Product owner (per BPD)", "City BPD owner (customer service, billing, collections, metering)", "Owns and prioritises the backlog of the BPD; accepts stories at reviews and playbacks"),
    ("Scrum master / delivery lead", "Integrator", "Runs the ceremonies, removes impediments, tracks velocity and burn-up"),
    ("Build teams A–D, integration, data", "Integrator consultants and developers", "Configure, build and unit-test the stories of the sprint"),
    ("Key users", "City, [1–2] per BPD", "Refinement, sprint reviews, playbacks; later UAT testers"),
]
ARTEFACTS = [
    ("Product backlog", "Epics per BPD, features, user stories and enabler stories (developments) – WRICEF items only once agreed"),
    ("Sprint backlog and goal", "Stories committed for the sprint (Sprint Plan v1.1, Sprint Backlog workbook)"),
    ("Definition of Ready", "Acceptance criteria (Given / When / Then), BPD signed, dependencies or stubs available, test data identified, estimated"),
    ("Definition of Done", "Configured / built in DEV, unit tested, demonstrated, accepted by the product owner, documented (configuration log, CDD update), transported to QAS"),
    ("Increment", "Working SvC configuration and developments in the test tenant, integrated with S/4HANA, shown at the sprint review"),
    ("Burn-up and velocity", "Story points done per sprint and team, reported at the scrum of scrums and the steering committee"),
]
DEV_PI = {
    "Foundation build": ["SC-E01", "SC-E02", "SC-E03", "SC-E06", "SC-E07", "SC-X02", "SC-X03", "SC-X04", "SC-I01", "SC-I05"],
    "Sprints 1–3": ["SC-E04", "SC-E05", "SC-I02", "SC-I03", "SC-I04", "SC-I06", "SC-X01", "SC-W01", "SC-F01", "SC-R01", "SC-C01", "SC-C02"],
}
assert sorted(sum(DEV_PI.values(), [])) == sorted(DEV), set(DEV) ^ set(sum(DEV_PI.values(), []))
GANTT = [
    # workstream, start, end, colour key
    ("Preparation, kick-off, tenant requests", 1.0, 2.0, "mgmt"),
    ("Solution and BPD workshops – wave 1", 2.0, 3.0, "design"),
    ("BPD workshops – wave 2", 2.75, 3.75, "design"),
    ("Requirements matrix, interface register, assessment", 2.0, 4.0, "design"),
    ("BPD sign-off, CDDs, integration design, WRICEF", 4.0, 6.0, "design"),
    ("Service Cloud foundation build", 4.0, 6.0, "build"),
    ("SIT setup and SSO", 6.0, 6.5, "build"),
    ("Build sprints 1a–3b (2-week sprints, reviews)", 6.0, 8.75, "build"),
    ("S/4HANA conversion cycles (Track 1)", 2.5, 13.5, "ext"),
    ("Bill parallel testing (S/4HANA track)", 6.75, 9.5, "ext"),
    ("Data migration mocks", 7.5, 12.5, "data"),
    ("SIT1 (4 weeks)", 8.75, 9.75, "test"),
    ("SIT2 (4 weeks)", 10.0, 11.0, "test"),
    ("UAT (5 weeks)", 11.25, 12.5, "test"),
    ("Business readiness and mock cutover", 12.0, 13.0, "deploy"),
    ("OCM, training needs, training materials", 2.0, 12.0, "change"),
    ("Train the trainer and end-user training", 11.75, 13.75, "change"),
    ("Production conversion, freeze, go-live", 13.0, 14.0, "deploy"),
    ("Hypercare", 14.0, 17.0, "deploy"),
]
MILESTONES = [
    ("G1", 1.0, "Project start; charter and governance agreed"),
    ("G2", 2.0, "Preparation gate: project plan and workshop schedule approved"),
    ("G3", 4.0, "Discover gate: requirements traceability matrix, interface register, technical and functional assessment"),
    ("G4", 6.0, "Design gate: 8 BPDs signed, CDDs, integration architecture, WRICEF inventory agreed"),
    ("G5", 8.75, "Build sprints 1–3 complete; configuration and functional unit test reports; SIT1 start"),
    ("G6", 11.0, "SIT2 exit; SIT completion report"),
    ("G7", 12.5, "UAT sign-off (8 BPDs); cutover go / no-go"),
    ("G8", 13.5, "Go-live with the S/4HANA 2025 production conversion; CRM read-only"),
    ("G9", 15.5, "CRM decommissioned after the read-only period"),
    ("G10", 17.0, "Hypercare exit; final system acceptance; phase closed"),
]
TEAMS = [
    ("Steering committee", "City customer-service director, Finance, IT; integrator and SAP leads", "Phase-gate approvals, scope, budget, risks, go / no-go"),
    ("Project management", "City project manager + integrator project manager", "Plan, RAID, change control, deliverable acceptance"),
    ("Product owners", "City BPD owners (one per BPD)", "Backlog priorities; story acceptance at sprint reviews and playbacks"),
    ("Scrum master / delivery lead", "Integrator", "Agile ceremonies in the build; velocity and burn-up"),
    ("Solution architect", "Integrator (SCv2 + S/4HANA Utilities + Integration Suite)", "Design authority, clean core, WRICEF scope"),
    ("Team A – Customer & Moves", "SCv2 + IS-U consultants, ABAP / BRFplus developer", "BPD-01, BPD-02"),
    ("Team B – Contact Center & Cases", "SCv2 consultants, CTI specialist (Zoom)", "BPD-03, BPD-08"),
    ("Team C – Billing & Collections", "SCv2 + FI-CA consultants", "BPD-04, BPD-05"),
    ("Team D – Field & Metering", "SCv2 service-order, S/4HANA Service / PM, AMI consultants", "BPD-06, BPD-07"),
    ("Integration team", "Integration Suite developers, API Management", "SAP packages, agreed custom flows, partner interfaces"),
    ("Data migration team", "Migration lead, ETL developer, City data owner", "SC-C01, SC-C02, mocks"),
    ("Test team", "Integrator test lead (SIT); City UAT lead", "SIT plans and execution; UAT support"),
    ("Change and training", "Change lead, trainers", "OCM, training plan, materials, train the trainer"),
    ("City key users", "[1–2] per BPD", "Workshops, sign-offs, UAT, floor support"),
]
GOV = [
    ("Steering committee", "Monthly and at each phase gate", "City executives, integrator, SAP", "Gate approval, scope, budget, risks, go / no-go"),
    ("Phase-gate review", "End of Preparation, Discover, Design, Deliver, Deploy", "Steering committee, project managers", "Deliverables accepted against the SOW list"),
    ("Sprint ceremonies", "Every 2-week build sprint (F1–F4, 1a–3b)", "Build teams, product owners, key users", "Planning, stand-up, refinement, sprint review, retrospective (section 6.3)"),
    ("Business playback", "End of foundation and of SOW sprints 1–3 (PB1–PB4)", "BPD owners, steering-committee delegate", "Accept the increment; feed changes into the backlog"),
    ("Design authority", "Weekly", "Architects, City IT", "Design decisions, clean core, custom-integration requests"),
    ("Change control board", "As needed", "Project managers, City", "Scope changes (SOW §4.5.1), custom integrations and extensions"),
    ("RAID review", "Weekly", "PMO", "Risks, assumptions, issues, dependencies"),
]
DELIV = [
    ("Project charter, project plan, kick-off, workshop schedule", "Integrator (R, A)", 2.0, "City PM"),
    ("Technical and functional assessment (SvC part)", "Integrator (R, A)", 4.0, "City"),
    ("Functional requirements traceability matrix", "Integrator (R, A)", 4.0, "City"),
    ("Interface testing register and cases", "Integrator (R, A)", 4.0, "City"),
    ("OCM strategy and communications plan", "Integrator (R, A)", 4.0, "City"),
    ("Business Process Design documents BPD-01 … BPD-08", "Integrator (R, A)", 6.0, "8 BPD sign-offs"),
    ("Integration architecture and design framework", "Integrator (R, A)", 6.0, "City"),
    ("WRICEF inventory (agreed SvC extensions and custom flows)", "Integrator (R, A)", 6.0, "City; change control"),
    ("Configuration design CDD-01 … CDD-09, Configuration Guide", "Integrator", 6.0, "Information"),
    ("Change impact assessment, training strategy, analytics design", "Integrator (R, A)", 6.0, "City"),
    ("Integration test plans, scripts and scenarios", "Integrator (R) / City (R, A)", 8.5, "City"),
    ("Configuration and functional unit test reports", "Integrator (R, A)", 8.75, "City"),
    ("SIT completion report", "Integrator (R) / City (R, A)", 11.0, "City"),
    ("UAT plan and scenarios", "City (R, A) / integrator support", 11.0, "City"),
    ("Training plan and end-user training materials", "Integrator (A, R)", 11.5, "City"),
    ("Cutover plan", "Integrator (A, R)", 12.0, "Go / no-go"),
    ("Go-live execution and Go / No-Go checklist", "Integrator (R) / City (R, A)", 13.5, "City"),
    ("Stabilisation plan, issue transition, final system acceptance", "Integrator (R) / City (R, A)", 17.0, "Steering committee"),
]
RAID = [
    ("R", "S/4HANA conversion or CVI slips, delaying SvC initial load, SIT1 and go-live", "Joint plan with Track 1; CVI as a critical-path milestone; SvC SIT inside the conversion calendar"),
    ("R", "Product owners not available for sprint reviews and playbacks", "Review and playback slots booked for the whole build at the Design gate; delegate named per BPD"),
    ("R", "Short build window (foundation build M4–M5, sprints 1–3 M6–M8) before SIT1", "Start the foundation build on signed wave-1 BPDs; freeze scope at the Design gate; WRICEF changes through change control"),
    ("R", "Custom integrations / extensions not agreed in time (SOW: out of scope unless agreed)", "WRICEF inventory decision at the Design gate; no-development workarounds documented for each item"),
    ("R", "Zoom CTI connector or test tenant not available for SIT1", "Confirm the connector in Discover; CTI stub for SIT1"),
    ("R", "Partner test environments (Sentryx, Clevest, SEW, PromisePay, HRSD) unavailable for SIT2", "Book in Design; interface test register agreed in Discover"),
    ("R", "Three-month hypercare (M14–M16) shorter than earlier plans assumed", "Hypercare exit criteria and knowledge transfer to application management planned from Deliver"),
    ("R", "SvC licences insufficient for the user population", "Role / user count in Discover; licence change request if needed"),
    ("A", "City key users available [x] days per week during workshops and UAT", "—"),
    ("A", "City leads UAT (R, A) with integrator support", "—"),
    ("A", "SvC go-live on the S/4HANA production conversion weekend", "—"),
    ("D", "S/4HANA 2025 sandbox conversion in Discover; QAS conversion before SIT1 (Track 1)", "Track 1"),
    ("D", "City identity (AD / Entra ID) federation with Identity Services", "City IT"),
    ("D", "SEW API specifications and hosted payment page", "SEW"),
]

# ---------------------------------------------------------------- gantt figure
COL = {"mgmt": "#6B716D", "design": "#1B8A4C", "build": "#2F5F8F", "ext": "#B7B7B7", "data": "#C07A12", "test": "#8E44AD", "change": "#6E9F2A", "deploy": "#0F5132"}
fig, ax = plt.subplots(figsize=(15, 8.4), dpi=170)
n = len(GANTT)
for i, (name, s, e, k) in enumerate(GANTT):
    y = n - i
    ax.add_patch(FancyBboxPatch((s, y - 0.32), e - s, 0.64, boxstyle="round,pad=0,rounding_size=0.08", fc=COL[k], ec="none", alpha=0.9))
    ax.text(0.9, y, name, ha="right", va="center", fontsize=8.2, color="#1C1F1D")
for k, (ph, mm, s, e, _c) in enumerate(PHASES):
    ax.axvspan(s, e, ymin=0, ymax=1, color="#EEF6F0" if k % 2 == 0 else "white", zorder=-2)
    ax.text((s + e) / 2, n + 1.1, f"{ph}\n{mm}", ha="center", fontsize=8.2, fontweight="bold", color="#0F5132")
yb = n - next(i for i, g in enumerate(GANTT) if g[0].startswith("Build sprints"))
yf = n - next(i for i, g in enumerate(GANTT) if g[0].startswith("Service Cloud foundation"))
for sid, _st, w0, w1, pb in BUILD_SPRINTS:
    y_ = yf if sid.startswith("F") else yb
    ax.plot([W2M(w1 + 1)] * 2, [y_ - 0.32, y_ + 0.32], color="white", lw=0.8)
    if pb.startswith("Playback"):
        ax.plot(W2M(w1 + 1), y_ + 0.55, marker="v", color="#C07A12", markersize=7)
        ax.text(W2M(w1 + 1), y_ + 0.95, pb.split(" –")[0].replace("Playback", "PB"), ha="center", fontsize=6.8, color="#C07A12")
for mid, m, txt in MILESTONES:
    ax.plot(m, 0.2, marker="D", color="#B03A2E", markersize=7)
    ax.text(m, -0.35, mid, ha="center", fontsize=7, color="#B03A2E")
ax.set_xlim(-6.6, 17.3)
ax.set_ylim(-0.8, n + 2.0)
ax.set_xticks([m + 0.5 for m in range(1, 17)])
ax.set_xticklabels([f"M{m}" for m in range(1, 17)], fontsize=7.5)
ax.set_xlabel("Project month (SOW)", fontsize=8)
ax.set_yticks([])
for sp in ("top", "right", "left"):
    ax.spines[sp].set_visible(False)
ax.axvline(13.5, color="#B03A2E", lw=1.2, ls="--")
ax.text(13.55, n + 0.5, "Go-live", fontsize=8, color="#B03A2E")
ax.set_title("Figure 1 – SCv2 plan aligned to the SOW phases (◆ gates G1–G10; ▼ business playbacks PB1–PB4; white ticks = 2-week sprint boundaries)", fontsize=11, fontweight="bold", loc="left", color="#1C1F1D")
fig.savefig(FIG, bbox_inches="tight", facecolor="white")
plt.close(fig)

# ================================================================== document
DATE = datetime.date.today().strftime("%d %B %Y")
D = BrandedDoc("Newport News Waterworks  |  SCv2 Project Plan", f"v1.2  |  {DATE}")
D.title("SAP Service Cloud V2 – Implementation Project Plan", "SOW phases, deliverables, workshops, build sprints, test cycles, cutover and hypercare",
        "Newport News Waterworks – S/4HANA Migration Project (Contract 26-2778-1108), customer service and Service Cloud integration")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Project Plan v1.1 – baseline for the steering committee"],
    ["Change in v1.2", "Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)"],
    ["Change in v1.1", "Re-planned to the SOW: hybrid approach with gated phases (Preparation, Discover, Design, Deliver, Deploy, Hypercare) and named deliverables; agile build in 2-week sprints (foundation sprints F1–F4 in Design, SOW build sprints 1–3 as sprints 1a–3b in Deliver) with a sprint review after every sprint and four business playbacks; SIT1, SIT2, UAT aligned to the conversion dry runs; go-live in M13; hypercare M14–M16. Replaces the SAFe Program Increments of v1.0"],
    ["Basis", "SOW 26-2778-1108: phase deliverables and RACI, project timeline (16 months), Track 2 / Track 3 scope; BPD Catalogue v1.4; Workshop Pack v1.1; Development Specifications v1.0; Test Strategy v1.0; Data Migration Design v1.0"],
    ["Assumptions", f"Month 1 starts {START.strftime('%d %B %Y')} (expected project start in the SOW); SvC goes live with the S/4HANA 2025 production conversion; agile build: 2-week sprints, each SOW build sprint = two 2-week sprints ending with a business playback"],
], [1.5, 5.5], size=8.5)

D.h("1. Summary", 1)
D.body(f"The SOW uses a hybrid approach: each phase ends with a gate at which the City accepts the named deliverables, and the build is agile – 2-week sprints planned "
       f"from the prioritised backlog and the WRICEF inventory, a sprint review with key users after every sprint and a business playback with the BPD owners after the "
       f"foundation and after each SOW sprint. For SvC this means {sum(len(v) for v in WS.values())} fit-to-standard workshops in Discover (M2–M3), signed BPDs and configuration design at the Design gate "
       f"(end of M5), a foundation build that starts in Design on signed BPDs, three build sprints in M6–M8 delivering the {len(CONS)} BPDs and the agreed "
       f"developments (up to {len(DEV)}), then SIT1, SIT2 and a City-led UAT before go-live with S/4HANA in M13 and three months of hypercare.")
D.figure(FIG, "Figure 1 – Implementation plan", 7.0)

D.h("2. Phases (SOW)", 1)
D.table(["Phase", "Months", "Calendar (indicative)", "SvC content"], [[p[0], p[1], f"{cal(p[2])} – {cal(p[3] - 0.03)}", p[4]] for p in PHASES], [0.9, 0.7, 1.3, 4.1], size=7.6)

D.h("3. Phase Gates and Milestones", 1)
D.table(["ID", "Month", "Calendar", "Gate / milestone"], [[m[0], f"{m[1]:g}", cal(m[1]), m[2]] for m in MILESTONES], [0.5, 0.6, 0.9, 5.0], size=8)

D.h("4. Discover – Workshops and Sign-offs", 1)
rows = []
for x in CONS:
    rows.append([x[0], x[1], len(WS[x[0]]), f"{sum(float(w[3].split()[0]) for w in WS[x[0]]):g} h", "Wave 1 (months 2–3)" if x[5] == 1 else "Wave 2 (months 2.75–3.75)", x[3]])
D.table(["BPD", "Title", "Workshops", "Hours", "Schedule", "Approver"], rows, [0.6, 2.4, 0.7, 0.6, 1.5, 1.2], size=7.6)
for txt in [
    "Questionnaires sent two weeks before each BPD's first workshop; answers due one week before.",
    "Each BPD ends with a playback; BPD documents are signed at the Design gate together with the integration architecture and the WRICEF inventory.",
    "In parallel: tenant provisioning (SvC DEV / TEST / PRD, Integration Suite, Identity Services), SAP enablement tickets (custom logic, service orders, generative AI), interface testing register.",
]:
    D.bullet(txt)

D.h("5. Build Plan – Foundation Build and Sprints 1–3", 1)
D.body("The foundation build starts in Design on the signed wave-1 BPDs; sprints 1–3 in Deliver complete the configuration and the developments agreed in the WRICEF inventory. "
       "Each sprint is two 2-week iterations and ends with a review with the City key users. Developments not agreed under the SOW are replaced by the documented no-development options.")
for st in ("Foundation build", "Sprints 1–3"):
    s_, e_ = STAGES[st]
    D.h(f"{st} (months {s_:g}–{e_:g})", 2)
    D.table(["Development", "Type", "Name", "Complexity"], [[d, DEV[d][1], DEV[d][2], DEV[d][5]] for d in DEV_PI[st]], [1.0, 0.6, 4.2, 1.2], size=7.6, bold_col=3, bold_vals=("High",))
D.table(["Stage", "BPD features built"], [
    ["Foundation build", "BPD-01 customer and account master; BPD-02 moves; BPD-03 contact center and case framework; BPD-05 payments and collections (core); SAP utilities integration packages; initial-load rehearsal"],
    ["Sprints 1–3", "BPD-04 billing and corrections; BPD-06 metering, AMI and service orders (S/4HANA Service → PM → Clevest); BPD-07 regulatory cases; BPD-08 communications and self-service; partner integrations; interaction-history migration"],
], [1.2, 5.8], size=7.8)

D.h("6. Agile Delivery in the Build – Sprints and Playbacks", 1)
D.body("Discover and Design are gated; the build (foundation in Design, SOW sprints 1–3 in Deliver) runs in ten 2-week sprints with the ceremonies below. Each SOW sprint is "
       "two 2-week sprints, so the City sees working software every two weeks and accepts a business increment every four weeks.")
D.h("6.1 Build sprint calendar", 2)
D.table(["Sprint", "Stage", "Weeks", "Months", "Ends with"], [[b[0], b[1], f"W{b[2]}–W{b[3]}", f"{W2M(b[2]):.1f}–{W2M(b[3] + 1):.1f}", b[4]] for b in BUILD_SPRINTS],
        [0.6, 1.9, 0.9, 0.9, 2.7], size=7.6)
D.h("6.2 Business playbacks", 2)
D.table(["Playback", "After sprint", "Content", "Audience", "Outcome"], [list(p) for p in PLAYBACKS], [0.8, 0.6, 2.9, 1.3, 1.4], size=7.4)
D.h("6.3 Ceremonies", 2)
D.table(["Ceremony", "When", "Who", "Purpose"], [list(c) for c in CEREMONIES], [1.3, 1.6, 1.8, 2.3], size=7.4)
D.h("6.4 Roles and artefacts", 2)
D.table(["Role", "Filled by", "Responsibility"], [list(r) for r in AGILE_ROLES], [1.6, 2.2, 3.2], size=7.6)
D.table(["Artefact", "Content"], [list(a) for a in ARTEFACTS], [1.6, 5.4], size=7.6)
for t in [
    "Scope is fixed at the Design gate by the agreed WRICEF inventory; within it, product owners re-prioritise stories at every sprint planning. New scope goes through change control.",
    "Rejected stories go back to the backlog with the reason; a playback finding that changes scope becomes a change request.",
    "Agile ceremonies continue in test: daily defect triage in SIT and UAT, with weekly review of the defect burn-down.",
]:
    D.bullet(t)

D.h("7. Test, Migration and Deployment Timeline", 1)
D.table(["Activity", "Months", "Exit"], [
    ["Sprint reviews and business playbacks PB1–PB4", "4–8.75", "Stories accepted every 2 weeks; increment accepted every 4 weeks"],
    ["Configuration and functional unit testing", "4–8.75", "Unit test reports accepted"],
    ["Mock 1", "7.5–8.5", "Load runs end to end"],
    ["SIT1 (4 weeks) on the converted QAS", "8.75–9.75", "No open P1 / P2"],
    ["SIT2 (4 weeks) with partners, after DR1", "10–11", "All E2E scenarios pass; SIT completion report"],
    ["Performance and security testing", "10–11", "NFRs met; no high findings"],
    ["Mock 2", "10.5–11", "100 % counts reconciled"],
    ["UAT (5 weeks, City-led) after DR2", "11.25–12.5", "No open P1 / P2; 8 BPD acceptances"],
    ["Business readiness and mock cutover", "12–13", "Within cutover window"],
    ["Production conversion, freeze, go-live", "13–14", "Smoke tests pass"],
    ["Hypercare", "14–17", "Exit criteria met; final acceptance"],
], [3.2, 1.2, 2.6], size=7.8)

D.h("8. Team Structure", 1)
D.table(["Role / team", "Staffing", "Responsibility"], [list(t) for t in TEAMS], [1.9, 2.8, 2.3], size=7.6)

D.h("9. Governance", 1)
D.table(["Forum", "Frequency", "Participants", "Purpose"], [list(g) for g in GOV], [1.5, 1.5, 1.9, 2.1], size=7.8)

D.h("10. Deliverables (SOW)", 1)
D.table(["Deliverable", "Responsibility", "Due (month)", "Approval"], [[d[0], d[1], f"{d[2]:g}", d[3]] for d in DELIV], [3.0, 1.6, 0.8, 1.6], size=7.6)

D.h("11. Training and Change Management", 1)
for txt in [
    "OCM strategy and communications plan in Discover; change impact assessment per BPD and training strategy at the Design gate.",
    "Training plan with design and curriculum, and end-user training materials, during Deliver (rewritten SOPs as material).",
    "Train the trainer (key users) from month 11.75; end-user training by role (CSR, supervisor, billing, collections, metering, field) before go-live, with integrator support.",
    "Key users become floor support at go-live and during hypercare.",
]:
    D.bullet(txt)

D.h("12. RAID Log (initial)", 1)
D.table(["Type", "Item", "Mitigation / owner"], [list(r) for r in RAID], [0.5, 3.6, 2.9], size=7.6)
D.body("R = risk, A = assumption, D = dependency. Maintained weekly by the PMO.")
D.save(OUT)
print(OUT)
