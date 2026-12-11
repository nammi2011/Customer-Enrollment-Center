# -*- coding: utf-8 -*-
"""NNWW - Development Build Plan (v1.1) for all 22 SCv2 developments, plus an Excel build tracker.

Aligned with the Project Plan v1.1 / SOW (foundation build = Design phase, months 4–6; build sprints 1–3 = Deliver, months 6–8.75) and the
Technical Design Index (dependencies, open points, test cases). Effort values are estimates (±30 %) in person-days.
Weeks are counted from project start (week 1 = contract award).

Usage: python build_nnww_scv2_build_plan.py
"""
import os, sys, collections
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
os.environ.setdefault("NNWW_SC_LEGACY", "1")  # superseded SC-era document: keeps its SC data (Development Register v1.0)
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


IX = load("build_nnww_scv2_tdd_index.py", "# ------------------------------------------------------------------ document")
PP = load("build_nnww_scv2_project_plan.py", "# ---------------------------------------------------------------- gantt figure")
BrandedDoc, SC = IX["BrandedDoc"], IX["SC"]
ROWS = {r["id"]: r for r in IX["ROWS"]}
DEPS = IX["DEPS"]
OUT = os.path.join(SC, "NNWW_SCv2_Development_Build_Plan_v1.1.docx")
OUT_X = os.path.join(SC, "NNWW_SCv2_Development_Build_Tracker_v1.1.xlsx")
FIG = os.path.join(SC, "figures_scv2", "fig_build_plan_gantt.png")

# ------------------------------------------------------------------ iterations (2 weeks) – SOW: foundation build in Design, sprints 1–3 in Deliver
FB, SP = "Foundation build", "Sprints 1–3"
ITER = [(f"F{k + 1}", FB, 14 + 2 * k, 15 + 2 * k) for k in range(4)] + \
       [(f"{1 + k // 2}{'ab'[k % 2]}", SP, 22 + 2 * k, 23 + 2 * k) for k in range(6)]
# business playback at the end of the foundation and of each SOW build sprint (every 2-week sprint ends with a sprint review)
PLAYBACK = {4: "Playback 1 (foundation; Design gate input)", 6: "Playback 2 (SOW sprint 1)", 8: "Playback 3 (SOW sprint 2)", 10: "Playback 4 (SOW sprint 3; build complete G5)"}
IT = {i + 1: it for i, it in enumerate(ITER)}          # index 1..10; each SOW sprint = two iterations


def iname(i):
    return f"Sprint {IT[i][0]}"


def weeks(a, b):
    return f"W{IT[a][2]}–W{IT[b][3]}"


# ------------------------------------------------------------------ plan per development
# id: (start iteration, end iteration, build team, effort (cfg, abap, integ, scv2, unit, fut), contingent)
PLAN = {
    "SC-X03": (1, 2, "Team A + Integration", (2, 5, 6, 4, 3, 2), False),
    "SC-I05": (1, 2, "Integration", (1, 3, 5, 2, 2, 1), False),
    "SC-E06": (1, 1, "Team D", (1, 3, 0, 0, 1, 1), False),
    "SC-E01": (1, 4, "Team A", (3, 18, 0, 1, 5, 3), False),
    "SC-E02": (2, 4, "Team A + Integration", (2, 10, 3, 0, 3, 2), False),
    "SC-E03": (2, 3, "Team B + Integration", (1, 6, 3, 1, 2, 2), False),
    "SC-X02": (2, 3, "Team B + Integration", (1, 0, 3, 3, 1, 1), False),
    "SC-X04": (3, 4, "Team B + Integration", (1, 0, 4, 5, 2, 2), False),
    "SC-E07": (3, 4, "Team A", (1, 4, 0, 0, 1, 1), True),
    "SC-I01": (3, 4, "Team B", (4, 0, 0, 3, 2, 2), False),
    "SC-E05": (6, 6, "Team D", (1, 3, 0, 1, 1, 1), False),
    "SC-E04": (6, 7, "Team A", (1, 6, 2, 0, 2, 1), True),
    "SC-I04": (6, 7, "Integration + Team B", (1, 8, 7, 1, 3, 2), False),
    "SC-I03": (6, 8, "Team D + Integration", (8, 0, 8, 2, 3, 3), False),
    "SC-I02": (6, 9, "Integration + Team C", (2, 3, 18, 0, 4, 3), False),
    "SC-X01": (6, 8, "Team B + Integration", (2, 6, 5, 4, 3, 2), False),
    "SC-C02": (6, 7, "Data migration", (3, 12, 0, 0, 2, 2), False),
    "SC-I06": (7, 9, "Integration + Team A", (2, 2, 17, 0, 4, 3), False),
    "SC-W01": (7, 9, "Team C + Integration", (2, 10, 4, 3, 3, 2), False),
    "SC-C01": (7, 9, "Data migration", (2, 16, 0, 1, 3, 2), False),
    "SC-F01": (8, 9, "Team C + Integration", (2, 0, 3, 3, 1, 1), False),
    "SC-R01": (8, 9, "Team B", (1, 4, 0, 5, 1, 1), False),
}
assert sorted(PLAN) == sorted(ROWS)
PI_OF = {i: IT[i][1] for i in IT}
for pi, devs in PP["DEV_PI"].items():                   # consistency with the Project Plan
    for d in devs:
        assert PI_OF[PLAN[d][0]] == pi and PI_OF[PLAN[d][1]] == pi, (d, pi)
DEP_IDS = [("SC-E01", "SC-E06"), ("SC-E02", "SC-X03"), ("SC-E03", "SC-X03"), ("SC-E07", "SC-I05"), ("SC-X04", "SC-X03"),
           ("SC-I06", "SC-I04"), ("SC-I06", "SC-E01"), ("SC-I06", "SC-E02"), ("SC-W01", "SC-X01"), ("SC-C01", "SC-C02"), ("SC-I03", "SC-X03")]
for a, b in DEP_IDS:                                    # predecessor must start earlier (or finish no later)
    assert PLAN[b][0] <= PLAN[a][0] and PLAN[b][1] <= PLAN[a][1], (a, b)

SKILLS = ["Functional / configuration", "ABAP / BRFplus / CDS", "Integration (CPI / APIM)", "SCv2 extensibility / SAC", "Unit test", "Functional unit test + docs"]
EXTRA = [("SC-X01", "13 Adobe letter forms – clean-up / rebuild (S/4)", "ABAP / BRFplus / CDS", 26, 6, 8),
         ("All", "Architecture runway: Integration Suite tenants, Cloud Connector, security material, transport routes", "Integration (CPI / APIM)", 10, 1, 2),
         ("All", "ATC / code-review and transport management", "ABAP / BRFplus / CDS", 8, 1, 9)]


def effort(d):
    return sum(PLAN[d][3])


TOTAL = sum(effort(d) for d in PLAN) + sum(e[3] for e in EXTRA)

STAGES = [
    ("1", "Design walkthrough", "Developer and functional owner walk through the TDD; confirm Definition of Ready", "½ day"),
    ("2", "Build", "Configure / develop per TDD in DEV; daily stand-up in team", "Per plan"),
    ("3", "Unit test", "ABAP Unit / iFlow simulation / API tests per TDD unit-test plan", "In build"),
    ("4", "Code review + ATC", "Peer review; ATC clean-core checks; iFlow / API security review", "½–1 day"),
    ("5", "Functional unit test (FUT)", "Functional owner executes FS test cases in DEV / QAS with test data", "Per plan"),
    ("6", "Transport to QAS", "Via CAB (weekly); SCv2 tenant transport; TMS for Integration Suite", "Weekly"),
    ("7", "Sprint review / demo", "Demonstrated to the BPD product owner and key users; story accepted; register updated", "End of sprint"),
    ("8", "Business playback", "Development shown in an end-to-end business scenario with the BPD owners; increment accepted", "End of foundation / SOW sprint"),
]
DOR = ["TDD approved (register status 'Approved') or approved with listed open points not blocking build",
       "Blocking open points closed (see §6)", "DEV access and technical users available; partner test endpoint or stub available",
       "Test data identified for FS test cases", "Story in backlog with acceptance criteria (enabler story)"]
DOD = ["Built per TDD; deviations logged and TDD updated", "ABAP Unit / iFlow tests green; ATC no priority 1 / 2 findings",
       "Peer review done; no card data or personal data in logs / URLs", "FS test cases passed in FUT; evidence stored",
       "Transported to QAS; configuration documented (CDD)", "Accepted by the product owner in the sprint review; register and tracker updated"]
BLOCKING = [
    ("SC-E01", "Released S/4 move hook in target release; PM order types per action", "Sprint F1"),
    ("SC-E02", "Hook suitability (ES_ISU_C4C_MOVE_EDIT); deposit / backdating rules", "Sprint F2"),
    ("SC-E03", "Final alert list and wording (BPD-03 workshop 5)", "Sprint F2"),
    ("SC-E04 / SC-E07", "SAP confirmation (divisions) / workshop decision on address defaults – build only if needed", "Sprint F3 / 1a"),
    ("SC-I01", "Contact-centre vendor selected; widget available", "Sprint F3 (else stub)"),
    ("SC-I02", "IVR vendor and function list; verification method", "Sprint 1a"),
    ("SC-I03", "S/4HANA Service licence and Maintenance Service for Utilities configuration", "Sprint 1a"),
    ("SC-I05", "Address-validation provider and licence", "Sprint F1"),
    ("SC-I06 / SC-F01", "SEW API contract; SEW payment session / hosted page", "Sprints 1b / 2a"),
    ("SC-X01", "Letter catalogue confirmed (BPD-08 workshop 1)", "Sprint 1a"),
    ("SC-W01", "Approval thresholds and approvers (NNWW Finance)", "Sprint 1b"),
    ("SC-C01 / SC-C02", "Staging platform; CRM process types in scope; CVI progress", "Sprint 1a"),
]
CRIT = [
    ("SC-X03 → SC-E02 / SC-E03 / SC-X04 / SC-I03", "Extension fields first (sprints F1–F2); everything using NNWW attributes follows"),
    ("SC-E06 → SC-E01 → SC-I06", "AMI indicator → move service-order determination → SEW portal moves; SC-E01 is the largest single build (30 days)"),
    ("SC-I04 → SC-I06", "Event interface reused for portal move exceptions"),
    ("SC-C02 → SC-C01 → mock 1", "Initial load before history migration; mock 1 in sprint 3 (W32–W33) feeds SIT1 data"),
    ("SC-I02 / SC-I06 (High)", "Partner-dependent and longest integration builds (4 and 3 sprints) – end in sprint 3, no slack before build complete (gate G5, SIT1 start)"),
]
RISKS = [
    ("S/4 move hook not available in target release", "SC-E01 / SC-E02 re-designed to fallback (asynchronous event)", "Confirm in sprint F1 spike; fallback already designed"),
    ("Partner vendors late (contact centre, IVR, SEW)", "SC-I01 / SC-I02 / SC-I06 / SC-F01 slip", "Build against stubs / mock APIs; contract-first API design"),
    ("ABAP capacity peak in sprints 1–3 (W01, C01, C02, X01 forms)", "Sprints 1b–2b overloaded", "Second ABAP developer in sprints 1–3 (see §5); forms can start in sprint 1a"),
    ("Contingent developments needed late", f"SC-E04 / SC-E07 add {effort('SC-E04') + effort('SC-E07')} days", "Decisions by sprint F3; capacity reserved"),
    ("S/4 QAS not ready for FUT", "FUT delayed", "FUT in DEV with test data; QAS refresh planned with S/4 programme"),
]

# ------------------------------------------------------------------ capacity per PI and skill
cap = collections.defaultdict(lambda: [0.0] * len(SKILLS))
for d, (s, e, team, eff, cont) in PLAN.items():
    for k, v in enumerate(eff):
        cap[PI_OF[s]][k] += v
SK_IDX = {s: i for i, s in enumerate(SKILLS)}
for dev, txt, skill, days, s, e in EXTRA:
    span = [i for i in range(s, e + 1)]
    for pi in (FB, SP):
        share = sum(1 for i in span if PI_OF[i] == pi) / len(span)
        cap[pi][SK_IDX[skill]] += days * share
BUILD_DAYS = {FB: 40, SP: 60}                          # 10 working days per iteration: 4 (foundation) and 6 (sprints 1–3)

# ------------------------------------------------------------------ gantt figure
TC = {"Enhancement": "#2F5F8F", "Interface": "#C07A12", "Extension": "#1B8A4C", "Workflow": "#8E44AD", "Form / page": "#8E44AD", "Report": "#6E9F2A", "Conversion": "#6B716D"}
order = sorted(PLAN, key=lambda d: (PLAN[d][0], PLAN[d][1], d))
fig, ax = plt.subplots(figsize=(15, 8.6), dpi=170)
n = len(order)
ax.set_xlim(0.5, 12.6); ax.set_ylim(-0.8, n + 0.9); ax.invert_yaxis()
for i in (5, 6, 9, 10):
    ax.axvspan(i - 0.5, i + 0.5, color="#F1F2F1", zorder=0)
for i, pb in PLAYBACK.items():
    ax.axvline(i + 0.5, color="#C07A12", lw=1.0, ls=":")
    ax.text(i + 0.5, n + 0.1, pb.split(" (")[0].replace("Playback", "PB"), ha="center", fontsize=7.5, color="#C07A12", fontweight="bold")
ax.axvline(4.5, color="#0F5132", lw=1.4, ls="--")
for y, d in enumerate(order):
    s, e, team, eff, cont = PLAN[d]
    col = TC[ROWS[d]["type"]]
    ax.add_patch(FancyBboxPatch((s - 0.45, y - 0.32), e - s + 0.9, 0.64, boxstyle="round,pad=0.01,rounding_size=0.08",
                                fc=col, ec=col, alpha=0.35 if cont else 0.9, lw=1.2, ls="--" if cont else "-"))
    ax.text(s - 0.38, y, d, va="center", fontsize=7, color="white" if not cont else "#1C1F1D", fontweight="bold")
    ax.text(e + 0.52, y, f"{ROWS[d]['title']}{' (contingent)' if cont else ''} · {effort(d)} d", va="center", fontsize=7, color="#1C1F1D")
ax.set_xticks(range(1, 11))
ax.set_xticklabels([f"{iname(i)}\nW{IT[i][2]}–{IT[i][3]}" for i in range(1, 11)], fontsize=7.5)
ax.set_yticks([])
ax.text(2.5, -0.55, "Foundation build – Design phase (M4–M5)", ha="center", fontsize=9, fontweight="bold", color="#0F5132")
ax.text(7.5, -0.55, "Build sprints 1–3 – Deliver phase (M6–M8)", ha="center", fontsize=9, fontweight="bold", color="#0F5132")
for i, lab in ((5.5, "SOW sprint 1"), (7.5, "SOW sprint 2"), (9.5, "SOW sprint 3 (mock 1)")):
    ax.text(i, n + 0.5, lab, ha="center", fontsize=7.5, color="#6B716D")
for sp in ("top", "right", "left"):
    ax.spines[sp].set_visible(False)
handles = [plt.Rectangle((0, 0), 1, 1, color=c) for c in ("#2F5F8F", "#C07A12", "#1B8A4C", "#8E44AD", "#6E9F2A", "#6B716D")]
ax.legend(handles, ["Enhancement", "Interface", "Extension", "Workflow / form", "Report", "Conversion"], loc="lower center", bbox_to_anchor=(0.5, -0.13), ncol=6, fontsize=8, frameon=False)
ax.set_title("Development build schedule by 2-week sprint (dashed = contingent; PB = business playback; effort in person-days)", fontsize=11, fontweight="bold", loc="left", color="#1C1F1D")
fig.savefig(FIG, bbox_inches="tight", facecolor="white")
plt.close(fig)

# ------------------------------------------------------------------ document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Development Build Plan", f"v1.1  |  {DATE}")
D.title("Development Build Plan – SAP Service Cloud V2", "Schedule, effort, teams and quality gates for all 22 developments",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Version", "Description", "Date", "Author"], [["1.0", "Build plan aligned with Project Plan v1.0 and Technical Design Index v1.0", "26 September 2026", "Nammiai"], ["1.1", "Re-planned to the SOW: agile build in 2-week sprints – foundation sprints F1–F4 in Design (M4–M5), SOW build sprints 1–3 as sprints 1a–3b in Deliver (M6–M8); sprint review after each sprint, business playbacks PB1–PB4; Project Plan v1.1", DATE, "Nammiai"]], [0.8, 3.6, 1.3, 1.3], size=8)

D.h("1. Purpose and Scope", 1)
D.body("This plan schedules the build of all 22 NNWW Service Cloud V2 developments (7 enhancements, 6 interfaces, 4 extensions, 1 workflow, 1 form / page, 1 report, 2 conversions) in the agile build of the Project Plan (ten 2-week sprints with sprint reviews and four business playbacks), with effort, team assignment, dependencies, entry / exit criteria and capacity. Configuration of standard SCv2 functions is planned in the Configuration Guide and is not part of this plan.")
D.table(["Item", "Value"], [
    ["Build window", f"Foundation build {weeks(1, 4)} (Design, months 4–6) and build sprints 1–3 {weeks(5, 10)} (Deliver, months 6–8.75); build complete = gate G5 (SIT1 start)"],
    ["Cadence", "2-week sprints: F1–F4 in the foundation build; each SOW build sprint = two 2-week sprints (1a/1b, 2a/2b, 3a/3b). Every sprint ends with a sprint review (demo, story acceptance); the foundation and each SOW sprint end with a business playback (PB1–PB4)"],
    ["Developments", f"{len(PLAN)} ({sum(1 for p in PLAN.values() if p[4])} contingent: SC-E04, SC-E07)"],
    ["Total estimated effort", f"{TOTAL} person-days (±30 %), incl. letter forms, runway and code review"],
    ["Sources", "Project Plan v1.1 (stage allocation), Technical Design Index v1.0 (dependencies, open points), FS / TDD per development"],
], [1.6, 5.4], size=8)

D.h("2. Sprint Calendar and Playbacks", 1)
D.table(["Sprint", "Stage", "Weeks", "Focus", "Ends with"], [[iname(i), IT[i][1], f"W{IT[i][2]}–W{IT[i][3]}",
        {1: "Foundation: extension fields, address validation, AMI indicator; start move determination", 2: "Move validations, alerts, mashups", 3: "Custom logic, CTI, address logic", 4: "Finish wave-1 builds; FUT", 5: "Sprint 1: SIT setup and SSO; hardening; letter forms start",
         6: "Event interface, service orders, IVR, letters, initial load", 7: "SEW APIs, approval workflow, history migration", 8: "Card payment, analytics", 9: "Finish wave-2 builds; FUT", 10: "Mock 1, build complete (G5)"}[i], PLAYBACK.get(i, "Sprint review")] for i in range(1, 11)],
        [0.8, 1.0, 0.9, 2.7, 1.6], size=7.4)
D.h("2.1 Sprint ceremonies in the build", 2)
D.table(["Ceremony", "When", "Developments view"], [
    ["Sprint planning", "Day 1 (2 h)", "Developments and enabler stories meeting the Definition of Ready are committed with the configuration stories of the same BPD"],
    ["Daily stand-up", "Daily 15 min", "Per build team; blockers on partner endpoints and open points raised to the scrum of scrums"],
    ["Backlog refinement", "Mid-sprint", "TDD walkthroughs and test data for the next sprint's developments"],
    ["Sprint review", "Last day (2 h)", "Each development completed in the sprint demonstrated and accepted by the product owner"],
    ["Business playback", "End of F4, 1b, 2b, 3b (3 h)", "Developments shown inside end-to-end BPD scenarios with configuration; increment accepted by the BPD owners"],
    ["Retrospective", "Last day (1 h)", "Build process, ATC findings and review lead times"],
], [1.3, 1.5, 4.2], size=7.4)
D.body("Product owners may re-order stories within the agreed WRICEF inventory at each sprint planning; a development not accepted at a review returns to the backlog, and a playback finding that changes scope becomes a change request.")

D.h("3. Build Schedule", 1)
D.figure(FIG, "Figure 1 – Development build schedule", width=7.0)
D.table(["ID", "Development", "Sprints", "Weeks", "Build team", "Effort (d)"],
        [[d, ROWS[d]["title"] + (" (contingent)" if PLAN[d][4] else ""), f"{iname(PLAN[d][0])}–{iname(PLAN[d][1])}", weeks(PLAN[d][0], PLAN[d][1]), PLAN[d][2], effort(d)] for d in order],
        [0.65, 2.55, 1.05, 0.95, 1.35, 0.45], size=7.2)

D.h("4. Effort Estimate", 1)
D.table(["ID", "Config", "ABAP / BRF / CDS", "CPI / APIM", "SCv2 / SAC", "Unit test", "FUT + docs", "Total"],
        [[d, *PLAN[d][3], effort(d)] for d in sorted(PLAN, key=lambda d: (IX["ORDER"][d[3]], d))] +
        [[e[0], "—", e[3] if "ABAP" in e[2] else "—", e[3] if "Integration" in e[2] else "—", "—", "—", "—", e[3]] for e in EXTRA] +
        [["Total", *[round(sum(PLAN[d][3][k] for d in PLAN) + sum(e[3] for e in EXTRA if e[2] == SKILLS[k])) for k in range(6)], TOTAL]],
        [0.9, 0.7, 1.1, 0.9, 0.9, 0.8, 0.9, 0.8], size=7.2)
D.body("; ".join(f"{e[0]}: {e[1]} ({e[3]} d, {iname(e[4])}–{iname(e[5])})" for e in EXTRA), bold_lead="Additional items:")
D.body("Estimates assume the TDD designs, SAP standard packages and partner APIs as described; ±30 % until blocking open points are closed. Contingent items are included in the total.", bold_lead="Basis:")

D.h("5. Teams and Capacity", 1)
D.table(["Skill", "Foundation effort (d)", "Foundation FTE", "Sprints 1–3 effort (d)", "Sprints 1–3 FTE"],
        [[s, round(cap[FB][k]), f"{cap[FB][k] / BUILD_DAYS[FB]:.1f}", round(cap[SP][k]), f"{cap[SP][k] / BUILD_DAYS[SP]:.1f}"] for k, s in enumerate(SKILLS)] +
        [["Total", round(sum(cap[FB])), f"{sum(cap[FB]) / BUILD_DAYS[FB]:.1f}", round(sum(cap[SP])), f"{sum(cap[SP]) / BUILD_DAYS[SP]:.1f}"]],
        [2.4, 1.1, 1.0, 1.1, 1.0], size=7.6)
D.body(f"FTE = effort ÷ build days per stage ({BUILD_DAYS[FB]} foundation, {BUILD_DAYS[SP]} sprints 1–3). Development FTE is in addition to the configuration work of the BPD teams.", bold_lead="Note:")
D.table(["Team (Project Plan)", "Developments built"], [[t, ", ".join(sorted(d for d in PLAN if t.split(" –")[0].replace("Team ", "Team ") in PLAN[d][2] or (t.startswith("Integration") and "Integration" in PLAN[d][2]) or (t.startswith("Data") and "Data" in PLAN[d][2])))]
        for t in ("Team A – Customer & Moves", "Team B – Contact Center & Cases", "Team C – Billing & Collections", "Team D – Field & Metering", "Integration team", "Data migration team")],
        [2.2, 4.8], size=7.4)

D.h("6. Dependencies, Critical Path and Blocking Open Points", 1)
D.table(["Critical chain", "Why it matters"], [list(x) for x in CRIT], [2.6, 4.4], size=7.4)
D.h("6.1 Dependencies (from Technical Design Index)", 2)
D.table(["Development", "Depends on", "Reason"], [list(x) for x in DEPS], [1.0, 1.7, 4.3], size=7.2)
D.h("6.2 Open points that must close before build starts", 2)
D.table(["Development", "Blocking open point", "Needed by"], [list(x) for x in BLOCKING], [1.2, 4.3, 1.5], size=7.4)

D.h("7. Build Process per Development", 1)
D.table(["Stage", "Activity", "Content", "Duration"], [list(x) for x in STAGES], [0.5, 1.6, 3.9, 1.0], size=7.4)
D.h("7.1 Definition of Ready", 2)
for x in DOR:
    D.bullet(x)
D.h("7.2 Definition of Done", 2)
for x in DOD:
    D.bullet(x)

D.h("8. Environments and Transports", 1)
D.table(["Component", "Build", "FUT / SIT", "Transport"], [
    ["S/4HANA Utilities", "DEV", "QAS", "CTS; weekly CAB from sprint F3"],
    ["SAP Service Cloud V2", "Test tenant (build area)", "Test tenant", "Tenant transport to production before cutover"],
    ["Integration Suite (CPI / APIM)", "DEV tenant", "TST tenant", "SAP Cloud Transport Management"],
    ["SAP Analytics Cloud", "SCv2 SAC (test)", "SCv2 SAC (test)", "Content export / import"],
    ["Partner systems", "Stubs / mock APIs", "Partner test environments (booked in Design)", "—"],
], [1.8, 1.5, 1.8, 1.9], size=7.6)

D.h("9. Milestones", 1)
D.table(["Milestone", "Week", "Criteria"], [
    ["Build start", f"W{IT[1][2]}", "Wave-1 BPDs played back (Discover); DoR met for sprint F1 items"],
    ["Playback 1 / wave-1 build complete", f"W{IT[4][3]}", "10 foundation developments done (DoD) and accepted at Playback 1; Design gate G4"],
    ["Playback 2", f"W{IT[6][3]}", "SOW sprint 1 increment accepted by the BPD owners"],
    ["Playback 3", f"W{IT[8][3]}", "SOW sprint 2 increment accepted by the BPD owners"],
    ["Letter forms ready", f"W{IT[8][3]}", "13 forms produced from SC-X01 in QAS"],
    ["Wave-2 build complete", f"W{IT[9][3]}", "12 sprint developments done (DoD)"],
    ["Mock 1", f"W{IT[10][2]}–W{IT[10][3]}", "SC-C02 + SC-C01 end to end (Data Migration Design)"],
    ["Playback 4 / build complete (G5)", f"W{IT[10][3]}", "All agreed developments in QAS; FUT passed; accepted at Playback 4; SIT1 start"],
], [1.7, 0.9, 4.4], size=7.6)

D.h("10. Risks", 1)
D.table(["Risk", "Impact", "Mitigation"], [list(x) for x in RISKS], [2.2, 2.2, 2.6], size=7.4)

D.h("11. Tracking and Reporting", 1)
for x in ["Excel tracker NNWW_SCv2_Development_Build_Tracker_v1.1.xlsx: one row per development and stage with planned sprint, status and evidence link",
          "Status reported in the weekly RAID review and at each sprint review and business playback; register (Development Design Register) updated at DoD",
          "Burn-up of development effort per stage shown at sprint reviews"]:
    D.bullet(x)
D.table(["Role", "Name", "Date"], [["NNWW IT lead", "[Name]", "[Date]"], ["Scrum master / delivery lead", "[Name]", "[Date]"], ["Nammiai solution architect", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
D.save(OUT)
print(OUT)

# ------------------------------------------------------------------ tracker workbook
wb = openpyxl.Workbook()
HDR_FILL, HFONT = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)


def sheet(ws, hdr, wid, rows):
    for j, (h, w) in enumerate(zip(hdr, wid), start=1):
        c = ws.cell(row=1, column=j, value=h); c.fill, c.font = HDR_FILL, HFONT
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    for i, r in enumerate(rows, start=2):
        for j, v in enumerate(r, start=1):
            c = ws.cell(row=i, column=j, value=v); c.font = Font(name="Segoe UI", size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(hdr))}{len(rows) + 1}"


ws = wb.active; ws.title = "Schedule"
sheet(ws, ["ID", "Development", "Type", "Complexity", "Build team", "Start", "End", "Weeks", "Effort (d)", "Contingent", "Test cases", "Status", "% complete", "Comments"],
      [9, 38, 13, 11, 24, 9, 9, 12, 10, 11, 10, 14, 11, 30],
      [[d, ROWS[d]["title"], ROWS[d]["type"], ROWS[d]["cx"], PLAN[d][2], iname(PLAN[d][0]), iname(PLAN[d][1]), weeks(PLAN[d][0], PLAN[d][1]), effort(d),
        "Yes" if PLAN[d][4] else "No", ROWS[d]["tests"], "Not started", 0, ""] for d in order])
ws2 = wb.create_sheet("Stages")
srows = []
for d in order:
    s, e = PLAN[d][0], PLAN[d][1]
    plan_it = {"1": s, "2": s, "3": e, "4": e, "5": e, "6": e, "7": e, "8": max(k for k in PLAYBACK if k >= e)}
    for st in STAGES:
        srows.append([d, ROWS[d]["title"], st[0], st[1], iname(plan_it[st[0]]), "Not started", "", ""])
sheet(ws2, ["ID", "Development", "Stage", "Activity", "Planned sprint", "Status", "Evidence link", "Comments"], [9, 38, 7, 26, 12, 14, 36, 30], srows)
for w_, col, n_ in ((ws, "L", len(order)), (ws2, "F", len(srows))):
    dv = openpyxl.worksheet.datavalidation.DataValidation(type="list", formula1='"Not started,In progress,Blocked,Done"', allow_blank=True)
    w_.add_data_validation(dv); dv.add(f"{col}2:{col}{n_ + 1}")
ws3 = wb.create_sheet("Blocking Open Points")
sheet(ws3, ["Development", "Blocking open point", "Needed by", "Owner", "Status", "Resolution"], [16, 70, 22, 18, 12, 40], [[*b, "", "Open", ""] for b in BLOCKING])
ws4 = wb.create_sheet("Capacity")
sheet(ws4, ["Skill", "Foundation effort (d)", "Foundation FTE", "Sprints 1–3 effort (d)", "Sprints 1–3 FTE"], [30, 16, 12, 16, 12],
      [[s, round(cap[FB][k]), round(cap[FB][k] / BUILD_DAYS[FB], 1), round(cap[SP][k]), round(cap[SP][k] / BUILD_DAYS[SP], 1)] for k, s in enumerate(SKILLS)])
wb.save(OUT_X)
print(OUT_X, TOTAL, "person-days", {pi: round(sum(v)) for pi, v in cap.items()})
