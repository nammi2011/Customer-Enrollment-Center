# -*- coding: utf-8 -*-
"""NNWW - Sprint Plan v1.1 (2-week iterations within the SOW phases) with the logical business-process flow, epics, features and user stories.

Sources (no new scope): SAFe backlog (8 epics, 28 features, 81 stories incl. 22 enabler stories), BPD catalogue
(waves, processes), Workshop Pack (workshops), Project Plan (PIs, milestones) and Development Build Plan (enabler
iterations). Story points are SAFe-normalised (1 point ≈ 1 ideal day). Weeks count from project start.
Architecture-runway enablers RW-xx are proposed additions to the backlog.

Usage: python build_nnww_scv2_sprint_plan.py
"""
import os, sys, textwrap, collections
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_alignment as _AL; _AL.hook_saves(legacy_data=True)  # planning data per earlier work item; SC IDs → master list D1–D9, G10–G12 in every saved file
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


PP = load("build_nnww_scv2_project_plan.py", "# ---------------------------------------------------------------- gantt figure")
BP = load("build_nnww_scv2_build_plan.py", "# ------------------------------------------------------------------ gantt figure")
FG = load("build_nnww_scv2_solution_design_figures.py", "# ---------------------------------------------------------------- Figure 1")
BL, CAT, SD, WS = PP["BL"], PP["CAT"], PP["SD"], PP["WS"]
BrandedDoc, SC = BP["BrandedDoc"], BP["SC"]
PLAN = BP["PLAN"]
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
BACKLOG = BL.build_backlog(CAT["CONSOLIDATED"], CAT["BYID"], PP["DEV"], PROC)
CONS = {c[0]: c for c in CAT["CONSOLIDATED"]}
OUT = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Sprint_Plan_v1.2.docx")
OUT_X = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Sprint_Backlog_v1.2.xlsx")
FIGDIR = os.path.join(SC, "figures_scv2")

# ------------------------------------------------------------------ sprint calendar
def sweeks(k):
    return "W1–W3" if k == 0 else f"W{2 * k + 2}–W{2 * k + 3}"      # SOW: Sprint 0 = Preparation (M1)


SPRINTS = {0: ("Preparation", "Mobilise", "Project charter, plan and kick-off; tenant requests; team onboarding; backlog loaded in tool; workshop schedule")}
PHASE = [(1, 5, "Discover", "Fit-to-standard workshops"), (6, 9, "Design", "Design sign-off and foundation build"), (10, 15, "Deliver", "Build sprints 1–3"),
         (16, 25, "Deliver", "SIT, UAT and readiness"), (26, 26, "Deploy", "Cutover and go-live")]
GOALS = {
    1: "Discover starts: solution workshops; backlog refinement of all epics; pre-workshop questionnaires out",
    2: "Wave-1 fit-to-standard workshops (BPD-01, BPD-02, BPD-03)",
    3: "Wave-1 workshops completed (BPD-02 … BPD-05); wave-2 workshops start (BPD-06)",
    4: "Wave-2 workshops (BPD-06, BPD-07, BPD-08); wave-1 playbacks",
    5: "Wave-2 playbacks; BPD playback sign-offs; Discover gate (G3); foundation-build planning",
    9: "Foundation sprint F4: Playback 1; Design gate (G4) – BPDs, CDDs, integration architecture and WRICEF inventory signed; sprint planning for SOW sprint 1",
    10: "SOW build sprint 1a: SIT setup and SSO; wave-2 configuration starts",
    15: "SOW build sprint 3b: mock 1; Playback 4; build complete (G5)",
    16: "SIT1 start on the converted QAS: test data from mock 1, E2E-01 … E2E-05",
    17: "SIT1 execution and defect fixing",
    18: "SIT1 fixes; DR1 refresh; SIT2 preparation",
    19: "SIT2 with partner systems (Sentryx, Clevest, SEW, Zoom IVR, PromisePay)",
    20: "SIT2 execution; UAT script walkthroughs BPD-01 … BPD-04",
    21: "SIT2 exit and SIT completion report (G6); performance and security testing; mock 2; UAT walkthroughs BPD-05 … BPD-08",
    22: "City-led UAT BPD-01 … BPD-04 after DR2; train the trainer",
    23: "UAT BPD-05 … BPD-08; train the trainer",
    24: "UAT completion and 8 BPD acceptances (G7); end-user training",
    25: "Business readiness and mock cutover; end-user training; cutover go / no-go",
    26: "Production conversion, freeze, cutover and go-live with S/4HANA (G8); hypercare M14–M16",
}
for a, b, pi, ph in PHASE:
    for k in range(a, b + 1):
        SPRINTS[k] = (pi, ph, GOALS.get(k, ""))
IT2S = lambda i: 5 + i                                    # build iteration (1..10) → sprint (6..15)
IP = set()                                                # no innovation & planning sprints in the SOW plan
# agile build: sprints 6-9 = foundation sprints F1-F4, 10-15 = SOW build sprints 1-3 as 1a/1b ... 3b
BNAME = {**{5 + k: f"F{k}" for k in range(1, 5)}, **{10 + k: f"{1 + k // 2}{'ab'[k % 2]}" for k in range(6)}}
PLAYBACK = {9: "Playback 1 – foundation increment shown in end-to-end scenarios of BPD-01, 02, 03 and 05; accepted by the BPD owners (input to the Design gate G4)",
            11: "Playback 2 – SOW sprint 1 increment walked through by the BPD owners; stories accepted, backlog re-prioritised",
            13: "Playback 3 – SOW sprint 2 increment walked through by the BPD owners; SIT scope confirmed",
            15: "Playback 4 – complete solution on mock-1 data, every BPD as an end-to-end scenario; build complete (G5), SIT1 go"}
slab = lambda k: f"S{k} ({BNAME[k]})" if k in BNAME else f"S{k}"

# ------------------------------------------------------------------ teams and velocity
BPD_TEAM = {"BPD-01": "Team A", "BPD-02": "Team A", "BPD-03": "Team B", "BPD-08": "Team B", "BPD-04": "Team C", "BPD-05": "Team C", "BPD-06": "Team D", "BPD-07": "Team D"}
TEAMS = ["Team A", "Team B", "Team C", "Team D", "Integration", "Data migration", "Platform"]
VELOCITY = {"Team A": 40, "Team B": 40, "Team C": 40, "Team D": 40, "Integration": 32, "Data migration": 24, "Platform": 24}
FIT_PTS = {"STD": 3, "CFG": 5, "S4": 2}


def team_of(dev):
    t = PLAN[dev][2].split(" + ")[0]
    return "Integration" if t.startswith("Integration") else t


# ------------------------------------------------------------------ logical process order per BPD (business flow)
FLOW = {
    "BPD-01": ["3.1", "3.2", "3.3", "3.4", "9.4", "3.7", "3.5", "3.6"],
    "BPD-02": ["4.1", "4.5", "4.8", "4.2", "4.3", "4.4", "4.6", "4.7"],
    "BPD-03": ["1.1", "1.4", "1.2", "1.6", "1.3", "1.7", "2.1", "2.2", "2.5", "2.4", "1.5", "11.1", "11.2"],
    "BPD-04": ["6.1", "6.2", "6.3", "6.5", "2.3", "6.4"],
    "BPD-05": ["7.1", "7.2", "7.3", "7.4", "7.5", "7.6", "7.7", "10.1"],
    "BPD-06": ["5.1", "5.2", "5.3", "5.5", "5.6", "8.1", "8.2", "8.5", "5.4", "10.2", "10.3"],
    "BPD-07": ["8.3", "8.4"],
    "BPD-08": ["9.1", "9.2", "9.3"],
}
SLOTS = {"BPD-01": [6, 7], "BPD-02": [7, 8, 9], "BPD-03": [6, 7, 8, 9], "BPD-04": [8, 9], "BPD-05": [8, 9],
         "BPD-06": [11, 12, 13], "BPD-07": [12, 13], "BPD-08": [12, 13, 14]}

# ------------------------------------------------------------------ schedule stories
ITEMS = []            # rows of the sprint backlog
STORY_SPRINT = {}
MOVED = []
for b, v in BACKLOG.items():
    us = {s["ref"]: s for s in v["stories"] if s["type"] == "User story"}
    assert sorted(us) == sorted(FLOW[b]), (b, set(us) ^ set(FLOW[b]))
    feat = {f["id"]: f for f in v["features"]}
    n = len(FLOW[b])
    for k, ref in enumerate(FLOW[b]):
        s = us[ref]
        slot = SLOTS[b][k * len(SLOTS[b]) // n]
        devs = [t.strip() for t in PROC[ref][4].split(",") if t.strip().startswith("SC-") and not t.strip().startswith("SC-C")]
        gate = max([IT2S(PLAN[d][1]) for d in devs] or [0])
        sp = max(slot, gate)
        if sp in IP:
            sp += 1
        if sp > slot:
            MOVED.append((s["id"], ref, PROC[ref][1], slot, sp, ", ".join(d for d in devs if IT2S(PLAN[d][1]) == gate)))
        STORY_SPRINT[s["id"]] = sp
        ITEMS.append(dict(sprint=sp, id=s["id"], kind="User story", bpd=b, epic=v["epic_id"], feature=s["feature"], fname=feat[s["feature"]]["name"],
                          ref=ref, text=s["text"], pts=FIT_PTS.get(PROC[ref][2], 5), team=BPD_TEAM[b], deps=", ".join(devs) or "—",
                          ac="; ".join(f"Given {g}, when {w}, then {t}" for g, w, t in s["ac"]), slice=""))
    for s in v["stories"]:
        if s["type"] != "Enabler story":
            continue
        d = s["ref"]
        spr = [IT2S(i) for i in range(PLAN[d][0], PLAN[d][1] + 1)]
        eff = sum(PLAN[d][3])
        base, rest = divmod(eff, len(spr))
        for j, sp in enumerate(spr):
            ITEMS.append(dict(sprint=sp, id=s["id"], kind="Enabler story", bpd=b, epic=v["epic_id"], feature=s["feature"], fname=feat[s["feature"]]["name"],
                              ref=d, text=s["text"], pts=base + (1 if j < rest else 0), team=team_of(d), deps="—",
                              ac="; ".join(f"Given {g}, when {w}, then {t}" for g, w, t in s["ac"]), slice=f"{j + 1}/{len(spr)}"))
        STORY_SPRINT[s["id"]] = spr[-1]

RUNWAY = [
    ("RW-01", "SCv2 tenants, IAS and SSO federation with City Entra ID", "Platform", 8, [1, 2]),
    ("RW-02", "S/4 add-on notes, proxies and DRF set-up in S/4 DEV", "Integration", 8, [3, 4]),
    ("RW-03", "SAP utilities integration package: communication configurations (7), code-list mapping, value mappings", "Integration", 10, [4, 5]),
    ("RW-04", "SCv2 foundation configuration: org model, business roles skeleton, case types and catalogs baseline", "Team B", 13, [4, 5, 6]),
    ("RW-05", "Integration Suite tenants, Cloud Connector, security material, transport routes", "Integration", 10, [6, 7]),
    ("RW-06", "Test automation and transport pipeline (CAB, TMS, test tool)", "Platform", 8, [5, 6]),
    ("RW-07", "ATC / code review and transport management (ongoing)", "Platform", 8, [6, 7, 8, 9, 11, 12, 13, 14]),
    ("RW-08", "13 Adobe letter forms – clean-up / rebuild (for SC-X01)", "Team B", 26, [11, 12, 13]),
]
for rid, txt, team, pts, spr in RUNWAY:
    base, rest = divmod(pts, len(spr))
    for j, sp in enumerate(spr):
        ITEMS.append(dict(sprint=sp, id=rid, kind="Runway enabler", bpd="All", epic="—", feature="—", fname="Architecture runway", ref="—", text=txt,
                          pts=base + (1 if j < rest else 0), team=team, deps="—", ac="Runway in place and verified by architect", slice=f"{j + 1}/{len(spr)}"))
# ------------------------------------------------------------------ level user stories against team velocity
LOAD = collections.defaultdict(lambda: collections.Counter())
for r in ITEMS:
    if r["kind"] != "User story":
        LOAD[r["sprint"]][r["team"]] += r["pts"]
PI_END = {6: 9, 7: 9, 8: 9, 9: 9, 11: 14, 12: 14, 13: 14, 14: 14}
LEVELLED = []
for r in sorted((r for r in ITEMS if r["kind"] == "User story"), key=lambda r: (r["sprint"], r["bpd"], FLOW[r["bpd"]].index(r["ref"]))):
    sp0 = sp = r["sprint"]
    while LOAD[sp][r["team"]] + r["pts"] > VELOCITY[r["team"]] and sp < PI_END.get(sp, sp):
        sp += 1
    if sp != sp0:
        LEVELLED.append((r["id"], r["ref"], sp0, sp, r["team"]))
    r["sprint"] = sp
    STORY_SPRINT[r["id"]] = sp
    LOAD[sp][r["team"]] += r["pts"]
ITEMS.sort(key=lambda r: (r["sprint"], r["bpd"], r["id"], r["slice"]))
OVER = [(s, t, LOAD[s][t]) for s in sorted(LOAD) for t in TEAMS if LOAD[s][t] > VELOCITY[t]]
TOTAL_PTS = sum(r["pts"] for r in ITEMS)

# ------------------------------------------------------------------ figures
box, arrow, TXT = FG["box"], FG["arrow"], FG["TXT"]
PAL = ["#E8F4EC", "#E6EEF7", "#FDF3E3", "#F3F8E8", "#F4ECF7", "#F1F2F1"]
EDGE = ["#1B8A4C", "#2F5F8F", "#C07A12", "#6E9F2A", "#8E44AD", "#6B716D"]


def rbox(ax, x, y, w, h, fc, ec, lines, bold_first=True, fs=7.2, dashed=False):
    from matplotlib.patches import FancyBboxPatch
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.08", fc=fc, ec=ec, lw=1.4, ls="--" if dashed else "-"))
    yy = y + h - 0.14
    for i, ln in enumerate(lines):
        for part in textwrap.wrap(ln, max(12, int((w - 0.2) * 12.5 * 7.2 / fs))) or [""]:
            ax.text(x + 0.1, yy, part, va="top", ha="left", fontsize=fs, color=TXT, fontweight="bold" if (i == 0 and bold_first) else "normal")
            yy -= 0.2


# Figure A – end-to-end business flow across BPDs
fig, ax = plt.subplots(figsize=(16, 7.4), dpi=170)
ax.set_xlim(0, 16); ax.set_ylim(0, 7.4); ax.axis("off")
ax.text(0.2, 7.3, "End-to-end logical business flow – customer lifecycle across the 8 BPDs (epics)", fontsize=12, fontweight="bold", color=TXT, va="top")
chain = [("BPD-03", "Contact & identify", "1.1–1.3, 1.6"), ("BPD-01", "Customer & account", "3.1–3.7"), ("BPD-02", "Move-in / transfer", "4.1, 4.3–4.8"),
         ("BPD-06", "Meter, AMI & field", "5.x, 8.1–8.5"), ("BPD-04", "Bill & inquiry", "6.1–6.5, 2.3"), ("BPD-05", "Pay & collect", "7.1–7.7, 10.1"), ("BPD-02", "Move-out & final", "4.2")]
w, gap, y0 = 1.95, 0.25, 3.4
for i, (b, name, refs) in enumerate(chain):
    x = 0.2 + i * (w + gap)
    rbox(ax, x, y0, w, 1.5, PAL[i % 6], EDGE[i % 6], [f"{b} {name}", BACKLOG[b]["epic_id"], f"Processes {refs}"], fs=7.6)
    if i:
        arrow(ax, x - gap, y0 + 0.75, x, y0 + 0.75)
rbox(ax, 0.2, 5.4, 15.3, 1.1, "#FDF3E3", "#C07A12", ["BPD-08 Customer communications and self-service (EP-08) – channels across every step",
     "Letters (9.1), SEW portal moves / payments / budget billing (9.2), IVR balance and arrangements (9.3), paperless (9.4)"], fs=8)
rbox(ax, 0.2, 1.6, 10.0, 1.3, "#E8F4EC", "#1B8A4C", ["BPD-03 Case management backbone (EP-03)",
     "Every step can raise a case: capture, routing and SLA (2.1–2.2), system-generated cases from S/4 events (2.5), complaints (2.4), callbacks (1.5), supervision (11.x)"], fs=8)
rbox(ax, 10.5, 1.6, 5.0, 1.3, "#F4ECF7", "#8E44AD", ["BPD-07 Regulatory cases (EP-07)", "Water quality (8.3), backflow / LCRR (8.4) – separate approver and evidence"], fs=8)
for x in (1.2, 5.6, 9.9, 14.3):
    arrow(ax, x, 5.4, x, y0 + 1.5, ls="--")
    arrow(ax, x if x < 10 else 13, y0, x if x < 10 else 13, 2.9, ls="--")
ax.text(0.2, 0.9, "Solid arrows: customer lifecycle order. Dashed: channels (BPD-08) feed each step; any step can open a case (BPD-03) or a regulatory case (BPD-07).",
        fontsize=8, color="#3D4A42")
FIG_E2E = os.path.join(FIGDIR, "fig_sprint_e2e_flow.png")
fig.savefig(FIG_E2E, bbox_inches="tight", facecolor="white"); plt.close(fig)

# Figures B – logical flow per BPD (snake layout)
FIG_BPD = {}
for b, order in FLOW.items():
    v = BACKLOG[b]
    feats = [f["id"] for f in v["features"] if f["type"] == "Business"]
    fcol = {f: i for i, f in enumerate(feats)}
    us = {s["ref"]: s for s in v["stories"] if s["type"] == "User story"}
    ens = [s for s in v["stories"] if s["type"] == "Enabler story"]
    per_row, w, h, gx, gy = 5, 2.75, 1.45, 0.45, 0.55
    rows = (len(order) + per_row - 1) // per_row
    H = 1.2 + rows * (h + gy) + (1.35 if ens else 0) + 0.4
    Wd = per_row * w + (per_row - 1) * gx + 0.4
    fig, ax = plt.subplots(figsize=(Wd, H), dpi=160)
    ax.set_xlim(0, Wd); ax.set_ylim(0, H); ax.axis("off")
    ax.text(0.2, H - 0.12, f"{b} {CONS[b][1]} – {v['epic_id']}: {v['epic']['name']}", fontsize=10.5, fontweight="bold", color=TXT, va="top")
    ax.text(0.2, H - 0.5, "Features: " + ";  ".join(f"{f['id']} {f['name']}" for f in v["features"] if f["type"] == "Business"), fontsize=7.8, color="#3D4A42", va="top")
    pos = []
    for k, ref in enumerate(order):
        r, c = divmod(k, per_row)
        c = c if r % 2 == 0 else per_row - 1 - c
        x = 0.2 + c * (w + gx)
        y = H - 1.0 - (r + 1) * h - r * gy
        s = us[ref]
        i = fcol[s["feature"]]
        devs = [t.strip() for t in PROC[ref][4].split(",") if t.strip().startswith("SC-")]
        rbox(ax, x, y, w, h, PAL[i % 6], EDGE[i % 6], [f"{k + 1}. {ref} {PROC[ref][1]}", f"{s['id']} · {s['feature']} · Sprint {STORY_SPRINT[s['id']]}",
                                                        ("needs " + ", ".join(devs)) if devs else "standard / configuration"], fs=6.9)
        pos.append((x, y, r))
    for k in range(1, len(pos)):
        (x1, y1, r1), (x2, y2, r2) = pos[k - 1], pos[k]
        if r1 == r2:
            if x2 > x1:
                arrow(ax, x1 + w, y1 + h / 2, x2, y2 + h / 2)
            else:
                arrow(ax, x1, y1 + h / 2, x2 + w, y2 + h / 2)
        else:
            arrow(ax, x1 + w / 2, y1, x2 + w / 2, y2 + h)
    if ens:
        ey = 0.25
        ew = (Wd - 0.4 - (len(ens) - 1) * 0.2) / len(ens)
        for j, s in enumerate(ens):
            d = s["ref"]
            rbox(ax, 0.2 + j * (ew + 0.2), ey, ew, 0.95, "#F1F2F1", "#6B716D",
                 [f"{s['id']} {d}", f"Sprints {IT2S(PLAN[d][0])}–{IT2S(PLAN[d][1])} · {sum(PLAN[d][3])} pts"], fs=6.6, dashed=True)
        ax.text(0.2, ey + 1.05, f"Enabler stories ({v['epic_id']} enabler feature) – built before the user stories that need them", fontsize=7.4, color="#3D4A42")
    p = os.path.join(FIGDIR, f"fig_sprint_flow_{b.lower().replace('-', '')}.png")
    fig.savefig(p, bbox_inches="tight", facecolor="white"); plt.close(fig)
    FIG_BPD[b] = p

# Figure C – load per sprint by team
TC = {"Team A": "#2F5F8F", "Team B": "#1B8A4C", "Team C": "#C07A12", "Team D": "#6E9F2A", "Integration": "#8E44AD", "Data migration": "#6B716D", "Platform": "#B7B7B7"}
sp_list = list(range(1, 16))
fig, ax = plt.subplots(figsize=(14, 5.2), dpi=170)
bottom = [0] * len(sp_list)
for t in TEAMS:
    vals = [LOAD[s][t] for s in sp_list]
    ax.bar([f"S{s}" for s in sp_list], vals, bottom=bottom, color=TC[t], label=t, width=0.7)
    bottom = [a + c for a, c in zip(bottom, vals)]
for s_i, s in enumerate(sp_list):
    ax.text(s_i, bottom[s_i] + 2, str(bottom[s_i]), ha="center", fontsize=7.5)
ax.axvspan(-0.5, 4.5, color="#F1F2F1", zorder=0); ax.axvline(8.5, color="#0F5132", lw=1.2, ls="--")
ax.text(2, max(bottom) * 1.02, "Discover (workshops not in points)", ha="center", fontsize=8, color="#3D4A42")
ax.set_ylabel("Story points (1 pt ≈ 1 ideal day)")
ax.set_title("Planned story points per sprint and team (Discover shaded; dashed line = Design gate, build sprints 1–3 after)", fontsize=11, fontweight="bold", loc="left")
ax.legend(ncol=7, fontsize=7.5, loc="upper center", bbox_to_anchor=(0.5, -0.08), frameon=False)
for sp in ("top", "right"):
    ax.spines[sp].set_visible(False)
FIG_LOAD = os.path.join(FIGDIR, "fig_sprint_load.png")
fig.savefig(FIG_LOAD, bbox_inches="tight", facecolor="white"); plt.close(fig)

# ------------------------------------------------------------------ document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Sprint Plan", f"v1.2  |  11 December 2026")
D.title("Sprint Plan – SAP Service Cloud V2", "2-week sprints with the logical business-process flow, epics, features and user stories",
        "Newport News Waterworks – S/4HANA Migration Project (Contract 26-2778-1108), Service Cloud V2")
D.table(["Version", "Description", "Date", "Author"], [["1.0", "Sprint plan from SAFe backlog, BPD catalogue, Project Plan and Build Plan", "26 September 2026", "Nammiai"], ["1.1", "Re-planned to the SOW phases: Sprint 0 = Preparation, 1–5 Discover, 6–9 = foundation sprints F1–F4, 10–15 = SOW build sprints 1–3 as 1a–3b with sprint reviews and business playbacks PB1–PB4, 16–25 SIT / UAT / readiness, 26 go-live", DATE, "Nammiai"], ["1.2", "Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)", "11 December 2026", "Nammiai"]], [0.8, 3.6, 1.3, 1.3], size=8)

D.h("1. Purpose and Approach", 1)
D.body("This plan breaks the NNWW Service Cloud V2 programme into 2-week sprints. It shows the logical business flow the 8 BPDs follow, how each flow step maps to an epic, feature and user story, and in which sprint each story is delivered. Enabler stories (developments) are sliced across the sprints of the Development Build Plan; user stories follow the BPD wave and the logical process order and are scheduled once the enablers they need are done.")
n_us = sum(1 for b in BACKLOG.values() for s in b["stories"] if s["type"] == "User story")
n_en = sum(1 for b in BACKLOG.values() for s in b["stories"] if s["type"] == "Enabler story")
D.table(["Item", "Value"], [
    ["Sprint length / count", f"2-week sprints inside the SOW phases: Sprint 0 (W1–W3, Preparation); Sprints 1–5 Discover; 6–9 = foundation sprints F1–F4 (Design); 10–15 = SOW build sprints 1–3 as 1a/1b, 2a/2b, 3a/3b (Deliver); 16–25 SIT1, SIT2, UAT and readiness; 26 go-live (G8, month 13)"],
    ["Agile build", "Every build sprint ends with a sprint review (demo, story acceptance by the BPD product owner) and a retrospective; the foundation (S9) and each SOW sprint (S11, S13, S15) end with a business playback PB1–PB4 where the BPD owners accept the increment"],
    ["Backlog", f"8 epics, {sum(len(b['features']) for b in BACKLOG.values())} features, {n_us} user stories, {n_en} enabler stories, {len(RUNWAY)} runway enablers (proposed)"],
    ["Story points", f"1 point ≈ 1 ideal day; user stories 2 / 3 / 5 by fit (S4 deep link / standard / configured); enabler points = build-plan effort. Total {TOTAL_PTS} points"],
    ["Teams", "Team A (BPD-01, 02), Team B (BPD-03, 08), Team C (BPD-04, 05), Team D (BPD-06, 07), Integration, Data migration, Platform"],
    ["Velocity assumption", ", ".join(f"{t} {VELOCITY[t]}" for t in TEAMS) + " points per sprint (≈ 8 points per FTE)"],
    ["Sources", "Backlog v1.0, BPD Catalogue v1.4, Workshop Pack v1.1, Project Plan v1.1, Development Build Plan v1.1"],
], [1.6, 5.4], size=7.8)
D.h("1.1 Sprint events", 2)
D.table(["Event", "When", "Purpose"], [
    ["Sprint planning", "Day 1 (Mon W-even)", "Commit sprint backlog from this plan; confirm DoR"],
    ["Daily stand-up", "Daily, 15 min", "Progress, impediments"], ["Backlog refinement", "Mid-sprint", "Refine next sprint's stories and acceptance criteria with key users"],
    ["Sprint review", "Last day", "Demo working stories to the BPD product owners and key users; accept or reject each story"], ["Retrospective", "Last day", "Improve"],
    ["Business playback", "End of S9 (F4), S11 (1b), S13 (2b), S15 (3b) – 3 h", "BPD owners walk the increment through end-to-end business scenarios and accept it; scope changes go to change control"],
    ["Scrum of scrums", "Twice a week", "Cross-team and partner dependencies"],
    ["Phase-gate review", "Sprints 0, 5, 9, 15, 24 and 26", "Accept the SOW phase deliverables (G2–G8)"],
], [1.6, 1.6, 3.8], size=7.6)

D.h("2. Logical Business Flow", 1)
D.body("The customer lifecycle runs from first contact through customer set-up, move-in, metering and field service, billing and payment to move-out. Communications and self-service (BPD-08) serve every step, and case management (BPD-03) and regulatory cases (BPD-07) can be raised from any step. Each BPD is one epic; its processes are features and stories.")
D.figure(FIG_E2E, "Figure 1 – End-to-end logical business flow across the BPDs", width=7.0)
D.h("2.1 Epic → feature → story hierarchy", 2)
rows = []
for b, v in BACKLOG.items():
    for f in v["features"]:
        st = [s for s in v["stories"] if s["feature"] == f["id"]]
        rows.append([b, v["epic_id"], f"{f['id']} {f['name']}", f["type"], len(st), f"S{min(STORY_SPRINT[s['id']] for s in st)}–S{max(STORY_SPRINT[s['id']] for s in st)}" if st else "—"])
D.table(["BPD", "Epic", "Feature", "Type", "Stories", "Sprints"], rows, [0.7, 0.6, 3.3, 0.8, 0.6, 1.0], size=7.2)

D.h("3. Logical Flow per BPD with Stories and Sprints", 1)
D.body("Each flow shows the business steps in the order they happen, the user story that delivers the step, its feature and sprint, and the developments it needs. Enabler stories are shown underneath.")
for b, order in FLOW.items():
    v = BACKLOG[b]
    D.h(f"3.{list(FLOW).index(b) + 1} {b} {CONS[b][1]} – {v['epic_id']}", 2)
    hyp = v["epic"]["hyp"]
    D.body(f"For {hyp[0]} who {hyp[1]}, the {hyp[2]} is a {hyp[3]} that {hyp[4]}.", bold_lead="Epic hypothesis:")
    D.figure(FIG_BPD[b], f"Figure – {b} logical flow", width=7.0)
    us = {s["ref"]: s for s in v["stories"] if s["type"] == "User story"}
    D.table(["#", "Process step", "User story", "Feature", "Sprint", "Pts"],
            [[k + 1, f"{ref} {PROC[ref][1]}", f"{us[ref]['id']} {us[ref]['text']}", us[ref]["feature"], f"S{STORY_SPRINT[us[ref]['id']]}", FIT_PTS.get(PROC[ref][2], 5)] for k, ref in enumerate(order)],
            [0.3, 1.7, 3.3, 0.7, 0.5, 0.4], size=6.9)

D.h("4. Sprint Calendar", 1)
D.table(["Sprint", "Weeks", "Phase", "Sprint goal", "Points"],
        [[slab(k), sweeks(k), f"{SPRINTS[k][0]} – {SPRINTS[k][1]}", (SPRINTS[k][2] or "Build – see §6") + (" ▸ " + PLAYBACK[k].split(" – ")[0] if k in PLAYBACK and "Playback" not in SPRINTS[k][2] else ""), sum(LOAD[k].values()) or "—"] for k in sorted(SPRINTS)],
        [0.7, 0.9, 1.4, 3.5, 0.5], size=7.0)

D.h("5. Discover Sprints – Workshops", 1)
WS_SPRINT = {"BPD-01": [2], "BPD-02": [2, 3], "BPD-03": [2, 3], "BPD-04": [3], "BPD-05": [3], "BPD-06": [3, 4], "BPD-07": [4], "BPD-08": [4]}
wrows = []
for b, wl in (WS.items() if isinstance(WS, dict) else WS):
    work = [w_ for w_ in wl if w_[1] != "Playback"]
    for j, w_ in enumerate(work):
        spr = WS_SPRINT[b][j * len(WS_SPRINT[b]) // len(work)]
        wrows.append([f"S{spr}", b, w_[0], w_[1], w_[2], w_[3]])
    for w_ in wl:
        if w_[1] == "Playback":
            wrows.append([f"S{4 if CONS[b][5] == 1 else 5}", b, w_[0], w_[1], w_[2], w_[3]])
wrows.sort(key=lambda r: (int(r[0][1:]), r[1]))
D.table(["Sprint", "BPD", "Workshop", "Type", "Processes", "Duration"], wrows, [0.5, 0.7, 2.6, 1.3, 1.2, 0.7], size=7.0)
D.body("Runway enablers RW-01 … RW-04 and RW-06 run in parallel in Discover (see §6). Backlog refinement after each workshop updates story acceptance criteria with NNWW decisions.")

D.h("6. Build Sprints – Sprint Backlog", 1)
D.figure(FIG_LOAD, "Figure – Planned story points per sprint and team", width=7.0)
for k in range(1, 16):
    its = [r for r in ITEMS if r["sprint"] == k]
    if not its:
        continue
    D.h(f"Sprint {k}{' / build sprint ' + BNAME[k] if k in BNAME else ''} ({sweeks(k)}) – {SPRINTS[k][0]} {SPRINTS[k][1]}", 2)
    if SPRINTS[k][2]:
        D.body(SPRINTS[k][2], bold_lead="Goal:")
    else:
        feats = sorted({f"{r['feature']} {r['fname']}" for r in its if r["kind"] == "User story"})
        done = sorted({r["ref"] for r in its if r["kind"] == "Enabler story" and r["slice"].split("/")[0] == r["slice"].split("/")[1]})
        D.body(("Stories for " + "; ".join(feats) + ". " if feats else "") + ("Complete enablers " + ", ".join(done) + "." if done else "Enablers in progress."), bold_lead="Goal:")
    D.table(["Item", "Type", "BPD", "Description", "Team", "Pts"],
            [[r["id"] + (f" ({r['slice']})" if r["slice"] else ""), r["kind"].replace(" story", "").replace("Runway enabler", "Runway"), r["bpd"],
              (f"{r['ref']} – " if r["kind"] == "Enabler story" else "") + r["text"], r["team"], r["pts"]] for r in its],
            [1.0, 0.7, 0.6, 3.5, 0.8, 0.4], size=6.8)
    D.body(" · ".join(f"{t} {LOAD[k][t]}/{VELOCITY[t]}" for t in TEAMS if LOAD[k][t]), bold_lead="Load / velocity:")
    D.body(PLAYBACK.get(k, "Sprint review with the product owners of the BPDs above; stories accepted or returned to the backlog; retrospective."), bold_lead="Ends with:")

D.h("7. Test and Deploy Sprints", 1)
D.table(["Sprint", "Weeks", "Goal", "Exit criteria"], [
    ["S16", sweeks(16), GOALS[16], "Test environment and data ready; SIT1 scripts loaded"],
    ["S17", sweeks(17), GOALS[17], "SIT1 scenarios executed; no open critical defects"],
    ["S18", sweeks(18), GOALS[18], "SIT1 defects fixed; SIT2 environment refreshed"],
    ["S19", sweeks(19), GOALS[19], "Partner interfaces tested end to end"],
    ["S20", sweeks(20), GOALS[20], "UAT scripts BPD-01 … 04 approved"],
    ["S21", sweeks(21), GOALS[21], "SIT completion report (G6); NFR and security tests passed; mock 2 reconciled"],
    ["S22–S23", f"{sweeks(22)} … {sweeks(23)}", "City-led UAT and train the trainer", "UAT scripts executed; no open P1 / P2"],
    ["S24", sweeks(24), GOALS[24], "8 BPD acceptances (G7)"],
    ["S25", sweeks(25), GOALS[25], "Mock cutover within window; production ready; go / no-go"],
    ["S26", sweeks(26), GOALS[26], "Go-live (G8); hypercare M14–M16"],
], [0.7, 1.0, 3.0, 2.3], size=7.2)
D.body("Defect fixing in test sprints uses a reserved [30] % of team capacity; each fix is a bug item linked to the failing story and test case.")

D.h("8. Dependencies and Capacity", 1)
D.h("8.1 Stories scheduled after their enablers", 2)
D.table(["Story", "Process", "Wave slot", "Planned sprint", "Waits for"], [[m[0], f"{m[1]} {m[2]}", f"S{m[3]}", f"S{m[4]}", m[5]] for m in MOVED], [0.9, 2.8, 0.8, 0.9, 1.6], size=7.2)
D.body("These stories keep their configuration work in the wave slot; acceptance is completed in the planned sprint once the enabler is done.")
if LEVELLED:
    D.body("; ".join(f"{l[0]} ({l[1]}) S{l[2]} → S{l[3]}" for l in LEVELLED) + " – moved to stay within team velocity.", bold_lead="Levelled:")
D.h("8.2 Capacity check", 2)
D.table(["Sprint"] + TEAMS + ["Total"], [[f"S{k}"] + [LOAD[k][t] or "" for t in TEAMS] + [sum(LOAD[k].values())] for k in range(1, 16) if LOAD[k]],
        [0.6, 0.8, 0.8, 0.8, 0.8, 0.9, 0.9, 0.8, 0.6], size=7.2)
if OVER:
    D.body("; ".join(f"S{s} {t} {v} > {VELOCITY[t]}" for s, t, v in OVER) + ". Resolve at sprint planning by moving stories to the next sprint of the same stage, adding capacity, or splitting stories.", bold_lead="Over velocity:")
else:
    D.body("No team exceeds its assumed velocity in any sprint.", bold_lead="Result:")

D.h("9. Definition of Ready and Done", 1)
D.body("Refined with acceptance criteria (Given / When / Then); BPD signed off; dependencies (enablers, partner endpoints or stubs) available; test data identified; estimated.", bold_lead="Ready:")
for x in BL.DOD_STORY:
    D.bullet(x)

D.h("10. Risks", 1)
D.table(["Risk", "Mitigation"], [
    ["Workshop decisions late → stories not ready for sprint 6", "Refinement after each workshop; blocking open points tracked in the Build Tracker"],
    ["Enabler slips push dependent user stories (§8.1)", "Enablers planned first in each stage; stubs for partner APIs"],
    ["Build sprints 1–3 carry more points than the foundation build", "Pull wave-2 configuration forward into the foundation build where BPDs are signed; second ABAP developer in sprints 1–3"],
    ["Key-user availability for reviews and UAT", "Review slots booked per sprint; BPD approver named per epic"],
], [3.2, 3.8], size=7.6)
D.table(["Role", "Name", "Date"], [["NNWW Product Management", "[Name]", "[Date]"], ["City project manager", "[Name]", "[Date]"], ["Nammiai solution architect", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
D.save(OUT)
print(OUT)

# ------------------------------------------------------------------ workbook
wb = openpyxl.Workbook()
HF, HFONT = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)


def sheet(ws, hdr, wid, rows, freeze="C2"):
    for j, (h, w_) in enumerate(zip(hdr, wid), start=1):
        c = ws.cell(row=1, column=j, value=h); c.fill, c.font = HF, HFONT
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w_
    for i, r in enumerate(rows, start=2):
        for j, v in enumerate(r, start=1):
            c = ws.cell(row=i, column=j, value=v); c.font = Font(name="Segoe UI", size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = freeze
    ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(hdr))}{len(rows) + 1}"


ws = wb.active; ws.title = "Sprint Backlog"
sheet(ws, ["Sprint", "Weeks", "PI", "Item ID", "Slice", "Type", "BPD", "Epic", "Feature", "Feature name", "Process / dev", "Story", "Acceptance criteria", "Points", "Team", "Depends on", "Status"],
      [8, 11, 8, 11, 7, 14, 8, 7, 9, 28, 10, 60, 60, 8, 14, 20, 12],
      [[f"S{r['sprint']}", sweeks(r["sprint"]), SPRINTS[r["sprint"]][0], r["id"], r["slice"], r["kind"], r["bpd"], r["epic"], r["feature"], r["fname"], r["ref"],
        r["text"], r["ac"], r["pts"], r["team"], r["deps"], "Not started"] for r in ITEMS], freeze="E2")
dv = openpyxl.worksheet.datavalidation.DataValidation(type="list", formula1='"Not started,In progress,Blocked,Done,Accepted"', allow_blank=True)
ws.add_data_validation(dv); dv.add(f"Q2:Q{len(ITEMS) + 1}")
ws2 = wb.create_sheet("Sprint Calendar")
sheet(ws2, ["Sprint", "Weeks", "Phase", "Stage", "Goal", "Points", "Ends with"], [10, 12, 12, 22, 80, 8, 50],
      [[slab(k), sweeks(k), SPRINTS[k][0], SPRINTS[k][1], SPRINTS[k][2] or "Build – see Sprint Backlog", sum(LOAD[k].values()), PLAYBACK.get(k, "Sprint review" if k in BNAME else "")] for k in sorted(SPRINTS)], freeze="A2")
ws3 = wb.create_sheet("Capacity")
sheet(ws3, ["Sprint"] + TEAMS + ["Total"], [8] + [13] * len(TEAMS) + [9],
      [[f"S{k}"] + [LOAD[k][t] for t in TEAMS] + [sum(LOAD[k].values())] for k in range(1, 16)] + [["Velocity"] + [VELOCITY[t] for t in TEAMS] + [sum(VELOCITY.values())]], freeze="B2")
ws4 = wb.create_sheet("Business Flow")
fr = []
for b, order in FLOW.items():
    v = BACKLOG[b]; us = {s["ref"]: s for s in v["stories"] if s["type"] == "User story"}
    for k, ref in enumerate(order):
        fr.append([b, CONS[b][1], v["epic_id"], v["epic"]["name"], k + 1, ref, PROC[ref][1], us[ref]["feature"], us[ref]["id"], us[ref]["text"], f"S{STORY_SPRINT[us[ref]['id']]}", PROC[ref][4]])
sheet(ws4, ["BPD", "BPD name", "Epic", "Epic name", "Step", "Process", "Process name", "Feature", "Story", "User story", "Sprint", "Developments"],
      [8, 30, 7, 40, 6, 8, 40, 9, 11, 60, 8, 22], fr)
ws5 = wb.create_sheet("Discover Workshops")
sheet(ws5, ["Sprint", "BPD", "Workshop", "Type", "Processes", "Duration"], [8, 8, 45, 22, 16, 10], wrows, freeze="A2")
wb.save(OUT_X)
print(OUT_X, len(ITEMS), "backlog rows", TOTAL_PTS, "points; over velocity:", OVER, "; moved:", len(MOVED), "; levelled:", LEVELLED)
