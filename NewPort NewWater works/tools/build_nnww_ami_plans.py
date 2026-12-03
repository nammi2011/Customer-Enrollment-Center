# -*- coding: utf-8 -*-
"""NNWW AMI – delivery plans: Development Build Plan + tracker, Sprint Plan + sprint backlog, Workshop Plan by sprint +
Business Questionnaire Pack + workshop workbook, End-User Training Plan + tracker.

Same calendar as SCv2 (S0–S26, 2-week sprints, weeks from project start; PI 0 S1–5, PI 1 S6–10, PI 2 S11–15, PI 3
S16–21, Deploy S22–26). AMI workshops are placed in slots the SCv2 workshop plan leaves free.

Usage: python build_nnww_ami_plans.py
"""
import os, sys, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import nnww_ami_master as M
from nnww_ami_common import new_doc, doc_control, xlsx, devs_of, bpd_procs

HERE = os.path.dirname(os.path.abspath(__file__))


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SCW = load("build_nnww_scv2_workshop_plan.py", "# ------------------------------------------------------------------ Word: workshop plan")
SC_BUSY = SCW["BUSY"]
DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri"]
BACKLOG = M.build_backlog()
PHASE = [(0, 0, "PI 0", "Mobilise"), (1, 5, "PI 0", "Discover & design"), (6, 10, "PI 1", "Build wave 1"), (11, 15, "PI 2", "Build wave 2"), (16, 21, "PI 3", "Test & harden"), (22, 26, "Deploy", "Parallel run & cutover")]
PI_OF = {k: pi for a, b, pi, _ in PHASE for k in range(a, b + 1)}
PH_OF = {k: ph for a, b, _, ph in PHASE for k in range(a, b + 1)}
AMI_GOALS = {
    0: "AMI track mobilised with SCv2; Sentryx sandbox and API specs requested from Mueller", 1: "AMI kickoff; Mueller API walkthroughs; questionnaire confirmation",
    2: "AMI-BPD-01 / 02 fit-to-standard workshops", 3: "AMI-BPD-01 / 02 design; AMI-BPD-03 / 04 fit-to-standard", 4: "AMI-BPD-01 / 02 playback; AMI-BPD-03 / 04 / 05 design",
    5: "AMI-BPD-03 / 04 / 05 playback; 5 AMI BPD sign-offs; design walkthroughs; PI 1 planning",
    6: "Iteration 1: AMI business functions, SMDS foundation, FEH, device defaults", 7: "Iteration 2: device replication, MNRR upload, MR hooks", 8: "Iteration 3: SMDS activity stamp, MR orders / results, reconciliation service",
    9: "Iteration 4: corrected reads; wave-1 AMI demo on Sentryx sandbox", 10: "IP: hardening; system demo with SCv2; PI 2 planning",
    11: "Iteration 6: on-demand read, eligibility, commands, event mapping, reconciliation flow, crosswalk migration", 12: "Iteration 7: approval workflow, alerts, events, cockpit",
    13: "Iteration 8: command confirmations, KPIs", 14: "Iteration 9: storm mode, cockpit, open-document migration; build complete", 15: "IP: mock 1 with AMI attributes and crosswalk",
    16: "SIT 1 AMI with Sentryx sandbox (AE2E-01 … 05)", 17: "SIT 1 AMI (AE2E-06 … 10)", 18: "SIT 2 joint with SCv2 and Clevest (AE2E-11 … 14)", 19: "SIT exit; performance test 133,500 reads; mock 2 with SMDS initial load",
    20: "UAT AMI-BPD-01 … 03", 21: "UAT AMI-BPD-04 … 05; AMI acceptance", 22: "Parallel read validation 1; AMI end-user training", 23: "Parallel read validation 2; training",
    24: "Mock 3 dress rehearsal incl. command authority switch", 25: "Production readiness; crosswalk freeze plan", 26: "Combined cutover and go-live; first MNRR in S/4; hypercare",
}


def sweeks(k):
    return [1] if k == 0 else [2 * k, 2 * k + 1]


# ================================================================== workshops
WSH = []
AMI_BUSY = collections.defaultdict(set)


def place(k, slots=("AM", "PM", "LATE"), hours=2.0):
    for w in sweeks(k):
        for d in range(5):
            di = (w - 1) * 5 + d
            sc = SC_BUSY.get(di, [])
            if any(u[2] for u in sc):
                continue
            for sl in slots:
                if sl in AMI_BUSY[di] or any(u[0] == sl for u in sc):
                    continue
                if hours > 2 and sl == "LATE":
                    continue
                if hours > 2 and sl == "PM":         # a long afternoon session also blocks the 15:30 slot
                    if "LATE" in AMI_BUSY[di]:
                        continue
                    AMI_BUSY[di].add("LATE")
                AMI_BUSY[di].add(sl)
                return w, d, sl
    raise RuntimeError(f"no slot S{k}")


START = {"AM": "09:00", "PM": "13:30", "LATE": "15:30"}


def add(k, cat, title, bpds, dur, who, objectives, questions=(), procs="", slots=("AM", "PM", "LATE")):
    w, d, sl = place(k, slots, float(dur.split()[0]))
    WSH.append(dict(id=f"AWS-S{k:02d}-{sum(1 for x in WSH if x['sprint'] == k) + 1:02d}", sprint=k, week=w, day=DAYS[d], start=START[sl], cat=cat, title=title, bpds=bpds, dur=dur, who=who,
                    objectives=objectives, questions=list(questions), procs=procs))


add(1, "Kickoff", "AMI fit-to-standard kickoff and questionnaire confirmation", [b[0] for b in M.CONS], "2 h", "All AMI BPD owners, Mueller, IT",
    ["Explain the two-tier AMI model and the 5 AMI BPDs", "Confirm the discovery answers per department", "Agree key users and the Mueller participation"])
add(1, M.IMPACT_WS[1], M.IMPACT_WS[0], [b[0] for b in M.CONS], M.IMPACT_WS[3], M.IMPACT_WS[4],
    ["Confirm how device management, meter reading, disconnection, billing and exceptions run in ECC today",
     "Walk through the S/4HANA process with SAP AMI integration for each area and agree the change impact",
     "Agree role changes, training needs and the legacy programs that retire"], list(M.IMPACT_Q), "IA1–IA5", slots=("AM", "PM"))
for t in ["Sentryx Installation and Billing APIs walkthrough", "Sentryx Device Control and alerts / events walkthrough"]:
    add(1, "Partner session", t, [], "2 h", "Mueller, NNWW IT, AMI Integration", ["Walk through API contracts", "Agree sandbox test meters and simulation"], [q for q in ("F01", "F02", "F03", "F04", "F05", "F06", "F07") if q in M.QTEXT])
SPRINT_OF = {("AMI-BPD-01", 0): 2, ("AMI-BPD-01", 1): 3, ("AMI-BPD-01", 2): 4, ("AMI-BPD-02", 0): 2, ("AMI-BPD-02", 1): 3, ("AMI-BPD-02", 2): 4,
             ("AMI-BPD-03", 0): 3, ("AMI-BPD-03", 1): 4, ("AMI-BPD-03", 2): 4, ("AMI-BPD-03", 3): 5, ("AMI-BPD-04", 0): 3, ("AMI-BPD-04", 1): 4, ("AMI-BPD-04", 2): 5,
             ("AMI-BPD-05", 0): 4, ("AMI-BPD-05", 1): 4, ("AMI-BPD-05", 2): 5, ("AMI-BPD-05", 3): 5}
for b in M.CONS:
    for i, w in enumerate(M.WS[b[0]]):
        k = SPRINT_OF[(b[0], i)]
        qs = M.QMAP[b[0]][i] if w[1] != "Playback" else []
        obj = (["Walk through the draft BPD and flows", "Confirm decisions and open points", "Sign-off or list of conditions"] if w[1] == "Playback"
               else [f"Demo the SAP standard flow for {w[2]}", "Identify deltas and decide configuration vs development", "Confirm answers to the pre-workshop questions"])
        add(k, "Playback" if w[1] == "Playback" else "Fit-to-standard", f"{b[0]} {w[0]}", [b[0]], w[3], w[4], obj, qs, w[2])
for b in M.CONS:
    add(5 if b[5] == 1 else 10, "Design walkthrough", f"{b[0]} development design walkthrough (FS / TDD)", [b[0]], "1.5 h", "Owner, key users, developers",
        ["Walk through the FS of each development", "Confirm test cases"])
for k, t in [(5, "Crosswalk quality and AMI data migration approach"), (14, "Mock 1 AMI data validation"), (19, "Mock 2 SMDS initial load results")]:
    add(k, "Data migration", t, ["AMI-BPD-01", "AMI-BPD-03"], "1.5 h", "Metering master data, Collections, Data migration", ["Review reconciliation results", "Agree corrections"])
for k in range(6, 16):
    add(k, "Backlog refinement", f"AMI backlog refinement – sprint {k + 1}", [b[0] for b in M.CONS], "1 h", "Product owner (AMI), key users", ["Refine next-sprint stories", "Confirm acceptance criteria"])
    add(k, "Sprint review", f"AMI sprint {k} review and demo", [b[0] for b in M.CONS], "1 h", "BPD owners, key users", ["Demo completed stories on the Sentryx sandbox", "Accept stories"])
for b in M.CONS:
    add(19, "UAT preparation", f"{b[0]} UAT preparation", [b[0]], "1.5 h", "Owner, UAT testers", ["Walk through UAT scripts", "Confirm test data and meters"])
for k, t in [(24, "Cutover rehearsal – AMI tasks walkthrough"), (25, "AMI go-live readiness and command authority switch rehearsal")]:
    add(k, "Cutover", t, [b[0] for b in M.CONS], "2 h", "AMI lead, Mueller, IT, Collections", ["Walk the AMI runbook tasks", "Confirm roles and timings"])


# ================================================================== sprint backlog
POINTS = {"Low": 3, "Medium": 5, "High": 8}
ITEMS = []
for bid, v in BACKLOG.items():
    for s in v["stories"]:
        if s["type"] == "Enabler story":
            d = s["ref"]
            a, e, team, eff, _ = M.PLAN[d]
            ITEMS.append(dict(id=s["id"], ref=d, bpd=bid, type="Enabler", text=s["text"], sprint=M.IT2S(e), start=M.IT2S(a), team=team, pts=sum(eff)))
        else:
            ds = devs_of(s["ref"])
            sp = max([M.IT2S(M.PLAN[d][1]) for d in ds] + [7 if M.BYID[bid][5] == 1 else 12])
            st0 = min([M.IT2S(M.PLAN[d][0]) for d in ds] + [sp])
            ITEMS.append(dict(id=s["id"], ref=s["ref"], bpd=bid, type="User story", text=s["text"], sprint=sp, start=st0, team="AMI S/4 team", pts=POINTS[M.DEVS[ds[0]][5]] if ds else 3))
for rid, t, team, pts, its in M.RUNWAY:
    ITEMS.append(dict(id=rid, ref="Runway", bpd="—", type="Architecture runway", text=t, sprint=M.IT2S(its[-1]), start=M.IT2S(its[0]), team=team, pts=pts))
LOAD = collections.Counter()
for it in ITEMS:
    n = it["sprint"] - it["start"] + 1
    for k in range(it["start"], it["sprint"] + 1):
        LOAD[(it["team"], k)] += it["pts"] / n
FLOW_ORDER = ["A1.1", "A1.5", "A1.2", "A1.4", "A1.3", "A1.6", "A2.2", "A2.1", "A2.3", "A2.6", "A2.4", "A2.5", "A3.2", "A3.1", "A3.7", "A3.3", "A3.5", "A3.6", "A3.4",
              "A4.3", "A4.1", "A4.2", "A4.4", "A4.5", "A5.1", "A5.6", "A5.2", "A5.4", "A5.5", "A5.3"]
assert sorted(FLOW_ORDER) == sorted(M.PROC)
FLOW_WHY = {"A1": "Devices and endpoints must exist and be synchronised before any read or command", "A2": "Reads need registered AMI devices; billing needs reads before collections",
            "A3": "Disconnection needs dunning, valid reads and the command path; reconnect and moves reuse it", "A4": "Events need the device crosswalk and the case / hold mechanisms from A3",
            "A5": "Operations wrap the complete flow: monitoring, cockpit, KPIs and audit"}


# ================================================================== documents
def gantt():
    path = os.path.join(M.FIGS, "fig_ami_build_gantt.png")
    devs = sorted(M.PLAN, key=lambda d: (M.PLAN[d][0], M.PLAN[d][1]))
    fig, ax = plt.subplots(figsize=(10, 0.32 * len(devs) + 1))
    col = {"AMI S/4 team": "#2F5F8F", "AMI Integration": "#C07A12", "Data migration": "#8E44AD", "Platform": "#6B716D"}
    for i, d in enumerate(devs):
        a, e, t, _, _ = M.PLAN[d]
        ax.barh(i, e - a + 1, left=a - 0.5, color=col[t], height=0.6)
        ax.text(e + 0.6, i, f"{d} {M.DEVS[d][2][:38]}", va="center", fontsize=7, fontname="Segoe UI")
    for ip in (5, 10):
        ax.axvspan(ip - 0.5, ip + 0.5, color="#EEEEEE", zorder=0)
    ax.set_yticks([]); ax.invert_yaxis()
    ax.set_xticks(range(1, 11)); ax.set_xticklabels([f"It {i}\nS{M.IT2S(i)}" for i in range(1, 11)], fontsize=7)
    ax.set_xlim(0.5, 15)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=c, label=t) for t, c in col.items() if t != "Platform"], fontsize=7, loc="lower right")
    ax.set_title("AMI development build plan (iterations 5 and 10 are IP)", fontsize=10, color="#0F5132", fontname="Segoe UI")
    fig.savefig(path, dpi=160, bbox_inches="tight"); plt.close(fig)
    return path


def build_plan():
    D = new_doc("NNWW AMI Development Build Plan", "Build sequence, teams and effort for the 22 AMI developments")
    doc_control(D)
    D.h("1. Approach")
    D.body("AMI developments are built by two teams (AMI S/4 team and AMI Integration) plus the shared Data migration team, in the same iterations as SCv2: iterations 1–4 (sprints 6–9) for the wave-1 BPDs, "
           "iterations 6–9 (sprints 11–14) for wave 2; iterations 5 and 10 are innovation & planning (IP). Effort in person-days.")
    D.figure(gantt(), "Figure 1 – AMI build plan by iteration", 6.8)
    D.h("2. Plan per development")
    rows = [(d, M.DEVS[d][2], p[2], f"It {p[0]}–{p[1]} (S{M.IT2S(p[0])}–S{M.IT2S(p[1])})", *p[3], sum(p[3])) for d, p in sorted(M.PLAN.items(), key=lambda x: (x[1][0], x[0]))]
    D.table(["Dev", "Title", "Team", "Iterations", "Cfg", "ABAP", "Integ", "Fiori/CDS", "Unit", "FUT", "Total"], rows, [0.6, 1.9, 0.9, 1.1, 0.35, 0.4, 0.4, 0.5, 0.35, 0.35, 0.45], size=7)
    tot = collections.Counter()
    for d, p in M.PLAN.items():
        tot[p[2]] += sum(p[3])
    D.h("3. Team effort and capacity")
    D.table(["Team", "Effort (pd)", "Velocity (pts / sprint)", "Peak sprint load"], [(t, tot[t], M.VELOCITY[t], round(max(LOAD[(t, k)] for k in range(6, 16)), 1)) for t in M.TEAMS if tot[t]], [2.0, 1.5, 1.8, 1.7])
    D.h("4. Blocking dependencies")
    D.table(["Development", "Needs", "By"], M.BLOCKING, [1.4, 4.2, 1.4], size=8)
    D.h("5. Architecture runway")
    D.table(["Id", "Enabler", "Team", "Points", "Iterations"], [(r[0], r[1], r[2], r[3], ", ".join(map(str, r[4]))) for r in M.RUNWAY], [0.7, 3.8, 1.2, 0.6, 0.7], size=8)
    D.save(os.path.join(M.OUT, "NNWW_AMI_Development_Build_Plan_v1.0.docx"))
    xlsx(os.path.join(M.OUT, "NNWW_AMI_Development_Build_Tracker_v1.0.xlsx"),
         [("Tracker", ["Dev", "Title", "Type", "Team", "Start sprint", "End sprint", "Effort (pd)", "FS", "TDD", "Build", "Unit test", "FUT", "Status", "Blocker", "Comment"],
           [(d, M.DEVS[d][2], M.TYPE_NAME[M.DEVS[d][1]], p[2], f"S{M.IT2S(p[0])}", f"S{M.IT2S(p[1])}", sum(p[3]), "Draft", "Draft", "Not started", "", "", "Planned",
             next((b[1] for b in M.BLOCKING if d in b[0]), ""), "") for d, p in M.PLAN.items()])])


def sprint_plan():
    D = new_doc("NNWW AMI Sprint Plan", "2-week sprints, logical process flow, epics, features and stories – AMI track")
    doc_control(D)
    D.h("1. Calendar")
    D.body("The AMI track runs on the SCv2 programme calendar (weeks from project start). Sprint 0 is one week; all other sprints are two weeks.")
    D.table(["Sprint", "Weeks", "PI", "Phase", "AMI sprint goal"], [(f"S{k}", "–".join(f"W{w}" for w in sweeks(k)), PI_OF[k], PH_OF[k], AMI_GOALS[k]) for k in range(27)], [0.5, 0.8, 0.6, 1.2, 3.9], size=7.5)
    D.h("2. Logical flow of the business processes")
    D.body("Processes are designed, built and tested in the order in which the business depends on them:")
    for c in M.CH:
        D.bullet(FLOW_WHY[c], f"{c} {M.CH[c][1]}:")
    D.table(["#", "Process", "Name", "BPD", "Built by sprint"], [(i + 1, p, M.PROC[p][1], M.CH[p.split('.')[0]][2], f"S{next(it['sprint'] for it in ITEMS if it['ref'] == p)}") for i, p in enumerate(FLOW_ORDER)], [0.3, 0.5, 3.2, 1.2, 1.0], size=7.5)
    D.h("3. Epics and features")
    for bid, v in BACKLOG.items():
        D.bullet(f"{v['epic']['name']} – features: " + "; ".join(f"{f['id']} {f['name']}" for f in v["features"]), f"{v['epic_id']} ({bid}):")
    D.h("4. Sprint backlogs")
    for k in range(6, 22):
        its = [it for it in ITEMS if it["sprint"] == k]
        if not its:
            continue
        D.h(f"Sprint {k} – {AMI_GOALS[k]}", 2)
        D.table(["Item", "Type", "Ref", "Story", "Team", "Pts"], [(it["id"], it["type"], it["ref"], it["text"], it["team"], round(it["pts"])) for it in its], [0.8, 0.8, 0.6, 3.5, 0.9, 0.4], size=7)
    D.h("5. Team load (points per sprint)")
    D.table(["Team"] + [f"S{k}" for k in range(6, 16)], [(t, *[round(LOAD[(t, k)]) for k in range(6, 16)]) for t in M.TEAMS if t != "Platform"], [1.3] + [0.57] * 10, size=7)
    D.body("Velocity: " + ", ".join(f"{t} {v}" for t, v in M.VELOCITY.items()) + ". Load is levelled to velocity for every team; the IP sprints S10 and S15 remain as buffer.")
    D.save(os.path.join(M.OUT, "NNWW_AMI_Sprint_Plan_v1.0.docx"))
    xlsx(os.path.join(M.OUT, "NNWW_AMI_Sprint_Backlog_v1.0.xlsx"),
         [("Backlog", ["Item", "Type", "BPD", "Ref", "Story", "Team", "Start sprint", "Done sprint", "Points", "Status"], [(it["id"], it["type"], it["bpd"], it["ref"], it["text"], it["team"], f"S{it['start']}", f"S{it['sprint']}", round(it["pts"]), "To do") for it in ITEMS]),
          ("Sprints", ["Sprint", "PI", "Phase", "Goal"], [(f"S{k}", PI_OF[k], PH_OF[k], AMI_GOALS[k]) for k in range(27)])])


DEPT_RULES = [("Metering", "Metering & AMI"), ("Collections", "Credit & Collections"), ("Customer Service", "Customer Service"), ("Billing", "Billing"), ("Field", "Field Services"), ("Clevest", "Field Services"),
              ("IT", "IT & Records"), ("Legal", "Legal / Compliance"), ("Communications", "Communications"), ("SEW", "Partners"), ("Mueller", "Partners")]


def depts(who):
    out = []
    for k, v in DEPT_RULES:
        if k in who and v not in out:
            out.append(v)
    return out or ["BPD owners"]


def workshop_plan():
    D = new_doc("NNWW AMI Workshop Plan by Sprint", f"{len(WSH)} AMI workshops with agenda, participants and questions")
    doc_control(D)
    D.h("1. Summary")
    cnt = collections.Counter(w["sprint"] for w in WSH)
    D.table(["Sprint", "PI", "Workshops", "Categories"], [(f"S{k}", PI_OF[k], cnt[k], ", ".join(sorted({w['cat'] for w in WSH if w['sprint'] == k}))) for k in sorted(cnt)], [0.7, 0.7, 0.9, 4.7], size=8)
    D.body("AMI workshops use slots the SCv2 workshop plan leaves free (AM 09:00, PM 13:30, late 15:30), so shared key users (Metering, Collections, Customer Service, IT) are never double-booked.")
    for k in sorted(cnt):
        D.h(f"Sprint {k} ({PI_OF[k]}) – {cnt[k]} workshop(s)", 1)
        for w in [x for x in WSH if x["sprint"] == k]:
            D.h(f"{w['id']} {w['title']}", 2)
            D.table(["Item", "Detail"], [("When", f"W{w['week']} {w['day']} {w['start']} ({w['dur']})"), ("Category", w["cat"]), ("BPDs", ", ".join(w["bpds"]) or "—"), ("Processes", w["procs"] or "—"),
                                         ("Participants", w["who"]), ("Departments", ", ".join(depts(w["who"]))), ("Objectives", "\n".join(w["objectives"]))], [1.3, 5.7], size=8)
            if w["questions"]:
                D.table(["Q", "Question"], [(q, M.QTEXT.get(q, "")) for q in w["questions"]], [0.6, 6.4], size=7.5)
    D.save(os.path.join(M.OUT, "NNWW_AMI_Workshop_Plan_by_Sprint_v1.0.docx"))
    # questionnaire pack by department
    P = new_doc("NNWW AMI Business Questionnaire Pack", "Discovery questions consolidated per department and workshop")
    doc_control(P)
    by = collections.defaultdict(list)
    for w in WSH:
        for q in w["questions"]:
            for dpt in depts(w["who"]):
                by[dpt].append((q, M.QTEXT.get(q, ""), w["id"], f"W{w['week']} {w['day']}"))
    P.h("1. Instructions")
    P.body("Each department confirms or updates its discovery answers before the listed workshop. Answers go into the pre-workshop questionnaire workbook.")
    for i, dpt in enumerate(sorted(by), 2):
        P.h(f"{i}. {dpt}")
        P.table(["Q", "Question", "Workshop", "Due before", "Answer"], [r + ("",) for r in by[dpt]], [0.5, 3.6, 1.1, 0.9, 0.9], size=7.5)
    P.save(os.path.join(M.OUT, "NNWW_AMI_Business_Questionnaire_Pack_v1.0.docx"))
    xlsx(os.path.join(M.OUT, "NNWW_AMI_Workshop_Plan_v1.0.xlsx"),
         [("Workshops", ["Id", "Sprint", "PI", "Week", "Day", "Start", "Duration", "Category", "Title", "BPDs", "Participants", "Departments", "Questions", "Status"],
           [(w["id"], f"S{w['sprint']}", PI_OF[w["sprint"]], w["week"], w["day"], w["start"], w["dur"], w["cat"], w["title"], ", ".join(w["bpds"]), w["who"], ", ".join(depts(w["who"])), ", ".join(w["questions"]), "Planned") for w in WSH])])


def training():
    D = new_doc("NNWW AMI End-User Training Plan", "Role-based AMI training for go-live")
    doc_control(D)
    D.h("1. Approach")
    D.body("AMI training is delivered with the SCv2 end-user training in sprints 22–23 by NNWW trainers (train-the-trainer in sprint 21). Sessions are hands-on in the training client with Sentryx sandbox responses; "
           "the CSR module (AM08) is embedded in the SCv2 contact-centre curriculum.")
    D.h("2. Audiences")
    D.table(["Role", "Audience", "Users", "Sprint"], [(a[0], a[1], a[2], f"S{a[3]}") for a in M.AUD], [1.6, 2.6, 1.0, 1.0])
    D.h("3. Modules")
    D.table(["Module", "Title", "Hours", "Roles", "Processes"], [(m[0], m[1], m[2], ", ".join(m[3]), ", ".join(m[4]) or "—") for m in M.TRAIN], [0.6, 2.4, 0.5, 2.0, 1.5], size=7.5)
    for m in M.TRAIN:
        D.h(f"{m[0]} {m[1]}", 2)
        for o in m[5]:
            D.bullet(o)
    D.h("What changes for users compared with ECC today", 2)
    D.body("Each module covers the changes agreed in the AMI process impact workshop (NNWW_AMI_Process_Impact_Assessment_v1.0).")
    D.table(["Module", "Change vs ECC today"], [(m[0] + " " + m[1], M.TRAIN_IMPACT[m[0]]) for m in M.TRAIN], [2.6, 4.4], size=8)
    D.h("4. Sessions")
    rows = []
    n = 0
    for a in M.AUD:
        mods = [m for m in M.TRAIN if a[0] in m[3]]
        hrs = sum(m[2] for m in mods)
        groups = max(1, -(-a[2] // 8))
        for g in range(groups):
            n += 1
            rows.append((f"AT{n:02d}", a[1], f"Group {g + 1}", ", ".join(m[0] for m in mods), hrs, f"S{a[3]}", "Training room / virtual"))
    D.table(["Session", "Audience", "Group", "Modules", "Hours", "Sprint", "Location"], rows, [0.6, 1.6, 0.7, 1.9, 0.5, 0.6, 1.1], size=7.5)
    D.h("5. Proficiency and readiness")
    for b in ["Exercise completion ≥ 90 % per user", "Collections and AMI supervisors certified on disconnect release, approval and emergency stop before go-live", "Job aids: quick reference per role; AMI cockpit guide"]:
        D.bullet(b)
    D.save(os.path.join(M.OUT, "NNWW_AMI_End_User_Training_Plan_v1.0.docx"))
    xlsx(os.path.join(M.OUT, "NNWW_AMI_Training_Tracker_v1.0.xlsx"),
         [("Sessions", ["Session", "Audience", "Group", "Modules", "Hours", "Sprint", "Location", "Trainer", "Date", "Attendance", "Proficiency"], [r + ("", "", "", "") for r in rows])])


if __name__ == "__main__":
    build_plan(); sprint_plan(); workshop_plan(); training()
    print(len(WSH), "workshops;", len(ITEMS), "backlog items")
