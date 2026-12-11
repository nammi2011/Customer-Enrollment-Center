# -*- coding: utf-8 -*-
"""NNWW - Workshop Plan by Sprint (v1.0): every business workshop from Sprint 1 to Sprint 26 with exact slot,
content (objectives, timed agenda, inputs, decisions, outputs) and the pre-workshop questionnaires clubbed per
business department; plus a Business Questionnaire Pack (to send) and an Excel workbook with date formulas.

Sources: BPD Workshop Pack (37 fit-to-standard workshops, 81 questions), Sprint Plan (stories per sprint),
Development Build Plan (development start sprints), Technical Design Index (open points), Test Strategy,
Data Migration Design, Project Plan. Weeks count from project start (W1–W3 = Sprint 0, Preparation).

Usage: python build_nnww_scv2_workshop_plan.py
"""
import os, sys, math, collections, datetime
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_alignment as _AL; _AL.hook_saves(legacy_data=True)  # planning data per earlier work item; SC IDs → master list D1–D9, G10–G12 in every saved file
DATE = datetime.date.today().strftime("%d %B %Y")


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


WP = load("build_nnww_scv2_bpd_workshop_pack.py", "# ------------------------------------------------------------------ legacy objects per BPD")
SP = load("build_nnww_scv2_sprint_plan.py", "# ------------------------------------------------------------------ figures")
TS = load("build_nnww_scv2_test_strategy.py", "\n# ================================================================== document\n")
BP, BrandedDoc, SC = SP["BP"], SP["BrandedDoc"], SP["SC"]
WS, Q, SAP_OBJ, fit = WP["WS"], WP["Q"], WP["SAP_OBJ"], WP["fit"]
PROC, PLAN, ITEMS, sweeks = SP["PROC"], SP["PLAN"], SP["ITEMS"], SP["sweeks"]


def wt_label(d):
    """v1.3: walkthrough title on the master list (D1–D9, G10–G12); removed / configuration items without a legacy ID."""
    dg = _AL.dg_for(d)
    ms = [m for m in re.findall(r"\b[DG]\d{1,2}\b", dg) if _AL.is_master(m)]
    t = ROWS[d]["title"]
    if ms:
        return f"{' + '.join(ms)} {t}"
    if dg.startswith("Removed"):
        return f"{t} (removed – AMI outside SvC)"
    m = re.match(r"(G\d\d) \(contingent\)", _AL.relabel(d))
    if m:
        return f"{t} ({m.group(1)}, contingent)"
    return f"{t} ({dg[0].lower() + dg[1:]})" if dg else t


def dev_questions(d):
    """v1.3: design-walkthrough questions on the master list – AMI / Sentryx items are outside the SvC scope; builds point to their FDD."""
    dg = _AL.dg_for(d)
    ms = [m for m in re.findall(r"\b[DG]\d{1,2}\b", dg) if _AL.is_master(m)]
    opens = [o for o in ROWS[d]["opens"] if not re.search(r"\bAMI\b|Sentryx|valve", o)]
    if dg.startswith("Removed"):
        return ["Please confirm this item is removed: AMI / MDM integration is outside the SvC scope (Development Register v1.0) – no SvC work planned."]
    out = [f"Please confirm the business rules, volumes and test cases in the {m} FDD (Gap Designs pack) – {_AL.DEVS[m][0]}." for m in ms]
    return (out + [f"Please provide the NNWW decision or input: {o}" for o in opens])[:6]
CONS = {c[0]: c for c in WP["CONS"]}
ROWS = BP["ROWS"]
E2E, AT = TS["E2E"], TS["AT"]
OUT = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Workshop_Plan_by_Sprint_v1.3.docx")
OUT_Q = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Business_Questionnaire_Pack_v1.3.docx")
OUT_X = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Workshop_Plan_v1.3.xlsx")

DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri"]
SLOTS = [("AM", "09:00"), ("PM", "13:30")]


def sprint_weeks(k):
    return [1, 2, 3] if k == 0 else [2 * k + 2, 2 * k + 3]     # SOW: Sprint 0 = Preparation (M1); Discover from W4


def day_index(week, day):          # working-day index from W1 Mon = 0
    return (week - 1) * 5 + day


def from_index(i):
    return i // 5 + 1, i % 5


def when(week, day, slot=None):
    return f"W{week} {DAYS[day]}" + (f" {slot}" if slot else "")


def hours(d):
    return float(d.split()[0]) if d.split()[1] == "h" else 6.5 * float(d.split()[0])


# ------------------------------------------------------------------ departments
def dept_of(tok):
    t = tok.strip()
    rules = [("Customer Service", "Customer Service"), ("trainers", "Customer Service"), ("Billing", "Billing"), ("Collections", "Credit & Collections"),
             ("Credit", "Credit & Collections"), ("Metering", "Metering & AMI"), ("Field", "Field Services"), ("Clevest", "Field Services"),
             ("Water Quality", "Water Quality & Cross-Connection"), ("Compliance", "Water Quality & Cross-Connection"), ("Cross-Connection", "Water Quality & Cross-Connection"),
             ("Engineering", "Engineering / New Service"), ("Finance", "Finance"), ("Communications", "Communications"), ("Records", "IT & Records"),
             ("SEW", "Partners"), ("IVR vendor", "Partners"), ("contact-centre vendor", "Partners"), ("HRSD", "Partners"), ("IT", "IT & Records")]
    for k, v in rules:
        if k in t:
            return v
    return None


def depts(att, bpds=()):
    out = []
    for tok in att.replace(" + ", ", ").split(","):
        if "pprover" in tok:
            for b in bpds:
                for x in (CONS[b][3], CONS[b][4]):
                    for part in x.split(" / "):
                        d = dept_of(part) if part != "—" else None
                        if d and d not in out:
                            out.append(d)
            continue
        d = dept_of(tok)
        if d and d not in out:
            out.append(d)
    return out


BUSINESS = ["Customer Service", "Billing", "Credit & Collections", "Metering & AMI", "Field Services", "Water Quality & Cross-Connection",
            "Engineering / New Service", "Finance", "Communications", "IT & Records"]


def owner(b):
    return dept_of(CONS[b][3].split(" / ")[0])


# ------------------------------------------------------------------ workshop model
WSH = []                     # all workshops
BUSY = collections.defaultdict(list)   # day index -> [(slot, bpds, full)]


def free(di, slot, bpds, full=False):
    used = BUSY[di]
    if any(u[2] for u in used):
        return False
    if full:
        return not used
    if any(u[0] == slot for u in used):
        return False
    return not any(set(u[1]) & set(bpds) for u in used if u[1])


def place(k, bpds=(), earliest=None, days=None, slots=("AM", "PM"), full=False, ndays=1, weeks=None):
    wk = weeks or sprint_weeks(k)
    cands = [day_index(w, d) for w in wk for d in range(5)]
    for di in cands:
        if earliest is not None and di < earliest:
            continue
        if days is not None and from_index(di)[1] not in days:
            continue
        if full:
            span = [di + j for j in range(ndays)]
            if all(s in cands and free(s, None, (), True) for s in span):
                for s in span:
                    BUSY[s].append(("FULL", list(bpds), True))
                return di, "Full day" if ndays == 1 else f"{ndays} days"
            continue
        for sl in slots:
            if free(di, sl, bpds):
                BUSY[di].append((sl, list(bpds), False))
                return di, sl
    raise RuntimeError(f"no slot in S{k} for {bpds}")


def add(k, di, slot, **kw):
    w, d = from_index(di)
    rec = dict(sprint=k, di=di, week=w, day=d, slot=slot, start=("09:00" if slot in ("AM", "Full day") or "days" in slot else "13:30"), **kw)
    rec.setdefault("questions", [])
    rec.setdefault("bpds", [])
    WSH.append(rec)
    return rec


def agenda(total_h, items):
    """items: list of (weight, text) -> list of (minutes, text) summing to total minutes."""
    tot = int(round(total_h * 60))
    s = sum(w for w, _ in items)
    mins = [max(5, int(round(tot * w / s / 5.0)) * 5) for w, _ in items]
    mins[-1] += tot - sum(mins)
    return list(zip(mins, [t for _, t in items]))


def devs_of(refs):
    out = []
    for r in refs:
        if r in PROC:
            for t in PROC[r][4].split(","):
                t = t.strip()
                if t.startswith("SC-") and t not in out:
                    out.append(t)
    return out


def bpd_decisions(b, i, n=6):
    """v1.3: proposed decisions (Configuration Guide v1.4) and master-list builds to confirm in workshop i of BPD b."""
    dw = WP["DEC_WS"].get(b, {})
    out = [f"{t}: {_AL.relabel(d)}" for t, d, _s in _AL.BPD_DECISIONS.get(b, []) if dw.get(t, 1) == i]
    out += [f"{d} – {_AL.DEVS[d][0]}: confirm need or no-development fallback" for d in _AL.DEVS if _AL.OWNER[d] == b and WP["BUILD_WS"][d] == i]
    return out[:n]


def decisions_for(devs, n=6):
    out = []
    for d in devs:
        for o in ROWS[d]["opens"]:
            if o not in out:
                out.append(f"{o} ({d})")
    return out[:n]


INTEG = {"fts": "Solution architect (facilitator), SCv2 functional lead, S/4 Utilities consultant, BPD team lead",
         "design": "Solution architect, SCv2 functional lead, S/4 Utilities / FI-CA consultant, developer for linked developments",
         "playback": "Solution architect, BPD team lead, PMO", "build": "BPD team lead, developer, functional owner, test analyst",
         "test": "Test lead, BPD team lead, functional consultants", "train": "Change lead, trainer", "deploy": "Cutover manager, RTE, PMO, test lead"}

# ------------------------------------------------------------------ Discover: fit-to-standard workshops (same sprint allocation as the Sprint Plan)
WS_SPRINT = {"BPD-01": [2], "BPD-02": [2, 3], "BPD-03": [2, 3], "BPD-04": [3], "BPD-05": [3], "BPD-06": [3, 4], "BPD-07": [4], "BPD-08": [4]}
QID = {b: [(f"{b[-2:]}.{i}", q[0], q[1]) for i, q in enumerate(Q[b], start=1)] for b in Q}

di, sl = place(1, days=[1], slots=("AM",))
add(1, di, sl, cat="Gate / planning", title="Fit-to-standard kickoff and questionnaire briefing", bpds=list(CONS), dur="2 h",
    nnww="BPD approvers and co-approvers, key users of all 8 BPDs", integ=INTEG["playback"],
    objectives=["Explain the fit-to-standard approach, the 8 BPDs and the sign-off path", "Hand out the consolidated questionnaires per department and agree due dates",
                "Confirm key users and availability for Sprints 2–5"],
    agenda=agenda(2, [(1, "Programme context: CRM 7.0 → SCv2 + S/4HANA Utilities, timeline to go-live"), (2, "Fit-to-standard method: demo, deltas, decisions, playback, sign-off"),
                      (2, "Walk through the department questionnaires and due dates"), (1, "Workshop calendar Sprints 2–5 and key-user nominations"), (1, "Questions and next steps")]),
    inputs=["BPD Catalogue v1.4", "Workshop calendar (this plan)", "Business Questionnaire Pack"], decisions=["Key users per BPD", "Questionnaire due dates accepted"],
    outputs=["Named key users per workshop", "Questionnaires distributed"])
di, sl = place(1, days=[3], slots=("AM",))
add(1, di, sl, cat="Fit-to-standard", title="SAP Service Cloud V2 standard show-and-tell", bpds=list(CONS), dur="3 h",
    nnww="Key users of all BPDs, Customer Service supervisors", integ=INTEG["fts"],
    objectives=["Show the SCv2 agent desktop, Customer Hub, cases and utilities processes end to end", "Build a shared picture before the detailed workshops"],
    agenda=agenda(3, [(2, "Agent desktop, Customer Hub, search and timeline"), (2, "Move-in / move-out wizard and premise workspace"), (2, "Cases, routing and SLA"),
                      (1, "Service order to S/4HANA Service"), (1, "Questions")]),
    inputs=["SCv2 demo tenant"], decisions=[], outputs=["Early observations logged per BPD"])

last_ws = {}
for b, wl in WS.items():
    work = [(i, w) for i, w in enumerate(wl, start=1) if w[1] != "Playback"]
    for j, (i, w) in enumerate(work):
        k = WS_SPRINT[b][j * len(WS_SPRINT[b]) // len(work)]
        earliest = last_ws.get(b, -99) + 2
        di, sl = place(k, bpds=[b], earliest=earliest)
        last_ws[b] = di
        refs = [r.strip() for r in w[2].split(",") if r.strip() in PROC]
        dv = devs_of(refs)
        qs = [q for q in QID[b] if q[1] == i]
        demo = [(2, f"{r} {PROC[r][1]} – {SAP_OBJ.get(r, '')}") for r in refs]
        typ = w[1]
        if "demo" in typ.lower() or "Fit-to-standard" in typ:
            items = [(1, "Objectives and recap of questionnaire answers")] + (demo or [(3, "Demo of the standard process")]) + \
                    [(2, "Fit / delta discussion per process"), (1, "Decisions, configuration values and actions")]
            cat = "Fit-to-standard"
        else:
            items = [(1, "Recap of questionnaire answers and constraints")] + [(2, f"Design options: {r} {PROC[r][1]}") for r in refs] + \
                    [(2, "Decisions on rules and values"), (1, "Open points, owners and due dates")]
            cat = "Design"
        add(k, di, sl, cat=cat, title=w[0], bpds=[b], dur=w[3], nnww=w[4], integ=INTEG["fts" if cat == "Fit-to-standard" else "design"], ws_no=i, refs=refs,
            objectives=[f"Confirm the standard fit for processes {', '.join(refs) or 'in scope'}", "Capture NNWW rules and values for configuration (CDD)",
                        "Confirm the proposed decisions (Configuration Guide v1.4) and the master-list builds for this BPD"],
            agenda=agenda(hours(w[3]), items),
            inputs=[f"Questionnaire answers {qs[0][0]}–{qs[-1][0]}" if qs else "BPD draft section", f"{b} draft (BPD Drafts)", "Legacy object list (BPD Workshop Pack)"],
            decisions=bpd_decisions(b, i) or ["Configuration values per process"],
            outputs=[f"Fit classification: " + "; ".join(f"{r} {fit(PROC[r])}" for r in refs) if refs else "Fit classification", "Configuration values for CDD", "Updated BPD section and actions"],
            questions=[q[0] for q in qs])
for b, wl in WS.items():
    for i, w in enumerate(wl, start=1):
        if w[1] != "Playback":
            continue
        k = 4 if CONS[b][5] == 1 else 5
        di, sl = place(k, bpds=[b], earliest=last_ws[b] + 3)
        add(k, di, sl, cat="Playback", title=w[0], bpds=[b], dur=w[3], nnww=f"Approver ({CONS[b][3]})" + (f", co-approver ({CONS[b][4]})" if CONS[b][4] != "—" else "") + ", key users",
            integ=INTEG["playback"], ws_no=i,
            objectives=[f"Play back the {b} design end to end", "Confirm FRICE-W list and open points", "Obtain BPD sign-off (or conditions)"],
            agenda=agenda(hours(w[3]), [(1, "Scope and processes recap"), (3, "Walk through BPD draft: process flows, fit decisions, configuration"),
                                        (1, "FRICE-W and open points"), (1, "Sign-off decision and conditions")]),
            inputs=[f"{b} BPD draft v0.x", "Workshop minutes", "Open-point log"], decisions=[f"{b} sign-off"], outputs=[f"Signed {b} (or conditional sign-off)", "Final open-point owners"])
di, sl = place(9, days=[0, 1], slots=("AM",))
add(9, di, sl, cat="Playback", title="Design gate (G4): design package, integration architecture and WRICEF inventory sign-off", bpds=list(CONS), dur="3 h", nnww="Business Owners, NNWW IT lead, BPD approvers",
    integ=INTEG["playback"], objectives=["Walk through the Solution Design, developments and integration", "Sign the design package and agree the WRICEF inventory (Design gate G4)"],
    agenda=agenda(3, [(1, "Solution overview and BPD sign-off status"), (2, "Developments (22), integration and data migration"), (1, "Security, test and project plan"), (1, "Sign-off (G4)")]),
    inputs=["Solution Design v1.1", "Technical Design Index", "Project Plan"], decisions=["Design package sign-off and WRICEF inventory agreed (G4)"], outputs=["Signed SDD-01"])
di, sl = place(5, full=True, ndays=2, weeks=[13])
add(5, di, sl, cat="Gate / planning", title="Discover gate (G3) and foundation-build planning (2 days)", bpds=[], dur="2 days", nnww="Steering committee (day 1 morning), City project manager, key users",
    integ="All build teams", objectives=["Accept the Discover deliverables (requirements matrix, interface register, assessment)", "Plan the foundation build and draft the WRICEF inventory"],
    agenda=[(390, "Day 1: Discover deliverables review, gate decision, foundation-build scope"), (390, "Day 2: team plans, dependencies, WRICEF inventory draft, risks")],
    inputs=["Discover deliverables", "BPD playback results"], decisions=["Discover gate (G3)", "Foundation-build scope"], outputs=["Foundation-build plan; WRICEF inventory draft"])

# ------------------------------------------------------------------ build sprints
BUILD = list(range(6, 16))                         # every 2-week build sprint: F1–F4 (S6–S9), 1a–3b (S10–S15)
BNAME = {**{5 + k: f"F{k}" for k in range(1, 5)}, **{10 + k: f"{1 + k // 2}{'ab'[k % 2]}" for k in range(6)}}
us = [r for r in ITEMS if r["kind"] == "User story"]
for k in BUILD:
    nxt = k + 1 if k + 1 in BUILD else (k + 2 if k + 2 in BUILD else None)
    # development design walkthroughs at start sprint
    for d in sorted(PLAN, key=lambda d: d):
        if 5 + PLAN[d][0] != k:
            continue
        b = ROWS[d]["bpd"]
        di, sl = place(k, bpds=[b], weeks=[sprint_weeks(k)[0]])
        add(k, di, sl, cat="Design walkthrough", title=f"{wt_label(d)} – design walkthrough", bpds=[b], dur="1.5 h",
            nnww=f"{CONS[b][3]} key users" + (" (contingent – confirm need first)" if PLAN[d][4] else ""), integ=INTEG["build"], dev=d,
            objectives=[f"Walk through FS / TDD of {d} with the business", "Close business open points before build", f"Confirm the {ROWS[d]['tests']} FS test cases and test data"],
            agenda=agenda(1.5, [(1, "Requirement and scope recap (FS)"), (2, "Solution walkthrough (TDD) and screens / messages"), (2, "Open points and decisions"), (1, "Test cases and test data")]),
            inputs=[f"FS {d} v0.1", f"TDD {d} v1.0 draft"], decisions=[q.replace("Please provide the NNWW decision or input: ", "") for q in dev_questions(d)] or ["No open business points"], outputs=["Decisions logged; TDD updated", "Definition of Ready confirmed"],
            questions=[f"{d}.Q{i}" for i in range(1, len(dev_questions(d)) + 1)])
    # backlog refinement for next build sprint
    if nxt:
        nx = [r for r in us if r["sprint"] == nxt]
        if nx:
            bp = sorted({r["bpd"] for r in nx})
            wk2 = sprint_weeks(k)[1]
            di, sl = place(k, bpds=[], days=[2], weeks=[wk2])
            add(k, di, sl, cat="Backlog refinement", title=f"Backlog refinement for Sprint {nxt}", bpds=bp, dur="1.5 h",
                nnww="Key users of " + ", ".join(bp), integ="Product Management, BPD team leads",
                objectives=[f"Refine {len(nx)} user stories planned for Sprint {nxt}", "Confirm acceptance criteria and test data"],
                agenda=agenda(1.5, [(1, "Sprint goal and dependencies")] + [(1, f"{r['id']} {r['ref']} {PROC[r['ref']][1]}") for r in nx[:6]] + ([(1, f"… and {len(nx) - 6} more stories")] if len(nx) > 6 else []) + [(1, "Ready / not ready decisions")]),
                inputs=["Sprint Backlog workbook", "Story acceptance criteria"], decisions=["Stories Ready for Sprint %d" % nxt], outputs=["Refined stories; DoR met"])
    # business sprint review
    done = [r for r in us if r["sprint"] == k]
    en = sorted({r["ref"] for r in ITEMS if r["sprint"] == k and r["kind"] == "Enabler story" and r["slice"].split("/")[0] == r["slice"].split("/")[1]})
    bp = sorted({r["bpd"] for r in done} | {ROWS[d]["bpd"] for d in en})
    di, sl = place(k, bpds=[], days=[4], slots=("PM",), weeks=[sprint_weeks(k)[1]])
    add(k, di, sl, cat="Sprint review", title=f"Sprint {k} (build sprint {BNAME[k]}) review with business", bpds=bp, dur="2 h", nnww="BPD product owners, key users of " + (", ".join(bp) or "active BPDs"),
        integ="Build teams", objectives=[f"Demonstrate {len(done)} user stories and {len(en)} completed developments", "Collect acceptance and feedback"],
        agenda=agenda(2, [(1, "Sprint goal and results")] + [(2, "Demo: " + ", ".join(f"{r['ref']} {PROC[r['ref']][1][:30]}" for r in done[:4]))] * (1 if done else 0) +
                      [(1, "Demo developments: " + ", ".join(en))] * (1 if en else 0) + [(1, "Feedback, acceptance, next sprint")]),
        inputs=["Sprint backlog"], decisions=["Story acceptance by the BPD product owners"], outputs=["Accepted stories; feedback items in backlog"])

# data migration workshops
for k, title, dev, agenda_items, dec in [
        (11, "Initial load: object scope and cleansing rules", "SC-C02", [(1, "Objects M01–M06, M13 and volumes"), (2, "Cleansing rules and owners (9)"), (1, "Check reports and weekly cadence")], ["Cleansing owners and deadlines", "Inactive customers in or out"]),
        (12, "Interaction history: CRM category → SCv2 mapping sign-off", "SC-C01", [(1, "Channels and process types in scope"), (3, "Category mapping table review"), (1, "Rejected-record handling")], ["Category mapping signed", "Archive approach for history > 24 months"])]:
    di, sl = place(k, bpds=["BPD-03" if dev == "SC-C01" else "BPD-01"])
    add(k, di, sl, cat="Data migration", title=title, bpds=["BPD-01" if dev == "SC-C02" else "BPD-03"], dur="2 h", nnww="NNWW data owner, Customer Service leads, IT", integ="Data migration lead, BPD team lead",
        objectives=[f"Confirm {dev} rules with the data owner"], agenda=agenda(2, agenda_items), inputs=[f"FS {dev}", "Data Migration Design v1.0", "Conversion Technical Design"],
        decisions=dec, outputs=["Signed mapping / rules for mock 1"], questions=[f"{dev}.Q{i}" for i in range(1, 3)])
# business playbacks: end of the foundation (F4 = S9) and of each SOW build sprint (1b = S11, 2b = S13, 3b = S15)
for k, n_, t, what, dec in [
        (9, 1, "Business playback 1 – foundation increment (input to the Design gate G4)", "foundation sprints F1–F4: customer and account model, move wizard, contact-centre and case framework, core payments, SAP integration packages", "Foundation increment accepted; changes to backlog or change control"),
        (11, 2, "Business playback 2 – SOW build sprint 1 increment", "SOW sprint 1 (sprints 1a–1b): wave-1 features end to end with S/4HANA; billing inquiries and corrections", "Sprint-1 increment accepted; backlog re-prioritised for sprint 2"),
        (13, 3, "Business playback 3 – SOW build sprint 2 increment", "SOW sprint 2 (sprints 2a–2b): metering, AMI and service orders; regulatory cases; communications; partner integrations", "Sprint-2 increment accepted; SIT scope confirmed"),
        (15, 4, "Business playback 4 – complete solution, mock 1, build complete (G5)", "complete solution on mock-1 data – every BPD as an end-to-end scenario", "Build complete (G5); SIT1 go")]:
    di, sl = place(k, days=[4, 3, 2], slots=("AM", "PM"), weeks=[sprint_weeks(k)[1]])
    add(k, di, sl, cat="Playback", title=t, bpds=list(CONS), dur="3 h", nnww="BPD owners (product owners), steering-committee delegate, key users", integ="All build teams, scrum master",
        objectives=[f"Walk the {what} through end-to-end business scenarios", "BPD owners accept the increment; capture changes"],
        agenda=agenda(3, [(1, "Sprint goals and what was built"), (4, "End-to-end business scenarios per BPD (live in the SvC test tenant)"), (1, "Acceptance per BPD, feedback, change requests")]),
        inputs=["Sprint review results", "Scenario scripts per BPD", "Acceptance checklist"], decisions=[dec], outputs=[f"Playback {n_} acceptance record", "Feedback items in the backlog"])
di, sl = place(9, full=True, ndays=2, weeks=[sprint_weeks(9)[1]])
add(9, di, sl, cat="Gate / planning", title="Build-sprint planning for sprints 1–3 (2 days)", bpds=[], dur="2 days", nnww="City project manager, key users (day 1 morning)", integ="All build teams",
    objectives=["Plan build sprints 1–3 from the agreed WRICEF inventory"], agenda=[(390, "Day 1: WRICEF inventory, sprint goals, team breakouts"), (390, "Day 2: dependencies, capacity, risks, commitment")],
    inputs=["Agreed WRICEF inventory", "Sprint Plan"], decisions=["Sprint 1–3 scope"], outputs=["Committed sprint plans"])
di, sl = place(15, bpds=["BPD-03"], days=[3])
add(15, di, sl, cat="Data migration", title="Mock 1 reconciliation review", bpds=["BPD-01", "BPD-03"], dur="1.5 h", nnww="NNWW data owner, Customer Service leads", integ="Data migration lead",
    objectives=["Review mock 1 counts, samples and rejects"], agenda=agenda(1.5, [(2, "Reconciliation results"), (2, "Rejected records and decisions"), (1, "Actions for mock 2")]),
    inputs=["Mock 1 reconciliation reports"], decisions=["Reject handling", "Mock 2 go"], outputs=["Mock 2 action list"])

# ------------------------------------------------------------------ test sprints
def simple(k, cat, title, bpds, dur, nnww, integ, obj, items, inputs, dec, outs, days=None, slots=("AM", "PM"), weeks=None, qs=None):
    di, sl = place(k, bpds=bpds if len(bpds) == 1 else [], days=days, slots=slots, weeks=weeks)
    return add(k, di, sl, cat=cat, title=title, bpds=list(bpds), dur=dur, nnww=nnww, integ=integ, objectives=obj, agenda=agenda(hours(dur), items),
               inputs=inputs, decisions=dec, outputs=outs, questions=qs or [])


simple(16, "Test", "SIT scenario walkthrough with business", list(CONS), "3 h", "Key users of all BPDs", INTEG["test"],
       [f"Walk through the {len(E2E)} end-to-end scenarios and their test data", "Agree business verification points"],
       [(1, "SIT approach and calendar"), (4, f"Scenarios E2E-01 … E2E-{len(E2E):02d}"), (1, "Test data and verification")], ["Test Strategy v1.0", "E2E scenario list"], ["Business verification points"], ["Scenario list confirmed"], days=[0, 1])
simple(17, "Test", "SIT 1 results review", list(CONS), "1.5 h", "BPD approvers, key users", INTEG["test"], ["Review SIT 1 results and defects"],
       [(2, "Results by scenario"), (2, "Open defects and priorities"), (1, "SIT 2 readiness")], ["SIT1 report"], ["Defect priorities"], ["SIT2 go"], days=[4], weeks=[37])
for k, grp in ((20, ["BPD-01", "BPD-02", "BPD-03", "BPD-04"]), (21, ["BPD-05", "BPD-06", "BPD-07", "BPD-08"])):
    for b in grp:
        n_at = sum(1 for a in AT if a[1] == b)
        simple(k, "UAT preparation", f"UAT script walkthrough – {b} {CONS[b][1]}", [b], "1.5 h", f"{CONS[b][3]} UAT testers and approver", INTEG["test"],
               [f"Walk through {n_at} acceptance tests and UAT scripts for {b}", "Confirm testers, data and schedule"],
               [(1, "UAT scope and schedule"), (3, "Script walkthrough"), (1, "Testers and data")], [f"UAT scripts {b}", "Test Cases workbook"], ["UAT scripts approved"], ["Approved scripts; tester roster"],
               qs=[f"UAT-{b}.Q{i}" for i in range(1, 4)])
simple(20, "Test", "SIT2 partner results review", list(CONS), "1.5 h", "BPD approvers, IT", INTEG["test"], ["Review partner scenario results"],
       [(2, "Partner scenarios"), (2, "Defects"), (1, "Exit readiness")], ["SIT2 status"], ["Defect priorities"], ["SIT2 exit plan"], days=[4], weeks=[43])
simple(21, "Data migration", "Mock 2 reconciliation review", ["BPD-01", "BPD-03"], "1.5 h", "NNWW data owner", "Data migration lead", ["Confirm mock 2 as UAT data"],
       [(2, "Reconciliation"), (1, "Rejects"), (1, "UAT data sign-off")], ["Mock 2 reports"], ["UAT data accepted"], ["Signed reconciliation"], days=[3], weeks=[45])
simple(21, "Test", "NFR, security and SIT completion review (G6)", list(CONS), "1.5 h", "NNWW IT lead, Customer Service management", INTEG["test"], ["Review performance and security results and the SIT completion report (G6)"],
       [(2, "NFR results"), (2, "Security and PCI findings"), (1, "G6 decision")], ["Performance and security reports", "SIT completion report"], ["G6 reached"], ["SIT completion report accepted"], days=[4], weeks=[45])
simple(22, "UAT", "UAT kickoff (City-led)", list(CONS), "1 h", "City UAT lead, all UAT testers and approvers", INTEG["test"], ["Start UAT: process, tools, defect handling"],
       [(1, "UAT calendar"), (1, "Defect process"), (1, "Tools and access")], ["UAT plan"], [], ["UAT started"], days=[0], slots=("AM",))
di, sl = place(22, full=True, ndays=2, weeks=[47], days=[1])
add(22, di, sl, cat="Gate / planning", title="Deploy planning (2 days)", bpds=[], dur="2 days", nnww="City project manager, cutover and training leads", integ="All teams",
    objectives=["Commit the cutover plan and go / no-go criteria"], agenda=[(390, "Day 1: cutover strategy, run sheet, roles"), (390, "Day 2: go / no-go criteria, risks, rollback")],
    inputs=["Cutover plan draft"], decisions=["Cutover plan and criteria"], outputs=["Approved cutover plan"])
for k, grp in ((23, ["BPD-01", "BPD-02", "BPD-03", "BPD-04"]), (24, ["BPD-05", "BPD-06", "BPD-07", "BPD-08"])):
    for b in grp:
        simple(k, "UAT sign-off", f"UAT acceptance and sign-off – {b}", [b], "1 h", f"Approver ({CONS[b][3]})" + (f", co-approver ({CONS[b][4]})" if CONS[b][4] != "—" else ""), INTEG["test"],
               [f"Accept {b} based on UAT results"], [(2, "UAT results and open defects"), (1, "Sign-off decision")], [f"UAT report {b}"], [f"{b} acceptance"], [f"Signed acceptance {b}"], weeks=[sprint_weeks(k)[1]])
ROLES = [("CSR", "Customer Service"), ("Supervisor", "Customer Service"), ("Billing", "Billing"), ("Collections", "Credit & Collections"), ("Metering", "Metering & AMI"), ("Field / dispatch", "Field Services")]
for k, rl in ((22, ROLES[:3]), (23, ROLES[3:])):
    for r, dp in rl:
        simple(k, "Training", f"Train-the-trainer – {r}", [], "3 h", f"{dp} super-users / trainers", INTEG["train"], [f"Prepare trainers for {r} end-user training"],
               [(3, "Role scenarios in SCv2"), (1, "Training material and WalkMe"), (1, "Session plan")], ["Training material", "WalkMe content"], [], ["Certified trainers"])
simple(24, "Deploy", "UAT completion review (G7)", list(CONS), "1.5 h", "Steering committee, BPD approvers", INTEG["deploy"], ["Confirm UAT completion and the 8 BPD acceptances"],
       [(2, "UAT sign-offs and open defects"), (1, "Readiness"), (1, "Decision")], ["UAT summary", "Defect report"], ["G7 reached"], ["Decision minutes"], days=[3], weeks=[51])


# ------------------------------------------------------------------ deploy sprints
simple(24, "Deploy", "Floor-support and key-user readiness briefing", list(CONS), "2 h", "Key users, Customer Service supervisors", INTEG["deploy"], ["Prepare key users as floor support"],
       [(1, "Go-live support model"), (1, "Issue reporting"), (1, "Daily triage in hypercare")], ["Support plan"], [], ["Floor support roster drafted"], days=[0], slots=("AM",),
       qs=["DEP.Q1", "DEP.Q2"])
for k, rl in ((24, ROLES[:3]), (25, ROLES[3:])):
    for r, dp in rl:
        simple(k, "Training", f"End-user training – {r} (session 1 of [n])", [], "3 h", f"{dp} users", INTEG["train"], [f"Train {r} users on SCv2"],
               [(3, "Hands-on role scenarios"), (1, "WalkMe and help"), (1, "Assessment")], ["Training material"], [], ["Users trained; attendance recorded"], qs=[f"TRN-{r}.Q1"])
for n, k in enumerate((22, 23), start=1):
    simple(k, "UAT", f"UAT progress review {n}", list(CONS), "1 h", "City UAT lead, Customer Service management", INTEG["test"], ["Review UAT progress, defects and trend"],
           [(2, "Results and defects"), (1, "Trend against exit criteria")], ["UAT defect log"], ["Fix priorities"], ["Review minutes"], days=[4], weeks=[sprint_weeks(k)[1]])
simple(25, "Deploy", "Mock cutover walkthrough", list(CONS), "2 h", "NNWW IT, data owner, Customer Service management", INTEG["deploy"], ["Walk through run sheet and roles"],
       [(2, "Run sheet"), (1, "Roles and communications"), (1, "Rollback")], ["Run sheet", "Cutover plan"], ["Cutover roles confirmed"], ["Rehearsal ready"], days=[0, 1, 2], weeks=[52])
simple(25, "Deploy", "Mock cutover results and cutover go / no-go", list(CONS), "1.5 h", "Steering committee", INTEG["deploy"], ["Decide cutover go / no-go"],
       [(2, "Mock cutover timings and reconciliation"), (1, "Business readiness"), (1, "Decision")], ["Mock cutover report"], ["Cutover go / no-go"], ["Decision minutes"], days=[3, 1], weeks=[53])
simple(25, "Deploy", "Business readiness review", list(CONS), "1.5 h", "BPD approvers, Customer Service management, Communications", INTEG["deploy"], ["Confirm business readiness for go-live"],
       [(1, "Training completion"), (1, "Floor support roster"), (1, "Customer communications"), (1, "Open items")], ["Readiness checklist"], ["Readiness confirmed"], ["Readiness sign-off"], days=[1, 2, 3, 4], weeks=[52],
       qs=["DEP.Q3", "DEP.Q4"])
simple(25, "Deploy", "Final go / no-go", list(CONS), "1 h", "Steering committee", INTEG["deploy"], ["Final decision before freeze"], [(2, "Criteria status"), (1, "Decision")],
       ["Go / no-go criteria"], ["Go-live go / no-go"], ["Decision minutes"], days=[4, 2], weeks=[53])
simple(26, "Deploy", "Go-live command-centre briefing", list(CONS), "1 h", "Floor support, supervisors, NNWW IT", INTEG["deploy"], ["Brief the go-live command centre"],
       [(1, "Cutover timeline"), (1, "Issue routing"), (1, "Communications")], ["Run sheet"], [], ["Command centre ready"], days=[0], weeks=[54])
simple(26, "Deploy", "Hypercare kickoff", list(CONS), "1 h", "NNWW support, Customer Service management", INTEG["deploy"], ["Start hypercare"],
       [(1, "Monitoring and alerts"), (1, "Daily stand-up"), (1, "Exit criteria")], ["Hypercare plan"], [], ["Hypercare running"], days=[1], weeks=[55])

WSH.sort(key=lambda r: (r["di"], r["start"]))
cnt = collections.Counter()
for r in WSH:
    cnt[r["sprint"]] += 1
    r["id"] = f"WS-S{r['sprint']:02d}-{cnt[r['sprint']]:02d}"
    r["depts"] = depts(r["nnww"], r["bpds"]) or [owner(b) for b in r["bpds"][:1]]
    if r["questions"]:
        r["due"] = from_index(r["di"] - 5)
        r["send"] = from_index(r["di"] - 10)

# ------------------------------------------------------------------ questionnaire bank (Discover + later workshops), clubbed per department
QTEXT = {}
for b in QID:
    for qid, wsn, txt in QID[b]:
        QTEXT[qid] = txt
for r in WSH:
    if r["cat"] == "Design walkthrough":
        for i, o in enumerate(dev_questions(r["dev"]), start=1):
            QTEXT[f"{r['dev']}.Q{i}"] = o
QTEXT.update({"SC-C02.Q1": "Which customers are in scope for the initial load (active only, or inactive within [x] years)?",
              "SC-C02.Q2": "Who owns each cleansing rule (duplicates, addresses, locks, Z-fields) and by when can corrections be made in S/4?",
              "SC-C01.Q1": "Which CRM interaction classes / actions are still used, and which SCv2 category should each map to?",
              "SC-C01.Q2": "How should history older than 24 months be kept (archive, Laserfiche, not kept)?",
              "DEP.Q1": "Name the key users who act as floor support at go-live (per BPD) and their availability in Sprints 25–26 and hypercare.",
              "DEP.Q2": "Which customer segments or transaction types need extra monitoring in the first weeks after go-live?",
              "DEP.Q3": "Confirm the customer communications for go-live (channels, dates, owner).",
              "DEP.Q4": "Confirm the floor-support roster for go-live week and the first four weeks."})
for b in CONS:
    QTEXT[f"UAT-{b}.Q1"] = f"Name two UAT testers for {b} and their availability in the UAT sprint."
    QTEXT[f"UAT-{b}.Q2"] = f"List the real-life scenarios and sample customers / premises you want tested for {b}."
    QTEXT[f"UAT-{b}.Q3"] = f"Who signs the {b} acceptance, and are there conditions for sign-off?"
for r, dp in ROLES:
    QTEXT[f"TRN-{r}.Q1"] = f"How many {r} users need training, on which shifts, and which dates are blocked?"

BYDEPT = collections.OrderedDict((d, []) for d in BUSINESS)
for r in WSH:
    for q in r["questions"]:
        lead = next((d for d in r["depts"] if d in BUSINESS), owner(r["bpds"][0]) if r["bpds"] else None)
        for d in r["depts"]:
            if d in BYDEPT:
                BYDEPT[d].append((r, q, "Lead" if d == lead else "Contribute"))

# ------------------------------------------------------------------ Word: workshop plan
CATS = ["Fit-to-standard", "Design", "Playback", "Design walkthrough", "Backlog refinement", "Sprint review", "Data migration", "Test", "UAT preparation", "UAT", "UAT sign-off", "Training", "Deploy", "Gate / planning"]
D = BrandedDoc("Newport News Waterworks  |  SCv2 Workshop Plan by Sprint", f"v1.3  |  {DATE}")
D.title("Workshop Plan by Sprint – SAP Service Cloud V2", "Every business workshop from Sprint 1 to Sprint 26: schedule, content and clubbed questionnaires",
        "Newport News Waterworks – S/4HANA Migration Project (Contract 26-2778-1108), Service Cloud V2")
D.table(["Version", "Description", "Date", "Author"], [["1.0", "Workshop plan aligned with Sprint Plan v1.0, Build Plan v1.0 and Workshop Pack v1.1", "26 September 2026", "Nammiai"], ["1.1", "Re-planned to the SOW phases and gates (Project Plan, Sprint Plan and Build Plan v1.1): Discover from W4, Design gate in Sprint 9, SIT1 / SIT2 / City-led UAT, mock cutover, go-live in Sprint 26", DATE, "Nammiai"], ["1.2", "BPD-04 bill-inquiry workshop: four questions added on the current CRM Billing Dashboard (users, reading actions, per-customer vs worklist use, invoice creation / reversal); BPD-02 transfers and exceptions workshop: three owner-allocation questions (volume, who maintains it, landlord request channel); customer timeline event questions (inbound custom events) in BPD-05, BPD-06 and BPD-08; notes questions (CRM text types to migrate, note types, edit / delete rules, note templates) in BPD-01 and the BPD-03 forms, notes, attachments and library workshop; analytics questions (current reports, day-one dashboards, KPIs outside SC V2, story roles) in the BPD-03 supervision and analytics workshop; Business Questionnaire Pack v1.2", DATE, "Nammiai"], ["1.3", "Questions from BPD Workshop Pack v1.3: AMI questions reworded (AMI outside the SvC scope), Configuration Guide v1.4 decisions and developments D1–D9, G10–G12 to confirm per BPD. Decisions needed per BPD workshop from the Configuration Guide v1.4; design walkthroughs titled on the master list (removed, no-development and contingent items marked); workshop decks add proposed decisions, case types and master-list builds per BPD. Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)", DATE, "Nammiai"]], [0.8, 3.6, 1.3, 1.3], size=8)
D.h("1. Purpose and Planning Rules", 1)
D.body(f"This plan lists all {len(WSH)} business workshops across the programme, with the exact week, day and slot, the NNWW and integrator participants, and the full content of each workshop. The pre-workshop questionnaires are clubbed into one questionnaire per business department (Business Questionnaire Pack v1.0) so each department answers once, section by section.")
for t in ["Slots: AM 09:00 and PM 13:30 (durations ≤ 3 h); at most two workshops per day; a BPD has at most one workshop per day and one free day between its workshops.",
          "Discover allocation of the 37 fit-to-standard workshops follows the Sprint Plan (wave-1 BPDs in Sprints 2–3, wave-2 in Sprints 3–4; playbacks in Sprints 4–5).",
          "Questionnaires: one consolidated send per department; each section is due 5 working days before its workshop and is sent at least 10 working days before.",
          "Build sprints: design walkthrough for each development in the first week of its first build sprint; backlog refinement on Wednesday of week 2; business sprint review on Friday afternoon of week 2.",
          "Dates: weeks count from project start (W1–W3 = Sprint 0, Preparation; Discover from W4). The Excel workbook converts week / day to calendar dates from the project start date."]:
    D.bullet(t)

D.h("2. Workshops per Sprint", 1)
rows = []
for k in range(0, 27):
    rs = [r for r in WSH if r["sprint"] == k]
    if not rs:
        continue
    c = collections.Counter(r["cat"] for r in rs)
    rows.append([f"S{k}", sweeks(k), SP["SPRINTS"][k][1], len(rs), "; ".join(f"{v} {kk}" for kk, v in c.items()), f"{sum(hours(r['dur']) for r in rs):g} h"])
rows.append(["Total", "", "", len(WSH), "", f"{sum(hours(r['dur']) for r in WSH):g} h"])
D.table(["Sprint", "Weeks", "Phase", "Workshops", "By type", "Business hours"], rows, [0.55, 0.9, 1.2, 0.7, 2.9, 0.75], size=7.2)
D.body("Sprints not listed have no business workshops. Business hours are workshop hours for NNWW participants (per session, not per person).")

D.h("3. Calendar", 1)
for k in range(0, 27):
    rs = [r for r in WSH if r["sprint"] == k]
    if not rs:
        continue
    D.h(f"Sprint {k} ({sweeks(k)}) – {len(rs)} workshop{'s' if len(rs) > 1 else ''}", 2)
    D.table(["ID", "When", "Workshop", "BPD", "Dur.", "NNWW participants"],
            [[r["id"], f"{when(r['week'], r['day'])} {r['start']}", r["title"], ", ".join(r["bpds"]) if len(r["bpds"]) < 4 else "All", r["dur"], r["nnww"]] for r in rs],
            [0.9, 1.0, 2.2, 0.8, 0.5, 1.6], size=6.9)

D.h("4. Workshop Content", 1)
D.body("Each card gives the objectives, a timed agenda, pre-reads and questionnaire sections, the decisions needed and the expected outputs.")
for k in range(0, 27):
    rs = [r for r in WSH if r["sprint"] == k]
    if not rs:
        continue
    D.h(f"Sprint {k} ({sweeks(k)})", 2)
    for r in rs:
        D.h(f"{r['id']} {r['title']}", 3)
        info = [["When / duration", f"{when(r['week'], r['day'])} {r['start']} · {r['dur']} · {r['cat']}"],
                ["BPD / processes", (", ".join(r["bpds"]) if len(r["bpds"]) < 4 else "All BPDs") + (f" · {', '.join(r['refs'])}" if r.get("refs") else "")],
                ["NNWW participants", r["nnww"]], ["Integrator", r["integ"]],
                ["Objectives", " · ".join(r["objectives"])], ["Inputs / pre-reads", " · ".join(r["inputs"])]]
        if r["questions"]:
            info.append(["Questionnaire", f"{', '.join(r['questions'])} – due {when(*r['due'])}"])
        info += [["Decisions needed", " · ".join(r["decisions"]) or "—"], ["Outputs", " · ".join(r["outputs"])]]
        D.table(["Item", "Detail"], info, [1.4, 5.6], size=7.2)
        D.table(["Min", "Agenda item"], [[m, t] for m, t in r["agenda"]], [0.6, 6.4], size=7.0)

D.h("5. Questionnaires Clubbed per Department", 1)
D.body("Each department receives one consolidated questionnaire (Business Questionnaire Pack v1.0). Sections are ordered by workshop date; the lead department (first department named for the workshop) answers, contributing departments add input.")
qrows = []
for d, lst in BYDEPT.items():
    if not lst:
        continue
    wss = sorted({(x[0]["di"], x[0]["id"]) for x in lst})
    first = min(x[0]["send"] for x in lst if x[0].get("send"))
    qrows.append([d, len(wss), len({x[1] for x in lst}), sum(1 for x in lst if x[2] == "Lead"), when(*first), f"{when(*min(x[0]['due'] for x in lst))} … {when(*max(x[0]['due'] for x in lst))}"])
D.table(["Department", "Workshops", "Questions", "As lead", "First send", "Due dates"], qrows, [1.9, 0.8, 0.8, 0.7, 1.0, 1.8], size=7.4)
D.h("5.1 Dispatch plan", 2)
disp = collections.OrderedDict()
for d, lst in BYDEPT.items():
    for r, q, role in lst:
        disp.setdefault((r["send"], d), set()).add(r["id"])
D.table(["Send (week)", "Department", "Sections (workshops)"], [[when(*s), d, ", ".join(sorted(v))] for (s, d), v in sorted(disp.items())], [1.0, 1.8, 4.2], size=6.9)
D.save(OUT)
print(OUT)

# ------------------------------------------------------------------ Word: business questionnaire pack (to send)
Q2 = BrandedDoc("Newport News Waterworks  |  SCv2 Business Questionnaire Pack", f"v1.3  |  {DATE}")
Q2.title("Business Questionnaire Pack – SAP Service Cloud V2", "One consolidated questionnaire per department, ordered by workshop",
         "Newport News Waterworks – S/4HANA Migration Project (Contract 26-2778-1108), Service Cloud V2")
Q2.h("How to complete", 1)
for t in ["Answer the questions of your department in the 'NNWW answer' column. 'Lead' questions are answered by your department; 'Contribute' questions add your view to another department's answer.",
          "Each section is due 5 working days before its workshop (date in the section heading). Attach procedures, sample letters / forms and volume reports where useful.",
          "Return the answers to the Nammiai PMO; questions about the questionnaire can be raised in the kickoff (Sprint 1)."]:
    Q2.bullet(t)
for d, lst in BYDEPT.items():
    if not lst:
        continue
    Q2.page_break()
    Q2.h(d, 1)
    wsl = collections.OrderedDict()
    for r, q, role in sorted(lst, key=lambda x: (x[0]["di"], x[1])):
        wsl.setdefault(r["id"], (r, []))[1].append((q, role))
    Q2.table(["Workshop", "When", "Title", "Questions", "Due"], [[wid, when(r["week"], r["day"]), r["title"], len(v), when(*r["due"])] for wid, (r, v) in wsl.items()], [1.0, 1.0, 3.0, 0.8, 1.2], size=7.2)
    for wid, (r, v) in wsl.items():
        Q2.h(f"{wid} {r['title']} – due {when(*r['due'])}", 3)
        Q2.table(["Q", "Question", "Role", "NNWW answer"], [[q, QTEXT.get(q, q), role, ""] for q, role in v], [0.7, 3.4, 0.7, 2.2], size=7.2)
Q2.save(OUT_Q)
print(OUT_Q)

# ------------------------------------------------------------------ Excel workbook with date formulas
wb = openpyxl.Workbook()
HF, HFONT, BF = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10), Font(name="Segoe UI", size=10)


def sheet(ws, hdr, wid, rows, start_row=1, freeze=None):
    for j, (h, w) in enumerate(zip(hdr, wid), start=1):
        c = ws.cell(row=start_row, column=j, value=h); c.fill, c.font = HF, HFONT
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    for i, r in enumerate(rows, start=start_row + 1):
        for j, v in enumerate(r, start=1):
            c = ws.cell(row=i, column=j, value=v); c.font = BF
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = freeze or f"A{start_row + 1}"
    ws.auto_filter.ref = f"A{start_row}:{openpyxl.utils.get_column_letter(len(hdr))}{start_row + len(rows)}"


ws0 = wb.active; ws0.title = "Start"
ws0["A1"] = "NNWW SCv2 – Workshop Plan by Sprint v1.0"; ws0["A1"].font = Font(name="Segoe UI", size=14, bold=True, color="0F5132")
ws0["A3"] = "Project start date (Monday of week 1):"; ws0["A3"].font = Font(name="Segoe UI", size=11, bold=True)
ws0["B3"] = "[enter date]"; ws0["B3"].font = Font(name="Segoe UI", size=11, color="8A5200")
ws0["A5"] = "Enter the start date in B3 (as a date); all workshop, send and due dates on the other sheets are calculated from it."
ws0["A6"] = f"{len(WSH)} workshops · {len(QTEXT)} questions · departments: {', '.join(d for d, l in BYDEPT.items() if l)}"
ws0.column_dimensions["A"].width = 60; ws0.column_dimensions["B"].width = 18
wb.defined_names.add(openpyxl.workbook.defined_name.DefinedName("StartDate", attr_text="Start!$B$3"))


def datef(di):
    w, d = from_index(di)
    return f'=IF(ISNUMBER(StartDate),StartDate+{(w - 1) * 7 + d},"")'


ws1 = wb.create_sheet("Schedule")
sheet(ws1, ["ID", "Sprint", "Week", "Day", "Date", "Start", "Duration", "Type", "Workshop", "BPD", "NNWW participants", "Integrator", "Departments", "Questionnaire", "Q due date", "Status"],
      [12, 8, 7, 6, 12, 7, 9, 18, 50, 20, 45, 40, 36, 30, 12, 12],
      [[r["id"], f"S{r['sprint']}", r["week"], DAYS[r["day"]], datef(r["di"]), r["start"], r["dur"], r["cat"], r["title"], ", ".join(r["bpds"]) if len(r["bpds"]) < 4 else "All",
        r["nnww"], r["integ"], ", ".join(r["depts"]), ", ".join(r["questions"]), datef(r["di"] - 5) if r["questions"] else "", "Planned"] for r in WSH])
for i in range(2, len(WSH) + 2):
    for col in ("E", "O"):
        ws1[f"{col}{i}"].number_format = "ddd dd-mmm-yyyy"
ws2 = wb.create_sheet("Content")
sheet(ws2, ["ID", "Workshop", "Objectives", "Agenda (minutes)", "Inputs / pre-reads", "Decisions needed", "Outputs"], [12, 40, 50, 70, 40, 50, 40],
      [[r["id"], r["title"], "\n".join(r["objectives"]), "\n".join(f"{m} min – {t}" for m, t in r["agenda"]), "\n".join(r["inputs"]), "\n".join(r["decisions"]), "\n".join(r["outputs"])] for r in WSH])
ws3 = wb.create_sheet("Summary by Sprint")
sheet(ws3, ["Sprint", "Weeks", "Phase", "Workshops"] + CATS + ["Business hours"], [8, 11, 22, 10] + [11] * len(CATS) + [12],
      [[f"S{k}", sweeks(k), SP["SPRINTS"][k][1], sum(1 for r in WSH if r["sprint"] == k)] + [sum(1 for r in WSH if r["sprint"] == k and r["cat"] == c) for c in CATS] +
       [sum(hours(r["dur"]) for r in WSH if r["sprint"] == k)] for k in range(0, 27) if any(r["sprint"] == k for r in WSH)])
ws4 = wb.create_sheet("Questionnaire (all)")
qrows = []
for d, lst in BYDEPT.items():
    for r, q, role in sorted(lst, key=lambda x: (x[0]["di"], x[1])):
        qrows.append([d, r["id"], r["title"], datef(r["di"] - 10), datef(r["di"] - 5), q, QTEXT.get(q, q), role, "", "", "", "Open"])
sheet(ws4, ["Department", "Workshop", "Workshop title", "Send date", "Due date", "Q", "Question", "Role", "NNWW answer", "Respondent", "Supporting documents", "Status"],
      [26, 12, 40, 12, 12, 12, 70, 11, 50, 18, 26, 10], qrows)
for i in range(2, len(qrows) + 2):
    for col in ("D", "E"):
        ws4[f"{col}{i}"].number_format = "dd-mmm-yyyy"
for d, lst in BYDEPT.items():
    if not lst:
        continue
    wsd = wb.create_sheet(d.replace("/", "-").replace("&", "and")[:31])
    rows_d = [[r["id"], r["title"], datef(r["di"] - 5), q, QTEXT.get(q, q), role, "", "", "Open"] for r, q, role in sorted(lst, key=lambda x: (x[0]["di"], x[1]))]
    sheet(wsd, ["Workshop", "Workshop title", "Due date", "Q", "Question", "Role", "NNWW answer", "Supporting documents", "Status"], [12, 40, 12, 12, 70, 11, 55, 26, 10], rows_d)
    for i in range(2, len(rows_d) + 2):
        wsd[f"C{i}"].number_format = "dd-mmm-yyyy"
wb.save(OUT_X)
print(OUT_X, len(WSH), "workshops", len(QTEXT), "questions", {k: sum(1 for r in WSH if r["sprint"] == k) for k in range(27) if any(r["sprint"] == k for r in WSH)})
