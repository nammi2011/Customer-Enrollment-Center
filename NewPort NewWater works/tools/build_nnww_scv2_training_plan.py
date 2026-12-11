# -*- coding: utf-8 -*-
"""NNWW - End-User Training Plan (v1.0) for SAP Service Cloud V2, plus a training tracker workbook.

Sources: Security & Roles Design (business roles), process model (59 processes), Test Strategy (E2E scenarios as
exercises), Workshop Plan (train-the-trainer S20–S21, end-user training S22–S23), Project Plan (training approach,
WalkMe), Deploy plan (≥ [95] % trained as go / no-go criterion). Headcounts in [brackets] are planning assumptions
to confirm through the training questionnaires (TRN-*.Q1).

Usage: python build_nnww_scv2_training_plan.py
"""
import os, sys, math, collections
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
DATE = "26 September 2026"
DATE12 = "11 December 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SR = load("build_nnww_scv2_security_roles_design.py", "\n# ================================================================== document")
SP = load("build_nnww_scv2_sprint_plan.py", "# ------------------------------------------------------------------ figures")
TS = load("build_nnww_scv2_test_strategy.py", "\n# ================================================================== document\n")
BrandedDoc, SC, PROC, sweeks = SP["BrandedDoc"], SP["SC"], SP["PROC"], SP["sweeks"]
E2E = {e[0]: e for e in TS["E2E"]}
OUT = os.path.join(SC, "Latest Docs", "NNWW_SCv2_End_User_Training_Plan_v1.2.docx")
OUT_X = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Training_Tracker_v1.1.xlsx")
FIG = os.path.join(SC, "figures_scv2", "fig_training_timeline.png")
DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri"]

# ------------------------------------------------------------------ audiences (roles from the Security & Roles Design)
ROLE_INFO = {r[0]: r for r in SR["ROLES"]}
# training audience Z_FIELD = the four field roles of the Security and Roles Design v1.2, trained together
_FIELD = ["Z_FIELD_DISPATCH", "Z_WATER_QUALITY", "Z_CROSS_CONNECTION", "Z_NEW_SERVICE"]
assert all(r in ROLE_INFO for r in _FIELD)
ROLE_INFO["Z_FIELD"] = ("Z_FIELD", "Field / regulatory (training group)", "Roles " + ", ".join(_FIELD))
AUD = [  # role id, short name, planning headcount (assumption), training wave (sprint)
    ("Z_CSR", "CSR", 28, 22), ("Z_SUPERVISOR", "Supervisor", 4, 22), ("Z_BILLING", "Billing", 6, 22),
    ("Z_COLLECTIONS", "Collections", 5, 23), ("Z_METERING", "Metering", 3, 23), ("Z_FIELD", "Field / regulatory", 4, 23), ("Z_ADMIN", "Business admin", 3, 20)]
CLASS_MAX = 10
VALIDATORS = 8

# ------------------------------------------------------------------ curriculum
# id, title, hours, delivery, processes, roles, objectives, exercises (E2E / story refs)
MOD = [
    ("M00", "Programme introduction and SCv2 navigation", 1.0, "E-learning", [], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING", "Z_COLLECTIONS", "Z_METERING", "Z_FIELD", "Z_ADMIN"],
     ["Explain why NNWW moves from CRM 7.0 to SCv2", "Log on with SSO, navigate, personalise the workspace"], ["Self-paced navigation quiz"]),
    ("M01", "Agent desktop, customer search, Customer Hub and alerts", 2.0, "Classroom", ["1.2", "1.3", "1.6", "1.7"], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING", "Z_COLLECTIONS", "Z_METERING", "Z_FIELD"],
     ["Find and verify a customer by name, address, contract account or premise", "Read the timeline and prioritised alerts", "Use knowledge articles and AI summaries"], ["E2E-24", "E2E-20"]),
    ("M02", "Contact channels: calls, e-mail, chat and callbacks", 1.5, "Classroom", ["1.1", "1.4", "1.5"], ["Z_CSR", "Z_SUPERVISOR"],
     ["Accept a call with screen-pop and IVR context", "Work e-mail and chat in queues", "Schedule and complete callbacks"], ["E2E-06", "E2E-07"]),
    ("M03", "Customer and contract-account maintenance", 2.0, "Classroom", ["3.1", "3.2", "3.3", "3.4", "3.5", "3.6", "3.7", "9.4"], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING", "Z_COLLECTIONS"],
     ["Create and change customers with USPS-validated addresses", "Change invoice delivery, paperless and bank data (ACH)", "Read premise services and devices"], ["E2E-20", "E2E-21"]),
    ("M04", "Moves: move-in, move-out, transfer and changes", 3.0, "Classroom", ["4.1", "4.2", "4.3", "4.4", "4.5", "4.6", "4.7", "4.8"], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING"],
     ["Complete a guided move-in with deposit and services", "Complete a move-out with forwarding address and final account", "Transfer, change a move date, reverse a move"], ["E2E-01", "E2E-02", "E2E-03", "E2E-04"]),
    ("M05", "Cases: capture, routing, SLA, complaints and exceptions", 2.0, "Classroom", ["2.1", "2.2", "2.3", "2.4", "2.5"], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING", "Z_COLLECTIONS", "Z_METERING", "Z_FIELD"],
     ["Create a case with type, category and guided steps", "Work the queue and meet the SLA", "Handle complaints with approval; see BPEM exceptions"], ["E2E-07", "E2E-22", "E2E-23"]),
    ("M06", "Billing inquiries, high bills, corrections and budget billing", 2.0, "Classroom", ["6.1", "6.2", "6.3", "6.4", "6.5"], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING"],
     ["Explain a bill and send an invoice copy", "Run a high-bill investigation", "Request a rebill or credit with approval; set up budget billing"], ["E2E-08"]),
    ("M07", "Payments, arrangements, deposits and collections", 2.5, "Classroom", ["7.1", "7.2", "7.3", "7.4", "7.5", "7.6", "7.7", "10.1"], ["Z_CSR", "Z_SUPERVISOR", "Z_COLLECTIONS"],
     ["Answer balance and payment questions", "Take a card payment on the SEW page (no card data in SAP)", "Create a promise to pay / instalment plan; explain dunning and third-party cut-offs"], ["E2E-06", "E2E-09", "E2E-10", "E2E-19"]),
    ("M08", "Metering, usage and AMI", 1.5, "Classroom", ["5.1", "5.2", "5.3", "5.4", "5.5", "5.6"], ["Z_CSR", "Z_METERING", "Z_COLLECTIONS"],
     ["Enter a customer read; show billed and hourly usage", "Ping an AMI meter; remote reconnect (collections)", "Follow up a leak alert case"], ["E2E-09", "E2E-12"]),
    ("M09", "Service orders and field work", 2.0, "Classroom", ["8.1", "8.2", "8.5", "10.2", "10.3"], ["Z_CSR", "Z_SUPERVISOR", "Z_METERING", "Z_FIELD"],
     ["Create a service order from a case", "Track status from Clevest; cancel an order", "Handle new-service intake and main-break parent cases"], ["E2E-13", "E2E-14", "E2E-15", "E2E-18"]),
    ("M10", "Regulatory cases: water quality and backflow", 1.5, "Classroom", ["8.3", "8.4"], ["Z_FIELD"],
     ["Log a water-quality complaint with intake form and visit order", "Handle a backflow test dispute with S/4 device data"], ["E2E-16", "E2E-17"]),
    ("M11", "Letters, notifications and self-service support", 1.0, "Classroom", ["9.1", "9.2", "9.3"], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING"],
     ["Request one of the 13 standard letters", "Support customers using the SEW portal and IVR"], ["E2E-05", "E2E-11"]),
    ("M12", "Supervision: queues, reassignment, approvals and dashboards", 2.0, "Classroom", ["2.2", "11.1", "11.2"], ["Z_SUPERVISOR"],
     ["Monitor queues and reassign work", "Approve adjustments and complaint responses", "Use SLA, backlog and move / portal dashboards"], ["E2E-07"]),
    ("M13", "Back office in S/4 via deep links", 1.5, "Classroom", ["2.3", "4.6", "5.6"], ["Z_BILLING", "Z_METERING", "Z_COLLECTIONS"],
     ["Open BPEM, owner allocation and read-correction apps from SCv2", "Return to the case with the result"], ["E2E-22"]),
    ("M14", "Business administration", 3.0, "Classroom", [], ["Z_ADMIN"],
     ["Maintain users, org units and business roles", "Maintain service catalogs, code lists and knowledge articles", "Follow change control (transports, custom logic re-key)"], ["Admin exercises"]),
    ("M15", "Go-live readiness: help, WalkMe and issue reporting", 0.5, "Classroom", [], ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING", "Z_COLLECTIONS", "Z_METERING", "Z_FIELD", "Z_ADMIN"],
     ["Use WalkMe guidance and the knowledge base", "Report an issue to the hypercare desk", "Know what changes on go-live day"], ["Go-live walkthrough"]),
]
# ------------------------------------------------------------------ v1.2: curriculum on the latest BPD details
# (BPD Catalogue v1.5, Configuration Guide v1.4 decisions, case types, Development Register v1.0 – D1–D9, G10–G12; AMI outside SvC)
import nnww_scv2_alignment as AL
V12 = {  # module: (title or None, processes or None, roles or None, objectives, exercises or None)
    "M01": (None, None, None, ["Find and verify a customer by name, address, contract account or premise",
                               "Log a routine inquiry as a timeline entry; open a case only for work that needs tracking",
                               "Read the business alerts A01–A12 in priority order (S/4 alert logic G12)", "Use knowledge articles and AI summaries"], None),
    "M02": (None, None, None, ["Accept a call with screen-pop and IVR context (Zoom Contact Center; adapter D8 only if none is delivered)",
                               "Work e-mail and chat in the service-unit queues; mailboxes collections@, waterquality@, backflow@ by channel organization",
                               "Schedule and complete callbacks"], None),
    "M03": (None, None, None, ["Create and change customers with USPS-validated addresses (G10)",
                               "Maintain landlords (party role Z01) and authorised parties (Z02) as relationships; no automatic e-mails to Z02; alerts A11 invalid e-mail, A12 authorised party",
                               "Log account maintenance as ZACC; attach deceased / bankruptcy evidence as attachment types ZDTH / ZBNK",
                               "Change invoice delivery, paperless and bank data (ACH); read premise services and devices"], None),
    "M04": (None, None, None, ["Complete a guided move-in and move-out in the standard move wizard; order type, final-account payment method and dunning come from the S/4 rule (D1)",
                               "Transfer, change a move date, reverse a move; read the move-wizard alerts (A01 critical need, A07 lead service line)",
                               "Log a move exception as ZMOV; open owner allocation in S/4 by link",
                               "Know what is not in the wizard at go-live: sewer / solid-waste and forwarding-address extensions are contingent (G13 / G14)"], None),
    "M05": (None, None, None, ["Create a case with the default case type for the role, category and guided steps",
                               "Use the statuses Z3 awaiting approval, Z7 awaiting third party, Z8 cancelled and the priorities Immediate / Urgent / Normal / Low (no High)",
                               "Work the service-unit queue and meet the service level",
                               "Handle complaints and compliments (ZCMP) with response approval and manual submit; see back-office exceptions (ZBPM, from S/4 events D4)"], None),
    "M06": (None, None, None, ["Explain a bill and send an invoice copy (ZBIL); read alert A06 estimated reads",
                               "Run a high-bill investigation (ZHBL) with a ZADJ sub-case",
                               "Request an adjustment or credit (ZADJ, form FRM_ADJ): approval by amount band, case locked while awaiting approval",
                               "Request a letter through S/4 correspondence (D3); set up budget billing"], None),
    "M07": (None, None, None, ["Answer balance and payment questions; read alerts A01–A05 (critical need, disconnection pending, bankruptcy, arrangement, cash only)",
                               "Take a card payment on the PCI payment page by link – no card data in SAP (embedded page G11 optional)",
                               "Create a promise to pay or instalment plan (ZPAY); PromisePay plan status on the contract account if D6 is agreed",
                               "Work collections and disconnections (ZCOL; disconnection pending = Urgent; medical hold with approval) and third-party cut-offs (ZTPJ)"], None),
    "M08": ("Metering, usage and meter-reading inquiries", ["5.1", "5.2", "5.5", "5.6"], ["Z_CSR", "Z_METERING"],
            ["Enter a customer read; show billed consumption and reading history",
             "Log meter and reading questions as ZMTR; follow up implausible reads and S/4 exception cases (ZBPM)",
             "Open Sentryx by link for AMI details – AMI / MDM operations (hourly usage, alarms, remote connect) run in S/4HANA and Sentryx, outside SvC"],
            ["E2E-12", "E2E-08"]),
    "M09": (None, None, None, ["Create a service order from a case with the SAP-delivered service-order content (ZFLD, ZNSV)",
                               "Track status from Clevest; see the Cityworks work-order number on the case (D5); cancel an order",
                               "Handle main breaks as ZINC parent case (Immediate) with copy sub-cases that keep the parent link"], None),
    "M10": (None, None, None, ["Log a water-quality case (ZWQL) with intake form FRM_WQ and visit order; SL-URG for a health risk",
                               "Handle a backflow case (ZBKF, form FRM_BKF) with S/4 device data; regulatory status schema ZR and SL-REG register",
                               "Work waterquality@ and backflow@ mail; read alerts A07 lead service line, A08 backflow overdue, A09 open regulatory complaint"], None),
    "M11": ("Letters, notifications, surveys and self-service support", None, None,
            ["Request standard letters and forms through S/4 correspondence with Datamatx (D3); one-click from the case only if D7 is agreed",
             "Use e-mail templates and post-case surveys (critical-need customers excluded)",
             "Support customers using the SEW portal and Zoom IVR – both integrate with S/4, outside SvC"], None),
    "M12": (None, None, None, ["Monitor the nine service-unit queues and reassign work; secondary org units for cross-trained staff",
                               "Approve adjustments by amount band (ZADJ), medical holds (ZCOL) and complaint responses (ZCMP); D9 workflow only if agreed",
                               "Use service-level, backlog and move / portal dashboards"], None),
    "M13": (None, None, None, ["Open BPEM (ZBPM back-office exceptions), owner allocation and read-correction apps in S/4 from SvC",
                               "Return to the case with the result"], None),
    "M14": (None, None, None, ["Maintain users, org units, business roles and the nine service-unit queues",
                               "Maintain case types, categories, routing rule tables, service levels, code lists and knowledge articles (Configuration Guide v1.4)",
                               "Follow change control (transports, team change governance)"], None),
}
for _i, _m in enumerate(MOD):
    if _m[0] in V12:
        t, pr, ro, ob, ex = V12[_m[0]]
        MOD[_i] = (_m[0], t or _m[1], _m[2], _m[3], pr if pr is not None else _m[4], ro or _m[5], ob, ex or _m[7])
# BPD alignment per module: BPDs, case types, master-list builds
MOD_BPD = {"M00": ([], [], []), "M01": (["BPD-03", "BPD-01"], [], ["G12"]), "M02": (["BPD-03", "BPD-08"], [], ["D8"]),
           "M03": (["BPD-01"], ["ZACC"], ["G10"]), "M04": (["BPD-02"], ["ZMOV"], ["D1", "D2"]),
           "M05": (["BPD-03"], ["ZCMP", "ZBPM"], ["D4"]), "M06": (["BPD-04"], ["ZBIL", "ZHBL", "ZADJ"], ["D3", "D9"]),
           "M07": (["BPD-05"], ["ZPAY", "ZCOL", "ZTPJ"], ["D6", "G11"]), "M08": (["BPD-06"], ["ZMTR"], []),
           "M09": (["BPD-06"], ["ZFLD", "ZNSV", "ZINC"], ["D5"]), "M10": (["BPD-07"], ["ZWQL", "ZBKF"], []),
           "M11": (["BPD-08", "BPD-04"], [], ["D3", "D7"]), "M12": (["BPD-03", "BPD-04", "BPD-05"], ["ZADJ", "ZCOL", "ZCMP"], ["D9"]),
           "M13": (["BPD-03", "BPD-02", "BPD-06"], ["ZBPM"], []), "M14": (["BPD-03"], list(AL.CASE_TYPES), []), "M15": ([], [], [])}
assert set(MOD_BPD) == {m[0] for m in MOD} and all(c in AL.CASE_TYPES for v in MOD_BPD.values() for c in v[1]) and all(AL.is_master(d) for v in MOD_BPD.values() for d in v[2])
MODD = {m[0]: m for m in MOD}


def curriculum(role):
    return [m for m in MOD if role in m[5]]


def blocks(role, cap=3.5):
    """Pack classroom modules, in teaching order, into half-day blocks of up to 3.5 h."""
    out, cur, h = [], [], 0.0
    for m in curriculum(role):
        if m[3] != "Classroom":
            continue
        if cur and h + m[2] > cap:
            out.append((cur, h)); cur, h = [], 0.0
        cur.append(m[0]); h += m[2]
    if cur:
        out.append((cur, h))
    return out


# ------------------------------------------------------------------ session scheduling (2 rooms, AM / PM, one block per class per day)
SLOTS = ["AM", "PM"]
ROOMS = ["Training room 1", "Training room 2"]
BUSY = set()
SESS = []


def schedule(label, role, cls, n, weeks, first_day=0):
    blks = blocks(role)
    day_used = set()
    for bi, (mods, h) in enumerate(blks, start=1):
        placed = False
        for w in weeks:
            for d in range(5):
                di = (w - 1) * 5 + d
                if di < first_day or di in day_used:
                    continue
                for sl in SLOTS:
                    for rm in ROOMS:
                        if (di, sl, rm) in BUSY:
                            continue
                        BUSY.add((di, sl, rm)); day_used.add(di)
                        SESS.append(dict(id=f"TR-{len(SESS) + 1:03d}", label=label, role=role, cls=cls, n=n, block=f"{bi}/{len(blks)}", mods=mods, h=h,
                                         week=w, day=d, di=di, slot=sl, start="09:00" if sl == "AM" else "13:30", room=rm))
                        placed = True
                        break
                    if placed:
                        break
                if placed:
                    break
            if placed:
                break
        if not placed:
            raise RuntimeError(f"cannot place {label} block {bi}")


schedule("Business admin", "Z_ADMIN", "ADM-1", 3, [40, 41])
schedule("Validators (CSR / back office)", "Z_CSR", "VAL-1", VALIDATORS, [42, 43])
for role, short, hc, wave in AUD:
    if role == "Z_ADMIN":
        continue
    rest = hc - (VALIDATORS if role == "Z_CSR" else 0)
    ncls = max(1, math.ceil(rest / CLASS_MAX))
    weeks = [44, 45] if wave == 22 else [46, 47]
    for c in range(ncls):
        size = math.ceil(rest / ncls) if c < ncls - 1 else rest - math.ceil(rest / ncls) * (ncls - 1)
        schedule(f"{short} class {c + 1}", role, f"{role[2:5]}-{c + 1}", size, weeks)
SESS.sort(key=lambda s: (s["di"], s["slot"], s["room"]))
for i, x in enumerate(SESS, start=1):
    x["id"] = f"TR-{i:03d}"

# ------------------------------------------------------------------ timeline figure
ACT = [("Training needs analysis and curriculum sign-off", 16, 17, "#2F5F8F"), ("Materials: trainer guide, workbook, exercises, QRCs", 17, 20, "#2F5F8F"),
       ("WalkMe flows for top processes", 18, 21, "#6E9F2A"), ("Training environment build and data (from mock 2)", 19, 20, "#C07A12"),
       ("Train-the-trainer (6 roles)", 20, 21, "#1B8A4C"), ("Business administrator training", 20, 20, "#1B8A4C"),
       ("Validator training (before parallel run)", 21, 21, "#1B8A4C"), ("End-user training wave 1: CSR, supervisor, billing", 22, 22, "#0F5132"),
       ("End-user training wave 2: collections, metering, field", 23, 23, "#0F5132"), ("Make-up sessions and assessments", 24, 25, "#0F5132"),
       ("Floor support (validators) and refresher", 26, 26, "#6B716D")]
fig, ax = plt.subplots(figsize=(13, 5.2), dpi=170)
for i, (t, a, b, c) in enumerate(ACT):
    ax.barh(i, b - a + 1, left=a - 0.5, color=c, height=0.62)
    ax.text(b + 0.6, i, t, va="center", fontsize=8.5, color="#1C1F1D")
ax.set_yticks([]); ax.invert_yaxis()
ax.set_xticks(range(16, 27)); ax.set_xticklabels([f"S{k}\n{sweeks(k)}" for k in range(16, 27)], fontsize=7.5)
ax.set_xlim(15.4, 33)
ax.axvline(21.5, color="#8A5200", ls="--", lw=1); ax.text(21.55, len(ACT) - 0.4, "M6 · parallel run starts", fontsize=7.5, color="#8A5200")
ax.axvline(26.5, color="#0F5132", ls="--", lw=1); ax.text(26.55, len(ACT) - 0.4, "M8 go-live", fontsize=7.5, color="#0F5132")
for sp in ("top", "right", "left"):
    ax.spines[sp].set_visible(False)
ax.set_title("End-user training timeline (Sprints 16–26)", fontsize=11, fontweight="bold", loc="left")
fig.savefig(FIG, bbox_inches="tight", facecolor="white"); plt.close(fig)

# ------------------------------------------------------------------ document
D = BrandedDoc("Newport News Waterworks  |  SCv2 End-User Training Plan", f"v1.2  |  {DATE12}")
D.title("End-User Training Plan – SAP Service Cloud V2", "Audiences, curriculum, session schedule, environment, materials and readiness",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Version", "Description", "Date", "Author"], [["1.0", "Training plan aligned with Workshop Plan, Deploy plan and Security & Roles Design", DATE, "Nammiai"], ["1.1", "Section 7.1 WalkMe digital adoption scope (RFP §2.2.6, BOM WalkMe lines)", "2026-12-08", "Nammiai"], ["1.2", "Curriculum on the latest BPD details: Configuration Guide v1.4 decisions and case types per module, master development list D1–D9 / G10–G12, AMI outside SvC (M08 now metering and meter-reading inquiries; Sentryx by link); new 4.3 BPD alignment; tracker v1.1", DATE12, "Nammiai"]], [0.8, 3.6, 1.3, 1.3], size=8)

D.h("1. Purpose and Scope", 1)
D.body("This plan prepares every NNWW user of SAP Service Cloud V2 to work confidently from go-live. It defines who is trained, on what, when, where and how readiness is measured. It covers end users of the seven business roles and the business administrators; IT and integration administrators are trained through knowledge transfer in hypercare.")
tot_users = sum(a[2] for a in AUD)
D.table(["Item", "Value"], [
    ["Audience", f"{tot_users} users in 7 roles (planning headcount – confirm via training questionnaires)"],
    ["Curriculum", f"{len(MOD)} modules: 1 e-learning, {len(MOD) - 1} classroom (hands-on in the training tenant)"],
    ["Approach", "Train-the-trainer: NNWW super-users certified in Sprints 20–21 deliver end-user classes with integrator trainer support"],
    ["Schedule", f"Admins S20 · validators S21 · end users S22–S23 (W44–W47) · {len(SESS)} half-day sessions in 2 rooms"],
    ["Readiness target", "≥ [95] % of users trained and assessed before the go-live go / no-go (Deploy plan)"],
    ["Sources", "BPD Catalogue v1.5, Configuration Guide v1.4, Development Register v1.0, Security & Roles Design v1.1, Workshop Plan by Sprint v1.3, Test Strategy v1.2, Project Plan v1.2"],
], [1.6, 5.4], size=8)

D.h("2. Training Approach", 1)
D.table(["Element", "Design"], [
    ["Train-the-trainer", "Integrator trainers certify [2] NNWW super-users per role area in Sprints 20–21; super-users deliver end-user classes"],
    ["Classroom, hands-on", f"Max {CLASS_MAX} learners per class; each learner has a training user in the training tenant; exercises follow real NNWW scenarios"],
    ["E-learning", "M00 introduction and navigation before the first class (30–60 min, self-paced)"],
    ["WalkMe in-app guidance", "WalkMe Premium for SAP CX (100 active users, BOM 8019548): guided flows, field tips, release ShoutOuts and adoption analytics in training and production – scope in 7.1"],
    ["Validators first", f"{VALIDATORS} validators trained in Sprint 21 so they can start the parallel run in Sprint 22 and act as floor support at go-live"],
    ["Role-based", "Each role takes only its modules (role matrix §4); supervisors also take the supervision module"],
    ["Reinforcement", "Quick reference cards, knowledge-base articles, floor walkers in go-live week, refresher in week 4 of hypercare"],
], [1.6, 5.4], size=8)
D.figure(FIG, "Figure 1 – End-user training timeline", width=7.0)

D.h("3. Audiences", 1)
D.table(["Role", "Name", "Who", "Users", "Wave"], [[r, ROLE_INFO[r][1], ROLE_INFO[r][2], f"[{hc}]", f"S{w}"] for r, s, hc, w in AUD], [1.2, 1.9, 2.4, 0.6, 0.9], size=7.6)
D.body("Headcounts are planning assumptions within the SCv2 licence (≈ 50 named users); they are confirmed through questions TRN-*.Q1 of the Business Questionnaire Pack and adjust the number of classes automatically in the tracker.", bold_lead="Note:")

D.h("4. Curriculum", 1)
D.table(["Module", "Title", "Hours", "Delivery", "Processes"], [[m[0], m[1], f"{m[2]:g}", m[3], ", ".join(m[4]) or "—"] for m in MOD], [0.6, 3.0, 0.5, 0.9, 2.0], size=7.4)
D.h("4.1 Role-to-module matrix", 2)
roles = [a[0] for a in AUD]
D.table(["Module"] + [a[1] for a in AUD], [[m[0]] + ["●" if r in m[5] else "" for r in roles] for m in MOD] +
        [["Classroom hours"] + [f"{sum(m[2] for m in curriculum(r) if m[3] == 'Classroom'):g}" for r in roles],
         ["Half-day blocks"] + [len(blocks(r)) for r in roles]], [1.0] + [0.857] * 7, size=7.4)
D.body("● = module required for the role. Half-day blocks pack the role's classroom modules, in teaching order, into sessions of up to 3.5 hours (09:00–12:30, 13:30–17:00).")
D.h("4.3 BPD alignment", 2)
D.body("Each module teaches the processes, case types and decisions signed in the BPDs; developments on the master list are taught only once agreed and built (optional and contingent items marked).")
D.table(["Module", "BPDs", "Case types", "Developments (master list)"],
        [[m[0], ", ".join(MOD_BPD[m[0]][0]) or "—", ("all 16 (administration)" if m[0] == "M14" else ", ".join(MOD_BPD[m[0]][1])) or "—",
          "; ".join(f"{d} {AL.DEVS[d][0]} ({AL.DEVS[d][2].split(' (')[0]})" for d in MOD_BPD[m[0]][2]) or "—"] for m in MOD], [0.6, 1.3, 1.6, 3.5], size=7.2)
D.h("4.2 Module details", 2)
for m in MOD:
    D.h(f"{m[0]} {m[1]}", 3)
    D.table(["Item", "Detail"], [
        ["Duration / delivery", f"{m[2]:g} h · {m[3]}"],
        ["Roles", ", ".join(next(a[1] for a in AUD if a[0] == r) for r in m[5])],
        ["Processes", "; ".join(f"{p} {PROC[p][1]}" for p in m[4]) or "—"],
        ["BPDs / case types", " · ".join(x for x in [", ".join(MOD_BPD[m[0]][0]), ("all 16" if m[0] == "M14" else ", ".join(f"{c} {AL.CASE_TYPES[c][0]}" for c in MOD_BPD[m[0]][1]))] if x) or "—"],
        ["Developments", ", ".join(f"{d} {AL.DEVS[d][0]}" for d in MOD_BPD[m[0]][2]) or "None – SAP standard and configuration"],
        ["Learning objectives", " · ".join(m[6])],
        ["Exercises", " · ".join(f"{x} {E2E[x][1]}" if x in E2E else x for x in m[7])],
    ], [1.4, 5.6], size=7.4)

D.h("5. Session Schedule", 1)
D.body("Sessions run in two training rooms, AM 09:00 and PM 13:30; a class attends one half-day block per day so teams keep phone coverage. Dates follow the project week numbers; the tracker converts them to calendar dates from the project start date.")
by = collections.OrderedDict()
for s in SESS:
    by.setdefault(s["label"], []).append(s)
D.table(["Class", "Role", "Learners", "Blocks", "First – last session"],
        [[k, next(a[1] for a in AUD if a[0] == v[0]["role"]), f"[{v[0]['n']}]", len(v), f"W{v[0]['week']} {DAYS[v[0]['day']]} – W{v[-1]['week']} {DAYS[v[-1]['day']]}"] for k, v in by.items()],
        [2.0, 1.3, 0.8, 0.7, 2.2], size=7.6)
for w in sorted({s["week"] for s in SESS}):
    D.h(f"Week {w}", 2)
    D.table(["ID", "Day", "Start", "Room", "Class", "Block", "Modules", "Hours"],
            [[s["id"], DAYS[s["day"]], s["start"], s["room"].replace("Training room", "Room"), s["label"], s["block"], ", ".join(s["mods"]), f"{s['h']:g}"] for s in SESS if s["week"] == w],
            [0.7, 0.5, 0.6, 0.7, 1.9, 0.6, 1.4, 0.6], size=7.2)

D.h("6. Training Environment and Data", 1)
D.table(["Item", "Design"], [
    ["Tenant / system", "SCv2 test tenant (training area) connected to S/4 training client copied from QAS after mock 2"],
    ["Data", "Migrated customers, premises and 24-month history from mock 2; training scenarios use prepared customers per class (no production data)"],
    ["Users", f"Training users TRN01–TRN{CLASS_MAX + 2:02d} per room with role assignments matching the class"],
    ["Refresh", "Data reset before each wave (W42, W44, W46); scenario sheet updated after reset"],
    ["Integrations", "Partner systems stubbed where not available (CTI simulator, SEW test page, Clevest test)"],
    ["Card payments", "SEW test cards only; no real card data in training"],
], [1.6, 5.4], size=8)

D.h("7. Materials", 1)
D.table(["Material", "Content", "Owner", "Ready by"], [
    ["Trainer guide", "Session plans, timings, demo scripts, answers", "Integrator trainer", "S20"],
    ["Participant workbook", "Step-by-step exercises per module (based on E2E scenarios)", "Integrator trainer", "S20"],
    ["Quick reference cards", "One page per top process (moves, arrangements, cases, service orders, payments)", "Change lead", "S21"],
    ["E-learning M00", "Programme intro and navigation", "Change lead", "S21"],
    ["WalkMe flows", "Smart Walk-Thrus, SmartTips, ShoutOuts and Resource Center for the top processes (7.1)", "WalkMe author", "S21"],
    ["Assessments", "Practical task + 10-question quiz per role (pass ≥ [80] %)", "Integrator trainer", "S21"],
    ["Knowledge-base articles", "How-to articles linked from the agent desktop", "NNWW super-users", "S23"],
], [1.5, 3.0, 1.4, 1.1], size=7.8)

D.h("7.1 WalkMe digital adoption (scope)", 2)
D.body("The RFP does not name WalkMe; the scope follows from RFP §2.2.6 (staff 'continuously trained as the environment and systems evolve', ongoing training, refreshers and user adoption support, change effectiveness measured and reported), the training deliverables (§2.1) and knowledge transfer (§2.2.9). The Bill of Materials licenses WalkMe Premium for SAP CX solutions (8019548, 100 active users) for the SCv2 front office and WalkMe Premium for SAP S/4HANA Private (8019676, 100 active users) for the back office, which is outside this plan.")
D.table(["Area", "SCv2 WalkMe scope"], [
    ["Content type", "Tenant set to SAP-Provided today (test). For go-live import the SAP content into NNWW's WalkMe system and switch to Custom Content so flows follow NNWW processes and SOPs – decision before S20; no tenant change until decided"],
    ["Smart Walk-Thrus", "Move-in / move-out / transfer; payment arrangement, promise to pay and budget billing; one-time payment via the SEW hosted page; bill inquiry and high-bill case by case type; create customer with the right BP role and address fields; locks, bank data and BPEM exceptions"],
    ["SmartTips", "Mandatory address fields (Street, House No., City, Postal Code, Region), case category per case type, Contract Partner as default role"],
    ["ShoutOuts", "Go-live day messages; change notes for each quarterly SAP release and late fixes after UAT"],
    ["Resource Center", "Links to the NNWW SOPs, quick reference cards and knowledge-base articles from inside SCv2"],
    ["Segmentation", "Content targeted by business role / page layout (agent, billing & collections, business desk, read-only – Business Role Matrix 5.7)"],
    ["Analytics", "Adoption and drop-off reports per flow for hypercare and for the change-effectiveness reporting in RFP §2.2.6"],
    ["Not in scope", "WalkMe supports, not replaces, classroom training; no automation of data entry in financial steps; S/4HANA WalkMe is owned by the back-office stream"],
    ["Technical", "WalkMe domains in System Settings > Content Security Policy; WalkMe SSO; usage analytics included in the privacy review (RFP §2.2.7)"],
    ["Ownership", "Integrator WalkMe author builds the first flows (after UAT, ready S21); NNWW change lead and super-users trained as WalkMe editors and maintain content after hypercare"],
    ["Decisions", "Custom vs SAP-provided content; who the 100 CX users are (SCv2 50 + second SAP Service Cloud line 50?); content owner; Spanish content"],
], [1.5, 5.5], size=7.8)

D.h("8. Evaluation and Readiness", 1)
D.table(["Level", "Measure", "Target"], [
    ["Reaction", "Survey at the end of each class", "≥ [4] / 5 average"],
    ["Learning", "Role assessment (practical + quiz)", "≥ [80] % pass; re-take in make-up sessions"],
    ["Readiness", "Users trained and assessed per role", "≥ [95] % before go-live go / no-go"],
    ["Behaviour", "Floor observation and first-contact resolution in hypercare", "Trend improving by week 4"],
], [1.4, 3.2, 2.4], size=8)

D.h("9. Post-Go-Live Support", 1)
for t in ["Floor walkers: validators and super-users on the floor in go-live week and the first [2] weeks", "Hypercare desk and daily tips e-mail in the first [4] weeks",
          "Refresher sessions in week 4 based on the most frequent issues", "New-hire onboarding path: M00 + role modules with WalkMe; super-user as buddy",
          "Training material maintained by NNWW after hypercare exit (M10)"]:
    D.bullet(t)

D.h("10. Roles and Responsibilities", 1)
D.table(["Activity", "Integrator", "NNWW change lead", "NNWW super-users", "Line managers"], [
    ["Curriculum and materials", "A / R", "C", "C", "I"], ["Train-the-trainer", "A / R", "C", "R (attend)", "I"],
    ["End-user classes", "C (support)", "A", "R (deliver)", "C (release staff)"], ["Scheduling and attendance", "C", "A / R", "I", "R"],
    ["Assessments and readiness report", "R", "A", "C", "I"], ["Floor support and refresher", "C", "A", "R", "C"]], [2.2, 1.1, 1.3, 1.3, 1.1], size=7.8)

D.h("11. Risks", 1)
D.table(["Risk", "Mitigation"], [
    ["Staff cannot be released from the phones", "One block per day per class; classes split across AM / PM; supervisors plan cover"],
    ["Training environment unstable or data outdated", "Environment frozen after mock 2; reset before each wave; stubs for partners"],
    ["Late changes after UAT invalidate material", "Material freeze at S21; change notes and WalkMe updates for late fixes"],
    ["Headcounts higher than planned", "Tracker recalculates classes; make-up sessions in S24–S25"],
    ["Low assessment results", "Make-up sessions, buddy support by super-users, extra WalkMe flows"],
], [3.0, 4.0], size=8)
D.save(OUT)
print(OUT)

# ------------------------------------------------------------------ tracker workbook
wb = openpyxl.Workbook()
HF, HFONT, BF = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10), Font(name="Segoe UI", size=10)


def sheet(ws, hdr, wid, rows, start=1):
    for j, (h, w) in enumerate(zip(hdr, wid), start=1):
        c = ws.cell(row=start, column=j, value=h); c.fill, c.font = HF, HFONT
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    for i, r in enumerate(rows, start=start + 1):
        for j, v in enumerate(r, start=1):
            c = ws.cell(row=i, column=j, value=v); c.font = BF
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = f"A{start + 1}"
    ws.auto_filter.ref = f"A{start}:{openpyxl.utils.get_column_letter(len(hdr))}{start + len(rows)}"


ws0 = wb.active; ws0.title = "Start"
ws0["A1"] = "NNWW SCv2 – End-User Training Tracker v1.1 (curriculum on the latest BPD details)"; ws0["A1"].font = Font(name="Segoe UI", size=14, bold=True, color="0F5132")
ws0["A3"] = "Project start date (Monday of week 1):"; ws0["B3"] = "[enter date]"
ws0["A5"] = "Enter the start date in B3 (as a date); session dates are calculated from it. Update headcounts on the Audiences sheet."
ws0.column_dimensions["A"].width = 60; ws0.column_dimensions["B"].width = 18
wb.defined_names.add(openpyxl.workbook.defined_name.DefinedName("StartDate", attr_text="Start!$B$3"))
ws1 = wb.create_sheet("Audiences")
sheet(ws1, ["Role", "Name", "Who", "Planned users", "Confirmed users", "Classes needed", "Wave"], [14, 32, 40, 13, 14, 14, 8],
      [[r, ROLE_INFO[r][1], ROLE_INFO[r][2], hc, "", "", f"S{w}"] for r, s, hc, w in AUD])
for i in range(2, len(AUD) + 2):
    ws1[f"F{i}"] = f"=ROUNDUP(IF(ISNUMBER(E{i}),E{i},D{i})/{CLASS_MAX},0)"
ws2 = wb.create_sheet("Curriculum")
sheet(ws2, ["Module", "Title", "Hours", "Delivery", "Processes", "BPDs", "Case types", "Developments", "Learning objectives", "Exercises"] + [a[1] for a in AUD], [8, 44, 7, 11, 24, 16, 20, 14, 60, 30] + [11] * len(AUD),
      [[m[0], m[1], m[2], m[3], ", ".join(m[4]), ", ".join(MOD_BPD[m[0]][0]), "all 16" if m[0] == "M14" else ", ".join(MOD_BPD[m[0]][1]), ", ".join(MOD_BPD[m[0]][2]),
        "\n".join(m[6]), ", ".join(m[7])] + ["●" if a[0] in m[5] else "" for a in AUD] for m in MOD])
ws3 = wb.create_sheet("Sessions")
sheet(ws3, ["ID", "Week", "Day", "Date", "Start", "Room", "Class", "Role", "Planned learners", "Block", "Modules", "Hours", "Trainer", "Status"],
      [10, 7, 6, 14, 7, 16, 28, 14, 10, 7, 20, 7, 18, 12],
      [[s["id"], s["week"], DAYS[s["day"]], f'=IF(ISNUMBER(StartDate),StartDate+{(s["week"] - 1) * 7 + s["day"]},"")', s["start"], s["room"], s["label"], s["role"], s["n"], s["block"],
        ", ".join(s["mods"]), s["h"], "[super-user]", "Planned"] for s in SESS])
for i in range(2, len(SESS) + 2):
    ws3[f"D{i}"].number_format = "ddd dd-mmm-yyyy"
ws4 = wb.create_sheet("Attendance")
arow = []
MAXB = max(len(v) for v in by.values())
for k, v in by.items():
    for n in range(1, v[0]["n"] + 1):
        arow.append([k, v[0]["role"], f"[learner {n}]", ""] + [""] * len(v) + ["n/a"] * (MAXB - len(v)) + ["", "", ""])
maxb = MAXB
sheet(ws4, ["Class", "Role", "Name", "E-learning M00 done"] + [f"Block {i}" for i in range(1, maxb + 1)] + ["Assessment %", "Certified", "Comment"],
      [26, 14, 22, 12] + [9] * maxb + [12, 10, 30], arow)
wb.save(OUT_X)
print(OUT_X, len(SESS), "sessions", {r: len(blocks(r)) for r in roles})
