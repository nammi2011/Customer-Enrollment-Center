# -*- coding: utf-8 -*-
"""NNWW - Workshop Plan v2.0 (xlsx) and Workshop Plan by Sprint v2.0 (docx), aligned with BPD Workshop Pack v3.1.

Discover (Sprints 2-5): the 52 workshops of the v3.1 pack (10 BPDs) replace the v1.7 fit-to-standard, design and
playback workshops, re-scheduled with the v1.7 rules. Questions come from Pre-Workshop Questionnaires v2.0 (client text).
Sprints 1 and 6-26 are kept from v1.7 (same IDs), with UAT walkthroughs and sign-offs added for BPD-09 and BPD-10.
Usage (repo root): PYTHONPATH=tools python -P tools/build_nnww_scv2_workshop_plan_v2.py
"""
import collections
import glob
import json
import os
import re
import shutil
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from nnww_docx_style import BrandedDoc
import build_nnww_scv2_bpd_workbooks_v3 as WB

VER, DATE = "2.1", "28 December 2026"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LD = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC = os.path.join(LD, "source", "workshop_pack_v3")
OLD_X = os.path.join(LD, "NNWW_SCv2_Workshop_Plan_v1.7.xlsx")
OLD_D = os.path.join(LD, "NNWW_SCv2_Workshop_Plan_by_Sprint_v1.7.docx")
QX = os.path.join(LD, "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v2.0.xlsx")
OUT_X = os.path.join(LD, f"NNWW_SCv2_Workshop_Plan_v{VER}.xlsx")
OUT_D = os.path.join(LD, f"NNWW_SCv2_Workshop_Plan_by_Sprint_v{VER}.docx")

DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri"]
SLOTS = ["09:00", "13:30"]
DEPTS = ["Customer Service", "Billing", "Credit & Collections", "Metering & AMI", "Field Services",
         "Water Quality & Cross-Connection", "New Services", "Finance", "Communications", "IT & Records"]
SHEET = {"Customer Service": "Customer Service", "Billing": "Billing", "Credit & Collections": "Credit and Collections",
         "Metering & AMI": "Metering and AMI", "Field Services": "Field Services",
         "Water Quality & Cross-Connection": "Water Quality and Cross-Connect", "New Services": "New Services",
         "Finance": "Finance", "Communications": "Communications", "IT & Records": "IT and Records"}
KEYS = [("Customer Service", r"(?i:customer service|contact cent|trainers|team leads)"),
        ("Billing", r"(?i:billing)"), ("Credit & Collections", r"(?i:credit|collections)"),
        ("Metering & AMI", r"(?i:meter)"), ("Field Services", r"(?i:field|dispatch|distribution|clevest|\bGIS\b)"),
        ("Water Quality & Cross-Connection", r"(?i:water quality|cross-connection|compliance)"),
        ("New Services", r"(?i:new services)"), ("Finance", r"(?i:finance|accounting|risk management|FI-CA)"),
        ("Communications", r"(?i:communications)"),
        ("IT & Records", r"\bIT\b|(?i:records|integration|S/4 programme|S/4 workstream|master-data|administrator)"),
        ("Partners", r"(?i:avertra|zoom|vendor|payment processor|HRSD)")]
KICK = 22          # W4 Tue, kickoff: questionnaires are handed out here
FIXES = os.path.join(LD, "source", "workshop_plan_v2", "later_fixes.json")
QFIXES = os.path.join(LD, "source", "workshop_plan_v2", "question_fixes.json")
IDS = re.compile(r"\s*\(?\b(?:IN-\d+|MP-D\d+|SC-D\d+|AD-D\d+|AF-NSV-\d+|AP-NSV-\d+|S4-NSV-\d+|MSH-NSV-\d+|CG-\d+|OD-NSV-\d+|XF-NSV-\d+)"
                 r"(?:\s*(?:,|/|and|to|–)\s*(?:IN-\d+|MP-D\d+|SC-D\d+|AD-D\d+|AF-NSV-\d+|AP-NSV-\d+|S4-NSV-\d+|MSH-NSV-\d+|CG-\d+|\d+))*\b\)?")


def send_off(o):
    """Questionnaire sections go out in weekly batches (Monday), 10 working days before the workshop, never before the kickoff."""
    x = o - 14
    return max(x - x % 7, KICK)


def dclean(v):
    if not isinstance(v, str):
        return v
    v = IDS.sub("", v)
    v = re.sub(r"\s*\(draft '?to confirm'?\)", "", v)
    v = re.sub(r"\bas drafted\b", "as proposed", v)
    v = re.sub(r"\s*\((?:about )?\d+\s*[-–]\s*\d+ (?:person-)?days\)", "", v)
    v = v.replace("FDD", "functional design").replace("as a SOW change", "as a scope change")
    v = re.sub(r"\bfor v0\.\d+", "for the next BPD version", v)
    v = re.sub(r"\bDraft\b", "Proposed", v)
    v = re.sub(r"\bdraft(ed)?\b", "proposed", v)
    v = re.sub(r"\(\s*[,;]?\s*\)", "", v)
    v = re.sub(r"\(\s*[,;]\s*", "(", v)
    v = re.sub(r"\s*[,;]\s*\)", ")", v)
    return re.sub(r"[ \t]{2,}", " ", re.sub(r"\s+([,.;:])", r"\1", v)).strip()
LEAD = {"BPD-04": "Billing", "BPD-05": "Credit & Collections", "BPD-06": "Field Services",
        "BPD-07": "Water Quality & Cross-Connection", "BPD-10": "New Services"}
PRIO = ["BPD-01", "BPD-09", "BPD-03", "BPD-02", "BPD-04", "BPD-05", "BPD-06", "BPD-08", "BPD-07", "BPD-10"]
INTEG = {"Fit-to-standard": "Solution architect (facilitator), SCv2 functional lead, S/4 Utilities consultant, BPD team lead",
         "Design": "Solution architect, SCv2 functional lead, S/4 Utilities / FI-CA consultant, developer for linked developments",
         "Playback": "Solution architect, BPD team lead, PMO"}
HDR_FILL = PatternFill("solid", fgColor="0F5132")
HDR_FONT = Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
BODY = Font(name="Segoe UI", size=10)
WRAP = Alignment(wrap_text=True, vertical="top")
ct = WB.client_text


def off(week, day):
    return (week - 1) * 7 + DAYS.index(day)


def fdate(o):
    return f'=IF(ISNUMBER(StartDate),StartDate+{o},"")'


def wk_of(o):
    return f"W{o // 7 + 1} {DAYS[o % 7]}"


def hours(d):
    d = str(d or "")
    m = re.match(r"([\d.]+)\s*h", d)
    if m:
        return float(m.group(1))
    m = re.match(r"([\d.]+)\s*day", d)
    return float(m.group(1)) * 6.5 if m else 0.0


def wlead(bpd, wsj):
    if bpd == "BPD-06" and re.search(r"Meter|AMI", str(wsj.get("title", ""))):
        return "Metering & AMI"
    return LEAD.get(bpd, "Customer Service")


def depts(text, bpd=None, lead=None):
    found = []
    for name, pat in KEYS:
        mm = re.search(pat, text or "")
        if mm:
            found.append((mm.start(), name))
    out = [n for _, n in sorted(found)]
    lead = lead or (LEAD.get(bpd, "Customer Service") if bpd else None)
    if lead:
        out = [lead] + [d for d in out if d != lead]
    return list(dict.fromkeys(out)) or ["Customer Service"]


def wtype(t):
    t = str(t)
    return "Playback" if t.startswith("Playback") else "Design" if t == "Design" else "Fit-to-standard"


def load_pack():
    return [json.load(open(f, encoding="utf-8")) for f in sorted(glob.glob(os.path.join(SRC, "bpd*.json")))]


def load_questions():
    wb = openpyxl.load_workbook(QX, read_only=True)
    q = collections.defaultdict(list)
    for ws in wb:
        if ws.title.startswith("BPD-"):
            for r in ws.iter_rows(min_row=2, values_only=True):
                if r and r[0]:
                    q[(ws.title, str(r[1]))].append((str(r[0]), r[3]))
    return q


def schedule_discover(B):
    """Greedy slot allocation, W6 Mon to W12 Fri, v1.7 rules."""
    queue = {b["bpd"]: list(b["workshops"]) for b in B}
    start = {b["bpd"]: 6 if str(b.get("wave", "")).strip().startswith("1") else 8 for b in B}   # wave 2 from W8
    last = {}
    plan = []
    days = [(w, d) for w in range(6, 13) for d in DAYS]
    for di, (w, d) in enumerate(days):
        used, leads = set(), set()
        for slot in SLOTS:
            cands = []
            for bpd, ws in queue.items():
                if not ws or bpd in used or w < start[bpd]:
                    continue
                if bpd in last and di - last[bpd] < 2:
                    continue
                nxt = ws[0]
                if wtype(nxt["type"]) == "Playback" and (bpd in last and di - last[bpd] < 3):
                    continue
                if wtype(nxt["type"]) == "Playback" and w < 10:
                    continue
                if slot == "13:30" and float(nxt.get("hours") or 0) > 3.5:
                    continue
                if wtype(nxt["type"]) != "Playback" and wlead(bpd, nxt) in leads:
                    continue
                cands.append((-len(ws), PRIO.index(bpd), bpd))
            if not cands:
                continue
            _, _, bpd = min(cands)
            leads.add(wlead(bpd, queue[bpd][0]))
            plan.append((w, d, slot, bpd, queue[bpd].pop(0)))
            used.add(bpd)
            last[bpd] = di
    left = {k: len(v) for k, v in queue.items() if v}
    if left:
        sys.exit(f"could not place: {left}")
    return plan


def sprint_of(week):
    return f"S{(week - 4) // 2 + 1}"


def main():
    B = load_pack()
    BI = {b["bpd"]: b for b in B}
    QQ = load_questions()
    old = openpyxl.load_workbook(OLD_X)
    osc, oct_, oqa = old["Schedule"], old["Content"], old["Questionnaire (all)"]
    sched_old = [list(r) for r in osc.iter_rows(min_row=2, values_only=True) if r and r[0]]
    content_old = {r[0]: list(r) for r in oct_.iter_rows(min_row=2, values_only=True) if r and r[0]}
    qa_old = [list(r) for r in oqa.iter_rows(min_row=2, values_only=True) if r and r[0]]
    rn = lambda v: (v.replace("Engineering / New Service", "New Services").replace("Engineering - New Service", "New Services")
                    .replace("BPD-03 Customer Interaction and Case Management", "BPD-03 Case Management and Complaints")
                    .replace("all 8 BPDs", "all 10 BPDs").replace("the 8 BPDs", "the 10 BPDs")) if isinstance(v, str) else v
    keep = [[rn(x) for x in r] for r in sched_old if r[1] == "S1" or int(r[1][1:]) >= 6]
    gate = next(r for r in sched_old if r[1] == "S5" and r[7] == "Gate / planning")
    content = {k: [rn(x) for x in v] for k, v in content_old.items()}
    qrows = [[rn(x) for x in r] for r in qa_old if not re.match(r"WS-S0[2-5]-", str(r[1]))]

    # ---------- Discover workshops from the v3.1 pack
    plan = schedule_discover(B)
    plan.sort(key=lambda p: (off(p[0], p[1]), SLOTS.index(p[2])))
    counter = collections.Counter()
    new_rows, new_content, new_q, procs_of = [], {}, [], {}
    for w, d, slot, bpd, wsj in plan:
        sp = sprint_of(w)
        counter[sp] += 1
        wid = f"WS-{sp[0]}{int(sp[1:]):02d}-{counter[sp]:02d}"
        b = BI[bpd]
        typ = wtype(wsj["type"])
        o = off(w, d)
        qs = QQ.get((bpd, str(wsj["no"])), [])
        att = ct(wsj.get("attendees", ""))
        dp = depts(att, bpd, wlead(bpd, wsj))
        procs_of[wid] = ct(str(wsj.get("processes", "")))
        new_rows.append([wid, sp, w, d, fdate(o), slot, f"{float(wsj.get('hours') or 0):g} h", typ, ct(wsj["title"]), bpd, att,
                         INTEG[typ], ", ".join(x for x in dp if x != "Partners"), ", ".join(q for q, _ in qs) or None, fdate(o - 7) if qs else None, "Planned"])
        mins = int(round(float(wsj.get("hours") or 1.5) * 60))
        decs = [ct(x) for x in (wsj.get("decisions") or [])]
        procs_txt = str(wsj.get("processes", ""))
        fits = {p["id"]: p["fit"] for c in b["chapters"] for p in c["processes"]}
        pids = [x for x in re.findall(r"\d+(?:\.\d+)+", procs_txt) if x in fits]
        if typ == "Playback":
            ag = [(15, "Scope and processes recap"), (mins - 45, "Walk through the BPD: process flows, fit decisions, configuration"),
                  (15, "FRICE-W and open points"), (15, "Sign-off decision and conditions")]
            inputs = ([f"Questionnaire answers {', '.join(q for q, _ in qs)}"] if qs else []) + \
                     [f"{bpd} {b['title']} – business process design for sign-off", "Workshop minutes and decision log", "Open-point log"]
            outputs = [f"Signed {bpd} (or conditional sign-off)", "Final open-point owners"]
        else:
            rest = mins - 15 - 10
            demo = int(round(rest * 0.45 / 5) * 5)
            disc = int(round(rest * 0.25 / 5) * 5)
            ag = [(15, "Objectives and recap of questionnaire answers"),
                  (demo, ("Demo in the SCv2 tenant" if typ == "Fit-to-standard" else "Design walkthrough with options") +
                   (f" – processes {procs_of[wid]}" if procs_of[wid] else "")),
                  (disc, "Fit / delta discussion per process"),
                  (rest - demo - disc, "Decisions, configuration values and actions"), (10, "Next steps and open points")]
            inputs = [f"Questionnaire answers {qs[0][0]}–{qs[-1][0]}" if qs else "Questionnaire answers (none for this workshop)",
                      f"{bpd} {b['title']} – business process design",
                      "SCv2 demo scenarios for this workshop" if typ == "Fit-to-standard" else "Design options and decision tables for this workshop"]
            outputs = ([("Fit classification: " + "; ".join(f"{p} {fits[p]}" for p in pids))] if pids else []) + \
                      ["Decisions recorded in the decision log", "Configuration values and open points logged", f"Updated {bpd} sections"]
        new_content[wid] = [wid, ct(wsj["title"]), dclean(ct(wsj.get("objective", ""))), dclean("\n".join(f"{m} min – {t}" for m, t in ag)),
                            "\n".join(inputs), dclean("\n".join(decs)) or (f"{bpd} sign-off" if typ == "Playback" else ""), "\n".join(outputs)]
        for i, dep in enumerate(dp):
            if dep == "Partners":
                continue
            for q, text in qs:
                new_q.append([dep, wid, ct(wsj["title"]), fdate(send_off(o)), fdate(o - 7), q, text, "Lead" if i == 0 else "Contribute", "", "", "", "Open"])
    # gate keeps its week; numbered after the Sprint 5 playbacks
    counter["S5"] += 1
    gate = [rn(x) for x in gate]
    old_gate_id = gate[0]
    gate[0] = f"WS-S05-{counter['S5']:02d}"
    new_rows.append(gate)
    new_content[gate[0]] = [gate[0]] + content[old_gate_id][1:]

    # ---------- UAT for BPD-09 and BPD-10 (append IDs, keep the existing ones)
    taken = {(r[2], r[3], r[5]) for r in keep}
    def free(weeks, prefer=("Wed", "Thu", "Mon", "Tue", "Fri")):
        for w in weeks:
            for d in prefer:
                for s in SLOTS:
                    if (w, d, s) not in taken and (str(w), d, s) not in taken:
                        taken.add((w, d, s))
                        return w, d, s
        sys.exit("no free UAT slot")
    def next_id(sp):
        n = max(int(r[0][-2:]) for r in keep if r[1] == sp)
        return f"WS-{sp[0]}{int(sp[1:]):02d}-{n + 1:02d}"
    uat_src = {r[0]: r for r in keep if r[0] in ("WS-S21-04", "WS-S24-08")}
    for bpd in ("BPD-09", "BPD-10"):
        b = BI[bpd]
        lead = LEAD.get(bpd, "Customer Service")
        dps = [lead] + (["IT & Records"] if bpd == "BPD-09" else ["Finance", "Field Services"])
        w, d, s = free([44, 45])
        wid = next_id("S21")
        o = off(w, d)
        q = [f"UAT-{bpd}.Q{i}" for i in (1, 2, 3)]
        keep.append([wid, "S21", w, d, fdate(o), s, "1.5 h", "UAT preparation", f"UAT script walkthrough – {bpd} {b['title']}", bpd,
                     f"{lead} UAT testers and approver", uat_src["WS-S21-04"][11], ", ".join(dps), ", ".join(q), fdate(o - 7), "Planned"])
        n_st = len(b["backlog"]["stories"])
        content[wid] = [wid, f"UAT script walkthrough – {bpd} {b['title']}",
                        f"Walk through the acceptance tests and UAT scripts for {bpd} ({n_st} stories)\nConfirm testers, data and schedule",
                        "20 min – UAT scope and schedule\n55 min – Script walkthrough (" + ", ".join(c["title"] for c in b["chapters"])[:140] + ")\n15 min – Testers and data",
                        f"UAT scripts {bpd}\nTest Cases workbook", "UAT scripts approved", "Approved scripts; tester roster"]
        qt = [f"Name two UAT testers for {bpd} and their availability in the UAT sprint.",
              f"List the real-life scenarios and sample customers / premises you want tested for {bpd}.",
              f"Who signs the {bpd} acceptance, and are there conditions for sign-off?"]
        for i, dep in enumerate(dps):
            for qq, tt in zip(q, qt):
                qrows.append([dep, wid, f"UAT script walkthrough – {bpd} {b['title']}", fdate(send_off(o)), fdate(o - 7), qq, tt,
                              "Lead" if i == 0 else "Contribute", "", "", "", "Open"])
        w, d, s = free([51, 50], prefer=("Wed", "Thu", "Fri", "Mon", "Tue"))
        sid = next_id("S24")
        o = off(w, d)
        appr = f"{bpd} approver: {ct(b.get('approver', ''))}" + (f"; co-approver: {ct(b['co_approver'])}" if b.get("co_approver") and b["co_approver"] not in ("-", "—") else "")
        keep.append([sid, "S24", w, d, fdate(o), s, "1 h", "UAT sign-off", f"UAT acceptance and sign-off – {bpd}", bpd, appr,
                     uat_src["WS-S24-08"][11], ", ".join(dps), None, None, "Planned"])
        content[sid] = [sid, f"UAT acceptance and sign-off – {bpd}", f"Accept {bpd} based on UAT results",
                        "40 min – UAT results and open defects\n20 min – Sign-off decision", f"UAT report {bpd}", f"{bpd} acceptance", f"Signed acceptance {bpd}"]

    # ---------- later-sprint corrections from the v2.0 review (source/workshop_plan_v2/later_fixes.json)
    SC = ["ID", "Sprint", "Week", "Day", "Date", "Start", "Duration", "Type", "Workshop", "BPD", "NNWW participants", "Integrator",
          "Departments", "Questionnaire", "Q due date", "Status"]
    CC = ["ID", "Workshop", "Objectives", "Agenda", "Inputs", "Decisions", "Outputs"]
    fx = json.load(open(FIXES, encoding="utf-8")) if os.path.exists(FIXES) else {}
    byid = {r[0]: r for r in keep}
    miss = []
    for c in fx.get("cells", []):
        tgt, cols = (byid.get(c["id"]), SC) if c["sheet"] == "Schedule" else (content.get(c["id"]), CC)
        if tgt is None or c["col"] not in cols:
            miss.append(f"{c['id']} {c['col']}")
            continue
        j = cols.index(c["col"])
        if "value" in c:
            tgt[j] = c["value"]
        elif c["find"] in str(tgt[j] or ""):
            tgt[j] = str(tgt[j]).replace(c["find"], c["replace"])
        else:
            miss.append(f"{c['id']} {c['col']} find")
    taken = {(int(r[2]), r[3], r[5]) for r in keep} | {(p_[0], p_[1], p_[2]) for p_ in plan}
    for nr in fx.get("new_rows", []):
        sp, w, d, sl = nr["sprint"], int(nr["week"]), nr["day"], nr["slot"]
        cand = [(w, d, sl)] + [(ww, dd, ss) for ww in (w, w + 1 if w % 2 == 0 else w - 1) for dd in DAYS for ss in SLOTS]
        w, d, sl = next(x for x in cand if x not in taken and (2 * int(sp[1:]) + 2) <= x[0] <= (2 * int(sp[1:]) + 3))
        taken.add((w, d, sl))
        wid = next_id(sp)
        keep.append([wid, sp, w, d, fdate(off(w, d)), sl, nr["duration"], nr["type"], nr["workshop"], nr["bpd"], nr["participants"],
                     nr["integrator"], nr["departments"], None, None, "Planned"])
        byid[wid] = keep[-1]
        content[wid] = [wid, nr["workshop"], nr["objectives"], nr["agenda"], nr["inputs"], nr["decisions"], nr["outputs"]]
        if nr.get("questions"):
            fx.setdefault("questions_add", {})[wid] = nr["questions"]
    def qitems(wid, items):
        r = byid[wid]
        o = off(int(r[2]), r[3])
        out = []
        for it in items:
            for i, dep in enumerate(it["departments"]):
                out.append([dep, wid, r[8], fdate(send_off(o)), fdate(o - 7), it["q"], it["text"], "Lead" if i == 0 else "Contribute", "", "", "", "Open"])
        return out
    for wid, items in fx.get("questions_replace", {}).items():
        qrows = [q for q in qrows if q[1] != wid] + qitems(wid, items)
    for wid, items in fx.get("questions_add", {}).items():
        qrows += qitems(wid, items)
    if miss:
        print("fixes not applied:", miss)
    qby = collections.defaultdict(list)
    for q in qrows:
        qby[q[1]].append(q[5])
    for r in keep:
        if r[1] == "S1":
            continue
        qs_ = list(dict.fromkeys(qby.get(r[0], [])))
        r[13] = ", ".join(qs_) or None
        r[14] = fdate(off(int(r[2]), r[3]) - 7) if qs_ else None
        for q in qrows:
            if q[1] == r[0]:
                q[2] = r[8]
    rows = [r for r in keep if r[1] == "S1"] + new_rows + [r for r in keep if r[1] != "S1"]
    rows.sort(key=lambda r: (int(r[1][1:]), off(int(r[2]), r[3]), SLOTS.index(r[5]) if r[5] in SLOTS else 0))
    for r in rows:
        r[2] = int(r[2])
    content.update(new_content)
    order = {r[0]: i for i, r in enumerate(rows)}
    allq = qrows + new_q
    # ---------- question corrections from the Business Questionnaire Pack review (source/workshop_plan_v2/question_fixes.json)
    qf = json.load(open(QFIXES, encoding="utf-8")) if os.path.exists(QFIXES) else {"edits": []}
    title_of = {r[0]: r[8] for r in rows}
    qmiss = []
    for e in qf["edits"]:
        hit = lambda r: r[5] == e["q"] and (not e.get("ws") or r[1] == e["ws"])
        if e.get("add"):
            for i, dep in enumerate(e["departments"]):
                allq.append([dep, e["ws"], title_of.get(e["ws"], ""), None, None, e["q"], e["text"], "Lead" if i == 0 else "Contribute", "", "", "", "Open"])
            continue
        m = [r for r in allq if hit(r)]
        if not m:
            qmiss.append(f"{e.get('ws') or ''} {e['q']}")
            continue
        if e.get("delete"):
            allq = [r for r in allq if not hit(r)]
            continue
        if e.get("new_q"):
            for r in m:
                r[5] = e["new_q"]
        if e.get("text"):
            for r in m:
                r[6] = e["text"]
        if e.get("lead"):
            for wid in dict.fromkeys(r[1] for r in m):
                mw = [r for r in m if r[1] == wid]
                for r in mw:
                    r[7] = "Contribute"
                ex = [r for r in mw if r[0] == e["lead"]]
                if ex:
                    ex[0][7] = "Lead"
                else:
                    allq.append([e["lead"]] + mw[0][1:7] + ["Lead", "", "", "", "Open"])
        for dep in e.get("contribute_add", []):
            for wid in dict.fromkeys(r[1] for r in m):
                if not any(r[0] == dep and r[1] == wid and r[5] == m[0][5] for r in allq):
                    allq.append([dep] + [r for r in m if r[1] == wid][0][1:7] + ["Contribute", "", "", "", "Open"])
    if qmiss:
        print("question fixes not matched:", qmiss)
    # every row: send and due date from its workshop (fixes the v1.7 send formulas)
    sched_of = {r[0]: r for r in rows}
    for q in allq:
        r = sched_of[q[1]]
        o = off(int(r[2]), r[3])
        q[2], q[3], q[4] = r[8], fdate(send_off(o)), fdate(o - 7)
    allq.sort(key=lambda r: (DEPTS.index(r[0]) if r[0] in DEPTS else 99, order.get(r[1], 9999),
                             [int(x) if x.isdigit() else x for x in re.split(r"[.]", str(r[5]))] if re.match(r"\d", str(r[5])) else [999, str(r[5])]))

    qby = collections.defaultdict(list)
    for q in sorted(allq, key=lambda r: ([int(x) if x.isdigit() else x for x in re.split(r"[.]", str(r[5]))] if re.match(r"\d", str(r[5])) else [999, str(r[5])])):
        qby[q[1]].append(q[5])
    for r in rows:
        if r[1] != "S1":
            qs_ = list(dict.fromkeys(qby.get(r[0], [])))
            r[13] = ", ".join(qs_) or None
            r[14] = fdate(off(int(r[2]), r[3]) - 7) if qs_ else None

    def clean(v):
        if not isinstance(v, str) or v.startswith("="):
            return v
        v = rn(v)
        v = re.sub(r"\[to confirm with ([^\]]+)\]", r"(\1 to confirm)", v)
        v = re.sub(r"\s*\[(?:confirm|to confirm)\]", "", v)
        v = v.replace("(session 1 of [n])", "(first of several sessions)").replace("[n]", "N")
        v = re.sub(r"\(payment processor decision MP-D05\)", "(payment processor decision, question 08.21)", v)
        v = re.sub(r"\(processor from decision MP-D05\)", "(processor chosen in question 08.21)", v)
        v = re.sub(r"\(decision MP-D05\)", "(question 08.21)", v)
        v = v.replace(", decision MP-D12)", ")").replace("decision MP-D12", "the MiPortal address decision")
        return re.sub(r"\[([^\]]{3,60})\]", r"(\1)", v)
    rows = [[clean(x) for x in r] for r in rows]
    for r in rows:
        if r[12]:
            r[12] = ", ".join(x.strip() for x in str(r[12]).split(",") if x.strip() and x.strip() != "Partners")
    content = {k: [clean(x) for x in v] for k, v in content.items()}
    allq = [[clean(x) for x in r] for r in allq]

    # ---------- workbook
    shutil.copyfile(OLD_X, OUT_X)
    wb = openpyxl.load_workbook(OUT_X)
    n_ws, n_q = len(rows), len({(r[1], r[5]) for r in allq})
    st = wb["Start"]
    st["A1"] = f"NNWW SCv2 – Workshop Plan by Sprint v{VER}"
    hist = st["A6"].value.split("\n", 1)[1]
    n_new = len(fx.get("new_rows", []))
    change = (f"Aligned with the 10 BPDs and Pre-Workshop Questionnaires v2.0. Sprints 2–5 now hold the {len(plan)} workshops of the 10 BPDs "
              "(new BPD-09 Agent Desktop, Channels and Contact Center and BPD-10 New Services and Development Requests), re-scheduled with the same rules "
              f"plus one workshop per lead department per day; IDs in Sprints 2–5 are renumbered (Discover gate now {gate[0]}). Questions are the v2.0 text; "
              "questionnaire sections go out in weekly batches from the kickoff. Sprints 6–26: developments, refinements, reviews, UAT and training now "
              f"follow the BPD owners in the 10 BPDs (CTI, alerts, analytics and interaction history moved to BPD-09; new service to BPD-10); {n_new} "
              "workshops added (design walkthroughs for developments that had none, BPD-09 and BPD-10 refinement, UAT and training). Department "
              "'Engineering / New Service' is now 'New Services'. Sprints 1 and 6–26 keep their v1.7 IDs; added workshops take the next free ID.")
    change21 = (f"Questions reviewed together with Business Questionnaire Pack v2.0: duplicate questions merged, technical questions for the "
                "project team or vendors removed, open 'please provide' lines rewritten as full questions, unclear question IDs renamed (EXT, MSH, "
                "CL, ILD, IHM, G13, RSN, IVR, SVO, D3D7, NSV, PRT), and some lead departments corrected (for example 03.40 to Water Quality, "
                "02.31 to Metering, 02.38 and 02.39 to Billing). All send dates now follow the weekly batch rule. No workshop was added or "
                f"moved. {n_q} questions.")
    st["A6"] = (f"{n_ws} workshops · {n_q} questions · departments: {', '.join(DEPTS)}\n{hist}\nVersion 2.0, {DATE}: {change}"
                f"\nVersion {VER}, {DATE}: {change21}")

    def refill(ws, data, ncols):
        ws.delete_rows(2, ws.max_row)
        for i, r in enumerate(data, start=2):
            for j in range(ncols):
                c = ws.cell(row=i, column=j + 1, value=r[j] if j < len(r) else None)
                c.font, c.alignment = BODY, WRAP
    refill(wb["Schedule"], rows, 16)
    refill(wb["Content"], [content[r[0]] for r in rows], 7)
    refill(wb["Questionnaire (all)"], allq, 12)
    types = [c.value for c in wb["Summary by Sprint"][1]][4:-1]
    phase = {r[0]: r[2] for r in wb["Summary by Sprint"].iter_rows(min_row=2, values_only=True) if r[0] and r[0] != "Total"}
    phase.update({"S1": "Discover kickoff", "S2": "Fit-to-standard and design workshops", "S3": "Fit-to-standard and design workshops",
                  "S4": "Last workshops, playbacks and BPD sign-off", "S5": "Discover gate"})
    summ = []
    for sp in sorted({r[1] for r in rows}, key=lambda x: int(x[1:])):
        rs = [r for r in rows if r[1] == sp]
        k = int(sp[1:])
        summ.append([sp, f"W{2 * k + 2}–W{2 * k + 3}", phase.get(sp, ""), len(rs)] + [sum(1 for r in rs if r[7] == t) for t in types] +
                    [sum(hours(r[6]) for r in rs)])
    summ.append(["Total", "", "", len(rows)] + [sum(s_[4 + i] for s_ in summ) for i in range(len(types))] + [sum(s_[-1] for s_ in summ)])
    refill(wb["Summary by Sprint"], summ, 4 + len(types) + 1)
    for name in list(wb.sheetnames):
        if name not in ("Start", "Schedule", "Content", "Summary by Sprint", "Questionnaire (all)"):
            del wb[name]
    for dep in DEPTS:
        ws = wb.create_sheet(SHEET[dep])
        hd = ["Workshop", "Workshop title", "Due date", "Q", "Question", "Role", "NNWW answer", "Supporting documents", "Status"]
        for j, (h, wdt) in enumerate(zip(hd, [12, 38, 12, 12, 70, 11, 50, 30, 12]), start=1):
            c = ws.cell(row=1, column=j, value=h)
            c.fill, c.font = HDR_FILL, HDR_FONT
            ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = wdt
        for i, r in enumerate([r for r in allq if r[0] == dep], start=2):
            for j, v in enumerate([r[1], r[2], r[4], r[5], r[6], r[7], "", "", "Open"], start=1):
                c = ws.cell(row=i, column=j, value=v)
                c.font, c.alignment = BODY, WRAP
        ws.freeze_panes = "A2"
    st["A6"] = st["A6"].value.replace("'New Services' is now 'New Services'", "'Engineering / New Service' is now 'New Services'")
    wb.save(OUT_X)
    leaks = sorted({m.group(0).lower() for s_ in wb for rw in s_.iter_rows(values_only=True) for v in rw if isinstance(v, str)
                    for m in re.finditer(r"\[[^\]]*confirm[^\]]*\]|person-days|Engineering / New Service unit|all 8 BPDs", v)})
    print(OUT_X, "| workshops", n_ws, "| discover", len(plan) + 1, "| questions", n_q, "| question rows", len(allq), "| leaks", leaks or "none")

    # ---------- document
    import docx as _docx
    hist_rows = [[c.text for c in r.cells] for r in _docx.Document(OLD_D).tables[0].rows[1:]]
    D = BrandedDoc("Newport News Waterworks  |  Workshop Plan by Sprint  |  SAP Service Cloud V2", f"v{VER}  |  {DATE}")
    D.title("Workshop Plan by Sprint – SAP Service Cloud V2", "Every business workshop from Sprint 1 to Sprint 26: schedule, content and clubbed questionnaires",
            "Newport News Waterworks – S/4HANA Migration Project (Contract 26-2778-1108), Service Cloud V2")
    D.table(["Version", "Description", "Date", "Author"], hist_rows + [["2.0", change, DATE, "Nammiai"], [VER, change21, DATE, "Nammiai"]], [0.6, 4.6, 1.1, 0.7], size=7.4)
    D.h("1. Purpose and Planning Rules", 1)
    D.body(f"This plan lists all {n_ws} business workshops across the programme, with the exact week, day and slot, the NNWW and integrator "
           "participants, and the full content of each workshop. The Discover workshops follow the 10 business process designs (BPD-01 to BPD-10) and the "
           f"questions are those of Pre-Workshop Questionnaires v{WB.Q_VER}, clubbed per business department so each department answers once, section by section.")
    for t in ["Slots: AM 09:00 and PM 13:30; at most two workshops per day; a BPD has at most one workshop per day and one free day between its workshops; "
              "a playback comes at least two working days after the last workshop of its BPD.",
              f"Discover (Sprints 2–4, {wk_of(min(off(p_[0], p_[1]) for p_ in plan))} to {wk_of(max(off(p_[0], p_[1]) for p_ in plan))}): the {len(plan)} workshops "
              "of the 10 BPDs. Wave-1 BPDs (01–05 and 09) start in W6, wave-2 BPDs (06, 07, 08 and 10) in W8; playbacks from W10. The Discover gate "
              f"({gate[0]}) stays in W13 Mon.",
              "Department load: at most one workshop per day led by the same department (the lead department is the BPD approver's department). Customer "
              "Service attends most workshops, but with different key users per topic, as named in each row.",
              "Workshop types: 'Fit-to-standard' includes the combined fit-to-standard and design workshops; 'Design' workshops work on options and decision tables.",
              "Questionnaires: each department receives its sections in weekly batches (Monday), 10 working days before the workshop and never before the "
              "kickoff (W4 Tue); each section is due 5 working days before its workshop.",
              "Build sprints: design walkthrough for each development in the first week of its first build sprint; backlog refinement on Wednesday of week 2; "
              "business sprint review on Friday afternoon of week 2. These are unchanged from v1.7 and follow the Development Build Plan.",
              "Dates: weeks count from project start (W1–W3 = Sprint 0, Preparation; Discover from W4). The Excel workbook converts week / day to calendar dates "
              "from the project start date.",
              "MiPortal replaces SEW (client decision, 18 December 2026). Avertra attends the workshops that cover portal requests (G15), MiPortal self-service "
              "and MiComm; SEW attends only WS-S11-08 and WS-S25-04 (portal data migration and decommissioning).",
              "Sprints 1 and 6–26 keep their v1.7 IDs; UAT walkthroughs and sign-offs for BPD-09 and BPD-10 are added with new IDs at the end of Sprints 21 and 24."]:
        D.bullet(t)
    D.h("2. Workshops per Sprint", 1)
    D.table(["Sprint", "Weeks", "Phase", "Workshops", "By type", "Business hours"],
            [[s_[0], s_[1], s_[2], str(s_[3]), "; ".join(f"{v} {t}" for t, v in zip(types, s_[4:-1]) if v), f"{s_[-1]:g} h"] for s_ in summ],
            [0.55, 0.8, 1.9, 0.75, 2.3, 0.7], size=7.4)
    D.body("Sprints not listed have no business workshops. Business hours are workshop hours for NNWW participants (per session, not per person).")
    D.h("3. Calendar", 1)
    for sp in [s_[0] for s_ in summ[:-1]]:
        rs = [r for r in rows if r[1] == sp]
        k = int(sp[1:])
        D.h(f"Sprint {k} (W{2 * k + 2}–W{2 * k + 3}) – {len(rs)} workshop{'s' if len(rs) != 1 else ''}", 2)
        D.table(["ID", "When", "Workshop", "BPD", "Dur.", "NNWW participants"],
                [[r[0], f"W{r[2]} {r[3]} {r[5]}", r[8], r[9] or "", r[6], r[10] or ""] for r in rs], [0.85, 1.0, 2.4, 0.65, 0.5, 1.6], size=7.2)
    D.h("4. Workshop Content", 1)
    for sp in [s_[0] for s_ in summ[:-1]]:
        k = int(sp[1:])
        D.h(f"Sprint {k} (W{2 * k + 2}–W{2 * k + 3})", 2)
        for r in [r for r in rows if r[1] == sp]:
            c = content[r[0]]
            D.h(f"{r[0]} {r[8]}", 3)
            due = f" – due W{int(r[2]) - 1} {r[3]}" if r[13] else ""
            D.table(["Item", "Detail"], [["When / duration", f"W{r[2]} {r[3]} {r[5]} · {r[6]} · {r[7]}"],
                                         ["BPD / processes", str(r[9] or "") + (f" · processes {procs_of[r[0]]}" if procs_of.get(r[0]) else "")], ["NNWW participants", str(r[10] or "")], ["Integrator", str(r[11] or "")],
                                         ["Objectives", " · ".join(str(c[2] or "").split("\n"))], ["Inputs / pre-reads", " · ".join(str(c[4] or "").split("\n"))],
                                         ["Questionnaire", (str(r[13]) + due) if r[13] else "None"],
                                         ["Decisions needed", " · ".join(str(c[5] or "").split("\n"))], ["Outputs", " · ".join(str(c[6] or "").split("\n"))]],
                    [1.4, 5.6], size=7.2)
            ag = [re.match(r"(\d+)\s*min\s*[–-]\s*(.*)", x) for x in str(c[3] or "").split("\n")]
            D.table(["Min", "Agenda item"], [[m.group(1), m.group(2)] for m in ag if m], [0.5, 6.5], size=7.2)
    D.h("5. Questionnaires Clubbed per Department", 1)
    D.body(f"Each department receives one consolidated questionnaire built from Pre-Workshop Questionnaires v{WB.Q_VER}. Sections are ordered by workshop date; "
           "the lead department (the BPD approver's department) answers, contributing departments add input.")
    wkoff = {r[0]: off(int(r[2]), r[3]) for r in rows}
    srows = []
    for dep in DEPTS:
        rs = [r for r in allq if r[0] == dep]
        if not rs:
            continue
        o = sorted(wkoff[r[1]] for r in rs)
        srows.append([dep, str(len({r[1] for r in rs})), str(len(rs)), str(sum(1 for r in rs if r[7] == "Lead")), wk_of(send_off(o[0])),
                      f"{wk_of(o[0] - 7)} … {wk_of(o[-1] - 7)}"])
    D.table(["Department", "Workshops", "Questions", "As lead", "First send", "Due dates"], srows, [2.0, 0.8, 0.8, 0.7, 0.9, 1.8], size=7.4)
    D.h("5.1 Dispatch plan", 2)
    disp = collections.defaultdict(list)
    for r in allq:
        disp[(send_off(wkoff[r[1]]), r[0])].append(r[1])
    D.table(["Send (week)", "Department", "Sections (workshops)"],
            [[wk_of(o), dep, ", ".join(dict.fromkeys(v))] for (o, dep), v in sorted(disp.items(), key=lambda kv: (kv[0][0], kv[0][1]))],
            [1.0, 2.2, 3.8], size=7.2)
    D.save(OUT_D)
    print(OUT_D)


if __name__ == "__main__":
    main()
