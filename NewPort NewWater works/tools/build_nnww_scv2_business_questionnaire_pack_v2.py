# -*- coding: utf-8 -*-
"""NNWW - Business Questionnaire Pack v2.0: one consolidated questionnaire per department, ordered by workshop.

Single source: NNWW_SCv2_Workshop_Plan_v2.1.xlsx (Schedule + Questionnaire (all)), which carries the Pre-Workshop
Questionnaires v2.0 text for the 10 BPDs and the later-sprint questions. History lines are copied from v1.7 unchanged.
Usage (repo root): PYTHONPATH=tools python -P tools/build_nnww_scv2_business_questionnaire_pack_v2.py
"""
import collections
import os
import re

import docx
import openpyxl

from nnww_docx_style import BrandedDoc
import build_nnww_scv2_workshop_plan_v2 as WP

VER, DATE = "2.0", "28 December 2026"
LD = WP.LD
PLAN = os.path.join(LD, f"NNWW_SCv2_Workshop_Plan_v{WP.VER}.xlsx")
OLD = os.path.join(LD, "NNWW_SCv2_Business_Questionnaire_Pack_v1.7.docx")
OUT = os.path.join(LD, f"NNWW_SCv2_Business_Questionnaire_Pack_v{VER}.docx")


def qkey(q):
    m = re.match(r"(\d+)\.(\d+)$", str(q))
    return (0, int(m.group(1)), int(m.group(2))) if m else (1, 0, 0)


def main():
    wb = openpyxl.load_workbook(PLAN, read_only=True)
    sched = {r[0]: r for r in wb["Schedule"].iter_rows(min_row=2, values_only=True) if r and r[0]}
    order = {k: i for i, k in enumerate(sched)}
    qa = [r for r in wb["Questionnaire (all)"].iter_rows(min_row=2, values_only=True) if r and r[0]]
    hist = [p.text for p in docx.Document(OLD).paragraphs if p.text.startswith("Change in v")]

    def when(wid):
        r = sched[wid]
        return f"W{r[2]} {r[3]}", WP.off(int(r[2]), r[3])

    loc = {}
    for r in qa:
        loc.setdefault(str(r[5]), r[1])
    INFO = re.compile(r"^(?:[^:]{0,60}:\s*)?(?:Same question as|See|see)\s+(\d+\.\d+)\s*(?:\((?:asked in )?BPD-\d+\))?\.?(?:\s*Please answer it there\.?)?\s*$")
    qa = [list(r) for r in qa]
    for r in qa:
        m = INFO.match(str(r[6]).strip())
        if m:
            tgt = m.group(1)
            r[6] = f"No answer needed here – answered in {tgt}" + (f" ({loc[tgt]})." if tgt in loc else ".")
            r[7] = "Info"
    by = collections.defaultdict(lambda: collections.defaultdict(list))
    for r in qa:
        by[r[0]][r[1]].append(r)
    n_q = len({(r[1], r[5]) for r in qa if r[7] != "Info"})
    n_ws = len({r[1] for r in qa})

    D = BrandedDoc("Newport News Waterworks  |  SCv2 Business Questionnaire Pack", f"v{VER}  |  {DATE}")
    D.title("Business Questionnaire Pack – SAP Service Cloud V2", "One consolidated questionnaire per department, ordered by workshop",
            "Newport News Waterworks – S/4HANA Migration Project (Contract 26-2778-1108), Service Cloud V2")
    for h in hist:
        D.body(h)
    D.body(f"Change in v{VER} ({DATE}): the questions now cover all ten business process designs (BPD-01 to BPD-10), including the new BPD-09 "
           "Agent Desktop, Channels and Contact Center and BPD-10 New Services and Development Requests. Questions are renumbered, and workshop IDs "
           "and dates follow the updated workshop plan. Duplicate questions were merged, technical questions for the project team were removed, and "
           "the department 'Engineering / New Service' is now 'New Services'. Questions are included for the added design walkthroughs (move "
           "programs, PromisePay plan status, processor payment postings, text messages, automatic interactions and New Services case stages) and "
           f"for the user acceptance test (UAT) preparation of BPD-09 and BPD-10. {n_q} questions in {n_ws} workshops.")
    D.h("How to complete", 1)
    for t in ["Answer the questions of your department in the 'NNWW answer' column. 'Lead' questions are answered by your department; 'Contribute' "
              "questions add your view to another department's answer. Rows marked 'Info' need no answer: the question is answered where it is named.",
              "Codes used in the questions: Z codes (for example ZBIL, ZMOV) are proposed case types; A01–A12 are proposed agent alerts; D1–D9 and "
              "G10–G15 are proposed developments or extensions, described in the question that first names them; SC-I numbers are interfaces; BPD-01 "
              "to BPD-10 are the business process design documents. Where a question says 'Please confirm the proposed …', answer 'Agreed' or describe "
              "what should change.",
              "Sections are sent in weekly batches on the Monday of the week two weeks before the workshop (10 to 14 working days ahead); the first "
              "batch is handed out at the kickoff (WS-S01-01, W4 Tue). Each section is due 5 working days before its workshop (date in the section "
              "heading). Attach procedures, sample letters / forms and volume reports where useful.",
              "If you prefer to answer in Excel, ask the project management office (PMO) for the workbook with one sheet per department; it contains "
              "the same questions.",
              "Return the answers to the project management office (PMO) by e-mail to the project mailbox given in the kickoff invitation. Questions "
              "about this questionnaire can be raised in the kickoff workshop (WS-S01-01, W4 Tue)."]:
        D.bullet(t)
    D.h("Summary per department", 1)
    srows = []
    for dep in WP.DEPTS:
        rs = [r for v in by.get(dep, {}).values() for r in v]
        if not rs:
            continue
        o = sorted(when(r[1])[1] for r in rs)
        srows.append([dep, str(len(by[dep])), str(sum(1 for r in rs if r[7] != "Info")), str(sum(1 for r in rs if r[7] == "Lead")),
                      WP.wk_of(WP.send_off(o[0])), f"{WP.wk_of(o[0] - 7)} … {WP.wk_of(o[-1] - 7)}"])
    D.table(["Department", "Workshops", "Questions", "As lead", "First send", "Due dates"], srows, [2.0, 0.8, 0.8, 0.7, 0.9, 1.8], size=8)
    for dep in WP.DEPTS:
        if dep not in by:
            continue
        D.page_break()
        D.h(dep, 1)
        wids = sorted(by[dep], key=lambda w: order.get(w, 9999))
        D.table(["Workshop", "When", "Title", "Questions", "Sent", "Due"],
                [[w, when(w)[0], str(sched[w][8]), str(sum(1 for r in by[dep][w] if r[7] != "Info")), WP.wk_of(WP.send_off(when(w)[1])), WP.wk_of(when(w)[1] - 7)] for w in wids],
                [0.85, 0.7, 3.3, 0.7, 0.7, 0.7], size=8)
        for w in wids:
            D.h(f"{w} {sched[w][8]} – due {WP.wk_of(when(w)[1] - 7)}", 3)
            rs = sorted(by[dep][w], key=lambda r: qkey(r[5]))
            D.table(["Q", "Question", "Role", "NNWW answer"], [[str(r[5]), str(r[6]), str(r[7]), ""] for r in rs], [1.05, 3.65, 0.75, 1.5], size=8)
    D.save(OUT)
    print(OUT, "| questions", n_q, "| workshops", n_ws, "| rows", len(qa))


if __name__ == "__main__":
    main()
