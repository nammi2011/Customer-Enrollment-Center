# -*- coding: utf-8 -*-
"""NNWW - Pre-Workshop Questionnaires v2.1: v2.0 plus the question review done with Business Questionnaire Pack v2.0.

Applies the numbered-question edits of source/workshop_plan_v2/question_fixes.json (text, delete, add) and marks the
redirect-only rows 'No answer needed', so the workbook, Workshop Plan v2.1 and the Business Questionnaire Pack v2.0 agree.
Usage (repo root): PYTHONPATH=tools python -P tools/build_nnww_scv2_preworkshop_questionnaires_v21.py
"""
import copy
import json
import os
import re
import shutil

import openpyxl
from openpyxl.styles import Font

import build_nnww_scv2_workshop_plan_v2 as WP

VER, DATE = "2.1", "28 December 2026"
LD = WP.LD
SRC = os.path.join(LD, "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v2.0.xlsx")
OUT = os.path.join(LD, f"NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v{VER}.xlsx")
NUM = re.compile(r"\d+\.\d+$")
INFO = re.compile(r"^(?:[^:]{0,60}:\s*)?(?:Same question as|See|see)\s+(\d+\.\d+)\s*(?:\((?:asked in )?(BPD-\d+)\))?\.?(?:\s*Please answer it there\.?)?\s*$")


def main():
    edits = [e for e in json.load(open(WP.QFIXES, encoding="utf-8"))["edits"] if NUM.match(e["q"])]
    shutil.copyfile(SRC, OUT)
    wb = openpyxl.load_workbook(OUT)
    sheets = [ws for ws in wb if ws.title.startswith("BPD-")]
    where = {}
    for ws in sheets:
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 1).value:
                where[str(ws.cell(r, 1).value)] = (ws, r)
    for ws in sheets:
        ws.cell(1, 10, "Changed in v2.1")
        ws.cell(1, 10)._style = copy.copy(ws.cell(1, 9)._style)
        ws.column_dimensions["J"].width = 26
    stats = {"reworded": 0, "removed": 0, "added": 0, "no answer needed": 0}
    removed = []
    for e in edits:
        q = e["q"]
        if e.get("add"):
            base = q.split(".")[0] + "." + str(int(q.split(".")[1]) - 1)
            ws, r = where[base]
            ws.insert_rows(r + 1)
            for c in range(1, 11):
                ws.cell(r + 1, c)._style = copy.copy(ws.cell(r, c)._style)
            vals = [q, ws.cell(r, 2).value, ws.cell(r, 3).value, e["text"], "New", "", "", "", "Open", "New in v2.1"]
            for c, v in enumerate(vals, start=1):
                ws.cell(r + 1, c, v)
            for k, (w2, r2) in list(where.items()):
                if w2 is ws and r2 > r:
                    where[k] = (w2, r2 + 1)
            where[q] = (ws, r + 1)
            stats["added"] += 1
            continue
        if q not in where:
            print("not in workbook:", q)
            continue
        ws, r = where[q]
        if e.get("delete"):
            removed.append(q)
            ws.delete_rows(r)
            del where[q]
            for k, (w2, r2) in list(where.items()):
                if w2 is ws and r2 > r:
                    where[k] = (w2, r2 - 1)
            stats["removed"] += 1
            continue
        if e.get("text") and str(ws.cell(r, 4).value) != e["text"]:
            ws.cell(r, 4, e["text"])
            ws.cell(r, 10, "Reworded")
            stats["reworded"] += 1
    sheet_of = {k: w.title for k, (w, _) in where.items()}
    for k, (ws, r) in where.items():
        m = INFO.match(str(ws.cell(r, 4).value or "").strip())
        if m and m.group(1) in where:
            ws.cell(r, 4, f"No answer needed here – answered in {m.group(1)} ({sheet_of[m.group(1)]}).")
            ws.cell(r, 10, "No answer needed")
            ws.cell(r, 9, "Not needed")
            stats["no answer needed"] += 1
    for ws in sheets:
        last = max(r for w2, r in where.values() if w2 is ws)
        for r in range(2, last + 1):
            ws.cell(r, 10)._style = copy.copy(ws.cell(r, 9)._style)
        ws.auto_filter.ref = f"A1:J{last}"
        for dv in ws.data_validations.dataValidation:
            dv.formula1 = '"Open,Answered,Partly answered,Needs workshop,Not needed"'

    st = wb["Instructions"]
    st["A1"] = f"NNWW SAP Service Cloud V2 - Pre-Workshop Questionnaires v{VER}"
    st.insert_rows(3)
    st["A3"].font = copy.copy(st["A4"].font)
    st["A3"] = (f"Version {VER}, {DATE}. Questions reviewed together with the Business Questionnaire Pack v2.0: {stats['reworded']} questions reworded "
                f"(duplicates merged into 'please confirm your answer to …' lines, clearer wording), {stats['added']} question added (02.44), "
                f"{stats['removed']} removed ({', '.join(removed)}, merged into 05.8), {stats['no answer needed']} rows marked 'No answer needed'. "
                "Column 'Changed in v2.1' shows each change.")
    for r in range(3, 14):
        v = st.cell(r, 1).value
        if isinstance(v, str) and v.startswith("Set 'Status'"):
            st.cell(r, 1, "Set 'Status' to Answered, Partly answered or Needs workshop when you reply. Rows that say 'No answer needed here' are "
                          "answered in the question they name; their status is 'Not needed'.")
    counts = {ws.title: max(r for w2, r in where.values() if w2 is ws) - 1 for ws in sheets}
    for r in range(1, st.max_row + 1):
        k = st.cell(r, 1).value
        if k in counts:
            st.cell(r, 5, counts[k])
        elif k == "Total":
            st.cell(r, 5, sum(counts.values()))
    used = " ".join(str(c.value) for ws in sheets for rw in ws.iter_rows() for c in rw if c.value)
    g = wb["Glossary"]
    for r in range(g.max_row, 1, -1):
        if g.cell(r, 1).value == "MP-D05" and "MP-D05" not in used:
            g.delete_rows(r)
    wb.save(OUT)
    print(OUT, stats, "| questions", sum(counts.values()), counts)


if __name__ == "__main__":
    main()
