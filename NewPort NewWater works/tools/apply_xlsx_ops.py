# -*- coding: utf-8 -*-
"""Apply text ops to a workbook copy (used for the MiPortal updates of the planning, test and cutover workbooks).

Spec (JSON list): {src, dst, ops:[...]}; ops use the coordinates of the SOURCE workbook:
  {kind:"replace", sheet, cell, old, new}   old must be a substring of the cell text
  {kind:"add_row", sheet, after_row, values} copies the style of after_row; several rows after one anchor keep their order
Usage: python tools/apply_xlsx_ops.py <spec.json> [--check]
"""
import sys, re, json, copy
import openpyxl
import openpyxl.worksheet.cell_range

CHECK = "--check" in sys.argv
bad = 0
for spec in json.load(open(sys.argv[1], encoding="utf-8")):
    wb = openpyxl.load_workbook(spec["src"])
    miss, done, adds = [], 0, []
    for op in spec["ops"]:
        if op["sheet"] not in wb.sheetnames:
            miss.append(f"{op['sheet']}: no such sheet"); continue
        ws = wb[op["sheet"]]
        if op["kind"] == "replace":
            c = ws[op["cell"]]; t = "" if c.value is None else str(c.value)
            if op["old"] not in t:
                miss.append(f"{op['sheet']}!{op['cell']}: {op['old'][:50]!r} not found"); continue
            c.value = t.replace(op["old"], op["new"], 1); done += 1
        elif op["kind"] == "add_row":
            if not 1 <= int(op["after_row"]) <= ws.max_row:
                miss.append(f"{op['sheet']} row {op['after_row']}: out of range"); continue
            adds.append(op)
    old_max = {ws.title: ws.max_row for ws in wb}
    by = {}
    for op in adds:
        by.setdefault((op["sheet"], int(op["after_row"])), []).append(op)
    for (sheet, r), group in sorted(by.items(), key=lambda kv: (kv[0][0], -kv[0][1])):
        ws = wb[sheet]
        for op in reversed(group):                      # insert bottom-up so the group keeps its order
            ws.insert_rows(r + 1)
            for ci, v in enumerate(op["values"], start=1):
                s, d = ws.cell(r, ci), ws.cell(r + 1, ci)
                d.value = v
                if s.has_style:
                    d._style = copy.copy(s._style)
            for ci in range(len(op["values"]) + 1, ws.max_column + 1):
                s, d = ws.cell(r, ci), ws.cell(r + 1, ci)
                if s.has_style:
                    d._style = copy.copy(s._style)
            ws.row_dimensions[r + 1].height = ws.row_dimensions[r].height
            done += 1
    for sheet in {k[0] for k in by}:                    # added rows stay inside the filter and the drop-down ranges
        ws, om = wb[sheet], old_max[sheet]
        grow = lambda ref: re.sub(rf"(?<=[A-Z]){om}$", str(ws.max_row), ref)
        if ws.auto_filter.ref:
            ws.auto_filter.ref = grow(ws.auto_filter.ref)
        for dv in (ws.data_validations.dataValidation if ws.data_validations else []):
            dv.sqref = openpyxl.worksheet.cell_range.MultiCellRange(" ".join(grow(str(r)) for r in dv.sqref.ranges))
    if not CHECK:
        wb.save(spec["dst"])
    bad += len(miss)
    print(f"{spec['dst'].replace(chr(92), '/').split('/')[-1]}: {done}/{len(spec['ops'])} applied")
    for m in miss:
        print("   MISS", m)
print("misses", bad)
