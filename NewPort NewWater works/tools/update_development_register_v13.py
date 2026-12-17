# -*- coding: utf-8 -*-
"""Development Register v1.3 and Build Tracker v1.5 = v1.2 / v1.4 with the owner BPD of D8, G12, SC-I07 and SC-I08
moved to the new BPD-09 Agent Desktop, Channels and Contact Center (BPD Catalogue v2.0).
Usage: python tools/update_development_register_v13.py
"""
import copy
import os
import docx
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC, OUT = (os.path.join(DIR, f"NNWW_SCv2_Development_Register_v{v}.docx") for v in ("1.2", "1.3"))
SRC_X, OUT_X = (os.path.join(DIR, f"NNWW_SCv2_Development_Build_Tracker_v{v}.xlsx") for v in ("1.4", "1.5"))
OWNER = {"D8": "BPD-09", "G12": "BPD-09 (with BPD-05)", "SC-I07": "BPD-09", "SC-I08": "BPD-09"}
NOTE = ("Owner BPD of D8, G12, SC-I07 and SC-I08 moved from BPD-03 to the new BPD-09 Agent Desktop, Channels and Contact Center "
        "(BPD Catalogue v2.0). Nothing else changed.")


def set_cell(cell, text):
    p = cell.paragraphs[0]
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    p.runs[0].text = text


d = docx.Document(SRC)
info = {r.cells[0].text: r for r in d.tables[0].rows}
set_cell(info["Document"].cells[1], "NNWW SCv2 Development Register v1.3")
tr = copy.deepcopy(info["Change in v1.2"]._tr)
info["Document"]._tr.addnext(tr)
row = next(r for r in d.tables[0].rows if r._tr is tr)
set_cell(row.cells[0], "Change in v1.3"); set_cell(row.cells[1], NOTE)
c = info["Companion"].cells[1]
set_cell(c, c.text.replace("Build Tracker v1.4", "Build Tracker v1.5") + "; BPD Catalogue v2.0")
hdr = [c.text for c in d.tables[1].rows[0].cells]
col = hdr.index("Owner BPD")
done = 0
for r in d.tables[1].rows[1:]:
    if r.cells[0].text in OWNER:
        assert r.cells[col].text == "BPD-03", (r.cells[0].text, r.cells[col].text)
        set_cell(r.cells[col], OWNER[r.cells[0].text]); done += 1
assert done == 4
for p in d.paragraphs:
    if p.text.startswith("12 builds:"):
        for r in p.runs:
            r.text = r.text.replace("(Configuration Guide v1.4)", "(Configuration Guide v1.6)")
for s in d.sections:
    for p in s.footer.paragraphs:
        for r in p.runs:
            r.text = r.text.replace("v1.2", "v1.3")
d.save(OUT)

wb = openpyxl.load_workbook(SRC_X)
ws = wb["Register"]
hx = [c.value for c in ws[1]]
cx = hx.index("Owner BPD") + 1
done = 0
for r in range(2, ws.max_row + 1):
    if ws.cell(r, 1).value in OWNER:
        assert ws.cell(r, cx).value == "BPD-03"
        ws.cell(r, cx).value = OWNER[ws.cell(r, 1).value]; done += 1
assert done == 4
wb.save(OUT_X)
print(OUT); print(OUT_X)
