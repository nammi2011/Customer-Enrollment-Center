# -*- coding: utf-8 -*-
"""Development Register v1.2 and Build Tracker v1.4 = v1.1 / v1.3 + the new proposals SC-I07 (SMS to case)
and SC-I08 (automatic interaction from case). They keep their design IDs and are outside the 12-build count.
Usage: python tools/update_development_register_v12.py
"""
import copy
import os
import docx
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC, OUT = (os.path.join(DIR, f"NNWW_SCv2_Development_Register_v{v}.docx") for v in ("1.1", "1.2"))
SRC_X, OUT_X = (os.path.join(DIR, f"NNWW_SCv2_Development_Build_Tracker_v{v}.xlsx") for v in ("1.3", "1.4"))
SOW = "Track 3 custom integration – new scope, needs written agreement (change control §4.5.1)"
NEW = [
    dict(id="SC-I07", dev="Inbound SMS creates the interaction and the case", platform="Integration Suite (custom flows) + SMS provider",
         status="Proposed – go-live or Phase 2 to decide (IN-16)", effort="15–25 (estimate)", bpd="BPD-03", replaces="– (new; no SMS today)",
         guide="4.2.2 SMS, option SC-I07 (Configuration Guide v1.5)", design="FS SC-I07 Inbound SMS to Case v0.1.docx", earlier="–",
         purpose="a customer can report a leak or ask a question by SMS and gets a case number, also at night",
         slot="Sprint 2–3 (if agreed)", deps="SMS provider, number registration, consent (IN-16, IN-17)",
         note="New proposal (December 2026) – SMS creates the interaction and the case without an agent"),
    dict(id="SC-I08", dev="Automatic interaction when an agent saves a case without a recorded contact", platform="Integration Suite (scheduled flow)",
         status="Conditional – only if 4 weeks of measurement show a gap of 5 % or more (IN-18)", effort="5–8 (estimate)", bpd="BPD-03", replaces="– (new)",
         guide="4.2.5 (Configuration Guide v1.5)", design="FS SC-I08 Automatic Interaction from Case v0.1.docx", earlier="–",
         purpose="contacts outside the widget (walk-ins, calls while the widget is down) are counted",
         slot="After go-live (after the measurement)", deps="Standard interaction settings live; case source mandatory",
         note="New proposal (December 2026) – phone call or in-person interaction from an agent case"),
]
STAGES = ["Design (FDD / TDD approved)", "Build", "Unit test", "Code review / ATC", "SIT", "UAT", "Ready for cutover"]


def set_cell(cell, text):
    p = cell.paragraphs[0]
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    if p.runs:
        p.runs[0].text = text
    else:
        p.add_run(text)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def add_row(table, values, after=None):
    src = after if after is not None else table.rows[-1]
    tr = copy.deepcopy(src._tr)
    src._tr.addnext(tr)
    row = next(r for r in table.rows if r._tr is tr)
    for c, v in zip(row.cells, values):
        set_cell(c, v)
    return row


d = docx.Document(SRC)
T = d.tables
info = {r.cells[0].text: r for r in T[0].rows}
set_cell(info["Document"].cells[1], "NNWW SCv2 Development Register v1.2")
add_row(T[0], ["Change in v1.2", "Two new proposals added after the master list: SC-I07 inbound SMS to case and SC-I08 automatic interaction from case. "
               "They keep their design IDs, are not agreed yet and are not counted in the 12 builds (Integration Register v1.2, Configuration Guide v1.5)."],
        after=info["Document"])
set_cell(info["Companion"].cells[1], info["Companion"].cells[1].text.replace("Build Tracker v1.3", "Build Tracker v1.4") + "; Integration Register v1.2")
for p in d.paragraphs:
    if p.text.startswith("12 builds:"):
        p.add_run(" Two new proposals (December 2026) are outside this count until they are agreed: SC-I07 inbound SMS to case and SC-I08 automatic interaction from case.")
        break
for n in NEW:
    add_row(T[1], [n["id"], n["dev"], n["platform"], n["status"], n["effort"], n["bpd"], n["replaces"]])
    add_row(T[2], [n["id"], SOW, n["guide"], n["design"], n["earlier"]])
    add_row(T[3], [n["id"], n["purpose"]])
    add_row(T[4], [n["id"], "New proposal", n["note"].split(" – ")[1]])
    add_row(T[6], [n["id"], n["slot"], n["deps"]])
first = T[5].rows[1].cells[1]
set_cell(first, first.text + "; not SC-I07 and SC-I08, which are new and current")
for s in d.sections:
    for p in s.footer.paragraphs:
        for r in p.runs:
            r.text = r.text.replace("v1.1", "v1.2").replace("16 December 2026", "17 December 2026")
d.save(OUT)

wb = openpyxl.load_workbook(SRC_X)


def append(ws, values):
    last, r = ws.max_row, ws.max_row + 1
    for c in range(1, ws.max_column + 1):
        ws.cell(r, c)._style = copy.copy(ws.cell(last, c)._style)
        ws.cell(r, c).value = values[c - 1] if c <= len(values) else None
    ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(ws.max_column)}{ws.max_row}"


for n in NEW:
    append(wb["Register"], [n["id"], n["dev"], n["platform"], n["status"], n["effort"], n["bpd"], SOW, n["guide"], n["design"], n["earlier"], n["replaces"]])
    for st in STAGES:
        append(wb["Tracker"], [n["id"], n["dev"], st, n["slot"], "Not started", "", "", "Not agreed yet" if st == STAGES[0] else ""])
    append(wb["Earlier IDs"], [n["id"], "New proposal", n["note"].split(" – ")[1]])
c = wb["Superseded docs"].cell(2, 2)
c.value = f"{c.value}; not SC-I07 and SC-I08, which are new and current"
wb.save(OUT_X)
print(OUT); print(OUT_X)
