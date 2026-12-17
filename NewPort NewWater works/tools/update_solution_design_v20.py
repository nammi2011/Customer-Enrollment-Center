# -*- coding: utf-8 -*-
"""Solution Design v2.0 (final for approval) = v1.5 + new section 5.12 with the final BPD set of BPD Catalogue v2.0
(9 BPDs, new BPD-09 Agent Desktop, Channels and Contact Center with CTI). BPD data is read from the catalogue builder.
Usage: python tools/update_solution_design_v15.py && python tools/update_solution_design_v20.py
"""
import copy
import os
import docx
from docx.oxml.ns import qn
from docx.shared import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
NAME = "NNWW_SCv2_Solution_Design_Processes_Developments_Integration_v{}.docx"
SRC, OUT = os.path.join(DIR, NAME.format("1.5")), os.path.join(DIR, NAME.format("2.0"))
ns = {"__file__": os.path.join(HERE, "build_nnww_scv2_bpd_catalogue_v20.py")}
exec(open(ns["__file__"], encoding="utf8").read().split("def keep_rows")[0], ns)
BPDS, DETAIL = ns["BPDS"], ns["DETAIL"]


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


def table_after(heading):
    seen = False
    tabs = {t._tbl: t for t in d.tables}
    for el in d.element.body.iterchildren():
        if el.tag.endswith("}p") and "".join(x.text or "" for x in el.iter() if x.tag.endswith("}t")) == heading:
            seen = True
        elif seen and el in tabs:
            return tabs[el]
    raise KeyError(heading)


def clone_para(src, before, text, bold_lead=None):
    el = copy.deepcopy(src._p)
    before._p.addprevious(el)
    q = next(x for x in d.paragraphs if x._p is el)
    for r in q.runs[1:]:
        r._r.getparent().remove(r._r)
    q.runs[0].text = text
    q.runs[0].bold = None
    if bold_lead:
        q.runs[0].text = " " + text
        lead = copy.deepcopy(q.runs[0]._r)
        q.runs[0]._r.addprevious(lead)
        q.runs[0].text = bold_lead
        q.runs[0].bold = True
    return q


d = docx.Document(SRC)
info = {r.cells[0].text: r for r in d.tables[0].rows}
set_cell(info["Version / date"].cells[1], "v2.0 – 17 December 2026 – final for approval")
add_row(d.tables[0], ["Change in v2.0",
                      "New §5.12: the final BPD set of BPD Catalogue v2.0 – 9 BPDs with what each covers, its processes and approver. "
                      "New BPD-09 Agent Desktop, Channels and Contact Center holds the contact processes 1.1–1.7, 11.1, 11.2, the proposals "
                      "1.8 and 1.9, and the business design of the CTI integration (D8). No change to developments or integration."],
        after=info["Version / date"])
comp = info["Companion documents"].cells[1]
set_cell(comp, comp.text.rstrip(". ") + "; NNWW SCv2 BPD Catalogue v2.0")
ex = {r.cells[0].text: r for r in table_after("1. Executive Summary").rows}
c = ex["Service Cloud V2 business processes"].cells[1]
set_cell(c, c.text.rstrip(". ") + ". They are designed and approved in 9 BPDs (§5.12).")

nxt = next(p for p in d.paragraphs if p.text.startswith("6. Required Developments"))
h_src = next(p for p in d.paragraphs if p.text.startswith("5.11 "))
body_src = next(p for p in d.paragraphs if p.text.startswith("The catalogue is built from"))
h = clone_para(h_src, nxt, "5.12 Business Process Designs (BPD-01 … BPD-09)")
clone_para(body_src, nxt, "The 59 processes are designed and approved in 9 BPDs, one per approving owner (BPD Catalogue v2.0). Each BPD "
                          "lists its use cases, SCv2 scope items, S/4HANA and integration items, and its CTI touchpoint.")
tmpl = table_after("8.4 SCv2 ↔ other systems")
el = copy.deepcopy(tmpl._tbl)
nxt._p.addprevious(el)
t = next(x for x in d.tables if x._tbl is el)
for r in list(t.rows)[2:]:
    r._tr.getparent().remove(r._tr)
for cell, v in zip(t.rows[0].cells, ["BPD", "What it covers", "Processes", "Approver / wave"]):
    set_cell(cell, v)
rows = [[b[0] + " " + b[1], DETAIL[b[0]]["covers"], b[6], f"{b[3]}" + (f" + {b[4]}" if b[4] != "—" else "") + f"; wave {b[5]}"] for b in BPDS]
for cell, v in zip(t.rows[1].cells, rows[0]):
    set_cell(cell, v)
for r in rows[1:]:
    add_row(t, r)
WID = [Inches(1.5), Inches(3.3), Inches(1.0), Inches(1.2)]
for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), WID):
    g.set(qn("w:w"), str(int(w.twips)))
for r in t.rows:
    for c, w in zip(r.cells, WID):
        c.width = w
clone_para(body_src, nxt, "Agent desktop and front-office work have their own BPD-09. It was split from BPD-03 because how agents talk to "
                          "customers (channels, CTI, identification, contact reporting) is a different design from how follow-up work is "
                          "managed (cases), and it needs the telephony team and the Zoom vendor.", "BPD-09.")
clone_para(body_src, nxt, "BPD-09 covers the business side: identification by caller number, IVR call data, verification, transfers, callbacks, "
                          "wrap-up and contact reasons, recording link and the procedure when the widget is down. The adapter and its "
                          "configuration are in the D8 design and the CTI configuration guide.", "CTI in the BPDs.")

for s in d.sections:
    for p in s.footer.paragraphs:
        for r in p.runs:
            r.text = r.text.replace("v1.5", "v2.0")
d.save(OUT)
print(OUT)
