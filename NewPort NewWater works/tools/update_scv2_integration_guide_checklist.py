# -*- coding: utf-8 -*-
"""Integration Guide v1.13 -> v1.14 and Service Checklist v1.4 -> v1.5 on the latest BPD details (11 December 2026).

Usage: python update_scv2_integration_guide_checklist.py "<Important_Docs folder>"     (source versions are kept)
"""
import os, sys, copy, collections
import docx, openpyxl
from openpyxl.utils import get_column_letter
from docx.shared import Inches
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import nnww_scv2_integration as IN

DIR = sys.argv[1]
G13 = os.path.join(DIR, "SAP Service Cloud V2 for Utilities - Integration Guide v1.13.docx")
CK = "SC V2 Utilities - Communication Configuration Service Checklist (Meter-to-Cash) v%s.xlsx"
REPO_CK13 = os.path.join(os.path.dirname(HERE), "Comunication Configuration", CK % "1.3")

# ---------------------------------------------------------------- checklist v1.5
wb = openpyxl.load_workbook(os.path.join(DIR, CK % "1.4"))
old = openpyxl.load_workbook(REPO_CK13)
ws, ws3 = wb["Service Checklist"], old["Service Checklist"]
n_img = {w.title: len(w._images) for w in wb}
HEAD = ["What the service is used for (agent screen and business use)", "Configuration steps (SC V2 → Integration Suite → S/4HANA)", "BPD", "Scope (BPD decisions)", "Read / write", "Control"]


def style(dst, src):
    for a in ("font", "fill", "border", "alignment"):
        setattr(dst, a, copy.copy(getattr(src, a)))


SVC = []
for r in range(1, ws.max_row + 1):
    if r == 1:
        vals = HEAD
    else:
        assert ws.cell(r, 3).value == ws3.cell(r, 3).value, r
        scope = IN.service_scope(ws.cell(r, 2).value or "", ws.cell(r, 3).value or "", ws.cell(r, 10).value or "")
        vals = [ws3.cell(r, 18).value, ws3.cell(r, 19).value, *scope]
        SVC.append([ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 3).value, *scope])
    for i, v in enumerate(vals):
        c = ws.cell(r, 18 + i, v); style(c, ws.cell(r, 3))
for i, w in enumerate((60, 70, 10, 34, 12, 40)):
    ws.column_dimensions[get_column_letter(18 + i)].width = w
ws.auto_filter.ref = f"A1:W{ws.max_row}"

s3, s5 = old["Setup Steps"], wb.create_sheet("Setup Steps", 2)
for row in s3.iter_rows():
    for c in row:
        n = s5.cell(c.row, c.column, c.value)
        if c.has_style:
            style(n, c)
for k, v in s3.column_dimensions.items():
    s5.column_dimensions[k].width = v.width
s5.freeze_panes = s3.freeze_panes

dec = wb.create_sheet("Open Decisions")
for r, row in enumerate([["ID", "Decision", "Owner", "Needed", "Outcome"]] + [[*d, ""] for d in IN.DECISIONS], 1):
    for c, v in enumerate(row, 1):
        style(dec.cell(r, c, v), ws.cell(min(r, 2), 3))
for k, w in zip("ABCDE", (9, 80, 22, 26, 40)):
    dec.column_dimensions[k].width = w
rm = wb["Read Me"]
for row in rm.iter_rows():
    if row[0].value == "Version":
        row[1].value = ("1.5 · 2026-12-11 (Service Checklist: use, configuration steps, BPD, scope, read / write and control per service; "
                        "Setup Steps sheet taken over from v1.3; Open Decisions sheet). " + str(row[1].value))
p5 = os.path.join(DIR, CK % "1.5")
wb.save(p5)
chk = openpyxl.load_workbook(p5)
assert all(len(chk[t]._images) == n for t, n in n_img.items()), "images lost"
print(p5, len(SVC), "services; images", sum(n_img.values()))

# ---------------------------------------------------------------- guide v1.14
d = docx.Document(G13)
stat = collections.Counter()


def set_text(p, new):
    """Replace the paragraph text and keep the format of its first run."""
    p.runs[0].text = new
    for r in p.runs[1:]:
        r.text = ""


def para(a, b):
    hit = [p for p in d.paragraphs if a in p.text]
    assert len(hit) == 1, (len(hit), a)
    set_text(hit[0], hit[0].text.replace(a, b)); stat["paragraphs"] += 1


def row(first, cells):
    hit = [r for t in d.tables for r in t.rows if r.cells[0].text.strip() == first]
    assert len(hit) == 1, (len(hit), first)
    for i, v in cells.items():
        set_text(hit[0].cells[i].paragraphs[0], v)
        for extra in hit[0].cells[i].paragraphs[1:]:
            extra._p.getparent().remove(extra._p)
    stat["rows"] += 1


para("Version 1.13 · 2026-12-10", "Version 1.14 · 2026-12-11")
para("v1.13: 5.2 shared", "v1.14: aligned with the latest BPD details – 4.12A and 4.13 use the current development list (D4, D5) and no longer assume portal or AMI events, "
     "AMI services are conditional in 5.4.2, new section 5.5 with BPD owner, scope and control per service; companion checklist v1.5. v1.13: 5.2 shared")
for p in d.paragraphs:
    if "(Meter-to-Cash) v1.0.xlsx" in p.text:
        set_text(p, p.text.replace("(Meter-to-Cash) v1.0.xlsx", "(Meter-to-Cash) v1.5.xlsx")); stat["paragraphs"] += 1
row("sap.ssc.caseService.caseCreated.v1 / caseUpdated.v1", {1: "Not at go-live", 2: "No interface in the SvC scope needs it. Letters are produced in S/4HANA (D3) and requested by a custom service, if agreed (D7). "
    "Use these events only if case status on the portal is approved (decision IN-14, BPD-08). Then filter on case type and status in the iFlow, because every update fires the event."})
para("create a case (interface SC-I04, S/4 events → SC V2 cases and interactions)", "create a case (D4: ZBPM, or ZMOV for a failed portal, mass or hydrant move)")
row("AMI leak / high-usage alert sent to the customer", {0: "Instalment plan deactivated by dunning", 1: "S/4HANA → Integration Suite (D4, EV-01)", 2: "Context for the next collections call", 3: "BPD-05"})
row("Field order completed (turn-on, meter exchange)", {0: "Field order completed", 1: "S/4HANA service-order status (standard)", 2: "Not needed as a custom event: the status is on the service order and the case", 3: "BPD-06"})
row("Portal transaction (move request, budget billing sign-up)", {0: "Move date changed outside SC V2", 1: "S/4HANA → Integration Suite (D4, EV-02)", 2: "Agent sees the change made on the portal or in S/4HANA", 3: "BPD-02"})
row("Payment received / payment arrangement broken", {0: "Charge or credit posted; bankruptcy processed", 1: "S/4HANA → Integration Suite (D4, EV-03, EV-04)", 2: "Context for billing and collections calls", 3: "BPD-04 / BPD-05"})
row("Outage or main-break notice for the premise", {0: "Letter produced or failed", 1: "S/4HANA → Integration Suite (D4, EV-08)", 2: "Agent sees whether the letter was sent. Main breaks are ZINC cases, not timeline events", 3: "BPD-08"})
for t in d.tables:
    if t.rows[0].cells[0].text.strip() == "#" and len(t.columns) == 5:
        for r in t.rows[1:]:
            if r.cells[1].text.strip() in ("AMI Ping", "AMI Reconnect", "GET AMI Ping History"):
                set_text(r.cells[2].paragraphs[0], "Conditional"); stat["AMI"] += 1
                c = r.cells[3].paragraphs[0]
                set_text(c, c.text + " Activate only if the S/4HANA programme delivers the AMI services (decision IN-08, BPD-06).")
assert stat["AMI"] == 3, stat

# new section 5.5 before chapter 6
h6 = [p for p in d.paragraphs if p.text.startswith("6. SAP S/4HANA configuration") and p.style.name.startswith("Heading")]
assert len(h6) == 1, len(h6)
h2 = next(p for p in d.paragraphs if p.text.startswith("5.2 Shared configuration") and p.style.name.startswith("Heading"))
tmpl = next(t for t in d.tables if t.rows[0].cells[0].text == "Candidate event")
anchor = h6[0]


def ins_par(text, like=None):
    p = anchor.insert_paragraph_before(text, style=(like.style if like is not None else None)); return p


def ins_table(head, rows, widths):
    el = copy.deepcopy(tmpl._tbl); anchor._p.addprevious(el)
    t = docx.table.Table(el, d.element.body)
    while len(t.rows) > 2:
        t._tbl.remove(t.rows[-1]._tr)
    body = copy.deepcopy(t.rows[1]._tr); t._tbl.remove(t.rows[1]._tr)
    for i, v in enumerate(head):
        set_text(t.rows[0].cells[i].paragraphs[0], v)
    for row_ in rows:
        t._tbl.append(copy.deepcopy(body))
        for i, v in enumerate(row_):
            set_text(t.rows[-1].cells[i].paragraphs[0], str(v))
    t.autofit = False
    for i, g_ in enumerate(t._tbl.tblGrid.gridCol_lst):
        g_.w = Inches(widths[i])
    for r in t.rows:
        for i, w in enumerate(widths):
            r.cells[i].width = Inches(w)
    ins_par("")


ins_par("5.5 BPD owner, scope and control per service", h2)
ins_par("The owner decides whether a service is activated and signs its test. The complete list is in the companion checklist v1.5, columns T to W.")
g = collections.OrderedDict()
short = lambda c: c.split(" - ")[-1] if " - " in c else ("Master data" if "Master Data" in c else c)
for s in sorted(SVC, key=lambda s: (s[3], str(s[1]))):
    if s[4].startswith("In scope") and s[3].startswith("BPD"):
        g.setdefault((s[3], short(s[1])), []).append(s[2])
ins_table(["BPD", "Communication configuration", "Services in scope", "Count"], [[b, c, "; ".join(v), len(v)] for (b, c), v in g.items()], (0.8, 1.9, 6.4, 0.7))
ins_par("Services that are not simply in scope, or that need a control:")
ins_table(["Service", "BPD", "Scope", "Control"], [[s[2], s[3], s[4], s[6]] for s in SVC if not s[4].startswith("In scope") or s[6] not in ("–", "")], (3.2, 0.8, 2.9, 2.9))
for s in d.sections:
    for p in s.footer.paragraphs:
        for r in p.runs:
            if "v1.13" in r.text:
                r.text = r.text.replace("v1.13", "v1.14"); stat["footer"] += 1
assert stat["footer"], "footer version not found"
p14 = G13.replace("v1.13", "v1.14"); d.save(p14); print(p14, dict(stat))
