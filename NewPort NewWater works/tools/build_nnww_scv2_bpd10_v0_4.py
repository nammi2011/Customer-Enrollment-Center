# -*- coding: utf-8 -*-
"""NNWW - BPD-10 New Services and Development Requests, v0.4 (aligned with the End-to-End Solution Design v1.0).

Same Nammiai BPD template, layout and section order as v0.1-v0.3 (Draft helpers of build_nnww_scv2_bpd_drafts.py).
Content: Solution Design/Service Cloud/New Service/source/bpd10/*.json (block lists, read in file-name order).
Kept from v0.3 unchanged: the Document Control rows 0.1-0.3 and the Terminology rows (updated / added by 04_controls_impacts.json).
Flow pictures: drawn from the v0.4 step tables with nnww_signavio_bpmn.flow_bands_png (same style as Signavio package v1.4).
Output: Solution Design/Service Cloud/New Service/BPD 10 New Services and Development Requests v0.4.docx
        (not BPD Drafts: the Signavio generator reads the newest BPD there; move it after approval).
Usage: python -E -P tools/build_nnww_scv2_bpd10_v0_4.py
"""
import os, sys, json, glob, re, copy, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
ROOT = os.path.dirname(HERE)
NSV = os.path.join(ROOT, "Solution Design", "Service Cloud", "New Service")
SRC = os.path.join(NSV, "source", "bpd10")
V03 = os.path.join(ROOT, "Solution Design", "Service Cloud", "BPD Drafts", "BPD 10 New Services and Development Requests v0.3.docx")

_src = open(os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py"), encoding="utf-8").read()
G = {"__file__": os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py"), "__name__": "bpd_drafts_bpd10_v04"}
exec(compile(_src[:_src.index("files = []")], "build_nnww_scv2_bpd_drafts", "exec"), G)


def set_par_text(p, text, italic=False):
    """Copy of the Draft helper without the ID realignment: v0.4 IDs come from the solution design as written."""
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)
    for r in p.runs:
        r.italic = italic


G["set_par_text"] = set_par_text
Draft, set_cell, replace_in_par = G["Draft"], G["set_cell"], G["replace_in_par"]

import docx
import docx.document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
from docx.table import Table

_SAVE = docx.document.Document.save          # nnww_signavio_bpmn switches on an ID rewrite at save; this BPD must stay as written
import nnww_signavio_bpmn as B
docx.document.Document.save = _SAVE

PARTS = [json.load(open(f, encoding="utf-8")) for f in sorted(glob.glob(os.path.join(SRC, "*.json")))]
META = PARTS[0]["meta"]
TERMS_SET = {}
FLOWS = None
for part in PARTS:
    TERMS_SET.update(part.get("terms_set", {}))
    if "procs" in part:
        FLOWS = part


def v03_tables():
    d = docx.Document(V03)
    hist = terms = None
    for t in d.tables:
        head = [c.text.strip() for c in t.rows[0].cells]
        if head[:2] == ["Version", "Description of Change"]:
            hist = [[c.text for c in r.cells] for r in t.rows[1:] if r.cells[0].text.strip() in ("0.1", "0.2", "0.3")]
        elif head[0].startswith("Term or Acronym"):
            terms = [[c.text for c in r.cells] for r in t.rows[1:]]
    assert hist and len(hist) == 3 and terms, "v0.3 tables not found"
    return hist, terms


def lane_steps(steps):
    out = []
    for st in steps:
        role, sysn = B._lane_fields(dict(st, system=st.get("system", "").replace("->", "→")))
        if role in ("", "-", "—") and out:      # continuation row stays in the lane of the step before
            role, sysn = out[-1]["role"], out[-1]["system"]
        out.append(dict(st, role=role, system=sysn))
    return out


def set_widths(table, inches):
    """Column widths in inches (same total as the template proto): grid and every cell."""
    qn = G["qn"]
    tw = [str(int(round(w * 1440))) for w in inches]
    grid = table._tbl.find(qn("w:tblGrid"))
    for gc, w in zip(grid.findall(qn("w:gridCol")), tw):
        gc.set(qn("w:w"), w)
    for tr in table._tbl.findall(qn("w:tr")):
        for tc, w in zip(tr.findall(qn("w:tc")), tw):
            tcw = tc.find(qn("w:tcPr")).find(qn("w:tcW"))
            if tcw is not None:
                tcw.set(qn("w:w"), w)
                tcw.set(qn("w:type"), "dxa")


def render(dr, blocks, ctx):
    for b in blocks:
        t = b["t"]
        if t in ("h1", "h2", "h3"):
            dr.h(b["text"], int(t[1]))
        elif t == "p":
            dr.p(b["text"], italic=b.get("italic", False))
        elif t == "bullets":
            for x in b["items"]:
                dr.bullet(x)
        elif t == "table":
            dr.table(b["proto"], [tuple(r) for r in b["rows"]], header=b.get("header"))
            if b.get("widths"):
                set_widths(dr.doc.tables[-1], b["widths"])
        elif t == "responsible":
            dr.table("resp", [tuple(r) for r in META["responsible"]])
        elif t == "history":
            dr.table("ctrl", [tuple(r) for r in ctx["hist"]] + [tuple(r) for r in META["history"]])
        elif t == "terms":
            dr.table("term", ctx["terms"])
        elif t == "flows":
            render_flows(dr, ctx)
        else:
            raise ValueError(t)


def render_flows(dr, ctx):
    doc = dr.doc
    for p in FLOWS["procs"]:
        dr.h(f"{p['id']} {p['name']}", 2)
        for s in p.get("stories", []):
            dr.p(s)
        dr.h("Process Flow Diagram", 3)
        cap = dr.p(f"{FLOWS['diagram_text']}", italic=True)
        files = B.flow_bands_png(dict(id=p["id"], name=p["name"], steps=lane_steps(p["steps"])),
                                 os.path.join(ctx["tmp"], "bpd10_" + p["id"].replace(".", "_")))
        anchor = cap
        for f in files:
            el = copy.deepcopy(anchor._p)
            anchor._p.addnext(el)
            pic = Paragraph(el, anchor._parent)
            for r in pic.runs:
                r._r.getparent().remove(r._r)
            pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pic.paragraph_format.space_after = 0
            pic.paragraph_format.keep_with_next = False
            pic.add_run().add_picture(f, width=Inches(7.0))
            anchor = pic
        ctx["pictures"] += len(files)
        dr.h("Process Flow Steps", 3)
        rows = []
        for s in p["steps"]:
            extra = "; ".join(x for x in (s.get("system", ""), s.get("notes", "")) if x)
            rows.append((s["no"], s["step"] + (f"\n[{extra}]" if extra else ""), s.get("object") or "N/A", s.get("role", "")))
        dr.table("flow", rows)
        ctx["steps"] += len(rows)
        if p.get("notes"):
            dr.h(f"Approvals, alerts, apps, exceptions and tests ({p['id']})", 3)
            dr.table("code", [tuple(r) for r in p["notes"]], header=["Topic", "Design"])
        tr = p.get("traceability")
        if tr:
            dr.h("As-is to To-be Traceability (NSI Visio Flows)", 3)
            dr.p(tr["intro"])
            for x in tr["items"]:
                dr.bullet(x)


def main():
    hist, terms = v03_tables()
    tdict = {r[0]: r[1] for r in terms}
    for k, v in TERMS_SET.items():
        if v is None:
            tdict.pop(k, None)
        else:
            tdict[k] = v
    terms = sorted(tdict.items(), key=lambda kv: kv[0].lower())
    ctx = dict(hist=hist, terms=terms, tmp=tempfile.mkdtemp(prefix="bpd10v04_"), pictures=0, steps=0)

    dr = Draft()
    doc = dr.doc
    BID, TITLE = META["bid"], META["title"]
    cover = {"[Insert Client Name]": "Newport News Waterworks", "[Insert Project Description]": "SAP S/4HANA Utilities and SAP Service Cloud V2 Implementation",
             "[Insert Project Code Name (if applicable)]": "CRM 7.0 Replacement – RFP #26-2778-1108",
             "[BPML Process ID]  –  [Business Process Name]": f"{BID}  –  {TITLE}", "[Functional Area, e.g. Billing]": META["functional_area"]}
    for par in doc.paragraphs[:12]:
        for k, v in cover.items():
            replace_in_par(par, k, v)
    for r, v in zip(doc.tables[0].rows, [META["file"], META["created"], META["saved"], META["author"]]):
        set_cell(r.cells[1], v)
    for par in doc.sections[0].header.paragraphs:
        replace_in_par(par, "[Insert Document Title]", f"{BID} {TITLE}")
    doc.core_properties.title = f"BPD {BID} {TITLE}"
    doc.core_properties.author = "Nammiai"

    for part in PARTS:
        render(dr, part["blocks"], ctx)

    n_ver = 0
    qn = G["qn"]
    parts = [doc.element.body] + [hf._element for s in doc.sections for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer)]
    for part in parts:
        for t in part.iter(qn("w:t")):
            if t.text and "Version 0.1" in t.text:
                t.text = t.text.replace("Version 0.1", f"Version {META['version']}")
                n_ver += 1
    st_el = doc.settings.element
    if st_el.find(qn("w:updateFields")) is None:
        uf = G["OxmlElement"]("w:updateFields")
        uf.set(qn("w:val"), "true")
        st_el.append(uf)
    path = os.path.join(NSV, META["file"] + ".docx")
    doc.save(path)
    print(path, "| procs", len(FLOWS["procs"]), "| step rows", ctx["steps"], "| pictures", ctx["pictures"], "| terms", len(terms), "| version labels", n_ver)
    return path


if __name__ == "__main__":
    main()
