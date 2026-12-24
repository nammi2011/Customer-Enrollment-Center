# -*- coding: utf-8 -*-
"""Utility Client SCv2 New Services demo script (builder e-mail to customer move-in, tenant my1000733).
Content: Solution Design/Service Cloud/New Service/Demo/source/demo_script.json; screenshots: Demo/evidence.
Usage: python -P tools/build_uc_scv2_new_services_demo_script.py   (run with PYTHONPATH=tools)
"""
import json, os, re, sys
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches, RGBColor
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEMO = os.path.join(ROOT, "Solution Design", "Service Cloud", "New Service", "Demo")
SRC = os.path.join(DEMO, "source", "demo_script.json")
EVD = os.path.join(DEMO, "evidence")
FORBID = re.compile(r"nnww|newport|waterworks|miportal|cityworks|sentryx|clevest|hrsd|jcsa", re.I)
BOX = {"talk": ("E8F3EC", "Talk track"), "tip": ("EEF6F0", "Tip"), "warn": ("FDF1E3", "Watch out"),
       "fallback": ("FCE8E6", "If it goes wrong")}
PAGE_W = 7.0


def keep_rows(t):
    for r in t.rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def box(D, kind, title, lines):
    fill, default = BOX.get(kind, BOX["tip"])
    t = D.doc.add_table(rows=1, cols=1); t.style = "Table Grid"; t.autofit = False
    c = t.rows[0].cells[0]; c.width = Inches(PAGE_W); D.shade(c, fill)
    p = c.paragraphs[0]; r = p.add_run(title or default); r.bold = True; r.font.size = Pt(9)
    p.paragraph_format.keep_with_next = True
    for ln in lines:
        q = c.add_paragraph(); q.add_run(ln).font.size = Pt(9); q.paragraph_format.space_after = Pt(1)
    keep_rows(t)
    D.doc.add_paragraph().paragraph_format.space_after = Pt(2)


def main():
    spec = json.load(open(SRC, encoding="utf-8"))
    hits = FORBID.findall(json.dumps(spec, ensure_ascii=False))
    if hits:
        sys.exit(f"forbidden names in spec: {sorted(set(hits))}")
    ver, date = spec["version"], spec["date"]
    D = BrandedDoc(f"Utility Client  |  {spec['title']}", f"{spec['doc_id']} v{ver}  |  {date}  |  {spec.get('audience', 'Internal')}")
    D.title(spec["title"], spec["subtitle"], f"Version {ver}  |  {date}  |  Audience: {spec.get('audience', 'Internal')}")
    D.table(["Version", "Date", "Author", "Change"], spec["history"], [0.8, 1.4, 1.6, 3.2], size=8.5)
    shots = 0
    for b in spec["blocks"]:
        t = b["t"]
        if t == "h1":
            D.page_break(); D.h(b["text"], 1)
        elif t in ("h2", "h3"):
            D.h(b["text"], 2 if t == "h2" else 3).paragraph_format.keep_with_next = True
        elif t == "p":
            D.body(b["text"])
        elif t == "bullets":
            for it in b["items"]:
                D.bullet(it)
        elif t == "table":
            w = b.get("widths") or [PAGE_W / len(b["headers"])] * len(b["headers"])
            k = PAGE_W / sum(w); w = [x * k for x in w]
            tb = D.table(b["headers"], b["rows"], w, size=b.get("size", 8))
            keep_rows(tb)
        elif t == "box":
            box(D, b.get("kind", "tip"), b.get("title"), b.get("lines", []))
        elif t == "shot":
            path = os.path.join(EVD, b["file"])
            if not os.path.exists(path):
                sys.exit(f"missing screenshot {b['file']}")
            shots += 1
            D.figure(path, f"Figure {shots}: {b['caption']}", width=min(float(b.get("width", 6.0)), PAGE_W))
            D.doc.paragraphs[-2].paragraph_format.keep_with_next = True
        else:
            sys.exit(f"unknown block {t}")
    out = os.path.join(DEMO, f"Utility_Client_SCv2_New_Services_Demo_Script_v{ver}.docx")
    cp = D.doc.core_properties
    cp.author = cp.last_modified_by = "SCv2 project team"; cp.title = spec["title"]
    D.save(out)
    print(out, "| blocks", len(spec["blocks"]), "| figures", shots)


if __name__ == "__main__":
    main()
