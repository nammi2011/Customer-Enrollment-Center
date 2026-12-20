# -*- coding: utf-8 -*-
"""Redraw the flow figures of the newest AMI BPD drafts from their own step tables ('Process Flow Steps').

The old figures were pictures that still named the SEW portal. The new ones use the same drawing as the SCv2 BPDs
(nnww_signavio_bpmn.flow_bands_png): one lane per role or system of the table, bands of four steps. The step
tables are not changed. The script can be run again; it replaces its own pictures.

Usage: python tools/refresh_ami_bpd_flow_diagrams.py
"""
import os, re, sys, glob, copy, tempfile
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docx
from docx.shared import Inches
from docx.table import Table
from docx.text.paragraph import Paragraph
import nnww_signavio_bpmn as B

DIR = os.path.join(os.path.dirname(HERE), "Solution Design", "AMi Solution", "AMI Delivery", "BPD Drafts")
HUMAN = ("NNWW user", "Customer", "Technician", "Field")
NOTE = " Flow figures redrawn from the step tables of this document (lanes are the roles and systems of the table); they no longer show the SEW portal."
tmp = tempfile.mkdtemp(prefix="amiflow_")
best = {}
for f in glob.glob(os.path.join(DIR, "AMI-BPD-0*.docx")):
    m = re.search(r"(AMI-BPD-\d\d) .* v(\d+)\.(\d+)\.docx$", f)
    v = (int(m.group(2)), int(m.group(3)))
    if m.group(1) not in best or v > best[m.group(1)][0]:
        best[m.group(1)] = (v, f)
for bpd, (v, path) in sorted(best.items()):
    d = docx.Document(path)
    els = list(d.element.body.iterchildren())
    h2, n, bands = None, 0, 0
    for i, el in enumerate(els):
        if not el.tag.endswith("}p"):
            continue
        p = Paragraph(el, d)
        if p.style.name.startswith("Heading 2"):
            h2 = p.text.strip()
        if p.text.strip() != "Process Flow Diagram":
            continue
        pics, j = [], i + 1
        while els[j].tag.endswith("}p") and els[j].xpath(".//w:drawing") and not Paragraph(els[j], d).text.strip():
            pics.append(els[j]); j += 1
        tbl = next(e for e in els[j:] if e.tag.endswith("}tbl"))
        steps = []
        for r in Table(tbl, d).rows[1:]:
            no, text, _, role = [c.text.strip() for c in r.cells[:4]]
            human = role.startswith(HUMAN)
            steps.append(dict(no=no, step=text, role=re.sub(r"\s*\(.*$", "", role) if human else "System", system="" if human else role, notes=""))
        proc = dict(id=h2.split()[0], name=h2.split(" ", 1)[1], steps=steps)
        files = B.flow_bands_png(proc, os.path.join(tmp, f"{bpd}_{proc['id'].replace('.', '_')}"))
        assert pics, (path, h2)
        first = Paragraph(pics[0], d)
        for extra in pics[1:]:
            extra.getparent().remove(extra)
        for r in first.runs:
            r._r.getparent().remove(r._r)
        first.paragraph_format.keep_with_next = len(files) == 1
        first.add_run().add_picture(files[0], width=Inches(7.0))
        prev = first
        for f in files[1:]:
            el2 = copy.deepcopy(first._p)
            prev._p.addnext(el2)
            q = Paragraph(el2, first._parent)
            for r in q.runs:
                r._r.getparent().remove(r._r)
            q.paragraph_format.keep_with_next = f == files[-1]      # the last band stays with the caption
            q.add_run().add_picture(f, width=Inches(7.0))
            prev = q
        n += 1; bands += len(files)
    for t in d.tables:                                 # change history: the row of this version says what happened
        for r in t.rows:
            if r.cells[0].text.strip() == f"{v[0]}.{v[1]}" and NOTE.strip() not in r.cells[-1].text and len(r.cells) >= 3:
                c = next((c for c in r.cells[::-1] if len(c.text) > 40), None)
                if c is not None:
                    c.paragraphs[-1].add_run(NOTE)
                break
    d.save(path)
    print(os.path.basename(path), "flows", n, "pictures", bands)
