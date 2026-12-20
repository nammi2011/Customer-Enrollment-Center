# -*- coding: utf-8 -*-
"""Redraw the flow pictures that insert_bpd_flow_diagrams.py put into the newest BPD versions (same places, same
size), for example after a change of the drawing style. The BPD text is not changed.

Usage: python tools/refresh_bpd_flow_diagrams.py
"""
import os, re, sys, tempfile
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docx
import docx.document
_SAVE = docx.document.Document.save        # the Signavio data module switches on an ID rewrite at every save; BPD text must stay as it is
import nnww_signavio_bpmn as B

A = B.architecture()
docx.document.Document.save = _SAVE
PROC = {(g["bpd"], p["id"]): p for g in A for a in g["areas"] for p in a["procs"]}
tmp = tempfile.mkdtemp(prefix="bpdflow_")
EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
for bpd, (path, _) in B.latest_bpds().items():
    d = docx.Document(path)
    ps = d.paragraphs
    h2, n = None, 0
    for i, p in enumerate(ps):
        if p.style.name == "Heading 2":
            h2 = p.text.strip()
        if not p.text.startswith("Process flow of the SAP Signavio model"):
            continue
        pid = re.match(r"^([A-Z]?\d+(?:\.\d+)+)\s", h2).group(1)
        files = B.flow_bands_png(PROC[(bpd, pid)], os.path.join(tmp, f"{bpd}_{pid.replace('.', '_')}"))
        pics = []
        j = i + 1
        while j < len(ps) and not ps[j].text.strip() and ps[j]._p.xpath(".//w:drawing"):
            pics.append(ps[j]); j += 1
        assert len(pics) == len(files), (path, pid, len(pics), len(files))
        for q, f in zip(pics, files):
            rid = q._p.xpath(".//a:blip")[0].get(EMBED)
            d.part.related_parts[rid]._blob = open(f, "rb").read()
            n += 1
    d.save(path)
    print(os.path.basename(path), "pictures redrawn", n)
