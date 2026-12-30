# -*- coding: utf-8 -*-
"""Client-neutral copy of the BPD Workshop Pack: applies per-unit rewrites to a copy of the source docx, keeping styles.

Source: Latest Docs/NNWW_SCv2_BPD_Workshop_Pack_12292026.docx (left unchanged).
Rewrites: Latest Docs/source/generic_workshop_pack/*.json ({unit id: new text}); unit ids from generic_pack_units.units().
Usage (repo root): PYTHONPATH=tools python -P tools/build_generic_workshop_pack.py
"""
import glob
import json
import os
import re
import sys

import docx

from generic_pack_units import units

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LD = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC = os.path.join(LD, "NNWW_SCv2_BPD_Workshop_Pack_12292026.docx")
RW = os.path.join(LD, "source", "generic_workshop_pack")
OUT = os.path.join(LD, "Utility_Client_SCv2_BPD_Workshop_Pack_Template_v1.0.docx")
LEAK = re.compile(r"NNWW|Newport|Waterworks|MiPortal|MiComm|MiAdmin|MiAgent|MiCustomer|Avertra|Zoom|HRSD|JCSA|York County|Hampton|"
                  r"Clevest|Sentryx|\bSEW\b|Datamatx|Etrax|InvoiceCloud|PromisePay|MUNIS|Laserfiche|Mueller|Virginia|26-2778|\bRFP\b", re.I)


def set_text(p, new):
    runs = p.runs
    if not runs:
        p.add_run(new)
        return
    r0 = runs[0]
    if r0.bold and r0.text.strip() and new.startswith(r0.text) and len(runs) > 1:
        runs[1].text = new[len(r0.text):]
        for r in runs[2:]:
            r.text = ""
        return
    r0.text = new
    for r in runs[1:]:
        r.text = ""


def main():
    rw = {}
    for f in sorted(glob.glob(os.path.join(RW, "*.json"))):
        rw.update(json.load(open(f, encoding="utf-8")))
    # Cityworks stays by name (user decision 29 Dec 2026: most utilities use the same product name)
    for k, v in rw.items():
        v = re.sub(r"\bWMIS \((?:work and asset management(?: system)?|work and asset management system \(WMIS\))\)", "Cityworks", v)
        v = re.sub(r"\b(?:the )?WMIS\b", "Cityworks", v)
        rw[k] = v.replace("Cityworks (work and asset management system)", "Cityworks")
    d = docx.Document(SRC)
    done = 0
    for uid, p, _ in units(d):
        if uid in rw:
            if p.text != rw[uid]:
                set_text(p, rw[uid])
            done += 1
    for s in d.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            for p in part.paragraphs:
                if "Newport News Waterworks" in p.text or "NNWW" in p.text:
                    set_text(p, p.text.replace("Newport News Waterworks", "Utility Client").replace("NNWW", "Utility Client"))
                if re.search(r"v3\.1\s+\|\s+28 December 2026", p.text):
                    for r in p.runs:                       # touch text runs only: setting .text wipes field codes (PAGE)
                        if "v3.1" in r.text or "28 December 2026" in r.text:
                            r.text = r.text.replace("v3.1", "Template v1.0").replace("28 December 2026", "29 December 2026")
    cp = d.core_properties
    cp.title = "SAP Service Cloud V2 - BPD Workshop Pack (client template)"
    cp.subject, cp.keywords, cp.comments = "", "", ""
    if cp.author and LEAK.search(cp.author):
        cp.author = ""
    d.save(OUT)
    d2 = docx.Document(OUT)
    txt = [p.text for _, p, _ in units(d2)] + [p.text for s in d2.sections for p in s.header.paragraphs + s.footer.paragraphs]
    hits = sorted({m.group(0) for t in txt for m in LEAK.finditer(t)})
    print(OUT, "| rewrites", len(rw), "applied", done, "| leaks", hits or "none")
    missing = [k for k in rw if not k.startswith(("p", "t"))]
    if missing:
        sys.exit(f"bad ids {missing[:5]}")


if __name__ == "__main__":
    main()
