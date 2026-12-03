# -*- coding: utf-8 -*-
"""Replace the client name in a finished .docx with a neutral alias ("Utility Client").

Name only: 'Newport News Waterworks' and 'NNWW' become 'Utility Client'; systems, jurisdictions, codes
and place names are left as they are. Works on body, tables, headers, footers and document properties;
text split across runs is joined into the paragraph's first run when needed.
"""
import re
from docx import Document

ALIAS = "Utility Client"
RX = re.compile(r"Newport News Waterworks(?: \(NNWW\))?|\bZNNWW|\bNNWW_|\bNNWW-(?=[A-Z0-9])|\bNNWW\b")
PREFIX = "UC_"  # technical prefixes: NNWW_ContractAccount -> UC_ContractAccount


def _sub(t):
    return RX.sub(lambda m: {"NNWW_": PREFIX, "NNWW-": "UC-", "ZNNWW": "ZUC"}.get(m.group(0), ALIAS), t)


def _fix_par(p):
    if not RX.search(p.text):
        return
    for r in p.runs:  # most occurrences sit inside one run: keep formatting
        if RX.search(r.text):
            r.text = _sub(r.text)
    if RX.search(p.text):  # split across runs: collapse into the first run
        t = _sub(p.text)
        p.runs[0].text = t
        for r in p.runs[1:]:
            r.text = ""


def _walk(container):
    for p in container.paragraphs:
        _fix_par(p)
    for t in container.tables:
        for row in t.rows:
            for c in row.cells:
                _walk(c)


def alias_docx(path):
    d = Document(path)
    _walk(d)
    for s in d.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            if part is not None:
                _walk(part)
    cp = d.core_properties
    for k in ("title", "subject", "keywords", "comments"):
        v = getattr(cp, k)
        if v and RX.search(v):
            setattr(cp, k, _sub(v))
    d.save(path)
    left = sum(len(RX.findall(p.text)) for p in d.paragraphs) + sum(len(RX.findall(c.text)) for t in d.tables for r in t.rows for c in r.cells)
    return left
