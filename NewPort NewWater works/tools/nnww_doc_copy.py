# -*- coding: utf-8 -*-
"""Copy sections of an existing project .docx into a BrandedDoc, renumbering headings.

copy_section(D, path, h1, prefix, level=2, only=None, skip=(), fig_note=None)
  h1      : start of the source Heading 1 text (e.g. "5. " or "Appendix A")
  prefix  : number of the target section that receives the content (e.g. "5"); source H2 become
            "<prefix>.n <title>" at `level`, source H3 become bold lead paragraphs
  only    : optional list of source H2 title starts to keep (others skipped)
  intro   : keep text/tables that come before the first H2 (default True)
"""
import os, re, hashlib
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
CACHE = os.path.join(HERE, "_copy_media")
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
_DOCS = {}


def _doc(path):
    if path not in _DOCS:
        _DOCS[path] = docx.Document(path)
    return _DOCS[path]


def _style(p):
    return p.style.name if p.style is not None else ""


def _strip(t):
    return re.sub(r"^(Appendix\s+[A-Z0-9]+\s*[-–]\s*|\d+(\.\d+)*\.?\s+)", "", t).strip()


def _pics(d, p):
    out = []
    for b in p._p.iter(NS_A):
        part = d.part.related_parts.get(b.get(NS_R))
        if part is None:
            continue
        ext = os.path.splitext(part.partname)[1].lower()
        if ext in (".png", ".jpg", ".jpeg"):
            os.makedirs(CACHE, exist_ok=True)
            f = os.path.join(CACHE, hashlib.md5(part.blob).hexdigest()[:16] + ext)
            if not os.path.exists(f):
                open(f, "wb").write(part.blob)
            out.append(f)
    return out


def table_rows(t):
    rows = [[c.text.strip() for c in r.cells] for r in t.rows]
    out = []
    for r in rows:  # merged cells repeat their text: keep the row as is, drop empty rows
        if any(r):
            out.append(r)
    return out


def emit_table(D, t, size=None, widths=None):
    rows = table_rows(t)
    if not rows:
        return
    n = max(len(r) for r in rows)
    rows = [r + [""] * (n - len(r)) for r in rows]
    if n == 1:
        for r in rows:
            D.body(r[0])
        return
    w = widths or auto_widths(rows)
    D.table(rows[0], rows[1:], w, size=size or (7.4 if n <= 4 else 6.8 if n <= 6 else 6.2))


def auto_widths(rows, total=7.0, floor=0.45):
    """Column widths in proportion to the square root of each column's average text length."""
    n = max(len(r) for r in rows)
    avg = [max(3.0, sum(len(r[i]) for r in rows if i < len(r)) / len(rows)) ** 0.5 for i in range(n)]
    w = [max(floor, total * a / sum(avg)) for a in avg]
    k = total / sum(w)
    return [round(x * k, 2) for x in w]


def find_table(path, header_start):
    """First table whose first header cell starts with header_start -> rows."""
    for t in _doc(path).tables:
        if t.rows and t.rows[0].cells[0].text.strip().startswith(header_start):
            return table_rows(t)
    return None


def copy_section(D, path, h1, prefix, level=2, only=None, skip=(), intro=True, fig_note=None, sub_start=1, drop_figures=False):
    d = _doc(path)
    on, keep, n2, figs, pend_caption = False, intro, sub_start - 1, 0, None
    for el in d.element.body.iterchildren():
        tag = el.tag.split("}")[1]
        if tag == "p":
            p = Paragraph(el, d)
            st, txt = _style(p), p.text.strip()
            if st == "Heading 1":
                if on:
                    break
                on = txt.startswith(h1)
                continue
            if not on:
                continue
            if st == "Heading 2":
                t = _strip(txt)
                keep = (only is None or any(t.startswith(o) for o in only)) and not any(t.startswith(s) for s in skip)
                if keep:
                    n2 += 1
                    D.h(f"{prefix}.{n2} {t}", level)
                continue
            if not keep:
                continue
            if st == "Heading 3":
                D.body(_strip(txt), "▸")
                continue
            pics = [] if drop_figures else _pics(d, p)
            for f in pics:
                figs += 1
                D.figure(f, fig_note or f"Figure – {_strip(txt) or 'illustration'}", width=6.8)
            if not txt or pics:
                continue
            if re.match(r"^Figure\s+\d+\s*[-–]", txt):
                continue
            if st.startswith("List"):
                lead, sep, rest = txt.partition(": ")
                D.bullet(rest, lead + ":") if sep and len(lead) < 40 else D.bullet(txt)
            else:
                D.body(txt)
        elif tag == "tbl" and on and keep:
            emit_table(D, Table(el, d))
    return n2
