# -*- coding: utf-8 -*-
"""Nammiai BPD / CDD template helpers for the NNWW AMI document set (same template mechanics as the SCv2 drafts)."""
import copy
from docx import Document
from docx.shared import Inches
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.table import Table

TPL = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates"
BPD_TEMPLATE = TPL + r"\Nammiai BPD Template v1.0.docx"
CDD_TEMPLATE = TPL + r"\Nammiai CDD Template v1.0.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def set_par_text(p, text, italic=False):
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)
    for r in p.runs:
        r.italic = italic


def set_cell(cell, text):
    paras = cell.paragraphs
    for extra in paras[1:]:
        extra._p.getparent().remove(extra._p)
    lines = str(text).split("\n")
    set_par_text(paras[0], lines[0])
    anchor = paras[0]._p
    for line in lines[1:]:
        np_ = copy.deepcopy(anchor)
        anchor.addnext(np_)
        anchor = np_
        set_par_text(Paragraph(np_, cell._parent), line)


class TemplateDraft:
    PROTO = {}
    TEMPLATE = None
    HEADER_START = {}

    def __init__(self):
        self.doc = Document(self.TEMPLATE)
        body = self.doc.element.body
        els = list(body.iterchildren())
        self.proto = {k: copy.deepcopy(els[i]) for k, i in self.PROTO.items()}
        for i in list(range(13, 31)) + list(range(34, len(els) - 1)):
            body.remove(els[i])
        self.body = body

    def _append(self, el):
        self.body.insert(len(self.body) - 1, el)
        return el

    def h(self, text, level):
        return self.doc.add_paragraph(text, style=f"Heading {level}")

    def p(self, text, key="normal", italic=False):
        el = self._append(copy.deepcopy(self.proto[key]))
        par = Paragraph(el, self.doc._body)
        set_par_text(par, text, italic)
        return par

    def bullet(self, text):
        self.p(text, key="bullet")

    def table(self, key, rows, header=None):
        if key == "code" and header is None and rows and any(str(r[0]).strip().isdigit() for r in rows)                 and all(str(r[0]).strip().isdigit() or str(r[0]).strip() == "Ref" for r in rows):  # numbered steps: label them as steps, not codes
            rows = [(("Step " + str(r[0]).strip()) if str(r[0]).strip().isdigit() else "SAP reference", *r[1:]) for r in rows]
            header = ["Step", "Configuration value / action"]
        tbl = copy.deepcopy(self.proto[key])
        trs = tbl.findall(W + "tr")
        tmpl = trs[1] if len(trs) > 1 else trs[0]
        start = self.HEADER_START.get(key, 1)
        for tr in trs[start:]:
            tbl.remove(tr)
        for _ in rows:
            tbl.append(copy.deepcopy(tmpl))
        t = Table(tbl, self.doc._body)
        if header:
            for c, v in zip(t.rows[0].cells, header):
                set_cell(c, v)
        for ri, r in enumerate(rows, start=start):
            for c, v in zip(t.rows[ri].cells, r):
                set_cell(c, v)
        self._append(tbl)
        self.doc.add_paragraph("")

    def picture(self, path, caption, width=6.3):
        self.doc.add_picture(path, width=Inches(width))
        self.p(caption, italic=True)

    def cover(self, mapping, fname, header_title, date):
        for par in self.doc.paragraphs[:12]:
            for k, v in mapping.items():
                if k in par.text:
                    set_par_text(par, par.text.replace(k, v))
        for r, v in zip(self.doc.tables[0].rows, [fname, date, date, "Nammiai Solution Team [author name]"]):
            set_cell(r.cells[1], v)
        for par in self.doc.sections[0].header.paragraphs:
            if "[Insert Document Title]" in par.text:
                set_par_text(par, par.text.replace("[Insert Document Title]", header_title))
        self.doc.core_properties.title = header_title
        self.doc.core_properties.author = "Nammiai"

    def save(self, path):
        st_el = self.doc.settings.element
        if st_el.find(qn("w:updateFields")) is None:
            uf = OxmlElement("w:updateFields")
            uf.set(qn("w:val"), "true")
            st_el.append(uf)
        try:
            self.doc.save(path)
            return True
        except PermissionError:
            print("SKIPPED (file open in Word):", path)
            return False


class BPDDraft(TemplateDraft):
    TEMPLATE = BPD_TEMPLATE
    PROTO = dict(resp=50, ctrl=52, term=55, code=62, flow=70, frice=91, exc=95, dec=99, bullet=40, normal=42)

    def term_rows(self):
        return [[c.text for c in r.cells] for r in Table(self.proto["term"], None).rows[1:]]


class CDDDraft(TemplateDraft):
    TEMPLATE = CDD_TEMPLATE
    PROTO = dict(areas=38, confg=40, trans=43, change=48, code=56, normal=35, bullet=45, path=59)
    HEADER_START = {"confg": 0, "change": 0}
