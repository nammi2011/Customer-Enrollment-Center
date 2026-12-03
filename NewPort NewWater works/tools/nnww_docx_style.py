# -*- coding: utf-8 -*-
"""Shared Nammiai-branded python-docx helpers for NNWW documents (green headings, black body, Segoe UI)."""
import os
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches

GREEN_DARK = RGBColor(0x0F, 0x51, 0x32)
GREEN = RGBColor(0x1B, 0x8A, 0x4C)
BLACK = RGBColor(0, 0, 0)
HDR_FILL, ALT_FILL, FONT = "0F5132", "EEF6F0", "Segoe UI"
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"


class BrandedDoc:
    def __init__(self, header_text, footer_text):
        self.doc = doc = Document()
        sec = doc.sections[0]
        sec.page_width, sec.page_height = Inches(8.5), Inches(11)
        for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(sec, m, Inches(0.75))
        st = doc.styles["Normal"]
        st.font.name = FONT; st.font.size = Pt(10); st.font.color.rgb = BLACK
        st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.paragraph_format.space_after = Pt(6)
        for lvl, size, color in ((1, 15, GREEN_DARK), (2, 12, GREEN), (3, 10.5, GREEN)):
            h = doc.styles[f"Heading {lvl}"]
            h.font.name = FONT; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color
            rf = h.element.rPr.find(qn("w:rFonts"))
            if rf is None:
                rf = OxmlElement("w:rFonts"); h.element.rPr.append(rf)
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rf.set(qn(a), FONT)
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
                if rf.get(qn(a)) is not None:
                    del rf.attrib[qn(a)]
            h.paragraph_format.space_before = Pt(14 if lvl == 1 else 10)
            h.paragraph_format.space_after = Pt(6)
        self._pb = False
        hp = sec.header.paragraphs[0]
        hp.text = header_text; hp.runs[0].font.size = Pt(8); self.rule(hp, size=6)
        fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.add_run(footer_text + "  |  Page ").font.size = Pt(8)
        for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
            run = fp.add_run(); run.font.size = Pt(8)
            if tag:
                e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tag)
            else:
                e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
            run._r.append(e)

    # -- blocks
    @staticmethod
    def shade(cell, fill):
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
        cell._tc.get_or_add_tcPr().append(shd)

    @staticmethod
    def rule(p, color="1B8A4C", size=8):
        bdr = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
        b.set(qn("w:val"), "single"); b.set(qn("w:sz"), str(size)); b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
        bdr.append(b); p._p.get_or_add_pPr().append(bdr)

    def page_break(self):
        self._pb = True

    def h(self, text, level=1):
        p = self.doc.add_heading(text, level)
        if self._pb:
            p.paragraph_format.page_break_before = True
            self._pb = False
        return p

    def title(self, title, subtitle, line):
        if os.path.exists(LOGO):
            self.doc.add_picture(LOGO, width=Inches(2.2))
        r = self.doc.add_paragraph().add_run(title); r.bold = True; r.font.size = Pt(20); r.font.color.rgb = GREEN_DARK
        r = self.doc.add_paragraph().add_run(subtitle); r.font.size = Pt(12); r.font.color.rgb = GREEN
        s = self.doc.add_paragraph(); s.add_run(line).font.size = Pt(10.5); self.rule(s)

    def body(self, text, bold_lead=None):
        p = self.doc.add_paragraph()
        if bold_lead:
            p.add_run(bold_lead + " ").bold = True
        p.add_run(text)
        return p

    def bullet(self, text, bold_lead=None):
        p = self.doc.add_paragraph(style="List Bullet")
        if bold_lead:
            p.add_run(bold_lead + " ").bold = True
        p.add_run(text)
        p.paragraph_format.space_after = Pt(3)
        return p

    def table(self, headers, rows, widths, size=8, bold_col=None, bold_vals=("Critical", "High")):
        t = self.doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
        for i, hd in enumerate(headers):
            c = t.rows[0].cells[i]; self.shade(c, HDR_FILL)
            r = c.paragraphs[0].add_run(hd); r.bold = True; r.font.size = Pt(size); r.font.color.rgb = RGBColor(255, 255, 255)
        th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); t.rows[0]._tr.get_or_add_trPr().append(th)
        for ri, row in enumerate(rows):
            cells = t.add_row().cells
            for i, v in enumerate(row):
                r = cells[i].paragraphs[0].add_run("" if v is None else str(v)); r.font.size = Pt(size)
                if bold_col is not None and i == bold_col and str(v).startswith(bold_vals):
                    r.bold = True
                if ri % 2 == 1:
                    self.shade(cells[i], ALT_FILL)
        for i, w in enumerate(widths):
            t.columns[i].width = Inches(w)
        for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 1440)))
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Inches(w)
                row.cells[i].paragraphs[0].paragraph_format.space_after = Pt(0)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def figure(self, path, caption, width=7.0):
        self.doc.add_picture(path, width=Inches(width))
        self.doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        p = self.doc.add_paragraph(); r = p.add_run(caption); r.italic = True; r.font.size = Pt(8.5)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def save(self, path):
        self.doc.save(path)
