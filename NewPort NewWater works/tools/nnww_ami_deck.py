# -*- coding: utf-8 -*-
"""python-pptx deck helper for the NNWW AMI decks (same visual language as the SCv2 workshop materials)."""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
import nnww_ami_master as M

LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"
FONT = "Segoe UI"
DARK, GREEN, ACC, BODY, MUTED, LIGHT, BAND, WHITE = (RGBColor(0x0F, 0x3D, 0x2A), RGBColor(0x0F, 0x51, 0x32), RGBColor(0x17, 0x7A, 0x42), RGBColor(0x1C, 0x1F, 0x1D),
                                                    RGBColor(0x4A, 0x55, 0x50), RGBColor(0xF7, 0xF8, 0xF5), RGBColor(0xED, 0xF2, 0xEC), RGBColor(0xFF, 0xFF, 0xFF))
LANE_FILL = {"C": RGBColor(0xF1, 0xF2, 0xF1), "A": RGBColor(0xE8, 0xF4, 0xEC), "S": RGBColor(0xE6, 0xEE, 0xF7), "I": RGBColor(0xFD, 0xF3, 0xE3), "P": RGBColor(0xF4, 0xEC, 0xF7), "F": RGBColor(0xFB, 0xED, 0xEA), "E": RGBColor(0xEE, 0xEE, 0xEE), "X": RGBColor(0xFF, 0xF4, 0xD6)}
LANE_EDGE = {"C": RGBColor(0x6B, 0x71, 0x6D), "A": RGBColor(0x1B, 0x8A, 0x4C), "S": RGBColor(0x2F, 0x5F, 0x8F), "I": RGBColor(0xC0, 0x7A, 0x12), "P": RGBColor(0x8E, 0x44, 0xAD), "F": RGBColor(0xB0, 0x3A, 0x2E), "E": RGBColor(0x55, 0x55, 0x55), "X": RGBColor(0x9A, 0x6B, 0x00)}


class Deck:
    def __init__(self, footer, eyebrow="NEWPORT NEWS WATERWORKS · SENTRYX AMI WITH SAP S/4HANA UTILITIES"):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)
        self.n = 0
        self.footer = footer
        self.eyebrow = eyebrow

    def _base(self, bg=LIGHT):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        s.background.fill.solid(); s.background.fill.fore_color.rgb = bg
        self.n += 1
        return s

    def text(self, s, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP):
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = Inches(0.05)
        for i, p in enumerate(paras):
            if isinstance(p, str):
                p = (p, 14, False, BODY)
            p = list(p); t, size, bold, color = p + [14, False, BODY][len(p) - 1:]
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            r = para.add_run(); r.text = t
            r.font.size, r.font.bold, r.font.name = Pt(size), bold, FONT
            r.font.color.rgb = color
            para.space_after = Pt(4)
        return tb

    def slide(self, title, eyebrow=None, notes=None):
        s = self._base()
        if eyebrow:
            self.text(s, 0.6, 0.28, 12, 0.35, [(eyebrow.upper(), 11, True, ACC)])
        tsz = 26 if len(title) <= 56 else (22 if len(title) <= 68 else 19)
        self.text(s, 0.6, 0.55, 12.1, 0.75, [(title, tsz, True, GREEN)])
        ln = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.3), Inches(12.1), Inches(0.03))
        ln.fill.solid(); ln.fill.fore_color.rgb = ACC; ln.line.fill.background()
        self.text(s, 0.6, 7.0, 10.8, 0.3, [(self.footer[:130], 9, False, MUTED)])
        self.text(s, 12.0, 7.0, 0.7, 0.3, [(str(self.n), 9, False, MUTED)])
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def bullets(self, title, items, eyebrow=None, size=16, notes=None):
        s = self.slide(title, eyebrow, notes)
        self.text(s, 0.7, 1.6, 12, 5.2, [(f"• {t}", size, False, BODY) for t in items])
        return s

    def table(self, s, x, y, w, headers, rows, widths, size=11, row_h=0.32):
        rows = rows or [["—"] * len(headers)]
        shp = s.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(row_h * (len(rows) + 1)))
        tbl = shp.table
        tot = sum(widths)
        for j, wd in enumerate(widths):
            tbl.columns[j].width = Inches(w * wd / tot)
        for i in range(len(rows) + 1):
            tbl.rows[i].height = Inches(row_h)
            for j in range(len(headers)):
                c = tbl.cell(i, j)
                c.margin_left = c.margin_right = Inches(0.06); c.margin_top = c.margin_bottom = Inches(0.03)
                c.text = headers[j] if i == 0 else ("" if rows[i - 1][j] is None else str(rows[i - 1][j]))
                for p in c.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size, r.font.name = Pt(size), FONT
                        r.font.bold = i == 0
                        r.font.color.rgb = WHITE if i == 0 else BODY
                c.fill.solid()
                c.fill.fore_color.rgb = GREEN if i == 0 else (BAND if i % 2 == 0 else WHITE)
        return shp

    def table_slides(self, title, headers, rows, widths, per=10, eyebrow=None, size=11, row_h=0.4):
        rows = list(rows) or [["—"] * len(headers)]
        parts = [rows[i:i + per] for i in range(0, len(rows), per)]
        for k, part in enumerate(parts):
            s = self.slide(title + (f" ({k + 1}/{len(parts)})" if len(parts) > 1 else ""), eyebrow)
            self.table(s, 0.6, 1.55, 12.1, headers, part, widths, size, row_h)

    def card(self, s, x, y, w, h, title, lines, size=13):
        box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        box.adjustments[0] = 0.05
        box.fill.solid(); box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = RGBColor(0xD5, 0xDE, 0xD6)
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.08))
        bar.fill.solid(); bar.fill.fore_color.rgb = ACC; bar.line.fill.background()
        self.text(s, x + 0.15, y + 0.15, w - 0.3, h - 0.25, [(title, 15, True, GREEN)] + [(f"• {l}", size, False, BODY) for l in lines])

    def cards(self, title, cards, eyebrow=None, size=12):
        s = self.slide(title, eyebrow)
        n = len(cards)
        w = (12.1 - 0.25 * (n - 1)) / n
        for i, (t, lines) in enumerate(cards):
            self.card(s, 0.6 + i * (w + 0.25), 1.6, w, 5.1, t, lines, size)
        return s

    def flow(self, s, pid, x=0.6, y=1.55, w=12.1, h=5.2, steps=None, labels=None):
        labels = {**M.LANES, **(labels or {})}
        steps = steps or M.FLOWS[pid]
        lanes = [l for l in "CAEXSIPF" if any(st[0] == l for st in steps)]
        lh = h / len(lanes)
        lw = 1.6
        for i, l in enumerate(lanes):
            r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + i * lh), Inches(w), Inches(lh))
            r.fill.solid(); r.fill.fore_color.rgb = LANE_FILL[l] if i % 2 == 0 else WHITE
            r.line.color.rgb = RGBColor(0xD5, 0xDE, 0xD6)
            self.text(s, x + 0.05, y + i * lh, lw - 0.1, lh, [(labels[l], 10, True, LANE_EDGE[l])], anchor=MSO_ANCHOR.MIDDLE)
        n = len(steps)
        cw = (w - lw) / n
        bw, bh = cw - 0.18, min(lh - 0.14, 1.0)
        boxes = []
        for k, (l, t) in enumerate(steps):
            li = lanes.index(l)
            bx = x + lw + k * cw + 0.09
            by = y + li * lh + (lh - bh) / 2
            b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bh))
            b.adjustments[0] = 0.12
            b.fill.solid(); b.fill.fore_color.rgb = WHITE
            b.line.color.rgb = LANE_EDGE[l]; b.line.width = Pt(1.5)
            tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = Inches(0.04)
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.add_run(); r.text = f"{k + 1}. {t}"
            r.font.size, r.font.name, r.font.color.rgb = Pt(9.5 if n <= 6 else 8.5), FONT, BODY
            boxes.append((bx, by, bw, bh))
        for (x1, y1, w1, h1), (x2, y2, w2, h2) in zip(boxes, boxes[1:]):
            c = s.shapes.add_connector(MSO_CONNECTOR.ELBOW, Inches(x1 + w1), Inches(y1 + h1 / 2), Inches(x2), Inches(y2 + h2 / 2))
            c.line.color.rgb = MUTED; c.line.width = Pt(1.25)
            ln = c.line._get_or_add_ln()
            ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))

    def picture(self, title, path, eyebrow=None):
        s = self.slide(title, eyebrow)
        from PIL import Image
        im = Image.open(path); ar = im.width / im.height
        w, h = 12.1, 12.1 / ar
        if h > 5.3:
            h, w = 5.3, 5.3 * ar
        s.shapes.add_picture(path, Inches(0.6 + (12.1 - w) / 2), Inches(1.55), Inches(w), Inches(h))
        return s

    def title_slide(self, title, subtitle, line, notes=None):
        s = self._base(DARK)
        plate = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(0.6), Inches(4.3), Inches(1.15))
        plate.fill.solid(); plate.fill.fore_color.rgb = LIGHT; plate.line.fill.background()
        if os.path.exists(LOGO):
            s.shapes.add_picture(LOGO, Inches(0.85), Inches(0.72), height=Inches(0.9))
        self.text(s, 0.7, 2.6, 12, 0.4, [(self.eyebrow, 13, True, RGBColor(0x9F, 0xD3, 0xB0))])
        self.text(s, 0.7, 3.05, 12, 1.6, [(title, 34 if len(title) < 60 else 28, True, WHITE)])
        self.text(s, 0.7, 4.75, 12, 0.5, [(subtitle, 18, False, RGBColor(0xD6, 0xE7, 0xDB))])
        self.text(s, 0.7, 6.4, 12, 0.5, [(line, 13, False, RGBColor(0xBF, 0xD8, 0xC8))])
        if notes:
            s.notes_slide.notes_text_frame.text = notes

    def section(self, title, sub=""):
        s = self._base(DARK)
        self.text(s, 0.7, 2.9, 12, 1.2, [(title, 32, True, WHITE)])
        if sub:
            self.text(s, 0.7, 4.1, 12, 0.8, [(sub, 16, False, RGBColor(0xD6, 0xE7, 0xDB))])

    def save(self, path):
        try:
            self.prs.save(path)
            return True
        except PermissionError:
            print("SKIPPED (open):", path)
            return False
