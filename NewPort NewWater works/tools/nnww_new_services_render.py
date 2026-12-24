# -*- coding: utf-8 -*-
"""NNWW New Services pack: generic renderers. Content lives as JSON in
Solution Design/Service Cloud/New Service/source/; these functions turn it into Word, Excel, PowerPoint and
BPMN 2.0 (SAP Signavio) files with the NNWW house style.

JSON block model (Word):
  {"title","subtitle","header","version","date","status","history":[[ver,date,change]],
   "sections":[{"h","level":1,"blocks":[...]}]}
  blocks: {"t":"h2"|"h3","text"} {"t":"p","text"} {"t":"bullets","items"} {"t":"numbered","items"}
          {"t":"table","headers","rows","widths" (sum 7.0, or 9.5 with "landscape":true),"ref_col"}
          {"t":"box","kind":"info|warn","title","lines"} {"t":"shot","id","caption","path"} (screenshot placeholder)
  **bold** and `code` are allowed in text.
"""
import json
import os
import re

from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from nnww_docx_style import BrandedDoc

INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`)")
GREY = RGBColor(0x55, 0x55, 0x55)
FILL = {"info": "EAF1FB", "warn": "FDF2E9", "shot": "F1F2F1"}


def runs(p, text, size=None, bold=False, color=None, italic=False):
    for part in INLINE.split(str(text)):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = p.add_run(part[2:-2]); r.bold = True
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            r = p.add_run(part[1:-1]); r.font.name = "Consolas"
        else:
            r = p.add_run(part); r.bold = bold or None
        if size:
            r.font.size = Pt(size)
        if color is not None:
            r.font.color.rgb = color
        if italic:
            r.italic = True
    return p


class Doc:
    def __init__(self, spec):
        self.spec = spec
        self.d = BrandedDoc(spec["header"], f"v{spec['version']}  |  {spec['date']}")
        self.doc = self.d.doc
        self.land = False

    # -- orientation
    def orient(self, land):
        if land == self.land:
            return False
        s = self.doc.add_section(WD_SECTION.NEW_PAGE)
        if land:
            s.orientation = WD_ORIENT.LANDSCAPE
            s.page_width, s.page_height = Inches(11), Inches(8.5)
        else:
            s.orientation = WD_ORIENT.PORTRAIT
            s.page_width, s.page_height = Inches(8.5), Inches(11)
        self.land = land
        return True

    def para(self, text, size=None, style=None):
        p = self.doc.add_paragraph(style=style)
        runs(p, text, size=size)
        if style:
            p.paragraph_format.space_after = Pt(2)
        return p

    def table(self, b):
        hd, rows, widths = b["headers"], b["rows"], b["widths"]
        size = b.get("size", 8 if len(hd) < 7 else 7.5)
        t = self.d.table(hd, [[""] * len(hd) for _ in rows], widths, size=size)
        rc = b.get("ref_col")
        for ri, row in enumerate(rows, 1):
            for ci in range(len(hd)):
                val = row[ci] if ci < len(row) else ""
                p = t.rows[ri].cells[ci].paragraphs[0]
                for r in list(p.runs):
                    r._r.getparent().remove(r._r)
                if rc is not None and ci == rc:
                    runs(p, val, size=size - 0.5, color=GREY)
                else:
                    runs(p, val, size=size)
        for r in t.rows:
            r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if len(rows) <= 12:
            for r in t.rows[:-1]:
                for c in r.cells:
                    for p in c.paragraphs:
                        p.paragraph_format.keep_with_next = True
        return t

    def box(self, kind, title, lines, width):
        t = self.doc.add_table(rows=1, cols=1)
        t.style = "Table Grid"; t.autofit = False
        c = t.rows[0].cells[0]
        self.d.shade(c, FILL.get(kind, FILL["info"]))
        c.width = Inches(width)
        p = c.paragraphs[0]
        runs(p, title, size=9, bold=True)
        for ln in lines:
            q = c.add_paragraph(); q.paragraph_format.space_after = Pt(1)
            runs(q, ln, size=8.5)
        # keep a box on one page (title, lines and caption together)
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        trPr = t.rows[0]._tr.get_or_add_trPr(); cs = OxmlElement("w:cantSplit"); trPr.append(cs)
        for q in c.paragraphs[:-1]:
            q.paragraph_format.keep_with_next = True
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)

    def shot(self, b, width):
        if b.get("files"):   # captured tenant screenshot(s), paths relative to the New Service folder
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.image.image import Image as DocxImage
            ns = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                              "Solution Design", "Service Cloud", "New Service")
            for i, f in enumerate(b["files"]):
                path = os.path.join(ns, f)
                im = DocxImage.from_file(path)
                natural = im.px_width / 96.0
                maxh = 4.2 if len(b["files"]) == 1 else 3.3          # keep images, caption and note on one page
                w = min(6.3, width - 0.4, max(natural, 3.0), maxh * im.px_width / im.px_height)
                self.doc.add_picture(path, width=Inches(w))
                p = self.doc.paragraphs[-1]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.space_after = Pt(1)
            q = self.doc.add_paragraph()
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
            q.paragraph_format.space_after = Pt(8)
            src = ", ".join(os.path.basename(f).split("_", 1)[0] for f in b["files"])
            runs(q, f"**Screenshot {b.get('id', '')}** - {b.get('caption', '')} (tenant evidence {src})", size=8.5, color=GREY)
            return
        pending = self.spec.get("shot_pending", "to be added after the configuration.")
        lines = [f"Screenshot {b.get('id', '')} - {pending}",
                 b.get("caption", "")]
        if b.get("path"):
            lines.append("Screen: " + b["path"])
        self.box("shot", "[Screenshot placeholder]", [x for x in lines if x], width)

    def render(self, out):
        sp = self.spec
        self.d.title(sp["title"], sp["subtitle"], f"Version {sp['version']}  |  {sp['date']}  |  {sp.get('status', 'Draft for review')}")
        if sp.get("intro"):
            for x in sp["intro"]:
                self.para(x)
        if sp.get("history"):
            self.d.h("Document history", 2)
            self.table(dict(headers=["Version", "Date", "Change"], rows=sp["history"], widths=[0.8, 1.4, 4.8]))
        # contents list (level 1 headings)
        self.d.h("Contents", 2)
        for s in sp["sections"]:
            self.para(s["h"], size=9.5)
        for s in sp["sections"]:
            blocks = s["blocks"]
            # a heading / paragraph directly before a landscape table goes with it
            land = [bool(b.get("landscape")) for b in blocks]
            for i in range(len(blocks) - 2, -1, -1):
                if not land[i] and land[i + 1] and blocks[i]["t"] in ("h2", "h3", "p"):
                    land[i] = True
            first_land = land[0] if land else False
            newsec = self.orient(first_land)
            p = self.d.h(s["h"], s.get("level", 1))
            p.paragraph_format.page_break_before = None if newsec else True
            for b, ld in zip(blocks, land):
                self.orient(ld)
                w = 9.5 if self.land else 7.0
                t = b["t"]
                if t in ("h2", "h3"):
                    q = self.d.h(b["text"], 2 if t == "h2" else 3)
                    q.paragraph_format.keep_with_next = True
                elif t == "p":
                    self.para(b["text"])
                elif t == "bullets":
                    for it in b["items"]:
                        self.para(it, style="List Bullet")
                elif t == "numbered":
                    for it in b["items"]:
                        self.para(it, style="List Number")
                elif t == "table":
                    self.table(b)
                elif t == "box":
                    self.box(b.get("kind", "info"), b.get("title", ""), b.get("lines", []), w)
                elif t == "shot":
                    self.shot(b, w)
                else:
                    raise ValueError(f"unknown block type {t}")
        os.makedirs(os.path.dirname(out), exist_ok=True)
        self.d.save(out)
        return out


def render_docx(spec, out):
    return Doc(spec).render(out)


# ------------------------------------------------------------------ Excel
def render_xlsx(spec, out):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Cover"
    thin = Side(style="thin", color="BFBFBF")
    brd = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr = PatternFill("solid", fgColor="0F5132")
    alt = PatternFill("solid", fgColor="EEF6F1")
    ws["A1"] = spec["title"]; ws["A1"].font = Font(bold=True, size=16, color="0F5132")
    ws["A2"] = spec["subtitle"]; ws["A2"].font = Font(size=12, color="1B8A4C")
    ws["A3"] = f"Version {spec['version']}  |  {spec['date']}  |  {spec.get('status', 'Draft for review')}"
    r = 5
    for line in spec.get("intro", []):
        ws.cell(r, 1, line).alignment = Alignment(wrap_text=True, vertical="top"); r += 1
    if spec.get("history"):
        r += 1
        for ci, h in enumerate(["Version", "Date", "Change"], 1):
            c = ws.cell(r, ci, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = hdr; c.border = brd
        for row in spec["history"]:
            r += 1
            for ci, v in enumerate(row, 1):
                c = ws.cell(r, ci, v); c.border = brd; c.alignment = Alignment(wrap_text=True, vertical="top")
    r += 2
    ws.cell(r, 1, "Sheets").font = Font(bold=True)
    for sh in spec["sheets"]:
        r += 1
        ws.cell(r, 1, sh["name"]); ws.cell(r, 2, sh.get("title", ""))
    ws.column_dimensions["A"].width = 28; ws.column_dimensions["B"].width = 18; ws.column_dimensions["C"].width = 90
    for sh in spec["sheets"]:
        s = wb.create_sheet(sh["name"][:31])
        s["A1"] = sh.get("title", sh["name"]); s["A1"].font = Font(bold=True, size=13, color="0F5132")
        start = 2
        if sh.get("note"):
            s["A2"] = sh["note"]; s["A2"].alignment = Alignment(wrap_text=False); s["A2"].font = Font(italic=True, color="555555")
            start = 3
        hr = start + 1
        for ci, h in enumerate(sh["headers"], 1):
            c = s.cell(hr, ci, h)
            c.font = Font(bold=True, color="FFFFFF"); c.fill = hdr; c.border = brd
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for ri, row in enumerate(sh["rows"], hr + 1):
            for ci in range(1, len(sh["headers"]) + 1):
                v = row[ci - 1] if ci - 1 < len(row) else ""
                c = s.cell(ri, ci, v)
                c.border = brd; c.alignment = Alignment(wrap_text=True, vertical="top")
                if (ri - hr) % 2 == 0:
                    c.fill = alt
        widths = sh.get("widths") or [18] * len(sh["headers"])
        for ci, w in enumerate(widths, 1):
            s.column_dimensions[get_column_letter(ci)].width = w
        s.freeze_panes = s.cell(hr + 1, 1)
        if sh["rows"]:
            s.auto_filter.ref = f"A{hr}:{get_column_letter(len(sh['headers']))}{hr + len(sh['rows'])}"
        if sh.get("validations"):
            from openpyxl.worksheet.datavalidation import DataValidation
            for col, vals in sh["validations"].items():
                ci = sh["headers"].index(col) + 1
                dv = DataValidation(type="list", formula1='"' + ",".join(vals) + '"', allow_blank=True)
                s.add_data_validation(dv)
                L = get_column_letter(ci)
                dv.add(f"{L}{hr + 1}:{L}{hr + max(len(sh['rows']), 1) + 200}")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    wb.save(out)
    return out


# ------------------------------------------------------------------ PowerPoint
def render_pptx(spec, out):
    from pptx import Presentation
    from pptx.dml.color import RGBColor as PC
    from pptx.util import Inches as I, Pt as P
    from pptx.enum.shapes import MSO_SHAPE
    GD, G, LG, TX = PC(0x0F, 0x51, 0x32), PC(0x1B, 0x8A, 0x4C), PC(0xEE, 0xF6, 0xF1), PC(0x22, 0x22, 0x22)
    pr = Presentation()
    cp = pr.core_properties; cp.author = "NNWW SCv2 project team"; cp.last_modified_by = "NNWW SCv2 project team"; cp.title = spec.get("title", "")
    pr.slide_width, pr.slide_height = I(13.333), I(7.5)
    blank = pr.slide_layouts[6]

    def tb(sl, x, y, w, h, text, size=16, bold=False, color=TX, align=None):
        box = sl.shapes.add_textbox(I(x), I(y), I(w), I(h))
        tf = box.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = text; r.font.size = P(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = "Calibri"
        return box

    def footer(sl, n):
        tb(sl, 0.5, 7.0, 9, 0.3, f"{spec['title']}  |  v{spec['version']}", 10, color=PC(0x77, 0x77, 0x77))
        tb(sl, 12.0, 7.0, 0.9, 0.3, str(n), 10, color=PC(0x77, 0x77, 0x77))

    for n, s in enumerate(spec["slides"], 1):
        sl = pr.slides.add_slide(blank)
        kind = s.get("kind", "bullets")
        if kind in ("title", "section"):
            bg = sl.background.fill; bg.solid(); bg.fore_color.rgb = GD
            tb(sl, 0.8, 2.4 if kind == "title" else 2.9, 11.7, 1.4, s["title"], 40 if kind == "title" else 36, True, PC(255, 255, 255))
            if s.get("subtitle"):
                tb(sl, 0.8, 3.9 if kind == "title" else 4.2, 11.7, 1.2, s["subtitle"], 20, False, PC(0xCF, 0xE8, 0xD9))
        else:
            tb(sl, 0.5, 0.35, 12.3, 0.9, s["title"], 32, True, GD)
            if kind == "bullets":
                items = s.get("bullets", [])
                box = sl.shapes.add_textbox(I(0.6), I(1.45), I(7.6 if s.get("callout") else 12.1), I(5.3))
                tf = box.text_frame; tf.word_wrap = True
                for i, it in enumerate(items):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    lvl = 1 if it.startswith("- ") else 0
                    txt = it[2:] if lvl else it
                    p.level = lvl
                    r = p.add_run(); r.text = ("\u2022 " if lvl == 0 else "\u2013 ") + txt
                    r.font.size = P(18 if lvl == 0 else 15); r.font.color.rgb = TX; r.font.name = "Calibri"
                    p.space_after = P(8)
                if s.get("callout"):
                    sh = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(8.6), I(1.6), I(4.2), I(4.6))
                    sh.fill.solid(); sh.fill.fore_color.rgb = LG; sh.line.fill.background()
                    tf2 = sh.text_frame; tf2.word_wrap = True
                    p = tf2.paragraphs[0]
                    r = p.add_run(); r.text = s["callout"].get("head", ""); r.font.size = P(22); r.font.bold = True; r.font.color.rgb = GD
                    for ln in s["callout"].get("lines", []):
                        q = tf2.add_paragraph(); q.space_before = P(6)
                        r = q.add_run(); r.text = ln; r.font.size = P(15); r.font.color.rgb = TX
            elif kind == "table":
                hd, rows = s["headers"], s["rows"]
                shp = sl.shapes.add_table(len(rows) + 1, len(hd), I(0.5), I(1.4), I(12.3), I(0.4 * (len(rows) + 1)))
                tbl = shp.table
                ws = s.get("widths") or [12.3 / len(hd)] * len(hd)
                for ci, w in enumerate(ws):
                    tbl.columns[ci].width = I(w)
                for ci, h in enumerate(hd):
                    c = tbl.cell(0, ci); c.fill.solid(); c.fill.fore_color.rgb = GD
                    c.text = h
                    for p in c.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.size = P(14); r.font.bold = True; r.font.color.rgb = PC(255, 255, 255)
                for ri, row in enumerate(rows, 1):
                    for ci in range(len(hd)):
                        c = tbl.cell(ri, ci); c.fill.solid(); c.fill.fore_color.rgb = LG if ri % 2 == 0 else PC(255, 255, 255)
                        c.text = str(row[ci]) if ci < len(row) else ""
                        for p in c.text_frame.paragraphs:
                            for r in p.runs:
                                r.font.size = P(s.get("size", 12)); r.font.color.rgb = TX
            elif kind == "flow":
                steps = s["steps"]
                n_ = len(steps); per = min(n_, 5)
                rows_ = (n_ + per - 1) // per
                bw, gap = (12.3 - (per - 1) * 0.25) / per, 0.25
                for i, st in enumerate(steps):
                    rr, cc = divmod(i, per)
                    x, y = 0.5 + cc * (bw + gap), 1.6 + rr * (5.0 / max(rows_, 1))
                    sh = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(x), I(y), I(bw), I(min(1.5, 4.6 / rows_)))
                    sh.fill.solid(); sh.fill.fore_color.rgb = G if i % 2 == 0 else GD; sh.line.fill.background()
                    tf = sh.text_frame; tf.word_wrap = True
                    r = tf.paragraphs[0].add_run(); r.text = st; r.font.size = P(14); r.font.color.rgb = PC(255, 255, 255); r.font.bold = True
        if s.get("notes"):
            sl.notes_slide.notes_text_frame.text = s["notes"]
        if kind not in ("title",):
            footer(sl, n)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    pr.save(out)
    return out


# ------------------------------------------------------------------ BPMN (SAP Signavio)
def render_bpmn(spec, outdir, previews=True):
    import nnww_signavio_bpmn as SB
    os.makedirs(outdir, exist_ok=True)
    group = dict(bpd=spec.get("bpd", "BPD-10"), title=spec.get("bpd_title", "New Services and Development Requests"),
                 owner=spec.get("owner", "Engineering / New Services"))
    area = dict(id=spec.get("area_id", "CS-NSV"), name=spec.get("area_name", "New Services end to end"))
    files = []
    for pr in spec["processes"]:
        proc = dict(id=pr["id"], name=pr["name"], fit=pr.get("fit", "CFG"), desc=pr.get("desc", ""), dev=pr.get("dev", "—"),
                    legacy=pr.get("legacy", "—"), sap=pr.get("sap", ""), steps=pr["steps"])
        xml, lanes = SB.bpmn_xml(group, area, proc)
        base = re.sub(r"[^A-Za-z0-9 ._-]", "", f"{pr['id']} {pr['name']}")[:60].strip()
        fp = os.path.join(outdir, base + ".bpmn")
        open(fp, "w", encoding="utf-8").write(xml)
        files.append(fp)
        if previews:
            try:
                SB.preview_png(proc, os.path.join(outdir, base + ".png"), title=f"{pr['id']} {pr['name']}")
                files.append(os.path.join(outdir, base + ".png"))
            except Exception as e:  # preview is optional
                print("preview skipped", pr["id"], e)
    return files


def load(path):
    return json.load(open(path, encoding="utf-8"))
