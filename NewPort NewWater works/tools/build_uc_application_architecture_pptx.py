# -*- coding: utf-8 -*-
"""PowerPoint version of the AS-IS and TO-BE application architecture diagrams (native, editable shapes).

The diagrams come from uc_application_architecture_figures.py: the same drawing code runs on a PowerPoint canvas here.
Theme, layouts and title slide are taken from the branded CRM 7.0 to C4C V2 deck. Client name: "Utility Client".

Outputs (Solution Design/Application Architecture):
  Utility_Client_Application_Architecture_Diagrams_AS-IS_TO-BE_v1.0.pptx    the deck
  figures/ppt/{asis,environments,tobe}.pptx and .png                        one-slide files and pictures for the Word document
Pictures are exported with PowerPoint. Usage: python build_uc_application_architecture_pptx.py
"""
import copy, datetime, os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
import uc_application_architecture_figures as AF

ROOT = os.path.dirname(HERE)
BASE = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "CRM7_to_C4C_V2_Questions_and_Answers_v1.1.pptx")
OUTDIR = os.path.join(ROOT, "Solution Design", "Application Architecture")
PART = os.path.join(OUTDIR, "figures", "ppt")
OUT = os.path.join(OUTDIR, "Utility_Client_Application_Architecture_Diagrams_AS-IS_TO-BE_v1.0.pptx")
DATE = datetime.date.today().strftime("%d %B %Y")
TITLE = "Application Architecture: AS-IS and TO-BE"
rgb = lambda h: RGBColor.from_string(h.lstrip("#"))


class PptCanvas:
    """Same calls as AF.Canvas, drawn as PowerPoint shapes. Units: figure units (x to the right, y up)."""

    def __init__(self, slide, width, top, bottom, x0=0.36, w=12.61, y0=1.12, y1=6.93, font=1.3):
        self.s, self.sx, self.sy, self.x0, self.y0, self.top, self.font = slide, w / width, (y1 - y0) / (top - bottom), x0, y0, top, font
        self.boxes, self.links = {}, []

    X = lambda self, x: Inches(self.x0 + x * self.sx)
    Y = lambda self, y: Inches(self.y0 + (self.top - y) * self.sy)

    def heading(self, title, sub):
        tb = self.s.shapes.add_textbox(Inches(0.6), Inches(0.72), Inches(12.1), Inches(0.28)); tb.name = "Source note"
        self.frame(tb.text_frame, MSO_ANCHOR.MIDDLE); self.run(tb.text_frame.paragraphs[0], sub, 10.5, False, AF.GREY)

    @staticmethod
    def frame(tf, anchor, l=0.0, t=0.0):
        tf.word_wrap = True; tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = Inches(l); tf.margin_top = tf.margin_bottom = Inches(t)

    @staticmethod
    def run(p, s, size, bold, col):
        r = p.add_run(); r.text = s; r.font.size = Pt(round(size * 2) / 2); r.font.bold = bold; r.font.color.rgb = rgb(col)

    def para(self, shp):
        tf = shp.text_frame
        return tf.paragraphs[0] if not tf.paragraphs[0].runs else tf.add_paragraph()

    def box(self, x, y, w, h, title, lines=(), kind="ext", fs=7.3, tag="", dashed=False, tfs=8.5, z=3):
        ec, fc = AF.C[kind]
        b = self.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, self.X(x), self.Y(y + h), Emu(int(w * self.sx * 914400)), Emu(int(h * self.sy * 914400)))
        b.adjustments[0] = min(0.5, 0.06 / min(w * self.sx, h * self.sy)); b.shadow.inherit = False
        b.fill.solid(); b.fill.fore_color.rgb = rgb(fc); b.line.color.rgb = rgb(ec); b.line.width = Pt(1.25)
        if dashed:
            b.line.dash_style = MSO_LINE.DASH
        self.frame(b.text_frame, MSO_ANCHOR.TOP, 0.09, 0.04)
        b.name = title or "Box"
        if title:
            p = self.para(b); self.run(p, title, tfs * self.font, True, AF.INK); p.alignment = PP_ALIGN.LEFT
            if tag:
                self.run(p, "   " + tag, 8, True, AF.GREY)
        if title and not lines and h < 4:
            b.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        if lines:
            # manual line breaks of the picture version are joined where a sentence continues
            for t in join(lines):
                p = self.para(b); self.run(p, t, fs * self.font, False, AF.INK); p.alignment = PP_ALIGN.LEFT
        self.boxes[(x, y, w, h)] = b

    def text(self, x, y, s, fs=6.6, bold=False, col=AF.INK, ha="left", va="top", box=None, rot=0, z=5):
        b = self.boxes.get(tuple(box)) if box else None
        if b is not None:
            if ha == "right":  # source letters: after the title
                return self.run(b.text_frame.paragraphs[0], "   " + s, 8, True, col)
            p = self.para(b); self.run(p, s.replace("\n", " "), fs * self.font, bold, col)
            p.alignment = PP_ALIGN.CENTER if ha == "center" else PP_ALIGN.LEFT
            if b.name == "Box":
                b.name = s
                if ha == "center" and box[3] < 5:
                    b.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            return
        w = max(0.4, len(s) * fs * self.font * 0.0078 + 0.15); left = self.X(x) - (Inches(w / 2) if ha == "center" else 0)
        tb = self.s.shapes.add_textbox(left, self.Y(y), Inches(w), Inches(0.2)); tb.name = "Label: " + s[:30]
        self.frame(tb.text_frame, MSO_ANCHOR.TOP); tb.text_frame.word_wrap = False
        p = tb.text_frame.paragraphs[0]; self.run(p, s, max(fs * self.font, 9), bold, col); p.alignment = PP_ALIGN.CENTER if ha == "center" else PP_ALIGN.LEFT

    def link(self, x1, y1, x2, y2, style="<|-|>", col=None):
        self.links.append((x1, y1, x2, y2, style))

    @staticmethod
    def heads(shape, start, end):
        ln = shape.line._get_or_add_ln()
        for tag, on in (("a:headEnd", start), ("a:tailEnd", end)):
            if on:
                e = ln.makeelement(qn(tag), {"type": "triangle", "w": "med", "len": "med"}); ln.append(e)

    def site(self, x, y):
        """Box and connection point (0 top, 1 left, 2 bottom, 3 right) at a line end, if the end is the middle of a side."""
        for (bx, by, w, h), b in self.boxes.items():
            for i, (px, py) in enumerate(((bx + w / 2, by + h), (bx, by + h / 2), (bx + w / 2, by), (bx + w, by + h / 2))):
                if abs(px - x) < 0.12 and abs(py - y) < 0.12:
                    return b, i

    def elbow(self, pts, start=False, end=True):
        f = self.s.shapes.build_freeform(self.X(pts[0][0]), self.Y(pts[0][1]))
        f.add_line_segments([(self.X(a), self.Y(b)) for a, b in pts[1:]], close=False)
        g = f.convert_to_shape(); g.name = "Link"; g.fill.background(); g.shadow.inherit = False
        g.line.color.rgb = rgb(AF.LINE); g.line.width = Pt(1.25); self.heads(g, start, end)

    def legend_line(self, x, dashed=False):
        k = self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, self.X(x), self.Y(1.6), self.X(x + 4), self.Y(1.6)); k.name = "Legend line"
        k.line.color.rgb = rgb(AF.LINE); k.line.width = Pt(1.25)
        if dashed:
            k.line.dash_style = MSO_LINE.DASH

    def swatch(self, x, kind):
        b = self.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, self.X(x), self.Y(2.2), Inches(2 * self.sx), Inches(1.2 * self.sy)); b.name = "Legend"
        b.shadow.inherit = False; b.fill.solid(); b.fill.fore_color.rgb = rgb(AF.C[kind][1]); b.line.color.rgb = rgb(AF.C[kind][0]); b.line.width = Pt(1)

    def save(self, path):
        for x1, y1, x2, y2, style in self.links:
            k = self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, self.X(x1), self.Y(y1), self.X(x2), self.Y(y2))
            k.line.color.rgb = rgb(AF.LINE); k.line.width = Pt(1.25); names = []
            for pt, con in (((x1, y1), k.begin_connect), ((x2, y2), k.end_connect)):
                hit = self.site(*pt)
                if hit:
                    con(*hit); names.append(hit[0].name)
            k.name = "Link: " + " / ".join(names) if names else "Link"
            self.heads(k, style.startswith("<"), style.endswith(">"))


def join(lines):
    out = []
    for l in lines:
        if out and (l[0].islower() or out[-1].endswith(",")) and not l.startswith("with "):
            out[-1] += " " + l
        else:
            out.append(l)
    return out


# ------------------------------------------------------------------------------------------------ deck helpers
def drop(prs, keep=()):
    ids = prs.slides._sldIdLst
    for i, e in reversed(list(enumerate(list(ids)))):
        if i not in keep:
            prs.part.drop_rel(e.rId); ids.remove(e)


def base(keep=()):
    prs = Presentation(BASE); drop(prs, keep)
    ext = prs.element.find(qn("p:extLst"))  # sections of the source deck
    if ext is not None:
        prs.element.remove(ext)
    for l in prs.slide_layouts:
        for s in l.shapes:
            if s.has_text_frame and s.text_frame.text == "SAP CRM 7.0 to C4C V2":
                s.text_frame.paragraphs[0].runs[0].text = "Utility Client  |  " + TITLE
    cp = prs.core_properties
    cp.title, cp.author, cp.last_modified_by, cp.subject, cp.keywords, cp.comments = TITLE, "Nammiai", "Nammiai", "AS-IS and TO-BE diagrams", "", ""
    cp.created = cp.modified = datetime.datetime.now()
    return prs


def new_slide(prs, title, compact=False):
    lay = next(l for l in prs.slide_layouts if l.name == "Content")
    s = prs.slides.add_slide(lay); t = next(p for p in s.placeholders if p.placeholder_format.type == 1); t.text_frame.text = title
    if compact:  # more room for a diagram
        t.left, t.top, t.width, t.height = Inches(0.5), Inches(0.2), Inches(12.2), Inches(0.52)
        t.text_frame.paragraphs[0].runs[0].font.size = Pt(22)
    num = next((p for p in lay.placeholders if p.placeholder_format.type == 13), None)
    if num is not None:
        s.shapes._spTree.append(copy.deepcopy(num._element))
    return s


def notes(s, t):
    s.notes_slide.notes_text_frame.text = t


def asis(prs):
    s = new_slide(prs, "AS-IS: SAP ECC at the centre, 69 interfaces to 16 external systems", True)
    c = PptCanvas(s, 96, 60.6, 1.0); AF.asis(None, c)
    notes(s, "Source: RFP Attachment A, interface diagram on page 2 and sections 1.1 to 1.7. Out means from SAP, In means to SAP. The number in brackets is the number of interfaces listed in section 1.7. "
             "The phone system and IVR, the USPS address tool and the US Weather Service are named in the RFP text but have no interface in the list.")


def envs(prs):
    s = new_slide(prs, "AS-IS: four SAP systems with development, quality and production", True)
    c = PptCanvas(s, 70, 30, 0, y0=1.25, y1=6.85, font=1.75); AF.environments(None, c)
    notes(s, "Source: RFP Attachment A, system landscape on page 1 and client strategy on page 2. CRM and ECC also have a training system.")


def tobe(prs):
    s = new_slide(prs, "TO-BE: S/4HANA and Service Cloud V2, connected through one integration hub", True)
    c = PptCanvas(s, 96, 60.6, 1.0); AF.tobe(None, c)
    notes(s, "The RFP describes the future system in words only and has no TO-BE diagram. This is our proposal. The letters show the source of each box: R = RFP, S = statement of work, B = Bill of Materials, D = design proposal. "
             "Open decisions: L1 reporting platform after BW 7.4, L5 split of meter data management between SAP and Sentryx.")


def table(s, head, rows, widths, top=1.5, size=13, rowh=0.5):
    g = s.shapes.add_table(len(rows) + 1, len(head), Inches(0.6), Inches(top), Inches(sum(widths)), Inches(rowh * (len(rows) + 1))); g.name = "Table"
    t = g.table; g._element.graphic.graphicData.tbl.tblPr.find(qn("a:tableStyleId")).text = "{5940675A-B579-460E-94D1-54222C63F5DA}"  # no style, table grid
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    for r, row in enumerate([head] + rows):
        for i, v in enumerate(row):
            c = t.cell(r, i); c.vertical_anchor = MSO_ANCHOR.MIDDLE; c.margin_top = c.margin_bottom = Inches(0.04)
            p = c.text_frame.paragraphs[0]; q = p.add_run(); q.text = v; q.font.size = Pt(size); q.font.bold = r == 0 or i == 0
            q.font.color.theme_color = MSO_THEME_COLOR.BACKGROUND_1 if r == 0 else MSO_THEME_COLOR.TEXT_1
            c.fill.solid(); c.fill.fore_color.theme_color = MSO_THEME_COLOR.TEXT_2 if r == 0 else (MSO_THEME_COLOR.BACKGROUND_2 if r % 2 == 0 else MSO_THEME_COLOR.BACKGROUND_1)


def deck():
    prs = base(keep=(0,)); s = prs.slides[0]
    texts = [x for x in s.shapes if x.has_text_frame and x.text_frame.text.strip()]
    for x, t in zip(texts, ("Application Architecture", "AS-IS and TO-BE: from SAP ECC and CRM 7.0 to S/4HANA Utilities and Service Cloud V2", "Utility Client  |  " + DATE)):
        x.text_frame.paragraphs[0].runs[0].text = t
    if s.has_notes_slide:
        s.notes_slide.notes_text_frame.text = "Editable version of the diagrams in the Application Architecture document."
    asis(prs); envs(prs); tobe(prs)
    s = new_slide(prs, "The SAP core, customer service and integration change; the external systems stay", True)
    table(s, ["Area", "AS-IS", "TO-BE"], [
        ["Core", "SAP ERP 6.0 EHP7, on-premise", "SAP S/4HANA 2025 Utilities, private cloud (RISE)"],
        ["Customer service", "SAP CRM 7.0 Interaction Center", "SAP Service Cloud V2 with Add-On for Utilities"],
        ["Integration", "SAP PI 7.5, files and direct RFC", "SAP Integration Suite as the only hub"],
        ["Metering", "Custom AMI programs with Sentryx", "Standard SAP AMI services with Sentryx"],
        ["Phone and IVR", "Current phone system and IVR, being replaced", "Zoom Contact Center and IVR"],
        ["Extensions", "3,782 custom objects, 491 modifications", "Clean Core, extensions on SAP BTP"],
        ["Monitoring", "SAP Solution Manager 7.2", "SAP Cloud ALM"],
        ["Reporting", "SAP BW 7.4", "Embedded analytics; enterprise platform open (L1)"],
    ], [2.1, 4.8, 5.2], top=1.2, rowh=0.6)
    s = new_slide(prs, "Four decisions are needed to close the TO-BE architecture", True)
    table(s, ["No.", "Decision", "What to confirm"], [
        ["L1", "Reporting after BW 7.4", "Keep BW, move to BW/4HANA, or use SAP Datasphere / Analytics Cloud"],
        ["L2", "Solution Manager switch-off", "Switch-off date, and who monitors ECC until then; SAP Cloud ALM is in the statement of work"],
        ["L4", "Zoom connection to Service Cloud V2", "Ready-made connector or the D8 development"],
        ["L5", "Meter data management", "Which functions run in SAP and which in Sentryx, and which licence covers them"],
    ], [0.8, 4.0, 7.3], top=1.2, size=15, rowh=0.8)
    notes(s, "Numbers as in section 2.1 of the Application Architecture document. L3 (event-driven integration) does not change the diagram.")
    prs.save(OUT)


def export(path, png):
    """One picture of slide 1, made by PowerPoint."""
    import win32com.client
    app = win32com.client.DispatchEx("PowerPoint.Application")
    p = app.Presentations.Open(os.path.abspath(path), True, False, False)
    p.Slides(1).Export(os.path.abspath(png), "PNG", 2400, 1350); p.Close()


if __name__ == "__main__":
    os.makedirs(PART, exist_ok=True)
    deck(); print(OUT)
    for name, f in (("asis", asis), ("environments", envs), ("tobe", tobe)):
        prs = base(); f(prs); s = prs.slides[0]
        for x in [x for x in s.placeholders if x.placeholder_format.type == 13]:  # no page number on a single slide
            x._element.getparent().remove(x._element)
        q = os.path.join(PART, name + ".pptx"); prs.save(q); export(q, q[:-5] + ".png"); print(q, os.path.getsize(q))
