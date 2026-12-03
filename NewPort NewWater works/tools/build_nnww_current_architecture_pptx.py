"""Newport News Waterworks – Solution Architecture Diagram (Existing / Current State). Output: NNWW_Solution_Architecture_Current.pptx"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from lxml import etree

FILL = {"new": RGBColor(0xA6, 0xA6, 0xA6), "existing": RGBColor(0xDC, 0xE6, 0xF1), "future": RGBColor(0x5B, 0x9B, 0xD5),
        "retire": RGBColor(0xC4, 0xA4, 0x84), "confirm": RGBColor(0x76, 0x93, 0x3C), "transitional": RGBColor(0xC0, 0x50, 0x4D)}
TEXT = {"new": RGBColor(0, 0, 0), "existing": RGBColor(0, 0, 0), "future": RGBColor(0xFF, 0xFF, 0xFF), "retire": RGBColor(0, 0, 0), "confirm": RGBColor(0xFF, 0xFF, 0xFF), "transitional": RGBColor(0xFF, 0xFF, 0xFF)}
LINE = {"existing": (RGBColor(0, 0, 0), MSO_LINE_DASH_STYLE.SOLID), "api": (RGBColor(0x1F, 0x6F, 0xD0), MSO_LINE_DASH_STYLE.DASH),
        "file": (RGBColor(0xE0, 0x00, 0x00), MSO_LINE_DASH_STYLE.DASH), "altered": (RGBColor(0, 0, 0), MSO_LINE_DASH_STYLE.DASH),
        "removed": (RGBColor(0xED, 0x7D, 0x31), MSO_LINE_DASH_STYLE.SOLID), "potential": (RGBColor(0x9A, 0x9A, 0x9A), MSO_LINE_DASH_STYLE.DASH),
        "reports": (RGBColor(0xF5, 0xC2, 0x42), MSO_LINE_DASH_STYLE.DASH)}
RED = RGBColor(0xE0, 0x00, 0x00)
prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5); s = prs.slides.add_slide(prs.slide_layouts[6])

def box(x, y, w, h, title, sub="", kind="existing", size=10, top=False):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)); sh.fill.solid(); sh.fill.fore_color.rgb = FILL[kind]
    sh.line.color.rgb = RGBColor(0x40, 0x40, 0x40); sh.line.width = Pt(0.75); sh.shadow.inherit = False
    tf = sh.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP if top else MSO_ANCHOR.MIDDLE
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, Inches(0.04))
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = title; r.font.bold = True; r.font.size = Pt(size); r.font.color.rgb = TEXT[kind]
    if sub:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.LEFT if top else PP_ALIGN.CENTER; r2 = p2.add_run(); r2.text = sub; r2.font.size = Pt(7.5 if top else size - 2.5); r2.font.color.rgb = TEXT[kind]
    return sh
def note(x, y, w, h, text, size=8):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)); sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    sh.line.color.rgb = RGBColor(0x40, 0x40, 0x40); sh.line.width = Pt(0.5); sh.shadow.inherit = False
    tf = sh.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, Inches(0.03))
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = text; r.font.bold = True; r.font.size = Pt(size); r.font.color.rgb = RED
def label(x, y, w, text, size=7.5, color=RGBColor(0, 0, 0), bold=False, align=PP_ALIGN.CENTER):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(0.3)); tf = tb.text_frame; tf.word_wrap = True
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, 0)
    p = tf.paragraphs[0]; p.alignment = align; r = p.add_run(); r.text = text; r.font.size = Pt(size); r.font.color.rgb = color; r.font.bold = bold
def arrow(x1, y1, x2, y2, kind="existing", both=False, width=1.75):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)); col, dash = LINE[kind]
    c.line.color.rgb = col; c.line.width = Pt(width); c.line.dash_style = dash; ln = c.line._get_or_add_ln()
    for tag, on in (("a:headEnd", both), ("a:tailEnd", True)):
        if on: e = etree.SubElement(ln, qn(tag)); e.set("type", "triangle"); e.set("w", "med"); e.set("len", "med")
def person(x, y, caption):
    s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.12), Inches(y), Inches(0.16), Inches(0.16)).fill.background()
    for (a, b, c2, d) in [(x + 0.2, y + 0.16, x + 0.2, y + 0.42), (x + 0.05, y + 0.24, x + 0.35, y + 0.24), (x + 0.2, y + 0.42, x + 0.08, y + 0.6), (x + 0.2, y + 0.42, x + 0.32, y + 0.6)]:
        ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(a), Inches(b), Inches(c2), Inches(d)); ln.line.color.rgb = RGBColor(0, 0, 0); ln.line.width = Pt(1)
    label(x - 0.3, y + 0.62, 1.0, caption, 7.5, bold=True)

t = s.shapes.add_textbox(Inches(0.3), Inches(0.1), Inches(12.7), Inches(0.5)); p = t.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r = p.add_run(); r.text = "Solution Architecture Diagram – Existing  |  Newport News Waterworks AMI ↔ SAP"; r.font.size = Pt(24)
label(0.3, 0.55, 12.7, "Reconstructed from Newport News public program documentation and the 2026 SAP modernisation procurement; systems in green and 'Frequency ?' notes are to be confirmed in discovery", 9, RGBColor(0x40, 0x40, 0x40))

person(0.55, 1.05, "Customer")
box(0.2, 2.05, 1.55, 0.8, "SEW MyServices", "Customer portal (hourly usage, leak alerts, start/stop)", "existing")
arrow(0.75, 1.75, 0.75, 2.05, "existing", both=True)
box(0.2, 3.15, 1.55, 0.7, "IVR / Payments", "To be confirmed", "confirm")
box(0.2, 4.15, 1.55, 0.7, "Bill print / e-bill", "To be confirmed", "confirm")
arrow(0.97, 3.15, 0.97, 2.85, "potential", both=True); arrow(0.97, 4.15, 0.97, 3.85, "potential", both=True)
note(2.0, 2.15, 1.05, 0.5, "Portal source of\nusage data?", 7)
arrow(1.75, 2.45, 3.6, 2.45, "potential", both=True)

core = box(3.6, 1.9, 3.0, 2.35, "SAP ECC IS-U (+ CRM)", "\n• Customer care · Contract account · Contract\n• Device management · Meter reading · Validation\n• Disconnection documents · Billing · Dunning\n• BPEM · Move-in / move-out", "existing", 12, top=True)
note(3.65, 1.35, 1.6, 0.45, "S/4HANA modernisation\nprocurement 2026", 7)
person(2.6, 3.35, "CSR / Billing /\nCollections"); arrow(3.1, 3.6, 3.6, 3.6, "existing")

sx = box(8.6, 1.9, 2.1, 1.9, "Meter Data / Head End", "Mueller Sentryx (AWS)\nhourly reads · commands\nevents · analytics", "existing", 10)
arrow(6.6, 2.4, 8.6, 2.4, "existing", both=True); label(6.7, 2.15, 1.8, "built-in Mueller integration (API calls)", 6.5)
arrow(6.6, 2.85, 8.6, 2.85, "file", both=True); label(6.7, 2.9, 1.8, "scheduled file transfers", 6.5, RED)
note(6.75, 3.15, 1.7, 0.6, "Exact interfaces, schedules\nand owners: to be inventoried", 7)
label(6.65, 1.65, 1.9, "billing reads · on-demand reads · disconnect/reconnect · move-in/out · master data & status", 6.5, RGBColor(0x40, 0x40, 0x40))
box(11.1, 1.9, 1.35, 0.8, "Mi.Net Network", "900 MHz LoRaWAN\n34 collectors · ~100 repeaters", "existing", 8.5)
arrow(10.7, 2.3, 11.1, 2.3, "existing", both=True)
for (mx, my) in [(11.15, 1.0), (11.5, 0.95), (11.85, 1.0), (12.2, 0.95), (11.32, 1.35), (11.67, 1.3), (12.02, 1.35)]:
    o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(mx), Inches(my), Inches(0.22), Inches(0.22)); o.fill.solid(); o.fill.fore_color.rgb = RGBColor(0xE2, 0xE2, 0xE2); o.line.color.rgb = RGBColor(0x40, 0x40, 0x40); o.line.width = Pt(0.5); o.shadow.inherit = False
label(11.05, 1.6, 1.45, "133,500 AMI meters · >120k with remote valve", 6.5, bold=True); arrow(11.75, 1.6, 11.75, 1.9, "existing", both=True)
box(8.6, 4.05, 2.1, 0.55, "Mueller NOC", "24×7 network operations", "existing", 8.5); arrow(9.65, 3.8, 9.65, 4.05, "existing", both=True)
person(12.0, 3.0, "Field Ops"); arrow(11.95, 3.4, 10.7, 3.2, "existing"); label(10.8, 3.35, 1.1, "handheld / mobile", 6.5)

box(3.6, 5.35, 1.6, 0.75, "Clevest", "Field mobile work orders", "existing", 9.5)
arrow(4.4, 4.25, 4.4, 5.35, "existing", both=True); label(4.45, 4.75, 1.4, "service orders / completions\n(two-way, real time)", 6.5)
box(5.7, 5.35, 1.6, 0.75, "GIS", "To be confirmed", "confirm", 9.5); arrow(5.95, 4.25, 5.95, 5.35, "potential", both=True); note(6.0, 4.7, 0.9, 0.35, "Frequency ?", 7)
box(8.6, 5.35, 2.1, 0.75, "ADMS / OMS / SCADA", "To be confirmed", "confirm", 9.5); arrow(9.65, 4.6, 9.65, 5.35, "potential", both=True); note(9.75, 4.85, 0.9, 0.35, "Frequency ?", 7)
box(0.2, 5.35, 1.55, 0.7, "Reporting (Power BI)", "To be confirmed", "confirm", 9); arrow(1.75, 5.7, 3.6, 5.7, "reports", both=False)
box(11.1, 5.35, 1.35, 0.75, "Water modelling", "To be confirmed", "confirm", 9); arrow(10.7, 5.72, 11.1, 5.72, "potential", both=True)
person(2.55, 5.25, "Field Ops"); arrow(3.05, 5.72, 3.6, 5.72, "existing")

lg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(6.35), Inches(12.95), Inches(1.05)); lg.fill.background(); lg.line.color.rgb = RGBColor(0x40, 0x40, 0x40); lg.line.width = Pt(0.75); lg.shadow.inherit = False
label(12.2, 6.4, 0.9, "LEGEND", 9, bold=True, align=PP_ALIGN.RIGHT)
for i, (kind, txt) in enumerate([("new", "New System (Current Scope)"), ("existing", "Existing System"), ("future", "Future System")]):
    box(0.35, 6.45 + 0.3 * i, 0.6, 0.24, "System", "", kind, 7); label(1.0, 6.47 + 0.3 * i, 1.6, txt, 7, align=PP_ALIGN.LEFT)
for i, (kind, txt) in enumerate([("retire", "System to be removed / retired"), ("confirm", "System to be confirmed"), ("transitional", "Transitional / temporary system")]):
    box(2.7, 6.45 + 0.3 * i, 0.6, 0.24, "System", "", kind, 7); label(3.35, 6.47 + 0.3 * i, 1.9, txt, 7, align=PP_ALIGN.LEFT)
for i, (kind, txt) in enumerate([("existing", "Existing integration or vendor internal"), ("api", "API-enabled integration"), ("file", "File-based integration")]):
    arrow(5.3, 6.57 + 0.3 * i, 6.0, 6.57 + 0.3 * i, kind, both=True); label(6.1, 6.47 + 0.3 * i, 2.2, txt, 7, align=PP_ALIGN.LEFT)
for i, (kind, txt) in enumerate([("altered", "Potential altered integration"), ("removed", "Integration to be removed"), ("potential", "Potential integration to be confirmed")]):
    arrow(8.4, 6.57 + 0.3 * i, 9.1, 6.57 + 0.3 * i, kind, both=True); label(9.2, 6.47 + 0.3 * i, 2.3, txt, 7, align=PP_ALIGN.LEFT)
arrow(11.3, 6.87, 12.0, 6.87, "reports", both=False); label(12.1, 6.77, 1.0, "Reports / data exports", 7, align=PP_ALIGN.LEFT)

out = r"C:\Users\jnamm\Downloads\NewPort NewWater works\NNWW_Solution_Architecture_Current.pptx"
prs.save(out); print("saved", out)
