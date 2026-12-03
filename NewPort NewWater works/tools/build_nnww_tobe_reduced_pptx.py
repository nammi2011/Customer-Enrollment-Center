"""Newport News Waterworks – Solution Architecture Diagram (To-Be), same visual language as the E Source 'Existing' diagram.
Output: NNWW_Solution_Architecture_ToBe_ReducedScope.pptx (editable shapes)"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from lxml import etree

# ── palette (mirrors the legend of the existing diagram) ──────────────────
FILL = {"new": RGBColor(0xA6, 0xA6, 0xA6), "existing": RGBColor(0xDC, 0xE6, 0xF1), "future": RGBColor(0x5B, 0x9B, 0xD5),
        "retire": RGBColor(0xC4, 0xA4, 0x84), "confirm": RGBColor(0x76, 0x93, 0x3C), "transitional": RGBColor(0xC0, 0x50, 0x4D)}
TEXT = {"new": RGBColor(0, 0, 0), "existing": RGBColor(0, 0, 0), "future": RGBColor(0xFF, 0xFF, 0xFF), "retire": RGBColor(0, 0, 0),
        "confirm": RGBColor(0xFF, 0xFF, 0xFF), "transitional": RGBColor(0xFF, 0xFF, 0xFF)}
LINE = {"existing": (RGBColor(0, 0, 0), MSO_LINE_DASH_STYLE.SOLID), "api": (RGBColor(0x1F, 0x6F, 0xD0), MSO_LINE_DASH_STYLE.DASH),
        "file": (RGBColor(0xE0, 0x00, 0x00), MSO_LINE_DASH_STYLE.DASH), "altered": (RGBColor(0, 0, 0), MSO_LINE_DASH_STYLE.DASH),
        "removed": (RGBColor(0xED, 0x7D, 0x31), MSO_LINE_DASH_STYLE.SOLID), "potential": (RGBColor(0x9A, 0x9A, 0x9A), MSO_LINE_DASH_STYLE.DASH),
        "reports": (RGBColor(0xF5, 0xC2, 0x42), MSO_LINE_DASH_STYLE.DASH), "event": (RGBColor(0x7A, 0x3E, 0x9D), MSO_LINE_DASH_STYLE.DASH)}
RED = RGBColor(0xE0, 0x00, 0x00)

prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
s = prs.slides.add_slide(prs.slide_layouts[6])

def box(x, y, w, h, title, sub="", kind="existing", size=10, top=False):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = FILL[kind]; sh.line.color.rgb = RGBColor(0x40, 0x40, 0x40); sh.line.width = Pt(0.75)
    sh.shadow.inherit = False
    tf = sh.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP if top else MSO_ANCHOR.MIDDLE
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, Inches(0.04))
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = title; r.font.bold = True; r.font.size = Pt(size); r.font.color.rgb = TEXT[kind]
    if sub:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.LEFT if top else PP_ALIGN.CENTER; r2 = p2.add_run(); r2.text = sub; r2.font.size = Pt(7.5 if top else size - 2.5); r2.font.color.rgb = TEXT[kind]
    return sh

def note(x, y, w, h, text, size=8):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF); sh.line.color.rgb = RGBColor(0x40, 0x40, 0x40); sh.line.width = Pt(0.5); sh.shadow.inherit = False
    tf = sh.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, Inches(0.03))
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = text; r.font.bold = True; r.font.size = Pt(size); r.font.color.rgb = RED
    return sh

def label(x, y, w, text, size=7.5, color=RGBColor(0, 0, 0), bold=False, align=PP_ALIGN.CENTER):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(0.3)); tf = tb.text_frame; tf.word_wrap = True
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, m, 0)
    p = tf.paragraphs[0]; p.alignment = align; r = p.add_run(); r.text = text; r.font.size = Pt(size); r.font.color.rgb = color; r.font.bold = bold
    return tb

def _arrow_ends(line_elm, head=True, tail=True):
    ln = line_elm
    for tag, on in (("a:headEnd", tail), ("a:tailEnd", head)):
        if on:
            e = etree.SubElement(ln, qn(tag)); e.set("type", "triangle"); e.set("w", "med"); e.set("len", "med")

def arrow(x1, y1, x2, y2, kind="existing", both=False, width=1.75):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    col, dash = LINE[kind]; c.line.color.rgb = col; c.line.width = Pt(width); c.line.dash_style = dash
    _arrow_ends(c.line._get_or_add_ln(), head=True, tail=both)
    return c

def person(x, y, caption):
    # simple stick figure from shapes
    s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.12), Inches(y), Inches(0.16), Inches(0.16)).fill.background()
    for (a, b, c2, d) in [(x + 0.2, y + 0.16, x + 0.2, y + 0.42), (x + 0.05, y + 0.24, x + 0.35, y + 0.24), (x + 0.2, y + 0.42, x + 0.08, y + 0.6), (x + 0.2, y + 0.42, x + 0.32, y + 0.6)]:
        ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(a), Inches(b), Inches(c2), Inches(d)); ln.line.color.rgb = RGBColor(0, 0, 0); ln.line.width = Pt(1)
    label(x - 0.3, y + 0.62, 1.0, caption, 7.5, bold=True)

# ── title ─────────────────────────────────────────────────────────────────
t = s.shapes.add_textbox(Inches(0.3), Inches(0.1), Inches(12.7), Inches(0.5)); p = t.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r = p.add_run(); r.text = "Solution Architecture – To-Be, Reduced Scope (Integration Suite only)  |  Newport News Waterworks"; r.font.size = Pt(20); r.font.bold = False
label(0.3, 0.55, 12.7, "SAP S/4HANA Utilities as commercial system of record · Mueller Sentryx as AMI operational platform · SAP Integration Suite as the only BTP component in scope; AI agent and analytics platform deferred", 9, RGBColor(0x40, 0x40, 0x40))

# ── customer channel (left) ───────────────────────────────────────────────
person(0.55, 1.05, "Customer")
box(0.2, 2.05, 1.55, 0.8, "SEW MyServices", "Customer portal (usage, leak alerts, start/stop)", "existing")
box(0.2, 3.15, 1.55, 0.7, "IVR / Payments", "To be confirmed", "confirm")
box(0.2, 4.15, 1.55, 0.7, "Bill print / e-bill", "To be confirmed", "confirm")
arrow(0.75, 1.75, 0.75, 2.05, "existing", both=True)
arrow(0.97, 3.5, 0.97, 2.85, "potential", both=True)
label(1.0, 2.95, 0.8, "confirm", 6.5, RGBColor(0x60, 0x60, 0x60))
arrow(0.97, 4.5, 0.97, 3.85, "potential", both=True)

# ── SAP core (centre) ─────────────────────────────────────────────────────
box(3.55, 1.0, 2.35, 0.55, "SAP ECC IS-U + CRM", "Current CIS – retired at cutover", "retire", 9)
core = box(3.2, 1.9, 3.05, 2.35, "SAP S/4HANA Utilities", "\n• Customer service · Business partner · Contract account\n• Device management (AMI attributes, AMS SENTRYX)\n• Meter reading orders & results · Validation (VEE, BRFplus)\n• Disconnection documents & orders (status 26 / 27)\n• Billing · Dunning · BPEM · AMI Event Management", "future", 12, top=True)
arrow(4.72, 1.55, 4.72, 1.9, "removed", both=False)
label(4.8, 1.6, 1.2, "migration", 6.5, RGBColor(0xED, 0x7D, 0x31))
person(2.35, 3.35, "CSR / Billing /\nCollections")
arrow(2.85, 3.6, 3.2, 3.6, "existing")
arrow(1.75, 2.45, 3.2, 2.45, "api", both=True)
label(1.8, 2.25, 1.4, "account, usage link, requests (API)", 6.5, RGBColor(0x1F, 0x6F, 0xD0))

# ── BTP (between SAP and Sentryx) ─────────────────────────────────────────
btp = box(6.7, 1.75, 2.2, 2.65, "SAP Integration Suite", "\n• API Management – Sentryx-facing APIs, policies, emergency stop\n• Cloud Integration – 18 iFlows, canonical AMI model, JMS queues, retry, idempotency\n• Integration Advisor – canonical types\n• Event Mesh: optional capability (queues + polling otherwise)", "future", 11, top=True)
note(6.75, 4.45, 2.1, 0.32, "New – replaces files / point-to-point", 7)
note(6.75, 1.25, 2.1, 0.42, "Out of scope: CAP AI agent, HANA Cloud,\nAI Core, Build Process Automation", 6.5)
arrow(6.25, 2.6, 6.7, 2.6, "api", both=True)
label(6.0, 2.35, 0.95, "AMI enterprise\nservices (SOAP)", 6.5, RGBColor(0x1F, 0x6F, 0xD0))
arrow(6.25, 3.5, 6.7, 3.5, "api", both=True)
label(6.0, 3.6, 0.95, "OData / SOAP via\nCloud Connector", 6.5, RGBColor(0x1F, 0x6F, 0xD0))

# ── Sentryx and field (right) ─────────────────────────────────────────────
sx = box(9.4, 1.9, 2.0, 1.9, "Meter Data / Head End", "Mueller Sentryx\n(AWS)\nreads · commands · events\nanalytics · DMA · pressure", "existing", 10)
arrow(8.9, 2.6, 9.4, 2.6, "api", both=True)
label(8.85, 2.3, 0.6, "REST API", 6.5, RGBColor(0x1F, 0x6F, 0xD0))
arrow(8.9, 3.3, 9.4, 3.3, "api", both=True)
label(8.8, 3.4, 0.7, "webhook or\npoll", 6.5, RGBColor(0x1F, 0x6F, 0xD0))
box(11.75, 1.9, 1.35, 0.8, "Mi.Net Network", "900 MHz LoRaWAN\n34 collectors · ~100 repeaters", "existing", 8.5)
arrow(11.4, 2.3, 11.75, 2.3, "existing", both=True)
# meters cluster
for i, (mx, my) in enumerate([(11.8, 1.0), (12.15, 0.95), (12.5, 1.0), (12.85, 0.95), (11.97, 1.35), (12.32, 1.3), (12.67, 1.35)]):
    o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(mx), Inches(my), Inches(0.22), Inches(0.22)); o.fill.solid(); o.fill.fore_color.rgb = RGBColor(0xE2, 0xE2, 0xE2); o.line.color.rgb = RGBColor(0x40, 0x40, 0x40); o.line.width = Pt(0.5); o.shadow.inherit = False
label(11.7, 1.6, 1.45, "133,500 AMI meters · >120k with remote valve", 6.5, bold=True)
arrow(12.4, 1.6, 12.4, 1.9, "existing", both=True)
box(9.4, 4.05, 2.0, 0.55, "Mueller NOC", "24×7 network operations (Mueller service)", "existing", 8.5)
arrow(10.4, 3.8, 10.4, 4.05, "existing", both=True)

# ── field work, GIS, operations (bottom) ──────────────────────────────────
box(3.2, 5.35, 1.6, 0.75, "Clevest", "Field mobile work orders", "existing", 9.5)
arrow(4.0, 4.25, 4.0, 5.35, "altered", both=True)
label(4.05, 4.75, 1.3, "service orders via S/4 APIs\n(integration altered)", 6.5)
box(5.3, 5.35, 1.6, 0.75, "GIS (ESRI)", "Premise / network model", "confirm", 9.5)
arrow(5.55, 4.25, 5.55, 5.35, "file", both=True)
label(5.62, 4.8, 1.2, "premise & asset sync\nfrequency?", 6.5, RED)
arrow(6.9, 5.72, 9.4, 5.72, "potential", both=True)
label(7.1, 5.5, 2.2, "feeder / region for storm mode (potential)", 6.5, RGBColor(0x60, 0x60, 0x60))
box(9.4, 5.35, 2.0, 0.75, "ADMS / OMS / SCADA", "To be confirmed", "confirm", 9.5)
arrow(7.8, 4.4, 9.9, 5.35, "potential", both=False)
label(8.3, 4.62, 1.7, "outage alerts (new, if ADMS exists)", 6.5, RGBColor(0x60, 0x60, 0x60))
box(11.75, 4.4, 1.35, 0.8, "Analytics platform", "Deferred – Sentryx reports + SAP CDS analytics meanwhile", "confirm", 8.5)
def seg(x1, y1, x2, y2, kind="reports"):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = LINE[kind][0]; c.line.width = Pt(1.75); c.line.dash_style = LINE[kind][1]
seg(11.4, 3.6, 12.4, 3.6); arrow(12.4, 3.6, 12.4, 4.4, "reports", both=False)
label(11.5, 3.35, 1.2, "future export (deferred)", 6.5, RGBColor(0xB8, 0x86, 0x00))
seg(5.9, 4.25, 5.9, 5.05); seg(5.9, 5.05, 12.4, 5.05); arrow(12.4, 5.05, 12.4, 5.2, "reports", both=False)
label(6.0, 5.08, 3.4, "future CDS extraction (deferred with the analytics platform)", 6.5, RGBColor(0xB8, 0x86, 0x00), align=PP_ALIGN.LEFT)
box(0.2, 5.35, 1.55, 0.7, "Reporting (Power BI)", "To be confirmed", "confirm", 9)
arrow(1.75, 5.7, 3.2, 5.7, "potential", both=True)
arrow(1.0, 5.35, 1.0, 4.85, "potential")
person(2.2, 5.9, "Field Ops")
arrow(2.6, 6.15, 3.2, 5.9, "existing")

# ── retained / removed integrations callouts ───────────────────────────────
note(2.2, 1.0, 1.25, 0.5, "Files & point-to-point\nSentryx↔ECC removed", 7)
arrow(3.45, 1.25, 3.55, 1.25, "removed")
note(9.45, 1.0, 1.95, 0.5, "Sentryx built-in SAP integration →\nreplaced by BTP APIs", 7)
arrow(10.4, 1.5, 10.4, 1.9, "removed")

# ── legend ────────────────────────────────────────────────────────────────
lg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(6.35), Inches(12.95), Inches(1.05)); lg.fill.background(); lg.line.color.rgb = RGBColor(0x40, 0x40, 0x40); lg.line.width = Pt(0.75); lg.shadow.inherit = False
label(12.2, 6.4, 0.9, "LEGEND", 9, bold=True, align=PP_ALIGN.RIGHT)
lx = 0.35
for kind, txt in [("new", "New System (Current Scope)"), ("existing", "Existing System"), ("future", "Future System")]:
    b = box(lx, 6.45 + 0.3 * ["new", "existing", "future"].index(kind), 0.6, 0.24, "System", "", kind, 7); label(lx + 0.65, 6.47 + 0.3 * ["new", "existing", "future"].index(kind), 1.6, txt, 7, align=PP_ALIGN.LEFT)
lx = 2.7
for i, (kind, txt) in enumerate([("retire", "System to be removed / retired"), ("confirm", "System to be confirmed"), ("transitional", "Transitional / temporary system")]):
    box(lx, 6.45 + 0.3 * i, 0.6, 0.24, "System", "", kind, 7); label(lx + 0.65, 6.47 + 0.3 * i, 1.9, txt, 7, align=PP_ALIGN.LEFT)
lx = 5.3
for i, (kind, txt) in enumerate([("existing", "Existing integration or vendor internal"), ("api", "API-enabled integration (BTP)"), ("file", "File-based integration")]):
    arrow(lx, 6.57 + 0.3 * i, lx + 0.7, 6.57 + 0.3 * i, kind, both=True); label(lx + 0.8, 6.47 + 0.3 * i, 2.2, txt, 7, align=PP_ALIGN.LEFT)
lx = 8.4
for i, (kind, txt) in enumerate([("altered", "Altered integration (re-pointed to S/4)"), ("removed", "Integration to be removed"), ("potential", "Potential integration to be confirmed")]):
    arrow(lx, 6.57 + 0.3 * i, lx + 0.7, 6.57 + 0.3 * i, kind, both=True); label(lx + 0.8, 6.47 + 0.3 * i, 2.3, txt, 7, align=PP_ALIGN.LEFT)
arrow(11.3, 6.87, 12.0, 6.87, "reports", both=False); label(12.1, 6.77, 1.0, "Reports / data exports", 7, align=PP_ALIGN.LEFT)
arrow(11.3, 7.17, 12.0, 7.17, "event", both=True); label(12.1, 7.07, 1.0, "Event Mesh (optional)", 7, align=PP_ALIGN.LEFT)

out = r"C:\Users\jnamm\Downloads\NewPort NewWater works\NNWW_Solution_Architecture_ToBe_ReducedScope.pptx"
prs.save(out); print("saved", out)
