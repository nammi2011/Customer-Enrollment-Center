# -*- coding: utf-8 -*-
"""Client first-meeting deck (Service Cloud V2) following the agreed five-item agenda:
Introductions · Why Service Cloud V2 · Integration and current contact-centre process · ICWeb transition and data · Security and roles.

Usage: python build_uc_scv2_first_meeting_deck.py
"""
import os, datetime
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Client Kickoff", "Utility_Client_SCv2_First_Meeting_Deck_v1.0.pptx")
LOGO = os.path.join(os.path.expanduser("~"), "OneDrive", "Documents", "SAP Standard Material", "Nammiai Templates", "Logo", "logo_banner.png")
DATE = datetime.date.today().strftime("%d %B %Y")

FONT = "Segoe UI"
DARK, GREEN, ACC, BODY, MUTED, LIGHT, BAND, WHITE = (RGBColor(0x0F, 0x3D, 0x2A), RGBColor(0x0F, 0x51, 0x32), RGBColor(0x17, 0x7A, 0x42), RGBColor(0x1C, 0x1F, 0x1D),
                                                    RGBColor(0x4A, 0x55, 0x50), RGBColor(0xF7, 0xF8, 0xF5), RGBColor(0xED, 0xF2, 0xEC), RGBColor(0xFF, 0xFF, 0xFF))
BLUE, AMBER, GREY = RGBColor(0x2F, 0x5F, 0x8F), RGBColor(0xC0, 0x7A, 0x12), RGBColor(0x6B, 0x71, 0x6D)
FOOT = "Utility Client · SAP Service Cloud V2 · First meeting with Customer Service"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
N = [0]


def base(bg=LIGHT):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb = bg
    N[0] += 1
    return s


def text(s, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=None):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    for i, p in enumerate(paras):
        if isinstance(p, str):
            p = (p, 14, False, BODY)
        t, size, bold, color = (list(p) + [14, False, BODY])[:4]
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align:
            para.alignment = align
        r = para.add_run(); r.text = t
        r.font.size, r.font.bold, r.font.name = Pt(size), bold, FONT
        r.font.color.rgb = color
        para.space_after = Pt(4)
    return tb


def slide(title, eyebrow, notes):
    s = base()
    text(s, 0.6, 0.28, 12, 0.35, [(eyebrow.upper(), 11, True, ACC)])
    text(s, 0.6, 0.55, 12.1, 0.75, [(title, 26 if len(title) <= 56 else 22, True, GREEN)])
    ln = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.3), Inches(12.1), Inches(0.03))
    ln.fill.solid(); ln.fill.fore_color.rgb = ACC; ln.line.fill.background()
    text(s, 0.6, 7.0, 10.5, 0.3, [(FOOT, 9, False, MUTED)])
    text(s, 12.0, 7.0, 0.7, 0.3, [(str(N[0]), 9, False, MUTED)])
    s.notes_slide.notes_text_frame.text = notes
    return s


def table(s, x, y, w, headers, rows, widths, size=12, row_h=0.4):
    shp = s.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(row_h * (len(rows) + 1)))
    tbl = shp.table
    tot = sum(widths)
    for j, wd in enumerate(widths):
        tbl.columns[j].width = Inches(w * wd / tot)
    for i in range(len(rows) + 1):
        tbl.rows[i].height = Inches(row_h)
        for j in range(len(headers)):
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.07); c.margin_top = c.margin_bottom = Inches(0.03)
            c.text = headers[j] if i == 0 else str(rows[i - 1][j])
            for p in c.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size, r.font.name, r.font.bold = Pt(size), FONT, i == 0
                    r.font.color.rgb = WHITE if i == 0 else BODY
            c.fill.solid(); c.fill.fore_color.rgb = GREEN if i == 0 else (BAND if i % 2 == 0 else WHITE)
    return shp


def card(s, x, y, w, h, title, lines, size=13, bar=ACC):
    box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    box.adjustments[0] = 0.05
    box.fill.solid(); box.fill.fore_color.rgb = WHITE; box.line.color.rgb = RGBColor(0xD5, 0xDE, 0xD6)
    b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.08))
    b.fill.solid(); b.fill.fore_color.rgb = bar; b.line.fill.background()
    text(s, x + 0.15, y + 0.15, w - 0.3, h - 0.25, [(title, 15, True, GREEN)] + [(f"• {l}", size, False, BODY) for l in lines])


def node(s, x, y, w, h, title, sub, edge, fill=WHITE, dashed=False):
    b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    b.adjustments[0] = 0.1
    b.fill.solid(); b.fill.fore_color.rgb = fill
    b.line.color.rgb = edge; b.line.width = Pt(1.75)
    if dashed:
        b.line.dash_style = 4
    tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.08)
    for i, (t, sz, bold, col) in enumerate([(title, 13, True, edge)] + [(l, 10.5, False, BODY) for l in sub]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = t
        r.font.size, r.font.bold, r.font.name, r.font.color.rgb = Pt(sz), bold, FONT, col
    return (x, y, w, h)


def arrow(s, a, b, label="", both=False, side="h"):
    (x1, y1, w1, h1), (x2, y2, w2, h2) = a, b
    if side == "h":
        sx, sy, ex, ey = x1 + w1, y1 + h1 / 2, x2, y2 + h2 / 2
    else:
        sx, sy, ex, ey = x1 + w1 / 2, y1 + h1, x2 + w2 / 2, y2
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(sx), Inches(sy), Inches(ex), Inches(ey))
    c.line.color.rgb = MUTED; c.line.width = Pt(1.5)
    ln = c.line._get_or_add_ln()
    ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))
    if both:
        ln.append(ln.makeelement(qn("a:headEnd"), {"type": "triangle", "w": "med", "len": "med"}))
    if label:
        if side == "h":
            text(s, min(sx, ex), min(sy, ey) - 0.62, abs(ex - sx), 0.6, [(label, 9.5, False, MUTED)], anchor=MSO_ANCHOR.BOTTOM, align=PP_ALIGN.CENTER)
        else:
            text(s, sx + 0.08, sy, 2.6, abs(ey - sy), [(label, 9.5, False, MUTED)], anchor=MSO_ANCHOR.MIDDLE)


# ------------------------------------------------------------------ 1 cover
s = base(DARK)
plate = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(0.6), Inches(4.3), Inches(1.15))
plate.fill.solid(); plate.fill.fore_color.rgb = LIGHT; plate.line.fill.background()
if os.path.exists(LOGO):
    s.shapes.add_picture(LOGO, Inches(0.85), Inches(0.72), height=Inches(0.9))
text(s, 0.7, 2.6, 12, 0.4, [("UTILITY CLIENT · SAP SERVICE CLOUD V2", 13, True, RGBColor(0x9F, 0xD3, 0xB0))])
text(s, 0.7, 3.05, 12, 1.4, [("Service Cloud V2 for Customer Service", 36, True, WHITE)])
text(s, 0.7, 4.4, 12, 0.6, [("First meeting with the Customer Service team", 20, False, RGBColor(0xD6, 0xE7, 0xDB))])
text(s, 0.7, 6.4, 12, 0.5, [(DATE, 13, False, RGBColor(0xBF, 0xD8, 0xC8))])
s.notes_slide.notes_text_frame.text = "Welcome. Purpose: get to know each other, share the direction, and agree what we need from each other before the workshops."

# ------------------------------------------------------------------ 2 agenda
s = slide("Agenda", "Today", "Times are a guide for a 90-minute session; spend the most time on the City's pain points and today's contact-centre process.")
AG = [("1", "Introductions", "Roles, key contacts and objectives for the session", "10 min"),
      ("2", "Why Service Cloud V2", "What changes for agents; the City's pain points", "25 min"),
      ("3", "Integration and current contact-centre process", "How it works today; target integration approach", "25 min"),
      ("4", "ICWeb transition and data", "Replicated master data; interaction history to carry forward", "15 min"),
      ("5", "Security and roles", "Single sign-on; business roles; separation of duties", "10 min"),
      ("", "Decisions and next steps", "", "5 min")]
table(s, 0.6, 1.6, 12.1, ["#", "Topic", "What we cover", "Time"], [list(a) for a in AG], [0.5, 4.2, 6.2, 1.2], size=14, row_h=0.62)

# ------------------------------------------------------------------ 3 introductions
s = slide("Introductions", "1 · Introductions", "Go round the table. Capture names and contact details in the table; confirm who decides for each area.")
table(s, 0.6, 1.6, 7.9, ["Area", "City contact", "Role / decides on"], [
    ["Customer Service lead", "", ""], ["Contact-centre manager", "", ""], ["Supervisors", "", ""], ["Billing / back office", "", ""],
    ["Field services", "", ""], ["City IT / identity", "", ""], ["Zoom / telephony owner", "", ""]], [2.6, 2.4, 2.9], size=12, row_h=0.5)
card(s, 8.8, 1.6, 3.9, 2.35, "Integrator team", ["Engagement lead", "Solution architect", "Service Cloud functional lead", "Integration lead"], size=12)
card(s, 8.8, 4.15, 3.9, 2.45, "Objectives for today", ["Shared view of goals and pain points", "Understand today's contact centre", "Agree data and access approach", "Named contacts and next steps"], size=12)

# ------------------------------------------------------------------ 4 why SCv2
s = slide("Why Service Cloud V2", "2 · Why Service Cloud V2",
          "Service Cloud V2 with the Utilities add-on replaces ICWeb as the agent desktop. S/4HANA 2025 stays the system of record: Service Cloud reads and updates it through SAP-delivered integration.")
text(s, 0.6, 1.5, 12.1, 0.6, [("Service Cloud V2 with the Utilities add-on replaces ICWeb as the agent desktop. SAP S/4HANA 2025 remains the system of record.", 15, False, BODY)])
FEAT = [("360° customer view", ["Account, contract accounts, premises, services, balances and history on one screen"]),
        ("Guided move-in / move-out", ["Step-by-step with a dry run before submit; deposit and final account"]),
        ("Cases with service levels", ["Categories, routing, escalation and due dates you can measure"]),
        ("Phone and e-mail in one workspace", ["Calls and e-mails land on the customer; every contact on the timeline"]),
        ("Built-in AI assistance", ["Summaries, suggested replies and knowledge while the agent works"])]
for i, (t, l) in enumerate(FEAT):
    card(s, 0.6 + i * 2.46, 2.25, 2.3, 2.0, t, l, size=11.5)
a = node(s, 1.2, 4.9, 3.6, 1.3, "SAP Service Cloud V2", ["Agent desktop · front office"], ACC)
b = node(s, 8.5, 4.9, 3.6, 1.3, "SAP S/4HANA 2025", ["System of record: customers, accounts, billing, devices"], BLUE)
arrow(s, a, b, "SAP-delivered integration (read and update)", both=True)

# ------------------------------------------------------------------ 5 pain points
s = slide("Your pain points today", "2 · Why Service Cloud V2",
          "Ask for today's figures if known; otherwise agree who can provide them. These become the success measures for the project.")
table(s, 0.6, 1.6, 12.1, ["Measure", "Today", "Target", "What drives it today?"], [
    ["Call volume (per month, peak periods)", "", "", ""], ["Average handle time", "", "", ""], ["First-contact resolution", "", "", ""],
    ["Repeat contacts / call-backs", "", "", ""], ["Time to train a new agent", "", "", ""], ["Other: ________________", "", "", ""]], [3.6, 1.8, 1.8, 4.9], size=13, row_h=0.6)
text(s, 0.6, 6.0, 12.1, 0.8, [("Questions: Where do agents lose the most time? Which call types are hardest to resolve on the first call?", 13, False, MUTED)])

# ------------------------------------------------------------------ 6 current process
s = slide("How the contact centre works today", "3 · Integration and current process",
          "Let the City walk through a typical call end to end. Note systems, hand-offs and workarounds; these shape the design workshops.")
table(s, 0.6, 1.6, 7.4, ["Topic", "Today (City)"], [
    ["Channels (phone, e-mail, portal, chat)", ""], ["IVR and call routing", ""], ["Customer identification", ""], ["Logging the contact", ""],
    ["Hand-offs to billing / field", ""], ["Follow-up and call-backs", ""], ["Reporting and supervision", ""]], [3.2, 4.2], size=12, row_h=0.55)
card(s, 8.3, 1.6, 4.4, 4.95, "Walk us through", ["A move-in request", "A high-bill call", "A service problem that needs a field visit", "What happens after the call", "Workarounds and spreadsheets in use"], size=13)

# ------------------------------------------------------------------ 7 target integration
s = slide("Target integration approach", "3 · Integration and current process",
          "Principle: SAP-delivered integration packages first; custom integration only where no package exists. Zoom provides screen-pop, automatic call logging and the recording link. AMI data reaches agents through S/4HANA MDM, not directly from Sentryx.")
text(s, 0.6, 1.45, 12.1, 0.5, [("SAP-delivered integration packages first; custom integration only where none exists.", 14, True, GREEN)])
z = node(s, 0.6, 2.4, 2.9, 1.5, "Zoom IVR / Contact Center", ["Calls and IVR"], AMBER)
sc = node(s, 5.0, 2.4, 3.3, 1.5, "SAP Service Cloud V2", ["Agent desktop"], ACC)
s4 = node(s, 9.8, 2.4, 2.9, 1.5, "SAP S/4HANA 2025", ["Customers, accounts, billing, MDM"], BLUE)
sx = node(s, 9.8, 5.0, 2.9, 1.2, "Sentryx (AMI)", ["Meter data"], GREY, fill=LIGHT, dashed=True)
arrow(s, z, sc, "Screen-pop · automatic call logging · recording link")
arrow(s, sc, s4, "SAP-delivered packages", both=True)
c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(11.25), Inches(5.0), Inches(11.25), Inches(3.9))
c.line.color.rgb = MUTED; c.line.width = Pt(1.5)
ln = c.line._get_or_add_ln(); ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))
text(s, 8.0, 4.15, 3.15, 0.8, [("AMI data via S/4HANA MDM – not directly from Sentryx", 10, False, MUTED)], align=PP_ALIGN.RIGHT)
text(s, 0.6, 4.6, 7.0, 2.0, [("What agents get", 13, True, GREEN), ("• The caller's account opens automatically", 12, False, BODY), ("• Every call logged on the timeline without typing", 12, False, BODY),
                             ("• One click to the call recording", 12, False, BODY), ("• Meter and usage information from S/4HANA", 12, False, BODY)])

# ------------------------------------------------------------------ 8 ICWeb transition and data
s = slide("ICWeb transition and data", "4 · ICWeb transition and data",
          "Master data is replicated from S/4HANA – no migration of customers, accounts or premises. The decision for today is how much interaction history to bring forward.")
table(s, 0.6, 1.6, 6.0, ["Data", "Approach"], [["Customers (business partners)", "Replicated from S/4HANA"], ["Contract accounts", "Replicated from S/4HANA"],
                                              ["Premises and services", "Replicated from S/4HANA"], ["Billing, payments, devices", "Read from S/4HANA – stays there"],
                                              ["ICWeb interaction history", "To decide"]], [2.9, 3.1], size=12, row_h=0.55)
table(s, 6.9, 1.6, 5.8, ["Interaction history option", "City choice"], [["No migration – ICWeb read-only for look-ups", ""], ["Last 12 months", ""], ["Last 24 months", ""], ["Other period: ______", ""]],
      [4.2, 1.6], size=12, row_h=0.55)
text(s, 6.9, 4.6, 5.8, 1.9, [("Also agree", 13, True, GREEN), ("• Channels to carry forward (phone, e-mail, letters, portal)", 12, False, BODY),
                             ("• Open cases at cutover: finish in ICWeb or move", 12, False, BODY), ("• How long ICWeb stays available read-only", 12, False, BODY)])

# ------------------------------------------------------------------ 9 security and roles
s = slide("Security and roles", "5 · Security and roles",
          "Single sign-on through the City directory. Business roles per job; separation of duties checked manually at role assignment.")
idp = node(s, 0.6, 1.8, 3.0, 1.2, "City directory", ["User identities"], BLUE)
ids = node(s, 4.6, 1.8, 3.4, 1.2, "Single sign-on", ["SAP Cloud Identity Services"], ACC)
sc = node(s, 9.0, 1.8, 3.7, 1.2, "Service Cloud V2", ["One login for agents"], ACC)
arrow(s, idp, ids); arrow(s, ids, sc)
table(s, 0.6, 3.5, 12.1, ["Business role", "Typical access", "City input"], [
    ["Agent", "Customer view, moves, cases, phone and e-mail, knowledge", ""], ["Supervisor", "Agent access plus queues, reassignment, dashboards", ""],
    ["Back office", "Cases routed to billing / collections / field; links to S/4HANA", ""]], [2.0, 6.8, 3.3], size=12, row_h=0.5)
text(s, 0.6, 5.7, 12.1, 0.9, [("Separation of duties: role requests are checked manually against agreed conflict rules (for example, requesting and approving a credit) before assignment.", 12, False, MUTED)])

# ------------------------------------------------------------------ 10 decisions and next steps
s = slide("Decisions and next steps", "Close-out", "Read back decisions and owners; confirm the date for the first design workshop.")
table(s, 0.6, 1.6, 12.1, ["#", "Decision / action", "Owner", "Due"], [
    ["1", "Success measures and current figures (calls, handle time, first-contact resolution)", "", ""],
    ["2", "Zoom integration contact and available options", "", ""],
    ["3", "Interaction history to carry forward (period and channels)", "", ""],
    ["4", "Identity contact for single sign-on", "", ""],
    ["5", "Role owners and separation-of-duties rules", "", ""],
    ["6", "Date for the design workshop kickoff", "", ""]], [0.5, 8.2, 2.0, 1.4], size=13, row_h=0.55)
text(s, 0.6, 5.7, 12.1, 0.8, [("We will send the information request workbook after the meeting.", 13, False, MUTED)])

os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT)
print(OUT, len(prs.slides), "slides")
