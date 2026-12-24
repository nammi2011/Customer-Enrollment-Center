# -*- coding: utf-8 -*-
"""Closing slide deck (wrap-up, next steps, Q&A) for the Utility Client SCv2 New Services demo (builder e-mail to customer move-in, tenant my1000733).
Companion to Demo/Utility_Client_SCv2_New_Services_Demo_Script_v1.1.docx. Internal (HCLTech) audience.
Usage: python -P tools/build_uc_scv2_new_services_demo_closing_deck.py
"""
import os, re, sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
VER, DATE = "1.1", "24 December 2026"
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "New Service", "Demo",
                   f"Utility_Client_SCv2_New_Services_Demo_Closing_Deck_v{VER}.pptx")
LOGO = os.path.join(os.path.expanduser("~"), "OneDrive", "Documents", "SAP Standard Material", "Nammiai Templates", "Logo", "logo_banner.png")
FORBID = re.compile(r"nnww|newport|waterworks|miportal|cityworks|sentryx|clevest|hrsd|jcsa", re.I)

FONT = "Segoe UI"
DARK, GREEN, ACC, BODY, MUTED = (RGBColor(0x0F, 0x3D, 0x2A), RGBColor(0x0F, 0x51, 0x32), RGBColor(0x17, 0x7A, 0x42),
                                 RGBColor(0x1C, 0x1F, 0x1D), RGBColor(0x4A, 0x55, 0x50))
LIGHT, TINT, WHITE, MINT = RGBColor(0xF7, 0xF8, 0xF5), RGBColor(0xE6, 0xF0, 0xE8), RGBColor(0xFF, 0xFF, 0xFF), RGBColor(0xB9, 0xDC, 0xC4)
AMBER, AMBER_T, GREY_T = RGBColor(0x9A, 0x5B, 0x0B), RGBColor(0xFB, 0xF0, 0xDD), RGBColor(0xEC, 0xEE, 0xEC)
FOOT = f"Utility Client  |  SCv2 New Services demo  |  tenants my1003362 + my1000733  |  Internal (HCLTech)  |  v{VER}"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
N = [0]
TEXTS = []


def base(bg=LIGHT):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb = bg
    N[0] += 1
    return s


NBH = "\u2011"


def nb(t):
    """Keep IDs, e-mail and the mandatory star together on one line."""
    t = re.sub(r"\b(VAL|AP|AF|MSH)-NSV-", lambda m: m.group(1) + NBH + "NSV" + NBH, t)
    return t.replace("e-mail", "e" + NBH + "mail").replace(" *", "\u00a0*")


def text(s, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, align=None, name=None):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05); tf.margin_top = tf.margin_bottom = Inches(0.03)
    for i, p in enumerate(paras):
        if isinstance(p, str):
            p = (p, 14, False, BODY)
        t, size, bold, color = (list(p) + [14, False, BODY])[:4]
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align:
            para.alignment = align
        r = para.add_run(); r.text = nb(t); TEXTS.append(t)
        r.font.size, r.font.bold, r.font.name = Pt(size), bold, FONT
        r.font.color.rgb = color
        para.space_after = Pt(4)
    return tb


def card(s, x, y, w, h, fill=WHITE, line=None, shape=MSO_SHAPE.ROUNDED_RECTANGLE, name=None):
    c = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        c.name = name
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        c.adjustments[0] = 0.08
    c.fill.solid(); c.fill.fore_color.rgb = fill
    if line is None:
        c.line.fill.background()
    else:
        c.line.color.rgb = line; c.line.width = Pt(1)
    c.shadow.inherit = False
    return c


def badge(s, x, y, d, label, fill=GREEN, color=WHITE, size=14):
    c = card(s, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL)
    tf = c.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = label; r.font.size = Pt(size); r.font.bold = True; r.font.name = FONT; r.font.color.rgb = color
    return c


def slide(title, eyebrow, notes):
    s = base()
    text(s, 0.6, 0.3, 12, 0.35, [(eyebrow.upper(), 11, True, ACC)])
    text(s, 0.6, 0.6, 12.1, 0.8, [(title, 30, True, GREEN)], name="Title")
    text(s, 0.6, 7.02, 10.8, 0.3, [(FOOT, 9, False, MUTED)])
    text(s, 12.0, 7.02, 0.7, 0.3, [(str(N[0]), 9, False, MUTED)], align=PP_ALIGN.RIGHT)
    s.notes_slide.notes_text_frame.text = notes; TEXTS.append(notes)
    return s


def notes(s, t):
    s.notes_slide.notes_text_frame.text = t; TEXTS.append(t)


# 1 Divider ----------------------------------------------------------------------------------------------
s = base(DARK)
text(s, 0.6, 2.3, 12, 0.5, [("WRAP-UP  |  MINUTES 39-45", 14, True, MINT)])
text(s, 0.6, 2.85, 12, 1.2, [("What we saw today", 44, True, WHITE)], name="Title")
text(s, 0.6, 4.1, 11.5, 1.0, [("One request, one flow, from the builder e-mail to the customer move-in.", 20, False, MINT)])
notes(s, "Switch back from the tenant to the slides. Closing line: One request, one flow, from the builder e-mail to the customer move-in. "
         "Service Cloud guides the team. S/4HANA and WMIS do the back-office work. "
         "Keep slides 2-6 to about 2 minutes so that questions start by minute 41.")

# 2 Recap of the six acts ---------------------------------------------------------------------------------
s = slide("From builder e-mail to customer move-in in one flow", "Recap",
          "Walk the six acts in one sentence each. Point out the two gates: the payment gate on step 13 and the completion gate on step 20. "
          "S/4HANA steps were talk track, with fictitious numbers typed on the case. If Plan B was used, say which acts came from screenshots.")
acts = [("Act 1", "E-mail to case", "The builder e-mail created a New service case (ZNSV) by itself in my1003362. In my1000733 the team got an in-app notice."),
        ("Act 2", "Intake", "Request, applicant, premise and research recorded, with TMD help on the steps."),
        ("Act 3", "Fee sheet", "A check (VAL-NSV-01) stopped the fee sheet. The fee deviation goes to the processor's manager (AP-NSV-01)."),
        ("Act 4", "Payment", "Fee posting shown as talk track. Stage Paid sent the notice to release the order."),
        ("Act 5", "Construction", "The payment gate opened. NSI order, tap data and WMIS work order on the case."),
        ("Act 6", "Move-in", "'Move-in due' notice, move-in (talk track), completion gate (step 20), case complete.")]
for i, (a, h, d) in enumerate(acts):
    col, row = i % 3, i // 3
    x, y = 0.6 + col * 4.1, 1.75 + row * 2.55
    card(s, x, y, 3.85, 2.3, fill=WHITE, line=TINT)
    badge(s, x + 0.25, y + 0.3, 0.7, str(i + 1), size=16)
    text(s, x + 1.1, y + 0.25, 2.6, 0.8, [(a.upper(), 11, True, ACC), (h, 18, True, GREEN)], anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.25, y + 1.2, 3.4, 1.05, [(d, 13, False, BODY)])

# 3 Value ---------------------------------------------------------------------------------------------------
s = slide("What this gives the New Services team", "Value",
          "Keep this short. The point: the case is the single place for the request, the steps guide the work, "
          "and the gates and checks stop the common mistakes before they reach the back office.")
vals = [("One place", "The case holds the request, fee, payment, construction and move-in. Everyone sees the same stage."),
        ("Guided work", "20 steps in 5 phases. Help text names the TMD Dashboard action and the SOP section to use."),
        ("Built-in control", "Payment gate, completion gate, three checks and five approval rules are built to catch the usual mistakes. Full test still to come."),
        ("Team awareness", "In-app notices to the responsible team when a case is created, paid, installed or cancelled. Customer e-mails come later.")]
for i, (h, d) in enumerate(vals):
    col, row = i % 2, i // 2
    x, y = 0.6 + col * 6.15, 1.75 + row * 2.55
    card(s, x, y, 5.95, 2.3, fill=WHITE, line=TINT)
    badge(s, x + 0.3, y + 0.3, 0.6, str(i + 1), size=15)
    text(s, x + 1.1, y + 0.3, 4.6, 0.6, [(h, 18, True, GREEN)], anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.3, y + 1.05, 5.4, 1.2, [(d, 14, False, BODY)])

# 4 Honest scope and known gaps ------------------------------------------------------------------------------
s = slide("Honest scope: what is not done yet", "Real vs simulated",
          "S/4HANA and WMIS were talk track: the mashups point to a placeholder host and the numbers were typed on the case. "
          "The three known gaps are design fixes. The untested items need a full dry run before anyone relies on them.")
cols = [("Talk track today", AMBER, AMBER_T, ["S/4HANA: fee posting, contract account, NSI order, move-in, meter",
                                              "All mashups (MSH-NSV-01, 03, 04, 05, 08) on a placeholder host", "WMIS work order number in a note",
                                              "Fee dates and stage typed by hand", "E-mail channel only in my1003362; category and team set by hand",
                                              "Customer e-mails: 6 templates, no outbound sender"]),
        ("Known gaps (design fixes)", RGBColor(0x9B, 0x2C, 0x2C), RGBColor(0xF9, 0xE6, 0xE4),
         ["Layout: colleague layout ZCL1 wins today, so the New Service fields and TMD section do not show", "Approval reason 'None' passes VAL-NSV-01", "VAL-NSV-01 and step 13 check the reason, not the approval result",
          "AF-NSV-08 cancels without checking payment"]),
        ("Not yet tested at runtime", MUTED, GREY_T, ["Approval start, approve and reject", "Steps 13-20, including the step 20 gate",
                                                      "VAL-NSV-02 move-in check", "VAL-NSV-03 with an empty category", "Delivery of the in-app notices"])]
for i, (h, hc, fill, items) in enumerate(cols):
    x = 0.6 + i * 4.1
    card(s, x, 1.75, 3.85, 4.95, fill=fill)
    text(s, x + 0.25, 1.9, 3.4, 0.6, [(h, 18, True, hc)])
    text(s, x + 0.25, 2.55, 3.4, 4.1, [("•  " + it, 13, False, BODY) for it in items])

# 5 Next steps ---------------------------------------------------------------------------------------------------
s = slide("Next steps before go-live", "Roadmap",
          "Owners are roles, not names. Items 1 and 2 come first: without the layout fix the New Service fields do not show, "
          "and without the dry run we cannot rely on the approvals and the completion gate.")
rows = [("1", "Layout by role: NewServiceCaseLayout wins for New Services users", "Tenant admin + layout owner", "Fields and TMD section show at runtime"),
        ("2", "Full dry run: approvals, steps 13-20, VAL-NSV-02, notices", "SCv2 team", "Prove the untested parts"),
        ("3", "Outbound e-mail sender, customer e-mails AF-NSV-01, 03, 05, step 21", "Tenant admin", "Builder gets e-mails without manual work"),
        ("4", "E-mail channel with Case Type ZNSV in the project tenant (proven in my1003362)", "Tenant admin and project lead", "Real mailbox, category and New Services team"),
        ("5", "Approver users and second approvers (Accounting)", "Business and security", "Real approval routing"),
        ("6", "Real S/4HANA host; confirm TMD app (replaces ZTMD_TBC)", "S/4HANA team", "Mashups open real data"),
        ("7", "Fix known gaps: approval-result checks, AF-NSV-08 payment check", "SCv2 team", "Stronger control"),
        ("8", "WMIS integration; End Customer role and order number fields", "Integration team", "Later release")]
hdr = [("#", 0.5), ("Item", 6.3), ("Owner (role)", 2.5), ("Why", 2.85)]
x = 0.6
for h, w in hdr:
    card(s, x, 1.7, w - 0.04, 0.5, fill=GREEN, shape=MSO_SHAPE.RECTANGLE)
    text(s, x + 0.08, 1.72, w - 0.2, 0.46, [(h, 13, True, WHITE)], anchor=MSO_ANCHOR.MIDDLE)
    x += w
for r, row in enumerate(rows):
    y, x = 2.25 + r * 0.58, 0.6
    for c, (h, w) in enumerate(hdr):
        card(s, x, y, w - 0.04, 0.54, fill=WHITE if r % 2 == 0 else TINT, shape=MSO_SHAPE.RECTANGLE)
        text(s, x + 0.08, y + 0.02, w - 0.2, 0.5, [(row[c], 13, c == 0, BODY if c else GREEN)], anchor=MSO_ANCHOR.MIDDLE)
        x += w

# 6 Decisions ------------------------------------------------------------------------------------------------------
s = slide("Decisions we need", "Open points",
          "Ask for an owner and a date for each decision. These block items 3, 4, 5 and 6 of the roadmap; the step 20 decision affects items 2 and 7.")
decs = [("TMD Dashboard app", "Which S/4HANA app or transaction opens the TMD Dashboard? It replaces the placeholder ZTMD_TBC in MSH-NSV-08."),
        ("E-mail sender and mailbox", "Which sender address sends the customer e-mails, and which mailbox receives builder requests for the channel?"),
        ("Approval rules", "Thresholds for fee deviations, and who approves after the processor's manager (for example Accounting)."),
        ("Step 20 for special cases", "Information-only, flow test, demo and adjustment cases may have no installation. Should the step 20 gate apply to them?")]
for i, (h, d) in enumerate(decs):
    col, row = i % 2, i // 2
    x, y = 0.6 + col * 6.15, 1.75 + row * 2.55
    card(s, x, y, 5.95, 2.3, fill=WHITE, line=TINT)
    badge(s, x + 0.3, y + 0.3, 0.6, "?", fill=AMBER, size=18)
    text(s, x + 1.1, y + 0.3, 4.6, 0.6, [(h, 18, True, GREEN)], anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.3, y + 1.05, 5.4, 1.2, [(d, 14, False, BODY)])

# 7 Questions -------------------------------------------------------------------------------------------------------
s = base(DARK)
text(s, 0.6, 1.4, 12, 0.5, [("QUESTIONS  |  MINUTES 41-45", 14, True, MINT)])
text(s, 0.6, 1.95, 12, 1.2, [("Questions?", 48, True, WHITE)], name="Title")
text(s, 0.6, 3.2, 11.5, 0.6, [("Topics people usually ask about:", 18, False, MINT)])
topics = ["S/4HANA integration", "Customer e-mails", "Approvals", "TMD Dashboard", "WMIS", "Self Service Portal", "Go-live readiness"]
x, y = 0.6, 4.0
for t in topics:
    w = 0.45 + 0.12 * len(t)
    if x + w > 12.7:
        x, y = 0.6, y + 0.85
    c = card(s, x, y, w, 0.6, fill=GREEN)
    text(s, x, y + 0.05, w, 0.5, [(t, 15, True, WHITE)], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    x += w + 0.25
notes(s, "Use the Q&A table in section 7 of the demo script. Short answers: S/4HANA is not connected in this demo (placeholder host). "
         "Customer e-mails need an outbound sender. AP-NSV-01 goes to the processor's manager; second approvers are not built. "
         "The TMD Dashboard is a placeholder mashup. WMIS work order number is a note on the case. Self-Service is No on ZNSV today. "
         "Before go-live: layout by role, e-mail channel and sender, approver users, the real S/4HANA host, and a full test of steps 13-20.")

# 8 Thank you -----------------------------------------------------------------------------------------------------------
s = base(DARK)
card(s, 0.6, 0.55, 3.0, 0.95, fill=WHITE)
if os.path.exists(LOGO):
    s.shapes.add_picture(LOGO, Inches(0.75), Inches(0.68), height=Inches(0.7))
text(s, 0.6, 2.5, 12, 1.2, [("Thank you", 48, True, WHITE)], name="Title")
text(s, 0.6, 3.7, 11.5, 1.0, [("Service Cloud guides the team. S/4HANA and WMIS do the back-office work.", 20, False, MINT)])
text(s, 0.6, 6.3, 12, 0.6, [(f"SCv2 project team  |  Utility Client  |  Act 1 tenant my1003362, Acts 2-6 tenant my1000733  |  {DATE}  |  Internal (HCLTech)", 13, False, WHITE)])
notes(s, "Thank the audience. Point to the demo script and the opening and closing decks in the Demo folder for anyone who wants to rerun the demo.")

hits = FORBID.findall(" ".join(TEXTS))
if hits:
    sys.exit(f"forbidden names: {sorted(set(hits))}")
cp = prs.core_properties
cp.author = cp.last_modified_by = "SCv2 project team"; cp.title = "SCv2 New Services demo - closing deck"
prs.save(OUT)
print(OUT, "| slides", N[0])
