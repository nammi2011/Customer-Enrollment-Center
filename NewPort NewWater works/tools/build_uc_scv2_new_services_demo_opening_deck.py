# -*- coding: utf-8 -*-
"""Opening slide deck for the Utility Client SCv2 New Services demo (builder e-mail to customer move-in, tenant my1000733).
Companion to Demo/Utility_Client_SCv2_New_Services_Demo_Script_v1.1.docx. Internal (HCLTech) audience.
Usage: python -P tools/build_uc_scv2_new_services_demo_opening_deck.py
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
                   f"Utility_Client_SCv2_New_Services_Demo_Opening_Deck_v{VER}.pptx")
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


# 1 Title -------------------------------------------------------------------------------------------
s = base(DARK)
card(s, 0.6, 0.55, 3.0, 0.95, fill=WHITE)
if os.path.exists(LOGO):
    s.shapes.add_picture(LOGO, Inches(0.75), Inches(0.68), height=Inches(0.7))
text(s, 0.6, 2.2, 11.5, 0.4, [("LIVE DEMO  |  SAP SERVICE CLOUD VERSION 2", 13, True, MINT)])
text(s, 0.6, 2.65, 11.8, 1.9, [("New Services: from builder e-mail", 44, True, WHITE), ("to customer move-in", 44, True, WHITE)], name="Title")
text(s, 0.6, 4.65, 11.5, 0.5, [("One new water service request, one guided case, five phases.", 20, False, MINT)])
text(s, 0.6, 6.3, 12, 0.6, [(f"Utility Client  |  Act 1 tenant my1003362, Acts 2-6 tenant my1000733  |  {DATE}  |  Internal (HCLTech)", 13, False, WHITE)])
s.notes_slide.notes_text_frame.text = (
    "Opening line: Today we follow one new water service from the first builder e-mail to the day the customer moves in. "
    "Act 1 runs in tenant my1003362, where the New Services e-mail channel is built. From Act 2 on we continue in tenant my1000733, where the full New Services build is. "
    "In my1003362 the e-mail case gets the demo account Alpha Center; in my1000733, 'Test Account' is used as the builder, TEST Builder Homes LLC. "
    "Where S/4HANA does the work, I will say so and record the result on the case. "
    "If the layout check (P1) was no-go: say now that Acts 3-6 run from screenshots (Plan B).")
TEXTS.append(s.notes_slide.notes_text_frame.text)

# 2 Why / numbers ----------------------------------------------------------------------------------
s = slide("One request, one case, every team on the same page", "Why we built it",
          "Today a new service touches the New Services team, engineering, accounting, field crews and billing. "
          "In Service Cloud it is one case of type ZNSV. The case flow tells each person the next step and stops the case "
          "when something is missing. We will see all of it live in the next 40 minutes.")
stats = [("1", "case", "Case type ZNSV 'New service' holds the whole request"), ("5", "phases", "Intake, Fee, Payment, Construction, Move-in"),
         ("20", "guided steps", "Six are mandatory, with built-in checks"), ("6", "acts", "A 45-minute live walk-through")]
for i, (big, unit, sub) in enumerate(stats):
    x = 0.6 + i * 3.1
    card(s, x, 1.75, 2.85, 2.6, fill=WHITE, line=TINT)
    text(s, x + 0.25, 1.95, 2.4, 1.1, [(big, 60, True, GREEN)])
    text(s, x + 0.25, 3.0, 2.4, 0.45, [(unit, 20, True, ACC)])
    text(s, x + 0.25, 3.45, 2.4, 0.85, [(sub, 13, False, MUTED)])
card(s, 0.6, 4.75, 12.15, 1.9, fill=TINT)
text(s, 0.9, 4.9, 11.6, 1.7, [
    ("What the audience will see", 16, True, GREEN),
    ("The guided case flow and the New service stage at every milestone.", 15, False, BODY),
    ("Checks that stop mistakes, a fee deviation approval and in-app notices to the team.", 15, False, BODY),
    ("The TMD Dashboard placeholder that opens S/4HANA technical master data from the case.", 15, False, BODY)])

# 3 Story ----------------------------------------------------------------------------------------------
s = slide("The story: a builder asks for a new water service", "The story we follow",
          "Read the e-mail out loud. All names, addresses and numbers are fictitious. "
          "In this demo the presenter sends the e-mail live, and the e-mail channel New Services in tenant my1003362 creates the case by itself. "
          "Fallback: the technician creates the case by hand from the e-mail.")
card(s, 0.6, 1.7, 6.3, 4.4, fill=WHITE, line=TINT)
text(s, 0.85, 1.85, 5.9, 0.4, [("Builder e-mail (fictitious)", 13, True, ACC)])
text(s, 0.85, 2.25, 5.9, 1.0, [("From: TEST Builder Homes LLC  |  To: New Services mailbox", 12, False, MUTED),
                               ("Subject: New water service request - Lot 12 TEST Subdivision, 200 Sample Road", 12, True, BODY)])
text(s, 0.85, 3.4, 5.9, 3.2, [
    ("Hello New Services team,", 13, False, BODY),
    ("We are building a new single-family home at 200 Sample Road. Please set up a new domestic water service with a 5/8 inch meter.", 13, False, BODY),
    ("The site plan is attached. Please send us the fee sheet so we can plan the payment.", 13, False, BODY),
    ("We expect the house to be ready for the buyer in about 8 weeks.", 13, False, BODY)])
steps = [("E-mail arrives", "The e-mail channel creates the New service case"), ("Research", "Site and TMD checked in the TMD Dashboard"),
         ("Fee sheet", "Fee sent, deviation approved"), ("Payment", "Fee paid, payment gate opens"),
         ("Construction", "NSI order released, WMIS work order"), ("Move-in", "Meter set, customer moved in, case complete")]
for i, (h, d) in enumerate(steps):
    y = 1.75 + i * 0.83
    badge(s, 7.3, y + 0.05, 0.55, str(i + 1), size=15)
    text(s, 8.05, y, 4.7, 0.4, [(h, 16, True, GREEN)])
    text(s, 8.05, y + 0.36, 4.7, 0.4, [(d, 13, False, MUTED)])

# 4 Case flow -------------------------------------------------------------------------------------------
s = slide("The case flow: 5 phases, 20 steps", "Case type ZNSV, version 2",
          "This is the live case flow in the tenant. Mandatory steps carry a star. Step 13 is the payment gate: it opens only at stage Paid "
          "or with a release override. Step 20 needs stage 'Moved in / Certified / Completed', Premise and Installation before the case can close. "
          "Steps 2, 4, 9, 13, 14, 18 and 20 carry help text that tells the agent which TMD Dashboard action to use.")
phases = [("Intake", ["1 Capture request details *", "2 Link applicant and premise", "3 Assign research", "4 Research done and site data recorded *"]),
          ("Fee", ["5 Request fee deviation approval", "6 Send fee sheet *", "7 Signed fee sheet received", "8 Create miscellaneous contract account"]),
          ("Payment", ["9 Post fee and record numbers", "10 Send payment link", "11 Confirm payment *", "12 Request release override"]),
          ("Construction", ["13 Release NSI order (payment gate) *", "14 Tap data complete", "15 Forward coordination meeting request", "16 WMIS work order number on the case"]),
          ("Move-in", ["17 Meter programmed", "18 Move-in for the End Customer", "19 First-bill check", "20 Add Resolution Details, Classify and Complete *"])]
for i, (ph, st) in enumerate(phases):
    x = 0.6 + i * 2.47
    hdr = card(s, x, 1.7, 2.32, 0.65, fill=GREEN)
    text(s, x + 0.1, 1.76, 2.1, 0.55, [(f"{i + 1}  {ph}", 16, True, WHITE)], anchor=MSO_ANCHOR.MIDDLE)
    for j, t in enumerate(st):
        y = 2.5 + j * 1.0
        card(s, x, y, 2.32, 0.88, fill=WHITE, line=TINT)
        text(s, x + 0.1, y + 0.05, 2.12, 0.8, [(t, 12, t.endswith("*"), BODY)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.6, 6.55, 12, 0.4, [("* mandatory step.   TMD help text on steps 2, 4, 9, 13, 14, 18 and 20.", 12, False, MUTED)])

# 5 Agenda ------------------------------------------------------------------------------------------------
s = slide("Agenda: 45 minutes, six acts", "What you will see",
          "Checkpoints: case saved by minute 6, step 4 done by 14, stage Paid by 26, stage Installed by 31, step 20 by 37, Q&A at 39. "
          "If I am more than 2 minutes behind, I open the next prepared case.")
acts = [("0-2", "Intro", "Goal, story, roles"), ("2-8", "Act 1", "E-mail creates the case"),
        ("8-14", "Act 2", "Intake and research, TMD Dashboard"), ("14-21", "Act 3", "Fee sheet and approval"),
        ("21-26", "Act 4", "Payment gate"), ("26-31", "Act 5", "Construction and WMIS"),
        ("31-39", "Act 6", "Meter and customer move-in"), ("39-45", "Wrap-up", "Live vs talk track, Q&A")]
total_w, x = 12.15, 0.6
for k, (mins, name, what) in enumerate(acts):
    a, b = (int(v) for v in mins.split("-"))
    w = max(total_w * (b - a) / 45.0, 0.95)
    w = w if k < len(acts) - 1 else 0.6 + total_w - x
    fill = DARK if name in ("Intro", "Wrap-up") else (GREEN if k % 2 else ACC)
    card(s, x, 2.0, w - 0.06, 1.1, fill=fill, shape=MSO_SHAPE.RECTANGLE)
    text(s, x + 0.05, 2.05, w - 0.16, 1.0, [(name, 14, True, WHITE), (mins + " min", 11, False, MINT)], anchor=MSO_ANCHOR.MIDDLE)
    x += w
rows = [("Act 1", "2-8", "The builder e-mail creates a New service case by itself (my1003362). Then my1000733: the team notice 'New service request'."),
        ("Act 2", "8-14", "Steps 1-4: request details, applicant and premise, research. TMD help text and the TMD Dashboard section."),
        ("Act 3", "14-21", "Steps 5-8: a check stops the fee sheet, then the fee deviation goes to the supervisor for approval."),
        ("Act 4", "21-26", "Steps 9-11: fee posted, payment link, payment confirmed. Stage Paid sends a notice to release the order."),
        ("Act 5", "26-31", "Steps 13-16: the payment gate opens, NSI order and tap data, WMIS work order number on the case."),
        ("Act 6", "31-39", "Steps 17-20: 'Move-in due' notice, move-in in S/4HANA, completion gate, case complete."),
        ("Wrap-up", "39-45", "What is live and what is talk track, next steps, questions.")]
for i, (a, m, d) in enumerate(rows):
    y = 3.35 + i * 0.5
    text(s, 0.6, y, 1.2, 0.45, [(a, 14, True, GREEN)])
    text(s, 1.75, y, 1.0, 0.45, [(m + " min", 13, False, MUTED)])
    text(s, 2.8, y, 9.9, 0.5, [(d, 14, False, BODY)])

# 6 Roles ---------------------------------------------------------------------------------------------------
s = slide("Who does what in the story", "Roles and personas",
          "I play the Administrative Technician and speak for engineering and accounting. The supervisor approver is a second user, "
          "already signed in on their own laptop or in a separate browser profile. We never sign in live.")
roles = [("AT", "Administrative Technician", "Presenter. Owns the case from e-mail to close: fee sheet, payment, move-in."),
         ("ES", "Engineering Specialist", "Talk track. Site research in step 4 with the TMD Dashboard."),
         ("SV", "Supervisor approver", "Second user. Approves the fee deviation (AP-NSV-01) and release overrides."),
         ("AC", "Accounting", "Talk track. Posts the fee in S/4HANA and confirms the payment."),
         ("BH", "Builder", "Fictitious: TEST Builder Homes LLC. Sends the request, signs and pays the fee sheet."),
         ("EC", "End customer", "Fictitious: TEST Home Buyer. Moves in at the end; the move-in is done in S/4HANA.")]
for i, (ini, h, d) in enumerate(roles):
    col, row = i % 3, i // 3
    x, y = 0.6 + col * 4.1, 1.75 + row * 2.55
    card(s, x, y, 3.85, 2.3, fill=WHITE, line=TINT)
    badge(s, x + 0.25, y + 0.3, 0.8, ini, fill=GREEN if row == 0 else ACC, size=16)
    text(s, x + 1.2, y + 0.3, 2.55, 0.8, [(h, 16, True, GREEN)], anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.25, y + 1.25, 3.4, 1.0, [(d, 13, False, BODY)])

# 7 Guardrails ------------------------------------------------------------------------------------------------
s = slide("Guardrails built into the flow", "What keeps the case right",
          "These are live in the tenant. The two gates are step preconditions. The checks are case validations. "
          "Approvals go to the manager of the processor. Notices are in-app; customer e-mails are not sent automatically yet.")
guards = [("Payment gate", "Step 13 'Release NSI order' opens only at stage Paid, or when the approval reason is 'Release override' (approval AP-NSV-02)."),
          ("Completion gate", "Step 20 needs stage 'Moved in / Certified / Completed', plus Premise and Installation on the case."),
          ("Checks", "VAL-NSV-01 stops 'Fee sent' with a deviation and no reason. VAL-NSV-02 stops completion without a move-in date. VAL-NSV-03 warns about a wrong category."),
          ("Approvals and notices", "AP-NSV-01 to 05 for fee deviation, release override, refund, validity and demo exceptions. In-app notices at create, Paid, Installed and Cancelled.")]
for i, (h, d) in enumerate(guards):
    col, row = i % 2, i // 2
    x, y = 0.6 + col * 6.15, 1.75 + row * 2.55
    card(s, x, y, 5.95, 2.3, fill=WHITE, line=TINT)
    badge(s, x + 0.3, y + 0.3, 0.6, str(i + 1), size=15)
    text(s, x + 1.1, y + 0.3, 4.6, 0.6, [(h, 18, True, GREEN)], anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.3, y + 1.05, 5.4, 1.2, [(d, 14, False, BODY)])

# 8 Live vs talk track -----------------------------------------------------------------------------------------
s = slide("Live today, talk track and not built yet", "Honest scope",
          "We are honest about the scope. Service Cloud is live in the tenant. S/4HANA and WMIS work is shown as talk track: "
          "the mashups point to a placeholder S/4HANA host and show an SAP sign-in page, and we type the result numbers on the case. "
          "Approval at runtime, the step 20 gate and the move-in check are still to be confirmed in a full dry run.")
cols = [("Live in Service Cloud", GREEN, TINT, ["ZNSV v2: 5 phases, 20 steps", "New Service fields and stage values (after layout fix P1)",
                                               "Checks VAL-NSV-01, 02, 03", "Approvals AP-NSV-01 to 05 (runtime not yet tested)", "In-app notices AF-NSV-09, 02, 04, 07",
                                               "Builder e-mail creates the case (e-mail channel, tenant my1003362)"]),
        ("Talk track", AMBER, AMBER_T, ["S/4HANA: fee posting, contract account, NSI order, move-in, meter", "Numbers typed on the case",
                                        "TMD Dashboard mashup MSH-NSV-08 (placeholder host)", "WMIS work order (number in a note)", "Scheduled cancel AF-NSV-08 (1 day after Fee valid until)",
                                        "Fee dates and stage typed by hand"]),
        ("Not built yet", MUTED, GREY_T, ["Customer e-mails (no outbound e-mail sender)", "E-mail channel in the project tenant (my1000733)",
                                          "Real S/4HANA host for the mashups", "Second approvers; case complete e-mail (step 21)"])]
for i, (h, hc, fill, items) in enumerate(cols):
    x = 0.6 + i * 4.1
    card(s, x, 1.75, 3.85, 4.75, fill=fill)
    text(s, x + 0.25, 1.9, 3.4, 0.5, [(h, 18, True, hc)])
    text(s, x + 0.25, 2.5, 3.4, 4.1, [("•  " + it, 13, False, BODY) for it in items])

# 9 Transition -------------------------------------------------------------------------------------------------
s = base(DARK)
text(s, 0.6, 2.3, 12, 0.5, [("ACT 1  |  MINUTES 2-8", 14, True, MINT)])
text(s, 0.6, 2.85, 12, 1.2, [("A builder e-mail arrives", 44, True, WHITE)], name="Title")
text(s, 0.6, 4.1, 11.5, 1.0, [("Let's send the builder e-mail and watch the case appear in tenant my1003362.", 20, False, MINT)])
s.notes_slide.notes_text_frame.text = ("Switch to the browser. Send the prepared builder e-mail from your mailbox (To the channel address, Bcc the my1003362 inbound address). "
                                       "In my1003362 search the subject, open the case: Case Type New service, Intake step 1, e-mail on the timeline. "
                                       "Then switch to my1000733 and open prepared case TEST NSV DEMO Act 2. "
                                       "No case after 2 minutes: show screenshots E07 and E08, or create the case by hand in my1000733.")
TEXTS.append(s.notes_slide.notes_text_frame.text)

hits = FORBID.findall(" ".join(TEXTS))
if hits:
    sys.exit(f"forbidden names: {sorted(set(hits))}")
cp = prs.core_properties
cp.author = cp.last_modified_by = "SCv2 project team"; cp.title = "SCv2 New Services demo - opening deck"
prs.save(OUT)
print(OUT, "| slides", N[0])
