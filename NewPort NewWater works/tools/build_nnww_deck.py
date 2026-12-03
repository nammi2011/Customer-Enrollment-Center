#!/usr/bin/env python3
"""Build the NNWW client presentation (1-solution-design/NNWW_Client_Presentation.pptx).

python-pptx generator. Teal/amber palette; dark sandwich title and close;
capability cards; the target-architecture PNG as the appendix slide.
Content sources: SAP AMI Enablement Guide v1.0, E2E Design v1.1,
Flows & Data Structures v1.0, Cockpit Adoption Guide v1.0.
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, '1-solution-design', 'NNWW_Client_Presentation.pptx')
ARCH = os.path.join(ROOT, '1-solution-design', 'NNWW_Target_Architecture.png')

INK    = RGBColor(0x0E, 0x2A, 0x2F)
TEAL   = RGBColor(0x0F, 0x6E, 0x78)
TEAL_D = RGBColor(0x0A, 0x4A, 0x52)
AMBER  = RGBColor(0xB4, 0x53, 0x09)
GOOD   = RGBColor(0x1E, 0x7A, 0x46)
CRIT   = RGBColor(0xB0, 0x2E, 0x2E)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
SOFT   = RGBColor(0xEC, 0xF3, 0xF4)
MUTED  = RGBColor(0x5A, 0x6A, 0x70)
DARKTX = RGBColor(0x14, 0x20, 0x24)
LTEAL  = RGBColor(0xCA, 0xE4, 0xE7)

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]


def slide(bg=WHITE):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = bg
    return s


def box(s, x, y, w, h, fill=None, line=None, round_=False, radius=0.08):
    shp = s.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if round_ else MSO_SHAPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    if round_:
        try: shp.adjustments[0] = radius
        except Exception: pass
    if fill is None: shp.fill.background()
    else: shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line is None: shp.line.fill.background()
    else: shp.line.color.rgb = line; shp.line.width = Pt(1.2)
    shp.shadow.inherit = False
    return shp


def text(s, x, y, w, h, runs, size=15, color=DARKTX, bold=False,
         align=PP_ALIGN.LEFT, font='Calibri', line=None):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    if isinstance(runs, str): runs = [(runs, {})]
    first = True
    for t, opt in runs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = opt.get('align', align)
        p.space_after = Pt(opt.get('space_after', 6))
        if line is not None or opt.get('line'):
            p.line_spacing = opt.get('line', line)
        r = p.add_run(); r.text = t
        f = r.font
        f.size = Pt(opt.get('size', size))
        f.bold = opt.get('bold', bold)
        f.color.rgb = opt.get('color', color)
        f.name = opt.get('font', font)
    return tb


def dot(s, x, y, d, fill, label=None, lsize=14):
    c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    c.fill.solid(); c.fill.fore_color.rgb = fill
    c.line.fill.background(); c.shadow.inherit = False
    if label:
        tf = c.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = label
        r.font.size = Pt(lsize); r.font.bold = True
        r.font.color.rgb = WHITE; r.font.name = 'Calibri'
    return c


def footer(s, n):
    text(s, 12.35, 7.12, 0.7, 0.3, str(n), size=10, color=MUTED, align=PP_ALIGN.RIGHT)


# ========== 1 - TITLE ==========
s = slide(INK)
dot(s, 0.9, 0.95, 0.55, TEAL); dot(s, 1.18, 0.95, 0.55, AMBER)
text(s, 0.9, 2.1, 11.5, 1.9, [
    ('Connecting Your AMI to SAP', {'size': 46, 'bold': True, 'color': WHITE, 'font': 'Cambria'}),
    ('Mueller Sentryx  <>  SAP S/4HANA Utilities, integrated on SAP BTP',
     {'size': 21, 'color': LTEAL}),
])
text(s, 0.9, 4.3, 11.5, 0.6,
     'Newport News Waterworks  -  133,500 AMI meters  -  120,000+ remote disconnect valves  -  Mi.Net 900 MHz network',
     size=14, color=RGBColor(0x8F, 0xB4, 0xB9))
box(s, 0.9, 5.85, 11.5, 0.02, fill=TEAL)
text(s, 0.9, 6.1, 11.5, 0.5, 'Solution proposal  -  September 2026', size=12,
     color=RGBColor(0x7A, 0x99, 0x9E))

# ========== 2 - WHERE YOU ARE ==========
s = slide()
text(s, 0.9, 0.55, 11.5, 0.8, 'Two strong systems that have never spoken', size=34,
     bold=True, color=DARKTX, font='Cambria')
text(s, 0.9, 1.35, 11.2, 0.5,
     'Your AMI is deployed and working. Your SAP runs billing and collections. The value gap sits between them.',
     size=15, color=MUTED)
cards = [
    ('AMI: WORKING', GOOD, 'Sentryx and Mi.Net deliver hourly reads from 133,500 meters, with remote-disconnect valves already in the field.'),
    ('SAP: WORKING', GOOD, 'S/4HANA Utilities bills on register reads and runs dunning - but its AMI features have never been switched on.'),
    ('THE GAP', AMBER, 'No SAP-driven valve commands: every shutoff and restore is a truck. Reads arrive on a legacy path. No single view of the chain.'),
    ('THE COST', CRIT, 'Field visits for work a valve could do in minutes; restores that wait on a crew; two device inventories drifting apart, unnoticed.'),
]
for i, (t, c, d) in enumerate(cards):
    x = 0.9 + (i % 2) * 5.85; y = 2.15 + (i // 2) * 2.2
    box(s, x, y, 5.55, 1.95, fill=SOFT, round_=True)
    dot(s, x + 0.3, y + 0.3, 0.42, c, '!', 15)
    text(s, x + 0.95, y + 0.32, 4.4, 0.4, t, size=14, bold=True, color=c)
    text(s, x + 0.3, y + 0.85, 5.0, 1.0, d, size=12.5, color=DARKTX, line=1.05)
footer(s, 2)

# ========== 3 - TARGET (simple) ==========
s = slide()
text(s, 0.9, 0.55, 11.5, 0.8, 'The target: one connected chain', size=34, bold=True,
     color=DARKTX, font='Cambria')
cols = [
    ('FIELD', GOOD, ['420 RDM meters', 'Mi.Net nodes', 'collectors'], 'working today'),
    ('SENTRYX', GOOD, ['MDMS + head end', 'interval history', 'integration API'], 'working today'),
    ('SAP BTP', AMBER, ['integration flows', 'event distribution', 'one audit trail'], 'NEW - this project'),
    ('SAP S/4HANA', AMBER, ['AMI services enabled', 'reads for billing', 'valve commands from dunning'], 'ENABLED - this project'),
]
for i, (t, c, items, tag) in enumerate(cols):
    x = 0.9 + i * 3.0
    box(s, x, 1.8, 2.7, 3.0, fill=SOFT, round_=True)
    box(s, x, 1.8, 2.7, 0.55, fill=c, round_=True)
    text(s, x, 1.92, 2.7, 0.4, t, size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    for j, it in enumerate(items):
        text(s, x + 0.2, 2.55 + j * 0.5, 2.35, 0.4, it, size=12.5, color=DARKTX)
    text(s, x, 4.35, 2.7, 0.35, tag, size=11, bold=True,
         color=c, align=PP_ALIGN.CENTER)
    if i < 3:
        text(s, x + 2.7, 3.0, 0.32, 0.4, '>', size=22, bold=True, color=TEAL_D,
             align=PP_ALIGN.CENTER)
box(s, 0.9, 5.3, 11.5, 1.5, fill=SOFT, round_=True)
text(s, 1.15, 5.5, 11.0, 1.2, [
    ('Built on the SAP standard - deliberately.', {'size': 14, 'bold': True, 'color': TEAL_D}),
    ('The integration uses SAP’s standard AMI enterprise services - including the Simplified Master Data Synchronization, which replaces ten '
     'master-data interfaces with one, each message carrying the business activity stamped at source and verified on receipt. '
     'Upgrade-safe, documented, supportable; a canonical layer insulates SAP from Sentryx schema details.', {'size': 12.5, 'color': DARKTX}),
])
footer(s, 3)

# ========== 4 - CAPABILITIES ==========
s = slide()
text(s, 0.9, 0.55, 11.5, 0.8, 'What gets switched on', size=34, bold=True,
     color=DARKTX, font='Cambria')
caps = [
    ('1', 'Device sync', 'SAP and Sentryx formally agree on all 133,500 meters - one consolidated SAP sync service (SMDS) carries the whole meter picture, for the initial load and every change after.'),
    ('2', 'Reads for billing', 'Daily midnight and bill-cycle register reads flow into SAP on the standard service - validated, deduplicated, audited.'),
    ('3', 'On-demand read', 'Customer service pulls a current read in minutes - move-outs, disputes, high-bill calls - without a truck.'),
    ('4', 'Remote shutoff / restore', 'Dunning-created valve commands from SAP, with strict safety discipline. Same-day restore on payment.'),
    ('5', 'Leaks and events', 'Sentryx leak and tamper alerts routed to the right team - and to customers via the portal - with storm-mode filtering.'),
    ('6', 'Operational visibility', 'Every message tracked end to end; failures surfaced with a recovery path, not discovered at billing time.'),
]
for i, (n, t, d) in enumerate(caps):
    x = 0.9 + (i % 3) * 3.93; y = 1.6 + (i // 3) * 2.5
    box(s, x, y, 3.63, 2.25, fill=SOFT, round_=True)
    dot(s, x + 0.26, y + 0.26, 0.48, TEAL, n, 15)
    text(s, x + 0.9, y + 0.3, 2.6, 0.45, t, size=14.5, bold=True, color=TEAL_D)
    text(s, x + 0.26, y + 0.9, 3.15, 1.25, d, size=11.5, color=DARKTX, line=1.05)
footer(s, 4)

# ========== 5 - SAFETY ==========
s = slide()
text(s, 0.9, 0.55, 11.5, 0.8, 'Valve commands: the discipline before the feature', size=32,
     bold=True, color=DARKTX, font='Cambria')
text(s, 0.9, 1.35, 11.2, 0.5,
     'A remote valve changes the physical world. Four rules are designed in before the first command is ever sent:',
     size=15, color=MUTED)
rules = [
    ('One command path', 'Every valve action is an SAP disconnection order through the standard service. No side doors, one audit trail, one place your controls apply.'),
    ('Unknown is unknown', 'A command timeout is never treated as success or failure. The integration queries the device state and reports only a determined outcome.'),
    ('No blind retries', 'A failed command is never auto-retried into the network. Status check first; one governed business retry; then field work.'),
    ('Governance before go-live', 'Shutoff restriction calendar, approval thresholds and restore commitments agreed with compliance before wave 5 - not after.'),
]
for i, (t, d) in enumerate(rules):
    y = 2.15 + i * 1.15
    box(s, 0.9, y, 11.5, 1.0, fill=SOFT, round_=True)
    dot(s, 1.15, y + 0.26, 0.48, AMBER, str(i + 1), 15)
    text(s, 1.85, y + 0.14, 3.1, 0.7, t, size=14, bold=True, color=TEAL_D)
    text(s, 5.1, y + 0.14, 7.1, 0.8, d, size=12, color=DARKTX, line=1.05)
footer(s, 5)

# ========== 6 - PLAN ==========
s = slide()
text(s, 0.9, 0.55, 11.5, 0.8, 'The plan: prove it in waves, valves last', size=34,
     bold=True, color=DARKTX, font='Cambria')
waves = [
    ('1', 'Device sync + crosswalk', 'One SMDS interface, proven by the 133,500-meter initial load itself; daily reconciliation near zero drift'),
    ('2', 'Daily reads - parallel run', '30 days of AMI reads matching the legacy path before anything is switched'),
    ('3', 'Bill-cycle reads + events', 'Billing on the new path; leak alerts flowing'),
    ('4', 'On-demand read', 'Customer service self-serves current reads'),
    ('5', 'Valve commands', 'Pilot meters first, then dunning-created orders, capped and governed'),
    ('6', 'Retire the legacy path', 'Only after two clean billing cycles'),
]
for i, (n, t, d) in enumerate(waves):
    y = 1.6 + i * 0.88
    box(s, 0.9, y, 11.5, 0.74, fill=SOFT, round_=True)
    dot(s, 1.12, y + 0.14, 0.46, TEAL if i < 4 else AMBER, n, 14)
    text(s, 1.8, y + 0.09, 3.6, 0.56, t, size=13.5, bold=True, color=TEAL_D)
    text(s, 5.5, y + 0.09, 6.7, 0.6, d, size=12, color=DARKTX, line=1.0)
text(s, 0.9, 6.95, 11.5, 0.4,
     'Roughly 6-8 months elapsed - the calendar is dominated by the parallel run, deliberately.',
     size=12.5, color=MUTED)
footer(s, 6)

# ========== 7 - EFFORT / DECISIONS ==========
s = slide()
text(s, 0.9, 0.55, 11.5, 0.8, 'Effort, and the decisions that start the clock', size=32,
     bold=True, color=DARKTX, font='Cambria')
box(s, 0.9, 1.6, 5.55, 4.9, fill=SOFT, round_=True)
text(s, 1.15, 1.85, 5.0, 0.4, 'WORKSTREAMS', size=13, bold=True, color=TEAL_D)
rows = [
    ('SAP AMI enablement + configuration', '25-35 d'),
    ('Master data + crosswalk + initial load', '30-45 d'),
    ('BTP integration layer + flows', '35-50 d'),
    ('Test, parallel run, cutover', '25-35 d'),
    ('Total', '110-160 days'),
]
for i, (t, e) in enumerate(rows):
    y = 2.35 + i * 0.72
    bold = (i == len(rows) - 1)
    text(s, 1.15, y, 3.9, 0.5, t, size=12.5, bold=bold, color=DARKTX)
    text(s, 5.0, y, 1.3, 0.5, e, size=12.5, bold=True,
         color=AMBER if bold else TEAL_D, align=PP_ALIGN.RIGHT)
text(s, 1.15, 6.15, 5.1, 0.7, 'Zero modifications to SAP standard code - every extension rides released BAdIs, upgrade-safe (EN-01...EN-10, appendix).', size=10.5, color=MUTED, line=1.0)
box(s, 6.85, 1.6, 5.55, 4.9, fill=SOFT, round_=True)
text(s, 7.1, 1.85, 5.0, 0.4, 'DECISIONS NEEDED FROM YOU', size=13, bold=True, color=AMBER)
decs = [
    'Request the Sentryx API contract from Mueller now - the longest lead-time item in the project.',
    'Confirm: interval history stays in Sentryx; SAP receives register reads for billing.',
    'Nominate the crosswalk owner - matching 133,500 meters across both systems is the heart of phase one.',
    'Agree the shutoff governance: restriction calendar, approvals, restore commitments.',
]
for i, d in enumerate(decs):
    y = 2.35 + i * 1.0
    dot(s, 7.1, y + 0.04, 0.32, AMBER, str(i + 1), 11)
    text(s, 7.6, y, 4.6, 0.9, d, size=12, color=DARKTX, line=1.05)
footer(s, 7)

# ========== 8 - CLOSE ==========
s = slide(INK)
dot(s, 0.9, 2.3, 0.55, TEAL); dot(s, 1.18, 2.3, 0.55, AMBER)
text(s, 0.9, 3.2, 11.5, 1.6, [
    ('The meters are ready. The valves are ready.', {'size': 32, 'bold': True, 'color': WHITE, 'font': 'Cambria'}),
    ('This project teaches SAP to use them.', {'size': 22, 'color': LTEAL}),
])
text(s, 0.9, 5.4, 11.5, 0.8,
     'Complete design package available: architecture, integration design, SAP service mappings, enablement plan.',
     size=13, color=RGBColor(0x8F, 0xB4, 0xB9))
footer(s, 8)

# ========== 9 - APPENDIX: ARCHITECTURE ==========
s = slide()
text(s, 0.55, 0.3, 12.0, 0.5, 'Appendix - Target architecture', size=20, bold=True,
     color=DARKTX, font='Cambria')
text(s, 0.55, 0.72, 12.0, 0.35,
     'Green: deployed and working. Amber: enabled by this project. Grey: optional/adjacent.',
     size=11.5, color=MUTED)
with Image.open(ARCH) as im:
    iw, ih = im.size
AREA_W, AREA_H = 12.4, 6.2
scale = min(AREA_W / iw, AREA_H / ih)
w, h = iw * scale, ih * scale
s.shapes.add_picture(ARCH, Inches((13.333 - w) / 2), Inches(1.1 + (AREA_H - h) / 2),
                     Inches(w), Inches(h))
footer(s, 9)


# ========== 10 - APPENDIX: SMDS ACTIVITY MODEL ==========
s = slide()
text(s, 0.55, 0.3, 12.0, 0.5, 'Appendix - Master data sync: how every change is understood', size=20,
     bold=True, color=DARKTX, font='Cambria')
text(s, 0.55, 0.75, 12.2, 0.35,
     'One consolidated SAP interface (Simplified Master Data Synchronization) - with the business activity made explicit at three layers.',
     size=11.5, color=MUTED)
steps = [
    ('SAP S/4HANA  -  stamps intent', TEAL,
     ['Every device change lands in a delta table,', 'sent minutes later on ONE standard service.',
      'The message is stamped with the activity -', 'CREATION - INSTALL - MODIFY - REMOVE -',
      'REPLACE - RETIRE - derived from change', 'documents, so every entry path is covered', '(screens, mass loads, migrations alike).', 'One extension carries this: EN-01.']),
    ('SAP BTP  -  verifies', AMBER,
     ['The integration layer independently derives', 'the activity from the before/after state', 'of each meter.',
      'Stamp and observation must agree -', 'a mismatch quarantines the message for a', 'person to review. The integration',
      'NEVER guesses about master data.']),
    ('Sentryx  -  applies', GOOD,
     ['The platform receives the current, complete', 'truth about the meter and the intended',
      'activity, and applies it as an upsert:', 'provision, associate to service point,',
      'exchange, dissociate, or decommission.', 'Confirmations return to SAP with the', 'vendor reason word for word.']),
]
for i, (t, c, lines) in enumerate(steps):
    x = 0.7 + i * 4.15
    box(s, x, 1.35, 3.85, 4.6, fill=SOFT, round_=True)
    box(s, x, 1.35, 3.85, 0.55, fill=c, round_=True)
    text(s, x, 1.47, 3.85, 0.4, t, size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    for j, ln in enumerate(lines):
        text(s, x + 0.25, 2.1 + j * 0.42, 3.4, 0.38, ln, size=11, color=DARKTX)
    if i < 2:
        text(s, x + 3.85, 3.4, 0.32, 0.4, '>', size=20, bold=True, color=TEAL_D, align=PP_ALIGN.CENTER)
box(s, 0.7, 6.2, 12.0, 0.85, fill=SOFT, round_=True)
text(s, 0.95, 6.38, 11.6, 0.6, [
    ('Why it matters:  ', {'size': 12, 'bold': True, 'color': TEAL_D}),
], line=1.0)
text(s, 2.6, 6.38, 10.0, 0.6,
     'meter replacements, installs and retirements are recognized identically whether they came from a screen, a mass job or a migration - and two systems agree on every one of your 133,500 meters, provably.',
     size=12, color=DARKTX, line=1.0)
footer(s, 10)


# ========== 11 - APPENDIX: ENHANCEMENT FOOTPRINT ==========
s = slide()
text(s, 0.55, 0.3, 12.0, 0.5, 'Appendix - The footprint in your SAP system', size=20,
     bold=True, color=DARKTX, font='Cambria')
text(s, 0.55, 0.75, 12.2, 0.35,
     'Zero modifications to SAP standard code. Every extension is a released enhancement point (BAdI) or a customer object - all upgrade-safe.',
     size=11.5, color=MUTED)
rows = [
    ('EN-01', 'Master data activity stamping (SMDS send BAdI + one Z-table)', 'Mandatory', '3-5 d'),
    ('EN-02', 'Error-handling activation for high-volume inbound (FEH)', 'Recommended', '0.5-1 d'),
    ('EN-03', 'Initial-load field control', 'Only if needed', '0-1 d'),
    ('EN-04', 'AMI attribute defaults on device create/replace', 'Optional', '1-2 d'),
    ('EN-05', 'On-demand read authorization and throttling', 'Recommended', '1 d'),
    ('EN-06', 'Meter reading order and result hooks', 'Recommended', '2-3 d'),
    ('EN-07', 'Corrected-read outbound trigger (SAP sends none without it)', 'Mandatory*', '1-2 d'),
    ('EN-08', 'Manual-vs-remote disconnection eligibility and field fallback', 'Recommended', '1-2 d'),
    ('EN-09', 'Meter event processing (leak alerts, case creation)', 'Recommended', '2-3 d'),
    ('EN-10', 'Shutoff dual-approval workflow, command hold, auto field order', 'Recommended', '5-8 d'),
]
y0 = 1.45
box(s, 0.7, y0, 12.0, 0.42, fill=TEAL_D, round_=True)
for x, w, t in [(0.9, 0.9, 'ID'), (1.9, 7.3, 'Extension'), (9.4, 1.6, 'Need'), (11.2, 1.2, 'Effort')]:
    text(s, x, y0 + 0.09, w, 0.3, t, size=11.5, bold=True, color=WHITE)
for i, (eid, t, need, eff) in enumerate(rows):
    y = y0 + 0.5 + i * 0.44
    if i % 2 == 0:
        box(s, 0.7, y - 0.03, 12.0, 0.42, fill=SOFT)
    mand = need.startswith('Mandatory')
    text(s, 0.9, y, 0.9, 0.34, eid, size=10.5, bold=True, color=TEAL_D)
    text(s, 1.9, y, 7.3, 0.34, t, size=10.5, color=DARKTX)
    text(s, 9.4, y, 1.6, 0.34, need, size=10.5, bold=mand, color=AMBER if mand else MUTED)
    text(s, 11.2, y, 1.2, 0.34, eff, size=10.5, color=DARKTX)
box(s, 0.7, y0 + 0.5 + 10 * 0.44 + 0.12, 12.0, 0.75, fill=SOFT, round_=True)
text(s, 0.95, y0 + 0.5 + 10 * 0.44 + 0.26, 11.6, 0.5,
     'Totals: 2 mandatory, 8 recommended/optional - 12-20 days across the whole solution. Master data needs EN-01 alone. '
     '*EN-07 mandatory only where corrected reads flow to Sentryx. If Mueller confirms an upsert-capable API, EN-01 shrinks further.',
     size=10.5, color=DARKTX, line=1.05)
footer(s, 11)

prs.save(OUT)
print('written', OUT, '-', len(prs.slides.__iter__.__self__._sldIdLst), 'slides')
