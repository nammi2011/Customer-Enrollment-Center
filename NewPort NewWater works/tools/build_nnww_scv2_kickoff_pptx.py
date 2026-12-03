# -*- coding: utf-8 -*-
"""NNWW SCv2 – Workshop Programme Kickoff as PowerPoint (same content as the online Slides deck).

Data comes from build_nnww_scv2_workshop_kickoff_deck.py (schedule groups, counts, questionnaire rows) and the
shared "what each BPD workshop confirms" module, so both versions stay in step.

Usage: python build_nnww_scv2_kickoff_pptx.py <output .pptx>
"""
import os, sys, tempfile
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
OUT = sys.argv[1]

# load the online-deck generator (it writes its slide files to a throwaway folder)
src = os.path.join(HERE, "build_nnww_scv2_workshop_kickoff_deck.py")
_argv = sys.argv
sys.argv = [src, tempfile.mkdtemp(prefix="nnww_scko_")]
K = {"__file__": src, "__name__": "kickoff"}
exec(compile(open(src, encoding="utf-8").read(), src, "exec"), K)
sys.argv = _argv

from nnww_ami_deck import Deck, DARK, GREEN, ACC, BODY, MUTED, BAND, WHITE, LIGHT
import nnww_ami_workshop_confirm as WC

WSH, CONS, FAM, per, PHASE, SPR = K["WSH"], K["CONS"], K["FAM"], K["per"], K["PHASE"], K["SPR"]
PCOL = {"PI 0": RGBColor(0x0F, 0x51, 0x32), "Build": RGBColor(0x4F, 0x8A, 0x63), "Test": RGBColor(0x8A, 0x52, 0x00), "Deploy": RGBColor(0x5B, 0x63, 0x5E)}

D = Deck("Newport News Waterworks · SAP Service Cloud V2 · Workshop Programme Kickoff", eyebrow="NEWPORT NEWS WATERWORKS · SAP SERVICE CLOUD V2")


def box(s, x, y, w, h, fill=WHITE, edge=RGBColor(0xD5, 0xDE, 0xD6)):
    b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    b.adjustments[0] = 0.06
    b.fill.solid(); b.fill.fore_color.rgb = fill
    b.line.color.rgb = edge
    return b


def cards_at(s, cards, y=1.6, h=5.1, size=12, cols=None):
    cols = cols or len(cards)
    rows = (len(cards) + cols - 1) // cols
    w = (12.1 - 0.25 * (cols - 1)) / cols
    ch = (h - 0.25 * (rows - 1)) / rows
    for i, (t, lines) in enumerate(cards):
        r, c = divmod(i, cols)
        D.card(s, 0.6 + c * (w + 0.25), y + r * (ch + 0.25), w, ch, t, lines, size)


# 1 cover
D.title_slide("Workshop Programme Kickoff", f"{len(WSH)} business workshops · Sprints 1–26 · from fit-to-standard to go-live",
              "Kickoff session: [date] · Sprint 1 (W2) · v1.0 draft",
              notes="This kickoff opens the whole workshop programme: every business workshop from the fit-to-standard sessions in Sprint 1 to the go-live briefing in Sprint 26, and the questionnaires your department will receive.")

# 2 why
s = D.slide("Why the workshops matter", "Purpose", "Set the tone: business ownership of decisions, standard first.")
cards_at(s, [("Decide", ["Confirm where SAP standard fits NNWW processes", "Take rule and value decisions once, with the right people"]),
             ("Build right", ["Walk through every development with its business owner", "Refine stories so each sprint starts ready"]),
             ("Accept and go live", ["Test with real scenarios, sign off each BPD", "Train users and make the go-live decision together"])], h=3.4, size=14)
D.text(s, 0.6, 5.3, 12.1, 1.2, [("Workshops are where NNWW decides. Everything the integrator builds traces back to a workshop decision, a questionnaire answer or a signed BPD.", 16, False, BODY)])

# 3 glance
s = D.slide("The programme at a glance", "Scope", "Business hours count each session once, not per participant.")
nums = [(str(len(WSH)), "business workshops"), (f"{K['tot_h']:g} h", "workshop time"), (str(K["n_q"]), "questions, clubbed per department"), (str(len(K["depts"])), "business departments")]
w = (12.1 - 0.25 * 3) / 4
for i, (n, t) in enumerate(nums):
    x = 0.6 + i * (w + 0.25)
    box(s, x, 1.6, w, 2.0)
    D.text(s, x + 0.2, 1.75, w - 0.4, 1.0, [(n, 44, True, GREEN)])
    D.text(s, x + 0.2, 2.85, w - 0.4, 0.6, [(t, 13, False, MUTED)])
ph = {p: sum(v for k, v in per.items() if PHASE(k) == p) for p in PCOL}
chips = [("PI 0 · S1–S5", f"{ph['PI 0']} fit-to-standard, design and playback workshops"), ("Build · S6–S15", f"{ph['Build']} walkthroughs, refinements, reviews, PI events"),
         ("Test · S16–S21", f"{ph['Test']} test reviews, UAT, sign-offs, trainer training"), ("Deploy · S22–S26", f"{ph['Deploy']} parallel run, training, go / no-go")]
for i, (a, b) in enumerate(chips):
    x = 0.6 + i * (w + 0.25)
    box(s, x, 4.0, w, 1.6, fill=BAND, edge=BAND)
    D.text(s, x + 0.2, 4.12, w - 0.4, 1.4, [(a, 14, True, GREEN), (b, 12, False, MUTED)])

# 4 workshops per sprint (column chart)
s = D.slide("Workshops per sprint", "Timeline", "Peak in Sprints 2–4 (fit-to-standard), a second peak in Sprint 11 (seven development walkthroughs) and in Sprints 20–21 (UAT sign-offs and trainer training).")
cd = CategoryChartData()
cd.categories = [str(k) for k in range(1, 27)]
cd.add_series("Workshops", [per.get(k, 0) for k in range(1, 27)])
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(12.1), Inches(4.9), cd).chart
ch.has_legend = False
ch.has_title = False
ch.plots[0].gap_width = 60
ch.plots[0].has_data_labels = True
ch.plots[0].data_labels.font.size = Pt(10)
ch.value_axis.visible = False
ch.value_axis.has_major_gridlines = False
ch.category_axis.tick_labels.font.size = Pt(10)
for i, pt in enumerate(ch.plots[0].series[0].points):
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb = PCOL[PHASE(i + 1)]
D.text(s, 0.6, 6.45, 12.1, 0.4, [("Sprint number · colour = phase: " + " · ".join(f"{p}" for p in PCOL) + " (dark green, green, amber, grey)", 11, False, MUTED)])

# 5 six kinds of workshop
cnt = __import__("collections").Counter(r["cat"] for r in WSH)
s = D.slide("Six kinds of workshop", "Workshop types", "Number after each title = workshops of that kind.")
cards_at(s, [(f"{n} · {sum(cnt[c] for c in cs)}", [d]) for n, cs, d in FAM], cols=3, size=16)

# 6 agendas
s = D.slide("How a PI 0 workshop runs", "Format", "Standard agendas; minutes are allocated per process in the plan.")
cards_at(s, [("Fit-to-standard (2–3 h)", ["1. Objectives, questionnaire recap", "2. Demo of the standard, process by process", "3. Fit / delta per process", "4. Decisions, values, actions"]),
             ("Design (2–3 h)", ["1. Recap of answers and constraints", "2. Design options per process", "3. Decisions on rules and values", "4. Open points, owners, dates"]),
             ("Playback (1.5–2 h)", ["1. Scope recap", "2. BPD draft walkthrough", "3. FRICE-W and open points", "4. Sign-off decision"])], h=4.3, size=13)
D.text(s, 0.6, 6.1, 12.1, 0.5, [("Every workshop card in the Workshop Plan has its own timed agenda, pre-reads, decisions and outputs.", 13, False, MUTED)])

# 7 what each BPD workshop confirms
for x in CONS.values():
    bid = x[0]
    rules, exc = WC.rules_exc(bid)
    D.cards(f"{bid} {x[1]}: rules and exceptions", [("Business rules to confirm", rules), ("Exceptions and handling", exc)], "What the workshop confirms", size=13)
    D.table_slides(f"{bid}: decisions and values to confirm", ["Decision for NNWW", "Proposed value", "Source"], WC.decisions(bid), [5.6, 3.8, 1.4],
                   per=8, eyebrow="What the workshop confirms", size=11, row_h=0.55)
D.table_slides("SCv2 configuration the workshops confirm", ["CDD", "Configuration area", "Blocks / to confirm", "Main topics"],
               WC.cdd_overview(list(K["CDD_TITLES"]), K["CDD_TITLES"]), [0.9, 2.6, 1.2, 7.4], per=9, eyebrow="Configuration topics", size=10, row_h=0.55)

# 8 schedule (same grouping as the online deck)
groups, when = K["groups"], K["when"]
for gi, g in enumerate(groups):
    ks = sorted({r["sprint"] for r in g})
    lab = f"Sprint {ks[0]}" if len(ks) == 1 else f"Sprints {ks[0]}–{ks[-1]}"
    w0, w1 = min(r["week"] for r in g), max(r["week"] for r in g)
    wk = f"W{w0}" if w0 == w1 else f"W{w0}–W{w1}"
    part = ""
    if len(ks) == 1 and per[ks[0]] > K["LIM"]:
        idx = [i for i, gg in enumerate(groups) if {r["sprint"] for r in gg} == {ks[0]}]
        part = f" ({idx.index(gi) + 1}/{len(idx)})"
    s = D.slide(f"{lab} · {wk} · {len(g)} workshop{'s' if len(g) > 1 else ''}{part}", PHASE(ks[0]),
                f"{PHASE(ks[0])}: " + "; ".join(f"S{k} – {SPR[k][2][:120]}" for k in ks if SPR[k][2]))
    D.table(s, 0.6, 1.55, 12.1, ["Sprint", "When", "Workshop", "BPD", "Dur."],
            [[f"S{r['sprint']}", f"{when(r['week'], r['day'])} {r['start']}", r["title"], ", ".join(r["bpds"]) if 0 < len(r["bpds"]) < 3 else ("All" if r["bpds"] else "—"), r["dur"]] for r in g],
            [0.8, 1.7, 6.6, 1.9, 0.8], size=11, row_h=0.42)

# 9 questionnaires, roles, rules, asks
D.table_slides("One questionnaire per department", ["Department", "Workshops", "Questions", "Lead on", "First send"], K["qrows"], [4, 1.5, 1.5, 1.5, 1.5],
               eyebrow="Questionnaires", size=12, row_h=0.45)
s = D.slide("From question to signed decision", "Questionnaires", "Timing rule from the Workshop Plan: send ≥ 10 working days before, due 5 working days before.")
cards_at(s, [("10 days before", ["Section sent (one consolidated document per department)"]), ("5 days before", ["Answers due, with procedures, forms, volumes"]),
             ("Workshop", ["Answers replayed; decisions taken"]), ("+2 days", ["Minutes and decision log shared"]), ("Playback", ["Decisions in the BPD; sign-off"])], h=2.6, size=13)
D.text(s, 0.6, 4.6, 12.1, 1.2, [("First send in W2 after this kickoff. Late answers move the decision into the workshop, which costs everyone time – please plan answering time now.", 16, False, BODY)])
D.table_slides("Who does what", ["Role", "Who", "Responsibility"], [
    ["BPD approver", "NNWW process owner per BPD", "Attends playback, signs the BPD and UAT acceptance"],
    ["Key user", "[1–2] per BPD and department", "Answers questionnaires, attends workshops, tests in UAT"],
    ["Department lead", "One per department", "Coordinates answers, releases people, escalates conflicts"],
    ["Facilitator", "Nammiai solution architect / BPD lead", "Runs the workshop, keeps time, records decisions"],
    ["Functional leads", "SCv2, S/4 Utilities, FI-CA consultants", "Demo, design options, configuration values"],
    ["PMO", "Nammiai PMO", "Calendar, questionnaires, minutes within 2 days, action log"]], [2.4, 3.8, 5.9], eyebrow="Roles", size=13, row_h=0.6)
D.cards("Ground rules", [("Before", ["Answer your questionnaire section on time", "Read the pre-reads on the workshop card", "Block the calendar slot now"]),
                         ("During", ["Decide on the day where possible", "Standard first – deltas need a reason", "Parking lot for off-topic items"]),
                         ("After", ["Minutes and decisions within 2 days", "Actions with owner and date", "Objections within 3 days, else agreed"])], "Ways of working", size=14)
D.table_slides("What we need from the business", ["#", "What we need from you", "By"], [
    ["1", "Nominate key users and department leads per BPD", "End of W2"],
    ["2", "Block all Sprint 2–5 workshop slots in calendars", "End of W2"],
    ["3", "Answer questionnaire sections 5 working days before each workshop", "From W3"],
    ["4", "Share procedures, forms, sample letters and volume reports", "With answers"],
    ["5", "Name BPD approvers and confirm the sign-off path", "W3"]], [0.6, 9, 2.5], eyebrow="Next steps", size=14, row_h=0.6)

# 10 close
s = D._base(DARK)
D.text(s, 0.7, 1.9, 12, 0.4, [("NEXT", 13, True, RGBColor(0x9F, 0xD3, 0xB0))])
D.text(s, 0.7, 2.4, 12, 1.3, [("First workshops start in Sprint 2 (W4)", 36, True, WHITE)])
D.text(s, 0.7, 3.9, 12, 1.2, [("Questionnaires go out this week. The full plan, questionnaire pack and dated workbook are shared after this session.", 18, False, RGBColor(0xD6, 0xE7, 0xDB))])
D.text(s, 0.7, 5.2, 12, 0.5, [("Questions: Nammiai PMO · [name] · [e-mail]", 15, False, RGBColor(0xBF, 0xD8, 0xC8))])
s.notes_slide.notes_text_frame.text = "Share: Workshop Plan by Sprint, Business Questionnaire Pack, Workshop Plan workbook."

if D.save(OUT):
    print(OUT, D.n, "slides")
