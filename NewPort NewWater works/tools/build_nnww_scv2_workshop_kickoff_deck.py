# -*- coding: utf-8 -*-
"""NNWW - Workshop programme kickoff deck (Slides artifact files) covering all sprints, generated from the
Workshop Plan by Sprint (schedule, types, questionnaires per department).

Usage: python build_nnww_scv2_workshop_kickoff_deck.py <out_root>
"""
import os, sys, json, html, datetime, collections

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
ROOT_OUT = sys.argv[1]
LOGO = "/_blob/8403c534920c091bee59d4780bdbba77"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


W = load("build_nnww_scv2_workshop_plan.py", "# ------------------------------------------------------------------ Word: workshop plan")
WSH, BYDEPT, hours, when, CONS, sweeks, SPR = W["WSH"], W["BYDEPT"], W["hours"], W["when"], W["CONS"], W["sweeks"], W["SP"]["SPRINTS"]

F = "'Public Sans', Arial, sans-serif"
BG1, BG2, DARK = "#F7F8F5", "#EDF2EC", "#0F3D2A"
HEAD, ACC, BODY, MUTED, LIGHT = "#0F5132", "#177A42", "#1C1F1D", "#4A5550", "#F3F7F2"
TAG = "Workshop Programme Kickoff"
SLIDES = []


def esc(t):
    return html.escape(str(t), quote=False)


def slide(sid, body, bg=BG1, notes="", title=None, eyebrow=None):
    head = (f'<p style="font-size:24px; font-weight:700; letter-spacing:2px; text-transform:uppercase; color:{ACC}">{esc(eyebrow)}</p>' if eyebrow else "") + \
           (f'<h2 style="font-size:60px; font-weight:700; line-height:1.1; color:{HEAD}">{esc(title)}</h2>' if title else "")
    n = len(SLIDES) + 1
    foot = (f'<p style="position:absolute; left:128px; bottom:56px; width:1200px; font-size:24px; color:{MUTED}">Newport News Waterworks · SAP Service Cloud V2 · {TAG}</p>'
            f'<p style="position:absolute; right:128px; bottom:56px; width:200px; text-align:right; font-size:24px; color:{MUTED}">{n}</p>')
    SLIDES.append((sid, f'<section id="{sid}" data-transition="fade" style="background:{bg}; color:{BODY}; font-family:{F}; padding:112px 128px 150px; '
                        f'display:flex; flex-direction:column; gap:28px">{head}{body}{foot}' + (f"<aside>{esc(notes)}</aside>" if notes else "") + "</section>"))


def table(headers, rows, widths, size=24):
    out = [f'<table style="font-size:{size}px; color:{BODY}; font-family:{F}">',
           f'<tr style="background:{HEAD}">' + "".join(f'<th style="width:{w}%; color:{LIGHT}; font-weight:700; text-align:left">{esc(h)}</th>' for h, w in zip(headers, widths)) + "</tr>"]
    for i, r in enumerate(rows):
        out.append(f'<tr{" style=" + chr(34) + "background:" + BG2 + chr(34) if i % 2 else ""}>' + "".join(f"<td>{esc(c)}</td>" for c in r) + "</tr>")
    return "".join(out) + "</table>"


def card(title, lines, size=26, accent=ACC):
    li = "".join(f'<p style="font-size:{size}px; line-height:1.35; color:{BODY}">{esc(l)}</p>' for l in lines)
    return (f'<div style="flex:1; display:flex; flex-direction:column; gap:10px; background:#FFFFFF; padding:26px 30px; border:1px solid #D5DED6; '
            f'border-top:6px solid {accent}; border-radius:12px"><h3 style="font-size:32px; font-weight:700; color:{HEAD}; line-height:1.2">{esc(title)}</h3>{li}</div>')


def chips(items):
    return '<div style="display:flex; gap:14px">' + "".join(
        f'<div style="flex:1; display:flex; flex-direction:column; gap:6px; background:{BG2}; padding:20px 22px; border-radius:12px; border-left:6px solid {ACC}">'
        f'<p style="font-size:28px; font-weight:700; color:{HEAD}">{esc(a)}</p><p style="font-size:24px; line-height:1.3; color:{MUTED}">{esc(b)}</p></div>' for a, b in items) + "</div>"


PHASE = lambda k: "PI 0" if k <= 5 else ("Build" if k <= 15 else ("Test" if k <= 21 else "Deploy"))
PCOL = {"PI 0": HEAD, "Build": "#4F8A63", "Test": "#8A5200", "Deploy": "#5B635E"}
per = collections.Counter(r["sprint"] for r in WSH)
tot_h = sum(hours(r["dur"]) for r in WSH)
n_q = len({q for lst in BYDEPT.values() for _, q, _ in lst})
depts = [d for d, l in BYDEPT.items() if l]

# ------------------------------------------------------------------ slides
SLIDES.append(("cover", f'''<section id="cover" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:space-between">
<div style="display:flex; background:{BG1}; padding:20px 28px; border-radius:14px; width:620px"><img src="{LOGO}" alt="Nammiai logo" style="width:560px; height:130px; object-fit:contain"></div>
<div style="display:flex; flex-direction:column; gap:24px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Newport News Waterworks · SAP Service Cloud V2</p>
<h1 style="font-size:104px; font-weight:700; line-height:1.05; color:{LIGHT}">Workshop Programme Kickoff</h1>
<p style="font-size:40px; line-height:1.3; color:#D6E7DB">{len(WSH)} business workshops · Sprints 1–26 · from fit-to-standard to go-live</p>
</div>
<p style="font-size:26px; color:#BFD8C8">Kickoff session: [date] · Sprint 1 (W2) · v1.0 draft</p>
<aside>This kickoff opens the whole workshop programme: every business workshop from the fit-to-standard sessions in Sprint 1 to the go-live briefing in Sprint 26, and the questionnaires your department will receive.</aside>
</section>'''))

slide("why", '<div style="display:flex; gap:28px">' +
      card("Decide", ["Confirm where SAP standard fits NNWW processes", "Take rule and value decisions once, with the right people"]) +
      card("Build right", ["Walk through every development with its business owner", "Refine stories so each sprint starts ready"]) +
      card("Accept and go live", ["Test with real scenarios, sign off each BPD", "Train users and make the go-live decision together"]) + "</div>" +
      f'<p style="font-size:30px; line-height:1.4; color:{BODY}">Workshops are where NNWW decides. Everything the integrator builds traces back to a workshop decision, a questionnaire answer or a signed BPD.</p>',
      title="Why the workshops matter", eyebrow="Purpose", notes="Set the tone: business ownership of decisions, standard first.")

nums = [(str(len(WSH)), "business workshops"), (f"{tot_h:g} h", "workshop time"), (str(n_q), "questions, clubbed per department"), (str(len(depts)), "business departments")]
big = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:#FFFFFF; padding:36px; border-radius:14px; border:1px solid #D5DED6">'
              f'<p style="font-size:100px; font-weight:700; line-height:1; color:{HEAD}">{esc(n)}</p><p style="font-size:30px; color:{MUTED}">{esc(t)}</p></div>' for n, t in nums)
ph = [(p, sum(v for k, v in per.items() if PHASE(k) == p)) for p in ("PI 0", "Build", "Test", "Deploy")]
slide("glance", f'<div style="display:flex; gap:28px">{big}</div>' +
      chips([("PI 0 · S1–S5", f"{ph[0][1]} fit-to-standard, design and playback workshops"), ("Build · S6–S15", f"{ph[1][1]} walkthroughs, refinements, reviews, PI events"),
             ("Test · S16–S21", f"{ph[2][1]} test reviews, UAT, sign-offs, trainer training"), ("Deploy · S22–S26", f"{ph[3][1]} parallel run, training, go / no-go")]),
      title="The programme at a glance", eyebrow="Scope", notes="Business hours count each session once, not per participant.")

mx = max(per.values())
bars = "".join(
    f'<div style="flex:1; display:flex; flex-direction:column; align-items:center; justify-content:end; gap:6px">'
    f'<p style="font-size:24px; font-weight:700; color:{BODY}">{per.get(k, 0) or ""}</p>'
    f'<div style="width:44px; height:{max(4, int(per.get(k, 0) / mx * 420))}px; background:{PCOL[PHASE(k)] if per.get(k) else "#D5DED6"}; border-radius:6px 6px 0 0"></div>'
    f'<p style="font-size:24px; color:{MUTED}">{k}</p></div>' for k in range(1, 27))
legend = "".join(f'<div style="display:flex; gap:10px; align-items:center"><div style="width:28px; height:28px; background:{c}; border-radius:6px"></div><p style="font-size:26px; color:{BODY}">{esc(p)}</p></div>' for p, c in PCOL.items())
slide("persprint", f'<div style="display:flex; gap:6px; align-items:end; height:520px; border-bottom:2px solid #B7C9BD">{bars}</div>'
      f'<div style="display:flex; gap:40px; align-items:center"><p style="font-size:26px; color:{MUTED}">Sprint number · bar = workshops in that sprint</p>{legend}</div>',
      title="Workshops per sprint", eyebrow="Timeline",
      notes="Peak in Sprints 2–4 (fit-to-standard), a second peak in Sprint 11 (seven development walkthroughs) and in Sprints 20–21 (UAT sign-offs and trainer training).")

FAM = [("Fit-to-standard and design", ["Fit-to-standard", "Design"], "SAP demo, fit / delta per process, rules and values for configuration"),
       ("Playback and sign-off", ["Playback"], "BPD draft walkthrough, FRICE-W, sign-off decision"),
       ("Build workshops", ["Design walkthrough", "Backlog refinement", "Sprint review"], "Development walkthroughs, story refinement, business sprint reviews"),
       ("Data migration", ["Data migration"], "Cleansing rules, category mapping, mock reviews"),
       ("Test and UAT", ["Test", "UAT preparation", "UAT", "UAT sign-off"], "Scenario walkthroughs, results reviews, UAT scripts, BPD acceptance"),
       ("Training, deploy, PI events", ["Training", "Deploy", "PI event"], "Trainer and user training, parallel run, go / no-go, PI planning")]
cnt = collections.Counter(r["cat"] for r in WSH)
cards = [card(f"{n} · {sum(cnt[c] for c in cs)}", [d], size=25) for n, cs, d in FAM]
slide("types", f'<div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:24px">{"".join(cards)}</div>',
      title="Six kinds of workshop", eyebrow="Workshop types", bg=BG2, notes="Number after each title = workshops of that kind.")

slide("agendas", '<div style="display:flex; gap:28px">' +
      card("Fit-to-standard (2–3 h)", ["1. Objectives, questionnaire recap", "2. Demo of the standard, process by process", "3. Fit / delta per process", "4. Decisions, values, actions"]) +
      card("Design (2–3 h)", ["1. Recap of answers and constraints", "2. Design options per process", "3. Decisions on rules and values", "4. Open points, owners, dates"]) +
      card("Playback (1.5–2 h)", ["1. Scope recap", "2. BPD draft walkthrough", "3. FRICE-W and open points", "4. Sign-off decision"]) + "</div>" +
      f'<p style="font-size:28px; color:{MUTED}">Every workshop card in the Workshop Plan has its own timed agenda, pre-reads, decisions and outputs.</p>',
      title="How a PI 0 workshop runs", eyebrow="Format", notes="Standard agendas; minutes are allocated per process in the plan.")

# ---- what each BPD workshop confirms (reference-adapted BPD / CDD content, tools/enrich)
import nnww_ami_workshop_confirm as WC
CDD_TITLES = {"CDD-01": "Tenant Foundation, Organisation and Security", "CDD-02": "Customer Model and Master Data", "CDD-03": "Agent Desktop, Channels, Notes and Knowledge",
              "CDD-04": "Case Management", "CDD-05": "Extensibility", "CDD-06": "Utilities Add-On", "CDD-07": "Service Orders and Products", "CDD-08": "Integration", "CDD-09": "AI and Analytics"}
for x in CONS.values():
    bid = x[0]
    rules, exc = WC.rules_exc(bid)
    slide(f"rules{bid[-2:]}", '<div style="display:flex; gap:32px">' + card("Business rules to confirm", rules, size=24) + card("Exceptions and handling", exc, size=24) + "</div>",
          title=f"{bid} {x[1]}: rules and exceptions", eyebrow="What the workshop confirms",
          notes="Proposed rules and exception handling from the BPD v0.1 rewrite; the workshop confirms, changes or rejects each one.")
    slide(f"decide{bid[-2:]}", table(["Decision for NNWW", "Proposed value", "Source"], WC.decisions(bid), [52, 34, 14], size=22),
          title=f"{bid}: decisions and values to confirm", eyebrow="What the workshop confirms", bg=BG2,
          notes="Open questions from the BPD and proposed configuration values marked [confirm] in the CDDs.")
slide("cddtopics", table(["CDD", "Configuration area", "Blocks / to confirm", "Main topics"], WC.cdd_overview(list(CDD_TITLES), CDD_TITLES), [9, 25, 12, 54], size=21),
      title="SCv2 configuration the workshops confirm", eyebrow="Configuration topics",
      notes="Detailed configuration blocks per CDD after the reference-adapted rewrite; values marked [confirm] are decided in the workshops.")

# schedule slides: group rows (<= 10 per slide), split big sprints
groups, cur, curph = [], [], None
LIM = 11
for k in range(1, 27):
    rs = [r for r in WSH if r["sprint"] == k]
    if not rs:
        continue
    if len(rs) > LIM:
        if cur:
            groups.append(cur); cur = []
        half = (len(rs) + 1) // 2
        groups += [rs[:half], rs[half:]]
        curph = PHASE(k)
        continue
    if cur and (len(cur) + len(rs) > LIM or PHASE(k) != curph):
        groups.append(cur); cur = []
    cur += rs
    curph = PHASE(k)
if cur:
    groups.append(cur)
first_sched = None
for gi, g in enumerate(groups):
    ks = sorted({r["sprint"] for r in g})
    lab = f"Sprint {ks[0]}" if len(ks) == 1 else f"Sprints {ks[0]}–{ks[-1]}"
    w0, w1 = min(r['week'] for r in g), max(r['week'] for r in g)
    wk = f"W{w0}" if w0 == w1 else f"W{w0}–W{w1}"
    part = ""
    if len(ks) == 1 and per[ks[0]] > LIM:
        idx = [i for i, gg in enumerate(groups) if {r["sprint"] for r in gg} == {ks[0]}]
        part = f" ({idx.index(gi) + 1}/{len(idx)})"
    sid = f"sched_{gi + 1}"
    first_sched = first_sched or sid
    slide(sid, table(["Sprint", "When", "Workshop", "BPD", "Dur."], [[f"S{r['sprint']}", f"{when(r['week'], r['day'])} {r['start']}", r["title"][:58] + ("…" if len(r["title"]) > 58 else ""),
                                                                    ", ".join(r["bpds"]) if 0 < len(r["bpds"]) < 3 else ("All" if r["bpds"] else "—"), r["dur"]] for r in g],
                      [8, 18, 52, 13, 9], size=24),
          title=f"{lab} · {wk} · {len(g)} workshop{'s' if len(g) > 1 else ''}{part}", bg=BG1 if gi % 2 == 0 else BG2,
          notes=f"{PHASE(ks[0])}: " + "; ".join(f"S{k} – {SPR[k][2][:120]}" for k in ks if SPR[k][2]))

qrows = []
for d in depts:
    lst = BYDEPT[d]
    qrows.append([d, len({x[0]["id"] for x in lst}), len({x[1] for x in lst}), sum(1 for x in lst if x[2] == "Lead"), when(*min(x[0]["send"] for x in lst))])
slide("questionnaires", table(["Department", "Workshops", "Questions", "Lead on", "First send"], qrows, [40, 15, 15, 15, 15], size=24),
      title="One questionnaire per department", eyebrow="Questionnaires",
      notes="Each department receives one consolidated questionnaire (Business Questionnaire Pack). The lead department answers; others contribute.")
slide("qflow", chips([("10 days before", "Section sent (one consolidated document per department)"), ("5 days before", "Answers due, with procedures, forms, volumes"),
                      ("Workshop", "Answers replayed; decisions taken"), ("+2 days", "Minutes and decision log shared"), ("Playback", "Decisions in the BPD; sign-off")]) +
      f'<p style="font-size:30px; line-height:1.4; color:{BODY}">First send in <b>W2</b> after this kickoff. Late answers move the decision into the workshop, which costs everyone time – please plan answering time now.</p>',
      title="From question to signed decision", eyebrow="Questionnaires", bg=BG2, notes="Timing rule from the Workshop Plan: send ≥ 10 working days before, due 5 working days before.")

slide("roles", table(["Role", "Who", "Responsibility"], [
    ["BPD approver", "NNWW process owner per BPD", "Attends playback, signs the BPD and UAT acceptance"],
    ["Key user", "[1–2] per BPD and department", "Answers questionnaires, attends workshops, tests in UAT"],
    ["Department lead", "One per department", "Coordinates answers, releases people, escalates conflicts"],
    ["Facilitator", "Nammiai solution architect / BPD lead", "Runs the workshop, keeps time, records decisions"],
    ["Functional leads", "SCv2, S/4 Utilities, FI-CA consultants", "Demo, design options, configuration values"],
    ["PMO", "Nammiai PMO", "Calendar, questionnaires, minutes within 2 days, action log"]], [20, 32, 48], size=26),
      title="Who does what", eyebrow="Roles", notes="Names are confirmed in the kickoff and recorded in the workshop calendar.")

slide("rules", '<div style="display:flex; gap:28px">' +
      card("Before", ["Answer your questionnaire section on time", "Read the pre-reads on the workshop card", "Block the calendar slot now"]) +
      card("During", ["Decide on the day where possible", "Standard first – deltas need a reason", "Parking lot for off-topic items"]) +
      card("After", ["Minutes and decisions within 2 days", "Actions with owner and date", "Objections within 3 days, else agreed"]) + "</div>",
      title="Ground rules", eyebrow="Ways of working", notes="These rules keep 132 workshops on schedule.")

slide("asks", table(["#", "What we need from you", "By"], [
    ["1", "Nominate key users and department leads per BPD", "End of W2"],
    ["2", "Block all Sprint 2–5 workshop slots in calendars", "End of W2"],
    ["3", "Answer questionnaire sections 5 working days before each workshop", "From W3"],
    ["4", "Share procedures, forms, sample letters and volume reports", "With answers"],
    ["5", "Name BPD approvers and confirm the sign-off path", "W3"]], [6, 72, 22], size=28),
      title="What we need from the business", eyebrow="Next steps", notes="Close on concrete actions with dates.")

SLIDES.append(("close", f'''<section id="close" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px 128px 150px; display:flex; flex-direction:column; justify-content:center; gap:40px">
<p style="font-size:26px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Next</p>
<h2 style="font-size:84px; font-weight:700; line-height:1.1; color:{LIGHT}">First workshops start in Sprint 2 (W4)</h2>
<p style="font-size:36px; line-height:1.4; color:#D6E7DB">Questionnaires go out this week. The full plan, questionnaire pack and dated workbook are shared after this session.</p>
<p style="font-size:30px; line-height:1.4; color:#BFD8C8">Questions: Nammiai PMO · [name] · [e-mail]</p>
<p style="position:absolute; left:128px; bottom:56px; width:1200px; font-size:24px; color:#BFD8C8">Newport News Waterworks · SAP Service Cloud V2 · {TAG}</p>
<aside>Share: Workshop Plan by Sprint, Business Questionnaire Pack, Workshop Plan workbook.</aside>
</section>'''))

os.makedirs(os.path.join(ROOT_OUT, "project", "slides"), exist_ok=True)
for sid, h in SLIDES:
    open(os.path.join(ROOT_OUT, "project", "slides", f"{sid}.html"), "w", encoding="utf-8").write(h)
order = [s for s, _ in SLIDES]
deck = {"v": 4, "createdOnFiles": {"v": 1, "at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")},
        "title": "NNWW SCv2 Workshop Programme Kickoff", "order": order, "cover": "cover",
        "sections": {"s1": {"description": "Why and what: purpose, scale and timeline of the workshops", "start": "cover"},
                     "s2": {"description": "Workshop types and how they run", "start": "types"},
                     "s3": {"description": "What each BPD workshop confirms", "start": "rules01"},
                     "s4": {"description": "Sprint-by-sprint workshop schedule", "start": first_sched},
                     "s5": {"description": "Questionnaires, roles, ground rules and next steps", "start": "questionnaires"}},
        "faces": {"public-sans": {"family": "Public Sans", "href": "https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&display=swap"}},
        "designSystems": []}
json.dump(deck, open(os.path.join(ROOT_OUT, "project", "deck.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(len(order), "slides:", order)
