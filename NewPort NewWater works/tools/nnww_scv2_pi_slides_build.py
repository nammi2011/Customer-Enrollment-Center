# -*- coding: utf-8 -*-
"""Slides for build PIs (1, 2) – executed inside build_nnww_scv2_pi_deck.py (shares its globals)."""
# ------------------------------------------------------------------ data
pi_items = [r for r in ITEMS if r["sprint"] in PIS]
us_pi = [r for r in pi_items if r["kind"] == "User story"]
en_devs = sorted({r["ref"] for r in pi_items if r["kind"] == "Enabler story"}, key=lambda d: (PLAN[d][0], d))
pts_pi = sum(r["pts"] for r in pi_items)
feat_rows = collections.OrderedDict()
for r in us_pi:
    feat_rows.setdefault((r["bpd"], r["epic"], r["feature"], r["fname"]), []).append(r)

# ------------------------------------------------------------------ slides
SLIDES.append(("cover", f'''<section id="cover" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:space-between">
<div style="display:flex; background:{BG1}; padding:20px 28px; border-radius:14px; width:620px"><img src="{LOGO}" alt="Nammiai logo" style="width:560px; height:130px; object-fit:contain"></div>
<div style="display:flex; flex-direction:column; gap:24px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Newport News Waterworks · SAP Service Cloud V2</p>
<h1 style="font-size:110px; font-weight:700; line-height:1.05; color:{LIGHT}">{TAG}</h1>
<p style="font-size:40px; line-height:1.3; color:#D6E7DB">{C["wave"]} · Sprints {PIS[0]}–{PIS[-1]} · Weeks {C["weeks"][1:].replace("W", "")} ({C["months"]})</p>
</div>
<p style="font-size:26px; color:#BFD8C8">PI planning event: [date] · Release Train Engineer: [name] · v1.0 draft</p>
<aside>This is the plan for Program Increment {PI}: five 2-week sprints, four build sprints and one innovation and planning sprint. Everything comes from the signed BPDs, the SAFe backlog, the Development Build Plan and the Sprint Plan.</aside>
</section>'''))

agenda = [("Day 1", ["Business context and PI vision", "Architecture runway and development vision", "Team breakouts 1: draft sprint plans", "Draft plan review; management problem-solving"]),
          ("Day 2", ["Planning adjustments", "Team breakouts 2: finalise plans and objectives", "Program board: dependencies and risks (ROAM)", "Confidence vote, plan rework if needed, retrospective"])]
slide("agenda", '<div style="display:flex; gap:40px">' + "".join(card(d, [f"{i + 1}. {x}" for i, x in enumerate(l)]) for d, l in agenda) + "</div>",
      title=f"Two days to a committed PI {PI} plan", eyebrow="Agenda", notes="Standard SAFe PI planning agenda over two days.")

phases = [("PI 0", "Discover & design", "S1–S5", "W1–11"), ("PI 1", "Build wave 1", "S6–S10", "W12–21"), ("PI 2", "Build wave 2", "S11–S15", "W22–31"),
          ("PI 3", "Test & harden", "S16–S21", "W32–43"), ("Deploy", "Parallel run & cutover", "S22–S26", "W44–53")]
cur = f"PI {PI}"
bars = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:{HEAD if p == cur else ("#5E7F6C" if p < cur and p.startswith("PI") else "#7A8A80")}; padding:28px; border-radius:12px{"; box-shadow:0 0 0 6px #9FD3B0" if p == cur else ""}">'
               f'<h3 style="font-size:36px; font-weight:700; color:{LIGHT}">{esc(p)}</h3><p style="font-size:26px; color:{LIGHT}">{esc(n)}{" – done" if p < cur and p.startswith("PI") else ""}</p>'
               f'<p style="font-size:24px; color:#E3EEE6">{esc(s)} · {esc(w)}</p></div>' for p, n, s, w in phases)
ms = [("M2", "W11", "8 BPDs and design package signed"), ("M3", "W21", "Wave-1 system demo (IP sprint)"), ("M4", "W31", "Build complete, mock 1"),
      ("M6", "W43", "UAT sign-offs"), ("M8", "W53", "Go-live with S/4HANA")]
slide("roadmap", f'<div style="display:flex; gap:16px">{bars}</div>' + table(["Milestone", "Week", "Meaning"], [list(m) for m in ms], [16, 14, 70], size=26),
      title=C["roadmap_title"], eyebrow="Where we are", notes=C["roadmap_notes"])

nums = [(f"{len(BUILD)} + 1", "build sprints + IP sprint"), (str(len(us_pi)), "user stories"), (str(len(en_devs)), "developments (enablers)"), (str(pts_pi), "story points planned")]
big = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:#FFFFFF; padding:36px; border-radius:14px; border:1px solid #D5DED6">'
              f'<p style="font-size:110px; font-weight:700; line-height:1; color:{HEAD}">{esc(n)}</p><p style="font-size:30px; color:{MUTED}">{esc(t)}</p></div>' for n, t in nums)
slide("glance", f'<div style="display:flex; gap:28px">{big}</div><p style="font-size:32px; line-height:1.4; color:{BODY}">{C["scope_text"]}</p>',
      title=f"PI {PI} at a glance", eyebrow="Scope", notes=f"Numbers come from the sprint backlog: user stories and enabler slices planned in sprints {PIS[0]} to {PIS[-1]}, SAFe-normalised points.")

slide("flow", f'<img src="{E2E}" alt="End-to-end business flow across the 8 BPDs: contact, customer and account, move-in, metering and field, billing, payment, move-out; BPD-08 channels above, case management and regulatory cases below" style="width:1664px; height:690px; object-fit:contain; background:#FFFFFF; border-radius:12px">',
      title=C["flow_title"], eyebrow="Business flow", bg=BG2, notes=C["flow_notes"])

slide("objectives", table(["#", "Committed PI objective", "BPD", "Backlog", "BV"], [[*o, "[ ]"] for o in C["obj"]], [4, 60, 10, 19, 7], size=26),
      title=f"{len(C['obj'])} committed objectives", eyebrow=f"PI {PI} objectives",
      notes="Business Owners assign business value (BV, 1–10) to each objective during planning. At the end of the PI, actual value achieved is scored against the plan.")
slide("uncommitted", table(["#", "Uncommitted objective", "Why uncommitted"], [list(u) for u in C["unc"]], [6, 56, 38], size=26) +
      f'<p style="font-size:28px; color:{MUTED}">Uncommitted objectives are planned and counted in capacity, but depend on factors outside the team\'s control.</p>',
      title=f"{len(C['unc'])} uncommitted objectives", eyebrow=f"PI {PI} objectives", notes="Uncommitted objectives give predictability without over-committing on partner and SAP dependencies.")

frows = [[b, e, f"{f} {n}", len(v), f"S{min(r['sprint'] for r in v)}–S{max(r['sprint'] for r in v)}", sum(r["pts"] for r in v)] for (b, e, f, n), v in sorted(feat_rows.items())]
slide("features", table(["BPD", "Epic", "Feature", "Stories", "Sprints", "Pts"], frows, [11, 9, 50, 10, 11, 9], size=24),
      title=f"Features with stories in PI {PI}", notes=f"User stories per feature planned in sprints {BUILD[0]} to {BUILD[-1]}.")

drows = [[d, ROWS[d]["title"], f"S{5 + PLAN[d][0]}–S{5 + PLAN[d][1]}", PLAN[d][2], sum(PLAN[d][3]), "Contingent" if PLAN[d][4] else ROWS[d]["cx"]] for d in en_devs]
slide("devs", table(["ID", "Development", "Sprints", "Team", "Pts", "Cx"], drows, [11, 44, 11, 18, 7, 9], size=24),
      title=f"{len(en_devs)} developments built in PI {PI}", notes="Enabler stories are sliced across the sprints of the Development Build Plan.")

act = [t for t in TEAMS if any(LOAD[k][t] for k in BUILD)]
prow = [[t] + [f"{LOAD[k][t]} / {VEL[t]}" if LOAD[k][t] else "—" for k in BUILD] + [sum(LOAD[k][t] for k in BUILD)] for t in act]
prow.append(["Total"] + [sum(LOAD[k].values()) for k in BUILD] + [sum(sum(LOAD[k].values()) for k in BUILD)])
peak = max(((LOAD[k][t] / VEL[t], k, t) for k in BUILD for t in act))
# decisions that must be settled before the BPD's features are built (reference-adapted BPD / CDD rewrite)
import nnww_ami_workshop_confirm as WC
for b in WC.SCV2_WAVE[PI]:
    q, v, cids = WC.decision_counts(b)
    slide(f"decide{b[-2:]}", table(["Decision for NNWW", "Proposed value", "Source"], WC.decisions(b), [52, 34, 14], size=22),
          title=f"Decide before build: {b} {CONS[b][1]}", eyebrow="Design decisions", bg=BG2,
          notes=f"{b} has {q} open questions and {v} proposed configuration values marked [confirm] in {cids}. Stories that depend on them are not ready (Definition of Ready) until the decision is logged; the full list is in the BPD and CDD v0.1.")
# TP_DMN_SLIDES: decision tables and customer journeys for the BPDs built in this PI
import nnww_signavio_topics as TP
_b = WC.SCV2_WAVE[PI]
slide("dmn", table(["Decision", "Processes in this PI", "Implemented in", "Rules"], TP.pi_dmn(_b), [30, 20, 40, 10], size=22),
      title=f"Decision tables built in PI {PI}", eyebrow="Decisions (DMN)", notes="Each decision is a DMN table approved by the process owner in SAP Signavio; the configuration built in this PI must match it. Every rule becomes at least one test case in PI 3.")
slide("journeys", table(["Journey", "Stages served", "Processes in this PI", "Signal"], TP.pi_journeys(_b), [24, 26, 22, 28], size=22),
      title=f"Customer journeys PI {PI} delivers", eyebrow="Customer journeys", bg=BG2,
      notes="Journey stages whose processes are built in this PI. Sprint reviews demo the stage from the customer's side, not only the screen.")
import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
slide("value", table(["BPD", "Why it matters to NNWW", "How we will measure it"], PV.pi_value_rows(_b), [26, 44, 30], size=22),
      title=f"Why the BPDs in PI {PI} matter", eyebrow="Every process in detail", notes="Draft importance and benefit statements, to review with each BPD owner. Every process here is a BPMN model in SAP Signavio, approved before its stories are built.")
for _bp in _b:
    _rows = PV.pi_proc_rows(_bp)
    _parts = [_rows[i:i + 5] for i in range(0, len(_rows), 5)]
    for _k, _part in enumerate(_parts):
        slide(f"proc{_bp[-2:]}" + (str(_k + 1) if len(_parts) > 1 else ""), table(["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit"], _part, [22, 28, 25, 25], size=20),
              title=f"{_bp} – processes and their value" + (f" ({_k + 1}/{len(_parts)})" if len(_parts) > 1 else ""), eyebrow="Every process in detail", bg=BG2 if _k % 2 else BG1,
              notes="Draft importance and benefit statements, to review with each BPD owner. Every process here is a BPMN model in SAP Signavio, approved before its stories are built.")
slide("capacity", table(["Team"] + [f"S{k}" for k in BUILD] + [f"PI {PI} pts"], prow, [24, 15, 15, 15, 15, 16], size=26) +
      f'<p style="font-size:28px; color:{BODY}">Load / velocity in points. <b>No team is over velocity</b>; the highest load is {peak[2]} at {LOAD[peak[1]][peak[2]]} / {VEL[peak[2]]} in S{peak[1]}.</p>',
      title="Load fits capacity in every sprint", eyebrow="Capacity",
      notes="Velocity assumption: 40 points per sprint for Teams A–D, 32 Integration, 24 Data migration and Platform (about 8 points per FTE). Confirm with each team in breakout 1.")


def label(r):
    if r["kind"] == "User story":
        return f"{r['id']}  {r['ref']} {short(r['ref'])}"
    if r["kind"] == "Enabler story":
        return f"{r['id']}  {r['ref']} {ROWS[r['ref']]['title'][:30]} ({r['slice']})"
    return f"{r['id']}  {r['text'][:40]}… ({r['slice']})"


PER = 10
for k in BUILD:
    its = sorted([r for r in ITEMS if r["sprint"] == k], key=lambda r: (TEAMS.index(r["team"]), r["id"]))
    chunks = [its[i:i + PER] for i in range(0, len(its), PER)]
    for ci, ch in enumerate(chunks):
        part = f" ({ci + 1}/{len(chunks)})" if len(chunks) > 1 else ""
        slide(f"s{k}_{ci + 1}", f'<p style="font-size:26px; color:{MUTED}">Goal: {esc(C["goals"][k])} · {sum(LOAD[k].values())} pts</p>' +
              table(["Item", "Type", "Team", "Pts"], [[label(r), r["kind"].replace(" story", "").replace("Runway enabler", "Runway"), r["team"], r["pts"]] for r in ch], [64, 12, 16, 8], size=24),
              title=f"Sprint {k} backlog · {sweeks(k)}{part}", bg=BG1 if ci % 2 == 0 else BG2,
              notes=f"Sprint {k}: {C['goals'][k]}. Items in team order; enabler slices show part / total.")

ipt, ipc, ipn = C["ip"]
slide("ip", '<div style="display:flex; gap:32px">' + "".join(card(t, l) for t, l in ipc) + "</div>" + f'<p style="font-size:28px; color:{MUTED}">{esc(ipn)}</p>',
      title=ipt, eyebrow="IP sprint", bg=BG2, notes="The IP sprint is a buffer: it protects the demo and next-PI planning from overruns.")

slide("deps", table(["Provider", "Needed by", "When"], [list(x) for x in C["deps"]], [40, 42, 18], size=26 if len(C["deps"]) <= 7 else 24),
      title="Dependencies on the program board", eyebrow="Dependencies", notes="Internal dependencies are sequenced inside the PI; external ones are tracked on the program board with an owner.")

if PI == 1:
    mv = [m for m in SP["MOVED"] if m[3] <= 9 and m[4] > 10]
    slide("moved", table(["Story", "Process", "Planned", "Waits for"], [[m[0], f"{m[1]} {short(m[1], 40)}", f"S{m[4]}", m[5]] for m in mv], [16, 50, 12, 22], size=26) +
          f'<p style="font-size:28px; color:{MUTED}">Wave-1 stories whose enabler is built in PI 2. Configuration starts in PI 1; acceptance follows once the enabler is done.</p>',
          title=f"{len(mv)} wave-1 stories complete in PI 2", eyebrow="Scope boundary", notes="Expected, not slippage: they depend on PI 2 developments.")
else:
    carry = [r for r in us_pi if CONS[r["bpd"]][5] == 1]
    wait = {m[0]: m[5] for m in SP["MOVED"]}
    slide("moved", table(["Story", "BPD", "Process", "Sprint", "Enabler"], [[r["id"], r["bpd"], f"{r['ref']} {short(r['ref'], 36)}", f"S{r['sprint']}", wait.get(r["id"], "—")] for r in carry],
                         [15, 11, 46, 10, 18], size=24) +
          f'<p style="font-size:26px; color:{MUTED}">Wave-1 stories that waited for PI 2 enablers; their configuration was prepared in PI 1.</p>',
          title=f"{len(carry)} wave-1 stories carried into PI 2", eyebrow="Scope carry-in", notes="These close the wave-1 BPDs once their enablers are done.")

blk = [b for b in BP["BLOCKING"] if any(x in b[2] for x in C["blocking"])]
bch = [blk[i:i + 5] for i in range(0, len(blk), 5)]
for bi, ch in enumerate(bch):
    slide(f"blocking{'' if bi == 0 else bi + 1}", table(["Development", "Open point to close", "Needed by"], [list(b) for b in ch], [20, 58, 22], size=24),
          title=f"Open points that must close for PI {PI}" + (f" ({bi + 1}/{len(bch)})" if len(bch) > 1 else ""), eyebrow="Readiness",
          notes="From the Development Build Tracker. Each needs an owner and date before the confidence vote.")

slide("risks", table(["Risk", "Impact", "ROAM"], [[a, b, "[ROAM]"] for a, b in C["risks"]], [46, 40, 14], size=26) +
      f'<p style="font-size:26px; color:{MUTED}">ROAM: Resolved · Owned · Accepted · Mitigated – decided with the whole train on day 2.</p>',
      title="Risks to ROAM on day 2", eyebrow="Risks", notes="Each risk is resolved, owned, accepted or mitigated in front of the train.")

slide("calendar", table(["When", "Event"], [list(c) for c in C["cal"]], [22, 78], size=28), title=f"PI {PI} cadence and events", eyebrow="Calendar", bg=BG2,
      notes="Sprint events follow the Sprint Plan section 1.1.")

slide("dor", '<div style="display:flex; gap:32px">' +
      card("Definition of Ready", ["Acceptance criteria in Given / When / Then", "BPD signed off; dependencies available or stubbed", "Test data identified; story estimated"]) +
      card("Definition of Done", ["Built and unit-tested; ATC clean", "Acceptance criteria met in FUT", "Transported to QAS; CDD / TDD updated", "Demonstrated and accepted by Product Management"]) + "</div>",
      title="Ready and done mean the same for every team", eyebrow="Quality", notes="Full lists are in the Sprint Plan and Development Build Plan.")

SLIDES.append(("vote", f'''<section id="vote" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px 128px 150px; display:flex; flex-direction:column; justify-content:center; gap:40px">
<p style="font-size:26px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Confidence vote</p>
<h2 style="font-size:84px; font-weight:700; line-height:1.1; color:{LIGHT}">How confident are you in the PI {PI} plan?</h2>
<p style="font-size:36px; line-height:1.4; color:#D6E7DB">Fist of five: 1 = no confidence · 5 = very confident. Any 1 or 2 is heard and the plan is reworked.</p>
<p style="font-size:30px; line-height:1.4; color:#BFD8C8">{esc(C["next"])}</p>
<p style="position:absolute; left:128px; bottom:56px; width:1200px; font-size:24px; color:#BFD8C8">Newport News Waterworks · SAP Service Cloud V2 · {TAG}</p>
<aside>Run the vote per team and for the train. Record the result and any rework items.</aside>
</section>'''))

