# -*- coding: utf-8 -*-
"""Slides for the Deploy increment (parallel run, training, mock 3, cutover, go-live, hypercare hand-off) –
executed inside build_nnww_scv2_pi_deck.py (shares its globals). Content from the Data Migration Design (cutover),
Conversion Technical Design (run sheet), Test Strategy, Project Plan and Sprint Plan."""
DM = load("build_nnww_scv2_data_migration_design.py", "\n# ================================================================== document")
CTD = load("build_nnww_scv2_conversion_tdd.py", "\n# ================================================================== document\n")
CUTOVER, RUNSHEET = DM["CUTOVER"], CTD["RUNSHEET"]
SECS = {"s1": {"description": "Context: from accepted solution to live operation", "start": "cover"},
        "s2": {"description": "Objectives, sprints, parallel run and training", "start": "objectives"},
        "s3": {"description": "Cutover, go / no-go, rollback and hypercare", "start": "cutover"},
        "s4": {"description": "Teams, dependencies, risks and commitment", "start": "teams"}}

SLIDES.append(("cover", f'''<section id="cover" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:space-between">
<div style="display:flex; background:{BG1}; padding:20px 28px; border-radius:14px; width:620px"><img src="{LOGO}" alt="Nammiai logo" style="width:560px; height:130px; object-fit:contain"></div>
<div style="display:flex; flex-direction:column; gap:24px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Newport News Waterworks · SAP Service Cloud V2</p>
<h1 style="font-size:104px; font-weight:700; line-height:1.05; color:{LIGHT}">Deploy Increment Planning</h1>
<p style="font-size:40px; line-height:1.3; color:#D6E7DB">Parallel run and cutover · Sprints 22–26 · Weeks 44–53 (months 11–13)</p>
</div>
<p style="font-size:26px; color:#BFD8C8">PI planning event: [date] · Release Train Engineer: [name] · v1.0 draft</p>
<aside>The Deploy increment takes the accepted solution live: parallel run with validators, end-user training, mock 3 dress rehearsal, cutover on the S/4 conversion weekend and go-live, then hand-over to hypercare.</aside>
</section>'''))

agenda = [("Day 1", ["Context: UAT outcome and go-live criteria", "Cutover strategy and run sheet walkthrough", "Stream breakouts 1: parallel run, training, cutover, support", "Draft plan review; management problem-solving"]),
          ("Day 2", ["Go / no-go criteria and rollback plan", "Stream breakouts 2: finalise plans and objectives", "Program board: dependencies and risks (ROAM)", "Confidence vote, plan rework if needed, retrospective"])]
slide("agenda", '<div style="display:flex; gap:40px">' + "".join(card(d, [f"{i + 1}. {x}" for i, x in enumerate(l)]) for d, l in agenda) + "</div>",
      title="Two days to a committed go-live plan", eyebrow="Agenda", notes="Breakouts are organised by deployment stream.")

phases = [("PI 0", "Discover & design", "S1–S5", "W1–11"), ("PI 1", "Build wave 1", "S6–S10", "W12–21"), ("PI 2", "Build wave 2", "S11–S15", "W22–31"),
          ("PI 3", "Test & harden", "S16–S21", "W32–43"), ("Deploy", "Parallel run & cutover", "S22–S26", "W44–53")]
bars = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:{HEAD if p == "Deploy" else "#5E7F6C"}; padding:28px; border-radius:12px{"; box-shadow:0 0 0 6px #9FD3B0" if p == "Deploy" else ""}">'
               f'<h3 style="font-size:36px; font-weight:700; color:{LIGHT}">{esc(p)}</h3><p style="font-size:26px; color:{LIGHT}">{esc(n)}{"" if p == "Deploy" else " – done"}</p>'
               f'<p style="font-size:24px; color:#E3EEE6">{esc(s)} · {esc(w)}</p></div>' for p, n, s, w in phases)
ms = [("M6", "W43", "UAT sign-offs (8 BPDs); go for parallel run – entry to Deploy"), ("M7", "W49", "Mock 3 dress rehearsal passed; cutover go / no-go"),
      ("M8", "W53", "Go-live with S/4HANA; CRM 7.0 read-only"), ("M9", "Month 15", "CRM 7.0 decommissioned after 60-day read-only"), ("M10", "Month 19", "Hypercare exit; handover to support")]
slide("roadmap", f'<div style="display:flex; gap:16px">{bars}</div>' + table(["Milestone", "When", "Meaning"], [list(m) for m in ms], [16, 16, 68], size=26),
      title="Deploy takes the solution live", eyebrow="Where we are", notes="All build and test increments are done. Deploy ends with go-live (M8); hypercare runs up to six months afterwards.")

nums = [("5", "sprints to go-live"), ("[x]", "validators in the parallel run"), ("6", "user roles trained"), ("60", "days CRM stays read-only")]
big = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:#FFFFFF; padding:36px; border-radius:14px; border:1px solid #D5DED6">'
              f'<p style="font-size:110px; font-weight:700; line-height:1; color:{HEAD}">{esc(n)}</p><p style="font-size:30px; color:{MUTED}">{esc(t)}</p></div>' for n, t in nums)
path = [("Parallel run", "S22–S25"), ("Training", "S22–S23"), ("Mock 3", "S24"), ("Go / no-go", "S24–S25"), ("Cutover", "S26"), ("Hypercare", "from W53")]
chips = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:6px; background:{BG2}; padding:20px 22px; border-radius:12px; border-left:6px solid {ACC}">'
                f'<p style="font-size:28px; font-weight:700; color:{HEAD}">{esc(a)}</p><p style="font-size:24px; color:{MUTED}">{esc(b)}</p></div>' for a, b in path)
slide("glance", f'<div style="display:flex; gap:28px">{big}</div><div style="display:flex; gap:16px">{chips}</div>',
      title="Deploy at a glance", eyebrow="Scope", notes="Validator count is confirmed by NNWW Customer Service; roles trained: CSR, supervisor, billing, collections, metering, field.")

OBJ4 = [("1", "Parallel run: validators live on SCv2 with no P1 for [4] weeks", "S22–S25"),
        ("2", "End-user training by role completed; WalkMe guidance live", "S22–S23"),
        ("3", "Mock 3 dress rehearsal within the cutover window (M7)", "S24"),
        ("4", "Cutover plan and runbook final; go / no-go approved by steering", "S24–S25"),
        ("5", "Production cutover: initial loads, history delta, CTI and e-mail switch", "S26"),
        ("6", "Go-live (M8): smoke tests passed; hypercare team and monitoring live", "S26"),
        ("7", "CRM 7.0 read-only; archive extract and decommission plan (M9)", "S26 → month 15")]
slide("objectives", table(["#", "Committed objective", "Sprints", "BV"], [[*o, "[ ]"] for o in OBJ4], [5, 70, 16, 9], size=26),
      title="Seven committed objectives", eyebrow="Deploy objectives", notes="Business Owners assign business value (BV, 1–10).")
UNC4 = [("U1", "Bulk interaction history loaded to production at T-4 weeks", "Needs business partners in production early (conversion TDD open point)"),
        ("U2", "SEW and IVR channels switched on the go-live weekend", "Partner release windows"),
        ("U3", "WalkMe guidance beyond the top processes", "Content authoring capacity"),
        ("U4", "Second transport rehearsal to production", "Tenant availability before freeze")]
slide("uncommitted", table(["#", "Uncommitted objective", "Why uncommitted"], [list(u) for u in UNC4], [6, 50, 44], size=26),
      title="Four uncommitted objectives", eyebrow="Deploy objectives", notes="Uncommitted items depend on partners, early data decisions or content capacity.")

SPR4 = [(22, "Parallel run 1 (validators); end-user training", "Validators productive; training on plan"),
        (23, "Parallel run 2; defect fixes; cutover rehearsal preparation", "No P1 open; training ≥ [95] % complete"),
        (24, "Mock 3 dress rehearsal (M7); cutover go / no-go", "Within cutover window; reconciliation 100 %"),
        (25, "Final parallel run; production readiness; CRM freeze plan", "Go / no-go approved; freeze communicated"),
        (26, "Cutover and go-live (M8); hypercare starts", "Smoke tests pass; hypercare live")]
slide("sprints", table(["Sprint", "Weeks", "Goal", "Exit criteria"], [[f"S{k}", sweeks(k), g, x] for k, g, x in SPR4], [10, 14, 44, 32], size=26),
      title="Five deploy sprints", eyebrow="Sprint plan", notes="Goals from the Sprint Plan v1.0, section 7.")

slide("parallel", '<div style="display:flex; gap:32px">' +
      card("Who", ["Validator group of [x] CSRs and back-office users, named by BPD", "Validators become floor support at go-live"]) +
      card("How", ["Validators work live on SCv2 for their customers while others stay on CRM", "Daily issue triage; weekly results to steering"]) +
      card("Exit", ["No P1 defect for [4] consecutive weeks", "Validator results within tolerance", "Go / no-go approved"]) + "</div>",
      title="Parallel run with validators", eyebrow="Parallel run", bg=BG2,
      notes="Blue-green parallel run from the Test Strategy: a validator group works live on SCv2 while the rest of the centre stays on CRM until cutover.")

TRAIN = [("CSR", "Contact handling, identification, moves, payments, cases", "S22–S23"), ("Supervisor", "Queues, SLA, escalations, dashboards", "S22"),
         ("Billing", "Bill corrections, BPEM, approvals", "S22–S23"), ("Collections", "Arrangements, locks, disconnection / reconnection", "S23"),
         ("Metering", "Reads, AMI, alerts, meter corrections", "S23"), ("Field / dispatch", "Service orders and status", "S23")]
slide("training", table(["Role", "Training focus", "Sprint"], [list(t) for t in TRAIN], [20, 62, 18], size=26) +
      f'<p style="font-size:26px; color:{MUTED}">Train-the-trainer completed in PI 3; WalkMe in-app guidance for moves, payment arrangements, cases and service orders.</p>',
      title="End-user training by role", eyebrow="Training", notes="From the Project Plan section 10: end-user training by role in months 11–12 before the parallel run ends.")

slide("cutover", table(["When", "Activity"], [list(c) for c in CUTOVER], [22, 78], size=26),
      title="Cutover timeline", eyebrow="Cutover", notes="From the Data Migration Design v1.0, cutover section.")
slide("runsheet", table(["When", "Step", "Owner", "Duration"], [list(r) for r in RUNSHEET], [14, 58, 16, 12], size=24),
      title="Technical run sheet", bg=BG2, notes="From the Conversion Technical Design v1.0; durations are measured in mock 3.")

GONO = [("UAT sign-offs for all 8 BPDs (M6)", "BPD approvers"), ("Mock 3 within the cutover window; reconciliation 100 %", "Data migration lead"),
        ("No open P1 / P2; parallel run clean for [4] weeks", "Test lead"), ("Training ≥ [95] % complete; floor support rostered", "Change lead"),
        ("Partners confirmed for the go-live weekend", "Integration lead"), ("Rollback plan approved; support model ready", "Steering committee")]
slide("gonogo", table(["Go / no-go criterion", "Owner", "Status"], [[a, b, "[ ]"] for a, b in GONO], [60, 28, 12], size=26),
      title="Go / no-go criteria", eyebrow="Decision", notes="Decided at steering in S24 (after mock 3) and confirmed in S25 before the freeze.")

import nnww_ami_workshop_confirm as WC
slide("config", table(["CDD", "Area", "[confirm] values", "Moves to production by", "Checked"], WC.scv2_config_rows(), [10, 30, 14, 36, 10], size=22),
      title="Production configuration matches the signed CDDs", eyebrow="Cutover readiness",
      notes="Before go / no-go, production configuration is compared with the confirmed values in each signed CDD (v1.0); any value still marked [confirm] is a go / no-go finding.")
# TP_DMN_SLIDES
import nnww_signavio_topics as TP
slide("dmn", table(["Decision", "Implemented in", "Values match approved table"], TP.deploy_dmn(TP.SCV2_BPDS), [34, 50, 16], size=22),
      title="Decision tables in production", eyebrow="Cutover readiness", notes="Before go / no-go, production rules and configuration are compared with the approved DMN tables in SAP Signavio.")
slide("journeys", table(["Journey", "Signals to watch in hypercare"], TP.deploy_journeys(TP.SCV2_BPDS), [34, 66], size=22),
      title="Journey signals for hypercare", eyebrow="Hypercare", bg=BG2, notes="The hypercare dashboard follows these journey signals daily for the first weeks after go-live.")
import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
slide("value", table(["BPD", "KPIs to watch in hypercare", "Owner"], PV.deploy_value_rows(TP.SCV2_BPDS), [32, 50, 18], size=20),
      title="Business value to watch after go-live", eyebrow="Hypercare",
      notes="Each BPD owner follows these measures in hypercare; process mining in SAP Signavio takes over once the event logs are connected.")
slide("rollback", '<div style="display:flex; gap:32px">' +
      card("Decision point", ["Latest point of return agreed with the S/4 programme: [T-0 + x h]", "Decision by steering on cutover manager's advice"]) +
      card("If we roll back", ["CRM remains the system of record (read-write restored)", "CTI and e-mail routing reverted to CRM", "SCv2 data reset before the next attempt"]) +
      card("After go-live", ["CRM read-only for 60 days as fallback reference", "Issues handled in hypercare, not by rollback"]) + "</div>",
      title="Rollback and contingency", eyebrow="Decision", bg=BG2, notes="Rollback is aligned with the S/4 programme's conversion rollback; exact timings come from mock 3.")

HC = [("Duration", "Up to 6 months after go-live (RFP §2.2.8)"), ("Monitoring", "24 × 7 integration alerts; daily stand-up for the first [4] weeks"),
      ("Support", "Validators as floor support; integrator and NNWW IT on call"), ("Exit (M10)", "Stable KPIs, no open P1 / P2, knowledge transfer to support signed")]
slide("hypercare", table(["Area", "Plan"], [list(h) for h in HC], [22, 78], size=28),
      title="Hand-over to hypercare", eyebrow="After go-live", notes="Hypercare verification phase from the Test Strategy.")

ALLOC4 = [("Cutover manager", "Run sheet, rehearsals, go / no-go preparation"), ("Teams A–D", "Parallel-run fixes, validator support, go-live floor support"),
          ("Integration team", "Production transports, partner switch-over, monitoring"), ("Data migration team", "Mock 3, production loads, reconciliation"),
          ("Change & training", "End-user training, WalkMe, communications"), ("NNWW Customer Service", "Validators, floor support, business verification"),
          ("NNWW IT / City IT", "E-mail forwarding, identity, network, CRM read-only")]
slide("teams", table(["Team", "Role in Deploy"], [list(a) for a in ALLOC4], [28, 72], size=26),
      title="Every team has a go-live role", eyebrow="Team allocation", notes="No new build scope; capacity goes to parallel run, training and cutover.")

DEP4 = [("S/4 programme – conversion weekend and rollback plan", "Cutover", "S24–S26"), ("Contact-centre vendor – production CTI switch", "Go-live", "S26"),
        ("SEW, IVR, Sentryx, Clevest – production endpoints", "Go-live", "S25–S26"), ("City IT – e-mail forwarding, identity", "Go-live", "S26"),
        ("SAP – production support and initial-load message volume", "Cutover", "S26"), ("NNWW communications to customers", "Go-live", "S25")]
slide("deps", table(["Provider", "Needed for", "When"], [list(d) for d in DEP4], [56, 24, 20], size=24),
      title="Dependencies on the program board", notes="Each external dependency needs a named owner and confirmed date.")

RISK4 = [("S/4 conversion weekend moves", "Go-live date moves with it"), ("Mock 3 exceeds the cutover window", "Cutover re-plan or second rehearsal"),
         ("Parallel-run defects late", "Go / no-go at risk"), ("Training completion below target", "Floor support load at go-live"),
         ("Partner production switch fails", "Channel unavailable at go-live"), ("Initial-load message volume throttled", "Load time over window")]
slide("risks", table(["Risk", "Impact", "ROAM"], [[a, b, "[ROAM]"] for a, b in RISK4], [46, 40, 14], size=26) +
      f'<p style="font-size:26px; color:{MUTED}">ROAM: Resolved · Owned · Accepted · Mitigated – decided with the whole train on day 2.</p>',
      title="Risks to ROAM on day 2", eyebrow="Risks", notes="Each risk is resolved, owned, accepted or mitigated in front of the train.")

CAL4 = [("W44", "Sprint 22 planning; parallel run and training start"), ("Daily", "Parallel-run triage; cutover stand-up from S24"),
        ("W49", "M7 – mock 3 dress rehearsal; cutover go / no-go"), ("W50–W51", "Final parallel run; freeze and communications"),
        ("W52–W53", "Cutover weekend and go-live (M8); hypercare starts")]
slide("calendar", table(["When", "Event"], [list(c) for c in CAL4], [22, 78], size=28), title="Deploy cadence and events", eyebrow="Calendar", bg=BG2,
      notes="Sprint events continue; from S24 a daily cutover stand-up replaces the scrum of scrums.")

SLIDES.append(("vote", f'''<section id="vote" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px 128px 150px; display:flex; flex-direction:column; justify-content:center; gap:40px">
<p style="font-size:26px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Confidence vote</p>
<h2 style="font-size:84px; font-weight:700; line-height:1.1; color:{LIGHT}">How confident are you in the go-live plan?</h2>
<p style="font-size:36px; line-height:1.4; color:#D6E7DB">Fist of five: 1 = no confidence · 5 = very confident. Any 1 or 2 is heard and the plan is reworked.</p>
<p style="font-size:30px; line-height:1.4; color:#BFD8C8">Next: finalise objectives and business value · name validators and cutover roles · Sprint 22 planning on day 1 of W44.</p>
<p style="position:absolute; left:128px; bottom:56px; width:1200px; font-size:24px; color:#BFD8C8">Newport News Waterworks · SAP Service Cloud V2 · {TAG}</p>
<aside>Run the vote per stream and for the train. Record the result and any rework items.</aside>
</section>'''))
