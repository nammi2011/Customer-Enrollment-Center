# -*- coding: utf-8 -*-
"""Slides for the test PI (PI 3) – executed inside build_nnww_scv2_pi_deck.py (shares its globals).
Content from the Test Strategy (phases, E2E scenarios, severities, NFRs, acceptance tests), Sprint Plan and Project Plan."""
TS = load("build_nnww_scv2_test_strategy.py", "\n# ================================================================== document\n")
SCEN, PHASES, SEV, NFR, AT = TS["E2E"], TS["PHASES"], TS["SEV"], TS["NFR"], TS["AT"]
FS_TESTS = sum(r["tests"] for r in ROWS.values())
PARTNER = ("Sentryx", "Clevest", "SEW", "IVR", "contact centre", "HRSD", "Cityworks", "M365", "address service")


def e2e_sprint(e):
    partner = any(k in e[3] for k in PARTNER)
    if partner:
        return 18 if e[5] == "Critical" else 19
    return 16 if e[5] in ("Critical", "High") else 17


E2E_SP = {e[0]: e2e_sprint(e) for e in SCEN}
SECS = {"s1": {"description": "Context: where PI 3 sits and what it must prove", "start": "cover"},
        "s2": {"description": "PI 3 objectives, test phases and sprint plan", "start": "objectives"},
        "s3": {"description": "End-to-end scenarios, UAT and team allocation", "start": "e2e_1"},
        "s4": {"description": "Quality gates, dependencies, risks and commitment", "start": "defects"}}

# cover
SLIDES.append(("cover", f'''<section id="cover" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:space-between">
<div style="display:flex; background:{BG1}; padding:20px 28px; border-radius:14px; width:620px"><img src="{LOGO}" alt="Nammiai logo" style="width:560px; height:130px; object-fit:contain"></div>
<div style="display:flex; flex-direction:column; gap:24px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Newport News Waterworks · SAP Service Cloud V2</p>
<h1 style="font-size:110px; font-weight:700; line-height:1.05; color:{LIGHT}">{TAG}</h1>
<p style="font-size:40px; line-height:1.3; color:#D6E7DB">Test and harden · Sprints 16–21 · Weeks 32–43 (months 8.5–11)</p>
</div>
<p style="font-size:26px; color:#BFD8C8">PI planning event: [date] · Release Train Engineer: [name] · v1.0 draft</p>
<aside>PI 3 turns the built solution into an accepted one: SIT 1 and SIT 2, performance and security tests, mock 2, UAT and the eight BPD acceptance sign-offs. Six 2-week sprints, no new build scope.</aside>
</section>'''))

agenda = [("Day 1", ["Business context: what PI 3 must prove", "Test strategy, environments and data", "Stream breakouts 1: SIT, NFR, data, UAT, training", "Draft plan review; management problem-solving"]),
          ("Day 2", ["Planning adjustments and partner test windows", "Stream breakouts 2: finalise plans and objectives", "Program board: dependencies and risks (ROAM)", "Confidence vote, plan rework if needed, retrospective"])]
slide("agenda", '<div style="display:flex; gap:40px">' + "".join(card(d, [f"{i + 1}. {x}" for i, x in enumerate(l)]) for d, l in agenda) + "</div>",
      title="Two days to a committed PI 3 plan", eyebrow="Agenda", notes="Standard SAFe PI planning agenda; breakouts are organised by test stream rather than by feature team.")

phases = [("PI 0", "Discover & design", "S1–S5", "W1–11"), ("PI 1", "Build wave 1", "S6–S10", "W12–21"), ("PI 2", "Build wave 2", "S11–S15", "W22–31"),
          ("PI 3", "Test & harden", "S16–S21", "W32–43"), ("Deploy", "Parallel run & cutover", "S22–S26", "W44–53")]
bars = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:{HEAD if p == "PI 3" else ("#5E7F6C" if p in ("PI 0", "PI 1", "PI 2") else "#7A8A80")}; padding:28px; border-radius:12px{"; box-shadow:0 0 0 6px #9FD3B0" if p == "PI 3" else ""}">'
               f'<h3 style="font-size:36px; font-weight:700; color:{LIGHT}">{esc(p)}</h3><p style="font-size:26px; color:{LIGHT}">{esc(n)}{" – done" if p in ("PI 0", "PI 1", "PI 2") else ""}</p>'
               f'<p style="font-size:24px; color:#E3EEE6">{esc(s)} · {esc(w)}</p></div>' for p, n, s, w in phases)
ms = [("M4", "W31", "Build complete, mock 1 – entry to PI 3"), ("M5", "W39", "SIT 2 exit; performance and security passed"), ("M6", "W43", "UAT sign-offs (8 BPDs); go / no-go for parallel run"),
      ("M7", "W49", "Mock 3 dress rehearsal"), ("M8", "W53", "Go-live with S/4HANA")]
slide("roadmap", f'<div style="display:flex; gap:16px">{bars}</div>' + table(["Milestone", "Week", "Meaning"], [list(m) for m in ms], [16, 14, 70], size=26),
      title="PI 3 proves the solution before go-live", eyebrow="Where we are",
      notes="Build is complete (M4). PI 3 ends with the eight UAT sign-offs (M6) and the go / no-go for the parallel run.")

nums = [("6", "test sprints"), (str(len(SCEN)), "end-to-end scenarios"), (str(len(AT) + FS_TESTS), "acceptance + functional test cases"), ("8", "BPD acceptance sign-offs")]
big = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:#FFFFFF; padding:36px; border-radius:14px; border:1px solid #D5DED6">'
              f'<p style="font-size:110px; font-weight:700; line-height:1; color:{HEAD}">{esc(n)}</p><p style="font-size:30px; color:{MUTED}">{esc(t)}</p></div>' for n, t in nums)
slide("glance", f'<div style="display:flex; gap:28px">{big}</div><p style="font-size:32px; line-height:1.4; color:{BODY}">'
      f'{len(AT)} story acceptance tests (Given / When / Then) and {FS_TESTS} functional test cases from the 22 FS feed SIT regression; '
      f'{len(SCEN)} end-to-end scenarios cover all 8 BPDs across SCv2, Integration Suite, S/4HANA and partner systems.</p>',
      title="PI 3 at a glance", eyebrow="Scope", notes="Counts from the Test Strategy test-case workbook and the functional specifications.")

slide("flow", f'<img src="{E2E}" alt="End-to-end business flow across the 8 BPDs: contact, customer and account, move-in, metering and field, billing, payment, move-out; BPD-08 channels above, case management and regulatory cases below" style="width:1664px; height:690px; object-fit:contain; background:#FFFFFF; border-radius:12px">',
      title="SIT and UAT test the whole customer lifecycle", eyebrow="Business flow", bg=BG2,
      notes="Each end-to-end scenario follows a path through this flow, from contact to move-out, including channels and cases.")

OBJ3 = [("1", "SIT 1: all SCv2 ↔ Integration Suite ↔ S/4 flows pass, no open P1 / P2", "S16–S17"),
        ("2", f"SIT 2: all {len(SCEN)} end-to-end scenarios pass with partner systems (M5)", "S18–S19"),
        ("3", "Performance: NFR targets met at production volume", "S19"),
        ("4", "Security and penetration test: no high findings; PCI check passed", "S19"),
        ("5", "Mock 2 reconciled (100 % counts, ≥ 99 % samples) as UAT data", "S19"),
        ("6", "UAT and the 8 BPD acceptance sign-offs (M6)", "S20–S21"),
        ("7", "Training material, train-the-trainer and draft cutover plan ready", "S20–S21")]
slide("objectives", table(["#", "Committed PI objective", "Sprints", "BV"], [[*o, "[ ]"] for o in OBJ3], [5, 72, 14, 9], size=26),
      title="Seven committed objectives", eyebrow="PI 3 objectives",
      notes="Business Owners assign business value (BV, 1–10). Exit of PI 3 is the go / no-go for the parallel run.")
UNC3 = [("U1", "IVR scenarios E2E-06 and E2E-11 against the live IVR vendor test system", "Vendor test environment availability"),
        ("U2", "SEW scenarios E2E-05 and E2E-10 in SEW's test environment", "SEW environment and PCI review"),
        ("U3", "Automated regression covering ≥ [70] % of critical scenarios", "Test-automation tooling in place"),
        ("U4", "Parallel-run validator onboarding started in S21", "Depends on UAT exit timing")]
slide("uncommitted", table(["#", "Uncommitted objective", "Why uncommitted"], [list(u) for u in UNC3], [6, 56, 38], size=26) +
      f'<p style="font-size:28px; color:{MUTED}">Planned and counted in capacity, but dependent on partners or tooling outside the train\'s control.</p>',
      title="Four uncommitted objectives", eyebrow="PI 3 objectives", notes="Uncommitted objectives protect predictability on partner-dependent scenarios.")

ph_names = ["SIT 1 – SAP internal", "SIT 2 – partner integration", "Data migration test (mock 1–3)", "Performance and load test", "Security test", "Regression test", "User acceptance test (UAT)"]
ph_sp = {"SIT 1 – SAP internal": "S16–S17", "SIT 2 – partner integration": "S18–S19", "Data migration test (mock 1–3)": "S19 (mock 2)", "Performance and load test": "S19",
         "Security test": "S19", "Regression test": "Every sprint", "User acceptance test (UAT)": "S20–S21"}
ph = [p for p in PHASES if p[0] in ph_names]
for pi_, chunk in enumerate((ph[:4], ph[4:])):
    slide(f"phases_{pi_ + 1}", table(["Test phase", "Sprints", "Entry criteria", "Exit criteria"], [[p[0], ph_sp[p[0]], p[5], p[6]] for p in chunk], [22, 13, 32, 33], size=24),
          title=f"Test phases in PI 3 ({pi_ + 1}/2)", eyebrow="Test strategy", bg=BG1 if pi_ == 0 else BG2,
          notes="From the Test Strategy v1.0. Each phase has explicit entry and exit criteria; exit criteria gate the milestones M5 and M6.")

SPR3 = [(16, "SIT readiness and SIT 1 start: test data from mock 1", "Environment and data ready; SIT 1 scripts loaded"),
        (17, "SIT 1 execution and defect fixing", "All SAP-internal flows pass; no open P1 / P2"),
        (18, "SIT 2 with partner systems", "Partner interfaces tested end to end"),
        (19, "SIT 2 exit (M5); performance, security; mock 2", "NFR and security passed; mock 2 reconciled"),
        (20, "UAT BPD-01 … BPD-04; training material", "UAT scripts BPD-01 … 04 passed"),
        (21, "UAT BPD-05 … BPD-08; sign-offs (M6); go / no-go", "8 BPD acceptance sign-offs")]
slide("sprints", table(["Sprint", "Weeks", "Goal", "Exit criteria"], [[f"S{k}", sweeks(k), g, x] for k, g, x in SPR3], [10, 14, 42, 34], size=26),
      title="Six test sprints", eyebrow="Sprint plan", notes="Goals and exit criteria from the Sprint Plan v1.0, section 7.")

E2E_ROWS = sorted(SCEN, key=lambda e: (E2E_SP[e[0]], e[0]))
for ci in range(0, len(E2E_ROWS), 9):
    ch = E2E_ROWS[ci:ci + 9]
    n_ = ci // 9 + 1
    slide(f"e2e_{n_}", table(["Scenario", "Name", "BPDs", "Priority", "Sprint"], [[e[0], e[1], e[2], e[5], f"S{E2E_SP[e[0]]}"] for e in ch], [11, 48, 20, 11, 10], size=24),
          title=f"End-to-end scenarios by sprint ({n_}/{(len(E2E_ROWS) + 8) // 9})", eyebrow="SIT", bg=BG1 if n_ % 2 else BG2,
          notes="SAP-internal scenarios run in SIT 1 (S16–S17); scenarios with partner systems in SIT 2 (S18–S19). Critical scenarios first.")

uat = []
for b, c in CONS.items():
    n_at = sum(1 for a in AT if a[1] == b)
    n_e = sum(1 for e in SCEN if b in e[2])
    uat.append([b, c[1], "S20" if b <= "BPD-04" else "S21", f"{c[3]}" + (f" / {c[4]}" if c[4] != "—" else ""), n_at, n_e])
slide("uat", table(["BPD", "Name", "Sprint", "Approver / co-approver", "Accept. tests", "E2E"], uat, [10, 34, 9, 29, 10, 8], size=24),
      title="UAT and BPD acceptance per epic", notes="Each BPD is accepted by its approver after its UAT scripts pass. Acceptance tests come from the story acceptance criteria; E2E counts scenarios touching the BPD.")

ALLOC = [("Test & quality team", "SIT execution and evidence, automation, NFR and security coordination, defect triage"),
         ("Teams A–D", "Defect fixing ([30] % capacity reserved), regression updates, UAT support for their BPDs"),
         ("Integration team", "Partner connectivity, SIT 2 support, performance tuning of iFlows and APIs"),
         ("Data migration team", "Mock 2 in S19, reconciliation, mock 3 preparation"),
         ("Change & training", "Training material, WalkMe content, train-the-trainer in S20–S21"),
         ("NNWW key users", "UAT execution in S20–S21, [1–2] per BPD; BPD approvers sign off"),
         ("Partners", "SIT 2 test windows in S18–S19: Sentryx, Clevest, SEW, IVR, PromisePay, HRSD")]
import nnww_ami_workshop_confirm as WC
drows = WC.scv2_test_rows(CONS)
slide("decisions", table(["BPD", "Name", "Open questions", "[confirm] values", "CDDs", "All logged"], drows, [9, 37, 13, 13, 18, 10], size=22),
      title="Design decisions carried into test", eyebrow="Design decisions",
      notes="Entry to SIT 1 (S16) needs every BPD decision logged and every [confirm] value applied in QAS configuration; UAT scripts reference the decision log so testers check the agreed values, not the proposals.")
# TP_DMN_SLIDES
import nnww_signavio_topics as TP
slide("dmn", table(["Decision", "Test cases", "Processes", "Test level"], TP.test_dmn(TP.SCV2_BPDS), [32, 16, 24, 28], size=22),
      title="Decision tables to test", eyebrow="Decisions (DMN)", notes="At least one test case per rule, built from the approved DMN table; the process owner signs off the results in UAT.")
slide("journeys", table(["Journey", "Stages", "Processes", "Test approach"], TP.test_journeys(TP.SCV2_BPDS), [32, 10, 12, 46], size=22),
      title="Customer journeys as end-to-end tests", eyebrow="Customer journeys", bg=BG2, notes="Each journey is walked end to end in UAT, with Customer Service playing the persona.")
import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
slide("value", table(["BPD", "Why it matters to NNWW", "KPIs to baseline in UAT", "Owner"], PV.test_value_rows(TP.SCV2_BPDS), [26, 32, 28, 14], size=20),
      title="Business value UAT must prove", eyebrow="Every process in detail",
      notes="UAT sign-off confirms each process works for the business reason it exists; the KPIs are baselined on test data so hypercare can compare.")
slide("teams", table(["Team", "Role in PI 3"], [list(a) for a in ALLOC], [26, 74], size=26),
      title="Every team has a test-phase role", eyebrow="Team allocation", notes="PI 3 has no new build scope; team capacity goes to testing, fixing and preparing deployment.")

slide("defects", table(["Severity", "Definition", "Resolution target"], [list(s) for s in SEV], [18, 48, 34], size=26) +
      f'<p style="font-size:28px; color:{BODY}">Daily defect triage in SIT and UAT; every fix is a bug linked to its failing test case and story. P1 / P2 block phase exit.</p>',
      title="Defects are triaged daily", eyebrow="Quality gates", notes="Severity model from the Test Strategy v1.0.")

for ni, ch in enumerate((NFR[:5], NFR[5:])):
    slide(f"nfr_{ni + 1}", table(["Requirement", "Target", "How tested"], [list(n) for n in ch], [30, 38, 32], size=24),
          title=f"Non-functional targets to prove in S19 ({ni + 1}/2)", eyebrow="Quality gates", bg=BG2, notes="Values in brackets are confirmed with NNWW before the performance test.")

ENTRY = [("All 22 developments in QAS; FUT passed (M4)", "Build Tracker"), ("Mock 1 reconciled; SIT test data loaded", "Data migration lead"),
         ("SIT 1 / SIT 2 scripts and E2E data approved", "Test lead"), ("Partner test windows booked for S18–S19", "Integration lead"),
         ("UAT testers named per BPD; UAT scripts drafted", "NNWW BPD owners"), ("Defect tool, triage roles and SLAs agreed", "Test lead")]
slide("entry", table(["Entry criterion", "Owner", "Status"], [[a, b, "[ ]"] for a, b in ENTRY], [60, 28, 12], size=26),
      title="PI 3 entry criteria", eyebrow="Readiness", notes="Confirm status at the start of PI planning; any open item becomes a risk or dependency.")

DEP3 = [("Partner test environments (Sentryx, Clevest, SEW, IVR, PromisePay, HRSD)", "SIT 2", "S18–S19"),
        ("S/4 QAS refreshed to production size", "Performance test, mock 2", "S19"),
        ("CVI complete for all customers (S/4 programme)", "Mock 2", "S19"),
        ("Penetration-test provider scheduled", "Security test", "S19"),
        ("NNWW key users released for UAT", "UAT", "S20–S21"),
        ("Training environment with UAT data", "Train-the-trainer", "S20")]
slide("deps", table(["Provider", "Needed for", "When"], [list(d) for d in DEP3], [52, 30, 18], size=24),
      title="Dependencies on the program board", notes="External dependencies are owned on the program board; each needs a named owner at planning.")

RISK3 = [("Partner test environment unavailable", "SIT 2 slips; M5 at risk"), ("Defect volume exceeds reserved capacity", "SIT exit delayed"),
         ("Performance targets missed (Customer Hub, alerts)", "Tuning in S19–S20"), ("Mock 2 reconciliation gaps", "UAT data quality"),
         ("Key users not available for UAT", "Sign-offs (M6) delayed"), ("High security findings late", "Go / no-go at risk")]
slide("risks", table(["Risk", "Impact", "ROAM"], [[a, b, "[ROAM]"] for a, b in RISK3], [48, 38, 14], size=26) +
      f'<p style="font-size:26px; color:{MUTED}">ROAM: Resolved · Owned · Accepted · Mitigated – decided with the whole train on day 2.</p>',
      title="Risks to ROAM on day 2", eyebrow="Risks", notes="Each risk is resolved, owned, accepted or mitigated in front of the train.")

CAL3 = [("W32", "Sprint 16 planning; SIT readiness"), ("Daily", "Defect triage in SIT and UAT"), ("Weekly", "Test status, CAB, RAID, design authority"),
        ("W39", "M5 – SIT 2 exit; performance and security passed"), ("W43", "M6 – 8 BPD sign-offs; go / no-go for parallel run; Deploy planning")]
slide("calendar", table(["When", "Event"], [list(c) for c in CAL3], [22, 78], size=28), title="PI 3 cadence and events", eyebrow="Calendar", bg=BG2,
      notes="Sprint events continue every two weeks; test status replaces the story demo in sprint reviews.")

slide("exit", '<div style="display:flex; gap:32px">' +
      card("Exit to Deploy", ["8 BPD acceptance sign-offs (M6)", "No open P1 / P2 defects", "NFR and security tests passed", "Mock 2 reconciled; mock 3 planned"]) +
      card("Deploy readiness", ["Training material and trainers ready", "Cutover plan v1 and runbook drafted", "Validator group named for parallel run", "Go / no-go approved by steering"]) + "</div>",
      title="PI 3 exit criteria", eyebrow="Quality gates", notes="These gate the Deploy increment: parallel run, mock 3 and cutover.")

SLIDES.append(("vote", f'''<section id="vote" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px 128px 150px; display:flex; flex-direction:column; justify-content:center; gap:40px">
<p style="font-size:26px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Confidence vote</p>
<h2 style="font-size:84px; font-weight:700; line-height:1.1; color:{LIGHT}">How confident are you in the PI 3 plan?</h2>
<p style="font-size:36px; line-height:1.4; color:#D6E7DB">Fist of five: 1 = no confidence · 5 = very confident. Any 1 or 2 is heard and the plan is reworked.</p>
<p style="font-size:30px; line-height:1.4; color:#BFD8C8">Next: finalise objectives and business value · confirm partner test windows · Sprint 16 planning on day 1 of W32.</p>
<p style="position:absolute; left:128px; bottom:56px; width:1200px; font-size:24px; color:#BFD8C8">Newport News Waterworks · SAP Service Cloud V2 · {TAG}</p>
<aside>Run the vote per stream and for the train. Record the result and any rework items.</aside>
</section>'''))
