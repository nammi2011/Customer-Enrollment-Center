# -*- coding: utf-8 -*-
"""NNWW AMI – PowerPoint decks: PI planning decks (PI 1, PI 2, PI 3, Deploy increment) for the AMI track, the AMI
workshop kickoff deck for all sprints, and one workshop material deck per AMI workshop; then assembles the AMI
Planning Pack folder (decks as PPTX + PDF, supporting plans, workshop materials, UAT scripts, README).

Usage: python build_nnww_ami_decks.py [--no-pdf]
"""
import os, sys, shutil, subprocess, collections, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_ami_master as M
import nnww_ami_figs as F
import build_nnww_ami_plans as P
from nnww_ami_deck import Deck
from nnww_ami_common import devs_of, bpd_procs, xlsx, FIT

OUT = M.OUT
PACK = os.path.join(OUT, "AMI Planning Pack")
WMAT = os.path.join(OUT, "Workshop Materials")
SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
BACKLOG = M.build_backlog()
STORY = {s["ref"]: s for v in BACKLOG.values() for s in v["stories"]}
ARCH = F.architecture_png()
PI_SPRINTS = {"PI 1": range(6, 11), "PI 2": range(11, 16), "PI 3": range(16, 22), "Deploy": range(22, 27)}
MILESTONES = [("M2", "S5", "AMI BPD sign-offs and design package"), ("M3", "S10", "Wave-1 AMI system demo on Sentryx sandbox"), ("M4", "S15", "AMI build complete; mock 1"),
              ("M5", "S19", "SIT exit incl. performance (133,500 reads)"), ("M6", "S21", "AMI UAT acceptance"), ("M7", "S24", "Mock 3 incl. command authority switch"), ("M8", "S26", "Combined go-live; first MNRR in S/4")]
RISKS = [("Sentryx Installation API cannot upsert (EN-01 scope grows)", "Mueller answer by iteration 1.1; fallback: activity stamp + Integration Suite state diff", "Owned"),
         ("MNRR capacity: 133,500 reads within 30 minutes", "Performance test S19; SFTP fallback; 8 parallel consumers", "Mitigated"),
         ("Valve command state model differs from assumptions", "Command walkthrough in S1; sandbox simulation; UNKNOWN state handling", "Owned"),
         ("Crosswalk quality below 99 % at mock 1", "Cleansing from S5; weekly reconciliation report", "Owned"),
         ("Shared key users overloaded with SCv2", "AMI workshops only in free SCv2 slots; combined refinement", "Mitigated"),
         ("Emergency disconnect needed during cutover", "Clevest field crews; emergency-stop procedure", "Accepted")]


def footer(t):
    return f"Newport News Waterworks · Sentryx AMI with SAP S/4HANA Utilities · {t}"


# ================================================================== PI decks
def items_in(pi):
    return [it for it in P.ITEMS if it["sprint"] in PI_SPRINTS[pi]]


def pi_deck(pi):
    D = Deck(footer(f"AMI track – {pi} planning"))
    sp = PI_SPRINTS[pi]
    D.title_slide(f"AMI track – {pi} {'Planning' if pi != 'Deploy' else 'Increment Planning'}", f"Sprints S{sp[0]}–S{sp[-1]} · {P.PH_OF[sp[0]]}",
                  f"{M.DATE} · parallel track with SCv2 · two-tier reduced scope")
    D.bullets("Agenda", ["Programme and AMI context", "PI objectives", "Architecture and scope reminder", "Sprint goals and backlog", "Team capacity and load", "Dependencies, milestones and risks (ROAM)", "Confidence vote"], "Agenda")
    D.picture("Two-tier AMI architecture (reduced scope)", ARCH, "Context")
    obj = {"PI 1": ["Device lifecycle with SMDS running end to end on the Sentryx sandbox (AMI-BPD-01)", "Daily midnight reads and bill-cycle reads posted in S/4 QAS (AMI-BPD-02)", "FEH / PPO and reconciliation service in place", "Wave-1 AMI system demo (M3) with SCv2"],
           "PI 2": ["Remote disconnect / reconnect with notice gate, approval, hold and fallback (AMI-BPD-03)", "Leak, high-usage and meter events routed with storm mode (AMI-BPD-04)", "AMI cockpit, KPIs and audit (AMI-BPD-05)", "AMI conversions ready for mock 1; build complete (M4)"],
           "PI 3": ["SIT 1 and SIT 2 with Sentryx sandbox, Clevest and SCv2 (M5)", "Performance: 133,500 reads in 30 minutes; 400 commands per run", "UAT for 5 AMI BPDs and acceptance (M6)", "Mock 2 with SMDS initial load"],
           "Deploy": ["Parallel read validation over two bill cycles", "AMI end-user training for 50 users (6 roles)", "Mock 3 dress rehearsal incl. command authority switch (M7)", "Combined cutover; first MNRR in S/4; hypercare (M8)"]}[pi]
    D.cards(f"{pi} objectives – AMI track", [("Committed", obj[:2]), ("Committed", obj[2:3]), ("Stretch / milestone", obj[3:])], "Objectives", 14)
    D.table_slides("Sprint goals", ["Sprint", "Weeks", "AMI goal"], [(f"S{k}", "–".join(f"W{w}" for w in P.sweeks(k)), P.AMI_GOALS[k]) for k in sp], [0.7, 1.0, 8], per=7, eyebrow="Plan", size=12, row_h=0.6)
    its = items_in(pi)
    if pi in ("PI 1", "PI 2"):
        D.table_slides("Backlog committed in this PI", ["Item", "Type", "Ref", "Story", "Team", "Sprint", "Pts"],
                       [(it["id"], it["type"], it["ref"], it["text"], it["team"], f"S{it['sprint']}", round(it["pts"])) for it in its], [0.9, 0.9, 0.7, 5.5, 1.2, 0.6, 0.4], per=7, eyebrow="Backlog", size=10, row_h=0.5)
        D.table_slides("Developments in this PI", ["Dev", "Title", "Team", "Iterations", "Effort (pd)"],
                       [(d, M.DEVS[d][2], p[2], f"S{M.IT2S(p[0])}–S{M.IT2S(p[1])}", sum(p[3])) for d, p in sorted(M.PLAN.items(), key=lambda x: x[1][0]) if M.IT2S(p[1]) in sp], [0.8, 4.5, 1.6, 1.2, 1], per=10, eyebrow="Build")
        import nnww_ami_workshop_confirm as WC
        for bid in WC.AMI_WAVE[pi]:
            D.table_slides(f"Decide before build: {bid} {[b[1] for b in M.CONS if b[0] == bid][0]}", ["Decision for NNWW", "Proposed value", "Source"], WC.pi_decisions(bid),
                           [5.6, 3.8, 1.4], per=8, eyebrow="Design decisions", size=11, row_h=0.55)
        import nnww_signavio_topics as TP  # TP_DMN_SLIDES
        D.table_slides(f"Decision tables built in AMI {pi}", ["Decision", "Processes in this PI", "Implemented in", "Rules"], TP.pi_dmn(WC.AMI_WAVE[pi]), [3.2, 2.2, 4.4, 0.8],
                       eyebrow="Decisions (DMN)", size=11, row_h=0.55)
        D.table_slides(f"Customer journeys AMI {pi} delivers", ["Journey", "Stages served", "Processes in this PI", "Signal"], TP.pi_journeys(WC.AMI_WAVE[pi]), [2.8, 3.0, 2.2, 3.0],
                       eyebrow="Customer journeys", size=11, row_h=0.55)
        import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
        D.table_slides(f"Why the BPDs in AMI {pi} matter", ["BPD", "Why it matters to NNWW", "How we will measure it"], PV.pi_value_rows(WC.AMI_WAVE[pi]), [2.8, 4.8, 3.2],
                       eyebrow="Every process in detail", size=11, row_h=0.6)
        for b in WC.AMI_WAVE[pi]:
            D.table_slides(f"{b} – processes and their value", ["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit"], PV.pi_proc_rows(b), [2.6, 3.2, 3.0, 3.0], per=6, eyebrow="Every process in detail", size=10, row_h=0.7)
        s = D.slide("Team capacity and load (points)", "Capacity")
        D.table(s, 0.6, 1.6, 12.1, ["Team", "Velocity"] + [f"S{k}" for k in sp], [(t, M.VELOCITY[t], *[round(P.LOAD[(t, k)]) for k in sp]) for t in M.TEAMS if t != "Platform"], [2, 1] + [1] * len(sp), 12, 0.5)
        D.text(s, 0.6, 4.3, 12, 1, [("Load ≤ velocity in every sprint after levelling; IP sprints S10 and S15 are buffer. Shared Data migration team capacity agreed with SCv2.", 13, False)])
        D.table_slides("Blocking dependencies", ["Development", "Needs", "By"], M.BLOCKING, [1.6, 7, 1.4], per=8, eyebrow="Dependencies", size=11, row_h=0.55)
    elif pi == "PI 3":
        D.table_slides("Test levels", ["Level", "Who", "When", "Scope", "Exit"], [l for l in __import__("build_nnww_ami_test_cutover").LEVELS], [1.6, 1.7, 0.8, 3.4, 1.8], per=9, eyebrow="Test", size=10, row_h=0.5)
        D.table_slides("End-to-end scenarios", ["Id", "Scenario", "Flow", "Priority"], [(e[0], e[1], e[4], e[5]) for e in M.E2E], [0.8, 2.6, 6, 0.8], per=7, eyebrow="Test", size=10, row_h=0.6)
        D.cards("UAT and acceptance", [("UAT S20", ["AMI-BPD-01 device lifecycle", "AMI-BPD-02 reading", "AMI-BPD-03 connection management"]), ("UAT S21", ["AMI-BPD-04 events and alerts", "AMI-BPD-05 operations", "BPD acceptance sign-off (M6)"]),
                                                  ("Entry / exit", ["Entry: SIT exit, data, roles", "Exit: no open P1 / P2", "191 UAT steps, E2E runs per BPD"])], "UAT")
        import nnww_ami_workshop_confirm as WC
        D.table_slides("Design decisions carried into test", ["BPD", "Name", "Open questions", "[confirm] values", "CDDs", "All logged"], WC.ami_test_rows(M.CONS),
                       [1.3, 4, 1.3, 1.3, 2.2, 1], eyebrow="Design decisions", size=12, row_h=0.5)
        import nnww_signavio_topics as TP
        D.table_slides("Decision tables to test", ["Decision", "Test cases", "Processes", "Test level"], TP.test_dmn(TP.AMI_BPDS), [3.4, 1.6, 2.6, 3.0], eyebrow="Decisions (DMN)", size=11, row_h=0.55)
        D.table_slides("Customer journeys as end-to-end tests", ["Journey", "Stages", "Processes", "Test approach"], TP.test_journeys(TP.AMI_BPDS), [3.4, 1, 1.2, 5], eyebrow="Customer journeys", size=11, row_h=0.55)
        import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
        D.table_slides("Business value UAT must prove", ["BPD", "Why it matters to NNWW", "KPIs to baseline in UAT", "Owner"], PV.test_value_rows(TP.AMI_BPDS), [2.8, 3.6, 3.0, 1.4],
                       eyebrow="Every process in detail", size=11, row_h=0.6)
    else:
        D.table_slides("AMI cutover tasks", ["#", "Day", "Time", "Task", "Owner"], [(f"AC{i + 1:02d}", f"D{t[1]:+d}", t[2], t[3], t[5]) for i, t in enumerate(M.CUTOVER)], [0.6, 0.6, 0.6, 7, 2], per=8, eyebrow="Cutover", size=10, row_h=0.55)
        D.cards("Checkpoints and rollback", [("Checkpoints", ["A-CP1 freeze ready D-7", "A-CP2 stop confirmed D-3", "A-CP3 technical ready D-1 11:00", "A-CP4 AMI go D-1 15:00"]),
                                             ("Rollback before A-CP4", ["iFlows back to ECC", "Built-in Sentryx–ECC integration on", "Command authority stays in ECC"]),
                                             ("Hypercare", ["Reads ≥ 98.5 % by 06:30", "Commands ≥ 95 % in 30 min", "Reconciliation < 0.1 %"])], "Cutover")
        import nnww_ami_workshop_confirm as WC
        D.table_slides("Production configuration matches the signed CDDs", ["CDD", "Area", "[confirm] values", "Moves to production by", "Checked"], WC.ami_config_rows(M.CONFIG),
                       [1.1, 4.6, 1.4, 3.2, 1], eyebrow="Cutover readiness", size=12, row_h=0.5)
        import nnww_signavio_topics as TP
        D.table_slides("Decision tables in production", ["Decision", "Implemented in", "Values match approved table"], TP.deploy_dmn(TP.AMI_BPDS), [3.6, 5.4, 1.6], eyebrow="Cutover readiness", size=11, row_h=0.55)
        D.table_slides("Journey signals for hypercare", ["Journey", "Signals to watch in hypercare"], TP.deploy_journeys(TP.AMI_BPDS), [3.6, 7], eyebrow="Hypercare", size=11, row_h=0.55)
        import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
        D.table_slides("Business value to watch after go-live", ["BPD", "KPIs to watch in hypercare", "Owner"], PV.deploy_value_rows(TP.AMI_BPDS), [3.4, 5.4, 2.0], eyebrow="Hypercare", size=11, row_h=0.6)
        D.table_slides("Training", ["Role", "Audience", "Users", "Sprint"], [(a[0], a[1], a[2], f"S{a[3]}") for a in M.AUD], [1.5, 3, 1, 1], eyebrow="Readiness", size=12, row_h=0.5)
    ws = [w for w in P.WSH if w["sprint"] in sp]
    if ws:
        D.table_slides("AMI workshops in this PI", ["Id", "When", "Workshop", "Category"], [(w["id"], f"W{w['week']} {w['day']} {w['start']}", w["title"], w["cat"]) for w in ws], [1.2, 1.4, 6, 1.6], per=10, eyebrow="Workshops", size=10, row_h=0.45)
    D.table_slides("Milestones", ["Milestone", "Sprint", "AMI content"], MILESTONES, [1, 1, 8], eyebrow="Plan", size=12, row_h=0.5)
    D.table_slides("Risks (ROAM)", ["Risk", "Response", "ROAM"], RISKS, [4.5, 5, 1], eyebrow="Risks", size=11, row_h=0.6)
    s = D.slide("Confidence vote", "Close")
    D.text(s, 0.7, 1.8, 12, 4, [("Fist of five on the AMI " + pi + " objectives", 22, True), ("Votes of 1–2 are discussed and the plan adjusted before commitment.", 16, False),
                                ("Outputs: committed objectives, team plans, ROAM-ed risks, dependency board.", 16, False)])
    name = {"PI 1": "NNWW_AMI_PI1_Planning", "PI 2": "NNWW_AMI_PI2_Planning", "PI 3": "NNWW_AMI_PI3_Planning", "Deploy": "NNWW_AMI_Deploy_Increment_Planning"}[pi]
    path = os.path.join(OUT, name + ".pptx")
    D.save(path)
    return path, D.n


def kickoff():
    D = Deck(footer("AMI workshop kickoff – all sprints"))
    D.title_slide("AMI Fit-to-Standard Workshop Kickoff", f"{len(P.WSH)} workshops across the programme sprints", f"{M.DATE} · parallel track with SCv2")
    D.bullets("Why we are here", ["NNWW moves the Sentryx integration from custom ECC programs to the SAP standard S/4HANA AMI framework", "Sentryx stays the operational meter and command platform; S/4 is the commercial system of record",
                                  "Workshops confirm the SAP standard flow, decide the deltas and sign off 5 AMI BPDs by sprint 5", "Discovery answers are confirmed, not asked again"], "Context")
    D.picture("Two-tier AMI architecture", ARCH, "Context")
    D.table_slides("Five AMI business process documents", ["BPD", "Title", "Owner", "Co-owner", "Wave", "Processes"], [(b[0], b[1], b[3], b[4], f"PI {b[5]}", len(bpd_procs(b[0]))) for b in M.CONS], [1.3, 3.6, 2, 1.8, 0.7, 1], eyebrow="Scope", size=12, row_h=0.55)
    D.cards("Fit-to-standard method", [("Before", ["Pre-workshop questions per department", "Draft BPD flows"]), ("In the workshop", ["Demo of the SAP standard flow", "Deltas: configuration vs development", "Decisions recorded"]),
                                       ("After", ["Playback of the BPD", "Sign-off", "Backlog updated"])], "Method")
    import nnww_ami_workshop_confirm as WC
    for b in M.CONS:
        rules, exc = WC.rules_exc(b[0])
        D.cards(f"{b[0]} {b[1]}: rules and exceptions", [("Business rules to confirm", rules), ("Exceptions and handling", exc)], "What the workshop confirms", size=13)
        D.table_slides(f"{b[0]}: decisions and values to confirm", ["Decision for NNWW", "Proposed value", "Source"], WC.decisions(b[0]), [5.6, 3.8, 1.4],
                       per=8, eyebrow="What the workshop confirms", size=11, row_h=0.55)
    D.table_slides("IS-U device and meter reading configuration", ["CDD", "Configuration topic", "NNWW proposal covers"], WC.topics(), [1.1, 4.6, 5.2],
                   per=13, eyebrow="Configuration topics", size=10, row_h=0.38)
    cnt = collections.Counter(w["sprint"] for w in P.WSH)
    D.table_slides("Workshops per sprint", ["Sprint", "PI", "Workshops", "Categories"], [(f"S{k}", P.PI_OF[k], cnt[k], ", ".join(sorted({w['cat'] for w in P.WSH if w['sprint'] == k}))) for k in sorted(cnt)], [0.8, 0.8, 1, 7], per=10, eyebrow="Calendar", size=11, row_h=0.45)
    for k in sorted(cnt):
        D.table_slides(f"Sprint {k} – AMI workshops", ["Id", "When", "Workshop", "Participants"], [(w["id"], f"W{w['week']} {w['day']} {w['start']} ({w['dur']})", w["title"], w["who"]) for w in P.WSH if w["sprint"] == k],
                       [1.2, 1.8, 4.5, 3.5], per=8, eyebrow=f"Sprint {k}", size=10, row_h=0.55)
    by = collections.Counter(d for w in P.WSH for q in w["questions"] for d in P.depts(w["who"]))
    D.table_slides("Questionnaire load per department", ["Department", "Questions to confirm"], sorted(by.items()), [4, 2], eyebrow="Questionnaires", size=12, row_h=0.45)
    D.bullets("Next steps", ["Key users named per workshop by end of sprint 1", "Department answers returned 3 working days before each workshop", "Mueller confirms API specs and sandbox (F01–F07)", "BPD sign-off target: sprint 5"], "Close")
    path = os.path.join(OUT, "NNWW_AMI_Workshop_Kickoff_All_Sprints.pptx")
    D.save(path)
    return path, D.n


# ================================================================== workshop materials
AGENDA = {"Impact assessment": ["Context: ECC today vs S/4HANA with SAP AMI", "Walk-through per area: as-is, to-be, changes", "Impact ratings and role changes", "As-is questions I01–I12", "Decisions and actions"], "Kickoff": ["Context and two-tier model", "5 AMI BPDs", "Method", "What each BPD workshop confirms", "Calendar", "Questionnaires and next steps"], "Partner session": ["API contracts", "Sandbox and test meters", "Open questions", "Actions"],
          "Fit-to-standard": ["Objectives", "BPD context", "SAP standard flows and fit", "Questions and decisions", "Actions"], "Playback": ["BPD summary", "Flows per process", "Decisions and developments", "Backlog", "Sign-off"],
          "Design walkthrough": ["Developments", "FS walkthrough", "Test cases", "Actions"], "Data migration": ["Objects", "Reconciliation", "Mock results", "Actions"], "Backlog refinement": ["Next sprint items", "Acceptance criteria", "Estimates"],
          "Sprint review": ["Sprint goal", "Demo", "Acceptance", "Feedback"], "UAT preparation": ["Scripts", "E2E runs", "Entry / exit", "Test data"], "Cutover": ["AMI runbook", "Checkpoints", "Rollback", "Roles"]}


def fname(s):
    return re.sub(r'[\\/:*?"<>|]', "-", s)[:90]


def material(w):
    D = Deck(footer(f"{w['id']} {w['title'][:70]}"))
    D.title_slide(f"{w['id']}  {w['title']}", f"{w['cat']} · Sprint {w['sprint']} ({P.PI_OF[w['sprint']]}) · W{w['week']} {w['day']} {w['start']} · {w['dur']}", w["who"],
                  notes="Objectives: " + "; ".join(w["objectives"]))
    D.cards("Agenda and objectives", [("Agenda", AGENDA[w["cat"]]), ("Objectives", w["objectives"])], "Workshop", 14)
    cat = w["cat"]
    procs = [p.strip() for p in (w["procs"] or "").split(",") if p.strip() in M.PROC]
    if w["procs"] == "All" and w["bpds"]:
        procs = bpd_procs(w["bpds"][0])
    if cat in ("Fit-to-standard", "Playback"):
        b = M.BYID[w["bpds"][0]]
        D.bullets(f"{b[0]} {b[1]} – context", [M.CH[c][3] for c in b[2]] + [f"Owner {b[3]}, co-owner {b[4]}", b[6]], "BPD context", 15)
        for p in procs:
            s = D.slide(f"{p} {M.PROC[p][1]} – SAP standard flow", "SAP standard process", notes="; ".join(M.sapref(p)))
            D.flow(s, p, y=1.55, h=4.7)
            D.text(s, 0.6, 6.35, 12.1, 0.6, [("Reference: " + "; ".join(M.sapref(p))[:230], 9, False)])
            if cat == "Fit-to-standard":
                s = D.slide(f"{p} fit to standard", "Fit / gap")
                D.table(s, 0.6, 1.6, 12.1, ["Aspect", "NNWW design"], [("SAP standard solution", M.PROC[p][3]), ("SAP objects", M.SAP_OBJ[p]), ("Fit", FIT[M.PROC[p][2]]),
                                                                        ("Developments", ", ".join(f"{d} {M.DEVS[d][2]}" for d in devs_of(p)) or "None – configuration only"), ("Legacy replaced", M.PROC[p][5]),
                                                                        ("User story", STORY[p]["text"]), ("Acceptance", M.gwt(STORY[p]["ac"]))], [2, 8], 12, 0.62)
        if w["questions"]:
            D.table_slides("Questions to confirm (discovery questionnaire)", ["Q", "Question", "NNWW answer / decision"], [(q, M.QTEXT.get(q, ""), "") for q in w["questions"]], [0.6, 6.5, 3.5], per=8, eyebrow="Questionnaire", size=11, row_h=0.55)
        D.table_slides("Decisions to take", ["#", "Decision", "Owner", "Outcome"], [(i + 1, M.CH[c][5], b[3], "") for i, c in enumerate(b[2])] + [(len(b[2]) + 1, "Confirm developments and scope", b[3], "")], [0.5, 6.5, 2, 2], eyebrow="Decisions", size=12, row_h=0.6)
        if cat == "Playback":
            v = BACKLOG[b[0]]
            D.table_slides("Backlog for this BPD", ["Story", "Ref", "Text"], [(s["id"], s["ref"], s["text"]) for s in v["stories"]], [1.2, 0.9, 8], per=8, eyebrow="Backlog", size=10, row_h=0.55)
            s = D.slide("Sign-off", "Close")
            D.table(s, 0.6, 1.8, 12.1, ["Role", "Name", "Decision", "Conditions"], [("BPD owner", "", "Approve / conditional", ""), ("Co-owner", "", "", ""), ("AMI solution lead", "", "", "")], [2, 3, 3, 4], 13, 0.6)
    elif cat == "Impact assessment":
        D.cards("What stays, what changes, what retires", [("Stays the same", M.IMPACT_SAME), ("Changes", [a["name"] for a in M.IMPACT_AREAS]), ("Retires", M.IMPACT_RETIRE)], "Context", 12)
        D.picture("Change impact by area", F.heatmap_png(), "Impact")
        for a in M.IMPACT_AREAS:
            s = D.slide(f"{a['id']} {a['name']} – ECC today", "ECC today (without SAP AMI)")
            D.flow(s, None, steps=a["asis"], labels={"A": "NNWW user (ECC GUI today)"}, h=5.0)
            s = D.slide(f"{a['id']} {a['name']} – S/4HANA with SAP AMI", "S/4HANA with SAP AMI integration", notes="; ".join(M.sapref(a["procs"][0])))
            D.flow(s, None, steps=a["tobe"], h=5.0)
            D.table_slides(f"{a['id']} changes and impact", ["Aspect", "ECC today", "S/4HANA with SAP AMI", "Impact", "Who"],
                           [(c[0], c[1], c[2], M.LEVEL[c[3]], c[4]) for c in a["changes"]], [1.4, 3.2, 4.2, 0.9, 1.8], per=7, eyebrow="Change impact", size=10, row_h=0.6)
        D.table_slides("As-is questions to confirm", ["Q", "Question", "NNWW answer"], [(q, M.QTEXT[q], "") for q in w["questions"]], [0.6, 7, 3], per=7, eyebrow="Questionnaire", size=11, row_h=0.55)
        D.table_slides("Decisions to take", ["#", "Decision", "Owner", "Outcome"], [(1, "Confirm the as-is per area (I01–I11)", "BPD owners", ""), (2, "Accept the impact ratings", "Programme lead", ""),
                       (3, "Role changes: remote-command release by Collections, AMI operations role (I12)", "Department heads", ""), (4, "Legacy programs to retire at cutover", "IT", "")], [0.5, 6.5, 2, 2], eyebrow="Decisions", size=12, row_h=0.6)
    elif cat == "Partner session":
        D.table_slides("Interfaces in scope", ["Dev", "Title", "Description"], [(d, M.DEVS[d][2], M.DEVS[d][3]) for d in M.DEVS if M.DEVS[d][1] == "I"], [0.8, 3, 7], per=8, eyebrow="Integration", size=10, row_h=0.6)
        if w["questions"]:
            D.table_slides("Open questions for Mueller", ["Q", "Question", "Answer"], [(q, M.QTEXT.get(q, ""), "") for q in w["questions"]], [0.6, 7, 3], eyebrow="Questions", size=11, row_h=0.55)
    elif cat == "Design walkthrough":
        ds = sorted(d for d in M.DEVS if M.DEVS[d][7] == w["bpds"][0])
        for d in ds:
            sp = M.SPEC[d]
            s = D.slide(f"{d} {M.DEVS[d][2]}", "Functional specification")
            D.table(s, 0.6, 1.6, 12.1, ["Aspect", "Specification"], [("Purpose", M.DEVS[d][3]), ("Technology", M.DEVS[d][4]), ("Trigger", sp["trigger"]), ("Logic", " → ".join(sp["logic"])), ("Errors", sp["errors"]), ("Open points", "; ".join(sp["open"]) or "None")], [2, 8.5], 11, 0.7)
        if not ds:
            D.bullets("Developments", ["No developments owned by this BPD; configuration only"])
    elif cat == "Data migration":
        D.table_slides("AMI migration objects", ["Id", "Object", "Method", "Volume", "Note"], [(m[0], m[1], m[4], m[5], m[6]) for m in M.MIG], [0.6, 4, 3, 1.4, 2], eyebrow="Migration", size=10, row_h=0.55)
        D.table_slides("Reconciliation", ["Check", "Method", "Target"], M.RECON, [2, 6, 2], eyebrow="Migration", size=11, row_h=0.6)
    elif cat in ("Backlog refinement", "Sprint review"):
        k = w["sprint"] + (1 if cat == "Backlog refinement" else 0)
        its = [it for it in P.ITEMS if it["sprint"] == k]
        D.bullets(f"Sprint {k} goal", [P.AMI_GOALS.get(k, "")], "Sprint")
        D.table_slides(f"Sprint {k} items", ["Item", "Type", "Ref", "Story", "Pts", "Status"], [(it["id"], it["type"], it["ref"], it["text"], round(it["pts"]), "") for it in its], [1, 1, 0.8, 6.5, 0.5, 1], per=7, eyebrow="Backlog", size=10, row_h=0.55)
    elif cat == "UAT preparation":
        b = w["bpds"][0]
        D.table_slides("UAT scripts", ["Script", "Process", "Role", "Test data"], [(f"UAT-{p}", M.PROC[p][1], P_ROLE(p), "") for p in bpd_procs(b)], [1.3, 5, 2, 2], eyebrow="UAT", size=11, row_h=0.5)
        D.table_slides("E2E runs", ["Run", "Scenario", "Priority"], [(e[0], e[1], e[5]) for e in M.E2E if b in e[2]], [1.2, 7, 1.5], eyebrow="UAT", size=11, row_h=0.5)
    elif cat == "Cutover":
        D.table_slides("AMI runbook tasks", ["#", "Day", "Time", "Task", "Owner", "Check"], [(f"AC{i + 1:02d}", f"D{t[1]:+d}", t[2], t[3], t[5], t[7]) for i, t in enumerate(M.CUTOVER)], [0.6, 0.6, 0.6, 5.5, 2, 2.2], per=8, eyebrow="Cutover", size=10, row_h=0.55)
    elif cat == "Kickoff":
        D.picture("Two-tier AMI architecture", ARCH, "Context")
        D.table_slides("Five AMI BPDs", ["BPD", "Title", "Owner", "Wave"], [(b[0], b[1], b[3], f"PI {b[5]}") for b in M.CONS], [1.4, 5, 2.5, 1], eyebrow="Scope", size=12, row_h=0.55)
    D.table_slides("Actions", ["#", "Action", "Owner", "Due"], [(1, "Record decisions in the BPD / backlog", "Nammiai BPD lead", f"S{w['sprint']}"), (2, "Close open questions", "NNWW key users", "Next workshop"), (3, "", "", "")], [0.5, 6.5, 2.5, 1.5], eyebrow="Close", size=12, row_h=0.55)
    d = os.path.join(WMAT, f"Sprint {w['sprint']:02d}")
    os.makedirs(d, exist_ok=True)
    path = os.path.join(d, fname(f"{w['id']} {w['title']}") + ".pptx")
    D.save(path)
    return path, D.n


def P_ROLE(p):
    return {"A1": "Z_MD_AMI", "A2": "Z_METERING", "A3": "Z_COLLECTIONS", "A4": "Z_METERING", "A5": "Z_AMI_OPS"}[p.split(".")[0]]


def to_pdf(paths, outdir):
    if not os.path.exists(SOFFICE):
        return
    subprocess.run([SOFFICE, "--headless", "--convert-to", "pdf", "--outdir", outdir] + paths, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=900)


def pack(decks, kick):
    if os.path.isdir(PACK):
        shutil.rmtree(PACK)
    os.makedirs(PACK)
    names = ["01 AMI PI 1 Planning", "02 AMI PI 2 Planning", "03 AMI PI 3 Planning", "04 AMI Deploy Increment Planning"]
    copies = []
    shutil.copy(kick, os.path.join(PACK, "00 AMI Workshop Kickoff All Sprints.pptx")); copies.append(os.path.join(PACK, "00 AMI Workshop Kickoff All Sprints.pptx"))
    for n, (p, _) in zip(names, decks):
        dst = os.path.join(PACK, n + ".pptx"); shutil.copy(p, dst); copies.append(dst)
    if "--no-pdf" not in sys.argv:
        to_pdf(copies, PACK)
    sup = os.path.join(PACK, "05 Supporting plans"); os.makedirs(sup)
    for f in ["NNWW_AMI_Sprint_Plan_v1.0.docx", "NNWW_AMI_Sprint_Backlog_v1.0.xlsx", "NNWW_AMI_Development_Build_Plan_v1.0.docx", "NNWW_AMI_Development_Build_Tracker_v1.0.xlsx",
              "NNWW_AMI_Workshop_Plan_by_Sprint_v1.0.docx", "NNWW_AMI_Workshop_Plan_v1.0.xlsx", "NNWW_AMI_Business_Questionnaire_Pack_v1.0.docx", "NNWW_AMI_End_User_Training_Plan_v1.0.docx",
              "NNWW_AMI_Test_Strategy_v1.0.docx", "NNWW_AMI_Cutover_Plan_v1.0.docx", "NNWW_AMI_Cutover_Runbook_v1.0.xlsx", "NNWW_AMI_SAFe_Backlog_v1.0.xlsx"]:
        if os.path.exists(os.path.join(OUT, f)):
            shutil.copy(os.path.join(OUT, f), sup)
    shutil.copytree(WMAT, os.path.join(PACK, "06 Workshop materials"))
    shutil.copytree(os.path.join(OUT, "UAT Test Scripts"), os.path.join(PACK, "07 UAT test scripts"))
    with open(os.path.join(PACK, "README.txt"), "w", encoding="utf-8") as f:
        f.write("NNWW – Sentryx AMI with SAP S/4HANA Utilities – AMI Planning Pack\n\n"
                "00  Workshop kickoff deck for all sprints (PPTX + PDF)\n01–04  PI 1, PI 2, PI 3 and Deploy increment planning decks for the AMI track (PPTX + PDF)\n"
                "05  Supporting plans: sprint plan and backlog, build plan and tracker, workshop plan, questionnaire pack, training plan, test strategy, cutover plan and runbook, SAFe backlog\n"
                f"06  Workshop materials: one deck per AMI workshop ({len(P.WSH)}), by sprint\n07  UAT test scripts per AMI BPD and execution workbook\n\n"
                "Rebuild: python tools/build_nnww_ami_design_docs.py, build_nnww_ami_fs_tdd.py, build_nnww_ami_plans.py, build_nnww_ami_test_cutover.py, build_nnww_ami_decks.py\n")


if __name__ == "__main__":
    if os.path.isdir(WMAT):
        shutil.rmtree(WMAT)
    decks = [pi_deck(pi) for pi in ("PI 1", "PI 2", "PI 3", "Deploy")]
    kick = kickoff()
    mats = [material(w) for w in P.WSH]
    xlsx(os.path.join(WMAT, "NNWW_AMI_Workshop_Materials_Index_v1.0.xlsx"), [("Index", ["Workshop", "Sprint", "Category", "Title", "Slides", "File"],
         [(w["id"], f"S{w['sprint']}", w["cat"], w["title"], n, os.path.relpath(p, WMAT)) for w, (p, n) in zip(P.WSH, mats)])])
    subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "build_nnww_ami_planning_pack.py")], check=True)
    print("PI decks:", [(os.path.basename(p), n) for p, n in decks], "kickoff", kick[1], "slides;", len(mats), "workshop decks,", sum(n for _, n in mats), "slides")
