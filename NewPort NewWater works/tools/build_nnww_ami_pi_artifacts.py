# -*- coding: utf-8 -*-
"""NNWW AMI – PI planning decks as Slides artifact files (project/deck.json + project/slides/*.html).

Usage: python build_nnww_ami_pi_artifacts.py <out_root>
Writes <out_root>/pi1, pi2, pi3, deploy – each with project/deck.json and project/slides/*.html.
"""
import os, sys, json, html, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_ami_master as M
import build_nnww_ami_plans as P
import build_nnww_ami_test_cutover as T
import nnww_ami_workshop_confirm as WC
import nnww_signavio_topics as TP  # TP_DMN_SLIDES
from build_nnww_ami_decks import MILESTONES, RISKS

OUTROOT = sys.argv[1]
BLOBS = {  # per deck: (logo, architecture figure) uploaded to that artifact's asset store
    "pi1": ("/_blob/de2784df9460dac0ed78270d076bee31", "/_blob/ac2b31822bcf5b577031b7f4858f4d76"),
    "pi2": ("/_blob/90705af58210ad6500f783c07128d892", "/_blob/0386ecba47403bcd37701518b168c290"),
    "pi3": ("/_blob/e78d8d7cc086eb81f7e5465b3b9ff1aa", "/_blob/8c561e611ae22b8440919ea1080eca50"),
    "deploy": ("/_blob/ae2bedca5694b9854a51ff429a99d1c5", "/_blob/3b62cf6168050cdd279c4a1fe20c2096"),
}
F = "'Public Sans', Arial, sans-serif"
BG1, BG2, DARK = "#F7F8F5", "#EDF2EC", "#0F3D2A"
HEAD, ACC, BODY, MUTED, LIGHT = "#0F5132", "#177A42", "#1C1F1D", "#4A5550", "#F3F7F2"
PHASES = [("PI 0", "Discover & design", "S1–S5", "W1–11"), ("PI 1", "Build wave 1", "S6–S10", "W12–21"), ("PI 2", "Build wave 2", "S11–S15", "W22–31"),
          ("PI 3", "Test & harden", "S16–S21", "W32–43"), ("Deploy", "Parallel run & cutover", "S22–S26", "W44–53")]

CFG = {
    "pi1": dict(pi="PI 1", tag="PI 1 Planning", sprints=range(6, 11), wave="Build wave 1", weeks="W12–W21",
                obj=[("1", "Device lifecycle with SMDS running end to end on the Sentryx sandbox", "AMI-BPD-01", "AM-E01, E03, I01"),
                     ("2", "Daily midnight reads posted in S/4 QAS with crosswalk validation", "AMI-BPD-02", "AM-I02, E05"),
                     ("3", "Bill-cycle MR orders, results and corrected reads", "AMI-BPD-02", "AM-I03, E06"),
                     ("4", "FEH / PPO for all AMI inbound services", "AMI-BPD-05", "AM-E02"),
                     ("5", "Reconciliation service and daily discrepancy cases", "AMI-BPD-01", "AM-X01"),
                     ("6", "Architecture runway: AMI business functions, Integration Suite package, Sentryx sandbox", "All", "ARW-01 … 03")],
                unc=[("U1", "SMDS activity stamp with full precedence rules (AM-E01)", "Depends on Mueller answer on Installation API upsert (F10)"),
                     ("U2", "MNRR via Billing API instead of SFTP (AM-I02)", "Sentryx export capacity for 133,500 reads in 30 min (F05)"),
                     ("U3", "Wave-1 demo with live Clevest installation", "Clevest test tenant availability")]),
    "pi2": dict(pi="PI 2", tag="PI 2 Planning", sprints=range(11, 16), wave="Build wave 2", weeks="W22–W31",
                obj=[("1", "Remote disconnect with notice gate, eligibility and dual approval", "AMI-BPD-03", "AM-E07, W01, I05"),
                     ("2", "Remote reconnect, rescheduling, cancellation and Clevest fallback", "AMI-BPD-03", "AM-I05, W01"),
                     ("3", "On-demand read and status query from S/4 and SCv2", "AMI-BPD-02", "AM-E04, I04"),
                     ("4", "Leak, high-usage and meter events with storm mode", "AMI-BPD-04", "AM-E08, I06, I07"),
                     ("5", "AMI operations cockpit, KPIs and command audit", "AMI-BPD-05", "AM-X02, R01"),
                     ("6", "Crosswalk and open-document migration ready for mock 1", "All", "AM-C01, C02, I08")],
                unc=[("U1", "SEW customer notification for leak alerts (AM-I06)", "SEW notification API contract"),
                     ("U2", "Command result by webhook instead of polling (AM-I05)", "Sentryx webhook support (F04)"),
                     ("U3", "SCv2 usage mashup with Sentryx hourly data", "Sentryx Consumption API access for SCv2")]),
    "pi3": dict(pi="PI 3", tag="PI 3 Planning", sprints=range(16, 22), wave="Test and harden", weeks="W32–W43",
                obj=[("1", "SIT 1 AMI with Sentryx sandbox: AE2E-01 … AE2E-10 passed", "All", "Test Strategy"),
                     ("2", "SIT 2 joint with SCv2, Clevest and SEW: AE2E-11 … 14", "All", "Test Strategy"),
                     ("3", "Performance: 133,500 reads in 30 min; 400 commands per run; 30,000-event storm", "AMI-BPD-02/03/04", "AM-I02, I05, I07"),
                     ("4", "Mock 2 with SMDS initial load; crosswalk ≥ 99.9 %", "AMI-BPD-01", "AM-C01"),
                     ("5", "UAT of 5 AMI BPDs and acceptance (M6)", "All", "UAT scripts")],
                unc=[("U1", "Security test of OAuth scopes on Sentryx production tenant", "Mueller production tenant access before go-live"),
                     ("U2", "Parallel read validation starting in S21", "ECC production extract approval")]),
    "deploy": dict(pi="Deploy", tag="Deploy Increment Planning", sprints=range(22, 27), wave="Parallel run and cutover", weeks="W44–W53",
                   obj=[("1", "Parallel read validation over two bill cycles: ≥ 99.9 % identical reads", "AMI-BPD-02", "Test Strategy"),
                        ("2", "AMI end-user training for all six AMI roles", "All", "Training Plan"),
                        ("3", "Mock 3 dress rehearsal incl. command authority switch (M7)", "All", "Cutover Plan"),
                        ("4", "Combined cutover; first MNRR in S/4; commands live (M8)", "All", "Runbook AC01 … AC16"),
                        ("5", "Hypercare KPIs within target in the first two weeks", "AMI-BPD-05", "AM-R01")],
                   unc=[("U1", "Retire the built-in Sentryx–ECC integration on the cutover weekend", "Mueller switch-off window (F10)"),
                        ("U2", "Parallel run of daily events in the first week", "Event volume after go-live")]),
}


def esc(t):
    return html.escape(str(t), quote=False)


class Deck:
    def __init__(self, key):
        self.key, self.c = key, CFG[key]
        self.logo, self.arch = BLOBS[key]
        self.slides = []

    def slide(self, sid, body, title=None, eyebrow=None, notes="", bg=BG1):
        head = ""
        if eyebrow:
            head += f'<p style="font-size:24px; font-weight:700; letter-spacing:2px; text-transform:uppercase; color:{ACC}">{esc(eyebrow)}</p>'
        if title:
            head += f'<h2 style="font-size:56px; font-weight:700; line-height:1.1; color:{HEAD}">{esc(title)}</h2>'
        n = len(self.slides) + 1
        foot = (f'<p style="position:absolute; left:128px; bottom:56px; width:1300px; font-size:24px; color:{MUTED}">Newport News Waterworks · Sentryx AMI with SAP S/4HANA Utilities · AMI {esc(self.c["tag"])}</p>'
                f'<p style="position:absolute; right:128px; bottom:56px; width:200px; text-align:right; font-size:24px; color:{MUTED}">{n}</p>')
        aside = f"<aside>{esc(notes)}</aside>" if notes else ""
        self.slides.append((sid, f'<section id="{sid}" data-transition="fade" style="background:{bg}; color:{BODY}; font-family:{F}; padding:112px 128px 150px; display:flex; flex-direction:column; gap:28px">{head}{body}{foot}{aside}</section>'))

    @staticmethod
    def table(headers, rows, widths, size=24):
        out = [f'<table style="font-size:{size}px; color:{BODY}; font-family:{F}">']
        out.append(f'<tr style="background:{HEAD}">' + "".join(f'<th style="width:{w}%; color:{LIGHT}; font-weight:700; text-align:left">{esc(h)}</th>' for h, w in zip(headers, widths)) + "</tr>")
        for i, r in enumerate(rows):
            bgc = f' style="background:{BG2}"' if i % 2 else ""
            out.append(f"<tr{bgc}>" + "".join(f"<td>{esc(c)}</td>" for c in r) + "</tr>")
        out.append("</table>")
        return "".join(out)

    @staticmethod
    def card(title, lines, size=26):
        li = "".join(f'<p style="font-size:{size}px; line-height:1.35; color:{BODY}">{esc(l)}</p>' for l in lines)
        return (f'<div style="flex:1; display:flex; flex-direction:column; gap:10px; background:#FFFFFF; padding:28px 32px; border:1px solid #D5DED6; border-top:6px solid {ACC}; border-radius:12px">'
                f'<h3 style="font-size:32px; font-weight:700; color:{HEAD}; line-height:1.2">{esc(title)}</h3>{li}</div>')

    def cards(self, sid, cards, title, eyebrow, notes="", size=26):
        self.slide(sid, '<div style="display:flex; gap:32px">' + "".join(self.card(t, l, size) for t, l in cards) + "</div>", title, eyebrow, notes)

    def tables(self, sid, title, headers, rows, widths, per, eyebrow, notes="", size=24):
        rows = list(rows)
        parts = [rows[i:i + per] for i in range(0, len(rows), per)] or [[]]
        for k, part in enumerate(parts):
            self.slide(f"{sid}{k + 1 if len(parts) > 1 else ''}", self.table(headers, part, widths, size), title + (f" ({k + 1}/{len(parts)})" if len(parts) > 1 else ""), eyebrow, notes)

    def write(self, sections):
        root = os.path.join(OUTROOT, self.key, "project")
        os.makedirs(os.path.join(root, "slides"), exist_ok=True)
        for f in os.listdir(os.path.join(root, "slides")):
            os.remove(os.path.join(root, "slides", f))
        for sid, h in self.slides:
            open(os.path.join(root, "slides", f"{sid}.html"), "w", encoding="utf-8").write(h)
        order = [s for s, _ in self.slides]
        deck = {"v": 4, "createdOnFiles": {"v": 1, "at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")},
                "title": f"NNWW AMI {self.c['tag']}", "order": order, "sections": {k: {"description": d, "start": s} for k, (d, s) in sections.items() if s in order},
                "cover": "cover", "faces": {"public-sans": {"family": "Public Sans", "href": "https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&display=swap"}},
                "designSystems": []}
        json.dump(deck, open(os.path.join(root, "deck.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        return order


def build(key):
    D = Deck(key)
    c = D.c
    sp = list(c["sprints"])
    pi = c["pi"]
    D.slides.append(("cover", f'''<section id="cover" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:space-between">
<div style="display:flex; background:{BG1}; padding:20px 28px; border-radius:14px; width:620px"><img src="{D.logo}" alt="Nammiai logo" style="width:560px; height:130px; object-fit:contain"></div>
<div style="display:flex; flex-direction:column; gap:24px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Newport News Waterworks · Sentryx AMI with SAP S/4HANA Utilities</p>
<h1 style="font-size:104px; font-weight:700; line-height:1.05; color:{LIGHT}">AMI track – {esc(c["tag"])}</h1>
<p style="font-size:40px; line-height:1.3; color:#D6E7DB">{esc(c["wave"])} · Sprints {sp[0]}–{sp[-1]} · {esc(c["weeks"])}</p>
</div>
<p style="font-size:26px; color:#BFD8C8">PI planning event: [date] · Release Train Engineer: [name] · v1.0 draft · parallel track with SCv2</p>
<aside>AMI track plan for {esc(pi)}. It runs on the same sprint calendar as the Service Cloud track and shares the combined cutover. Content comes from the AMI BPDs, SAFe backlog, build plan and sprint plan.</aside>
</section>'''))
    agenda = [("Day 1", ["Business context and AMI vision", "Two-tier architecture and runway", "Team breakouts 1: draft sprint plans", "Draft plan review with SCv2 teams"]),
              ("Day 2", ["Planning adjustments", "Team breakouts 2: objectives", "Program board: dependencies and ROAM", "Confidence vote and retrospective"])]
    D.cards("agenda", agenda, f"Two days to a committed AMI {pi} plan", "Agenda", "Standard SAFe PI planning agenda, run jointly with the SCv2 teams for shared dependencies.")
    bars = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:{HEAD if p == pi else "#6E8A79"}; padding:28px; border-radius:12px">'
                   f'<h3 style="font-size:36px; font-weight:700; color:{LIGHT}">{esc(p)}</h3><p style="font-size:26px; color:{LIGHT}">{esc(n)}</p>'
                   f'<p style="font-size:24px; color:#E3EEE6">{esc(s)} · {esc(w)}</p></div>' for p, n, s, w in PHASES)
    D.slide("roadmap", f'<div style="display:flex; gap:16px">{bars}</div>' + D.table(["Milestone", "Sprint", "AMI content"], MILESTONES, [15, 12, 73], 24),
            f"Where {pi} sits in the AMI track", "Roadmap", "Same PIs and milestones as the SCv2 track; AMI milestones listed.")
    its = [it for it in P.ITEMS if it["sprint"] in sp]
    ws = [w for w in P.WSH if w["sprint"] in sp]
    nums = [(str(len(sp)), "sprints"), (str(sum(1 for i in its if i["type"] == "User story")), "user stories"),
            (str(len({i["ref"] for i in its if i["type"] == "Enabler"})), "developments finishing"), (str(len(ws)), "AMI workshops")]
    big = "".join(f'<div style="flex:1; display:flex; flex-direction:column; gap:8px; background:#FFFFFF; padding:36px; border-radius:14px; border:1px solid #D5DED6">'
                  f'<p style="font-size:110px; font-weight:700; line-height:1; color:{HEAD}">{esc(n)}</p><p style="font-size:30px; color:{MUTED}">{esc(t)}</p></div>' for n, t in nums)
    D.slide("glance", f'<div style="display:flex; gap:28px">{big}</div><p style="font-size:30px; line-height:1.4">Two-tier reduced scope: Sentryx is the operational meter and command platform, S/4HANA Utilities AMI the commercial system of record, SAP Integration Suite the only BTP service.</p>',
            f"{pi} at a glance", "Scope", "Counts from the AMI sprint backlog and workshop plan.")
    D.slide("arch", f'<img src="{D.arch}" alt="Two-tier AMI architecture: S/4HANA Utilities commercial tier, SAP Integration Suite, Mueller Sentryx operational tier, with SCv2, Clevest and SEW portal below" style="width:1664px; height:700px; object-fit:contain; background:#FFFFFF; border-radius:12px">',
            "Two-tier AMI architecture", "Context", "Decisions D3, D13, D17 and B-1 to B-8 apply.", bg=BG2)
    D.slide("objectives", D.table(["#", "Committed objective", "BPD", "Backlog", "BV"], [(*o, "[ ]") for o in c["obj"]], [4, 58, 14, 17, 7], 24),
            f"{len(c['obj'])} committed objectives", f"{pi} objectives", "Business Owners assign business value (1–10) during planning.")
    D.slide("uncommitted", D.table(["#", "Uncommitted objective", "Why uncommitted"], c["unc"], [6, 52, 42], 26),
            f"{len(c['unc'])} uncommitted objectives", f"{pi} objectives", "Planned and counted in capacity; they depend on Mueller, SEW or environment factors.")
    D.tables("goals", "Sprint goals", ["Sprint", "Weeks", "AMI goal"], [(f"S{k}", "–".join(f"W{w}" for w in P.sweeks(k)), P.AMI_GOALS[k]) for k in sp], [10, 14, 76], 6, "Plan")
    if key in ("pi1", "pi2"):
        D.tables("backlog", "Backlog committed in this PI", ["Item", "Type", "Ref", "Story", "Team", "Sprint", "Pts"],
                 [(i["id"], i["type"], i["ref"], i["text"], i["team"], f"S{i['sprint']}", round(i["pts"])) for i in its], [11, 9, 8, 45, 13, 7, 7], 5, "Backlog", size=24)
        D.tables("devs", "Developments finishing in this PI", ["Dev", "Title", "Team", "Sprints", "Effort (pd)"],
                 [(d, M.DEVS[d][2], p[2], f"S{M.IT2S(p[0])}–S{M.IT2S(p[1])}", sum(p[3])) for d, p in sorted(M.PLAN.items(), key=lambda x: x[1][0]) if M.IT2S(p[1]) in sp], [10, 50, 18, 12, 10], 7, "Build")
        for bid in WC.AMI_WAVE[pi]:
            q, v, cids = WC.decision_counts(bid)
            D.slide(f"decide{bid[-2:]}", D.table(["Decision for NNWW", "Proposed value", "Source"], WC.pi_decisions(bid), [52, 34, 14], 22),
                    f"Decide before build: {bid} {[b[1] for b in M.CONS if b[0] == bid][0]}", "Design decisions",
                    f"{bid} has {q} open questions and {v} proposed configuration values marked [confirm] in {cids}. " + WC.AMI_DECIDE_NOTE, bg=BG2)
        _b = {"pi1": ["AMI-BPD-01", "AMI-BPD-02"], "pi2": ["AMI-BPD-03", "AMI-BPD-04", "AMI-BPD-05"]}[key]
        D.slide("dmn", D.table(["Decision", "Processes in this PI", "Implemented in", "Rules"], TP.pi_dmn(_b), [30, 20, 40, 10], 22), f"Decision tables built in AMI {pi}", "Decisions (DMN)",
                "Each decision is a DMN table approved by the process owner in SAP Signavio; the configuration built in this PI must match it.")
        D.slide("journeys", D.table(["Journey", "Stages served", "Processes in this PI", "Signal"], TP.pi_journeys(_b), [24, 26, 22, 28], 22), f"Customer journeys AMI {pi} delivers", "Customer journeys",
                "Journey stages whose AMI processes are built in this PI.", bg=BG2)
        import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
        D.slide("value", D.table(["BPD", "Why it matters to NNWW", "How we will measure it"], PV.pi_value_rows(_b), [26, 44, 30], 22), f"Why the BPDs in AMI {pi} matter", "Every process in detail",
                "Draft importance and benefit statements, to review with each BPD owner. Every process here is a BPMN model in SAP Signavio, approved before its stories are built.")
        for b in _b:
            D.tables(f"proc{b[-2:]}", f"{b} – processes and their value", ["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit"], PV.pi_proc_rows(b), [22, 28, 25, 25], 5, "Every process in detail", "Draft importance and benefit statements, to review with each BPD owner. Every process here is a BPMN model in SAP Signavio, approved before its stories are built.", size=20)
        D.slide("capacity", D.table(["Team", "Velocity"] + [f"S{k}" for k in sp], [(t, M.VELOCITY[t], *[round(P.LOAD[(t, k)]) for k in sp]) for t in M.TEAMS if t != "Platform"], [30, 14] + [11] * len(sp), 28)
                + f'<p style="font-size:28px; color:{MUTED}">Points per sprint. The last sprint is the IP sprint. Load is at or below velocity in every sprint after levelling; IP sprints S10 and S15 are buffer.</p>',
                "Team capacity and load", "Capacity")
        D.tables("deps", "Blocking dependencies", ["Development", "Needs", "By"], M.BLOCKING, [20, 62, 18], 6, "Dependencies")
    elif key == "pi3":
        D.tables("levels", "Test levels", ["Level", "Who", "When", "Scope", "Exit"], T.LEVELS, [18, 18, 10, 34, 20], 5, "Test")
        D.tables("e2e", "End-to-end scenarios", ["Id", "Scenario", "Flow", "Priority"], [(e[0], e[1], e[4], e[5]) for e in M.E2E], [10, 26, 54, 10], 5, "Test")
        D.cards("uat", [("UAT S20", ["AMI-BPD-01 device lifecycle", "AMI-BPD-02 reading", "AMI-BPD-03 connection management"]),
                        ("UAT S21", ["AMI-BPD-04 events and alerts", "AMI-BPD-05 operations", "Acceptance sign-off (M6)"]),
                        ("Entry and exit", ["Entry: SIT exit, data, roles", "Exit: no open P1 or P2", "191 UAT steps plus E2E runs"])], "UAT and acceptance", "UAT")
        D.slide("decisions", D.table(["BPD", "Name", "Open questions", "[confirm] values", "CDDs", "All logged"], WC.ami_test_rows(M.CONS), [12, 34, 13, 13, 18, 10], 22),
                "Design decisions carried into test", "Design decisions",
                "Entry to SIT needs every AMI BPD decision logged and every [confirm] value applied in QAS configuration; UAT scripts reference the decision log.")
        D.slide("dmn", D.table(["Decision", "Test cases", "Processes", "Test level"], TP.test_dmn(TP.AMI_BPDS), [32, 16, 24, 28], 22), "Decision tables to test", "Decisions (DMN)",
                "At least one test case per rule; the process owner signs off the results in UAT.")
        D.slide("journeys", D.table(["Journey", "Stages", "Processes", "Test approach"], TP.test_journeys(TP.AMI_BPDS), [32, 10, 12, 46], 22), "Customer journeys as end-to-end tests", "Customer journeys",
                "Each journey is walked end to end in UAT.", bg=BG2)
        import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
        D.slide("value", D.table(["BPD", "Why it matters to NNWW", "KPIs to baseline in UAT", "Owner"], PV.test_value_rows(TP.AMI_BPDS), [26, 32, 28, 14], 22), "Business value UAT must prove", "Every process in detail",
                "UAT sign-off confirms the process works for the business reason it exists; the KPIs are baselined on test data so hypercare can compare.")
    else:
        D.tables("cutover", "AMI cutover tasks", ["#", "Day", "Time", "Task", "Owner"], [(f"AC{i + 1:02d}", f"D{t[1]:+d}", t[2], t[3], t[5]) for i, t in enumerate(M.CUTOVER)], [7, 7, 8, 56, 22], 6, "Cutover")
        D.cards("checkpoints", [("Checkpoints", ["A-CP1 freeze ready D-7", "A-CP2 stop confirmed D-3", "A-CP3 technical ready D-1 11:00", "A-CP4 AMI go D-1 15:00"]),
                                ("Rollback before A-CP4", ["iFlows back to ECC", "Built-in Sentryx–ECC integration on", "Command authority stays in ECC"]),
                                ("Hypercare targets", ["Reads ≥ 98.5 % by 06:30", "Commands ≥ 95 % in 30 min", "Reconciliation < 0.1 %"])], "Checkpoints, rollback and hypercare", "Cutover")
        D.slide("config", D.table(["CDD", "Area", "[confirm] values", "Moves to production by", "Checked"], WC.ami_config_rows(M.CONFIG), [11, 41, 14, 24, 10], 22),
                "Production configuration matches the signed CDDs", "Cutover readiness",
                "Before A-CP4, production AMI configuration is compared with the confirmed values in each signed CDD (v1.0); any value still marked [confirm] is a go / no-go finding.")
        D.slide("dmn", D.table(["Decision", "Implemented in", "Values match approved table"], TP.deploy_dmn(TP.AMI_BPDS), [34, 50, 16], 22), "Decision tables in production", "Cutover readiness",
                "Before A-CP4, production rules and configuration are compared with the approved DMN tables.")
        D.slide("journeys", D.table(["Journey", "Signals to watch in hypercare"], TP.deploy_journeys(TP.AMI_BPDS), [34, 66], 22), "Journey signals for hypercare", "Hypercare",
                "Followed daily on the hypercare dashboard.", bg=BG2)
        import nnww_signavio_process_value as PV  # PV_VALUE_SLIDES
        D.slide("value", D.table(["BPD", "KPIs to watch in hypercare", "Owner"], PV.deploy_value_rows(TP.AMI_BPDS), [32, 50, 18], 22), "Business value to watch after go-live", "Hypercare",
                "Each BPD owner follows these measures in hypercare; process mining in SAP Signavio takes over once the event logs are connected.")
        D.slide("training", D.table(["Role", "Audience", "Users", "Sprint"], [(a[0], a[1], a[2], f"S{a[3]}") for a in M.AUD], [26, 44, 14, 16], 28), "AMI end-user training", "Readiness",
                "User counts per role are planning assumptions to confirm with NNWW.")
    if ws:
        D.tables("workshops", "AMI workshops in this PI", ["Id", "When", "Workshop", "Category"], [(w["id"], f"W{w['week']} {w['day']} {w['start']}", w["title"], w["cat"]) for w in ws], [15, 17, 48, 20], 6, "Workshops")
    D.tables("risks", "Risks (ROAM)", ["Risk", "Response", "ROAM"], RISKS, [42, 46, 12], 6, "Risks")
    D.slides.append(("vote", f'''<section id="vote" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:center; gap:32px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Close</p>
<h2 style="font-size:88px; font-weight:700; line-height:1.1; color:{LIGHT}">Confidence vote on the AMI {esc(pi)} objectives</h2>
<p style="font-size:36px; line-height:1.4; color:#D6E7DB">Fist of five. Votes of 1–2 are discussed and the plan adjusted before commitment. Outputs: committed objectives, team plans, ROAM-ed risks, dependency board.</p>
<aside>Close the event with the vote, then publish the program board.</aside>
</section>'''))
    secs = {"s1": ("Context: where the AMI " + pi + " sits and what it covers", "cover"), "s2": ("Objectives and sprint goals", "objectives"),
            "s3": ("Backlog, tests or cutover detail for this increment", {"pi1": "backlog1", "pi2": "backlog1", "pi3": "levels1", "deploy": "cutover1"}[key]),
            "s4": ("Workshops, risks and commitment", "workshops1" if any(s == "workshops1" for s, _ in D.slides) else ("workshops" if any(s == "workshops" for s, _ in D.slides) else "risks"))}
    order = D.write(secs)
    return order


if __name__ == "__main__":
    for k in CFG:
        o = build(k)
        print(k, len(o), o)
