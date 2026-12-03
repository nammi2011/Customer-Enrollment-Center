# -*- coding: utf-8 -*-
"""NNWW AMI – workshop kickoff deck for all sprints as Slides artifact files.

Usage: python build_nnww_ami_kickoff_artifact.py <out_root>
"""
import os, sys, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
_argv = sys.argv[:]
sys.argv = [sys.argv[0], _argv[1]]
import build_nnww_ami_pi_artifacts as A
import nnww_ami_master as M
import build_nnww_ami_plans as P
from nnww_ami_common import bpd_procs

A.CFG["kickoff"] = dict(pi="Workshops", tag="Workshop Kickoff – All Sprints", sprints=range(1, 27), wave="", weeks="")
A.BLOBS["kickoff"] = ("/_blob/d03335dd0441125dd1578018c0c2f056", "/_blob/0fb35858bd77255916da113fcdf34bf7")
esc, F, DARK, LIGHT, BG2, HEAD, MUTED = A.esc, A.F, A.DARK, A.LIGHT, A.BG2, A.HEAD, A.MUTED

D = A.Deck("kickoff")
cnt = collections.Counter(w["sprint"] for w in P.WSH)
D.slides.append(("cover", f'''<section id="cover" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:space-between">
<div style="display:flex; background:{A.BG1}; padding:20px 28px; border-radius:14px; width:620px"><img src="{D.logo}" alt="Nammiai logo" style="width:560px; height:130px; object-fit:contain"></div>
<div style="display:flex; flex-direction:column; gap:24px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Newport News Waterworks · Sentryx AMI with SAP S/4HANA Utilities</p>
<h1 style="font-size:100px; font-weight:700; line-height:1.05; color:{LIGHT}">AMI Fit-to-Standard Workshop Kickoff</h1>
<p style="font-size:40px; line-height:1.3; color:#D6E7DB">{len(P.WSH)} workshops across {len(cnt)} sprints · parallel track with SCv2</p>
</div>
<p style="font-size:26px; color:#BFD8C8">Kickoff: [date] · AMI solution lead: [name] · v1.0 draft</p>
<aside>Kickoff for all AMI workshops. Workshops are placed in slots the SCv2 workshop plan leaves free, so shared key users are never double-booked.</aside>
</section>'''))
D.cards("why", [("What changes", ["Custom ECC AMI programs retire", "SAP standard S/4HANA AMI framework", "Sentryx stays the meter and command platform"]),
                ("What we decide", ["Confirm the SAP standard flow per process", "Deltas: configuration or development", "Decisions recorded in the BPD"]),
                ("What we deliver", ["5 AMI BPDs signed by sprint 5", "Backlog ready for PI 1", "Discovery answers confirmed, not re-asked"])],
        "Why we are here", "Context", "The discovery questionnaire already holds most answers; workshops confirm them.")
D.slide("arch", f'<img src="{D.arch}" alt="Two-tier AMI architecture: S/4HANA Utilities commercial tier, SAP Integration Suite, Mueller Sentryx operational tier, with SCv2, Clevest and SEW portal below" style="width:1664px; height:700px; object-fit:contain; background:#FFFFFF; border-radius:12px">',
        "Two-tier AMI architecture", "Context", bg=BG2)
D.slide("bpds", D.table(["BPD", "Title", "Owner", "Co-owner", "Wave", "Processes"], [(b[0], b[1], b[3], b[4], f"PI {b[5]}", len(bpd_procs(b[0]))) for b in M.CONS], [14, 34, 18, 16, 8, 10], 26),
        "Five AMI business process documents", "Scope")
D.cards("method", [("Before", ["Department answers returned 3 working days ahead", "Draft BPD flows shared"]),
                   ("In the workshop", ["Demo of the SAP standard flow", "Deltas: configuration vs development", "Decisions recorded"]),
                   ("After", ["Playback of the BPD", "Sign-off by owner and co-owner", "Backlog updated"])], "Fit-to-standard method", "Method")
# ---- what each BPD workshop confirms (reference-adapted BPD / CDD content, tools/enrich)
import nnww_ami_workshop_confirm as WC
for b in M.CONS:
    bid = b[0]
    rules, exc = WC.rules_exc(bid)
    D.cards(f"rules{bid[-2:]}", [("Business rules to confirm", rules), ("Exceptions and handling", exc)],
            f"{bid} {b[1]}: rules and exceptions", "What the workshop confirms",
            "Proposed rules and exception handling from the BPD v0.1 rewrite; the workshop confirms, changes or rejects each one.", size=24)
    D.slide(f"decide{bid[-2:]}", D.table(["Decision for NNWW", "Proposed value", "Source"], WC.decisions(bid), [52, 34, 14], 22),
            f"{bid}: decisions and values to confirm", "What the workshop confirms",
            "Open questions from the BPD and proposed configuration values marked [confirm] in the CDDs.")
D.tables("config", "IS-U device and meter reading configuration", ["CDD", "Configuration topic", "NNWW proposal covers"], WC.topics(), [12, 42, 46], 13,
         "Configuration topics", "Device management and meter reading configuration the AMI workshops confirm; detail in CDD-A01 to CDD-A03.", size=20)
D.tables("calendar", "Workshops per sprint", ["Sprint", "PI", "Workshops", "Categories"],
         [(f"S{k}", P.PI_OF[k], cnt[k], ", ".join(sorted({w['cat'] for w in P.WSH if w['sprint'] == k}))) for k in sorted(cnt)], [10, 12, 14, 64], 9, "Calendar")
for k in sorted(cnt):
    ws = [w for w in P.WSH if w["sprint"] == k]
    D.tables(f"s{k:02d}_", f"Sprint {k} – AMI workshops", ["Id", "When", "Workshop", "Participants"],
             [(w["id"], f"W{w['week']} {w['day']} {w['start']} ({w['dur']})", w["title"], w["who"]) for w in ws], [14, 18, 36, 32], 5, f"Sprint {k} · {P.PI_OF[k]}")
by = collections.Counter(d for w in P.WSH for q in w["questions"] for d in P.depts(w["who"]))
D.slide("questions", D.table(["Department", "Questions to confirm"], sorted(by.items()), [60, 40], 28), "Questionnaire load per department", "Questionnaires",
        "Counts of discovery questions each department confirms before its workshops.")
D.slides.append(("next", f'''<section id="next" data-transition="fade" style="background:{DARK}; color:{LIGHT}; font-family:{F}; padding:128px; display:flex; flex-direction:column; justify-content:center; gap:32px">
<p style="font-size:28px; font-weight:700; letter-spacing:3px; text-transform:uppercase; color:#9FD3B0">Next steps</p>
<h2 style="font-size:80px; font-weight:700; line-height:1.1; color:{LIGHT}">Key users named by end of sprint 1; BPD sign-off in sprint 5</h2>
<p style="font-size:36px; line-height:1.4; color:#D6E7DB">Departments return answers 3 working days before each workshop. Mueller confirms API specifications and the sandbox (questions F01–F07).</p>
<aside>Close with owners confirming key users and dates.</aside>
</section>'''))
secs = {"s1": ("Why, architecture, scope and method", "cover"), "s2": ("What each BPD workshop confirms", "rules01"), "s3": ("Workshop calendar per sprint", "calendar1"), "s4": ("Questionnaires and next steps", "questions")}
order = D.write(secs)
print(len(order), order)
