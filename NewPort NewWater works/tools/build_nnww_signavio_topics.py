# -*- coding: utf-8 -*-
"""NNWW – SAP Signavio BPM topic guide: Word guide, workbook, DMN decision files and a web page.

Outputs (Solution Design\\Signavio):
  NNWW_SAP_Signavio_BPM_Topic_Guide_v1.0.docx
  NNWW_Signavio_BPM_Topics_v1.0.xlsx
  03 DMN Decisions\\D0x <name>.dmn
Web page: python build_nnww_signavio_topics.py <out.html>   (optional argument)
"""
import os, sys, re, html, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_signavio_topics as T
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx

OUT = os.path.join(os.path.dirname(HERE), "Solution Design", "Signavio")
DMN_DIR = os.path.join(OUT, "03 DMN Decisions")
VER, DATE = "v1.3", datetime.date.today().strftime("%d %B %Y")
os.makedirs(DMN_DIR, exist_ok=True)
for f in os.listdir(DMN_DIR):
    os.remove(os.path.join(DMN_DIR, f))
for d in T.DMN:
    open(os.path.join(DMN_DIR, f"{d['id']} {d['name']}.dmn"), "w", encoding="utf-8").write(T.dmn_xml(d))

STEP_HEAD = ["Step", "Activity", "Where in SAP Signavio", "Owner", "Timing"]
MATRIX_HEAD = ["ID", "Process", "BPD", "Approver", "Hub readers", "DMN", "Journey", "KPI", "Review", "Cloud ALM key", "Design notes"]
mrow = lambda m: (m["pid"], m["name"], m["bpd"], m["owner"], m["readers"], m["dmn"], m["journey"], m["kpi"], m["review"], m["alm"], m["design"])

# ================================================================== workbook
xlsx(os.path.join(OUT, f"NNWW_Signavio_BPM_Topics_{VER}.xlsx"), [
    ("Implementation steps", ["Topic"] + STEP_HEAD + ["Done"], [(t["title"], *s, "[ ]") for t in T.TOPICS for s in t["steps"]]),
    ("Process matrix", MATRIX_HEAD, [mrow(m) for m in T.MATRIX]),
    ("DMN decisions", ["Decision", "Hit policy", "Inputs", "Outputs", "Rules", "Processes", "Implemented in", "Source"],
     [(f"{d['id']} {d['name']}", d["hit"], ", ".join(i[0] for i in d["inputs"]), ", ".join(o[0] for o in d["outputs"]), len(d["rules"]), ", ".join(d["processes"]), d["implemented"], d["source"]) for d in T.DMN]),
    ("DMN rules", ["Decision", "Rule", "Conditions", "Result"],
     [(d["id"], r[0], "; ".join(f"{i[0]} = {v}" for i, v in zip(d["inputs"], r[1:1 + len(d["inputs"])]) if v != "any") or "otherwise",
       "; ".join(f"{o[0]} = {v}" for o, v in zip(d["outputs"], r[1 + len(d["inputs"]):]))) for d in T.DMN for r in T.dmn_rows(d)]),
    ("Journeys", ["Journey", "Persona", "Stage", "Customer goal", "Touchpoints", "NNWW processes", "Moment that matters (hypothesis)", "Signal"],
     [(f"{j[0]} {j[1]}", j[2], st[0], st[1], st[2], ", ".join(st[3]), st[4], st[5]) for j in T.JOURNEYS for st in j[3]]),
    ("Topic by BPD", ["Topic", "BPD / item", "Detail 1", "Detail 2", "Detail 3", "Detail 4", "Detail 5"],
     [(t["title"], *[str(x) for x in r]) for t in T.TOPICS for r in t["rel_rows"]]),
])

# ================================================================== process detail (shared by Word and web)
import nnww_signavio_process_value as PV
A, B = T.A, T.B
MX = {m["pid"]: m for m in T.MATRIX}
def in_use(pid):
    m = MX[pid]
    return "; ".join(x for x in (f"DMN {m['dmn']}" if m["dmn"] != "—" else "", f"Journey {m['journey']}" if m["journey"] != "—" else "", f"KPI: {m['kpi']}" if m["kpi"] not in ("—", "") else "") if x) or "Modeling, governance, hub"
PD_HEAD = ["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit", "Topics in use"]
PD_INTRO = ("Each NNWW business process in plain language: what happens, why it matters to NNWW, what SAP Signavio gives the team and which topics of this guide "
            "apply to it (decision tables, journeys, KPIs). Every process also uses modeling, governance and the Collaboration Hub. The importance and benefit statements are drafts for review with each BPD owner [confirm].")
def pd_rows(g):
    return [(f"{p['id']} {B.short(p['name'])}", *PV.PROC_VALUE[p["id"]], in_use(p["id"])) for a in g["areas"] for p in a["procs"]]

# ================================================================== Word guide
D = BrandedDoc("NNWW | SAP Signavio BPM Topic Guide", f"Nammiai | SAP Signavio BPM Topic Guide {VER}")
D.title("SAP Signavio BPM Topic Guide", "Nine SAP Signavio topics explained, implemented step by step and applied to every NNWW business process",
        f"Newport News Waterworks  |  {VER}  |  {DATE}  |  companion to the SAP Signavio Implementation Guide")
D.h("Document control", 2)
D.table(["Version", "Date", "Change", "Author"], [("v1.0", "2 December 2026", "First issue for NNWW review", "Nammiai Solution Team"), ("v1.1", "17 December 2026", "BPD Catalogue v2.0: BPD-03 split into BPD-03 Case Management and Complaints and the new BPD-09 Agent Desktop, Channels and Contact Center; models and folders as in the Signavio package v1.2", "Nammiai Solution Team"), ("v1.2", "18 December 2026", "Address validation through SAP DQM; USPS removed", "Nammiai Solution Team"), (VER, DATE, "Models read from the current BPD documents (BPD-01 to BPD-10): 101 models with the new BPD-10 New Services and Development Requests; Avertra MiPortal replaces the SEW portal (client decision 18 December 2026); water-quality case process and NSI flow as in the BPDs; address validation through SAP DQM", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])
D.body("This guide adds depth to the SAP Signavio Implementation Guide: for each topic it explains what it is, how NNWW uses it, the implementation steps, and how it "
       "applies to each NNWW business process document (BPD) and process. Menu names that depend on the tenant release are marked [verify]; NNWW decisions [confirm].")
D.h("How to read this guide", 2)
D.table(["Topic", "Main question it answers for NNWW"], [
    ("Business Process Management", "Who owns each process and how does it improve after go-live?"),
    ("Process Collaboration Hub", "Where do employees find and comment on the approved processes?"),
    ("Process Manager", "Where are the 101 models built, linked and versioned?"),
    ("Process Modeling and Design", "How do the generated models become complete, readable designs?"),
    ("Process Governance", "How are models reviewed, approved, changed and re-reviewed?"),
    ("Administration", "How are users, access, single sign-on and settings run?"),
    ("Decision Modeling (DMN)", "How are business rules documented and approved as decision tables?"),
    ("Customer Journey Modeling", "How do customer experiences connect to the processes?"),
    ("Business Process Model Connector", "How do the models reach SAP Cloud ALM for build and test?")], [2.0, 4.8])
for i, t in enumerate(T.TOPICS, start=1):
    D.h(f"{i}. {t['title']}")
    D.h("What it is", 2)
    for p in t["intro"]:
        D.body(p)
    D.h("Key capabilities", 2)
    for c in t["caps"]:
        D.bullet(c)
    D.h("How NNWW uses it", 2)
    for c in t["use"]:
        D.bullet(c)
    D.h("Implementation steps", 2)
    D.table(STEP_HEAD, t["steps"], [0.45, 3.0, 1.6, 1.1, 0.8], size=7.5)
    D.h("How it applies to NNWW processes", 2)
    w = 6.8 / len(t["rel_head"])
    D.table(t["rel_head"], [[str(x) for x in r] for r in t["rel_rows"]], [w] * len(t["rel_head"]), size=7.5)
    if t["id"] == "T7":
        for d in T.DMN:
            D.h(f"{d['id']} {d['name']} (hit policy {d['hit']})", 3)
            D.body(f"Processes {', '.join(d['processes'])}. Implemented in: {d['implemented']}. Source: {d['source']}.")
            head = ["#"] + [x[0] for x in d["inputs"]] + [x[0] for x in d["outputs"]]
            D.table(head, T.dmn_rows(d), [0.3] + [6.5 / (len(head) - 1)] * (len(head) - 1), size=6.5)
    if t["id"] == "T8":
        for j in T.JOURNEYS:
            D.h(f"{j[0]} {j[1]} – {j[2]}", 3)
            D.table(["Stage", "Customer goal", "Touchpoints", "Processes", "Moment that matters", "Signal"],
                    [(st[0], st[1], st[2], ", ".join(st[3]), st[4], st[5]) for st in j[3]], [0.9, 1.3, 1.1, 0.9, 1.3, 1.3], size=7)
    D.h("Deliverables", 2)
    for c in t["deliver"]:
        D.bullet(c)
    if t["verify"]:
        D.h("To confirm or verify", 2)
        for c in t["verify"]:
            D.bullet(c)
D.h(f"{len(T.TOPICS) + 1}. Every process in detail")
D.body(PD_INTRO)
D.h("What SAP Signavio changes for each NNWW team", 2)
D.table(["Team", "What changes", "Example"], PV.TEAM_BENEFITS, [1.7, 2.8, 2.3], size=8)
for g in A:
    why, gives, kpis = PV.BPD_VALUE[g["bpd"]]
    D.h(f"{g['bpd']} {g['title']}", 2)
    D.body(f"Track {g['track']} · owner {g['owner']} · {sum(len(a['procs']) for a in g['areas'])} processes")
    D.bullet("; ".join(why), "Why it matters to NNWW:")
    D.bullet("; ".join(gives), "What SAP Signavio gives the team:")
    D.bullet("; ".join(kpis), "How we will measure it:")
    D.table(PD_HEAD, pd_rows(g), [1.3, 1.5, 1.4, 1.4, 1.2], size=7)
D.h("Appendix A – Process by topic matrix")
D.body("One row per NNWW process: who approves it, who reads it in the Collaboration Hub, linked decisions and journeys, the KPI, review cycle, Cloud ALM key and design notes.")
D.table(MATRIX_HEAD, [mrow(m) for m in T.MATRIX], [0.35, 1.0, 0.55, 0.6, 0.75, 0.35, 0.35, 0.7, 0.5, 0.5, 1.25], size=6)
GUIDE = os.path.join(OUT, f"NNWW_SAP_Signavio_BPM_Topic_Guide_{VER}.docx")
try:
    D.save(GUIDE)
except PermissionError:
    print("SKIPPED (open in Word):", GUIDE)


# ================================================================== web page
def e(t):
    t = html.escape(str(t), quote=False)
    t = re.sub(r"\[(verify[^\]]*)\]", r'<span class="flag v">\1</span>', t)
    return re.sub(r"\[confirm\]", '<span class="flag c">confirm</span>', t)


def table(head, rows, cls=""):
    return (f'<div class="tw"><table class="{cls}"><thead><tr>' + "".join(f"<th>{e(h)}</th>" for h in head) + "</tr></thead><tbody>"
            + "".join("<tr>" + "".join(f"<td>{e(c)}</td>" for c in r) + "</tr>" for r in rows) + "</tbody></table></div>")


def page():
    toc = "".join(f'<a href="#{t["id"].lower()}">{i}. {e(t["title"])}</a>' for i, t in enumerate(T.TOPICS, start=1)) + f'<a href="#processes">{len(T.TOPICS) + 1}. Every process in detail</a>' + '<a href="#matrix">Process matrix</a>'
    P = [f"""<title>NNWW Signavio BPM Topics</title>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap">
<style>
/* layout: document with a sticky contents rail; topics as numbered chapters */
:root {{ --bg:#F6F8F5; --surface:#FFFFFF; --fg:#1B211D; --muted:#56625A; --line:#D3DDD5; --band:#ECF2ED; --accent:#0F5132; --accent-2:#1B8A4C; --th-fg:#FFFFFF;
  --flag-v:#8A5A00; --flag-v-bg:#FFF2D6; --flag-c:#0F5132; --flag-c-bg:#DDEFE3; --body:"Public Sans","Segoe UI",system-ui,sans-serif; --mono:"IBM Plex Mono",ui-monospace,Consolas,monospace }}
@media (prefers-color-scheme: dark) {{ :root:not([data-theme="light"]) {{ --bg:#111614; --surface:#18201C; --fg:#E4EBE6; --muted:#9DAAA2; --line:#2D3933; --band:#1D2722;
  --accent:#7FCB9C; --accent-2:#5BB57F; --th-fg:#10241A; --flag-v:#F2C46B; --flag-v-bg:#3A2F17; --flag-c:#9FDDB6; --flag-c-bg:#1E3528; color-scheme:dark }} }}
:root[data-theme="dark"] {{ --bg:#111614; --surface:#18201C; --fg:#E4EBE6; --muted:#9DAAA2; --line:#2D3933; --band:#1D2722;
  --accent:#7FCB9C; --accent-2:#5BB57F; --th-fg:#10241A; --flag-v:#F2C46B; --flag-v-bg:#3A2F17; --flag-c:#9FDDB6; --flag-c-bg:#1E3528; color-scheme:dark }}
* {{ box-sizing:border-box }}
body {{ background:var(--bg); color:var(--fg); font:15px/1.6 var(--body); padding-inline:16px; padding-block:0 48px }}
.wrap {{ max-width:1180px; margin:0 auto; display:grid; grid-template-columns:230px minmax(0,1fr); gap:48px }}
@media (max-width:900px) {{ .wrap {{ grid-template-columns:minmax(0,1fr); gap:0 }} nav.toc {{ display:none }} }}
nav.toc {{ position:sticky; top:env(safe-area-inset-top,0px); align-self:start; padding-block:32px; font-size:13px }}
nav.toc p {{ font-weight:700; letter-spacing:.08em; text-transform:uppercase; font-size:11px; color:var(--muted); margin:0 0 10px }}
nav.toc a {{ display:block; color:var(--fg); text-decoration:none; padding:4px 0 4px 10px; border-left:2px solid var(--line) }}
nav.toc a:hover, nav.toc a:focus-visible {{ border-left-color:var(--accent); color:var(--accent); outline:none }}
main {{ min-width:0; padding-block:32px }}
header.doc {{ border-bottom:1px solid var(--line); padding-bottom:24px }}
.eyebrow {{ font-size:12px; font-weight:700; letter-spacing:.1em; text-transform:uppercase; color:var(--accent-2); margin:0 0 8px }}
h1 {{ font:700 clamp(28px,4vw,40px)/1.15 var(--body); color:var(--accent); margin:0 0 12px; text-wrap:balance }}
.lede {{ font-size:17px; color:var(--muted); max-width:66ch; margin:0 0 14px }}
.meta {{ display:flex; flex-wrap:wrap; gap:8px 20px; font-size:13px; color:var(--muted) }} .meta b {{ color:var(--fg) }}
section {{ padding-top:32px }}
h2 {{ font:700 25px/1.25 var(--body); color:var(--accent); margin:0 0 12px; scroll-margin-top:16px; text-wrap:balance }}
h2 .n {{ font:500 15px var(--mono); color:var(--accent-2); margin-right:10px }}
h3 {{ font:700 16px/1.3 var(--body); margin:22px 0 8px }}
h4 {{ font:600 15px/1.3 var(--body); color:var(--accent-2); margin:16px 0 6px }}
p, ul {{ max-width:72ch; margin:0 0 12px }} ul {{ padding-left:22px }} li {{ margin-bottom:5px }}
.two {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(260px,1fr)); gap:16px; margin:8px 0 }}
.two > div {{ min-width:0; background:var(--surface); border:1px solid var(--line); border-radius:8px; padding:12px 16px 4px }}
.tw {{ overflow-x:auto; margin:8px 0 16px; border:1px solid var(--line); border-radius:8px; background:var(--surface) }}
table {{ border-collapse:collapse; width:100%; font-size:13.5px; font-variant-numeric:tabular-nums }}
th {{ text-align:left; background:var(--accent); color:var(--th-fg); font-weight:600; padding:8px 10px; white-space:nowrap }}
td {{ padding:7px 10px; border-top:1px solid var(--line); vertical-align:top }}
tbody tr:nth-child(even) td {{ background:var(--band) }}
td:first-child {{ font-family:var(--mono); font-size:12.5px; white-space:nowrap }}
table.prose td:first-child {{ font-family:var(--body); font-size:13.5px; white-space:normal; font-weight:600 }}
.flag {{ display:inline-block; font:500 11px/1.5 var(--mono); padding:0 6px; border-radius:4px }}
.flag.v {{ color:var(--flag-v); background:var(--flag-v-bg) }} .flag.c {{ color:var(--flag-c); background:var(--flag-c-bg) }}
.filter {{ display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin:8px 0 }}
.filter input {{ font:inherit; padding:6px 10px; border:1px solid var(--line); border-radius:6px; background:var(--surface); color:var(--fg); width:300px; max-width:100% }}
.filter input:focus-visible {{ outline:2px solid var(--accent-2); outline-offset:1px }}
.small {{ font-size:13px; color:var(--muted) }}
details {{ margin:6px 0 10px }} summary {{ cursor:pointer; font-weight:600; color:var(--accent-2) }}
@media (prefers-reduced-motion:no-preference) {{ html {{ scroll-behavior:smooth }} }}
</style>
<div class="wrap"><nav class="toc" aria-label="Contents"><p>Topics</p>{toc}</nav><main>
<header class="doc"><p class="eyebrow">Newport News Waterworks · SAP Signavio</p><h1>SAP Signavio BPM Topic Guide</h1>
<p class="lede">Nine SAP Signavio topics: what each one is, how NNWW uses it, how to implement it step by step, and how it applies to every NNWW business process.</p>
<div class="meta"><span><b>Version</b> {VER}</span><span><b>Date</b> {DATE}</span><span><b>Companion to</b> the SAP Signavio Implementation Guide</span><span><b>Status</b> for NNWW review</span></div></header>"""]
    for i, t in enumerate(T.TOPICS, start=1):
        P.append(f'<section id="{t["id"].lower()}"><h2><span class="n">{i:02d}</span>{e(t["title"])}</h2>' + "".join(f"<p>{e(p)}</p>" for p in t["intro"]))
        P.append('<div class="two"><div><h4>Key capabilities</h4><ul>' + "".join(f"<li>{e(c)}</li>" for c in t["caps"]) + '</ul></div><div><h4>How NNWW uses it</h4><ul>'
                 + "".join(f"<li>{e(c)}</li>" for c in t["use"]) + "</ul></div></div>")
        P.append("<h3>Implementation steps</h3>" + table(STEP_HEAD, t["steps"]))
        P.append("<h3>How it applies to NNWW processes</h3>" + table(t["rel_head"], t["rel_rows"], "prose"))
        if t["id"] == "T7":
            for d in T.DMN:
                head = ["#"] + [x[0] for x in d["inputs"]] + [x[0] for x in d["outputs"]]
                P.append(f'<details><summary>{e(d["id"])} {e(d["name"])} · hit policy {d["hit"]} · {len(d["rules"])} rules</summary>'
                         f'<p class="small">Processes {", ".join(d["processes"])}. Implemented in: {e(d["implemented"])}. Source: {d["source"]}.</p>{table(head, T.dmn_rows(d))}</details>')
        if t["id"] == "T8":
            for j in T.JOURNEYS:
                P.append(f'<details><summary>{j[0]} {e(j[1])} · {e(j[2])}</summary>' + table(["Stage", "Customer goal", "Touchpoints", "Processes", "Moment that matters (hypothesis)", "Signal"],
                                                                                            [(st[0], st[1], st[2], ", ".join(st[3]), st[4], st[5]) for st in j[3]], "prose") + "</details>")
        P.append("<h3>Deliverables</h3><ul>" + "".join(f"<li>{e(c)}</li>" for c in t["deliver"]) + "</ul>")
        if t["verify"]:
            P.append("<h3>To confirm or verify</h3><ul>" + "".join(f"<li>{e(c)}</li>" for c in t["verify"]) + "</ul>")
        P.append("</section>")
    P.append(f'<section id="processes"><h2><span class="n">{len(T.TOPICS) + 1:02d}</span>Every process in detail</h2><p>{e(PD_INTRO)}</p>'
             + "<h3>What SAP Signavio changes for each NNWW team</h3>" + table(["Team", "What changes", "Example"], PV.TEAM_BENEFITS, "prose"))
    for g in A:
        why, gives, kpis = PV.BPD_VALUE[g["bpd"]]
        P.append(f'<h3>{e(g["bpd"])} {e(g["title"])}</h3><p class="small">Track {e(g["track"])} · owner {e(g["owner"])} · {sum(len(a["procs"]) for a in g["areas"])} processes</p><ul>'
                 + "".join(f"<li><b>{e(h)}.</b> {e('; '.join(v))}</li>" for h, v in (("Why it matters to NNWW", why), ("What SAP Signavio gives the team", gives), ("How we will measure it", kpis)))
                 + "</ul>" + table(PD_HEAD, pd_rows(g), "prose"))
    P.append("</section>")
    rows = "".join("<tr>" + "".join(f"<td>{e(c)}</td>" for c in mrow(m)) + "</tr>" for m in T.MATRIX)
    P.append(f"""<section id="matrix"><h2><span class="n">A</span>Process by topic matrix</h2>
<p>One row per NNWW process: approver, Collaboration Hub readers, linked decisions and journeys, KPI, review cycle, Cloud ALM key and design notes.</p>
<div class="filter"><label for="q">Filter</label><input id="q" type="search" placeholder="Process ID, name, BPD, decision or journey" autocomplete="off"><span class="small" id="qn">{len(T.MATRIX)} processes</span></div>
<div class="tw"><table id="mx"><thead><tr>{"".join(f"<th>{h}</th>" for h in MATRIX_HEAD)}</tr></thead><tbody>{rows}</tbody></table></div></section>
</main></div>
<script>(function(){{var q=document.getElementById('q'),r=[].slice.call(document.querySelectorAll('#mx tbody tr')),n=document.getElementById('qn');
q.addEventListener('input',function(){{var t=q.value.trim().toLowerCase(),c=0;r.forEach(function(x){{var h=!t||x.textContent.toLowerCase().indexOf(t)>-1;x.hidden=!h;if(h)c++}});n.textContent=c+(c===1?' process':' processes')}})}})();</script>""")
    return "".join(P)


if len(sys.argv) > 1:
    open(sys.argv[1], "w", encoding="utf-8").write(page())
    print(sys.argv[1], round(os.path.getsize(sys.argv[1]) / 1024), "KB")
print(OUT, "topic guide, workbook and", len(T.DMN), "DMN files")
