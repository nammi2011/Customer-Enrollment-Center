# -*- coding: utf-8 -*-
"""NNWW – SAP Signavio build guide as a web page (same data as the Word build guide and kit workbooks).

Usage: python build_nnww_signavio_build_kit_html.py <out.html>
Runs build_nnww_signavio_build_kit.py first (it rebuilds the kit files) and reuses its data and figures.
"""
import os, sys, re, html, base64, runpy, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
K = runpy.run_path(os.path.join(HERE, "build_nnww_signavio_build_kit.py"))
T = K["T"]
STEPS, ORG, VC, NAV, JM, BPMN_ROWS, BUILD_ORDER = (K[k] for k in ("STEPS", "ORG", "VC", "NAV", "JM", "BPMN_ROWS", "BUILD_ORDER"))
VER, DATE = K["VER"], datetime.date.today().strftime("%d %B %Y")


def e(t):
    t = html.escape(str(t), quote=False)
    t = re.sub(r"\[(verify[^\]]*)\]", r'<span class="flag v">\1</span>', t)
    return re.sub(r"\[confirm[^\]]*\]", '<span class="flag c">confirm</span>', t)


def table(head, rows, cls="", tid=""):
    return (f'<div class="tw"><table class="{cls}"{f" id={chr(34)}{tid}{chr(34)}" if tid else ""}><thead><tr>' + "".join(f"<th>{e(h)}</th>" for h in head) + "</tr></thead><tbody>"
            + "".join("<tr>" + "".join(f"<td>{e(c)}</td>" for c in r) + "</tr>" for r in rows) + "</tbody></table></div>")


def steps(key):
    return '<ol class="steps">' + "".join(f"<li>{e(t)}</li>" for t in STEPS[key]) + "</ol>"


def img(path, alt):
    return f'<img src="data:image/png;base64,{base64.b64encode(open(path, "rb").read()).decode()}" alt="{html.escape(alt)}">'


qm_sample = K["qm_rows"](T.PROCS["4.1"][2])[:5]
SECTIONS = [("order", "Build order"), ("org", "Organisation Chart"), ("bpmn", "BPMN"), ("qm", "QuickModel"), ("vc", "Value Chain"), ("jm", "Journey Model"),
            ("nav", "Navigation Map"), ("checks", "Checks before publishing"), ("processes", "Every process in detail")]
toc = "".join(f'<a href="#{i}">{t}</a>' for i, t in SECTIONS)
nav_counts = [(m, len({n[1] for n in NAV if n[0] == m}), sum(1 for n in NAV if n[0] == m)) for m in dict.fromkeys(n[0] for n in NAV)]
P = [f"""<title>NNWW Signavio Build Guide</title>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap">
<style>
/* layout: build manual with a sticky contents rail; the build order is a real sequence, so it is numbered */
:root {{ --bg:#F6F8F5; --surface:#FFFFFF; --fg:#1B211D; --muted:#56625A; --line:#D3DDD5; --band:#ECF2ED; --accent:#0F5132; --accent-2:#1B8A4C; --th-fg:#FFFFFF;
  --flag-v:#8A5A00; --flag-v-bg:#FFF2D6; --flag-c:#0F5132; --flag-c-bg:#DDEFE3; --body:"Public Sans","Segoe UI",system-ui,sans-serif; --mono:"IBM Plex Mono",ui-monospace,Consolas,monospace }}
@media (prefers-color-scheme: dark) {{ :root:not([data-theme="light"]) {{ --bg:#111614; --surface:#18201C; --fg:#E4EBE6; --muted:#9DAAA2; --line:#2D3933; --band:#1D2722;
  --accent:#7FCB9C; --accent-2:#5BB57F; --th-fg:#10241A; --flag-v:#F2C46B; --flag-v-bg:#3A2F17; --flag-c:#9FDDB6; --flag-c-bg:#1E3528; color-scheme:dark }} }}
:root[data-theme="dark"] {{ --bg:#111614; --surface:#18201C; --fg:#E4EBE6; --muted:#9DAAA2; --line:#2D3933; --band:#1D2722;
  --accent:#7FCB9C; --accent-2:#5BB57F; --th-fg:#10241A; --flag-v:#F2C46B; --flag-v-bg:#3A2F17; --flag-c:#9FDDB6; --flag-c-bg:#1E3528; color-scheme:dark }}
* {{ box-sizing:border-box }}
body {{ background:var(--bg); color:var(--fg); font:15px/1.6 var(--body); padding-inline:16px; padding-block:0 48px }}
.wrap {{ max-width:1180px; margin:0 auto; display:grid; grid-template-columns:220px minmax(0,1fr); gap:48px }}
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
.facts {{ display:flex; flex-wrap:wrap; gap:10px; margin-top:16px }} .facts span {{ background:var(--band); border-radius:6px; padding:6px 12px; font-size:13px }}
.facts b {{ color:var(--accent); font-variant-numeric:tabular-nums }}
section {{ padding-top:32px }}
h2 {{ font:700 25px/1.25 var(--body); color:var(--accent); margin:0 0 12px; scroll-margin-top:16px }}
h2 .n {{ font:500 15px var(--mono); color:var(--accent-2); margin-right:10px }}
h3 {{ font:700 16px/1.3 var(--body); margin:22px 0 8px }}
p, ul {{ max-width:72ch; margin:0 0 12px }} ul {{ padding-left:22px }} li {{ margin-bottom:5px }}
ol.steps {{ max-width:76ch; padding-left:0; list-style:none; counter-reset:s; margin:8px 0 16px }}
ol.steps li {{ counter-increment:s; position:relative; padding:10px 14px 10px 50px; background:var(--surface); border:1px solid var(--line); border-radius:8px; margin-bottom:8px }}
ol.steps li::before {{ content:counter(s); position:absolute; left:14px; top:10px; width:24px; height:24px; border-radius:50%; background:var(--accent); color:var(--th-fg); font:600 12px/24px var(--mono); text-align:center }}
.menu {{ font:500 13px var(--mono); background:var(--band); padding:1px 6px; border-radius:4px }}
figure {{ margin:12px 0 20px }} figure img {{ display:block; width:100%; height:auto; border:1px solid var(--line); border-radius:8px; background:#fff }}
figcaption {{ font-size:13px; color:var(--muted); margin-top:6px }}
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
<div class="wrap"><nav class="toc" aria-label="Contents"><p>Build guide</p>{toc}</nav><main>
<header class="doc"><p class="eyebrow">Newport News Waterworks · SAP Signavio workspace SVGBS</p><h1>SAP Signavio Build Guide</h1>
<p class="lede">How to create the NNWW diagrams from the Create menu on the SAP Signavio home page: BPMN, QuickModel, Value Chain, Navigation Map, Organisation Chart and Journey Model.</p>
<div class="meta"><span><b>Version</b> {VER}</span><span><b>Date</b> {DATE}</span><span><b>Kit</b> NNWW_Signavio_Build_Kit and QuickModel sheets</span><span><b>Status</b> for NNWW review</span></div>
<div class="facts"><span><b>89</b> BPMN models</span><span><b>89</b> QuickModel sheets</span><span><b>3</b> value chains</span><span><b>3</b> navigation maps</span><span><b>1</b> organisation chart</span><span><b>6</b> journey models</span></div></header>
<section id="order"><h2>Build order</h2>
<p>Labels can differ slightly by Signavio release; steps that depend on the release are marked <span class="flag v">verify</span>, NNWW decisions <span class="flag c">confirm</span>.</p>
{table(["Order", "Diagram type", "Diagrams", "Count", "Why this order", "Folder"], BUILD_ORDER, "prose")}
<h3>Naming and folders</h3>
{table(["Diagram type", "Name pattern", "Example", "Folder"], [("BPMN", "<process ID> <process name>", "4.1 Move-in (security deposit, rate category, new contract account)", "BPD folder"),
       ("QuickModel", "same as BPMN", "4.1 Move-in …", "BPD folder"), ("Value Chain", "VC-0n <name>", "VC-01 Customer Service and Engagement", "00 Process Landscape"),
       ("Navigation Map", "NAV-0n <name>", "NAV-00 NNWW Process Home", "00 Process Landscape"), ("Organisation Chart", "ORG-01 <name>", "ORG-01 NNWW Organisation", "00 Process Landscape"),
       ("Journey Model", "JM-n <journey>", "JM-1 Start water service", "06 Customer Journeys")], "prose")}</section>
<section id="org"><h2><span class="n">1</span>Organisation Chart</h2>
<p>One NNWW chart with the departments that own the BPDs and the roles used as lanes in the models. Every box becomes a dictionary entry the BPMN lanes link to, so the Collaboration Hub shows who does what across all processes.</p>
<figure>{img(K["ORG_PNG"], "NNWW organisation chart: eight departments with their roles")}<figcaption>ORG-01 NNWW Organisation (sketch)</figcaption></figure>
<h3>Steps</h3>{steps("org")}
{table(["Role", "Department", "Note", "Tasks in models", "Processes"], [(o[0], o[2], o[3], o[4], o[5]) for o in ORG if o[1] == "Role"], "prose")}</section>
<section id="bpmn"><h2><span class="n">2</span>BPMN</h2>
<p>The 89 generated models are imported, not redrawn. Use <span class="menu">Create › BPMN</span> only for new processes.</p>
<h3>Import steps</h3>{steps("bpmn_import")}
<h3>Create a new process</h3>{steps("bpmn_create")}
<h3>Import list</h3>
<div class="filter"><label for="q">Filter</label><input id="q" type="search" placeholder="Process ID, name or BPD" autocomplete="off"><span class="small" id="qn">{len(BPMN_ROWS)} models</span></div>
{table(["ID", "Process", "BPD", "Signavio folder", "Steps"], [(r[0], r[1], r[2], r[3], r[6]) for r in BPMN_ROWS], tid="imp")}</section>
<section id="qm"><h2><span class="n">3</span>QuickModel</h2>
<p>QuickModel builds a BPMN diagram from a table of activities. The QuickModel workbook has one ready sheet per process with these columns; key users use it for quick edits and new processes.</p>
<h3>Steps</h3>{steps("quickmodel")}
<h3>Sample: first rows of 4.1 Move-in</h3>
{table(K["QM_HEAD"], qm_sample)}</section>
<section id="vc"><h2><span class="n">4</span>Value Chain</h2>
<p>VC-00 shows the two NNWW value chains; VC-01 and VC-02 show the BPDs as chevrons with their process areas as functions below.</p>
<h3>Steps</h3>{steps("value_chain")}
{table(["Diagram", "Element", "Name", "Link to", "Owner"], [(v[0], v[1], v[2], v[4], v[5]) for v in VC if v[1] != "Function (below chevron)"], "prose")}
<details><summary>Functions below the chevrons ({sum(1 for v in VC if v[1] == "Function (below chevron)")})</summary>
{table(["Diagram", "Function", "Chevron", "Link to"], [(v[0], v[2], v[3], v[4]) for v in VC if v[1] == "Function (below chevron)"], "prose")}</details></section>
<section id="jm"><h2><span class="n">5</span>Journey Model</h2>
<p>Each journey shows the customer's stages with goal, touchpoints, the moment that matters and the NNWW processes behind each stage.</p>
<figure>{img(K["JM_PNG"], "Journey model JM-1 Start water service with six stages")}<figcaption>JM-1 Start water service (sketch)</figcaption></figure>
<h3>Steps</h3>{steps("journey")}"""]
for j in T.JOURNEYS:
    rows = [(r[3], r[4], r[5], r[6], r[7], r[8]) for r in JM if r[0].startswith(f"JM-{j[0][1:]} ")]
    P.append(f'<details><summary>JM-{j[0][1:]} {e(j[1])} · {e(j[2])}</summary>' + table(["Stage", "Customer goal", "Touchpoints", "Linked processes", "Moment that matters (hypothesis)", "Signal"], rows, "prose") + "</details>")
P.append(f"""</section>
<section id="nav"><h2><span class="n">6</span>Navigation Map</h2>
<p>Navigation maps are the landing pages in the Collaboration Hub: NAV-00 is the NNWW home, NAV-01 and NAV-02 list every process of each track grouped by BPD.</p>
<figure>{img(K["NAV_PNG"], "Navigation map NAV-00 with groups for landscape, track maps, journeys, organisation and decisions")}<figcaption>NAV-00 NNWW Process Home (sketch)</figcaption></figure>
<h3>Steps</h3>{steps("nav")}
{table(["Map", "Groups", "Tiles"], nav_counts, "prose")}
<details><summary>NAV-00 tiles</summary>{table(["Group", "Tile", "Link type"], [(n[1], n[2], n[3]) for n in NAV if n[0].startswith("NAV-00")], "prose")}</details></section>
<section id="checks"><h2>Checks before publishing</h2><ul>{"".join(f"<li>{e(t)}</li>" for t in STEPS["checks"])}</ul></section>
<section id="processes"><h2>Every process in detail</h2><p>{e(K["PD_INTRO"])}</p>
<h3>What SAP Signavio changes for each NNWW team</h3>{table(["Team", "What changes", "Example"], K["PV"].TEAM_BENEFITS, "prose")}
{"".join(f'<h3>{e(g["bpd"])} {e(g["title"])}</h3><p class="small">Track {e(g["track"])} · owner {e(g["owner"])} · {len(rows)} processes</p><ul>'
         + "".join(f"<li><b>{e(h)}.</b> {e('; '.join(v))}</li>" for h, v in zip(("Why it matters to NNWW", "What SAP Signavio gives the team", "How we will measure it"), K["PV"].BPD_VALUE[g["bpd"]]))
         + "</ul>" + table(K["PD_HEAD"], rows, "prose") for g, rows in K["PD"])}</section>
</main></div>
<script>(function(){{var q=document.getElementById('q'),r=[].slice.call(document.querySelectorAll('#imp tbody tr')),n=document.getElementById('qn');
q.addEventListener('input',function(){{var t=q.value.trim().toLowerCase(),c=0;r.forEach(function(x){{var h=!t||x.textContent.toLowerCase().indexOf(t)>-1;x.hidden=!h;if(h)c++}});n.textContent=c+(c===1?' model':' models')}})}})();</script>""")
open(sys.argv[1], "w", encoding="utf-8").write("".join(P))
print(sys.argv[1], round(os.path.getsize(sys.argv[1]) / 1024), "KB")
