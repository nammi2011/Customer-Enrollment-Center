# -*- coding: utf-8 -*-
"""NNWW – SAP Signavio implementation guide as a web page (same content as the Word guide).

Reuses the data of build_nnww_signavio_package.py (plan, how-to steps, attributes, conventions, RACI, KPIs,
decisions) and the figures it wrote; does not rewrite any package file.

Usage: python build_nnww_signavio_guide_html.py <out.html>
"""
import os, re, sys, base64, html, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_signavio_bpmn as B

SRC = open(os.path.join(HERE, "build_nnww_signavio_package.py"), encoding="utf-8").read()
ns = {"__file__": os.path.join(HERE, "build_nnww_signavio_package.py"), "__name__": "sig"}
exec(compile(SRC[:SRC.index("# ================================================================== 1 BPMN")], "head", "exec"), ns)
A = ns["A"]
INV = []
for g, a, p in ns["PROCS"]:
    lanes = B.layout(p)[0]
    n_sys = sum(1 for s in p["steps"] if B.lane_of(s)[1])
    INV.append(dict(g=g, a=a, p=p, lanes=lanes, steps=len(p["steps"]), sys=n_sys, hum=len(p["steps"]) - n_sys,
                    file=os.path.join("01 BPMN Models", ns["L1_FOLDER"][g["track"]], ns["safe"](f"{g['bpd']} {g['title']}"), ns["safe"](f"{p['id']} {p['name']}") + ".bpmn"), path=""))
ns["INV"] = INV
exec(compile(SRC[SRC.index("# ================================================================== 3 reference"):SRC.index("# ================================================================== 4 workbook")], "data", "exec"), ns)
PLAN, HOWTO, ATTRS, CONV, RACI, KPIS, DECISIONS = (ns[k] for k in ("PLAN", "HOWTO", "ATTRS", "CONV", "RACI", "KPIS", "DECISIONS"))
PM = {k: ns[k] for k in ("PM_INTRO", "PM_ELEMENTS", "PM_BENEFITS", "PM_GAINS", "PM_PREREQ", "PM_STEPS", "PM_ROLES", "PM_PITFALLS", "PM_TIMING")}
roles, systems, objects = ns["roles"], ns["systems"], ns["objects"]
FIG = ns["FIG"]
VER, DATE = ns["VER"], datetime.date.today().strftime("%d %B %Y")


def e(t):
    """Escape and turn [verify …] / [confirm] markers into flags."""
    t = html.escape(str(t), quote=False)
    t = re.sub(r"\[(verify[^\]]*)\]", r'<span class="flag v">\1</span>', t)
    return re.sub(r"\[confirm\]", '<span class="flag c">confirm</span>', t)


def img(name, alt):
    b = base64.b64encode(open(os.path.join(FIG, name), "rb").read()).decode()
    return f'<img src="data:image/png;base64,{b}" alt="{html.escape(alt)}">'


def table(head, rows, cls=""):
    h = "".join(f"<th>{e(x)}</th>" for x in head)
    r = "".join("<tr>" + "".join(f"<td>{e(c)}</td>" for c in row) + "</tr>" for row in rows)
    return f'<div class="tw"><table class="{cls}"><thead><tr>{h}</tr></thead><tbody>{r}</tbody></table></div>'


phases = list(dict.fromkeys(p[0] for p in PLAN))
span = lambda ph: (lambda t: "Ongoing after go-live" if "Ongoing" in t else (t[0] if len(t) == 1 else f"{t[0]} to {t[-1]}"))(list(dict.fromkeys(p[5] for p in PLAN if p[0] == ph)))
n_scv2 = sum(1 for i in INV if i["g"]["track"] == "SCv2")
n_ami = len(INV) - n_scv2

TOC = [("scope", "Purpose and scope"), ("components", "SAP Signavio components"), ("architecture", "Process architecture"), ("models", "How the models are built"),
       ("processes", "Every process in detail"),
       ("steps", "Step-by-step implementation"), ("conventions", "Modeling conventions"), ("attributes", "Attributes and dictionary"), ("governance", "Governance"),
       ("integration", "Integration and process mining"), ("mining", "Process mining for NNWW"), ("decisions", "Decisions for NNWW"), ("inventory", "Model inventory")]

parts = []
P = parts.append
P(f"""<title>NNWW Signavio Implementation Guide</title>
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Public+Sans:ital,wght@0,400;0,600;0,700;1,400&family=IBM+Plex+Mono:wght@400;500&display=swap">
<style>
/* layout: document with a sticky contents rail on wide screens; process phases as a numbered sequence */
:root {{
  --bg: #F6F8F5; --surface: #FFFFFF; --fg: #1B211D; --muted: #56625A; --line: #D3DDD5; --band: #ECF2ED;
  --accent: #0F5132; --accent-2: #1B8A4C; --sys: #2F5F8F; --flag-v: #8A5A00; --flag-v-bg: #FFF2D6; --flag-c: #0F5132; --flag-c-bg: #DDEFE3;
  --display: "Public Sans", "Segoe UI", system-ui, sans-serif; --body: "Public Sans", "Segoe UI", system-ui, sans-serif; --mono: "IBM Plex Mono", ui-monospace, Consolas, monospace;
}}
@media (prefers-color-scheme: dark) {{ :root:not([data-theme="light"]) {{
  --bg: #111614; --surface: #18201C; --fg: #E4EBE6; --muted: #9DAAA2; --line: #2D3933; --band: #1D2722;
  --accent: #7FCB9C; --accent-2: #5BB57F; --sys: #8FB4DA; --flag-v: #F2C46B; --flag-v-bg: #3A2F17; --flag-c: #9FDDB6; --flag-c-bg: #1E3528; color-scheme: dark }} }}
:root[data-theme="dark"] {{
  --bg: #111614; --surface: #18201C; --fg: #E4EBE6; --muted: #9DAAA2; --line: #2D3933; --band: #1D2722;
  --accent: #7FCB9C; --accent-2: #5BB57F; --sys: #8FB4DA; --flag-v: #F2C46B; --flag-v-bg: #3A2F17; --flag-c: #9FDDB6; --flag-c-bg: #1E3528; color-scheme: dark }}
* {{ box-sizing: border-box }}
body {{ background: var(--bg); color: var(--fg); font: 15px/1.6 var(--body); padding-inline: 16px; padding-block: 0 48px }}
.wrap {{ max-width: 1180px; margin: 0 auto; display: grid; grid-template-columns: 220px minmax(0, 1fr); gap: 48px }}
@media (max-width: 900px) {{ .wrap {{ grid-template-columns: minmax(0, 1fr); gap: 0 }} nav.toc {{ display: none }} }}
nav.toc {{ position: sticky; top: env(safe-area-inset-top, 0px); align-self: start; padding-block: 32px; font-size: 13px }}
nav.toc p {{ font-weight: 700; letter-spacing: .08em; text-transform: uppercase; font-size: 11px; color: var(--muted); margin: 0 0 10px }}
nav.toc a {{ display: block; color: var(--fg); text-decoration: none; padding: 4px 0 4px 10px; border-left: 2px solid var(--line) }}
nav.toc a:hover, nav.toc a:focus-visible {{ border-left-color: var(--accent); color: var(--accent); outline: none }}
main {{ min-width: 0; padding-block: 32px }}
header.doc {{ border-bottom: 1px solid var(--line); padding-bottom: 24px; margin-bottom: 8px }}
.eyebrow {{ font-size: 12px; font-weight: 700; letter-spacing: .1em; text-transform: uppercase; color: var(--accent-2); margin: 0 0 8px }}
h1 {{ font: 700 clamp(28px, 4vw, 40px)/1.15 var(--display); color: var(--accent); margin: 0 0 12px; text-wrap: balance }}
.lede {{ font-size: 17px; color: var(--muted); max-width: 64ch; margin: 0 0 16px }}
.meta {{ display: flex; flex-wrap: wrap; gap: 8px 20px; font-size: 13px; color: var(--muted) }}
.meta b {{ color: var(--fg); font-weight: 600 }}
.facts {{ display: flex; flex-wrap: wrap; gap: 10px; margin-top: 18px }}
.facts span {{ background: var(--band); border-radius: 6px; padding: 6px 12px; font-size: 13px }}
.facts b {{ font-variant-numeric: tabular-nums; color: var(--accent) }}
section {{ padding-top: 28px }}
h2 {{ font: 700 24px/1.25 var(--display); color: var(--accent); margin: 0 0 12px; text-wrap: balance; scroll-margin-top: 16px }}
h3 {{ font: 700 17px/1.3 var(--display); color: var(--fg); margin: 24px 0 8px }}
h4 {{ font: 600 15px/1.3 var(--display); margin: 18px 0 6px; color: var(--accent-2) }}
p {{ max-width: 70ch; margin: 0 0 12px }}
ul, ol {{ max-width: 70ch; padding-left: 22px; margin: 0 0 12px }}
li {{ margin-bottom: 6px }}
li b {{ color: var(--fg) }}
.tw {{ overflow-x: auto; margin: 8px 0 16px; border: 1px solid var(--line); border-radius: 8px; background: var(--surface) }}
table {{ border-collapse: collapse; width: 100%; font-size: 13.5px; font-variant-numeric: tabular-nums }}
th {{ text-align: left; background: var(--accent); color: var(--surface); font-weight: 600; padding: 8px 10px; white-space: nowrap }}
:root[data-theme="dark"] th {{ color: #10241A }}
@media (prefers-color-scheme: dark) {{ :root:not([data-theme="light"]) th {{ color: #10241A }} }}
td {{ padding: 7px 10px; border-top: 1px solid var(--line); vertical-align: top }}
tbody tr:nth-child(even) td {{ background: var(--band) }}
td:first-child {{ font-family: var(--mono); font-size: 12.5px; white-space: nowrap }}
table.prose td:first-child {{ font-family: var(--body); font-size: 13.5px; white-space: normal; font-weight: 600 }}
.flag {{ display: inline-block; font: 500 11px/1.5 var(--mono); padding: 0 6px; border-radius: 4px; vertical-align: 1px }}
.flag.v {{ color: var(--flag-v); background: var(--flag-v-bg) }}
.flag.c {{ color: var(--flag-c); background: var(--flag-c-bg) }}
figure {{ margin: 12px 0 20px }}
figure img {{ display: block; width: 100%; height: auto; border: 1px solid var(--line); border-radius: 8px; background: #fff }}
figcaption {{ font-size: 13px; color: var(--muted); margin-top: 6px }}
.phases {{ list-style: none; padding: 0; margin: 12px 0 8px; display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 8px; max-width: none }}
.phases li {{ margin: 0; background: var(--surface); border: 1px solid var(--line); border-radius: 8px; padding: 10px 12px }}
.phases a {{ text-decoration: none; color: inherit; display: block }}
.phases .n {{ font: 700 12px var(--mono); color: var(--accent-2) }}
.phases .t {{ display: block; font-weight: 600; line-height: 1.3; margin: 2px 0 4px }}
.phases .w {{ font-size: 12px; color: var(--muted) }}
.howto {{ background: var(--surface); border: 1px solid var(--line); border-left: 4px solid var(--accent-2); border-radius: 8px; padding: 12px 16px 4px; margin: 4px 0 16px }}
.howto h4 {{ margin-top: 0 }}
.legend {{ display: flex; flex-wrap: wrap; gap: 14px; font-size: 13px; color: var(--muted); margin: 0 0 8px }}
.sw {{ display: inline-block; width: 12px; height: 12px; border-radius: 3px; vertical-align: -1px; margin-right: 6px; border: 1px solid }}
.filter {{ display: flex; gap: 10px; align-items: center; margin: 8px 0; flex-wrap: wrap }}
.filter input {{ font: inherit; padding: 6px 10px; border: 1px solid var(--line); border-radius: 6px; background: var(--surface); color: var(--fg); min-width: 0; width: 280px; max-width: 100% }}
.filter input:focus-visible {{ outline: 2px solid var(--accent-2); outline-offset: 1px }}
.small {{ font-size: 13px; color: var(--muted) }}
code, .path {{ font-family: var(--mono); font-size: 12.5px; background: var(--band); padding: 1px 5px; border-radius: 4px }}
@media (prefers-reduced-motion: no-preference) {{ html {{ scroll-behavior: smooth }} }}
</style>
<div class="wrap">
<nav class="toc" aria-label="Contents"><p>Contents</p>{"".join(f'<a href="#{i}">{t}</a>' for i, t in TOC)}</nav>
<main>
<header class="doc">
<p class="eyebrow">Newport News Waterworks · SAP Service Cloud V2 and AMI tracks</p>
<h1>SAP Signavio Implementation Guide</h1>
<p class="lede">Process models for every NNWW business process, and the step-by-step plan to set up SAP Signavio, complete and approve the models, publish them and connect them to SAP Cloud ALM and process mining.</p>
<div class="meta"><span><b>Version</b> {VER}</span><span><b>Date</b> {DATE}</span><span><b>Prepared by</b> Nammiai Solution Team</span><span><b>Status</b> for NNWW review</span></div>
<div class="facts"><span><b>{len(INV)}</b> BPMN models</span><span><b>{len(A)}</b> business process documents</span><span><b>{sum(len(g['areas']) for g in A)}</b> process areas</span><span><b>{len(PLAN)}</b> implementation steps in <b>{len(phases)}</b> phases</span></div>
</header>
""")

P(f"""<section id="scope"><h2>Purpose and scope</h2>
<p>NNWW wants to document and govern its business processes in SAP Signavio. This guide provides the starting content – one BPMN 2.0 model for every process in the business process documents (BPDs): {n_scv2} customer service processes (BPD-01 to BPD-08, SAP Service Cloud V2 with S/4HANA Utilities) and {n_ami} AMI processes (AMI-BPD-01 to AMI-BPD-05, Sentryx AMI with S/4HANA Utilities).</p>
<ul><li><b>Single source.</b> Models are generated from the BPD process-step tables, so swimlanes, steps and SAP objects match the BPDs.</li>
<li><b>Main path.</b> Generated models describe the main path. Decisions and exception paths are added in Signavio during the BPD workshops (step 4.4).</li>
<li><b>Markers.</b> SAP Signavio menu names that depend on the tenant release are marked <span class="flag v">verify label</span>; NNWW decisions are marked <span class="flag c">confirm</span>.</li></ul>
<p class="small">The package also contains the importable .bpmn files, a preview picture of each model, the process architecture workbook and an overview deck.</p></section>
""")

COMP = [("SAP Signavio Process Manager", "Web modeler for BPMN 2.0, value chains, dictionary, attributes and revisions", "Model and maintain the 89 L4 processes and the L1–L3 landscape", "1"),
        ("SAP Signavio Collaboration Hub", "Read-only portal for published models with search and comments", "Every NNWW employee finds how we work and comments on models", "1"),
        ("SAP Signavio Process Governance", "Workflows for review, approval and publication", "Process-owner approval aligned with BPD sign-off", "1"),
        ("SAP Signavio Process Navigator", "SAP reference process content and best practices", "Reference models for fit-to-standard comparison [verify entitlement]", "1"),
        ("SAP Signavio Process Intelligence", "Process mining on event logs from SAP and other systems", "Measure move-in, collections, meter-to-bill and AMI command KPIs", "2"),
        ("SAP Signavio Process Insights", "Performance indicators and recommendations for SAP S/4HANA", "Benchmark S/4HANA FI-CA and utilities processes [verify content]", "2")]
P(f"""<section id="components"><h2>SAP Signavio components for NNWW</h2>
{table(["Component", "What it does", "NNWW use", "Phase"], COMP, "prose")}
<p>Licence editions and bundles vary. Step 1.1 confirms which components NNWW licenses before configuration starts <span class="flag c">confirm</span>.</p></section>
""")

LEV = [("L1", "Value chain: Customer Service and Engagement; Meter to Cash – Advanced Metering", "Value chain", "2"),
       ("L2", "Business process document (BPD)", "Value chain / folder", str(len(A))),
       ("L3", "Process area (e.g. CS-01 Manage customer master, A1 Device and endpoint lifecycle)", "BPMN process landscape", str(sum(len(g["areas"]) for g in A))),
       ("L4", "Business process – one BPMN 2.0 model", "BPMN 2.0", str(len(INV))), ("L5", "Work instructions (optional, linked from tasks)", "Document link / sub-process", "—")]
BPDT = [(g["bpd"], g["title"], g["owner"], len(g["areas"]), sum(len(a["procs"]) for a in g["areas"]), sum(len(p["steps"]) for a in g["areas"] for p in a["procs"])) for g in A]
P(f"""<section id="architecture"><h2>NNWW process architecture</h2>
<p>Four levels, so the Collaboration Hub reads top-down from value chain to model.</p>
{table(["Level", "Content", "Signavio diagram", "Count"], LEV)}
<figure>{img("value_chain.png", "NNWW process landscape: two value chains with eight customer service BPDs and five AMI BPDs")}<figcaption>Figure 1 – NNWW process landscape, levels L1 and L2</figcaption></figure>
{table(["L2 BPD", "Title", "Owner", "L3 areas", "L4 models", "Steps"], BPDT)}</section>
""")

P(f"""<section id="models"><h2>How the models are built</h2>
<ul><li><b>Pools and lanes.</b> One pool, Newport News Waterworks. One lane per business role (CSR, back office, field technician and others) and one lane per system for automated steps (SAP Service Cloud V2, SAP S/4HANA Utilities, SAP Integration Suite, Mueller Sentryx, Clevest, SEW portal, IVR).</li>
<li><b>Tasks.</b> Each BPD step becomes a task: a user task for people, a service task for systems and a task for the customer. The step number (10, 20 …) stays in the name.</li>
<li><b>Documentation.</b> The full step text, system, SAP object or transaction and notes are in the task documentation. The process description, fit to standard, developments, legacy objects, BPD and owner are in the diagram documentation.</li>
<li><b>Format.</b> BPMN 2.0 XML with diagram interchange, so the models open laid out. All {len(INV)} files were checked with an open-source BPMN parser: no errors or warnings.</li></ul>
<div class="legend"><span><i class="sw" style="background:#E8F4EC;border-color:#1B8A4C"></i>User task</span><span><i class="sw" style="background:#E6EEF7;border-color:#2F5F8F"></i>System (service) task</span><span><i class="sw" style="background:#F1F2F1;border-color:#6B716D"></i>Customer task</span></div>
<figure>{img("sample_model_4_1.png", "Generated BPMN model for process 4.1 Move-in with CSR, field technician, Service Cloud and S/4HANA lanes")}<figcaption>Figure 2 – Generated model for 4.1 Move-in</figcaption></figure>
<figure>{img("sample_model_ami.png", "Generated BPMN model for AMI process A3.1 non-payment remote disconnection")}<figcaption>Figure 3 – Generated model for A3.1 Non-payment remote disconnection</figcaption></figure></section>
""")

import nnww_signavio_process_value as PV
PROC = ['<section id="processes"><h2>Every process in detail</h2>'
        "<p>Each business process in plain language: what happens, why it matters to NNWW and what SAP Signavio gives the team that runs it. "
        'The importance and benefit statements are drafts for review with each BPD owner <span class="flag c">confirm</span>.</p>'
        "<h3>What SAP Signavio changes for each NNWW team</h3>" + table(["Team", "What changes", "Example"], PV.TEAM_BENEFITS, "prose")]
for g in A:
    why, gives, kpis = PV.BPD_VALUE[g["bpd"]]
    PROC.append(f'<h3 id="pd-{g["bpd"].lower()}">{e(g["bpd"])} {e(g["title"])}</h3>'
                f'<p class="small">Track {e(g["track"])} · owner {e(g["owner"])} · {sum(len(a["procs"]) for a in g["areas"])} processes</p>'
                + "<ul>" + "".join(f"<li><b>{e(h)}.</b> {e('; '.join(v))}</li>" for h, v in
                                   (("Why it matters to NNWW", why), ("What SAP Signavio gives the team", gives), ("How we will measure it", kpis))) + "</ul>"
                + table(["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit"],
                        [(f"{p['id']} {B.short(p['name'])}", *PV.PROC_VALUE[p["id"]]) for a in g["areas"] for p in a["procs"]], "prose"))
P("".join(PROC) + "</section>")

strip = "".join(f'<li><a href="#ph{ph[0]}"><span class="n">PHASE {ph[0]}</span><span class="t">{e(ph[2:])}</span><span class="w">{e(span(ph))}</span></a></li>' for ph in phases)
P(f"""<section id="steps"><h2>Step-by-step implementation</h2>
<p>Eight phases. Phases 1 to 5 run in PI 0, so the models are reviewed together with the BPDs and published at BPD sign-off (milestone M2). Phase 6 runs during build and test; phase 7 starts in hypercare. Timings use the programme sprint calendar <span class="flag c">confirm</span>.</p>
<ol class="phases">{strip}</ol>""")
for ph in phases:
    P(f'<h3 id="ph{ph[0]}">Phase {e(ph)}</h3>')
    P(table(["Step", "Activity", "Where in SAP Signavio", "Owner", "Timing"], [(p[1], p[2], p[3], p[4], p[5]) for p in PLAN if p[0] == ph]))
    for title, items in HOWTO.get(ph[0], []):
        P(f'<div class="howto"><h4>{e(title.replace("How to – ", "How to: "))}</h4><ol>' + "".join(f"<li>{e(t)}</li>" for t in items) + "</ol></div>")
P("</section>")

MINING = ('<section id="mining"><h2>Process mining for NNWW</h2><h3>What process mining is</h3>' + "".join(f"<p>{e(t)}</p>" for t in PM["PM_INTRO"])
          + table(["Element", "Meaning", "NNWW example"], PM["PM_ELEMENTS"], "prose")
          + "<h3>Benefits for NNWW</h3>" + table(["Area", "What NNWW would see", "KPI"], PM["PM_BENEFITS"], "prose")
          + "<ul>" + "".join(f"<li><b>{e(a)}.</b> {e(b)}</li>" for a, b in PM["PM_GAINS"]) + "</ul>"
          + "<h3>How to implement it</h3><h4>Prerequisites</h4><ul>" + "".join(f"<li>{e(t)}</li>" for t in PM["PM_PREREQ"]) + "</ul>"
          + "<h4>Steps</h4>" + table(["Step", "Activity", "Detail", "When"], PM["PM_STEPS"])
          + "<h4>Roles</h4>" + table(["Role", "Responsibility"], PM["PM_ROLES"], "prose")
          + "<h4>Pitfalls to avoid</h4><ul>" + "".join(f"<li><b>{e(a)}.</b> {e(b)}</li>" for a, b in PM["PM_PITFALLS"]) + "</ul>"
          + f'<div class="howto"><h4>Timing for NNWW</h4><p>{e(PM["PM_TIMING"])}</p></div></section>')
P(f"""<section id="conventions"><h2>Modeling conventions</h2>{table(["Area", "Convention"], CONV, "prose")}</section>
<section id="attributes"><h2>Attributes and dictionary</h2>
{table(["Attribute", "Applies to", "Type", "Values / source", "Purpose"], ATTRS, "prose")}
<p>The dictionary starts with {len(roles)} roles, {len(systems)} IT systems and {len(objects)} SAP objects or transactions taken from the models. The workbook's Dictionary sheets hold the full lists.</p>
{table(["Role", "Tasks in models"], roles.most_common(), "prose")}
{table(["IT system", "Tasks in models"], systems.most_common(), "prose")}</section>
<section id="governance"><h2>Governance and RACI</h2>
<p class="small">R = responsible, A = accountable, C = consulted, I = informed.</p>
{table(["Activity", "Process owner", "Process architect", "Modeler", "Signavio admin", "Reviewer", "IT / Cloud ALM"], RACI, "prose")}</section>
<section id="integration"><h2>Integration and process mining</h2>
<ul><li><b>SAP Cloud ALM.</b> The L4 process hierarchy and models are referenced in SAP Cloud ALM, so requirements, user stories, tests and defects carry the NNWW process ID <span class="flag v">verify integration scope for the tenant release</span>.</li>
<li><b>Testing.</b> UAT scripts and end-to-end scenarios name the process ID; test results can be shown on the model.</li>
<li><b>Training.</b> User tasks link to work instructions and training material, so the Collaboration Hub becomes the entry point for how-to questions.</li>
<li><b>Process Intelligence.</b> Event logs from S/4HANA (and Service Cloud case data) feed SAP Signavio Process Intelligence. The KPIs below compare real flows with the modeled process.</li></ul>
{table(["Process", "KPI", "Definition", "Data source"], KPIS, "prose")}</section>
{MINING}
<section id="decisions"><h2>Decisions for NNWW</h2>{table(["Decision", "Question for NNWW"], DECISIONS, "prose")}</section>
""")

inv_rows = "".join(f'<tr><td>{e(i["p"]["id"])}</td><td>{e(i["p"]["name"])}</td><td>{e(i["g"]["bpd"])}</td><td>{i["steps"]}</td><td>{i["hum"]}</td><td>{i["sys"]}</td><td>{e(" · ".join(i["lanes"]))}</td></tr>' for i in INV)
P(f"""<section id="inventory"><h2>Model inventory</h2>
<p>All {len(INV)} models with their steps and lanes. The .bpmn file for each is in the package folder <span class="path">01 BPMN Models / L1 / BPD</span>.</p>
<div class="filter"><label for="q">Filter</label><input id="q" type="search" placeholder="Process ID, name, BPD or lane" autocomplete="off"><span class="small" id="qn">{len(INV)} models</span></div>
<div class="tw"><table id="inv"><thead><tr><th>ID</th><th>Process</th><th>BPD</th><th>Steps</th><th>User tasks</th><th>System tasks</th><th>Lanes</th></tr></thead><tbody>{inv_rows}</tbody></table></div>
</section>
</main></div>
<script>
(function () {{
  var q = document.getElementById('q'), rows = Array.prototype.slice.call(document.querySelectorAll('#inv tbody tr')), n = document.getElementById('qn');
  q.addEventListener('input', function () {{
    var t = q.value.trim().toLowerCase(), c = 0;
    rows.forEach(function (r) {{ var hit = !t || r.textContent.toLowerCase().indexOf(t) > -1; r.hidden = !hit; if (hit) c++; }});
    n.textContent = c + (c === 1 ? ' model' : ' models');
  }});
}})();
</script>
""")

out = sys.argv[1]
open(out, "w", encoding="utf-8").write("".join(parts))
print(out, round(os.path.getsize(out) / 1024), "KB")
