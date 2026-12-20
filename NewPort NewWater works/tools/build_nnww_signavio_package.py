# -*- coding: utf-8 -*-
"""NNWW – SAP Signavio implementation package (both tracks: SCv2 and AMI).

Outputs (Solution Design\\Signavio):
  01 BPMN Models\\<L1>\\<BPD>\\<process>.bpmn   – one importable BPMN 2.0 model per business process (99 + 2 proposals)
  02 Model Previews\\...png                      – picture of every model (same layout as the BPMN file)
  NNWW_Signavio_Process_Architecture_v1.0.xlsx    – hierarchy L1–L4, dictionary, attributes, conventions, RACI, plan, KPIs
  NNWW_SAP_Signavio_Implementation_Guide_v1.0.docx – step-by-step implementation guide
  NNWW_SAP_Signavio_Overview_v1.0.pptx            – overview deck
  README.md and NNWW_Signavio_Package.zip

Usage: python build_nnww_signavio_package.py
"""
import os, re, sys, shutil, zipfile, collections, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_signavio_bpmn as B
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
from nnww_ami_deck import Deck

ROOT = os.path.dirname(HERE)
OUT = os.environ.get("NNWW_SIGNAVIO_OUT") or os.path.join(ROOT, "Solution Design", "Signavio")  # env: build outside OneDrive, then copy
MOD, PRE, FIG = os.path.join(OUT, "01 BPMN Models"), os.path.join(OUT, "02 Model Previews"), os.path.join(OUT, "figures")
DATE = datetime.date.today().strftime("%d %B %Y")
VER = "v1.4"

A = B.architecture()
PROCS = [(g, a, p) for g in A for a in g["areas"] for p in a["procs"]]
def safe(t, n=60):
    t = re.sub(r'[\\/:*?"<>|]', "-", re.sub(r"\s*\(.*$", "", t)).strip()
    if len(t) > n:
        t = t[:t.rfind(" ", 0, n)]
    return t.rstrip(" ,;-–")
L1_FOLDER = {"SCv2": "01 Customer Service and Engagement", "AMI": "02 Meter to Cash - Advanced Metering"}

# ================================================================== 1 BPMN models and previews
def _clear(d):
    # OneDrive folders: shutil.rmtree can fail on some file names; fall back to the Windows shell
    if os.path.isdir(d):
        shutil.rmtree(d, ignore_errors=True)
    if os.path.isdir(d):
        import subprocess
        subprocess.run(["cmd", "/c", "rmdir", "/s", "/q", d], check=False)
    assert not os.path.isdir(d), f"could not clear {d}"
for d in (MOD, PRE, FIG):
    _clear(d)
    os.makedirs(d)
INV = []
for g, a, p in PROCS:
    folder = os.path.join(L1_FOLDER[g["track"]], safe(f"{g['bpd']} {g['title']}"))
    os.makedirs(os.path.join(MOD, folder), exist_ok=True)
    os.makedirs(os.path.join(PRE, folder), exist_ok=True)
    fn = safe(f"{p['id']} {p['name']}", max(30, 244 - len(os.path.join(PRE, folder)) - 6))   # keep the full path under the Windows limit
    xml, lanes = B.bpmn_xml(g, a, p)
    open(os.path.join(MOD, folder, fn + ".bpmn"), "w", encoding="utf-8").write(xml)
    B.preview_png(p, os.path.join(PRE, folder, fn + ".png"), f"{p['id']} {p['name']}")
    n_sys = sum(1 for s in p["steps"] if B.lane_of(s)[1])
    INV.append(dict(g=g, a=a, p=p, lanes=lanes, file=os.path.join("01 BPMN Models", folder, fn + ".bpmn"), path=os.path.join(L1_FOLDER[g["track"]], safe(f"{g['bpd']} {g['title']}")),
                    steps=len(p["steps"]), sys=n_sys, hum=len(p["steps"]) - n_sys))
print("models:", len(INV))

# sample figure for guide / deck
SAMPLE = next(i for i in INV if i["p"]["id"] == "4.1")
SAMPLE_PNG = os.path.join(FIG, "sample_model_4_1.png")
B.preview_png(SAMPLE["p"], SAMPLE_PNG, "Sample: 4.1 Move-in (generated BPMN model)")
SAMPLE2 = next(i for i in INV if i["p"]["id"] == "A3.1") if any(i["p"]["id"] == "A3.1" for i in INV) else INV[-1]
SAMPLE2_PNG = os.path.join(FIG, "sample_model_ami.png")
B.preview_png(SAMPLE2["p"], SAMPLE2_PNG, f"Sample: {SAMPLE2['p']['id']} {SAMPLE2['p']['name']}")


# ================================================================== 2 value chain figure (L1 / L2)
def value_chain(path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Polygon, FancyBboxPatch
    fig, ax = plt.subplots(figsize=(13, 6.2), dpi=130)
    ax.set_xlim(0, 13); ax.set_ylim(0, 6.2); ax.axis("off")
    ax.text(0.2, 5.95, "NNWW process landscape – SAP Signavio levels L1 (value chain) and L2 (business process documents)", fontsize=11, fontweight="bold", color="#0F5132")
    rows = [("SCv2", "L1  Customer Service and Engagement  (SAP Service Cloud V2 + S/4HANA Utilities)", 4.35), ("AMI", "L1  Meter to Cash – Advanced Metering  (S/4HANA Utilities AMI + Sentryx)", 1.35)]
    for tr, lab, y in rows:
        gs = [g for g in A if g["track"] == tr]
        ax.add_patch(FancyBboxPatch((0.2, y + 1.05), 12.6, 0.42, boxstyle="round,pad=0,rounding_size=0.08", facecolor="#0F5132", edgecolor="none"))
        ax.text(0.35, y + 1.26, lab, color="white", fontsize=9.5, fontweight="bold", va="center")
        w = 12.6 / len(gs)
        for i, g in enumerate(gs):
            x = 0.2 + i * w
            pts = [(x, y), (x + w - 0.18, y), (x + w, y + 0.45), (x + w - 0.18, y + 0.9), (x, y + 0.9)] if True else []
            if i > 0:
                pts.append((x + 0.18, y + 0.45))
            ax.add_patch(Polygon(pts, closed=True, facecolor="#E8F4EC" if i % 2 == 0 else "#D7EBDD", edgecolor="#1B8A4C", lw=1))
            n = sum(1 for a in g["areas"] for p in a["procs"] if not p.get("proposal"))
            npr = sum(1 for a in g["areas"] for p in a["procs"] if p.get("proposal"))
            import textwrap
            ax.text(x + w / 2 + 0.05, y + 0.45, f"{g['bpd']}\n" + "\n".join(textwrap.wrap(g["title"], (17 if len(gs) > 8 else 22) if tr == "SCv2" else 30)) + f"\n{n} processes" + (f" + {npr} proposals" if npr else ""), ha="center", va="center", fontsize=6.3 if len(gs) > 8 else 6.6, color="#1C1F1D")
    ax.text(0.2, 0.55, "L3 = process area (e.g. CS-01, A1) · L4 = one BPMN model per process (99 + 2 proposals: 1.8, 1.9) · L5 (optional) = work instructions / SAP transaction steps linked from tasks",
            fontsize=8, color="#4A5550")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


VC_PNG = os.path.join(FIG, "value_chain.png")
value_chain(VC_PNG)

# ================================================================== 3 reference data (dictionary, attributes, conventions, RACI, plan, KPIs)
roles, systems, objects = collections.Counter(), collections.Counter(), collections.defaultdict(set)
for i in INV:
    for s in i["p"]["steps"]:
        ln, is_sys = B.lane_of(s)
        (systems if is_sys else roles)[ln] += 1
        if s.get("system"):
            systems[B.SYSNAME.get(s["system"], s["system"])] += 0
        o = (s.get("object") or "").strip()
        if o and o not in ("N/A", "—"):
            objects[o[:120]].add(i["p"]["id"])
ROLE_DESC = {"CSR": "Customer service representative (contact centre / lobby)", "Back office": "Customer service back office (billing, moves, exceptions)",
             "Customer": "NNWW customer (resident, business, landlord, authorised party)", "Supervisor": "Customer service supervisor", "Field technician": "NNWW field technician (Clevest)",
             "AMI operations": "AMI operations analyst (reads, commands, events, reconciliation)", "Metering & AMI": "Metering and AMI department", "Meter shop": "Meter shop (stock, testing)",
             "Credit & Collections": "Credit and collections team", "Water quality specialist": "Water quality department", "Cross-connection inspector": "Backflow / cross-connection programme"}
SYS_DESC = {"SAP Service Cloud V2": "Front office: interactions, cases, guided processes (Utilities add-on)", "SAP S/4HANA Utilities": "System of record: BP, contract accounts, device management, meter reading, billing, FI-CA, AMI framework",
            "SAP Integration Suite": "Cloud Integration iFlows, API Management, JMS queues", "Mueller Sentryx": "AMI head-end / MDUS (operational tier)", "Clevest field mobility": "Field work order mobility",
            "Avertra MiPortal": "Customer self-service portal and app (replaces the SEW portal)", "Avertra MiComm": "Portal, bill, payment, AMI and outage notifications by e-mail and SMS", "IVR": "Interactive voice response", "Cityworks": "Asset / work management (distribution)"}

ATTRS = [  # name, applies to, type, values / source, purpose
    ("NNWW process ID", "Diagram", "Text", "e.g. 4.1, A3.2 (from BPD)", "Unique key; used by SAP Cloud ALM, test scripts and Process Intelligence"),
    ("Process level", "Diagram", "List", "L1 value chain, L2 BPD, L3 process area, L4 process, L5 work instruction", "Navigation in the landscape"),
    ("BPD reference", "Diagram", "List", "BPD-01 … BPD-09, AMI-BPD-01 … AMI-BPD-05", "Traceability to the signed business process document"),
    ("Process area", "Diagram", "Text", "CS-01 … / A1 … A5", "L3 grouping"),
    ("Process owner", "Diagram", "Dictionary (role / person)", "BPD approver, e.g. Customer Service, Metering & AMI", "Approver in the governance workflow"),
    ("Co-owner", "Diagram", "Dictionary (role / person)", "BPD co-approver", "Second approver where the BPD names one"),
    ("Fit to standard", "Diagram", "List", "Standard, Configuration, Development, Extension", "Clean-core reporting"),
    ("Developments (FRICE-W)", "Diagram", "Text", "D1 … G12 (SCv2), AM-E01 … (AMI)", "Links the model to the build backlog"),
    ("Legacy reference", "Diagram", "Text", "CRM / ECC object numbers replaced", "Decommissioning traceability"),
    ("Release / PI", "Diagram", "List", "PI 1, PI 2, PI 3, Deploy", "When the process goes live in build"),
    ("Model status", "Diagram", "List", "Proposal, Draft, In review, Approved, Published, Retired", "Driven by the governance workflow"),
    ("Last review date", "Diagram", "Date", "Set at approval", "Annual review cycle"),
    ("Regulatory relevance", "Diagram", "Yes / No + text", "e.g. shut-off rules, water quality, backflow", "Audit focus"),
    ("KPI", "Diagram", "Text", "See KPI sheet", "Process Intelligence / Insights measures"),
    ("Step number", "Task", "Text", "10, 20, … (from BPD step table)", "Matches the BPD process flow table"),
    ("SAP object / transaction", "Task", "Dictionary (SAP objects)", "e.g. EC50E, FPL9, SCv2 case, iFlow", "Links tasks to SAP standard objects"),
    ("System", "Task", "Dictionary (IT systems)", "SCv2, S/4HANA, Integration Suite, Sentryx, Clevest, MiPortal, IVR", "Application landscape analysis"),
    ("Automation level", "Task", "List", "Manual, Semi-automated, Automated", "Automation opportunities"),
    ("Work instruction link", "Task", "URL", "Training / WalkMe / job aid", "Collaboration Hub users open the how-to from the task"),
]
CONV = [  # area, rule
    ("Notation", "BPMN 2.0 only for L4; Signavio value chain diagrams for L1 / L2; process landscape (BPMN collaboration of linked sub-processes) for L3"),
    ("Pools and lanes", "One pool 'Newport News Waterworks'; one lane per business role; one lane per system for automated steps; Customer as first lane"),
    ("Task naming", "Verb + object, sentence case, max ~10 words (e.g. 'Validate move-in request'); step number prefix kept from the BPD (10, 20 …)"),
    ("Task types", "User task = person in an SAP UI; service task = automated system step; manual task = outside any system"),
    ("Size", "Max ~15 activities per diagram; larger flows split into linked sub-processes"),
    ("Events", "Exactly one start event (named with the trigger) and named end events per outcome"),
    ("Gateways", "Exclusive gateways named as a question; every outgoing flow labelled with the answer"),
    ("Exceptions", "Exception paths from the BPD exception table modelled as gateway branches or boundary events, ending in a BPEM / case task"),
    ("Dictionary", "Lanes linked to dictionary roles; tasks linked to dictionary SAP objects and IT systems – no free-text duplicates"),
    ("Attributes", "Mandatory before review: NNWW process ID, BPD reference, process owner, fit to standard, model status"),
    ("Colours", "Light green = user task, light blue = system task, grey = customer / external (generated models follow this)"),
    ("Versioning", "Every change is a new revision with a comment; only approved revisions are published to the Collaboration Hub"),
]
RACI = [  # activity, Process owner, Process architect, Modeler, Signavio admin, Reviewer, IT / Cloud ALM
    ("Process architecture and conventions", "C", "A/R", "C", "C", "I", "I"),
    ("Tenant, SSO, users and groups", "I", "C", "I", "A/R", "I", "C"),
    ("Dictionary and attributes", "C", "A", "R", "R", "I", "I"),
    ("Model import and enrichment", "C", "A", "R", "I", "C", "I"),
    ("Review of a model", "R", "C", "C", "I", "R", "I"),
    ("Approval and publication", "A", "R", "I", "C", "C", "I"),
    ("Cloud ALM / test linkage", "I", "A", "C", "C", "I", "R"),
    ("Process Intelligence KPIs", "A", "C", "I", "C", "C", "R"),
    ("Change requests after go-live", "A", "R", "R", "I", "C", "C"),
]
# implementation plan: phase, step, activity, where in SAP Signavio, owner, timing, output
PLAN = [
    ("1 Mobilise", "1.1", "Confirm the SAP Signavio licence scope and editions (Process Manager, Collaboration Hub, Process Governance; Process Intelligence / Process Insights as phase 2)", "SAP order form / SAP for Me", "NNWW IT + Nammiai", "S1 (W2)", "Licence scope confirmed [confirm]"),
    ("1 Mobilise", "1.2", "Request tenant provisioning (production workspace; optional sandbox) in the agreed data-centre region", "SAP for Me / provisioning e-mail", "NNWW IT", "S1 (W2)", "Tenant URL and first admin user"),
    ("1 Mobilise", "1.3", "Name the roles: workspace admin, process architect, modelers, process owners, reviewers (see RACI)", "—", "NNWW PMO", "S1 (W2)", "Role list"),
    ("1 Mobilise", "1.4", "Approve the process architecture (L1–L4), modeling conventions and attribute set in this package", "—", "Process architect + owners", "S1 (W3)", "Architecture sign-off"),
    ("2 Tenant and access", "2.1", "Set up single sign-on: SAML 2.0 trust with SAP Cloud Identity Services – Identity Authentication, federated to the City directory [confirm]", "Signavio Setup › SSO / SAML [verify label]; IAS admin console", "Signavio admin + NNWW IT", "S1 (W3)", "SSO working for test users"),
    ("2 Tenant and access", "2.2", "Create user groups: Admins, Process architects, Modelers, Reviewers / approvers, Readers (Collaboration Hub only); assign licences", "Setup › User management [verify label]", "Signavio admin", "S2 (W4)", "Groups and users"),
    ("2 Tenant and access", "2.3", "Set workspace defaults: language English, BPMN 2.0 notation, Collaboration Hub enabled", "Setup › Workspace settings [verify label]", "Signavio admin", "S2 (W4)", "Workspace ready"),
    ("3 Configure workspace", "3.1", "Create the folder structure: 00 Process Landscape, 01 Customer Service and Engagement, 02 Meter to Cash – AMI (one sub-folder per BPD), 90 SAP Reference, 99 Archive; set folder access rights per group", "Explorer › New folder; folder › Access rights", "Process architect", "S2 (W4)", "Folders and rights"),
    ("3 Configure workspace", "3.2", "Define the custom attributes in the 'Attributes' sheet (diagram and task level, lists and values)", "Setup › Manage attributes [verify label]", "Signavio admin", "S2 (W4)", "Attributes available in the modeler"),
    ("3 Configure workspace", "3.3", "Load the dictionary: roles (organisational units), IT systems and SAP objects from the dictionary sheets", "Dictionary › Import (Excel) [verify template]", "Modeler lead", "S2 (W5)", "Dictionary entries"),
    ("3 Configure workspace", "3.4", "Configure modeling conventions checks matching the 'Conventions' sheet (naming, mandatory attributes, lanes, size)", "Setup › Modeling conventions [verify label]", "Process architect", "S2 (W5)", "Convention checks active"),
    ("3 Configure workspace", "3.5", "Load SAP reference content for S/4HANA Utilities / customer service (e.g. from SAP Signavio Process Navigator) into 90 SAP Reference for fit-to-standard comparison", "Process Navigator › open in Process Manager [verify entitlement]", "Process architect", "S2 (W5)", "Reference models"),
    ("4 Import and complete models", "4.1", "Import the 101 BPMN files (99 processes + proposals 1.8, 1.9), one BPD folder at a time; check that pools, lanes and flows render", "Explorer › target folder › Import › BPMN 2.0 XML", "Modelers", "S2 (W5)", "89 L4 models in Signavio"),
    ("4 Import and complete models", "4.2", "Link lanes to dictionary roles and systems; link tasks to dictionary SAP objects", "Editor › element › Attributes › dictionary link", "Modelers", "S2–S3", "Linked models"),
    ("4 Import and complete models", "4.3", "Fill diagram attributes (process ID, BPD, owner, fit, developments, legacy, release) – values in the 'Hierarchy' sheet", "Editor › diagram attributes", "Modelers", "S2–S3", "Attributes complete"),
    ("4 Import and complete models", "4.4", "Add decisions and exception paths agreed in the BPD workshops (gateways, BPEM / case tasks); generated models are the happy path", "Editor", "Modelers with BPD leads", "S2–S5 (BPD workshops)", "Workshop-confirmed models"),
    ("4 Import and complete models", "4.5", "Build the L1 / L2 value chain and L3 process landscapes; link each box to its child models", "Editor › Value chain / BPMN; link sub-process", "Process architect", "S3", "Navigable landscape"),
    ("4 Import and complete models", "4.6", "Run the modeling-conventions check on every model and fix findings", "Editor › Check / validate [verify label]", "Modelers", "S4", "Clean check report"),
    ("5 Govern and publish", "5.1", "Configure the approval workflow: Draft → Review (reviewers) → Approval (process owner / co-owner) → Publish", "SAP Signavio Process Governance › workflow [verify edition]", "Signavio admin + architect", "S3", "Approval workflow live"),
    ("5 Govern and publish", "5.2", "Run review and approval per BPD together with the BPD playback and sign-off (milestone M2)", "Collaboration Hub comments; Process Governance tasks", "Process owners", "S4–S5", "Approved revisions"),
    ("5 Govern and publish", "5.3", "Publish approved revisions; set up the Collaboration Hub entry page with the process landscape, search and 'my processes'", "Publish › Collaboration Hub", "Process architect", "S5 (W11)", "Published landscape"),
    ("5 Govern and publish", "5.4", "Enable feedback: comments notify the model owner; monthly comment review", "Collaboration Hub settings [verify label]", "Process architect", "S5", "Feedback loop"),
    ("6 Integrate", "6.1", "Connect SAP Signavio Process Manager to SAP Cloud ALM process management so the L4 models link to requirements, user stories and test cases [verify release / scope]", "SAP Cloud ALM › Process management / integration setup", "IT / Cloud ALM admin", "S6–S7", "Process hierarchy in Cloud ALM"),
    ("6 Integrate", "6.2", "Reference the NNWW process ID in UAT scripts and E2E scenarios; add test status to the model attributes", "Cloud ALM / test tool", "Test lead", "S8–S16", "Traceable tests"),
    ("6 Integrate", "6.3", "Add work-instruction / training links to user tasks for end-user training", "Editor › task attribute 'Work instruction link'", "Change & training", "S20–S23", "Process-based training"),
    ("7 Process mining", "7.1", "Connect S/4HANA (and SCv2 case data) to SAP Signavio Process Intelligence; build event logs for the KPI processes", "Process Intelligence › Data management / connectors [verify connector]", "IT + Nammiai", "Hypercare + 1 month", "Event logs"),
    ("7 Process mining", "7.2", "Build dashboards for the KPI sheet; compare actual flows with the modeled process (conformance)", "Process Intelligence › Investigations / dashboards", "Process owners", "Hypercare + 2 months", "KPI dashboards"),
    ("7 Process mining", "7.3", "Evaluate SAP Signavio Process Insights performance indicators for S/4HANA (FI-CA, utilities) [verify content]", "Process Insights", "Process architect", "Hypercare + 3 months", "Improvement backlog"),
    ("8 Operate", "8.1", "Run the model change process: change request → revision → review → approval → publish → Cloud ALM update", "Process Governance", "Process owners", "Ongoing", "Current models"),
    ("8 Operate", "8.2", "Annual model review per BPD; monthly KPI review", "Process Governance; Process Intelligence", "Process owners", "Ongoing", "Review records"),
    ("8 Operate", "8.3", "Train users: modelers (2 days), approvers (2 hours), readers (30 minutes, Collaboration Hub)", "—", "Change & training", "Modelers S2; readers S20–S23", "Trained users"),
]
KPIS = [  # process, KPI, definition, source
    ("4.x Move-in / move-out", "Move-in cycle time", "Request received → contract created → turn-on order completed", "S/4 move-in documents, service orders"),
    ("4.x Move-in / move-out", "Move-ins needing a field visit", "% move-ins with a turn-on or read order", "S/4 service orders"),
    ("1.x / 2.x Interactions and cases", "First-contact resolution", "% interactions without a follow-up case within 7 days", "SCv2 interactions / cases [verify extract]"),
    ("2.x Cases", "Case SLA met", "% cases resolved within the service level", "SCv2 cases [verify extract]"),
    ("6.x Billing exceptions", "Bill exception ageing", "Days from outsorting / BPEM case to release", "S/4 billing outsorting, BPEM"),
    ("7.x Collections", "Dunning-to-disconnection lead time", "Dunning notice → disconnection document executed", "S/4 FI-CA dunning, disconnection documents"),
    ("7.x / A3 Reconnection", "Reconnection within 24 h", "% reconnections executed within 24 h of payment", "S/4 disconnection documents, AMI commands"),
    ("A2 Meter reading", "AMI read completeness", "% billable midnight reads received by 06:30", "S/4 MR results, Integration Suite logs"),
    ("A2 Meter reading", "Estimated reads", "% bills with estimated reads", "S/4 MR documents"),
    ("A3 Remote commands", "Command success", "% remote connect / disconnect confirmed within 30 minutes", "S/4 AMI command monitor"),
    ("A1 Device lifecycle", "Device sync errors", "SMDS / device replication errors per 1,000 devices", "S/4 FEH / PPO"),
    ("8.x Service orders", "Service order cycle time", "Order created → completed in Clevest → status in SCv2", "S/4 Service / PM orders"),
]
DECISIONS = [
    ("Licence scope", "Which SAP Signavio components and how many modeler / reader users NNWW licenses (Process Manager, Collaboration Hub, Process Governance, Process Intelligence, Process Insights)"),
    ("Hosting region", "Data-centre region for the tenant (US) and data-residency requirements of the City"),
    ("Identity", "SSO through SAP Cloud Identity Services – Identity Authentication federated to the City directory, and the user provisioning approach"),
    ("Ownership", "Who is the long-term NNWW process architect and workspace admin after go-live"),
    ("Reference content", "Whether SAP reference models (Process Navigator / reference business architecture) are loaded and compared in the fit-to-standard workshops"),
    ("Cloud ALM", "Whether SAP Cloud ALM is the ALM tool for the programme and the process hierarchy is mastered in Signavio"),
    ("Process mining timing", "Whether Process Intelligence starts in hypercare or in a later phase; which KPIs first"),
]

HOWTO = {  # phase number -> [(heading, steps)] – shared by the Word guide and the web page
    "3": [("How to – define attributes (step 3.2)", [
        "Open the workspace setup as administrator and go to the attribute management [verify label].",
        "Create each attribute from the 'Attributes' sheet: name, applies to (diagram / task), type (text, list, date, dictionary link) and list values.",
        "Make the review-critical attributes mandatory in the modeling conventions (step 3.4).",
        "Test on one imported model that the attributes appear in the attribute panel for the diagram and for a task."]),
          ("How to – load the dictionary (step 3.3)", [
        "Create the dictionary categories used here if they do not exist: Organizational units / roles, IT systems, SAP objects / transactions.",
        "Download the tenant's dictionary Excel import template and copy the rows from the three 'Dictionary' sheets into it [verify template columns].",
        "Import the file into the dictionary; review duplicates and assign a responsible person to each entry.",
        "Link lanes and tasks to these entries in step 4.2 so that the Collaboration Hub shows 'where used'."])],
    "4": [("How to – import the BPMN models (step 4.1)", [
        "In Process Manager open the Explorer and select the target BPD folder (e.g. 01 Customer Service and Engagement / BPD-02 Move-In, Move-Out and Transfer).",
        "Choose Import and the BPMN 2.0 XML format; select the .bpmn files from the matching folder of '01 BPMN Models' in this package.",
        "Open each imported model: check pool, lanes, tasks and flows; compare with the preview picture in '02 Model Previews'.",
        "Save a first revision with the comment 'Imported from NNWW BPD v0.1'.",
        "Repeat per BPD; tick the model in the 'Hierarchy L1-L4' sheet (model status = Draft)."]),
          ("How to – complete a model in the BPD workshop (step 4.4)", [
        "Walk through the model with the BPD key users; confirm or change each step and lane.",
        "Add an exclusive gateway for every business decision (e.g. 'Field visit needed?') and model the 'no' path.",
        "Add exception paths from the BPD exception table, ending in the BPEM or case task that handles them.",
        "Fill the open attributes and record open questions as comments; the BPD and the model are updated together."])],
    "5": [("How to – approval and publication (steps 5.1 to 5.3)", [
        "Configure a workflow with the steps Draft → Review → Approval → Publish; reviewers are the BPD key users, approvers the process owner and co-owner of the BPD.",
        "A modeler starts the workflow on a model revision; reviewers comment in the Collaboration Hub; the process owner approves.",
        "Approved revisions are published to the Collaboration Hub; drafts stay invisible to readers.",
        "Configure the Hub entry page to open on the L1 value chain so users navigate L1 → L2 → L3 → L4."])],
}

PM_INTRO = [
    "Process mining reconstructs how a process really runs from the timestamped records SAP S/4HANA and SAP Service Cloud V2 already keep – not from how people "
    "describe it in a workshop. Every action leaves a record: a move-in document created, a service order released, a dunning notice issued, a reconnection executed.",
    "SAP Signavio Process Intelligence joins these records into an event log and draws the real process map: every path, how often it occurs and how long each "
    "step takes. It then compares that map with the approved BPMN model in Signavio (conformance checking) and shows where reality departs from the design.",
    "A report says that 12 % of move-ins took more than 5 days; process mining shows which path those 12 % took and where they waited.",
]
PM_ELEMENTS = [("Case ID", "The instance being followed", "Contract account, move-in document, service order"),
               ("Activity", "What happened", "Move-in created; turn-on order completed"),
               ("Timestamp", "When it happened", "2026-11-03 09:14")]
PM_BENEFITS = [  # area, what NNWW sees, KPI
    ("Move-in / move-out (4.x)", "Which move-ins need a field visit, where they wait, which channel is slowest", "Move-in cycle time; % move-ins needing a field visit"),
    ("Collections (7.x)", "Whether shut-off notice rules are followed; time from dunning to disconnection; accounts stuck in holds", "Dunning-to-disconnection lead time"),
    ("Reconnection (7.x / A3)", "Whether reconnects after payment happen within 24 hours, and where they do not", "% reconnections within 24 h"),
    ("AMI meter reading (A2)", "Missing midnight reads, estimation rates, which portions or routes fail", "Read completeness by 06:30; % estimated bills"),
    ("AMI remote commands (A3)", "Failed or slow valve commands, retries, fallback to field crews", "% commands confirmed within 30 minutes"),
    ("Billing exceptions (6.x)", "How long outsorted bills and BPEM cases wait before release", "Bill exception ageing"),
    ("Cases and contact centre (1.x / 2.x)", "Repeat contacts, cases breaching service levels, routing loops", "First-contact resolution; case SLA met"),
    ("Field service orders (8.x)", "Delays between Service Cloud, S/4HANA and Clevest", "Service order cycle time"),
]
PM_GAINS = [
    ("Hypercare evidence", "Within weeks of go-live NNWW sees where the new processes break, instead of waiting for complaints"),
    ("Compliance", "Shut-off protections, notice timings and backflow follow-ups are checked on every case, not on samples"),
    ("Clean-core decisions", "When a workaround keeps appearing, the data shows whether a development or a configuration change is justified"),
    ("Customer experience", "Shorter move-ins, fewer estimated bills and faster reconnections show up directly in call volumes"),
    ("AMI return on investment", "Read completeness and command success show whether Sentryx delivers the expected savings in truck rolls"),
]
PM_PREREQ = [
    "S/4HANA and Service Cloud live in production; meaningful analysis needs at least 2–3 months of history",
    "Signavio models approved and published (phases 4 and 5), so there is a target process to compare with",
    "SAP Signavio Process Intelligence licensed – the phase-2 licence decision [confirm]",
]
PM_STEPS = [  # no, step, detail, when
    ("PM1", "Pick 2–3 starter processes", "Move-in, collections to reconnection, and AMI meter-to-bill: high volume, clear start and end, direct customer effect", "Before go-live (PI 3)"),
    ("PM2", "Define each event log", "Agree the case ID, the activity list (mapped to the BPMN tasks) and the S/4HANA objects or tables that hold the timestamps", "Before go-live (PI 3)"),
    ("PM3", "Connect the data", "Set up the Process Intelligence connection to S/4HANA; add Service Cloud case data by export or API [verify connector for the release]", "Hypercare + 1 month"),
    ("PM4", "Build and validate the logs", "Load the data and reconcile counts with S/4HANA reports; fix time-zone, duplicate and missing-event issues before anyone sees a KPI", "Hypercare + 1 month"),
    ("PM5", "Build dashboards", "The 12 KPIs, filterable by channel, customer type, portion and service area", "Hypercare + 2 months"),
    ("PM6", "Run conformance checks", "Compare actual paths with the approved BPMN models; rank deviations by volume", "Hypercare + 2 months"),
    ("PM7", "Investigate and act", "Process owners review the top deviations monthly; each becomes a fix: training, configuration, rule change or model update", "Monthly"),
    ("PM8", "Extend", "Add billing exceptions, cases and field orders; evaluate Process Insights indicators for S/4HANA", "Hypercare + 3 months onward"),
]
PM_ROLES = [("Process owners", "Accountable for the KPIs and for acting on the findings"),
            ("NNWW IT with Nammiai", "Responsible for the data connection and the event logs"),
            ("Process architect", "Keeps the Signavio models aligned with what the data shows")]
PM_PITFALLS = [
    ("Data first, not dashboards first", "A wrong case ID or missing timestamps makes every chart misleading – validate the event logs before publishing KPIs"),
    ("Data privacy", "Customer names and account data are pseudonymised or access-restricted (decision point in CDD-09 AI and Analytics)"),
    ("One question at a time", "Start from a business question such as 'why do 20 % of move-ins take more than 5 days?', not a tool tour"),
    ("Close the loop", "Findings pay off only when process owners own the follow-up – the monthly KPI review in phase 8"),
]
PM_TIMING = ("Design steps PM1–PM2 during PI 3 (test) so the event logs are ready at go-live; connect the data in hypercare; first dashboards about two months after go-live.")

# ================================================================== 4 workbook
hier = [(i["g"]["l1"], i["g"]["bpd"], i["g"]["title"], i["a"]["id"], i["a"]["name"], i["p"]["id"], i["p"]["name"], B.FIT.get(i["p"]["fit"], i["p"]["fit"]), i["p"]["dev"], i["p"]["legacy"],
         i["g"]["owner"], i["g"]["coowner"], f"PI {i['g']['wave']}", i["steps"], i["hum"], i["sys"], " | ".join(i["lanes"]), i["file"], i["path"].replace("\\", " / "), "Proposal" if i["p"].get("proposal") else "Draft") for i in INV]
xlsx(os.path.join(OUT, f"NNWW_Signavio_Process_Architecture_{VER}.xlsx"), [
    ("Hierarchy L1-L4", ["L1 value chain", "L2 BPD", "L2 title", "L3 area", "L3 name", "L4 process ID", "L4 process", "Fit to standard", "Developments", "Legacy reference",
                         "Process owner", "Co-owner", "Release", "Steps", "User tasks", "System tasks", "Lanes", "BPMN file", "Signavio folder", "Model status"], hier),
    ("Dictionary - Roles", ["Name", "Dictionary category", "Description", "Tasks in models"], [(r, "Organizational unit / role", ROLE_DESC.get(r, "NNWW role [describe]"), n) for r, n in roles.most_common()]),
    ("Dictionary - IT systems", ["Name", "Dictionary category", "Description", "Tasks in models"], [(s, "IT system", SYS_DESC.get(s, ""), n) for s, n in systems.most_common()]),
    ("Dictionary - SAP objects", ["Name", "Dictionary category", "Used in processes"], [(o, "SAP object / transaction", ", ".join(sorted(ps))) for o, ps in sorted(objects.items())]),
    ("Attributes", ["Attribute", "Applies to", "Type", "Values / source", "Purpose"], ATTRS),
    ("Conventions", ["Area", "Modeling convention"], CONV),
    ("Governance RACI", ["Activity", "Process owner", "Process architect", "Modeler", "Signavio admin", "Reviewer", "IT / Cloud ALM"], RACI),
    ("Implementation plan", ["Phase", "Step", "Activity", "Where in SAP Signavio", "Owner", "Timing", "Output", "Done"], [(*p, "[ ]") for p in PLAN]),
    ("KPIs", ["Process", "KPI", "Definition", "Data source"], KPIS),
    ("Process mining plan", ["Step", "Activity", "Detail", "When", "Done"], [(*x, "[ ]") for x in PM_STEPS]),
    ("Decisions", ["Decision", "Question for NNWW"], DECISIONS),
])

# ================================================================== 5 implementation guide (Word)
D = BrandedDoc("NNWW | SAP Signavio Implementation Guide", f"Nammiai | SAP Signavio Implementation Guide {VER}")
D.title("SAP Signavio Implementation Guide", "Process models for every NNWW business process and step-by-step rollout of SAP Signavio",
        f"Newport News Waterworks  |  {VER}  |  {DATE}  |  SAP Service Cloud V2 and AMI tracks")
D.h("Document control", 2)
D.table(["Version", "Date", "Change", "Author"], [("v1.0", "2 December 2026", "First issue for NNWW review", "Nammiai Solution Team"), ("v1.1", "11 December 2026", "SCv2 models regenerated from BPD drafts v0.2: development IDs D1–D9 / G10–G12 (Inventory v2.0), Configuration Guide v1.4 case types and decisions; AMI valve / leak-alert steps removed from SCv2 moves", "Nammiai Solution Team"), ("v1.2", "17 December 2026", "BPD Catalogue v2.0: BPD-03 split into BPD-03 Case Management and Complaints (2.1, 2.2, 2.4, 2.5) and the new BPD-09 Agent Desktop, Channels and Contact Center (1.1–1.7, 11.1, 11.2); models moved to the two BPD folders; proposals 1.8 SMS intake (SC-I07) and 1.9 contact count completeness (SC-I08) added as models with status Proposal (91 models)", "Nammiai Solution Team"), ("v1.3", "18 December 2026", "Address validation through SAP DQM; USPS removed", "Nammiai Solution Team"), (VER, DATE, "Models read from the current BPD documents (BPD-01 to BPD-10): 101 models with the new BPD-10 New Services and Development Requests; Avertra MiPortal replaces the SEW portal (client decision 18 December 2026); water-quality case process and NSI flow as in the BPDs; address validation through SAP DQM", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])
D.body("Sources: NNWW BPD drafts v0.1 (SCv2 BPD-01 to BPD-09, AMI-BPD-01 to AMI-BPD-05), CDD drafts v0.1, BPD catalogues, sprint and workshop plans. "
       "SAP Signavio menu names are given as orientation and marked [verify label] where they depend on the tenant release or edition; NNWW decisions are marked [confirm].")

D.h("1. Purpose and scope")
D.body(f"NNWW wants to document and govern its business processes in SAP Signavio. This guide delivers the starting content – {len(INV)} BPMN 2.0 process models, one for every "
       f"process in the {sum(1 for g in A if g['track'] == 'SCv2')} SCv2 and {sum(1 for g in A if g['track'] == 'AMI')} AMI business process documents (BPDs) – and a step-by-step plan to set up SAP Signavio, "
       "import and complete the models, run review and approval, publish them to the organisation and connect them to SAP Cloud ALM and process mining.")
D.bullet("Scope: all L4 processes of BPD-01 to BPD-09 (customer service on SAP Service Cloud V2 with S/4HANA Utilities) and AMI-BPD-01 to AMI-BPD-05 (Sentryx AMI with S/4HANA Utilities)", "In scope")
D.bullet("Models generated from the BPD process-step tables, so the swimlanes, steps and SAP objects match the signed documents", "Single source")
D.bullet("Generated models describe the main ('happy') path; decisions and exception paths are added in Signavio during the BPD workshops (step 4.4)", "Limitation")

D.h("2. SAP Signavio components for NNWW")
D.table(["Component", "What it does", "NNWW use", "Phase"], [
    ("SAP Signavio Process Manager", "Web modeler for BPMN 2.0, value chains, dictionary, attributes, revisions", "Model and maintain the 99 L4 processes (+ 2 proposals) and the L1–L3 landscape", "1"),
    ("SAP Signavio Collaboration Hub", "Read-only portal for published models with search and comments", "Every NNWW employee finds 'how we work' and comments on models", "1"),
    ("SAP Signavio Process Governance", "Workflows for review, approval and publication", "Process-owner approval aligned with BPD sign-off", "1"),
    ("SAP Signavio Process Intelligence", "Process mining on event logs from SAP and other systems", "Measure move-in, collections, meter-to-bill and AMI command KPIs", "2"),
    ("SAP Signavio Process Insights", "Performance indicators and improvement recommendations for SAP S/4HANA", "Benchmark S/4HANA FI-CA / utilities processes [verify content]", "2"),
    ("SAP Signavio Process Navigator", "SAP reference process content and best practices", "Reference models for fit-to-standard comparison [verify entitlement]", "1"),
], [1.7, 2.2, 2.4, 0.5])
D.body("Licence editions and bundles vary; step 1.1 confirms which components NNWW licenses before configuration starts [confirm].")

D.h("3. NNWW process architecture")
D.body("The architecture follows four levels so that the Collaboration Hub reads top-down from value chain to model:")
D.table(["Level", "Content", "Signavio diagram", "Count"], [
    ("L1", "Value chain: Customer Service and Engagement; Meter to Cash – Advanced Metering", "Value chain", "2"),
    ("L2", "Business process document (BPD)", "Value chain / folder", str(len(A))),
    ("L3", "Process area (e.g. CS-01 Manage customer master, A1 Device and endpoint lifecycle)", "BPMN process landscape", str(sum(len(g['areas']) for g in A))),
    ("L4", "Business process – one BPMN 2.0 model", "BPMN 2.0", str(len(INV))),
    ("L5", "Work instructions (optional, linked from tasks)", "Document link / sub-process", "—"),
], [0.6, 3.8, 1.6, 0.7])
D.figure(VC_PNG, "Figure 1 – NNWW process landscape (L1 / L2)", width=6.8)
D.table(["L2 BPD", "Title", "Owner", "L3 areas", "L4 models", "Steps"],
        [(g["bpd"], g["title"], g["owner"], len(g["areas"]), sum(len(a["procs"]) for a in g["areas"]), sum(len(p["steps"]) for a in g["areas"] for p in a["procs"])) for g in A],
        [1.0, 2.6, 1.4, 0.7, 0.8, 0.6])

D.h("4. How the models are built")
D.bullet("One pool 'Newport News Waterworks'; one lane per business role (CSR, back office, field technician …) and one lane per system for automated steps (SAP Service Cloud V2, SAP S/4HANA Utilities, SAP Integration Suite, Mueller Sentryx, Clevest, MiPortal, IVR)", "Pools and lanes")
D.bullet("Each BPD step becomes a task: user task for people, service task for systems, task for the customer; the step number (10, 20 …) is kept in the name", "Tasks")
D.bullet("The full step text, system, SAP object / transaction and notes are in the task documentation; the process description, fit to standard, developments, legacy objects, BPD and owner are in the diagram documentation", "Documentation")
D.bullet("BPMN 2.0 XML with diagram interchange (positions of every shape), so the models open laid out; colours follow the conventions (green = user task, blue = system task, grey = customer)", "Format")
D.figure(SAMPLE_PNG, "Figure 2 – Generated model for 4.1 Move-in (preview of the BPMN file)", width=6.9)
D.figure(SAMPLE2_PNG, f"Figure 3 – Generated model for {SAMPLE2['p']['id']} {SAMPLE2['p']['name']}", width=6.9)

import nnww_signavio_process_value as PV
D.h("5. Every process in detail")
D.body("This section explains each business process in plain language: what happens, why it matters to NNWW and what SAP Signavio gives the team that runs it. "
       "It starts with the benefit per NNWW team, then covers each BPD with its processes. The importance and benefit statements are drafts for review with each BPD owner [confirm].")
D.h("What SAP Signavio changes for each NNWW team", 2)
D.table(["Team", "What changes", "Example"], PV.TEAM_BENEFITS, [1.7, 2.8, 2.3], size=8)
for g in A:
    why, gives, kpis = PV.BPD_VALUE[g["bpd"]]
    D.h(f"{g['bpd']} {g['title']}", 2)
    D.body(f"Track {g['track']} · owner {g['owner']} · {sum(len(a['procs']) for a in g['areas'])} processes")
    D.bullet("; ".join(why), "Why it matters to NNWW:")
    D.bullet("; ".join(gives), "What SAP Signavio gives the team:")
    D.bullet("; ".join(kpis), "How we will measure it:")
    D.table(["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit"],
            [(f"{p['id']} {B.short(p['name'])}", *PV.PROC_VALUE[p["id"]]) for a in g["areas"] for p in a["procs"]], [1.5, 1.9, 1.7, 1.7], size=7.5)

D.h("6. Step-by-step implementation")
D.body("Eight phases. Phases 1 to 5 run in PI 0 so that the models are reviewed together with the BPDs and published at BPD sign-off (milestone M2); phase 6 runs during build and test; phase 7 starts in hypercare. "
       "Timings use the programme sprint calendar [confirm].")
for ph in dict.fromkeys(p[0] for p in PLAN):
    D.h(f"Phase {ph}", 2)
    D.table(["Step", "Activity", "Where in SAP Signavio", "Owner", "Timing"], [(p[1], p[2], p[3], p[4], p[5]) for p in PLAN if p[0] == ph], [0.45, 3.0, 1.6, 1.1, 0.8], size=7.5)
    for title, items in HOWTO.get(ph[0], []):
        D.h(title, 3)
        for t in items:
            D.bullet(t)

D.h("7. Modeling conventions")
D.table(["Area", "Convention"], CONV, [1.3, 5.5])
D.h("8. Attributes and dictionary")
D.table(["Attribute", "Applies to", "Type", "Values / source"], [a[:4] for a in ATTRS], [1.6, 0.8, 1.2, 3.2], size=7.5)
D.body(f"The dictionary starts with {len(roles)} roles, {len(systems)} IT systems and {len(objects)} SAP objects / transactions taken from the models (workbook sheets 'Dictionary').")
D.h("9. Governance and RACI")
D.table(["Activity", "Owner", "Architect", "Modeler", "Admin", "Reviewer", "IT / ALM"], RACI, [2.2, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7])
D.h("10. Integration and process mining")
D.bullet("The L4 process hierarchy and models are referenced in SAP Cloud ALM so requirements, user stories, tests and defects carry the NNWW process ID [verify integration scope for the tenant release]", "SAP Cloud ALM")
D.bullet("UAT scripts and E2E scenarios name the process ID; test results can be shown on the model", "Testing")
D.bullet("User tasks link to work instructions and training material; the Collaboration Hub becomes the entry point for 'how do I …'", "Training")
D.bullet("Event logs from S/4HANA (and SCv2 case data) feed SAP Signavio Process Intelligence; the KPIs below compare real flows with the modeled process", "Process Intelligence")
D.table(["Process", "KPI", "Definition", "Data source"], KPIS, [1.5, 1.4, 2.4, 1.5], size=7.5)
D.h("11. Process mining for NNWW")
D.h("What process mining is", 2)
for t in PM_INTRO:
    D.body(t)
D.table(["Element", "Meaning", "NNWW example"], PM_ELEMENTS, [1.2, 2.2, 3.4])
D.h("Benefits for NNWW", 2)
D.table(["Area", "What NNWW would see", "KPI"], PM_BENEFITS, [1.6, 3.4, 1.8], size=7.5)
for a, b in PM_GAINS:
    D.bullet(b, a)
D.h("How to implement it", 2)
D.h("Prerequisites", 3)
for t in PM_PREREQ:
    D.bullet(t)
D.h("Steps", 3)
D.table(["Step", "Activity", "Detail", "When"], PM_STEPS, [0.5, 1.5, 3.6, 1.2], size=7.5)
D.h("Roles", 3)
D.table(["Role", "Responsibility"], PM_ROLES, [1.8, 5.0])
D.h("Pitfalls to avoid", 3)
for a, b in PM_PITFALLS:
    D.bullet(b, a)
D.body(PM_TIMING, "Timing for NNWW:")
D.h("12. Decisions for NNWW")
D.table(["Decision", "Question"], DECISIONS, [1.4, 5.4])
D.h("Appendix – model inventory")
D.table(["ID", "Process", "BPD", "Steps", "Lanes", "File"], [(i["p"]["id"], i["p"]["name"], i["g"]["bpd"], i["steps"], len(i["lanes"]), os.path.basename(i["file"])) for i in INV],
        [0.5, 2.6, 0.9, 0.5, 0.5, 1.9], size=7)
GUIDE = os.path.join(OUT, f"NNWW_SAP_Signavio_Implementation_Guide_{VER}.docx")
try:
    D.save(GUIDE)
except PermissionError:
    print("SKIPPED (open in Word):", GUIDE)

# ================================================================== 6 overview deck
K = Deck("Newport News Waterworks · SAP Signavio · process models and implementation", eyebrow="NEWPORT NEWS WATERWORKS · SAP SIGNAVIO")
K.title_slide("SAP Signavio for NNWW", f"{len(INV)} process models and a step-by-step rollout", f"{DATE} · SCv2 and AMI tracks · v1.1 draft")
K.cards("Why SAP Signavio", [("One process truth", ["Every BPD process as a BPMN model", "Same steps, roles and SAP objects as the signed BPDs"]),
                              ("Governed change", ["Review and approval by process owners", "Only approved versions published"]),
                              ("Measured", ["Process mining on S/4HANA data after go-live", "KPIs per process"])], "Purpose")
K.table_slides("SAP Signavio components", ["Component", "NNWW use", "Phase"], [("Process Manager", "Model and maintain 99 L4 processes (+ 2 proposals) and the landscape", "1"),
              ("Collaboration Hub", "Publish 'how we work' to every employee; comments", "1"), ("Process Governance", "Review and approval workflow aligned with BPD sign-off", "1"),
              ("Process Navigator", "SAP reference content for fit-to-standard [verify]", "1"), ("Process Intelligence", "Process mining on S/4HANA / SCv2 data", "2"),
              ("Process Insights", "S/4HANA performance indicators [verify]", "2")], [2.4, 7.5, 0.8], eyebrow="Scope", size=13, row_h=0.55)
K.picture("NNWW process landscape (L1 / L2)", VC_PNG, "Architecture")
K.table_slides("Process models by BPD", ["BPD", "Title", "L3 areas", "L4 models", "Steps"],
               [(g["bpd"], g["title"], len(g["areas"]), sum(len(a["procs"]) for a in g["areas"]), sum(len(p["steps"]) for a in g["areas"] for p in a["procs"])) for g in A],
               [1.4, 6.2, 1, 1, 1], per=13, eyebrow="Architecture", size=11, row_h=0.36)
K.picture("Generated model – 4.1 Move-in", SAMPLE_PNG, "Models")
K.picture(f"Generated model – {SAMPLE2['p']['id']} {SAMPLE2['p']['name']}", SAMPLE2_PNG, "Models")
K.cards("How the models are built", [("Lanes", ["Business roles from the BPD step tables", "One lane per system for automated steps"]),
                                      ("Tasks", ["User task = person, service task = system", "Step number and SAP object kept"]),
                                      ("Next in Signavio", ["Add decisions and exception paths in BPD workshops", "Link dictionary and attributes"])], "Models")
import nnww_signavio_process_value as PV
K.table_slides("What SAP Signavio changes for each NNWW team", ["Team", "What changes", "Example"], PV.TEAM_BENEFITS, [2.8, 4.8, 3.6],
               eyebrow="Value for NNWW", size=11, row_h=0.58)
K.section("Every process in detail", f"{len(A)} BPDs · {len(PROCS)} processes · why each matters to NNWW and what SAP Signavio gives the team")
for g in A:
    why, gives, kpis = PV.BPD_VALUE[g["bpd"]]
    K.cards(f"{g['bpd']} {g['title']}", [("Why it matters to NNWW", why), ("What SAP Signavio gives the team", gives),
                                          ("How we will measure it", kpis + [f"Owner: {g['owner']}"])], f"{g['track']} · {g['bpd']}", size=16)
    K.table_slides(f"{g['bpd']} – processes", ["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit for the team"],
                   [(f"{p['id']} {B.short(p['name']) if hasattr(B, 'short') else p['name']}", *PV.PROC_VALUE[p["id"]]) for a in g["areas"] for p in a["procs"]],
                   [2.6, 3.4, 3.0, 3.1], per=6, eyebrow=f"{g['track']} · {g['bpd']}", size=10, row_h=0.72)
import nnww_signavio_topics as TP


def _when(d, r):
    ins = [f"{i[0]} {v}" if v[:1] in "<>[" else f"{i[0]} = {v.replace(',', ', ')}" for i, v in zip(d["inputs"], r[1:1 + len(d["inputs"])]) if v != "any"]
    return "; ".join(ins) or "Otherwise"


K.table_slides("Decision tables (DMN) from the CDDs", ["Decision", "Rules", "Processes", "Implemented in"],
               [(f"{d['id']} {d['name']}", len(d["rules"]), ", ".join(d["processes"]), d["implemented"]) for d in TP.DMN],
               [3.0, 0.8, 2.8, 4.2], per=7, eyebrow="Decisions", size=11, row_h=0.55)
for did in ("D03", "D01"):
    d = next(x for x in TP.DMN if x["id"] == did)
    K.table_slides(f"{d['id']} {d['name']} (hit policy {d['hit']})", ["#", "When", "Result"],
                   [(r[0], _when(d, r), " – ".join(r[1 + len(d["inputs"]):])) for r in TP.dmn_rows(d)], [0.5, 6.0, 4.2], per=9, eyebrow="Decisions", size=11, row_h=0.45)
K.table_slides("Customer journeys", ["Journey", "Persona", "Stages", "Processes linked"],
               [(f"{j[0]} {j[1]}", j[2], len(j[3]), len(list(dict.fromkeys(p for st in j[3] for p in st[3])))) for j in TP.JOURNEYS],
               [3.6, 4.4, 1.2, 1.6], eyebrow="Journeys", size=12, row_h=0.5)
for j in (TP.JOURNEYS[0], TP.JOURNEYS[3]):
    K.table_slides(f"{j[0]} {j[1]}", ["Stage", "Customer goal", "Processes", "Signal"], [(st[0], st[1], ", ".join(st[3]), st[5]) for st in j[3]],
                   [2.0, 3.6, 2.0, 3.1], eyebrow="Journeys", size=11, row_h=0.55)
phases = list(dict.fromkeys(p[0] for p in PLAN))
K.table_slides("Implementation roadmap", ["Phase", "Steps", "Timing", "Key output"],
               [(ph, len([p for p in PLAN if p[0] == ph]), (lambda t: "Ongoing after go-live" if "Ongoing" in t else (t[0] if len(t) == 1 else f"{t[0]} to {t[-1]}"))(list(dict.fromkeys(p[5] for p in PLAN if p[0] == ph))), [p for p in PLAN if p[0] == ph][-1][6]) for ph in phases],
               [2.4, 0.8, 4.2, 3.2], eyebrow="Plan", size=12, row_h=0.5)
for ph in phases:
    K.table_slides(f"Phase {ph}", ["Step", "Activity", "Where", "Owner", "Timing"], [(p[1], p[2], p[3], p[4], p[5]) for p in PLAN if p[0] == ph], [0.6, 5.2, 2.6, 1.6, 1.2],
                   per=6, eyebrow="Step by step", size=10, row_h=0.6)
K.table_slides("Governance – who does what", ["Activity", "Owner", "Architect", "Modeler", "Admin", "Reviewer", "IT / ALM"], RACI, [3.4, 1, 1, 1, 1, 1, 1], eyebrow="Governance", size=11, row_h=0.45)
K.cards("Process mining: what it is", [(a, [b, f"NNWW: {c}"]) for a, b, c in PM_ELEMENTS], "Process mining", size=18)
K.table_slides("Process mining: benefits for NNWW", ["Area", "What NNWW would see", "KPI"], PM_BENEFITS, [2.6, 5.4, 2.8], per=8, eyebrow="Process mining", size=11, row_h=0.55)
K.table_slides("Process mining: broader gains", ["Gain", "What it means for NNWW"], PM_GAINS, [2.4, 8.3], eyebrow="Process mining", size=13, row_h=0.6)
K.table_slides("Process mining: how to implement it", ["Step", "Activity", "Detail", "When"], PM_STEPS, [0.7, 2.4, 5.6, 2.0], per=8, eyebrow="Process mining", size=10, row_h=0.55)
K.cards("Process mining: roles, pitfalls and timing", [("Roles", [f"{a}: {b}" for a, b in PM_ROLES]), ("Pitfalls to avoid", [a for a, _ in PM_PITFALLS]),
                                                     ("Timing", [PM_TIMING])], "Process mining", size=15)
K.table_slides("KPIs for process mining", ["Process", "KPI", "Definition"], [k[:3] for k in KPIS], [2.4, 2.4, 5.5], per=12, eyebrow="Measure", size=11, row_h=0.4)
K.table_slides("Decisions for NNWW", ["Decision", "Question"], DECISIONS, [2, 8.5], eyebrow="Next steps", size=12, row_h=0.6)
DECK = os.path.join(OUT, f"NNWW_SAP_Signavio_Overview_{VER}.pptx")
K.save(DECK)

# ================================================================== 6b start-here checklist (exported from the shared Claude doc)
CL = BrandedDoc("NNWW | SAP Signavio Start-Here Checklist", f"Nammiai | SAP Signavio Start-Here Checklist {VER}")
CL.title("SAP Signavio Start-Here Checklist", "Client presentations, NNWW decisions and Signavio configuration in order", f"Newport News Waterworks  |  {VER}  |  {DATE}")
_rows = []
for ln in open(os.path.join(HERE, "data", "signavio_start_here_checklist.md"), encoding="utf-8").read().splitlines():
    if ln.startswith("|"):
        if not set(ln) <= set("|- "):
            _rows.append([c.strip() for c in ln.strip("|").split("|")])
        continue
    if _rows:
        CL.table(_rows[0], _rows[1:], [2.6, 4.2], size=8.5)
        _rows = []
    if not ln.strip() or ln.startswith("# "):
        continue
    if ln.startswith("## "):
        CL.h(ln[3:])
    elif ln.startswith("- [ ] "):
        m = re.match(r"- \[ \] \*\*(.+?)\*\*\s*(.*)", ln)
        CL.bullet(m.group(2), "☐ " + m.group(1)) if m else CL.bullet("☐ " + ln[6:])
    else:
        CL.body(ln)
if _rows:
    CL.table(_rows[0], _rows[1:], [2.6, 4.2], size=8.5)
try:
    CL.save(os.path.join(OUT, f"NNWW_Signavio_Start_Here_Checklist_{VER}.docx"))
except PermissionError:
    print("SKIPPED (open in Word): start-here checklist")

# ================================================================== 7 README and zip
readme = [f"# NNWW – SAP Signavio implementation package {VER}", "", f"Generated {DATE}. {len(INV)} BPMN 2.0 process models (SCv2 and AMI tracks) and the material to implement SAP Signavio.", "",
          "| Item | Content |", "|---|---|",
          f"| NNWW_Signavio_Start_Here_Checklist_{VER}.docx | Start here: client presentations, NNWW decisions and Signavio configuration steps in order |",
          "| 01 BPMN Models | One .bpmn file per L4 process, in folders L1 / L2 (BPD); import into SAP Signavio Process Manager (Explorer › Import › BPMN 2.0 XML) |",
          "| 02 Model Previews | Picture of every model, same layout as the BPMN file |",
          "| 03 DMN Decisions | Seven DMN 1.3 decision tables from the CDDs (field orders, deposits, remote-disconnection routing, case SLA and routing, service orders, read tolerances) |",
          "| NNWW_SAP_Signavio_BPM_Topic_Guide_v1.0.docx | Nine SAP Signavio topics explained, implemented step by step and applied to every NNWW process |",
          "| NNWW_Signavio_BPM_Topics_v1.0.xlsx | Topic implementation steps, process-by-topic matrix, DMN rules, customer journeys |",
          f"| NNWW_Signavio_Process_Architecture_{VER}.xlsx | Hierarchy L1–L4, dictionary (roles, systems, SAP objects), attributes, conventions, RACI, implementation plan, KPIs, decisions |",
          f"| NNWW_SAP_Signavio_Implementation_Guide_{VER}.docx | Step-by-step implementation guide |", f"| NNWW_SAP_Signavio_Overview_{VER}.pptx | Overview deck |", "",
          "Models describe the main path from the BPD step tables; decisions and exception paths are added in Signavio during the BPD workshops. Menu names marked [verify label] depend on the tenant release."]
open(os.path.join(OUT, "README.md"), "w", encoding="utf-8").write("\n".join(readme))
ZIP = os.path.join(os.path.dirname(OUT), "NNWW_Signavio_Package.zip")
with zipfile.ZipFile(ZIP, "w", zipfile.ZIP_DEFLATED) as z:
    for dp, _, fs in os.walk(OUT):
        for f in fs:
            if f.startswith("~$"):
                continue  # Office lock file of a document open in Word / PowerPoint
            if dp == OUT and not (f == "README.md" or re.fullmatch(r"NNWW_.+_v[0-9]+[.][0-9]+[.](docx|xlsx|pptx)", f)):
                continue  # only the package's own files (not exports saved in the folder)
            z.write(os.path.join(dp, f), os.path.join("NNWW Signavio Package", os.path.relpath(os.path.join(dp, f), OUT)))
n = sum(1 for _, _, fs in os.walk(OUT) for f in fs if not f.startswith("~$"))
print(OUT, n, "files;", ZIP, f"{os.path.getsize(ZIP) / 1e6:.1f} MB; deck", K.n, "slides")
