# -*- coding: utf-8 -*-
"""NNWW – SAP Signavio build kit: everything needed to create the six diagram types in the Signavio workspace
(Create menu: BPMN, QuickModel, Value Chain, Navigation Map, Organisation Chart, Journey Model).

Outputs (Solution Design\\Signavio\\04 Build Kit):
  NNWW_Signavio_Build_Guide_v1.0.docx        – click-by-click guide per diagram type, build order, naming, linking
  NNWW_Signavio_Build_Kit_v1.0.xlsx          – BPMN import list, value chains, navigation maps, org chart, journey models
  NNWW_Signavio_QuickModel_Sheets_v1.0.xlsx  – one QuickModel sheet per process (101), ready to paste
  figures\\ org chart, navigation map and journey sketches
Granularity: BPMN and QuickModel per process; 3 value chains; 3 navigation maps; 1 organisation chart; 6 journeys.
"""
import os, sys, re, datetime, collections, textwrap
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_signavio_bpmn as B
import nnww_signavio_topics as T
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

SIG = os.path.join(os.path.dirname(HERE), "Solution Design", "Signavio")
OUT = os.path.join(SIG, "04 Build Kit")
FIG = os.path.join(OUT, "figures")
os.makedirs(FIG, exist_ok=True)
VER, DATE = "v1.2", datetime.date.today().strftime("%d %B %Y")
A = T.A
FOLDER = {"SCv2": "01 Customer Service and Engagement", "AMI": "02 Meter to Cash – AMI"}
safe = lambda t, n=60: (lambda s: s[:s.rfind(" ", 0, n)] if len(s) > n else s)(re.sub(r'[\\/:*?"<>|]', "-", re.sub(r"\s*\(.*$", "", t)).strip()).rstrip(" ,;-–")

# ================================================================== 1 BPMN import list
BPMN_ROWS = []
for g in A:
    for a in g["areas"]:
        for p in a["procs"]:
            BPMN_ROWS.append((p["id"], p["name"], g["bpd"], f"{FOLDER[g['track']]} / {g['bpd']} {g['title']}",
                              f"01 BPMN Models / {('01 Customer Service and Engagement' if g['track'] == 'SCv2' else '02 Meter to Cash - Advanced Metering')} / {safe(g['bpd'] + ' ' + g['title'])} / {safe(p['id'] + ' ' + p['name'])}.bpmn",
                              f"{p['id']} {p['name']}", len(p["steps"]), "[ ]"))

# ================================================================== 2 QuickModel sheets (one per process)
QM_HEAD = ["#", "Activity", "Responsible (role / lane)", "IT system", "Input / SAP object", "Output", "Description"]


def qm_rows(p):
    rows = []
    for s in p["steps"]:
        ln, is_sys = B.lane_of(s)
        rows.append((s.get("no", ""), B.short(s.get("step", ""), 90), ln, B.SYSNAME.get(s.get("system", ""), s.get("system", "")), s.get("object", ""), "",
                     "; ".join(x for x in (s.get("step", ""), s.get("notes", "")) if x)))
    return rows


# ================================================================== 3 value chains
VC = []  # diagram, element type, name, parent, link target, owner / note
VC += [("VC-00 NNWW Process Landscape", "Value chain (chevron)", "Customer Service and Engagement", "—", "VC-01 Customer Service and Engagement", "Customer Service"),
       ("VC-00 NNWW Process Landscape", "Value chain (chevron)", "Meter to Cash – Advanced Metering (AMI)", "—", "VC-02 Meter to Cash – AMI", "Metering & AMI"),
       ("VC-00 NNWW Process Landscape", "Supporting process (box)", "Process governance and improvement", "—", "Implementation guide – governance (no diagram)", "Process architect")]
for vc, tr in (("VC-01 Customer Service and Engagement", "SCv2"), ("VC-02 Meter to Cash – AMI", "AMI")):
    for g in [g for g in A if g["track"] == tr]:
        VC.append((vc, "Value chain (chevron)", f"{g['bpd']} {g['title']}", "—", f"NAV-0{1 if tr == 'SCv2' else 2} group {g['bpd']}", g["owner"]))
        for a in g["areas"]:
            VC.append((vc, "Function (below chevron)", f"{a['id']} {a['name']}", f"{g['bpd']} {g['title']}", f"BPMN {a['procs'][0]['id']} {a['procs'][0]['name']}", g["owner"]))

# ================================================================== 4 navigation maps
NAV = []  # map, group, tile, link target type, link target
NAV += [("NAV-00 NNWW Process Home", "Process landscape", t, "Value chain", t) for t in ("VC-00 NNWW Process Landscape", "VC-01 Customer Service and Engagement", "VC-02 Meter to Cash – AMI")]
NAV += [("NAV-00 NNWW Process Home", "Track maps", t, "Navigation map", t) for t in ("NAV-01 Customer Service and Engagement", "NAV-02 Meter to Cash – AMI")]
NAV += [("NAV-00 NNWW Process Home", "Customer journeys", f"{j[0]} {j[1]}", "Journey model", f"JM-{j[0][1:]} {j[1]}") for j in T.JOURNEYS]
NAV += [("NAV-00 NNWW Process Home", "Organisation", "ORG-01 NNWW Organisation", "Organisation chart", "ORG-01 NNWW Organisation")]
NAV += [("NAV-00 NNWW Process Home", "Business decisions", f"{d['id']} {d['name']}", "DMN decision", f"{d['id']} {d['name']}") for d in T.DMN]
for nm, tr in (("NAV-01 Customer Service and Engagement", "SCv2"), ("NAV-02 Meter to Cash – AMI", "AMI")):
    for g in [g for g in A if g["track"] == tr]:
        for a in g["areas"]:
            for p in a["procs"]:
                NAV.append((nm, f"{g['bpd']} {g['title']}", f"{p['id']} {p['name']}", "BPMN", f"{p['id']} {p['name']}"))

# ================================================================== 5 organisation chart
ROLE_UNIT = {"CSR": "Customer Service", "Back office": "Customer Service", "Supervisor": "Customer Service", "Team lead": "Customer Service", "Knowledge author": "Customer Service",
             "Manager": "Customer Service", "Billing": "Billing", "Credit & Collections": "Credit & Collections", "Metering & AMI": "Metering & AMI", "Meter shop": "Metering & AMI",
             "Analyst": "Metering & AMI", "Field technician": "Field Services", "Dispatcher": "Field Services", "Water quality specialist": "Water Quality and Cross-Connection",
             "Cross-connection inspector": "Water Quality and Cross-Connection", "AMI operations": "NNWW IT", "NNWW IT": "NNWW IT", "IT support": "NNWW IT"}
role_use = collections.Counter()
role_procs = collections.defaultdict(set)
for pid, (g, a, p) in T.PROCS.items():
    for s in p["steps"]:
        ln, sy = B.lane_of(s)
        if not sy:
            role_use[ln] += 1
            role_procs[ln].add(pid)
UNITS = ["Customer Service", "Billing", "Credit & Collections", "Metering & AMI", "Field Services", "Water Quality and Cross-Connection", "Engineering", "NNWW IT"]
ORG = [("NNWW", "Organisational unit", "—", "Newport News Waterworks (department of the City of Newport News)", "—", "—")]
ORG += [(u, "Organisational unit", "NNWW", "BPD owner" + (" – " + ", ".join(g["bpd"] for g in A if u.split(" and ")[0] in g["owner"]) if any(u.split(" and ")[0] in g["owner"] for g in A) else ""), "—", "—") for u in UNITS]
for r, unit in ROLE_UNIT.items():
    ORG.append((r, "Role", unit, "[confirm unit]" if r in ("Manager", "Analyst", "AMI operations") else "", role_use.get(r, 0), len(role_procs.get(r, []))))
ORG.append(("Customer", "External participant (not in chart)", "—", "Customer lane in BPMN; persona in journeys", role_use.get("Customer", 0), len(role_procs.get("Customer", []))))

# ================================================================== 6 journey models
JM = []
for j in T.JOURNEYS:
    for i, st in enumerate(j[3], start=1):
        JM.append((f"JM-{j[0][1:]} {j[1]}", j[2], i, st[0], st[1], st[2], ", ".join(f"{p} {T.PROCS[p][2]['name'][:40]}" for p in st[3]), st[4], st[5]))


# ================================================================== figures
def org_png(path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    fig, ax = plt.subplots(figsize=(14, 6.6), dpi=120)
    ax.set_xlim(0, 14); ax.set_ylim(0, 6.6); ax.axis("off")
    def box(x, y, w, h, t, fc, ec, fs=8, bold=False):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.06", facecolor=fc, edgecolor=ec, lw=1))
        ax.text(x + w / 2, y + h / 2, t, ha="center", va="center", fontsize=fs, fontweight="bold" if bold else "normal", color="#1C1F1D")
    box(5.8, 5.7, 2.4, 0.6, "NNWW", "#0F5132", "#0F5132", 10, True); ax.texts[-1].set_color("white")
    n = len(UNITS); w = 13.4 / n
    for i, u in enumerate(UNITS):
        x = 0.3 + i * w
        ax.plot([7, x + (w - 0.15) / 2], [5.7, 4.95], color="#8AA89A", lw=0.8)
        box(x, 4.3, w - 0.15, 0.65, "\n".join(textwrap.wrap(u, 16)), "#E8F4EC", "#1B8A4C", 7.5, True)
        rs = [r for r, uu in ROLE_UNIT.items() if uu == u]
        for k, r in enumerate(rs):
            box(x + 0.08, 3.5 - k * 0.55, w - 0.31, 0.45, "\n".join(textwrap.wrap(r, 17)), "#FFFFFF", "#B7C9BD", 6.8)
    ax.text(0.3, 0.25, "Roles are the BPMN lanes in the 101 models; link lanes to these dictionary entries. Unit assignments marked [confirm] in the kit.", fontsize=8, color="#4A5550")
    fig.savefig(path, bbox_inches="tight", facecolor="white"); plt.close(fig)


def nav_png(path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    fig, ax = plt.subplots(figsize=(14, 7), dpi=120)
    ax.set_xlim(0, 14); ax.set_ylim(0, 7); ax.axis("off")
    ax.text(0.3, 6.6, "NAV-00 NNWW Process Home (navigation map sketch)", fontsize=12, fontweight="bold", color="#0F5132")
    groups = [("Process landscape", ["VC-00 Landscape", "VC-01 Customer Service", "VC-02 Meter to Cash – AMI"]), ("Track maps", ["NAV-01 Customer Service", "NAV-02 Meter to Cash – AMI"]),
              ("Customer journeys", [f"{j[0]} {j[1]}" for j in T.JOURNEYS]), ("Organisation", ["ORG-01 NNWW Organisation"]), ("Business decisions", [f"{d['id']} {d['name']}" for d in T.DMN])]
    xs = [0.3, 3.0, 5.7, 8.4, 11.1]
    for (gname, tiles), x in zip(groups, xs):
        ax.add_patch(FancyBboxPatch((x, 0.4), 2.55, 5.9, boxstyle="round,pad=0.02,rounding_size=0.08", facecolor="#EDF2EC", edgecolor="#B7C9BD"))
        ax.text(x + 0.12, 6.0, gname, fontsize=9.5, fontweight="bold", color="#0F5132")
        for k, t in enumerate(tiles):
            y = 5.3 - k * 0.68
            ax.add_patch(FancyBboxPatch((x + 0.12, y), 2.3, 0.55, boxstyle="round,pad=0.02,rounding_size=0.05", facecolor="#FFFFFF", edgecolor="#1B8A4C"))
            ax.text(x + 0.22, y + 0.27, "\n".join(textwrap.wrap(t, 28)[:2]), fontsize=7, va="center", color="#1C1F1D")
    fig.savefig(path, bbox_inches="tight", facecolor="white"); plt.close(fig)


def journey_png(path, j):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch, Polygon
    st = j[3]; n = len(st)
    fig, ax = plt.subplots(figsize=(14, 6.2), dpi=120)
    ax.set_xlim(0, 14); ax.set_ylim(0, 6.2); ax.axis("off")
    ax.text(0.2, 5.9, f"JM-{j[0][1:]} {j[1]} – {j[2]} (journey model sketch)", fontsize=12, fontweight="bold", color="#0F5132")
    lanes = [("Stage", None), ("Customer goal", 1), ("Touchpoints", 2), ("Processes", 3), ("Moment that matters", 4), ("Signal", 5)]
    w = (14 - 2.2) / n
    for li, (lab, idx) in enumerate(lanes):
        y = 5.1 - li * 0.95
        ax.text(0.2, y + 0.35, lab, fontsize=8, fontweight="bold", color="#0F5132", va="center")
        for k, s in enumerate(st):
            x = 2.2 + k * w
            if idx is None:
                pts = [(x, y), (x + w - 0.15, y), (x + w, y + 0.37), (x + w - 0.15, y + 0.74), (x, y + 0.74)] + ([(x + 0.15, y + 0.37)] if k else [])
                ax.add_patch(Polygon(pts, closed=True, facecolor="#0F5132", edgecolor="#0F5132"))
                ax.text(x + w / 2 + 0.05, y + 0.37, "\n".join(textwrap.wrap(s[0], 16)), ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
            else:
                val = ", ".join(s[idx]) if idx == 3 else s[idx]
                ax.add_patch(FancyBboxPatch((x + 0.05, y), w - 0.15, 0.78, boxstyle="round,pad=0.01,rounding_size=0.05",
                                            facecolor="#FFF2D6" if idx == 4 else "#FFFFFF", edgecolor="#B7C9BD"))
                ax.text(x + 0.12, y + 0.39, "\n".join(textwrap.wrap(val, 26)[:3]), fontsize=6.6, va="center", color="#1C1F1D")
    fig.savefig(path, bbox_inches="tight", facecolor="white"); plt.close(fig)


ORG_PNG, NAV_PNG, JM_PNG = os.path.join(FIG, "org_chart.png"), os.path.join(FIG, "navigation_map.png"), os.path.join(FIG, "journey_J1.png")
org_png(ORG_PNG); nav_png(NAV_PNG); journey_png(JM_PNG, T.JOURNEYS[0])

# ================================================================== workbooks
BUILD_ORDER = [
    ("1", "Organisation Chart", "ORG-01", "1", "Creates the organisational units and roles the BPMN lanes link to", "00 Process Landscape / Organisation"),
    ("2", "BPMN (import)", "101 models (99 + 2 proposals)", "101", "Imports the generated process models", "BPD folders"),
    ("3", "QuickModel", "per process as needed", "0–101", "Edits and new processes as a table; generates BPMN", "BPD folders"),
    ("4", "Value Chain", "VC-00, VC-01, VC-02", "3", "Top-down navigation L1 → BPD → process area", "00 Process Landscape"),
    ("5", "Journey Model", "JM-1 … JM-6", "6", "Customer view linked to the processes", "06 Customer Journeys"),
    ("6", "Navigation Map", "NAV-00, NAV-01, NAV-02", "3", "Landing pages for the Collaboration Hub", "00 Process Landscape"),
]
xlsx(os.path.join(OUT, f"NNWW_Signavio_Build_Kit_{VER}.xlsx"), [
    ("Build order", ["Order", "Diagram type", "Diagrams", "Count", "Why this order", "Folder"], BUILD_ORDER),
    ("1 BPMN import", ["Process ID", "Process", "BPD", "Signavio folder", "File in package", "Model name", "Steps", "Imported"], BPMN_ROWS),
    ("3 Value chains", ["Diagram", "Element type", "Name", "Parent chevron", "Link to", "Owner"], VC),
    ("4 Navigation maps", ["Map", "Group", "Tile", "Link type", "Link to"], NAV),
    ("5 Organisation chart", ["Name", "Type", "Parent", "Note", "Tasks in models", "Processes"], ORG),
    ("6 Journey models", ["Journey model", "Persona", "Stage #", "Stage", "Customer goal", "Touchpoints", "Linked processes (BPMN)", "Moment that matters (hypothesis)", "Signal"], JM),
])
# QuickModel workbook: index + one sheet per process
wb = openpyxl.Workbook(); ix = wb.active; ix.title = "Index"
hf, bf = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=9)
ix.append(["Sheet", "Process ID", "Process", "BPD", "Activities", "How to use"])
for c in ix[1]:
    c.font, c.fill = bf, hf
used = set()
for g in A:
    for a in g["areas"]:
        for p in a["procs"]:
            nm = re.sub(r"[\[\]:*?/\\]", "-", f"{p['id']} {p['name']}")[:31].strip()
            while nm in used:
                nm = nm[:29] + "_2"
            used.add(nm)
            ws = wb.create_sheet(nm)
            ws.append([f"{p['id']} {p['name']}  –  {g['bpd']} {g['title']}  –  copy rows 3 onward into QuickModel (columns as in the header)"])
            ws["A1"].font = Font(bold=True, name="Segoe UI", size=10, color="0F5132")
            ws.append(QM_HEAD)
            for c in ws[2]:
                c.font, c.fill = bf, hf
            for r in qm_rows(p):
                ws.append(list(r))
            for col, w in zip("ABCDEFG", [6, 50, 24, 22, 26, 20, 70]):
                ws.column_dimensions[col].width = w
            for row in ws.iter_rows(min_row=3):
                for c in row:
                    c.alignment = Alignment(wrap_text=True, vertical="top"); c.font = Font(name="Segoe UI", size=9)
            ws.freeze_panes = "A3"
            ix.append([nm, p["id"], p["name"], g["bpd"], len(p["steps"]), "Create › QuickModel; paste the activity rows; generate the BPMN diagram"])
            ix.cell(row=ix.max_row, column=1).hyperlink = f"#'{nm}'!A1"
for col, w in zip("ABCDEF", [32, 10, 50, 12, 10, 60]):
    ix.column_dimensions[col].width = w
wb.save(os.path.join(OUT, f"NNWW_Signavio_QuickModel_Sheets_{VER}.xlsx"))

STEPS = {  # click-by-click steps per diagram type – shared by the Word guide and the web page
    'org': ["Home › Create › Organisation Chart; name it 'ORG-01 NNWW Organisation'; save it in 00 Process Landscape [verify save dialog].",
          "Add the top unit 'NNWW', then the eight departments below it (sheet '5 Organisation chart', type Organisational unit).",
          "Add each role under its department (type Role). Confirm the units marked [confirm] with NNWW (Manager, Analyst, AMI operations).",
          "For every box choose 'create dictionary entry' or link to the existing entry if the dictionary was already loaded, so there is one entry per role [verify label].",
          "Add the process owner attribute to each department that owns a BPD; save and start the approval workflow."],
    'bpmn_import': ["Open the Explorer (folder icon in the left bar) and open the BPD folder, e.g. 01 Customer Service and Engagement / BPD-02.",
          "Choose Import › BPMN 2.0 XML and select the .bpmn files for that BPD from '01 BPMN Models' [verify menu].",
          "Open each model and check pool, lanes, tasks and flows against the picture in '02 Model Previews'.",
          "Link each lane to its ORG-01 role (lane attributes › dictionary link) and each system lane to its IT system entry.",
          "Save with the comment 'Imported from NNWW BPD v0.1' and tick the row in sheet '1 BPMN import'."],
    'bpmn_create': ["Home › Create › BPMN; name the model with the process ID and name; save in the BPD folder.",
          "Draw one pool 'Newport News Waterworks', add a lane per role (link to ORG-01 entries) and per system.",
          "Add start event, tasks (verb + object), gateways and end events following the modeling conventions; link business rule tasks to DMN decisions.",
          "Fill the attributes (process ID, BPD, owner, fit to standard) and run the convention check before requesting approval."],
    'quickmodel': ["Home › Create › QuickModel; name it with the process ID and name; save in the BPD folder.",
          "Open the process sheet in the QuickModel workbook and copy rows 3 onward (columns B to G).",
          "Paste into the QuickModel table; check that each column landed in the right field [verify paste support].",
          "Generate the diagram; QuickModel creates the BPMN with lanes per responsible role.",
          "Open the generated BPMN, add gateways and exception paths, link lanes to ORG-01, then save."],
    'value_chain': ["Home › Create › Value Chain; create VC-00 NNWW Process Landscape with the two chevrons and the supporting box (sheet '3 Value chains').",
          "Create VC-01 with the nine BPD chevrons in order BPD-01 to BPD-09 and the process areas as functions below each chevron; VC-02 the same for the five AMI BPDs.",
          "Link each chevron: in VC-00 to VC-01 / VC-02; in VC-01 / VC-02 to the BPD group on the track navigation map or to the first BPMN model of the BPD [verify link types].",
          "Link each function to the first BPMN model of its process area; add the owner attribute; save and approve."],
    'journey': ["Home › Create › Journey Model; name it 'JM-1 Start water service'; save in 06 Customer Journeys.",
          "Set the persona (sheet '6 Journey models') and add the stages in order.",
          "For each stage add the customer goal and touchpoints, the moment that matters (as a hypothesis to validate) and the signal.",
          "Link each stage to the BPMN models in 'Linked processes' [verify link option].",
          "Repeat for JM-2 to JM-6; review with Customer Service before approval."],
    'nav': ["Home › Create › Navigation Map; create NAV-00 NNWW Process Home with the groups and tiles in sheet '4 Navigation maps'.",
          "Create NAV-01 Customer Service and Engagement (9 BPD groups, 59 process tiles + 2 proposal tiles) and NAV-02 Meter to Cash – AMI (5 groups, 30 tiles).",
          "Link each tile to its target diagram (value chain, navigation map, journey, organisation chart, DMN decision or BPMN model) [verify link types].",
          "Set NAV-00 as the Collaboration Hub entry page [verify setting]; publish all three after approval."],
    'checks': ["Every BPMN lane links to an ORG-01 role or an IT system entry",
          "Every value chain function, journey stage and navigation tile opens a diagram",
          "Convention check passes on every model; attributes filled",
          "Approval workflow completed; then publish to the Collaboration Hub with NAV-00 as the entry page"],
}

# ================================================================== build guide (Word)
D = BrandedDoc("NNWW | SAP Signavio Build Guide", f"Nammiai | SAP Signavio Build Guide {VER}")
D.title("SAP Signavio Build Guide", "Creating the NNWW diagrams in the Signavio workspace: BPMN, QuickModel, Value Chain, Navigation Map, Organisation Chart and Journey Model",
        f"Newport News Waterworks  |  {VER}  |  {DATE}  |  workspace SVGBS")
D.h("Document control", 2)
D.table(["Version", "Date", "Change", "Author"], [("v1.0", "2 December 2026", "First issue", "Nammiai Solution Team"), ("v1.1", "17 December 2026", "BPD Catalogue v2.0: BPD-03 split into BPD-03 Case Management and Complaints and the new BPD-09 Agent Desktop, Channels and Contact Center; models and folders as in the Signavio package v1.2; QuickModel sheets for proposals 1.8 and 1.9", "Nammiai Solution Team"), (VER, DATE, "Models read from the current BPD documents (BPD-01 to BPD-10): 101 models with the new BPD-10 New Services and Development Requests; Avertra MiPortal replaces the SEW portal (client decision 18 December 2026); water-quality case process and NSI flow as in the BPDs; address validation through SAP DQM", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])
D.body("Every diagram in this guide is created from the Create menu on the SAP Signavio home page (Create › BPMN, QuickModel, Value Chain, Navigation Map, Organisation Chart, "
       "Journey Model). Labels can differ slightly by release; where a step depends on the release it is marked [verify]. Content comes from the build kit workbooks in this folder.")
D.h("1. What to build and in which order")
D.table(["Order", "Diagram type", "Diagrams", "Count", "Why this order", "Folder"], BUILD_ORDER, [0.5, 1.2, 1.4, 0.5, 2.2, 1.4], size=7.5)
D.bullet("Organisation chart first, so the roles exist as dictionary entries before the BPMN lanes are linked to them")
D.bullet("BPMN import next, so value chains, navigation maps and journeys have models to link to")
D.bullet("Navigation maps last, because their tiles link to everything else")
D.h("Naming and folders", 2)
D.table(["Diagram type", "Name pattern", "Example", "Folder"], [
    ("BPMN", "<process ID> <process name>", "4.1 Move-in (security deposit, rate category, new contract account)", "BPD folder"),
    ("Value Chain", "VC-0n <name>", "VC-01 Customer Service and Engagement", "00 Process Landscape"),
    ("Navigation Map", "NAV-0n <name>", "NAV-00 NNWW Process Home", "00 Process Landscape"),
    ("Organisation Chart", "ORG-01 <name>", "ORG-01 NNWW Organisation", "00 Process Landscape"),
    ("Journey Model", "JM-n <journey>", "JM-1 Start water service", "06 Customer Journeys"),
    ("QuickModel", "same as BPMN", "4.1 Move-in …", "BPD folder")], [1.2, 1.6, 2.5, 1.5], size=7.5)

D.h("2. Organisation Chart (ORG-01)")
D.body("One NNWW organisation chart with the departments that own the BPDs and the roles that appear as lanes in the process models. Each box becomes a dictionary entry "
       "(organisational unit or role) that BPMN lanes link to, so the Collaboration Hub shows who does what across all processes.")
D.figure(ORG_PNG, "Figure 1 – ORG-01 NNWW Organisation (sketch)", width=6.8)
D.h("Steps", 2)
for t in STEPS['org']:
    D.bullet(t)
D.table(["Role", "Department", "Tasks in models", "Processes"], [(o[0], o[2], o[4], o[5]) for o in ORG if o[1] == "Role"], [2.0, 2.4, 1.2, 1.2], size=7.5)

D.h("3. BPMN (91 models)")
D.body("The 91 generated models (89 processes and the proposals 1.8 and 1.9) are imported, not redrawn. Use Create › BPMN only for new processes or when a model is rebuilt from scratch.")
D.h("Import steps", 2)
for t in STEPS['bpmn_import']:
    D.bullet(t)
D.h("Create › BPMN (new process)", 2)
for t in STEPS['bpmn_create']:
    D.bullet(t)

D.h("4. QuickModel")
D.body("QuickModel builds a BPMN diagram from a table of activities, roles, systems, inputs and outputs. NNWW uses it for quick edits by key users and for new processes. "
       "The workbook 'NNWW_Signavio_QuickModel_Sheets' holds one ready sheet per process with exactly these columns.")
D.table(["Column", "Content in the sheet", "QuickModel field [verify]"], [
    ("Activity", "Short step name (verb + object)", "Activity"), ("Responsible", "Role or system lane", "Role / responsible"), ("IT system", "SAP Service Cloud V2, SAP S/4HANA Utilities …", "IT system"),
    ("Input / SAP object", "Transaction, app, object or iFlow", "Input"), ("Output", "Left empty – fill in the workshop", "Output"), ("Description", "Full step text and notes", "Description")], [1.4, 3.0, 2.2], size=7.5)
D.h("Steps", 2)
for t in STEPS['quickmodel']:
    D.bullet(t)

D.h("5. Value Chain (3 diagrams)")
D.body("Value chains give the top-down view: VC-00 shows the two NNWW value chains; VC-01 and VC-02 show the BPDs as chevrons with their process areas as functions below.")
D.table(["Diagram", "Element", "Name", "Link to"], [(v[0], v[1], v[2], v[4]) for v in VC if v[1] != "Function (below chevron)"], [1.8, 1.3, 2.3, 1.6], size=7)
D.h("Steps", 2)
for t in STEPS['value_chain']:
    D.bullet(t)

D.h("6. Journey Model (6 journeys)")
D.body("Journey models show each customer journey as stages with the customer goal, touchpoints, moments that matter and the NNWW processes behind each stage.")
D.figure(JM_PNG, "Figure 2 – JM-1 Start water service (sketch)", width=6.9)
D.h("Steps", 2)
for t in STEPS['journey']:
    D.bullet(t)
D.table(["Journey model", "Persona", "Stages", "Processes linked"], [(f"JM-{j[0][1:]} {j[1]}", j[2], len(j[3]), len({p for s in j[3] for p in s[3]})) for j in T.JOURNEYS], [2.4, 2.4, 0.8, 1.2], size=7.5)

D.h("7. Navigation Map (3 maps)")
D.body("Navigation maps are the landing pages in the Collaboration Hub. NAV-00 is the NNWW home; NAV-01 and NAV-02 list every process of each track grouped by BPD.")
D.figure(NAV_PNG, "Figure 3 – NAV-00 NNWW Process Home (sketch)", width=6.9)
D.h("Steps", 2)
for t in STEPS['nav']:
    D.bullet(t)
D.table(["Map", "Groups", "Tiles"], [(m, len({n[1] for n in NAV if n[0] == m}), sum(1 for n in NAV if n[0] == m)) for m in dict.fromkeys(n[0] for n in NAV)], [3.2, 1.2, 1.2])

D.h("8. Checks before publishing")
for t in STEPS['checks']:
    D.bullet(t)

# ------------------------------------------------------------------ 9 every process in detail (shared with the web page)
import nnww_signavio_process_value as PV
def builds(g, a, p):
    """Diagrams that carry or link to this process in the workspace."""
    vc, nav = ("VC-01", "NAV-01") if g["track"] == "SCv2" else ("VC-02", "NAV-02")
    dmn = [d["id"] for d in T.DMN if p["id"] in d["processes"]]
    jm = [f"JM-{j[0][1:]}" for j in T.JOURNEYS if any(p["id"] in st[3] for st in j[3])]
    return "; ".join(x for x in ("BPMN + QuickModel", f"{vc} function {a['id']}", f"{nav} tile", ("Journey " + ", ".join(jm)) if jm else "",
                                 ("DMN " + ", ".join(dmn)) if dmn else "", "ORG-01 lanes") if x)
PD_HEAD = ["Process", "What happens", "Why it matters to NNWW", "SAP Signavio benefit", "Diagrams in the workspace"]
PD_INTRO = ("Each NNWW business process in plain language: what happens, why it matters to NNWW, what SAP Signavio gives the team, and the diagrams in the workspace "
            "that carry or link to it – so the build team knows why each model matters while building it. The importance and benefit statements are drafts for review with each BPD owner [confirm].")
PD = [(g, [(f"{p['id']} {B.short(p['name'])}", *PV.PROC_VALUE[p["id"]], builds(g, a, p)) for a in g["areas"] for p in a["procs"]]) for g in A]
D.h("9. Every process in detail")
D.body(PD_INTRO)
D.h("What SAP Signavio changes for each NNWW team", 2)
D.table(["Team", "What changes", "Example"], PV.TEAM_BENEFITS, [1.7, 2.8, 2.3], size=8)
for g, rows in PD:
    why, gives, kpis = PV.BPD_VALUE[g["bpd"]]
    D.h(f"{g['bpd']} {g['title']}", 2)
    D.body(f"Track {g['track']} · owner {g['owner']} · {len(rows)} processes")
    D.bullet("; ".join(why), "Why it matters to NNWW:")
    D.bullet("; ".join(gives), "What SAP Signavio gives the team:")
    D.bullet("; ".join(kpis), "How we will measure it:")
    D.table(PD_HEAD, rows, [1.3, 1.4, 1.3, 1.3, 1.5], size=7)
GUIDE = os.path.join(OUT, f"NNWW_Signavio_Build_Guide_{VER}.docx")
try:
    D.save(GUIDE)
except PermissionError:
    print("SKIPPED (open in Word):", GUIDE)
print(OUT, f"BPMN {len(BPMN_ROWS)}, value-chain elements {len(VC)}, navigation tiles {len(NAV)}, org entries {len(ORG)}, journey stages {len(JM)}")
