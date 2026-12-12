# -*- coding: utf-8 -*-
"""NNWW - SCv2 Configuration Design Documents (CDD v0.1) in the Nammiai CDD Template v1.0.

The content is recorded from the Configuration Guide generator (build_nnww_scv2_config_guide.py) at run
time – its sections, configuration steps and reference tables – so the CDDs always match the guide.
One CDD per configuration area (guide sections 2–10).

Usage: python build_nnww_scv2_cdd_drafts.py [CDD-08 …]   (no argument = all; issued versions are in VER)
"""
import os, re, sys, copy
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.table import Table
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_enrich as EN
import nnww_scv2_sysref as SR

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TEMPLATE = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Nammiai CDD Template v1.0.docx"
OUTDIR = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "CDD Drafts")
os.makedirs(OUTDIR, exist_ok=True)
DATE = "11 October 2026"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


# ---------------------------------------------------------------- record the configuration guide
class Recorder:
    def __init__(self, *a, **k):
        self.ev = []

    def title(self, *a, **k): pass
    def page_break(self): pass
    def save(self, *a): pass
    def figure(self, *a, **k): pass
    def h(self, text, level=1): self.ev.append(("h", text, level))
    def body(self, text, bold_lead=None): self.ev.append(("p", (bold_lead + " " if bold_lead else "") + text))
    def bullet(self, text, bold_lead=None): self.ev.append(("b", (bold_lead + " " if bold_lead else "") + text))
    def table(self, headers, rows, widths=None, size=None, **k): self.ev.append(("t", headers, [[str(c) for c in r] for r in rows]))


src = open(os.path.join(HERE, "build_nnww_scv2_config_guide.py"), encoding="utf-8").read()
src = src.replace("from nnww_docx_style import BrandedDoc", "")
ns = {"__file__": os.path.join(HERE, "build_nnww_scv2_config_guide.py"), "BrandedDoc": Recorder, "__name__": "cfg"}
exec(compile(src, "config_guide", "exec"), ns)
EV = ns["D"].ev
GUIDE_VER = "v1.3"
ONLY = sys.argv[1:]
VER = {"CDD-08": ("v0.2", "v1.4", "11 December 2026")}  # CDD id -> (version, Configuration Guide version, date); others stay v0.1
import nnww_scv2_alignment as AL
import nnww_scv2_integration as IN
IN_CDD08 = [  # integration details on the latest BPDs, from the shared integration module
    dict(title="Interfaces by BPD", purpose="Interfaces in the SCv2 scope with owner, delivery and the case types they touch.",
         values=[[f"{r[0]} {r[1]}", f"{r[2]}; {r[3]}; {r[4]}", f"{r[5]}; case types: {r[6]}"] for r in IN.REGISTER], path="NNWW SCv2 Integration Register v1.0", notes=""),
    dict(title="S/4HANA events to SCv2 (D4)", purpose="What each S/4HANA event creates in SCv2.",
         values=[[f"{e[0]} {e[1]}", e[3] + ("" if e[4] == "–" else f": {e[4]}, priority {e[5]}, {e[6]}"), e[7]] for e in IN.EVENTS], path="Integration Suite › Value Mapping ZCS_EVENT_ACTION", notes="Immediate is never set by an interface."),
    dict(title="Open integration decisions", purpose="Decisions needed before the build.", values=[[d[0], d[1], f"{d[2]}; {d[3]}"] for d in IN.DECISIONS], path="Integration Design v1.0, section 10", notes=""),
]

# split events into H1 sections
sections, cur = [], None
for e in EV:
    if e[0] == "h" and e[2] == 1:
        cur = {"title": e[1], "ev": []}
        sections.append(cur)
    elif cur is not None:
        cur["ev"].append(e)

CDDS = {  # guide section number -> (cdd id, title, impacted areas, team)
    "2": ("CDD-01", "Tenant Foundation, Organisation and Security", ["Customer Service (CS)", "Technical", "Basis"], "SCv2 platform"),
    "3": ("CDD-02", "Customer Model and Master Data", ["Customer Service (CS)"], "Customer & Moves team"),
    "4": ("CDD-03", "Agent Desktop, Channels, Notes and Knowledge", ["Customer Service (CS)", "Technical"], "Contact Center & Cases team"),
    "5": ("CDD-04", "Case Management", ["Customer Service (CS)"], "Contact Center & Cases team"),
    "6": ("CDD-05", "Extensibility", ["Customer Service (CS)", "Technical"], "SCv2 platform"),
    "7": ("CDD-06", "Utilities Add-On", ["Customer Service (CS)", "Billing (BI)", "Contract Account Receivables (FICA)", "Device Management (DM)", "Technical"], "Customer & Moves team"),
    "8": ("CDD-07", "Service Orders and Products", ["Customer Service (CS)", "Work Management (WM)", "Contract Account Receivables (FICA)"], "Field & Metering team"),
    "9": ("CDD-08", "Integration", ["Technical", "Basis"], "Integration team"),
    "10": ("CDD-09", "AI and Analytics", ["Customer Service (CS)", "Business Warehouse (BW)", "Technical"], "Contact Center & Cases team"),
}
SYSTEMS = {  # cdd -> transport rows
    "CDD-01": [("[Change project ID]", "SCv2 DEV", "[Owner]", "Tenant settings, org structure, roles (change project)")],
    "CDD-06": [("[Change project ID]", "SCv2 DEV", "[Owner]", "Utilities settings, communication configurations"), ("[S/4 transport]", "S/4 DEV [client]", "[Owner]", "SAP notes, ISU_C4C_PROXY service definitions, SOAMANAGER"), ("[CPI package]", "Integration Suite tenant 1", "[Owner]", "SCv2 Utilities iFlows")],
    "CDD-07": [("[Change project ID]", "SCv2 DEV", "[Owner]", "Service-order code lists, value mappings"), ("[S/4 transport]", "S/4 DEV [client]", "[Owner]", "S/4HANA Service – maintenance service configuration"), ("[CPI package]", "Integration Suite tenant 1", "[Owner]", "Service-order and product iFlows")],
    "CDD-08": [("[S/4 transport]", "S/4 DEV [client]", "[Owner]", "SOAMANAGER, DRF, OData activation"), ("[CPI package]", "Integration Suite tenant 1", "[Owner]", "Copied SAP packages, NNWW iFlows"), ("[Change project ID]", "SCv2 DEV", "[Owner]", "Communication systems and configurations")],
}
DEPS = {
    "CDD-01": ["Tenant provisioning (SCv2, Integration Suite, IAS)", "City directory federation"], "CDD-02": ["CDD-01"], "CDD-03": ["CDD-01, CDD-02", "Contact-centre vendor selection"],
    "CDD-04": ["CDD-01 to CDD-03"], "CDD-05": ["CDD-01; custom logic enabled by SAP ticket"], "CDD-06": ["CDD-01; S/4HANA 2025 (above the IS-UT 808 FPS1 minimum) + notes re-validated for 2025; CVI complete", "CDD-08 connectivity"],
    "CDD-07": ["CDD-06, CDD-08; S/4HANA Service licence and configuration"], "CDD-08": ["CDD-01; Cloud Connector; certificates"], "CDD-09": ["CDD-04; SAP AI Units activation; SAC single sign-on"],
}


def set_par_text(p, text, italic=False):
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)
    for r in p.runs:
        r.italic = italic


def set_cell(cell, text):
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    set_par_text(cell.paragraphs[0], str(text))


def loc(path):
    p = path.replace("Settings ›", "SCv2: User Menu → System Settings → All Settings →").replace("›", "→")
    return p


class Draft:
    def __init__(self):
        self.doc = Document(TEMPLATE)
        body = self.doc.element.body
        els = list(body.iterchildren())
        self.proto = {k: copy.deepcopy(els[i]) for k, i in dict(areas=38, confg=40, trans=43, change=48, code=56, normal=35, bullet=45, path=59).items()}
        for i in list(range(13, 31)) + list(range(34, len(els) - 1)):
            body.remove(els[i])
        self.body = body

    def _append(self, el):
        self.body.insert(len(self.body) - 1, el)
        return el

    def h(self, text, level):
        return self.doc.add_paragraph(text, style=f"Heading {level}")

    def p(self, text, key="normal", italic=False):
        el = self._append(copy.deepcopy(self.proto[key]))
        set_par_text(Paragraph(el, self.doc._body), text, italic)

    def table(self, key, rows, header=None):
        if key == "code" and header is None and rows and any(str(r[0]).strip().isdigit() for r in rows)                 and all(str(r[0]).strip().isdigit() or str(r[0]).strip() == "Ref" for r in rows):  # numbered steps: label them as steps, not codes
            rows = [(("Step " + str(r[0]).strip()) if str(r[0]).strip().isdigit() else "SAP reference", *r[1:]) for r in rows]
            header = ["Step", "Configuration value / action"]
        tbl = copy.deepcopy(self.proto[key])
        trs = tbl.findall(W + "tr")
        tmpl = trs[1] if len(trs) > 1 else trs[0]
        start = 0 if key in ("confg", "change") else 1
        for tr in trs[start:]:
            tbl.remove(tr)
        for _ in rows:
            tbl.append(copy.deepcopy(tmpl))
        t = Table(tbl, self.doc._body)
        if header:
            for c, v in zip(t.rows[0].cells, header):
                set_cell(c, v)
        for ri, r in enumerate(rows, start=start):
            for c, v in zip(t.rows[ri].cells, r):
                set_cell(c, v)
        self._append(tbl)
        self.doc.add_paragraph("")


def render_block(dr, b, detail=False):
    if detail:
        dr.h("Detailed Values (NNWW proposal)", 3)
    else:
        dr.h(b["title"], 2)
        if b.get("purpose"):
            dr.p(b["purpose"])
        dr.h("Configuration Value", 3)
    rows = EN.value_rows(b)
    if rows:
        dr.table("code", rows)
    if b.get("notes"):
        dr.p(b["notes"], italic=True)
    if not detail:
        dr.h("Configuration Location", 3)
        bp = b.get("path", "")
        dr.p((loc(bp) if bp.startswith("Settings") else bp.replace("›", "→")) + (f"  (Transaction: {b['transaction']})" if b.get("transaction") else ""), key="path")


# ---------------------------------------------------------------- training-tenant screenshots (nnww_capture_screens.py)
import json as _json
from docx.shared import Inches as _Inches
_SHOT_OK = {}


def shot_file(scid, it):
    """Card-verified screenshot of one System Settings entry, or None."""
    if scid not in _SHOT_OK:
        lp = os.path.join(OUTDIR, "Screenshots", scid, "_capture_log.json")
        _SHOT_OK[scid] = {r[0] for r in (_json.load(open(lp)) if os.path.exists(lp) else []) if r[2] == "ok"}
    f = os.path.join(OUTDIR, "Screenshots", scid, f"{scid}_{it['ID']}_{re.sub(r'[^A-Za-z0-9]+', '_', it['Setting']).strip('_')}.png")
    return f if it["ID"] in _SHOT_OK[scid] and os.path.exists(f) else None


_ALL = [(c, card, it) for c in [f"CDD-0{i}" for i in range(1, 10)] for card, its in SR.settings(c).items() for it in its]


def shot_for_path(cid, where):
    """Match a guide activity's 'Where' path to a captured System Settings screen."""
    segs = [re.sub(r"\(.*?\)", "", x).strip().lower() for x in re.split(r"›|>|→", where) if x.strip()]
    if not segs:
        return None
    best = None
    for c, card, it in _ALL:
        if it["Setting"].lower() == segs[-1]:
            score = (card.lower() in segs) * 2 + (c == cid)
            if best is None or score > best[0]:
                best = (score, c, it)
    if best:
        f = shot_file(best[1], best[2])
        return (f, best[2]) if f else None
    return None


def figure(dr, f, setting):
    from PIL import Image
    crop = os.path.join(os.path.dirname(f), "_cropped", os.path.splitext(os.path.basename(f))[0] + ".jpg")  # originals stay untouched; JPEG keeps the CDDs small
    if True:  # re-crop every build (crop box may change)
        os.makedirs(os.path.dirname(crop), exist_ok=True)
        im = Image.open(f)
        im.crop((44, 108, im.width - 28, im.height)).convert("RGB").save(crop, "JPEG", quality=82, optimize=True)  # drop the shell bar + tab strip (top 108 px) and the side gutters
    sec = dr.doc.sections[-1]
    pic = dr.doc.add_paragraph()
    pic.paragraph_format.keep_with_next = True  # caption stays on the picture's page
    pic.add_run().add_picture(crop, width=sec.page_width - sec.left_margin - sec.right_margin)  # full text width
    dr.p(f"Figure – {setting} configuration screen (SAP training tenant, illustrative data; not the client's values)", italic=True)


for sec in sections:
    num = sec["title"].split(".")[0]
    if num not in CDDS:
        continue
    cid, title, areas, team = CDDS[num]
    if ONLY and cid not in ONLY:
        continue
    cver, gver, cdate = VER.get(cid, ("v0.1", GUIDE_VER, DATE))
    if cid in VER:  # earlier SC development IDs -> current development list
        sec = dict(sec, ev=[tuple(AL.relabel(x) if isinstance(x, str) else ([[AL.relabel(c) for c in r] for r in x] if isinstance(x, list) and x and isinstance(x[0], list) else x) for x in e) for e in sec["ev"]])
    dr = Draft()
    doc = dr.doc
    cover = {"[Insert Client Name]": "Newport News Waterworks", "[Insert Project Description]": "SAP S/4HANA Utilities and SAP Service Cloud V2 Implementation",
             "[Insert Project Code Name (if applicable)]": "CRM 7.0 Replacement – RFP #26-2778-1108",
             "[BPML Process ID]  –  [Configuration Area]": f"{cid}  –  {title}", "[Functional Area, e.g. General]": "SAP Service Cloud V2"}
    for par in doc.paragraphs[:12]:
        for k, v in cover.items():
            if k in par.text:
                set_par_text(par, par.text.replace(k, v))
    fname = f"CDD {cid[-2:]} {title} {cver}"
    for r, v in zip(doc.tables[0].rows, [fname, DATE, cdate, "Nammiai Solution Team [author name]"]):
        set_cell(r.cells[1], v)
    for par in doc.sections[0].header.paragraphs:
        if "[Insert Document Title]" in par.text:
            set_par_text(par, par.text.replace("[Insert Document Title]", f"{cid} {title}"))
    doc.core_properties.title = f"CDD {cid} {title}"
    doc.core_properties.author = "Nammiai"

    subs = [e[1] for e in sec["ev"] if e[0] == "h" and e[2] == 2]
    n_steps = sum(len(e[2]) for e in sec["ev"] if e[0] == "t" and e[1][:2] == ["#", "Activity"])
    dr.h("Configuration Overview", 1)
    dr.p(f"This CDD documents the SAP Service Cloud V2 configuration for {title.lower()} at Newport News Waterworks (NNWW). It contains {n_steps} configuration activities from the NNWW SCv2 Configuration Guide {gver}, section {sec['title']}"
         + (f", covering: {'; '.join(s.split(' ', 1)[1] for s in subs)}." if subs else ".") + " NNWW values are proposals until confirmed in the BPD workshops."
         + f" It is aligned with the SAP Service Cloud V2 System Settings Configuration Workbook {SR.WB_VER} and Configuration Reference {SR.REF_VER}: every system setting and guide topic for this area is listed in the 'System Settings' sections at the end, adapted to the NNWW codes in this CDD.")
    ENR = EN.get(cid)
    for t in ENR.get("overview_additions", []):
        dr.p(t)
    used = set()
    shown = {}  # setting ID -> activity whose section already shows its screenshot
    dr.h("Impacted Functional Area(s)", 2)
    dr.p("The configuration covered in this document will impact the following area(s):")
    all_areas = ["Billing (BI)", "Customer Service (CS)", "Device Management (DM)", "Contract Account Receivables (FICA)", "Work Management (WM)", "Business Warehouse (BW)", "Technical", "Basis"]
    dr.table("areas", [(a, "X" if a in areas else "") for a in all_areas])
    dr.h("Configurator Details", 2)
    dr.table("confg", [("Date", "[MM/DD/YYYY]"), ("Name", "[Name of Configurator]"), ("Team", f"Nammiai – {team}")])
    dr.h("Impacted Transport(s)", 2)
    dr.p("SCv2 configuration moves between tenants with change projects; S/4 configuration with transports; Integration Suite content with Cloud TMS / package export – listed in deployment sequence.")
    dr.table("trans", SYSTEMS.get(cid, [("[Change project ID]", "SCv2 DEV", "[Owner]", f"{title} configuration")]))
    dr.p("Dependent configuration:")
    for d in DEPS[cid]:
        dr.p(d, key="bullet")
    dr.h("Change Log(s)", 2)
    dr.table("change", [("Change Date", "[MM/DD/YYYY]"), ("Change Made By", "[Name]"), ("Change Authorized", "[Name]"), ("Change Details", f"Initial configuration per CDD v0.1; {DATE}: aligned with SCv2 System Settings Configuration Workbook {SR.WB_VER} / Reference {SR.REF_VER}" + (f"; {cdate}: {cver} – integration scope, events, value mappings and flows on the latest BPD details (BPD drafts v0.2, Configuration Guide v1.4)" if cid in VER else ""))])

    # configuration details: one H1 per guide subsection (or the section itself)
    blocks, curb = [], {"title": sec["title"].split(" ", 1)[1], "ev": []}
    for e in sec["ev"]:
        if e[0] == "h" and e[2] == 2:
            if curb["ev"]:
                blocks.append(curb)
            curb = {"title": e[1].split(" ", 1)[1], "ev": []}
        else:
            curb["ev"].append(e)
    if curb["ev"]:
        blocks.append(curb)
    for b in blocks:
        dr.h(f"Configuration Details – {b['title']}", 1)
        dr.p(f"This section describes the SAP Service Cloud V2 configuration for {b['title'].lower()} at NNWW, as required for the processes in the BPDs.")
        for e in b["ev"]:
            if e[0] == "t" and e[1][:2] == ["#", "Activity"]:
                for r in e[2]:
                    _, act, where, setting, ref = r
                    dr.h(act[0].upper() + act[1:], 2)
                    dr.h("Configuration Value", 3)
                    parts = [s.strip() for s in setting.split(";") if s.strip()]
                    dr.table("code", [(f"Step {i + 1}", s[0].upper() + s[1:]) for i, s in enumerate(parts)] + [("SAP reference", ref)], header=["Step", "NNWW setting / action"])
                    dr.h("Configuration Location", 3)
                    dr.p(loc(where), key="path")
                    sf = shot_for_path(cid, where)
                    if sf and sf[1]["ID"] not in shown:
                        figure(dr, sf[0], sf[1]["Setting"])
                        shown[sf[1]["ID"]] = act
                    mb = EN.match_block(cid, act, used)
                    if mb:
                        render_block(dr, mb, detail=True)
            elif e[0] == "t":
                dr.h(f"Reference Values – {e[1][0]}", 2)
                dr.h("Configuration Value", 3)
                dr.table("code", [(r[0], " | ".join(f"{h}: {v}" for h, v in zip(e[1][1:], r[1:]) if v)) for r in e[2]], header=[e[1][0], "Values"])
            elif e[0] in ("p", "b"):
                dr.p(e[1], key="bullet" if e[0] == "b" else "normal")

    if cid == "CDD-08":
        dr.h("Configuration Details – Integration by BPD", 1)
        dr.p("Integration details from the latest BPD drafts (v0.2) and the development list D1–D9, G10–G12.")
        for b in IN_CDD08:
            render_block(dr, b)
    extra = [b for i, b in enumerate(ENR.get("blocks", [])) if i not in used]
    for area in dict.fromkeys(b.get("area", "SCv2") for b in extra):
        dr.h(f"Configuration Details – Detailed {area} Configuration", 1)
        dr.p(f"Additional {area} configuration for {title.lower()} at NNWW. Values are NNWW proposals; items marked [confirm] are decided in the BPD workshops.")
        for b in [b for b in extra if b.get("area", "SCv2") == area]:
            render_block(dr, b)
    # ------------------------------------------------ SCv2 System Settings workbook / reference
    cards = SR.settings(cid)
    for card, items in cards.items():
        dr.h(f"Configuration Details – System Settings: {card}", 1)
        dr.p(f"SAP Service Cloud V2 settings on the {card} card that NNWW configures for {title.lower()} (Configuration Workbook {SR.WB_VER}, sheet All Settings). "
             "The NNWW value of each setting is agreed in the BPD workshops and recorded in the workbook's Client Decision column.")
        for it in items:
            dr.h(f"{it['Setting']} ({it['ID']})", 2)
            if it.get("What It Controls"):
                dr.p(it["What It Controls"])
            dr.h("Configuration Value", 3)
            rows = [(f"Step {i + 1}", t) for i, t in enumerate(SR.steps(it.get("Configuration Required (Detailed Steps)", "")))]
            for lab, key in (("Key fields", "Key Fields / Values"), ("Prerequisites", "Prerequisites"), ("SAP limits", "SAP Limits & Rules"),
                             ("NNWW note", "Key Decisions / Utility Notes"), ("Relevance", "Utility Relevance"), ("Source", "Source")):
                if it.get(key) and it[key] != "-":
                    rows.append((lab, it[key]))
            dr.table("code", rows, header=["Step / item", "Configuration"])
            dr.h("Configuration Location", 3)
            dr.p(it.get("Navigation Path", "").replace("User Menu > Settings > All Settings", "SCv2: User Menu → System Settings → All Settings").replace(" > ", " → "), key="path")
            if it["ID"] in shown:
                dr.p(f"The configuration screen is shown under the activity '{shown[it['ID']]}' above.", italic=True)
            else:
                f = shot_file(cid, it)
                if f:
                    figure(dr, f, it["Setting"])
                    shown[it["ID"]] = it["Setting"]
    for sheet, groups in SR.sheets(cid):
        dr.h(f"Configuration Details – System Settings: {sheet}", 1)
        dr.p(f"Detailed configuration guidance from the Configuration Workbook {SR.WB_VER} (sheet {sheet}; same content as the matching chapter of the Configuration Reference {SR.REF_VER}), "
             "adapted to the NNWW codes in this CDD. Recommended values are the starting point for the BPD workshop decision.")
        if cid == "CDD-08":
            dr.p("AMI Ping, AMI Reconnect and AMI Ping History are delivered services that work only when the S/4HANA programme provides the AMI services. Do not activate them before decision IN-08 (BPD-06).", italic=True)
        for g, hdr, rows in groups:
            dr.h(g, 2)
            dr.table("code", rows, header=list(hdr))
    st_el = doc.settings.element
    if st_el.find(qn("w:updateFields")) is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        st_el.append(uf)
    path = os.path.join(OUTDIR, fname + ".docx")
    try:
        doc.save(path)
        import nnww_client_alias as CA  # client name -> "Utility Client" (name only)
        left = CA.alias_docx(path)
        print(path, n_steps, "activities", f"(client name left: {left})")
    except PermissionError:
        print("SKIPPED (file open in Word):", path)
