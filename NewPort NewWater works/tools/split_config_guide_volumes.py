# -*- coding: utf-8 -*-
"""
Split the Utility Client SCv2 Configuration Guide (one 419-page file) into volumes by configuration area.

Input : Latest Docs/Utility_Client_SCv2_Configuration_Guide_v2.1.docx (not changed; frozen after the split)
Output: Latest Docs/Configuration Guide Volumes/Utility_Client_SCv2_CG-nn_<area>_v1.0.docx (CG-00 … CG-09)

Rules
- Section numbers stay as in v2.1, so references such as 'Configuration Guide 4.7' in BPDs still work.
- Each functional chapter travels with its part of section 13 (System Settings Reference); CG-09 also takes chapter 14.
- CG-00 holds the landscape (1), go-live checklist (11), SAP documentation gaps (12), the 13 intro and 13.0, and the new
  section 0: volume list, BPD-to-volume map, section index, maintenance rules and the change history before the split.
- Body content is copied element by element (paragraphs, tables, figures). The only text changes are the
  cross-reference fixes in XREFS (a volume code added where a reference now points into another volume, and the
  chapter-14 references that used the numbering of the former AI repository).
"""
import copy, os, re
import docx
from docx.oxml.ns import qn

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LD = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC = os.path.join(LD, "Utility_Client_SCv2_Configuration_Guide_v2.1.docx")
OUTDIR = os.path.join(LD, "Configuration Guide Volumes")
VER, DATE, SRCVER = "v1.0", "20 December 2026", "v2.1"
XS = "{http://www.w3.org/XML/1998/namespace}space"


def text(e):
    return "".join(x.text or "" for x in e.iter(qn("w:t")))


def style(e):
    s = e.find(".//" + qn("w:pStyle"))
    return s.get(qn("w:val")) if s is not None else ""


src = docx.Document(SRC)
ELS = list(src.element.body.iterchildren())
assert ELS[-1].tag == qn("w:sectPr")
ELS = ELS[:-1]
END = len(ELS)

H = [(i, int(style(e)[-1]), text(e).strip()) for i, e in enumerate(ELS) if style(e) in ("Heading1", "Heading2", "Heading3")]


def at(prefix, lvl=1):
    hits = [i for i, l, t in H if l == lvl and t.startswith(prefix)]
    assert len(hits) == 1, (prefix, hits)
    return hits[0]


ch = {n: at(f"{n}. ") for n in range(1, 15)}
s13 = {n: at(f"13.{n} ", 2) for n in range(0, 10)}
FRONT = (0, ch[1])
def rng(a, b): return list(range(a, b))

#        code    file slug                                   title                                          body                               sections        design
VOLS = [
    ("CG-00", "Index_Landscape_and_Go-Live", "Index, Landscape and Go-Live",
     rng(ch[1], ch[2]) + rng(ch[11], ch[13]) + rng(ch[13], s13[1]), "1, 11, 12, 13 (intro), 13.0", None),
    ("CG-01", "Tenant_Foundation", "Tenant Foundation", rng(ch[2], ch[3]) + ["H13"] + rng(s13[1], s13[2]), "2, 13.1", "CDD-01"),
    ("CG-02", "Customer_Model_and_Master_Data", "Customer Model and Master Data", rng(ch[3], ch[4]) + ["H13"] + rng(s13[2], s13[3]), "3, 13.2", "CDD-02"),
    ("CG-03", "Agent_Desktop_Channels_Notes_and_Knowledge", "Agent Desktop, Channels, Notes and Knowledge",
     rng(ch[4], ch[5]) + ["H13"] + rng(s13[3], s13[4]), "4, 13.3", "CDD-03"),
    ("CG-04", "Case_Management", "Case Management", rng(ch[5], ch[6]) + ["H13"] + rng(s13[4], s13[5]), "5, 13.4", "CDD-04"),
    ("CG-05", "Extensibility", "Extensibility", rng(ch[6], ch[7]) + ["H13"] + rng(s13[5], s13[6]), "6, 13.5", "CDD-05"),
    ("CG-06", "Utilities_Add-On", "Utilities Add-On", rng(ch[7], ch[8]) + ["H13"] + rng(s13[6], s13[7]), "7, 13.6", "CDD-06"),
    ("CG-07", "Service_Orders_and_Products", "Service Orders and Products", rng(ch[8], ch[9]) + ["H13"] + rng(s13[7], s13[8]), "8, 13.7", "CDD-07"),
    ("CG-08", "Integration", "Integration", rng(ch[9], ch[10]) + ["H13"] + rng(s13[8], s13[9]), "9, 13.8", "CDD-08"),
    ("CG-09", "AI_and_Analytics", "AI and Analytics", rng(ch[10], ch[11]) + ["H13"] + rng(s13[9], ch[14]) + rng(ch[14], END),
     "10, 13.9, 14", "CDD-09"),
]
used = sorted(i for v in VOLS for i in v[3] if i != "H13")
assert used == list(range(ch[1], END)), "coverage"


def vol_of(i):
    for v in VOLS:
        if i in v[3]:
            return v[0]


def fname(v): return f"Utility_Client_SCv2_{v[0]}_{v[1]}_{VER}.docx"


# ------------------------------------------------------------------ cross-reference fixes
# (old, new, exact-paragraph?, scope "all" | "ch14", expected hits)
XREFS = [
    ("Chapter 10 AI", "Chapter 10 AI (CG-09)", True, "all", 1),
    ("Chapter 10", "Chapter 10 (CG-09)", True, "all", 1),
    ("(chapter 8; migration object M06", "(chapter 8, CG-07; migration object M06", False, "all", 1),
    ("5.0.0AH, chapter 8", "5.0.0AH, chapter 8 (CG-07)", True, "all", 1),
    ("not in the chapter 7 integration list", "not in the chapter 7 (CG-06) integration list", False, "all", 1),
    ("(chapter 7 above)", "(chapter 7, CG-06)", False, "all", 1),
    ("service order set-up in chapter 8", "service order set-up in chapter 8 (CG-07)", False, "all", 1),
    ("utilities configurations (table above)", "utilities configurations (listed in 13.6, CG-06)", False, "all", 1),
    ("as order items (chapter 8).", "as order items (chapter 8, CG-07).", False, "all", 1),
    ("S/4 Service scenario in chapter 8 is confirmed", "S/4 Service scenario in chapter 8 (CG-07) is confirmed", False, "all", 1),
    ("grouped by the configuration areas of chapters 2–10 and",
     "grouped by the configuration areas of chapters 2–10 (sections 13.1 to 13.9, in volumes CG-01 to CG-09) and", False, "all", 1),
    # chapter 14 – numbering of the former AI repository → chapter 14 numbers
    ("(section 4.4)", "(section 14.3.4)", False, "ch14", None),
    ("with section 4.4", "with section 14.3.4", False, "ch14", 1),
    ("(section 6)", "(section 14.5)", False, "ch14", None),
    ("section 6 active", "section 14.5 active", False, "ch14", 1),
    ("capability of section 6", "capability of section 14.5", False, "ch14", 1),
    ("(section 5)", "(section 14.4)", False, "ch14", None),
    ("(section 4.3)", "(section 14.3.3)", False, "ch14", None),
    ("(section 4.2)", "(section 14.3.2)", False, "ch14", None),
    ("(section 3.4)", "(section 14.2.3)", False, "ch14", None),
    ("(section 8)", "(AI repository section 8)", False, "ch14", None),
    ("(section 8 and Appendix)", "(AI repository section 8 and appendix)", False, "ch14", None),
    ("(section 3.11)", "(AI repository section 3.11)", False, "ch14", None),
]
# 'Configure in this order' table: section column was one chapter off in v2.1; give the real section and volume
ORDER_FIX = {"2–3": "2 (CG-01)", "4": "3 (CG-02)", "10": "9 (CG-08)", "8": "7 (CG-06)", "10.8": "9.5 (CG-08)",
             "5": "4 (CG-03)", "6": "5 (CG-04)", "9": "8 (CG-07)", "7, 11": "6, 10 (CG-05, CG-09)", "12": "11 (CG-00)"}


def replace_in(el, old, new, exact):
    """span-aware replacement over the w:t nodes of each paragraph; returns hits"""
    hits = 0
    for p in el.iter(qn("w:p")):
        start = 0                                   # search after the last replacement (new may contain old)
        while True:
            nodes = list(p.iter(qn("w:t")))
            full = "".join(n.text or "" for n in nodes)
            if exact:
                if full != old:
                    break
                k = 0
            else:
                k = full.find(old, start)
                if k < 0:
                    break
            pos, spans = 0, []
            for n in nodes:
                ln = len(n.text or "")
                spans.append((pos, pos + ln)); pos += ln
            a, b = k, k + len(old)
            i = next(x for x, (s, e) in enumerate(spans) if s <= a < e)
            j = next(x for x, (s, e) in enumerate(spans) if s < b <= e)
            ti, tj = nodes[i].text, nodes[j].text
            if i == j:
                nodes[i].text = ti[:a - spans[i][0]] + new + ti[b - spans[i][0]:]
            else:
                nodes[i].text = ti[:a - spans[i][0]] + new
                for x in range(i + 1, j):
                    nodes[x].text = ""
                nodes[j].text = tj[b - spans[j][0]:]
            nodes[i].set(XS, "preserve")
            start = a + len(new)
            hits += 1
            if exact:
                break
    return hits


# ------------------------------------------------------------------ element helpers
def set_par_text(p, s, bold=None):
    runs = p.findall(qn("w:r"))
    for r in runs[1:]:
        p.remove(r)
    for h in p.findall(qn("w:hyperlink")):
        p.remove(h)
    if not runs:
        r = p.makeelement(qn("w:r"), {}); p.append(r); runs = [r]
    r = runs[0]
    for t in r.findall(qn("w:t")) + r.findall(qn("w:tab")) + r.findall(qn("w:br")):
        r.remove(t)
    t = r.makeelement(qn("w:t"), {}); t.text = s; t.set(XS, "preserve"); r.append(t)
    if bold is not None:
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            rpr = r.makeelement(qn("w:rPr"), {}); r.insert(0, rpr)
        for b in rpr.findall(qn("w:b")):
            rpr.remove(b)
        if bold:
            rpr.insert(0, rpr.makeelement(qn("w:b"), {}))
    return p


def set_cell(tc, s):
    ps = tc.findall(qn("w:p"))
    for p in ps[1:]:
        tc.remove(p)
    set_par_text(ps[0], s)


def make_table(template_idx, header, rows, widths=None):
    """widths: column widths in dxa (the source tables are 10080 wide)"""
    tbl = copy.deepcopy(src.tables[template_idx]._tbl)
    if widths:
        for g, w in zip(tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol")), widths):
            g.set(qn("w:w"), str(w))
        for tr in tbl.findall(qn("w:tr")):
            for tc, w in zip(tr.findall(qn("w:tc")), widths):
                tc.find(qn("w:tcPr")).find(qn("w:tcW")).set(qn("w:w"), str(w))
    trs = tbl.findall(qn("w:tr"))
    hdr, body = trs[0], trs[1]
    for tr in trs[1:]:
        tbl.remove(tr)
    for c, s in zip(hdr.findall(qn("w:tc")), header):
        set_cell(c, s)
    for r in rows:
        tr = copy.deepcopy(body)
        for c, s in zip(tr.findall(qn("w:tc")), r):
            set_cell(c, s)
        tbl.append(tr)
    return tbl


TPL = {2: 0, 3: 3, 4: 4, 5: 6}
for n, i in TPL.items():
    assert len(src.tables[i].columns) == n
SRC_T0 = src.tables[0]
T0 = {r.cells[0].text.strip(): r.cells[1].text.strip() for r in SRC_T0.rows}

BODY_P = next(e for e in ELS if e.tag == qn("w:p") and style(e) == "" and len(text(e)) > 80
              and e.find(".//" + qn("w:drawing")) is None)
H1, H2 = ELS[ch[1]], ELS[s13[0]]
SPACER = ELS[ch[1] - 1]
assert text(SPACER) == ""


def par(s, lead=None):
    p = set_par_text(copy.deepcopy(BODY_P), (lead + " " if lead else "") + s, bold=False)
    if lead:
        r = p.findall(qn("w:r"))[0]
        r2 = copy.deepcopy(r)
        r.find(qn("w:t")).text = lead + " "
        r.find(qn("w:rPr")).insert(0, r.find(qn("w:rPr")).makeelement(qn("w:b"), {}))
        r2.find(qn("w:t")).text = s
        r.addnext(r2)
    return p


def heading(proto, s): return set_par_text(copy.deepcopy(proto), s)
def spacer(): return copy.deepcopy(SPACER)


# ------------------------------------------------------------------ CG-00 section 0 content
BPD_MAP = [
    ("BPD-01", "Customer and Account Master Data", "CG-02, CG-06, CG-08, CG-03, CG-04; also CG-05, CG-01",
     "3 and 3.1 duplicate check, 13.2 Settings – Business Partners (CG-02); 13.6 Guide – Premise Config Guide, Guide – Contract "
     "Account Guide, Guide – Contract Guide (CG-06); 9.5 replication and initial load, 13.8 Guide – Utilities Services (CG-08); "
     "4.7 Data Administration, 4.14 Global Search, 4.8.4 Customer Insights (CG-03); 5.0.0H case type ZACC, 5.0.0O / 5.0.0OA "
     "party roles, 5.0.0PA critical need, 5.0.0RA number ranges (CG-04); 6 extension fields (CG-05); 13.1 Settings – Data "
     "Protection & Privacy (CG-01)"),
    ("BPD-02", "Move-In, Move-Out and Transfer", "CG-06, CG-04, CG-03, CG-08; also CG-05, CG-02",
     "13.6 Guide – Move Config Guide, Guide – Move Processes Detail, Guide – Move Extended Reference, Guide – Security Deposit "
     "Guide, Guide – Contract Guide (CG-06); 5.0.0H case type ZMOV, 5.0.0E autoflow, 5.0.0U divisions, 5.0.0KA calendars (CG-04); "
     "4.3.3 e-mail templates, 4.5.2B letters (CG-03); 9.3 Cloud Integration – G15 MiPortal request to case (CG-08); 6 move "
     "fields and custom logic (CG-05); 3.1 duplicate check (CG-02)"),
    ("BPD-03", "Case Management and Complaints", "CG-04, CG-03, CG-01",
     "5.0.0H and 5.0.0Q case types and build sheet (ZCMP, ZBPM and the framework for all case types), 5.0.0G service catalogs, "
     "5.0.0L / 5.0.0LA service levels, 5.0.0M / 5.0.0MA routing, 5.0.0N / 5.0.0NA statuses, 5.0.0D approvals, 13.4 Guide – Case "
     "Config Guide (CG-04); 4.4 notes, 4.12 Library, 4.13 Notifications (CG-03); 2.4.1 roles (CG-01)"),
    ("BPD-04", "Billing Inquiries, Corrections and Exceptions", "CG-04, CG-06, CG-03, CG-05; also CG-08, CG-09",
     "5.0.0H case types ZBIL, ZHBL, ZADJ, ZBPM, 5.0.1 ZADJ adjustment / credit, 5.0.0D approvals (CG-04); 13.6 Guide – Financials "
     "Guide, Guide – Premise Config Guide (billed consumption), Guide – Contract Guide (billing blocks) (CG-06); 4.5.2A / 4.5.2B "
     "letters, 4.8.5 Business Documents (CG-03); 6 BPEM mashup and external hook (CG-05); 13.8 Guide – Utilities Services (CG-08); "
     "14.10.1 to 14.10.3 bill, high-bill and BPEM agent proposals (CG-09)"),
    ("BPD-05", "Payments, Collections and Third-Party Jurisdictions", "CG-06, CG-04, CG-03, CG-08; also CG-05",
     "13.6 Guide – Collections Config Guide, Guide – Payment Arrangement Guide, Guide – Security Deposit Guide, Guide – Contract "
     "Account Guide, Guide – Financials Guide (CG-06); 5.0.0H case types ZPAY, ZCOL, ZTPJ, 5.0.0D approvals, 5.0.0J / 5.0.0JA "
     "business alerts (CG-04); 4.5.2B letters, 4.3.3 e-mail templates (CG-03); 13.8 Guide – Utilities Services (CG-08); 6 "
     "jurisdiction and payment fields (CG-05)"),
    ("BPD-06", "Metering, AMI and Field Service Orders", "CG-04, CG-07, CG-06, CG-08; also CG-01, CG-05",
     "5.0.0H case types ZMTR, ZFLD, ZINC, 5.0.0AH service orders, 5.0.0AA products, 5.0.0J business alerts (CG-04); 8.1 SCv2 "
     "service order configuration, 8.3 Maintenance Service for Utilities, 13.7 Settings – Service Order (CG-07); 13.6 Guide – "
     "Premise Config Guide (meter reading, AMI), 7.3 value mapping (CG-06); 9.2 S/4HANA web services, 9.3 Cloud Integration "
     "(CG-08); 2.4.1 roles (CG-01); 6 mashups (CG-05)"),
    ("BPD-07", "Water Quality, Backflow and Regulatory Cases", "CG-04, CG-07, CG-05, CG-03; also CG-01",
     "5.0.0G water-quality categories, 5.0.0H case types ZWQL and ZBKF, 5.0.0I forms, 5.0.0LA regulatory deadline register (CG-04); "
     "8.3 Maintenance Service for Utilities – water-quality notification and order (CG-07); 6 and 6.1 backflow and lead-service "
     "fields and mashups (CG-05); 4.5.2B letters, 4.12 Library (CG-03); 2.4.1 roles (CG-01)"),
    ("BPD-08", "Customer Communications and Self-Service", "CG-03, CG-08, CG-04, CG-05; also CG-09",
     "4.5 output management, 4.5.2B letters, 4.3.3 e-mail templates, 4.2.2 SMS, 4.8.2 Surveys (CG-03); 9.3 Cloud Integration – "
     "G15 MiPortal request to case and letter iFlows (CG-08); 5.0.0F feedback flow, 5.0.0NA customer-facing status, 13.4 "
     "Settings – Surveys (CG-04); 6 letter-request custom service (CG-05); 10.6 e-mail drafter (CG-09)"),
    ("BPD-09", "Agent Desktop, Channels and Contact Center", "CG-03, CG-01, CG-04, CG-08; also CG-09",
     "4.1 agent desktop, 4.2.0 phone (CTI), 4.2.1 chat, 4.8.3 Agent Inbox, 4.10 Interactions, 4.11 knowledge base, 4.14 Global "
     "Search (CG-03); 2.4.2 Agent Desktop role settings (CG-01); 5.0.0J / 5.0.0JA business alerts, 5.0.0M routing (CG-04); "
     "9.1 connectivity, 9.3 Cloud Integration (CG-08); 10.12.1 analytics use cases (CG-09)"),
    ("BPD-10", "New Services and Development Requests", "CG-04, CG-03, CG-06; also CG-01, CG-05, CG-07",
     "5.0.0H case type ZNSV, 5.0.0G service catalogs, 5.0.0E autoflow, 5.0.0AH service orders, 5.0.0AI service quotes (CG-04); "
     "4.3.3 e-mail templates, 4.12 Library (CG-03); 13.6 Guide – Financials Guide, Guide – Contract Account Guide (CG-06); "
     "2.4.1 roles (CG-01); 6 extension fields and mashups (CG-05); 8.1 service orders (CG-07)"),
]
# every section number and guide / settings title named in the map must exist in v2.1, in the volume named next to it
NUMS = {t.split(" ")[0].rstrip("."): i for i, l, t in H}
TITLES = {}
cur13 = None
for i, l, t in H:
    if l == 2 and t.startswith("13."):
        cur13 = t.split(" ")[0]
    if l == 3 and (t.startswith("Guide –") or t.startswith("Settings –")):
        TITLES[t] = i
for b, _, vols, secs in BPD_MAP:
    for grp in re.finditer(r"([^;]+)\((CG-0\d)\)", secs):
        body, vol = grp.group(1), grp.group(2)
        assert vol in vols, (b, vol)
        for num in re.findall(r"(?<![\w.])(\d+(?:\.\d+)*[A-Z]{0,2})(?=[ ,/]|$)", body):
            if num in NUMS:
                assert vol_of(NUMS[num]) == vol, (b, num, vol, vol_of(NUMS[num]))
            else:
                assert num in ("3", "6") or num.split(".")[0] in ("14",), (b, num)
        for g in re.findall(r"((?:Guide|Settings) – [A-Za-z &/-]+?)(?=,| \(|$)", body):
            full = next((t for t in TITLES if t == g.strip() or t.startswith(g.strip())), None)
            assert full, (b, g)
            assert vol_of(TITLES[full]) == vol, (b, g, vol)


def index_rows():
    rows, cur13 = [], None
    for i, l, t in H:
        if l == 2 and t.startswith("13."):
            cur13 = t.split(" ")[0]
        if l == 1 and not t.startswith("13."):
            cur13 = None
        label = t
        if l == 3 and cur13 and (t.startswith("Guide –") or t.startswith("Settings –")):
            label = f"{cur13} › {t}"
        rows.append([("    " if l == 3 else "") + label, vol_of(i)])
    return rows


def history_table():
    tbl = copy.deepcopy(SRC_T0._tbl)
    for tr in tbl.findall(qn("w:tr"))[1:]:
        if text(tr.findall(qn("w:tc"))[0]).strip() in ("Document", "Target release", "SAP references", "Path convention"):
            tbl.remove(tr)
    return tbl


def section0():
    vrows = [[v[0], v[2], v[4], v[5] or "–"] for v in VOLS]
    out = [heading(H1, "0. How the Configuration Guide Is Organised"),
           par(f"The Configuration Guide {SRCVER} (419 pages) is split into ten volumes. CG-00 (this volume) holds the landscape and "
               "configuration sequence (1), the go-live checklist (11), the SAP documentation gaps (12), the domain summary and the "
               "applicability of every settings card (13 intro and 13.0), and these indexes. CG-01 to CG-09 each hold one "
               "configuration area: its step-by-step chapter and its part of the system settings reference (13.1 to 13.9). CG-09 "
               "also holds chapter 14 (AI configuration detail). Section, table and step numbers are unchanged."),
           heading(H2, "0.1 Volumes"),
           make_table(TPL[4], ["Volume", "Configuration area", "Sections", "Design"], vrows, [1300, 4580, 2600, 1600]),
           spacer(),
           par(f"File names follow the pattern Utility_Client_SCv2_<volume>_<area>_<version>.docx, for example {fname(VOLS[4])}, "
               "in the folder 'Configuration Guide Volumes'."),
           heading(H2, "0.2 Which volumes each BPD uses"),
           par("A dependency view: the volumes and sections each BPD needs, mapped from its case types (BPD Catalogue v2.4), its "
               "developments and the topic guides of section 13. Main volumes come first. To be confirmed by the BPD owners in the "
               "workshops. Settings shared by several BPDs (for example roles, note types or case framework) stay in one volume "
               "and are listed under every BPD that uses them."),
           make_table(TPL[4], ["BPD", "Title", "Volumes (main first)", "Key sections (volume)"], [list(r) for r in BPD_MAP], [1000, 1800, 1900, 5380]),
           spacer(),
           par("Some owner cells in CG-04 (5.0.0I to 5.0.0AJ) still name 'BPD-05' for field-service content, from the numbering "
               "before BPD Catalogue v2.2; that content belongs to BPD-06. References to 'BPD-12' in CG-01 and CG-03 mean the "
               "security, roles and privacy workstream, which sits outside the ten BPDs.", lead="Note."),
           heading(H2, "0.3 Section index"),
           par("Every heading of the guide down to level 3, with the volume that holds it. Settings cards and topic guides of "
               "section 13 are shown with their part (for example 13.6 › Guide – Move Config Guide). Deeper sections are in the "
               "volume of their chapter."),
           make_table(TPL[2], ["Section", "Volume"], index_rows(), [8580, 1500]),
           spacer(),
           heading(H2, "0.4 Maintenance rules")]
    for s in ["Change only the volume that holds the section. Issue it as its next version (for example CG-03 v1.1) with a "
              "'Change in' row in its control table. Other volumes keep their version.",
              "Keep the section numbers. A new section takes the next free number inside its chapter (for example 4.15), so "
              "references from BPDs and other documents stay valid.",
              "When a volume is issued, update its version in 0.1. Add every new or renamed heading (levels 1 to 3) to 0.3, and "
              "update 0.2 when a BPD starts or stops using a volume. Issue CG-00 in the same change.",
              "A change that touches several areas (for example a new case type with its settings, roles and integration) is made "
              "in each volume concerned, in the same change, with the same change text.",
              "When text refers to a section in another volume, add the volume code, for example '5.0.0AH (CG-04)'.",
              f"The single-file Configuration Guide {SRCVER} is frozen and kept for reference. Its change history (v1.1 to v2.1) is "
              "in 0.5."]:
        out.append(par(s, lead="•"))
    out += [heading(H2, "0.5 Change history before the split"),
            par(f"The change history of the single-file Configuration Guide, as it stood in {SRCVER}."),
            history_table(), spacer()]
    return out


def front(vol):
    code, slug, title, idx, secs, cdd = vol
    out = [copy.deepcopy(ELS[i]) for i in range(*FRONT)]
    set_par_text(out[2], f"Volume {code} – {title} (sections {secs})")
    other = ("See the section index (0.3) and the BPD map (0.2) in this volume" if code == "CG-00" else
             "A section number not in this volume is in another volume – see the section index (0.3) in CG-00. CG-00 also "
             "lists the volumes each BPD uses (0.2)")
    rows = [["Document", f"Utility Client SCv2 Configuration Guide – Volume {code} {title} {VER}"],
            ["Status", "Build baseline; Utility Client values are proposals until confirmed in the BPD workshops (BPD-01 … BPD-10)"],
            ["Target release", T0["Target release"]],
            ["Source", f"Split from the single Configuration Guide {SRCVER} ({DATE}). Section content is unchanged; the front "
                       "matter is reorganised and cross-references to other volumes name the volume. Section, table and step "
                       f"numbers are those of {SRCVER}, so references such as 'Configuration Guide 4.7' still apply"],
            ["Contains", f"Sections {secs}" + (f" (configuration design {cdd})" if cdd else "")],
            ["Other volumes", other],
            ["SAP references", T0["SAP references"]],
            ["Path convention", T0["Path convention"]],
            ["Change in " + VER, f"First edition as a separate volume (content as in Configuration Guide {SRCVER})"]]
    out[4] = make_table(0, ["Item", "Detail"], rows)
    return out


def h13_block(vol):
    code, slug, title, idx, secs, cdd = vol
    n = secs.split(", ")[1]
    return [heading(H1, f"13. System Settings Reference – {title}"),
            par(f"This part holds the settings cards of this configuration area (section {n} of Configuration Guide {SRCVER}). "
                "The domain summary table (section 13 intro) and the applicability of every card (13.0) are in CG-00.")]


def prune_images(d):
    body = d.element.body
    keep = {e.get(qn("r:embed")) for e in body.iter(qn("a:blip"))} | \
           {e.get(qn("r:id")) for e in body.iter("{urn:schemas-microsoft-com:vml}imagedata")}
    for rid, rel in list(d.part.rels.items()):
        if "image" in rel.reltype and rid not in keep:
            del d.part.rels[rid]


XHITS = [0] * len(XREFS)
ORDER_HITS = [0]
ORDER_TBL = next(i for i in range(ch[1], ch[2]) if ELS[i].tag == qn("w:tbl") and text(ELS[i]).startswith("PhaseContentSection"))


def body_copy(i):
    e = copy.deepcopy(ELS[i])
    for k, (old, new, exact, scope, _) in enumerate(XREFS):
        if scope == "ch14" and i < ch[14]:
            continue
        XHITS[k] += replace_in(e, old, new, exact)
    if i == ORDER_TBL:
        for tr in e.findall(qn("w:tr"))[1:]:
            tc = tr.findall(qn("w:tc"))[2]
            old = text(tc).strip()
            set_cell(tc, ORDER_FIX[old]); ORDER_HITS[0] += 1
    return e


def build(vol):
    code, slug, title, idx, secs, cdd = vol
    d = docx.Document(SRC)
    body = d.element.body
    for e in list(body.iterchildren()):
        if e.tag != qn("w:sectPr"):
            body.remove(e)
    sect = body.find(qn("w:sectPr"))
    new = front(vol)
    if code == "CG-00":
        new += section0()
    for i in idx:
        new += h13_block(vol) if i == "H13" else [body_copy(i)]
    for e in new:
        sect.addprevious(e)
    for s in d.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            for t in hf._element.iter(qn("w:t")):
                if t.text and "SCv2 Configuration Guide" in t.text:
                    t.text = t.text.replace("SCv2 Configuration Guide", f"SCv2 Configuration Guide – {code} {title}")
                if t.text and SRCVER in t.text:
                    t.text = t.text.replace(SRCVER, f"{code} {VER}")
    prune_images(d)
    os.makedirs(OUTDIR, exist_ok=True)
    out = os.path.join(OUTDIR, fname(vol))
    d.save(out)
    return out


if __name__ == "__main__":
    for v in VOLS:
        print(build(v))
    for (old, new, exact, scope, exp), n in zip(XREFS, XHITS):
        print(f"xref {n:2d}  {old}")
        assert n >= 1 and (exp is None or n == exp), (old, n, exp)
    assert ORDER_HITS[0] == len(ORDER_FIX), ORDER_HITS
    print("order table rows fixed", ORDER_HITS[0])
