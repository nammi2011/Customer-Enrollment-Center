# -*- coding: utf-8 -*-
"""Chapter 14 of the SCv2 Configuration Guide: detailed AI configuration with utility model examples,
proposed models (AI Configuration Worksheet) and proposed AI agents (Agent Catalog), read at build time
from the AI repository folder (Service Cloud for Utilities/AI).

render(D, ch="14") writes the chapter into a BrandedDoc (or the CDD Recorder, which ignores figures).
The BTP Solution Blueprint is cited as a reference only: it names custom objects from other work that are
not part of this client's design.
"""
import os, re, glob, hashlib
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
AI_DIR = os.path.normpath(os.path.join(HERE, "..", "..", "AI"))
if not os.path.isdir(AI_DIR):  # AI repository now kept under Solution Design / Service Cloud / AI Model Designs
    AI_DIR = os.path.normpath(os.path.join(HERE, "..", "Solution Design", "Service Cloud", "AI Model Designs", "AI"))
CACHE = os.path.join(HERE, "_ai_media")
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"


def _latest(pattern):
    fs = [f for f in glob.glob(os.path.join(AI_DIR, pattern)) if not os.path.basename(f).startswith("~$")]
    return max(fs, key=os.path.getmtime) if fs else None


DETAIL = _latest("AI Configuration - Detailed Guide with Utility Model Examples v*.docx")
WORKSHEET = _latest("AI Configuration Worksheet*.xlsx")
CATALOG = _latest("AI_in_SAP_SSC_V2_Utilities_Agent_Catalog_v*.docx")
SCV2_AI = _latest("SCV2 AI Configuration Guide*.docx")
BLUEPRINT = _latest("AI_Agents_for_Utilities_SAP_BTP_Solution_Blueprint_v*.docx")


# client-neutral wording: no consulting-firm names, no source-document versions or section numbers of the source
NEUTRAL = [
    (r"SVGBS solution proposals", "proposed solutions"),
    (r"the Joule Studio pattern in Section 5", "the Joule Studio pattern of actions, skills and agents (14.11)"),
    (r"This agent is the strongest SVGBS differentiator in the catalog: it requires", "This agent carries the most utility-specific value in the catalogue: it requires"),
    (r"Overlap with SAP’s roadmap \(added in v1\.\d\):", "Overlap with SAP’s roadmap:"),
    (r"\s*\(Section 4\.3\)", ""),
    (r"The differentiation claim above therefore depends", "The value of a custom build therefore depends"),
    (r"Actions are built per Section 5:", "Actions are built to the Joule Studio standard:"),
    (r"\bSection 7\b", "14.11"),
    (r"\bSVGBS\s*", ""),
    (r"\s*\((?:added|new|updated) in v\d+\.\d+\)", ""),
    # detailed AI guide sections 2-7 are chapter 14.1-14.6 here
    (r"\bSection ([2-7])\b", lambda m: f"section 14.{int(m.group(1)) - 1}"),
]


def _guide_ref(v):
    """Worksheet 'Guide ref' (detailed AI guide numbering, e.g. 2.2 or 3.3) -> chapter 14 numbering."""
    m = re.fullmatch(r"\s*([2-7])((?:\.\d+)*)\s*", str(v))
    return f"14.{int(m.group(1)) - 1}{m.group(2)}" if m else v


def _n(t):
    for a, b in NEUTRAL:
        t = re.sub(a, b, t)
    return t


def _style(p):
    return p.style.name if p.style is not None else ""


def _image(d, p):
    """Picture blobs in a paragraph -> cached files (JPEG/PNG), for D.figure."""
    out = []
    for b in p._p.iter(NS_A):
        part = d.part.related_parts.get(b.get(NS_R))
        if part is None:
            continue
        ext = os.path.splitext(part.partname)[1].lower()
        if ext not in (".png", ".jpg", ".jpeg"):
            continue
        os.makedirs(CACHE, exist_ok=True)
        f = os.path.join(CACHE, hashlib.md5(part.blob).hexdigest()[:16] + ext)
        if not os.path.exists(f):
            open(f, "wb").write(part.blob)
        out.append(f)
    return out


def _widths(n, total=7.0):
    return [total / n] * n


def _table(D, t, size=7.0):
    rows = [[_n(c.text.strip()) for c in r.cells] for r in t.rows]
    rows = [r for r in rows if any(r)]
    if not rows:
        return
    n = max(len(r) for r in rows)
    rows = [r + [""] * (n - len(r)) for r in rows]
    if n == 1:
        for r in rows:
            D.body(r[0])
        return
    D.table(rows[0], rows[1:], _widths(n), size=size if n < 6 else 6.4)


def _sections(path, keep):
    """Yield (kind, payload, doc) for the H1 sections whose number/title passes keep(title)."""
    d = docx.Document(path)
    on = False
    for el in d.element.body.iterchildren():
        tag = el.tag.split("}")[1]
        if tag == "p":
            p = Paragraph(el, d)
            st = _style(p)
            if st == "Heading 1":
                on = keep(p.text.strip())
                if on:
                    yield ("h1", p.text.strip(), d)
                continue
            if on:
                yield ("p", p, d)
        elif tag == "tbl" and on:
            yield ("t", Table(el, d), d)


def _strip_num(t):
    return re.sub(r"^(Appendix\s+[A-Z]\s*[-–]\s*|\d+(\.\d+)*\.?\s+)", "", t).strip()


def _render_doc(D, path, keep, ch, start, fig_note, skip_h2=()):
    """Render selected H1 sections of a source document as chapter sub-sections ch.start, ch.start+1 …
    Each picture takes the source's own caption line that follows it ('Screen 5 - …', 'Figure 7 - …')."""
    n1, n2 = start - 1, 0
    skipping, figs, pend = False, 0, []

    def flush(caption=None):
        for i, f in enumerate(pend):
            cap = caption if (caption and i == len(pend) - 1) else f"AI configuration screen"
            D.figure(f, f"{cap} ({fig_note})", width=6.5)
        pend.clear()

    for kind, x, d in _sections(path, keep):
        if kind == "h1":
            flush()
            n1, n2 = n1 + 1, 0
            skipping = False
            D.h(f"{ch}.{n1} {_n(_strip_num(x))}", 2)
            continue
        if kind == "t":
            flush()
            if not skipping:
                _table(D, x)
            continue
        p, st, txt = x, _style(x), _n(x.text.strip())
        pics = _image(d, p)
        if txt and pend and re.match(r"^(Figure|Screen)\s+\d+\s*[-–]", txt):
            flush(re.sub(r"^(Figure|Screen)\s+(\d+)\s*[-–]\s*", r"\1 \2 – ", txt))
            continue
        if txt or pics:
            flush()
        if skipping:
            continue
        if pics:
            figs += len(pics)
            pend.extend(pics)
        if not txt:
            continue
        if st == "Heading 2":
            skipping = any(s_ in txt for s_ in skip_h2)
            if not skipping:
                n2 += 1
                D.h(f"{ch}.{n1}.{n2} {_strip_num(txt)}", 3)
        elif st == "Heading 3":
            D.body(_strip_num(txt), "▸")
        elif st.startswith("List"):
            lead, sep, rest = txt.partition(": ")
            D.bullet(rest, lead + ":") if sep and len(lead) < 40 else D.bullet(txt)
        else:
            D.body(txt)
    flush()
    return n1, figs


def _xlsx_table(D, ws, cols=None, size=6.4, max_rows=None):
    rows = [list(r) for r in ws.iter_rows(values_only=True) if r and any(v is not None for v in r)]
    if not rows:
        return
    idx = [i for i, h in enumerate(rows[0]) if h is not None and (cols is None or h in cols)]
    hdr = [str(rows[0][i]) for i in idx]
    body = [["" if r[i] is None else (_guide_ref(r[i]) if rows[0][i] in ("Guide ref", "Guide section") else _n(str(r[i]))) for i in idx] for r in rows[1:max_rows]]
    D.table(hdr, body, _widths(len(hdr)), size=size)


def render(D, ch="14"):
    if not DETAIL:
        return
    D.h(f"{ch}. AI Configuration Detail – Utility Model Examples, Proposed Models and Agents", 1)
    D.body("This chapter extends chapter 10 with the detailed, setting-by-setting AI configuration of SAP Service Cloud V2 from the AI repository: every Predictive AI entry "
           "and Generative AI scenario with a worked utility example, the proposed utility models with their data needs, settings, tests and go-live gates, the configuration "
           "worksheet that tracks each AI setting to completion, and the catalogue of proposed AI agents for the utilities front office. Screens in this chapter come from the "
           "AI repository (SAP documentation and a demo tenant) and show where and how a setting is configured; they do not show the client's values.")
    D.table(["Source (AI repository)", "Used for"], [
        [os.path.basename(DETAIL), f"{ch}.1–{ch}.7 and the appendix: settings, utility model examples and screens"],
        [os.path.basename(WORKSHEET) if WORKSHEET else "-", "Proposed models, configuration worksheet, e-mail drafter prompts, BIE catalogue, roles and services"],
        [os.path.basename(CATALOG) if CATALOG else "-", "Proposed AI agents for the utilities front office and the phased roadmap"],
        [os.path.basename(SCV2_AI) if SCV2_AI else "-", "Cross-check of prerequisites and the classic model lifecycle (content already covered in the sections below)"],
        [os.path.basename(BLUEPRINT) if BLUEPRINT else "-", "Reference only for the BTP / Joule Studio build pattern of custom agents; its object names are not part of this design"],
    ], [3.2, 3.8], size=7.0)

    # detailed guide: sections 2-7 and Appendix A (section 8 is replaced by the live worksheet below)
    keep = lambda t: bool(re.match(r"^[2-7]\.\s", t)) or t.startswith("Appendix")
    n, figs = _render_doc(D, DETAIL, keep, ch, 1, "SAP documentation / demo tenant, illustrative; not the client's values")

    if WORKSHEET:
        import openpyxl
        wb = openpyxl.load_workbook(WORKSHEET, data_only=True)
        n += 1
        D.h(f"{ch}.{n} Proposed Utility AI Models (Model Build Workbook)", 2)
        D.body("The proposed models below are built and tested in the order of the AI rollout plan (10.4). Each model names the data it needs, the key settings, the test, "
               "the go-live gate and the configuration worksheet rows that implement it. Owners, dates and status are completed in the BPD workshops.")
        if "Model Workbook" in wb.sheetnames:
            _xlsx_table(D, wb["Model Workbook"], cols=["#", "Model", "Scenario", "Data needed", "Key settings", "Test", "Go-live gate", "Worksheet rows"], size=6.4)
        sub = [("Configuration Worksheet", "AI configuration worksheet (every setting, standard default and utility value)",
                ["ID", "Menu entry", "Setting (screen, field)", "Standard default", "Value for the utility build", "Depends on", "Guide ref"]),
               ("Email Drafter Prompts", "E-mail drafter prompts", None),
               ("BIE Catalogue", "Business Information Extraction catalogue", None),
               ("Roles and Services", "AI business services and role assignment", None)]
        for i, (sheet, title, cols) in enumerate(sub, start=1):
            if sheet in wb.sheetnames:
                D.h(f"{ch}.{n}.{i} {title}", 3)
                _xlsx_table(D, wb[sheet], cols=cols, size=6.2)

    if CATALOG:
        n += 1
        D.h(f"{ch}.{n} Proposed AI Agents for the Utilities Front Office", 2)
        D.body("Custom agents complement the SAP-delivered AI above. They are built in Joule Studio on SAP BTP with grounded actions against SAP S/4HANA Utilities and "
               "SCv2, human approval for any financial or contract change, and full audit. They are proposals for the roadmap, not part of the initial configuration.")
        keepc = lambda t: bool(re.match(r"^(6|7|9)\.\s", t))
        _render_doc(D, CATALOG, keepc, ch, n + 1, "agent reference design")
    return figs
