# -*- coding: utf-8 -*-
"""Word document: client-neutral template for service catalog scope and configuration
(Chat, Case, Letter interaction, Phone interaction and Phone call) in SAP Service Cloud V2.
For any utility client: water, electricity or gas.

Usage: python tools/build_utility_client_service_catalog_config.py

The document body is kept below as structured markdown text (SPEC). It is rendered with a
self-contained copy of the Nammiai house style (green headings, black body, Segoe UI), so this
builder has no run-time dependency on any client-specific module.
"""
import os
import re
import sys
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs",
                   "Utility_Client_SCv2_Service_Catalog_Scope_and_Configuration_v1.0.docx")
VERSION = "1.0"
DATE = "22 December 2026"
AUTHOR = "Nammiai"
DOC_TITLE = "Service Catalog Scope and Configuration"
HISTORY = [(VERSION, "First version: client-neutral template derived from a utility implementation.", DATE, AUTHOR)]
PORTRAIT_W = 7.0     # usable width in inches (8.5 - 2 x 0.75)
LANDSCAPE_W = 9.5    # usable width in inches (11 - 2 x 0.75)
LANDSCAPE_SECTIONS = {"2. Scope summary"}   # H1 sections set on landscape pages (wide tables)

# ---------------------------------------------------------------- house style (Nammiai)
GREEN_DARK = RGBColor(0x0F, 0x51, 0x32)
GREEN = RGBColor(0x1B, 0x8A, 0x4C)
BLACK = RGBColor(0, 0, 0)
HDR_FILL, ALT_FILL, FONT = "0F5132", "EEF6F0", "Segoe UI"
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"


class StyledDoc:
    """Nammiai house style: vendor logo on the cover, no client name or client logo."""

    def __init__(self, header_text, footer_text):
        self.doc = doc = Document()
        sec = doc.sections[0]
        sec.page_width, sec.page_height = Inches(8.5), Inches(11)
        for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(sec, m, Inches(0.75))
        st = doc.styles["Normal"]
        st.font.name = FONT; st.font.size = Pt(10); st.font.color.rgb = BLACK
        st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.paragraph_format.space_after = Pt(6)
        for lvl, size, color in ((1, 15, GREEN_DARK), (2, 12, GREEN), (3, 10.5, GREEN)):
            h = doc.styles[f"Heading {lvl}"]
            h.font.name = FONT; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color
            rf = h.element.rPr.find(qn("w:rFonts"))
            if rf is None:
                rf = OxmlElement("w:rFonts"); h.element.rPr.append(rf)
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rf.set(qn(a), FONT)
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
                if rf.get(qn(a)) is not None:
                    del rf.attrib[qn(a)]
            h.paragraph_format.space_before = Pt(14 if lvl == 1 else 10)
            h.paragraph_format.space_after = Pt(6)
        hp = sec.header.paragraphs[0]
        hp.text = header_text; hp.runs[0].font.size = Pt(8); self.rule(hp, size=6)
        fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.add_run(footer_text + "  |  Page ").font.size = Pt(8)
        for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
            run = fp.add_run(); run.font.size = Pt(8)
            if tag:
                e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tag)
            else:
                e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
            run._r.append(e)
        cp = doc.core_properties
        cp.author = AUTHOR; cp.last_modified_by = AUTHOR
        cp.title = f"Utility Client | SCv2 {DOC_TITLE}"
        cp.subject = "SAP Service Cloud V2 service catalog template for utility clients"
        cp.keywords = "SAP Service Cloud V2; service catalog; template; utility"
        cp.comments = ""; cp.category = "Template"; cp.revision = 1

    @staticmethod
    def shade(cell, fill):
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
        cell._tc.get_or_add_tcPr().append(shd)

    @staticmethod
    def rule(p, color="1B8A4C", size=8):
        bdr = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
        b.set(qn("w:val"), "single"); b.set(qn("w:sz"), str(size)); b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
        bdr.append(b); p._p.get_or_add_pPr().append(bdr)

    def h(self, text, level=1):
        return self.doc.add_heading(text, level)

    def title(self, title, subtitle, line):
        if os.path.exists(LOGO):
            self.doc.add_picture(LOGO, width=Inches(2.2))
        r = self.doc.add_paragraph().add_run(title); r.bold = True; r.font.size = Pt(20); r.font.color.rgb = GREEN_DARK
        r = self.doc.add_paragraph().add_run(subtitle); r.font.size = Pt(12); r.font.color.rgb = GREEN
        s = self.doc.add_paragraph(); s.add_run(line).font.size = Pt(10.5); self.rule(s)

    def table(self, headers, rows, widths, size=8):
        t = self.doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
        for i, hd in enumerate(headers):
            c = t.rows[0].cells[i]; self.shade(c, HDR_FILL)
            r = c.paragraphs[0].add_run(hd); r.bold = True; r.font.size = Pt(size); r.font.color.rgb = RGBColor(255, 255, 255)
        th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); t.rows[0]._tr.get_or_add_trPr().append(th)
        for ri, row in enumerate(rows):
            cells = t.add_row().cells
            for i, v in enumerate(row):
                r = cells[i].paragraphs[0].add_run("" if v is None else str(v)); r.font.size = Pt(size)
                if ri % 2 == 1:
                    self.shade(cells[i], ALT_FILL)
        for i, w in enumerate(widths):
            t.columns[i].width = Inches(w)
        for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 1440)))
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Inches(w)
                row.cells[i].paragraphs[0].paragraph_format.space_after = Pt(0)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def save(self, path):
        self.doc.save(path)


# ---------------------------------------------------------------- markdown renderer
INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`)")


def runs(p, text, size=None, bold=False):
    """Add text to paragraph p with **bold** and `code` markup."""
    for part in INLINE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2]); r.bold = True
        elif part.startswith("`") and part.endswith("`"):
            r = p.add_run(part[1:-1]); r.font.name = "Consolas"
        else:
            r = p.add_run(part); r.bold = bold or None
        if size:
            r.font.size = Pt(size)
    return p


def widths(headers, rows, total, size=8):
    """Column widths in inches: each column is at least as wide as its longest word,
    the rest of the page width is shared by the average text length of the column."""
    plain = lambda c: INLINE.sub(lambda m: m.group(0).strip("*`"), c)
    n = len(headers)
    minw, weight = [], []
    for i in range(n):
        col = [plain(headers[i])] + [plain(r[i]) for r in rows]
        longest_word = max((len(x) for c in col for x in c.split()), default=3)
        minw.append(max(longest_word * 0.072 * size / 8 + 0.14, 0.4))
        weight.append(max(sum(len(c) for c in col) / len(col), 3))
    if sum(minw) >= total:
        k = total / sum(minw)
        return [round(x * k, 2) for x in minw]
    extra = total - sum(minw)
    return [round(m + extra * w / sum(weight), 2) for m, w in zip(minw, weight)]


class Renderer:
    def __init__(self, d):
        self.d = d

    def table(self, headers, rows, total):
        size = 8 if len(headers) <= 6 else 7.5
        t = self.d.table(headers, [[""] * len(headers) for _ in rows], widths(headers, rows, total, size), size=size)
        for ri, row in enumerate(rows, 1):
            for ci, val in enumerate(row):
                p = t.rows[ri].cells[ci].paragraphs[0]
                for r in list(p.runs):
                    r._r.getparent().remove(r._r)
                runs(p, val, size=size)
        for r in t.rows:
            r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        return t

    def section(self, landscape):
        sec = self.d.doc.add_section()
        if landscape:
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width, sec.page_height = Inches(11), Inches(8.5)
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width, sec.page_height = Inches(8.5), Inches(11)

    def render(self, text):
        d = self.d
        lines = text.splitlines()
        i, h1 = 0, ""
        while i < len(lines):
            ln = lines[i]
            s = ln.strip()
            if not s or s == "---":
                i += 1; continue
            m = re.match(r"^(#{2,4}) (.*)$", s)
            if m:
                level = len(m.group(1)) - 1
                head = m.group(2)
                if level == 1:
                    new_page = head.startswith(("1.", "5.", "6.", "7.", "8.", "9.", "10.", "11.", "12."))
                    if h1 in LANDSCAPE_SECTIONS:
                        self.section(False); new_page = False
                    if head in LANDSCAPE_SECTIONS:
                        self.section(True); new_page = False
                    h1 = head
                    hp = d.h(head, 1)
                    hp.paragraph_format.page_break_before = new_page or None
                else:
                    d.h(head, level)
                i += 1; continue
            if s.startswith("|"):
                block = []
                while i < len(lines) and lines[i].strip().startswith("|"):
                    block.append(lines[i].strip()); i += 1
                cells = [[c.strip() for c in b.strip("|").split("|")] for b in block]
                headers = cells[0]
                rows = [c for c in cells[1:] if not all(re.fullmatch(r":?-{3,}:?", x) for x in c)]
                rows = [r + [""] * (len(headers) - len(r)) for r in rows]
                self.table(headers, rows, LANDSCAPE_W if h1 in LANDSCAPE_SECTIONS else PORTRAIT_W)
                continue
            indent = len(ln) - len(ln.lstrip(" "))
            mb = re.match(r"^- (.*)$", s)
            mn = re.match(r"^(\d+)\. (.*)$", s)
            if mb:
                p = d.doc.add_paragraph(style="List Bullet 2" if indent >= 2 else "List Bullet")
                runs(p, mb.group(1)); p.paragraph_format.space_after = Pt(3)
            elif mn:
                p = d.doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(0.3)
                p.paragraph_format.first_line_indent = Inches(-0.3)
                p.paragraph_format.space_after = Pt(3)
                p.add_run(mn.group(1) + ".\t")
                p.paragraph_format.tab_stops.add_tab_stop(Inches(0.3))
                runs(p, mn.group(2))
            else:
                p = d.doc.add_paragraph()
                if indent >= 2:
                    p.paragraph_format.left_indent = Inches(0.3)
                runs(p, s)
                if s.endswith(":"):
                    p.paragraph_format.keep_with_next = True   # lead-in line stays with its list or table
            i += 1


def build():
    if os.path.exists(OUT):
        sys.exit(f"Output exists, not overwritten: {OUT}")
    d = StyledDoc("Utility Client  |  SCv2 Service Catalog Scope and Configuration", f"v{VERSION}  |  {DATE}")
    d.title(DOC_TITLE,
            "Chat, Case, Letter interaction, Phone interaction and Phone call in SAP Service Cloud V2",
            f"Utility Client  |  Template  |  Version {VERSION}  |  {DATE}")
    d.table(["Version", "Description", "Date", "Author"], [list(h) for h in HISTORY], [0.8, 3.6, 1.3, 1.3], size=8)
    rd = Renderer(d)
    rd.table(["Item", "Value"], [
        ["Client", "Utility Client (water, electricity or gas). Replace with the client name."],
        ["System", "SAP Service Cloud Version 2 (SCv2), replacing SAP CRM. Back end: SAP S/4HANA Utilities. "
                   "Portal: <customer portal>. Contact centre: <CTI / contact centre provider>. "
                   "Address validation: SAP DQM, if licensed."],
        ["Review", "<project BPD: case management> / <project BPD: inbound contacts>"],
        ["Status", "Template. Items marked **[confirm]** need a client decision. Items marked **[verify in tenant]** are not "
                   "stated in the SAP guides and must be checked in the client tenant before build."],
    ], PORTRAIT_W)
    d.h("How to read page references", 2)
    for x in ('"SG Nov p.N §x.y" = Solution Guide for SAP Service Cloud Version 2, November 2026 edition (1112 pages).',
              '"SG Jan p.N" = the January 2026 edition (824 pages). Used as a cross-check.',
              '"AO" = SAP Service Cloud Add-On for Utilities guide. It has no content on service catalogs or categories.',
              'Check the page numbers again if you use a later edition of the Solution Guide.'):
        runs(d.doc.add_paragraph(style="List Bullet"), x)
    d.doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
    rd.render(SPEC)
    d.save(OUT)
    print(OUT)


SPEC = r"""
## How to adapt this template

This document is a template. It was derived from a utility implementation and made client-neutral. Use it for a water, electricity or gas utility. Do these steps before you share it with a client.

1. **Client name.** Replace "Utility Client" in the header, on the cover and in the file name.
2. **Placeholders.** Replace every text in angle brackets. The main ones are:
  - `<customer portal>`: the client's self-service portal.
  - `<utility website>`: the client's public website.
  - `<CTI / contact centre provider>` and `<adapter>`: the telephony and chat platform and its connector.
  - `<project BPD: ...>`: the client's Business Process Design documents (for example case management, inbound contacts, correspondence, payments and collections, regulatory, new service).
  - `<project Configuration Guide: ...>`: the client's configuration guide volumes.
  - `<letter request integration>`, `<letter types>`, `<note template KB article>`, `<calls per month>`, `<n>` (a number to fill in), `<version>`.
3. **Commodity.** Most content is commodity-neutral: billing, payments, arrangements, collections, account, move in / move out, metering, field work and new service. Rows and sections marked **Water example** are for a water utility. Keep them for water. Replace them for electricity or gas. See the table below.
4. **IDs.** Catalog IDs use the prefix `UC_` (for example UC_BP). Change the prefix to the client prefix **before the first import**. A category ID cannot be changed after it is entered. Case type Z-codes are examples: adapt them to the client.
5. **Status values.** "Typical" = used in a real utility design; confirm with the client. "Example" = a commodity example; replace if needed. "Proposal" = recommended starting point; confirm. "Conditional" = only if the named condition is met.
6. **Decisions.** Section 11 lists the decisions to take with the client. Each has a recommended default.
7. **Checks.** Test every **[verify in tenant]** item in the client tenant. Keep the SAP page references. Check them against the Solution Guide edition in use.

Typical commodity equivalents. These are **examples only**. They are not SAP content. Confirm them with the client.

| Topic | Water example (in this template) | Electricity example | Gas example |
|---|---|---|---|
| Supply incident | Main break, no water, hydrant | Power outage, partial outage, streetlight out | Supply interruption, no gas |
| Quality | Taste / odour, colour, cloudy water, particles | Power quality: voltage, flicker | Low gas pressure |
| Safety | Backflow / cross-connection | Downed line, tree near line | Gas leak / odour, carbon monoxide concern |
| Regulatory programme | Lead service line | Solar / net metering application | Safety inspection programme |
| Field service | Customer-side leak, low / high pressure | Meter base or service drop issue | Appliance relight, meter set |
| Regulatory code on the S/4 notification | WQ codes ZW1-ZW4 | Client codes | Client codes |

Note for gas: a gas leak or odour report is usually an emergency. It is often handled first by an emergency line, outside SCv2. Agree with the client how such contacts are recorded.

---

## 1. Purpose and scope

### 1.1 What a service catalog is (simple English)

A service catalog is a list of reasons why a customer contacts the utility. The list is a tree. The top level is the main topic (for example "Billing & Payments"). Lower levels give more detail (for example "Adjustments" and then "Leak adjustment").

Each item in the tree is a **service category**. Every category must belong to a catalog (SG Nov p.897 §45.7.20; SG Jan p.703 §41.6.17).

SAP gives three reasons to use categories (SG Nov p.496 §22; SG Jan p.388 §20):
- to capture the same information in the same way every time;
- to report and compare (benchmark) contact and case volumes;
- to decide the service level (target times) for a case.

SAP stores categories in catalogs so that you can (SG Nov p.496 §22):
- build a tree with several levels;
- link the catalog to cases and to interactions such as email, chat and phone calls;
- control the catalog status (active or deactivated).

Key facts that shape the design:
- A catalog has a top level plus up to three sub-levels. That is **4 levels in total** (SG Nov p.497 §22.1 Note; SG Jan p.389). Cases hold Category Level 1 to 4 (SG Nov p.844 §45.7.5.3.1).
- A category **ID cannot be changed** after it is entered. Name and description can be changed (SG Nov p.496 §22.1 step 6).
- An active catalog or category can be deactivated, but it **can never be activated again** (SG Nov p.497 Restriction; SG Jan p.389).
- A catalog is linked to a case type only while the case type is in **draft**. "You cannot add a catalog later." (SG Nov p.475 §21.1.1 step 12 and p.490 §21.3.2.1 step 12.)
- A catalog can be used on four object types only: Case (2886), Phone (86), Chat (1976) and Email (39) (SG Nov p.899 §45.7.20.2.1; SG Jan p.705).

### 1.2 In scope

| # | Object | Meaning in this document |
|---|---|---|
| 1 | Chat | A live chat from the `<CTI / contact centre provider>` chat widget, handled in the SCv2 agent desktop. It creates a Chat activity (SG Nov p.442-444 §19.7.2). |
| 2 | Case | The SCv2 case (service request, complaint, inquiry) with its case type. |
| 3 | Letter interaction | An interaction log entry for a letter (correspondence). Inbound: a customer letter. Outbound: a letter sent by the utility. SAP object "Letter Interaction" (SG Nov p.406-407 §19.3.7). |
| 4 | Phone interaction | The live phone contact in the agent desktop: the CTI call, screen pop, Session Information panel and wrap-up (SG Nov p.431-437 §19.6-19.7.1). |
| 5 | Phone call | The Phone Call activity record that stays on the timeline. It is created by the CTI call (ACCEPT event), by Log Call, or by click-to-call, and it holds the call result (SG Nov p.1031-1034 §53). |

Interpretation note: in SCv2, a live phone interaction and the Phone Call activity are the same business object at different moments. The CTI ACCEPT event creates a phone call activity (SG Nov p.434-437 §19.7.1). This document keeps them in two sections for clarity. Section 8 (Phone interaction) covers the live call and agent desktop. Section 9 (Phone call) covers the stored activity, Log Call, call results and callbacks. The catalog object type "Phone" (86) is assumed to cover both. The phone call API also uses channel "86" for a phone call interaction (SG Nov p.438). **[verify in tenant]**

### 1.3 Out of scope

- Email interactions and email-to-case. They are mentioned only where they share a catalog (Email object type 39). Full email design is in `<project Configuration Guide: agent desktop and channels>`.
- In-person (walk-in) interactions. They use their own "In-Person Interaction Types" list (codes start with z) (SG Nov p.406 §19.3.6). They are named only where a decision touches them.
- SMS and messaging, unless the client decides to use them at go-live.
- Service orders, tasks, appointments and visits. They are not catalog object types (SG Nov p.899).
- Form categories (form designer). Different feature with its own limits (SG Nov p.545).
- S/4HANA notification codes (for example the water-quality codes ZW1-ZW4 in the water example). They are only named where a case category maps to them.
- Outbound letter interactions in SCv2, when SAP Document Presentment by OpenText is not licensed. S/4HANA then produces the letters (see section 7).

---

## 2. Scope summary

| Object | SAP object / entity | Categorized with | Catalog(s) in this template | Levels used | Mandatory? | Who sets it | Reporting use | Standard vs extension | Status |
|---|---|---|---|---|---|---|---|---|---|
| Chat | Chat Interaction / Chat activity (object type 1976) | Service catalog (Session Information "Category and sub-category", SG Nov p.432) | Contact Reasons (UC_CR) | 1 (proposal) | Yes for Z_CSR (target) | Agent, during or at end of chat | R1, R2, R4 contact reasons by channel | Standard | Proposal; chat itself only if the client licenses chat |
| Case | Case (object type 2886), case type Z-codes | Service catalog linked to case type (SG Nov p.475) | Billing & Payments, Customer & Account, Metering & Field, Regulatory | 3 used, 4 allowed | Yes (save blocked without category, target) | Agent; `<customer portal>` form; email-to-case via case type; later ML/GenAI | SLA, routing, case volumes, ML training | Standard | Typical (catalog family and L1). ZCMP catalog [confirm] |
| Letter interaction | Letter Interaction (not a catalog object type) | **Not a service catalog** (not in SG Nov p.899 list). Categorize the linked case instead. Optional extension field with custom code list [verify in tenant] | None directly. Case catalogs via the case | n/a | No (on the letter). Yes on the case | Agent (on the case) | Case reports; letter volumes from S/4 correspondence history | Standard for case; extension for any letter field | Proposal. Inbound option A, B or C [confirm] |
| Phone interaction | Live CTI call in agent desktop, Phone (object type 86) | Service catalog (Session Information panel) | Contact Reasons (UC_CR) | 1 (proposal) | Yes for Z_CSR (target, test SC-PI-03) | Agent at wrap-up. Optional: from IVR via extension [verify in tenant] | R1-R4 | Standard; CAD-driven category would be extension | Proposal |
| Phone call | Phone Call activity (object type 86) | Service catalog (same as phone interaction) **plus** Call Result code list (SG Nov p.1032 §53.1.1) | Contact Reasons (UC_CR) | 1 (proposal) | Category yes for Z_CSR; Call Result [confirm] | Agent (Log Call, wrap-up); optional job (9.7) | R1-R4; call result counts | Standard (catalog, call results); extension fields ZIL_IDCHK / ZIL_OUTCOME (examples) | Proposal; call result list [confirm] |

Short answer for each object:
- **Chat, Phone interaction, Phone call:** use the one-level "Contact Reasons" catalog, flagged for Phone and Chat (and Email).
- **Case:** use the four case catalogs, one per group of case types, linked in the case type while it is a draft.
- **Letter interaction:** SAP does not list it as a catalog object type. Categorize the case that the letter belongs to.

---

## 3. Catalog model

### 3.1 Two catalog families

The template uses two families of catalogs:

| Family | Purpose | Used on | Levels |
|---|---|---|---|
| A. Case catalogs (4) | Why the case exists. Drives service level, routing, case reporting and ML. | Case only | 3 used (4 allowed) |
| B. Contact Reasons (1) | Why the customer contacted the utility, even when no case is created. | Phone, Chat, Email (In-person only if SAP allows, [verify in tenant]) | 1 |

Reasons for two families:
- The case catalogs are detailed. Agents need speed on a live call. A short list of 10-15 reasons is faster.
- Contacts and cases can still be compared, because each contact reason maps to case-catalog level 1 IDs.
- If more than one catalog is flagged for Phone or Chat, the agent must first pick a catalog from a drop-down (Service Category Catalog Selection app, SG Nov p.301 §13.2.5). Only **one** catalog should be flagged for Phone and Chat. So the case catalogs are flagged for **Case only**.

Alternative: some clients prefer a single consolidated catalog of interaction reasons and case categories with two levels. This is decision SC-D01.

### 3.2 Catalog headers and ID convention

The prefixes and header IDs below are a **proposal [confirm]**. Replace `UC_` with the client prefix before the first import. The case types are **example case types – adapt to the client**.

| Catalog ID (proposal) | Catalog name | Prefix | Entities (object types) | Example case types – adapt to the client |
|---|---|---|---|---|
| UC_BP | Billing & Payments | BP | Case (2886) | ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZTPJ, ZBPM |
| UC_CA | Customer & Account | CA | Case (2886) | ZMOV, ZACC, ZCMP (additional, see 3.5) |
| UC_MF | Metering & Field | MF | Case (2886) | ZMTR, ZFLD, ZNSV, ZINC |
| UC_RG | Regulatory | RG | Case (2886) | ZWQL, ZBKF (water example), ZCMP (primary, see 3.5) |
| UC_CR | Contact Reasons | CR | Phone (86), Chat (1976), Email (39) | none |

ID rules:
- Category ID = prefix + "_" + level-1 code + "_" + level-2 code + "_" + level-3 code. Example: BP_ADJ_LEAK.
- Upper case letters, digits and underscore only.
- Every level-1 has one "Other" child: `<L1>_OTH`.
- IDs are never reused, even after deactivation.
- Maximum ID length is not stated in the SAP guides **[verify in tenant]**.
- The "Catalog Display ID" must be the same in DEV, TEST and PRD (SG Nov p.1062 §56.5.7).

### 3.3 Case catalog tree

Legend for the Status column:
- **Typical** = used in a real utility design. Confirm with the client in `<project BPD: case management>`.
- **Typical (rule)** = follows the design rule "one `_OTH` per level 1" (3.6).
- **Example** = a commodity example. Keep or replace.
- **Proposal** = recommended starting point. The client must confirm before import.
- **Conditional** = only if a named condition is met.

The column "Applies to" shows **All commodities** or **Water example – replace for electricity or gas**. Record the source (workshop, BPD) of each row in the client workbook.

#### 3.3.1 Billing & Payments (UC_BP)

| L1 | L1 name | L2 | L2 name | Status | Applies to |
|---|---|---|---|---|---|
| BP_BILL | Bill inquiry | BP_BILL_EXPL | Explain bill / charges | Proposal | All commodities |
| | | BP_BILL_COPY | Copy of bill | Proposal | All commodities |
| | | BP_BILL_OTH | Other bill inquiry | Typical (rule) | All commodities |
| BP_HBL | High bill | BP_HBL_INV | High bill investigation | Proposal | All commodities |
| | | BP_HBL_OTH | Other high bill | Typical (rule) | All commodities |
| BP_ADJ | Adjustments | BP_ADJ_LEAK | Leak adjustment | Typical | All commodities (mainly water) |
| | | BP_ADJ_FROZEN | Frozen / burst pipe | Example | Water example – replace for electricity or gas |
| | | BP_ADJ_XMTR | Cross-meter / wrong premise | Typical | All commodities |
| | | BP_ADJ_EST | Estimated read correction | Typical | All commodities |
| | | BP_ADJ_FEE | Fee waiver | Typical | All commodities |
| | | BP_ADJ_COURT | Courtesy credit | Typical | All commodities |
| | | BP_ADJ_OTH | Other adjustment | Typical (rule) | All commodities |
| BP_PAY | Payments | BP_PAY_MISS | Payment not posted | Proposal | All commodities |
| | | BP_PAY_PLEDGE | Agency pledge | Proposal | All commodities |
| | | BP_PAY_OTH | Other payment | Typical (rule) | All commodities |
| BP_ARR | Payment arrangement | BP_ARR_REQ | Arrangement request | Proposal | All commodities |
| | | BP_ARR_APPR | Arrangement approval | Proposal | All commodities |
| | | BP_ARR_ASSIST | Bill assistance (from portal form) | Proposal [category to confirm] | All commodities |
| | | BP_ARR_OTH | Other arrangement | Typical (rule) | All commodities |
| BP_COL | Collections / disconnection | BP_COL_HOLD_MED | Medical hold | Typical | All commodities |
| | | BP_COL_HOLD_DISP | Dispute hold | Typical | All commodities |
| | | BP_COL_RECON | Reconnection | Typical | All commodities |
| | | BP_COL_OTH | Other collections | Typical (rule) | All commodities |
| BP_TPJ | Third party | BP_TPJ_OTH | Other third party | Typical (rule); ZTPJ may become category + status [confirm] | All commodities |

Note: the parent BP_ADJ should not be selectable on its own if the case type requires a leaf. Whether SCv2 can force a leaf is **[verify in tenant]** (see 3.6).

#### 3.3.2 Customer & Account (UC_CA)

| L1 | L1 name | L2 | L2 name | Status | Applies to |
|---|---|---|---|---|---|
| CA_MOV | Start / stop / transfer | CA_MOV_IN | Move in / start | Typical | All commodities |
| | | CA_MOV_OUT | Move out / stop | Typical | All commodities |
| | | CA_MOV_XFER | Transfer | Typical | All commodities |
| | | CA_MOV_OTH | Other move | Typical (rule) | All commodities |
| CA_ACC | Account maintenance | CA_ACC_NAME | Name change | Typical | All commodities |
| | | CA_ACC_DECEASED | Deceased customer | Typical | All commodities |
| | | CA_ACC_BANKR | Bankruptcy | Typical | All commodities |
| | | CA_ACC_OTH | Other account | Typical (rule) | All commodities |
| CA_CMP | Complaint | CA_CMP_STAFF | Employee / staff conduct | Typical | All commodities |
| | | CA_CMP_SERVICE | Service complaint | Typical | All commodities |
| | | CA_CMP_REGUL | Regulator-referred | Typical | All commodities |
| | | CA_CMP_BILL | Billing complaint | Proposal | All commodities |
| | | CA_CMP_COL | Collections / disconnection complaint | Proposal | All commodities |
| | | CA_CMP_CREW | Field crew conduct | Proposal | All commodities |
| | | CA_CMP_RESTORE | Property restoration | Proposal | All commodities |
| | | CA_CMP_WQ | Water quality complaint | Example | Water example – replace for electricity or gas (e.g. power quality, gas pressure) |
| | | CA_CMP_METER | Meter / AMI complaint | Proposal | All commodities |
| | | CA_CMP_POLICY | Policy complaint | Proposal | All commodities |
| | | CA_CMP_PORTAL | Portal / IVR complaint | Proposal | All commodities |
| | | CA_CMP_CLAIM | Damage claim (to risk management) | Proposal | All commodities |
| | | CA_CMP_OTH | Other complaint | Typical (rule) | All commodities |
| CA_CPL | Compliment | CA_CPL_OTH | Compliment | Typical (rule) | All commodities |
| CA_INF | General information | CA_INF_SLCOVER | Service-line cover programme | Conditional (only if the utility offers such a programme) | All commodities (if offered) |
| | | CA_INF_OTH | Other information | Typical (rule) | All commodities |

Note: complaint lists vary by client. This template has 3 typical complaint categories and 9 proposals. Decide with the client (SC-D05).

#### 3.3.3 Metering & Field (UC_MF)

| L1 | L1 name | L2 | L2 name | L3 | Status | Applies to |
|---|---|---|---|---|---|---|
| MF_MTR | Meter / AMI | MF_MTR_READ | Meter read | | Typical | All commodities |
| | | MF_MTR_TEST | Meter test | | Typical | All commodities |
| | | MF_MTR_AMIALERT | AMI alert | | Typical | All commodities |
| | | MF_MTR_EXCH | Meter exchange | MF_MTR_EXCH_W1, _W2 … (one per AMI wave, deactivated after the wave, never reused) | Typical | All commodities |
| | | MF_MTR_OTH | Other meter | | Typical (rule) | All commodities |
| MF_FLD | Field service | MF_FLD_LEAK | Leak (customer side / meter) | | Example | Water example – replace for electricity or gas |
| | | MF_FLD_PRESSURE | Low / high pressure | | Example; boundary to RG_WQL_FLOW [confirm] | Water example – replace for electricity or gas |
| | | MF_FLD_TURNON | Turn on | | Typical | All commodities |
| | | MF_FLD_REWORK | Rework / revisit | | Typical | All commodities |
| | | MF_FLD_OTH | Other field | | Typical (rule) | All commodities |
| MF_NSV | New service | MF_NSV_NSI | New service installation | | Typical | All commodities |
| | | MF_NSV_DEMO | Demolition / service removal | | Typical | All commodities |
| | | MF_NSV_FLOWTEST | Flow test (new service) | | Example | Water example – replace for electricity or gas |
| | | MF_NSV_HYDRANT | Hydrant (new service) | | Example | Water example – replace for electricity or gas |
| | | MF_NSV_<xx> | Further new service categories from `<project BPD: new service>` | | Proposal | All commodities |
| | | MF_NSV_OTH | Other new service | | Typical (rule) | All commodities |
| MF_INC | Main break / outage | MF_INC_MAIN | Main break | | Example | Water example – replace for electricity or gas |
| | | MF_INC_NOWATER | No water | | Example | Water example – replace for electricity or gas |
| | | MF_INC_PLANNED | Planned outage | | Typical (SL-STD) | All commodities |
| | | MF_INC_HYDRANT | Hydrant incident | | Example | Water example – replace for electricity or gas |
| | | MF_INC_OTH | Other incident | | Typical (rule) | All commodities |

Note: copy the names of the further new service categories (MF_NSV_<xx>) from the client's new service process into the workbook before import.

Electricity or gas (examples only, not SAP content, confirm with the client): replace MF_FLD_LEAK and MF_FLD_PRESSURE with, for example, "Meter base / service drop" (electricity) or "Appliance relight / meter set" (gas). Replace the MF_INC water rows with, for example, "Power outage", "Partial outage", "Streetlight out" (electricity) or "Supply interruption" (gas).

#### 3.3.4 Regulatory (UC_RG) – Water example – replace for electricity or gas

This whole catalog is a **water example**. The S/4 notification codes (ZW1-ZW4) are water-quality codes from the water example.

| L1 | L1 name | L2 | L2 name | S/4 code (water example) | Status |
|---|---|---|---|---|---|
| RG_WQL | Water quality | RG_WQL_TASTE | Taste / odour | ZW1 | Example |
| | | RG_WQL_COLOR | Colour | ZW2 | Example |
| | | RG_WQL_FLOW | Flow / pressure test (customer request) | ZW3 | Example; SL-STD [confirm] |
| | | RG_WQL_ILLNESS | Illness reported | ZW4 | Example; restricted visibility |
| | | RG_WQL_FLUSH | Flushing request | ZW2 | Example |
| | | RG_WQL_CLOUDY | Cloudy / air in water | [confirm] | Proposal |
| | | RG_WQL_PARTICLE | Particles | [confirm] | Proposal |
| | | RG_WQL_OTH | Other water quality | [confirm] | Typical (rule) |
| RG_BKF | Backflow / cross-connection | RG_BKF_TEST | Backflow test | — | Example |
| | | RG_BKF_DISPUTE | Backflow dispute | — | Example |
| | | RG_BKF_OTH | Other backflow | — | Typical (rule) |
| RG_LCR | Lead service line (LCRR) | RG_LCR_INQ | Lead line inquiry | — | Example |
| | | RG_LCR_MATERIAL | Service line material | — | Example |
| | | RG_LCR_OTH | Other lead line | — | Typical (rule) |

A determination copies the S/4 code into a case field (for example "WQ code"). The mechanism (determination or autoflow) is **[verify in tenant]**. If the old CRM system holds water-quality questions in a classification, do not rebuild it. Put the questions in a case form (for example Z_FRM_WQ).

Note: backflow lists vary by client (for example test notice question, test submission, new device, violation report, termination dispute). Decide with the client (SC-D04).

Electricity or gas: replace UC_RG with the client's regulatory and safety topics. Typical examples (not SAP content; confirm with the client):
- Electricity: power quality (voltage, flicker), downed line or tree near line (safety), streetlight, solar / net metering application.
- Gas: gas leak or odour (emergency; often handled first by an emergency line), carbon monoxide concern, safety inspection, low pressure.
- Define the client's own S/4 notification codes. Do not reuse ZW1-ZW4.

### 3.4 Contact Reasons catalog (UC_CR)

One level, 15 IDs. Status: **proposal** for confirmation in `<project BPD: inbound contacts>`.

| ID | Name (agent text) | Maps to case-catalog L1 | Note template | Applies to |
|---|---|---|---|---|
| CR_BILL | Bill question | BP_BILL | NT-BILL | All commodities |
| CR_HBL | High bill | BP_HBL | NT-HBL | All commodities |
| CR_PAY | Payment or payment plan | BP_PAY, BP_ARR | NT-PAY | All commodities |
| CR_COL | Disconnection or reconnection | BP_COL | NT-COL | All commodities |
| CR_ADJ | Adjustment or refund | BP_ADJ | NT-ADJ | All commodities |
| CR_MOV | Start, stop or transfer service | CA_MOV | NT-MOV | All commodities |
| CR_ACC | Change of customer data | CA_ACC | NT-ACC | All commodities |
| CR_INC | Leak, main break or no water | MF_INC | NT-INC | Water example – replace for electricity or gas (e.g. "Outage or safety") |
| CR_FLD | Field visit | MF_FLD | NT-FLD | All commodities |
| CR_MTR | Meter or usage data | MF_MTR | NT-MTR | All commodities |
| CR_WQL | Water quality | RG_WQL, RG_LCR | NT-WQL | Water example – replace for electricity or gas (e.g. "Power quality", "Gas safety") |
| CR_NSV | New service or backflow | MF_NSV, RG_BKF | NT-NSV | All commodities (backflow part is a water example) |
| CR_POR | Customer portal (`<customer portal>`) | no case match (new) | NT-POR | All commodities |
| CR_CMP | Complaint | CA_CMP | NT-CMP | All commodities |
| CR_OTH | Other | CA_INF | NT-OTH | All commodities |

Open points:
- Vendor calls, wrong numbers and silent calls have no reason. Proposal: add **CR_NOSVC "No service contact (wrong number, silent, vendor)"** so these do not inflate CR_OTH. [confirm] (SC-D07)
- If the client wants category **and** sub-category on every interaction, a one-level catalog cannot hold this. See SC-D01.
- The CR list follows case L1 names so contacts and cases can be compared.

### 3.5 Case type to catalog assignment

Example case types – adapt to the client.

| Case type (example) | Catalog | Note |
|---|---|---|
| ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZTPJ, ZBPM | UC_BP | ZHBL may become a category under ZBIL; ZTPJ may become a category plus a status [confirm] |
| ZMOV, ZACC | UC_CA | |
| ZMTR, ZFLD, ZNSV, ZINC | UC_MF | |
| ZWQL, ZBKF (water example) | UC_RG | Replace for electricity or gas with the client's safety / regulatory case types |
| ZCMP | Primary UC_RG, additional UC_CA | Some project notes name a "multiple catalogs per case type" feature (April 2026 release). It is not in the SG text read: **[verify in tenant]**. Without it, use one catalog (SC-D03) |

Often not yet assigned: "Claim", "Bill correction request" and "Budget billing request". See SC-D06.

### 3.6 Design rules

Design rules and the SAP restrictions:
1. No overlap between categories at one level. Each contact fits one place.
2. One `_OTH` per level-1. If an `_OTH` category is used for more than 5 % of records, the catalog has a gap and must be reviewed.
3. Names are agent-friendly words. No personal data in names or descriptions.
4. Level 3 is used only where it changes routing, service level, approval or reporting.
5. Every category is covered by a service level / routing row, or falls to the catch-all on purpose. Each new category needs new rows.
6. IDs never change and are never reused. Deactivation is final (SG Nov p.496-497).
7. Catalogs are built and activated **before** case types (SG Nov p.475).
8. One import file is used for DEV, TEST and PRD, so IDs match (SG Nov p.1062).
9. Write clear descriptions (up to 500 characters) for every category. SG Nov says catalog and category descriptions are the primary source for AI category prediction (SG Nov p.563 §28.4.1; p.704 §35.2.8.1).
10. Translation into other languages (for example Spanish) only if required (SG Nov p.498-499 §22.3 gives the method).
11. Forcing the lowest level (leaf) needs custom logic, if supported. **[verify in tenant]**
12. Restricted categories (illness, executive, regulator-referred) should be visible only to the specialist team and customer service management. The SAP guides do not describe category-level visibility. **[verify in tenant]**
13. Only one open case per premise and case category. A new contact joins the existing case (typical rule). The mechanism is **[verify in tenant]**.

### 3.7 Governance and change control

| Item | Rule | Source |
|---|---|---|
| Owner | Customer service process owner, with the SCv2 administrator | Typical practice |
| BPD owner | `<project BPD: case management>` owns case catalogs and categories (up to 4 levels). `<project BPD: inbound contacts>` owns contact reasons and interaction capture | Client decision |
| Change request | Every new or changed category is a change request. It must name the impact on service level, routing, analytics and ML | Typical practice |
| Workbook | One master workbook: ID, name, description, level, parent, entities, case types | Typical practice |
| Quarterly review | Check `_OTH` use (> 5 %), unused categories, and categories with fewer than 500 cases | Typical practice |
| ML impact | If the catalog changes, map new category IDs to old ones and retrain the Case Categorization model (Download Mapping / upload) | SG Nov p.671-672 §35.1.1 |
| Migration | CRM categorisation codes map to SCv2 IDs. Unmapped codes go to `…_OTH` | Typical practice |
| Change history | Change history covers "Service Catalogs" and "Service Categories" | SG Nov p.941 §47.2 |
| Freeze | Freeze the tree before activation in PRD. After activation only additions and deactivations are possible | SG Nov p.497 |

---

## 4. Shared prerequisites (all objects)

1. **Business service on roles.** Add business service "Service Catalog" (technical service sap.crm.service.serviceCategoryService) to the admin role and to agent roles. It has four UI apps (SG Nov p.301 §13.2.5):
   - serviceCatalogAdmin "Service Category Catalog Settings": create and manage catalogs (admin role only).
   - serviceCatalogClassification "Service Category Catalog": configure catalog classifications (admin role only).
   - serviceCategoryPath "Service Category Path": view the category path on a case, phone call or chat (all agents).
   - serviceCatalogSelection "Service Category Catalog Selection": pick a catalog in interaction dialogues (all agents).
   - "Service Catalog" is assigned by default (non-mandatory) to a new business role (SG Nov p.273).
2. **Catalog workbook signed off** by the owners of `<project BPD: case management>` (case) and `<project BPD: inbound contacts>` (contact reasons).
3. **Import template** exported from the tenant (Data Import, entities Service Catalog and Service Category) (SG Nov p.826 §45.7).

### 4.1 Common steps: create a catalog (manual)

Path: **User Menu > System Settings > All Settings > Service Catalogs > Catalog Definition** (SG Nov p.496 §22.1).
1. Select Create. Enter Name, ID and Description. Save.
2. Select or edit the entities to use the catalog with (case, email, chat, phone call).
3. Select Add Parent Category. Enter Name, ID, Description.
4. In the Action column, select Add Subcategory. Repeat to level 4 at most.
5. Check every ID. It cannot be changed later.
6. Optional: Translate toggle, select the language, enter name and description (SG Nov p.498 §22.3).
7. Select Activate in the catalog header. After this, agents can assign categories on the chosen entities (SG Nov p.497).

### 4.2 Common steps: load a catalog by import (preferred)

Tip from SAP: export a spreadsheet template, build the tree, import (SG Nov p.497). Use Data Import so IDs match in all tenants.
1. Data Import supports Service Catalog and Service Category for Create, Update-Complete Entity, Simulation and Export. Not Update-Root or Initial Load (SG Nov p.826 §45.7).
2. Fill the **Service Catalog** root file (SG Nov p.899 §45.7.20.2.1):

| Column | Example value |
|---|---|
| external_key | e.g. CAT_BP |
| Catalog ID | unique technical ID [verify in tenant format] |
| Catalog Display ID | UC_BP (same in all tenants; use the client prefix) |
| Catalog Name | Billing & Payments |
| Catalog Description | plain text, up to 500 characters (AI source) |
| Use Images | false |
| Catalog Status | code from the status file |
| Object Types Supported | "2886" for case catalogs; "86";"1976";"39" for UC_CR |

3. Fill the **Service Category** root file (SG Nov p.896-897 §45.7.19.2.1):

| Column | Rule |
|---|---|
| parent_external_key | external_key of the parent; blank at top level |
| external_key | unique for every record |
| Catalog Display ID | required, e.g. UC_BP |
| Category Display ID | required, e.g. BP_ADJ_LEAK |
| Image URL | blank |
| Category Name | required; stored as English |
| Category Description | plain text |
| Category Status | code from the status file |
| Parent Category Display ID | blank for level 1 |

4. Include the translation files (Category Names, Category Descriptions; Catalog Names, Catalog Descriptions) even if empty. Subentity files must be in the package (SG Nov p.813 §45.1.2).
5. Save as UTF-8 CSV. Separator comma or semicolon.
6. Run in **Simulation Mode** first. Fix errors.
7. Import. Review in Catalog Definition. Activate.

---

## 5. Chat

### 5.1 Business use at the utility
- Customers chat from `<customer portal>` (signed in) and `<utility website>` (anonymous) through the `<CTI / contact centre provider>` chat widget. Typical design: the widget is embedded in the portal; any bot hands off to the provider queue. [confirm]
- The provider routes chats to queues (for example Customer Service, Credit & Collections, a specialist team). In this design SCv2 does not route chats.
- The agent identifies the customer by email, records the contact reason, and creates or links a case if follow-up is needed.
- **Scope:** in scope only if the client licenses chat from `<CTI / contact centre provider>`. Chat at go-live is decision SC-D10.

### 5.2 Prerequisites
1. Chat licence from `<CTI / contact centre provider>` and a connector (`<adapter>`: vendor connector or own adapter).
2. Role business service sap.crm.service.chatService with UI app chatInteraction (SG Nov p.285 §13.2.5). Add messageInteraction too.
3. Service Catalog business service on the role (section 4).
4. Catalog UC_CR built with object type Chat (1976).
5. Check early that chat records save in the tenant. If they do not, first check that chatService is on the role.

### 5.3 Configuration steps
1. **Roles.** Settings > Users and Control > Roles > Z_CSR (example agent role) and other agent roles. Add chatService with chatInteraction and messageInteraction. Add Service Catalog apps serviceCategoryPath and serviceCatalogSelection.
2. **Provider and channel.** System Settings > Agent Desktop > Live Interaction Widget Settings (SG Nov p.391 §19.1.3, p.403 §19.3.1). Use the `<CTI / contact centre provider>` provider (max. 5 providers). Add channels:
   - CHAT_PORTAL, type Chat, Identify Customer By Email (proposal), Active.
   - CHAT_WEB, type Chat, Identify Customer By Email (proposal), Active.
   - Note: the SAP channel table (SG Nov p.391; SG Jan p.299) shows Phone = Email and Chat = Phone in the "Identify Customer By" column. This looks reversed. The SAP chat sample payloads pass "Email" (SG Nov p.442-443). Proposal: Email for chat and Phone for phone. **[verify in tenant]**
3. **Content Security Policy.** Add the `<CTI / contact centre provider>` domain as a script source.
4. **Automatic activity.** System Settings > Agent Desktop > General Settings: "Create Activity from Interaction - Inbound/Outbound" on; "Open Agent Desktop" on (SG Nov p.390 §19.1.1).
5. **Events.** Map adapter events: NOTIFY (no activity), ACCEPT (creates inbound chat activity), END / UPDATEACTIVITY (uploads plain-text transcript, sets end time) (SG Nov p.442-444 §19.7.2).
6. **Catalog entity.** System Settings > All Settings > Service Catalogs > Catalog Definition > UC_CR > entities: tick Chat. Make sure **no other catalog** is flagged for Chat.
7. **Mandatory reason.** System Settings > All Settings > Extensibility > Extensibility Administration > select the service and the entity Chat Interaction > Dynamic Properties > Create > Role-Based Attributes: category "required" for Z_CSR (SG Nov p.144-146 §11.3-11.3.1). Dynamic property rules on Chat Interaction have restricted availability: open a support ticket first (SG Nov p.144 Note). See 5.6.
8. **Note types.** Decide whether chat carries the custom note types (for example ZINT / ZCST) or stays as delivered.
9. **Customer Hub quick actions** "What would you like to do?" for create case (SG Nov p.411 §19.4).
10. **Case summary source.** Chat transcript as input to the GenAI case summary.
11. **Number range** for chat.

### 5.4 Field / value table

| Field (Session Information panel, SG Nov p.432) | Value / rule | Source / basis |
|---|---|---|
| Channel | CHAT_PORTAL or CHAT_WEB | Proposal |
| Customer | Matched by email; contract account only if the provider passes custom fields (verify) | Proposal |
| Subject | Defaulted by system or typed [verify in tenant] | — |
| Category | Contact reason from UC_CR | Section 3.4 |
| Sub-category | Not used (one-level catalog) — see SC-D01 | — |
| Notes | Note template text copied from `<note template KB article>` (check if a template icon exists in Interaction Log [verify in tenant]) | Proposal |
| Linked Items | Case created or linked | SG Nov p.432 |
| Transcript | Plain text from END / UPDATEACTIVITY | SG Nov p.443 |
| CAD Custom_1-4 | Display only in live activity center | SG Nov p.443-444 |

### 5.5 Catalog assignment
- Catalog: UC_CR, object type Chat (1976) (SG Nov p.899).
- If two or more catalogs are flagged for Chat, the agent must choose one (serviceCatalogSelection, SG Nov p.301). Flag only UC_CR.

### 5.6 Mandatory and validation rules
- Target: a chat cannot be saved without a contact reason for role Z_CSR.
- Tool: Dynamic Property Rules on entity Chat Interaction (field attribute "required") (SG Nov p.144-146 §11.3). Restricted availability: needs a support ticket (SG Nov p.144 Note; only Visit and Key Account Plan are marked unrestricted).
- Limits (SG Nov p.144-146): rules do not apply to the multi-entity interaction log; max. 30 rules per entity; rules do not work in OWL (SAP suggests validations there).
- Alternative: custom logic Validation on Chat Interaction (SG Nov p.139 §11.2.7). Restricted availability; needs a support ticket (SG Nov p.139 §11.2.7). How to create it: SG Nov p.112 §11.2.1.
- Whether "required" works in the agent desktop Session Information panel is **[verify in tenant]** (KBA 3573613 warns that Interaction Log form changes may not apply to widget interactions). Test SC-CH-03.
- Fallback: report R4 "Contacts without a reason", target below 5 % (proposal).

### 5.7 Automation
- ACCEPT creates the chat activity automatically (SG Nov p.443).
- Only accepted chats create activities. Missed or abandoned chats are in the provider reports only.
- The SAP guide does **not** say the chat category copies into a case created from Linked Items **[verify in tenant]**. If not, the agent sets the case category separately.
- The widget cannot set the category via CAD in the standard. CAD fields are display only (SG Nov p.443-444). Setting it from the provider would be an extension **[verify in tenant]**.
- AI case categorization works for cases created from chat (SG Nov p.674 §35.1.1.5).
- After hours: bot or "leave a message" → email → case (project design).

### 5.8 Reporting
- R1 Contacts per day by channel; R2 Contact reasons by channel; R3 Contacts per agent; R4 Contacts without a reason (project contact reporting design).
- Chat and SMS may share one object in reporting **[verify in tenant]**. Category level 1 is the reported field.
- Data source with category for chat: **[verify in tenant]**.

### 5.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-CH-01 | Send a chat from the dummy adapter (CHAT_PORTAL). Agent accepts. | Inbound chat activity is created with start time and external reference. No error. |
| SC-CH-02 | In Session Information, open Category. | Only UC_CR reasons show. No catalog drop-down appears. |
| SC-CH-03 | Try to end and save the chat with no reason as Z_CSR. | Save is blocked. If not blocked, the chat appears in R4. |
| SC-CH-04 | Pick CR_HBL. Create a case from Linked Items. | Case is linked. Case category is empty or copied — record which [verify in tenant]. |
| SC-CH-05 | Send END with transcript. | Plain-text transcript is on the chat timeline. |
| SC-CH-06 | Run R2 for the test day. | The chat appears under CR_HBL, channel Chat. |

Also run the project's chat test cases.

### 5.10 Open decisions
SC-D01 (levels), SC-D02 (mandatory method), SC-D08 (category copy to case), SC-D10 (chat at go-live), note types on chat.

### 5.11 References
SG Nov p.285, p.301 §13.2.5; p.390-391 §19.1.1-19.1.3; p.403 §19.3.1; p.431-432 §19.6; p.442-444 §19.7.2; p.144-146 §11.3; p.139 §11.2.7; p.496-497 §22; p.899 §45.7.20.2.1; p.674 §35.1.1.5. Project: `<project Configuration Guide: agent desktop and channels>`; `<project contact reporting design>`.

---

## 6. Case

### 6.1 Business use at the utility
- The case is the main work object. Its category drives the service level (SL-xxx), routing to team, reporting and later ML categorisation.
- Cases are created by agents, by `<customer portal>` forms (case type and category from the form), and by email-to-case (case type per mailbox).

### 6.2 Prerequisites
1. Case catalogs UC_BP, UC_CA, UC_MF, UC_RG imported and **active**, object type Case (2886).
2. Status schemas built (`<project Configuration Guide: case management>`).
3. Case types in **draft**. The catalog must be picked while the case type is a draft (SG Nov p.475, p.490).
4. Service levels defined. Examples: SL-STD, SL-URG, SL-REG, SL-FIN, SL-FLD, SL-STD-H.

### 6.3 Configuration steps
1. **Catalogs.** Load the four case catalogs by import (section 4.2). Object Types Supported = "2886" only. Activate.
2. **Case type.** System Settings > All Settings > Cases > Case Types. Copy a template. Enter the Z-code (up to 4 characters) (SG Nov p.474-475 §21.1.1).
3. Step 12 of the case type setup: "(Optional) Select a service catalog for the case type." Pick the catalog from 3.5. Only catalogs set up for cases are offered (SG Nov p.475).
4. For ZCMP: primary UC_RG; add UC_CA as additional catalog only if the tenant offers it **[verify in tenant]**.
5. Activate the case type.
6. **Service level determination.** System Settings > All Settings > Cases > Service Level Determination. Adapt Columns (up to 15 columns incl. result). Rows are AND within a row, evaluated top to bottom, first match wins. Activate (SG Nov p.481-484 §21.1.7). Whether category columns are offered is **[verify in tenant]**. Example rows:

| Row | Case type (example) | Category / condition | Result (example) |
|---|---|---|---|
| 1 | ZINC | MF_INC_PLANNED | SL-STD |
| 2 | ZINC | * | SL-URG |
| 3 | ZWQL (water example) | RG_WQL_ILLNESS | SL-URG |
| 3a | ZWQL (water example) | Priority Immediate | SL-URG |
| 4 | ZCOL | Reconnection (BP_COL_RECON) + Immediate | SL-URG |
| 4a | ZWQL (water example) | RG_WQL_FLOW | SL-STD [confirm] |
| 5 | ZWQL / ZCMP / ZBKF | * | SL-REG |
| 6 | ZADJ | * | SL-FIN |
| 7 | ZFLD / ZMTR / ZNSV | Immediate | SL-URG |
| 8 | ZFLD / ZMTR / ZNSV | * | SL-FLD |
| 9 | * | Urgent | SL-STD-H |
| 10 | * | * (catch-all) | SL-STD |

   Rows 3, 3a, 4a and 5 use water example case types. For electricity or gas, replace them with the client's safety and regulatory case types. Safety cases (for example downed line, gas odour) usually get the most urgent service level.
7. **Routing to team.** Case Routing to Team decision table with case type, category, division, language and account class (SG Nov p.483-484 §21.1.9).
8. **Determination of the S/4 code (water example).** Copy the S/4 code (ZW1-ZW4) from the RG_WQL L2 into a case field (for example "WQ code"). Mechanism **[verify in tenant]**.
9. **Email-to-case.** Email > Channel Settings: Object = Case, Case Type and Default Account per mailbox (SG Nov p.399, p.408 §19.3.8.1). Limit 20 email channels per tenant. The catalog comes from the case type.
10. **Mandatory category.** See 6.6.
11. **Note templates.** Case-note templates, for example 15 templates NT-BILL … NT-OTH (Response Template / Case / Note) (SG Nov p.383-384 §18.3-18.4). The Feature Activation Hub switch is irreversible.
12. **Optional AI (after go-live).** System Settings > All Settings > AI Configuration > Predictive AI > Case Categorization (SG Nov p.670-671 §35.1.1.1-35.1.1.2). Or Business Information Extraction with classes Category Level 1-4 (SG Nov p.704 §35.2.8.1).

### 6.4 Field / value table

| Field | Rule | Source / basis |
|---|---|---|
| Case Type | Z-code (example list in 3.5) | Client decision |
| Category Level 1 (ID / Display ID) | Required | SG Nov p.844 |
| Category Level 2 | Required (target: lowest level) | Proposal |
| Category Level 3 | Only MF_MTR_EXCH_Wn (example) | Proposal |
| Category Level 4 | Not used | Proposal |
| Priority | Used by SLA rows 3a, 4, 7, 9 | Section 6.3 |
| Service Level | Set by determination | Section 6.3 |
| WQ code (water example) | From RG_WQL L2 | Section 3.3.4 |
| Source / channel | Phone, Email, Walk-in, Portal … (values to verify: Walk-in, Social media, SMS) | [verify in tenant] |

### 6.5 Catalog assignment
- One catalog per case type (see 3.5). SAP text says "a service catalog" (singular).
- Catalog must exist and be active before the case type, and must be set while the case type is a draft.

### 6.6 Mandatory and validation rules
- Target: save validation blocks a case without category / sub-category.
- The SAP guides do not describe a standard "category mandatory" switch on the case type **[verify in tenant]**.
- Options: Dynamic Property Rules ("required") on Case. Case is a supported entity, with restricted availability (support ticket) (SG Nov p.144). Or custom logic Validation on Case (restricted, support ticket) (SG Nov p.139 §11.2.7; steps p.112 §11.2.1). Whether the category fields can be selected in the rule is **[verify in tenant]**.
- Leaf-only selection (e.g. BP_ADJ not allowed alone): only by custom logic, if supported **[verify in tenant]**.

### 6.7 Automation
- SLA and routing by decision tables (6.3 steps 6-7).
- `<customer portal>` forms create the case with case type and category from the form. Confirm case type and category per form with the client [confirm].
- Case Categorization ML: needs at least 1,000 categorized cases plus 500 per category value; readiness report first; up to 4 levels; default confidence 60; predicts only for cases created after activation (SG Nov p.669-674). Not at go-live.
- GenAI Business Information Extraction: short samples up to 150 characters, format "Catalog ID#Category ID" (SG Nov p.704). Note: SG Jan uses "-" (SG Jan p.550). Check the separator in the tenant.
- One open case per premise and category (typical rule) — mechanism [verify in tenant].

### 6.8 Reporting
- Case volumes by Category Level 1 and 2, by case type, by service level.
- R6 Cases per agent (standard story copy).
- SAP describes standard stories for cases and emails only [verify in tenant].
- Stories are not transported; rebuild in PRD.

### 6.9 Test cases (add to the project case management tests)

| ID | Steps | Expected result |
|---|---|---|
| SC-CS-01 | Create case type ZADJ in draft. Open the catalog field. | Only case catalogs are offered. UC_CR is not offered. |
| SC-CS-02 | Create a ZADJ case. Open Category. | Only Billing & Payments categories show. SL-FIN (example) is set. |
| SC-CS-03 | Create a ZINC case with MF_INC_PLANNED. | SL-STD (row 1 before row 2). |
| SC-CS-04 | Water example: create a ZWQL case with RG_WQL_ILLNESS. | SL-URG; WQ code = ZW4. |
| SC-CS-05 | Save a case with no category as Z_CSR. | Save is blocked (if the chosen method works). |
| SC-CS-06 | Deactivate a test category in DEV. | Category no longer selectable; cannot be re-activated (SG Nov p.497). Record what existing cases show [verify in tenant]. |
| SC-CS-07 | Import the same catalog file in TEST. Transport case type ZADJ by change project. | Case type in TEST finds UC_BP by display ID. |
| SC-CS-08 | Create ZCMP. Check catalogs offered. | RG categories; CA categories only if additional catalogs work. |

### 6.10 Open decisions
SC-D03 (ZCMP catalog), SC-D04 (regulatory extras, low-pressure boundary), SC-D05 (complaints), SC-D06 (claim, bill correction, budget billing), SC-D02 (mandatory method), SC-D16 (ZHBL / ZTPJ).

### 6.11 References
SG Nov p.474-475 §21.1.1; p.481-484 §21.1.7-21.1.10; p.489-490 §21.3.2.1; p.496-499 §22; p.669-674 §35.1.1; p.704 §35.2.8.1; p.844 §45.7.5.3.1; p.1062 §56.5.7. SG Jan p.367, p.381-382, p.388-391. Project: `<project Configuration Guide: case management>`; `<project BPD: case management>`; `<project BPD: regulatory>`.

---

## 7. Letter interaction

### 7.1 Business use at the utility
- **Outbound letters:** in this design S/4HANA produces all letters and bills. SCv2 sends emails only. An SCv2 outbound letter interaction is **not used** when SAP Document Presentment by OpenText is not licensed (SAP: outbound letters are created with it, SG Nov p.406). The agent requests a letter from the case through `<letter request integration>`; S/4 sends it; history shows on the contract account Correspondence tab.
- **Inbound letters:** decide with the client.
  - Option A (recommended): scan as PDF and attach as an attachment type (for example ZCOR) to the case.
  - Option B: letter interaction created by a scanning API. Needs a capture product, an API build, and the letter interaction service and app on roles.
  - Option C: the agent creates the letter interaction by hand in the case detail view by attaching the scanned image. SAP describes this: "you can create a new letter interaction in case detail view by attaching a scanned image" (SG Nov p.406 §19.3.7). No API is needed. Needs the letter interaction service and app on roles.
- If the client wants letter contacts counted as interactions, option C fits, not option A. See SC-D09.

### 7.2 Can a service catalog be used on a letter interaction?

**No, not as documented.** The catalog field "Object Types Supported" lists only Case 2886, Phone 86, Chat 1976 and Email 39 (SG Nov p.899 §45.7.20.2.1; SG Jan p.705). The Letter Interaction sections do not mention categories or catalogs (SG Nov p.406-407 §19.3.7; SG Jan p.313 §18.3.6). Letter Interaction is also not a Dynamic Property entity (SG Nov p.144) and not a custom logic entity (SG Nov p.139). It **is** a code list restriction entity (SG Nov p.152), so it has some code fields [verify which in tenant].

**Standard way to categorize a letter:**
1. Categorize the **case** the letter belongs to, with the case catalogs. SAP states "You can create new cases based on incoming letter interactions" (SG Nov p.406-407).
2. For outbound letters, the letter type (`<letter types>`, mapped to S/4 correspondence types by a value mapping) is the category of the letter.
3. Only if the client needs a contact reason on the letter itself (option B or C): add an extension field "Contact reason" with a custom code list holding the CR_ values (SG Nov p.150 §11.6). Whether extension fields can be added to Letter Interaction is **[verify in tenant]**.

### 7.3 Prerequisites (option B or C)
1. Option B only: scanning / capture product and API build.
2. Role: Settings > Users and Control > Roles > add the letter interaction business service and letter interaction app (SG Nov p.402 §19.1.10, p.406-407 §19.3.7.1). Add them only if letters are logged as interactions.

### 7.4 Configuration steps

Option A (recommended):
1. Attachment type (for example ZCOR) available on Case.
2. No letter interaction service on roles.
3. Agent creates or opens the case, attaches the scan, sets case type and category (section 6).
4. For outbound: agent uses Request Letter (`<letter request integration>`) from the case.

Option B:
1. Add letter interaction service and app to roles (7.3).
2. Build the inbound API from the scanning product (SG Nov p.406-407).
3. Optional: extension field "Contact reason" with a code list (for example ZCR_LETTER, same values as UC_CR) **[verify in tenant]**.
4. Create the follow-up case from the letter interaction and categorize the case.
5. Note types (for example ZCST, ZINT, ZMIG) only if the migration maps letter history to Letter Interaction. Check the migration design: some designs map letter history to Task.

Option C:
1. Add letter interaction service and app to roles (7.3 step 2).
2. Agent opens the case, creates the letter interaction from the case detail view and attaches the scanned image (SG Nov p.406). The exact screen path is **[verify in tenant]**.
3. Case type and category are set on the case (section 6). The letter interaction itself has no catalog.
4. Optional: extension field "Contact reason" as in option B step 3 **[verify in tenant]**.

### 7.5 Field / value table

| Field | Option A | Option B | Option C |
|---|---|---|---|
| Object | Case + attachment | Letter Interaction (API) + Case | Letter Interaction (manual, from case) + Case |
| Category | Case Category L1-L2 | Case Category L1-L2; letter: none in standard | Case Category L1-L2; letter: none in standard |
| Contact reason | Not captured for the letter | Extension field [verify in tenant] | Extension field [verify in tenant] |
| Outbound letter type | `<letter types>` → S/4 correspondence type | same | same |
| History | S/4 correspondence history (isu_c4c_v2_corresp_hist_get) | same | same |

### 7.6 Mandatory and validation rules
- The case category rules (6.6) apply.
- No rule on the letter interaction is possible with Dynamic Properties or Validations (not supported entities, SG Nov p.144, p.139).

### 7.7 Automation
- Option B: inbound API creates the letter interaction. Case creation from it is agent-driven (SG Nov p.406-407).
- Failed outbound letters: agree with the client where they show (for example a "Failed letters" view) [verify in tenant].

### 7.8 Reporting
- Inbound letters: count cases with a letter attachment, or letter interactions (option B or C) [verify data source].
- Outbound letters: S/4 correspondence reporting (correspondence documents stay in S/4).

### 7.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-LT-01 | In Catalog Definition, open the entity list for UC_CR. | Record whether Letter Interaction is offered. Expected: not offered (SG Nov p.899). |
| SC-LT-02 | Option A: create ZBIL case, attach a scanned letter, set BP_BILL_EXPL. | Case saved with category and attachment. |
| SC-LT-03 | Option A: from the case, request a letter (one example letter type). | Request sent via `<letter request integration>`; letter appears in S/4 correspondence history. |
| SC-LT-04 | Option B only: create a letter interaction via API; create a case from it. | Case linked to the letter; case category set by agent. |
| SC-LT-05 | Option C only: open a ZBIL case, create a letter interaction from the case detail view with a scanned image. | Letter interaction linked to the case; no category field on the letter; case category set. |

Also run the project's letter and output management tests.

### 7.10 Open decisions
SC-D09 (inbound option A, B or C; letter as interaction), number of letter types (`<project BPD: correspondence>`), other languages.

### 7.11 References
SG Nov p.402 §19.1.10; p.406-407 §19.3.7; p.899 §45.7.20.2.1; p.144 §11.3; p.139 §11.2.7; p.150 §11.6; p.152 §11.7. SG Jan p.313 §18.3.6; p.705. SAP release note "New Channel Type for Letter Interactions" (2025-10-04): check its effect in the tenant. Project: `<project Configuration Guide: agent desktop and channels>`; `<project BPD: correspondence>`.

---

## 8. Phone interaction (live CTI call)

### 8.1 Business use at the utility
- `<CTI / contact centre provider>` and its IVR carry the calls (`<calls per month>`). The provider does routing, IVR, recording and telephony KPIs.
- The call pops in the SCv2 agent desktop. The agent identifies the caller, records the contact reason, adds notes, and creates or links a case.

### 8.2 Prerequisites
1. Connector: `<adapter>` (vendor connector, option A) or own adapter (option B). Both usually need the provider's embeddable agent widget [verify with the provider].
2. Roles: ctiService with app cti (agents) and ctiAdmin (administrators, CTI configuration settings); phoneService (sap.crm.phoneservice.uiapp.phone); Agent Desktop; Service Catalog apps (SG Nov p.1031-1032 §53.1-53.1.2).
3. UC_CR active with object type Phone (86).

### 8.3 Configuration steps
1. **Provider.** System Settings > Agent Desktop > Live Interaction Widget Settings (SG Nov p.391 §19.1.3). Provider `<CTI / contact centre provider>`, ID CTI_CC (proposal). Note: SAP also has System Settings > All Settings > CTI > CTI Configuration (SG Nov p.1033 §53.1.3). Which one applies to the connector is **[verify in tenant]**.
2. **Channel.** Type Phone, Identify Customer By Phone (proposal; see the note in 5.3 step 2 about the SAP table) **[verify in tenant]**, Active. Channel ID CTI_VOICE or PHONE [confirm].
3. Activate Outbound Telephony (click-to-call). Call Attached Data "None" until the CAD test passes.
4. **CSP.** Add the provider domain as script source (SG Nov p.1033). A frame source entry is not in the SAP text: add it only if the widget needs it **[verify in tenant]**.
5. **General Settings.** Open Agent Desktop; Create Activity from Interaction inbound and outbound (SG Nov p.390).
6. **Caller identification.** Individual Customer, Account, Contact on; Employee, Supplier, Supplier Contact, Lead off (proposal).
7. **Catalog entity.** Catalog Definition > UC_CR > tick Phone call. No other catalog flagged for Phone.
8. **Mandatory reason.** Dynamic Property Rules on Phone Call, role Z_CSR, category required (SG Nov p.144). Restricted availability: support ticket first (SG Nov p.144 Note). Test SC-PI-03.
9. **Interaction Log extension fields (examples).** ZIL_IDCHK "Identity check" and ZIL_OUTCOME "Contact outcome" on Phone Call; mandatory for Z_CSR.
10. **Phone numbers** in E.164 (for example +1… in North America) (KBA 3705829).

### 8.4 Field / value table

| Field | Value | Source / basis |
|---|---|---|
| Category (Session Information) | UC_CR reason | SG Nov p.432; section 3.4 |
| Notes | `<note template KB article>` block copied in | Proposal |
| Identity check (ZIL_IDCHK, example) | 01 Account number and name; 02 Service address and name; 03 Security PIN or question; 04 Authorized person; 09 Not verified – information only | Proposal |
| Contact outcome (ZIL_OUTCOME, example) | 01 Resolved; 02 Case created; 03 Field visit or service order requested; 04 Transferred; 05 Callback promised; 06 Information only | Proposal |
| ANI | Caller number | Provider payload |
| CustomerID | BP number if IVR found the caller | Provider payload |
| Custom_1 | Contract account | Proposal (agree order with the provider) |
| Custom_2 | IVR intent | Proposal |
| Custom_3 | IVR authentication flag Y / N | Proposal |
| Custom_4 | Language / queue | Proposal |

CAD fields are shown as-is in the live activity center. Any other use needs an extension (SG Nov p.443-444).

### 8.5 Catalog assignment
- UC_CR, object type Phone (86) (SG Nov p.899).
- Using IVR intent (Custom_2) to pre-fill the category is not standard **[verify in tenant / extension]**.

### 8.6 Mandatory and validation rules
- Same as chat (5.6), entity Phone Call. Phone Call is a Dynamic Property entity and a custom logic entity (SG Nov p.144, p.139).
- KBA 3573613 risk: widget interactions may ignore Interaction Log form changes. Test SC-PI-03. Fallback: R4.

### 8.7 Automation
- NOTIFY: screen pop, no record. ACCEPT: phone call activity with start time and external reference. END / UPDATEACTIVITY: end time and RecordingId. TRANSFER. Click-to-call outbound (SG Nov p.434-437 §19.7.1).
- Transcript API (SG Nov only): phone-service phoneCalls then transcript-service hostObjectType 86 (SG Nov p.437-441). The sample payload has no category field **[verify in tenant]**.
- Wrap-up reason: captured in SCv2 only (proposal). If wrap-up stays in the provider, a value mapping for wrap-up reasons (for example ZCS_WRAPUP_REASON) is the alternative. Never both.

### 8.8 Reporting
R1-R4 (project contact reporting design). Abandoned and IVR-only calls come from `<CTI / contact centre provider>` analytics. Count interactions, not cases.

### 8.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-PI-01 | Dummy adapter sends NOTIFY then ACCEPT. | Screen pop; phone call activity created. |
| SC-PI-02 | Open Category in Session Information. | Only UC_CR reasons; no catalog drop-down. |
| SC-PI-03 | End call with no reason as Z_CSR. | Save blocked; or call appears in R4. |
| SC-PI-04 | Send CAD Custom_2 = HBL. | Shown in live activity center; category not set automatically (standard). |
| SC-PI-05 | Transfer call to a second agent. | Record whether one or two activities are created. |
| SC-PI-06 | Select CR_PAY, create case from Linked Items. | Case linked; record whether category copies [verify]. |

Also run the project's phone, CTI and agent desktop test cases.

### 8.10 Open decisions
SC-D01, SC-D02, SC-D07, SC-D08, SC-D11 (CTI path / channel ID). Also agree the CAD field layout and the payload format (XML or JSON) with the provider.

### 8.11 References
SG Nov p.390-391 §19.1.1-19.1.3; p.404 §19.3.2; p.431-441 §19.6-19.7.1; p.144 §11.3; p.139 §11.2.7; p.899; p.1031-1033 §53.1. KBA 3573613; KBA 3705829. Project: `<project Configuration Guide: agent desktop and channels>`; `<project CTI setup guide>`; `<project contact reporting design>`.

---

## 9. Phone call (activity)

### 9.1 Business use at the utility
- The Phone Call activity is the stored record of every call: CTI inbound and outbound, click-to-call, and calls made outside the system (Log Call from the case).
- It holds the contact reason (category), call result, notes (for example ZCST, ZINT, ZMIG) and callback.
- Migration: CRM calls for `<n>` months load as Phone Call (initial load supported). The period is a client decision.

### 9.2 Prerequisites
- Role: phoneService and UI app sap.crm.phoneservice.uiapp.phone (SG Nov p.1031 §53.1).
- UC_CR with object type Phone (86).
- Phone call number range.

### 9.3 Configuration steps
1. **Call Results.** System Settings > All Settings > Phone Calls > Call Results > Add. Enter Code and Description (SG Nov p.1032 §53.1.1). Proposed list [confirm in `<project BPD: inbound contacts>`]:

| Code (proposal) | Description |
|---|---|
| Z01 | Resolved |
| Z02 | Case created |
| Z03 | Callback required |
| Z04 | Transferred |
| Z05 | Abandoned / dropped |
| Z06 | Wrong number |
| Z07 | Voicemail left (outbound) |

   Code format is **[verify in tenant]**. Align the list with all project documents before build.
2. **Catalog.** UC_CR flagged for Phone (same as 8.3 step 7).
3. **Mandatory.** Dynamic Property Rules on Phone Call (category, and call result if decided) (SG Nov p.144).
4. **Note types.** Assign the custom note types (for example ZCST, ZINT, ZMIG) to Phone Call. An assignment cannot be removed after first use (SG Nov p.382 §18.2). SAP also says reuse of a custom note type across entities can be restricted: once assigned to one entity, it cannot be used for others (SG Nov p.381 §18.1). If the design uses the same note types on Case and Phone Call, check this setting first **[verify in tenant]**.
5. **Code list restrictions** on Phone call if needed (SG Nov p.152 §11.7).
6. **Callback.** In Log Call, the call result "Callback Required" asks for a callback date and time (SG Nov p.1034 §53.3). SAP shows it as a value in the call result drop-down. Whether it is delivered or must be created as a call result (Z03) is **[verify in tenant]**. Do not create a second "callback" result if one is delivered. Callback → follow-up task; overdue tasks via a scheduled autoflow (project design).

### 9.4 Field / value table

| Field | Rule | Source / basis |
|---|---|---|
| Direction | Inbound / Outbound | SG Nov p.1031 |
| Subject | Set by CTI or agent | SG Nov p.1031 |
| Account / Contact / Individual customer | From caller identification | Section 8.3 |
| Employee | Agent | SG Nov p.1031 |
| Start / end time, duration | From CTI events | SG Nov p.1031, p.434-437 |
| Category | UC_CR reason | SG Nov p.899 |
| Call Result | List in 9.3 | SG Nov p.1032 |
| Callback date and time | When "Callback Required" | SG Nov p.1034 |
| Identity check / Contact outcome | ZIL_IDCHK / ZIL_OUTCOME (examples) | Section 8.4 |

Overlap warning: ZIL_OUTCOME (Resolved / Case created / Transferred / Callback promised) duplicates Call Results. A custom callback date would duplicate the standard callback date. Recommendation: on Phone Call use the **standard Call Result and standard callback**. Keep ZIL_OUTCOME only for In-Person (SC-D12).

### 9.5 Catalog assignment
UC_CR, object type Phone (86). The Service Category Path app shows the path on a phone call (SG Nov p.301).

### 9.6 Mandatory and validation rules
As 8.6. Log Call from a case is not a widget interaction, so Dynamic Properties should apply there **[verify in tenant]**.

### 9.7 Automation
- CTI ACCEPT creates the Phone Call (8.7).
- **Optional automatic interaction job (proposal).** The numbers below are example values. Agree them with the client. Measure for some weeks after go-live first (for example 4 weeks). Build only if many agent cases with source Phone or Walk-in have no interaction (for example 5 % or more). If built: a Cloud Integration job runs at a fixed interval (for example every 15 minutes) and picks cases of a minimum age (for example 30 minutes), creates a Phone Call or walk-in interaction, sets the reason by mapping case category → contact reason (e.g. BP_HBL → CR_HBL; no match gives no reason), skips duplicates and business accounts. These records have no number or duration and are excluded from call-time reports.
- No standard setting and no Autoflow action creates an interaction [verify in tenant].

### 9.8 Reporting
R1-R4; call result counts; R5 repeat contacts. Query Designer model for phone call: [verify in tenant].

### 9.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-PC-01 | Open a case; Log Call; pick reason CR_BILL and result Z01. | Phone Call on case timeline with category and result. |
| SC-PC-02 | Log Call with "Callback Required". | Date and time are requested; follow-up task created (if built). |
| SC-PC-03 | Save Log Call with no reason as Z_CSR. | Save blocked. |
| SC-PC-04 | Click-to-call from a contact. | Outbound phone call activity; reason can be set. |
| SC-PC-05 | Load a migrated CRM call with a category code. | Category mapped to CR_ value; unmapped goes to CR_OTH. |
| SC-PC-06 | (If the automatic interaction job is built) Create a phone case with BP_HBL, no interaction, wait longer than the job interval plus the minimum age. | Phone Call created with CR_HBL, no duration. |

### 9.10 Open decisions
SC-D12 (call results vs ZIL_OUTCOME), SC-D13 (automatic interaction job), SC-D02.

### 9.11 References
SG Nov p.1031-1034 §53; p.382 §18.2; p.152 §11.7; p.144 §11.3; p.301 §13.2.5; p.899. SG Jan p.795 §48. Project: `<project Configuration Guide: agent desktop and channels>`; `<project integration register>` (value mappings); `<project data migration design>`.

---

## 10. Build order and transport

### 10.1 Build order (each tenant)

| Step | Action | Why |
|---|---|---|
| 1 | Sign off the catalog workbook (`<project BPD: case management>`, `<project BPD: inbound contacts>`) | IDs cannot change after entry |
| 2 | Add Service Catalog business service to admin and agent roles | Needed to see and use catalogs |
| 3 | Export the Service Catalog / Service Category import template from the tenant | Correct columns |
| 4 | Import the 5 catalogs in Simulation Mode; fix errors | Catches errors before data is created |
| 5 | Import for real; review in Catalog Definition | |
| 6 | Translate (only if other languages are decided) | |
| 7 | Activate catalogs | Cannot be undone |
| 8 | Status schemas | `<project Configuration Guide: case management>` |
| 9 | Case types in draft; select catalog; activate | Catalog only in draft |
| 10 | Service level determination, routing to team / employee | Use category IDs |
| 11 | Agent desktop: widget provider, channels, General Settings, CSP | Chat and phone |
| 12 | Call Results | Phone call |
| 13 | Extension fields, code lists, Dynamic Property Rules | Mandatory rules |
| 14 | Note types and templates | Feature switch irreversible |
| 15 | Tests in this document plus the project tests | |
| 16 | Reports R1-R6 (rebuild per tenant) | Stories not transported |

### 10.2 Transport

| Object | How it moves | Source |
|---|---|---|
| Catalogs and categories | **Not** by change project. Master data. Import the same file in each tenant. Keep the same Catalog Display ID in all tenants **before** transporting case types | SG Nov p.1062 §56.5.7 |
| Case types | Change project (initial and delta load). Need matching catalog display IDs | SG Nov p.1062 |
| SLA and routing decision tables | Not transported. TSV export / import. Re-create with the same display ID (routing table IDs inside the case template version are transported) | SG Nov p.1062 |
| Service levels | Not transported | SG Nov p.1062 |
| Call Results, widget settings, Dynamic Properties, extension fields | Change project scope **[verify in tenant]** | — |
| Stories / reports | Rebuilt in PRD | [verify in tenant] |

### 10.3 What cannot be undone

| Item | Effect | Source |
|---|---|---|
| Category ID entered | Cannot be changed | SG Nov p.496 |
| Catalog or category activated, then deactivated | Cannot be activated again | SG Nov p.497 |
| Catalog on case type | Must be set in draft; "You cannot add a catalog later" | SG Nov p.475, p.490 |
| Catalog entities after activation | Not stated whether they can change **[verify in tenant]**. Decide before activation | — |
| Note type assignment | Cannot be removed after first use. If reuse across entities is restricted, a note type assigned to one entity cannot be used for others | SG Nov p.381-382 |
| Feature Activation Hub switch (note templates) | Irreversible | Feature Activation Hub [verify text in tenant] |

---

## 11. Decisions to take with the client

Each decision is a question for the client. The recommended default is the starting point if the client has no preference.

| ID | Question | Options | Recommended default | Owner |
|---|---|---|---|---|
| SC-D01 | Which catalog model and how many levels for interactions? | A: two families (4 case catalogs + one-level UC_CR). B: single consolidated 2-level catalog. C: UC_CR with 2 levels | A. Faster for agents; avoids catalog choice; case detail is kept on the case. Ask for "contact reason on every interaction", not category and sub-category | `<project BPD: case management>` / `<project BPD: inbound contacts>` |
| SC-D02 | How do we make the category mandatory? | A: Dynamic Property "required" (role Z_CSR). B: custom logic validation. Both have restricted availability and need a support ticket (SG Nov p.144, p.139). C: report R4 only | A, tested in SC-CH-03 / SC-PI-03; C as fallback; B only if A fails. Open the support tickets early | `<project BPD: inbound contacts>` / build team |
| SC-D03 | Which catalog does the complaint case type (ZCMP) use? | A: RG primary + CA additional. B: CA only. C: RG only | A if "multiple catalogs per case type" works in the tenant; else B or C | `<project BPD: case management>` |
| SC-D04 | Which regulatory extras do we add, and where is the boundary to field service? | Water example: add RG_WQL_CLOUDY, RG_WQL_PARTICLE with S/4 codes; RG_WQL_FLOW SL-STD. Electricity / gas: the client's safety and regulatory topics | Water: add both with S/4 codes; network problem = MF_FLD_PRESSURE, customer flow test = RG_WQL_FLOW. Electricity / gas: start from the examples in 3.3.4 | `<project BPD: regulatory>` |
| SC-D05 | How many complaint categories? | 3 typical, or 3 + 9 proposals | 3 + 9 + CA_CMP_OTH as in 3.3.2 | `<project BPD: case management>` |
| SC-D06 | Are claim, bill correction and budget billing categories or case types? | Category under an existing case type, or new case types | Categories: CA_CMP_CLAIM; bill correction under BP_ADJ; budget billing under BP_ARR [confirm] | `<project BPD: case management>` / `<project BPD: billing>` |
| SC-D07 | Which reason for vendor, wrong-number and silent calls? | Add CR_NOSVC, or use CR_OTH | Add CR_NOSVC | `<project BPD: inbound contacts>` |
| SC-D08 | Does the interaction category copy to the case? | Agent sets both; or extension to copy | Agent sets both; check standard copy in the tenant | `<project BPD: inbound contacts>` |
| SC-D09 | How are inbound letters handled? | A: attachment on case. B: letter interaction via API. C: manual letter interaction from the case with a scanned image (SG Nov p.406) | A, or C if letters must count as interactions. Category on the case in all options. No letter interaction catalog | `<project BPD: correspondence>` |
| SC-D10 | Is chat live at go-live? | Yes if chat is licensed; else a later phase | Decide after the licence check; test chat saving first | `<project BPD: inbound contacts>` / client IT |
| SC-D11 | Which CTI path and phone channel ID? | Live Interaction Widget Settings or CTI Configuration; CTI_VOICE or PHONE | Follow the connector vendor; one channel ID in all documents | `<project BPD: inbound contacts>` / client IT |
| SC-D12 | Call result or ZIL_OUTCOME, and which callback date? | Standard Call Result + callback; or ZIL_OUTCOME + custom date | Standard on Phone Call; ZIL_OUTCOME for In-Person only | `<project BPD: inbound contacts>` |
| SC-D13 | Do we build the automatic interaction job (9.7)? | Build or not after a measurement period (for example 4 weeks) | Measure first | `<project BPD: inbound contacts>` |
| SC-D14 | Which catalog header IDs? | UC_BP / _CA / _MF / _RG / _CR with the client prefix, or other | Client prefix + the pattern in 3.2. Fix before the first import | `<project BPD: case management>` |
| SC-D15 | Do we translate the catalogs? | Yes / No; which languages | Only if required | `<project BPD: case management>` |
| SC-D16 | Are high bill (ZHBL) and third party (ZTPJ) case types or categories? | Keep case types, or make categories | Decide before case type build | `<project BPD: case management>` / `<project BPD: billing>` |
| SC-D17 | How do we restrict sensitive categories? | SAP option if any; or separate case type with access restriction | Verify in tenant; else restrict by case type | `<project BPD: regulatory>` |
| SC-D18 | How do we map CRM history to the new IDs? | Map all to new IDs; or map to _OTH | Map where possible (enables ML later) | Migration team |

---

## 12. References

### 12.1 SAP sources

| Ref | Document | Sections / pages used |
|---|---|---|
| SG Nov | Solution Guide for SAP Service Cloud Version 2, November 2026 (1112 pages) | p.112 §11.2.1; p.124 §11.2.3.1; p.139 §11.2.7; p.144-146 §11.3; p.150 §11.6; p.152-154 §11.7; p.273; p.285, p.296, p.301 §13.2.5; p.381-384 §18.1-18.4; p.390-391 §19.1.1-19.1.3; p.399, p.402 §19.1.10; p.403-408 §19.3.1-19.3.8; p.411 §19.4; p.431-448 §19.6-19.7.4; p.474-475 §21.1.1; p.481-484 §21.1.7-21.1.10; p.489-490 §21.3.2.1; p.496-499 §22-22.3; p.563 §28.4.1; p.669-674 §35.1.1; p.704 §35.2.8.1; p.813 §45.1.2; p.826 §45.7; p.844 §45.7.5.3.1; p.896-900 §45.7.19-45.7.20; p.941 §47.2; p.1031-1034 §53; p.1062 §56.5.7 |
| SG Jan | Solution Guide for SAP Service Cloud Version 2, January 2026 (824 pages) | p.203, p.205; p.230-231 §13.2.5; p.310-313 §18.3.5-18.3.6; p.333 §18.6; p.335-339; p.367 §19.1.1; p.373-375; p.381-382 §19.3.2.1; p.388-391 §20-20.3; p.450 §25.4.1; p.517-521 §31.1.1; p.550 §31.2.8.1; p.631 §41.1.2; p.641 §41.6; p.702-705 §41.6.16-41.6.17; p.728 §43.2; p.795 §48 |
| AO | SAP Service Cloud Add-On for Utilities guide | p.39 §1.5.5 (Premise Cases tab). No catalog content |
| KBA 3573613 | Interaction Log form changes and widget interactions | SAP Knowledge Base |
| KBA 3705829 | Phone number format (E.164) | SAP Knowledge Base |

### 12.2 Project documents (fill in for the client)

| Ref | Document | Version / date |
|---|---|---|
| CG (index) | `<project Configuration Guide: index, landscape and go-live>` | `<version>` |
| CG (foundation) | `<project Configuration Guide: tenant foundation>` | `<version>` |
| CG (channels) | `<project Configuration Guide: agent desktop and channels>` | `<version>` |
| CG (cases) | `<project Configuration Guide: case management>` | `<version>` |
| CG (integration) | `<project Configuration Guide: integration>` | `<version>` |
| CG (AI) | `<project Configuration Guide: AI and analytics>` | `<version>` |
| BPDs | `<project BPD: case management>`, `<project BPD: inbound contacts>`, `<project BPD: correspondence>`, `<project BPD: payments and collections>`, `<project BPD: billing>`, `<project BPD: regulatory>`, `<project BPD: new service>` | `<version>` |
| Reporting | `<project contact reporting design>` | `<version>` |
| Notes | `<project note templates guide>` and `<note template KB article>` | `<version>` |
| CTI | `<project CTI setup guide>` | `<version>` |
| Integration | `<project integration register>` | `<version>` |
| Migration | `<project data migration design>` | `<version>` |
"""


if __name__ == "__main__":
    build()
