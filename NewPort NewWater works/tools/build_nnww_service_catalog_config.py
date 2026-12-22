# -*- coding: utf-8 -*-
"""Word document: service catalog scope and configuration for Chat, Case, Letter interaction,
Phone interaction and Phone call in SAP Service Cloud V2 (NNWW).
Usage: python tools/build_nnww_service_catalog_config.py
The document body is kept below as structured markdown text (SPEC) and rendered with the shared
NNWW style (nnww_docx_style.BrandedDoc): headings, numbered steps, bullets and tables.
"""
import os
import re
import sys
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs",
                   "NNWW_SCv2_Service_Catalog_Scope_and_Configuration_v1.0.docx")
VERSION = "1.0"
DATE = "22 December 2026"
HISTORY = [(VERSION, "First version: service catalog scope and configuration for Chat, Case, Letter interaction, "
                     "Phone interaction and Phone call. Checked against the SAP guides and project documents (current CG volume versions).", DATE, "Nammiai")]
PORTRAIT_W = 7.0     # usable width in inches (8.5 - 2 x 0.75)
LANDSCAPE_W = 9.5    # usable width in inches (11 - 2 x 0.75)
LANDSCAPE_SECTIONS = {"2. Scope summary"}   # H1 sections set on landscape pages (wide tables)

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
                    new_page = head.startswith(("5.", "6.", "7.", "8.", "9.", "10.", "11.", "12."))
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
            i += 1


def build():
    if os.path.exists(OUT):
        sys.exit(f"Output exists, not overwritten: {OUT}")
    d = BrandedDoc("NNWW  |  SCv2 Service Catalog Scope and Configuration", f"v{VERSION}  |  {DATE}")
    d.title("Service Catalog Scope and Configuration",
            "Chat, Case, Letter interaction, Phone interaction and Phone call in SAP Service Cloud V2",
            f"Newport News Waterworks  |  Version {VERSION}  |  {DATE}")
    d.table(["Version", "Description", "Date", "Author"], [list(h) for h in HISTORY], [0.8, 3.6, 1.3, 1.3], size=8)
    rd = Renderer(d)
    rd.table(["Item", "Value"], [
        ["Client", "Newport News Waterworks (NNWW)"],
        ["System", "SAP Service Cloud Version 2 (SCv2), replacing SAP CRM 7.0. Back end: SAP S/4HANA Utilities 2025. "
                   "Portal: Avertra MiPortal (SEW is decommissioned). Address validation: SAP DQM."],
        ["Review", "BPD-03 / BPD-09"],
        ["Status", "Items marked **[confirm]** need an NNWW decision. Items marked **[verify in tenant]** are not stated "
                   "in the SAP guides and must be checked in the NNWW tenant before build."],
    ], PORTRAIT_W)
    d.h("How to read page references", 2)
    for x in ('"SG Nov p.N §x.y" = Solution Guide for SAP Service Cloud Version 2, November 2026 edition (1112 pages).',
              '"SG Jan p.N" = the January 2026 edition (824 pages). Used as a cross-check.',
              '"AO" = SAP Service Cloud Add-On for Utilities guide. It has no content on service catalogs or categories.'):
        runs(d.doc.add_paragraph(style="List Bullet"), x)
    d.doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
    rd.render(SPEC)
    d.save(OUT)
    print(OUT)


SPEC = r"""
## 1. Purpose and scope

### 1.1 What a service catalog is (simple English)

A service catalog is a list of reasons why a customer contacts NNWW. The list is a tree. The top level is the main topic (for example "Billing & Payments"). Lower levels give more detail (for example "Adjustments" and then "Leak adjustment").

Each item in the tree is a **service category**. Every category must belong to a catalog (SG Nov p.897 §45.7.20; SG Jan p.703 §41.6.17).

SAP gives three reasons to use categories (SG Nov p.496 §22; SG Jan p.388 §20):
- to capture the same information in the same way every time;
- to report and compare (benchmark) contact and case volumes;
- to decide the service level (target times) for a case.

SAP stores categories in catalogs so that you can (SG Nov p.496 §22):
- build a tree with several levels;
- link the catalog to cases and to interactions such as email, chat and phone calls;
- control the catalog status (active or deactivated).

Key facts that shape the NNWW design:
- A catalog has a top level plus up to three sub-levels. That is **4 levels in total** (SG Nov p.497 §22.1 Note; SG Jan p.389). Cases hold Category Level 1 to 4 (SG Nov p.844 §45.7.5.3.1).
- A category **ID cannot be changed** after it is entered. Name and description can be changed (SG Nov p.496 §22.1 step 6).
- An active catalog or category can be deactivated, but it **can never be activated again** (SG Nov p.497 Restriction; SG Jan p.389).
- A catalog is linked to a case type only while the case type is in **draft**. "You cannot add a catalog later." (SG Nov p.475 §21.1.1 step 12 and p.490 §21.3.2.1 step 12.)
- A catalog can be used on four object types only: Case (2886), Phone (86), Chat (1976) and Email (39) (SG Nov p.899 §45.7.20.2.1; SG Jan p.705).

### 1.2 In scope

| # | Object | Meaning in this document |
|---|---|---|
| 1 | Chat | A live chat from the Zoom Contact Center widget, handled in the SCv2 agent desktop. It creates a Chat activity (SG Nov p.442-444 §19.7.2). |
| 2 | Case | The SCv2 case (service request, complaint, inquiry) with its case type. |
| 3 | Letter interaction | An interaction log entry for a letter (correspondence). Inbound: a customer letter. Outbound: a letter sent by NNWW. SAP object "Letter Interaction" (SG Nov p.406-407 §19.3.7). |
| 4 | Phone interaction | The live phone contact in the agent desktop: the CTI call from Zoom, screen pop, Session Information panel and wrap-up (SG Nov p.431-437 §19.6-19.7.1). |
| 5 | Phone call | The Phone Call activity record that stays on the timeline. It is created by the CTI call (ACCEPT event), by Log Call, or by click-to-call, and it holds the call result (SG Nov p.1031-1034 §53). |

Interpretation note: in SCv2, a live phone interaction and the Phone Call activity are the same business object at different moments. The CTI ACCEPT event creates a phone call activity (SG Nov p.434-437 §19.7.1). This document keeps them in two sections, as requested. Section 8 (Phone interaction) covers the live call and agent desktop. Section 9 (Phone call) covers the stored activity, Log Call, call results and callbacks. The catalog object type "Phone" (86) is assumed to cover both. The phone call API also uses channel "86" for a phone call interaction (SG Nov p.438). **[verify in tenant]**

### 1.3 Out of scope

- Email interactions and email-to-case. They are mentioned only where they share a catalog (Email object type 39). Full email design is in CG-03.
- In-person (walk-in) interactions. They use their own "In-Person Interaction Types" list (codes start with z) (SG Nov p.406 §19.3.6). They are named only where a decision touches them.
- SMS and messaging. There is no SMS at go-live (CG-03 §4.2.2). Phase 2.
- Service orders, tasks, appointments and visits. They are not catalog object types (SG Nov p.899).
- Form categories (form designer). Different feature with its own limits (SG Nov p.545).
- S/4HANA notification codes (for example WQ codes ZW1-ZW4). They are only named where a case category maps to them.
- Outbound letter interactions in SCv2. Not in scope (CG-03 T65R8), because SAP Document Presentment by OpenText is not used (CG-03 T78R6, T135R5; "only if licensed", T70R8). S/4HANA produces letters.

---

## 2. Scope summary

| Object | SAP object / entity | Categorized with | NNWW catalog(s) | Levels used | Mandatory? | Who sets it | Reporting use | Standard vs extension | Status |
|---|---|---|---|---|---|---|---|---|---|
| Chat | Chat Interaction / Chat activity (object type 1976) | Service catalog (Session Information "Category and sub-category", SG Nov p.432) | Contact Reasons (NNWW_CR) | 1 (proposal) | Yes for Z_CSR (target) | Agent, during or at end of chat | R1, R2, R4 contact reasons by channel | Standard | Proposal (BPD-03 / BPD-09); chat itself only if Zoom chat is licensed |
| Case | Case (object type 2886), case type Z-codes | Service catalog linked to case type (SG Nov p.475) | Billing & Payments, Customer & Account, Metering & Field, Regulatory | 3 used, 4 allowed | Yes (save blocked without category, BPD-03 T15R1) | Agent; MiPortal form (G15); email-to-case via case type; later ML/GenAI | SLA, routing, case volumes, ML training | Standard | Decided (catalog family and L1). L2 partly decided. ZCMP catalog [confirm] |
| Letter interaction | Letter Interaction (not a catalog object type) | **Not a service catalog** (not in SG Nov p.899 list). Categorize the linked case instead. Optional extension field with custom code list [verify in tenant] | None directly. Case catalogs via the case | n/a | No (on the letter). Yes on the case | Agent (on the case) | Case reports; letter volumes from S/4 correspondence history | Standard for case; extension for any letter field | Proposal. Inbound A or B open in BPD-08 |
| Phone interaction | Live CTI call in agent desktop, Phone (object type 86) | Service catalog (Session Information panel) | Contact Reasons (NNWW_CR) | 1 (proposal) | Yes for Z_CSR (target, test K05) | Agent at wrap-up. Optional: from IVR via extension [verify in tenant] | R1-R4 | Standard; CAD-driven category would be extension | Proposal (BPD-09) |
| Phone call | Phone Call activity (object type 86) | Service catalog (same as phone interaction) **plus** Call Result code list (SG Nov p.1032 §53.1.1) | Contact Reasons (NNWW_CR) | 1 (proposal) | Category yes for Z_CSR; Call Result [confirm] | Agent (Log Call, wrap-up); SC-I08 job if built | R1-R4; call result counts | Standard (catalog, call results); extension fields ZIL_IDCHK / ZIL_OUTCOME | Proposal (BPD-09); call result list [confirm] |

Short answer for each object:
- **Chat, Phone interaction, Phone call:** use the one-level "Contact Reasons" catalog, flagged for Phone and Chat (and Email).
- **Case:** use the four case catalogs, one per group of case types, linked in the case type while it is a draft.
- **Letter interaction:** SAP does not list it as a catalog object type. NNWW categorizes the case that the letter belongs to.

---

## 3. NNWW catalog model

### 3.1 Two catalog families

NNWW uses two families of catalogs:

| Family | Purpose | Used on | Levels |
|---|---|---|---|
| A. Case catalogs (4) | Why the case exists. Drives service level, routing, case reporting and ML. | Case only | 3 used (4 allowed) |
| B. Contact Reasons (1) | Why the customer contacted NNWW, even when no case is created. | Phone, Chat, Email (In-person only if SAP allows, [verify in tenant]) | 1 |

Reasons for two families:
- The case catalogs are detailed. Agents need speed on a live call. A short list of 10-15 reasons is faster (CRG P16; CG-03 T6R2).
- Contacts and cases can still be compared, because each contact reason maps to case-catalog level 1 IDs (CRG T2; CRG P14).
- If more than one catalog is flagged for Phone or Chat, the agent must first pick a catalog from a drop-down (Service Category Catalog Selection app, SG Nov p.301 §13.2.5). Only **one** catalog should be flagged for Phone and Chat. So the case catalogs are flagged for **Case only**.

Note on a conflict: BPD-03 P19 and BPD-09 P19 describe "a single consolidated catalogue of interaction reasons and case categories" with two levels. CG-04 and CRG describe the two-family model above. This document follows CG-04 and CRG and lists the conflict as decision SC-D01.

### 3.2 Catalog headers and ID convention

The project documents give only the prefixes BP / CA / MF / RG. The header IDs below are a **proposal [confirm]**.

| Catalog ID (proposal) | Catalog name | Prefix | Entities (object types) | Case types |
|---|---|---|---|---|
| NNWW_BP | Billing & Payments | BP | Case (2886) | ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZTPJ, ZBPM |
| NNWW_CA | Customer & Account | CA | Case (2886) | ZMOV, ZACC, ZCMP (additional, see 3.5) |
| NNWW_MF | Metering & Field | MF | Case (2886) | ZMTR, ZFLD, ZNSV, ZINC |
| NNWW_RG | Regulatory | RG | Case (2886) | ZWQL, ZBKF, ZCMP (primary, see 3.5) |
| NNWW_CR | Contact Reasons | CR | Phone (86), Chat (1976), Email (39) | none |

ID rules:
- Category ID = prefix + "_" + level-1 code + "_" + level-2 code + "_" + level-3 code. Example: BP_ADJ_LEAK.
- Upper case letters, digits and underscore only.
- Every level-1 has one "Other" child: `<L1>_OTH`.
- IDs are never reused, even after deactivation.
- Maximum ID length is not stated in the SAP guides **[verify in tenant]**.
- The "Catalog Display ID" must be the same in DEV, TEST and PRD (SG Nov p.1062 §56.5.7).

### 3.3 Case catalog tree

Legend for the Status column:
- **Decided** = listed in CG-04 v1.3 (T38, T42, T310, P91) or decided in a workshop. Note: CG-04 labels T38 as "examples" and T310 as "proposal". Only the water-quality rows (decision 18 Dec 2026, CG-04 P91) are a recorded decision. All other "Decided" rows are the CG-04 baseline and still need BPD-03 sign-off of the workbook.
- **Proposal** = written for this document. NNWW must confirm before import.
- **Conditional** = only if a named condition is met.

#### 3.3.1 Billing & Payments (NNWW_BP)

| L1 | L1 name | L2 | L2 name | L3 | Status | Source |
|---|---|---|---|---|---|---|
| BP_BILL | Bill inquiry | BP_BILL_EXPL | Explain bill / charges | | Proposal | — |
| | | BP_BILL_COPY | Copy of bill | | Proposal | — |
| | | BP_BILL_OTH | Other bill inquiry | | Decided (rule) | CG-04 P90 |
| BP_HBL | High bill | BP_HBL_INV | High bill investigation | | Proposal | CG-04 P110 (ZHBL vs ZBIL open) |
| | | BP_HBL_OTH | Other high bill | | Decided (rule) | CG-04 P90 |
| BP_ADJ | Adjustments | BP_ADJ_LEAK | Leak adjustment | | Decided | CG-04 T310 |
| | | BP_ADJ_FROZEN | Frozen / burst pipe | | Decided | CG-04 T310 |
| | | BP_ADJ_XMTR | Cross-meter / wrong premise | | Decided | CG-04 T310 |
| | | BP_ADJ_EST | Estimated read correction | | Decided | CG-04 T310 |
| | | BP_ADJ_FEE | Fee waiver | | Decided | CG-04 T310 |
| | | BP_ADJ_COURT | Courtesy credit | | Decided | CG-04 T310 |
| | | BP_ADJ_OTH | Other adjustment | | Decided (rule) | CG-04 P90 |
| BP_PAY | Payments | BP_PAY_MISS | Payment not posted | | Proposal | — |
| | | BP_PAY_PLEDGE | Agency pledge | | Proposal | BPD-05 (name only) |
| | | BP_PAY_OTH | Other payment | | Decided (rule) | CG-04 P90 |
| BP_ARR | Payment arrangement | BP_ARR_REQ | Arrangement request | | Proposal | — |
| | | BP_ARR_APPR | Arrangement approval | | Proposal | BPD-05 (name only) |
| | | BP_ARR_ASSIST | Bill assistance (from G15 form) | | Proposal [category to confirm] | BPD-05 |
| | | BP_ARR_OTH | Other arrangement | | Decided (rule) | CG-04 P90 |
| BP_COL | Collections / disconnection | BP_COL_HOLD_MED | Medical hold | | Decided | CG-04 T38 |
| | | BP_COL_HOLD_DISP | Dispute hold | | Decided | CG-04 T38 |
| | | BP_COL_RECON | Reconnection | | Decided | CG-04 T38; BPD-05 |
| | | BP_COL_OTH | Other collections | | Decided (rule) | CG-04 P90 |
| BP_TPJ | Third party | BP_TPJ_OTH | Other third party | | Decided (rule); ZTPJ may become category + status Z7 [confirm] | CG-04 P110, P309 |

Note: the parent BP_ADJ is not selectable on its own if the case type requires a leaf (CG-04 T310). Whether SCv2 can force a leaf is **[verify in tenant]** (see 3.6).

#### 3.3.2 Customer & Account (NNWW_CA)

| L1 | L1 name | L2 | L2 name | Status | Source |
|---|---|---|---|---|---|
| CA_MOV | Start / stop / transfer | CA_MOV_IN | Move in / start | Decided | CG-04 T38 |
| | | CA_MOV_OUT | Move out / stop | Decided | CG-04 T38 |
| | | CA_MOV_XFER | Transfer | Decided | CG-04 T38 |
| | | CA_MOV_OTH | Other move | Decided (rule) | CG-04 P90 |
| CA_ACC | Account maintenance | CA_ACC_NAME | Name change | Decided | CG-04 T38 |
| | | CA_ACC_DECEASED | Deceased customer | Decided | CG-04 T38 |
| | | CA_ACC_BANKR | Bankruptcy | Decided | CG-04 T38 |
| | | CA_ACC_OTH | Other account | Decided (rule) | CG-04 P90 |
| CA_CMP | Complaint | CA_CMP_STAFF | Employee / staff conduct | Decided | CG-04 T38 |
| | | CA_CMP_SERVICE | Service complaint | Decided | CG-04 T38 |
| | | CA_CMP_REGUL | Regulator-referred | Decided | CG-04 T38 |
| | | CA_CMP_BILL | Billing complaint | Proposal | BPD-03 T14R3 |
| | | CA_CMP_COL | Collections / disconnection complaint | Proposal | BPD-03 T14R3 |
| | | CA_CMP_CREW | Field crew conduct | Proposal | BPD-03 T14R3 |
| | | CA_CMP_RESTORE | Property restoration | Proposal | BPD-03 T14R3 |
| | | CA_CMP_WQ | Water quality complaint | Proposal | BPD-03 T14R3 |
| | | CA_CMP_METER | Meter / AMI complaint | Proposal | BPD-03 T14R3 |
| | | CA_CMP_POLICY | Policy complaint | Proposal | BPD-03 T14R3 |
| | | CA_CMP_PORTAL | Portal / IVR complaint | Proposal | BPD-03 T14R3 |
| | | CA_CMP_CLAIM | Damage claim (to Risk Management) | Proposal | BPD-03 T14R4 |
| | | CA_CMP_OTH | Other complaint | Decided (rule) | CG-04 P90 |
| CA_CPL | Compliment | CA_CPL_OTH | Compliment | Decided (rule) | CG-04 P90 |
| CA_INF | General information | CA_INF_SLCOVER | Service-line cover programme | Conditional (only if the programme is endorsed) | CG-04 T42R13 |
| | | CA_INF_OTH | Other information | Decided (rule) | CG-04 P90 |

Note: BPD-03 T14R3 lists 9 complaint categories. CG-04 has 3. "Employee conduct" is covered by CA_CMP_STAFF. The other 8 are proposals. Decide in BPD-03 (SC-D05).

#### 3.3.3 Metering & Field (NNWW_MF)

| L1 | L1 name | L2 | L2 name | L3 | Status | Source |
|---|---|---|---|---|---|---|
| MF_MTR | Meter / AMI | MF_MTR_READ | Meter read | | Decided | CG-04 T38 |
| | | MF_MTR_TEST | Meter test | | Decided | CG-04 T38 |
| | | MF_MTR_AMIALERT | AMI alert | | Decided | CG-04 T38 |
| | | MF_MTR_EXCH | Meter exchange | MF_MTR_EXCH_W1, _W2 … (one per AMI wave, deactivated after the wave, never reused) | Decided | CG-04 T42R4 |
| | | MF_MTR_OTH | Other meter | | Decided (rule) | CG-04 P90 |
| MF_FLD | Field service | MF_FLD_LEAK | Leak (customer side / meter) | | Decided | CG-04 T38 |
| | | MF_FLD_PRESSURE | Low / high pressure | | Decided; boundary to RG_WQL_FLOW [confirm] | CG-04 P91 |
| | | MF_FLD_TURNON | Turn on | | Decided | CG-04 T38 |
| | | MF_FLD_REWORK | Rework / revisit | | Decided | CG-04 T42 |
| | | MF_FLD_OTH | Other field | | Decided (rule) | CG-04 P90 |
| MF_NSV | New service (BPD-10) | MF_NSV_NSI | New service installation | | Decided | CG-04; BPD-10 10.2.x |
| | | MF_NSV_SDF | MF_NSV_SDF (name from BPD-10) | | Decided | BPD-10 |
| | | MF_NSV_ADJ | MF_NSV_ADJ (name from BPD-10) | | Decided | BPD-10 |
| | | MF_NSV_DEMO | Demolition | | Decided | BPD-10 |
| | | MF_NSV_FLOWTEST | Flow test (new service) | | Decided | BPD-10 |
| | | MF_NSV_SPDE | MF_NSV_SPDE (name from BPD-10) | | Decided | BPD-10 |
| | | MF_NSV_HYDRANT | Hydrant (new service) | | Decided | BPD-10 |
| | | MF_NSV_OTH | Other new service | | Decided (rule) | CG-04 P90 |
| MF_INC | Main break / outage | MF_INC_MAIN | Main break | | Decided | CG-04 T38 |
| | | MF_INC_NOWATER | No water | | Decided | CG-04 T38 |
| | | MF_INC_PLANNED | Planned outage | | Decided (SL-STD) | CG-04 T42; T5 row 1 |
| | | MF_INC_HYDRANT | Hydrant incident | | Decided | CG-04 T42 |
| | | MF_INC_OTH | Other incident | | Decided (rule) | CG-04 P90 |

Note: names for MF_NSV_SDF, MF_NSV_ADJ and MF_NSV_SPDE must be copied from BPD-10 §10.2.x into the workbook before import.

#### 3.3.4 Regulatory (NNWW_RG)

| L1 | L1 name | L2 | L2 name | S/4 WQ code | Status | Source |
|---|---|---|---|---|---|---|
| RG_WQL | Water quality | RG_WQL_TASTE | Taste / odour | ZW1 | Decided 18 Dec 2026 | CG-04 P91; BPD-07 P116 |
| | | RG_WQL_COLOR | Colour | ZW2 | Decided 18 Dec 2026 | CG-04 P91 |
| | | RG_WQL_FLOW | Flow / pressure test (customer request) | ZW3 (new) | Decided; SL-STD [confirm] | CG-04 P91; T5 row 4a |
| | | RG_WQL_ILLNESS | Illness reported | ZW4 | Decided 18 Dec 2026; restricted visibility | CG-04 P91; BPD-07 P88 |
| | | RG_WQL_FLUSH | Flushing request | ZW2 | Decided 18 Dec 2026 | CG-04 P91 |
| | | RG_WQL_CLOUDY | Cloudy / air in water | [confirm] | Proposal | BPD-07 P115 |
| | | RG_WQL_PARTICLE | Particles | [confirm] | Proposal | BPD-07 P115 |
| | | RG_WQL_OTH | Other water quality | [confirm] | Decided (rule) | CG-04 P90; BPD-07 P115 |
| RG_BKF | Backflow / cross-connection | RG_BKF_TEST | Backflow test | — | Decided | CG-04 T38 |
| | | RG_BKF_DISPUTE | Backflow dispute | — | Decided | CG-04 T38 |
| | | RG_BKF_OTH | Other backflow | — | Decided (rule) | CG-04 P90 |
| RG_LCR | Lead service line (LCRR) | RG_LCR_INQ | Lead line inquiry | — | Decided | CG-04 T38 |
| | | RG_LCR_MATERIAL | Service line material | — | Decided | CG-04 T38 |
| | | RG_LCR_OTH | Other lead line | — | Decided (rule) | CG-04 P90 |

A determination copies the WQ code into the case field "WQ code" (CG-04 P91). BPD-07 P116 says an autoflow sets this field. The mechanism is **[verify in tenant]**. The CRM class type 015 WATER_QUAL_* is not rebuilt. Its questions are in form ZNN_FRM_WQ.

Note: BPD-07 P115 lists more backflow categories (test notice question, test submission, new device, violation report, termination dispute) than CG-04 (test, dispute). Decide in BPD-07 / BPD-03 (SC-D04).

### 3.4 Contact Reasons catalog (NNWW_CR)

One level, 15 IDs. Status: **proposal** for BPD-03 / BPD-09 confirmation (CRG §3, T2; BPD-09 P156-P158, T16; WP question 09.29).

| ID | Name (agent text) | Maps to case-catalog L1 | Note template |
|---|---|---|---|
| CR_BILL | Bill question | BP_BILL | NT-BILL |
| CR_HBL | High bill | BP_HBL | NT-HBL |
| CR_PAY | Payment or payment plan | BP_PAY, BP_ARR | NT-PAY |
| CR_COL | Disconnection or reconnection | BP_COL | NT-COL |
| CR_ADJ | Adjustment or refund | BP_ADJ | NT-ADJ |
| CR_MOV | Start, stop or transfer service | CA_MOV | NT-MOV |
| CR_ACC | Change of customer data | CA_ACC | NT-ACC |
| CR_INC | Leak, main break or no water | MF_INC | NT-INC |
| CR_FLD | Field visit | MF_FLD | NT-FLD |
| CR_MTR | Meter or usage data | MF_MTR | NT-MTR |
| CR_WQL | Water quality | RG_WQL, RG_LCR | NT-WQL |
| CR_NSV | New service or backflow | MF_NSV, RG_BKF | NT-NSV |
| CR_POR | Customer portal (MiPortal) | no case match (new) | NT-POR |
| CR_CMP | Complaint | CA_CMP | NT-CMP |
| CR_OTH | Other | CA_INF | NT-OTH |

Open points:
- Vendor calls, wrong numbers and silent calls have no reason (CRG P20). Proposal: add **CR_NOSVC "No service contact (wrong number, silent, vendor)"** so these do not inflate CR_OTH. [confirm] (SC-D07)
- BPD-09 P265 requires category **and** sub-category on every interaction. A one-level catalog cannot hold this. See SC-D01.
- The CR list follows case L1 names so contacts and cases can be compared (CRG P14).

### 3.5 Case type to catalog assignment

| Case type | Catalog | Note |
|---|---|---|
| ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZTPJ, ZBPM | NNWW_BP | ZHBL may become a category under ZBIL; ZTPJ may become a category plus status Z7 (CG-04 P110, P309) [confirm] |
| ZMOV, ZACC | NNWW_CA | |
| ZMTR, ZFLD, ZNSV, ZINC | NNWW_MF | |
| ZWQL, ZBKF | NNWW_RG | |
| ZCMP | Primary NNWW_RG, additional NNWW_CA | CG-04 §5.0.0QA P318. CG-04 T2 still says CA. Still "please confirm" in BPD-03 T23R18. Relies on "multiple catalogs per case type (April 2026)" (CG-00), which is not in the SG text read: **[verify in tenant]** |

Not yet assigned: "Claim" (ZCLM in the CG-04 form list T61R3, not among the 16 case types), "Bill correction request" and "Budget billing request" (BPD-04 P158). See SC-D06.

### 3.6 Design rules

From CG-04 P90, T37 and P98, and the SAP restrictions:
1. No overlap between categories at one level. Each contact fits one place.
2. One `_OTH` per level-1. If an `_OTH` category is used for more than 5 % of records, the catalog has a gap and must be reviewed.
3. Names are agent-friendly words. No personal data in names or descriptions.
4. Level 3 is used only where it changes routing, service level, approval or reporting.
5. Every category is covered by a service level / routing row, or falls to the catch-all on purpose. Each new category needs new rows (CG-04 P98).
6. IDs never change and are never reused. Deactivation is final (SG Nov p.496-497).
7. Catalogs are built and activated **before** case types (SG Nov p.475).
8. One import file is used for DEV, TEST and PRD, so IDs match (SG Nov p.1062).
9. Write clear descriptions (up to 500 characters) for every category. SG Nov says catalog and category descriptions are the primary source for AI category prediction (SG Nov p.563 §28.4.1; p.704 §35.2.8.1).
10. Spanish translation only if required (SG Nov p.498-499 §22.3 gives the method).
11. Forcing the lowest level (leaf) is done by custom logic only "if supported" (CG-04 P90). **[verify in tenant]**
12. Restricted categories (illness, executive, regulator-referred) should be visible only to Water Quality and CS management (BPD-07 P88). The SAP guides do not describe category-level visibility. **[verify in tenant]**
13. Only one open case per premise and case category. A new contact joins the existing case (BPD-03 P123, T11R7). The mechanism is **[verify in tenant]**.

### 3.7 Governance and change control

| Item | Rule | Source |
|---|---|---|
| Owner | Customer Service process owner, with the SCv2 administrator | CG-04 P94 |
| BPD owner | BPD-03 owns case catalogs and categories (up to 4 levels). BPD-09 owns contact reasons and interaction capture | BPD Catalogue v2.5 P52, T26R4; CRG |
| Change request | Every new or changed category is a change request. It must name the impact on service level, routing, analytics and ML | CG-04 P94 |
| Workbook | One master workbook: ID, name, description, level, parent, entities, case types | CG-04 T40R1 |
| Quarterly review | Check `_OTH` use (> 5 %), unused categories, and categories with fewer than 500 cases | CG-04 P94; T40R12 |
| ML impact | If the catalog changes, map new category IDs to old ones and retrain the Case Categorization model (Download Mapping / upload) | SG Nov p.671-672 §35.1.1 |
| Migration | CRM categorisation codes map to SCv2 IDs. Unmapped codes go to `…_OTH` | CG-04 T39R7, T40R11, CT-5 |
| Change history | Change history covers "Service Catalogs" and "Service Categories" | SG Nov p.941 §47.2 |
| Freeze | Freeze the tree before activation in PRD. After activation only additions and deactivations are possible | SG Nov p.497 |

---

## 4. Shared prerequisites (all objects)

1. **Business service on roles.** Add business service "Service Catalog" (technical service sap.crm.service.serviceCategoryService) to the admin role and to agent roles. It has four UI apps (SG Nov p.301 §13.2.5):
   - serviceCatalogAdmin "Service Category Catalog Settings": create and manage catalogs (NNWW: admin role only).
   - serviceCatalogClassification "Service Category Catalog": configure catalog classifications (NNWW: admin role only).
   - serviceCategoryPath "Service Category Path": view the category path on a case, phone call or chat (all agents).
   - serviceCatalogSelection "Service Category Catalog Selection": pick a catalog in interaction dialogues (all agents).
   - "Service Catalog" is assigned by default (non-mandatory) to a new business role (SG Nov p.273).
2. **Catalog workbook signed off** by BPD-03 (case) and BPD-09 (contact reasons).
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

Tip from SAP: export a spreadsheet template, build the tree, import (SG Nov p.497). NNWW uses Data Import so IDs match in all tenants.
1. Data Import supports Service Catalog and Service Category for Create, Update-Complete Entity, Simulation and Export. Not Update-Root or Initial Load (SG Nov p.826 §45.7).
2. Fill the **Service Catalog** root file (SG Nov p.899 §45.7.20.2.1):

| Column | NNWW value |
|---|---|
| external_key | e.g. CAT_BP |
| Catalog ID | unique technical ID [verify in tenant format] |
| Catalog Display ID | NNWW_BP (same in all tenants) |
| Catalog Name | Billing & Payments |
| Catalog Description | plain text, up to 500 characters (AI source) |
| Use Images | false |
| Catalog Status | code from the status file |
| Object Types Supported | "2886" for case catalogs; "86";"1976";"39" for NNWW_CR |

3. Fill the **Service Category** root file (SG Nov p.896-897 §45.7.19.2.1):

| Column | Rule |
|---|---|
| parent_external_key | external_key of the parent; blank at top level |
| external_key | unique for every record |
| Catalog Display ID | required, e.g. NNWW_BP |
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

### 5.1 Business use at NNWW
- Customers chat from MiPortal (signed in) and the City website (anonymous) through the Zoom Contact Center widget. Decision MP-D06: the Zoom widget is embedded in MiPortal; any bot hands off to the Zoom queue.
- Zoom routes chats to queues (Customer Service, Credit & Collections, Water Quality hand-off). SCv2 does not route chats.
- The agent identifies the customer by email, records the contact reason, and creates or links a case if follow-up is needed.
- **Scope:** "In scope if Zoom chat is licensed" (CG-03 §4.2.1 P31). Go-live for chat is decision SC-D10.

### 5.2 Prerequisites
1. Zoom chat licence and connector (Synqed or own adapter D8) (CCPO; CG-03).
2. Role business service sap.crm.service.chatService with UI app chatInteraction (SG Nov p.285 §13.2.5). Add messageInteraction too (CRG T3 S2).
3. Service Catalog business service on the role (section 4).
4. Catalog NNWW_CR built with object type Chat (1976).
5. Fix the tenant error first: on 17 Dec 2026 chat and SMS from the dummy adapter were **not saved** ("Failed to create interaction, please contact your administrator"). CRG §4 links this to the missing chatService.

### 5.3 Configuration steps
1. **Roles.** Settings > Users and Control > Roles > Z_CSR (and other agent roles). Add chatService with chatInteraction and messageInteraction. Add Service Catalog apps serviceCategoryPath and serviceCatalogSelection.
2. **Provider and channel.** System Settings > Agent Desktop > Live Interaction Widget Settings (SG Nov p.391 §19.1.3, p.403 §19.3.1). Use the Zoom provider (max. 5 providers). Add channels:
   - ZOOM_CHAT_PORTAL, type Chat, Identify Customer By Email (proposal), Active.
   - ZOOM_CHAT_WEB, type Chat, Identify Customer By Email (proposal), Active.
   - Note: the SAP channel table (SG Nov p.391; SG Jan p.299) shows Phone = Email and Chat = Phone in the "Identify Customer By" column. This looks reversed. The SAP chat sample payloads pass "Email" (SG Nov p.442-443). NNWW proposes Email for chat and Phone for phone. **[verify in tenant]**
3. **Content Security Policy.** Add the Zoom domain as a script source (CG-03 T15).
4. **Automatic activity.** System Settings > Agent Desktop > General Settings: "Create Activity from Interaction - Inbound/Outbound" on; "Open Agent Desktop" on (SG Nov p.390 §19.1.1).
5. **Events.** Map adapter events: NOTIFY (no activity), ACCEPT (creates inbound chat activity), END / UPDATEACTIVITY (uploads plain-text transcript, sets end time) (SG Nov p.442-444 §19.7.2).
6. **Catalog entity.** System Settings > All Settings > Service Catalogs > Catalog Definition > NNWW_CR > entities: tick Chat. Make sure **no other catalog** is flagged for Chat.
7. **Mandatory reason.** System Settings > All Settings > Extensibility > Extensibility Administration > select the service and the entity Chat Interaction > Dynamic Properties > Create > Role-Based Attributes: category "required" for Z_CSR (SG Nov p.144-146 §11.3-11.3.1; CG-01 step 14). Dynamic property rules on Chat Interaction have restricted availability: open a support ticket first (SG Nov p.144 Note). See 5.6.
8. **Note types.** Decide whether chat carries ZINT / ZCST (conflict C10: CG-03 T59 leaves Chat as delivered; T15 step 7 expects note types).
9. **Customer Hub quick actions** "What would you like to do?" for create case (SG Nov p.411 §19.4).
10. **Case summary source.** Chat transcript as input to the GenAI case summary (CG-09 §14).
11. **Number range** for chat (card S235).

### 5.4 Field / value table

| Field (Session Information panel, SG Nov p.432) | NNWW value / rule | Source |
|---|---|---|
| Channel | ZOOM_CHAT_PORTAL or ZOOM_CHAT_WEB | CG-03 T15 |
| Customer | Matched by email; contract account only if Zoom passes custom fields (verify) | CG-03 §4.2.1 |
| Subject | Defaulted by system or typed [verify in tenant] | — |
| Category | Contact reason from NNWW_CR | CRG T2 |
| Sub-category | Not used (one-level catalog) — see SC-D01 | — |
| Notes | Note template text copied from KB-NT-001 (no template icon in Interaction Log, ILNT §1) | ILNT; KB |
| Linked Items | Case created or linked | SG Nov p.432 |
| Transcript | Plain text from END / UPDATEACTIVITY | SG Nov p.443 |
| CAD Custom_1-4 | Display only in live activity center | SG Nov p.443-444 |

### 5.5 Catalog assignment
- Catalog: NNWW_CR, object type Chat (1976) (SG Nov p.899).
- If two or more catalogs are flagged for Chat, the agent must choose one (serviceCatalogSelection, SG Nov p.301). NNWW flags only NNWW_CR.

### 5.6 Mandatory and validation rules
- Target: a chat cannot be saved without a contact reason for role Z_CSR (BPD-09 T17R10; BPD-03 T15R1).
- Tool: Dynamic Property Rules on entity Chat Interaction (field attribute "required") (SG Nov p.144-146 §11.3). Restricted availability: needs a support ticket (SG Nov p.144 Note; only Visit and Key Account Plan are marked unrestricted).
- Limits (SG Nov p.144-146): rules do not apply to the multi-entity interaction log; max. 30 rules per entity; rules do not work in OWL (SAP suggests validations there).
- Alternative: custom logic Validation on Chat Interaction (SG Nov p.139 §11.2.7). Restricted availability; needs a support ticket (SG Nov p.139 §11.2.7). How to create it: SG Nov p.112 §11.2.1.
- Whether "required" works in the agent desktop Session Information panel is **[verify in tenant]** (KBA 3573613 warns that Interaction Log form changes may not apply to widget interactions). Test K05.
- Fallback: report R4 "Contacts without a reason" (CRG P24), target below 5 % (proposal, CRG T4R4).

### 5.7 Automation
- ACCEPT creates the chat activity automatically (SG Nov p.443).
- Only accepted chats create activities. Missed or abandoned chats are in Zoom reports only.
- The SAP guide does **not** say the chat category copies into a case created from Linked Items **[verify in tenant]**. If not, the agent sets the case category separately.
- The widget cannot set the category via CAD in the standard. CAD fields are display only (SG Nov p.443-444). Setting it from Zoom would be an extension **[verify in tenant]**.
- AI case categorization works for cases created from chat (SG Nov p.674 §35.1.1.5).
- After hours: bot or "leave a message" → email → case with TR01 (CG-03).

### 5.8 Reporting
- R1 Contacts per day by channel; R2 Contact reasons by channel (AN19); R3 Contacts per agent; R4 Contacts without a reason (CRG §5).
- Chat and SMS share one object in reporting (CRG). Category level 1 is the reported field.
- Data source with category for chat: **[verify in tenant]** (test K09).

### 5.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-CH-01 | Send a chat from the dummy adapter (ZOOM_CHAT_PORTAL). Agent accepts. | Inbound chat activity is created with start time and external reference. No error. |
| SC-CH-02 | In Session Information, open Category. | Only NNWW_CR reasons show. No catalog drop-down appears. |
| SC-CH-03 | Try to end and save the chat with no reason as Z_CSR. | Save is blocked (if K05 passes). If not blocked, the chat appears in R4. |
| SC-CH-04 | Pick CR_HBL. Create a case from Linked Items. | Case is linked. Case category is empty or copied — record which [verify in tenant]. |
| SC-CH-05 | Send END with transcript. | Plain-text transcript is on the chat timeline. |
| SC-CH-06 | Run R2 for the test day. | The chat appears under CR_HBL, channel Chat. |

Also run project tests WCT-1 to WCT-12.

### 5.10 Open decisions
SC-D01 (levels), SC-D02 (mandatory method), SC-D08 (category copy to case), SC-D10 (chat at go-live), C10 note types on chat.

### 5.11 References
SG Nov p.285, p.301 §13.2.5; p.390-391 §19.1.1-19.1.3; p.403 §19.3.1; p.431-432 §19.6; p.442-444 §19.7.2; p.144-146 §11.3; p.139 §11.2.7; p.496-497 §22; p.899 §45.7.20.2.1; p.674 §35.1.1.5. CG-03 v1.1 §4.2.1 T11-T17; CRG v1.0 §3-7; CG-01 v1.1 step 14; MPD v1.0 §3.11 (MP-D06).

---

## 6. Case

### 6.1 Business use at NNWW
- The case is the main work object. Its category drives the service level (SL-xxx), routing to team, reporting and later ML categorisation.
- Cases are created by agents, by MiPortal forms (G15, case type and category from the form), and by email-to-case (case type per mailbox).

### 6.2 Prerequisites
1. Case catalogs NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG imported and **active**, object type Case (2886).
2. Status schemas built (CG-04).
3. Case types in **draft**. The catalog must be picked while the case type is a draft (SG Nov p.475, p.490).
4. Service levels SL-STD, SL-URG, SL-REG, SL-FIN, SL-FLD, SL-STD-H defined (CG-04 §5.0.0).

### 6.3 Configuration steps
1. **Catalogs.** Load the four case catalogs by import (section 4.2). Object Types Supported = "2886" only. Activate.
2. **Case type.** System Settings > All Settings > Cases > Case Types. Copy a template. Enter the Z-code (up to 4 characters) (SG Nov p.474-475 §21.1.1).
3. Step 12 of the case type setup: "(Optional) Select a service catalog for the case type." Pick the catalog from 3.5. Only catalogs set up for cases are offered (SG Nov p.475).
4. For ZCMP: primary NNWW_RG; add NNWW_CA as additional catalog only if the tenant offers it **[verify in tenant]**.
5. Activate the case type.
6. **Service level determination.** System Settings > All Settings > Cases > Service Level Determination. Adapt Columns (up to 15 columns incl. result). Rows are AND within a row, evaluated top to bottom, first match wins. Activate (SG Nov p.481-484 §21.1.7). Whether category columns are offered is **[verify in tenant]**. NNWW rows (CG-04 T5):

| Row | Case type | Category / condition | Result |
|---|---|---|---|
| 1 | ZINC | MF_INC_PLANNED | SL-STD |
| 2 | ZINC | * | SL-URG |
| 3 | ZWQL | RG_WQL_ILLNESS | SL-URG |
| 3a | ZWQL | Priority Immediate | SL-URG |
| 4 | ZCOL | Reconnection (BP_COL_RECON) + Immediate | SL-URG |
| 4a | ZWQL | RG_WQL_FLOW | SL-STD [confirm] |
| 5 | ZWQL / ZCMP / ZBKF | * | SL-REG |
| 6 | ZADJ | * | SL-FIN |
| 7 | ZFLD / ZMTR / ZNSV | Immediate | SL-URG |
| 8 | ZFLD / ZMTR / ZNSV | * | SL-FLD |
| 9 | * | Urgent | SL-STD-H |
| 10 | * | * (catch-all) | SL-STD |

7. **Routing to team.** Case Routing to Team decision table with case type, category, division, language and account class (CG-04 T1R9; SG Nov p.483-484 §21.1.9).
8. **Determination WQ code.** Copy the S/4 WQ code (ZW1-ZW4) from the RG_WQL L2 into case field "WQ code" (CG-04 P91). Mechanism **[verify in tenant]**.
9. **Email-to-case.** Email > Channel Settings: Object = Case, Case Type and Default Account per mailbox (SG Nov p.399, p.408 §19.3.8.1). Limit 20 email channels per tenant. The catalog comes from the case type.
10. **Mandatory category.** See 6.6.
11. **Note templates.** 15 case-note templates NT-BILL … NT-OTH (Response Template / Case / Note) (ILNT; SG Nov p.383-384 §18.3-18.4). Feature Activation Hub switch is irreversible (CG-03 T63).
12. **Optional AI (after go-live).** System Settings > All Settings > AI Configuration > Predictive AI > Case Categorization (SG Nov p.670-671 §35.1.1.1-35.1.1.2). Or Business Information Extraction with classes Category Level 1-4 (SG Nov p.704 §35.2.8.1).

### 6.4 Field / value table

| Field | NNWW rule | Source |
|---|---|---|
| Case Type | Z-code from CG-04 T2 | CG-04 |
| Category Level 1 (ID / Display ID) | Required | SG Nov p.844 |
| Category Level 2 | Required (target: lowest level) | BPD-03 T15R1 |
| Category Level 3 | Only MF_MTR_EXCH_Wn | CG-04 T42R4 |
| Category Level 4 | Not used | CG-04 T37R1 |
| Priority | Used by SLA rows 3a, 4, 7, 9 | CG-04 T5 |
| Service Level | Set by determination | CG-04 T5 |
| WQ code | From RG_WQL L2 | CG-04 P91 |
| Source / channel | Phone, Email, Walk-in, Portal … (values to verify: Walk-in, Social media, SMS) | CG-03 §4.2.3-4.2.5 |

### 6.5 Catalog assignment
- One catalog per case type (see 3.5). SAP text says "a service catalog" (singular).
- Catalog must exist and be active before the case type, and must be set while the case type is a draft.

### 6.6 Mandatory and validation rules
- Target: save validation blocks a case without category / sub-category (BPD-03 T15R1; BPD-09 T28R1).
- The SAP guides do not describe a standard "category mandatory" switch on the case type **[verify in tenant]**.
- Options: Dynamic Property Rules ("required") on Case. Case is a supported entity, with restricted availability (support ticket) (SG Nov p.144). Or custom logic Validation on Case (restricted, support ticket) (SG Nov p.139 §11.2.7; steps p.112 §11.2.1). Whether the category fields can be selected in the rule is **[verify in tenant]**.
- Leaf-only selection (e.g. BP_ADJ not allowed alone): only by custom logic, if supported **[verify in tenant]**.

### 6.7 Automation
- SLA and routing by decision tables (6.3 steps 6-7).
- MiPortal forms (G15) create the case with case type and category from the form (BPD-03 T11R3). Case type and category per form [confirm] (BPD-03 T23R26).
- Case Categorization ML: needs at least 1,000 categorized cases plus 500 per category value; readiness report first; up to 4 levels; default confidence 60; predicts only for cases created after activation (SG Nov p.669-674). Not at go-live.
- GenAI Business Information Extraction: short samples up to 150 characters, format "Catalog ID#Category ID" (SG Nov p.704). Note: SG Jan uses "-" (SG Jan p.550). CG-00 T5R8 records the "#" separator.
- One open case per premise and category (BPD-03 P123) — mechanism [verify in tenant].

### 6.8 Reporting
- Case volumes by Category Level 1 and 2, by case type, by service level (CG-09 §10.12).
- R6 Cases per agent (AN05, standard story copy).
- SAP describes standard stories for cases and emails only (CRG test K09).
- Stories are not transported; rebuild in PRD (CRG).

### 6.9 Test cases (adds to CG-04 CT-1 to CT-9, SC01-SC14)

| ID | Steps | Expected result |
|---|---|---|
| SC-CS-01 | Create case type ZADJ in draft. Open the catalog field. | Only case catalogs are offered. NNWW_CR is not offered. |
| SC-CS-02 | Create a ZADJ case. Open Category. | Only Billing & Payments categories show. SL-FIN is set (CG-04 T309). |
| SC-CS-03 | Create a ZINC case with MF_INC_PLANNED. | SL-STD (row 1 before row 2). |
| SC-CS-04 | Create a ZWQL case with RG_WQL_ILLNESS. | SL-URG; WQ code = ZW4. |
| SC-CS-05 | Save a case with no category as Z_CSR. | Save is blocked (if the chosen method works). |
| SC-CS-06 | Deactivate a test category in DEV. | Category no longer selectable; cannot be re-activated (SG Nov p.497). Record what existing cases show [verify in tenant]. |
| SC-CS-07 | Import the same catalog file in TEST. Transport case type ZADJ by change project. | Case type in TEST finds NNWW_BP by display ID. |
| SC-CS-08 | Create ZCMP. Check catalogs offered. | RG categories; CA categories only if additional catalogs work. |

### 6.10 Open decisions
SC-D03 (ZCMP catalog), SC-D04 (water quality extras, low-pressure boundary), SC-D05 (complaints), SC-D06 (claim, bill correction, budget billing), SC-D02 (mandatory method), ZHBL / ZTPJ (CG-04 P110, P309).

### 6.11 References
SG Nov p.474-475 §21.1.1; p.481-484 §21.1.7-21.1.10; p.489-490 §21.3.2.1; p.496-499 §22; p.669-674 §35.1.1; p.704 §35.2.8.1; p.844 §45.7.5.3.1; p.1062 §56.5.7. SG Jan p.367, p.381-382, p.388-391. CG-04 v1.3 §5.0.0, §5.0.0G, §5.0.0QA, §5.0.1, §5.1; BPD-03 v0.7; BPD-07 v0.6.

---

## 7. Letter interaction

### 7.1 Business use at NNWW
- **Outbound letters:** S/4HANA produces all letters and bills. SCv2 sends emails only. An SCv2 outbound letter interaction is **not used**, because SAP Document Presentment by OpenText is not used (CG-03 §4.5, T65R8, T78R6; SAP: outbound letters are created with it, SG Nov p.406). The CSR requests a letter (L01-L13) from the case through D3 / D7; S/4 sends it; history shows on the contract account Correspondence tab (CG-03 T74; OMCD).
- **Inbound letters:** open in BPD-08.
  - Option A (recommended): scan as PDF and attach as ZCOR to the case.
  - Option B: letter interaction created by a scanning API. Needs a capture product, an API build, and the letter interaction service and app on roles.
  - Option C: the agent creates the letter interaction by hand in the case detail view by attaching the scanned image. SAP describes this: "you can create a new letter interaction in case detail view by attaching a scanned image" (SG Nov p.406 §19.3.7). No API is needed. Needs the letter interaction service and app on roles.
- BPD-09 T19R1 says letter contacts are entered manually as interactions. This matches option C, not option A. See SC-D09.

### 7.2 Can a service catalog be used on a letter interaction?

**No, not as documented.** The catalog field "Object Types Supported" lists only Case 2886, Phone 86, Chat 1976 and Email 39 (SG Nov p.899 §45.7.20.2.1; SG Jan p.705). The Letter Interaction sections do not mention categories or catalogs (SG Nov p.406-407 §19.3.7; SG Jan p.313 §18.3.6). Letter Interaction is also not a Dynamic Property entity (SG Nov p.144) and not a custom logic entity (SG Nov p.139). It **is** a code list restriction entity (SG Nov p.152), so it has some code fields [verify which in tenant].

**Standard way to categorize a letter at NNWW:**
1. Categorize the **case** the letter belongs to, with the case catalogs. SAP states "You can create new cases based on incoming letter interactions" (SG Nov p.406-407).
2. For outbound letters, the letter type (L01-L13 → S/4 correspondence type Z3xx via value mapping UC_SCV2_S4_LETTER) is the category of the letter.
3. Only if NNWW needs a contact reason on the letter itself (option B or C): add an extension field "Contact reason" with a custom code list holding the CR_ values (SG Nov p.150 §11.6). Whether extension fields can be added to Letter Interaction is **[verify in tenant]**.

### 7.3 Prerequisites (option B or C)
1. Option B only: scanning / capture product and API build (CG-03 4.5.2B).
2. Role: Settings > Users and Control > Roles > add the letter interaction business service and letter interaction app (SG Nov p.402 §19.1.10, p.406-407 §19.3.7.1). CG-01 step 2: only "if letters are logged".

### 7.4 Configuration steps

Option A (recommended):
1. Attachment type ZCOR available on Case (CG-03).
2. No letter interaction service on roles.
3. Agent creates or opens the case, attaches the scan as ZCOR, sets case type and category (section 6).
4. For outbound: agent uses Request Letter (D3 / D7) from the case.

Option B:
1. Add letter interaction service and app to roles (7.3).
2. Build the inbound API from the scanning product (SG Nov p.406-407).
3. Optional: extension field "Contact reason" with code list ZCR_LETTER (same values as NNWW_CR) **[verify in tenant]**.
4. Create the follow-up case from the letter interaction and categorize the case.
5. Note types: ZCST, ZINT, ZMIG only if ZMIG_CHANNEL maps letters to Letter Interaction (CG-03 §4.4.1). Migration documents map letter history to Task (conflict C8).

Option C:
1. Add letter interaction service and app to roles (7.3 step 2).
2. Agent opens the case, creates the letter interaction from the case detail view and attaches the scanned image (SG Nov p.406). The exact screen path is **[verify in tenant]**.
3. Case type and category are set on the case (section 6). The letter interaction itself has no catalog.
4. Optional: extension field "Contact reason" as in option B step 3 **[verify in tenant]**.

### 7.5 Field / value table

| Field | Option A | Option B | Option C |
|---|---|---|---|
| Object | Case + ZCOR attachment | Letter Interaction (API) + Case | Letter Interaction (manual, from case) + Case |
| Category | Case Category L1-L2 | Case Category L1-L2; letter: none in standard | Case Category L1-L2; letter: none in standard |
| Contact reason | Not captured for the letter | Extension field [verify in tenant] | Extension field [verify in tenant] |
| Outbound letter type | L01-L13 → Z3xx | same | same |
| History | S/4 correspondence history (isu_c4c_v2_corresp_hist_get) | same | same |

### 7.6 Mandatory and validation rules
- The case category rules (6.6) apply.
- No rule on the letter interaction is possible with Dynamic Properties or Validations (not supported entities, SG Nov p.144, p.139).

### 7.7 Automation
- Option B: inbound API creates the letter interaction. Case creation from it is agent-driven (SG Nov p.406-407).
- Failed outbound letters appear in a "Failed letters" view (CG-03).

### 7.8 Reporting
- Inbound letters: count cases with a ZCOR attachment, or letter interactions (option B or C) [verify data source].
- Outbound letters: S/4 correspondence reporting (about 157 k correspondence documents a year stay in S/4).

### 7.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-LT-01 | In Catalog Definition, open the entity list for NNWW_CR. | Record whether Letter Interaction is offered. Expected: not offered (SG Nov p.899). |
| SC-LT-02 | Option A: create ZBIL case, attach a scanned letter as ZCOR, set BP_BILL_EXPL. | Case saved with category and attachment. |
| SC-LT-03 | Option A: from the case, request letter L02. | Request sent via D3 / D7; letter appears in S/4 correspondence history. |
| SC-LT-04 | Option B only: create a letter interaction via API; create a case from it. | Case linked to the letter; case category set by agent. |
| SC-LT-05 | Option C only: open a ZBIL case, create a letter interaction from the case detail view with a scanned image. | Letter interaction linked to the case; no category field on the letter; case category set. |

Also run LR01-LR12, LRT-1 to LRT-9, OT-1 to OT-9.

### 7.10 Open decisions
SC-D09 (inbound option A, B or C; letter as interaction), 13 vs 16 letter types (BPD-08), Spanish.

### 7.11 References
SG Nov p.402 §19.1.10; p.406-407 §19.3.7; p.899 §45.7.20.2.1; p.144 §11.3; p.139 §11.2.7; p.150 §11.6; p.152 §11.7. SG Jan p.313 §18.3.6; p.705. CG-03 v1.1 §4.5-4.5.3, T65, T73, T74, T78; OMCD; CG-01 v1.1 step 2; Release Watch v1.3 ("New Channel Type for Letter Interactions", 2025-10-04).

---

## 8. Phone interaction (live CTI call)

### 8.1 Business use at NNWW
- Zoom Contact Center and Zoom IVR carry about 9,571 calls a month. Zoom does routing, IVR, recording and telephony KPIs.
- The call pops in the SCv2 agent desktop. The agent identifies the caller, records the contact reason, adds notes, and creates or links a case.

### 8.2 Prerequisites
1. Connector: Synqed (option A) or own adapter D8 (option B). Both need Zoom Smart Embed (CCPO; CTI guide).
2. Roles: ctiService with app cti (agents) and ctiAdmin (administrators, CTI configuration settings); phoneService (sap.crm.phoneservice.uiapp.phone); Agent Desktop; Service Catalog apps (SG Nov p.1031-1032 §53.1-53.1.2).
3. NNWW_CR active with object type Phone (86).

### 8.3 Configuration steps
1. **Provider.** System Settings > Agent Desktop > Live Interaction Widget Settings (SG Nov p.391 §19.1.3). Provider "Zoom Contact Center", ID ZOOM_CC (proposal). Note: SAP also has System Settings > All Settings > CTI > CTI Configuration (SG Nov p.1033 §53.1.3). Which one applies to the connector is **[verify in tenant]** (conflict C5).
2. **Channel.** Type Phone, Identify Customer By Phone (proposal; see the note in 5.3 step 2 about the SAP table) **[verify in tenant]**, Active. Channel ID ZOOM_VOICE (CG-03) or PHONE (CTI guide) [confirm].
3. Activate Outbound Telephony (click-to-call). Call Attached Data "None" until test T08.
4. **CSP.** Add Zoom domain as script source (SG Nov p.1033). A frame source entry is not in the SAP text: add it only if the widget needs it **[verify in tenant]**.
5. **General Settings.** Open Agent Desktop; Create Activity from Interaction inbound and outbound (SG Nov p.390).
6. **Caller identification.** Individual Customer, Account, Contact on; Employee, Supplier, Supplier Contact, Lead off (CTI guide D).
7. **Catalog entity.** Catalog Definition > NNWW_CR > tick Phone call. No other catalog flagged for Phone.
8. **Mandatory reason.** Dynamic Property Rules on Phone Call, role Z_CSR, category required (SG Nov p.144; CG-01 step 14). Restricted availability: support ticket first (SG Nov p.144 Note). Test K05, AD-12, AD-19.
9. **Interaction Log extension fields.** ZIL_IDCHK "Identity check" and ZIL_OUTCOME "Contact outcome" on Phone Call; mandatory for Z_CSR (CG-01 §2.4.2 steps 13-19).
10. **Phone numbers** in E.164 (+1…) (KBA 3705829; CTI guide part A).

### 8.4 Field / value table

| Field | NNWW value | Source |
|---|---|---|
| Category (Session Information) | NNWW_CR reason | SG Nov p.432; CRG |
| Notes | KB-NT-001 block copied in | ILNT; KB |
| Identity check (ZIL_IDCHK) | 01 Account number and name; 02 Service address and name; 03 Security PIN or question; 04 Authorized person; 09 Not verified – information only | CG-01 T17 |
| Contact outcome (ZIL_OUTCOME) | 01 Resolved; 02 Case created; 03 Field visit or service order requested; 04 Transferred; 05 Callback promised; 06 Information only | CG-01 T17 |
| ANI | Caller number | CTI guide |
| CustomerID | BP number if IVR found the caller | CTI guide |
| Custom_1 | Contract account | CG-03 (order to agree, C6) |
| Custom_2 | IVR intent | CG-03 |
| Custom_3 | IVR authentication flag Y / N | CG-03 |
| Custom_4 | Language / queue | CG-03 |

CAD fields are shown as-is in the live activity center. Any other use needs an extension (SG Nov p.443-444).

### 8.5 Catalog assignment
- NNWW_CR, object type Phone (86) (SG Nov p.899).
- Using IVR intent (Custom_2) to pre-fill the category is not standard **[verify in tenant / extension]**.

### 8.6 Mandatory and validation rules
- Same as chat (5.6), entity Phone Call. Phone Call is a Dynamic Property entity and a custom logic entity (SG Nov p.144, p.139).
- KBA 3573613 risk: widget interactions may ignore Interaction Log form changes. Test K05. Fallback: R4.

### 8.7 Automation
- NOTIFY: screen pop, no record. ACCEPT: phone call activity with start time and external reference. END / UPDATEACTIVITY: end time and RecordingId. TRANSFER. Click-to-call outbound (SG Nov p.434-437 §19.7.1).
- Transcript API (SG Nov only): phone-service phoneCalls then transcript-service hostObjectType 86 (SG Nov p.437-441). The sample payload has no category field **[verify in tenant]**.
- Wrap-up reason: captured in SCv2 only (proposal, CRG T10 #3). If wrap-up stays in Zoom, value mapping ZCS_WRAPUP_REASON (D8) is the alternative (CG-03 T6R2; IR row 4). Never both.

### 8.8 Reporting
R1-R4 (CRG). Abandoned and IVR-only calls come from Zoom analytics. Count interactions, not cases.

### 8.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-PI-01 | Dummy adapter sends NOTIFY then ACCEPT. | Screen pop; phone call activity created (worked 17 Dec 2026, CRG §7). |
| SC-PI-02 | Open Category in Session Information. | Only NNWW_CR reasons; no catalog drop-down. |
| SC-PI-03 | End call with no reason as Z_CSR (K05). | Save blocked; or call appears in R4. |
| SC-PI-04 | Send CAD Custom_2 = HBL. | Shown in live activity center; category not set automatically (standard). |
| SC-PI-05 | Transfer call to a second agent (K06). | Record whether one or two activities are created. |
| SC-PI-06 | Select CR_PAY, create case from Linked Items. | Case linked; record whether category copies [verify]. |

Also run PCT-1 to PCT-12, CTI T01-T16, AD-9 to AD-21.

### 8.10 Open decisions
SC-D01, SC-D02, SC-D07, SC-D08, SC-D11 (CTI path / channel ID), C6 (CAD layout), C12 (XML vs JSON, ACCEPT).

### 8.11 References
SG Nov p.390-391 §19.1.1-19.1.3; p.404 §19.3.2; p.431-441 §19.6-19.7.1; p.144 §11.3; p.139 §11.2.7; p.899; p.1031-1033 §53.1. CG-03 v1.1 §4.2.0 T2-T10; CTI Phone Integration Setup Guide v1.1 parts A, D; CTI Checklist v1.1; CCPO v1.1; CG-01 v1.1 §2.4.2; CRG v1.0.

---

## 9. Phone call (activity)

### 9.1 Business use at NNWW
- The Phone Call activity is the stored record of every call: CTI inbound and outbound, click-to-call, and calls made outside the system (Log Call from the case, PC12).
- It holds the contact reason (category), call result, notes (ZCST, ZINT, ZMIG) and callback.
- Migration: 24 months of CRM calls load as Phone Call (initial load supported).

### 9.2 Prerequisites
- Role: phoneService and UI app sap.crm.phoneservice.uiapp.phone (SG Nov p.1031 §53.1).
- NNWW_CR with object type Phone (86).
- Phone call number range (card S234).

### 9.3 Configuration steps
1. **Call Results.** System Settings > All Settings > Phone Calls > Call Results > Add. Enter Code and Description (SG Nov p.1032 §53.1.1). Proposed list (CG-03 §4.2.0) [confirm in BPD-09]:

| Code (proposal) | Description |
|---|---|
| Z01 | Resolved |
| Z02 | Case created |
| Z03 | Callback required |
| Z04 | Transferred |
| Z05 | Abandoned / dropped |
| Z06 | Wrong number |
| Z07 | Voicemail left (outbound) |

   Code format is **[verify in tenant]**. CG-03 §4.9 IC02 has 5 results and card S233 has a different list (conflict C3).
2. **Catalog.** NNWW_CR flagged for Phone (same as 8.3 step 7).
3. **Mandatory.** Dynamic Property Rules on Phone Call (category, and call result if decided) (SG Nov p.144).
4. **Note types.** Assign ZCST, ZINT, ZMIG to Phone Call (CG-03 T59). An assignment cannot be removed after first use (SG Nov p.382 §18.2). SAP also says reuse of a custom note type across entities can be restricted: once assigned to one entity, it cannot be used for others (SG Nov p.381 §18.1). CG-03 T59 uses ZCST / ZINT on Case and Phone Call, so check this setting first **[verify in tenant]**.
5. **Code list restrictions** on Phone call if needed (SG Nov p.152 §11.7).
6. **Callback.** In Log Call, the call result "Callback Required" asks for a callback date and time (SG Nov p.1034 §53.3). SAP shows it as a value in the call result drop-down. Whether it is delivered or must be created as a call result (Z03) is **[verify in tenant]**. Do not create a second "callback" result if one is delivered. Callback → task TK01; overdue via scheduled autoflow TK06.

### 9.4 Field / value table

| Field | NNWW rule | Source |
|---|---|---|
| Direction | Inbound / Outbound | SG Nov p.1031 |
| Subject | Set by CTI or agent | SG Nov p.1031 |
| Account / Contact / Individual customer | From caller identification | CTI guide |
| Employee | Agent | SG Nov p.1031 |
| Start / end time, duration | From CTI events | SG Nov p.1031, p.434-437 |
| Category | NNWW_CR reason | SG Nov p.899 |
| Call Result | List in 9.3 | SG Nov p.1032 |
| Callback date and time | When "Callback Required" | SG Nov p.1034 |
| Identity check / Contact outcome | ZIL_IDCHK / ZIL_OUTCOME | CG-01 T17 |

Overlap warning (C3): ZIL_OUTCOME (Resolved / Case created / Transferred / Callback promised) duplicates Call Results. The custom Callback date duplicates the standard callback date. Recommendation: on Phone Call use the **standard Call Result and standard callback**. Keep ZIL_OUTCOME only for In-Person (SC-D12).

### 9.5 Catalog assignment
NNWW_CR, object type Phone (86). The Service Category Path app shows the path on a phone call (SG Nov p.301).

### 9.6 Mandatory and validation rules
As 8.6. Log Call from a case is not a widget interaction, so Dynamic Properties should apply there **[verify in tenant]**.

### 9.7 Automation
- CTI ACCEPT creates the Phone Call (8.7).
- **SC-I08** (decision IN-18): measure 4 weeks first. Build only if 5 % or more of agent cases with source Phone or Walk-in have no interaction. If built: a Cloud Integration job every 15 minutes picks cases at least 30 minutes old, creates a Phone Call or ZWLK interaction, sets the reason by mapping case category → contact reason (e.g. BP_HBL → CR_HBL; no match gives no reason), skips duplicates and business accounts. These records have no number or duration and are excluded from call-time reports.
- No standard setting and no Autoflow action creates an interaction (CG-03 §4.2.5).

### 9.8 Reporting
R1-R4; call result counts; R5 repeat contacts (AN04). Query Designer model for phone call: test K09.

### 9.9 Test cases

| ID | Steps | Expected result |
|---|---|---|
| SC-PC-01 | Open a case; Log Call; pick reason CR_BILL and result Z01. | Phone Call on case timeline with category and result. |
| SC-PC-02 | Log Call with "Callback Required". | Date and time are requested; task TK01 created (if built). |
| SC-PC-03 | Save Log Call with no reason as Z_CSR. | Save blocked. |
| SC-PC-04 | Click-to-call from a contact. | Outbound phone call activity; reason can be set. |
| SC-PC-05 | Load a migrated CRM call with a category code. | Category mapped to CR_ value; unmapped goes to CR_OTH. |
| SC-PC-06 | (If SC-I08 built) Create a phone case with BP_HBL, no interaction, wait 45 min. | Phone Call created with CR_HBL, no duration. |

### 9.10 Open decisions
SC-D12 (call results vs ZIL_OUTCOME), SC-D13 (SC-I08), SC-D02.

### 9.11 References
SG Nov p.1031-1034 §53; p.382 §18.2; p.152 §11.7; p.144 §11.3; p.301 §13.2.5; p.899. SG Jan p.795 §48. CG-03 v1.1 §4.2.0, §4.2.5 T40-T41, T59; card S233, S234; IR v1.4 "Value mappings" rows 4, 12; CG-01 v1.1 §2.4.2; Data Migration Design v1.7.

---

## 10. Build order and transport

### 10.1 Build order (each tenant)

| Step | Action | Why |
|---|---|---|
| 1 | Sign off the catalog workbook (BPD-03, BPD-09) | IDs cannot change after entry |
| 2 | Add Service Catalog business service to admin and agent roles | Needed to see and use catalogs |
| 3 | Export the Service Catalog / Service Category import template from the tenant | Correct columns |
| 4 | Import the 5 catalogs in Simulation Mode; fix errors | Catches errors before data is created |
| 5 | Import for real; review in Catalog Definition | |
| 6 | Translate (only if Spanish is decided) | |
| 7 | Activate catalogs | Cannot be undone |
| 8 | Status schemas | CG-04 |
| 9 | Case types in draft; select catalog; activate | Catalog only in draft |
| 10 | Service level determination, routing to team / employee | Use category IDs |
| 11 | Agent desktop: widget provider, channels, General Settings, CSP | Chat and phone |
| 12 | Call Results | Phone call |
| 13 | Extension fields, code lists, Dynamic Property Rules | Mandatory rules |
| 14 | Note types and templates | Feature switch irreversible |
| 15 | Tests in this document plus CG-04 / CG-03 tests | |
| 16 | Reports R1-R6 (rebuild per tenant) | Stories not transported |

### 10.2 Transport

| Object | How it moves | Source |
|---|---|---|
| Catalogs and categories | **Not** by change project. Master data. Import the same file in each tenant. Keep the same Catalog Display ID in all tenants **before** transporting case types | SG Nov p.1062 §56.5.7 |
| Case types | Change project (initial and delta load). Need matching catalog display IDs | SG Nov p.1062 |
| SLA and routing decision tables | Not transported. TSV export / import. Re-create with the same display ID (routing table IDs inside the case template version are transported) | SG Nov p.1062 |
| Service levels | Not transported | SG Nov p.1062 |
| Call Results, widget settings, Dynamic Properties, extension fields | Change project scope **[verify in tenant]** | — |
| Stories / reports | Rebuilt in PRD | CRG |

### 10.3 What cannot be undone

| Item | Effect | Source |
|---|---|---|
| Category ID entered | Cannot be changed | SG Nov p.496 |
| Catalog or category activated, then deactivated | Cannot be activated again | SG Nov p.497 |
| Catalog on case type | Must be set in draft; "You cannot add a catalog later" | SG Nov p.475, p.490 |
| Catalog entities after activation | Not stated whether they can change **[verify in tenant]**. Decide before activation | — |
| Note type assignment | Cannot be removed after first use. If reuse across entities is restricted, a note type assigned to one entity cannot be used for others | SG Nov p.381-382 |
| Feature Activation Hub switch (note templates) | Irreversible | CG-03 T63 |

---

## 11. Open decisions

| ID | Decision | Options | Recommendation | Owner BPD |
|---|---|---|---|---|
| SC-D01 | Catalog model and levels for interactions | A: two families (4 case catalogs + one-level NNWW_CR). B: single consolidated 2-level catalog (BPD-03 P19, BPD-09 P19). C: NNWW_CR with 2 levels | A. Faster for agents; avoids catalog choice; case detail is kept on the case. Change BPD-09 P265 to "contact reason on every interaction" | BPD-03 / BPD-09 |
| SC-D02 | How to make category mandatory | A: Dynamic Property "required" (role Z_CSR). B: custom logic validation. Both have restricted availability and need a support ticket (SG Nov p.144, p.139). C: report R4 only | A, tested in K05; C as fallback; B only if A fails. Open the support tickets early | BPD-09 / build |
| SC-D03 | ZCMP catalog | A: RG primary + CA additional. B: CA only. C: RG only | A if "multiple catalogs per case type" works in tenant; else C | BPD-03 / BPD-08 |
| SC-D04 | Water quality extras and low-pressure boundary | Add RG_WQL_CLOUDY, RG_WQL_PARTICLE with WQ codes; RG_WQL_FLOW SL-STD | Add both with WQ codes from BPD-07; main problem = MF_FLD_PRESSURE, customer flow test = RG_WQL_FLOW | BPD-07 / BPD-03 |
| SC-D05 | Complaint categories | 3 (CG-04) or 9 (BPD-03 T14R3) | 9 + CA_CMP_OTH as in 3.3.2 | BPD-03 / BPD-08 |
| SC-D06 | Claim, bill correction, budget billing | Category under existing case type, or new case types (ZCLM etc.) | Categories: CA_CMP_CLAIM; bill correction under BP_ADJ; budget billing under BP_ARR [confirm] | BPD-03 / BPD-04 |
| SC-D07 | Reason for vendor, wrong-number, silent calls | Add CR_NOSVC, or use CR_OTH | Add CR_NOSVC | BPD-09 |
| SC-D08 | Interaction category to case | Agent sets both; or extension to copy | Agent sets both; check standard copy in tenant | BPD-09 / BPD-03 |
| SC-D09 | Inbound letters | A: ZCOR on case. B: letter interaction via API. C: manual letter interaction from the case with a scanned image (SG Nov p.406; matches BPD-09 T19R1) | A, or C if BPD-09 needs letters counted as interactions. Category on the case in all options. No letter interaction catalog | BPD-08 / BPD-09 |
| SC-D10 | Chat at go-live | Yes if Zoom chat licensed; else Phase 2 | Decide after licence; fix chatService error first | BPD-09 / City IT (MP-D06) |
| SC-D11 | CTI path and phone channel ID | Live Interaction Widget Settings or CTI Configuration; ZOOM_VOICE or PHONE | Follow connector vendor; one channel ID in all documents | BPD-09 / City IT |
| SC-D12 | Call result vs ZIL_OUTCOME, callback date | Standard Call Result + callback; or ZIL_OUTCOME + custom date | Standard on Phone Call; ZIL_OUTCOME for In-Person only | BPD-09 |
| SC-D13 | SC-I08 automatic interaction | Build or not after 4-week measurement | Measure first (IN-18) | BPD-09 |
| SC-D14 | Catalog header IDs | NNWW_BP / _CA / _MF / _RG / _CR or other | NNWW_xx as in 3.2 | BPD-03 |
| SC-D15 | Spanish translation | Yes / No | Only if required | BPD-03 |
| SC-D16 | ZHBL and ZTPJ | Keep case types, or make categories | Decide before case type build | BPD-03 / BPD-04 |
| SC-D17 | Restricted visibility of sensitive categories | SAP option if any; or separate case type with access restriction | Verify in tenant; else restrict by case type | BPD-07 / BPD-03 |
| SC-D18 | CRM history mapping to new IDs | Map all to new IDs; or map to _OTH | Map where possible (enables ML later) | Migration |

---

## 12. References

### 12.1 SAP sources

| Ref | Document | Sections / pages used |
|---|---|---|
| SG Nov | Solution Guide for SAP Service Cloud Version 2, November 2026 (1112 pages) | p.112 §11.2.1; p.124 §11.2.3.1; p.139 §11.2.7; p.144-146 §11.3; p.150 §11.6; p.152-154 §11.7; p.273; p.285, p.296, p.301 §13.2.5; p.381-384 §18.1-18.4; p.390-391 §19.1.1-19.1.3; p.399, p.402 §19.1.10; p.403-408 §19.3.1-19.3.8; p.411 §19.4; p.431-448 §19.6-19.7.4; p.474-475 §21.1.1; p.481-484 §21.1.7-21.1.10; p.489-490 §21.3.2.1; p.496-499 §22-22.3; p.563 §28.4.1; p.669-674 §35.1.1; p.704 §35.2.8.1; p.813 §45.1.2; p.826 §45.7; p.844 §45.7.5.3.1; p.896-900 §45.7.19-45.7.20; p.941 §47.2; p.1031-1034 §53; p.1062 §56.5.7 |
| SG Jan | Solution Guide for SAP Service Cloud Version 2, January 2026 (824 pages) | p.203, p.205; p.230-231 §13.2.5; p.310-313 §18.3.5-18.3.6; p.333 §18.6; p.335-339; p.367 §19.1.1; p.373-375; p.381-382 §19.3.2.1; p.388-391 §20-20.3; p.450 §25.4.1; p.517-521 §31.1.1; p.550 §31.2.8.1; p.631 §41.1.2; p.641 §41.6; p.702-705 §41.6.16-41.6.17; p.728 §43.2; p.795 §48 |
| AO | SAP Service Cloud Add-On for Utilities guide | p.39 §1.5.5 (Premise Cases tab). No catalog content |
| KBA 3573613 | Interaction Log form changes and widget interactions | as cited in CG-01 / CRG |
| KBA 3705829 | Phone number format (E.164) | as cited in CTI guide |

### 12.2 NNWW project documents

| Ref | Document | Version / date |
|---|---|---|
| CG-00 | Utility_Client_SCv2_CG-00_Index_Landscape_and_Go-Live | v1.4 |
| CG-01 | Utility_Client_SCv2_CG-01_Tenant_Foundation | v1.1 |
| CG-03 | Utility_Client_SCv2_CG-03_Agent_Desktop_Channels_Notes_and_Knowledge | v1.1 |
| CG-04 | Utility_Client_SCv2_CG-04_Case_Management | v1.3 |
| CG-08 | Utility_Client_SCv2_CG-08_Integration | v1.1 |
| CG-09 | Utility_Client_SCv2_CG-09_AI_and_Analytics | v1.1 |
| CAT | NNWW_SCv2_BPD_Catalogue | v2.5 (final for approval) |
| WP | NNWW_SCv2_BPD_Workshop_Pack | v2.0 |
| BPD-03 | BPD draft 03 (complaints, case categories) | v0.7 |
| BPD-04 | BPD draft 04 | v0.6 |
| BPD-05 | BPD draft 05 (collections, arrangements) | v0.6 |
| BPD-07 | BPD draft 07 (water quality) | v0.6 |
| BPD-08 | BPD draft 08 (correspondence) | v0.6 |
| BPD-09 | BPD draft 09 (inbound contacts) | v0.7 |
| BPD-10 | BPD draft 10 (new service) | v0.3 |
| CRG | NNWW_SCv2_Contact_Reporting_and_Agent_Activity_Setup_Guide | v1.0, 17 Dec 2026 |
| ILNT | NNWW_SCv2_Interaction_Log_Note_Templates_Guide | v1.0, 19 Dec 2026 |
| KB | NNWW_SCv2_KB_Article_Note_Templates (KB-NT-001) | v1.0 |
| CTI | NNWW_SCv2_CTI_Phone_Integration_Setup_Guide and Checklist | v1.1, 20 Dec 2026 |
| CCPO | NNWW_Contact_Centre_Platform_Options | v1.1 |
| OMCD | NNWW output management and correspondence design | current |
| MPD | NNWW_SCv2_MiPortal_Impact_and_Integration_Design | v1.0 |
| IR | NNWW_SCv2_Integration_Register | v1.4 |
| RW | NNWW_SCv2_Release_Watch | v1.3 |
| DMD | NNWW_SCv2_Data_Migration_Design | v1.7 |
| CMD | NNWW_CRM7_to_SCv2_Consolidated_Migration_Document | v1.8 |

Not used as a decision source: scv2-notes-realtime-usage-and-configuration-guide (superseded; refers to SEW, conflict C9). CG-04 §13.4 sample tables (T347, T349, T313, T315) hold generic sample values and are not NNWW decisions.
"""


if __name__ == "__main__":
    build()
