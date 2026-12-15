# -*- coding: utf-8 -*-
"""NNWW - CRM 7.0 developments in detail, from RFP Attachment A. Word document v1.0. Data: nnww_crm_developments_rfp_data.py"""
import os, sys
from collections import Counter
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches, RGBColor
from nnww_docx_style import BrandedDoc, HDR_FILL, ALT_FILL
from nnww_crm_developments_rfp_data import GROUPS, DEV

OUT = os.path.join(os.path.dirname(HERE), "Solution Design", "Service Cloud", "Latest Docs", "NNWW_CRM_7.0_Developments_in_Detail_from_RFP_v1.0.docx")
N = len(DEV); cx = Counter(d["cx"] for d in DEV); cat = Counter(d["cat"] for d in DEV)
ORDER = ("Retire", "Standard", "Configuration", "S/4HANA back office", "S/4HANA by link")
assert N == 51 and cx['High'] == 1 and sum(cat[c] for c in ORDER) == N

D = BrandedDoc("NNWW  |  CRM 7.0 Developments in Detail  |  v1.0 draft", "Nammiai  |  Draft for review")
T, B, P = D.table, D.bullet, D.body
D.title("CRM 7.0 Developments in Detail", "Only the developments that belong to CRM, taken from the RFP attachment",
        "Newport News Waterworks – CRM 7.0 replacement with SAP Service Cloud V2")
T(["Item", "Detail"], [
    ("Status", "Draft v1.0 for review, 15 December 2026"),
    ("Source", "RFP #26-2778-1108, Attachment A: Current System Landscape and Projected Future Landscape (61 pages), sections 1.7 to 1.11"),
    ("Contains", f"{N} CRM developments: purpose, input, result, systems named, complexity, page reference and position in Service Cloud V2"),
    ("Does not contain", "Developments that run only in ECC, such as billing, meter data, letters and portal interfaces. Section 6 lists the close ones"),
], (1.4, 5.6), size=9)

D.h("1. Summary")
P(f"The RFP attachment names {N} developments that belong to CRM. One is rated High, {cx['Medium']} Medium and {cx['Low']} Low. All of them are in sections 1.9 (enhancements) and 1.10 (reports). The RFP names no CRM interface, workflow or form.")
T(["Group", "What it covers", "High", "Medium", "Low", "Total"],
  [(g, t, *[sum(1 for d in DEV if d["g"] == g and d["cx"] == c) or "–" for c in ("High", "Medium", "Low")], sum(1 for d in DEV if d["g"] == g)) for g, t, _ in GROUPS]
  + [("", "Total", cx["High"], cx["Medium"], cx["Low"], N)], (0.6, 3.6, 0.7, 0.8, 0.6, 0.7), size=9)
B("20 of the 51 only keep CRM and ECC in line. They are not needed when Service Cloud V2 reads its data from S/4HANA.", "The largest group is technical.")
B("The move programs in group B create the service orders. Their rules must be kept, mainly the choice between turn-on and install-meter and the handling of hydrant meters.", "The most important business logic is in the moves.")
B("The RFP gives one or two sentences for each development. It has no program logic, no usage figures and, for most entries, no program name. Section 7 lists what to ask.", "The RFP is short on detail.")
T(["Position in Service Cloud V2", "Number", "Meaning"], [
    ("Retire", cat["Retire"], "Not needed any more"),
    ("Standard", cat["Standard"], "Covered by Service Cloud V2 with the Add-On for Utilities. Move rules are build D1"),
    ("Configuration", cat["Configuration"], "Set up in Service Cloud V2, in some cases with an event from S/4HANA (D4, D5, G12)"),
    ("S/4HANA back office", cat["S/4HANA back office"], "The function stays in S/4HANA, without CRM"),
    ("S/4HANA by link", cat["S/4HANA by link"], "The agent opens the S/4HANA function from Service Cloud V2"),
], (1.8, 0.8, 4.4), size=9)
P("These positions come from the CRM Developments Inventory and Disposition v2.1. Four developments are missing there (B02, B05, D13, D14), so their position is a proposal. Codes such as D1 and G10 refer to the master development list.")

D.h("2. How the Developments Were Selected")
P("An entry of the RFP attachment is in this document if its name or description says at least one of these:")
for x in ("It runs in CRM, or it is started from the CRM Web UI, a CRM screen or the Transaction Launcher.",
          "It creates or changes CRM interaction records.",
          "It copies, compares or repairs data between ECC and CRM, or it works on the CRM middleware.",
          "It reads or changes a CRM table or a custom table for CRM data."):
    B(x)
P("48 developments meet this rule. Three more are included by function, because the RICEFW register lists them as CRM objects although the RFP text does not name CRM: A11 Customer Alert Count, C08 Create Contacts for Bankruptcy Move-In, and D14 Report to create request objects for data download.")
P("The RFP lists most developments twice: in section 1.9 with a business name and in section 1.10 with a technical name. Each one is counted once here, and both names are given where they differ.")

D.page_break()
D.h("3. All CRM Developments at a Glance")
for g, t, _ in GROUPS:
    D.h(f"{g}. {t}", 2)
    T(["No.", "Development", "RFP page", "Complexity", "Service Cloud V2"],
      [(d["id"], d["label"], " and ".join(str(p) for p in (d["p9"], d["p10"]) if p), d["cx"], d["cat"]) for d in DEV if d["g"] == g], (0.5, 3.7, 0.85, 0.85, 1.1), size=8.5)

W = (1.0, 2.5, 1.0, 2.5)
def put(c, text, bold=False, color=None, size=8.5):
    r = c.paragraphs[0].add_run(text); r.bold = bold; r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    c.paragraphs[0].paragraph_format.space_after = Pt(0)
def card(d):
    ref = "; ".join(f"section {s}, page {p}" for s, p in (("1.9", d["p9"]), ("1.10", d["p10"])) if p)
    ref = ref[0].upper() + ref[1:] + (f". RICEFW register no. {d['reg']}" if d["reg"] else ". Not listed separately in the RICEFW register")
    rows = [("w", "What it does", d["does"])]
    if d["n9"] and d["n10"] and d["n10"].lower() != d["n9"].lower():
        rows.append(("w", "Name in 1.10", d["n10"]))
    rows += [("2", "Input or start", d["start"], "Result", d["result"]), ("2", "Why it is CRM", d["why"], "Named in RFP", d["named"]),
             ("2", "RFP reference", ref, "In Service Cloud V2", f"{d['scv2']}")]
    if d["ask"]: rows.append(("w", "To confirm", d["ask"]))
    t = D.doc.add_table(rows=1 + len(rows), cols=4); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), W): gc.set(qn("w:w"), str(int(w * 1440)))
    for r in t.rows:
        for c, w in zip(r.cells, W): c.width = Inches(w)
    h = t.rows[0].cells[0].merge(t.rows[0].cells[2]); k = t.rows[0].cells[3]; wh = RGBColor(255, 255, 255)
    for c in (h, k): D.shade(c, HDR_FILL)
    put(h, f"{d['id']}  {d['label']}", True, wh, 9); put(k, f"Complexity: {d['cx']}", True, wh, 9)
    for r, x in zip(t.rows[1:], rows):
        c = r.cells
        put(c[0], x[1], True); D.shade(c[0], ALT_FILL)
        if x[0] == "w": put(c[1].merge(c[3]), x[2])
        else:
            put(c[1], x[2]); put(c[2], x[3], True); D.shade(c[2], ALT_FILL); put(c[3], x[4])
    for i, r in enumerate(t.rows):
        r._tr.get_or_add_trPr().insert(0, OxmlElement("w:cantSplit"))
        if i < len(t.rows) - 1:
            for c in r.cells:
                for q in c.paragraphs: q.paragraph_format.keep_with_next = True
    s = D.doc.add_paragraph(); s.paragraph_format.space_after = Pt(2); s.paragraph_format.line_spacing = Pt(8)

ncards = len(D.doc.tables)
D.page_break()
D.h("4. Details")
P("The text is a summary of the RFP. \"Not stated\" means that the RFP gives no information on this point.")
for i, (g, t, intro) in enumerate(GROUPS, 1):
    D.h(f"4.{i} {g}. {t}", 2).paragraph_format.keep_with_next = True
    P(intro).paragraph_format.keep_with_next = True
    for d in DEV:
        if d["g"] == g: card(d)
cards = {id(t._tbl) for t in D.doc.tables[ncards:]}; hold = D.doc.tables[ncards:]

D.h("5. Comparison with the Earlier Lists")
T(["Document", "Count", "Why it differs"], [
    ("This document", "51", "Only CRM developments, read again from the RFP pages"),
    ("CRM Developments Criticality Assessment v1.0 and RICEFW register", "42", "All 42 are included here. Nine were added: B02, B05, B09, C04, D17, D18, E01, E02 and E03. The register lists seven of them in other areas. B02 and B05 have no line of their own"),
    ("CRM to Service Cloud V2 Disposition (9 November 2026)", "About 75", "Wider scope: it also counts ECC developments that agents use or that depend on a CRM process. The count is an estimate"),
    ("CRM Developments Inventory and Disposition v2.1", "97", "Wider scope. 47 of its 97 lines are in this document and 50 are not (section 6). Four developments are missing there: B02, B05, D13 and D14. D09 and D10 share one line, and D08 is counted twice"),
], (2.4, 0.8, 3.8), size=8.5)
P("Two complexity ratings in inventory v2.1 need a correction. The address validation check (A09) is Low in the RFP, not Medium. The two queue monitoring tools (D09 and D10) are one line there, rated Low, but the second tool is Medium." )

D.h("6. Close to CRM, but Not Included")
P("Inventory v2.1 also lists these 50 lines. The RFP text does not connect them to CRM, so they are not CRM developments in this document. They still matter for the project.")
T(["Area", "Lines", "Developments"], [
    ("Agent dashboards and tools in ECC", "11", "Service Order Dashboard; General, Meter and Test Service Order; Mobility Dashboard; Owner Allocation Dashboard; AMI Exception dashboard; Backflow Notifications Cockpit; Hydrant Move-In Tool; Post Charge/Credit at contract account and at contract"),
    ("Moves in ECC", "14", "Nine workflows (six for moves, Owner Move-In, Post Credit, Post Refund); two mass move reports; contract account update for move-out; two reports for portal moves"),
    ("Customer letters", "6", "Cross Meter, Unauthorized Use, High Bill follow-up, Deceased, Payment on Closed Account, Flow Test"),
    ("Address check", "1", "Report to check if business partner or service address data has issues"),
    ("Portal, payment and reporting channels", "18", "SEW portal and IVR, PromisePay, customer metrics for Confluence"),
], (1.8, 0.6, 4.6), size=8.5)
P("Agents may open some of these from CRM today, for example the Service Order Dashboard or the Unauthorized Use letter, which the RFP starts from CIC0. The Transaction Launcher setup in CRM would show this.", "Check.")

D.h("7. Points to Confirm")
P("The details in section 4 contain the questions for single developments. These points concern the whole list.")
T(["#", "Point", "Who"], [
    ("1", "The RFP lists programs only. CRM usually has more: Web UI enhancements, Transaction Launcher entries, business roles, custom fields and custom tables. Run a custom code and enhancement analysis in CRM 7.0", "NNWW IT"),
    ("2", "Which of the 51 are still used? Take usage data from CRM and ECC for the last 12 months", "NNWW IT"),
    ("3", "Are B02 and B05 separate programs? They have the same name as B01 and B04, but another description", "NNWW IT"),
    ("4", "The RFP lists other USPS, city, street and postal code programs, a background job report and a time zone check (DST System Changes) between the CRM tools on pages 32 to 35 and 53 to 56. Do any of them run in CRM?", "NNWW IT"),
    ("5", "The rules inside the move programs (B01 to B07) are not in the RFP. Get the program logic before the BPD 02 workshop", "NNWW IT, Customer Service"),
    ("6", "The RFP lists mySAP CRM Marketing and Sales as modules in use, but names no development for them. Confirm that they are not used", "Customer Service"),
], (0.3, 5.2, 1.5), size=8.5)

D.h("8. Sources")
for x in ("RFP #26-2778-1108, Attachment A: Current System Landscape and Projected Future Landscape. Names, pages and complexity were checked against its tables",
          "CRM 7.0 Custom Developments and Their Criticality v1.0 (26 September 2026)", "CRM developments to Service Cloud V2 disposition (9 November 2026)",
          "RICEFW Disposition Register v1.0", "CRM Developments Inventory and Disposition v2.1"):
    B(x)

for t in D.doc.tables:
    if id(t._tbl) in cards: continue
    for i, r in enumerate(t.rows):
        r._tr.get_or_add_trPr().insert(0, OxmlElement("w:cantSplit"))
        if i < 2:
            for c in r.cells:
                for q in c.paragraphs: q.paragraph_format.keep_with_next = True
D.doc.core_properties.title = "CRM 7.0 Developments in Detail"; D.doc.core_properties.author = "Nammiai"
D.save(OUT); print(OUT, dict(cat))
