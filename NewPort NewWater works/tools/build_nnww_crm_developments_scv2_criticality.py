"""Newport News Waterworks - CRM 7.0 custom developments and their criticality for a
fit-to-standard SAP Service Cloud Version 2 implementation.

Reads the 42 CRM-specific objects from the RICEFW Disposition Register so object names,
numbers and complexity stay in sync with the register.

Usage: python build_nnww_crm_developments_scv2_criticality.py
"""
import os
import openpyxl
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches, Cm

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REGISTER = sorted(__import__("glob").glob(os.path.join(ROOT, "**", "NNWW_RICEFW_Disposition_Register_v1.0.xlsx"), recursive=True))[0]
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_CRM_Developments_SCv2_Criticality_Assessment_v1.0.docx")
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"

GREEN_DARK = RGBColor(0x0F, 0x51, 0x32)
GREEN = RGBColor(0x1B, 0x8A, 0x4C)
BLACK = RGBColor(0, 0, 0)
HDR_FILL = "0F5132"
ALT_FILL = "EEF6F0"
FONT = "Segoe UI"

# ---------------------------------------------------------------- register data
wb = openpyxl.load_workbook(REGISTER, data_only=True)
REG = {r[0]: r for r in list(wb["Register"].iter_rows(values_only=True))[1:] if r[0]}

# register # -> (group, surviving business need, standard answer, criticality)
CRM_MAP = {
    206: ("B", "Agent actions: meter-read monitoring, enter/reverse read, create invoice", "Customer Hub federated views + deep link to S/4 Fiori apps", "High"),
    207: ("B", "Validated mailing address at point of capture", "S/4 regional structure + address validation service via Integration Suite", "Medium"),
    208: ("B", "Display meter reading results for a device", "Customer Hub consumption/device view", "Low"),
    209: ("B", "Correct implausible reads raised by a customer contact", "S/4 BPEM / Fiori meter-reading correction; Service Cloud V2 case links to it", "Medium"),
    210: ("C", "Contact logged for move-in/out date change", "Service Cloud V2 interaction/timeline on the move request", "Medium"),
    211: ("C", "Bankruptcy move-in/out contact with class/action", "Service Cloud V2 interaction + case type; S/4 contact if back-office generated", "Medium"),
    212: ("B", "Hydrant meter full installation requested by CSR", "S/4 device management app or Service Cloud V2 service request (TBC)", "Medium"),
    213: ("C", "Turn-on or install-meter order created on move-in / force move-out", "Service Cloud V2 standard move -> S/4 move API; BRFplus order determination (Z_CS_MOVE_SO_DET pattern)", "Critical"),
    214: ("D", "Show customers with repeated alerts", "Service Cloud V2 business alerts / customer insights", "Medium"),
    215: ("B", "CSR prints or queues a customer letter", "Custom Service Cloud V2 action calling S/4 correspondence API", "High"),
    216: ("B", "Finance actions from the desktop: post charge/credit, payment arrangement, open items", "Customer Hub open items + standard utilities actions; remainder via S/4 Fiori deep link or side-by-side extension", "High"),
    217: ("C", "Mass move-in with service orders, IRs and reads (incl. hydrant)", "S/4 mass move-in via move APIs from Migration Cockpit staging or Integration Suite", "High"),
    218: ("C", "Mass move-out with service orders and IRs", "S/4 mass move-out via move APIs", "High"),
    219: ("C", "Move-in service order + interaction record + move-in read", "Service Cloud V2 standard move -> S/4; BRFplus order determination; AMI connection-status change", "Critical"),
    220: ("C", "Move-out service order (non-hydrant) / meter removal (hydrant)", "Service Cloud V2 standard move -> S/4; BRFplus order determination; AMI valve close", "Critical"),
    221: ("D", "Prioritised Interaction Center alerts (modification, SAP Note 2388153)", "Service Cloud V2 business alert rules / priority configuration", "Medium"),
    222: ("D", "Contact recorded when an instalment plan is deactivated", "S/4 event -> Service Cloud V2 interaction via Integration Suite, or S/4 BP contact shown in Hub", "Medium"),
    223: ("D", "Mass interaction record creation", "Service Cloud V2 data import / API; drop if timeline suffices", "Low"),
    224: ("D", "Mass interaction record creation (CRM variant)", "Service Cloud V2 data import / API; drop if timeline suffices", "Low"),
    225: ("B", "Billed consumption history", "Customer Hub consumption view (standard)", "Low"),
    226: ("D", "Close IRs for archived ECC contracts", "Service Cloud V2 data-retention policy", "Low"),
    227: ("D", "Bulk-complete interaction records", "Standard Service Cloud V2 status handling", "Low"),
    228: ("D", "Upload IR / contract account files to application server", "Service Cloud V2 data import", "Low"),
    229: ("B", "Data environment for premise and device location", "Customer Hub premise/device view", "Low"),
    230: ("A", "Product-to-master-data-template mapping for water / sewer / solid waste", "Move-in product model in Service Cloud V2 -> S/4 master data template (verify solid waste)", "High"),
    231: ("A", "Stuck BDoc reprocessing", "None - SAP prepackaged Cloud Integration content + monitoring", "Low"),
    232: ("A", "Continuous BDoc monitoring", "None - Cloud Integration monitoring", "Low"),
    233: ("A", "CRM products per rate category", "Move-in product model in Service Cloud V2 -> S/4 (verify solid waste)", "High"),
    234: ("A", "CRMMLSGUID clean-up after client copy", "None", "Low"),
    235: ("A", "Middleware queue alerting", "None - Cloud Integration monitoring / Cloud ALM", "Low"),
    236: ("A", "Middleware queue auto-reprocessing", "None - Cloud Integration monitoring / Cloud ALM", "Low"),
    237: ("A", "Clear error status on replicated contracts", "None", "Low"),
    238: ("A", "Replicate ECC BP to CRM", "Standard BP / contract account / premise / PoD replication to Service Cloud V2", "Low"),
    239: ("A", "Contract replication log monitoring", "None - contracts federated, not replicated", "Low"),
    240: ("A", "Automatic request loads", "None", "Low"),
    241: ("A", "Request objects for data download", "None", "Low"),
    242: ("A", "Remove 'To be distributed' status", "None", "Low"),
    243: ("A", "Technical master data ECC/CRM sync", "None - but signals data to cleanse before initial load", "Low"),
    244: ("A", "BP address-usage ECC/CRM sync", "None - but signals data to cleanse before initial load", "Low"),
    245: ("A", "Restart replication (lock) errors", "None", "Low"),
    246: ("A", "Account lock flag ECC/CRM sync", "None - locks federated from S/4; cleanse before load", "Low"),
    247: ("A", "CRMPRLS clean-up after landscape change", "None", "Low"),
}

GROUPS = {
    "A": "CRM middleware and replication tools",
    "B": "Interaction Center Web UI dashboards and launch points",
    "C": "Move-in/out service order and interaction record automation",
    "D": "Interaction records and alerts",
}

# ---------------------------------------------------------------- helpers
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
for side in ("left_margin", "right_margin"):
    setattr(sec, side, Inches(0.8))
sec.top_margin = sec.bottom_margin = Inches(0.8)

st = doc.styles["Normal"]
st.font.name = FONT
st.font.size = Pt(10)
st.font.color.rgb = BLACK
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
st.paragraph_format.space_after = Pt(6)
for lvl, size, color in ((1, 15, GREEN_DARK), (2, 12, GREEN), (3, 10.5, GREEN)):
    h = doc.styles[f"Heading {lvl}"]
    h.font.name = FONT
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.color.rgb = color
    h.element.rPr.rFonts.set(qn("w:asciiTheme"), "") if False else None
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


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def rule(p, color="1B8A4C", size=8):
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), str(size)); b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
    bdr.append(b); pPr.append(bdr)


def body(text, bold_lead=None, size=None):
    p = doc.add_paragraph()
    if bold_lead:
        r = p.add_run(bold_lead + " "); r.bold = True
        if size: r.font.size = Pt(size)
    r = p.add_run(text)
    if size: r.font.size = Pt(size)
    return p


def bullet(text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if bold_lead:
        p.add_run(bold_lead + " ").bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(3)
    return p


def table(headers, rows, widths, size=8.5, bold_col=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        shade(c, HDR_FILL)
        c.paragraphs[0].text = ""
        r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(size); r.font.color.rgb = RGBColor(255, 255, 255)
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            p = cells[i].paragraphs[0]
            r = p.add_run("" if v is None else str(v)); r.font.size = Pt(size)
            if bold_col is not None and i == bold_col and str(v).startswith(("Critical", "High")):
                r.bold = True
            if ri % 2 == 1:
                shade(cells[i], ALT_FILL)
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(int(w * 1440)))
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Inches(w)
            row.cells[i].paragraphs[0].paragraph_format.space_after = Pt(0)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


# ---------------------------------------------------------------- header / footer
hp = sec.header.paragraphs[0]
hp.text = "Newport News Waterworks  |  CRM Developments – Service Cloud V2 Criticality Assessment"
hp.runs[0].font.size = Pt(8)
rule(hp, size=6)
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = fp.add_run("v1.0  |  26 September 2026  |  Page "); fr.font.size = Pt(8)
for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
    run = fp.add_run(); run.font.size = Pt(8)
    if tag:
        e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tag)
    else:
        e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
    run._r.append(e)

# ---------------------------------------------------------------- title block
if os.path.exists(LOGO):
    doc.add_picture(LOGO, width=Inches(2.2))
t = doc.add_paragraph()
r = t.add_run("CRM 7.0 Custom Developments and Their Criticality\nfor a Fit-to-Standard SAP Service Cloud Version 2 Implementation")
r.bold = True; r.font.size = Pt(17); r.font.color.rgb = GREEN_DARK
s = doc.add_paragraph()
r = s.add_run("Newport News Waterworks – ECC 6.0 / CRM 7.0 to SAP S/4HANA Utilities and SAP Service Cloud Version 2")
r.font.size = Pt(11)
rule(s)

table(["Item", "Detail"], [
    ["Document", "NNWW CRM Developments – Service Cloud V2 Criticality Assessment"],
    ["Version / date", "v1.0 – 26 September 2026"],
    ["Purpose", "Identify every CRM 7.0 custom development in the current landscape, state which business requirements survive the retirement of CRM, and rate how critical each is for a fit-to-standard Service Cloud Version 2 implementation"],
    ["Sources", "RFP #26-2778-1108 Attachment A (§1.7–1.11); Current System Landscape and Projected Future Landscape; SAP Readiness Check for SAP S/4HANA Conversion (PU1, 25 Jul 2025); NNWW RICEFW Disposition Register v1.0; NNWW Solution Document – SCv2 CRM Replacement and Standard AMI v1.0"],
    ["Status", "Draft for fit-to-standard workshop preparation"],
], [1.4, 5.5], size=9)

# ---------------------------------------------------------------- 1 executive summary
doc.add_heading("1. Executive Summary", 1)
body("Newport News Waterworks runs SAP CRM 7.0 EHP7 SP10 as its customer Interaction Center, fed from SAP ERP 6.0 EHP7 (IS-U/CCS) through the CRM middleware. The SAP Bill of Materials already licenses SAP Service Cloud Version 2 with the Utilities add-on (50 users) as the replacement front office.")
body("The client's custom-object inventory contains 42 CRM-specific developments: 24 Interaction Center reports and enhancements and 18 CRM middleware and replication tools. A further group of about 30 ECC objects is driven by CRM processes (move workflows, mass move tools, CSR-triggered letters, SEW portal moves, USPS address tooling that writes a CRM table).")
body("All 42 CRM objects are dispositioned 'Retire' in the RICEFW register, and that is technically correct: none of the code moves to Service Cloud V2. However, about 25 of them carry a business requirement that Service Cloud V2 standard, S/4HANA standard or a small extension must still satisfy on day one. That surviving requirement set – not the object count – is the fit-to-standard risk.")
body("Five items decide whether Service Cloud V2 can go live on standard:", bold_lead="Key message.")
for lead, txt in [
    ("Business Partner conversion (CVI) for 357,078 customers –", "a hard prerequisite for Service Cloud V2 replication."),
    ("Move-in/out/transfer with automatic service-order determination –", "including hydrant, owner, bankruptcy, date-change and reversal variants and the AMI valve open/close."),
    ("Agent actions behind the Billing and FI dashboards –", "the Customer Hub is read-mostly; actions outside the standard set need Fiori deep links or extensions."),
    ("Product model for water + sewer + solid waste –", "SAP does not deliver CRM integration for Waste & Recycling in S/4HANA; solid-waste support in the Service Cloud V2 move flow must be confirmed."),
    ("CSR-triggered correspondence –", "13 letters plus the Letter Dashboard need a 'request letter' action into S/4."),
]:
    bullet(txt, lead)
body("The 18 middleware tools can be retired with no replacement build, once the data drift they were compensating for (BP addresses, account locks, technical master data) is cleansed before the Service Cloud V2 initial load.")

table(["Measure", "Count"], [
    ["CRM-specific custom objects (Attachment A)", "42"],
    ["  – Interaction Center reports / enhancements", "24"],
    ["  – CRM middleware / replication tools", "18"],
    ["CRM objects whose business requirement survives", "≈25"],
    ["CRM-adjacent ECC objects triggered from CRM processes", "≈30 (plus 24 USPS address objects)"],
    ["CRM objects rated Critical / High for Service Cloud V2",
     f"{sum(v[3] == 'Critical' for v in CRM_MAP.values())} Critical / {sum(v[3] == 'High' for v in CRM_MAP.values())} High"],
], [5.0, 1.9], size=9)

# ---------------------------------------------------------------- 2 context
doc.add_heading("2. Current Landscape and Scope", 1)
doc.add_heading("2.1 Current CRM landscape", 2)
for lead, txt in [
    ("Releases:", "SAP ERP 6.0 EHP7 SP10, SAP CRM 7.0 EHP7 SP10, BW 7.4, PI 7.5, Solution Manager 7.2; MS SQL Server 2012; Windows 2012 R2."),
    ("CRM usage:", "Attachment A lists mySAP CRM Marketing, Sales and Service; the custom inventory shows Interaction Center use only. CRM is the CSR desktop: customer identification, replicated account and premise data, interaction records, and ECC transactions via the transaction launcher."),
    ("Integration:", "BP, contract account and technical master data replicated ECC→CRM through CRM middleware / BDocs; business functions ISU_CRM_1 and ISU_CRM_2 active."),
    ("Channels around CRM:", "SEW customer portal (≈111,000 registered customers) using Multichannel Foundation; SEW IVR for payments; Waterworks IVR and phone system being replaced; Clevest field mobility; Cityworks."),
    ("Target:", "SAP S/4HANA Utilities (Cloud Private Edition) + SAP Service Cloud Version 2 for Utilities, integrated via SAP Integration Suite with SAP's prepackaged content; CRM 7.0 and PI 7.5 retired."),
]:
    bullet(txt, lead)

doc.add_heading("2.2 Readiness Check findings relevant to CRM", 2)
table(["Finding", "Implication for Service Cloud V2"], [
    ["SI17 – Business partner data exchange between SAP CRM and S/4HANA (CRMKUNNR check relevant)", "CRM-specific BP exchange settings and BAdIs (Notes 2283695, 2304337) apply only while CRM coexists; becomes obsolete once CRM is retired"],
    ["357,078 customers not yet converted to Business Partner – CVI mandatory", "Service Cloud V2 replicates BP / contract account / premise / PoD from S/4; CVI completion is on the critical path"],
    ["Multichannel Foundation for Utilities (SI11) – mandatory activity", "SEW portal move-in/out and budget-bill requests depend on MCF; re-platform decision needed"],
    ["CRM integration for SAP Waste and Recycling not delivered with S/4HANA (Note 2437332)", "Solid-waste contracts in the move flow must be verified for Service Cloud V2"],
    ["UMCCRM01 add-on unaffected by conversion", "Irrelevant once CRM 7.0 is retired; confirms no ECC-side retrofit needed"],
], [3.2, 3.7], size=8.5)

doc.add_heading("2.3 How criticality is rated", 2)
table(["Rating", "Meaning"], [
    ["Critical", "Go-live blocker: a day-one CSR or back-office process cannot run on standard without it being solved"],
    ["High", "Significant CSR productivity, compliance or data-model impact; likely needs configuration beyond defaults, a Fiori deep link or a small extension"],
    ["Medium", "Requirement survives but is met by standard configuration or a process change; decision needed in workshop"],
    ["Low", "No surviving requirement, or fully covered by standard with no decision needed"],
], [1.2, 5.7], size=9)

# ---------------------------------------------------------------- 3 inventory
doc.add_heading("3. Inventory of CRM Custom Developments", 1)
body("All 42 objects below are dispositioned 'Retire' in the RICEFW Disposition Register v1.0. The columns 'Surviving business need' and 'Criticality' show what the Service Cloud V2 design must still cover.")
group_summary = []
for g in "BCDA":
    items = [k for k, v in CRM_MAP.items() if v[0] == g]
    doc.add_heading(f"3.{'BCDA'.index(g)+1} Group {g} – {GROUPS[g]} ({len(items)} objects)", 2)
    rows = []
    for k in items:
        r = REG[k]
        rows.append([k, r[3], r[6], CRM_MAP[k][1], CRM_MAP[k][2], CRM_MAP[k][3]])
    table(["#", "Custom object", "Cmplx", "Surviving business need", "Service Cloud V2 / S/4 standard answer", "Criticality"],
          rows, [0.35, 1.5, 0.62, 1.7, 2.03, 0.7], size=7.5, bold_col=5)
    crit = {c: sum(1 for k in items if CRM_MAP[k][3] == c) for c in ("Critical", "High", "Medium", "Low")}
    group_summary.append([f"{g} – {GROUPS[g]}", len(items), crit["Critical"], crit["High"], crit["Medium"], crit["Low"]])

doc.add_heading("3.5 Summary by group", 2)
tot = ["Total", *[sum(r[i] for r in group_summary) for i in range(1, 6)]]
table(["Group", "Objects", "Critical", "High", "Medium", "Low"], group_summary + [tot], [3.3, 0.72, 0.72, 0.72, 0.72, 0.72], size=8.5)

# ---------------------------------------------------------------- 4 adjacent
doc.add_heading("4. CRM-Adjacent Developments (ECC objects triggered from CRM processes)", 1)
body("These objects live in ECC, but a CSR triggers them from the CRM Interaction Center today. They are not retired with CRM; the Service Cloud V2 design must decide how each is started.")
table(["Group", "Objects (register #)", "Current role", "Service Cloud V2 consideration", "Criticality"], [
    ["Move workflows: Move-In/Out creation, date change, reversal, Owner Move-In, security deposit", "7 (#72–78)", "ECC workflows validating and completing CRM-initiated moves", "Service Cloud V2 standard move must raise them, or fold validations into S/4 move + BRFplus", "Critical"],
    ["Post Credit / Post Refund approval workflows", "2 (#70–71)", "Approval of charges/refunds entered by CSRs", "Initiated from Service Cloud V2; approval in S/4 flexible workflow or Build Process Automation", "High"],
    ["Mass move-in/out tool (ZCS_MASS_MIO), owner allocation, move-out account update", "8 (#367–374)", "Bulk and hydrant moves, landlord/owner handling", "Outside the Service Cloud V2 agent flow; S/4 move APIs from staging file or Integration Suite", "High"],
    ["CSR-triggered letters (adjustment, credit reference, high bill, shut-off, deceased, thank-you …)", "16 (#304–319)", "Printed on CSR request, mailed by Datamatx", "'Request letter' action in Service Cloud V2 calling S/4 correspondence", "High"],
    ["SEW portal MCF moves, budget billing, MI/MO statistics", "≈8 (#56–59, 378–380, 383)", "Portal self-service into SAP; counts across SEW and CRM", "Integration Suite APIs on S/4; decide whether portal requests create Service Cloud V2 cases", "High"],
    ["USPS address tooling (writes CRM table ZCRM_ZIP_PLUS_4)", "24 (#176–205)", "Address reference data and validation", "Move to S/4 regional structure / address validation service", "Medium"],
    ["Archiving Business Agreement object", "1 (#113)", "Deletes CRM contract accounts for archived ERP accounts", "Service Cloud V2 data-retention / ILM policy", "Low"],
    ["Cityworks 'Repair Work Order' interaction record", "Interface", "Cityworks work creates a CRM contact", "Optional Integration Suite flow to Service Cloud V2 interactions", "Medium"],
    ["IVR / new phone system", "Interface (new)", "Account lookup and payment arrangement via IVR", "CTI widget in Service Cloud V2 agent desktop + IVR APIs on S/4; timing depends on City's telephony selection", "High"],
], [1.75, 0.95, 1.3, 2.2, 0.7], size=7.5, bold_col=4)

# ---------------------------------------------------------------- 5 criticality
doc.add_heading("5. Criticality Assessment for Fit-to-Standard Service Cloud V2", 1)
body("The table ranks the requirements that survive the retirement of CRM, not the individual objects. Each row names the standard answer, the gap that remains and the rating.")
table(["Rank", "Surviving requirement", "Standard answer", "Remaining gap", "Criticality"], [
    ["1", "BP conversion (CVI) for 357,078 customers; SI17; ISU_CRM_1/2", "Prerequisite for Service Cloud V2 replication of BP, contract account, premise, PoD", "None – hard dependency", "Critical path"],
    ["2", "Move-in/out/transfer with automatic service orders (group C + workflows #72–78; hydrant, owner, bankruptcy variants)", "Service Cloud V2 standard move → S/4 move API; BRFplus service-order determination (Z_CS_MOVE_SO_DET); AMI connection-status change", "Date change, reversal, force move-out, hydrant and bankruptcy variants to be confirmed; security deposit at move-in", "Critical"],
    ["3", "Agent actions behind Billing / FI dashboards (enter/reverse read, invoice, charge/credit, payment arrangement, implausible read)", "Customer Hub federated views (bills, open items, consumption, letters, devices); standard utilities actions cover a subset", "Actions outside standard set → S/4 Fiori deep link or side-by-side extension; FI Dashboard (High complexity) is the largest gap", "High"],
    ["4", "Product / master data template for water + sewer + solid waste (#230, #233)", "Service Cloud V2 move-in product selection → S/4 master data template", "Waste & Recycling CRM integration not delivered in S/4; confirm Service Cloud V2 solid-waste support", "High – potential showstopper"],
    ["5", "CSR-triggered correspondence (13 letters + Letter Dashboard)", "Standard IS-U correspondence / Adobe forms in S/4", "Service Cloud V2 'request letter' action calling S/4 API is not standard", "High"],
    ["6", "System-generated contacts (instalment plan deactivation, bankruptcy, Cityworks, mass IR)", "Service Cloud V2 interactions / timeline", "Decide system of record: S/4 BP contacts shown in Hub vs. S/4 events pushed to Service Cloud V2", "Medium"],
    ["7", "Alert priority and alert count (#214, #221; modification per Note 2388153)", "Service Cloud V2 business alerts / customer insights", "Priority ranking via rule configuration; no code rebuild", "Medium"],
    ["8", "Implausible read correction; hydrant meter install", "S/4 BPEM / Fiori device management; Service Cloud V2 case links to it", "Process change only", "Medium"],
    ["9", "Middleware tools (group A)", "SAP prepackaged Service Cloud V2 ↔ S/4 Utilities Cloud Integration content + monitoring", "None to build – but data drift they patch must be cleansed before initial load", "Low build / High data risk"],
    ["10", "CRM Marketing / Sales", "Out of scope for phase 1 (decision S-2)", "Confirm actual use", "Low"],
], [0.4, 1.7, 1.75, 1.95, 1.1], size=7.5, bold_col=4)

# ---------------------------------------------------------------- 6 caveats
doc.add_heading("6. Gaps, Caveats and Prerequisites", 1)
for lead, txt in [
    ("CRM system custom code has not been scanned.", "The Readiness Check covered ECC only (3,782 custom objects, 491 modifications). Attachment A lists reports and tools and probably misses IC Web UI enhancement sets, custom BOL/GenIL objects, transaction launcher entries, IC profiles, PPF actions, and Z tables such as ZCS_ECC_CRM_BP and the Z fields on the business agreement (bankruptcy status). Run a custom-code and usage extraction (SCMON / UPL) on CRM 7.0 before fit-to-standard."),
    ("Service Cloud V2 action coverage and solid-waste move support are unverified.", "Ranks 3 and 4 depend on the current SAP Service Cloud V2 Utilities release scope and should be confirmed with SAP before the workshops."),
    ("Data quality is a migration risk, not a build item.", "The middleware tools exist because BP address usage, account locks and technical master data drift between ECC and CRM. The same inconsistencies will fail the Service Cloud V2 initial load unless cleansed first."),
    ("Telephony dependency.", "The City is replacing the phone system and IVR; the CTI widget integration into the Service Cloud V2 agent desktop must be sequenced with that selection."),
    ("Interaction history.", "Recommended approach remains: migrate 24 months of interaction records to Service Cloud V2 and archive older history read-only (decision S-3)."),
]:
    bullet(txt, lead)

# ---------------------------------------------------------------- 7 next steps
doc.add_heading("7. Recommended Workshop Decisions and Next Steps", 1)
table(["#", "Decision / action", "Owner", "When"], [
    ["1", "Run SCMON/UPL and enhancement-set inventory on CRM 7.0; extend this register with Web UI and BOL objects", "Integrator (technical)", "Phase 0"],
    ["2", "Confirm Service Cloud V2 Utilities standard action set against the Billing / FI dashboard actions; agree deep-link vs. extension per action", "SAP + NNWW Customer Service", "Fit-to-standard"],
    ["3", "Confirm solid-waste contract handling in the Service Cloud V2 move flow and product model", "SAP + NNWW Billing", "Phase 0"],
    ["4", "Walk through move-in/out variants (hydrant, owner, bankruptcy, force move-out, date change, reversal) against standard; define BRFplus order-determination rules", "NNWW Customer Service + Metering", "Fit-to-standard"],
    ["5", "Decide system of record for system-generated contacts (S/4 BP contact vs. Service Cloud V2 interaction)", "NNWW Customer Service", "Fit-to-standard"],
    ["6", "Define 'request letter' action and letter catalogue exposed to CSRs", "NNWW Customer Service", "Fit-to-standard"],
    ["7", "Plan BP / address / lock / TMD data cleansing ahead of CVI and Service Cloud V2 initial load", "Data migration lead", "Phase 0 – Mock 1"],
    ["8", "Confirm CRM Marketing / Sales usage (in or out of scope)", "NNWW Customer Service", "Phase 0"],
], [0.35, 3.85, 1.7, 1.0], size=8)

doc.save(OUT)
print(OUT)
