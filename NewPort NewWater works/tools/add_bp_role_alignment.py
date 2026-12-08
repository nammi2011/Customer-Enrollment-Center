"""Add the 'Business partner roles - alignment with S/4HANA' content to
  * SAP Service Cloud V2 for Utilities - Integration Guide v1.11 -> v1.12 (new section 9A)
  * Service Cloud V2 System Settings - Configuration Workbook v1.21 -> v1.22 (new sheet 'BP Role Alignment')
Originals are not changed. Run: python tools/add_bp_role_alignment.py
"""
import copy, os, sys
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

HCL = r"C:\Users\jnamm\OneDrive\Documents\NewPort NewWater works\HCL SV2 System"
IMP = os.path.join(HCL, "Important_Docs")
IG_IN = os.path.join(HCL, "SAP Service Cloud V2 for Utilities - Integration Guide v1.11.docx")
IG_OUT = os.path.join(IMP, "SAP Service Cloud V2 for Utilities - Integration Guide v1.12.docx")
WB_IN = os.path.join(IMP, "Service Cloud V2 System Settings - Configuration Workbook v1.21.xlsx")
WB_OUT = os.path.join(IMP, "Service Cloud V2 System Settings - Configuration Workbook v1.22.xlsx")
DATE = "2026-12-08"

# ------------------------------------------------------------------ content (shared)
INTRO = ("Every customer created or replicated in SC V2 carries a customer role (Create Individual Customer / Account > Role: "
         "Contract Partner, Customer, Prospect – Contract Partner is added by the Utilities add-on). Each SC V2 role must correspond to one "
         "S/4HANA business partner (BP) role, otherwise replication fails or the BP cannot be used in a move-in. S/4HANA is the master for "
         "business partners; SC V2 creates BPs only through the agent flows and receives the S/4HANA BP number back as external ID. "
         "S/4HANA role codes below are the usual values – verify in BUPA_ROLES / table TB003.")

ROLE_MAP = [  # SC V2 role, S/4 BP role, purpose, when used, CVI, note
    ("Contract Partner", "MKK – Contract Partner (FI-CA)", "Can own contract accounts and utility contracts",
     "Default for anyone starting service (move-in, new account)", "No",
     "S/4HANA also adds MKK when the first contract account is created for the BP (verify in the system)."),
    ("Customer", "FLCU01 Customer (SD) + FLCU00 FI customer", "Customer master record via CVI",
     "Only if charges are billed through SD (e.g., sundry or developer charges)", "Yes",
     "Hide the value in SC V2 if SD billing is not used."),
    ("Prospect", "BUP002 Prospect", "Interested party without a contract",
     "Inquiries, quotations, 'what would it cost' calls", "No",
     "Becomes Contract Partner (MKK) at move-in; replication updates the SC V2 role."),
    ("(base role)", "000000 Business Partner (Gen.)", "Always present", "Created automatically", "No", "No SC V2 value."),
    ("Landlord / Authorized third party", "Relationship, not a role (e.g., BUR001 contact person or custom relationship category)",
     "Who may act for the customer or owns the premise", "Owner allocation, third-party authorisation", "No",
     "Prefer BP relationships replicated with BusinessPartnerRelationshipSUITEBulkReplicateRequest; create Z-roles only if a relationship cannot carry the rule."),
]

S4_STEPS = [
    "BP roles: SPRO > Cross-Application Components > SAP Business Partner > Business Partner > Basic Settings > Business Partner Roles > Define BP Roles – confirm MKK, BUP002, FLCU00/FLCU01 and any agreed Z-role.",
    "Groupings and number ranges: Business Partner > Basic Settings > Number Ranges and Groupings – one grouping for residential and one for commercial, internal numbering in S/4HANA so S/4HANA always issues the BP number.",
    "CVI (only if the Customer role is used): Cross-Application Components > Master Data Synchronization > Customer/Vendor Integration > Business Partner Settings > Settings for Customer Integration > Define BP Role for Direction BP to Customer (FLCU00, FLCU01); assign account groups to groupings.",
    "Replication S/4HANA > SC V2: DRFIMG replication model with the BP outbound implementation 986_3 (BusinessPartnerSUITEBulkReplicateRequest_Out, as in section 9) and the relationship implementation (BusinessPartnerRelationshipSUITEBulkReplicateRequest_Out); DRFF filter by BP role or grouping so only contract partners and prospects (not vendors or employees) are sent; activate the model.",
    "SOAMANAGER: logical ports for the BP and relationship consumer proxies to SAP Cloud Integration; inbound binding for the BP replication service used by SC V2 (SC V2 > S/4HANA), returning the S/4HANA BP number in the confirmation.",
    "Initial load: DRFOUT > replication model > outbound implementation 986_3 > filter criteria > select BPs and relationships; follow the load order decided in section 9 (SAP guide: contract accounts > technical objects > business partners; HCL guide: business partners before contract accounts – confirm in the mock loads); then delta through change pointers.",
]
SC_STEPS = [
    "Customer role code list: System Settings > All Settings > Customers (Accounts / Individual Customers) > Roles – keep Contract Partner and Prospect; hide Customer if SD is not used (verify the menu path in the tenant). Default the role to Contract Partner via adaptation (Manage Fields) if wanted.",
    "Value Mapping: System Settings > Integration > Value Mapping – own mapping group with SAP's 'Integration with SAP S/4HANA' as parent; map code list Customer Role (SC V2 code > MKK / FLCU01 / BUP002) and the related lists: party role, BP grouping, form of address, country/region, language. Read the SC V2 codes from the tenant code list – do not guess them.",
    "Communication configurations: activate 'Integrate Service Cloud Utilities Master Data with SAP S/4HANA' (inbound business partner and relationship replication, outbound individual customer / account) on the same communication system as the other utilities configurations.",
    "Number range: BPs keep the S/4HANA number as external ID (Mapping for Integration / External ID Mapping); the local SC V2 range must not overlap S/4HANA or legacy BP ranges.",
    "Address fields: Street, House Number, City, Postal Code and Region mandatory; hide free-text Address Lines 1–4 for agents so the address maps to the S/4HANA address fields.",
    "Business roles: Individual Customers / Accounts with Write for agents that create customers, Read for read-only roles; Value Mapping and External ID Mapping in the administrator role only (Business Role Matrix v1.3).",
]
VALUE_MAP = [  # code list, SC V2 value, S/4 value, direction
    ("Customer Role", "Contract Partner (read code in tenant)", "MKK", "Both"),
    ("Customer Role", "Customer (read code in tenant)", "FLCU01", "Both"),
    ("Customer Role", "Prospect (read code in tenant)", "BUP002", "Both"),
    ("BP Grouping", "Residential", "S/4 grouping for persons (e.g., Z001 – verify)", "Both"),
    ("BP Grouping", "Commercial", "S/4 grouping for organisations (e.g., Z002 – verify)", "Both"),
    ("Form of Address / Title", "Mr / Ms / Company", "0002 / 0001 / 0003 (verify TSAD3)", "Both"),
    ("Relationship Type", "Contact person", "BUR001", "Both"),
    ("Relationship Type", "Landlord / Authorized third party (if agreed)", "Custom relationship category (verify)", "Both"),
    ("Country / Region", "US / VA", "US / VA", "Both"),
    ("Language", "English", "EN", "Both"),
]
TESTS = [
    ("BP-T01", "Create an individual customer in SC V2 with role Contract Partner", "BP created in S/4HANA with MKK (BUT100); S/4 BP number shown as external ID in SC V2"),
    ("BP-T02", "Create a Prospect, then complete a move-in", "Role in S/4HANA becomes MKK; SC V2 shows Contract Partner after replication"),
    ("BP-T03", "Change name and address of a BP in S/4HANA", "SC V2 updated by delta replication; message successful in SRT_MONI and SC V2 Message Monitoring"),
    ("BP-T04", "Create a BP with a vendor or employee role in S/4HANA", "Not replicated (DRFF filter)"),
    ("BP-T05", "Create a contact-person relationship in S/4HANA", "Relationship visible on the SC V2 account"),
    ("BP-T06", "Create a customer in SC V2 with an incomplete address (no street)", "Save blocked by mandatory fields – no failed replication"),
]
DECISIONS = [
    ("BP-D01", "Is the Customer role (SD / CVI) used at all?", "If not: hide Customer in SC V2; no CVI for agent-created BPs"),
    ("BP-D02", "Landlord / authorized third party: relationship or Z-role?", "Recommendation: relationship"),
    ("BP-D03", "Which BPs may agents create in SC V2 (prospects only, or contract partners too)?", "Drives role default and business role access"),
    ("BP-D04", "BP number strategy and groupings for residential and commercial", "S/4HANA internal numbering; SC V2 keeps the S/4 number as external ID"),
    ("BP-D05", "Clean-up of prospects that never become contract partners", "Archiving / blocking rule in S/4HANA (data protection)"),
]

# ------------------------------------------------------------------ Integration Guide v1.12
def build_ig():
    doc = Document(IG_IN)
    body = doc.element.body
    anchor = next(p for p in doc.paragraphs if p.style.name == "Heading 1" and p.text.startswith("10. Utilities code lists"))._p
    new = []

    def para(text, style=None, bold_lead=None):
        p = doc.add_paragraph(style=style)
        if bold_lead:
            p.add_run(bold_lead).bold = True
        p.add_run(text)
        new.append(p._p)

    def head(text, lvl):
        new.append(doc.add_heading(text, level=lvl)._p)

    def shade(cell, h):
        tcPr = cell._tc.get_or_add_tcPr(); s = OxmlElement("w:shd")
        s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), h); tcPr.append(s)

    def table(hdr, rows, widths):
        t = doc.add_table(rows=1, cols=len(hdr)); t.style = "Table Grid"
        for i, h in enumerate(hdr):
            c = t.rows[0].cells[i]; c.text = ""; r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(8.5)
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); shade(c, "0B3D91")
        for row in rows:
            cells = t.add_row().cells
            for j, v in enumerate(row):
                cells[j].text = ""; r = cells[j].paragraphs[0].add_run(str(v)); r.font.size = Pt(8.5); r.bold = j == 0
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
        new.append(t._tbl)
        para("")

    head("9A. Business partner roles – alignment with S/4HANA", 1)
    para(INTRO)
    head("9A.1 Role mapping", 2)
    table(["SC V2 role", "S/4HANA BP role", "Purpose", "When the agent uses it", "CVI", "Note"], ROLE_MAP, [2.6, 3.4, 3.0, 3.4, 1.0, 4.6])
    head("9A.2 S/4HANA configuration", 2)
    for k, s in enumerate(S4_STEPS, 1):
        para(f"{k}. {s}")
    head("9A.3 SC V2 configuration", 2)
    for k, s in enumerate(SC_STEPS, 1):
        para(f"{k}. {s}")
    head("9A.4 Value mapping worksheet", 2)
    para("Fill the SC V2 codes from the tenant and the S/4HANA values from the system; the same rows are in the Configuration Workbook v1.22, sheet 'BP Role Alignment'.")
    table(["Code list", "SC V2 value", "S/4HANA value", "Direction"], VALUE_MAP, [3.5, 5.5, 6.0, 3.0])
    head("9A.5 Tests", 2)
    table(["#", "Test", "Expected result"], TESTS, [1.6, 7.4, 9.0])
    head("9A.6 Decisions for the role workshop", 2)
    table(["#", "Decision", "Recommendation / impact"], DECISIONS, [1.6, 8.0, 8.4])

    for el in new:
        body.remove(el)
        anchor.addprevious(el)

    # version line, history, footer
    for p in doc.paragraphs[:12]:
        for r in p.runs:
            if "Version 1.11 · 2026-12-07" in r.text:
                r.text = r.text.replace("Version 1.11 · 2026-12-07", f"Version 1.12 · {DATE}")
            if r.text.startswith("v1.11: 13.3"):
                r.text = "v1.12: 9A business partner roles – alignment with S/4HANA (role mapping, S/4 and SC V2 configuration, value mapping, tests, decisions). " + r.text
    assert any(f"Version 1.12 · {DATE}" in p.text for p in doc.paragraphs[:12]), "version line not updated"
    assert any(p.text.startswith("v1.12: 9A") for p in doc.paragraphs[:12]), "history not updated"
    for sec in doc.sections:
        for p in sec.footer.paragraphs:
            for r in p.runs:
                r.text = r.text.replace("Integration Guide v1.11", "Integration Guide v1.12")
    doc.save(IG_OUT)
    print(IG_OUT)

# ------------------------------------------------------------------ Configuration Workbook v1.22
def build_wb():
    wb = openpyxl.load_workbook(WB_IN)
    F = "Arial"; thin = Side(style="thin", color="BFBFBF"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
    HF = Font(name=F, bold=True, color="FFFFFF", size=10); HFILL = PatternFill("solid", fgColor="0B3D91")
    BODY = Font(name=F, size=9); BOLD = Font(name=F, size=9, bold=True); WR = Alignment(wrap_text=True, vertical="top")
    INP = PatternFill("solid", fgColor="FFFFE0"); SEC = PatternFill("solid", fgColor="DDEBF7")
    ws = wb.create_sheet("BP Role Alignment", wb.sheetnames.index("Config Status") + 1)
    cols = ["Section", "#", "Item", "S/4HANA", "SC V2", "Steps / expected result", "Client Decision / Value", "Status", "Owner Name", "Comments"]
    for i, (c, w) in enumerate(zip(cols, [16, 8, 30, 34, 30, 70, 30, 14, 18, 30]), 1):
        x = ws.cell(row=1, column=i, value=c); x.font = HF; x.fill = HFILL; x.border = B; x.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "D2"
    rows = []
    for k, (sc, s4, purp, when, cvi, note) in enumerate(ROLE_MAP, 1):
        rows.append(("Role mapping", f"BP-R{k:02d}", purp, s4, sc, f"When: {when}. CVI: {cvi}. {note}"))
    for k, s in enumerate(S4_STEPS, 1):
        rows.append(("S/4HANA config", f"BP-S{k:02d}", s.split(":")[0], s.split(":", 1)[1].strip(), "–", "Configure and record the values used."))
    for k, s in enumerate(SC_STEPS, 1):
        rows.append(("SC V2 config", f"BP-C{k:02d}", s.split(":")[0], "–", s.split(":", 1)[1].strip(), "Configure in the tenant; confirm before saving."))
    for k, (cl, scv, s4v, d) in enumerate(VALUE_MAP, 1):
        rows.append(("Value mapping", f"BP-V{k:02d}", cl, s4v, scv, f"Direction: {d}. Enter the confirmed codes in Client Decision / Value."))
    for t, what, exp in TESTS:
        rows.append(("Test", t, what, "–", "–", f"Expected: {exp}"))
    for d, q, rec in DECISIONS:
        rows.append(("Decision", d, q, "–", "–", rec))
    ws.cell(row=2, column=1, value=INTRO).font = BODY
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=10); ws.cell(row=2, column=1).alignment = WR; ws.row_dimensions[2].height = 55
    r = 3
    for row in rows:
        for j, v in enumerate(list(row) + [None, "Open", None, None], 1):
            x = ws.cell(row=r, column=j, value=v); x.font = BOLD if j in (1, 3) else BODY; x.alignment = WR; x.border = B
        for j in (7, 8, 9, 10):
            ws.cell(row=r, column=j).fill = INP
        ws.cell(row=r, column=1).fill = SEC
        r += 1
    dv = DataValidation(type="list", formula1='"Open,In progress,Done,Not in scope"', allow_blank=True); ws.add_data_validation(dv); dv.add(f"H3:H{r - 1}")
    ws.auto_filter.ref = f"A1:J{r - 1}"

    rm = wb["Read Me"]
    for row in rm.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("1.21 · 2026-12-07"):
                c.value = (f"1.22 · {DATE} (v1.22 adds the BP Role Alignment sheet – SC V2 customer roles mapped to S/4HANA BP roles, "
                           "S/4HANA and SC V2 configuration, value mapping worksheet, tests and decisions; aligned with Integration Guide v1.12 §9A). ") + c.value
            elif isinstance(c.value, str) and c.value.startswith("Summary – counts"):
                c.value = c.value.replace("Integration Config Guide –", "BP Role Alignment – SC V2 customer roles vs S/4HANA BP roles, configuration steps, value mapping, tests and decisions. Integration Config Guide –", 1)
    assert any(isinstance(c.value, str) and c.value.startswith("1.22 ·") for row in rm.iter_rows() for c in row), "Read Me version not updated"
    wb.save(WB_OUT)
    print(WB_OUT, len(rows), "rows")

if __name__ == "__main__":
    build_ig(); build_wb()
