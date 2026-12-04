# -*- coding: utf-8 -*-
"""Generate 'Business Services - Features and Role Capabilities - SAP Service Cloud V2 for Utilities'.

Source: 'Business Services in SAP Service Cloud V2 for Utilities.docx' (164 services read from the
Add Business Services dialog), enriched with the SAP Security Guide 'List of Business Services', the
'SAP Service Cloud Version 2, Add-On for Utilities' guide (2026-11-03) and the utilities integration
service list (April 2026). Run with:  py -X utf8 tools/gen_business_services_roles.py
"""
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "Business Services - Features and Role Capabilities - SAP Service Cloud V2 for Utilities v1.0.docx")

ACCENT = "1F4E79"; HEADER_FILL = "1F4E79"; ALT_FILL = "EEF3F8"; GROUP_FILL = "D9E2F3"
W_FILL = "C6E0B4"; R_FILL = "FFE699"; A_FILL = "9DC3E6"; N_FILL = "F2F2F2"; Q_FILL = "F8CBAD"

doc = Document()
n = doc.styles["Normal"]; n.font.name = "Arial"; n.font.size = Pt(10); n.paragraph_format.space_after = Pt(6)
for lvl, sz in [("Heading 1", 16), ("Heading 2", 13), ("Heading 3", 11)]:
    st = doc.styles[lvl]; st.font.name = "Arial"; st.font.size = Pt(sz); st.font.bold = True
    st.font.color.rgb = RGBColor.from_string(ACCENT)
    rpr = st.element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(a), 'Arial')
for stname in ("Normal", "List Bullet", "List Number"):
    st = doc.styles[stname]
    rpr = st.element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(a), 'Arial')

sec = doc.sections[0]
sec.left_margin = sec.right_margin = Inches(0.9); sec.top_margin = sec.bottom_margin = Inches(0.8)


# ----------------------------------------------------------------- helpers
def p(text="", bold=False, size=None, color=None, align=None, italic=False, after=None, style=None):
    para = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    if text:
        r = para.add_run(text); r.bold = bold; r.italic = italic
        if size: r.font.size = Pt(size)
        if color: r.font.color.rgb = RGBColor.from_string(color)
    if align is not None: para.alignment = align
    if after is not None: para.paragraph_format.space_after = Pt(after)
    return para


def rich(parts, style=None, size=None, after=None):
    """parts: list of (text, bold) tuples."""
    para = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    for t, b in parts:
        r = para.add_run(t); r.bold = b
        if size: r.font.size = Pt(size)
    if after is not None: para.paragraph_format.space_after = Pt(after)
    return para


def bullets(items, size=None):
    for it in items:
        para = doc.add_paragraph(style="List Bullet")
        if isinstance(it, tuple):
            r = para.add_run(it[0] + " "); r.bold = True
            if size: r.font.size = Pt(size)
            r2 = para.add_run(it[1])
            if size: r2.font.size = Pt(size)
        else:
            r = para.add_run(it)
            if size: r.font.size = Pt(size)
        para.paragraph_format.space_after = Pt(2)


def numbered(items):
    for it in items:
        para = doc.add_paragraph(style="List Number")
        if isinstance(it, tuple):
            r = para.add_run(it[0] + " "); r.bold = True; para.add_run(it[1])
        else:
            para.add_run(it)
        para.paragraph_format.space_after = Pt(2)


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:fill'), fill); tcPr.append(shd)


def set_cell_margins(table, top=40, bottom=40, left=70, right=70):
    tblPr = table._tbl.tblPr
    mar = OxmlElement('w:tblCellMar')
    for k, v in (('top', top), ('left', left), ('bottom', bottom), ('right', right)):
        el = OxmlElement(f'w:{k}'); el.set(qn('w:w'), str(v)); el.set(qn('w:type'), 'dxa'); mar.append(el)
    tblPr.append(mar)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr(); el = OxmlElement('w:tblHeader'); el.set(qn('w:val'), 'true'); trPr.append(el)


def no_split(row):
    trPr = row._tr.get_or_add_trPr(); el = OxmlElement('w:cantSplit'); el.set(qn('w:val'), 'true'); trPr.append(el)


def write_cell(cell, val, size, bold=False, color=None, align=None, italic=False):
    cell.text = ""
    para = cell.paragraphs[0]; para.paragraph_format.space_after = Pt(0)
    if align is not None: para.alignment = align
    if isinstance(val, list):   # list of (text, bold, size_delta, color)
        for t in val:
            txt, b = t[0], t[1]
            r = para.add_run(txt); r.bold = b; r.font.size = Pt(size + (t[2] if len(t) > 2 else 0))
            if len(t) > 3 and t[3]: r.font.color.rgb = RGBColor.from_string(t[3])
        return
    r = para.add_run(str(val)); r.font.size = Pt(size); r.bold = bold; r.italic = italic
    if color: r.font.color.rgb = RGBColor.from_string(color)


def table(headers, rows, widths, font_size=9, header_size=None, zebra=True, align_cols=None, fills=None):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    set_cell_margins(t)
    hs = header_size or font_size
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; write_cell(c, h, hs, bold=True, color="FFFFFF"); shade(c, HEADER_FILL)
        c.width = Inches(widths[i]); c.paragraphs[0].paragraph_format.keep_with_next = True
    repeat_header(t.rows[0])
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        no_split(t.rows[-1])
        for i, val in enumerate(row):
            cells[i].width = Inches(widths[i])
            al = WD_ALIGN_PARAGRAPH.CENTER if (align_cols and i in align_cols) else None
            write_cell(cells[i], val, font_size, align=al)
            if fills and fills[ri] and fills[ri][i]:
                shade(cells[i], fills[ri][i])
            elif zebra and ri % 2 == 1:
                shade(cells[i], ALT_FILL)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def new_section(landscape):
    s = doc.add_section()
    if landscape:
        s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Inches(11), Inches(8.5)
        s.left_margin = s.right_margin = Inches(0.6); s.top_margin = s.bottom_margin = Inches(0.7)
    else:
        s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = Inches(8.5), Inches(11)
        s.left_margin = s.right_margin = Inches(0.9); s.top_margin = s.bottom_margin = Inches(0.8)
    return s


def add_footer(section, text):
    f = section.footer; f.is_linked_to_previous = False
    para = f.paragraphs[0]; para.text = ""; para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = para.add_run(text + "   |   Page "); r.font.size = Pt(8); r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    run = para.add_run(); run.font.size = Pt(8)
    for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            el = OxmlElement('w:fldChar'); el.set(qn('w:fldCharType'), tag); run._r.append(el)
        else:
            el = OxmlElement('w:instrText'); el.set(qn('xml:space'), 'preserve'); el.text = txt; run._r.append(el)


def toc():
    para = doc.add_paragraph(); run = para.add_run()
    for tag, txt in (("begin", None), (None, 'TOC \\o "1-2" \\h \\z \\u'), ("separate", None), (None, "Right-click and choose Update Field to build the table of contents."), ("end", None)):
        if tag:
            el = OxmlElement('w:fldChar'); el.set(qn('w:fldCharType'), tag); run._r.append(el)
        elif txt.startswith("TOC"):
            el = OxmlElement('w:instrText'); el.set(qn('xml:space'), 'preserve'); el.text = txt; run._r.append(el)
        else:
            el = OxmlElement('w:t'); el.text = txt; run._r.append(el)


# ----------------------------------------------------------------- role model
ROLES = [
    ("AG", "Contact Centre Agent", "Tier-1 agent who takes calls, emails and walk-ins; identifies the customer, premise and contract account; logs cases; takes meter readings and payments; runs move-in, move-out and transfer."),
    ("BC", "Billing & Collections Specialist", "Tier-2 specialist who resolves bill inquiries, posts adjustments, manages payment arrangements, security deposits, locks, dunning and disconnection or reconnection."),
    ("TL", "Team Lead / Supervisor", "Supervises a contact-centre team: monitors queues and email channels, reviews cases and analytics, approves exceptions, delegates and reassigns work."),
    ("DS", "Master Data & Back-Office Steward", "Maintains business partners, addresses, relationships and duplicates; runs data import and export; checks external ID mapping after replication from SAP S/4HANA."),
    ("KU", "Key User / Business Administrator", "Owns configuration of the service application: case types, catalogs, templates, knowledge base, autoflow, page layouts, extension fields, utilities settings and AI switches."),
    ("SA", "System Administrator / Security", "Owns users, roles, identity provider, security policy, audit, data protection, communication systems and tenant settings. Usually holds no business data role."),
]
ROLE_CODES = [r[0] for r in ROLES]
LEGEND = [
    ("A", "Admin", "Service in role with its admin app enabled; full read and write.", A_FILL),
    ("W", "Work", "Service in role with read and write; the admin app, where one exists, is removed from the app list.", W_FILL),
    ("R", "Read", "Service in role with write access set to No Access; the user sees but cannot change.", R_FILL),
    ("–", "None", "Service not added to the role.", N_FILL),
    ("?", "Confirm", "Recommended only after the service's purpose is confirmed in the tenant.", Q_FILL),
]
CODE_FILL = {"A": A_FILL, "W": W_FILL, "R": R_FILL, "–": N_FILL, "?": Q_FILL}


def svc(name, tid, feature, perform, roles, basis="SAP", apps="", note=""):
    codes = roles.split()
    assert len(codes) == 6, name
    return dict(name=name, tid=tid, feature=feature, perform=perform, roles=codes, basis=basis, apps=apps, note=note)


S = "sap.crm.service."; M = "sap.crm.md.service."; C = "customer.ssc.service."

# ----------------------------------------------------------------- catalogue data
GROUPS = []

GROUPS.append(("1. Utilities front office",
"These services come with the SAP Service Cloud Version 2 Add-On for Utilities. They surface SAP S/4HANA Utilities data to the agent in real time through SAP Cloud Integration and the utilities integration packages. Premise and contract account master data is replicated into the tenant; everything else (balances, meter readings, plans, locks, moves) is read and written synchronously in S/4HANA. SAP publishes standard content for S/4HANA only; there is no standard integration from the V2 add-on to SAP ECC.",
[
svc("Premise", S + "premiseService",
    "Premise workspace: list and card view, quick view, header pane (address, type, owner, external alerts, service status per division, active / moving-in / moving-out customers), Central cards (Moving In & Out, Services with billed consumption and supply guarantee, Recent Cases, Recent Service Orders), tabs for Customers, Services, Cases, Service Orders, Exceptions, Disconnection Documents and the move processes.",
    "Find a premise and see who is active, moving in or moving out; check service status (fully operational, disconnection started, fully or partially disconnected); read 12 cycles of billed consumption and generate an AI consumption summary; create, estimate, validate, override and edit meter readings for one or many meters; ping an AMI meter, view ping history and trigger a remote reconnect; open or create cases and service orders for the premise; add notes to S/4HANA exceptions (BPEM); view disconnection documents; launch move-in, move-out and transfer; export the premise list to CSV or Excel.",
    "W W W R A –", apps="premise"),
svc("Point of Delivery", S + "pointOfDeliveryService",
    "Points of delivery replicated from S/4HANA Utilities and linked to the premise; shown as a tab on the premise once enabled in Utilities Admin Settings.",
    "See the points of delivery (connection points for electricity, gas or water) that belong to a premise and their IDs when answering supply or metering questions.",
    "R R R R A –", basis="Inferred"),
svc("Contract Account", S + "contractAccountService",
    "Contract account workspace: list with search on ID, external ID, name and collective account; quick view; header pane with Amount Due, Open and Payable, last and scheduled payment, creditworthiness and history, security deposit, invoice delivery method, fixed address, collective account and premises; Central cards (Open Items aging, Budget Billing or Payment Plan, Installment Plan, Promise to Pay, Dunning, Recent Invoices, Recent Cases, Active Contracts, Correspondence History, Disconnection Documents); tabs Financials, Locks, Payment Arrangements, Bank Data, Exceptions, Premises and Contracts.",
    "Look up a customer's account and explain the balance; see aging of open items; view and create installment plans, promise to pay, budget billing and payment plans by division; create, edit and delete contract account locks, contract locks and billing blocks; maintain bank data (bank details or IBAN) and assign payment methods; set the invoice delivery method and fixed address; read S/4HANA exceptions and add notes; open the contract account create mashup (S/4HANA transaction CAA1); import and export via Data Import and Export.",
    "W W W R A –", apps="contractaccout (SAP spelling)"),
svc("Financials", S + "financialsService",
    "Financials tab of the contract account: Financial Documents (365 days) with KPI cards for Payment Behavior, Collection Analysis and Monthly Bill Amount; Open Items with deferral date and reversal; Invoices with PDF preview, invoice creation and simulation, full or adjustment reversal and rebill; Payments; Security Deposit actions; Collections block (dunning, returns, correspondence, write-offs); Make Payment and Manual Posting.",
    "Take a one-time payment against open items with existing or new bank details; defer the due date of one or more open items; preview and email an invoice PDF; create or simulate an invoice (bill now, invoice now); reverse an invoice fully or per billing document and rebill after correcting meter readings; post manual charges or credits; reverse, release or partially release a security deposit; read dunning history, returns and write-offs.",
    "W W W – A –", apps="financials",
    note="Write access is per service, so hide reversal, manual posting and invoice creation from agents with page layouts or adaptation rather than relying on the service."),
svc("Financial Customer Care", S + "financialCustomerCareService",
    "Financial overview of a customer across contract accounts drawn from S/4HANA contract accounts receivable and payable; configured on its own Financials Customer Care settings card.",
    "Open a consolidated financial picture of the customer before discussing arrears, refunds or payment options; drill from the overview into the contract account.",
    "R W R – A –", basis="Inferred"),
svc("Collections", S + "collectionsIntegrationService",
    "Collections functions on the contract account: dunning card with history and simulated next dunning step, promise to pay lifecycle, security deposits, contract account and contract locks, billing blocks, disconnection documents and AMI reconnection.",
    "Explain the customer's dunning position and the next dunning date and amount; create, withdraw, replace, reactivate or change the status of a promise to pay; calculate and request security deposits; set dunning, payment, interest, invoice or correspondence locks for a period; view disconnection documents and start reconnection.",
    "R W W – A –", basis="Inferred"),
svc("Move Process", S + "moveIntegrationService",
    "Guided move-in, move-out and transfer wizard launched from the premise, the agent desktop or the Create menu. Steps: Customer and Premise (who, where, when with working-day calendar), Service (activate per division, move-in or move-out meter readings, rate category), Contract Account and Billing (existing or new account, security deposit calculation or waiver, joint invoicing, mailing address options, notes), Review with terms and conditions. Dry-run validation at every step, alerts from S/4HANA, Submit or Submit via MDT, change of move dates, reversal, forced move-out.",
    "Sign a customer up at a premise, end a customer's supply, or transfer an active customer to another premise; pick the move date against the working-day calendar; choose services and enter start or final readings; reuse or create the contract account; calculate or waive the deposit; set the mailing address; see S/4HANA validation alerts before submitting; change a move-in or move-out date and update readings; reverse a move; see forced-out customers.",
    "W W W – A –", apps="moveApp"),
svc("Utilities Admin Settings", S + "commonIntegrationService",
    "Utilities settings cards: General (meter reading table, utilities insights), Import Code Lists from S/4HANA, Dynamic Code Lists (AMI status, meter reading reasons), Move Process defaults (date limits, default address type, country, currency, services), Terms and Conditions, Contract Account, Collections, Payment Arrangement, Financials, Contract, Security Deposit, Premise, Point of Delivery visibility, Financials Customer Care.",
    "Switch utilities options on or off, import and maintain code lists, set move-process defaults and terms text, and decide which utilities tabs and cards users see.",
    "– – – – A A", apps="commonadminui"),
svc("Utilities", S + "utilitiesService",
    "Base service of the Utilities add-on. SAP assigns it by default to every role (greyed out in the Add Business Services dialog).",
    "No direct user task; it enables the utilities entities, search and routing keys for the other utilities services.",
    "W W W W W W", basis="Inferred", note="Default service; cannot be removed."),
svc("ContractAccountService (custom)", C + "ContractAccountService",
    "Custom service built in this tenant around the contract account, exposed through a generated UI. Scope to be confirmed with its author.",
    "Expected: create or enrich a contract account from the front office without the S/4HANA mashup. Confirm before adding to a role.",
    "? ? ? – ? –", basis="Inferred", apps="Generated UI"),
svc("CreatePremisesService (custom)", C + "CreatePremisesService",
    "Custom service, by its name for creating premises from the front office with a generated UI.",
    "Expected: capture a new premise (new service address) and hand it to S/4HANA. Confirm the backend call and validations before adding to a role.",
    "? – ? ? ? –", basis="Inferred", apps="Generated UI"),
svc("CreateTMDService (custom)", C + "CreateTMDService",
    "Custom service, by its name for creating technical master data (connection object, premise, installation, device location) with a generated UI.",
    "Expected: back-office creation of technical master data for new connections. Confirm scope with its author; keep out of agent roles.",
    "– – – ? ? –", basis="Inferred", apps="Generated UI"),
]))

GROUPS.append(("2. Customers and master data",
"Master data services carry the sap.crm.md.service prefix. Customers, contacts and business partners are the anchor for every case, interaction and utilities object. In a utilities tenant the business partner is normally mastered in SAP S/4HANA and replicated, so most roles read these records and only the steward and selected agents change contact details.",
[
svc("Accounts", M + "accountService", "Organization records for customers, prospects and partners with addresses, contacts, relationships, timeline and utilities tabs.", "Find a commercial customer, view and update contact details and addresses, see its contract accounts, premises, cases and interactions.", "W R R W A –", apps="accountApp"),
svc("Account Hierarchy", M + "accountHierarchyService", "Parent and subsidiary structures for large or multi-site customers; admin app for hierarchy settings.", "Model a property manager or landlord with many sites; navigate from the parent to each subsidiary's accounts.", "R R R W A –", apps="accountHierarchyApp, accountHierarchyAdminApp"),
svc("Individual Customers", M + "individualCustomerService", "Records for residential and other person customers: identification, addresses, communication data, relationships, timeline, contract accounts and premises.", "Identify a residential customer, update phone, email and mailing address, see their contract accounts, premises, cases, interactions and insights.", "W R R W A –", apps="individualCustomerApp"),
svc("Contacts", M + "contactPersonService", "Contact persons and their link to accounts, with function, department and communication data.", "Add or update the people who speak for a commercial customer and record who is authorised.", "W R R W A –", apps="contactApp"),
svc("Business Partners", M + "businessPartnerService", "Generic business partner records with roles; admin app for business partner settings.", "Work with any partner regardless of type; configure business partner roles and settings (admin).", "R R R W A –", apps="businessPartnerApp, businessPartnerAdminApp"),
svc("Business Partner Relationship", M + "businessPartnerRelationshipService", "Relationship types between business partners (for example 'has the contact person', 'is landlord of').", "Link customers, landlords, authorised third parties and contacts; configure relationship types (admin).", "R R R W A –", apps="businessPartnerRelationshipAdminApp"),
svc("Business Partner Merge", M + "businessPartnerMergeService", "Merge of duplicate business partner records into a surviving record.", "Resolve duplicates found by the duplicate check by merging records, keeping the master record from S/4HANA.", "– – – W A –", basis="Inferred"),
svc("Address", M + "addressService", "Address maintenance for all master data objects; admin app for address settings and formats.", "Add, change and remove addresses; configure address formats and validation (admin).", "W R R W A –", apps="addressAdminApp"),
svc("Reference Address", S + "referenceAddressService", "Shared address reused across records.", "Reuse one validated address on several records instead of retyping it.", "R R R W A –", basis="Inferred"),
svc("Employees", M + "employeeService", "Employee records with org assignment, working hours and sales responsibility.", "Create and maintain the employees that become business users; set working hours used in service levels.", "– – R W W A", apps="employeeApp"),
svc("Organizational Units", M + "organizationalUnitService", "Org model (service and sales organizations, org units, managers, employees) used by routing, calendars and restriction rules; default service.", "Build and maintain the org structure; everyone else reads it for routing and restrictions.", "R R R R A A", apps="organizationalUnitApp, organizationalUnitAdminApp", note="Default service."),
svc("Partners", M + "partnerService", "Records for partner companies (contractors, agencies).", "Keep partner companies such as plumbing or electrical contractors who act for customers.", "R – R W A –", apps="partnerApp"),
svc("Partner Contacts", M + "partnerContactService", "Contacts at partner companies.", "Record who to call at a partner company.", "R – R W A –", apps="partnerContactApp"),
svc("Suppliers", M + "supplierService", "Supplier records.", "Keep suppliers used in service orders or returns; rarely needed in a utilities front office.", "– – – W A –", basis="Inferred"),
svc("Supplier Contacts", M + "supplierContactService", "Contacts at suppliers.", "Record supplier contact persons.", "– – – W A –", basis="Inferred"),
svc("Competitor", M + "competitorService", "Competitor records (sales).", "Record competing retailers in deregulated markets; not needed otherwise.", "– – – – A –", apps="competitorApp"),
svc("Competitor Product", M + "competitorProductService", "Competitor product records (sales).", "Record competitor tariffs or products.", "– – – – A –", apps="competitorProductAdminApp"),
svc("Products", M + "productService", "Product master used in service orders, quotations, registered products and the utilities sales process.", "Look up and maintain products such as meters, services and tariffs.", "R – R W A –", apps="productApp"),
svc("Product Groups", M + "productGroupService", "Grouping of products.", "Maintain product groups for catalogs and reporting.", "– – – W A –", apps="productGroupApp"),
svc("Product Metrics", S + "productMetricsService", "Measurements or counters defined for products.", "Hold meter or counter definitions attached to products.", "– – – W A –", basis="Inferred"),
svc("Plant", M + "plantService", "Plants replicated from the ERP system.", "Reference the plant on service orders and products.", "– – – R A –", basis="Inferred"),
svc("Sales Territory", M + "salesTerritoryService", "Territories used for assignment and territory-based restriction rules.", "Maintain the service territories (districts, depots) used to restrict access and route work.", "– – R W A –", basis="Inferred"),
svc("Master Data", M + "masterDataService", "Shared foundation behind the master data apps.", "No direct user task; required for the master data apps to work.", "R R R R A –", basis="Inferred"),
svc("Attribute", M + "attributeService", "Classification attributes for master data.", "Define attributes such as vulnerability flag, life-support equipment or language preference.", "– – – W A –", basis="Inferred"),
svc("Attribute Set", M + "attributeSetService", "Attribute sets grouping attributes.", "Group attributes into sets that appear on the customer.", "– – – W A –", basis="Inferred"),
svc("Duplicate Check", S + "duplicateCheckService", "Duplicate warning on creating customers and contacts; settings card Duplicate Check.", "Get a warning and the possible match when creating a customer; tune thresholds (admin).", "W R R W A –", basis="Inferred"),
svc("ML Duplicate Check Result", S + "mlDuplicateCheckResultService", "Duplicates proposed by machine learning for review.", "Review and act on duplicate candidates found by the ML job.", "– – – W A –", basis="Inferred"),
svc("External ID Mapping", S + "externalIdMappingService", "ID mapping between this tenant and external systems such as S/4HANA.", "Check and correct the mapping of a customer, premise or contract account to its S/4HANA ID when a replication fails.", "– – – W A A", apps="externalidmappingApp"),
svc("Party Processing", S + "partyProcessingService", "Party schemes: which parties (customer, contact, service employee, org unit) appear on a transaction and how they are determined.", "Configure party roles and determination for cases, service orders and interactions (admin).", "– – – – A –", apps="partyProcessingApp, partySchemeApp"),
]))

GROUPS.append(("3. Agent workspace, cases and interactions",
"All IDs in this group start with sap.crm.service. These services make up the agent's working screen. Case, Case Type and Chat were not captured in the screenshots but sit in the alphabetical gap of the dialog and are in SAP's published list; they are included here and marked accordingly.",
[
svc("Agent Desktop", S + "agentDeskService", "Single screen for identifying the customer (also by contract account ID and premise ID), the Customer Hub with contract account and premise cards, live interactions (phone, email, chat), case creation and processing, knowledge search, templates and the Create menu for guided move processes and payments; admin app for desktop settings.", "Confirm the caller, see their contract accounts, premises and amounts due, start a move-in, move-out or payment from the Create menu, work the case while on the call; configure the desktop (admin).", "W W W – A –", apps="agentDesk, agentDeskAdmin"),
svc("Agent Inbox", S + "agentInboxService", "Inbox of items (emails, chats, cases, tasks) assigned to the agent or their queues.", "Pick the next item to work, see what is waiting in the team's queues (team lead).", "W W W – A –"),
svc("Case", S + "caseService", "Case object with phases and steps, categories, parties, timeline, notes, attachments, related utilities objects (contract account, premise) and case-level AI (summary, sentiment, translation); admin app Case Management for case types and settings.", "Create and process cases for bill inquiries, service requests, complaints, field work and trouble calls; escalate, reassign and close; configure case types and settings (admin).", "W W W – A –", basis="SAP (not in screenshots)", apps="case, caseAdmin"),
svc("Case Type", S + "caseTypeService", "Case type definitions matching the organization's workflow: phases, steps, statuses, mandatory fields.", "Define the case types that map to the NNWW business process designs (admin).", "– – – – A –", basis="SAP (not in screenshots)"),
svc("Chat", S + "chatService", "Live chat channel with customers, routed to agents and recorded as interactions.", "Chat with customers from the agent desktop and convert to a case.", "W – W – A –", basis="SAP (not in screenshots)"),
svc("Computer Telephony Integration", S + "ctiService", "Telephony overlay with a partner provider: inbound screen pop, outbound dialling, call events, auto-minimise.", "Answer and make calls, identify the caller automatically, log the call to the customer and case.", "W W W – A –", apps="cti"),
svc("Phone", S + "phoneService", "Phone call activities with duration, direction, notes and follow-ups.", "Log and review phone calls as interactions on the customer and case.", "W W W – A –", apps="phone"),
svc("Email", S + "emailService", "Email composer and email interactions linked to cases and customers, with templates and attachments.", "Write, reply to and send emails; track the thread on the case timeline.", "W W W – A –", apps="email, emailInteraction"),
svc("Email Action", S + "emailActionService", "Actions on emails: add to or remove from a case or record.", "Attach a stray email to the right case or detach a wrong one.", "W W W – A –", apps="emailAction"),
svc("Email Channel", S + "emailChannelService", "Mailboxes used for customer interactions and case routing, assigned to org units. Restricting the service hides channels not assigned to the user's org unit.", "Set up and maintain the shared mailboxes (admin); choose a sending channel (agent).", "R R R – A A", apps="emailChannel"),
svc("Email Monitor", S + "emailMonitorService", "Monitor of inbound and outbound email processing with error states.", "See stuck or failed emails and re-trigger processing.", "– – W – A A", apps="emailMonitor"),
svc("Email MTA Configuration", S + "emailMtaConfigService", "Outbound mail transfer agent settings: company SMTP or SAP default.", "Configure how outbound mail is sent (admin).", "– – – – – A", apps="emailMtaConfig"),
svc("Letter Interaction", S + "letterInteractionService", "Letters recorded as customer interactions.", "Log an inbound letter or an outbound customer letter on the timeline.", "W W W – A –", basis="Inferred"),
svc("Person Interaction", S + "personInteractionService", "In-person contacts such as walk-in visits.", "Record a counter visit as an interaction.", "W W W – A –", basis="Inferred"),
svc("Transcript", S + "transcriptService", "Transcripts of calls or chats stored with the interaction.", "Read the transcript of a chat or a transcribed call.", "R R W – A –", basis="Inferred"),
svc("Microsoft Teams", S + "msteamsService", "Teams chats, meetings and shared workspaces started from a record; admin and mobile apps.", "Collaborate with back office or field staff on a case without leaving it.", "W W W – A –", apps="msteams, msteamsadminApp, mobile"),
svc("Knowledge Base", S + "knowledgeBaseService", "Knowledge articles with search, recommendation on cases and sharing by email; admin app.", "Find the right procedure or answer while on a call and send the article to the customer; curate articles (admin).", "W W W – A –", apps="knowledgebase, knowledgebaseAdmin"),
svc("Note", S + "noteService", "Rich-text notes on cases, customers and other records.", "Capture what the customer said and what was agreed.", "W W W W A –"),
svc("Tasks", S + "taskService", "Tasks linked to records with owner, due date and status; task tile and task manager.", "Create follow-ups for yourself or others; team leads see and reassign team tasks.", "W W W W A –", apps="taskApp, taskAdmin, taskTile, taskManagerApp"),
svc("Timeline", S + "timelineService", "Chronological history of interactions, changes and documents on a record; admin app decides what appears.", "See everything that happened on a customer, premise or contract account in order.", "W W W R A –", apps="timeline, timelineAdmin"),
svc("Templates", S + "templateService", "Email and text templates with placeholders; admin app for template settings.", "Use approved wording for replies and letters; author templates (key user).", "W W W – A –", apps="template, templateAdmin"),
svc("Global Calendar", S + "calendarService", "Appointments and visit days for an organizational unit.", "See team appointments and planned visits.", "R R W – A –", apps="globalCalendarApp"),
svc("Approvals", S + "approvalService", "Approval processes on cases and other objects, with approvers and conditions.", "Request approval for a credit, refund or waiver (agent); approve or reject (team lead); design the process (key user).", "W W W – A –"),
svc("Delegate", S + "delegateService", "Substitution during absence.", "Hand your inbox and approvals to a colleague while away.", "W W W W W –", basis="Inferred"),
svc("Attachments and Document Service", S + "documentService", "File upload and download on records; admin app for attachment settings.", "Attach bills, photos or forms to a case; configure size and type limits (admin).", "W W W W A –", apps="document, documentAdmin"),
svc("Library", S + "libraryService", "Shared document library with folders and sharing, attachable to service records.", "Find standard letters, forms and guides and attach them to cases.", "W W W W A –", apps="libraryApp, libraryAdminApp"),
svc("Alerts Service", S + "alertsService", "Alert configuration so users receive notifications.", "Receive notifications on assignments and escalations; configure alerts (admin).", "W W W W A –"),
svc("Business Alerts", S + "businessAlertsService", "Alerts raised by business conditions, including external alerts from S/4HANA shown on the premise and contract account.", "See outage, credit, vulnerability or exception alerts for the customer before acting.", "R R R – A –", basis="Inferred"),
svc("Feedback", S + "feedbackService", "Customer feedback and surveys linked to cases; admin app.", "Send a post-contact survey and see the result on the case; configure surveys (admin).", "W W W – A –", apps="feedback, feedbackAdmin"),
svc("Qualtrics XM Discover", S + "qualtricsXmDiscoverService", "Feedback flow to Qualtrics XM Discover.", "Launch Qualtrics insights from the application; configure the connection (admin).", "– – R – A –", apps="xmDiscoverAppLauncher"),
svc("Time Log", S + "timeLogService", "Time recording on work items.", "Record time spent on a case or service order.", "W W W – A –", basis="Inferred"),
]))

GROUPS.append(("4. Service objects and orders",
"All IDs start with sap.crm.service. These objects support field and technical work. In a utilities tenant the premise, installation and device live in S/4HANA, so most of these are used only when service orders are managed in Service Cloud or replicated to S/4HANA Service.",
[
svc("Registered Products", S + "registeredProductService", "Products tied to a specific customer, usually by serial number.", "Record a customer-owned device such as a smart thermostat or backflow device.", "R – R W A –", apps="registeredProduct"),
svc("Installed Bases", S + "installedBaseService", "Hierarchy of items installed at a customer site.", "See what is installed at a site when planning field work.", "R – R W A –", apps="installedBase"),
svc("Installation Point", S + "installationPointService", "Points in an installed base where products are installed.", "Maintain where each item sits in the installed base.", "– – – W A –", basis="Inferred"),
svc("Product Installation Point", S + "productInstallPointService", "Physical location of an object that needs servicing; admin app.", "Maintain installation points and their settings.", "– – – W A –", apps="productInstallPoint, productInstallPointAdmin"),
svc("Functional Location", S + "functionalLocationService", "Physical location of an object that needs servicing or maintenance; admin app.", "Reference the functional location (for example a pump station or district) on service orders.", "R – R W A –", apps="functionalLocation, functionalLocationAdmin"),
svc("Warranty", S + "warrantyService", "Warranties assigned to registered products or installation points.", "Check whether a device is under warranty before charging.", "R – R W A –", apps="warranty"),
svc("Service Level", S + "serviceLevelService", "Service level agreements with reaction and completion times, calendars and milestones.", "See the SLA clock on a case (agent); define SLAs (key user).", "R R R – A –", apps="serviceLevel"),
svc("Service Category Catalog", S + "serviceCategoryService", "Service category catalogs used to classify cases, calls and chats; default service.", "Pick the category on a case or interaction; build and release catalogs (key user).", "W W W – A –", apps="serviceCatalogClassification, serviceCatalogAdmin, serviceCategoryPath, serviceCatalogSelection", note="Default service."),
svc("Service Contract", S + "serviceContractService", "Service contracts linked to the customer.", "See which maintenance or service agreements the customer holds.", "R – R – A –", basis="Inferred"),
svc("Service Order", S + "serviceOrderService", "Service orders with items, parties, scheduling, premise, device location or meter link; created from a premise or case.", "Create a field work order for a meter exchange, leak check or reconnection; track status and priority.", "W R W – A –", basis="Inferred"),
svc("Service Orders (S/4HANA Cloud)", S + "s4hcServiceOrderService", "Replication of service orders to S/4HANA Cloud.", "Hand service orders to S/4HANA Service for execution and costing.", "R – R – A –", apps="externalReplica"),
svc("Service Orders (S/4HANA on-premise)", S + "s4hopServiceOrderService", "Mashup to S/4HANA on-premise service orders.", "Open the S/4HANA service order screen from the case.", "R – R – A –", apps="s4hopServiceOrder"),
svc("Service Quotation", S + "serviceQuotationService", "Service quotation configuration.", "Configure quotations (admin).", "– – – – A –", apps="serviceQuotationAdmin"),
svc("Service Quotation (S/4HANA Cloud)", S + "s4hcServiceQuotationService", "Service quotations for business partners managed with S/4HANA Cloud.", "Quote chargeable work such as a new connection.", "– – R – A –", apps="s4hcServiceQuotation"),
svc("Service Confirmation", S + "serviceConfirmationService", "Confirmation of work done on a service order.", "Record completed work, time and parts.", "– – R – A –", basis="Inferred"),
svc("Customer Returns", S + "returnOrderService", "Return orders for products.", "Process returned devices; rarely used in a utilities front office.", "– – – – A –", apps="returnOrderAdmin"),
svc("Document Flow", S + "documentFlowService", "Preceding and follow-up documents of a record.", "Trace a case to its service order, quotation and confirmation.", "R R R – A –", basis="Inferred"),
]))

GROUPS.append(("5. Forms, business documents, self-service and output",
"All IDs start with sap.crm.service. The esm services belong to SAP Enterprise Service Management, which shares the platform; self-service services power the requester portal.",
[
svc("Business Documents", S + "businessDocumentService", "Structured data captured from an email or case text, from attachments or by manual entry.", "Turn an emailed form or bill dispute into structured fields on the case.", "W W W – A –"),
svc("Business Documents Admin", S + "businessDocumentAdminService", "Business document types.", "Define document types and their fields (key user).", "– – – – A –"),
svc("Document Extraction", S + "documentExtractionService", "Rules that pull values from attachments into header and line fields.", "Configure extraction of account numbers, amounts and dates from attachments (key user).", "– – – – A –"),
svc("Form", S + "formService", "Forms filled by agents or requesters and processed on cases.", "Fill in a structured request form (for example a start-service or payment-plan request).", "W W W – A –"),
svc("Form Admin", S + "formAdminService", "Form design and configuration.", "Design forms, fields and validations (key user).", "– – – – A –"),
svc("ESM Backend Integration", S + "esmBackendIntegrationService", "Connection of forms and documents to a backend such as S/4HANA.", "Configure what a submitted form posts to the backend (admin).", "– – – – A A", apps="integrationApp"),
svc("ESM Common Control", S + "esmCommonControlService", "Shared screen components for forms and business documents.", "No direct user task.", "W W W – A –", apps="commonControlApp"),
svc("ESM Condition", S + "esmConditionService", "Conditions used in forms and business documents.", "Define conditions that show, hide or require fields (key user).", "– – – – A –", apps="conditionApp"),
svc("ESM Finance", S + "esmFinanceService", "Finance shared-service scenarios.", "Not used in a utilities front office unless finance shared services are in scope.", "– – – – A –", basis="Inferred"),
svc("Self-Service", S + "selfserviceService", "Requester self-service portal: raise and follow own cases.", "Customers or internal requesters raise and track their own cases; assigned to the portal role, not to agents.", "– – – – A –", basis="Inferred", note="Assign to a dedicated Self-Service Requester role."),
svc("Self-Service Catalog", S + "selfserviceCatalogService", "Catalog of requestable services in the portal.", "Offer a menu of requests (start service, report a leak, payment plan) in the portal.", "– – – – A –", basis="Inferred"),
svc("Self-Service Admin", S + "selfserviceAdminService", "Portal configuration.", "Configure the portal and its catalog (key user).", "– – – – A –", basis="Inferred"),
svc("Output Management", S + "outputManagementService", "Output of documents such as generated PDFs, templates and channels.", "Generate and send a letter or PDF from a case; configure output forms (key user).", "W W W – A –", apps="outputManagementApp"),
]))

GROUPS.append(("6. AI, insights and analytics",
"All IDs start with sap.crm.service. AI features are switched on per scenario by an administrator and then appear to the roles that hold the related business service (for example case summary appears in Case).",
[
svc("Customer Insights", S + "insightsService", "Insights generated from customer data and feedback, including Utilities Insights (consumption summary); admin app.", "Read the customer's insights panel before and during a contact; activate Utilities Insights (admin).", "R R R – A –", apps="insights, insightsAdminApp"),
svc("Customer Insights Summary", S + "insightsSummaryService", "Account synopsis: generated summary of a customer's data.", "Get a short briefing on the customer when the call starts.", "R R R – A –"),
svc("Insights 360", S + "insights360Service", "Combined 360-degree customer view.", "See customer, interactions, cases, contract accounts and premises in one view.", "R R R – A –", basis="Inferred"),
svc("Insights Highlights", S + "insightsHighlightsService", "Key points picked out for a customer.", "See the highlights (repeat contacts, open arrears, recent outage) at a glance.", "R R R – A –", basis="Inferred"),
svc("Insights Signals", S + "insightsSignalsService", "Signals such as risk or change indicators.", "Spot churn, hardship or complaint risk early.", "R R R – A –", basis="Inferred"),
svc("Machine Learning Management", S + "mlScenarioManagementService", "Switches for case sentiment detection, case text translation and profanity detection.", "Turn classic ML scenarios on or off (admin).", "– – – – A A", apps="mlScenarioMngmntAdmin"),
svc("Machine Learning Management Generative AI", S + "mlScenarioManagementGenAIService", "Switches for account synopsis, case summary and drafted email replies.", "Turn generative AI scenarios on or off and set their options (admin).", "– – – – A A", apps="mlScenarioMngmntGenAIAdmin"),
svc("Machine Learning Topic Analyzer", S + "mlNlpTopicAnalyzerService", "Trending topics found by generative AI across cases.", "See what customers are contacting about this week (team lead).", "– – W – A –", apps="topicAnalyzerResult"),
svc("ML Custom Named Entity Recognition", S + "mlCnerService", "Entity extraction from free text (account numbers, meter numbers, addresses).", "Have account and meter numbers recognised in emails and proposed on the case.", "R R R – A –", basis="Inferred"),
svc("ML Recommendation", S + "mlRecommendationService", "Recommendations such as similar cases, knowledge articles or next steps.", "Get suggested articles and similar resolved cases while working a case.", "R R R – A –", basis="Inferred"),
svc("Digital Assistant - CX AI Toolkit", S + "digitalAssistantCxaitkService", "SAP CX AI Toolkit assistant for questions over enterprise data.", "Ask the assistant to summarise, draft or look up information.", "W W W – A –", apps="cxaiToolKit"),
svc("Digital Assistant - CX AI Toolkit Admin", S + "digitalAssistantCxaitkAdminService", "Connection and configuration of the CX AI Toolkit.", "Connect and configure the toolkit (admin).", "– – – – A A", apps="cxaiToolKitAdmin"),
svc("Digital Assistant - SAP Digital Assistant", S + "digitalAssistantSapDaService", "SAP Digital Assistant (Joule-style) inside the application.", "Use the assistant to navigate and act in natural language.", "W W W – A –", basis="Inferred"),
svc("Analytics", S + "analyticsBusinessUserStoriesService", "Analytical stories and models built on SAP Analytics Cloud embedded content.", "Build dashboards for case volumes, SLA, move volumes and collections (team lead, key user).", "– – W – A –", apps="anaStoryBusinessUser"),
svc("Analytics - User Story Service", S + "analyticsUserStoriesService", "Stories assigned to the user.", "Open the dashboards assigned to you.", "R R W – A –", apps="anaStoryAdmin"),
svc("Analytics - SAC Setup Service", S + "analyticsSacSPSetupService", "SAP Analytics Cloud connection and identity setup.", "Set up the analytics connection (admin).", "– – – – – A", apps="idPSetupUI"),
svc("Analytics Data Channel Manager", S + "analyticsDataChannelManagerService", "Data feeds that supply analytics.", "Manage data channels (admin).", "– – – – – A", basis="Inferred"),
]))

GROUPS.append(("7. Integration and extensibility",
"All IDs start with sap.crm.service. These belong in key-user and administrator roles only. Change History and Change Project were not captured in the screenshots but sit in the alphabetical gap and are in SAP's published list.",
[
svc("Data Connector", S + "dataConnectorService", "Communication systems, communication configurations (the CNS entries used by every utilities integration flow) and message monitoring.", "Create the S/4HANA communication system, activate the utilities inbound and outbound services, and watch message traffic (admin).", "– – – – R A", apps="dataConnectorConfigApp, communicationSystemsApp, monitoringApp"),
svc("Data Connector Metric", S + "dataConnectorMetricService", "Dashboard of communication metrics.", "Monitor volumes and failures of integration calls (admin).", "– – – – R A"),
svc("Inbound Data Connector", S + "inboundDataConnectorService", "Receipt of messages from external systems (premise, contract account and point of delivery replication).", "Configure and troubleshoot inbound replication (admin).", "– – – – – A"),
svc("Outbound Data Connector", S + "outboundDataConnectorService", "Sending of messages and events to external systems; event monitoring.", "Configure outbound calls such as meter reading, move and payment services; monitor events (admin).", "– – – – – A", apps="eventMonitoringApp"),
svc("Event Bridge", S + "eventBridgeService", "Event bridge administration.", "Enable business events for downstream consumers (admin).", "– – – – – A", apps="eventBridgeAdmin"),
svc("Value Mapping", S + "valueMappingService", "Mapping of code list values between this tenant and external systems.", "Map S/4HANA codes (divisions, lock reasons, meter reading reasons) to tenant values (admin).", "– – – – A A", apps="valuemappingApp"),
svc("External Link", S + "externalNavigationService", "Links that open objects in external systems.", "Add a link that opens the S/4HANA business partner or device from the record (key user).", "– – – – A A", apps="externalNavigationApp"),
svc("Mashups", S + "mashupService", "Embedded external web content: HTML and URL mashups, authoring and activation; used for contract account creation (CAA1) and utilities object search.", "Embed S/4HANA screens, GIS maps or payment portals in the agent's screen (key user).", "– – – – A A", apps="mashupApp, mashupAuthoring, mashupDemo"),
svc("Custom Services", S + "customServiceBridgeService", "Registration of externally developed services so they get search, timeline, autoflow and generated UI.", "Register BTP-built services such as the three customer.ssc services (admin).", "– – – – R A"),
svc("Extensibility and Flexibility", S + "extensibilityService", "Extension fields, validations, determinations, adaptation of layouts for all users, mashup placement.", "Add fields, hide or show utilities tabs and cards, make terms and conditions mandatory, add custom buttons on the premise (key user).", "– – – – A A", apps="extensibilityAdmin, flex, flexMashupConfigAdmin"),
svc("Custom Code List", S + "customCodeListService", "Custom values for drop-down fields.", "Maintain utility-specific code values (key user).", "– – – – A –", basis="Inferred"),
svc("Code List Restrictions", S + "codeListRestrictionService", "Restriction of offered code values by entity, field and controlling field.", "Limit case categories or reasons by case type (key user).", "– – – – A –", apps="codeListRestrictionsUi"),
svc("Custom Logic Trace", S + "customLogicTraceService", "Trace of custom logic executions.", "Troubleshoot validations and determinations (key user).", "– – – – A A", basis="Inferred"),
svc("Application Log", S + "applicationLogService", "Errors raised by custom logic external hooks.", "Review failed external hook calls (admin).", "– – – – A A"),
svc("Page Layouts and Assignment Rules", S + "pageLayoutService", "Page layouts per role or condition and the rules that assign them.", "Give agents a simpler contract account screen than specialists (key user).", "– – – – A –", apps="pageLayouts, assignmentRules"),
svc("Language Adaptation", S + "languageAdaptationService", "Replacement of standard texts and field labels.", "Rename labels to the utility's terms, for example 'Service Address' for premise (key user).", "– – – – A –", apps="languageAdaptation"),
svc("Where-Used", S + "whereUsedService", "Where an extension field or code list is referenced.", "Check impact before changing a field (key user).", "– – – – A –", apps="whereUsed"),
svc("Enrichment Service", S + "enrichmentService", "Related-record data supplied to autoflow and email templates.", "No direct user task; lets templates and rules use customer and case fields.", "W W W – A –"),
svc("Autoflow", S + "workflowService", "Rules that trigger actions (notifications, field updates, emails, approvals, API calls) on events and schedules.", "Automate case routing, SLA warnings, move confirmations and approval requests (key user).", "– – – – A –", apps="workflowAdmin"),
svc("Change History", S + "changeHistoryService", "When and by whom an entity was modified.", "See who changed a case or customer field and when.", "R R W W A A", basis="SAP (not in screenshots)"),
svc("Change Project", S + "changeProjectService", "Recording and transport of configuration changes between tenants.", "Move configuration from test to production in a controlled way (admin).", "– – – – A A", basis="SAP (not in screenshots)"),
svc("Open Resource Discovery", S + "openResourceDiscoveryService", "Metadata of the tenant's APIs and events.", "Expose API and event metadata for BTP and integration teams (admin).", "– – – – – A", basis="Inferred"),
svc("Configuration Package", S + "configurationPackageService", "Bundling of configuration for transfer between tenants.", "Package settings for transport (admin).", "– – – – – A", basis="Inferred"),
svc("Customer Feature Toggle", S + "customerFeatureToggleService", "Feature Activation Hub switches (for example Utilities: IBAN).", "Activate optional features before they become default (admin).", "– – – – A A", basis="Inferred"),
svc("Data Import and Export", S + "dataImpexService", "Import and export of data (customers, premises, contract accounts, meter readings) by CSV or Excel; default service.", "Load and extract data in bulk; used by the steward for clean-up and by agents for list export.", "W W W W A A", apps="dataimpex", note="Default service."),
svc("SAP Start Content", S + "sapStartContentService", "Content exposed to SAP Start.", "Surface tiles and tasks in SAP Start (admin).", "– – – – – A", basis="Inferred"),
]))

GROUPS.append(("8. Administration, security and platform",
"All IDs start with sap.crm.service. except Read Access Logging. Platform services marked Default are assigned by SAP to every role and cannot be removed.",
[
svc("Settings", S + "adminService", "Settings dashboard and administration console.", "Open System Settings and the admin console (key user, admin).", "– – – – A A", apps="admin, adminconsole"),
svc("User Settings", S + "userService", "Business users and API users.", "Create and lock users, assign roles (admin).", "– – – – – A", apps="userAdmin"),
svc("Roles", S + "roleService", "Business roles and technical roles, business services, restrictions and app lists.", "Create roles and assign services and apps (admin).", "– – – – – A", apps="roleAdmin"),
svc("Identity and Access Management Configuration", S + "iamConfigurationService", "Authentication and authorization configuration.", "Configure IAM (admin).", "– – – – – A", apps="iamConfiguration"),
svc("SAML IdP", S + "saml2idpService", "SAML identity provider for single sign-on.", "Connect the corporate identity provider (admin).", "– – – – – A", apps="idpConfigAdmin"),
svc("Security Policies", S + "securityPolicyService", "Password and session security policies.", "Set password rules and session limits (admin).", "– – – – – A", apps="securityPolicyAdmin"),
svc("Audit Log", S + "auditService", "Chronological record of security-relevant user actions; utilities changes in S/4HANA are also logged in view ISU_C4C_V2_ADT_V with the V2 user.", "Investigate who did what and when (admin).", "– – – – – A"),
svc("Read Access Logging", M + "ralAppService", "Log of who viewed sensitive personal data.", "Monitor access to bank data and other sensitive fields (admin).", "– – – – – A", apps="ralApp"),
svc("Data Depersonalization and Disclosure", S + "dppService", "Removal or disclosure of a person's data on request.", "Fulfil data subject requests (admin, data protection officer).", "– – – – – A", apps="depersonalize, disclosure"),
svc("Tenant", S + "tenantService", "Tenant-level information and settings.", "Read tenant details (admin).", "– – – – – A", basis="Inferred"),
svc("Shell", S + "shellService", "Appearance and behaviour, content security policy (needed for invoice PDF preview), in-app guidance.", "Set theme, logo, auto sign-out and the Blob frame source for PDFs (admin).", "– – – – – A", apps="shelladmin"),
svc("Home Page", S + "homepageService", "Start page with cards (KPI, filtered lists, mashups, messages) arranged per business role; default service.", "Use the start page (all); design it per role (key user).", "W W W W A A", apps="homepage, homepageadmin", note="Default service."),
svc("Search", S + "searchService", "Global search across all records, including contract account and premise; default service.", "Search by name, account ID, premise ID, address or phone; configure search (admin).", "W W W W A A", apps="searchApp, searchAdmin", note="Default service."),
svc("Language, Region and Currency", S + "i18nService", "Personal and system-wide language, region and currency; default service.", "Set personal preferences (all); configure system defaults (admin).", "W W W W A A", apps="i18napp, i18nAdmin", note="Default service."),
svc("Favorites", S + "favoriteService", "Favorite records and the favorites workspace; default service.", "Pin frequently used records.", "W W W W W W", apps="favorite, favoriteWorkspace", note="Default service."),
svc("Flag", S + "flagService", "Flagging of records; default service.", "Flag a record to highlight it.", "W W W W W W", note="Default service."),
svc("Tag", S + "tagService", "Tags on records; default service.", "Label records with tags for quick filtering.", "W W W W W W", basis="Inferred", note="Default service."),
svc("Recent Items", S + "recentItemService", "Recently viewed records; default service.", "Reopen what you just worked on.", "W W W W W W", basis="Inferred", note="Default service."),
svc("Personalization", S + "personalizationService", "Personal layout, filter and list settings.", "Save personal views; the admin decides whether personalization is allowed.", "W W W W A A", basis="Inferred"),
svc("Built-In Support", S + "builtinSupportService", "In-app help, SAP support tickets and support contact; default service.", "Find help and raise an SAP ticket from the application; configure (admin).", "W W W W A A", apps="builtinSupportUi, builtinSupportAdminUi", note="Default service."),
svc("End User Feedback", S + "endUserFeedbackService", "Product feedback to SAP from within the application.", "Send feedback on the product.", "W W W W W W", basis="Inferred"),
svc("Holiday Calendar", S + "holidayCalendarService", "Holidays per organizational unit, used in service levels and move-date calendars.", "Maintain holidays (key user).", "– – R – A –", apps="holidayCalendarApp"),
svc("Working Day Calendar", S + "workingDayCalendarService", "Working days per organizational unit, shown in the move-process date picker.", "Maintain working days (key user).", "– – R – A –", apps="workingDayCalendarApp"),
svc("Tablet Admin", S + "tabletAdminService", "Tablet application configuration.", "Configure the tablet app for field or counter staff (admin).", "– – – – – A", basis="Inferred"),
]))

ALL = [s for g in GROUPS for s in g[2]]
assert len(ALL) == 169, len(ALL)

# ----------------------------------------------------------------- document
# Title block
p("SAP Service Cloud Version 2 for Utilities", bold=True, size=22, color=ACCENT, after=2)
p("Business Services, Features and Role Capabilities", bold=True, size=16, color="404040", after=2)
p("What each business service enables, and what a user in each business role can perform with it", italic=True, size=11, color="595959", after=14)
table(["Item", "Detail"], [
    ["Document", "Business Services - Features and Role Capabilities - SAP Service Cloud V2 for Utilities"],
    ["Version / date", "v1.0 - 4 December 2026"],
    ["Prepared for", "SCv2 solution design and role build (utilities front office)"],
    ["Source document", "Business Services in SAP Service Cloud V2 for Utilities.docx (164 services read from the Add Business Services (169) dialog of the tenant's business role)"],
    ["Research base", "SAP Security Guide for SAP Service Cloud Version 2 - List of Business Services; SAP Service Cloud Version 2, Add-On for Utilities (2026-11-03); SAP Service Cloud V2 Utilities Integration service list (April 2026); SAP Learning and SAP Knowledge Base articles on roles and restrictions; partner analysis (Acorel, March 2026)"],
    ["Status", "Draft for review. Role recommendations are a starting point to be confirmed in a role workshop; 'Inferred' descriptions and the three custom services need tenant confirmation."],
], [1.5, 5.2], font_size=9)

p("Contents", bold=True, size=12, color=ACCENT, after=2)
toc()
doc.add_page_break()

# 1 Purpose
doc.add_heading("1. Purpose and how to read this document", level=1)
p("SAP Service Cloud Version 2 controls what a user can do through business roles. A business role is a bundle of business services; each business service switches on a capability (a workspace, an object, an admin screen or a background function) and carries one or more UI apps. This document takes the 169 business services of the utilities tenant and answers two questions for each one:")
bullets([
    ("What is the feature?", "The functionality the service enables, described from SAP's published list and the Add-On for Utilities guide."),
    ("What can a user perform with it, as a role?", "The concrete actions available once the service is in the user's role, and which of six proposed utilities front-office roles should hold it with admin, work, read or no access."),
])
p("Read section 2 for the access model, section 3 for the six roles and the services each needs, section 4 for the service-by-service catalogue grouped by functional area, and section 5 for the day-in-the-life view of each role. The appendix holds the full role-to-service matrix, open points and sources.")
p("Conventions used throughout:", bold=True, after=2)
table(["Code", "Meaning", "Effect in the business role"], [[l[0], l[1], l[2]] for l in LEGEND], [0.6, 0.9, 5.2], font_size=9,
      fills=[[l[3], None, None] for l in LEGEND], zebra=False, align_cols=[0])
rich([("Basis ", True), ("in the catalogue tells you how reliable a description is: ", False), ("SAP", True), (" follows SAP's published List of Business Services or the Add-On for Utilities guide; ", False), ("Inferred", True), (" is read from the technical name and surrounding documentation and should be confirmed in the tenant; ", False), ("SAP (not in screenshots)", True), (" marks the five services SAP lists in the alphabetical range missing from the source screenshots.", False)])

# 2 Access model
doc.add_heading("2. How business services control access", level=1)
doc.add_heading("2.1 From service to user", level=2)
numbered([
    ("Administrator creates a business role", "under Settings > Users and Control > Business Roles, optionally marking it as an admin role."),
    ("Administrator adds business services", "from the Add Business Services dialog. Each service has a display name and a technical ID such as sap.crm.service.premiseService."),
    ("Administrator sets Read and Write access", "per service: Unrestricted or Restricted for read; Unrestricted, Restricted or No Access for write. Defaults are unrestricted."),
    ("Administrator trims the App List", "to the UI apps the role needs, for example the Case app but not the Case Management admin app."),
    ("Business users are assigned", "to the role and inherit everything in it. A user may hold several roles."),
])
doc.add_heading("2.2 Restriction rules", level=2)
table(["Control", "Options", "Effect"], [
    ["Read access", "Unrestricted, Restricted", "Restricted limits which records the user can see, using a restriction rule"],
    ["Write access", "Unrestricted, Restricted, No Access", "No Access makes the service display-only for that role"],
    ["Rule: employee", "Myself (My Employee), Employees reporting to me", "Records where the user, or the user's reports, are assigned"],
    ["Rule: organizational unit", "My Service Organization, My Sales Organization, My Organizational Unit, Specific Organizational Unit", "Records owned by the user's position in the org hierarchy; Specific Org Unit needs the Trusted Authorization Unit on the customer"],
    ["Rule: territory", "My Territory Hierarchy", "Records in the user's territory and its sub-territories"],
    ["Rule: sales area / distribution chain", "My Sales Data, Sales Areas of My Sales Orgs, Distribution Chains of My Sales Orgs", "Records matching sales org, channel and division; rarely relevant for utilities service"],
    ["App list", "Switch per UI app", "Decides which screens of the service the role opens, for example the agent workspace but not the admin screen"],
], [1.4, 2.2, 3.1], font_size=9)
doc.add_heading("2.3 Rules that shape role design", level=2)
bullets([
    ("Rules vary by service.", "Each service offers only the restriction types it supports (SAP KBA 3413203). Case, customer and interaction services offer employee and org-unit rules; most admin services offer none."),
    ("The most permissive role wins.", "A user with two roles gets unrestricted access to a service if either role grants it, and write access if either allows it (SAP KBA 3462575, Security Guide). Layer a team-lead role on an agent role with care."),
    ("A new role starts almost empty.", "Only the home page and base services are present; everything else must be added (SAP KBA 3390125)."),
    ("Some services are fixed.", "SAP assigns 12 services by default and changes to them revert to unrestricted (SAP KBA 3391142): Built-In Support, Data Import and Export, Favorites, Flag, Home Page, Language Region and Currency, Organizational Units, Recent Items, Search, Service Category Catalog, Tag and Utilities."),
    ("One service can carry several apps.", "Agent Desktop, Case, Knowledge Base, Timeline and Templates each hold a working app and an admin app. The app list is what separates an agent from a key user."),
    ("Access is per service, not per action.", "Write access on Financials allows payments, manual postings and reversals alike. Hide the actions a role should not use with page layouts and adaptation, and let approvals govern exceptions."),
    ("Channel visibility follows org units.", "Restricting Email Channel hides channels not assigned to the user's organizational unit (SAP KBA 3633298)."),
    ("No Access on IAM services blocks the screen.", "A role with write No Access on Identity Provider Configuration or Security Policy cannot open them at all (Security Guide)."),
    ("Utilities changes are audited against the technical user.", "Service Cloud does not propagate the user to S/4HANA; the add-on logs the responsible V2 user in view ISU_C4C_V2_ADT_V (Add-On guide, Audit Logs)."),
])
doc.add_heading("2.4 Naming patterns in the tenant", level=2)
table(["Prefix", "Meaning", "Count"], [
    ["sap.crm.service.*", "SAP-delivered application, platform and utilities services", "142 (137 captured + 5 in the gap)"],
    ["sap.crm.md.service.*", "SAP-delivered master data services (accounts, partners, products, employees, read access logging)", "24"],
    ["customer.ssc.service.*", "Custom services built in this tenant and registered through the Custom Services bridge", "3"],
], [1.7, 3.6, 1.4], font_size=9)
p("Each UI app has a technical name built as sap.crm.<service name in lower case>.uiapp.<app>; master data apps use sap.crm.md. instead. The catalogue gives only the last part, so premise under Premise means sap.crm.premiseservice.uiapp.premise.", size=9, italic=True)

# 3 Role model
doc.add_heading("3. Proposed business roles for a utilities front office", level=1)
p("Six roles cover a water or multi-utility contact centre and its support functions. They are additive in the sense that a team lead or specialist normally also holds the agent role, but because the most permissive role wins, restrictions must be designed on the combined set. Two further roles (Self-Service Requester and Technical API user) are described at the end of this section.")
table(["Code", "Role", "Who they are and what they are for"], [[r[0], r[1], r[2]] for r in ROLES], [0.6, 1.9, 4.2], font_size=9, align_cols=[0])

doc.add_heading("3.1 Role summary by functional area", level=2)
p("Counts of services each role holds per functional area, by access code. Use this to size the role build and to sanity-check that agents hold no admin services.", size=9, italic=True)
rows = []
for gname, _, items in GROUPS:
    row = [gname]
    for i in range(6):
        cnt = {"A": 0, "W": 0, "R": 0, "?": 0}
        for s in items:
            c = s["roles"][i]
            if c in cnt: cnt[c] += 1
        parts = [f"{k}{v}" for k, v in cnt.items() if v]
        row.append(" ".join(parts) if parts else "–")
    rows.append(row)
tot = ["All 169 services"]
for i in range(6):
    cnt = {"A": 0, "W": 0, "R": 0, "?": 0}
    for s in ALL:
        c = s["roles"][i]
        if c in cnt: cnt[c] += 1
    tot.append(" ".join(f"{k}{v}" for k, v in cnt.items() if v))
rows.append(tot)
table(["Functional area"] + ROLE_CODES, rows, [2.3, 0.73, 0.73, 0.73, 0.73, 0.73, 0.73], font_size=8.5, align_cols=[1, 2, 3, 4, 5, 6])

doc.add_heading("3.2 Restriction design per role", level=2)
table(["Role", "Read access", "Write access", "App list and notes"], [
    ["AG Contact Centre Agent", "Unrestricted on customers, premises and contract accounts (any caller must be found)", "Case, Tasks, interactions: Restricted to My Organizational Unit; utilities services unrestricted (actions post to S/4HANA under the technical user); Financials with reversal and manual posting hidden by page layout", "Remove every admin app. Give the Agent Desktop as the start workspace."],
    ["BC Billing & Collections Specialist", "Unrestricted", "Unrestricted on Financials, Collections, Contract Account, Move Process; cases Restricted to My Service Organization", "Agent app list plus Financial Customer Care, Collections; approvals for installment plans above threshold handled by Approvals."],
    ["TL Team Lead / Supervisor", "Unrestricted", "Cases and tasks: Employees reporting to me, or My Organizational Unit for queue work", "Agent app list plus Analytics, Topic Analyzer, Email Monitor, Global Calendar; Approvals as approver."],
    ["DS Master Data & Back-Office Steward", "Unrestricted", "Unrestricted on master data, Data Import and Export, External ID Mapping; No Access on cases and utilities services", "Master data admin apps; no Agent Desktop."],
    ["KU Key User / Business Administrator", "Unrestricted", "Unrestricted on configuration services; usually No Access on Users and Roles", "Admin apps of every service in groups 3 to 6 plus Utilities Admin Settings, Extensibility, Autoflow, Page Layouts, Language Adaptation."],
    ["SA System Administrator / Security", "Unrestricted", "Unrestricted on groups 7 and 8; No Access or not assigned on business data", "Flag the role as Admin. Keep business-data services out so support staff cannot browse customer data."],
], [1.4, 1.5, 2.2, 1.6], font_size=8.5)

doc.add_heading("3.3 Further roles", level=2)
bullets([
    ("Self-Service Requester.", "Holds Self-Service, Self-Service Catalog, Case (restricted to Myself), Note, Attachments and Knowledge Base. Used for the customer or internal requester portal; never combined with agent services."),
    ("Field Work Coordinator (optional).", "An agent-role variant with Service Order, Service Confirmation, Installed Bases, Functional Location, Registered Products and Document Flow at W, for a dispatch desk that manages field work in Service Cloud rather than in S/4HANA or Cityworks."),
    ("Technical API user.", "A technical role, not a business role: Inbound and Outbound Data Connector and the utilities services needed by SAP Cloud Integration. Created under Roles > Technical Roles and assigned to the CPI technical user."),
])

# 4 Catalogue (landscape)
ls = new_section(True)
add_footer(ls, "SAP Service Cloud V2 for Utilities - Business Services, Features and Role Capabilities v1.0")
doc.add_heading("4. Service catalogue by functional area", level=1)
p("Each row gives the service and its technical ID, the feature it enables, what a user can perform with it, the recommended access for each of the six roles, and the basis of the description. Role columns: " + ", ".join(f"{c} = {n}" for c, n, _ in ROLES) + ". Codes: A admin, W work, R read, – none, ? confirm.", size=9)

CAT_W = [1.7, 2.55, 2.55, 0.33, 0.33, 0.33, 0.33, 0.33, 0.33, 0.9]
for gi, (gname, intro, items) in enumerate(GROUPS, start=1):
    doc.add_heading(f"4.{gi} {gname.split('. ', 1)[1]}", level=2)
    p(intro, size=9)
    rows, fills = [], []
    for s in items:
        namecell = [(s["name"], True, 0, None), ("\n" + s["tid"], False, -1.5, "595959")]
        if s["apps"]:
            namecell.append(("\nApps: " + s["apps"], False, -1.5, "7F7F7F"))
        feat = s["feature"]
        perf = s["perform"] + ((" Note: " + s["note"]) if s["note"] else "")
        rows.append([namecell, feat, perf] + s["roles"] + [s["basis"]])
        fills.append([None, None, None] + [CODE_FILL.get(c, None) for c in s["roles"]] + [None])
    table(["Service / technical ID", "Feature and functionality", "What the user can perform"] + ROLE_CODES + ["Basis"],
          rows, CAT_W, font_size=7.5, header_size=8, zebra=False, align_cols=[3, 4, 5, 6, 7, 8], fills=fills)

# 5 Role profiles (portrait)
ps = new_section(False)
add_footer(ps, "SAP Service Cloud V2 for Utilities - Business Services, Features and Role Capabilities v1.0")
doc.add_heading("5. What each role can perform: day-in-the-life", level=1)
p("This section turns the catalogue around and reads it per role: the work the role does in one flow, the services that make each step possible, and the boundaries the role should respect.")

PROFILES = [
 ("AG", "Contact Centre Agent", [
    ("Identify", "Agent Desktop, CTI, Search, Individual Customers, Accounts, Contacts", "The call pops with the caller identified by phone number, or the agent searches by name, address, contract account ID or premise ID. The Customer Hub shows contract accounts with amount due and premises with active services."),
    ("Understand", "Contract Account, Premise, Point of Delivery, Business Alerts, Customer Insights Summary, Timeline", "The agent reads the account synopsis, external alerts (outage, credit, exception), balance, aging, service status and the recent cases and interactions before answering."),
    ("Resolve bill and meter questions", "Financials, Premise (Services tab), Knowledge Base, Templates", "Explain the bill with the open items and invoice PDF, compare 12 cycles of consumption or generate the consumption summary, enter or estimate a reading, take a one-time payment, and email the invoice with a template."),
    ("Start, stop or transfer service", "Move Process, Contract Account, Working Day Calendar", "Run guided move-in, move-out or transfer with dry-run validation, choose services and readings, reuse or create the contract account, calculate the deposit, set the mailing address and submit to S/4HANA."),
    ("Log and follow up", "Case, Service Category Catalog, Note, Tasks, Service Order, Email, Attachments", "Create the case with the right category, attach documents, raise a service order for field work from the premise, set a follow-up task and send the confirmation email."),
    ("Ask for exceptions", "Approvals, Business Documents, Form", "Request approval for a credit or deposit waiver; submit a structured form where the process needs one."),
 ], "Cannot: change case types, templates or catalogs; reverse invoices or post manual charges unless the page layout exposes them; see team analytics; create users or roles."),
 ("BC", "Billing & Collections Specialist", [
    ("Review the account", "Financial Customer Care, Contract Account, Financials, Collections", "Open the consolidated financial view, then the contract account: KPI cards for payment behaviour and collection analysis, dunning history, returns, write-offs and correspondence."),
    ("Correct the bill", "Financials, Premise (meter reading)", "Reverse an invoice fully or per billing document, correct the readings, rebill and simulate; defer open items; post manual credits or charges; release or reverse a security deposit."),
    ("Arrange payment", "Contract Account (Payment Arrangements), Collections, Bank Data", "Generate and save installment plans, promise to pay (withdraw, replace, reactivate, change status), budget billing and payment plans; maintain bank data and payment methods."),
    ("Control collections", "Collections, Contract Account (Locks), Premise (Disconnection Documents, AMI)", "Set dunning, payment, interest or correspondence locks and billing blocks for a period; review disconnection documents; trigger an AMI reconnect once payment is made."),
    ("Record and route", "Case, Note, Approvals, Tasks, Email", "Document the agreement on the case, approve or request approval above thresholds, send the plan confirmation."),
 ], "Cannot: configure utilities settings or code lists; maintain master data beyond the customer's contact details; administer users."),
 ("TL", "Team Lead / Supervisor", [
    ("Watch the queues", "Agent Inbox, Email Channel, Email Monitor, Global Calendar", "See what is waiting in the team's queues and mailboxes, find stuck emails and reassign work."),
    ("Coach and approve", "Case, Timeline, Transcript, Approvals, Tasks, Delegate", "Review cases of the team (Employees reporting to me), read transcripts, approve credits and waivers, reassign tasks and set delegates."),
    ("Measure", "Analytics, Analytics User Story, Machine Learning Topic Analyzer, Customer Insights", "Open dashboards on volumes, SLA and move throughput; see trending topics; use insights to spot risk."),
    ("Step in", "All agent and specialist services", "Handle an escalation end to end with the same tools as the agent."),
 ], "Cannot: change configuration or roles; the team-lead role is a thin layer on the agent role and should not carry admin apps."),
 ("DS", "Master Data & Back-Office Steward", [
    ("Keep partners clean", "Business Partners, Individual Customers, Accounts, Contacts, Address, Business Partner Relationship, Duplicate Check, ML Duplicate Check Result, Business Partner Merge", "Correct names and addresses, maintain relationships (landlord, authorised third party), review duplicate candidates and merge."),
    ("Keep the structure", "Employees, Organizational Units, Sales Territory, Products, Attribute Sets", "Maintain employees, org units and territories used by routing and restrictions; maintain attributes such as vulnerability flags."),
    ("Keep replication healthy", "External ID Mapping, Data Import and Export, Change History", "Check and fix S/4HANA ID mappings after failed replication; load and extract data in bulk; trace who changed what."),
 ], "Cannot: work cases or interactions; run utilities transactions; configure the application."),
 ("KU", "Key User / Business Administrator", [
    ("Shape the service process", "Case Management (caseAdmin), Case Type, Service Category Catalog, Service Level, Party Processing, Approvals, Autoflow", "Define case types, phases, categories, SLAs, parties, approval processes and automation rules for the business process designs."),
    ("Shape the screens", "Extensibility and Flexibility, Page Layouts, Language Adaptation, Code List Restrictions, Custom Code List, Where-Used, Mashups, External Link, Home Page", "Add fields, hide and show utilities tabs and cards, rename labels, restrict code values, embed S/4HANA screens, build the home page per role."),
    ("Shape utilities", "Utilities Admin Settings, Value Mapping, Customer Feature Toggle, Holiday and Working Day Calendar", "Import code lists from S/4HANA, set move-process defaults and terms, enable IBAN and other features, maintain calendars used by the move date picker."),
    ("Shape content and AI", "Knowledge Base Admin, Templates Admin, Library Admin, Output Management, Machine Learning Management, Generative AI Management, Customer Insights Admin", "Curate articles, templates and letters; switch on sentiment, translation, summaries, drafted replies and Utilities Insights."),
 ], "Cannot: create users, roles or identity settings; configure communication systems (shared with SA by agreement)."),
 ("SA", "System Administrator / Security", [
    ("Users and access", "User Settings, Roles, IAM Configuration, SAML IdP, Security Policies, Employees", "Create users, build and copy roles, set restrictions and app lists, connect single sign-on, set password policy."),
    ("Integration", "Data Connector, Inbound and Outbound Data Connector, Event Bridge, Custom Services, Open Resource Discovery", "Create the S/4HANA communication system and configurations used by the utilities iFlows, monitor messages and events, register custom services."),
    ("Compliance", "Audit Log, Read Access Logging, Data Depersonalization and Disclosure, Change Project, Configuration Package", "Investigate actions, monitor access to sensitive data, fulfil data subject requests, transport configuration between tenants."),
    ("Platform", "Shell, Tenant, Email MTA Configuration, Analytics SAC Setup, Tablet Admin, Built-In Support", "Set theme and content security policy (needed for PDF preview), outbound mail, analytics connection and SAP support."),
 ], "Should not hold: business data services (customers, cases, utilities objects) so support staff cannot browse customer data."),
]
for code, name, steps, cannot in PROFILES:
    doc.add_heading(f"5.{ROLE_CODES.index(code)+1} {code} - {name}", level=2)
    table(["Step", "Services used", "What the user does"], [[s[0], s[1], s[2]] for s in steps], [1.2, 2.0, 3.5], font_size=8.5)
    rich([("Boundaries. ", True), (cannot, False)], size=9)

# Appendix
doc.add_heading("Appendix A. Role-to-service matrix", level=1)
p("All 169 services in catalogue order with the recommended access per role. Shaded cells follow the legend in section 1.", size=9)
rows, fills = [], []
for gname, _, items in GROUPS:
    rows.append([[(gname, True, 0, ACCENT)], "", "", "", "", "", "", ""]); fills.append([GROUP_FILL] * 8)
    for s in items:
        rows.append([s["name"], s["tid"]] + s["roles"]); fills.append([None, None] + [CODE_FILL.get(c) for c in s["roles"]])
table(["Service", "Technical ID", *ROLE_CODES], rows, [1.75, 2.75, 0.37, 0.37, 0.37, 0.37, 0.37, 0.37], font_size=7.5, header_size=8, zebra=False, align_cols=[2, 3, 4, 5, 6, 7], fills=fills)

doc.add_heading("Appendix B. Utilities services and the S/4HANA calls behind them", level=1)
p("The utilities services do their work through SAP Cloud Integration flows that call SOAP services in SAP S/4HANA (service list April 2026). Knowing which calls sit behind a screen helps when deciding who may hold write access, because every call posts in S/4HANA under the CPI technical user.", size=9)
table(["Screen / action", "Business service", "S/4HANA service (isu_c4c_v2_*)", "Integration package"], [
    ["Premise, contract account and point of delivery replication", "Premise, Contract Account, Point of Delivery", "Replication outbound from S/4HANA (UtilitiesPremiseConnectionObject, ContractAccountBulk, UtilitiesPointOfDelivery)", "Master Data Integration"],
    ["Meter reading: get, create, edit, estimate, validate; consumption graph; device details", "Premise", "meter_read, consumption, device", "Premise Integration"],
    ["AMI ping, ping history, reconnect; disconnection document", "Premise, Collections", "ami_ping, ami, disconn_doc", "Premise Integration"],
    ["Active contracts, premise services, premise customers", "Premise", "contracts_get, premise_service, premise_bp", "Premise Integration"],
    ["External alerts on premise and contract account", "Business Alerts, Premise, Contract Account", "alerts (demo module ISU_C4C_V2_ALERTS_GET, SAP Note 3618340)", "Premise Integration"],
    ["Move-in, move-out, transfer: simulate, create, get, edit; rate category; object search; security deposit transfer", "Move Process", "move, move_in, move_out, rate_category, object_search, object_address_get, transfer_sec, bp_data", "Move Integration"],
    ["Security deposit calculation; bank master and customer bank details", "Contract Account, Move Process", "bp_security_dep, bank_master, bank_data", "Contract Account Integration"],
    ["Contract account overview, financial amounts, open items, invoices, payments", "Contract Account, Financials", "ca_overview, financial_amount, open_items, open_item_graph, invoices", "Financials"],
    ["Budget billing: get, simulate, create, edit, delete", "Contract Account", "budget_bill_plan", "Financials"],
    ["Promise to pay: propose, create, replace, withdraw, reactivate, status change, charges", "Contract Account, Collections", "promise_to_pay", "Financials"],
    ["Manual posting, one-time payment", "Financials", "manual_posting", "Financials"],
    ["Exceptions (BPEM): read and add notes", "Premise, Contract Account", "bpem", "Common"],
], [2.2, 1.5, 2.1, 1.0], font_size=8)

doc.add_heading("Appendix C. Open points to verify in the tenant", level=1)
bullets([
    ("Five services added from SAP's list.", "The dialog shows 169 but the screenshots captured 164. Case, Case Type, Change History, Change Project and Chat fill the alphabetical gap between Global Calendar and Code List Restrictions and are included here as 'SAP (not in screenshots)'. Confirm in the dialog."),
    ("53 descriptions are inferred.", "SAP's list covers 111 of the 164 captured services. Confirm the rest against the role's name and app list columns."),
    ("Role recommendations are a proposal.", "Access codes reflect a typical utilities contact centre and the NNWW business process designs; validate them in a role workshop and against the segregation-of-duties rules for payments and reversals."),
    ("Action-level control.", "Where a role should see but not act (for example agents on invoice reversal), plan the page layout or adaptation change, because the business service cannot distinguish actions."),
    ("App lists for utilities services.", "SAP publishes apps for Premise, Contract Account, Financials, Move Process and Utilities Admin Settings only. Read the others from the role."),
    ("Three custom services.", "ContractAccountService, CreatePremisesService and CreateTMDService were built in this tenant; their scope and backend calls need their author's confirmation before they go into any role."),
    ("Two SAP app entries look misprinted.", "The published app names for Audit Log and Data Connector Metric repeat apps of other services, so both are left blank here."),
    ("Hidden-by-default utilities tabs.", "Locks, Bank Data, Premises and Contracts, Service Orders, Disconnection Documents, Create Invoice, Reverse, Reconnect and AMI Ping History must be enabled through adaptation before any role can use them."),
])

doc.add_heading("Appendix D. Sources", level=1)
bullets([
    "Business Services in SAP Service Cloud V2 for Utilities.docx (this workspace): 164 services read from 19 screenshots of the Add Business Services (169) dialog.",
    "Security Guide for SAP Service Cloud Version 2, section 3.2 Roles and 3.2.5 List of Business Services (SecurityGuideNG-CSS_1.pdf, this workspace): service names, descriptions, UI app names, restriction rules, precedence.",
    "SAP Service Cloud Version 2, Add-On for Utilities, PUBLIC 2026-11-03 (Service Cloud V2 -Add on utilities.pdf, this workspace): contract account, premise, move processes, external alerts, utilities search, audit logs, agent desktop.",
    "SAP Utilities V2 Service List, April 2026 (xlsx, this workspace): integration packages, iFlows and S/4HANA services behind each utilities function.",
    "SAP Learning: Creating Business Roles; Creating Roles and Assigning Access Restrictions; Restricting Access to Service Objects (learning.sap.com).",
    "SAP Knowledge Base Articles 3413203 (restriction rule options), 3462575 (precedence across roles), 3391142 (default services), 3390125 (services in a new role), 3633298 (email channel restriction by org unit), 3593624 (premise and contract account fields on case create).",
    "SAP Sales Cloud and SAP Service Cloud Version 2 functional specifications (v6 2025): utilities add-on scope - Contract Account, Contract Account Search, Premise Management, Premise Search, Move Management.",
    "Acorel, 'SAP Service Cloud V2 Utilities Add-On: What It Really Enables for Utility Providers', 4 March 2026; Acorel, SAP Sales & Service Cloud Release Briefing, August 2026 (partner analysis).",
    "SAP Community, 'SAP Service Cloud V1-V2 Migration: What Changes When You Add the Utilities Add-On' (as cited in the source document; page not re-read for this version).",
])

doc.save(OUT)
print("saved", OUT, "services:", len(ALL))
