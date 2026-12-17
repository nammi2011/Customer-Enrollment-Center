# -*- coding: utf-8 -*-
"""Newport News Waterworks - SAP Service Cloud Version 2 Solution Design:
business processes, required developments, code reuse / retirement and end-to-end integration.

Inputs:  1-solution-design/NNWW_RICEFW_Disposition_Register_v1.0.xlsx
         SAP Utilities_V2_ServiceList_April_2026 (SAP-published service list)
         1-solution-design/figures_scv2/*.png  (tools/build_nnww_scv2_solution_design_figures.py)
Usage:   python build_nnww_scv2_solution_design.py
"""
import os, re, sys, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as A
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REGISTER = sorted(__import__("glob").glob(os.path.join(ROOT, "**", "NNWW_RICEFW_Disposition_Register_v1.0.xlsx"), recursive=True))[0]
SERVICE_LIST = r"C:\Users\jnamm\OneDrive\Documents\Service Cloud for Utilities\Service Cloud v2 Latest Material\SAP Utilities_V2_ServiceList_April_2026 (1).xlsx"
if not os.path.exists(SERVICE_LIST):  # file moved: fall back to the copy in the NNWW documents folder
    SERVICE_LIST = os.path.join(os.path.expanduser("~"), "OneDrive", "Documents", "NewPort NewWater works", "SAP Utilities_V2_ServiceList_April_2026 (1).xlsx")
FIG = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2")
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Solution_Design_Processes_Developments_Integration_v1.3.docx")
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"

GREEN_DARK = RGBColor(0x0F, 0x51, 0x32)
GREEN = RGBColor(0x1B, 0x8A, 0x4C)
BLACK = RGBColor(0, 0, 0)
HDR_FILL, ALT_FILL, FONT = "0F5132", "EEF6F0", "Segoe UI"

# ============================================================== source data
REG = {r[0]: r for r in list(openpyxl.load_workbook(REGISTER, data_only=True)["Register"].iter_rows(values_only=True))[1:] if r[0]}
FO_DOMAINS = ["CRM Interaction Center", "CRM middleware", "Move-in/out", "Correspondence", "Business partner / address",
              "Contract account", "SEW / payments", "SEW portal", "Collections – PromisePay", "Service orders", "Field work",
              "FI-CA approvals", "City Finance / MUNIS", "FI-CA cash desk", "Exceptions"]
FO = {k: r for k, r in REG.items() if r[7] in FO_DOMAINS or k == 113}

SL = [r for r in list(openpyxl.load_workbook(SERVICE_LIST, data_only=True)["Service List"].iter_rows(values_only=True))[1:] if r[1]]

# ============================================================== process catalogue
# (id, process, fulfilment, how it is delivered, development refs, legacy objects replaced)
# Fulfilment: STD = SCv2 Utilities add-on standard; CFG = SCv2 configuration; S4 = S/4HANA app launched from SCv2;
#             EXT = NNWW development; 3P = external system via Integration Suite
PROCESSES = [
    ("1", "Contact and Interaction Management", [
        ("1.1", "Inbound call handling – CTI screen-pop, IVR hand-off", "EXT", "Live activity center with third-party CTI widget (ctiService); IVR-authenticated account passed in Custom_1…4 fields", "SC-I01", "New (phone/IVR replacement)"),
        ("1.2", "Customer identification and verification", "STD", "Global search (accounts, contract accounts, premises); ISU object search (isu_c4c_v2_object_search); Customer Hub; verification questions in guided flow", "SC-X03", "#229"),
        ("1.3", "Interaction logging and customer timeline", "STD", "Interactions auto-logged from phone, e-mail and chat; unified timeline", "—", "#223, #224, #227, #228"),
        ("1.4", "E-mail and chat intake", "CFG", "Shared-mailbox e-mail channel, chat widget, queues and routing rules", "—", "New"),
        ("1.5", "Outbound contact and callbacks", "STD", "Activities, tasks, e-mail templates", "—", "—"),
        ("1.6", "Business alerts (collections, safety, critical-need, bankruptcy)", "EXT", "External alerts are reference-only: S/4 function module built from ISU_C4C_V2_ALERTS_GET (Note 3618340) + iFlow from SAP sample 'Get Alerts'; priority carried as alert attribute", "SC-E03", "#214, #221"),
        ("1.7", "Knowledge and agent assist", "CFG", "Knowledge base; Joule / generative AI on SAP AI Units (BoM); premise consumption summary ('Activate Utilities Insights')", "—", "—"),
    ]),
    ("2", "Case Management", [
        ("2.1", "Case capture and categorisation (NNWW case types)", "CFG", "Case types, categories, guided flows and autoflow for: billing inquiry, high bill, payment arrangement, move request, field service request, water quality, leak / high usage, meter issue, backflow / LCRR, complaint / compliment, third-party jurisdiction", "—", "New"),
        ("2.2", "Routing, SLA and escalation", "CFG", "Queues, SLA profiles, autoflow notifications, approvals", "—", "New"),
        ("2.3", "Back-office exceptions (BPEM)", "STD", "Exceptions tab shows S/4 BPEM cases and lets agents add notes (isu_c4c_v2_bpem); processing stays in S/4 Fiori 'Manage BPEM cases' via deep link", "SC-X02", "#323"),
        ("2.4", "Complaints, claims and compliments", "CFG", "Complaint case type with approval step; follow-up letter requested from the case", "SC-X01", "#315, #318"),
        ("2.5", "System-generated cases and interactions (instalment plan deactivated, AMI leak alert, bankruptcy, Cityworks repair)", "EXT", "S/4 events → Integration Suite → SCv2 case / interaction APIs", "SC-I04", "#211, #222"),
    ]),
    ("3", "Customer and Account Master Data", [
        ("3.1", "Create / change business partner and contacts", "STD", "Bidirectional BP replication (DRF 986_3); utilities data on accounts (ISU_C4C_V2_BP_UTIL_DATA, Note 3683175); NNWW extension fields", "SC-X03", "#238, #182, #199"),
        ("3.2", "Address maintenance and USPS validation", "EXT", "Standard address maintenance; USPS check in S/4HANA (G10 option A), optional DQM or HERE Maps; premise-address formatting in CL_ISU_C4C_V2_OBJECT_ADDRESS", "SC-I05", "#207, #176–#205"),
        ("3.3", "Contract account create / change, invoice delivery and correspondence options", "STD", "CA header: invoice delivery method, fixed address (editable); new CA inside move / transfer wizard; stand-alone CA create via CAA1 GUI mashup", "—", "#293, #294, #300"),
        ("3.4", "Bank data and payment methods (ACH direct debit)", "STD", "Bank Data tab (isu_c4c_v2_bank_data, isu_c4c_v2_ca_payment_data) – enable by adaptation", "—", "#296, #297"),
        ("3.5", "Locks and billing blocks", "STD", "Locks tab: CA and contract locks, billing blocks (isu_c4c_v2_locks, isu_c4c_v2_contracts_get)", "—", "#246, #295"),
        ("3.6", "Premise, services and device view", "STD", "Premise workspace: service status per division, customers, owner, device and AMI quick view", "—", "#208, #229"),
        ("3.7", "Consent and communication preferences", "CFG", "Consent and communication permissions in SCv2; paperless flag on contract account", "—", "—"),
    ]),
    ("4", "Move and Contract Management", [
        ("4.1", "Move-in (security deposit, rate category, new contract account)", "STD", "Guided move-in with dry-run (isu_c4c_v2_move, bp_security_dep, rate_category, ca_details); NNWW rules via request exit and S/4 BRFplus", "SC-E01, SC-E02, SC-X03", "#219, #213, #72"),
        ("4.2", "Move-out (final bill, final-account payment method and dunning)", "STD", "Guided move-out with reading estimate/validate; S/4 sets final-account attributes by determination", "SC-E01, SC-E02", "#220, #373, #75"),
        ("4.3", "Transfer of service", "STD", "Transfer wizard incl. security deposit transfer (isu_c4c_v2_transfer_sec)", "SC-E01", "#59"),
        ("4.4", "Move date change and move reversal", "STD", "Move-in / move-out date change and reversal from the Moving In & Out card; validations in S/4", "SC-E02", "#73, #74, #76, #77, #210"),
        ("4.5", "Sewer and solid-waste services in moves (Newport News, Hampton, HRSD)", "EXT", "Move wizard shows installations of division categories 01, 02, 03, 91 only – sewer / solid-waste handling to be confirmed with SAP", "SC-E04", "—"),
        ("4.6", "Owner / landlord allocation and vacancy", "S4", "Not in the add-on (owner only displayed on premise); S/4 owner allocation (EC70/EC71) via deep link", "SC-X02", "#78, #368, #370, #372, #374"),
        ("4.7", "Hydrant, bankruptcy and mass moves", "S4", "S/4 back office: mass move via standard move APIs from staging file; SCv2 case tracks the request", "SC-X02", "#217, #218, #367, #369"),
        ("4.8", "Rate category change", "STD", "ISU_C4C_V2_RATE_CATEGORY_CHG", "—", "—"),
    ]),
    ("5", "Metering, Usage and AMI", [
        ("5.1", "Customer meter reading entry", "STD", "isu_c4c_v2_meter_read: estimate, validate, save, override; standard reading reasons 02, 09, 10 only", "SC-E05", "—"),
        ("5.2", "Consumption and usage inquiry", "STD", "Billed consumption 12 cycles (isu_c4c_v2_consumption), downloadable; hourly AMI usage from Sentryx as read-only mashup", "SC-X02", "#225"),
        ("5.3", "AMI meter status (ping) and history", "STD", "isu_c4c_v2_ami_ping", "—", "AMI-BR3 status tools"),
        ("5.4", "Remote reconnect after payment", "STD", "AMI Remote Reconnect (isu_c4c_v2_ami) when disconnection document is 'carried out'; S/4 reconnection order → Sentryx valve open via standard AMI services", "—", "#7, #12 (Sentryx reconnect)"),
        ("5.5", "Leak / continuous-flow / tamper alert follow-up", "EXT", "Sentryx event → S/4 AMI event → BPEM → SCv2 case and customer notification", "SC-I04", "#13 (meter alerts)"),
        ("5.6", "Implausible reads, re-reads and meter tests", "S4", "S/4 BPEM / Fiori; implausible-read count visible on premise card", "SC-X02", "#209"),
    ]),
    ("6", "Billing Support", [
        ("6.1", "Bill explanation and invoice copy", "STD", "Recent invoices with PDF preview, bill amount, financial documents", "—", "#206"),
        ("6.2", "High-bill investigation", "CFG", "High-bill case type using consumption, AMI usage and follow-up letter", "SC-X01, SC-X02", "#315"),
        ("6.3", "Bill correction (reversal and rebill)", "STD", "Invoice full / adjustment reversal and rebill (feature 'Utilities - Invoice Reversal'); Create Invoice / Bill Now", "—", "#206"),
        ("6.4", "Budget billing", "STD", "isu_c4c_v2_budget_bill_plan: simulate, create, edit, delete", "—", "#56"),
        ("6.5", "Manual charges and credits with approval", "EXT", "Manual posting (isu_c4c_v2_manual_posting); approval in S/4 flexible workflow or SAP Build (process automation)", "SC-W01", "#70, #71, #216"),
    ]),
    ("7", "Payments, Credit and Collections", [
        ("7.1", "Payment and account-balance inquiry", "STD", "Open items (aging), payments, financial documents, KPI cards", "—", "#216"),
        ("7.2", "One-time payment taken by agent (card / ACH)", "EXT", "Make payment (isu_c4c_v2_otp_create) from bank IDs; card payments through SEW gateway hosted page – no card data in SCv2", "SC-F01", "#50"),
        ("7.3", "Promise to pay and instalment plans", "STD", "isu_c4c_v2_promise_to_pay, isu_c4c_v2_installment_plan", "—", "IVR arrangements"),
        ("7.4", "PromisePay payment-plan enrolment", "3P", "PromisePay vendor; S/4 locks and balances via Integration Suite; enrolment visible as lock / alert", "—", "#31–#34, #289–#292"),
        ("7.5", "Security deposits", "STD", "Deposit calculation at move-in; reverse, release, partial release", "—", "—"),
        ("7.6", "Dunning, disconnection and reconnection inquiry", "STD", "Dunning history and simulation; Disconnection Documents tab (view only)", "—", "—"),
        ("7.7", "Returns, write-offs and refunds", "STD", "Returns and write-off views; refunds from S/4 payment run to City Finance (MUNIS)", "—", "#15, #248"),
    ]),
    ("8", "Field Service and Service Requests", [
        ("8.1", "Service request → field order (leak check, meter test, pressure, turn-on / off on request)", "STD", "SCv2 service order created from the case / customer, replicated by SAP's service-order integration (API_SERVICE_ORDER_SRV) to an S/4 maintenance service order that generates the PM order; NNWW utilities extension maps premise, installation and device", "SC-I03", "#212, #390–#397"),
        ("8.2", "Field dispatch and completion (Clevest)", "3P", "PM order → Clevest via Integration Suite; completion on the PM order flows to the maintenance service order and back to the SCv2 service order", "—", "#35–#38"),
        ("8.3", "Water quality complaints", "CFG", "Water-quality case type → SCv2 service order (water-quality visit) → S/4 → Clevest", "SC-I03", "#36, #38"),
        ("8.4", "Backflow, cross-connection and LCRR inquiries", "CFG", "Case type; backflow data from S/4 EAM via deep link", "SC-X02", "Backflow letters"),
        ("8.5", "Order status updates to the customer", "STD", "Order status replicated from S/4 to the SCv2 service order (ServiceOrderNotification_Out); autoflow updates the case and e-mails the customer", "—", "—"),
    ]),
    ("9", "Correspondence and Self-Service", [
        ("9.1", "CSR letter request (13 letter types)", "EXT", "Correspondence history is standard (isu_c4c_v2_corresp_hist_get); requesting a letter is not – custom service to S/4 output management", "SC-X01", "#215, #304, #306–#315, #318, #319"),
        ("9.2", "SEW portal self-service (moves, budget billing, payments, bills)", "3P", "SEW → API Management → S/4 standard APIs; exceptions raise an SCv2 case", "SC-I06", "#56–#59, #380"),
        ("9.3", "IVR self-service (balance, last payment, arrangement, payment)", "EXT", "New IVR → API Management → S/4 APIs", "SC-I02", "#52"),
        ("9.4", "Paperless / e-bill enrolment", "STD", "Contract account invoice delivery method", "—", "#300"),
    ]),
    ("10", "Third-Party Jurisdictions and Public Works", [
        ("10.1", "Third-party cut-off and reconnect requests (HRSD, JCSA, York County)", "S4", "S/4 third-party disconnection documents; visible in Disconnection Documents tab; disputes as cases", "—", "#60–#67"),
        ("10.2", "New service and construction intake (Cityworks)", "CFG", "Intake case → SCv2 service order (new connection, chargeable) → S/4 maintenance service order / PM order → Cityworks", "SC-I03", "#17–#30"),
        ("10.3", "Main break / service interruption reports", "CFG", "Case type; Cityworks work order; mass-interaction handling", "SC-I03", "—"),
    ]),
    ("11", "Supervision and Analytics", [
        ("11.1", "Contact-centre KPIs and case analytics", "STD", "SCv2 embedded analytics and dashboards", "SC-R01", "—"),
        ("11.2", "Move and portal statistics", "S4", "S/4 CDS / embedded analytics", "SC-R01", "#378, #379, #383"),
    ]),
]

# ============================================================== developments
# (id, RICEFW type, title, scope, technology, complexity, legacy logic reused)
DEVS = [
    ("SC-E01", "E", "Move service-order determination", "BRFplus application Z_CS_MOVE_SO_DET called from the S/4 move-in / move-out / transfer processing used by the SCv2 move services: turn-on, turn-off, install-meter, hydrant and owner rules; AMI meters get a connection-status change instead of a field order", "S/4 BRFplus + released enhancement point", "High", "#213, #217–#220 (CRM SO creation), #72, #75"),
    ("SC-E02", "E", "Move validations and final-account rules", "Validations for move-in / move-out / date change / reversal (open orders, bankruptcy, deposit, final-account payment method and dunning procedure) surfaced in the SCv2 dry-run", "S/4 BRFplus; SCv2 request exit", "Medium", "Workflows #72–#77, #373"),
    ("SC-E03", "E/I", "Business alerts with priority", "S/4 alert function module (from SAP demo ISU_C4C_V2_ALERTS_GET) returning NNWW alerts with priority; iFlow from SAP 'Get Alerts' sample", "ABAP (released APIs) + Cloud Integration", "Medium", "#214, #221"),
    ("SC-E04", "E", "Sewer / solid-waste divisions in moves", "Contingent on SAP confirmation: make sewer and solid-waste installations visible and selectable in the move wizard, or add them in S/4 by determination", "SCv2 request/response exit or S/4 determination", "Medium", "—"),
    ("SC-E05", "E", "Additional meter-reading reasons", "Extend the reading-reason code list beyond 02 / 09 / 10 for customer and CSR reads", "S/4 enhancement + code-list mapping", "Low", "—"),
    ("SC-I01", "I", "CTI / contact-centre integration", "Embed the new contact-centre softphone as SCv2 live-activity widget; screen-pop on ANI; pass IVR-authenticated account and intent; call recording link on interaction", "SCv2 CTI widget framework + vendor adapter", "Medium", "—"),
    ("SC-I02", "I", "IVR self-service APIs", "Balance, last payment, bill due date, promise to pay / instalment, payment posting for the new IVR", "API Management + Cloud Integration on S/4 APIs", "High", "#52 (SEW IVR)"),
    ("SC-I03", "I", "Service order – utilities extension", "SCv2 service orders replicated with SAP's service-order integration to S/4 maintenance service orders (MSO1 / MSI1) that generate PM orders; NNWW extensibility and utilities application-extension iFlows map premise, installation, device and connection object; S/4HANA Service configured per SAP's Maintenance Service for Utilities", "SAP service-order iFlows + extension iFlows; S/4HANA Service configuration", "Medium", "#212, #390–#397 logic"),
    ("SC-I04", "I", "S/4 events → SCv2 cases and interactions", "BPEM escalation, AMI leak alert, instalment-plan deactivation, portal move exception and Cityworks repair events create or update SCv2 cases / interactions (service-order status comes back through the standard integration)", "S/4 outbound (SOAP / bgRFC) + Cloud Integration → SCv2 APIs", "Medium", "#211, #222–#224"),
    ("SC-I05", "I", "USPS address validation", "Address validation on BP / CA address change and new premise; replaces monthly USPS table loads where the workshop agrees", "A: S/4HANA postal data · B: SAP standard integration with DQM · C: HERE Maps", "Medium", "#176–#205 (Review)"),
    ("SC-I06", "I", "SEW portal APIs", "Portal move-in / move-out / transfer and budget billing on S/4 standard APIs; exceptions raise an SCv2 case", "API Management + Cloud Integration", "High", "#56–#59, #380"),
    ("SC-X01", "X", "Letter request service", "Entity-based custom service in SCv2 ('Request letter') calling S/4 correspondence / output management for the 13 CSR letters; letter logged on timeline", "SCv2 custom service + Cloud Integration + S/4 output", "Medium", "#215, #304, #306–#315, #318, #319"),
    ("SC-X02", "X", "Customer Hub mashups and deep links", "Deep links to S/4 Fiori (owner allocation, BPEM processing, implausible reads, device / hydrant, backflow, service orders) and read-only Sentryx hourly-usage mashup", "SCv2 mashups (URL / HTML)", "Low", "#206, #208, #209, #212, #216, #225, #229"),
    ("SC-X03", "X", "NNWW extension fields and mappings", "Extension fields (bankruptcy status, jurisdiction / sewer provider, hydrant flag, backflow, LCRR, critical-need, language) with iFlow custom exits and S/4 proxy extension", "SCv2 extension fields + Cloud Integration exits", "Medium", "Z fields on contract account"),
    ("SC-W01", "W", "Charge / credit / refund approval", "Approval of manual postings and refunds initiated from SCv2", "S/4 flexible workflow (or SAP Build process automation)", "Medium", "#70, #71"),
    ("SC-F01", "F", "Agent card-payment page", "Hosted SEW payment page opened from SCv2 so card data never enters SCv2 (PCI); payment posted to S/4 via SEW payment interface", "SCv2 mashup + SEW gateway", "Medium", "#50"),
    ("SC-R01", "R", "Front-office analytics", "SCv2 contact-centre dashboards; S/4 CDS views for move and portal statistics", "SCv2 analytics + S/4 CDS", "Low", "#214, #378, #379, #383"),
    ("SC-C01", "C", "Interaction history migration", "Extract 24 months of CRM interaction records and notes; load as SCv2 interactions / timeline; older history archived read-only", "Extract + SCv2 data workbench / APIs", "Medium", "#226 (archive mapping)"),
    ("SC-C02", "C", "Initial load and data cleansing", "Initial load of contract accounts, technical objects and BPs using the standard replication reports; cleansing of BP address usage, locks and technical master data", "Standard reports (ISU_C4C_V2_TECH_OBJECTS_REPL, DRF)", "Medium", "#243, #244, #246 (sync logic reused as checks)"),
]

# ---- alignment of 11 Dec 2026: D1–D9, G10–G12 are the development master list (nnww_scv2_alignment)
DEVS_SC = DEVS
DEVS = DEVS_SC if A.legacy() else A.sd_tuples(DEVS_SC)
PROCESSES = PROCESSES if A.legacy() else [(gid, gname, [tuple(A.dev_ids(v) if i == 4 else A.realign(v) for i, v in enumerate(p)) for p in plist])
             for gid, gname, plist in PROCESSES]
# process-level corrections from the v2.0 disposition and Configuration Guide v1.4 (id -> {field index: value})
PROC_FIX = {
    "3.2": {3: "Standard address maintenance on the account; S/4HANA checks the address against USPS postal reference data in the regional structure (G10 option A). Optional check while the agent works: SAP Data Quality Management (option B, needs a licence) or HERE Maps (option C)"},
    "4.5": {4: "Contingent (G13 if SAP confirms a build)"},
    "5.5": {2: "S4", 3: "AMI alarms are handled in S/4HANA / Sentryx back office (AMI / MDM integration outside the SvC scope); the agent sees the resulting BPEM case on the Exceptions tab and opens a ZMTR case if the customer must be contacted", 4: "—"},
    "6.5": {3: "Manual posting (isu_c4c_v2_manual_posting) from a ZADJ case; approval by amount bands in the SvC case approval step (Configuration Guide 5.0.0D, 5.0.0QA) and FI-CA dual control; a Build Process Automation flow (D9) only if still wanted"},
    "9.3": {2: "3P", 3: "New Zoom IVR → S/4HANA APIs (outside SvC); exceptions reach SvC as ZBPM cases via D4", 4: "—"},
}
PROCESSES = PROCESSES if A.legacy() else [(gid, gname, [tuple(PROC_FIX.get(p[0], {}).get(i, v) for i, v in enumerate(p)) for p in plist]) for gid, gname, plist in PROCESSES]

# ============================================================== helpers
doc = Document()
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


def shade(cell, fill):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(shd)


def rule(p, color="1B8A4C", size=8):
    bdr = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), str(size)); b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
    bdr.append(b); p._p.get_or_add_pPr().append(bdr)


def body(text, bold_lead=None, raw=False):
    text = text if raw else A.realign(text)
    p = doc.add_paragraph()
    if bold_lead:
        p.add_run(bold_lead + " ").bold = True
    p.add_run(text)
    return p


def bullet(text, bold_lead=None):
    text = A.realign(text)
    p = doc.add_paragraph(style="List Bullet")
    if bold_lead:
        p.add_run(bold_lead + " ").bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(3)
    return p


def table(headers, rows, widths, size=8, bold_col=None, bold_vals=("Critical", "High"), raw=False):
    if not raw:
        rows = [[A.realign(v) for v in row] for row in rows]
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; shade(c, HDR_FILL)
        r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(size); r.font.color.rgb = RGBColor(255, 255, 255)
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); t.rows[0]._tr.get_or_add_trPr().append(th)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            r = cells[i].paragraphs[0].add_run("" if v is None else str(v)); r.font.size = Pt(size)
            if bold_col is not None and i == bold_col and str(v).startswith(bold_vals):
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


def figure(path, caption, width=7.0):
    doc.add_picture(path, width=Inches(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph(); r = p.add_run(caption); r.italic = True; r.font.size = Pt(8.5)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


PB = [False]


def page_break():
    PB[0] = True


_add_heading = doc.add_heading


def _heading(text, level=1):
    h = _add_heading(A.realign(text), level)
    if PB[0]:
        h.paragraph_format.page_break_before = True
        PB[0] = False
    return h


doc.add_heading = _heading

# header / footer
hp = sec.header.paragraphs[0]
hp.text = "Newport News Waterworks  |  SAP Service Cloud V2 Solution Design"
hp.runs[0].font.size = Pt(8); rule(hp, size=6)
fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = fp.add_run("v1.3  |  15 December 2026  |  Page "); fr.font.size = Pt(8)
for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
    run = fp.add_run(); run.font.size = Pt(8)
    if tag:
        e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tag)
    else:
        e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
    run._r.append(e)

# ============================================================== derived numbers
all_l3 = [p for _, _, ps in PROCESSES for p in ps]
ful = collections.Counter(p[2] for p in all_l3)
disp = collections.Counter(r[8] for r in FO.values())
n_fo = len(FO)
n_ret = disp["Retire"]
n_std = disp["Replace – S/4 standard"] + disp["Replace – CDS / Fiori analytics"]
n_rep = disp["Re-platform – Integration Suite / SCv2"]
n_rev = disp["Review in fit-to-standard"]
pct = lambda n: f"{round(100 * n / n_fo)}%"
iface = [r for r in REG.values() if str(r[1]).startswith("I")]
sl_rows = len(SL)
cc = collections.Counter((r[6] or "").split(" - ")[-1].replace("Integrate Service Cloud Utilities Master Data with SAP S/4HANA", "Master data").replace("Integrate ", "").strip() for r in SL)
svc = sorted({(r[5] or "").replace("su_c4c_v2_contracts_get", "isu_c4c_v2_contracts_get").replace("iisu", "isu") for r in SL if r[5] and str(r[5]).lower().startswith(("isu_c4c", "su_c4c"))})

# legacy object -> process / development (parsed from the catalogue)
def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return out
LEG_MAP = collections.defaultdict(set)
for p in all_l3:
    for n in nums(p[5]):
        LEG_MAP[n].add(p[0])
for d in DEVS:
    for n in nums(d[6]):
        LEG_MAP[n].add(d[0])

n_dev_leg = len({n for d in DEVS for n in nums(d[6])})
# ============================================================== title
if os.path.exists(LOGO):
    doc.add_picture(LOGO, width=Inches(2.2))
t = doc.add_paragraph()
r = t.add_run("SAP Service Cloud Version 2 – Solution Design")
r.bold = True; r.font.size = Pt(20); r.font.color.rgb = GREEN_DARK
t2 = doc.add_paragraph()
r = t2.add_run("Business processes, required developments, code reuse and retirement, and end-to-end integration with SAP S/4HANA Utilities and NNWW systems")
r.font.size = Pt(12); r.font.color.rgb = GREEN
s = doc.add_paragraph(); s.add_run("Newport News Waterworks – CRM 7.0 replacement within the ECC IS-U to S/4HANA transformation (RFP #26-2778-1108)").font.size = Pt(10.5)
rule(s)
table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Solution Design – Processes, Developments, Integration"],
    ["Version / date", "v1.3 – 15 December 2026 – draft for fit-to-standard workshops"],
    ["Change in v1.3", "Figures of the CRM Developments Inventory and Disposition v2.2: 101 CRM-dependent objects, 69 (68 %) need no code (§6.3). The list of builds D1–D9 and G10–G12 does not change."],
    ["Change in v1.2", A.ALIGN_NOTE + " Development IDs SC-C01…SC-X04 are replaced by D1–D9 and G10–G12 (reconciliation in §6.0); process development references and step texts realigned; G12 added for the S/4 logic of the external alert catalogue (Configuration Guide 5.0.0JA)."],
    ["Change in v1.1", "Service orders: customer-requested field work is created as an SCv2 service order and replicated to an S/4HANA maintenance service order that generates the PM order executed in Clevest (SAP Maintenance Service for Utilities). SC-I03 re-scoped to the utilities extension of SAP's service-order integration (Medium); SC-I04 no longer carries order status. Aligned with NNWW SCv2 Functional Scope by Model v1.1"],
    ["Purpose", "Define the Service Cloud Version 2 business process scope for NNWW, the developments needed to meet the RFP, how much existing code is reused or retired, and the complete integration of Service Cloud V2 with S/4HANA Utilities and every connected NNWW system"],
    ["NNWW sources", "RFP Consulting Services – SAP System Integration (Addendum #3); Attachment A Current System Landscape and Projected Future Landscape; SAP Bill of Materials (30 Dec 2025, superseded by the latest extract, term 31 Mar 2026 – 31 Mar 2027); City IT Standards; SAP Readiness Check (PU1, 25 Jul 2025); NNWW RICEFW Disposition Register v1.0"],
    ["SAP sources", "SAP Service Cloud Version 2, Add-On for Utilities (Jan 2026); SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA (Jan 2026); SAP Utilities V2 Service List (April 2026); Solution Guide for SAP Service Cloud Version 2; SAP Service Cloud V2 integration with SAP S/4HANA (Sep 2026); SAP Service Cloud V2 integration with SAP Field Service Management; SAP S/4HANA Maintenance Service for Utilities cookbook (S/4HANA 2023 reference edition, applied to the S/4HANA 2025 target)"],
    ["Companion documents", "NNWW Solution Document – SCv2 CRM Replacement and Standard AMI v1.0; NNWW CRM Developments – SCv2 Criticality Assessment v1.0; NNWW Sentryx–SAP E2E Integration Design v1.4; NNWW SCv2 Functional Scope by Model v1.1; NNWW SCv2 Case Management and Extensibility Design v1.1"],
], [1.5, 5.5], size=8.5)

# ============================================================== 1 executive summary
doc.add_heading("1. Executive Summary", 1)
body("NNWW will replace SAP CRM 7.0 Interaction Center with SAP Service Cloud Version 2 (SCv2) and its Utilities add-on, licensed for 50 users in the SAP Bill of Materials, connected to S/4HANA Utilities through SAP Integration Suite (consumed from the SAP BTP Enterprise Agreement cloud credits on the latest Bill of Materials). The RFP itself does not name Service Cloud; the requirement comes from Attachment A (CRM 7.0 Interaction Center, IVR replacement, SEW portal) and the Bill of Materials, and from the RFP's clean-core, fit-to-standard and API-integration principles (§1.1, §2.2.2, §2.2.3).")
body("The design fits NNWW's front office to SAP-delivered SCv2 capability wherever it exists, keeps all utilities data mastered in S/4HANA, and builds only what the standard does not cover.")
table(["Question", "Answer"], [
    ["Service Cloud V2 business processes", f"{len(PROCESSES)} process areas and {len(all_l3)} level-3 processes for a water utility. {ful['STD']} are delivered by the SCv2 Utilities add-on standard, {ful['CFG']} by SCv2 configuration, {ful['S4']} stay in S/4HANA and are launched from SCv2, {ful['EXT']} need an NNWW development, and {ful['3P']} are fulfilled by an external system through Integration Suite"],
    ["Required developments", f"{len(DEVS)} builds (D1–D9, G10–G12): {sum(1 for d in A.DEVS.values() if d[2].startswith('Required'))} required, {sum(1 for d in A.DEVS.values() if not d[2].startswith('Required'))} optional or conditional; {sum(1 for d in A.DEVS.values() if 'S/4HANA' in d[1].split(' ')[0])} on the S/4HANA side; {sum(d[5] == 'High' for d in DEVS)} rated High complexity"],
    ["Existing code – reuse vs retire", f"{n_fo} front-office custom objects in scope. CRM code reused: none – SCv2 is SaaS, so all 42 CRM 7.0 objects retire. Of the {n_fo}: {n_ret} retire ({pct(n_ret)}), {n_std} are replaced by SAP standard ({pct(n_std)}), {n_rep} are re-platformed on Integration Suite with their business logic reused ({pct(n_rep)}), and {n_rev} need a fit-to-standard decision ({pct(n_rev)}) – at most 9 ECC move workflows are candidates to carry over as-is"],
    ["Integration – SCv2 ↔ S/4HANA", f"SAP-delivered: 3 Cloud Integration packages, 4 replication flows plus bidirectional BP replication, and {sl_rows - 4} synchronous service operations over {len(svc)} S/4 SOAP services (isu_c4c_v2_*). NNWW adds about 12 custom iFlows (alerts, letters, service orders, events, exits)"],
    ["Integration – other systems", f"All {len(iface)} legacy interfaces with 16 external systems move from PI 7.5, SFTP and point-to-point RFC to Integration Suite. SCv2 itself connects directly only to the new contact-centre platform (CTI widget), identity (IAS / Entra ID) and read-only mashups; every other system is reached through S/4HANA"],
], [1.9, 5.1], size=8.5)
body("Six points need an SAP or NNWW decision before build: sewer and solid-waste visibility in the move wizard (SCv2 shows division categories 01, 02, 03 and 91 only); the absence of principal propagation in the utilities integration (S/4 changes post under a technical user, audited in ISU_C4C_V2_AUDIT); card payments without card data in SCv2 (PCI); S/4HANA Service (maintenance service order) licence and configuration for SCv2 service orders; and the size of the 50-user SCv2 licence against the contact-centre and back-office user population; and address entry – premise-first creation and address validation at go-live, type-ahead from the City's GIS address locator later (risk 13).", bold_lead="Decisions needed.")

# ============================================================== 2 requirements
doc.add_heading("2. Client Requirements and How the Design Meets Them", 1)
doc.add_heading("2.1 Current state", 2)
for lead, txt in [
    ("Landscape:", "SAP ERP 6.0 EHP7 SP10 (IS-U/CCS, FI-CA, EDM, PM/CS, MM), SAP CRM 7.0 EHP7 SP10 Interaction Center, BW 7.4, PI 7.5, Solution Manager 7.2 on MS SQL Server (Attachment A §1.1)."),
    ("Volumes (RFP §1.2):", "114,852 account-inquiry calls a year (9,571 a month); 1.17 million bills and 156,987 correspondence documents printed via Datamatx; 130,501 invoices a month; 35,031 backflow letters and 24,230 LCRR communications; sewer and solid-waste billing for Newport News and Hampton (about 100,000 accounts); meter readings for HRSD and James City County; cut-off services for HRSD, James City County and York County."),
    ("Channels:", "Phone with an IVR being replaced (Attachment A §1.5); SEW portal with about 111,000 registered customers; SEW IVR and payment gateway; walk-in counter."),
    ("AMI:", "Mueller Sentryx, 133,500 meters with 24 hourly reads a day and more than 120,000 remote disconnect valves."),
    ("Custom code:", "3,782 custom objects and 491 modifications (Readiness Check); 506 RICEFW objects in Attachment A, 42 of them CRM-specific."),
]:
    bullet(txt, lead)
doc.add_heading("2.2 Requirements traceability", 2)
table(["Source", "Requirement", "How the SCv2 design meets it"], [
    ["RFP §1.1", "Migrate using a clean-core assessment; minimise customisation; use S/4 standard", "SAP-delivered SCv2 Utilities add-on and integration packages used unchanged; NNWW logic only in released exits, BRFplus and Integration Suite (§6)"],
    ["RFP §2.2.2", "Custom Code Rationalisation Plan with a disposition for every object; fit-gap workshops; clean-core monitoring", "Every front-office object dispositioned and mapped to an SCv2 process or development (§7, Appendix C)"],
    ["RFP §2.2.3", "Continuity of all customer service, billing and collections processes", f"{len(all_l3)}-process SCv2 catalogue covers every CRM IC function in use today (§5); blue-green parallel run before cutover (§10)"],
    ["RFP §2.2.3", "Work with SEW on the customer portal; API-based integration to external portals", "SEW flows rebuilt as APIs on S/4 standard move, budget-billing and payment services (SC-I06, §8.5)"],
    ["RFP §2.2.3", "Review all API calls, custom integrations and file transfers; integrate GIS, payment processors, MDM, finance", f"All {len(iface)} interfaces re-platformed or replaced by standard (§8.5, Appendix B)"],
    ["RFP §2.2.7", "Least privilege, SoD, security review of all integrations, encryption of customer data", "IAS federated to City identity, role-based SCv2 access, X.509 integration, audit log, no card data in SCv2 (§9)"],
    ["RFP §2.2.8", "24/7 monitoring and alerting for failed integrations and API calls", "Cloud Integration monitoring and alerting; SCv2 integration monitor; S/4 AIF where used (§8.7)"],
    ["Attachment A §1.5", "New interface between the new phone system / IVR and SAP", "CTI widget in SCv2 (SC-I01) and IVR self-service APIs on S/4 (SC-I02)"],
    ["Attachment A §1.5", "Improve PromisePay so both balances show on the bill", "PromisePay interface re-platformed; plan balance passed to S/4 for bill print (§8.5)"],
    ["Attachment A §2", "Prioritise standardisation over replicating ECC customisations; BTP for extensions; include IVR", "Standard-first fulfilment: only " + str(ful['EXT']) + " of " + str(len(all_l3)) + " processes need development"],
    ["Bill of Materials (latest, term 31 Mar 2026 – 31 Mar 2027)", "SCv2 + Utilities add-on (50 users each; a second 'SAP Service Cloud' line of 50 to be clarified); SAP BTP Enterprise Agreement (Integration Suite consumed from cloud credits – no named tenant or message subscription); SAP Build (458 base, 136 premium, 11 developer users, runtime 6,650) replacing Build Work Zone and Build Process Automation; AI Units 50; WalkMe for SAP CX (100); Analytics Cloud (25)", "Design uses only licensed products; Integration Suite capacity depends on the BTP credit value; custom UIs stay SCv2 custom services and mashups (whether SAP Build developer users cover SAP Build Apps is to be confirmed)"],
], [1.1, 2.6, 3.3], size=7.8)

# ============================================================== 3 architecture
doc.add_heading("3. Target Solution Architecture", 1)
figure(os.path.join(FIG, "fig1_landscape.png"), "Figure 1 – NNWW target landscape", 7.0)
doc.add_heading("3.1 Component roles and system of record", 2)
table(["Component", "Role", "System of record for"], [
    ["SAP Service Cloud V2 + Utilities add-on", "Agent desktop for contact centre and customer-facing back office; Customer Hub; cases; channels", "Interactions, cases, activities, knowledge, routing, SLA, consent"],
    ["SAP S/4HANA Utilities (Cloud PE)", "Utilities core: customer, contract, device, billing, FI-CA, collections, AMI framework, service orders", "BP, contract account, premise, contracts, devices, reads, bills, payments, dunning, disconnections, orders"],
    ["SAP Integration Suite", "Single integration hub: Cloud Integration, API Management, Cloud Connector", "None (no data at rest beyond monitoring)"],
    ["SAP Build Work Zone (SAP Build users) + IAS", "Single sign-on launchpad for SCv2 and S/4 Fiori apps; identity federated to City directory", "User identity (City directory)"],
    ["Contact-centre platform (to be selected)", "Telephony, ACD, IVR, recording; softphone inside SCv2", "Call records and recordings"],
    ["Mueller Sentryx", "AMI head-end and hourly interval data", "Interval reads, device events, valve status"],
    ["SEW", "Customer portal, IVR payments, card gateway", "Portal registrations; card tokens"],
    ["Clevest / Cityworks / GIS / AME", "Field mobility, CMMS, network GIS, fleet", "Field work execution, assets, network model"],
], [1.8, 3.0, 2.2], size=7.8)
doc.add_heading("3.2 Design principles", 2)
for lead, txt in [
    ("Standard first.", "Use the SCv2 Utilities add-on screens, services and integration packages as delivered; adapt by configuration and adaptation (hidden tabs such as Locks, Bank Data, Disconnection Documents, Create Invoice are switched on)."),
    ("Replicate identity, federate the rest.", "Only BP, contract account, premise / connection object and point of delivery are stored in SCv2; all other utilities data is read live from S/4."),
    ("One system of record per object.", "S/4 owns utilities data; SCv2 owns interactions and cases. No reconciliation tooling like today's ECC↔CRM sync programs."),
    ("Business logic in S/4, not in the UI.", "Move rules, service-order determination, deposits and approvals run in S/4 (BRFplus, flexible workflow) so SCv2, the SEW portal and the IVR all get the same result."),
    ("One integration hub.", "Every flow runs through Integration Suite; SAP packages are copied and configured, never edited; NNWW logic sits in custom exits and local iFlows."),
]:
    bullet(txt, lead)

# ============================================================== 4 standard capability
doc.add_heading("4. What SCv2 Utilities Delivers as Standard", 1)
body("The SAP add-on guide scopes the add-on to electricity, gas and water, including wastewater providers. The capability below is available without development; items marked 'hidden' are switched on by adaptation.")
table(["Area", "Standard capability (SAP add-on guide, Jan 2026)", "Limitations stated by SAP"], [
    ["Customer Hub", "Search by contract account or premise; quick views; launch move-in, move-out, make payment", "Premise details added manually by agent in some flows"],
    ["Contract account", "Header (alerts, amount due, credit worthiness, deposit, invoice delivery), open items, budget billing, disconnection documents (hidden), payment / instalment plans, promise to pay, dunning, invoices with PDF, cases, contracts, correspondence history", "Stand-alone CA creation only via CAA1 GUI mashup"],
    ["Financials", "Financial documents with KPI cards; create invoice / bill now (hidden); manual postings; open-item deferral and reversal; invoice reversal and rebill; payments; security deposit actions; collections", "Last 365 days; invoice reversal needs feature activation"],
    ["Locks and bank data", "CA / contract locks and billing blocks (hidden); bank details and payment methods (hidden)", "Nine lock-reason code lists must be imported"],
    ["Payment arrangements", "Instalment plan, promise to pay, budget billing plan, payment plan by division", "Payment plan supports budget-billing-plan type only"],
    ["Premise", "Service status per division, customers, owner, moving in/out with reversal, billed consumption (12 cycles), GenAI summary, meter reading entry, AMI ping and remote reconnect, disconnection documents (view)", "Reading reasons 02, 09, 10 only; AMI readings cannot be created or edited; remote disconnect not offered"],
    ["Moves", "Guided move-in, move-out, transfer with dry-run validation, deposit, CA creation, date change", "Services shown only for division categories 01, 02, 03, 91; many CAs on one account may time out"],
    ["Exceptions and alerts", "BPEM cases viewed with notes; external alerts (reference implementation)", "No BPEM create / close from SCv2; alerts need customer FM and iFlow"],
    ["Audit", "Change log in ISU_C4C_V2_AUDIT (view ISU_C4C_V2_ADT_V)", "No principal propagation – S/4 changes post under the integration user"],
], [1.2, 3.8, 2.0], size=7.6)

# ============================================================== 5 process catalogue
page_break()
doc.add_heading("5. Service Cloud V2 Business Process Catalogue for NNWW", 1)
body("The catalogue is built from NNWW's RFP, Attachment A processes and custom objects, and SAP's SCv2 Utilities standard. It is the scope baseline for the fit-to-standard workshops.")
table(["Code", "Fulfilment", "Meaning", "Processes"], [
    ["STD", "SCv2 Utilities standard", "Delivered by the add-on; configure and test", ful["STD"]],
    ["CFG", "SCv2 configuration", "Case types, guided flows, routing, autoflow – no code", ful["CFG"]],
    ["S4", "S/4HANA, launched from SCv2", "Process stays in S/4 Fiori / back office; SCv2 shows status and deep-links", ful["S4"]],
    ["EXT", "NNWW development", "Needs one of the developments in §6", ful["EXT"]],
    ["3P", "External system", "Fulfilled by SEW, PromisePay, Clevest etc. through Integration Suite", ful["3P"]],
    ["", "Total", "", len(all_l3)],
], [0.6, 1.8, 3.8, 0.8], size=8.5)
for pid, pname, plist in PROCESSES:
    doc.add_heading(f"5.{pid} {pname}", 2)
    table(["ID", "Process", "Fulfil.", "How it is delivered", "Dev.", "Legacy objects replaced"],
          [[p[0], p[1], p[2], p[3], p[4], p[5]] for p in plist],
          [0.4, 1.55, 0.5, 2.75, 0.75, 1.05], size=7.3, bold_col=2, bold_vals=("EXT",))

# ============================================================== 6 developments
page_break()
doc.add_heading("6. Required Developments", 1)
body("These are the only builds the SCv2 scope needs. Everything else is SAP standard or configuration. IDs are referenced from the process catalogue. The list is the master development list of the CRM Developments Inventory and Disposition v2.2 (D1–D9, G10–G12); G12 is the S/4 logic of the external alert catalogue (Configuration Guide 5.0.0JA).")
doc.add_heading("6.0 Reconciliation of earlier development IDs", 2)
table(["Earlier ID", "Now", "Note"], [[k, v[0], v[1]] for k, v in A.SC_TO_DG.items()], [0.8, 1.1, 5.1], size=7.3, raw=True)
table(["ID", "Status", "Effort (days)", "SOW position"], [[k, v[2], v[3], v[4]] for k, v in A.DEVS.items()], [0.5, 2.0, 0.9, 3.6], size=7.2)
table(["ID", "Type", "Development", "Scope", "Technology", "Cmplx", "Legacy logic reused"],
      [list(d) for d in DEVS], [0.55, 0.4, 1.0, 2.25, 1.15, 0.65, 1.0], size=7.1, bold_col=5, bold_vals=("High",))
cnt = collections.Counter(d[5] for d in DEVS)
body(f"Complexity: {cnt['High']} High, {cnt['Medium']} Medium, {cnt['Low']} Low. Type key: E enhancement, I interface, X extension / UI, W workflow, F form / page, R report, C conversion.")
doc.add_heading("6.1 Configuration items (no code)", 2)
for txt in [
    "Communication system and the seven communication configurations (Premise, Move, Common, Financials, Collections, Contract Account, Master Data) plus Customer Insights with Alerts.",
    "Code-list import (report ISU_C4C_V2_CODE_LIST_MAPPING) including lock reasons, disconnection process variants and statuses.",
    "Move settings: date threshold, address type, default services, deposit, alerts, terms and conditions text.",
    "Feature Activation Hub: 'Utilities - Invoice Reversal', 'Utilities - Force Out Visibility', 'Activate Utilities Insights'.",
    "Adaptation to show Locks, Bank Data, Disconnection Documents, Create Invoice and AMI actions; page layouts by role.",
    "Case types, categories, statuses, SLA profiles, queues, routing and autoflow rules; approvals; e-mail and chat channels; knowledge base.",
    "Business roles for CSR, supervisor, billing, collections, metering and administrator.",
]:
    bullet(txt)
doc.add_heading("6.2 S/4HANA prerequisites for the SCv2 integration", 2)
for txt in [
    "Target SAP S/4HANA 2025 on RISE (SOW). The SAP guides set minimums of IS-UT 808 FPS1 with SAP Note 3502558 and, for premise replication, IS-UT 808 SP0 with Note 3484932 – both met by the 2025 release; re-validate the notes and integration package versions for 2025.",
    "Note 3253818 holds SAP's master crosswalk of services, iFlows and communication configurations.",
    "Current-release notes to implement in order, including 3570297, 3343911, 3681432, 3691972, 3691975, 3677508, 3677573, 3678732, 3676682, 3691715, 3691716, 3691733, 3691714, 3691720 and 3683175, plus all notes of earlier releases.",
    "Service definitions in package ISU_C4C_PROXY, SOAMANAGER bindings for the 47 inbound services, and outbound replication (DRF_0036 for contract accounts; ISU_C4C_V2_TECH_OBJECTS_REPL and SWE2 events for premise and connection object; DRF for BP).",
    "Business Partner conversion (CVI) completed for the 357,078 customers flagged by the Readiness Check before the initial load.",
    "For service orders: SCv2 service orders enabled (incident CEC-CRM-SRVO); S/4HANA Service configured per SAP's Maintenance Service for Utilities (organisational model, partner processing, item-based accounting, FI-CA as open-item accounting, service products, MSO1 / MSI1, order-type and priority mapping to PM, billing) with SAP Notes 3246547 and 3330419.",
]:
    bullet(txt)

doc.add_heading("6.3 Extensibility scope (RFP traceability)", 2)
body("The RFP does not list SCv2 extensions; it sets the rules for them. Waterworks requires a clean core that 'must prioritize standardization and efficiency over replicating current ECC customizations', with SAP BTP for necessary extensions (Attachment A §2). The SCv2 extensibility scope is therefore: standard Utilities add-on and configuration first; inside SCv2 only key-user / low-code extensibility; code side-by-side on BTP; business rules in S/4HANA so that SCv2, the SEW portal and the IVR share them.")
doc.add_heading("RFP requirements that shape extensibility", 3)
table(["Source", "Requirement", "Consequence for SCv2 extensibility"], [
    ["RFP §1.1; Att. A §2", "Clean core; minimise customisation; SAP BTP for necessary extensions; standardisation over replicating ECC customisations", "In-app key-user tools only (fields, code lists, layouts, light custom logic, mashups, custom services); code on BTP; rules in S/4 (BRFplus)"],
    ["RFP §2.2.2", "Custom Code Rationalisation Plan – a disposition for every custom object", "101 CRM-dependent objects dispositioned (CRM Developments Inventory v2.2): 69 (68%) need no code; only the remainder becomes extensions"],
    ["RFP §2.2.3", "Continuity of customer service, billing and collections", "Standard SCv2 Utilities processes (§4–5); extensions only close gaps"],
    ["RFP §2.2.3", "SEW portal via APIs; review all integrations (GIS, payment processors, MDM, finance)", "Side-by-side on Integration Suite / API Management – not inside SCv2 (SC-I06, §8)"],
    ["Att. A §1.5", "New interface between the new phone system / IVR and SAP; IVR payment arrangements; PromisePay", "CTI widget (SC-I01), IVR self-service APIs (SC-I02), PromisePay flows (§8.5)"],
    ["Att. A §2", "Use granular AMI data; integrate IVR technology", "Standard AMI on the premise; mashup or API only if more detail is needed"],
    ["RFP §2.2.7", "Least privilege, segregation of duties, security review of all custom developments", "Role-based page layouts, code-list restrictions and field-attribute overrides; security review of every extension (§9)"],
    ["City IT Standards", "ESRI ArcGIS, Power BI, Laserfiche, Active Directory", "GIS mashup; Power BI / CDS analytics (SC-R01); document mashup if needed; SSO via IAS federated to City AD (configuration)"],
], [1.25, 2.6, 3.15], size=7.4)
doc.add_heading("Extensibility scope by tool", 3)
table(["Layer", "Tool", "NNWW scope", "Ref."], [
    ["SCv2 in-app", "Extension fields and S/4 mappings", "NNWW fields on customer, premise, contract account and case, mapped via Cloud Integration exits; number fixed in the fit-to-standard workshops", "SC-X03"],
    ["SCv2 in-app", "Custom code lists, code-list restrictions", "Case categories / reasons per case type (from the CRM interaction reasons), complaint sub-reasons; values restricted by case type and role", "Config"],
    ["SCv2 in-app", "Page layouts and assignment rules", "Four contract account layouts (agent, billing & collections, business desk, read-only); same approach for case, premise and customer", "Role matrix 5.7–5.9"],
    ["SCv2 in-app", "Custom logic (validations / determinations)", "Light only – mandatory fields per case type, save checks; move, order and deposit rules stay in S/4 BRFplus", "SC-E01/E02 in S/4"],
    ["SCv2 in-app", "Mashups", "S/4 deep links and Work Zone apps (BPEM, owner allocation), agent card-payment page (SEW hosted page, no card data in SCv2), ESRI GIS / outage map, Zoom panel if no adapter", "SC-X02, SC-F01"],
    ["SCv2 in-app", "Custom services", "Letter request service; review the three tenant custom services (ContractAccount, CreatePremises, CreateTMD)", "SC-X01"],
    ["SCv2 in-app", "CTI widget framework", "Softphone, screen-pop on ANI, IVR-authenticated context", "SC-I01"],
    ["SCv2 in-app", "Language adaptation; analytics", "Utility terminology (Residential / Commercial Customer), Spanish if required; front-office stories, Power BI via S/4 CDS", "Config, SC-R01"],
    ["SAP BTP", "Integration Suite / API Management", "IVR self-service APIs, SEW portal APIs, S/4 events to cases, service-order extension flows, address validation, PromisePay and Clevest flows", "SC-I02–I06"],
    ["SAP BTP", "SAP Build process automation or S/4 flexible workflow", "Charge / credit / refund approvals", "SC-W01"],
    ["SAP BTP (later)", "Address type-ahead extension", "City Esri address locator (risk 13)", "Risk 13"],
    ["S/4HANA (not SCv2)", "BRFplus, released enhancement points, code lists", "Move service-order determination, move validations, sewer / solid-waste divisions, extra meter-reading reasons", "SC-E01, E02, E04, E05"],
], [0.95, 1.6, 3.55, 0.9], size=7.4)
doc.add_heading("Guardrails and open points", 3)
for lead, txt in [
    ("Not in scope.", "No rebuild of CRM Web UI customisations or custom UI5 apps inside SCv2 without an approved gap; no business rules in SCv2 custom logic that the portal or IVR also need; no card data in SCv2."),
    ("Transport.", "Custom logic and language adaptations are not transported by Change Project – keep them few and scripted per tenant."),
    ("Governance.", "Every extension gets a security review (RFP §2.2.7) and is listed in the clean-core monitoring (RFP §2.2.2)."),
    ("Open points that size the scope.", "Number of NNWW extension fields (SC-X03); Zoom certified adapter vs CTI widget work; Esri locator and Data Quality Management licence (IR17 / IR23); Laserfiche document mashup; future of the tenant custom services."),
]:
    bullet(txt, bold_lead=lead)

doc.add_heading("6.4 Digital adoption (WalkMe)", 2)
body("WalkMe is not named in the RFP; it serves RFP §2.2.6 (continuous training, refreshers, user adoption support, measured change effectiveness) and is licensed on the Bill of Materials: WalkMe Premium for SAP CX solutions (8019548, 100 active users) for SCv2 and WalkMe Premium for SAP S/4HANA Private (8019676, 100 active users) for the back office. Activated in the tenant under System Settings > System Preferences > WalkMe with content type SAP-Provided.")
for lead, txt in [
    ("Scope.", "Custom Content for go-live (SAP content imported into NNWW's WalkMe system and adapted): walk-throughs for moves, payment arrangements, one-time payment, bill inquiry cases, customer creation with BP role and address, locks, bank data and BPEM; SmartTips on mandatory fields; ShoutOuts for go-live and quarterly releases; Resource Center with the SOPs; content segmented by business role / page layout; adoption analytics."),
    ("Design impact.", "No SCv2 extension needed – WalkMe overlays the standard screens, so content is built after UAT when page layouts are stable. WalkMe domains are added to the Content Security Policy; usage analytics go through the privacy review (§9)."),
    ("Open points.", "Content type decision; who the 100 CX users are against 50 SCv2 users (second 'SAP Service Cloud' line, risk 7); content ownership after hypercare; Spanish content. Detail in the End-User Training Plan v1.1, section 7.1."),
]:
    bullet(txt, bold_lead=lead)

doc.add_heading("6.5 Analytics scope", 2)
body("RFP §1.1 lists reporting / analytics in scope and RFP §2.2.3 asks for improved analytics; Attachment A retires BW 7.4 and the CRM reports #214, #378, #379 and #383. The City IT Standards name Power BI, and the Bill of Materials carries SAP Analytics Cloud (20 + 5 users). Analytics is split into three layers so that each KPI is reported where its data lives; detail in FS SC-R01 Front-Office Analytics.")
table(["Layer", "Content", "NNWW scope", "Ref."], [
    ["SCv2 embedded analytics (SAC)", "SAP standard stories in the tenant: Agents Performance, Case Escalation, Case Insights, Service consumption, SLA Compliance, Time Log", "Reference only – unassigned from business roles once the NNWW copies are live; Service consumption for the Administrator (licence use)", "Tenant"],
    ["SCv2 embedded analytics (SAC)", "NNWW stories (copies of the standard stories with NNWW case types, teams and channels)", "R01 Case insights, R02 SLA compliance, R03 Agent performance, R04 Escalations, R06 Repeat contacts (3+ cases in 30 days). Built in the new story format (ODE); classic stories are deprecated and not copied", "SC-R01"],
    ["SCv2 embedded analytics (SAC)", "Design Widgets / Widget Models", "KPI cards on the home page and agent desktop: my open cases, SLA at risk, team backlog", "SC-R01"],
    ["SCv2 administration", "Assign / Unassign Roles; SSO Configuration for SAC; SAC User Replication Failures", "Stories assigned per business role (role matrix 5.11); SSO set up once; replication failures checked in the operations runbook", "Role matrix"],
    ["S/4HANA (CDS / Fiori)", "Released CDS views and Fiori analytical apps", "R05 move-in / move-out statistics by channel (agent, SEW portal, mass) replacing #378, #379, #383; financials, collections, dunning, write-off and AMI consumption analytics stay in S/4", "SC-R01"],
    ["Enterprise", "SAC enterprise (BOM 20 + 5) or Power BI (City standard)", "Management dashboards combining SCv2 and S/4 data; Power BI reads S/4 CDS via OData and SCv2 via APIs / data export", "Decision"],
], [1.35, 2.0, 2.85, 0.8], size=7.4)
for lead, txt in [
    ("Not in scope.", "No 1:1 rebuild of BW or CRM reports – operational lists use SCv2 list views and saved queries; telephony KPIs (handle time, abandon rate, service level) come from Zoom Contact Center analytics; Customer Alert Count (#214) is replaced by business alerts on the premise and contract account."),
    ("Design impact.", "No SCv2 extension; stories and widgets are key-user content, built after UAT when case types and teams are stable, and moved with the Change Project where supported. Story access follows business roles, so analytics adds no new authorisation concept."),
    ("Open points.", "SAC enterprise or Power BI for management dashboards; story-to-role assignment sign-off; whether and where to combine Zoom telephony KPIs with case KPIs; owner of KPI definitions and targets."),
]:
    bullet(txt, bold_lead=lead)

# ============================================================== 7 reuse
page_break()
doc.add_heading("7. Existing Code: Reuse and Retirement", 1)
body(f"Scope: the {n_fo} custom objects in the RICEFW register whose domain belongs to the front office (CRM, moves, correspondence, business partner and address, contract account, SEW portal and payments, PromisePay, service orders, field work, cash desk, approvals, refunds, exceptions).")
table(["Outcome", "Objects", "Share", "What it means for code"], [
    ["Retire", n_ret, pct(n_ret), "Code deleted with CRM 7.0; no successor build. All 42 CRM objects"],
    ["Replace by SAP standard", n_std, pct(n_std), "SCv2 or S/4 standard function used instead; custom code not carried over"],
    ["Re-platform", n_rep, pct(n_rep), "Business logic and mapping specifications reused; code rebuilt on Integration Suite and released APIs"],
    ["Review in fit-to-standard", n_rev, pct(n_rev), "Carry-over candidates: 7 move workflows and 2 mass-move tools could be re-tested and kept in S/4; 24 USPS address tools replaced by SC-I05 or kept"],
    ["Total", n_fo, "100%", ""],
], [1.7, 0.7, 0.6, 4.0], size=8.5)
body(f"SCv2 is a SaaS product, so no CRM 7.0 ABAP, Web UI or BOL code can move to it. The only code that can be carried forward is ECC-side ABAP, and only where the fit-to-standard decides against the SCv2 standard (at most the 9 move workflows and tools). Reuse is therefore of business rules and interface specifications, not code: the developments in §6 reuse the rules of {n_dev_leg} legacy objects (column 'Legacy logic reused').", bold_lead="CRM code reuse is zero.")
doc.add_heading("7.1 By domain", 2)
cols = ["Retire", "Replace – S/4 standard", "Replace – CDS / Fiori analytics", "Re-platform – Integration Suite / SCv2", "Review in fit-to-standard"]
bydom = collections.defaultdict(collections.Counter)
for k, r in FO.items():
    bydom["Archiving (CRM business agreement)" if k == 113 else r[7]][r[8]] += 1
rows = []
for dname, c in sorted(bydom.items(), key=lambda x: -sum(x[1].values())):
    rows.append([dname, c["Retire"] or "–", (c[cols[1]] + c[cols[2]]) or "–", c[cols[3]] or "–", c[cols[4]] or "–", sum(c.values())])
rows.append(["Total", n_ret, n_std, n_rep, n_rev, n_fo])
table(["Domain", "Retire", "SAP standard", "Re-platform", "Review", "Total"], rows, [2.8, 0.8, 0.9, 0.9, 0.8, 0.8], size=8)
doc.add_heading("7.2 What happens to CRM 7.0", 2)
table(["CRM object group", "Objects", "Successor in the target"], [
    ["Middleware and replication tools (BDoc reprocessing, queue monitors, ECC↔CRM sync, request loads)", "18", "None – SAP replication packages with Cloud Integration monitoring; sync logic reused as data-cleansing checks (SC-C02)"],
    ["IC Web UI dashboards and launch points (billing, FI, letters, EL27, data environment, consumption)", "9", "Customer Hub standard views + deep links (SC-X02) + letter request (SC-X01)"],
    ["Move-in/out service-order and contact creation", "7", "SCv2 guided moves + BRFplus determination (SC-E01, SC-E02)"],
    ["Interaction records and alerts (mass IR, IR status, alert priority, alert count)", "8", "SCv2 interactions / timeline; alerts (SC-E03); system-generated interactions (SC-I04)"],
], [3.0, 0.7, 3.3], size=8)

# ============================================================== 8 integration
_sp = doc.paragraphs[-1]  # spacer after the table: keep it tiny, or it can fill a page of its own
if not _sp.text.strip():
    _sp.paragraph_format.space_before = _sp.paragraph_format.space_after = Pt(0)
    _sp.paragraph_format.line_spacing = Pt(1)
page_break()
doc.add_heading("8. Integration Architecture", 1)
doc.add_heading("8.1 Integration principles and platform", 2)
for lead, txt in [
    ("Platform:", "SAP Integration Suite, three tenants (DEV, QA, PRD) with Cloud Integration and API Management; Cloud Connector to S/4 (resource path /sap/bc/srt/ for the utilities services); tenants and messages consumed from the SAP BTP Enterprise Agreement cloud credits (latest Bill of Materials)."),
    ("SAP content first:", "the three SCv2 Utilities packages (Master Data, Premise, Contract Account) and the SCv2–S/4 master-data integration are copied and configured, never edited (SAP Note 3531297); NNWW logic is added only through the Custom Exit (asynchronous) and Request / Response Exit (synchronous) extension points calling local iFlows via ProcessDirect."),
    ("Protocols:", "SCv2 exchanges JSON with Cloud Integration; Cloud Integration calls S/4 through SOAP web services (isu_c4c_v2_*); the utilities integration does not use OData. External partners use REST (API Management) or SFTP where the partner requires files."),
    ("Events:", "Advanced Event Mesh is not in the Bill of Materials and the Event Mesh capability of Integration Suite is still to be confirmed under the BTP Enterprise Agreement, so S/4 → SCv2 events (D4) use S/4 outbound messages to Cloud Integration; Event Mesh can be added later without changing SCv2."),
    ("Security:", "X.509 client certificates between Cloud Integration and S/4 and partners; OAuth 2.0 for API Management consumers (IVR and SEW, both outside the SvC scope); no principal propagation in the utilities integration – every S/4 change from SCv2 is logged in ISU_C4C_V2_AUDIT with the agent's identity."),
]:
    bullet(txt, lead)
doc.add_heading("8.2 SCv2 ↔ S/4HANA Utilities – SAP-delivered integration", 2)
figure(os.path.join(FIG, "fig2_scv2_s4.png"), "Figure 2 – Service Cloud V2 ↔ S/4HANA Utilities integration", 7.0)
doc.add_heading("Replication (S/4 → SCv2, asynchronous)", 3)
table(["Object", "S/4 outbound interface", "Trigger / initial load", "iFlow"], [
    ["Business partner and relationships", "BP replication (DRF outbound implementation 986_3), bidirectional", "DRF; SCv2 master-data integration", "SCv2 ↔ S/4HANA master data integration"],
    ["Contract account", "ContractAccountBulkReplicateRequest_Out", "DRF_0036 / DRF_0036_3; delta via FQEVENTS 1031 (FKK_MDG_OUTBOUND)", "Replicate Utilities Contract Account from SAP S4HANA"],
    ["Premise and connection object", "UtilitiesPremiseConnectionObjectReplicateRequest_Out", "Report ISU_C4C_V2_TECH_OBJECTS_REPL; delta via SWE2 (CL_ISU_C4C_V2_TECH_OBJ_REP); BAdI ISU_C4C_V2_TECH_OBJS_REPL", "Replicate Utilities Premise Connection Object from S4HANA"],
    ["Point of delivery", "UtilitiesPointOfDeliveryReplicateRequest_Out", "With technical objects", "Replicate Utilities POD Object from S4HANA"],
    ["Premise–PoD relationship", "UtilitiesPremisePointOfDeliveryRelationshipReplicateRequest_Out", "With technical objects", "Replicate Utilities Premise POD Object from S4HANA"],
], [1.3, 2.0, 2.2, 1.5], size=7.6)
doc.add_heading("Synchronous services (SCv2 → S/4, read and write in real time)", 3)
cc_desc = {
    "Financials": "Amounts, open items, invoices (PDF, create, reverse), budget billing, manual posting, promise to pay, instalment and payment plans, one-time payment, payments, bill documents",
    "Premise": "Meter reads (get, estimate, validate, create), services, consumption, contracts, device, disconnection documents; AMI ping and reconnect only if the S/4 programme delivers the AMI services",
    "Move": "Create / simulate / get / edit move, move-in and move-out edit, rate category, object search and address, transfer, deposit calculation, default CA",
    "Common": "BPEM get and notes, bank master and bank data, CA overview and details, create / update CA, CA payment data",
    "Contract Account": "Locks (create, get, change, delete), billing blocks, contract locks, BP utilities data",
    "Collections": "Security deposits, write-offs, dunning history and simulation, returns, correspondence history",
    "Customer Insights with Alerts": "Get alerts (customer-built S/4 function module and iFlow, SC-E03)",
}
rows = []
for k, v in sorted(cc.items(), key=lambda x: -x[1]):
    if k == "Master data":
        continue
    rows.append([k, v, cc_desc.get(k, "")])
rows.append(["Total", sum(v for k, v in cc.items() if k != "Master data"), f"over {len(svc)} distinct S/4 SOAP services – full list in Appendix A"])
table(["Communication configuration", "Operations", "Covers"], rows, [1.6, 0.8, 4.6], size=8)

doc.add_heading("Service orders (SCv2 ↔ S/4HANA Service ↔ PM)", 3)
body("Customer-requested field work is created as an SCv2 service order and executed through S/4HANA Service and PM orders, using SAP-delivered integration. Orders generated inside S/4 (move determination, AMI disconnect / reconnect, dunning, meter replacement) are not created in SCv2.")
table(["Step", "Integration", "Detail"], [
    ["SCv2 → S/4", "Outbound 'Replicate Service Order to External System'; iFlow 'Replicate service order from SAP Service Cloud Version 2 to SAP S/4HANA' (package SAP Service Cloud Integration with SAP S/4HANA Private Edition)", "OData API_SERVICE_ORDER_SRV and API_BUSINESS_PARTNER; NNWW extensibility iFlow adds premise, installation, device (SC-I03)"],
    ["Inside S/4", "Maintenance service order MSO1 / item MSI1 → PM order by order-type and priority mapping", "Chargeable items billed to FI-CA (available since S/4HANA 2023 FPS00, included in the 2025 target; check the Note 3330419 restrictions for 2025)"],
    ["S/4 ↔ Clevest", "PM order out, confirmations in, via Integration Suite", "Attachment A interfaces #35–#38 re-platformed on standard PM APIs"],
    ["S/4 → SCv2", "ServiceOrderNotification_Out; iFlow 'Replicate Service Order from SAP S/4HANA to SAP Service Cloud Version 2' with 'Support for Utilities' application extension (ProcessDirect)", "Status, user status, planned dates back to SCv2; autoflow updates the case"],
    ["Cancel", "Cancel in SCv2 rejects the S/4 order", "PM order 'do not execute'; job withdrawn from Clevest (RFP §1.2)"],
], [1.0, 3.2, 2.8], size=7.6)

doc.add_heading("8.3 SCv2 ↔ S/4HANA – NNWW custom integration", 2)
body("SOW scope: custom integrations or extensions beyond the applicable SAP-delivered standard integration content are out of scope unless explicitly identified and agreed. Each flow below is therefore a scope candidate: it is entered in the WRICEF inventory (Design phase) with its business justification and is built only after explicit agreement through change control (SOW §4.5.1). Where the SAP-delivered content or configuration covers the need, the custom flow is dropped.")
table(["ID", "Flow", "Direction", "Pattern", "Trigger"], [
    ["SC-X03", "Extension-field mapping (Z fields on BP, CA, premise)", "Both", "Custom / request / response exits on SAP iFlows; S/4 proxy extension", "With each standard call"],
    ["SC-E03", "Get alerts with priority", "SCv2 → S/4", "Synchronous iFlow from SAP sample → S/4 FM", "Customer Hub load"],
    ["SC-X01", "Request letter", "SCv2 → S/4", "SCv2 custom service → iFlow → S/4 correspondence / output", "Agent action"],
    ["SC-I03", "Service order utilities extension", "Both", "Extensibility and application-extension iFlows on SAP's service-order integration (premise, installation, device)", "Service order create / status"],
    ["D4", "Plan deactivation, move change, bankruptcy and postings → timeline; BPEM exception → ZBPM; failed portal, mass or hydrant move → ZMOV", "S/4 → SCv2", "S/4 outbound message → iFlow → SCv2 timeline event / case API", "S/4 event"],
    ["D5", "Cityworks work-order number and closure → case", "Cityworks → SCv2", "REST endpoint → iFlow → SCv2 case API", "Work order created / closed"],
    ["D6", "PromisePay plan status on the contract account (optional)", "S/4 → SCv2", "Response exit on the contract account read", "Contract account opened"],
    ["D1", "Move rules and service-order determination", "Inside S/4", "BRFplus called in move processing used by isu_c4c_v2_move", "Move create / change"],
    ["G10", "USPS postal reference data (option A)", "USPS → S/4", "Monthly load into the S/4 regional structure; check when the address change reaches S/4", "Monthly job; address change"],
], [0.75, 2.1, 0.85, 2.3, 1.0], size=7.6)

doc.add_heading("8.4 SCv2 ↔ other systems", 2)
table(["System", "Integration", "Purpose", "Dev."], [
    ["Zoom Contact Center / IVR (named in the SOW)", "SCv2 CTI widget in live activity center (ctiService); client-side events; up to 5 providers", "Screen-pop, auto-logged interactions, IVR context, recording link", "SC-I01"],
    ["SAP Identity Authentication + City directory (AD / Entra ID)", "SAML / OIDC federation", "Single sign-on for SCv2, Work Zone and S/4 Fiori; least privilege", "Config"],
    ["SAP Build Work Zone (SAP Build users)", "Launchpad tiles and deep links", "One entry point for SCv2 and S/4 apps", "Config"],
    ["Microsoft 365 / City e-mail", "SCv2 e-mail channel (shared mailboxes)", "E-mail cases, outbound e-mail", "Config"],
    ["Mueller Sentryx", "Link from the premise (URL mashup); no interface to SCv2", "Hourly usage and leak view", "Config"],
    ["SEW payment gateway", "Hosted payment page opened from SCv2", "Agent-assisted card payment without card data in SCv2", "SC-F01"],
    ["WalkMe for SAP CX", "In-app guidance overlay", "CSR onboarding and adoption", "Config"],
    ["SAP AI Units (Joule, generative AI)", "SCv2 embedded AI", "Case summaries, e-mail drafts, consumption summary", "Config"],
], [2.0, 2.1, 2.2, 0.7], size=7.6)
body("SCv2 does not call SEW, IVR, Clevest, Cityworks or the other back-end partners. They integrate with S/4HANA, and SCv2 sees their effect through the S/4 data it reads and through D4. One exception: Cityworks sends its work-order number to the case (D5). The consolidated interface list, event list and open decisions are in the Integration Design v1.0.")
body("Zoom IVR, the SEW portal and payments, and Sentryx are interfaces named in the SOW. The SCv2-side parts (CTI widget SC-I01, Sentryx usage view SC-X02, SEW hosted payment page SC-F01) are extensions and follow the same rule as 8.3: listed in the WRICEF inventory and built after explicit agreement.")

doc.add_heading("8.5 S/4HANA ↔ external systems – complete interface inventory", 2)
body(f"All {len(iface)} interfaces listed in Attachment A §1.7, grouped by external system, with the target pattern from the RICEFW register. Row-level detail is in Appendix B.")
groups = collections.OrderedDict([
    ("Mueller Sentryx (AMI)", ["AMI"]),
    ("SEW – portal, IVR, payments", ["SEW / payments", "SEW portal"]),
    ("Cityworks / Public Works / CDFC", ["Cityworks / Public Works"]),
    ("HRSD, James City County (third parties)", ["Third-party jurisdictions"]),
    ("Clevest field mobile", ["Field work"]),
    ("PromisePay", ["Collections – PromisePay"]),
    ("Datamatx (print)", ["Print"]),
    ("GIS (ESRI)", ["GIS"]),
    ("City Finance / MUNIS", ["City Finance / MUNIS"]),
    ("Bank of America", ["Payments – bank"]),
    ("AME (fleet)", ["Fleet / MM"]),
    ("Confluence (KPIs)", ["Analytics"]),
])
pattern = {
    "Mueller Sentryx (AMI)": "SAP standard AMI enterprise services via Integration Suite: SMDS master-data sync, bulk meter reads, on-demand reads, connection-status change (valve), meter events",
    "SEW – portal, IVR, payments": "REST APIs in API Management on S/4 standard move-in/out/transfer, budget billing, payment lot, returns and correspondence services; PDF bills via API or SFTP",
    "Cityworks / Public Works / CDFC": "Integration Suite on S/4 service-order, notification, connection-object, device and meter-reading APIs",
    "HRSD, James City County (third parties)": "Inbound cut-off / reconnect creates S/4 third-party disconnection documents; outbound data as CDS extracts to SFTP / API",
    "Clevest field mobile": "RFC adapter on Cloud Integration over standard service-order and notification APIs (later REST)",
    "PromisePay": "API / file flows; plan details set FI-CA dunning and interest locks; balances shared for the bill",
    "Datamatx (print)": "S/4 output management (Adobe forms) → SFTP adapter",
    "GIS (ESRI)": "Integration Suite on technical-master-data APIs (nightly sync, NSI, TMD update)",
    "City Finance / MUNIS": "SFTP flows from FI-CA payment run (refunds) and debt set-off",
    "Bank of America": "Automated SFTP for ACH / direct debit and returns (FP05 / FP09) – replaces manual upload",
    "AME (fleet)": "Integration Suite or direct RFC for work-order validation and material data",
    "Confluence (KPIs)": "CDS extract through Integration Suite",
}
rows = []
tot = 0
for g, doms in groups.items():
    rs = [r for r in iface if r[7] in doms]
    tot += len(rs)
    dirs = collections.Counter(str(r[5]).split()[0] for r in rs)
    disp_g = collections.Counter(r[8].split(" – ")[0] for r in rs)
    rows.append([g, len(rs), ", ".join(f"{v} {k.lower()}" for k, v in dirs.items()), pattern[g], ", ".join(f"{k} {v}" for k, v in disp_g.items())])
rest = [r for r in iface if not any(r[7] in d for d in groups.values())]
if rest:
    rows.append(["Other", len(rest), "", "; ".join(r[3] for r in rest), ""])
rows.append(["Total", len(iface), "", "", ""])
table(["External system", "#", "Direction", "Target pattern", "Disposition"], rows, [1.45, 0.35, 1.15, 3.1, 0.95], size=7.4)
body("Systems with no Attachment A interface but in scope: the new phone system / IVR (SC-I01, SC-I02), USPS address data (SC-I05), US Weather Service feed for the dunning weather guard (S/4 standard), and York County cut-off requests (handled like HRSD).")

doc.add_heading("8.6 End-to-end scenarios", 2)
figure(os.path.join(FIG, "fig3_move_in.png"), "Figure 3 – Move-in with automatic service order", 7.0)
table(["Scenario", "Flow across systems"], [
    ["Move-in / move-out / transfer (agent)", "CTI screen-pop → SCv2 guided move (dry-run) → isu_c4c_v2_move → S/4 move-in document, contract, deposit → BRFplus (D1) → field order to Clevest, or AMI operation in S/4 (outside SvC) → move and order status read from S/4; no case for a normal move"],
    ["Move via SEW portal", "SEW → API Management → S/4 move service (same BRFplus rules) (outside SvC) → failed request raises a BPEM exception → ZMOV case in the Customer Service Center (D4)"],
    ["High bill with AMI data", "Case (high bill) → Customer Hub consumption; Sentryx opened by link → meter test order if needed → ZADJ approval → bill reversal / rebill in Financials → follow-up letter (D3 / D7)"],
    ["Payment arrangement by IVR", "Zoom IVR authenticates → API Management → S/4 promise to pay / instalment plan (outside SvC) → locks updated → visible in SCv2 Payment Arrangements"],
    ["Non-pay disconnection and remote reconnect", "S/4 dunning → disconnection document → Sentryx valve close (standard AMI) → customer pays (SEW, IVR or agent) → automatic reconnect in S/4 (AMI operations are outside SvC); the agent sees the disconnection document and its status"],
    ["Leak alert", "Sentryx continuous-flow event → S/4 AMI event → handled in S/4 (outside SvC) → BPEM exception only if the customer must be contacted → ZBPM case (D4) → SCv2 service order to Clevest if a field visit is needed"],
    ["Field service request", "SCv2 case → SCv2 service order → S/4 maintenance service order → PM order → Clevest → completion to S/4 → status to SCv2 service order → autoflow updates case and customer; chargeable work billed to FI-CA"],
    ["Third-party cut-off (HRSD)", "HRSD request → S/4 third-party disconnection document → Sentryx valve → status to HRSD; agent sees the document in SCv2 Disconnection Documents"],
], [1.7, 5.3], size=7.8)

doc.add_heading("8.7 Monitoring, volumes and support", 2)
for txt in [
    "Cloud Integration message monitoring with alerting on failed messages to the 24/7 support team (RFP §2.2.8); certificate-expiry alerts for S/4HANA, SCv2 and Cityworks certificates (Sentryx, SEW and IVR certificates belong to the S/4 programme).",
    "SCv2 integration monitor for inbound replication; S/4 SOAMANAGER / SRT logs for service calls; ISU_C4C_V2_AUDIT for SCv2-initiated changes.",
    "Message budget: at roughly 9,600 calls a month and about 15 federated calls per interaction, the SCv2 front office uses about 150,000 messages a month before AMI and partner flows – plus the Zoom IVR self-service calls – to be turned into a BTP Enterprise Agreement credit estimate in Design and validated in the first performance test (unmodified SAP-delivered flows are not counted).",
    "Performance and load testing of Customer Hub load times on accounts with many contract accounts (SAP notes a possible time-out).",
]:
    bullet(txt)

# ============================================================== 9 security
doc.add_heading("9. Security, Identity and Compliance", 1)
for lead, txt in [
    ("Identity:", "SAP Identity Authentication federated to the City directory (unique usernames, AD integration per City IT Standards); SSO across SCv2, Work Zone and S/4 Fiori."),
    ("Authorisation:", "SCv2 business roles and page layouts per role (CSR, supervisor, billing, collections, metering, admin); S/4 roles for back-office apps; SoD review per RFP §2.2.7."),
    ("Integration identity:", "The utilities integration uses a technical user (no principal propagation); agent attribution in S/4 comes from ISU_C4C_V2_AUDIT, which must be retained and reported for audits."),
    ("Payment data:", "No card numbers in SCv2, Integration Suite or S/4; card payments through the SEW gateway page (SC-F01); bank account numbers masked to last 4 digits in SCv2."),
    ("Data protection:", "TLS 1.2+ in transit; encryption at rest in SAP cloud services; AI features do not train on NNWW data; interaction retention aligned to City records policy."),
]:
    bullet(txt, lead)

# ============================================================== 10 migration and roadmap
doc.add_heading("10. Data Migration and Roadmap", 1)
table(["Object", "Approach"], [
    ["BP, contract account, premise, connection object, PoD", "Standard initial load after S/4 conversion and CVI: contract accounts → technical objects → BPs (SC-C02)"],
    ["Interaction records (CRM)", "24 months migrated as SCv2 interactions / notes (SC-C01); older history archived read-only"],
    ["Open CRM activities / follow-ups", "Closed or re-created as SCv2 cases before cutover"],
    ["Alerts", "Not migrated – derived live from S/4 (SC-E03)"],
    ["Knowledge / scripts", "Re-authored in SCv2 knowledge base"],
], [2.4, 4.6], size=8)
table(["Phase", "Content", "Timing (12–15 month programme, RFP §2.1)"], [
    ["Discover and fit-to-standard", "Process catalogue workshops (§5), decisions in §11, CRM custom-code scan", "Months 1–3"],
    ["Build", "SCv2 configuration, developments (§6), SAP packages, custom iFlows, partner APIs", "Months 3–8"],
    ["Test", "SIT with S/4 and partners, performance and load, security and penetration testing, UAT", "Months 8–11"],
    ["Parallel run", "Validator group on SCv2 in production alongside CRM", "Months 11–13"],
    ["Cutover and hypercare", "All agents on SCv2; CRM read-only then decommissioned; hypercare up to 6 months (RFP §2.2.8)", "Month 13–15 onward"],
], [1.6, 3.6, 1.8], size=8)

# ============================================================== 11 risks
doc.add_heading("11. Risks, Gaps and Open Decisions", 1)
table(["#", "Item", "Impact", "Proposed handling", "Owner"], [
    ["1", "Move wizard shows services only for division categories 01, 02, 03, 91", "Sewer and solid-waste (≈100k accounts) may not appear in moves", "Confirm NNWW division categories with SAP; SC-E04 if needed", "SAP + NNWW Billing"],
    ["2", "No principal propagation in utilities integration", "S/4 change documents show a technical user", "Use ISU_C4C_V2_AUDIT; confirm with auditors", "NNWW Security"],
    ["3", "Card payments by agents", "PCI scope if card data enters SAP", "SEW hosted page (SC-F01); confirm SEW capability", "NNWW Finance + SEW"],
    ["4", "SCv2 service orders need S/4HANA Service (maintenance service order → PM order) configured and licensed; FI-CA billing restrictions documented for S/4HANA 2023 (Note 3330419), to be re-checked for the 2025 target", "Field-order flow and chargeable work depend on it", "Confirm licence coverage; follow SAP Maintenance Service for Utilities; test Clevest on MSO-generated PM orders", "NNWW + Integrator"],
    ["5", "BPEM create / close and letter requests not in SCv2", "Back-office steps leave SCv2", "Deep links (SC-X02); letter service (SC-X01)", "NNWW Customer Service"],
    ["6", "Owner allocation, hydrant and mass moves not in SCv2", "Back office stays in S/4", "S/4 apps via Work Zone", "NNWW Customer Service"],
    ["7", "SCv2 licence: 50 users (plus a second 'SAP Service Cloud' line of 50 on the latest BoM)", "Contact-centre plus back-office users may exceed 50; the second line may be a duplicate", "Count named users by role; back office on S/4 Fiori where possible; clarify line 8019832 with SAP", "NNWW + SAP account team"],
    ["8", "Integration Suite has no named subscription on the latest BoM – paid from BTP Enterprise Agreement credits; Advanced Event Mesh not licensed", "Credits may not cover three tenants and the message volume; overage billed at list price", "Credit estimate per interface in Design; keep SAP-delivered flows unmodified; S/4 outbound messages for events", "Integrator + SAP account team"],
    ["9", "Contact-centre platform not yet selected", "CTI and IVR APIs depend on vendor", "Select vendor with an SCv2 CTI adapter by month 3", "NNWW IT"],
    ["10", "City IT Standards name a different CRM product as the City standard", "Positioning question", "Confirm SCv2 as the Waterworks standard for customer care", "NNWW IT"],
    ["11", "CRM 7.0 system custom code not yet scanned (Web UI, BOL, actions)", "Hidden requirements found late", "SCMON / UPL and enhancement-set inventory in month 1", "Integrator"],
    ["12", "Meter reading reasons limited to 02, 09, 10; AMI reads not editable in SCv2", "Some read scenarios need S/4", "SC-E05; AMI read corrections in S/4", "NNWW Metering"],
    ["13", "Address entry: SCv2 has address type-ahead only with SAP Data Quality Management (DQM); free-text address lines (Address Line 1–4) do not map to S/4 street / house number fields; 'Validate Address' works with HERE Maps, or with DQM (not on the latest BoM)", "Wrong or duplicate addresses; BP replication errors to S/4", "Go-live: premise-first customer creation, Street / House No. / City / Postal Code / Region mandatory, Address Line 1–4 not used but kept visible (SAP does not support hiding standard address fields, SAP Note 3730680); Validate Address with HERE Maps, or with DQM if licensed (G10). Later release: type-ahead with DQM, or an extension on BTP using the City's Esri address locator (USPS-certified service for out-of-City mailing addresses); AI used only to split pasted free-text addresses", "NNWW IT + GIS"],
], [0.32, 1.85, 1.5, 1.98, 1.1], size=7.4)

# ============================================================== appendices
page_break()
doc.add_heading("Appendix A – SAP SCv2 Utilities Integration Service List (April 2026)", 1)
body(f"{sl_rows} integration flows from SAP's service list: 4 replication flows (S/4 → SCv2) and {sl_rows - 4} synchronous service operations (SCv2 → S/4).")
rows = []
for r in SL:
    comm = (r[6] or "").replace("Integrate Service Cloud Utilities with SAP S/4HANA - ", "").replace("Integrate Service Cloud Utilities Master Data with SAP S/4HANA", "Master Data")
    rows.append([r[1], (r[5] or "").replace("su_c4c_v2_contracts_get", "isu_c4c_v2_contracts_get").replace("iisu", "isu"), comm])
table(["Integration flow", "S/4 service / interface", "Communication configuration"], rows, [3.0, 2.6, 1.4], size=7)

doc.add_heading("Appendix B – Interface Inventory (Attachment A §1.7)", 1)
table(["#", "Interface", "Dir.", "Domain", "Disposition", "Target"],
      [[r[0], r[3], str(r[5]).split()[0], r[7], r[8].replace("Re-platform – Integration Suite / SCv2", "Re-platform").replace("Replace – S/4 standard", "S/4 standard").replace("Replace – CDS / Fiori analytics", "CDS / Fiori"), (r[9] or "")[:140]] for r in sorted(iface, key=lambda x: x[0])],
      [0.3, 1.55, 0.68, 1.0, 0.8, 2.67], size=6.8)

doc.add_heading("Appendix C – Front-Office Custom Objects: Disposition and SCv2 Mapping", 1)
body("Every front-office object from the RICEFW register with its disposition and the SCv2 process (x.y) or development (SC-…) that takes over its requirement. A dash means the object has no front-office successor (for example CRM middleware tools).")
short = {"Retire": "Retire", "Replace – S/4 standard": "S/4 standard", "Replace – CDS / Fiori analytics": "CDS / Fiori",
         "Re-platform – Integration Suite / SCv2": "Re-platform", "Review in fit-to-standard": "Review"}
table(["#", "Type", "Custom object", "Domain", "Disposition", "SCv2 mapping"],
      [[k, str(r[1])[:1], r[3], r[7], short.get(r[8], r[8]), ", ".join(sorted(LEG_MAP.get(k, []))) or "–"] for k, r in sorted(FO.items())],
      [0.35, 0.35, 2.5, 1.35, 0.8, 1.65], size=6.8)

doc.save(OUT)
print(OUT)
print("processes", len(all_l3), dict(ful), "devs", len(DEVS), "fo", n_fo, dict(disp), "iface", len(iface), "SL", sl_rows, "svc", len(svc), "cc", dict(cc))
