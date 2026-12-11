# -*- coding: utf-8 -*-
"""NNWW - SAP Service Cloud V2: Case Management Scope and Extensibility Design
(case types, resolution techniques, configuration, extensions; extensibility for
Move-in, Move-out, Premise, Service Order, Contract Account, Business Partner).

Usage: python build_nnww_scv2_case_mgmt_extensibility.py
"""
import os, sys, collections
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2")
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Case_Management_and_Extensibility_Design_v1.2.docx")
os.makedirs(FIG, exist_ok=True)

# ================================================================= figure: resolution paths
TXT = "#1C1F1D"
fig, ax = plt.subplots(figsize=(15, 7.8), dpi=170)
ax.set_xlim(0, 15); ax.set_ylim(-0.6, 7.2); ax.axis("off")
ax.text(0.1, 7.1, "Figure 1 – NNWW case lifecycle and resolution techniques in SAP Service Cloud V2", fontsize=11.5,
        fontweight="bold", color=TXT, va="top")


def bx(x, y, w, h, t, b="", fc="#E8F4EC", ec="#1B8A4C", fs=7.6, tfs=8.6):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.08", fc=fc, ec=ec, lw=1.4))
    ax.text(x + w / 2, y + h - 0.1, t, ha="center", va="top", fontsize=tfs, fontweight="bold", color=TXT)
    if b:
        ax.text(x + 0.1, y + h - 0.4, b, ha="left", va="top", fontsize=fs, color=TXT, linespacing=1.25)


def ar(x1, y1, x2, y2, lab=None, c="#3D4A42"):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="->", mutation_scale=11, color=c, lw=1.2, shrinkA=2, shrinkB=2))
    if lab:
        ax.text((x1 + x2) / 2, (y1 + y2) / 2 + 0.12, lab, ha="center", fontsize=7, color=c,
                bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none"))


bx(0.1, 4.6, 2.3, 1.9, "Contact / trigger", "Phone (CTI) · e-mail · chat\nSEW portal exception\nS/4 event (BPEM, AMI\nalert, order status)\nCityworks / third party", "#F1F2F1", "#6B716D")
bx(2.8, 4.6, 2.4, 1.9, "Resolve at first contact?", "Customer Hub standard\naction completes the\nrequest (payment plan,\nbill copy, move, read)\n→ interaction only (R1)", "#FDF3E3", "#C07A12")
bx(2.8, 1.3, 2.4, 2.6, "Create case", "Case type + category\n(catalog, up to 4 levels;\nML suggestion for e-mail)\n→ service level by rule\n→ routing to team /\n   employee by rule\n→ status schema", "#E8F4EC", "#1B8A4C")
ar(2.4, 5.55, 2.8, 5.55)
ar(4.0, 4.6, 4.0, 3.9, "no")
ax.text(4.0, 6.62, "yes → interaction only, no case", fontsize=7.2, color="#C07A12", ha="center")
paths = [
    ("R2 Guided case flow", "Phases and steps; S/4 action from\nthe Customer Hub inside the case"),
    ("R3 Approval", "Approval step (adjustment, write-off,\ndeposit waiver); S/4 posting after"),
    ("R4 Back-office hand-off", "Mashup / deep link to S/4 Fiori;\nstatus Z1 pending back office"),
    ("R5 Field dispatch", "SCv2 service order → S/4 MSO → PM\n→ Clevest; status Z2; status back"),
    ("R6 Third party / regulatory", "HRSD, JCSA, York, regulator;\nstatus Z6 / Z7; regulatory SLA"),
    ("R7 Parent–child incident", "Main break: parent case + subcases;\nsubcases complete with parent"),
    ("R8 Automated", "Autoflow or S/4 event completes\nthe case (e.g. reconnect confirmed)"),
]
y0 = 6.55
step_h, gap = 0.78, 0.9
for i, (t, b) in enumerate(paths):
    y = y0 - i * gap
    bx(5.9, y - step_h, 3.4, step_h, t, b, "#E6EEF7", "#2F5F8F", fs=6.8, tfs=7.8)
    ar(5.2, 2.6, 5.9, y - step_h / 2)
bx(9.9, 2.2, 2.4, 3.2, "Communicate", "E-mail template from\ncase · letter request\n(D3 / D7) · callback\nactivity · timeline entry\n· SLA escalation to\nsupervisor (autoflow)", "#F3F8E8", "#6E9F2A")
bx(12.6, 2.2, 2.3, 3.2, "Complete & close", "Resolution notes +\nreason code · status 05\nCompleted → 06 Closed\n· feedback step sends\nsurvey · analytics:\nSLA and escalation\nmetrics", "#E8F4EC", "#1B8A4C")
for i in range(7):
    y = y0 - i * gap - step_h / 2
    ar(9.3, y, 9.9, 3.8)
ar(12.3, 3.8, 12.6, 3.8)
ax.text(7.5, -0.45, "R1–R8 are the NNWW resolution techniques used in the case-type catalogue (§2.2). Statuses Z1–Z7 are NNWW status dictionary entries (§2.4).",
        ha="center", fontsize=7.8, color=TXT, style="italic")
fig.savefig(os.path.join(FIG, "fig_case_resolution.png"), bbox_inches="tight", facecolor="white")
plt.close(fig)

# ================================================================= data
CASE_TYPES = [
    # code, name, categories (L2 examples), triggers, resolution, schema, SLA, team, S/4 link
    ("ZBIL", "Billing inquiry", "Bill explanation, estimated bill, rates and charges, sewer / solid-waste charges, paperless bill", "Phone, e-mail, chat, portal", "R1, R2", "ZA", "SL-STD", "Customer Service Center → Billing", "Invoices, bill amount, consumption (federated)"),
    ("ZHBL", "High bill / usage investigation", "High bill, leak suspected, continuous flow, estimated read dispute", "Phone, e-mail, AMI alert", "R2, R4, R5", "ZF", "SL-STD", "Billing; Metering & AMI", "Consumption, AMI ping / on-demand read, Sentryx usage mashup"),
    ("ZADJ", "Bill adjustment and credit request", "Leak adjustment, frozen pipes, cross-meter, no-basis, courtesy credit", "Phone, e-mail, from ZHBL", "R3, R2", "ZA", "SL-FIN", "Billing (approver: Billing supervisor)", "Invoice reversal / rebill, manual posting (isu_c4c_v2_invoices, _manual_posting)"),
    ("ZPAY", "Payment and arrangement", "Missing / misapplied payment, returned payment, promise to pay exception, instalment plan, PromisePay enrolment", "Phone, IVR hand-off, e-mail", "R1, R2, R4", "ZA", "SL-STD", "Credit & Collections", "Payments, promise to pay, instalment plan, returns"),
    ("ZCOL", "Collections and disconnection", "Disconnection dispute, reconnection request, critical-need / medical hold, weather hold, deposit dispute", "Phone, walk-in, S/4 event", "R2, R3, R8", "ZA", "SL-URG (reconnect) / SL-STD", "Credit & Collections", "Dunning, disconnection documents, locks, AMI remote reconnect"),
    ("ZMOV", "Move request exception", "Portal move failed, bankruptcy move-in, hydrant account, landlord / owner, deceased customer, backdated move", "SEW portal event, phone, e-mail", "R2, R4", "ZA", "SL-STD", "Customer Service Center", "Move (isu_c4c_v2_move), owner allocation (S/4 deep link)"),
    ("ZACC", "Account maintenance", "Name change, ownership proof, identification, mailing address, authorised party, language", "Phone, e-mail, walk-in", "R1, R2", "ZA", "SL-STD", "Customer Service Center", "BP, contract account, bank data"),
    ("ZMTR", "Meter and AMI issue", "No reads, stopped meter, tamper alert, meter test request, register mismatch, AMI communication", "Phone, AMI alert (S/4 event)", "R2, R5, R8", "ZF", "SL-FLD", "Metering & AMI", "Device, meter reads, AMI ping, BPEM, service order"),
    ("ZFLD", "Field service request", "Leak at meter, turn-on / turn-off request, low pressure, curb stop, meter box, access issue", "Phone, e-mail, chat", "R5", "ZF", "SL-FLD / SL-URG", "Field Services dispatch", "SCv2 service order → S/4 maintenance service order → PM order → Clevest"),
    ("ZWQL", "Water quality complaint", "Taste / odour, discoloured water, pressure-related quality, lead / LCRR inquiry", "Phone, e-mail", "R5, R6", "ZR", "SL-URG / SL-REG", "Water Quality", "S/4 notification → Clevest; LCRR data"),
    ("ZBKF", "Backflow and cross-connection", "Test due / overdue, test result dispute, device registration, letter inquiry", "Phone, e-mail, letter response", "R2, R4", "ZR", "SL-STD / SL-REG", "Cross-Connection Control", "S/4 EAM backflow data (deep link)"),
    ("ZNSV", "New service and construction", "New connection, meter size change, service upgrade, temporary / hydrant meter", "Phone, e-mail, Cityworks", "R4, R5", "ZF", "SL-STD", "Engineering / New Service", "Connection object; chargeable SCv2 service order (new connection) → S/4 → Cityworks"),
    ("ZTPJ", "Third-party jurisdiction", "HRSD sewer billing dispute, JCSA usage, York County cut-off, third-party reconnect", "Phone, third-party request", "R6, R4", "ZR", "SL-STD", "Billing; Credit & Collections", "Third-party disconnection documents (S/4)"),
    ("ZCMP", "Complaint and compliment", "Service complaint, employee conduct, escalated / executive complaint, compliment (thank-you letter)", "Phone, e-mail, chat, letter", "R2, R3", "ZR", "SL-STD / SL-REG", "Supervisors", "Letter request (D3 / D7)"),
    ("ZINC", "Main break / service interruption", "Main break, no water, planned outage inquiry", "Phone, Cityworks", "R7, R5", "ZF", "SL-URG", "Field Services dispatch", "Cityworks work order; parent–child cases"),
    ("ZBPM", "Back-office exception follow-up", "BPEM escalation needing customer contact (billing outsort, implausible read, move-in without meter)", "S/4 event (D4)", "R4, R8", "ZA", "SL-STD", "Billing; Metering & AMI", "BPEM case (isu_c4c_v2_bpem, notes)"),
]
RES = [
    ("R1", "First-contact resolution (no case)", "Agent completes the request with a Customer Hub standard action (payment plan, promise to pay, bill copy, move, meter read, paperless). The interaction is logged on the timeline; no case is created.", "Standard"),
    ("R2", "Guided case flow", "Case-type phases and steps (to-do, input, assignment) lead the agent; S/4 changes are made from the Customer Hub inside the case; knowledge articles and AI summary support the agent.", "Configuration"),
    ("R3", "Approval-controlled resolution", "Approval step routes the request (adjustment, write-off, deposit waiver, courtesy credit) to the approver; posting in S/4 only after approval; approval history on the case.", "Configuration + D9"),
    ("R4", "Back-office hand-off to S/4", "Mashup step or deep link opens the S/4 Fiori app (owner allocation, BPEM processing, implausible read, backflow); case status Z1 Pending back office until done.", "Configuration"),
    ("R5", "Field dispatch", "Agent creates an SCv2 service order from the case; SAP's integration replicates it to an S/4 maintenance service order, which generates the PM order Clevest executes; order status returns to the SCv2 service order and autoflow moves the case to Z2 / Z5.", "Standard (utilities extension)"),
    ("R6", "Third-party / regulatory coordination", "Case waits on HRSD, JCSA, York County or a regulator; statuses Z6 / Z7; regulatory service level; letters and evidence as attachments.", "Configuration"),
    ("R7", "Parent–child mass incident", "One parent case per main break or outage; each affected customer gets a subcase; relationship setting completes subcases with the parent.", "Configuration"),
    ("R8", "Automated resolution", "Autoflow or an S/4 event completes the case (e.g., remote reconnect confirmed, AMI alert cleared, order completed) and sends the customer notice.", "Configuration + D4"),
]
STATUS = [
    ("01", "Open", "Open", "Processor action", "Standard"),
    ("02", "In Process", "In process", "Processor action", "Standard"),
    ("04", "Customer Action", "In process", "Requestor action", "Standard – waiting for customer documents or reply"),
    ("Z1", "Pending Back Office", "In process", "Processor action", "S/4 work in progress (R4)"),
    ("Z2", "Field Order Created", "In process", "Processor action", "S/4 order sent to Clevest (R5)"),
    ("Z3", "Pending Approval", "In process", "Processor action", "Approval step open (R3)"),
    ("Z5", "Field Work Completed", "In process", "Processor action", "Order confirmed; agent to verify and communicate"),
    ("Z6", "Regulatory Review", "In process", "Processor action", "Water quality, LCRR, formal complaint (R6)"),
    ("Z7", "Awaiting Third Party", "In process", "Requestor action", "HRSD / JCSA / York / other agency (R6)"),
    ("05", "Completed", "Completed", "Requestor action", "Standard – resolution given"),
    ("06", "Closed", "Closed", "Not assigned", "Standard – cannot be reopened"),
]
SLAS = [
    ("SL-STD", "Standard", "Initial review 1 business day; resolution 5 business days", "NNWW business calendar, Mon–Fri office hours"),
    ("SL-FIN", "Financial with approval", "Initial review 1 business day; resolution 10 business days", "Business calendar"),
    ("SL-FLD", "Field", "Response 4 business hours; resolution 3 business days", "Business calendar"),
    ("SL-URG", "Urgent / safety", "Response 1 hour; resolution 4 hours", "24 × 7 calendar"),
    ("SL-REG", "Regulatory", "Milestones set by regulation or City policy", "Per regulation – NNWW to define"),
]
CONFIG = [
    ("Case types", "Settings › Cases › Case Types (copy SAP 'Sample'; Z code, ≤4 characters)", f"{len(CASE_TYPES)} case types with phases, steps, preconditions, number range, catalog, relationship settings"),
    ("Service catalog / categories", "Settings › Service Categories › catalogs for cases (assign while case type is draft)", "Category tree up to 4 levels per case type"),
    ("Status dictionary and schemas", "Settings › Cases › Status Dictionary Entries / Status Schemas", "Z1–Z7 entries; schemas ZA (standard), ZF (field), ZR (regulatory)"),
    ("Priorities", "Settings › Cases › Priorities", "Colours for the four priority codes"),
    ("Party schema", "Settings › Cases › Party Schema", "Processor (40) and service team (28) consistent with routing"),
    ("Service levels", "Settings › Cases › Service Levels", "5 service levels; calendars; separate definitions per priority (attribute-specific SLA not supported)"),
    ("Service level determination", "Settings › Cases › Service Level Determination (rules table, ≤15 columns)", "Rules by case type, category, priority, channel"),
    ("Routing", "Settings › Cases › Case Routing to Team / to Employee", "Rules by case type, category, division, language, account class"),
    ("Channels", "Inbound e-mail channels; chat; CTI provider (live activity)", "Shared mailboxes → case type determination; CTI widget"),
    ("Autoflow", "Settings › Autoflow (≤50 rules per entity)", "SLA escalation, customer e-mails, timeline events, survey on completion"),
    ("Approvals", "Settings › Approval", "Adjustments, write-off requests, deposit waivers, courtesy credits"),
    ("E-mail templates and surveys", "Settings › Emails; Surveys", "Acknowledgement, status update, resolution, survey"),
    ("Knowledge base", "Settings › Knowledge Base provider", "NNWW articles (SAP Build Work Zone or generic provider)"),
    ("AI features", "Settings › Machine Learning / Generative AI", "Case categorisation and case-type determination for e-mail; business information extraction; summaries (AI Units)"),
    ("Page layouts and dynamic rules", "Extensibility › Page Layouts; Dynamic Property Rules", "Role-based layouts for CSR, billing, collections, metering, supervisor"),
    ("Case auto-creation monitoring", "Settings › Cases › Case Auto Creation Monitoring", "Reprocess failed e-mail-to-case"),
]
CASE_EXT = [
    ("Extension fields on Case (≈15)", "No-code extension", "Contract account, premise, installation, division (water / sewer / solid waste), S/4 order no. and status, BPEM case no., meter / device no., AMI alert type, adjustment amount and reason, jurisdiction, regulatory flag, letter type, callback date", "Extension (config)"),
    ("Validations on Case", "No-code extension (custom logic, ≤20 per entity)", "Adjustment amount and reason mandatory for ZADJ; premise mandatory for ZFLD / ZWQL / ZMTR; block completion while S/4 order open", "Custom logic (config)"),
    ("Determinations on Case", "No-code extension (≤10 per entity)", "Priority from category and critical-need alert; regulatory flag from category; division from premise", "Custom logic (config)"),
    ("External hook on Case", "Development (endpoint as Integration Suite iFlow)", "Pre-hook to check S/4 open orders / BPEM for the premise before save; post-hook warning messages", "Custom logic (config)"),
    ("Autoflow rules", "Configuration", "SLA breach → supervisor notification; completion → e-mail + survey; category change → re-route; timeline events", "Config"),
    ("Mashup steps", "Configuration", "S/4 Fiori deep links (BPEM, owner allocation, backflow, service orders); Sentryx usage", "Mashup (config)"),
    ("Service order from case", "Standard + development", "SCv2 service order from ZFLD, ZWQL, ZMTR, ZNSV, ZINC → S/4 maintenance service order → PM order; utilities extension iFlows map premise, installation, device", "Standard integration"),
    ("S/4 events to case", "Development", "BPEM escalation, AMI alert, portal move exception, instalment-plan deactivation create / update cases (service-order status arrives through the standard integration)", "D4"),
    ("Letter request", "Development", "'Request letter' from ZADJ, ZHBL, ZCMP, ZBKF", "D3 / D7"),
    ("Interaction history migration", "Development (conversion)", "24 months of CRM interaction records to SCv2 timeline", "Data migration"),
]
FLOWS = [
    ("ZHBL High bill / usage investigation", [
        ("1 Information gathering", "Input: bill period, customer statement · To-do: verify identity · Mashup: Sentryx hourly usage"),
        ("2 Analysis", "To-do: compare billed consumption (12 cycles) · Assignment: set category (leak / read / rate) · Autoflow: on-demand AMI read request"),
        ("3 Resolution", "Branch: adjustment → create ZADJ subcase (R3) · field check → S/4 order (R5) · explanation only → To-do"),
        ("4 Communication", "Letter request (high-bill follow-up) · e-mail template · Feedback step (survey)"),
    ]),
    ("ZADJ Bill adjustment and credit", [
        ("1 Request", "Input: adjustment reason, amount, period · Validation: amount and reason mandatory"),
        ("2 Approval", "Approval step (threshold by amount) · status Z3 Pending Approval"),
        ("3 Posting", "Invoice reversal / rebill or manual posting from Customer Hub (S/4) · note with document number"),
        ("4 Close", "Letter (adjustment letter) · Completed → Closed"),
    ]),
    ("ZFLD Field service request", [
        ("1 Triage", "Input: problem, access notes, safety · Determination: priority and service level"),
        ("2 Dispatch", "Create SCv2 service order from the case (replicated to S/4 → PM → Clevest) · status Z2 Field Order Created"),
        ("3 Field work", "Service-order status from S/4; autoflow sets Z5 Field Work Completed"),
        ("4 Close", "To-do: verify outcome with customer · e-mail · Completed"),
    ]),
    ("ZWQL Water quality complaint", [
        ("1 Intake", "Input: symptom, location, sample request · regulatory flag determined"),
        ("2 Investigate", "SCv2 service order (water-quality visit) → S/4 → Clevest · status Z6 Regulatory Review"),
        ("3 Resolve", "Result recorded; follow-up letter if required"),
        ("4 Close", "Supervisor To-do for regulatory cases · Completed"),
    ]),
    ("ZCOL Disconnection dispute / reconnect", [
        ("1 Verify", "Customer Hub: dunning, disconnection document, payments · critical-need alert check"),
        ("2 Decide", "Approval step for hold / waiver (R3) · promise to pay if applicable"),
        ("3 Execute", "AMI Remote Reconnect (standard) or field order · autoflow completes on confirmation (R8)"),
        ("4 Close", "E-mail / letter · Completed"),
    ]),
    ("ZMOV Move request exception", [
        ("1 Review", "Portal or agent move error; bankruptcy / hydrant / owner / deceased category"),
        ("2 Correct", "Guided move from Customer Hub, or S/4 deep link (owner allocation, mass move)"),
        ("3 Confirm", "Service order / valve status via D4 · customer e-mail"),
    ]),
]

LAYERS = [
    ("L1", "Configuration and adaptation", "Page layouts and assignment rules, dynamic property rules (mandatory / read-only / hidden by condition), code lists and restrictions, hide / show standard tabs"),
    ("L2", "Extension fields", "Up to 150 fields per root entity and 30 per child entity; up to 100 codes per code list; max 10 searchable fields; data types string, code, number, amount, date, boolean, e-mail, URI"),
    ("L3", "Custom logic", "Validations (≤20 per entity), determinations (≤10 per entity), external pre / post hooks; restricted availability – requested by support ticket; supported entities include Case, Account, Individual Customer, Contract Account, Premise, Move Integration Service, Service Order, Registered Product"),
    ("L4", "Autoflow and approvals", "Event rules (≤50 per entity) for notifications, field updates, e-mails, timeline events; scheduled autoflow; approval routing"),
    ("L5", "UI extensions", "HTML / URL / web-component mashups, custom tabs and buttons, custom services (≤30, of which ≤15 entity-based)"),
    ("L6", "Integration exits", "Custom Exit (asynchronous replication) and Request / Response Exits (synchronous services) on SAP iFlows via ProcessDirect; S/4 proxy extension; never edit SAP iFlows"),
    ("L7", "S/4 enhancements", "Released enhancement spots and BAdIs in the isu_c4c_v2 layer, BRFplus decision services, S/4 flexible workflow"),
]
MATRIX = [  # object, L1..L7
    ("Move-in", "✓", "✓", "✓ Move Integration Service", "✓", "✓", "✓ Create / Simulate Move", "✓ ES_ISU_C4C_MOVE_EDIT; BRFplus"),
    ("Move-out", "✓", "✓", "✓ Move Integration Service", "✓", "✓", "✓ Create / Edit Move", "✓ ES_ISU_C4C_MOVEOUT_EDIT; BRFplus"),
    ("Premise", "✓", "✓", "✓ Premise", "✓", "✓", "✓ Premise replication + services", "✓ ES_ISU_C4C_PREMISE, ES_DEVICE_DATA, consumption points, BAdI ISU_C4C_V2_TECH_OBJS_REPL"),
    ("Service Order", "✓", "✓ header only", "✓ Service Order", "✓", "✓", "✓ SAP service-order iFlows: extensibility + utilities application extension", "S/4HANA Service: MSO → PM order mapping (configuration)"),
    ("Contract Account", "✓", "✓", "✓ Contract Account", "✓", "✓", "✓ CA replication + Financials / Common", "✓ DRF / FQEVENT outbound; alerts FM"),
    ("Business Partner", "✓", "✓ Account / Individual Customer", "✓ Account, Individual Customer, address, relationship", "✓", "✓", "✓ BP replication (both directions)", "✓ DRF outbound; ISU_C4C_V2_BP_UTIL_DATA"),
]
OBJECTS = [
    ("Move-in", "Guided move-in: who / where / when, services per division with move-in reading and rate category, existing or new contract account, security deposit (calculate or waive), joint invoicing, mailing address, notes, terms and conditions; dry-run checkpoints call S/4 at every step; move-in date change and reversal.",
     [
        ("Service-order determination and AMI valve", "L7", "BRFplus Z_CS_MOVE_SO_DET in S/4 move processing: turn-on / install-meter / hydrant; AMI connection-status change for Sentryx meters", "D1"),
        ("NNWW move validations (open orders, bankruptcy, deposit, backdating)", "L7 + L6", "S/4 BRFplus validations returned in dry-run through the Simulate Move request / response exit", "D1"),
        ("Owner / tenant, ID verified, critical-need, paperless, language", "L2 + L6", "Extension fields on the move entity mapped to S/4 via request exit (and to BP / CA)", "Extension (config)"),
        ("Mandatory fields by customer type", "L1 + L3", "Dynamic property rules and validations on Move Integration Service", "Custom logic (config)"),
        ("Sewer and solid-waste services visible", "L6 / L7", "Only division categories 01, 02, 03, 91 are shown – response exit or S/4 determination if sewer / solid waste use other categories", "G13 (contingent)"),
        ("Mailing-address logic", "L7", "Enhancement point EHP_ISU_C4C_ADDRESS_LOGIC_MI (spot ES_ISU_C4C_MOVE_EDIT)", "G14 (contingent)"),
        ("Deposit rules (credit / bankruptcy / waiver approval)", "L7 + L4", "S/4 security-deposit determination; SCv2 approval for waiver", "D1, D9"),
     ],
     "Hydrant, bankruptcy and mass moves; owner allocation (landlord agreements) – S/4 back office via deep link."),
    ("Move-out", "Guided move-out for active customers: final readings (estimate, validate, override, reset), forwarding mailing address, move-out date change and reversal; transfer with automatic security-deposit transfer.",
     [
        ("Turn-off / valve-close determination", "L7", "BRFplus Z_CS_MOVE_SO_DET move-out rules; AMI disconnect for Sentryx meters", "D1"),
        ("Final-account payment method and dunning procedure", "L7", "S/4 determination at move-out (replaces #373 and workflow #75)", "D1"),
        ("Forwarding-address logic", "L7", "Enhancement point EHP_ISU_C4C_ADDRESS_LOGIC_MO (spot ES_ISU_C4C_MOVEOUT_EDIT)", "G14 (contingent)"),
        ("Landlord revert to owner", "—", "Standard S/4 owner allocation – no build", "Config"),
        ("Deceased / bankruptcy move-out reasons", "L2 + L3", "Extension field move-out reason + validation", "Extension + custom logic (config)"),
     ],
     "Mass move-out and force move-out administration in S/4 (force-out visibility via feature switch)."),
    ("Premise", "Header with alerts and service status per division; customers (active, moving in / out, inactive) and owner; moving in & out card with reversal; services card (billed consumption, next read, service-order count, implausible reads); 12-cycle consumption with GenAI summary; meter reading entry; AMI ping and remote reconnect; disconnection documents (view).",
     [
        ("Hydrant flag, backflow device, LCRR service-line material, access notes, jurisdiction (HRSD / JCSA / York), critical customer", "L2 + L6 + L7", "Extension fields replicated with premise: proxy extension of Premise_ConnOBJ (namespace http://sap.com/xi/C4CS4/IS-UT), BAdI ISU_C4C_V2_TECH_OBJS_REPL, custom exit", "Extension (config)"),
        ("Sentryx AMI flag and device data", "L7", "Enhancement point EHP_ISU_C4C_DEVICE_AMI (spot ES_DEVICE_DATA); reconnect derivation EHP_ISU_C4C_AMI_RECONNECT_DER (spot ES_ISU_C4C_PREMISE)", "Removed (AMI)"),
        ("Additional meter-reading reasons", "L7", "Code list beyond 02 / 09 / 10", "Config (reason codes)"),
        ("Hourly usage and leak view", "L5", "Read-only Sentryx mashup on the Services tab", "Mashup (config)"),
        ("Premise address format", "L7", "CL_ISU_C4C_V2_OBJECT_ADDRESS methods PREMISE_ADDRESS / CONNECTION_OBJECT_ADDRESS", "G10"),
        ("Consumption comparison (optional)", "L7", "EHP_ISU_C4C_CONSUMPT_COMPARE, EHP_ISU_C4C_TEMPERATURE_GET, EHS_ISU_C4C_BILLED_CONSUMPTION", "Optional"),
     ],
     "Technical master data maintenance (connection object, device location, devices) stays in S/4; premise is read-only in SCv2 apart from extension fields."),
    ("Service Order", "SCv2 service orders (enabled by incident CEC-CRM-SRVO) are created from the worklist or agent desktop and replicate bidirectionally with S/4HANA Service: SCv2 → S/4 through API_SERVICE_ORDER_SRV, S/4 → SCv2 through ServiceOrderNotification_Out, with an extensibility iFlow and a 'Support for Utilities' application-extension hook. From S/4HANA 2023 onwards (so in the S/4HANA 2025 target), SAP's Maintenance Service for Utilities turns the replicated maintenance service order (MSO1 / MSI1) into a PM order by order-type mapping and bills chargeable items through FI-CA. Configuration: order types, priorities, user status, item categories, rejection reasons, party schema, value mappings; header extension fields; custom logic.",
     [
        ("Premise, installation, device and connection object on the order", "L2 + L6", "Header extension fields mapped in the extensibility / application-extension iFlows to the S/4 reference objects", "Standard integration + extension (config)"),
        ("Order type → S/4 item category → PM order type", "L7 (configuration)", "Value mapping in SCv2; MSO1 / MSI1 item categories and order-type mapping to NNWW PM order types in S/4", "Config"),
        ("Validations: premise mandatory, no duplicate open order per premise and type", "L3", "Custom logic on the Service Order entity", "Custom logic (config)"),
        ("Order status to the case and customer", "L4", "Autoflow on service-order status updates the originating case (Z2 / Z5) and e-mails the customer", "Config"),
        ("Chargeable work (new connection, meter test fee, hydrant meter)", "L7", "Service products replicated from S/4; billing from the maintenance service order to FI-CA", "Config"),
        ("S/4-generated orders for a premise", "L5", "Service-order count on premise card (standard) + deep link to the S/4 order list", "Mashup (config)"),
     ],
     "System-generated orders (move determination, AMI disconnect / reconnect, dunning, periodic meter replacement), PM order execution, scheduling and completion stay in S/4 and Clevest. Items cannot be changed after replication (delete and re-add); pricing and warranty webhook values are recalculated in S/4."),
    ("Contract Account", "Header (alerts, amount due, credit worthiness, collective CA, deposit, invoice delivery and fixed address editable); central cards (open items, budget billing, disconnection documents, payment / instalment plans, promise to pay, dunning, invoices, cases, contracts, correspondence); Financials, Locks, Payment Arrangements, Bank Data and Exceptions tabs; new CA inside moves; stand-alone creation via CAA1 GUI mashup.",
     [
        ("Bankruptcy status, collection strategy, PromisePay enrolled, third-party flag, deposit-waiver reason", "L2 + L6 + L7", "Extension fields replicated from S/4 contract account (DRF_0036 outbound + custom exit)", "Extension (config)"),
        ("NNWW alerts with priority (critical need, bankruptcy, PromisePay, returned payment)", "L7 + L6", "S/4 alert function module from ISU_C4C_V2_ALERTS_GET + iFlow", "G12"),
        ("Charge / credit approval", "L4 + L7", "SCv2 approval or S/4 flexible workflow before manual posting", "D9"),
        ("Validations on CA edits (paperless needs e-mail)", "L3", "Validation on Contract Account entity", "Custom logic (config)"),
        ("Stand-alone CA creation UX", "L5", "Keep CAA1 mashup or create CA only in move / transfer wizard (recommended)", "Decision"),
     ],
     "Mass contract-account changes, dunning procedure maintenance and interest keys stay in S/4."),
    ("Business Partner", "Accounts and individual customers with contacts, addresses, relationships and identification replicated both ways with S/4 (DRF 986_3); utilities entities on accounts and individual customers (ISU_C4C_V2_BP_UTIL_DATA, Note 3683175); consent and communication permissions.",
     [
        ("USPS-validated addresses", "L6 / L7", "Address validation on create / change (Integration Suite service)", "G10"),
        ("Language, critical-need contact, authorised party, landlord–tenant relationship", "L2 + L6", "Extension fields and relationship types replicated in BP integration", "Extension (config)"),
        ("Identification without sensitive data", "L1 + L3", "Masked identification fields; validation blocks full SSN entry", "Custom logic (config)"),
        ("Duplicate check before create", "L3", "Validation / external hook against S/4 BP search", "Custom logic (config)"),
     ],
     "CVI conversion of 357,078 customers is a prerequisite; BP roles, tax jurisdiction and mass maintenance stay in S/4."),
]
NEW_DEVS = [
    ("SC-X04", "X", "Case and object custom logic", "Validations, determinations and one external hook (Integration Suite endpoint) on Case, Move Integration Service, Contract Account, Individual Customer / Account", "Medium"),
    ("SC-E06", "E", "Sentryx AMI determination in premise / device views", "EHP_ISU_C4C_DEVICE_AMI and EHP_ISU_C4C_AMI_RECONNECT_DER so AMI features and remote reconnect work for Sentryx meters", "Low"),
    ("SC-E07", "E", "Move mailing / forwarding address logic", "EHP_ISU_C4C_ADDRESS_LOGIC_MI / _MO for NNWW mailing-address rules (only if standard defaults don't fit)", "Low"),
]

# ================================================================= document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Case Management and Extensibility Design", "v1.2  |  11 December 2026")
D.title("Case Management and Extensibility Design", "SAP Service Cloud Version 2 – case types, resolution techniques, configuration and extensions; extensibility for Move-in, Move-out, Premise, Service Order, Contract Account and Business Partner",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Case Management and Extensibility Design"],
    ["Version / date", "v1.2 – 11 December 2026 – draft for fit-to-standard workshops"],
    ["Change in v1.2", "Development references restated on the master list D1–D9, G10–G12 (Inventory and Disposition v2.1, Development Register v1.0): S/4 alert logic G12, letters D3 / D7, S/4 events to cases D4, move defaults D1, approvals D9, address validation G10; extension fields, custom logic and mashups are configuration (no development ID); divisions in moves and move address logic are contingent (G13 / G14); Sentryx AMI determination removed (AMI outside the SvC scope). Case types, service levels and priorities per Configuration Guide v1.4"],
    ["Change in v1.1", "Field dispatch (R5) now uses an SCv2 service order created from the case and replicated to an S/4HANA maintenance service order that generates the PM order executed in Clevest; Service Order extensibility (§3) rewritten; aligned with Functional Scope by Model v1.1 and Solution Design v1.1"],
    ["Parent document", "NNWW SCv2 Solution Design – Processes, Developments, Integration v1.2; Development Register v1.0 (master list D1–D9, G10–G12)"],
    ["SAP sources", "Solution Guide for SAP Service Cloud Version 2 (Jan 2026) – Cases, Extensibility, Service Orders, Autoflow; SAP Service Cloud Version 2, Add-On for Utilities (Jan 2026); SAP SCv2 Utilities Integration with S/4HANA (Jan 2026); SAP SCv2 Integration Guide for SAP S/4HANA (Sep 2026); SAP S/4HANA Maintenance Service for Utilities cookbook (S/4HANA 2023 reference edition, applied to the S/4HANA 2025 target)"],
    ["NNWW sources", "RFP and Attachment A (volumes, processes, custom objects); RICEFW Disposition Register v1.0"],
    ["Status of values", "Case types, statuses, service levels and teams are proposals for workshop confirmation; SAP limits and object names are from the SAP guides"],
], [1.5, 5.5], size=8.5)

D.h("1. Summary", 1)
D.table(["Topic", "Scope"], [
    ["Case types", f"{len(CASE_TYPES)} NNWW case types (Z-codes) covering billing, adjustments, payments, collections, moves, account maintenance, meters / AMI, field service, water quality, backflow, new service, third parties, complaints, main breaks and back-office exceptions"],
    ["Resolution techniques", f"{len(RES)} techniques (R1–R8): first-contact resolution without a case, guided case flow, approval, back-office hand-off to S/4, field dispatch, third-party / regulatory coordination, parent–child incidents, automated resolution"],
    ["Configuration", f"{len(CONFIG)} configuration areas: case types and flows, catalogs, 7 custom statuses in 3 schemas, 5 service levels with determination rules, routing, channels, autoflow, approvals, e-mail templates, surveys, knowledge, AI"],
    ["Case extensions", f"{len(CASE_EXT)} extension items: ≈15 case extension fields, validations, determinations, one external hook, S/4 order creation and event updates, letter request, history migration"],
    ["Object extensibility", "Seven layers (configuration, extension fields, custom logic, autoflow, UI extensions, integration exits, S/4 enhancements) mapped to Move-in, Move-out, Premise, Service Order, Contract Account and Business Partner, with the NNWW extensions each object needs"],
    ["Development IDs", "Builds referenced from the master list (D1, D3 / D7, D4, D9, G10, G12); case and object custom logic is configuration; move address logic contingent (G14); Sentryx AMI determination removed"],
], [1.6, 5.4], size=8.5)
D.body("A case is created only when the request cannot be completed at first contact with a Customer Hub action, or when it needs back-office work, field work, an approval, a third party or regulatory tracking. Everything else is an interaction on the timeline. This keeps case volume meaningful: of about 9,600 calls a month, most balance, payment, arrangement and move requests are standard first-contact actions.", bold_lead="Case principle.")

D.h("2. Case Management Scope", 1)
D.h("2.1 SAP case capability used", 2)
for lead, txt in [
    ("Case types:", "copied from SAP's Sample case type, Z-code up to 4 characters; each type has general settings, a case flow of phases and steps, relationship settings (main / subcase completion), additional features (business document) and feature settings."),
    ("Step types:", "To-Do, Autoflow, Approval, Mashup, Feedback (survey by e-mail), Input (case fields in the flow) and Assignment (automatic field updates); steps can have preconditions and be mandatory."),
    ("Statuses:", "standard 01 Open, 02 In Process, 04 Customer Action, 05 Completed, 06 Closed (closed cannot be reopened); custom Z / Y entries with lifecycle and assignment status, grouped in status schemas."),
    ("Service levels:", "milestones for initial review, response, resolution and completion with working calendar, time zone and hours; determination rules assign them. Attribute-specific service levels are not supported, so priorities need separate definitions."),
    ("Routing:", "rule tables (up to 15 columns) route cases to teams and employees; party schema keeps processor and service team consistent."),
    ("Channels and AI:", "e-mail to case with case-type determination and categorisation (ML), business information extraction from subject and description, knowledge side panel, case auto-creation monitor, SLA and escalation analytics."),
]:
    D.bullet(txt, lead)

D.h("2.2 NNWW case-type catalogue", 2)
D.table(["Code", "Case type", "Categories (level 2 examples)", "Channels / triggers", "Resolution", "Schema", "Service level", "Team", "S/4 link"],
        [list(c) for c in CASE_TYPES], [0.45, 0.85, 1.45, 0.8, 0.55, 0.45, 0.6, 0.8, 1.05], size=6.6)
D.body("Volumes to size the catalogue come from the RFP: 114,852 account-inquiry calls a year, 156,987 correspondence documents, 35,031 backflow letters and 24,230 LCRR communications (RFP §1.2).")

D.h("2.3 Resolution techniques", 2)
D.figure(os.path.join(FIG, "fig_case_resolution.png"), "Figure 1 – Case lifecycle and resolution techniques", 7.0)
D.table(["Code", "Technique", "How it works in SCv2", "Built with"], [list(r) for r in RES], [0.45, 1.5, 3.9, 1.15], size=7.6)

D.h("2.4 Status schemas", 2)
D.table(["Code", "Status", "Lifecycle", "Assignment", "Use"], [list(s) for s in STATUS], [0.5, 1.5, 0.9, 1.1, 3.0], size=7.8)
D.table(["Schema", "Statuses", "Case types"], [
    ["ZA Standard", "01, 02, 04, Z1, Z3, 05, 06", "ZBIL, ZADJ, ZPAY, ZCOL, ZMOV, ZACC, ZBPM"],
    ["ZF Field", "01, 02, 04, Z1, Z2, Z5, 05, 06", "ZHBL, ZMTR, ZFLD, ZNSV, ZINC"],
    ["ZR Regulatory", "01, 02, 04, Z3, Z6, Z7, 05, 06", "ZWQL, ZBKF, ZTPJ, ZCMP"],
], [1.3, 2.3, 3.4], size=8)

D.h("2.5 Service levels and routing", 2)
D.table(["Service level", "Name", "Milestones (proposed)", "Calendar"], [list(s) for s in SLAS], [0.9, 1.4, 3.0, 1.7], size=8)
D.body("Determination rules assign the service level by case type, category and priority. Routing to team uses case type, category, division, language and account class; routing to employee is used only for supervisors and named key-account handlers. Proposed teams: Customer Service Center, Billing, Credit & Collections, Metering & AMI, Field Services dispatch, Water Quality, Cross-Connection Control, Engineering / New Service and Supervisors – to be matched to NNWW's organisation.")

D.h("2.6 Case flows for the main case types", 2)
for name, phases in FLOWS:
    D.h(name, 3)
    D.table(["Phase", "Steps"], [list(p) for p in phases], [1.6, 5.4], size=7.8)

D.h("2.7 Configuration required", 2)
D.table(["Area", "Where (SCv2 settings)", "NNWW content"], [list(c) for c in CONFIG], [1.5, 2.6, 2.9], size=7.6)

D.h("2.8 Extensions required for case management", 2)
D.table(["Extension", "Type", "Scope", "ID"], [list(c) for c in CASE_EXT], [1.6, 1.4, 3.4, 0.6], size=7.6)
D.body("Custom logic has restricted availability in SCv2 and is enabled by an SAP support ticket; plan this in the first sprint. The external hook is an HTTPS endpoint – NNWW's BTP scope is Integration Suite only, so the hook is implemented as an Integration Suite iFlow rather than a separate BTP application.")

# ---------------------------------------------------------------- extensibility
D.page_break()
D.h("3. Extensibility Scope by Object", 1)
D.h("3.1 Extensibility layers", 2)
D.table(["Layer", "Name", "What it allows (SAP limits)"], [list(l) for l in LAYERS], [0.45, 1.5, 5.05], size=7.8)
D.body("Clean-core rule for NNWW: use the lowest layer that meets the requirement. L1–L5 are SCv2 configuration and no-code extension; L6 and L7 are developments with an SC-… ID. SAP iFlows and S/4 standard code are never modified.")
D.h("3.2 Extensibility matrix", 2)
D.table(["Object", "L1 Config", "L2 Fields", "L3 Custom logic", "L4 Autoflow", "L5 UI", "L6 Integration exits", "L7 S/4 enhancements"],
        [list(m) for m in MATRIX], [0.95, 0.5, 0.85, 1.05, 0.55, 0.4, 1.3, 1.4], size=6.8)

for i, (obj, std, exts, stays) in enumerate(OBJECTS, start=3):
    D.h(f"3.{i} {obj}", 2)
    D.body(std, bold_lead="Standard:")
    D.table(["NNWW requirement", "Layer", "How", "ID"], [list(e) for e in exts], [2.0, 0.75, 3.55, 0.7], size=7.6)
    D.body(stays, bold_lead="Stays in S/4:")

import nnww_scv2_alignment as A_
D.h("4. Development IDs in this Design", 1)
D.body("v1.1 added three IDs (custom logic, Sentryx AMI determination, move address logic). On the master list (Development Register v1.0) they are dispositioned as below; extension fields and mappings are key-user configuration.")
D.table(["Earlier ID", "Now", "Development", "Scope"], [[n[0], {"SC-X04": "Configuration", "SC-E06": "Removed", "SC-E07": "G14 (contingent)"}[n[0]], n[2], n[3]] for n in NEW_DEVS], [0.8, 1.0, 1.7, 3.5], size=8)
D.table(["Master ID", "Development", "Used in this design"], [[k, A_.DEVS[k][0], u] for k, u in [("D1", "Move-in / move-out defaults (§3.1, §3.2)"), ("D3", "S/4 letters (R2, case extensions)"), ("D7", "Letter request from the case"), ("D4", "S/4 events to ZBPM (R4, R8)"), ("D9", "Approval for credits / waivers (R3)"), ("G10", "Address validation (§3.1, §3.6)"), ("G12", "S/4 external alerts (§3.5)")]], [0.8, 2.6, 3.6], size=8)

D.h("5. Open Decisions", 1)
D.table(["#", "Decision", "Owner"], [
    ["1", "Confirm the case-type catalogue, categories and which requests stay first-contact (no case)", "NNWW Customer Service"],
    ["2", "Confirm service-level values, calendars and regulatory milestones (water quality, LCRR, formal complaints)", "NNWW Customer Service + Water Quality"],
    ["3", "Approval thresholds for adjustments, write-offs and deposit waivers", "NNWW Finance"],
    ["4", "Team structure for routing and supervisor escalation", "NNWW Customer Service"],
    ["5", "Request SAP enablement of custom logic (support ticket) for Case, Move Integration Service, Contract Account, Individual Customer / Account", "Integrator"],
    ["6", "Division categories for sewer and solid waste in the move wizard (G13 (contingent))", "SAP + NNWW Billing"],
    ["7", "Which order types start as SCv2 service orders and which stay S/4-generated; S/4HANA Service licence coverage", "NNWW + Integrator"],
    ["8", "Contract-account creation only inside move / transfer (recommended) vs. CAA1 mashup", "NNWW Customer Service"],
], [0.3, 5.0, 1.7], size=8)

D.save(OUT)
print(OUT)
