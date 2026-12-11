# -*- coding: utf-8 -*-
"""NNWW - proposed Business Process Design (BPD) catalogue for the SAP Service Cloud V2 front office.

Each BPD follows the Nammiai BPD Template v1.0 structure. Process IDs refer to the process
catalogue in NNWW SCv2 Solution Design v1.1 (§5); development IDs to its §6.

Usage: python build_nnww_scv2_bpd_catalogue.py
"""
import os, sys, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_scv2_alignment as A

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_BPD_Catalogue_v1.5.docx")

ALL_L3 = ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "2.1", "2.2", "2.3", "2.4", "2.5", "3.1", "3.2", "3.3", "3.4", "3.5", "3.6", "3.7",
          "4.1", "4.2", "4.3", "4.4", "4.5", "4.6", "4.7", "4.8", "5.1", "5.2", "5.3", "5.4", "5.5", "5.6", "6.1", "6.2", "6.3", "6.4", "6.5",
          "7.1", "7.2", "7.3", "7.4", "7.5", "7.6", "7.7", "8.1", "8.2", "8.3", "8.4", "8.5", "9.1", "9.2", "9.3", "9.4", "10.1", "10.2", "10.3", "11.1", "11.2"]

# id, title, group, scope summary, process IDs, case types, SCv2 / S/4 objects, FRICE-W, key design decisions, NNWW owner, wave
BPDS = [
    ("CS-01", "Manage Customer Master (Business Partner)", "Customer & account",
     "Create and change residential customers (individual customers) and organisations (accounts), contacts and relationships (landlord, property manager, authorised party); USPS-validated addresses; identification without sensitive data; consent and communication preferences; duplicate check; bidirectional BP replication with S/4.",
     ["3.1", "3.2", "3.6", "3.7"], "ZACC", "Account, Individual Customer, Contact, relationships; S/4 BP (CVI)", "SC-I05, SC-X03, SC-X04, SC-C02",
     "Customer model (person vs organisation); authorised-party modelling; identification rules; duplicate policy", "Customer Service", 1),
    ("CS-02", "Manage Contract Account and Payment Methods", "Customer & account",
     "Contract-account changes from the Customer Hub: invoice delivery (paper / e-bill), fixed address, bank data and ACH direct debit, locks and billing blocks; contract-account creation inside moves.",
     ["3.3", "3.4", "3.5", "9.4"], "ZACC", "Contract account (replicated), Financials / Locks / Bank Data tabs; S/4 FI-CA", "SC-X03, SC-X04",
     "Stand-alone CA creation (CAA1 mashup vs move-only); who may set / remove locks; paperless rules", "Customer Service / Billing", 1),
    ("CS-03", "Handle Customer Move-In", "Moves",
     "Guided move-in with dry-run: customer, premise, date, services per division (water, sewer, solid waste), rate category, security deposit, contract account, mailing address; automatic turn-on / install-meter order or AMI valve open; welcome communication.",
     ["4.1", "4.5", "4.8"], "ZMOV", "Move wizard (isu_c4c_v2_move), premise; S/4 move-in, BRFplus Z_CS_MOVE_SO_DET, AMI", "SC-E01, SC-E02, SC-E04, SC-E07, SC-X03",
     "Deposit rules; order determination rules; sewer / solid-waste division handling; backdating limits", "Customer Service / Metering", 1),
    ("CS-04", "Handle Customer Move-Out and Final Account", "Moves",
     "Guided move-out with final readings, forwarding address, final bill; final-account payment method and dunning procedure; turn-off or AMI valve close; landlord revert to owner.",
     ["4.2"], "ZMOV", "Move wizard; S/4 move-out, owner allocation, AMI", "SC-E01, SC-E02, SC-E07",
     "Final-read method (AMI vs estimate); valve-close timing; final-account rules", "Customer Service / Billing", 1),
    ("CS-05", "Handle Transfers and Move Changes", "Moves",
     "Transfer of service with deposit transfer; move date change and reversal; exceptions from the SEW portal; owner / landlord allocation, hydrant, bankruptcy, deceased and mass moves handled in S/4 from the case.",
     ["4.3", "4.4", "4.6", "4.7"], "ZMOV", "Transfer wizard, Moving In & Out card; S/4 owner allocation, mass move", "SC-E02, SC-X02",
     "Which exceptions stay in S/4; reversal authorisations", "Customer Service", 1),
    ("CS-06", "Manage Customer Interactions and Contact Center", "Contact center",
     "Inbound calls with CTI screen-pop and IVR hand-off, e-mail and chat intake, identification and verification, interaction logging and timeline, outbound callbacks, knowledge and agent assist; first-contact resolution without a case.",
     ["1.1", "1.2", "1.3", "1.4", "1.5", "1.7"], "—", "Agent Desktop, live activity (CTI), e-mail channels, timeline, knowledge, AI", "SC-I01, SC-C01",
     "Verification policy; which requests are first-contact only; channel mailboxes; knowledge ownership", "Customer Service / IT", 1),
    ("CS-07", "Manage Cases (framework)", "Case management",
     "Case model shared by all case types: case types and flows, service categories, status schemas, service levels and determination, routing to teams, escalation, approvals, parent–child cases, system-generated cases, closure and surveys.",
     ["2.1", "2.2", "2.5"], "All 16", "Case types, catalogs, status schemas, SLA, routing, autoflow, approvals", "SC-X03, SC-X04, SC-I04",
     "Case vs interaction rule; SLA values; team structure; approval thresholds", "Customer Service", 1),
    ("CS-08", "Handle Billing Inquiries and Bill Corrections", "Billing",
     "Bill explanation and invoice copies, high-bill investigation with consumption and AMI usage, bill reversal and rebill, budget billing, adjustments and courtesy credits with approval, follow-up letters.",
     ["6.1", "6.2", "6.3", "6.4", "6.5"], "ZBIL, ZHBL, ZADJ", "Financials tab, invoices, budget billing, manual posting; S/4 billing / FI-CA", "SC-W01, SC-X01, SC-X02",
     "Adjustment types and approval limits; high-bill investigation steps; leak-adjustment policy", "Billing", 1),
    ("CS-09", "Handle Payments, Payment Arrangements and Collections", "Payments & collections",
     "Payment inquiries, agent-assisted payments (card via SEW page, ACH), promise to pay and instalment plans, PromisePay enrolment, security deposits, dunning and disconnection inquiries, critical-need and weather holds, remote reconnect after payment, returns, write-offs, refunds.",
     ["7.1", "7.2", "7.3", "7.4", "7.5", "7.6", "7.7"], "ZPAY, ZCOL", "Payment Arrangements, Financials, disconnection documents, AMI remote reconnect; S/4 FI-CA", "SC-F01, SC-E03",
     "Arrangement eligibility; hold / waiver approvals; card-payment channel (PCI)", "Credit & Collections", 1),
    ("CS-10", "Handle Meter, Usage and AMI Inquiries", "Metering & AMI",
     "Customer meter-reading entry, consumption and hourly usage inquiry, AMI meter ping and history, leak / continuous-flow / tamper alerts to cases, implausible reads, re-reads and meter-test requests.",
     ["5.1", "5.2", "5.3", "5.4", "5.5", "5.6"], "ZMTR, ZHBL", "Premise Services tab, meter reading, AMI ping; S/4 AMI framework, BPEM; Sentryx", "SC-E05, SC-E06, SC-X02, SC-I04",
     "Which AMI alerts create cases; customer-read rules; meter-test fee", "Metering & AMI", 2),
    ("CS-11", "Manage Field Service Requests and Service Orders", "Field service",
     "Customer-requested field work as SCv2 service orders replicated to S/4HANA maintenance service orders and PM orders executed in Clevest; order types and products; status back to the case; chargeable work billed to FI-CA; cancellation.",
     ["8.1", "8.2", "8.5"], "ZFLD", "SCv2 service order; S/4HANA Service (MSO1 / MSI1), PM order; Clevest", "SC-I03, SC-X03, SC-X04",
     "Order types starting in SCv2 vs S/4-generated; chargeable services and prices; S/4HANA Service licence", "Field Services / Customer Service", 2),
    ("CS-12", "Handle Water Quality, Backflow and Regulatory Cases", "Regulatory",
     "Water-quality complaints and LCRR inquiries with regulatory service levels and field visits; backflow and cross-connection inquiries, test disputes and letters; regulatory review before closure.",
     ["8.3", "8.4"], "ZWQL, ZBKF", "Regulatory case types, forms, service orders; S/4 EAM backflow", "SC-I03, SC-X02",
     "Regulatory milestones; evidence and retention; escalation to Water Quality", "Water Quality / Cross-Connection", 2),
    ("CS-13", "Handle Complaints, Claims and Compliments", "Case management",
     "Service complaints, escalated and executive complaints, claims, compliments with thank-you letters; approvals and supervisor review.",
     ["2.4"], "ZCMP", "Complaint case type, approvals, surveys", "SC-X01",
     "Complaint categories; formal-complaint handling and timelines", "Customer Service", 2),
    ("CS-14", "Manage New Service and Construction Requests", "Field service",
     "Intake of new connections, meter size changes, service upgrades and temporary / hydrant meters; chargeable service orders; hand-off to Cityworks and Engineering.",
     ["10.2"], "ZNSV", "Case, service order; S/4 connection object, maintenance service order; Cityworks", "SC-I03",
     "Intake data and forms; charging and quotation approach", "Engineering / New Service", 3),
    ("CS-15", "Handle Main Breaks and Service Interruptions", "Field service",
     "Main-break and no-water reports as parent–child cases, customer updates, Cityworks work order linkage.",
     ["10.3"], "ZINC", "Parent–child cases, autoflow; Cityworks", "SC-I03",
     "Parent-case trigger; mass customer notification", "Field Services", 3),
    ("CS-16", "Manage Third-Party Jurisdiction Requests", "Third parties",
     "HRSD, James City County and York County requests (cut-offs, reconnects, usage and billing disputes) visible to agents through third-party disconnection documents and cases.",
     ["10.1"], "ZTPJ", "Disconnection Documents tab, cases; S/4 third-party disconnection", "—",
     "Agent responsibilities vs third-party responsibilities", "Billing / Collections", 3),
    ("CS-17", "Manage Customer Correspondence and Notifications", "Communications",
     "CSR letter requests for the 13 letter types, e-mail templates and branding, correspondence history, customer notifications from cases and service orders.",
     ["9.1"], "Various", "Letter request custom service, e-mail templates; S/4 output management, Datamatx", "SC-X01",
     "Letter catalogue; e-mail vs print; template ownership", "Customer Service", 2),
    ("CS-18", "Manage Customer Self-Service Integration (SEW Portal and IVR)", "Self-service",
     "SEW portal moves, transfers, budget billing and payments on S/4 APIs; IVR self-service (balance, last payment, arrangements, payment); exceptions raised as cases.",
     ["9.2", "9.3"], "ZMOV, ZPAY", "API Management, S/4 APIs; SCv2 case creation", "SC-I02, SC-I06",
     "Self-service scope; exception routing to cases", "Customer Service / IT", 2),
    ("CS-19", "Manage Business Alerts and Customer Insights", "Contact center",
     "Alerts from S/4 on contract account and premise with priority, internal alerts in SCv2, customer insights on the Agent Desktop.",
     ["1.6"], "—", "External and internal alerts", "SC-E03",
     "Alert list, priority and wording", "Customer Service / Collections", 1),
    ("CS-20", "Manage Back-Office Exceptions (BPEM) from the Front Office", "Case management",
     "BPEM cases visible in SCv2 with notes; customer-contact follow-up cases; processing in S/4 Fiori via deep link.",
     ["2.3"], "ZBPM", "Exceptions tab; S/4 BPEM", "SC-X02, SC-I04",
     "Which BPEM categories need customer contact", "Billing / Metering", 2),
    ("CS-21", "Front-Office Supervision, Quality and Analytics", "Supervision",
     "SLA and escalation monitoring, case and contact-center dashboards, move and portal statistics, surveys, AI usage monitoring.",
     ["11.1", "11.2"], "All", "SCv2 analytics; S/4 CDS", "SC-R01",
     "KPI set and targets; reporting ownership", "Customer Service", 3),
]
# alignment of 11 Dec 2026: FRICE-W column holds master development IDs; texts realigned
BPDS = BPDS if A.legacy() else [tuple(A.dev_ids(v) if i == 7 else (A.realign(v) if isinstance(v, str) else v) for i, v in enumerate(b)) for b in BPDS]
# master items without an earlier SC ID (D2, D5, D6) and v2.0 corrections (AMI leak alert out of D4; Cityworks D5 with field chapters)
FRICE_FIX = {"CS-05": "D1, D2", "CS-07": "D4", "CS-09": "G11, G12, D6", "CS-10": "—", "CS-14": "D5", "CS-15": "D5", "CS-20": "D4"}
BPDS = BPDS if A.legacy() else [tuple(FRICE_FIX.get(b[0], v) if i == 7 else v for i, v in enumerate(b)) for b in BPDS]
COMPANION = [
    ("SDD-01", "SCv2 Solution Design and Integration Architecture", "Architecture, system of record, integration catalogue (existing: Solution Design v1.2)"),
    ("SDD-02", "SCv2 Configuration Guide", "Tenant, org, users, channels, case, utilities add-on, integration configuration (NNWW SCv2 Configuration Guide v1.4)"),
    ("SDD-03", "Security, Roles and Identity Design", "Business roles, restrictions, IAS / City directory, SoD, audit log (ISU_C4C_V2_AUDIT)"),
    ("SDD-04", "Data Migration Design (CRM 7.0 → SCv2)", "Initial load sequence, interaction history (24 months), notes, archive"),
    ("SDD-05", "Extensibility and Custom Logic Design", "Extension fields, custom logic, iFlow exits, S/4 enhancements (existing: Case Management and Extensibility Design v1.1)"),
    ("SDD-06", "AI Configuration Design", "Generative AI features, AI Unit budget, ML model activation plan"),
    ("SDD-07", "Test Strategy and Scenarios for the Front Office", "Process-based test scenarios per BPD; integration and performance tests"),
]
TEMPLATE = [
    ("Business Process Overview", "Pain points for NNWW, key process steps covered, associated SAP model processes, benefits, responsible parties, document control, terminology"),
    ("Business Process Design", "Design areas per BPD – e.g., case type and flow, SCv2 standard screens used, S/4 processing, rules (BRFplus), channels"),
    ("Business Process Flows", "Flow diagram and step table per scenario (SCv2 ↔ Integration Suite ↔ S/4 ↔ third party)"),
    ("Business Process Controls", "Business rules, legal / regulatory requirements (e.g., LCRR, PCI), audit control points (completeness, validity, accuracy, restricted access)"),
    ("Business Process Impacts", "FRICE-W inventory (master development IDs D1–D9, G10–G12 and legacy objects replaced), exception management, design decisions and assumptions"),
]

# ================================================================= consolidation (v1.1)
BYID = {b[0]: b for b in BPDS}
# id, name, chapters (former BPD areas), approver, co-approver(s), wave, rationale
CONSOLIDATED = [
    ("BPD-01", "Customer and Account Master Data", ["CS-01", "CS-02"], "Customer Service", "Billing",
     1, "Same data objects (BP, contract account, bank data, locks) and the same replication design"),
    ("BPD-02", "Move-In, Move-Out and Transfer", ["CS-03", "CS-04", "CS-05"], "Customer Service", "Metering & AMI",
     1, "One move framework: wizard, BRFplus order determination, AMI valve, deposits, exceptions"),
    ("BPD-03", "Customer Interaction and Case Management", ["CS-06", "CS-07", "CS-13", "CS-19", "CS-21"], "Customer Service", "IT (telephony)",
     1, "Contact center, case framework, complaints, alerts and supervision are all owned and used by the Customer Service Center"),
    ("BPD-04", "Billing Inquiries, Corrections and Exceptions", ["CS-08", "CS-20"], "Billing", "—",
     1, "Billing owns bill explanation, adjustments, rebills and the BPEM follow-up"),
    ("BPD-05", "Payments, Collections and Third-Party Jurisdictions", ["CS-09", "CS-16"], "Credit & Collections", "—",
     1, "Payments, arrangements, disconnection / reconnection and third-party cut-offs share the collections owner"),
    ("BPD-06", "Metering, AMI and Field Service Orders", ["CS-10", "CS-11", "CS-14", "CS-15"], "Field Services / Metering", "Engineering (new service)",
     2, "All field work runs on one service-order model (SCv2 → S/4HANA Service → PM → Clevest)"),
    ("BPD-07", "Water Quality, Backflow and Regulatory Cases", ["CS-12"], "Water Quality / Cross-Connection", "—",
     2, "Kept separate: regulatory approver and compliance evidence (LCRR) differ from the rest"),
    ("BPD-08", "Customer Communications and Self-Service", ["CS-17", "CS-18"], "Customer Service", "IT (SEW portal / IVR)",
     2, "Letters, e-mail notifications, SEW portal and IVR are customer-facing communication channels"),
]
MINIMUM = [
    ("BPD-A", "Customer, Account and Moves", "BPD-01 + BPD-02", "Customer Service", "Billing, Metering"),
    ("BPD-B", "Customer Service Operations and Communications", "BPD-03 + BPD-08", "Customer Service", "IT"),
    ("BPD-C", "Billing, Payments and Collections", "BPD-04 + BPD-05", "Billing", "Credit & Collections"),
    ("BPD-D", "Field Service, Metering and Water Quality", "BPD-06 + BPD-07", "Field Services / Metering", "Water Quality, Engineering"),
]
COMPANION_V11 = [
    # id, document (version), content, approval
    ("SDD-01", "SCv2 Solution Design – Processes, Developments, Integration v1.2", "Architecture, process catalogue, developments, code reuse, integration – lead document of the design package", "NNWW IT + Customer Service – one package sign-off"),
    ("SDD-01a", "SCv2 Functional Scope by Model v1.1", "Scope of the 16 SCv2 areas incl. service orders", "Within SDD-01 package"),
    ("SDD-01b", "SCv2 Case Management and Extensibility Design v1.1", "Case types, resolution techniques, extensibility by object", "Within SDD-01 package"),
    ("SDD-01c", "SCv2 Development Register v1.0 and Gap Designs FDD-TDD pack", "Master development list D1–D9, G10–G12 with functional and technical designs; earlier SC-ID specifications superseded", "Within SDD-01 package"),
    ("SDD-01d", "SCv2 Security, Roles and Identity Design v1.0", "Identity, business roles, authorisation matrix, SoD, integration security, audit", "Within SDD-01 package – co-approver NNWW IT Security"),
    ("SDD-01e", "SCv2 Data Migration Design v1.0", "CRM 7.0 history and S/4 initial load, cleansing, mocks, cutover, archive", "Within SDD-01 package – co-approver NNWW data owner"),
    ("SDD-01f", "SCv2 AI Configuration Design v1.0", "Generative AI and intelligent services, prompts, governance", "Within SDD-01 package"),
    ("SDD-02", "SCv2 Configuration Guide v1.4", "Step-by-step build configuration", "None (integrator-owned, shared for information)"),
    ("SDD-03", "SCv2 Test Strategy v1.0 (+ Test Cases workbook v1.0)", "Test phases, E2E scenarios, acceptance tests, NFR and security testing", "NNWW test lead"),
    ("WRK-01", "BPD Workshop Pack v1.1", "Processes, fit-to-standard, FRICE-W, workshops, SAFe backlog per BPD", "None (working document)"),
    ("WRK-02", "Pre-Workshop Questionnaires v1.0 (xlsx)", "Questions per BPD for NNWW to answer", "None (completed by NNWW)"),
    ("WRK-03", "SAFe Backlog v1.0 (xlsx)", "Epics, features, stories and acceptance criteria for Jira / Azure DevOps", "None (managed in the backlog tool)"),
]

FORMS_DOCS = [
    # item, SCv2 feature, scope, BPD, chapter / design area, approved as
    ("Forms framework – designer, categories, assignment to case types, Form Integration via Cloud Integration, no personal data", "Forms", "In scope", "BPD-03", "Design area 'Forms, Notes, Attachments and Library' (CS-07)", "Framework – approved once"),
    ("Notes – note types (ZCST, ZINT, ZRES, ZFLD, ZREG) and note templates", "Notes", "In scope", "BPD-03", "Same design area", "Framework"),
    ("Library – CSR reference material (rate schedules, policies, scripts)", "Library", "In scope", "BPD-03", "Same design area", "Framework"),
    ("Attachment and link types framework – MIME list, size limit, Laserfiche link type", "Attachments", "In scope", "BPD-03", "Same design area", "Framework"),
    ("Leak-adjustment request form (ZADJ)", "Forms", "In scope", "BPD-04", "CS-08 Billing inquiries and bill corrections", "With its process"),
    ("Adjustment request as Business Document posted to S/4", "Business Documents", "Phase 2 option", "BPD-04", "CS-08 – design decision", "Decision only"),
    ("Main-break report form (ZINC)", "Forms", "In scope", "BPD-06", "CS-15 Main breaks and service interruptions", "With its process"),
    ("Water-quality intake form (ZWQL)", "Forms", "In scope", "BPD-07", "CS-12 Water quality, backflow and regulatory", "With its process"),
    ("Backflow test dispute form (ZBKF)", "Forms", "In scope", "BPD-07", "CS-12", "With its process"),
    ("Account evidence – ownership / lease proof, death certificate, bankruptcy order (ZOWN, ZDTH, ZBNK)", "Attachments", "In scope", "BPD-01", "CS-01 Customer master", "With its process"),
    ("Move evidence – lease, ownership, bankruptcy documents on move exceptions", "Attachments", "In scope", "BPD-02", "CS-05 Transfers and move changes", "With its process"),
    ("Photos and water-quality results (ZPHO, ZWQR)", "Attachments", "In scope", "BPD-07", "CS-12", "With its process"),
    ("Letter request for the 13 CSR letters (SC-X01), e-mail templates and branding, correspondence history", "Letters / e-mail", "In scope", "BPD-08", "CS-17 Correspondence and notifications", "With its process"),
    ("SCv2 Output Management (SCv2 PDF print forms)", "Output Management", "Not used", "BPD-08", "CS-17 – design decision: letters produced by S/4", "Decision only"),
    ("57 S/4 Adobe forms – bills, dunning, letters printed by Datamatx (Attachment A §1.11)", "S/4 output", "Outside SCv2", "S/4 billing and print BPDs", "Referenced from BPD-08 only", "Not in this catalogue"),
]
FORMS_DOCS = FORMS_DOCS if A.legacy() else [tuple(A.realign(v) for v in f) for f in FORMS_DOCS]
FD_BPD = collections.defaultdict(list)
for f in FORMS_DOCS:
    label = f[0].split(" – ")[0].split(" (")[0]
    FD_BPD[f[3]].append(label if f[2] == "In scope" else f"{label} ({f[2].lower()})")
DESIGN_AREA = [
    ("Forms", "Form designer (up to 5 variants, one draft), form categories (4 levels), assignment per case type, table and button controls, Form Integration outbound configuration for S/4 look-ups, Excel upload, export / import across tenants"),
    ("Rules", "No personal data in forms or business documents (SAP restriction); forms capture technical facts only – customer identity stays on the case and account"),
    ("Notes", "Note types and assignment rules (internal flag, who may update / delete, maximum count); note templates for verification, adjustment justification, disconnection-hold decision"),
    ("Attachments", "Attachment / link types per business service, MIME allow-list, size limit per City policy (≤200 MB), Laserfiche link for documents held in the City repository"),
    ("Library", "Folder structure (≤5 levels), access by team, owner and review cycle for reference content"),
    ("Controls", "Retention aligned with City records policy; restricted access to evidence documents; completeness checks on mandatory forms before case completion"),
]

covered = sorted({p for b in BPDS for p in b[4]}, key=lambda x: [int(v) for v in x.split(".")])
assert not [p for p in ALL_L3 if p not in covered]
assert sorted(c for x in CONSOLIDATED for c in x[2]) == sorted(BYID)
chap_to_bpd = {c: x[0] for x in CONSOLIDATED for c in x[2]}
comp_approvals = sum(1 for c in COMPANION_V11 if not c[3].startswith(("None", "Within")))
signoffs_before = len(BPDS) + len(COMPANION)
signoffs_after = len(CONSOLIDATED) + comp_approvals
cosign = sum(1 for x in CONSOLIDATED if x[4] != "—")


def uniq(items):
    out = []
    for it in items:
        for v in [t.strip() for t in it.split(",")]:
            if v and v not in ("—", "All", "All 16", "Various") and v not in out:
                out.append(v)
    return ", ".join(out) or "—"


# ---------------------------------------------------------------- SAFe backlog (shared module; placed after the data section so other generators can load this file's data)
import re as _re
import nnww_scv2_safe_backlog as BL
_HERE = os.path.dirname(os.path.abspath(__file__))
_src = open(os.path.join(_HERE, "build_nnww_scv2_solution_design.py"), encoding="utf-8").read()
_ns = {"__file__": os.path.join(_HERE, "build_nnww_scv2_solution_design.py")}
exec(compile(_src[:_src.index("# ============================================================== helpers")], "sd", "exec"), _ns)
_DEV = {d[0]: d for d in _ns["DEVS"]}
_DEV.update(BL.EXTRA_DEVS)
_PROC = {q[0]: q for _, _, pl in _ns["PROCESSES"] for q in pl}
BACKLOG = BL.build_backlog(CONSOLIDATED, BYID, _DEV, _PROC)

D = BrandedDoc("Newport News Waterworks  |  SCv2 BPD Catalogue", "v1.5  |  11 December 2026")
D.title("Business Process Design (BPD) Catalogue", "Consolidated BPDs for the SAP Service Cloud V2 front office at Newport News Waterworks",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 BPD Catalogue v1.5 – proposal"],
    ["Change in v1.1", f"The {len(BPDS)} process-area BPDs of v1.0 are consolidated into {len(CONSOLIDATED)} BPDs – one per NNWW approving owner – with the former BPDs kept as chapters; companion design documents for approval reduced from 7 to 3"],
    ["Change in v1.2", "Forms and Documents placed in the BPD set: shared design area 'Forms, Notes, Attachments and Library' in BPD-03; each intake form, document type and letter mapped to the BPD that owns its process (§5); S/4 print forms kept out of the SCv2 BPDs"],
    ["Change in v1.3", "SAFe 6 epics, features and stories with acceptance criteria added to every BPD (§1 summary and §4 BPD details); same content as the BPD Workshop Pack v1.1 and the SAFe backlog workbook"],
    ["Change in v1.4", f"Companion documents list updated to the delivered documents ({len(COMPANION_V11)} documents): design package SDD-01 with annexes (scope, case / extensibility, development specifications, security, data migration, AI) approved with one sign-off; configuration guide and working documents need no client approval; total client sign-offs unchanged"],
    ["Change in v1.5", A.ALIGN_NOTE + " FRICE-W column uses D1–D9 / G10–G12 (earlier SC IDs reconciled in Solution Design v1.2 §6.0); new §10 lists the 16 case types and the Configuration Guide v1.4 decisions per BPD; enabler stories rewritten for the master list."],
    ["Basis", "Process catalogue (59 processes) and developments in NNWW SCv2 Solution Design v1.2; Case Management and Extensibility Design v1.1; Functional Scope by Model v1.1"],
    ["Template", "Nammiai BPD Template v1.0 – each chapter becomes a design area in 'Business Process Design' and a flow in 'Business Process Flows'"],
], [1.5, 5.5], size=8.5)

D.h("1. Summary", 1)
D.body(f"Grouping BPDs by the NNWW owner who approves them cuts client sign-offs from {signoffs_before} documents to {signoffs_after} ({len(CONSOLIDATED)} BPDs plus {comp_approvals} companion documents), with {cosign} BPDs needing a co-approver. Nothing is lost: all {len(ALL_L3)} processes stay covered, and each former BPD becomes a chapter with its own workshop, so the review content is the same but there are far fewer approvals.")
D.table(["", "v1.0", "v1.1 (recommended)", "Minimum option"], [
    ["BPDs for client approval", str(len(BPDS)), str(len(CONSOLIDATED)), str(len(MINIMUM))],
    ["Companion documents for approval", str(len(COMPANION)), str(comp_approvals), str(comp_approvals)],
    ["Total sign-offs", str(signoffs_before), str(signoffs_after), str(len(MINIMUM) + comp_approvals)],
    ["Typical BPD size", "8–15 pages", "20–40 pages", "40–70 pages"],
], [2.4, 1.2, 1.7, 1.7], size=8.5)

D.body("Each BPD is one SAFe epic; each chapter is a business feature; each process is a user story; each NNWW development is an enabler story (SAFe 6 format – epic hypothesis statement, feature benefit hypothesis, Given / When / Then acceptance criteria).", bold_lead="Agile backlog.")
D.table(["BPD", "Epic", "Features", "User stories", "Enabler stories"],
        [[x[0], f"{BACKLOG[x[0]]['epic_id']} {BACKLOG[x[0]]['epic']['name']}", len(BACKLOG[x[0]]['features']),
          sum(1 for st in BACKLOG[x[0]]['stories'] if st['type'] == 'User story'),
          sum(1 for st in BACKLOG[x[0]]['stories'] if st['type'] == 'Enabler story')] for x in CONSOLIDATED]
        + [["Total", f"{len(BACKLOG)} epics", sum(len(b['features']) for b in BACKLOG.values()),
            sum(1 for b in BACKLOG.values() for st in b['stories'] if st['type'] == 'User story'),
            sum(1 for b in BACKLOG.values() for st in b['stories'] if st['type'] == 'Enabler story')]],
        [0.6, 3.7, 0.8, 0.9, 1.0], size=7.8)

D.h("2. Recommended Consolidated BPD Set", 1)
D.table(["BPD", "Title", "Chapters (former BPDs)", "Approver", "Co-approver", "Wave"],
        [[x[0], x[1], ", ".join(x[2]), x[3], x[4], x[5]] for x in CONSOLIDATED], [0.6, 2.0, 1.5, 1.2, 1.2, 0.5], size=7.8)
D.body("Consolidation rules: (1) one BPD per approving owner; (2) processes that share the same SAP objects and design stay together (all moves; all field work on one service-order model); (3) regulatory content keeps its own BPD because its approver and evidence differ; (4) each BPD stays under about 40 pages so reviews remain manageable.")

D.h("3. Minimum Option (4 BPDs)", 1)
D.table(["BPD", "Title", "Combines", "Approver", "Co-approvers"], [list(m) for m in MINIMUM], [0.6, 2.2, 1.4, 1.4, 1.4], size=8)
D.body("Not recommended as the default: documents of 40–70 pages with two or three approvers each take longer to review, and one open issue blocks sign-off of a whole area. Use it only if NNWW explicitly wants the fewest documents.", bold_lead="Trade-off.")

D.h("4. Consolidated BPD Details", 1)
for x in CONSOLIDATED:
    D.h(f"{x[0]} {x[1]}", 2)
    D.body(x[6], bold_lead="Why combined:")
    chs = [BYID[c] for c in x[2]]
    D.table(["Ch.", "Former BPD", "Scope"], [[f"{i + 1}", f"{c[0]} {c[1]}", c[3]] for i, c in enumerate(chs)], [0.4, 2.0, 4.6], size=7.4)
    procs = sorted({p for c in chs for p in c[4]}, key=lambda v: [int(t) for t in v.split(".")])
    D.table(["Attribute", "Value"], [
        ["Processes covered", ", ".join(procs)],
        ["Case types", uniq([c[5] for c in chs])],
        ["FRICE-W", uniq([c[7] for c in chs])],
        ["Key design decisions", "; ".join(c[8] for c in chs)],
        ["Approver / co-approver", f"{x[3]} / {x[4]}"],
        ["Forms / documents", ", ".join(FD_BPD.get(x[0], [])) or "—"],
        ["Workshop wave", str(x[5])],
    ], [1.6, 5.4], size=7.6)
    if x[0] == "BPD-03":
        D.body("Written once here and referenced by the other BPDs, which only list their own forms and document types.", bold_lead="Shared design area – Forms, Notes, Attachments and Library.")
        D.table(["Element", "Design content"], [list(a) for a in DESIGN_AREA], [1.3, 5.7], size=7.4)
    B = BACKLOG[x[0]]
    e = B["epic"]
    D.h(f"Epic {B['epic_id']} – {e['name']}", 3)
    D.table(["Element", "Content"], [
        ["Epic hypothesis statement", BL.hyp_text(e["hyp"])],
        ["Business outcomes", "; ".join(e["outcomes"])],
        ["Leading indicators", "; ".join(e["leading"])],
        ["MVP", e["mvp"]],
        ["Nonfunctional requirements", "; ".join(e["nfr"])],
    ], [1.6, 5.4], size=7.2)
    D.table(["Feature", "Type", "Name", "Benefit hypothesis", "Acceptance criteria"],
            [[f["id"], f["type"], f["name"], f["hyp"], "; ".join(f["ac"])] for f in B["features"]], [0.6, 0.6, 1.3, 2.3, 2.2], size=6.9)
    D.table(["Story", "Feature", "Ref", "Story", "Acceptance criteria (Given / When / Then)"],
            [[st["id"], st["feature"], st["ref"], st["text"], BL.gwt(st["ac"])] for st in B["stories"]], [0.65, 0.55, 0.45, 2.2, 3.15], size=6.5)

D.h("5. Forms and Documents in the BPD Set", 1)
D.body("The framework for forms, notes, attachments and the library is designed and approved once in BPD-03. Each form or document type is approved with the process that uses it. Printed bills, dunning notices and letters are S/4 output and stay outside the SCv2 BPDs.")
D.table(["Item", "SCv2 feature", "Scope", "BPD", "Chapter / design area", "Approved as"], [list(f) for f in FORMS_DOCS],
        [2.2, 0.85, 0.7, 0.75, 1.55, 0.95], size=7)

D.h("6. Process Coverage", 1)
D.body("Every level-3 process in the SCv2 process catalogue belongs to exactly one chapter and one BPD.")
rows = []
for p in ALL_L3:
    ch = next(b[0] for b in BPDS if p in b[4])
    rows.append([p, ch, chap_to_bpd[ch]])
half = (len(rows) + 1) // 2
D.table(["Process", "Chapter", "BPD", "Process", "Chapter", "BPD"],
        [rows[i] + (rows[i + half] if i + half < len(rows) else ["", "", ""]) for i in range(half)],
        [0.7, 0.8, 0.8, 0.7, 0.8, 0.8], size=7.6)

D.h("7. Companion Design Documents", 1)
D.body(f"{len(COMPANION_V11)} companion documents support the BPDs. To keep client approvals low, the design documents form one package (SDD-01 with annexes) signed once – IT Security co-approves the security annex and the data owner the migration annex; the test strategy has its own sign-off; the configuration guide and working documents need no client approval.")
D.table(["ID", "Document", "Content", "Approval"], [list(c) for c in COMPANION_V11], [0.65, 2.0, 2.65, 1.7], size=7.6)

D.h("8. BPD Content Standard (Nammiai BPD Template v1.0)", 1)
D.table(["Template section", "What each consolidated BPD contains"], [list(t) for t in TEMPLATE], [1.9, 5.1], size=8)
D.body("In a consolidated BPD the Business Process Overview is written once for the whole BPD; each chapter adds its own design area, process flows, controls and FRICE-W rows, so the approver can review chapter by chapter and sign once.")

D.h("9. Workshop and Approval Plan", 1)
D.table(["Wave", "BPDs", "Workshops", "Sign-off"], [
    ["1", ", ".join(x[0] for x in CONSOLIDATED if x[5] == 1), "One workshop series per chapter (as in v1.0)", "One sign-off per BPD after its last chapter workshop"],
    ["2", ", ".join(x[0] for x in CONSOLIDATED if x[5] == 2), "One workshop series per chapter", "One sign-off per BPD"],
], [0.6, 2.2, 2.1, 2.1], size=8)
D.h("10. Alignment with Configuration Guide v1.4 and the Development Master List", 1)
D.body(A.ALIGN_NOTE)
D.h("10.1 Case types per BPD", 2)
D.table(["Case type", "Name", "Schema", "Service level", "Team", "Catalog", "Form", "Approval", "BPD"],
        [[k] + list(v) for k, v in A.CASE_TYPES.items()], [0.5, 1.1, 0.45, 0.95, 1.0, 0.95, 0.55, 0.75, 0.55], size=6.6)
D.body("Codes such as ZCST, ZINT, ZRES, ZREG, ZMIG are note types and ZOWN, ZDTH, ZBNK, ZPHO, ZWQR, ZINV, ZLEG, ZLAB are attachment types (Configuration Guide 4.4 / 4.7) – they are not case types.")
D.h("10.2 Development master list per BPD", 2)
D.table(["ID", "Development", "Platform", "Status", "Effort (days)", "BPDs"],
        [[k, v[0], v[1], v[2], v[3], ", ".join(x[0] for x in CONSOLIDATED if k in uniq([BYID[c][7] for c in x[2]]).split(", ")) or "—"] for k, v in A.DEVS.items()],
        [0.4, 1.9, 1.7, 1.4, 0.7, 0.9], size=6.8)
D.h("10.3 Configuration Guide v1.4 decisions per BPD", 2)
for b, rows in A.BPD_DECISIONS.items():
    D.h(f"{b} {next(x[1] for x in CONSOLIDATED if x[0] == b)}", 3)
    D.table(["Topic", "Decision", "Where"], [list(r) for r in rows], [1.2, 4.6, 1.2], size=7)
D.save(OUT)
print(OUT, "signoffs", signoffs_before, "->", signoffs_after)
