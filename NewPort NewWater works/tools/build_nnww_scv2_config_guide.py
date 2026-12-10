# -*- coding: utf-8 -*-
"""NNWW - SAP Service Cloud V2 Configuration Guide (SCv2 + Utilities add-on + S/4HANA Utilities +
S/4HANA Service + SAP Integration Suite), based on the NNWW scope documents v1.1 and SAP guides.

References: SG = Solution Guide for SAP Service Cloud Version 2 (Jan 2026); AO = SAP Service Cloud
Version 2, Add-On for Utilities (Jan 2026); IL = SCv2 Utilities Integration with SAP S/4HANA (Jan 2026);
SI = SCv2 Integration Guide for SAP S/4HANA (Sep 2026); MS = SAP S/4HANA Maintenance Service for
Utilities cookbook (S/4HANA 2023 reference edition). Target S/4HANA release: 2025 on RISE (SOW 26-2778-1108).

Usage: python build_nnww_scv2_config_guide.py
"""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_scv2_sysref as SR
import nnww_scv2_shots as SS

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Utility_Client_SCv2_Configuration_Guide_v1.4.docx")
AS = "Settings ›"          # User Menu › System Settings › All Settings ›

VER, DATE = "v1.4", datetime.date.today().strftime("%d %B %Y")
D = BrandedDoc("Newport News Waterworks  |  SCv2 Configuration Guide", f"{VER}  |  {DATE}")
SHOWN = {}  # setting ID -> where its screenshot already appears
W = [0.35, 1.55, 1.85, 2.55, 0.6]


def figure(f, setting, ref):
    D.figure(f, f"Figure – {setting} {SS.CAPTION}", width=7.0)
    if hasattr(D, "doc"):  # keep the caption on the picture's page (not when the CDD generator records this guide)
        D.doc.paragraphs[-2].paragraph_format.keep_with_next = True
    SHOWN[ref] = setting


def steps(rows, widths=W):
    D.table(["#", "Activity", "Where", "NNWW setting", "Ref"], [[i + 1, *r] for i, r in enumerate(rows)], widths, size=7.2)
    for i, r in enumerate(rows):  # the screen of each step, where a verified training-tenant capture exists
        hit = SS.for_path(r[1])
        if hit and hit[2]["ID"] not in SHOWN:
            figure(hit[0], f"{hit[2]['Setting']} (step {i + 1}: {r[0]})", hit[2]["ID"])


def ai_screens(ids, note):
    """AI screens whose step 'Where' text does not name the setting: placed explicitly under the AI steps."""
    for card, its in SR.settings("CDD-09").items():
        for it in its:
            if it["ID"] in ids and it["ID"] not in SHOWN:
                f = SS.shot("CDD-09", it)
                if f:
                    figure(f, f"{it['Setting']} ({it['ID']}; {note})", it["ID"])


def kv(headers, rows, widths, size=7.6):
    D.table(headers, rows, widths, size=size)


D.title("SAP Service Cloud V2 – Configuration Guide", "Step-by-step configuration of SAP Service Cloud Version 2, the Utilities add-on, S/4HANA Utilities / S/4HANA Service and SAP Integration Suite for Newport News Waterworks",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
kv(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 Configuration Guide {VER} – build baseline; NNWW values are proposals until confirmed in the BPD workshops (BPD-01 … BPD-08)"],
    ["Target release", "SAP S/4HANA 2025 on RISE (Private Cloud) per the SOW (Contract 26-2778-1108); SAP guides written for S/4HANA 2023 are used as reference editions and their notes are re-validated for 2025"],
    ["Change in v1.4", "§4.4 notes: note type ZMIG added for migrated CRM history; note type assignment as its own step with the rule per type (internal, update / delete rights, max count); note templates with Feature Activation Hub, apps and a template per case type"],
    ["Change in v1.3", "New chapter 14 – detailed AI configuration from the AI repository: every Predictive AI entry and Generative AI scenario with a utility model example and its configuration screens, the proposed utility models (Model Build Workbook), the AI configuration worksheet, e-mail drafter prompts, BIE catalogue, AI roles and services, and the proposed AI agents; AI and analytics screens placed under the chapter 10 steps. "
     "Screenshot of every captured configuration screen added below its configuration step (chapters 2–10) or below its settings table (chapter 13); screens come from an SAP training tenant and show where to configure, not the client's values"],
    ["Change in v1.2", f"Aligned with the SAP Service Cloud V2 System Settings Configuration Workbook {SR.WB_VER} and Configuration Reference {SR.REF_VER}: new chapter 13 lists every in-scope system setting and the detailed utilities, case, integration and AI guidance per configuration area, adapted to the NNWW codes"],
    ["Change in v1.1", "Scope basis updated to BPD Catalogue v1.3 (8 consolidated BPDs with SAFe epics and stories) and BPD Workshop Pack v1.1"],
    ["Scope basis", "NNWW SCv2 Functional Scope by Model v1.1 (9 in scope, 3 limited, 4 out); Solution Design v1.1; Case Management and Extensibility Design v1.1; BPD Catalogue v1.3; BPD Workshop Pack v1.1"],
    ["SAP references", "SG = Solution Guide for SAP Service Cloud Version 2 (Jan 2026); AO = Add-On for Utilities (Jan 2026); IL = SCv2 Utilities Integration with SAP S/4HANA (Jan 2026); SI = SCv2 Integration Guide for SAP S/4HANA (Sep 2026); MS = SAP S/4HANA Maintenance Service for Utilities cookbook (S/4HANA 2023 reference edition, applied to the S/4HANA 2025 target). Page numbers follow each reference."],
    ["Path convention", f"'{AS}' means User Menu › System Settings › All Settings ›. S/4 transactions are in capitals (SOAMANAGER, DRFIMG). CPI = SAP Cloud Integration in SAP Integration Suite."],
], [1.4, 5.6], size=8.2)

# ================================================================ 0 overview
D.h("1. Landscape and Configuration Sequence", 1)
kv(["Layer", "DEV", "QA / Test", "PRD"], [
    ["SAP Service Cloud V2 + Utilities add-on", "SCv2 development (source)", "SCv2 test (target)", "SCv2 production (target)"],
    ["SAP Integration Suite", "Tenant 1", "Tenant 2", "Tenant 3"],
    ["SAP S/4HANA Utilities (Cloud Private Edition)", "S/4 DEV", "S/4 QAS", "S/4 PRD"],
    ["SAP Cloud Identity Services (IAS)", "Federated to City directory (AD / Entra ID) – one IAS tenant per tier as licensed", "", ""],
], [2.6, 1.5, 1.5, 1.4], size=8)
D.body("Configure in this order – later phases depend on earlier ones:")
kv(["Phase", "Content", "Section", "Depends on"], [
    ["1 Foundation", "Change project, go-live flag, system preferences, Feature Activation Hub, org structure, roles, users, IAS / SSO", "2–3", "Tenant provisioning"],
    ["2 Customer model", "BP code lists, relationships, identification, duplicate check, contacts, number ranges", "4", "1"],
    ["3 Integration base", "Cloud Connector, certificates, CPI packages, S/4 SOAMANAGER, communication systems / configurations, value mapping", "10", "1; S/4 notes and CVI"],
    ["4 Utilities add-on", "S/4 notes and proxies, code-list import, move settings, adaptation, alerts, object search, audit log", "8", "3"],
    ["5 Initial load", "Contract accounts → technical objects → business partners; products", "10.8", "3, 4"],
    ["6 Channels and desktop", "Agent desktop, timeline, CTI, e-mail, knowledge base, notes, attachments, library", "5", "1, 5"],
    ["7 Case management", "Catalogs, statuses, case types, SLAs, routing, autoflow, approvals, forms, alerts", "6", "5, 6"],
    ["8 Service orders", "SCv2 service order code lists, value mapping, S/4HANA Service (MSO → PM), integration", "9", "3, 5"],
    ["9 Extensions, AI, analytics", "Extension fields, custom logic, page layouts, mashups, GenAI, SAC stories", "7, 11", "7, 8"],
    ["10 Go-live", "Transports, data migration, go-live flag, monitoring", "12", "All"],
], [1.3, 3.5, 0.7, 1.5], size=7.6)

# ================================================================ 2 foundation
D.page_break()
D.h("2. Tenant Foundation", 1)
D.h("2.1 Change project (transport between tenants)", 2)
steps([
    ("Enable change project", "Role: add sap.crm.service.changeProjectService; app changeProjectApp", "Admin role in all three tenants", "SG 806"),
    ("Set system types", f"{AS} Change Project Administration", "DEV = Source; TEST and PRD = Target", "SG 806–807"),
    ("Initial load per service", "Change Project › Trigger Initial Load", "Run once per service in DEV; publish, transport, publish in target", "SG 808–809"),
    ("Change cycle", "Change Project › Create New Project (checkout)", "One project per sprint; transport Extensibility Administrator and Roles first", "SG 809–812"),
    ("Items not transported", "—", "Custom logic, code-list restrictions, custom services, language adaptation, and any entity not listed as supported (e.g., org structure, case types) – re-key from this guide's workbook or load with Data Import", "SG 811–812"),
])
D.h("2.2 System preferences and Feature Activation Hub", 2)
steps([
    ("Appearance and branding", f"{AS} System Preferences › Appearance and Behavior", "NNWW logo and login image; auto sign-out 1 hour (CSR role may use longer)", "SG 49–52"),
    ("Language, region, currency", f"{AS} System Preferences › Language, Region, and Currency", "English (US), USD, time zone America/New_York, country US", "SG 52–54"),
    ("Content Security Policy", f"{AS} System Preferences › Content Security Policy", "CTI provider domain (script / frame source); S/4 Fiori and Sentryx hosts for mashups", "SG 797"),
    ("Feature Activation Hub", f"{AS} System Preferences › Feature Activation Hub", "Activate: Utilities – Invoice Reversal; Utilities – Force Out Visibility; Note Templates. Activation is irreversible – test in DEV", "SG 54–55; AO 23, 32"),
    ("WalkMe", f"{AS} System Preferences › WalkMe", "Enable WalkMe for SAP CX (licensed, 100 users)", "SG 56–57"),
    ("Go-live date", f"{AS} Tenant Configuration › Tenant Go-Live", "Set in PRD only on go-live day (no future dates)", "SG 193"),
])
D.h("2.3 Company and organisational structure", 2)
D.body("Build top-down; every unit needs Valid From, and child validity must sit inside the parent's (SG 63–67). The service units double as routing teams.")
kv(["Org unit", "Functions", "Purpose"], [
    ["Newport News Waterworks", "Company", "Top node; creates the company BP and currency"],
    ["NNWW Service Organization", "Service Organization", "Owner of cases and service orders; maps to the S/4 service organisation for service-order replication"],
    ["NNWW Sales Organization (technical)", "Sales Organization", "Only for the sales area required on service orders (sales org / distribution channel / division as in S/4)"],
    ["Customer Service Center; Billing; Credit & Collections; Metering & AMI; Field Services Dispatch; Water Quality; Cross-Connection Control; Engineering / New Service; Supervisors", "Service (service unit)", "Routing teams (proposal – align with NNWW organisation)"],
], [2.6, 1.5, 2.9], size=7.6)
steps([
    ("Create org units", f"{AS} Company › Organizational Structure", "As above; addresses from NNWW", "SG 63–66"),
    ("Assign employees and managers", "Org unit › Employees tab", "One primary unit per employee; supervisors as managers", "SG 67"),
    ("Employees", f"{AS} Company › Employees", "Working-day calendar NNWW, time zone ET, working hours", "SG 69–72"),
    ("Distribution channel and division", f"{AS} Company › Distribution Channel / Divisions", "Mirror S/4 values used by service orders", "SG 73–74"),
    ("Plant", f"{AS} Company › Plant", "Replicated from S/4 only if products need plants", "SG 68–69"),
])
D.h("2.4 Users, roles and security", 2)
kv(["Business role (proposal)", "Main services / apps", "Restriction"], [
    ["Z_CSR – Customer service representative", "Agent Desktop, Customer Hub, Accounts, Individual Customers, Contacts, Cases, Service Orders, Contract Account, Premise, Move Process, Financials, Knowledge Base", "Read all; write own and team cases"],
    ["Z_CSR_SENIOR / Z_SUPERVISOR", "As CSR + approvals, analytics stories, case reassignment", "Org unit: My Service Org"],
    ["Z_BILLING", "Cases, Contract Account, Financials (invoice reversal, manual posting), Premise", "Org unit: Billing"],
    ["Z_COLLECTIONS", "Cases, Contract Account, Financials, Locks, Payment Arrangements, AMI reconnect", "Org unit: Credit & Collections"],
    ["Z_METERING", "Cases, Premise (meter reads, AMI ping), Service Orders", "Org unit: Metering & AMI"],
    ["Z_FIELD_DISPATCH / Z_WATER_QUALITY / Z_NEW_SERVICE", "Cases, Service Orders, Premise", "Own org unit"],
    ["Z_ADMIN / Z_INTEGRATION_ADMIN", "Settings, Extensibility, Integration apps (communication systems, value mapping, message monitoring)", "Admin switch; unrestricted"],
    ["Technical roles", "API user for service orders (serviceOrderService read); communication users per system", "Unrestricted / no access"],
], [2.1, 3.3, 1.6], size=7.4)
steps([
    ("Business roles", f"{AS} Users and Control › Roles › Business Roles", "Create roles above; SKUs; services; restriction rules; app list; activate", "SG 204–208"),
    ("Utilities business services", "Role › Business Services", "contractAccountService, financialsService, moveIntegrationService, premiseService, commonIntegrationService, valueMappingService", "SG 215–234"),
    ("Security policy", f"{AS} Users and Control › Security Policies", "City password standard (fallback only – SSO is primary)", "SG 235–236"),
    ("IAS trust", f"{AS} Users and Control › IdP Configuration › Download Metadata; IAS › Applications › SAML 2.0", "Subject = e-mail; IAS federated to City AD / Entra ID", "SG 237–238"),
    ("Activate IdP", "Configure IdP › Trusted Identity Provider › Add", "Set Active and Default", "SG 237"),
    ("Business users", f"{AS} Users and Control › Users › Business Users", "One per employee (unique e-mail); assign roles. Decide on SCIM provisioning before any local users are created", "SG 198–199, 239–241"),
    ("CSRF mode", f"{AS} Users and Control › Settings", "Strict (change to None only if Microsoft Teams integration is adopted)", "SG 239, 753"),
])

# ================================================================ 4 customer model
D.page_break()
D.h("3. Customer Model and Master Data", 1)
steps([
    ("BP code lists", f"{AS} Business Partners › Industries, Titles, Legal Forms, Name Prefixes …", "Align with S/4 BP customising (value mapping for replicated codes)", "SG 243–247"),
    ("Relationship types", f"{AS} Business Partners › Relationships", "Z-types: Landlord–Tenant, Property Manager of, Authorised Party for, Critical-Need Contact for; mirror S/4 relationship categories", "SG 246–247"),
    ("Identification types", f"{AS} Business Partners › Identification Types", "Driver licence (masked), customer PIN; no full SSN stored", "SG 247"),
    ("Customer roles", f"{AS} Customers › Customer Roles", "Customer (default) – prospects not used", "SG 253"),
    ("Contacts", f"{AS} Contacts › Departments, Functions, VIP", "Property management, accounts payable; VIP for key accounts", "SG 287–288"),
    ("Duplicate check", f"{AS} Machine Learning › Generative AI › Duplicate Check (or Duplicate Check › Check Configuration)", "GenAI duplicate check for Account and Individual Customer (only one variant can be active)", "SG 544–545, 815–818"),
    ("Code-list restrictions", f"{AS} Extensibility › Code List Restrictions", "Validation Relevant = off for replicated fields to avoid load errors", "SG 254–256"),
    ("BP number range", f"{AS} Business Partners › Number Range", "Internal range for SCv2-created BPs, aligned with S/4 external range", "SG 244"),
])

# ================================================================ 5 channels
D.h("4. Agent Desktop, Channels, Notes and Knowledge", 1)
D.h("4.1 Agent desktop and timeline", 2)
steps([
    ("General settings", f"{AS} Agent Desktop › General Settings", "Create activity from interaction – inbound and outbound; Open Agent Desktop", "SG 297–298"),
    ("Timeline", f"{AS} Timeline › Timeline Configuration", "Show case, service-order, e-mail, phone, move, payment events on account / individual customer / case", "SG 292"),
    ("In-person interactions", f"{AS} In-Person Interaction › Types", "Z-types: Walk-in counter, Field visit (individual customers only)", "SG 309–313"),
    ("Utilities agent desktop", "Adaptation of Agent Desktop", "Search by contract account and premise; Create › Move-In / Move-Out / Make Payment", "AO 49"),
])
D.h("4.2 Phone (CTI) and chat", 2)
steps([
    ("Provider", f"{AS} Agent Desktop › Live Interaction Widget Settings", "New contact-centre vendor (TBD): provider name, ID, URL; channels Phone and Chat active; Identify Customer By ANI / contract account (Custom_1)", "SG 299–300, 310–311"),
    ("CTI configuration", "Phone Calls › CTI Configuration", "Provider URL; add provider domain to CSP script source", "SG 796–797"),
    ("Call results", "Phone Calls › Call Results", "Resolved, Case created, Callback required, Transferred, Abandoned", "SG 795–798"),
    ("CAD mapping", "Vendor adapter (SC-I01)", "ANI, CustomerID, Custom_1 = contract account, Custom_2 = IVR intent, Custom_3 = IVR auth flag, RecordingId", "SG 333–345"),
])
D.h("4.3 E-mail", 2)
steps([
    ("Mail transfer agent", f"{AS} Email › MTA", "Decision: City SMTP relay (removes 20-channel limit and 8,000/day outbound cap) vs SAP default", "SG 590–598"),
    ("Mailbox forwarding", "City Microsoft 365", "Server-side auto-forward of each shared mailbox to the tenant address (MIME preserved); allow text/html", "SG 586–587"),
    ("Channels", f"{AS} Email › Channels", "customerservice@, billing@, collections@, waterquality@, backflow@ → Object Case, case type per mailbox, default account; two-step verification", "SG 306–307, 587–588"),
    ("Templates", f"{AS} Email › Templates", "Branding (NNWW HTML), signature per employee, acknowledgement, status update, resolution, approval request / response", "SG 588–589, 595–598"),
    ("Monitoring", "Email › Monitor", "Inbound / outbound monitor; reprocess failures", "SG 318, 589–605"),
])
D.h("4.4 Knowledge base, notes, attachments, library", 2)
steps([
    ("Knowledge provider", f"{AS} Integration › Communication Configuration › copy 'Knowledge Base Provider: SAP Build Work Zone'", "Work Zone (licensed): SAML trusted IdP + OAuth client in Work Zone; outbound communication system with OAuth 2.0 SAML bearer; API path for KB search", "SG 300–306, 321–327"),
    ("Note types", f"{AS} Data Administration › Note Types", "User-defined codes start with Z, 2–4 characters; in-use types cannot be deleted. ZCST Customer statement, ZINT Internal, ZRES Resolution, ZFLD Field note, ZREG Regulatory, ZMIG Migrated note (CRM history)", "SG 721"),
    ("Note type assignment", f"{AS} Data Administration › Note Types Assignment", "Per business service: Enabled, Internal, Updatable By, Update Latest Only, Deletable By, Delete Latest Only, Max Count – values in the table below. A type cannot be unassigned once a note exists; assign ZMIG before the first migration mock", "SG 721–722"),
    ("Note templates", f"{AS} Feature Activation Hub (Note Templates) › Data Administration › Note Template", "Add apps sap.crm.templateservice.uiapp.template (agents) and …templateAdmin (admins) to the business roles; HTML layout with placeholders such as {{givenName}}; restrict by org unit where needed. Usable in Cases only. Templates in the table below", "SG 722–724"),
    ("Attachment / link types", f"{AS} Data Administration › Attachment and Link Types / Assignment", "ZOWN Ownership / lease, ZDTH Death certificate, ZBNK Bankruptcy order, ZPHO Photo, ZWQR Water-quality result, ZLFC Laserfiche link", "SG 713–714"),
    ("Attachment configuration", f"{AS} Data Administration › Attachment Configuration; MIME Types", "Size limit per City policy (≤200 MB); PDF, JPG, PNG, DOCX, XLSX, MSG", "SG 714–720"),
    ("Library", "Library › folders and access", "CSR reference: rate schedules, policies, scripts", "SG 766–775"),
])
D.body("Note types and rules (proposal – confirm in the BPD-03 workshop 'Forms, notes, attachments and library'):", "Notes:")
D.table(["Note type", "Use", "Assigned to", "Internal", "Updatable By", "Deletable By", "Max Count"], [
    ["ZCST Customer statement", "What the customer said or asked, in their words", "Case, Account, Individual Customer, Phone Call", "No", "Self (Update Latest Only)", "None", "–"],
    ["ZINT Internal", "Working notes between agents and back office", "Case, Account, Individual Customer, Phone Call, Task", "Yes", "Self", "None", "–"],
    ["ZRES Resolution", "How the case was resolved; feeds the closure summary", "Case", "No", "Self (Update Latest Only)", "None", "1"],
    ["ZFLD Field note", "Findings from field work (Clevest / S/4 order completion)", "Case", "Yes", "None", "None", "–"],
    ["ZREG Regulatory", "Water-quality, LCRR, backflow and formal-complaint evidence", "Case", "Yes", "Self (Update Latest Only)", "None", "–"],
    ["ZMIG Migrated note", "CRM 7.0 history loaded by data migration (step A4a)", "Phone Call, Email, Task, Case (+ Account, Individual Customer if in scope)", "Yes", "None", "None", "–"],
], [1.2, 1.7, 1.6, 0.5, 0.9, 0.6, 0.5], size=6.6)
D.body("Note templates (Cases only; proposal – confirm per case type in the BPD-03 / BPD-04 / BPD-05 / BPD-07 workshops). Templates give a consistent free-text narrative; structured facts stay in the case intake forms, so the agent is not asked twice:", "Templates:")
D.table(["Template", "Case type", "Note type", "Sections / placeholders"], [
    ["Identity verification", "All", "ZINT", "Caller, relationship to account, verification method, result"],
    ["High-bill investigation summary", "Billing inquiry", "ZRES", "Period, usage vs prior year, AMI hourly finding, leak indication, outcome"],
    ["Adjustment justification", "ZADJ", "ZINT", "Adjustment type, policy limit, amount, evidence, approver"],
    ["Water-quality complaint", "ZWQL", "ZREG", "Symptom, location, sample taken, lab reference, customer advice given"],
    ["Payment arrangement agreed", "ZPAY", "ZRES", "Amount, instalments, first due date, broken-promise rule explained"],
    ["Disconnection-hold decision", "ZCOL", "ZINT", "Hold reason (medical, weather, dispute), evidence, end date, approver"],
    ["Move details confirmed", "ZMOV", "ZRES", "Move date, premise, final-read method, deposit, order created"],
], [1.6, 1.0, 0.7, 3.7], size=6.6)

# ================================================================ 6 case management
D.page_break()
D.h("5. Case Management", 1)
steps([
    ("Service catalogs", f"{AS} Service Catalogs › Catalog Definition", "Four catalogs (Billing & Payments, Customer & Account, Metering & Field, Regulatory), ≤4 levels; import from workshop workbook – IDs permanent, deactivation irreversible", "SG 388–391"),
    ("Status dictionary", f"{AS} Cases › Status Dictionary Entries", "Z1 Pending Back Office, Z2 Field Order Created, Z3 Pending Approval, Z5 Field Work Completed, Z6 Regulatory Review (In process / Processor); Z7 Awaiting Third Party (In process / Requestor)", "SG 368–369"),
    ("Status schemas", f"{AS} Cases › Status Schemas", "ZA Standard, ZF Field, ZR Regulatory (statuses per Case Design §2.4)", "SG 369–370"),
    ("Priorities", f"{AS} Cases › Priorities", "Colours for Immediate / Urgent / Normal / Low", "SG 371"),
    ("Party schema", f"{AS} Cases › Party Schema", "Processor (40) and Service & Support Team (28) consistent with routing", "SG 370–371"),
    ("Case types", f"{AS} Cases › Case Types › copy Sample", "16 types (next table); phases and steps; number range; catalog assigned while draft; relationship settings for ZINC (subcases complete with parent)", "SG 365–367"),
    ("Service levels", f"{AS} Cases › Service Levels", "SL-STD, SL-FIN, SL-FLD, SL-URG (24×7 calendar), SL-REG; one definition per priority variant", "SG 372–373"),
    ("SLA determination", f"{AS} Cases › Service Level Determination", "Rules: case type × category × priority", "SG 373–374"),
    ("Routing to team", f"{AS} Cases › Case Routing to Team", "Rules: case type, category, division, language, account class → service unit", "SG 375–376"),
    ("Routing to employee", f"{AS} Cases › Case Routing to Employee", "Supervisors and key-account handlers only", "SG 374–375"),
    ("E-mail to case", "Email channel settings", "Case type per mailbox; enable ML case-type determination after 6 months", "SG 306, 532"),
    ("Auto-creation monitor", f"{AS} Cases › Case Auto Creation Monitoring", "Daily check by supervisor", "SG 387"),
])
kv(["Case type", "Schema", "Service level", "Catalog", "Key flow features"], [
    ["ZBIL Billing inquiry", "ZA", "SL-STD", "Billing & Payments", "Guided steps; letter request"],
    ["ZHBL High bill / usage", "ZF", "SL-STD", "Billing & Payments", "Mashup Sentryx usage; subcase ZADJ; service order"],
    ["ZADJ Adjustment / credit", "ZA", "SL-FIN", "Billing & Payments", "Input + validation; approval step"],
    ["ZPAY Payment & arrangement", "ZA", "SL-STD", "Billing & Payments", "Customer Hub actions"],
    ["ZCOL Collections / disconnection", "ZA", "SL-URG / SL-STD", "Billing & Payments", "Approval for holds; autoflow on reconnect"],
    ["ZMOV Move exception", "ZA", "SL-STD", "Customer & Account", "Deep link to S/4 owner allocation / mass move"],
    ["ZACC Account maintenance", "ZA", "SL-STD", "Customer & Account", "Attachments (ownership, death certificate)"],
    ["ZMTR Meter / AMI", "ZF", "SL-FLD", "Metering & Field", "AMI ping; service order"],
    ["ZFLD Field service", "ZF", "SL-FLD / SL-URG", "Metering & Field", "Service order; autoflow Z2 / Z5"],
    ["ZWQL Water quality", "ZR", "SL-URG / SL-REG", "Regulatory", "Form; service order; supervisor to-do"],
    ["ZBKF Backflow", "ZR", "SL-STD / SL-REG", "Regulatory", "Form; deep link to S/4 EAM"],
    ["ZNSV New service", "ZF", "SL-STD", "Metering & Field", "Chargeable service order"],
    ["ZTPJ Third party", "ZR", "SL-STD", "Billing & Payments", "Status Z7"],
    ["ZCMP Complaint / compliment", "ZR", "SL-STD / SL-REG", "Customer & Account", "Approval; letter"],
    ["ZINC Main break", "ZF", "SL-URG", "Metering & Field", "Parent–child; mass e-mail"],
    ["ZBPM Back-office exception", "ZA", "SL-STD", "Billing & Payments", "Created by S/4 event (SC-I04)"],
], [1.9, 0.6, 1.1, 1.3, 2.1], size=7.2)
D.h("5.1 Business flow, approvals, forms and alerts", 2)
steps([
    ("Autoflow", f"{AS} Business Flow › Autoflow (≤50 rules / entity)", "Case: SLA breach → supervisor notification; completed → resolution e-mail; category change → re-route. Service Order: status change → update case status (Z2 / Z5) and customer e-mail", "SG 557–563"),
    ("Scheduled autoflow", f"{AS} Business Flow › Scheduled Autoflow", "Customer Action > 10 days → reminder; callback due; regulatory milestone − 2 days", "SG 564–569"),
    ("Approvals", f"{AS} Business Flow › Approval", "ZADJ by amount band; ZCOL holds / waivers; ZCMP formal response. Parallel only (no sequential) – ≤10 steps / approvers", "SG 571–576"),
    ("Feedback", f"{AS} Business Flow › Feedback", "Not activated (Qualtrics not licensed)", "SG 576–578"),
    ("Forms", "Forms › Create Forms", "Water-quality intake, leak-adjustment request, backflow test dispute, main-break report (no personal data)", "SG 428–438"),
    ("Internal alerts", f"{AS} Alerts › Alert Groups / Alert Types", "Repeat contact (≥3 cases in 30 days), open complaint, key account", "SG 583–585"),
])

# ================================================================ 7 extensibility
D.h("6. Extensibility Configuration", 1)
steps([
    ("Extension fields – Case", f"{AS} Extensibility › Extensibility Administration › Case › Custom Fields", "Contract account, premise, installation, division, S/4 order no./status, BPEM no., device no., AMI alert type, adjustment amount / reason, jurisdiction, regulatory flag, letter type, callback date", "SG 92–100"),
    ("Extension fields – Individual Customer / Account", "… › Individual Customer / Account", "Language preference, critical-need flag, bankruptcy status, owner / tenant", "SG 92"),
    ("Extension fields – Contract Account / Premise / Move / Service Order", "… › entity", "Per Case Design §3 (bankruptcy, PromisePay, jurisdiction, hydrant, backflow, LCRR material, access notes; move reason; order premise / installation / device)", "SG 92; AO 50–56"),
    ("Custom logic enablement", "SAP support ticket", "Request custom logic for Case, Move Integration Service, Contract Account, Individual Customer, Account, Service Order", "SG 101, 122"),
    ("Validations / determinations", "Extensibility Administration › entity › Validations / Determinations", "Per Case Design §2.8 and §3 (SC-X04) – re-key per tenant (not transported)", "SG 101–106"),
    ("External hook", "Extensibility Administration › Case › External Hooks", "Pre-hook to CPI endpoint checking open S/4 orders / BPEM", "SG 107–110"),
    ("Page layouts and rules", f"{AS} Extensibility › Page Layouts / Dynamic Property Rules", "Layouts per business role; mandatory fields by case type", "SG 123–129"),
    ("Mashups", f"{AS} Extensibility › Mashups", "S/4 Fiori deep links (owner allocation, BPEM, backflow, service-order list); Sentryx usage; CAA1 web GUI (if kept)", "SG 133–146; AO 19"),
    ("Letter request custom service", f"{AS} Extensibility › Custom Services", "Entity-based custom service 'Request Letter' → CPI (SC-X01)", "SG 152–156"),
])

# ================================================================ 8 utilities add-on
D.page_break()
D.h("7. Utilities Add-On Configuration", 1)
steps([
    ("Communication system", f"{AS} Integration › Communication Systems", "Display ID = S/4 business system ID; inbound certificate; outbound to CPI host (client certificate / OAuth – not Basic in PRD)", "AO 4–5; SG 780–782"),
    ("Communication configurations", f"{AS} Integration › Communication Configurations › copy", "Premise, Move, Common, Financials, Collections, Contract Account, Master Data (+ 'Integrate Customer Insights with Alerts'); API paths = iFlow endpoints; activate HTTP Data services in scope", "AO 5–6"),
    ("General settings", f"{AS} Utilities › General Settings", "Meter Reading Table switch on", "AO 12–13"),
    ("Code-list import", f"S/4: report ISU_C4C_V2_CODE_LIST_MAPPING → {AS} Utilities › General Settings › Import", "Meter-reading reasons, invoice-reversal reasons, all lock reasons, disconnection process variant and activity status", "AO 13, 23–24, 37"),
    ("Dynamic code lists", f"{AS} (entity) › field", "NNWW-specific codes where S/4 has none", "AO 13–14"),
    ("Move settings", f"{AS} Utilities › Move Processes › General", "Date threshold (e.g., −30 / +60 days – confirm); default address type Premise; country US; USD; default CA New; services active; show deposit and alerts", "AO 14"),
    ("Terms & conditions", f"{AS} Utilities › Move Processes › Terms & Conditions", "NNWW service terms text", "AO 15"),
    ("Adaptation (unhide)", "Adaptation mode", "Disconnection Documents card and tab, Create Invoice, Actions / Reverse, Locks tab, Bank Data tab, Generate Summary, AMI Reconnect, Alerts section; Show Financial Metrics", "AO 20–37, 45"),
    ("Utilities Insights", "Settings (Activate Utilities Insights)", "Enable GenAI premise consumption summary", "AO 34; SG 550"),
    ("Contract-account creation", "S/4 SICF /sap/bc/gui/sap/its/webgui; SCv2 HTML mashup CAA1", "Only if decided (recommended: create CAs in move / transfer only)", "AO 19"),
    ("Object search", "Move configuration › HTTP Data 'Get Utilities Object IDs'", "Deploy iFlow; bind isu_c4c_v2_object_search", "AO 46–47"),
    ("External alerts", "S/4: FM from ISU_C4C_V2_ALERTS_GET (Note 3618340); CPI 'Get Alerts' sample", "NNWW alert logic (SC-E03)", "AO 45–46"),
    ("Audit log", "S/4 table ISU_C4C_V2_AUDIT / view ISU_C4C_V2_ADT_V", "Retention and audit reporting agreed with NNWW Security", "AO 48"),
])
D.h("7.1 S/4HANA notes and proxies", 2)
steps([
    ("Software level", "S/4 system", "S/4HANA 2025 on RISE (SOW target; above the IS-UT 808 FPS1 minimum of the guides); re-validate Note 3502558, premise-replication Note 3484932 and crosswalk Note 3253818 for 2025", "IL 8, 11, 26"),
    ("Previous-release notes", "SNOTE", "3664153, 3646536, 3674953, 3675062, 3675006, 3625979, 3669455 (+3400650), 3675547 – with their manual steps", "AO 11–12"),
    ("Current-release notes", "SNOTE in order", "3570297, 3343911, 3681432, 3691972, 3691975; 3677508, 3677573, 3678732 (pre 3431888), 3676682; 3691715, 3691716, 3691733 (pre 3555616), 3691714 (pre 3572538, 3659632), 3691720 (pre 3664153); 3683175", "AO 9–11"),
    ("Service definitions", "SE80 package ISU_C4C_PROXY", "Create / adjust ISU_C4C_V2_CA_PAYMENT_DATA, _PREMISE_BP, _CA_OVERVIEW, _BP_UTIL_DATA, _CONTRACTS_GET, _INVOICES, _BILL_DOCUMENT, _INSTALLMENT_PLAN, _PAYMENT_PLAN; activate", "AO 7–12"),
    ("Repair", "Reports WS_MANUAL_WEBI_AFTER_IMPORT, WEBI_CHECK_REPAIR", "Only if generation errors", "AO 8"),
])

# ================================================================ 9 service orders
D.h("8. Service Orders and Products", 1)
D.h("8.1 SCv2 service order configuration", 2)
steps([
    ("Enable service orders", "SAP incident CEC-CRM-SRVO", "Request for all three tenants", "SG 402"),
    ("Service order types", f"{AS} Service Orders › Service Order Types", "ZLK Leak investigation, ZMT Meter test, ZTO Turn-on / off on request, ZPF Pressure / flow check, ZWQ Water-quality visit, ZNC New connection, ZMS Meter size change, ZHY Hydrant meter", "SG 402–403"),
    ("Priorities, user status, rejection reasons, item status, item categories", f"{AS} Service Orders › …", "Priorities as case; user status mirrors S/4 MSO statuses; rejection 'Customer cancelled', 'Duplicate', 'No access'", "SG 403–406"),
    ("Party schema", f"{AS} Service Order › Party Schema", "Account, Contact, Bill-To, Payer, Service and Support Team", "SG 406–407"),
    ("Value mapping", f"{AS} Integration › Value Mapping (group under 'Integration with SAP S/4HANA')", "Order type → MSO1 / item category per process; priority; user status; rejection reason; distribution channel; division; item category; UoM; note types", "SG 788–789; SI 7–8"),
    ("Enterprise org model", "iFlow parameter + ID mapping", "Set per S/4 org model; map service organisation and sales area IDs (ID mapping or Data Import – org replication not available)", "SG 410–411"),
    ("Webhooks", "Communication configuration HTTP Data", "Pricing simulation optional for chargeable orders; warranty determination not used", "SG 407–409"),
    ("Authorisation", "Role › business service 'Service Order (S/4HANA)'", "Verify the service name present in the tenant (documentation differs)", "SG 231, 411; SI 4"),
])
D.h("8.2 Products", 2)
steps([
    ("Product replication", "Communication configuration 'Replicate Product from SAP S/4HANA' + iFlow", "SERV service products used on NNWW orders (and resource-related products if needed)", "SG 609"),
    ("UoM and sales status", f"{AS} Products › Units of Measure / Sales Status Schema", "Aligned with S/4", "SG 606–608"),
])
D.h("8.3 S/4HANA Service – Maintenance Service for Utilities", 2)
steps([
    ("FI-CA for service", "IMG › Service › Master Data › Contract Account › Define Basic Settings", "Activate FI-CA as open-item accounting (available since S/4HANA 2023 FPS00, so in the 2025 target; check the Note 3330419 restrictions for 2025)", "MS 4"),
    ("Item-based accounting", "IMG › Service › Transactions › Settings for Service Transactions › Integration", "Enable item-based accounting (PM order as CO object)", "MS 4"),
    ("Organisational model", "HRALX / PLOGI; org units for service", "Service organisation and service team; BP–org unit integration", "MS 4–8"),
    ("Partner processing", "Partner determination procedures", "Sold-to access sequence IUEQ (activity partner → preceding sold-to → IS-U device sold-to)", "MS 9"),
    ("Products", "Material type SERV; item category groups DIEN / LEIS / NORM", "Maintenance-service products per NNWW service order type", "MS 13"),
    ("Transaction types", "MSO1 order / MSI1 item (MSQ1 quotation if used)", "Item category per NNWW process", "MS 14–15"),
    ("PM integration", "Map order types; map priorities", "MSO1 + MSI1 → NNWW PM order types (e.g., leak, meter test, new connection); priority mapping", "MS 16–17"),
    ("Billing", "BSVO / SVOB, copy control; DIP profile MS000001 for resource-related billing", "Billing on completion for fixed-price services; FI-CA posting", "MS 17–21"),
    ("Notes", "SNOTE", "3246547 (IS-U integration with S/4HANA Service), 3330419 (restrictions documented for 2023; re-check for 2025)", "MS 4"),
])

# ================================================================ 10 integration
D.page_break()
D.h("9. Integration Configuration", 1)
D.h("9.1 Connectivity and certificates", 2)
steps([
    ("Cloud Connector", "Cloud to On-Premise › Access Control", "ABAP system, HTTPS, virtual host:443; resources /sap/bc/srt/ (utilities) and /sap/opu/odata/ (service orders); principal type None", "IL 19–20"),
    ("Certificate trust", "S/4 Maintain Certificate Trust List", "Upload CPI tenant certificate (Base-64)", "IL 9–10"),
    ("Integration admin role", f"{AS} Users and Control › Roles", "Services: adminService, dataConnectorService, inbound/outboundDataConnectorService, valueMappingService, externalIdMappingService …; apps: Communication Systems, Message / Event Monitoring, Value Mapping, External ID Mapping", "SG 776–778"),
])
D.h("9.2 S/4HANA web services", 2)
steps([
    ("Outbound consumer proxies", "SOAMANAGER › Web Service Configuration", "CO_ISU_C4C_V2_PREM_CONNOBJ_REP, CO_FKK_MDG_CONTRACT_ACCOUNT_BU, CO_ISU_C4C_V2_POD_REPL, CO_ISU_C4C_V2_UTIL_PREMISE_POD – logical port to CPI endpoint, X.509, SAP RM", "IL 10–11"),
    ("Inbound services", "SOAMANAGER › Simplified Web Service Configuration", "All isu_c4c_v2_* services in scope (≈47) – X.509 or basic for the CPI user", "IL 12–14"),
    ("Service order OData", "/IWFND/MAINT_SERVICE", "API_SERVICE_ORDER_SRV and API_BUSINESS_PARTNER; technical user role", "SI 5–6"),
    ("Service order notification", "SPROXY CO_CRMS4_SRVO_NOTIFY_REQUEST → WSDL; SOAMANAGER domain, logon data, integration scenario", "Endpoint <CPI>/cxf/S4/CNS/ServiceOrderNotification_Out", "SI 6–7"),
])
D.h("9.3 Cloud Integration", 2)
steps([
    ("Copy packages", "Discover › Integrations", "SCv2 for Utilities Master Data / Contract Account / Premise; SAP Service Cloud Integration with SAP S/4HANA (service orders, products); never edit originals (Note 3531297)", "IL 14–16; SI 9"),
    ("Security material", "Monitor › Security Material", "S/4 technical user; SCv2 communication-system user; SCv2 API user (service orders)", "IL 15; SI 9–10"),
    ("Configure sync iFlows", "Automated Integration Flow Deployment Configurator", "CloudConnectorLocationID, S4Client, S4HostandPort → Deploy All", "IL 17–18"),
    ("Replication iFlows", "Configure › Receiver = SCv2 host:443", "Premise connection object, contract account, POD, premise-POD", "IL 18–19"),
    ("Service order iFlows", "Configure both directions", "Is application extension enabled = true → utilities extension iFlow (SC-I03); Extension_Enabled; ReceiverDisplayId; SAP client; currency USD; language EN", "SI 10–12"),
    ("Custom exits", "Externalized parameters", "Custom Exit / Request Exit / Response Exit = true where NNWW fields are mapped (SC-X03)", "IL 29–33"),
    ("NNWW iFlows", "Own package 'NNWW SCv2 Extensions'", "Alerts (SC-E03), letter request (SC-X01), S/4 events → cases (SC-I04), USPS (SC-I05), IVR / SEW APIs (SC-I02 / SC-I06)", "Solution Design §8.3"),
])
D.h("9.4 SCv2 integration objects", 2)
steps([
    ("Communication systems", f"{AS} Integration › Communication Systems", "S/4 (via CPI), Work Zone (KB), CTI vendor if server-side", "SG 780–782"),
    ("Service order configuration", "Copy 'Integrate Service Order with External System'", "Inbound replicate / confirm; outbound path /http/c4c/v2/s4/serviceOrderToS4", "SI 8–9"),
    ("External ID mapping", f"{AS} Integration › External ID Mapping", "Checked after initial load", "SG 790"),
    ("Monitoring", "Integration › Message Monitoring / Event Monitoring", "Daily check; alert routing to 24/7 support", "SG 778–779"),
])
D.h("9.5 Replication set-up and initial load", 2)
steps([
    ("Contract accounts", "DRFIMG: BO type DRF_0036, outbound implementation DRF_0036_3, PACK_SIZE_BULK = 20; FQEVENTS 1031 → FKK_MDG_OUTBOUND", "Target = SCv2 business system", "IL 21–23"),
    ("Technical objects", "BAdI ISU_C4C_V2_TECH_OBJS_REPL; report ISU_C4C_V2_TECH_OBJECTS_REPL; SWE2 receiver ISU_C4C_V2_TECHOBJ_REP (CONNOBJ change; PREMISES create / change)", "Replace old technical-master-data flow in Master Data configuration", "IL 25–27"),
    ("Business partners", "DRFOUT outbound implementation 986_3", "BPs and relationships after CVI", "IL 28"),
    ("Initial load order", "—", "1 Contract accounts → 2 technical objects → 3 business partners → 4 products; small chunks, check Message Monitoring after each", "IL 20"),
])

# ================================================================ 11 AI & analytics
D.h("10. AI and Analytics", 1)
# AI configuration – content of the AI Configuration Design v1.0, read at build time so both documents stay aligned
import docx as _docx
_AI = os.path.join(os.path.dirname(OUT), "NNWW_SCv2_AI_Configuration_Design_v1.0.docx")
AI_T, AI_X, _cur = {}, {}, ""
if os.path.exists(_AI):
    _d = _docx.Document(_AI)
    for _el in _d.element.body.iterchildren():
        _tag = _el.tag.split("}")[1]
        if _tag == "p":
            _p = _docx.text.paragraph.Paragraph(_el, _d)
            if _p.style.name.startswith("Heading"):
                _cur = _p.text.strip().split(" ", 1)[-1]
            elif _p.text.strip() and _cur:
                AI_X.setdefault(_cur, []).append(_p.text.strip())
        elif _tag == "tbl" and _cur:
            _t = _docx.table.Table(_el, _d)
            AI_T.setdefault(_cur, [[c.text.strip() for c in r.cells] for r in _t.rows])


def ai_bullets(key):
    for t in AI_X.get(key, []):
        lead, _, rest = t.partition(". ")
        D.bullet(rest, lead + ".") if rest and len(lead) < 45 else D.bullet(t)


def ai_table(key, widths, size=7.4):
    if key in AI_T:
        D.table(AI_T[key][0], AI_T[key][1:], widths, size=size)


D.body("SAP Service Cloud V2 AI is configured as SAP-delivered features only – Intelligent Services (classic machine learning, embedded), generative AI on SAP AI Units, "
       "and Joule. This chapter carries the full AI Configuration Design v1.0: principles, licensing, the feature catalogue with NNWW decisions, rollout, configuration steps, "
       "prompts, AI Unit usage, governance, testing, KPIs and open decisions. Analytics configuration closes the chapter (10.12).")
D.h("10.1 AI principles", 2)
ai_bullets("Principles")
D.h("10.2 Licensing and consumption model", 2)
for t in AI_X.get("Licensing and Consumption Model", []):
    D.bullet(t)
D.h("10.3 AI feature catalogue and decisions", 2)
ai_table("Feature Catalogue and Decisions", [1.1, 0.7, 1.4, 1.4, 1.0, 0.8, 0.6], size=6.8)
D.h("10.4 AI rollout plan", 2)
ai_table("Rollout Plan", [0.8, 1.2, 3.0, 2.0])
for t in AI_X.get("Rollout Plan", []):
    D.body(t)
D.h("10.5 AI configuration steps", 2)
if "Configuration Steps" in AI_T:
    steps([tuple(r[1:5]) for r in AI_T["Configuration Steps"][1:]])
else:
    steps([
        ("Generative AI", "SAP incident CEC-CRM-ML; role › mlScenarioManagementGenAIService", "Case summary, e-mail drafter, account synopsis, AI duplicate check, business-information extraction, Utilities Insights; PII-removal exit", "SG 538–550"),
        ("Intelligent services", f"{AS} Machine Learning › Intelligent Service", "After ~6 months of cases: case categorisation, case-type determination, similar-case recommendation, sentiment", "SG 517–537")])
ai_screens({"S072", "S071", "S074", "S076"}, "used by the AI configuration steps above")
D.h("10.6 E-mail drafter prompt catalogue", 2)
for t in AI_X.get("E-mail Drafter Prompt Catalogue", []):
    D.body(t)
ai_table("E-mail Drafter Prompt Catalogue", [1.4, 1.4, 4.2])
D.h("10.7 AI Unit usage model", 2)
for t in AI_X.get("AI Unit Usage Model", []):
    D.body(t)
ai_table("AI Unit Usage Model", [2.0, 3.4, 1.6])
D.h("10.8 AI governance", 2)
ai_table("Governance", [1.6, 5.4])
D.h("10.9 AI testing", 2)
for t in AI_X.get("Testing", []):
    D.bullet(t)
D.h("10.10 AI KPIs", 2)
ai_table("KPIs", [4.0, 3.0])
D.h("10.11 AI open decisions", 2)
ai_table("Open Decisions", [0.4, 4.8, 1.8])
D.h("10.12 Analytics configuration", 2)
steps([
    ("SAC single sign-on", f"{AS} Analytics › SSO Configuration for SAP Analytics Cloud", "Onboard SAC tenant; two IAS SAML applications; link IdP", "SG 731–734"),
    ("Stories", "Analytics › Design Stories / Standard Stories", "Copy SAP_Case Insights, Agents Performance, Case Escalation, SLA Compliance; publish to supervisor role", "SG 734–745"),
])
ai_screens({"S045", "S046", "S047"}, "analytics configuration")

# ================================================================ 12 go-live
D.h("11. Transport, Data Migration and Go-Live Checklist", 1)
kv(["#", "Check"], [[i + 1, c] for i, c in enumerate([
    "All change projects published, transported and published in PRD; non-transportable items re-keyed from this guide",
    "Custom logic, code-list restrictions and custom services re-created and tested in PRD",
    "IAS / SSO active; business users provisioned; roles assigned; SCIM decision applied",
    "Communication systems and configurations active in PRD with PRD endpoints; certificates valid; Cloud Connector location IDs correct",
    "Initial load complete (CA, technical objects, BP, products); External ID mapping checked; Message Monitoring clean",
    "CRM interaction history (24 months) imported (SC-C01); counts reconciled",
    "E-mail forwarding switched from CRM to SCv2 mailboxes; CTI vendor pointed to PRD tenant",
    "Service-order end-to-end test SCv2 → S/4 MSO → PM → Clevest → status back passed in QA",
    "Go-live date set in Tenant Configuration; CRM 7.0 switched to read-only",
])], [0.4, 6.6], size=8)

D.h("12. SAP Documentation Gaps to Resolve", 1)
kv(["Topic", "Gap / inconsistency", "Action"], [
    ["Change project", "Only some entities are listed as transportable; org structure and case types are not stated", "Keep configuration workbook; verify in first transport"],
    ["Menu paths", "Different paths given for change project, IdP configuration, code-list import and value mapping", "Confirm in tenant during build"],
    ["Utilities roles", "No consolidated list of utilities business services / roles", "Use service list in §2.4; test role by role"],
    ["Service-order service name", "serviceOrderService vs s4hopServiceOrderService", "Verify in tenant"],
    ["Utilities service-order extension iFlow", "'Support for Utilities' ProcessDirect target not named", "Raise with SAP (component CEC-CRM-UTIL); NNWW extension iFlow SC-I03 as fallback"],
    ["Contract-account DRF", "Guide refers to 'SAP Marketing Cloud' business system (copy error)", "Use SCv2 business system"],
    ["Software level", "Guides state IS-UT 808 SP0 or FPS1 minimums (written for S/4HANA 2023)", "Target is S/4HANA 2025 (SOW), above both; re-validate the listed notes and integration package versions for 2025"],
    ["Number ranges", "No central menu path in SG ch. 33", "Configure per object (BP, products, case types)"],
], [1.6, 3.0, 2.4], size=7.6)

# ================================================================ 13 system settings reference (workbook)
AREAS = [("CDD-01", "2", "Tenant Foundation"), ("CDD-02", "3", "Customer Model and Master Data"), ("CDD-03", "4", "Agent Desktop, Channels, Notes and Knowledge"),
         ("CDD-04", "5", "Case Management"), ("CDD-05", "6", "Extensibility"), ("CDD-06", "7", "Utilities Add-On"), ("CDD-07", "8", "Service Orders and Products"),
         ("CDD-08", "9", "Integration"), ("CDD-09", "10", "AI and Analytics")]
D.h("13. System Settings Reference by Configuration Area", 1)
D.body(f"Every SAP Service Cloud V2 system setting in scope for NNWW, from the System Settings Configuration Workbook {SR.WB_VER} (Configuration Reference {SR.REF_VER}), "
       "grouped by the configuration areas of chapters 2–10 and the NNWW CDDs. Sales settings and settings marked not relevant for utilities are left out. "
       "The workbook's example codes are replaced by the NNWW codes of this guide (case types, status schemas, statuses, roles, service levels). "
       "The NNWW value of each setting is agreed in the BPD workshops and recorded in the workbook's Client Decision column.")
_sum = [r for r in SR._book()["Summary"].iter_rows(values_only=True) if r and r[0] and r[1] is not None]
kv([str(c) for c in _sum[0][:7]], [[SR.adapt(c) if c is not None else "" for c in r[:7]] for r in _sum[1:]], [2.6, 0.8, 0.7, 0.7, 0.7, 0.7, 0.8], size=7.4)
for i, (cid, sec, name) in enumerate(AREAS, start=1):
    D.h(f"13.{i} {name} (chapter {sec}, {cid})", 2)
    cards = SR.settings(cid)
    for card, items in cards.items():
        D.h(f"Settings – {card}", 3)
        D.table(["ID", "Setting", "What to configure", "Key fields / values", "Path"],
                [[it["ID"], it["Setting"], " ".join(f"{n + 1}) {t}" for n, t in enumerate(SR.steps(it.get("Configuration Required (Detailed Steps)", "")))),
                  it.get("Key Fields / Values", ""), it.get("Navigation Path", "").replace("User Menu > Settings > All Settings > ", AS + " ").replace(" > ", " › ")] for it in items],
                [0.45, 1.05, 3.1, 1.3, 1.1], size=6.6)
        for it in items:  # screens not already shown under a configuration step
            f = None if it["ID"] in SHOWN else SS.shot(cid, it)
            if f:
                figure(f, f"{it['Setting']} ({it['ID']})", it["ID"])
    for sheet, groups in SR.sheets(cid):
        D.h(f"Guide – {sheet}", 3)
        for g, hdr, rows in groups:
            D.body(g, "Topic:")
            D.table(list(hdr), [list(r) for r in rows], [1.6, 5.4], size=6.8)

# ================================================================ 14 AI detail (AI repository)
import nnww_ai_detail as AID
AID.render(D, "14")

D.save(OUT)
if __name__ == "__main__":  # not when the CDD generator records this guide
    import nnww_client_alias as CA  # client name -> "Utility Client" (name only)
    print(OUT, "client name left:", CA.alias_docx(OUT))
