# -*- coding: utf-8 -*-
"""SAP Service Cloud V2 for Utilities – Solution Document, aligned with the signed scope of work
(Contract 26-2778-1108, Consulting Services for SAP System Integration and Application Management Services).

The SOW sets the contractual scope (chapter 2 and the traceability in 2.3); the solution content is taken
from the approved SCv2 design set (Solution Design v1.1, Functional Scope by Model v1.1, Case Management and
Extensibility Design v1.1, Security Roles Design v1.0, Data Migration Design v1.0, AI Configuration Design v1.0,
BPD Catalogue v1.5) and renumbered. The client name is shown as "Utility Client" (name only), as for the
other SCv2 deliverables.

Usage: python build_uc_scv2_solution_document.py
"""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_doc_copy as C

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
FIG = os.path.join(SC, "figures_scv2")
OUT = os.path.join(SC, "Latest Docs", "Utility_Client_SCv2_Solution_Document_v1.2.docx")
SD = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Solution_Design_Processes_Developments_Integration_v1.2.docx")
FS = os.path.join(SC, "NNWW_SCv2_Functional_Scope_by_Model_v1.1.docx")
CM = os.path.join(SC, "NNWW_SCv2_Case_Management_and_Extensibility_Design_v1.1.docx")
SEC = os.path.join(SC, "NNWW_SCv2_Security_Roles_Design_v1.0.docx")
DM = os.path.join(SC, "NNWW_SCv2_Data_Migration_Design_v1.0.docx")
AI = os.path.join(SC, "NNWW_SCv2_AI_Configuration_Design_v1.0.docx")
BPD = os.path.join(SC, "NNWW_SCv2_BPD_Catalogue_v1.4.docx")
VER, DATE = "v1.2", datetime.date.today().strftime("%d %B %Y")
import nnww_scv2_alignment as AL
SOW = "Contract 26-2778-1108 – Consulting Services for SAP System Integration and Application Management Services (Statement of Work)"

D = BrandedDoc("Newport News Waterworks  |  SCv2 Solution Document", f"{VER}  |  {DATE}")


def fig(name, caption):
    f = os.path.join(FIG, name)
    if os.path.exists(f):
        D.figure(f, caption, width=7.0)


D.title("SAP Service Cloud V2 for Utilities – Solution Document",
        "Target solution for customer service on SAP Service Cloud Version 2 with the Add-On for Utilities, integrated with SAP S/4HANA Utilities through SAP Integration Suite",
        "Newport News Waterworks – S/4HANA Migration Project, Track 2 (Customer Service) and Track 3 (Service Cloud integration)")
D.table(["Item", "Detail"], [
    ["Document", f"SCv2 Solution Document {VER}, {DATE}"],
    ["Contract basis", SOW + "; expected project start 19 October 2026; 16-month plan: Preparation M1, Discover M2–M3, Design M4–M5, Deliver M6–M12, Deploy M13 (go-live), Hypercare M14–M16; payment milestones per SOW section 7.1"],
    ["Purpose", "Describe the SAP Service Cloud V2 (SvC) solution that delivers the customer-service scope of the SOW: what is in and out of scope, the target architecture, the business processes, configuration, integration with SAP S/4HANA 2025, security, data migration, AI, delivery approach and open decisions"],
    ["Design basis", "SCv2 Solution Design v1.2; Configuration Guide v1.4; Development Register v1.0; Functional Scope by Model v1.1; Case Management and Extensibility Design v1.1; Security Roles Design v1.0; Data Migration Design v1.0; AI Configuration Design v1.0; BPD Catalogue v1.5; SCv2 Configuration Guide v1.3 and CDD-01 … CDD-09"],
    ["Change in v1.2", "Developments restated on the master list D1–D9, G10–G12 (Inventory and Disposition v2.1, Development Register v1.0); earlier SC IDs mapped in the Development Register §4; case types, priorities and alerts per Configuration Guide v1.4; BPD Catalogue v1.5 and BPD drafts v0.2"],
    ["Change in v1.1", "Aligned with the updated SOW: SvC integration scope under Track 3 with the exclusion of custom integrations beyond SAP-delivered content unless agreed (2.2, 2.4, 8); application management scope for SvC (2.6); SOW phase deliverables mapped to SvC (2.7); SOW phases and 16-month timeline with an agile build in 2-week sprints, sprint reviews and business playbacks PB1–PB4 (2.8, 12); new SOW-driven risks (13.1). Scope restricted to Service Cloud V2: AMI / MDM integration (SAP MDUS, S/4HANA AMI framework, Sentryx) removed from this document; former chapter 9 deleted and chapters renumbered"],
    ["Status", "For review in the Discover / Explore phase; values marked as proposals are confirmed in the BPD workshops and the fit-to-standard sessions"],
], [1.4, 5.6], size=8.2)

# ================================================================ 1
D.h("1. Executive Summary", 1)
D.body("Under the SOW the City moves its SAP ECC landscape to SAP S/4HANA 2025 on RISE (Private Cloud) in four tracks. Customer service is part of Track 2: the CRM ICWeb "
       "customer interaction centre is replaced by SAP Service Cloud Version 2 (SvC) with the Add-On for Utilities. SvC becomes the agent desktop for customer and account "
       "management, premise and service-location information, billing and payment inquiries, move-in / move-out and the related customer interactions. S/4HANA Utilities "
       "(IS-U, FI-CA, Device Management) remains the system of record for contracts, billing, payments and devices.")
D.body("Track 3 delivers the integration: the SAP-delivered SvC for Utilities ↔ S/4HANA content is identified, configured, activated and tested end to end, and all SvC "
       "integration runs on SAP BTP Integration Suite. This document is restricted to Service Cloud V2: the AMI / MDM integration of S/4HANA (SAP MDUS, the AMI "
       "framework and the Sentryx head-end) is not part of it.")
D.table(["Design decision", "Summary"], [
    ["Standard first", "SAP-delivered SvC and Utilities add-on capability first; configuration before extension; side-by-side extension on BTP only where a gap is confirmed (clean core)"],
    ["System of record", "S/4HANA 2025 Utilities for business partner, contract account, premise, contract, device, billing and FI-CA; SvC for interactions, cases, tasks, knowledge and the agent workspace"],
    ["Integration", "SAP Integration Suite only (SOW); SAP-delivered iFlows and APIs; custom flows only for confirmed gaps"],
    ["ICWeb transition", "Existing ICWeb custom views are not migrated (SOW out of scope); each custom front-office object is rated retire / standard / configure / extend (Appendix B)"],
    ["Meter data", "SvC shows meter-reading history, consumption and device data from S/4HANA Utilities through the SAP-delivered content; no AMI / MDUS functions in SvC scope"],
    ["AI", "SAP-delivered AI only for the initial release (case summary, e-mail drafter, classification, translation); custom agents are roadmap items"],
], [1.6, 5.4], size=7.8)

# ================================================================ 2
D.h("2. Contractual Scope (Statement of Work)", 1)
D.body(f"Source: {SOW}. The SOW defines the project in four tracks; Tracks 1–3 relate to Service Cloud V2 as shown below (Track 4, AMI / MDM, is not covered by this document). Each track carries its own phase costs and labour so resources can be adjusted after each major milestone.")
D.h("2.1 Project tracks and the role of Service Cloud V2", 2)
D.table(["Track (SOW)", "Scope summary (SOW)", "Service Cloud V2 role"], [
    ["Track 1 – Brownfield migration to S/4HANA on RISE with embedded Fiori",
     "ECC landscape (Training, DEV, QA, PRD) to S/4HANA 2025 RISE; SAP Cloud ALM; full IS-U migration with CVI conversion to Business Partner and the Universal Journal; seven conversion cycles (sandbox, DEV, QAS-SIT1, SIT2/DR1, UAT/DR2, final dress rehearsal, PRD); data transition validation; custom code assessment and remediation; role remediation and new Fiori roles",
     "Prerequisite: SvC integrates with the converted S/4HANA 2025 system; BP / CVI completion gates customer replication; conversion cycles set the SvC test and cutover windows"],
    ["Track 2 – Functional transformation S/4HANA (IS-U and MM / IM)",
     "Functionality defined in the process design workshops; data, Fiori and BP-CVI assessment; IS-U: billing and invoicing, customer service with SvC and the Add-On for Utilities, device management, backflow prevention remediation, FI-CA dunning and collection; MM / IM: material ledger, flexible workflow",
     "Core of this document: SvC with the Add-On for Utilities for customer and account management, premise and service location, billing and payment inquiries, move-in / move-out and customer interactions"],
    ["Track 3 – Technical integrations and WRICEF objects",
     "Clean core and custom code rationalisation (retire, remediate, BTP roadmap, replace by standard); clean-core governance after go-live; SvC 2.0 for Utilities integration with S/4HANA: identification, configuration, activation and end-to-end testing of the SAP-delivered integration content, through SAP BTP Integration Suite; custom integrations beyond the SAP-delivered content out of scope unless agreed",
     "SvC ↔ S/4HANA integration content (chapter 8); custom flows only as agreed WRICEF items; disposition of CRM / ICWeb custom code (Appendix B)"],
], [1.6, 3.2, 2.2], size=7.0)
D.h("2.2 Service Cloud V2 scope in the SOW", 2)
D.body("In scope (Track 2, Customer Service): implementation of SAP Service Cloud v2 (SvC) and the Add-On for Utilities to support utility customer-service processes, including "
       "customer and account management, premise and service-location information, billing and payment inquiries, move-in / move-out, and related customer-service interactions.")
D.body("In scope (Track 3, Service Cloud for Utilities integration with SAP S/4HANA): identification, configuration, activation and end-to-end testing of the applicable "
       "SAP-delivered integration content between SvC for Utilities and SAP S/4HANA for customer and contract-account information, premises and points of delivery, meter "
       "readings and consumption, devices, move-in / move-out, billing and invoicing, payments and payment arrangements, security deposits, collections "
       "and dunning, financial account information, exceptions and related utility service transactions. All integration with SvC is delivered with SAP BTP Integration Suite.")
D.body("Boundary (Track 3, out of scope): custom integrations or extensions beyond the applicable SAP-delivered standard integration content, unless explicitly identified and "
       "agreed as part of the project scope. The design therefore starts every SvC integration need from the SAP-delivered content; any custom flow or extension is a WRICEF "
       "inventory item that needs explicit agreement before build (2.4, 8).")
D.h("2.3 Scope traceability – SOW item to solution", 2)
D.table(["SOW scope item", "Solution in SvC / S/4HANA", "Where in this document"], [
    ["Customer and account management", "Utilities customer (BP), contacts, contract accounts replicated from S/4HANA; account 360 with Utilities facets; BP create / change from SvC through the standard request", "5.3, 8.2"],
    ["Premise and service-location information", "Premise, connection object, point of delivery (installation) views; premise search in move processes", "5.3, 5.4, 8.2"],
    ["Billing and payment inquiries", "Bill and invoice list, bill PDF, billing-document detail, payment history, open items and balance from FI-CA; billing-inquiry case types", "5.6, 5.7, 7"],
    ["Move-in / move-out", "Utilities move-in, move-out and transfer requests created in SvC and executed in S/4HANA (standard MIMO); service order for meter work where needed", "5.4"],
    ["Related customer-service interactions", "Interactions, cases, e-mail and phone channels, tasks, notes, knowledge and service levels", "5.1, 5.2, 7"],
    ["Customer and contract-account information (integration)", "Business partner, contract account and relationships replicated S/4 → SvC; changes back through SAP-delivered APIs", "8.2"],
    ["Premises and points of delivery (integration)", "Premise / PoD replication and on-demand reads", "8.2"],
    ["Meter readings and consumption", "Meter-reading history and consumption views, meter-reading entry / request from SvC", "5.5, 8.2"],
    ["Devices", "Device and register data displayed from S/4HANA", "5.5, 8.2"],
    ["Billing and invoicing", "Billing documents and invoices displayed in SvC from S/4HANA", "5.6, 8.2"],
    ["Payments and payment arrangements", "Payment history, installment plans and promise-to-pay requested from SvC and created in FI-CA", "5.7, 8.2"],
    ["Security deposits", "Deposit display and request from SvC; deposit processing in FI-CA", "5.7, 8.2"],
    ["Collections and dunning", "Dunning history, locks and collection status in the agent workspace", "5.7"],
    ["Financial account information", "Account balance, open items and clearing history", "5.7, 8.2"],
    ["Exceptions", "BPEM / clarification cases from S/4HANA surfaced as SvC cases or work items where configured", "7, 8.3"],
    ["All SvC integration on SAP BTP Integration Suite", "SAP-delivered integration packages on Cloud Integration; Cloud Connector to S/4HANA RISE", "8.1"],
], [2.0, 3.6, 1.4], size=7.0)
D.h("2.4 Out of scope and how the design responds", 2)
D.table(["Out of scope (SOW)", "Design consequence"], [
    ["Custom integrations or extensions beyond the SAP-delivered standard integration content (unless explicitly identified and agreed)", "SAP-delivered SvC for Utilities content first; each custom flow or SvC extension (chapter 7 extensibility, 8.3 / 8.4 of the Solution Design) is logged in the WRICEF inventory with its justification and agreed through change control (SOW §4.5.1) before build"],
    ["Existing custom views in ICWeb", "Not rebuilt one-for-one; each custom front-office object is dispositioned (retire, SAP standard, configuration or extension) in Appendix B and confirmed in fit-to-standard"],
    ["SSO for non-SAP applications", "SvC single sign-on through SAP Cloud Identity Services with the City directory only; non-SAP application SSO stays with the City"],
    ["Infrastructure, OS and database management; SAP Basis owned by SAP in RISE ECS", "SvC and Integration Suite are SaaS; S/4HANA technical operations follow the RISE ECS roles and responsibilities; the project coordinates with SAP ECS"],
    ["GRC tooling (roles and authorisations administration uses manual SoD checks)", "SvC business roles and S/4HANA Fiori roles designed with a documented SoD matrix checked manually (chapter 10)"],
    ["Provisioning of software, hardware, infrastructure and licences", "SvC, Add-On for Utilities, Integration Suite, Cloud Identity Services and AI Units licences are provided by the City; Chapter 6.2 lists the enablement checklist"],
    ["AMI / MDM integration with S/4HANA (SOW Track 4): SAP MDUS, the S/4HANA AMI framework, Sentryx head-end, interval data, remote disconnect / reconnect, AMI exceptions and AMI analytics", "Not part of the Service Cloud V2 scope or this document; SvC shows meter-reading and device data only as delivered by the standard S/4HANA Utilities content"],
], [2.6, 4.4], size=7.4)
D.h("2.5 Dependencies on the other tracks", 2)
for lead, t in [
    ("Track 1:", "S/4HANA 2025 conversion of the system SvC connects to, BP / CVI conversion complete before customer replication, roles remediated; SvC test cycles follow the conversion cycles (SIT1, SIT2 / DR1, UAT / DR2, dress rehearsal, PRD)."),
    ("Track 2:", "IS-U and FI-CA process design (billing, dunning, collections, backflow) decides what agents see and request; the BPD workshops set the SvC values."),
    ("Track 3:", "Integration Suite tenant, Cloud Connector and certificates; custom-code rationalisation decides which CRM enhancements disappear."),
]:
    D.bullet(t, lead)

D.h("2.6 Application management scope for Service Cloud V2 (after go-live)", 2)
D.body("The SOW's in-scope applications and components for application management include SAP Service Cloud v2 (front office) and its replication with S/4HANA. The SvC "
       "design must therefore be supportable by the application management team from go-live.")
D.table(["SOW item (in-scope applications)", "What it means for the SvC solution"], [
    ["SAP Service Cloud v2 (front office) and its replication with S/4HANA", "SvC configuration, business roles and the SvC ↔ S/4HANA replication and synchronous services are supported objects; monitoring and runbooks are delivered with the build"],
    ["SAP BTP Integration Suite: all interfaces delivered under the Implementation SOW (SEW portal / payments, Zoom IVR, CityWorks, GIS, Clevest or successor, HRSD, JCSA, Datamatx, PromisePay, Bank of America, City Finance / MUNIS, CDFC, USPS, Confluence metrics)", "SvC-relevant: SAP-delivered SvC content, Zoom IVR / CTI (SC-I01), SEW hosted payment (SC-F01), USPS address validation (SC-I05); support is limited to Integration Suite-based integrations (PI / PO retired at go-live)"],
    ["Embedded analytics (CDS views), SAC / BDC reports", "SvC service KPIs in SAP Analytics Cloud stories (chapter 9)"],
    ["Fiori launchpad, roles and authorisations administration (manual SoD; GRC not in scope)", "SvC business roles and the S/4HANA roles used by agents are maintained with a manual SoD check (chapter 10)"],
    ["Custom code (WRICEF) maintenance for the post-go-live disposition baseline", "Agreed SvC extensions and custom flows form part of the WRICEF baseline handed to support"],
    ["Volumes: up to 400 tickets a month (sustained deviation above 10 % for 2 months triggers change management); minor enhancements up to 10 % of team capacity, each under 80 hours", "SvC configuration changes after go-live (new case types, statuses, rules, fields) are sized as minor enhancements where under 80 hours"],
], [3.0, 4.0], size=7.0)

D.h("2.7 SOW deliverables and the Service Cloud V2 contribution", 2)
D.body("The SOW lists the deliverables per phase with responsibilities (integrator / City, RACI). The SvC workstream contributes to them as follows.")
D.table(["Phase", "SOW deliverable (integrator / City RACI)", "SvC contribution"], [
    ["Preparation", "Project Charter, Project Plan, Kick-off, Workshop Schedule (R, A / S, C)", "SvC workstream plan, roles and the BPD workshop schedule (BPD-01 … BPD-08)"],
    ["Discover", "Technical and Functional Assessment (R, A / S, C)", "SvC licence and tenant readiness, S/4HANA 2025 prerequisites, ICWeb custom-object inventory"],
    ["Discover", "Functional Requirements Traceability Matrix (R, A / S, C)", "SvC requirements traced to BPDs, CDDs and SAP-delivered content"],
    ["Discover", "Interface Testing Register and cases (R, A / S, C)", "SvC ↔ S/4HANA services and the SvC-relevant interfaces with test cases"],
    ["Discover", "OCM Strategy and Communications Plan (R, A / S, C)", "Agent and supervisor change impacts of moving from ICWeb to SvC"],
    ["Design", "Integration Architecture and Design Framework (R, A / S, C)", "Chapter 8, the Application Architecture and the integration service list (Appendix A)"],
    ["Design", "Business Process Design Documents (R, A / S, C)", "BPD-01 … BPD-08 with the impacted SOPs"],
    ["Design", "WRICEF Inventory (R, A / S, C) – used for sprint planning in Deliver", "SvC extensions and any agreed custom flows (8.3 / 8.4 of the Solution Design)"],
    ["Design", "Change Impact Assessment; Training Strategy; Embedded Analytics Design (R, A / S, C)", "SvC role-based impacts; SvC training approach; SvC service KPIs"],
    ["Deliver", "Integration test plans, scripts and scenarios (R / R, A); configuration and functional unit testing (R, A / S, C)", "SvC configuration per CDD-01 … CDD-09; unit tests; E2E scenarios with S/4HANA"],
    ["Deliver", "SIT completion (R / R, A); UAT plan and scenarios support (S, C / R, A); UAT defect resolution (R, A / S, C)", "SvC scenarios in SIT1, SIT2 and UAT; SvC defect fixes"],
    ["Deliver", "Training plan, end-user training materials, cutover plan (A, R / S, C)", "SvC training by role (rewritten SOPs as material); SvC cutover steps"],
    ["Deploy", "Train the Trainer (A, R / S); end-user training support (S, C / A, R); go-live execution (R / R, A)", "SvC key-user training; SvC go-live tasks and smoke tests"],
    ["Hypercare / Run", "Stabilisation plans; support organisation; performance tuning; open issues transitioned; final acceptance", "SvC hypercare, knowledge transfer to application management (2.6)"],
], [1.0, 3.1, 2.9], size=6.8)

D.h("2.8 Phases and timeline (SOW)", 2)
D.body("The SOW plan runs 16 months. Phases are gated by the deliverables above. The Service Cloud build is agile: 2-week sprints planned from the prioritised backlog and the "
       "WRICEF inventory – foundation sprints F1–F4 in Design (M4–M5) and SOW build sprints 1–3 in Deliver (M6–M8), each split into two 2-week sprints. Every sprint ends with a "
       "sprint review where the City's BPD product owners accept stories; the foundation and each SOW sprint end with a business playback (PB1–PB4) where the BPD owners walk the "
       "increment through end-to-end scenarios and accept it. Playback 4 marks build complete and SIT1 readiness. Sequential test cycles tied to the conversion dry runs follow.")
D.table(["Phase", "Months", "SvC-relevant activities in the SOW timeline"], [
    ["Preparation", "M1", "Onboarding, project planning, workshop preparation"],
    ["Discover", "M2–M3", "Solutions workshops (all tracks); requirements gathering, fit-gap and solution analysis; interface register, data and test cases for all interfaces; technical and functional assessment"],
    ["Design", "M4–M5", "Comprehensive configuration and development specifications; integration architecture and design framework; security, data protection and system maintenance strategy; Service Cloud build starts"],
    ["Deliver", "M6–M12", "Service Cloud build (to about M6); SIT setup and SSO; sprints 1–3 (about M6–M8); bill parallel testing; SIT1 (4 weeks), SIT2 (4 weeks), UAT (5 weeks) after the QAS conversion and dry runs DR1 / DR2; collection strategy testing; business readiness and mock cutover"],
    ["Deploy", "M13", "Production conversion, freeze period, go-live"],
    ["Hypercare", "M14–M16", "Stabilisation, knowledge transfer, roll-off; continuous improvement; post-implementation review"],
], [1.0, 0.8, 5.2], size=7.0)

# ================================================================ 3
D.h("3. Target Solution Architecture", 1)
fig("fig1_landscape_svc.png", "Figure 1 – Target landscape: SAP Service Cloud V2 with the Add-On for Utilities, SAP Integration Suite and SAP S/4HANA 2025 Utilities on RISE")
C.copy_section(D, SD, "3. ", "3", only=["Component roles", "Design principles"], drop_figures=True)
n = 2
D.h(f"3.{n + 1} Release baseline – SAP S/4HANA 2025", 2)
D.body("The SOW sets SAP S/4HANA 2025 on RISE (Private Cloud) as the target. The SvC Utilities integration guides used for the design name minimum IS-UT levels (808 FPS1 with "
       "SAP Note 3502558; premise replication from 808 SP0 with Note 3484932) and the S/4HANA Service maintenance-service cookbook for S/4HANA 2023. S/4HANA 2025 is a later "
       "release: these minimums are met, but the prerequisite notes, the SAP-delivered integration package versions and any FI-CA billing restrictions for chargeable service "
       "orders must be re-validated against the 2025 release in the Discover phase. All SCv2 design documents, the Configuration Guide and the CDDs carry "
       "S/4HANA 2025 as the target release; SAP guides written for S/4HANA 2023 are cited as reference editions.")

# ================================================================ 4
D.h("4. What SCv2 for Utilities Delivers as Standard", 1)
C.copy_section(D, SD, "4. ", "4", drop_figures=True)

# ================================================================ 5
D.h("5. Business Process Solution", 1)
D.body("The customer-service processes in scope, by process area, with the SvC and S/4HANA responsibilities. The eight consolidated Business Process Designs (BPD-01 … BPD-08) "
       "of the BPD Catalogue v1.5 document each process in detail for workshop sign-off.")
rows = C.find_table(BPD, "BPD")
if rows:
    D.table(rows[0], rows[1:], C.auto_widths(rows), size=7.0)
C.copy_section(D, SD, "5. ", "5", intro=False, drop_figures=True)
fig("fig3_move_in_svc.png", "Figure 2 – Move-in from Service Cloud V2 with service order in S/4HANA")

# ================================================================ 6
D.h("6. Functional Scope by SvC Model and Licensing", 1)
D.h("6.1 Scope summary by model", 2)
C.copy_section(D, FS, "1. ", "6.1", drop_figures=True)
D.h("6.2 Licensing and enablement checklist", 2)
C.copy_section(D, FS, "3. ", "6.2", drop_figures=True)

# ================================================================ 7
D.h("7. Case Management and Extensibility", 1)
C.copy_section(D, CM, "2. ", "7", only=["SAP case capability", "NNWW case-type catalogue", "Status schemas", "Service levels"], drop_figures=True, intro=False)
C.copy_section(D, CM, "3. ", "7", only=["Extensibility layers", "Extensibility matrix"], drop_figures=True, intro=False, sub_start=5)

# ================================================================ 8
D.h("8. Integration with SAP S/4HANA (SAP BTP Integration Suite)", 1)
D.body("Per the SOW, all integration with SvC is delivered with SAP BTP Integration Suite, starting from the SAP-delivered SvC for Utilities ↔ S/4HANA integration content, which is "
       "identified, configured, activated and tested end to end. Custom integrations or extensions beyond that content are out of scope unless explicitly identified and agreed: "
       "the custom flows in 8.3 and the SvC-side extensions in 8.4 are WRICEF candidates that need that agreement before build.")
fig("fig2_scv2_s4_svc.png", "Figure 3 – Service Cloud V2 ↔ S/4HANA Utilities integration through SAP Integration Suite")
C.copy_section(D, SD, "8. ", "8", only=["Integration principles", "SCv2 ↔ S/4HANA Utilities", "SCv2 ↔ S/4HANA – NNWW", "SCv2 ↔ other", "End-to-end", "Monitoring"], drop_figures=True)

# ================================================================ 10
D.h("9. AI and Analytics", 1)
D.body("SAP-delivered AI only for the initial release. The configuration of each feature is in the SCv2 Configuration Guide v1.3, chapters 10 and 14 (AI configuration detail, "
       "proposed models and proposed agents).")
rows = C.find_table(AI, "Feature")
if rows:
    D.table(rows[0], rows[1:], C.auto_widths(rows), size=6.6)
D.body("Analytics: SAP Analytics Cloud stories for case insights, agent performance, escalations and SLA compliance, published to the supervisor role.")

# ================================================================ 11
D.h("10. Security, Identity and Compliance", 1)
D.h("10.1 Identity and authentication", 2)
C.copy_section(D, SEC, "2. ", "10.1", drop_figures=True)
D.h("10.2 Business roles", 2)
C.copy_section(D, SEC, "3. ", "10.2", drop_figures=True, only=[])

# ================================================================ 12
D.h("11. Data Migration and ICWeb Transition", 1)
D.body("SvC master data (customers, contract accounts, premises) is replicated from the converted S/4HANA system, not migrated. Migration covers open front-office objects and "
       "the history the City wants to keep; ICWeb custom views are out of scope (SOW) and are replaced by standard SvC screens and configuration.")
D.h("11.1 Migration object inventory", 2)
C.copy_section(D, DM, "2. ", "11.1", drop_figures=True)
C.copy_section(D, SD, "7. ", "11", only=["What happens to CRM"], drop_figures=True, intro=False, sub_start=2)

# ================================================================ 13
D.h("12. Delivery Approach and Deliverables", 1)
D.body("The SOW uses a hybrid approach: gated phases with named deliverables, an agile build in 2-week sprints with sprint reviews and business playbacks, and sequential test "
       "cycles aligned to the S/4HANA conversion cycles. The SvC workstream follows the same phases (2.8).")
D.table(["Agile element", "How it is used in the Service Cloud build"], [
    ["Sprints", "Ten 2-week sprints: F1–F4 (Design, M4–M5) and 1a/1b, 2a/2b, 3a/3b = SOW build sprints 1–3 (Deliver, M6–M8)"],
    ["Product owners", "One City BPD owner per BPD prioritises the backlog and accepts stories"],
    ["Sprint review", "End of every sprint: working configuration demonstrated in the SvC test tenant; stories accepted or returned to the backlog"],
    ["Business playback", "PB1 after F4 (input to the Design gate), PB2–PB4 after SOW sprints 1–3; BPD owners accept the increment in end-to-end scenarios; PB4 = build complete (G5)"],
    ["Scope control", "Within the agreed WRICEF inventory the backlog is re-prioritised at every sprint planning; new scope goes through change control"],
], [1.5, 5.5], size=7.4)
D.table(["Phase (months)", "Service Cloud V2 activities", "SvC deliverables"], [
    ["Preparation (M1)", "Licences and tenants requested (SvC, Integration Suite, Cloud Identity Services); workshop schedule", "SvC workstream plan; BPD workshop schedule"],
    ["Discover (M2–M3)", "Fit-to-standard and BPD workshops BPD-01 … BPD-08; S/4HANA 2025 prerequisite check; fit / gap on ICWeb custom objects; interface register", "This Solution Document; Functional Scope by Model; requirements traceability; interface testing register"],
    ["Design (M4–M5)", "Values for case types, statuses, service levels, roles, prompts; integration design; WRICEF inventory with agreed SvC extensions; foundation sprints F1–F4 ending with playback PB1", "Signed BPDs; CDD-01 … CDD-09; Integration Architecture; WRICEF inventory"],
    ["Deliver (M6–M12)", "Agile build – SOW sprints 1–3 as six 2-week sprints with sprint reviews and playbacks PB2–PB4, per CDD and Configuration Guide v1.3; integration content activation on Integration Suite; agreed extensions; SIT1, SIT2 and UAT with the conversion dry runs", "Configured tenant; activated iFlows; unit test reports; SIT and UAT results; training materials; cutover plan"],
    ["Deploy (M13)", "Cutover with the production conversion; go-live", "Go-live checklist; smoke tests"],
    ["Hypercare (M14–M16)", "Stabilisation; hypercare exit criteria; transition to application management", "Hypercare report; open issues handed to support"],
], [1.3, 3.5, 2.2], size=7.2)

# ================================================================ 14
D.h("13. Risks, Assumptions and Open Decisions", 1)
D.h("13.1 SOW-driven items", 2)
D.table(["#", "Item", "Impact", "Response"], [
    ["S1", "S/4HANA 2025 target vs SvC integration guides written for earlier releases", "Prerequisite notes or package versions may differ", "Re-validate notes and integration content for 2025 in Discover; raise SAP incidents early"],
    ["S2", "SvC go-live depends on the Track 1 conversion cycles", "SvC integration testing cannot start before SIT1 on converted QAS", "Plan SvC SIT inside the conversion calendar; use a sandbox copy for early integration"],
    ["S3", "ICWeb custom views out of scope", "User expectations of one-for-one screens", "Early demos of standard SvC; disposition list signed in fit-to-standard"],
    ["S5", "Licences provided by the City", "Missing AI Units or Integration Suite capacity delays build", "Enablement checklist (6.2) confirmed at project start"],
    ["S6", "Custom integrations and extensions out of scope unless agreed", "Flows in 8.3 / 8.4 of the Solution Design (for example extension fields, alerts, letter request, BPEM-to-case) may not be built", "Confirm each in the WRICEF inventory during Design; use SAP-delivered content or configuration where it covers the need; change control otherwise"],
    ["S7", "Hypercare of three months (M14–M16) in the SOW", "Less time for stabilisation than the six months assumed in earlier SvC plans", "Hypercare exit criteria and knowledge transfer to application management planned from Deliver"],
    ["S8", "Build sprints only in M6–M8 before SIT1", "SvC build window is short; late design decisions push into SIT", "Start the Service Cloud build in Design (M4) on signed BPDs; foundation configuration early"],
], [0.4, 2.2, 2.0, 2.4], size=7.2)
D.h("13.2 Design risks and open decisions", 2)
C.copy_section(D, SD, "11. ", "13.2", drop_figures=True)

# ================================================================ appendices
D.h("Appendix A – SAP SvC Utilities Integration Service List", 1)
C.copy_section(D, SD, "Appendix A", "A", drop_figures=True)
D.h("Appendix B – Front-Office Custom Objects: Disposition", 1)
C.copy_section(D, SD, "Appendix C", "B", drop_figures=True)

D.save(OUT)

# ---------------------------------------------------------------- scope restricted to Service Cloud V2: strip AMI / MDUS content copied from source documents
DROP_ROWS = ["Mueller Sentryx", "isu_c4c_v2_ami", "AMI meter status (ping)", "Sentryx event → S/4 AMI event", "Sentryx valve close (standard AMI)",
             "Sentryx continuous-flow event", "AMI-BR3:"]
SUBS = [
    (", AMI framework, service orders", ", service orders"),
    (", AMI ping and remote reconnect, disconnection documents (view)", ", disconnection documents (view)"),
    ("; AMI readings cannot be created or edited;", ";"),
    ("with automatic field and AMI actions", "with automatic field actions"),
    ("EP-06 Metering, AMI and field service orders", "EP-06 Metering and field service orders"),
    ("(instalment plan deactivated, AMI leak alert, bankruptcy,", "(instalment plan deactivated, bankruptcy,"),
    ("device and AMI quick view", "device quick view"),
    ("downloadable; hourly AMI usage from Sentryx as read-only mashup", "downloadable"),
    ("High-bill case type using consumption, AMI usage and follow-up letter", "High-bill case type using consumption and follow-up letter"),
    ("SC-X01, SC-X02", "SC-X01"),
    ("Phone, e-mail, AMI alert", "Phone, e-mail"),
    ("Metering & AMI", "Metering"),
    ("Consumption, AMI ping / on-demand read, Sentryx usage mashup", "Consumption, meter-reading history"),
    ("Dunning, disconnection documents, locks, AMI remote reconnect", "Dunning, disconnection documents, locks"),
    ("Meter and AMI issue", "Meter issue"),
    (", register mismatch, AMI communication", ", register mismatch"),
    ("Phone, AMI alert (S/4 event)", "Phone, S/4 event"),
    ("Device, meter reads, AMI ping, BPEM, service order", "Device, meter reads, BPEM, service order"),
    ("device, AMI ping and reconnect, disconnection documents", "device, disconnection documents"),
    ("→ AMI connection-status change to Sentryx (valve open / close + start read) or field order to Clevest →", "→ field order to Clevest where needed →"),
    ("High bill with AMI data", "High bill"),
    ("Customer Hub consumption + Sentryx hourly usage mashup → optional on-demand read (S/4 AMI service) →", "Customer Hub consumption and meter-reading history →"),
    ("third-party disconnection document → Sentryx valve → status to HRSD", "third-party disconnection document → status to HRSD"),
    ("Meter reading reasons limited to 02, 09, 10; AMI reads not editable in SCv2", "Meter reading reasons limited to 02, 09, 10"),
    ("SC-E05; AMI read corrections in S/4", "SC-E05; read corrections in S/4"),
    ("5.5 Metering, Usage and AMI", "5.5 Metering and Usage"),
    ("(IVR, SEW, Sentryx)", "(IVR, SEW)"),
    ("(move determination, AMI disconnect / reconnect, dunning,", "(move determination, dunning,"),
    ("Zoom IVR, the SEW portal and payments, and Sentryx are interfaces named in the SOW. The SCv2-side parts (CTI widget SC-I01, Sentryx usage view SC-X02, SEW hosted payment page SC-F01)",
     "Zoom IVR and the SEW portal and payments are interfaces named in the SOW. The SCv2-side parts (CTI widget SC-I01, SEW hosted payment page SC-F01)"),
    ("alerts for Sentryx, SEW and partner certificates", "alerts for SEW and partner certificates"),
    ("before AMI and partner flows", "before partner flows"),
    (", 133,500 AMI meters,", ","),
    ("BPEM escalation, leak alert, plan deactivation", "BPEM escalation, plan deactivation"),
    ("High bill, leak suspected, continuous flow, estimated read dispute", "High bill, leak suspected, estimated read dispute"),
]


def _fix_para(p):
    for old, new in SUBS:
        if old not in p.text:
            continue
        hit = next((r for r in p.runs if old in r.text), None)
        if hit is not None:
            hit.text = hit.text.replace(old, new)
        else:                                   # phrase spans runs: merge into the first run
            full = p.text.replace(old, new)
            for r in p.runs[1:]:
                r.text = ""
            p.runs[0].text = full


def strip_ami(path):
    import docx as _docx
    doc = _docx.Document(path)
    for p in doc.paragraphs:
        _fix_para(p)
    dropped = 0
    for t in doc.tables:
        for row in list(t.rows):
            txt = " ".join(c.text for c in row.cells)
            if any(k in txt for k in DROP_ROWS):
                row._tr.getparent().remove(row._tr); dropped += 1
                continue
            cells = list(dict.fromkeys(row.cells))
            for c in cells:
                for p in c.paragraphs:
                    _fix_para(p)
            if any("hourly" in c.text.lower() for c in cells):
                pass
            # consumption row: development column only referenced the removed AMI mashup
            if any(c.text.startswith("Billed consumption 12 cycles") for c in cells):
                for c in cells:
                    if c.text.strip() == "SC-X02":
                        c.paragraphs[0].runs[0].text = "—"
                        for r in c.paragraphs[0].runs[1:]:
                            r.text = ""
            # premise service count after the three AMI services were removed
            if any(c.text.startswith("Meter reads (get, estimate, validate, create)") for c in cells):
                for c in cells:
                    if c.text.strip() == "14":
                        c.paragraphs[0].runs[0].text = "11"
    for p in doc.paragraphs:
        _realign_para(p)
    for t in doc.tables:
        for row in t.rows:
            for c in dict.fromkeys(row.cells):
                for p in c.paragraphs:
                    _realign_para(p)
    doc.save(path)
    return dropped


def _realign_para(p):
    if "SC-" not in p.text:
        return
    new = AL.realign(p.text)
    if new != p.text and p.runs:
        p.runs[0].text = new
        for r in p.runs[1:]:
            r.text = ""


print('AMI rows removed:', strip_ami(OUT))
if __name__ == "__main__":
    import nnww_client_alias as CA
    print(OUT, "client name left:", CA.alias_docx(OUT))
