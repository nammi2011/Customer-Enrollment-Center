# -*- coding: utf-8 -*-
"""Bill of Materials analysis: what each BOM line is, how it is measured, what it means for the Service Cloud V2
project, what to confirm with SAP - and whether a separate CPI licence is needed.

v1.1: re-based on the latest BOM (material list, term 31 March 2026 - 31 March 2027).

Usage: python build_uc_bom_analysis.py
"""
import os, sys, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_client_alias as CA

ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Utility_Client_SAP_Bill_of_Materials_Analysis_v1.1.docx")
OLD = OUT.replace("v1.1", "v1.0")
DATE = datetime.date.today().strftime("%d %B %Y")
TERM = "31 March 2026 – 31 March 2027"

# group, material ID, BOM line, qty, what it is, metric, SCv2 relevance, confirm
BOM = [
    # ------------------------------------------------------------------ ERP
    ("ERP", "8019686", "SAP S/4HANA Cloud Private Edition", "136",
     "SAP S/4HANA Cloud, private edition under RISE with SAP (SAP Cloud ERP Private): S/4HANA hosted and operated by SAP, with infrastructure, technical operations and tools in one subscription.",
     "Full Use Equivalents (FUE): users are weighted by type (advanced, core, self-service) and converted into FUE. The extract shows the quantity only – 136 matches the FUE count of the previous BOM.",
     "System of record for customers, contract accounts, premises, billing and FI-CA. The Service Cloud V2 add-on reads and updates it through SAP-delivered integration. Back-office users who work in S/4HANA by link from Service Cloud consume FUE, not Service Cloud users.",
     "That the 136 is FUE and which user types it covers."),
    ("ERP", "8018116", "SAP S/4HANA Cloud Pr. Ed., utilities", "130",
     "The SAP S/4HANA Utilities industry solution (device management, billing, invoicing, FI-CA, customer service) in the private edition.",
     "Blocks of 1,000 Points of Delivery (130 = 130,000 PoD, as on the previous BOM). A PoD is created with each utility installation, so water, sewer and solid-waste installations can each count.",
     "Provides the utilities objects Service Cloud V2 works with (premises, installations, contracts, move-in / move-out services).",
     "That 130,000 PoD covers all installations across water, sewer and solid waste, with growth headroom."),
    ("ERP", "8008741", "SAP S/4HANA Cloud for MDG, private edition", "4",
     "SAP Master Data Governance on S/4HANA private edition: governed create / change requests, workflow and data quality for master data.",
     "Quantity 4 – unit not shown on the extract (MDG is usually licensed per master-data domain or by records).",
     "Indirect. If business partner governance is switched on, Service Cloud-originated customer changes may need to route through MDG rules – decide before the Design phase so D1 and the account-replication flows are not designed twice.",
     "Which domains the 4 cover (business partner / customer?) and whether BP governance applies to contact-centre changes."),
    ("ERP", "8019581", "SAP Taulia Solution for Cloud ERP Private", "15",
     "Taulia working-capital management (supplier early payment, payables finance) for S/4HANA private edition.",
     "Quantity 15 – unit not shown on the extract.",
     "None – accounts payable / treasury scope.",
     "Owner on the finance side."),
    ("ERP", "8019710", "SAP Business Network Supplier Portal for SAP Cloud Private", "1",
     "Supplier portal on SAP Business Network for purchase orders, confirmations and invoices.",
     "1 subscription.",
     "None – procurement scope.",
     "Owner on the procurement side."),
    # ------------------------------------------------------------ ERP infra
    ("ERP infra", "8008688", "S/4 Cloud, additional non-production tier, private edition (M)", "1",
     "An extra non-production S/4HANA system (size M) beyond the standard development / quality / production landscape.",
     "1 tenant; non-production use only.",
     "Useful as a training, pre-production or data-migration rehearsal system for the S/4HANA side of Service Cloud testing.",
     "Planned use (training, cutover rehearsal, sandbox) and when it is provisioned."),
    ("ERP infra", "8008675", "SAP S/4HANA Cloud, disaster recovery, private edition", "1",
     "Disaster recovery for the S/4HANA production system (secondary site, replication, failover).",
     "Percentage of the net recurring fee (confirm on the order form).",
     "S/4HANA availability affects agents directly because Service Cloud reads live from it.",
     "Recovery time and recovery point objectives; whether Integration Suite and Service Cloud continuity are covered elsewhere."),
    ("ERP infra", "8008794", "SAP Additional File Storage, private cloud edition", "12",
     "Extra file-system storage in the private cloud (interfaces, print files, archives).",
     "Blocks of 128 GB (12 = about 1.5 TB, as on the previous BOM).",
     "Indirect – print and interface files such as letter (D3) output.",
     "Use and retention."),
    ("ERP infra", "8011726", "SAP Cloud, memory extension for production tiers, private edition", "3",
     "Additional HANA memory for the production system above the base size.",
     "Blocks of 256 GB (3 = +768 GB).",
     "No direct Service Cloud impact; sized for S/4HANA data volumes.",
     "Sizing basis (data volume after conversion)."),
    ("ERP infra", "8011727", "SAP Cloud, memory extension for non-production, private edition", "3",
     "Additional memory for non-production systems.",
     "Blocks of 256 GB (3 = +768 GB); not eligible for disaster recovery.",
     "Needed so test systems can hold full-volume data for mocks and performance tests.",
     "Which non-production systems receive it."),
    ("ERP infra", "8018041", "SAP Application Server Linux, Cloud Private Edition, non-production", "1",
     "An additional application server for a non-production S/4HANA system (new on this BOM).",
     "1 server.",
     "Helps performance and parallel test cycles (Service Cloud integration testing alongside other projects).",
     "Which non-production system it is added to."),
    ("ERP infra", "8018022", "SAP Application Server Linux, Cloud Private Edition, additional production", "1",
     "An additional application server for the production S/4HANA system (new on this BOM).",
     "1 server.",
     "More dialog and background capacity for agent-driven reads and updates during peaks (for example billing cycles and dunning runs).",
     "Sizing basis; whether it is tied to expected Service Cloud call volume."),
    # ------------------------------------------------------------------- CX
    ("CX", "8019742", "SAP Service Cloud Version 2", "50",
     "The agent desktop: accounts, cases, service levels, routing, phone and e-mail channels, knowledge, timeline, analytics.",
     "Named users.",
     "Every person who works in Service Cloud needs a user: agents, supervisors, and back-office staff who work cases there.",
     "50 against the real head count of agents + supervisors + back-office case workers (to collect in the information request)."),
    ("CX", "8019832", "SAP Service Cloud", "50",
     "A second Service Cloud line of 50, new on this BOM. It may be the base Sales and Service Cloud entitlement that Version 2 and the utilities add-on attach to, or a Version 1 (C4C) subscription.",
     "Named users (assumed).",
     "If it is a Version 1 subscription it is not needed – the scope is Service Cloud V2 only. If it is the base entitlement it is needed alongside line 8019742.",
     "What 8019832 is and why it is separate from 8019742; remove it if it duplicates Version 2."),
    ("CX", "8014331", "SAP Service Cloud V2, utilities add-on", "50",
     "The SAP add-on that brings S/4HANA Utilities into Service Cloud V2: utilities account view, premises, contract accounts, guided move-in / move-out, billing and payment views.",
     "Named users, one per Service Cloud user who needs utilities functions.",
     "Core of the design – most of the 55 SOPs are covered by this add-on as standard.",
     "Same head count as the base Service Cloud users."),
    ("CX", "8018799", "SAP Enterprise Service Management", "6",
     "SAP's employee-service solution (HR, IT and facilities service desks) built on the Sales and Service Cloud V2 platform (new on this BOM).",
     "Quantity 6 – unit not shown on the extract.",
     "Same platform as Service Cloud V2. If it is provisioned in the same tenant, roles, routing and data access must keep employee cases separate from customer cases.",
     "Intended use; same or separate tenant from customer service."),
    # -------------------------------------------------------------- Success
    ("Success", "8017614", "SAP Preferred Success SalesService – Cloud (90.79 %)", "1",
     "SAP Preferred Success for Sales and Service Cloud: success plan with launch and success checks, adoption plans, quality reviews, enhanced cloud SLAs and expert guidance.",
     "Priced as a percentage of the net recurring fee; this line carries 90.79 % of the Preferred Success fee.",
     "Use it for SAP launch checks before go-live and for adoption reviews in hypercare.",
     "The scope document for this edition, and how to book the launch check."),
    ("Success", "8017615", "SAP LH Preferred Success SalesService – Cloud (8.29 %)", "1",
     "A second Preferred Success line carrying 8.29 % of the fee (new on this BOM); the 'LH' variant is a different delivery or billing variant of the same service.",
     "Percentage of the net recurring fee.",
     "Same service as above.",
     "What the LH line covers and why the fee is split across two lines."),
    # ------------------------------------------------------------- Adoption
    ("Adoption", "8019548", "WalkMe Premium for SAP CX solutions", "100",
     "Digital adoption for SAP CX (Service Cloud V2): guided workflows inside the agent desktop, automation of repetitive steps, click-level adoption analytics.",
     "Active users.",
     "Use for agent onboarding, process guidance and adoption measurement; fits the training plan and hypercare.",
     "Why 100 CX users against 50 Service Cloud users – confirm who else is meant to use it."),
    ("Adoption", "8019676", "WalkMe Premium for SAP S/4HANA Private", "100",
     "In-app guidance, walkthroughs, task automation and usage analytics on top of S/4HANA screens.",
     "Active users.",
     "Outside the Service Cloud scope; relevant to back-office training.",
     "Owner on the S/4HANA side."),
    # ------------------------------------------------------------------ BTP
    ("BTP", "8016044", "SAP BTP Enterprise Agreement", "1",
     "SAP's consumption-based commercial model for SAP BTP: a prepaid cloud-credit balance per credit period from which BTP services (including SAP Integration Suite) are drawn. Unused credits expire at the end of the period; overage is billed at list price.",
     "1 agreement; the value is the committed cloud-credit amount (not shown on the extract). Note the end date 30 March 2027, one day earlier than the other lines.",
     "This is now the funding source for SAP Integration Suite (Cloud Integration, the former CPI). The previous BOM had 3 named Integration Suite tenants and 510,000 messages per month; this BOM has no named Integration Suite line, so tenants and messages are paid from these credits.",
     "Credit value per year; that Integration Suite (and Event Mesh) are in the service catalogue; credit estimate for 3 tenants plus message volume; who monitors consumption."),
    ("BTP", "8019291", "SAP Build base user", "408 + 50",
     "SAP Build user for people who open apps built on SAP Build, work in the launchpad (Work Zone) and approve tasks. Two lines on the BOM: 408 and 50.",
     "Active users.",
     "Covers approvers for D9 (credit / refund approval) if built, and launchpad users. Replaces the separate Build Work Zone lines (100 connections, 300 users) of the previous BOM.",
     "What the second line of 50 is for (it sits with the CX and utilities lines); who the users are."),
    ("BTP", "8019301", "SAP Build premium user", "136",
     "Superset of the base user: also monitors processes and runs attended automation bots.",
     "Active users.",
     "Process owners who monitor the D9 workflow, if built.",
     "Who the 136 are."),
    ("BTP", "8019311", "SAP Build developer", "10 + 1",
     "SAP Build user who designs apps, processes and automations. Two lines on the BOM: 10 and 1.",
     "Users.",
     "1 developer seat is enough to build D9 (and any small side-by-side extension). Replaces the Build Process Automation lines of the previous BOM.",
     "Whether the 1 developer seat is the one meant for the Service Cloud project."),
    ("BTP", "8019321", "SAP Build runtime", "6,500 + 150",
     "Runtime capacity for apps, processes and automations built with SAP Build. Two lines on the BOM: 6,500 and 150.",
     "Capacity units (assumed – unit not shown on the extract).",
     "D9 workflow instances would consume a small amount of runtime.",
     "Unit and what each line is sized for."),
    ("BTP", "8012231", "SAP HANA Cloud", "2020",
     "Managed SAP HANA database on SAP BTP (for data products, side-by-side applications and analytics).",
     "Capacity units (assumed – unit not shown on the extract).",
     "None planned for Service Cloud V2.",
     "Intended use and owner."),
    # ------------------------------------------------------------ Analytics
    ("Analytics", "8006118", "SAP Analytics Cloud, Plan Standard, dedicated (CF)", "20",
     "SAP Analytics Cloud planning users (standard), dedicated tenant on Cloud Foundry.",
     "Users.",
     "Optional: contact-centre reporting across Service Cloud V2 and S/4HANA (cases with billing and payment data). Service Cloud V2 standard analytics remain the default.",
     "Whether any SAC users are meant for customer-service reporting."),
    ("Analytics", "8006119", "SAP Analytics Cloud, Plan Professional, dedicated (CF)", "5",
     "SAP Analytics Cloud planning users (professional – adds advanced planning and predictive features).",
     "Users.",
     "None planned for Service Cloud V2.",
     "Owner."),
    # ------------------------------------------------------------- Process
    ("Process", "8019690", "SAP Signavio Process Modeler", "10",
     "Process modelling (BPMN) in SAP Signavio.",
     "Users.",
     "Can hold the to-be customer-service process models from the workshops so they sit with the other S/4HANA process models.",
     "Whether the Service Cloud process models should be kept in Signavio."),
    ("Process", "8011439", "SAP Signavio Process Governance", "5",
     "Approval and publication workflows for process models.",
     "Users.",
     "Optional: governed sign-off of the customer-service process designs.",
     "Owner."),
    ("Process", "8011440", "SAP Signavio Process Collaboration Hub", "5",
     "Read-only publication of process models to the business.",
     "Users (5 on this BOM).",
     "Optional: share the agreed customer-service processes with supervisors.",
     "Owner."),
    ("Process", "8011441", "SAP Signavio Process Governance Collaboration", "5",
     "Collaboration add-on for process governance (name truncated on the extract).",
     "Users.",
     "As above.",
     "Full name and scope."),
    ("Process", "8019532", "LeanIX Application Portfolio Management", "300",
     "SAP LeanIX: inventory of applications, owners, lifecycle and costs.",
     "Quantity 300 – unit not shown on the extract.",
     "Record Service Cloud V2, the integrations (Cityworks, Zoom, USPS) and the retirement of ICWeb.",
     "Owner; whether the project must update it."),
    ("Process", "8019571", "LeanIX Architecture and Roadmap Planning", "300",
     "SAP LeanIX roadmap and target-architecture planning.",
     "Quantity 300 – unit not shown on the extract.",
     "Holds the ICWeb-to-Service Cloud V2 transition roadmap if the enterprise architects use it.",
     "Owner."),
    # ------------------------------------------------------------------- AI
    ("AI", "8019164", "AI Units", "50",
     "SAP's prepaid currency for premium AI (Joule premium, AI agents, document grounding) across SAP cloud products. Base AI features do not consume AI Units.",
     "Bought annually in blocks of 100; pooled across the company; unused units expire after 12 months. If 50 is the number of blocks, the pool is 5,000 AI Units per year – down from 7,500 (75 blocks) on the previous BOM.",
     "Service Cloud V2 premium AI (for example case summaries, suggested replies, Joule) draws from this pool when switched on. A smaller pool makes it more important to agree which premium features go live.",
     "Whether 50 is blocks of 100 (5,000 units) or units; which Service Cloud V2 AI features are premium; expected consumption per agent per month."),
]

GROUPS = [("ERP", "2.1 ERP"), ("ERP infra", "2.2 Private cloud infrastructure options"), ("CX", "2.3 CX front office"),
          ("Success", "2.4 Success plan"), ("Adoption", "2.5 Digital adoption"), ("BTP", "2.6 SAP BTP"),
          ("Analytics", "2.7 Analytics"), ("Process", "2.8 Process and architecture management"), ("AI", "2.9 AI")]

CHANGES = [
    ("Integration Suite tenants (3) and messages (51 × 10,000)", "Removed as named lines", "Integration Suite is now paid from the SAP BTP Enterprise Agreement cloud credits – confirm the credit value covers it."),
    ("—", "SAP BTP Enterprise Agreement (1) added", "Consumption model for all BTP services; end date 30 March 2027."),
    ("Build Work Zone (100 connections, 300 users) and Build Process Automation (10 users)", "Replaced by SAP Build users", "Base 408 + 50, premium 136, developer 10 + 1, runtime 6,500 + 150. D9 still fits."),
    ("SAP AI Units (75 × 100 = 7,500)", "AI Units 50", "Probably 5,000 units if blocks of 100 – confirm."),
    ("—", "SAP Service Cloud (50) added next to Service Cloud Version 2 (50)", "Confirm it is not a Version 1 duplicate."),
    ("—", "SAP Enterprise Service Management (6) added", "Employee service on the same V2 platform – confirm tenant."),
    ("Preferred Success (1 line)", "Two lines (90.79 % and 8.29 %)", "Confirm what the LH line covers."),
    ("—", "Additional production and non-production application servers", "More S/4HANA capacity for peaks and testing."),
    ("—", "Analytics Cloud (25), MDG (4), Signavio (4 lines), LeanIX (2 lines), HANA Cloud, Taulia, Business Network Supplier Portal", "Enterprise-wide items; only MDG, SAC, Signavio and LeanIX touch the Service Cloud project."),
    ("Unchanged", "S/4HANA private edition 136, utilities 130, Service Cloud V2 50, utilities add-on 50, WalkMe CX 100 and S/4HANA 100, non-production tier, memory, storage, disaster recovery", "—"),
]

NOT_ON_BOM = [
    ("Separate SAP Cloud Integration (CPI)", "Not needed as a separate licence – Cloud Integration is a capability of SAP Integration Suite, which is drawn from the BTP Enterprise Agreement credits."),
    ("Named SAP Integration Suite subscription", "Not on this BOM (it was on the previous one). Either confirm the BTP Enterprise Agreement credits cover 3 tenants and the message volume, or add Integration Suite back as a subscription."),
    ("SAP Integration Suite, advanced event mesh", "Not needed for D4: the Event Mesh capability inside Integration Suite is enough for the planned volume (confirm entitlement)."),
    ("SAP Data Quality Management (address cleansing)", "Not on the BOM – G10 option A (USPS data in S/4HANA) is the default."),
    ("SAP Cloud Identity Services", "Normally provided with SAP cloud solutions for single sign-on – confirm the tenant is provisioned."),
    ("SAP Cloud Connector", "Free download; needed only for on-premise systems (for example Cityworks if hosted by the City)."),
    ("Edge Integration Cell", "Not needed unless the City wants integration runtime in its own data centre."),
    ("Zoom Contact Center connector", "Zoom licence, not SAP – confirm with Zoom (decides D8)."),
]

CONFIRM = [
    "BTP Enterprise Agreement: the cloud-credit value, and that it is sized for Integration Suite (3 tenants, message volume, Event Mesh) – the integration for Service Cloud V2 depends on it.",
    "Line 8019832 'SAP Service Cloud' (50): what it is and whether it duplicates Service Cloud Version 2.",
    "Number of Service Cloud V2 users needed (agents, supervisors, back-office case workers) against the 50 licensed.",
    "SAP Enterprise Service Management (6): same or separate tenant from customer service.",
    "AI Units: whether 50 means 5,000 units, and which Service Cloud V2 AI features are premium.",
    "SAP Build: what the second lines (50 base, 1 developer, 150 runtime) are for; units for runtime and HANA Cloud.",
    "MDG: whether business partner governance applies to contact-centre customer changes.",
    "Preferred Success: what the LH line (8.29 %) covers.",
    "Who uses WalkMe for CX (100 users against 50 Service Cloud users).",
    "Disaster recovery targets (recovery time / point) for S/4HANA.",
    "End date of the BTP Enterprise Agreement (30 March 2027) against the other lines (31 March 2027).",
]

SOURCES = [
    "SAP – FAQ: consumption-based commercial model, CPEA and cloud credits (sap.com/documents/2021/02/668ae6f5-cd7d-0010-87a3-c30de2ffd8ff.html)",
    "SAP – SAP Integration Suite pricing (buying options: pay-as-you-go, BTP Enterprise Agreement, CPEA, subscription)",
    "SAP Developers – Get started with SAP BTP enterprise accounts (monthly consumption statement)",
    "SAP – SAP Build pricing (base user, premium user); SAP Build Process Automation and Work Zone pricing",
    "SAP Discovery Center – SAP Integration Suite service plans; SAP Community – Integration Suite message metrics; SAP Note 2942344",
    "SAP Learning – Integrating SAP Sales and Service Cloud V2 with SAP S/4HANA; Service Cloud V2 Add-On for Utilities integration (Cloud Integration packages)",
    "SAP – AI Units product page and SAP Business AI pricing",
    "SAP – SAP Preferred Success; WalkMe Premium for SAP CX solutions and for S/4HANA",
    "SAP – RISE with SAP S/4HANA Cloud, private edition service description guides (non-production tier, memory extension, application servers, disaster recovery)",
    "SAP – SAP Enterprise Service Management, SAP Master Data Governance, SAP Signavio, SAP LeanIX, SAP Analytics Cloud product pages",
]

D = BrandedDoc("Utility Client  |  SAP Bill of Materials Analysis", f"v1.1  |  {DATE}")
D.title("SAP Bill of Materials – Feature Analysis", "What each line is, how it is measured and what it means for the Service Cloud V2 project",
        f"Utility Client – S/4HANA Migration Project · Internal: based on the latest SAP Bill of Materials (term {TERM})")
D.h("1. Summary", 1)
D.body("The latest Bill of Materials has 38 lines in five areas: the S/4HANA private cloud ERP with the utilities solution, MDG and infrastructure options; "
       "the CX front office (Service Cloud V2 with the utilities add-on, a second Service Cloud line, Enterprise Service Management, Preferred Success and WalkMe); "
       "SAP BTP (a BTP Enterprise Agreement, SAP Build users and runtime, HANA Cloud); analytics, process and architecture tools (Analytics Cloud, Signavio, LeanIX); and AI Units. "
       f"All lines run from {TERM}.")
D.body("No separate CPI licence – but Integration Suite now has to be paid from the BTP Enterprise Agreement credits.", bold_lead="Do we need a separate CPI?")
D.bullet("CPI is the former name of the Cloud Integration capability of SAP Integration Suite. It is never licensed on its own. The SAP-delivered Service Cloud V2 ↔ S/4HANA Utilities "
         "packages and any custom flows (D4, D5, D7, D8) run on Integration Suite.", "No separate licence. ")
D.bullet("The previous BOM had 3 named Integration Suite tenants and 510,000 messages per month. This BOM has no named Integration Suite line; it has an SAP BTP Enterprise Agreement instead. "
         "Under that model Integration Suite tenants and messages are drawn from a prepaid cloud-credit balance; unused credits expire and overage is billed at list price.", "What changed. ")
D.bullet("Confirm the credit value of the BTP Enterprise Agreement and that it is sized for 3 Integration Suite tenants plus the message volume. If it is not, add Integration Suite back "
         "as a subscription. Without it, the Service Cloud V2 ↔ S/4HANA integration has no runtime.", "Action – highest priority. ")
D.bullet("SAP-delivered SAP-to-SAP flows used unmodified are not counted as messages; edited flows, extension calls and custom flows are. Keeping the utilities packages unmodified protects the credit balance.", "Message budget. ")
D.bullet("Line 8019832 'SAP Service Cloud' (50) sits next to Service Cloud Version 2 (50). If it is a Version 1 subscription it is not needed; if it is the base entitlement it is.", "Possible duplicate. ")
D.table(["Area", "Lines", "Key quantities"], [
    ["ERP (private cloud)", "S/4HANA private edition, utilities, MDG, Taulia, Supplier Portal, non-production tier, memory, storage, application servers, disaster recovery", "136 FUE; 130,000 points of delivery"],
    ["CX front office", "Service Cloud Version 2, SAP Service Cloud, utilities add-on, Enterprise Service Management, Preferred Success (2 lines), WalkMe for CX", "50 + 50 + 50 users; ESM 6; WalkMe CX 100"],
    ["SAP BTP", "BTP Enterprise Agreement, SAP Build base / premium / developer / runtime, HANA Cloud", "1 agreement; Build 458 / 136 / 11 users; runtime 6,650"],
    ["Analytics, process, architecture", "Analytics Cloud (2 lines), Signavio (4 lines), LeanIX (2 lines)", "SAC 25; Signavio 25; LeanIX 300 + 300"],
    ["AI", "AI Units", "50 (5,000 units if blocks of 100)"],
    ["Adoption (ERP)", "WalkMe for S/4HANA", "100 active users"]], [1.4, 3.6, 2.0], size=8)

D.h("Changes from the previous Bill of Materials", 2)
D.table(["Previous BOM", "Latest BOM", "Impact"], [list(x) for x in CHANGES], [2.2, 2.4, 2.4], size=7.6)

D.h("Development IDs used in this document", 2)
D.body("The remaining developments after standard-feature replacement (SOP and CRM Inventory Fit-Gap v1.1; designs in the Gap Designs FDD-TDD pack):")
D.table(["ID", "Development", "Needed?", "Runs on"], [
    ["D1", "Move-in / move-out defaults and order-type rules", "Required", "S/4HANA (BRFplus)"],
    ["D2", "Mass, portal and hydrant move programs", "Required", "S/4HANA"],
    ["D3", "Customer letters and forms", "Required", "S/4HANA (Adobe forms)"],
    ["D4", "S/4HANA events to the Service Cloud timeline and cases", "Required", "Integration Suite (Cloud Integration, Event Mesh)"],
    ["D5", "Cityworks work-order number and closure on the case", "Required", "Integration Suite (Cloud Integration)"],
    ["D6", "PromisePay plan fields on the contract account", "Optional", "Integration Suite (extension exit)"],
    ["D7", "One-click letter request from the case", "Optional", "Integration Suite (Cloud Integration)"],
    ["D8", "Zoom contact-centre adapter (screen-pop, call logging, recording link)", "Only if Zoom has no delivered adapter", "Integration Suite + Zoom widget"],
    ["D9", "Credit / refund approval workflow", "Optional", "SAP Build (process automation)"],
    ["G10", "USPS address validation", "Required (option A)", "S/4HANA regional structure"],
    ["G11", "Embedded card-payment page", "Optional", "Payment gateway (URL mashup)"]], [0.5, 3.4, 1.4, 1.7], size=7.6)
D.body("Integration Suite in this table is funded from the SAP BTP Enterprise Agreement on the latest BOM.")

D.h("2. Line-by-line analysis", 1)
for grp, title in GROUPS:
    D.h(title, 2)
    for b in [x for x in BOM if x[0] == grp]:
        D.h(f"{b[2]} – quantity {b[3]} (material {b[1]})", 3)
        D.table(["Aspect", "Detail"], [["What it is", b[4]], ["How it is measured", b[5]], ["Service Cloud V2 project", b[6]], ["Confirm with SAP / City", b[7]]],
                [1.6, 5.4], size=7.8)

D.h("3. Integration: CPI, Integration Suite and the Service Cloud V2 design", 1)
D.table(["Integration in the design", "Runs on", "Draws on BTP credits / messages?"], [
    ["SAP-delivered packages: master data, premise, contract account (configure only)", "Integration Suite – Cloud Integration", "Tenant cost only; messages not counted while unmodified"],
    ["SAP-delivered packages with City changes or extension exits", "Integration Suite – Cloud Integration", "Yes"],
    ["D4 S/4HANA events to timeline / cases", "Cloud Integration + Event Mesh capability", "Yes – main volume driver (dunning bursts)"],
    ["D5 Cityworks work-order updates", "Cloud Integration", "Yes – low volume"],
    ["D7 one-click letter (optional)", "Cloud Integration", "Yes – low volume"],
    ["D8 Zoom transcript / recording link (only if needed)", "Cloud Integration", "Yes – about one per call"],
    ["D9 credit / refund approval (optional)", "SAP Build (process automation)", "No – SAP Build users and runtime"]], [3.4, 2.1, 1.5], size=7.8)
D.body("Recommended tenant layout: development, test (QA) and production, all paid from the BTP Enterprise Agreement credits. Ask SAP for a credit estimate based on the "
       "per-interface message estimate from the Design phase. If SAP PI/PO is in use today, keep it only for existing interfaces and plan their move separately; "
       "the Service Cloud V2 content is not supported on PI/PO.")

D.h("4. Not on the Bill of Materials", 1)
D.table(["Item", "Position"], [list(x) for x in NOT_ON_BOM], [2.6, 4.4], size=8)
D.h("5. Points to confirm", 1)
for x in CONFIRM:
    D.bullet(x)
D.h("6. Sources", 1)
D.body("Public SAP material consulted in December 2026; quantities and material IDs are from the latest Bill of Materials extract, which does not show units – "
       "units marked 'assumed' must be checked against the order form. Licence terms change – the order form and current SAP service descriptions are authoritative.")
for x in SOURCES:
    D.bullet(x)
D.save(OUT); CA.alias_docx(OUT)

xlsx(OUT.replace(".docx", ".xlsx"), [
    ("BOM analysis", ["Area", "Material ID", "BOM line", "Qty", "What it is", "Metric", "Service Cloud V2 project", "Confirm"], [list(b) for b in BOM]),
    ("Changes", ["Previous BOM", "Latest BOM", "Impact"], [list(x) for x in CHANGES]),
    ("Not on BOM", ["Item", "Position"], [list(x) for x in NOT_ON_BOM]),
    ("To confirm", ["Point"], [[x] for x in CONFIRM]),
])
for p in (OLD, OLD.replace(".docx", ".xlsx")):  # superseded by v1.1
    if os.path.exists(p):
        os.remove(p)
print(OUT)
