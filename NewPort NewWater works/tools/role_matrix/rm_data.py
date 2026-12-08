# Data for the SC V2 business role matrix migrated from 'C4C Roles For Businesses 5.22.2018_v2.xlsx'
import openpyxl, warnings
warnings.filterwarnings("ignore")
SRC = r"C:\Users\jnamm\OneDrive\Documents\NewPort NewWater works\HCL SV2 System\Roles\C4C Roles For Businesses 5.22.2018_v2.xlsx"

ROLES = [  # code, legacy role (column header), proposed SC V2 role ID, base template from Features doc
    ("ADM", "Administrator", "Z_SCV2_ADMIN", "SA + KU (admin apps on)"),
    ("CCC", "CCC User (Agent, Supervisor, Lead)", "Z_SCV2_CCC_AGENT", "AG"),
    ("CCS", "CCC Super User (BI & OLS)", "Z_SCV2_CCC_SUPER", "AG + BC"),
    ("SUP", "Call Center Supervisor", "Z_SCV2_CCC_SUPV", "TL + BC"),
    ("BCS", "BCD AM/IAMS & BCD Super Users", "Z_SCV2_BCD_SUPER", "AG (commercial) + account team"),
    ("BCA", "BCD Analysts", "Z_SCV2_BCD_ANALYST", "AG (commercial)"),
    ("BCM", "BCD Management-VP-M1's", "Z_SCV2_BCD_MGMT", "AG (commercial)"),
    ("FE", "Field Engineers/Pump Test/IDSM/DER", "Z_SCV2_FIELD_ENG", "AG"),
    ("CR", "Charge Ready", "Z_SCV2_CHARGE_READY", "AG"),
    ("RA", "Rate Analysis", "Z_SCV2_RATE_ANALYSIS", "AG"),
    ("TM", "Territory Management", "Z_SCV2_TERRITORY_MGMT", "AG + territory"),
    ("PMS", "CP&S: Product Management - Super Users", "Z_SCV2_CPS_PM_SUPER", "Read-mostly (R)"),
    ("PMA", "CP&S: Product Management - Project/Program Managers / Analysts", "Z_SCV2_CPS_PM_ANALYST", "Read-only (R)"),
    ("DIG", "CP&S Digital Support", "Z_SCV2_CPS_DIGITAL", "AG"),
    ("RSO", "RSO - CAP", "Z_SCV2_RSO_CAP", "AG + BC (billing)"),
    ("IQP", "IQP", "Z_SCV2_IQP", "Read-mostly (R)"),
]
CODES = [r[0] for r in ROLES]

# Business services (name, technical ID)
S = {
    "IND": ("Individual Customers", "sap.crm.md.service.individualCustomerService"),
    "ACC": ("Accounts", "sap.crm.md.service.accountService"),
    "CA": ("Contract Account", "sap.crm.service.contractAccountService"),
    "FIN": ("Financials", "sap.crm.service.financialsService"),
    "COL": ("Collections", "sap.crm.service.collectionsIntegrationService"),
    "PREM": ("Premise", "sap.crm.service.premiseService"),
    "MOVE": ("Move Process", "sap.crm.service.moveIntegrationService"),
    "AGD": ("Agent Desktop", "sap.crm.service.agentDeskService"),
    "TL": ("Timeline", "sap.crm.service.timelineService"),
    "CASE": ("Case", "sap.crm.service.caseService"),
    "SO": ("Service Order", "sap.crm.service.serviceOrderService"),
    "SOP": ("Service Orders (S/4HANA on-premise)", "sap.crm.service.s4hopServiceOrderService"),
    "ADDR": ("Address", "sap.crm.md.service.addressService"),
    "REL": ("Business Partner Relationship", "sap.crm.md.service.businessPartnerRelationshipService"),
    "NOTE": ("Note", "sap.crm.service.noteService"),
    "PHONE": ("Phone", "sap.crm.service.phoneService"),
    "EMAIL": ("Email", "sap.crm.service.emailService"),
    "APPT": ("Appointment (confirm ID in tenant)", "sap.crm.service.appointmentService"),
    "TASK": ("Tasks", "sap.crm.service.taskService"),
    "FB": ("Feedback", "sap.crm.service.feedbackService"),
    "TERR": ("Sales Territory", "sap.crm.md.service.salesTerritoryService"),
    "PARTY": ("Party Processing", "sap.crm.service.partyProcessingService"),
    "CHG": ("Change History", "sap.crm.service.changeHistoryService"),
    "WF": ("Autoflow", "sap.crm.service.workflowService"),
    "CAL": ("Global Calendar", "sap.crm.service.calendarService"),
    "BPEM": ("Business Alerts (BPEM / external alerts)", "sap.crm.service.businessAlertsService"),
}

# legacy row -> (SC V2 screen / tab, [service keys], access R/W, fit, S/4 backend, note)
# fit: STD standard, CONF standard area but confirm detail in tenant, GAP not in SC V2 standard, NU retire
M = {
 3: ("Individual customer / account – header and overview", ["IND", "ACC"], "R", "STD", "BP replication (Master Data Integration)", ""),
 4: ("Individual customer / account – edit", ["IND", "ACC"], "W", "STD", "BP replication back to S/4 (BP, FPP2)", "Edit is replicated to S/4HANA only if the outbound BP flow is active."),
 5: ("Contract Account workspace – quick view and header", ["CA"], "R", "STD", "ContractAccountBulk, ca_overview", ""),
 6: ("Contract Account – edit", ["CA"], "W", "CONF", "Contract Account Integration (CAA2)", "Confirm which contract account fields are editable in SC V2; otherwise keep CAA2 in S/4HANA."),
 7: ("Contract Account > Financials – invoices", ["FIN"], "R", "STD", "invoices", ""),
 8: ("Contract Account > Financials > Invoices – Invoice Reversal", ["FIN"], "W", "CONF", "S/4HANA EA14 / EA20", "Hidden by default: activate 'Utilities - Invoice Reversal' in the Feature Activation Hub and show the control in layout ZUC_CA_BILLING_COLL only (5.7); confirm it covers the reversal / rebill scope, otherwise keep in S/4HANA (CA Page Layouts guide §4.1)."),
 9: ("Contract Account > Financials > Invoices – Create Invoice", ["FIN"], "W", "CONF", "S/4HANA EA19", "Hidden by default: enable 'Create Invoice' via adaptation in layout ZUC_CA_BILLING_COLL only (5.7); confirm it covers the RSO invoicing scope (EA19), otherwise keep in S/4HANA (CA Page Layouts guide §4.1)."),
 10: ("Contract Account > Locks tab – invoicing lock", ["CA"], "W", "STD", "Financial Customer Care – Contract Account (EA05)", "Locks tab (contract account and contract locks, incl. invoicing lock); enable the tab via adaptation and import the Invoice Lock Reason code list."),
 11: ("Contract Account > Financials – payments", ["FIN"], "R", "STD", "financial_amount, open_items", ""),
 12: ("Contract Account – installment plan (create)", ["CA", "COL"], "W", "STD", "Financials", ""),
 13: ("Contract Account – installment plan (change)", ["CA", "COL"], "W", "CONF", "Financials", "Confirm change of amount / due date is available; otherwise S/4HANA."),
 14: ("Contract Account – installment plans (display)", ["CA"], "R", "STD", "Financials", ""),
 15: ("Contract Account – installment plan (cancel)", ["CA", "COL"], "W", "CONF", "Financials", "Confirm cancel/deactivate is available; otherwise S/4HANA."),
 16: ("Contract Account > Locks tab / Financials – open items", ["CA", "FIN"], "W", "CONF", "Financial Customer Care – Contract Account", "Locks tab covers contract-account and contract locks (dunning, payment, invoicing, interest); item-level locks on single open items are not confirmed – check, else S/4HANA."),
 17: ("Contract Account > Locks tab – change validity", ["CA", "FIN"], "W", "CONF", "Financial Customer Care – Contract Account", "As row 16 (lock dates valid from / to are entered in SC V2)."),
 18: ("Contract Account > Locks tab / Financials – open items", ["CA", "FIN"], "R", "STD", "open_items, locks", ""),
 19: ("Contract Account > Locks tab – remove lock", ["CA", "FIN"], "W", "CONF", "Financial Customer Care – Contract Account", "As row 16."),
 20: ("Contract Account – budget billing plan (simulate / create)", ["CA"], "W", "STD", "budget_bill_plan", "Level pay / BBP = budget billing plan."),
 21: ("Contract Account – budget billing plan (edit)", ["CA"], "W", "STD", "budget_bill_plan", ""),
 22: ("Contract Account – budget billing plan (display)", ["CA"], "R", "STD", "budget_bill_plan", ""),
 23: ("Contract Account – budget billing plan (delete)", ["CA"], "W", "STD", "budget_bill_plan", ""),
 24: ("Contract Account header / Customer Hub – amount due, overdue", ["CA", "AGD"], "R", "STD", "ca_overview, financial_amount", ""),
 25: ("Agent Desktop – Customer Hub (contract accounts and premises)", ["AGD"], "R", "STD", "Replication + Premise Integration", "Replaces the C4C hierarchy view."),
 26: ("Contract Account – create (from customer)", ["CA"], "W", "CONF", "Contract Account Integration (CAA1)", "Standard create is not confirmed; the tenant has custom service customer.ssc.service.ContractAccountService – confirm."),
 27: ("Agent Desktop – Customer Hub", ["AGD"], "R", "STD", "Replication + Premise Integration", "Replaces the configurable object hierarchy."),
 28: ("Timeline / Cases tab", ["TL", "CASE"], "R", "STD", "–", "Tickets are Cases in SC V2."),
 29: ("Timeline", ["TL"], "R", "STD", "–", ""),
 30: ("Financials – invoices", ["FIN"], "R", "STD", "invoices", ""),
 31: ("Financials – payments", ["FIN"], "R", "STD", "financial_amount", ""),
 32: ("Service Orders tab", ["SO"], "R", "STD", "–", ""),
 33: ("Contract Account > Locks tab", ["CA"], "R", "STD", "Financial Customer Care – Contract Account", "Locks tab enabled via adaptation."),
 34: ("Premise – active contracts", ["PREM"], "R", "STD", "contracts_get", ""),
 35: ("Contract Account – create", ["CA"], "W", "CONF", "Contract Account Integration (CAA1)", "See row 26."),
 36: ("Contract Account – edit", ["CA"], "W", "CONF", "Contract Account Integration (CAA2)", "See row 6."),
 37: ("Contract Account – display", ["CA"], "R", "STD", "ca_overview", ""),
 38: ("Move Process – move-in (simulate / create)", ["MOVE", "PREM"], "W", "STD", "move_in, rate_category (EC50E)", ""),
 39: ("Move Process – edit move-in dates", ["MOVE"], "W", "STD", "move (edit) (EC51E)", ""),
 40: ("Move Process – cancel move-in", ["MOVE"], "W", "CONF", "S/4HANA EC53E", "Add-on lists simulate, create, get, edit – confirm cancel; otherwise S/4HANA."),
 41: ("Move Process – move-out (create)", ["MOVE", "PREM"], "W", "STD", "move_out (EC55E)", ""),
 42: ("Move Process – edit move-out", ["MOVE"], "W", "STD", "move (edit) (EC56E)", ""),
 43: ("Move Process – cancel move-out", ["MOVE"], "W", "CONF", "S/4HANA EC58E", "As row 40."),
 44: ("Move Process – transfer", ["MOVE", "PREM"], "W", "STD", "move, transfer_sec", ""),
 45: ("Premise – meter reading (create / estimate / validate)", ["PREM"], "W", "STD", "meter_read", "Needs the meter-reading table switched on in Utilities Admin Settings (General)."),
 46: ("Premise – meter reading (edit)", ["PREM"], "W", "STD", "meter_read", ""),
 47: ("No notification object – Case or S/4 mashup", ["CASE"], "R", "GAP", "S/4HANA PM/CS notification (IW53)", "Use a Case type for the request; replicate to S/4HANA notification by extension, or open S/4HANA by mashup."),
 48: ("Case (request) → S/4HANA notification", ["CASE"], "W", "GAP", "S/4HANA (IW51)", "As row 47."),
 49: ("Case (request) → S/4HANA notification", ["CASE"], "W", "GAP", "S/4HANA (IW52)", "As row 47."),
 50: ("Case (request) → S/4HANA notification", ["CASE"], "W", "GAP", "S/4HANA (IW52)", "As row 47."),
 51: ("Service Order (or S/4HANA service order mashup)", ["SO", "SOP"], "R", "STD", "s4hopServiceOrder mashup", ""),
 52: ("Service Order – create (from premise or case)", ["SO"], "W", "STD", "–", ""),
 53: ("Service Order – change", ["SO"], "W", "STD", "–", ""),
 54: ("Service Order – cancel (status)", ["SO"], "W", "STD", "–", "Cancel by status change."),
 55: ("Premise / move – rate category", ["PREM", "MOVE"], "R", "CONF", "rate_category", "Rate category is shown in the move process; installation facts are not a standard tab – confirm or use S/4HANA mashup."),
 56: ("No SC V2 screen – Case to back office", ["CASE"], "W", "GAP", "S/4HANA (rate change on installation)", "Matches the existing note: simple changes by case, complex changes by BPEM in S/4HANA."),
 57: ("Address tab", ["ADDR"], "R", "STD", "BP replication", ""),
 58: ("Address – edit", ["ADDR"], "W", "STD", "BP replication", ""),
 59: ("Address – add", ["ADDR"], "W", "STD", "BP replication", ""),
 60: ("Relationships tab", ["REL"], "R", "STD", "BP replication", ""),
 61: ("Relationships – add", ["REL"], "W", "STD", "BP replication", ""),
 62: ("Relationships – delete", ["REL"], "W", "STD", "BP replication", ""),
 63: ("Not in SC V2", [], "R", "NU", "–", "Social profiles are not part of SC V2 – retire."),
 64: ("Individual customer – language and contact permission fields", ["IND"], "R", "STD", "BP replication", ""),
 65: ("Marketing permissions / communication preferences", ["IND"], "R", "CONF", "–", "Confirm consent and permission fields in the tenant (or SAP Emarsys integration)."),
 66: ("Marketing permissions – change", ["IND"], "W", "CONF", "–", "As row 65."),
 67: ("Communication categories (opt-in/opt-out)", ["IND"], "R", "CONF", "–", "As row 65."),
 68: ("Communication categories – change", ["IND"], "W", "CONF", "–", "As row 65."),
 69: ("Notes", ["NOTE"], "R", "STD", "–", ""),
 70: ("Notes – add / edit", ["NOTE"], "W", "STD", "–", ""),
 71: ("Phone call interactions", ["PHONE"], "R", "STD", "–", ""),
 72: ("Phone call – new", ["PHONE"], "W", "STD", "–", ""),
 73: ("Email interactions", ["EMAIL"], "R", "STD", "–", ""),
 74: ("Email – new", ["EMAIL"], "W", "STD", "–", ""),
 75: ("Appointments / Global Calendar", ["CAL"], "R", "CONF", "–", "The SAP set-up guide lists no Appointment service; Global Calendar (calendarService) shows appointments and visit days of an org unit. Confirm appointment activities in the tenant (the 2018 note says CCC does not use them)."),
 76: ("Appointment – new", ["CAL"], "W", "CONF", "–", "As row 75."),
 77: ("Tasks", ["TASK"], "R", "STD", "–", ""),
 78: ("Task – new", ["TASK"], "W", "STD", "–", ""),
 79: ("Cases", ["CASE"], "R", "STD", "–", "Tickets are Cases in SC V2."),
 80: ("Case – new", ["CASE"], "W", "STD", "–", ""),
 81: ("No SC V2 action – Case to back office", ["CASE"], "W", "GAP", "S/4HANA BPEM", "SC V2 reads BPEM exceptions and adds notes; creating BPEM needs an extension or a case worked in S/4HANA."),
 82: ("Not in SC V2", [], "R", "NU", "–", "Social media channel is not in SC V2 – use chat / messaging channels."),
 83: ("Feedback / survey results", ["FB"], "R", "STD", "–", ""),
 84: ("Feedback / survey response preview", ["FB"], "R", "STD", "–", ""),
 85: ("Account – parties / account team", ["ACC", "PARTY"], "R", "CONF", "–", "Account team = parties on the account; confirm party scheme."),
 86: ("Account – add party / team member", ["ACC"], "W", "CONF", "–", "As row 85."),
 87: ("Sales territory", ["TERR"], "R", "STD", "–", ""),
 88: ("Change History", ["CHG"], "R", "STD", "–", "Change History service: when and by whom an entity was changed (SAP set-up guide)."),
 89: ("Autoflow (admin app workflowAdmin)", ["WF"], "R", "CONF", "–", "Autoflow rules are maintained in an admin app; business roles see only the results. In section 5 Autoflow is given to the Administrator only – add to a business role only if a monitoring view is confirmed."),
 90: ("Autoflow – retry", ["WF"], "W", "CONF", "–", "As row 89."),
 91: ("Autoflow – scheduled", ["WF"], "R", "CONF", "–", "As row 89."),
 92: ("Relationships – validity history", ["REL"], "R", "CONF", "–", "Confirm past relationships (validity) are shown."),
}

FIT = {"STD": "Standard SC V2", "CONF": "Standard area – confirm detail in tenant", "GAP": "Not in SC V2 standard – S/4HANA or extension", "NU": "Retire"}

# Services every role gets regardless of the matrix
BASE = [  # name, technical ID, type, recommendation
    ("Search", "sap.crm.service.searchService", "Mandatory", "Added by SAP to every role; cannot be removed or disabled (SAP set-up guide)."),
    ("Recent Items", "–", "Mandatory", "As above."),
    ("Language, Region and Currency", "–", "Mandatory", "As above."),
    ("Utilities", "sap.crm.service.utilitiesService", "Mandatory (Utilities SKU)", "Added for the Utilities SKU; delete bin greyed out (Add-On for Utilities guide)."),
    ("Organizational Units", "sap.crm.md.service.organizationalUnitService", "Default", "Keep, Read only – needed for routing and org-unit restrictions."),
    ("Service Catalog", "sap.crm.service.serviceCategoryService", "Default", "Keep – case and interaction categories."),
    ("Home Page", "sap.crm.service.homepageService", "Default", "Keep (admin app homepageadmin off for business roles)."),
    ("Favorites, Flag, Tag", "–", "Default", "Keep – personal productivity."),
    ("Data Import and Export", "sap.crm.service.dataImpexService", "Default", "Remove from all business roles except Administrator / data steward – mass upload and export of customer data."),
    ("Agent Desktop", "sap.crm.service.agentDeskService", "Added by project", "Customer search and Customer Hub (replaces Utilities > Customer Search); app agentDeskAdmin off."),
    ("Master Data", "sap.crm.md.service.masterDataService", "Added by project", "Foundation for master data apps (Read)."),
]

ADMIN_EXTRA = [
    ("Admin switch", "–", "On – SAP then assigns the business services needed for an administrator role by default (SAP set-up guide)."),
    ("Utilities Admin Settings", "sap.crm.service.commonIntegrationService", "App 'Utilities Admin Settings' (sap.crm.commonintegrationservice.uiapp.commonadminui) on – shows the Utilities card in System Settings."),
    ("User Settings", "sap.crm.service.userService", "Read/Write – create business users, assign roles; needed with Role service for 'Sign In as Another User'."),
    ("Roles", "sap.crm.service.roleService", "Read/Write – create and edit business roles (app roleAdmin). With Write = No Access the user cannot edit roles."),
    ("Identity Provider Configuration, Security Policy", "IAM services", "Never set Write = No Access in the admin role – it blocks the users of that role from these settings."),
    ("Enable All Admin Apps", "–", "On in the admin role; off in every business role."),
]

RULES = [  # SAP rules for business roles (SAP Set-Up Guide, Users and Control)
    ("Services vs apps", "Business services govern access to entities; apps only decide the left navigation and screens. To restrict data, use restriction rules – not by switching apps off."),
    ("Default access", "Every added service starts with Read and Write Unrestricted and restriction rule Unassigned. Set Write = No Access for the R cells of the matrix."),
    ("Most permissive wins", "If one role blocks write access and another assigned role allows it, the more permissive role wins. Do not combine a read-only role with an agent role for the same user and expect read-only."),
    ("Mandatory services", "Search, Recent Items, and Language, Region and Currency (plus utilitiesService with the Utilities SKU) are added back if removed."),
    ("Default services", "Org. Units, Data Import and Export, Home Page, Service Catalog, Favorites, Flag, Tag are added by default and can be removed."),
    ("Manage SKUs", "The services offered are filtered by the SKUs on the role. Choosing SKUs affects new roles only. Removing an SKU removes its services unless another SKU on the role also has them."),
    ("Limited User SKU", "Up to 1,200 transactions per user per calendar year (cases, phone calls, emails, tasks, chats, notes, appointments, attachments …). A role with the Limited User SKU can have no other SKU. Option to evaluate with licensing for occasional, read-mostly users."),
    ("Role status", "In Preparation, Active, Obsolete. Build in In Preparation, activate after test, set to Obsolete instead of deleting."),
    ("Copy role", "Inline Copy on All Business Roles copies all services and apps; the copy is Active, keeps the admin flag, and has no users. Build the base agent role once and copy it for the variants."),
    ("Saving", "When editing a role, use Save explicitly so changes on Business Role Details and Assigned Business Users are kept."),
    ("Audit", "The Changes tab of the role lists every change, including restriction rule changes per service."),
    ("Testing", "'Sign In as Another User' (needs userService and roleService) lets the administrator see exactly what a test user's roles allow; the user is notified by email. Users with an admin role are not listed."),
    ("Invalid services", "Services flagged with a warning sign are no longer valid and must be deleted before the role can be saved."),
]

RESTRICTIONS = [  # role code, services, read rule, write rule, comment
    ("CCC, CCS, SUP", "Individual Customers, Accounts, Contract Account, Case", "Unrestricted", "Unrestricted", "Contact centre serves all customers."),
    ("SUP", "Case, Tasks", "Unrestricted", "Employee: Employees Reporting to Me (option)", "Only if supervisors should change only their team's work."),
    ("BCS, BCA, BCM", "Accounts, Individual Customers", "Organizational Unit: Specific Organizational Unit (BCD)", "Same", "Needs the Trusted Authorization Unit field on the customer (adaptation). Then employee, territory or sales-data rules do not apply to that customer."),
    ("TM", "Accounts, Sales Territory", "Territory: My Territory Hierarchy", "Same", "Territory-based customer access."),
    ("FE, CR, DIG", "Case, Service Order", "Organizational Unit: My Service Organization", "Same", "Field and programme teams see their own service organization's work."),
    ("RA, PMS, PMA, IQP", "All matrix services", "Unrestricted", "No Access (except ticked write rows)", "Read-mostly roles – R cells get Write = No Access."),
    ("All roles", "Accounts, Individual Customers", "–", "–", "Do not use the Sales Area / Distribution Chain rules for utilities customers; use Specific Organizational Unit."),
]

SVC_SOURCE_GUIDE = {"sap.crm.md.service.individualCustomerService", "sap.crm.md.service.accountService", "sap.crm.service.contractAccountService",
    "sap.crm.service.financialsService", "sap.crm.service.premiseService", "sap.crm.service.moveIntegrationService", "sap.crm.service.agentDeskService",
    "sap.crm.service.timelineService", "sap.crm.service.caseService", "sap.crm.md.service.addressService", "sap.crm.md.service.businessPartnerRelationshipService",
    "sap.crm.service.noteService", "sap.crm.service.phoneService", "sap.crm.service.emailService", "sap.crm.service.taskService", "sap.crm.service.feedbackService",
    "sap.crm.service.partyProcessingService", "sap.crm.service.changeHistoryService", "sap.crm.service.workflowService", "sap.crm.service.calendarService",
    "sap.crm.md.service.organizationalUnitService", "sap.crm.service.serviceCategoryService", "sap.crm.service.commonIntegrationService",
    "sap.crm.service.searchService", "sap.crm.service.homepageService", "sap.crm.service.dataImpexService", "sap.crm.service.userService", "sap.crm.service.roleService"}

# C4C work center (hidden sheet) -> SC V2
WORKCENTERS = [
    ("Utilities > Customer Search", "Agent Desktop – customer identification (by customer, contract account or premise ID)", "agentDeskService"),
    ("Utilities > Contract Account", "Contract Account workspace", "contractAccountService"),
    ("Utilities > Premise", "Premise workspace", "premiseService"),
    ("Utilities > Sales POD", "Point of Delivery tab on premise", "pointOfDeliveryService"),
    ("Utilities > Business Agreement / Service Location (deprecated)", "Retired – contract account and premise", "–"),
    ("Customers > Accounts / Contacts / Individual Customers", "Accounts, Contacts, Individual Customers", "accountService, contactPersonService, individualCustomerService"),
    ("Business Partners / Account Hierarchy", "Business Partners, Account Hierarchy", "businessPartnerService, accountHierarchyService"),
    ("Service > Tickets / Work Tickets / Queue", "Cases and Agent Inbox", "caseService, agentInboxService"),
    ("Service > Live Activity Center", "Agent Desktop with CTI", "agentDeskService, ctiService"),
    ("Service > Social Media Messages", "Retired – chat / messaging channels", "chatService"),
    ("Service > Templates", "Templates", "templateService"),
    ("Service, Sales > Territories", "Sales Territory", "salesTerritoryService"),
    ("Activities > Phone Calls / E-Mails / Appointments / Tasks / Chats", "Phone, Email, Appointments, Tasks, Chat", "phoneService, emailService, taskService, chatService"),
    ("Installed Base > Installation Points / Installed Base", "Installed Bases, Installation Point", "installedBaseService, installationPointService"),
    ("Products > Products / Product Categories", "Products, Service Category Catalog", "productService, serviceCategoryService"),
    ("Surveys > Surveys", "Feedback", "feedbackService"),
    ("Library > Library / Attachments", "Library, Attachments and Document Service", "libraryService, documentService"),
    ("Recent History", "Timeline and recently viewed", "timelineService"),
    ("Analysis > Reports / Dashboards", "SAP Analytics (embedded) / Insights", "see Features doc 4.6"),
    ("Data Workbench > Import / Export / Update", "Data Import and Export", "admin – System Settings"),
    ("Data Protection and Privacy", "Data protection settings (personal data disclosure / removal)", "admin – System Settings"),
    ("Administrator > Business Users / Business Roles", "User and Access Management", "admin – System Settings"),
    ("Administrator > Workflow Rules", "Autoflow / business rules", "admin – System Settings"),
    ("Administrator > Web Service Message Monitoring / Communication Arrangements / Systems", "Message Monitoring, Communication Systems, Communication Configurations", "admin – System Settings"),
    ("Administrator > Industry Settings (utilities)", "Utilities Admin Settings card", "commonIntegrationService (A)"),
    ("Administrator > Mashup Authoring / Web Services", "Mashups / UI extensibility", "admin – System Settings"),
    ("Administrator > Background Jobs", "Job scheduling", "admin – System Settings"),
    ("Business Configuration / Implementation Projects / Fine-tuning", "System Settings (no scoping projects in SC V2)", "admin"),
    ("Organizational Management > Org Structures", "Organizational Units", "organizationalUnitService"),
    ("People > Employees", "Employees", "employeeService"),
    ("Service Control Center", "SAP for Me / tenant admin", "–"),
    ("Sales, Competitors, Visits, Notas Fiscais, ECC Search, iPad Offline", "Not in Service Cloud V2 scope", "–"),
]


def load():
    wb = openpyxl.load_workbook(SRC, data_only=True)
    ws = wb["C4C Roles"]
    rows, facet, func = [], "", ""
    for r in range(3, 93):
        v = [ws.cell(row=r, column=c).value for c in range(1, 27)]
        v = [(str(x).strip() if x is not None else "") for x in v]
        if v[0]:
            facet = v[0]; func = v[1] or v[0]
        if v[1]:
            func = v[1]
        marks = ["x" if v[k].lower() == "x" else "" for k in range(4, 20)]
        scr, svcs, acc, fit, s4, note = M[r]
        rows.append(dict(row=r, facet=facet, func=func, action=v[2], desc=v[3], marks=marks, tcode=v[24], legacy_note=v[25],
                         screen=scr, svcs=svcs, access=acc, fit=fit, s4=s4, note=note))
    return rows


def role_services(rows):
    """service key -> {role code: 'R'/'W'} aggregated from the matrix (GAP/NU rows ignored)."""
    out = {}
    for d in rows:
        if d["fit"] in ("GAP", "NU"):
            continue
        for k in d["svcs"]:
            for code, m in zip(CODES, d["marks"]):
                if m:
                    cur = out.setdefault(k, {}).get(code)
                    if d["access"] == "W" or cur == "W":
                        out[k][code] = "W"
                    else:
                        out[k][code] = "R"
    if "WF" in out:  # Autoflow is an admin app – key users / admin only
        out["WF"] = {}
    if "AGD" in out:  # agents create and process from the Agent Desktop
        for code in CODES:
            if any(v.get(code) == "W" for v in out.values()):
                out["AGD"][code] = "W"
    for k in out:  # admin gets admin on everything used
        out[k]["ADM"] = "A"
    return out
