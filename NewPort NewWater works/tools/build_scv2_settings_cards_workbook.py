# -*- coding: utf-8 -*-
"""SC V2 Add-On for Utilities - Configuration Workbook with Example Values v1.2.

Copies v1.1 (left unchanged) and adds, for every System Settings card in scope of the review:
  * 'Settings Cards'  - applicability for this project, why / why not, use cases, configuration, guide section
  * 'Card Settings'   - every setting on those cards: path, relevance, proposed configuration, SAP rule
  * 'General & Move'  - extra column with the project proposal
  * 'Tests'           - card-level tests appended
Settings, paths and SAP rules: System Settings Configuration Workbook v1.19 (SAP Solution Guide based).
Proposed values: Utility Client SC V2 Configuration Guide v1.4 (section references in column 'Guide').
No client name is written (internal workbook shared with the delivery team).

Usage: python build_scv2_settings_cards_workbook.py
"""
import os, re, shutil
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

DOCS = r"C:\Users\jnamm\OneDrive\Documents"
FOLDER = os.path.join(DOCS, "NewPort NewWater works", "HCL SV2 System")
SRC = os.path.join(FOLDER, "SC V2 Add-On for Utilities - Configuration Workbook with Example Values v1.1.xlsx")
DST = SRC.replace("v1.1.xlsx", "v1.2.xlsx")
REF = os.path.join(DOCS, "Service Cloud for Utilities", "Service Cloud v2 Latest Material",
                   "Service Cloud V2 System Settings - Configuration Workbook v1.19.xlsx")

IN, PART, DEC, NO = "In scope", "Partial", "Decision", "Not relevant"

# card: (workbook card name or None, applicability, why, use cases, configuration, guide section)
CARDS = [
 ("A. Foundation", "Company", "Company", IN,
  "Org structure drives case ownership, routing teams, approvals and restrictions; employees carry calendars and working hours.",
  "Case routed to the Billing team; supervisor approves as manager of the unit; SLA uses the employee's working-day calendar.",
  "Org units: Company (top node) › Service Organization › service units Customer Service Center, Billing, Credit & Collections, Metering & AMI, Field Services Dispatch, Water Quality, Cross-Connection Control, Engineering / New Service, Supervisors. Technical sales org only for the sales area of service orders. Employees: one primary unit, managers set, working-day calendar, time zone ET. Distribution channel / division mirror S/4 only if service orders are replicated. Plant only if products need plants.",
  "2.3"),
 ("A. Foundation", "Users and Control", "Users and Control", IN,
  "Business roles, restrictions, SSO and user provisioning are mandatory for any tenant.",
  "CSR reads and writes all cases; billing user posts reversals; supervisor approves; admin maintains settings; SSO with City credentials.",
  "Roles Z_CSR, Z_SUPERVISOR, Z_BILLING, Z_COLLECTIONS, Z_METERING, Z_FIELD_DISPATCH, Z_WATER_QUALITY, Z_NEW_SERVICE, Z_ADMIN, Z_INTEGRATION_ADMIN + technical users. IAS trust (subject = e-mail, federated to City AD / Entra ID), active and default. Security policy as fallback. Decide SCIM before creating users (irreversible). CSRF Strict.",
  "2.4, 2.4.1"),
 ("A. Foundation", "System Preferences", "System Preferences", IN,
  "Locale, branding, CSP hosts for CTI / mashups and Feature Activation Hub decisions affect every user.",
  "Mashup to S/4 Fiori loads (host in CSP); English (US), USD, Eastern time; home page cards for supervisors.",
  "Appearance: logo, login image, auto sign-out. Language / region / currency: EN-US, USD, America/New_York, US. CSP: CTI provider, S/4 Fiori, AMI portal, OpenText (if used) hosts. Home page: cards per role (max 20). Feature Activation Hub: review each feature in TEST before PRD (activation irreversible). WalkMe: off.",
  "2.2"),
 ("A. Foundation", "Change Project", "Change Project", IN,
  "Configuration moves DEV → TEST → PRD; items not transported must be re-keyed.",
  "Sprint configuration transported to TEST for SIT; PRD cut-over from transports plus re-keyed items.",
  "Administration: DEV = Source, TEST and PRD = Target. Initial load per registered service in DEV. One change project per sprint; transport Extensibility and Roles first. Track items not transported (custom logic, code-list restrictions, custom services, language adaptation, comm. system / value mapping group assignment, roles where applicable) in the cut-over checklist.",
  "2.1"),
 ("A. Foundation", "Tenant Configuration", "Tenant Configuration", IN,
  "Tenant Go-Live date must be set in PRD after go-live.",
  "Go-live weekend: admin sets the Go-Live date (cannot be in the future).",
  "PRD only: Tenant Go-Live = actual go-live date; add to the cut-over runbook (post go-live step).",
  "Cutover plan"),
 ("B. Data and compliance", "Data Administration", "Data Administration", IN,
  "Note types, attachment types, MIME types and size limits are used by all case types.",
  "Ownership proof (ZOWN) restricted to back office; ZRES resolution note on every case; leak photo (ZPHO) on ZADJ.",
  "Note types ZCST, ZINT, ZRES, ZFLD, ZREG, ZMIG with assignment rules; note templates; attachment / link types ZOWN, ZDTH, ZBNK, ZPHO, ZWQR, ZLFC, ZCOR; MIME PDF, JPG, PNG, DOCX, XLSX, MSG; size per City policy (≤200 MB). Document Analytics: off (beta, no personal data).",
  "4.4, 4.7"),
 ("B. Data and compliance", "Data Import and Export", "Data Import and Export", IN,
  "Migration of interaction history, notes and reference data; ID mapping for loaded records.",
  "Load 24 months of CRM interaction history with ZMIG notes; export case list for reconciliation.",
  "Templates per entity; ≤25,000 rows per Excel / 50,000 per CSV; external keys and ID mapping kept for delta loads; load order per data-migration run sheet.",
  "Data migration guide"),
 ("B. Data and compliance", "Data Protection & Privacy", "Data Protection & Privacy", IN,
  "Customer personal data in SC V2 must follow City retention and disclosure rules; master data lifecycle is led by S/4.",
  "Customer asks for their data (disclosure report); former customer past retention depersonalised after S/4 end-of-purpose.",
  "Data disclosure for individual customers / contacts; read access logging for sensitive fields (if required); transaction removal rules for cases / interactions per City records schedule; BP removal follows S/4 end-of-purpose (no independent removal of replicated BPs); log retention 7–14 months.",
  "4.7"),
 ("B. Data and compliance", "Usage and Statistics", "Usage and Statistics", IN,
  "Monitoring adoption and the daily API limit (integration volume).",
  "Hypercare: check daily API calls against the limit; adoption per role.",
  "No configuration; monitor Usage Metrics weekly in hypercare; API Metrics daily (limit test 30,000 / production 150,000 + 1,500 × licences).",
  "10.12"),
 ("B. Data and compliance", "Logs and Changes", "Logs and Changes", IN,
  "Audit of configuration and data changes; investigation of disputes.",
  "Who changed a case priority; which admin changed a routing rule.",
  "Audit log retention (7–14 months – set per City audit policy); change history viewed per entity; Deletions only for installed base / registered products (not used).",
  "4.7"),
 ("C. Platform", "Analytics", "Analytics", IN,
  "Embedded SAC stories for contact-centre KPIs (case backlog, SLA, agent productivity).",
  "Supervisor backlog story; SLA and regulatory deadlines story.",
  "SSO for SAC (two SAML apps); designer / viewer roles; copy SAP standard stories; custom stories; configure per tenant (not copied).",
  "10.12"),
 ("C. Platform", "Integration", "Integration", IN,
  "S/4HANA Utilities integration through Integration Suite is the core of the solution.",
  "BP / contract account / premise replication; synchronous financials, move and AMI calls; message monitoring and retry.",
  "Communication system for CPI (display ID = S/4 business system); copy utilities communication configurations; inbound / outbound paths = iFlow endpoints; value mapping group with parent 'Integration with SAP S/4HANA'; external ID mapping after initial load; standard events only where needed; re-assign comm. system and value mapping group after each transport.",
  "7, 7.2, 7.3, 9"),
 ("C. Platform", "CTI", "CTI", IN,
  "Phone channel through the new contact-centre vendor widget.",
  "Click-to-call from a case; inbound call opens the customer.",
  "CTI Configuration: provider name, ID, URL; provider domain in Content Security Policy.",
  "4.2, 4.9"),
 ("C. Platform", "Communication & Information", "Communication & Information Exchange", NO,
  "Microsoft Teams integration and LinkedIn Sales Navigator are collaboration / sales features; no requirement. Teams would also need CSRF mode None.",
  "–", "Leave inactive. Revisit Teams only if the client requests chat with experts from the case.", "2.4"),
 ("C. Platform", "Global Search", "Global Search", IN,
  "Agents search customers, cases and utilities objects (contract account, premise) from the header.",
  "Search by contract account number, premise address or case ID.",
  "Search Admin: searchable / sortable attributes and up to 10 search-relevant extension fields per entity; display on hover; Filter Configuration for Case, Individual Customer, Account.",
  "3, 6.1"),
 ("C. Platform", "Output Management", "Output Management", PART,
  "Customer letters come from S/4 correspondence (D3 / D7); SC V2 PDF output only for optional case summaries.",
  "Optional: printable case summary; all bills and letters from S/4.",
  "Keep SAP templates; main template with logo and footer only if case PDF output is used; form template rules top-down.",
  "4.5"),
 ("C. Platform", "AI Configuration", "AI Configuration", DEC,
  "GenAI features need SAP AI Units; ML needs case history volume after go-live.",
  "Case summary for supervisors; e-mail draft; ML case categorisation ~6 months after go-live.",
  "Generative AI settings per feature (case summary, e-mail draft) if AI Units are licensed; Narrow AI after ≥1,000 cases and ≥500 per category; Joule only after BTP onboarding; Intent data, Business Interaction Intelligence, CX AI Toolkit not used.",
  "10, 14"),
 ("C. Platform", "Duplicate Check", "Duplicate Check", IN,
  "Avoid duplicate individual customers / accounts created by agents (BPs mostly come from S/4).",
  "Agent creates a new customer during a move-in – existing match shown.",
  "Enable one flavour only (GenAI or rule-based); fields name, e-mail, phone, address; thresholds tested with migrated data.",
  "3"),
 ("C. Platform", "Business Alerts", "Business Alerts", IN,
  "Alerts on the customer in Agent Desktop (e.g. critical-need customer, open complaint, invalid e-mail); external alerts from S/4 via the utilities add-on.",
  "Agent sees 'Medical certificate on file' and 'Open regulatory complaint' when the customer calls.",
  "Alert types on Individual Customer / Account / Contact with conditions and roles; alert groups by priority; external alerts from S/4 (ISU_C4C_V2_ALERTS_GET, G12) on contract account / premise.",
  "7, 4.13"),
 ("C. Platform", "Library", "Library", IN,
  "Shared store for rate schedules, forms, policies, scripts.",
  "CSR looks up the current rate; backflow test form attached to the case.",
  "File type filter categories; libraryService roles; folder structure and owners.",
  "4.12"),
 ("C. Platform", "Business Flow", "Business Flow", IN,
  "Autoflow, approvals and feedback implement case automation and controls.",
  "Acknowledgement e-mail; escalation alert; leak adjustment approval; post-contact survey (if approved).",
  "Autoflows (immediate, scheduled, explicit trigger); approval processes for ZADJ / ZCOL / ZCMP; feedback flow for selected case types.",
  "5.0.0D–F, 4.13"),
 ("C. Platform", "Extensibility", "Extensibility", IN,
  "Extension fields, page layouts, code-list restrictions and mashups adapt SC V2 to utilities.",
  "Letter Type field on cases; S/4 owner-allocation mashup; CSR page layout.",
  "Extension fields (e.g. Letter Type, adjustment amount, hold end date); page layouts and assignment rules per role; custom code lists; code-list restrictions (category per case type); mashups (S/4 Fiori, AMI portal); custom services (Request Letter, D7); work center sequence; language adaptation if Spanish needed.",
  "6.1"),
 ("D. Master data", "Customers", "Customers", PART,
  "Accounts / individual customers come from S/4 BP; most customer code lists are sales (pricing, delivery, Incoterms).",
  "Commercial account shown with its customer group from S/4.",
  "Customer roles: Customer default (no prospects); customer groups / ABC only if replicated from S/4 (codes identical); pricing, delivery, Incoterms, Nielsen: not configured.",
  "3"),
 ("D. Master data", "Contacts", "Contacts", IN,
  "Contacts of commercial accounts (property managers, accounts payable).",
  "Property manager contact for an apartment complex account.",
  "Departments and functions (property management, accounts payable, facilities); VIP for key accounts.",
  "3"),
 ("D. Master data", "Territories", "Territories", NO,
  "Territories serve sales coverage and account routing; case routing uses service teams.",
  "–", "Not configured; no territory restriction rules in roles.", "5.0.0Y"),
 ("D. Master data", "Business Partners", "Business Partners", IN,
  "BP code lists must match S/4 for replication; relationships model landlord / tenant and authorised parties.",
  "Landlord linked to tenant account; authorised party may discuss the account.",
  "Industries, titles, legal forms, ID types aligned to S/4 keys (no value mapping); relationship types Landlord–Tenant, Property Manager of, Authorised Party for, Critical-Need Contact for; ID types without full SSN; BP number range aligned with S/4.",
  "3, 7.3"),
 ("D. Master data", "Products", "Products", IN,
  "Service orders are created in SC V2 (guide 5.0.0AH), so S/4 service products are needed as order items (chapter 8).",
  "Service product 'Meter test' on a ZMT service order.",
  "Replicate SERV service products from S/4, units of measure as S/4, read-only for agents; prices determined in S/4.",
  "5.0.0AA, 5.0.0AH, 8.2"),
 ("D. Master data", "Registered Products", "Registered Products", NO,
  "Meters and devices are IS-U devices in S/4, shown via the utilities premise view.",
  "–", "Not configured; do not model meters as registered products; field hidden on layouts.", "4.9, 5.0.0AB"),
 ("D. Master data", "Installed Bases", "Installed Bases", NO,
  "Installed base hierarchy duplicates IS-U technical master data.",
  "–", "Not configured; not in Global Search; CRM IBase references mapped to premise / installation.", "4.9, 5.0.0AC"),
 ("D. Master data", "Functional Locations", "Functional Locations", NO,
  "Premises, connection objects and devices stay in S/4 IS-U.",
  "–", "Not configured; ZINC uses location / asset ID extension fields instead.", "4.9, 5.0.0AD"),
 ("D. Master data", "Product Installation Points", "Product Installation Points", NO,
  "Installation points belong to IS-U in S/4.",
  "–", "Not configured; Installation Points off in Global Search; 'installation' = IS-U installation.", "4.9, 5.0.0AE"),
 ("E. Service", "Cases", "Cases", IN,
  "Case management is the core of the SC V2 scope.",
  "16 case types (billing, adjustments, collections, moves, field, water quality, backflow, complaints, main break …).",
  "Status dictionary Z1–Z7; schemas ZA / ZF / ZR; party schema; priorities; case types; service levels SL-STD / SL-FIN / SL-FLD / SL-URG / SL-REG; SLA determination; routing to team / employee; form determinations; sources; number range; auto-creation monitoring.",
  "5, 5.0.0–5.0.0H"),
 ("E. Service", "Sales Contracts", "Sales Contracts", NO,
  "Utility contracts are IS-U contracts in S/4 (Utilities › Contract).",
  "–", "Not configured.", "7"),
 ("E. Service", "Subscription Contracts", "Subscription Contracts", NO,
  "Subscription billing is not used; utility billing is in S/4.",
  "–", "Not configured.", "–"),
 ("E. Service", "Emails", "Emails", IN,
  "Inbound mailboxes create cases; outbound templates for acknowledgement, resolution, approvals.",
  "E-mail to the billing mailbox creates ZBIL; acknowledgement with case ID.",
  "MTA (default or City SMTP), channels per mailbox with case type, templates with branding and signatures, sender domain verification.",
  "4.3, 4.3.1"),
 ("E. Service", "Agent Desktop", "Agent Desktop", IN,
  "Contact-centre workspace for phone, chat, e-mail and walk-ins.",
  "IVR-authenticated call opens the customer; agent creates a case from the hub.",
  "General: create activity inbound / outbound, open Agent Desktop; live interaction widget (provider, channels); timeline; caller identification (CAD mapping: ANI, Custom_1 contract account …).",
  "4.1, 4.10"),
 ("E. Service", "Timeline", "Timeline", IN,
  "Timeline shows all contacts and case events for the customer.",
  "Repeat caller – agent sees calls, e-mails, cases, moves.",
  "Event visibility per subscriber (Account, Individual Customer, Case); custom events only if needed (max 30).",
  "4.1"),
 ("E. Service", "Service Catalogs", "Service Catalogs", IN,
  "Case categories for routing, SLA, reporting and ML.",
  "Category 'High bill – leak' routes to Billing with SL-STD.",
  "Four catalogs, ≤4 levels, IDs permanent; assign while case type is draft.",
  "5.0.0G"),
 ("E. Service", "Knowledge Base", "Knowledge Base", DEC,
  "Knowledge panel in scope; provider depends on where CSR content lives.",
  "Agent searches 'estimated read' during a call.",
  "Native provider (Work Zone / NICE / Generic) or Generic widget via integration flow for SharePoint (iframe mashup discontinued) or Library fallback.",
  "4.11"),
 ("E. Service", "Business Document", "Business Document", NO,
  "GenAI business documents / extraction not needed for go-live and not supported for personal data (extraction beta).",
  "–", "Not configured for go-live; Business Documents switch off on all case types; Phase 2 pilot candidate remittance advice (no residential personal data).", "4.8.5"),
 ("E. Service", "Forms", "Forms", IN,
  "Intake forms for structured data (water quality, backflow, claims).",
  "Water-quality intake form with symptom, location, sample request.",
  "Forms with categories, variants and form determination per case type / category; form integration only if data must go to S/4.",
  "5, intake forms guide"),
 ("F. Activities", "Tasks", "Tasks", IN,
  "Callbacks and follow-ups.",
  "Callback task for tomorrow 10:00 with reminder.",
  "Task categories (Callback, Follow-up, Document check), party schema default, number range default.",
  "4.8"),
 ("F. Activities", "Calendar", "Calendar", IN,
  "Working-day and holiday calendars drive SLA due dates.",
  "Case created Friday 16:00 is due on the next working day after City holidays.",
  "Working-day calendar (Mon–Fri business hours), holiday calendar with City holidays, 24×7 calendar for SL-URG; card colours optional.",
  "4.9, 5.0.0"),
 ("F. Activities", "Phone Calls", "Phone Calls", IN,
  "Phone call activities from CTI and manual logging.",
  "Call result 'Case created' recorded.",
  "Call results Resolved, Case created, Callback required, Transferred, Abandoned, Wrong number, Voicemail left; number range default.",
  "4.2, 4.2.0, 4.9"),
 ("F. Activities", "Chat", "Chat", DEC,
  "Zoom web chat on the customer portal / City website – decision; SMS Phase 2; social messaging future.",
  "Portal chat escalated to an agent.",
  "Number range default; channels ZOOM_CHAT_PORTAL / ZOOM_CHAT_WEB in live interaction widget.",
  "4.2.1, 4.2.2, 4.2.3, 4.9"),
 ("F. Activities", "In-Person Interaction", "In-Person Interaction", IN,
  "Walk-in centre contacts (individual customers only).",
  "Walk-in customer reports a leak – interaction ZWLK, then a case.",
  "Types ZWLK Walk-in counter, ZPAY Cashier / kiosk, ZAPT Appointment, ZVID Video call, ZEVT Event (as decided).",
  "4.2.4, 4.9, 4.10"),
 ("F. Activities", "Agent Inbox", None, IN,
  "Personal list of work items assigned to the user (cases, service orders, service quotes, tasks – no e-mails or approvals); generally available in all tenants since October 2026; only items assigned after configuration appear.",
  "Billing analyst works own cases and follow-up tasks from one list sorted by due date.",
  "Agent Inbox service in back-office and supervisor roles (CSRs optional); System Settings › Agent Inbox › Assignments: Cases, Tasks, Service Orders on, Service Quotes off; team queues stay in case views; configure before the migration load.",
  "4.8.3"),
 ("F. Activities", "Visits", "Visits", NO,
  "Sales visit planning (route groups, visit plans); utility field work runs as service orders to S/4 / Clevest.",
  "–", "Not configured; no visit apps in roles; hide 'Create visit' on cases.", "5.0.0AJ, 4.9"),
 ("G. Sales / other", "Promotions", "Promotions", NO,
  "Trade promotions are consumer-goods sales functions.",
  "–", "Not configured.", "–"),
 ("G. Sales / other", "Financial Services Delivery", None, NO,
  "Industry functions for banking / insurance; not applicable to a water utility.",
  "–", "Not configured.", "–"),
 ("E. Service", "Service Order", "Service Order", DEC,
  "Field orders run as S/4 orders (standard service-order integration) and Clevest; SC V2 service orders only if the S/4 Service scenario in chapter 8 is confirmed.",
  "If used: service order created from a ZFLD case and replicated to S/4.",
  "If used: service order types, priorities, user status, item categories, party schema – all with value mapping to S/4. Otherwise not enabled.",
  "8.1, 7.3"),
 ("E. Service", "Service Quotes", "Service Quotes", NO,
  "Chargeable new-service quotes are prepared in S/4 / engineering; no SC V2 quotation requirement.",
  "–", "Not enabled at go-live; Phase 2 option for new-connection quotes (S/4 MSQ1, CEC-CRM-SRVQ).", "8, 5.0.0AI"),
 ("E. Service", "Customer Returns", "Customer Returns", NO,
  "Return orders need Sales Cloud sales orders; no product returns in a water utility.",
  "–", "Not enabled.", "–"),
 ("E. Service", "Service Contract", None, NO,
  "Service contracts / entitlements for equipment service; utility service is governed by IS-U contracts and City tariffs.",
  "–", "Not configured; SLA comes from case service levels.", "5.0.0"),
 ("H. Utilities", "Utilities", "Utilities", IN,
  "Utilities add-on settings for customer hub, contract account, financials, collections, moves, premise.",
  "Move-in wizard, payment arrangement, invoice reversal, AMI ping / reconnect, locks.",
  "General (meter reading table, code-list import), contract account, collections, payment arrangement, financials, contract, security deposit, premise, move processes; sales configuration not used. Code values in sheet 'Code Lists', options in 'General & Move'.",
  "7"),
]

# proposed configuration per setting ID (relevant settings); others derive from the card
VAL = {
 "S001": "Company › Service Organization › 9 service units (see card); technical sales org only if service orders replicate", "S002": "Not used unless product replication or service-order items need plants; replicate from S/4 only (guide 5.0.0Z)",
 "S003": "All agents and back-office staff; one primary unit; manager flag for supervisors; working-day calendar; time zone ET",
 "S004": "Mirror S/4 key only if service orders replicate (Decision)", "S005": "Mirror S/4 key only if service orders replicate (Decision)",
 "S006": "One business user per employee; roles assigned; created after the SCIM decision", "S007": "Z_CSR, Z_SUPERVISOR, Z_BILLING, Z_COLLECTIONS, Z_METERING, Z_FIELD_DISPATCH, Z_WATER_QUALITY, Z_NEW_SERVICE, Z_ADMIN, Z_INTEGRATION_ADMIN; restriction rules per 2.4.1",
 "S008": "IAS, subject = e-mail, federated to City AD / Entra ID; active + default; certificate renewal in run book", "S009": "City password standard (fallback only)",
 "S010": "CSRF Strict; SCIM decision before user creation (irreversible)",
 "S011": "Client logo / login image; auto sign-out 1 h", "S012": "EN-US, USD, America/New_York, US", "S013": "CTI provider, S/4 Fiori, AMI portal, knowledge provider hosts",
 "S014": "Supervisor cards (backlog, SLA); CSR cards (my cases); max 20", "S015": "Review list per release in TEST; activate Note Templates; others per decision", "S016": "Off",
 "S017": "DEV Source; TEST, PRD Target", "S018": "Register all services used; note exclusions", "S019": "One project per sprint; Extensibility and Roles first",
 "S020": "PRD: actual go-live date (post go-live step)",
 "S021": "ZOWN, ZDTH, ZBNK, ZPHO, ZWQR, ZLFC, ZCOR", "S022": "Per business service (Case, Individual Customer, Account, E-mail …); restricted types back office only",
 "S023": "PDF, JPG, PNG, DOCX, XLSX, MSG", "S024": "Size per City policy (≤200 MB)", "S025": "Off (beta; no personal data)",
 "S026": "ZCST, ZINT, ZRES, ZFLD, ZREG, ZMIG", "S027": "Rules per 4.4.1 (internal, updatable, deletable, max count); ZMIG before migration",
 "S028": "Templates for high bill, adjustment justification, move exception, collections, field dispatch",
 "S029": "Per data-migration run sheet; ≤25,000 rows Excel / 50,000 CSV", "S030": "Keep external keys of loaded records",
 "S031": "Individual customers / contacts; S/4 data via S/4 reports", "S032": "Only after S/4 end of purpose; irreversible – 4-eyes", "S033": "Review after each run",
 "S034": "Only if City requires read logging for sensitive fields", "S035": "Per City HR retention", "S036": "Cases / interactions per City records schedule (decision)",
 "S037": "Per City audit policy (7–14 months)", "S038": "Follow S/4 end of purpose; no independent removal of replicated BPs", "S039": "Monitor runs",
 "S040": "Monitor weekly in hypercare", "S041": "Monitor daily against limit",
 "S042": "Retention per City audit policy", "S043": "Use for investigations", "S044": "Not used (no installed base / registered products)",
 "S045": "Copies of SAP stories + custom stories (10.12)", "S046": "Two SAML apps in IAS; per tenant", "S047": "Check after bulk user loads",
 "S048": "Daily monitoring; retry errors", "S049": "Monitor outbound events", "S050": "CPI runtime host; display ID = S/4 business system",
 "S051": "Copy utilities configurations (premise, move, common, financials, collections, contract account, master data, alerts)",
 "S052": "Read-only – activate via communication configurations", "S053": "Utilities synchronous calls under HTTP Data = iFlow endpoints",
 "S054": "Own group with parent 'Integration with SAP S/4HANA'; party role, partner number type, region", "S055": "Created by initial load; corrections only",
 "S056": "Not used", "S057": "Optional link to S/4 Fiori by external ID", "S058": "Only events needed by integrations (decision)", "S059": "Monitor if events used",
 "S060": "Only for extension fields sent to S/4", "S061": "Only if S/4 events must update cases (e.g. ZBPM, D4)", "S062": "Only if more than one S/4 target",
 "S063": "Provider name, ID, URL; CSP entry",
 "S064": "Not used", "S065": "Not used",
 "S066": "Filters for Case, Individual Customer, Account", "S067": "Search-relevant extension fields (contract account, premise ID) ≤10 per entity; display on hover",
 "S068": "SAP templates (case PDF only if used)", "S069": "Logo and footer if case PDF used", "S070": "Default rules",
 "S071": "After go-live: ≥1,000 cases, ≥500 per category", "S072": "Case summary / e-mail draft if AI Units licensed", "S073": "Not used",
 "S074": "Not used", "S075": "Not used", "S076": "Only after BTP Joule onboarding (decision)",
 "S077": "One flavour; name, e-mail, phone, address; thresholds tested",
 "S078": "Critical-need customer, open regulatory complaint, invalid e-mail – roles CSR / supervisor", "S079": "High / Medium / Info",
 "S080": "Documents, Spreadsheets, Images",
 "S100": "Acknowledgement, escalation, SLA warning, regulatory milestone, inform customer (5.0.0E)", "S101": "ZADJ bands, ZCOL hold, ZCMP response (5.0.0D)",
 "S102": "Selected case types if surveys approved (5.0.0F)",
 "S103": "Letter Type, adjustment amount, hold end date, others per 6.1", "S104": "One layout per role", "S105": "CSR, back office, supervisor layouts",
 "S106": "Validations per 6.1 (TEST landscape)", "S107": "Letter type, contact reason lists", "S108": "Category per case type; Validation Relevant off for replicated fields",
 "S109": "S/4 Fiori owner allocation, AMI usage portal, EAM (backflow)", "S110": "Request Letter (D7)", "S111": "Agent Desktop first for CSR", "S112": "Only if Spanish UI needed",
 "S113": "Only if replicated from S/4", "S114": "Not used", "S115": "Only if replicated (codes = S/4)", "S117": "Not used (billing locks in S/4)", "S118": "Not used",
 "S123": "Customer default; prospects not used",
 "S125": "Property management, accounts payable, facilities", "S126": "Manager, owner, tenant representative", "S127": "Key accounts",
 "S130": "= S/4 keys", "S131": "Aligned with S/4 external range", "S132": "Not used", "S133": "= S/4 keys", "S134": "= S/4 keys", "S135": "= S/4 keys",
 "S136": "Landlord–Tenant, Property Manager of, Authorised Party for, Critical-Need Contact for (= S/4 categories)", "S137": "Driver licence (masked), customer PIN; no full SSN",
 "S138": "= S/4", "S139": "Default only",
 "S140": "Only if SC V2 service orders", "S141": "= S/4 (if products used)", "S143": "Only if products created locally", "S144": "Only if products used",
 "S161": "16 types (5.1, 5.0.0H)", "S162": "Z1 Pending Back Office, Z2 Field Order Created, Z3 Pending Approval, Z5 Field Work Completed, Z6 Regulatory Review, Z7 Awaiting Third Party",
 "S163": "ZA Standard, ZF Field, ZR Regulatory", "S164": "Processor, Service & Support Team, Account, Contact", "S165": "Colours Immediate / Urgent / Normal / Low",
 "S166": "SL-STD, SL-FIN, SL-FLD, SL-URG (24×7), SL-REG", "S167": "Case type × category × priority", "S168": "Supervisors / key-account handlers only",
 "S169": "Case type, category, division, language, account class → service unit", "S170": "Form per case type / category (water quality, backflow, claims)",
 "S171": "Phone, E-mail, Portal, Walk-in, Letter, S/4 event", "S172": "Actions used in case flows", "S173": "Shared range or per type (decision)", "S174": "Not used",
 "S175": "Monitor e-mail / event case creation daily",
 "S179": "Default MTA or City SMTP (decision; 8,000 / 24 h limit)", "S180": "City SMTP if chosen", "S181": "One channel per mailbox, case type per channel",
 "S182": "Acknowledgement, status, resolution, approval, signatures", "S183": "Confirm in tenant",
 "S184": "Create activity inbound + outbound; open Agent Desktop", "S185": "Provider, URL, channels Phone (+ Chat / SMS if used)", "S186": "Case, e-mail, phone, move, payment events",
 "S187": "ANI, Custom_1 contract account, Custom_2 IVR intent, Custom_3 auth flag, recording ID",
 "S188": "Visibility for Account, Individual Customer, Case", "S189": "Four catalogs ≤4 levels", "S190": "Per knowledge decision (4.11)",
 "S191": "Not used", "S192": "Not used", "S193": "Off (beta)",
 "S194": "Water quality, backflow, claims intake forms", "S195": "Regulatory, Field, Claims", "S196": "Only if form data goes to S/4",
 "S203": "If used: types mapped to S/4", "S204": "If used: mapped", "S205": "If used: mapped", "S206": "If used", "S207": "If used", "S208": "If used: mapped", "S209": "If used",
 "S220": "Default subject / contact behaviour", "S221": "Callback, Follow-up, Document check", "S222": "Default", "S223": "Default",
 "S228": "Default", "S229": "Optional", "S230": "Mon–Fri business hours; 24×7 for SL-URG", "S231": "City holiday calendar", "S232": "City holidays per year",
 "S233": "Resolved, Case created, Callback required, Transferred, Abandoned", "S234": "Default", "S235": "Default (only if chat)",
 "S236": "ZWLK, ZPAY, ZVID (if used)",
 "S314": "Meter reading table on; import code lists (ISU_C4C_V2_CODE_LIST_MAPPING)", "S315": "Create CAs in move / transfer only (decision)", "S316": "Unhide Locks tab; lock reasons imported",
 "S317": "Installment plans, promise to pay, budget billing plan", "S318": "Reverse enabled for agreed transactions; manual posting for billing role", "S319": "Locks tab unhidden",
 "S320": "Deposit reasons / waiver reasons from S/4", "S321": "AMI ping / reconnect for AMI meters", "S322": "Date threshold, defaults, T&C (sheet 'General & Move')", "S323": "Not used",
}
EXTRA = {  # cards not in the v1.19 settings list
 "Agent Inbox": [("Agent Inbox", "System Settings › Agent Inbox › Assignments", "Cases, Tasks, Service Orders on; Service Quotes off", "Personal list, not team queues; only items assigned after configuration appear (4.8.3)")],
 "Financial Services Delivery": [("Financial Services Delivery", "Settings › Financial Services Delivery", "Not configured", "Industry function for banking / insurance")],
 "Service Contract": [("Service Contract", "Settings › Service Contract", "Not configured", "Entitlement contracts for equipment service")],
}
GEN_MOVE = {  # option -> project proposal
 "Meter Reading Table": "On", "Reconnect Terms & Conditions": "On (AMI meters with remote reconnect)", "Point of Delivery (POD)": "Off unless PODs are replicated (confirm)",
 "Date Threshold": "−30 / +60 days (confirm in BPD-02)", "Address Type": "Premise address", "Country/Region": "United States", "Currency": "USD",
 "Contract Account": "New account (existing for transfers)", "Service": "On", "Security Deposit": "On (deposit policy per BPD-02)", "Alerts": "On",
 "Terms text": "Client service terms text (to be supplied by the client's legal / customer service team)",
}
TESTS = [
 ("Company / Users", "CSR logs on with SSO; opens a case of another team", "SSO works; case editable (all-cases access)"),
 ("System Preferences", "Open the S/4 owner-allocation mashup", "Loads (host in CSP)"),
 ("Change Project", "Transport a sprint project DEV → TEST", "Items active in TEST; non-transported items re-keyed from the checklist"),
 ("Integration", "Replicate a BP / contract account from S/4; run a financials lookup", "Record in SC V2; synchronous data shown; no message errors"),
 ("Global Search", "Search by contract account number and premise address", "Customer / premise found"),
 ("Business Alerts", "Open a customer with a medical certificate on file", "Alert shown in Agent Desktop"),
 ("Duplicate Check", "Create an individual customer matching an existing one", "Possible duplicate shown"),
 ("Cases", "Create one case of each type", "Right schema, catalog, service level, team"),
 ("Calendar", "Case created Friday 16:00 with SL-STD", "Due date skips weekend and City holidays"),
 ("Emails", "E-mail to each mailbox", "Case of the right type; acknowledgement sent"),
 ("Agent Desktop", "Inbound call with IVR contract account", "Customer opened; phone activity created"),
 ("Data Protection", "Run data disclosure for a test individual customer", "Report lists SC V2 personal data"),
 ("Tenant Configuration", "PRD after go-live: set Tenant Go-Live", "Date saved; banner removed"),
 ("Not-relevant cards", "Check that Territories, Visits, Promotions, Sales Contracts, Customer Returns, Installed Bases … are not used in roles / work centers", "Not visible to agents"),
]

HDR = PatternFill("solid", fgColor="0B3D91")
YEL = PatternFill("solid", fgColor="FFFFE0")
FILL = {IN: "E2EFDA", PART: "FFF2CC", DEC: "FCE4D6", NO: "EDEDED"}
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def sheet(wb, title, headers, rows, widths, yellow=(), status_col=None, after=None):
    ws = wb.create_sheet(title, index=wb.sheetnames.index(after) + 1 if after else None)
    ws.append(headers)
    for r in rows:
        ws.append(list(r))
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    for row in ws.iter_rows():
        for cell in row:
            cell.border = BOX
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if cell.row == 1:
                cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
                cell.fill = HDR
            else:
                cell.font = Font(name="Arial", size=9)
                if cell.column in yellow:
                    cell.fill = YEL
                if status_col and cell.column == status_col and cell.value in FILL:
                    cell.fill = PatternFill("solid", fgColor=FILL[cell.value])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def main():
    ref = list(openpyxl.load_workbook(REF, read_only=True)["All Settings"].iter_rows(values_only=True))
    by_card = {}
    for r in ref[1:]:
        if r[0]:
            by_card.setdefault(r[2], []).append(r)
    shutil.copyfile(SRC, DST)
    wb = openpyxl.load_workbook(DST)
    path = lambda p: (p or "").replace("User Menu > Settings > All Settings > ", "Settings › ").replace(" > ", " › ")

    card_rows, set_rows = [], []
    for i, (dom, name, wbname, app, why, uc, cfg, ref_sec) in enumerate(CARDS, 1):
        items = by_card.get(wbname, []) if wbname else []
        names = "; ".join(r[3] for r in items) if items else "; ".join(x[0] for x in EXTRA.get(name, []))
        card_rows.append([i, dom, name, app, why, uc, cfg, names, ref_sec, "", ""])
        for r in items:
            v = VAL.get(r[0])
            rel = "Yes" if v and app != NO and not v.startswith(("Not used", "Not ", "Off")) else ("Decision" if app == DEC else "No")
            if v is None:
                v = "Not configured – card not relevant" if app == NO else "Not used (sales / not applicable)"
            set_rows.append([r[0], name, r[3], path(r[4]), app, rel, v, re.sub(r"\s+", " ", str(r[9] or "")).strip(" -"), ref_sec, "", ""])
        for nm, p, v, note in EXTRA.get(name, []):
            set_rows.append(["–", name, nm, p, app, "Decision" if app == DEC else "No", v, note, ref_sec, "", ""])

    sheet(wb, "Settings Cards",
          ["#", "Domain", "Card", "Applicability", "Why / why not", "Use cases", "Configuration (proposal)", "Settings on the card", "Guide v1.4", "Client decision", "Status"],
          card_rows, [4, 16, 22, 12, 42, 40, 60, 40, 12, 24, 10], yellow=(10, 11), status_col=4, after="Read Me")
    sheet(wb, "Card Settings",
          ["ID", "Card", "Setting", "Path", "Card applicability", "Configure?", "Proposed configuration", "SAP rule / limit", "Guide v1.4", "Client value", "Done?"],
          set_rows, [6, 20, 26, 34, 12, 10, 48, 48, 10, 24, 8], yellow=(10, 11), status_col=5, after="Settings Cards")

    g = wb["General & Move"]
    g.insert_cols(5)
    g["E1"] = "Project proposal"
    g["E1"].font, g["E1"].fill, g["E1"].border = Font(name="Arial", size=10, bold=True, color="FFFFFF"), HDR, BOX
    g.column_dimensions["E"].width, g.column_dimensions["F"].width, g.column_dimensions["G"].width = 34, 30, 10
    for row in range(2, g.max_row + 1):
        c = g.cell(row, 5, GEN_MOVE.get(g.cell(row, 2).value, ""))
        c.font, c.border, c.alignment = Font(name="Arial", size=9), BOX, Alignment(wrap_text=True, vertical="top")

    t = wb["Tests"]
    n = max((c for c in (t.cell(r, 1).value for r in range(2, t.max_row + 1)) if isinstance(c, int)), default=0)
    for k, (area, step, exp) in enumerate(TESTS, n + 1):
        t.append([k, area, step, exp, None, None, None])
        for cell in t[t.max_row]:
            cell.font, cell.border, cell.alignment = Font(name="Arial", size=9), BOX, Alignment(wrap_text=True, vertical="top")
            if cell.column >= 5:
                cell.fill = YEL
    t.auto_filter.ref = t.dimensions

    rm = wb["Read Me"]
    rm["B2"] = "1.2 · 2026-12-10"
    for k, v in [("Settings Cards", "All System Settings cards reviewed: applicability (In scope / Partial / Decision / Not relevant), reason, use cases, proposed configuration, guide section."),
                 ("Card Settings", "Every setting on those cards (System Settings Configuration Workbook v1.19): path, SAP rule, proposed configuration; record the client value in the yellow columns."),
                 ("Changes in 1.2", "New sheets Settings Cards and Card Settings; 'Project proposal' column in General & Move; card-level tests 12+ in Tests. Proposals follow Configuration Guide v1.4 and remain subject to the BPD workshops.")]:
        rm.append([k, v])
        for cell in rm[rm.max_row]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        rm[f"A{rm.max_row}"].font = Font(name="Arial", size=10, bold=True)
    wb.save(DST)
    cnt = {}
    for r in card_rows:
        cnt[r[3]] = cnt.get(r[3], 0) + 1
    print(DST, len(card_rows), "cards", len(set_rows), "settings", cnt)


if __name__ == "__main__":
    main()
