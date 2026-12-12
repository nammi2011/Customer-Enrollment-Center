# -*- coding: utf-8 -*-
"""NNWW - SCv2 Security, Roles and Identity Design.

SAP facts: Solution Guide for SAP Service Cloud Version 2 (Jan 2026) ch.13 Users and Control, ch.47
Integration, ch.42 Data Administration; Add-On for Utilities (audit log, no principal propagation);
SCv2 Utilities Integration with S/4HANA. NNWW requirements: RFP §2.2.7, City IT Standards.

Usage: python build_nnww_scv2_security_roles_design.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as _AL; _AL.hook_saves()  # SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Security_Roles_Design_v1.2.docx")

ROLES = [
    # id, name, who, restriction, est. users
    ("Z_CSR", "Customer service representative", "Contact-center agents, walk-in counter", "Customers: read all. Cases: My Service Organization, write all (a call-back note is a write) – confirm in BPD-12", "[x]"),
    ("Z_SUPERVISOR", "Customer service supervisor", "Team leads, supervisors", "Cases: My Service Organization; reassignment; approvals per §3.3", "[x]"),
    ("Z_BILLING", "Billing specialist", "Billing team", "Cases: read My Service Organization, write own org unit (Billing)", "[x]"),
    ("Z_COLLECTIONS", "Credit & collections specialist", "Collections team", "Cases: read My Service Organization, write own org unit (Credit & Collections)", "[x]"),
    ("Z_METERING", "Metering specialist", "Metering team (AMI data in Sentryx / S/4 – opened by link)", "Cases: read My Service Organization, write own org unit (Metering & AMI)", "[x]"),
    ("Z_FIELD_DISPATCH", "Field services dispatcher", "Field Services Dispatch", "Cases: read My Service Organization, write own org unit", "[x]"),
    ("Z_WATER_QUALITY", "Water quality specialist", "Water Quality", "As above", "[x]"),
    ("Z_CROSS_CONNECTION", "Cross-connection / backflow specialist", "Cross-Connection Control (proposed as its own role – own default case type and mailbox)", "As above", "[x]"),
    ("Z_NEW_SERVICE", "New service specialist", "Engineering / New Service", "As above", "[x]"),
    ("Z_ADMIN", "SCv2 business administrator", "NNWW CRM administrators", "Admin switch; no business transactions in PRD", "[2–3]"),
    ("Z_INTEGRATION_ADMIN", "Integration administrator", "NNWW IT / integrator support", "Integration apps only (communication systems, monitoring, value mapping)", "[2–3]"),
]
# function x role: C create, R read, U update, A approve, — none
MATRIX_COLS = ["Z_CSR", "Z_SUPERVISOR", "Z_BILLING", "Z_COLLECTIONS", "Z_METERING", "Z_FIELD", "Z_ADMIN"]
MATRIX = [
    ("Customer master (BP, contacts, relationships)", "CRU", "CRU", "RU", "R", "R", "R", "R"),
    ("Landlord Z01 / authorised party Z02 relationships", "CRU", "CRU", "R", "R", "—", "—", "R"),
    ("Identification data (masked)", "CRU", "RU", "R", "R", "—", "—", "—"),
    ("Contract account settings (invoice delivery, address)", "RU", "RU", "RU", "RU", "R", "R", "R"),
    ("Bank data / ACH", "CRU", "CRU", "RU", "RU", "—", "—", "—"),
    ("Locks and billing blocks (CSR sees the alert, not the Locks tab)", "—", "R", "CRU", "CRU", "—", "—", "—"),
    ("Move-in / move-out / transfer", "C", "CU", "C", "R", "R", "R", "R"),
    ("Move reversal / date change", "C", "CU", "CU", "—", "—", "—", "—"),
    ("Payments, promise to pay, instalment plans", "C", "CU", "C", "CU", "—", "—", "—"),
    ("Budget billing", "C", "CU", "CU", "C", "—", "—", "—"),
    ("Invoice reversal / rebill", "—", "R", "CU", "—", "—", "—", "—"),
    ("Manual posting / credit (request)", "—", "C", "C", "C", "—", "—", "—"),
    ("Manual posting / credit (approve)", "—", "A", "A (other user)", "A (other user)", "—", "—", "—"),
    ("Security deposit release / waiver", "C (request)", "C", "C", "C; A (credit supervisor)", "—", "—", "—"),
    ("Meter reads and usage (S/4 data, read live)", "R", "R", "R", "R", "R", "R", "—"),
    ("Sentryx by link (AMI – outside SvC, read-only)", "R", "R", "R", "R", "R", "R", "—"),
    ("Cases – own team's case types (§3.2)", "CRU", "CRU", "CRU", "CRU", "CRU", "CRU", "R"),
    ("Cases – other teams (proposal, BPD-12)", "CRU", "CRU", "R", "R", "R", "R", "R"),
    ("ZADJ adjustment approval (amount bands)", "—", "A", "A (other user)", "—", "—", "—", "—"),
    ("ZCOL medical hold approval (C&C lead)", "—", "—", "—", "A (other user)", "—", "—", "—"),
    ("ZCMP complaint response approval (CS manager)", "—", "A", "—", "—", "—", "—", "—"),
    ("ZBPM back-office exception (created by S/4 events, D4)", "R", "RU", "RU", "RU", "R", "R", "—"),
    ("Service orders", "C", "CU", "R", "R", "CU", "CU", "R"),
    ("Letter request", "C", "C", "C", "C", "C", "C", "—"),
    ("BPEM exceptions in S/4 (view, notes)", "R", "R", "CU", "CU", "CU", "R", "—"),
    ("Analytics stories", "—", "R", "R", "R", "R", "R", "R"),
    ("Configuration / extensibility", "—", "—", "—", "—", "—", "—", "CRU"),
]
SOD = [
    ("Manual posting / credit", "Requester cannot approve own request", "Standard FI-CA dual control first; approval from a case by SAP Build Process Automation only if D9 is agreed – approver ≠ requester"),
    ("Adjustment cases (ZADJ)", "Case processor cannot approve own adjustment", "SvC approval step by amount band (§3.3); approver ≠ processor – if the manager of the processor is also the processor, use a named approver; auto-submitted and locked while awaiting approval (Z3)"),
    ("Medical hold (ZCOL)", "Collections specialist cannot approve own medical-hold request", "SvC approval step; approver ≠ requester; case locked while awaiting approval"),
    ("Complaint response (ZCMP)", "Response sent only after approval by the Customer Service manager", "Response approval with manual submit"),
    ("Locks", "CSR cannot set or remove dunning / disconnection locks", "Locks tab and service only in Z_BILLING / Z_COLLECTIONS"),
    ("Bank data", "Bank-data change and payment posting by the same user are logged and reviewed", "Monthly report of bank-data changes"),
    ("Administration", "Administrators do not process customer transactions in PRD", "Z_ADMIN without business services in PRD"),
    ("Integration", "Integration administrators cannot change business data", "Integration apps only"),
    ("User management", "User and role administration separated from business roles", "Role / user services only in Z_ADMIN; changes via ticket"),
]
TECH = [
    ("SCv2 ↔ Cloud Integration (utilities)", "Communication system per S/4 business system; inbound certificate; outbound client certificate / OAuth", "Communication user (auto-created) limited to its scenario"),
    ("Cloud Integration → S/4", "X.509 or basic (CPI security material) via Cloud Connector; resource /sap/bc/srt/ and /sap/opu/odata/", "S/4 technical user with only the isu_c4c_v2 / service-order / BP APIs"),
    ("S/4 → Cloud Integration (replication)", "SOAMANAGER logical ports with X.509; SAP RM", "Outbound only"),
    ("Service orders", "Technical role on serviceOrderService (read), API user; S/4 technical user for API_SERVICE_ORDER_SRV / API_BUSINESS_PARTNER", "Per SAP integration guide"),
    ("SEW portal and Zoom IVR", "Integrate with S/4, outside SvC – secured by the S/4 programme", "No SvC API is exposed to SEW or the IVR"),
    ("Zoom Contact Center (delivered adapter; D8 only if none)", "Provider domain in Content Security Policy; tokens from the vendor", "No card or sensitive data in CAD fields"),
    ("S/4 events to SvC (D4) and Cityworks (D5)", "Integration Suite flows with certificate / OAuth; SvC communication user per flow", "D4: create ZBPM and ZMOV cases, update the cases it created, timeline events. D5: work-order field, status and timeline of existing cases"),
    ("S/4 alert logic (G12)", "Read through the utilities integration", "Read-only; alerts show codes, never medical detail"),
    ("PCI payment page (G11 optional)", "Link (or embedded page if G11 is agreed) to the SEW hosted page", "No card data passes through SvC"),
    ("Knowledge base (Work Zone)", "OAuth 2.0 SAML bearer assertion; CA-signed certificate", "User name / e-mail identical in both systems"),
    ("Sentryx by link", "External Link with single sign-on; AMI / MDM integrates with S/4, outside SvC", "No API call from SvC; no AMI command"),
]
CONTROLS = [
    ("RFP §2.2.7", "Least privilege and segregation of duties", "Role design (§3), SoD rules (§5), restriction rules"),
    ("RFP §2.2.7", "Security review of all custom developments, integrations and external touchpoints, incl. penetration testing", "Security test phase in Test Strategy; code / iFlow review per development"),
    ("RFP §2.2.7", "Encryption of customer data", "TLS 1.2+ in transit; SAP-managed encryption at rest; encrypted staging for migration"),
    ("RFP §2.2.7", "SOC 2 report", "SAP SOC 2 reports for SCv2 / BTP requested via SAP Trust Center"),
    ("City IT Standards", "Unique usernames; Active Directory integration preferred", "One business user per employee; IAS federated to City AD / Entra ID"),
    ("City IT Standards", "PII encrypted at rest and in transit; audit logging", "See §7 and §8"),
    ("PCI DSS", "No cardholder data in SAP systems", "Agent card payments only in the SEW hosted PCI page – by link, embedded only if G11 is agreed"),
]
AUDIT = [
    ("SCv2 audit logs, changes, deletions", "User actions and data changes in SCv2 (retention 14 months)", "SG ch.43 Logs and Changes"),
    ("ISU_C4C_V2_AUDIT (view ISU_C4C_V2_ADT_V)", "SCv2-initiated changes in S/4 with the SCv2 user (no principal propagation – S/4 change documents show the technical user)", "AO audit log"),
    ("S/4 change documents", "Changes to BP, contract account, locks, documents", "Standard"),
    ("Cloud Integration message monitoring", "Integration payload and status (retention per tenant settings)", "Integration Suite"),
    ("Integration Suite monitoring of D4 / D5 flows", "S/4 events to the timeline and to ZBPM / ZMOV cases; Cityworks work-order numbers", "Integration Suite"),
    ("IAS logs", "Logons, failed logons", "SAP Cloud Identity Services"),
]
LIFECYCLE = [
    ("Joiner", "HR / manager request → IAS / City directory group → SCv2 business user and role (SCIM provisioning or admin)", "Same day"),
    ("Mover", "Role change on transfer; old role removed", "Same day"),
    ("Leaver", "Disable in City directory → SSO blocked immediately; SCv2 user locked and roles removed", "Day of leaving"),
    ("Access review", "Quarterly review of role assignments by process owners; semi-annual review of admin and integration users", "Quarterly"),
    ("Emergency access", "Time-bound admin access by ticket with logging and post-review", "As needed"),
]

# v1.2: roles by BPD (Configuration Guide v1.4: default case type by role, routing to nine queues, mailboxes, approvals)
QUEUE_ROLE = {"CSC": "Z_CSR", "Billing": "Z_BILLING", "Credit & Collections": "Z_COLLECTIONS", "Metering & AMI": "Z_METERING", "Field Services Dispatch": "Z_FIELD_DISPATCH",
              "Engineering / New Service": "Z_NEW_SERVICE", "Water Quality": "Z_WATER_QUALITY", "Cross-Connection": "Z_CROSS_CONNECTION", "Supervisors": "Z_SUPERVISOR"}
ROLE_BPD = [  # Configuration Guide v1.4 §5.0.0QA (default case type) and §5.0.0SA (unit matrix)
    ("Z_CSR", "ZBIL", "All except ZBPM", "CSC", "customerservice@, billing@, waterquality@", "BPD-01 to BPD-08"),
    ("Z_SUPERVISOR", "ZCMP", "ZCMP; reassigns all", "Supervisors", "As Z_CSR", "BPD-03"),
    ("Z_BILLING", "ZADJ", "ZHBL, ZADJ, ZBIL; works ZBPM", "Billing", "billing@", "BPD-04, BPD-03"),
    ("Z_COLLECTIONS", "ZCOL", "ZPAY, ZCOL, ZTPJ; works ZBPM", "Credit & Collections", "collections@ (restricted)", "BPD-05"),
    ("Z_METERING", "ZFLD", "ZMTR, ZFLD", "Metering & AMI", "–", "BPD-06"),
    ("Z_FIELD_DISPATCH", "ZFLD", "ZFLD, ZINC", "Field Services Dispatch", "–", "BPD-06"),
    ("Z_NEW_SERVICE", "ZNSV", "ZNSV", "Engineering / New Service", "newservice@ (optional)", "BPD-06"),
    ("Z_WATER_QUALITY", "ZWQL", "ZWQL", "Water Quality", "waterquality@", "BPD-07"),
    ("Z_CROSS_CONNECTION", "ZBKF", "ZBKF", "Cross-Connection Control", "backflow@", "BPD-07"),
]
APPROVALS = [  # Configuration Guide v1.4 §5.0.0D – proposal, confirmed in BPD-03 / BPD-04
    ("Adjustment", "ZADJ", "≤ $100 / $100–$1,000 / > $1,000 (Run All Steps on)", "Team lead (manager of processor) / billing supervisor / billing manager", "Auto-submitted; locked"),
    ("Disconnection hold", "ZCOL", "Medical reason, or hold end date more than 30 days ahead", "Credit & Collections lead", "Auto-submitted; locked"),
    ("Fee waiver", "ZCOL / ZADJ", "Any amount", "Credit & Collections supervisor", "Approval step"),
    ("Deposit waiver", "ZMOV / ZACC", "Any amount", "Credit supervisor", "Approval step"),
    ("Formal complaint response", "ZCMP", "Before the response letter", "Customer Service manager (+ Legal if needed)", "Submitted manually"),
    ("Backdated move beyond limit", "ZMOV", "Move date more than n days in the past (n per BPD-02)", "Customer Service back-office lead", "Approval step"),
]
_queues = {v[3].split(" (")[0].split(" → ")[-1] for v in _AL.CASE_TYPES.values()}
assert _queues <= set(QUEUE_ROLE), _queues - set(QUEUE_ROLE)
assert len(QUEUE_ROLE) == 9
assert set(QUEUE_ROLE.values()) == {x[0] for x in ROLE_BPD} <= {x[0] for x in ROLES}

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Security and Roles Design", "v1.2  |  11 December 2026")
D.title("Security, Roles and Identity Design", "SAP Service Cloud V2 front office – identity, business roles, authorisations, segregation of duties, integration security, data protection and audit",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Security, Roles and Identity Design v1.2 – for approval by NNWW IT Security and Customer Service"],
    ["Basis", "RFP §2.2.7; City IT Standards; Solution Design v1.2; Configuration Guide v1.4 (BPD decisions, §2.4 roles); BPD Catalogue v1.5; Development Register v1.0 (D1–D9, G10–G12); Test Strategy v1.2; SAP SCv2 Solution Guide ch.13, 42, 43, 47; SCv2 Add-On for Utilities"],
    ["Change in v1.2", "Aligned with the latest BPD details: roles by default case type, case types, queue and mailbox (§3.2); the field role split into four; approval matrix (§3.3) with SoD; case access, landlord Z01 / authorised party Z02 and sensitive-document rules (§4.1); AMI actions removed (AMI / MDM outside SvC – Sentryx read-only by link); SEW portal and IVR secured by the S/4 programme; D4 / D5 / G12 / G11 / D8 connections; tests per BPD"],
], [1.5, 5.5], size=8.5)

D.h("1. Principles", 1)
for lead, txt in [
    ("Single identity.", "Every user signs on with their City identity through SAP Cloud Identity Services (IAS); no local passwords in production."),
    ("Least privilege by role.", "Business roles grant only the services and apps a job needs; write access is restricted by organisational unit."),
    ("Segregation of duties.", "Requesting and approving financial changes are separated; administrators do not transact."),
    ("Data minimisation.", "SCv2 stores only replicated identifying data; financial and utilities data is read live from S/4; no card data anywhere in SAP."),
    ("Traceability.", "Every change is attributable to a named user in SCv2 and, for S/4 changes from SCv2, in ISU_C4C_V2_AUDIT."),
]:
    D.bullet(txt, lead)

D.h("2. Identity and Authentication", 1)
D.table(["#", "Activity", "Design"], [
    ["1", "Identity provider", "SAP Cloud Identity Services (IAS) federated to City Active Directory / Entra ID; SAML 2.0 trust with SCv2 (subject = e-mail); SCv2 IdP set Active and Default"],
    ["2", "Single sign-on scope", "SCv2, SAP Build Work Zone, S/4 Fiori apps (deep links), SAP Analytics Cloud, knowledge base"],
    ["3", "Multi-factor authentication", "Enforced by City identity policy at IAS / Entra ID"],
    ["4", "User provisioning", "Decision: SCIM provisioning from IAS (irreversible once enabled – decide before any local users exist) or admin-created business users"],
    ["5", "Password policy", "Fallback only (SCv2 Security Policies aligned with City standard); password logon only for one break-glass administrator held by NNWW IT, for an identity-provider outage"],
    ["6", "Session", "Auto sign-out 1 hour (per role if needed); CSRF mode Strict"],
    ["7", "Certificate renewal", "IdP certificate renewal planned 20 days ahead (SCv2 warning); coordinated metadata exchange"],
], [0.3, 1.8, 4.9], size=7.8)

D.h("3. Business Roles", 1)
D.table(["Role", "Name", "Users", "Restriction", "Est. users"], [list(r) for r in ROLES], [1.3, 1.6, 1.9, 1.7, 0.5], size=7.6)
D.body("SCv2 applies the most permissive of a user's roles, so roles are designed to be combined only where intended (e.g., Z_SUPERVISOR replaces Z_CSR rather than adding to it). Licence note: the Bill of Materials includes 50 SCv2 users – back-office users who only need S/4 apps get S/4 roles, not SCv2 roles.")
D.h("3.1 Business services per role (core)", 2)
D.table(["Service group", "Business services", "Roles"], [
    ["Utilities", "sap.crm.service.contractAccountService, financialsService, moveIntegrationService, premiseService, commonIntegrationService", "All business roles (write scope per matrix)"],
    ["Customer", "Account, Individual Customer, Contact, Customer Insights, Alerts", "All business roles"],
    ["Service", "Case, Service Order (S/4HANA), Knowledge Base, Phone Call, E-mail, Timeline", "All business roles"],
    ["Analytics", "analyticsUserStoriesService", "Z_SUPERVISOR and team leads"],
    ["Administration", "Users, Roles, Extensibility, Change Project, Feature Activation Hub", "Z_ADMIN"],
    ["Integration", "adminService, data-connector services, valueMappingService, externalIdMappingService, message / event monitoring", "Z_INTEGRATION_ADMIN"],
], [1.3, 3.8, 1.9], size=7.6)
D.body("Business roles are not moved by change projects: create them in each tenant before page layouts and assignment rules are transported, then compare TEST with PRD.")
D.body("Exact service technical names are verified in the tenant during build (SAP documentation differs for the service-order service).")

D.h("3.2 Roles by BPD: case types, queues and mailboxes", 2)
D.body("From Configuration Guide v1.4 §5.0.0QA and §5.0.0SA. The role default only pre-selects a case type; the agent still chooses the right one. Routing rule tables send each case to one of the nine service-unit queues; staff trained for two teams get a secondary org unit. ZBPM is created by S/4 events (D4), never by agents.")
D.table(["Role", "Default case type", "Case types", "Queue (service unit)", "Mailboxes", "BPDs"], [list(x) for x in ROLE_BPD], [1.55, 0.75, 1.45, 1.3, 1.25, 0.7], size=7.2)
D.h("3.3 Approvals", 2)
D.body("Proposal from Configuration Guide v1.4 §5.0.0D; amounts and approvers are confirmed in BPD-03 and BPD-04. The approval only authorises – the back office then posts in S/4. Automatic Approval stays off for money. Approvers need the Case service, read access to the case and write access to its notes.")
D.table(["Process", "Case type", "Condition", "Approver", "Submission"], [list(x) for x in APPROVALS], [1.3, 0.8, 1.9, 2.0, 1.0], size=7.4)

D.h("4. Authorisation Matrix", 1)
D.body("C create, R read, U update, A approve, — no access. Columns: CSR = Z_CSR, SUPV = Z_SUPERVISOR, BILL = Z_BILLING, COLL = Z_COLLECTIONS, METR = Z_METERING, FIELD = Z_FIELD_DISPATCH, Z_WATER_QUALITY, Z_CROSS_CONNECTION and Z_NEW_SERVICE, ADMIN = Z_ADMIN.")
D.table(["Function", "CSR", "SUPV", "BILL", "COLL", "METR", "FIELD", "ADMIN"], [list(m) for m in MATRIX], [2.2, 0.62, 0.72, 0.62, 0.72, 0.62, 0.62, 0.6], size=7)
D.h("4.1 Field- and data-level controls", 2)
for lead, txt in [
    ("Page layouts and dynamic property rules:", "role-based layouts; sensitive fields (critical-need reason, identification) hidden or read-only for roles that don't need them."),
    ("Case access:", "case types can be created by the whole service organization, except ZBPM (Billing, Credit & Collections and the integration user) and the template type (administrators only). Write access is limited by org unit, not by case type; if a user has two roles, the more permissive one applies."),
    ("Code-list restrictions:", "status, priority (Immediate / Urgent / Normal / Low) and category values per case type; third-party agency Z03 only on ZTPJ / ZCMP / ZWQL and contractor Z04 only on ZBKF / ZNSV / ZFLD."),
    ("Authorised party Z02:", "the agent checks identity and authority on every contact; automatic e-mails go to the customer, Z01 and Z03 only – never to Z02."),
    ("Masking:", "bank accounts shown with last 4 digits (standard); identification numbers masked; no full SSN stored."),
    ("Alerts:", "A01 critical need is shown to CSR, Collections and Billing as a code, never medical detail; alerts A01–A08 come from S/4 (G12), A09–A12 from SvC."),
    ("Attachments:", "MIME allow-list; password-protected uploads disabled; ownership proof (ZOWN) for the back office. Anyone who can open a case can open its attachments, and the standard rules cannot restrict by case category – so medical documents stay in the records system or S/4 and SvC holds only a flag and expiry date; no SSN, card, bank or driver's licence images. Death certificates (ZDTH) and bankruptcy orders (ZBNK) are attachment types on the case: whether the document or only a flag is kept is an open decision (§13)."),
    ("Mailboxes:", "collections@ visible only to Credit & Collections; billing@ and waterquality@ to their team and the CSC; backflow@ to Cross-Connection (channel organizations)."),
]:
    D.bullet(txt, lead)

D.h("5. Segregation of Duties", 1)
D.table(["Area", "Rule", "Control"], [list(s) for s in SOD], [1.5, 2.8, 2.7], size=7.8)

D.h("6. S/4HANA Roles for Front-Office Users", 1)
D.table(["SCv2 role", "S/4 access needed", "S/4 role (to be designed with S/4 security)"], [
    ["Z_CSR / Z_SUPERVISOR", "Fiori deep links: owner allocation (display), service-order list (display)", "Display-only front-office role"],
    ["Z_BILLING", "BPEM processing, implausible-read correction, rebill follow-up", "Billing back-office roles"],
    ["Z_COLLECTIONS", "Collections worklists, disconnection documents", "Collections back-office roles"],
    ["Z_METERING and the field roles", "Device, backflow (EAM), PM orders", "Metering / field roles"],
], [1.6, 3.0, 2.4], size=7.8)
D.body("SCv2 does not use principal propagation for the utilities integration: S/4 postings from SCv2 run under the integration user, and the SCv2 user is recorded in ISU_C4C_V2_AUDIT. S/4 authorisation therefore does not restrict SCv2 actions – SCv2 roles must enforce the rules in §4 and §5.")

D.h("7. Integration Security", 1)
D.table(["Connection", "Authentication", "Least-privilege rule"], [list(t) for t in TECH], [1.7, 3.1, 2.2], size=7.4)
for txt in [
    "No basic authentication in production for communication systems (SAP recommendation); certificates from the CAs listed in SAP Note 2801396.",
    "Certificate-expiry alerts in Cloud Integration; rotation runbook for the D4 / D5 flows, the contact-centre adapter and the S/4 connection (SEW, IVR and Sentryx certificates are owned by the S/4 programme).",
    "Integration users are technical users – never business users – and are excluded from interactive logon.",
]:
    D.bullet(txt)

D.h("8. Data Protection and Privacy", 1)
for lead, txt in [
    ("Personal data:", "names, addresses, contact details, identification (masked), bank details (masked) and interaction history; retention per City records policy; deletion / anonymisation on request where law allows."),
    ("Payment data:", "PCI – agents take card payments only in the SEW hosted page (by link; embedded only if G11 is agreed); no card data in SCv2, Integration Suite, S/4 or logs."),
    ("AI:", "generative AI runs on SAP AI Units; NNWW data is not used to train models; PII-removal exit applied to prompts; generated text reviewed by the agent."),
    ("Non-production:", "anonymised data in DEV / TEST / QAS; no real card data – SEW test cards only."),
    ("Migration:", "encrypted staging with named access; staging deleted after sign-off (Data Migration Design)."),
    ("Forms and business documents:", "SAP restricts them from holding personal data – forms capture technical facts only."),
]:
    D.bullet(txt, lead)

D.h("9. Audit and Monitoring", 1)
D.table(["Source", "What it records", "Reference"], [list(a) for a in AUDIT], [2.1, 3.3, 1.6], size=7.8)

D.h("10. User and Access Lifecycle", 1)
D.table(["Event", "Process", "Timing"], [list(l) for l in LIFECYCLE], [1.1, 4.6, 1.3], size=7.8)

D.h("11. Compliance Traceability", 1)
D.table(["Source", "Requirement", "How met"], [list(c) for c in CONTROLS], [1.2, 2.8, 3.0], size=7.6)

D.h("12. Security Testing", 1)
for txt in [
    "Role tests: each business role executes allowed and forbidden actions from the authorisation matrix (positive and negative).",
    "SoD tests: requester / approver separation for postings, adjustments and waivers.",
    "Role tests per BPD with the UAT Test Scripts v1.1: default case type by role and secondary queue (E2E-27); CSR can add a note to a billing case, Billing cannot edit a collections case; CSR cannot see the Locks tab (E2E-21); collections@ visible only to Credit & Collections (E2E-07).",
    "Approval tests: ZADJ by amount band, ZCOL medical hold (E2E-28) and ZCMP response (E2E-23) – approver ≠ requester; ZADJ and ZCOL cases locked while awaiting approval.",
    "Integration security tests: certificate / OAuth validation and rejected invalid credentials for the D4 / D5 flows and the contact-centre adapter.",
    "Penetration test of the external touchpoints in SvC scope (contact-centre integration, External Links) per RFP §2.2.7; SEW portal and IVR by the S/4 programme.",
    "PCI check: no card data in SCv2, Integration Suite payloads or logs during E2E-10.",
]:
    D.bullet(txt)

D.h("13. Open Decisions", 1)
D.table(["#", "Decision", "Owner"], [
    ["1", "SCIM provisioning vs. admin-created users (irreversible once SCIM is enabled)", "NNWW IT"],
    ["2", "Final role list, user counts per role and fit within 50 SCv2 licences", "NNWW Customer Service + IT"],
    ["3", "Approval thresholds and approvers (§3.3) for postings, adjustments, holds and waivers", "NNWW Finance"],
    ["4", "Retention periods for interactions, cases and attachments", "NNWW Records / Legal"],
    ["5", "Acceptance of ISU_C4C_V2_AUDIT as the attribution record for S/4 changes from SCv2", "NNWW Internal Audit"],
    ["6", "Write access: CSR on all cases, back office on own org unit only", "NNWW Customer Service (BPD-12)"],
    ["7", "ZTPJ owner (Credit & Collections – to be confirmed)", "NNWW Customer Service (BPD-05)"],
    ["8", "Death certificates and bankruptcy orders: keep the document on the case, or only a flag with the document in the records system", "NNWW Legal / Records (BPD-01)"],
    ["9", "Separate role for Cross-Connection, or combined with Water Quality", "NNWW Customer Service (BPD-07)"],
], [0.3, 4.9, 1.8], size=8)
D.save(OUT)
print(OUT)
