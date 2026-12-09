# v1.3 – apps per role, derived from the services of each role (App List of the business role)
import json, re
import rm_data as D

cat = {o["tid"]: o for o in json.load(open("svc_cat.json", encoding="utf-8"))}
pdf = json.load(open("pdf_apps.json", encoding="utf-8"))
PDF_APPS = set()
for e in pdf:
    for a in re.split(r"(?=sap\.crm\.)", e["app"]):
        a = a.strip()
        if a.startswith("sap.crm.") and len(a) >= 25:
            PDF_APPS.add(a)
SETTINGS_APPS = {"emailMtaConfig", "emailMonitor", "idPSetupUI", "iamConfiguration", "dataConnectorConfigApp", "communicationSystemsApp", "monitoringApp",
                 "eventMonitoringApp", "valuemappingApp", "flex", "codeListRestrictionsUi", "pageLayouts", "assignmentRules", "languageAdaptation", "whereUsed",
                 "partySchemeApp", "externalidmappingApp", "mlScenarioMngmntAdmin", "mlScenarioMngmntGenAIAdmin", "shelladmin", "workflowAdmin", "dataimpex",
                 "userAdmin", "roleAdmin", "commonadminui", "pageLayouts", "assignmentRules", "flex", "mashupAuthoring", "mashupDemo", "flexMashupConfigAdmin"}

def full_id(tid, app):
    m = re.match(r"sap\.crm\.(md\.)?service\.(\w+)", tid)
    return f"sap.crm.{m.group(1) or ''}{m.group(2).lower()}.uiapp.{app}"

def app_type(a):
    return "Admin" if "admin" in a.lower() or a in SETTINGS_APPS else "Business"

def check(fid):
    return "SAP guide" if any(fid.startswith(p) or p.startswith(fid) for p in PDF_APPS) else "Naming convention"

def apps(tid):
    raw = cat.get(tid, {}).get("apps", "").replace("(SAP spelling)", "").strip()
    return [(a, full_id(tid, a), app_type(a), check(full_id(tid, a))) for a in [x.strip() for x in raw.split(",") if x.strip()]]

# services added in v1.3 (Business Services and App List v1.1, section 5) – access derived from a related matrix service
EXTRA = [  # key, name, technical ID, derive-from key (or None = admin only), rule text
    ("POD", "Point of Delivery", "sap.crm.service.pointOfDeliveryService", "PREM", "Read wherever the role has Premise (tab on the premise, no own app)."),
    ("FCC", "Financial Customer Care", "sap.crm.service.financialCustomerCareService", "FIN", "Same access as Financials (FI-CA overview, no own app)."),
    ("CON", "Contacts", "sap.crm.md.service.contactPersonService", "ACC", "Same access as Accounts (contacts of commercial customers)."),
    ("CTYPE", "Case Type", "sap.crm.service.caseTypeService", None, "Administrator / key user only – maintains the utilities case types."),
    ("DCON", "Data Connector", "sap.crm.service.dataConnectorService", None, "Administrator only – communication systems, configurations, Message Monitoring."),
    ("VMAP", "Value Mapping", "sap.crm.service.valueMappingService", None, "Administrator only – code list value mapping with S/4HANA."),
    ("XID", "External ID Mapping", "sap.crm.service.externalIdMappingService", None, "Administrator only – S/4HANA ID mapping for customers, premises, contract accounts."),
    ("UADM", "Utilities Admin Settings", "sap.crm.service.commonIntegrationService", None, "Administrator only – Utilities card in System Settings (Admin switch on)."),
    ("USR", "User Settings", "sap.crm.service.userService", None, "Administrator only – business users and role assignment."),
    ("ROLE", "Roles", "sap.crm.service.roleService", None, "Administrator only – business roles (roleAdmin)."),
    ("PLAY", "Page Layouts and Assignment Rules", "sap.crm.service.pageLayoutService", None, "Administrator only – page layouts and assignment rules (5.7 / 5.8)."),
    ("EXTS", "Extensibility and Flexibility", "sap.crm.service.extensibilityService", None, "Administrator only – Extensibility Administration, adaptation (flex), custom logic (5.9)."),
    ("CCL", "Custom Code List", "sap.crm.service.customCodeListService", None, "Administrator only – custom code lists (5.9)."),
    ("CLR", "Code List Restrictions", "sap.crm.service.codeListRestrictionService", None, "Administrator only – code list restrictions (5.9)."),
    ("MASH", "Mashups", "sap.crm.service.mashupService", None, "Administrator (authoring); business roles that display mashups need it too – decision EXT-D01 (5.9)."),
    ("CSB", "Custom Services", "sap.crm.service.customServiceBridgeService", None, "Administrator only – create custom services (5.9)."),
    ("LANG", "Language Adaptation", "sap.crm.service.languageAdaptationService", None, "Administrator only – labels and translations (5.9)."),
    ("SHELL", "Shell", "sap.crm.service.shellService", None, "Administrator only – shell administration incl. navigation order (Work Center Sequence – confirm) (5.9)."),
]

def extra_services(RS):
    out = {}
    for k, n, t, src, _ in EXTRA:
        if src:
            v = {c: ("R" if k == "POD" else a) for c, a in RS.get(src, {}).items()}
        else:
            v = {}
        v["ADM"] = "A"
        out[k] = v
    return out

def baseline_access(tid):
    if "dataImpex" in tid:
        return {"ADM": "A"}
    lvl = "R" if tid.endswith(("masterDataService", "organizationalUnitService", "serviceCategoryService")) else "W"
    return {c: ("A" if c == "ADM" else lvl) for c in D.CODES}

def app_rows(RS, order):
    """one row per app: (service, tid, app, ui id, type, check, {role: letter})"""
    X = extra_services(RS)
    svcs = [(D.S[k][0].replace(" (confirm ID in tenant)", ""), D.S[k][1], RS[k]) for k in order]
    svcs += [(n, t, X[k]) for k, n, t, _, _ in EXTRA]
    seen = {t for _, t, _ in svcs}
    svcs += [(n, t, baseline_access(t)) for n, t, ty, _ in D.BASE if t.startswith("sap.") and t not in seen]
    out, noapp = [], []
    for n, t, acc in svcs:
        al = apps(t)
        if not al:
            noapp.append((n, t, acc))
        for a, fid, ty, chk in al:
            roles = {c: v for c, v in acc.items()} if ty == "Business" else {"ADM": "A"}
            out.append((n, t, a, fid, ty, chk, roles))
    return out, noapp, X

# ---------------------------------------------------------------- v1.4 – Contract Account tab visibility per role
EXTRA.append(("BALRT", "Business Alerts", "sap.crm.service.businessAlertsService", "CA",
              "Read wherever the role has Contract Account – Exceptions tab (BPEM cases from S/4HANA) on contract account and premise."))

LAYOUTS = [  # id, page layout name, roles, purpose, sequence on the Page Layouts screen (1 = highest, wins for multi-role users)
    ("L2", "ZUC_CA_BILLING_COLL", ["CCS", "SUP", "DIG", "RSO"], "Billing, collections, supervisors and digital support – invoices, reversals, dunning, disconnection documents, locks, bank data", 1),
    ("L1", "ZUC_CA_AGENT", ["CCC"], "Front-office agents – inquiries, balances, payment intake, payment arrangements", 2),
    ("L3", "ZUC_CA_BUSINESS_DESK", ["BCS", "BCA", "BCM", "FE", "CR", "RA", "TM"], "Business desk, field and specialist roles – overview, financials, cases, locks, bank data if they set up accounts", 3),
    ("L4", "ZUC_CA_READ_ONLY", ["PMS", "PMA", "IQP"], "Inquiry / read-only – status only, no posting or master-data edit (with Read access on the services)", 4),
    ("STD", "SAP standard Main Layout (no rule)", ["ADM"], "Administrator – un-overridden Main Layout", "–"),
]
# tab, service key behind it, layouts that show it, cap (max access shown in the layout), content
TABS = [
    ("Central", "CA", {"L1", "L2", "L3", "L4", "STD"}, None, "Open Items (Make Payment), Budget Billing / Payment Plan, Installment Plan, Promise to Pay, Disconnection Documents cards"),
    ("Payment Arrangement", "COL", {"L1", "L2", "STD"}, None, "Installment plan, promise to pay, budget billing / payment plan"),
    ("Financials", "FIN", {"L1", "L2", "L3", "L4", "STD"}, None, "Financial documents, payment behaviour, open items, invoices, collections"),
    ("Exceptions", "BALRT", {"L1", "L2", "L3", "L4", "STD"}, None, "S/4HANA BPEM exceptions with editable Notes column (visible by default)"),
    ("Cases", "CASE", {"L1", "L2", "L3", "L4", "STD"}, None, "Cases linked to the contract account"),
    ("Locks", "CA", {"L1", "L2", "L3", "STD"}, {"L1": "R"}, "Contract account and contract locks (hidden by default – enable via adaptation; lock / block reason code lists imported)"),
    ("Bank Data", "CA", {"L1", "L2", "L3", "STD"}, None, "Bank data table – Add, Delete, Generate IBAN (hidden by default – enable via adaptation; payment methods with Bank Details Required)"),
    ("Premises and Contracts", "CA", {"L1", "L2", "L3", "L4", "STD"}, None, "Up to 1,000 contracts grouped by premise (visible by default)"),
]
CARDS = [  # control, where, layouts that show it, default state, needs
    ("Make Payment", "Central > Open Items", {"L1", "L2", "L3", "STD"}, "Visible", "Financials W"),
    ("Create (+) budget billing / payment plan", "Central > Budget Billing & Payment Plan", {"L1", "L2", "L3", "STD"}, "Visible when a plan is active", "Contract Account W"),
    ("Installment Plan / Promise to Pay (+)", "Central / Payment Arrangement", {"L1", "L2", "STD"}, "Visible", "Contract Account + Collections W"),
    ("Disconnection Documents card", "Central", {"L1", "L2", "L3", "STD"}, "Hidden by default – enable via adaptation", "Collections (disconnection documents from S/4HANA)"),
    ("Actions column – Reverse / Deferral", "Financials > Open Items", {"L2", "STD"}, "Hidden by default – enable via adaptation", "Financials W; reverse eligibility checked in S/4HANA (BAPI_CTRACDOCUMENT_REVERSE)"),
    ("Create Invoice / Invoice Reversal", "Financials > Invoices", {"L2", "STD"}, "Hidden by default – enable via adaptation; reversal needs Feature Activation Hub 'Utilities - Invoice Reversal'", "Financials W"),
    ("Add / Delete / Generate IBAN", "Bank Data", {"L1", "L2", "L3", "STD"}, "Hidden with the tab – enable via adaptation", "Contract Account W"),
]
LAYOUT_TESTS = [
    ("TAB-T01", "User with the CCC role opens a contract account", "ZUC_CA_AGENT; Create Invoice and Open Items Reverse hidden"),
    ("TAB-T02", "User with CCS or SUP", "ZUC_CA_BILLING_COLL; Locks, Bank Data, Disconnection Documents, Create Invoice and Open Items actions visible"),
    ("TAB-T03", "User with BCS or FE", "ZUC_CA_BUSINESS_DESK with the tabs and cards in 5.7"),
    ("TAB-T04", "User with PMS, PMA or IQP", "ZUC_CA_READ_ONLY; Bank Data, Make Payment, Create Invoice and Reverse hidden; write blocked by Read access on Contract Account and Financials"),
    ("TAB-T05", "Administrator", "Main Layout (no rule matches)"),
    ("TAB-T06", "User holding both SUP and CCC", "Highest layout in the Page Layouts list wins – ZUC_CA_BILLING_COLL"),
    ("TAB-T07", "Same user after a role change", "New layout only after log off / on"),
]

def layout_of(code):
    return next(l for l in LAYOUTS if code in l[2])

def tab_matrix(RS):
    X = extra_services(RS)
    acc = lambda key, code: (RS.get(key) or X.get(key) or {}).get(code, "")
    out = []
    for tab, key, shown, cap, what in TABS:
        row = {}
        for code in D.CODES:
            lid = layout_of(code)[0]
            a = acc(key, code)
            if lid not in shown:
                row[code] = "–"
            elif not a:
                row[code] = "no svc"
            else:
                row[code] = (cap or {}).get(lid, a) if a != "A" else "A"
                if row[code] == "R" and a == "W" and cap and lid in cap:
                    row[code] = "R*"
        out.append((tab, key, what, row))
    return out


# ---------------------------------------------------------------- v1.7 – Extensibility functions and their role impact
EXT_FUNCS = [  # function, what it does, utility example, scope, service (technical ID), transport
    ("Extensibility Administration", "Extend an entity (Case, Account, Individual Customer, Contract Account, Premise): custom fields, field attributes (creatable, updatable, required, hidden), validations and determinations, S/4 extension mapping.", "Life-support flag or service type on Premise; block a move-in case without move date.", "Tenant-wide; field attributes per role with 'Allow Override by Business Role'", "Extensibility and Flexibility – sap.crm.service.extensibilityService (extensibilityAdmin)", "Fields: yes; validations / determinations: no – rebuild per tenant"),
    ("Assignment Rules", "Conditions (business role, country, language, user, territory) that decide which page layout a user gets; AND within a block, OR between groups.", "ZR_CA_AGENT: business role = agent role ID → ZUC_CA_AGENT.", "Per role", "Page Layouts and Assignment Rules – sap.crm.service.pageLayoutService (assignmentRules)", "Yes – roles must exist in the target (role IDs)"),
    ("Page Layouts", "Named screen variants adapted in adaptation mode (tabs, sections, cards, fields, buttons); one layout per user, list order decides.", "The four contract account layouts (5.7).", "Per role", "Page Layouts and Assignment Rules – sap.crm.service.pageLayoutService (pageLayouts)", "Yes"),
    ("Custom Logic Administration", "Troubleshooting: disable all validations / determinations created by a user to separate SAP from custom errors (rules are built in Extensibility Administration).", "Disable a developer's rules in test to isolate a move-in error.", "Tenant-wide (test tenant)", "Extensibility and Flexibility (confirm; Custom Logic Trace service also in the tenant list)", "No"),
    ("Custom Code Lists", "Own drop-down lists for custom fields (ID, entries, sorting); translated via Language Adaptation.", "Complaint sub-reason, meter access issue, utility service type.", "Tenant-wide", "Custom Code List – sap.crm.service.customCodeListService", "Yes (with the extension fields)"),
    ("Code List Restrictions", "Restrict allowed values of a standard code list by a control field or business role; default value; optional enforcement for API / replication.", "Billing dispute case type gets only billing categories; agents cannot set priority Critical.", "Per role or per control value", "Code List Restrictions – sap.crm.service.codeListRestrictionService (codeListRestrictionsUi)", "Yes"),
    ("Mashup Authoring", "Embed external web content (URL / HTML mashups) with parameters from the record; added as tab, section, button or workspace; host in Content Security Policy.", "Outage map, City GIS parcel viewer, S/4 WebGUI (CAA1), Zoom agent panel.", "Tenant-wide; shown per layout / role", "Mashups – sap.crm.service.mashupService (mashupAuthoring admin; mashupApp for users)", "Yes"),
    ("Custom Services", "Create new custom objects / apps – entity-based (data in SC V2) or mashup-based (external REST API with generated UI).", "Tenant custom services ContractAccountService, CreatePremisesService, CreateTMDService (section 4).", "Per role – each custom service is added to business roles", "Custom Services – sap.crm.service.customServiceBridgeService", "Yes"),
    ("Work Center Sequence", "Order of the left navigation menu and the default start app; users still see only the apps of their role.", "Agent Desktop first, then Cases, Individual Customers, Accounts, Contract Accounts, Premises.", "Tenant-wide", "Shell – sap.crm.service.shellService (shelladmin) – confirm", "Yes"),
    ("Language Adaptation", "Rename / translate field labels, code-list texts, messages and timeline texts (same language = rename); Excel export / import.", "Account → Commercial Customer; Individual Customer → Residential Customer; Spanish texts if required.", "Tenant-wide", "Language Adaptation – sap.crm.service.languageAdaptationService (languageAdaptation)", "No – re-import per tenant"),
]
EXT_DECISIONS = [
    ("EXT-D01", "Mashups for business users (outage map, GIS, Zoom panel): add the Mashups service with Read to the agent, billing and business-desk roles?", "Yes, once the first mashup is in scope; authoring stays admin-only"),
    ("EXT-D02", "Who may build custom logic, custom fields and code lists (key user vs integrator only)?", "Integrator in the test tenant only; key user read access"),
    ("EXT-D03", "Field editability by role: use 'Allow Override by Business Role' or separate page layouts?", "Override by role for single fields; layouts for tabs and actions"),
    ("EXT-D04", "Label changes (Commercial / Residential Customer) and Spanish texts", "Agree the terminology list before UAT; re-import per tenant"),
]

# ---------------------------------------------------------------- v1.8 – Extensibility scope (Solution Design 6.3) and role impact
_G = {"CC": ["CCC"], "BC": ["CCS", "SUP", "DIG", "RSO"], "BD": ["BCS", "BCA", "BCM", "FE", "CR", "RA", "TM"], "RO": ["PMS", "PMA", "IQP"]}
def _marks(groups=None, codes=None, adm="A"):
    m = {"ADM": adm}
    for g, v in (groups or {}).items():
        for c in _G[g]:
            m[c] = v
    m.update(codes or {})
    return m
EXT_SCOPE = [  # item, SD ref, services the business roles need, marks, note
    ("Extension fields and S/4 mappings", "SC-X03", "None extra – shown through the entity services (customer, premise, contract account, case)",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓", "RO": "R"}), "Editability by role via 'Allow Override by Business Role' (EXT-D03)"),
    ("Custom code lists and code-list restrictions", "Config", "Case (code lists come with the entity)",
     _marks({"CC": "✓r", "BC": "✓", "BD": "✓r", "RO": "R"}), "✓r = restricted values by role (e.g., agents cannot set priority Critical)"),
    ("Page layouts and assignment rules", "5.7–5.8", "None – assignment rule on the business role",
     _marks({"CC": "L1", "BC": "L2", "BD": "L3", "RO": "L4"}, adm="Main"), "Layout per role group (5.7)"),
    ("Custom logic (validations / determinations)", "Light; rules in S/4", "None – runs on save for every user",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓", "RO": "✓"}), "Applies to all; built by the integrator only (EXT-D02)"),
    ("Mashups – S/4 deep links and Work Zone apps", "SC-X02", "Mashups (sap.crm.service.mashupService, Read)",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓", "RO": "–"}), "BPEM, owner allocation and other S/4 apps; S/4 / Work Zone authorisation still needed (EXT-D01)"),
    ("Mashup – agent card-payment page (SEW hosted)", "SC-F01", "Mashups + Financials Write",
     _marks({"CC": "✓", "BC": "✓", "BD": "–", "RO": "–"}), "Only roles that take payments (Make Payment shown in L1 / L2)"),
    ("Mashup – ESRI GIS / outage map", "SC-X02", "Mashups (Read)",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓", "RO": "R"}), "City ArcGIS (IT Standards)"),
    ("Custom service – letter request", "SC-X01", "New custom service (customer.*) – add to roles when built",
     _marks({"CC": "✓", "BC": "✓", "BD": "–", "RO": "–"}), "Business desk on request (EXT-D05)"),
    ("Tenant custom services ContractAccountService, CreatePremisesService", "Section 4", "customer.ssc.service.ContractAccountService / CreatePremisesService",
     _marks({"BC": "?"}), "? = confirm purpose and backend calls before adding to any role"),
    ("Tenant custom service CreateTMDService", "Section 4", "customer.ssc.service.CreateTMDService",
     _marks(), "Back office / administrator only – never in agent roles"),
    ("CTI widget (softphone, screen-pop)", "SC-I01", "Computer Telephony Integration (sap.crm.service.ctiService) + Phone",
     _marks({"CC": "✓"}, {"CCS": "✓", "SUP": "✓", "DIG": "?"}), "Contact-centre users only; DIG on decision (EXT-D06); Zoom adapter or widget per vendor"),
    ("Approvals – charge / credit / refund", "SC-W01", "Approvals (sap.crm.service.approvalService) if approvals run in SCv2; else S/4 flexible workflow (S/4 role)",
     _marks({"CC": "Req"}, {"CCS": "Req", "DIG": "Req", "RSO": "Req", "SUP": "Appr"}), "Req = requests, Appr = approves; thresholds from the information request (EXT-D07)"),
    ("Front-office analytics (stories)", "SC-R01", "Analytics (sap.crm.service.analyticsBusinessUserStoriesService); designers: Analytics - User Story Service",
     _marks(codes={"SUP": "✓", "CCS": "✓", "BCM": "✓", "PMS": "✓"}), "Supervisors and managers; Power BI from S/4 CDS outside SCv2 roles"),
]
EXT_SCOPE_DECISIONS = [
    ("EXT-D05", "Letter request for the business desk roles (BCS … TM)?", "Not at go-live; add the custom service if their process needs letters"),
    ("EXT-D06", "CTI for CP&S Digital Support (DIG) and RSO?", "Only if they take calls in SCv2"),
    ("EXT-D07", "Approver role and thresholds for charges, credits and refunds", "Supervisor (SUP) approves; thresholds from the information request (credit / refund approval table)"),
]

# ---------------------------------------------------------------- v1.9 – Analytics scope (Solution Design 6.5): story / widget × role
_BUS = "Analytics (sap.crm.service.analyticsBusinessUserStoriesService, Read)"
ANALYTICS = [  # story or widget, ref, service, marks, note
    ("R01 Case insights (NNWW copy of Case Insights)", "SC-R01", _BUS,
     _marks(codes={"CCS": "✓", "SUP": "✓", "BCM": "✓", "PMS": "✓", "BCS": "?", "RSO": "?"}), "Volumes by case type, channel, team; BCS / RSO on decision (ANA-D02)"),
    ("R02 SLA compliance (copy of SLA Compliance)", "SC-R01", _BUS,
     _marks(codes={"CCS": "✓", "SUP": "✓", "BCM": "✓"}), "SLA per case type and priority"),
    ("R03 Agent performance (copy of Agents Performance)", "SC-R01", _BUS,
     _marks(codes={"CCS": "✓", "SUP": "✓", "BCM": "?"}), "Individual performance – supervisors only; BCM on decision (ANA-D03)"),
    ("R04 Escalations (copy of Case Escalation)", "SC-R01", _BUS,
     _marks(codes={"CCS": "✓", "SUP": "✓", "BCM": "✓"}), "Escalated and overdue cases"),
    ("R06 Repeat contacts (3+ cases in 30 days)", "SC-R01", _BUS,
     _marks(codes={"CCS": "✓", "SUP": "✓", "BCM": "✓", "PMS": "✓"}), "First-contact resolution proxy; input to process improvement"),
    ("Time Log (SAP standard)", "Tenant", _BUS,
     _marks(codes={"SUP": "?"}), "Only if time recording on cases is used (ANA-D04)"),
    ("Service consumption (SAP standard)", "Tenant", "Admin story",
     _marks(), "Licence and service use – administrator only"),
    ("Other SAP standard stories (Agents Performance, Case Escalation, Case Insights, SLA Compliance)", "Tenant", _BUS,
     _marks(), "Kept for reference; unassigned from business roles once the NNWW copies are live (no duplicate KPIs)"),
    ("Widget – My open cases", "SC-R01", _BUS,
     _marks({"CC": "✓", "BC": "✓", "BD": "✓"}), "Home page / agent desktop card for every case-working role"),
    ("Widget – SLA at risk", "SC-R01", _BUS,
     _marks({"CC": "✓", "BC": "✓"}, {"BCS": "✓"}), "Own and team cases close to the SLA breach"),
    ("Widget – Team backlog", "SC-R01", _BUS,
     _marks(codes={"CCS": "✓", "SUP": "✓", "BCM": "✓", "BCS": "✓"}), "Open cases by team and age"),
    ("Story design (Design Stories, Design Widgets, Widget Models)", "SC-R01", "Analytics - User Story Service (admin)",
     _marks(codes={"CCS": "D"}), "D = designs; CCS is the BI super user (ANA-D01); built in the new story format (ODE), not classic"),
    ("R05 Move-in / move-out statistics", "SC-R01", "None in SCv2 – S/4 CDS / Fiori (S/4 role)",
     _marks(adm=""), "Replaces CRM #378, #379, #383; users need an S/4 analytics role"),
]
ANA_DECISIONS = [
    ("ANA-D01", "Who designs stories and widgets in production (administrator only, or the CCC BI super user CCS too)?", "Design in the test tenant by the integrator and CCS; administrator moves them; CCS gets the design service"),
    ("ANA-D02", "Case insights for the business desk super users (BCS) and RSO?", "Only if they own case queues in SCv2; otherwise the team-backlog widget is enough"),
    ("ANA-D03", "Agent performance for BCD management (BCM)?", "No by default (individual data); team-level KPIs through R01 / R02"),
    ("ANA-D04", "Is time recording used on cases (Time Log story)?", "Decide in the case workshop; assign Time Log to SUP only if yes"),
    ("ANA-D05", "Management dashboards: SAC enterprise (BOM 20 + 5) or Power BI?", "Outside SCv2 roles; decide with City IT (Solution Design 6.5)"),
]

# ---------------------------------------------------------------- v1.10 – AI services per role (AI Configuration Design v1.1)
AI_ROWS = [  # feature, AI design ref, service the role needs, marks, note
    ("Account Synopsis (GenAI)", "§3", "Customer Insights Summary (sap.crm.service.insightsSummaryService, Read)",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓"}), "Consumes AI Units; not for read-only roles (AI-D03)"),
    ("Case Summary (GenAI)", "§3", "Case + GenAI switched on; role service to confirm (AI-D01)",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓"}), "Handover and closure notes; agent reviews before save"),
    ("E-mail Drafter with NNWW prompts (GenAI)", "§6", "Case / e-mail; standard prompts for all; custom prompts ≤3 roles or unassigned (= all roles)",
     _marks({"CC": "✓"}, {"CCS": "✓", "SUP": "✓", "DIG": "✓", "RSO": "✓", "FE": "✓", "BCS": "✓"}), "✓ = has a restricted prompt; standard and unassigned prompts reach every case-working role (AI-D04); phase 2 (3–6 months)"),
    ("Text Editing (GenAI) – Draft with a Prompt, Enhance Writing, Adjust Length, Change Tone", "§3, §12E", "None extra – in the e-mail / notes rich text editor once activated (New Rich Text Editor)",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓"}), "Go-live; consumes AI Units; not for read-only roles (AI-D03)"),
    ("Utilities Insights – consumption summary (GenAI)", "§3", "Customer Insights (sap.crm.service.insightsService, Read)",
     _marks({"CC": "✓", "BC": "✓"}, {"BCS": "✓", "BCA": "✓", "RA": "✓"}), "'Generate Summary' on Premise; high-bill inquiries"),
    ("Business Information Extraction (GenAI)", "§3", "ML Custom Named Entity Recognition (sap.crm.service.mlCnerService, Read) – Inferred",
     _marks({"CC": "✓", "BC": "✓"}), "Phase 2 (3–6 months); Contract Account External ID and category / case type on new cases – e-mail-to-case; manual creation to test (AI-D08); not with Case Categorization active"),
    ("AI Duplicate Check (GenAI)", "§3", "Runs on customer create; review: ML Duplicate Check Result (sap.crm.service.mlDuplicateCheckResultService, Write) – Inferred",
     _marks({"CC": "✓", "BC": "✓"}, {"CCS": "W"}), "W = reviews duplicate candidates (data steward, AI-D05); needs Gen AI activation (CEC-CRM-ML); custom instructions ZNN_DC_01 (AI_09 §4.4)"),
    ("Duplicate Check (non-AI fallback) – Individual Customer, Account, Contact", "§12I", "Duplicate Check Admin: business service sap.crm.service.duplicateCheckService + app DuplicateCheckAdmin on the administrator role only; agents need nothing extra – runs on Save in the create form",
     _marks({"CC": "✓", "BC": "✓"}, {"CCS": "W"}), "Go-live if Gen AI is not active (AI-D10); only one variant per tenant; CSR confidence bands ≥40 compare / 15–40 confirm / <15 ignore (AI-D11); tested in demo prototype ZNN_DC_01"),
    ("Create customer from a typed prompt (custom Joule skill ZNN_JS_CREATE_CUSTOMER)", "§11 d16", "Joule + custom skill on BTP (Joule Studio); BTP technical user read / create individual customers only",
     _marks(adm="?", codes={"CCC": "?"}), "Phase 3 pilot only (AI-D12); CSR confirms every draft; no standard SCv2 feature"),
    ("Predictive suggestions – categorization, case type, sentiment, profanity, translation", "§4A", "None extra – shown in the case for every case user",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓", "RO": "R"}), "Embedded; no AI Units; suggestions only until AI design decision 8"),
    ("Similar Case Recommendation", "§4A", "ML Recommendation (sap.crm.service.mlRecommendationService, Read) – Inferred",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓"}), "Wave 2 / later; needs ~22,000 cases"),
    ("Case Topic Analyzer results", "§4A", "Machine Learning Topic Analyzer (sap.crm.service.mlNlpTopicAnalyzerService; app topicAnalyzerResult)",
     _marks(codes={"SUP": "W", "CCS": "✓", "BCM": "✓", "PMS": "R"}), "Emerging issues for supervisors and analysts"),
    ("Predictive AI model training and activation", "§4A", "Machine Learning Management (sap.crm.service.mlScenarioManagementService) – admin app",
     _marks(codes={"CCS": "?"}), "Administrator; CCS only if it owns the models (AI-D02)"),
    ("Generative AI settings and prompt catalogue", "§5–6", "Machine Learning Management Generative AI (sap.crm.service.mlScenarioManagementGenAIService) – admin app",
     _marks(), "Administrator maintains prompts and exits"),
    ("Search for Utilities Objects – meter serial, point of delivery, installation (S/4 IS-U finder)", "§12K", "Custom work center with the utilities-search mashup (mashup-based custom service) – Inferred",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓"}, {"FE": "✓"}), "Go-live; one object per search (AI-D09)"),
    ("Global Search and fuzzy search (keyword – not AI, no AI Units)", "§13, §12K", "None extra – searches the entities the role's services already allow; admin: Search Admin Settings, Filter Configuration, fuzzy fields in Extensibility Administration",
     _marks({"CC": "✓", "BC": "✓", "BD": "✓", "RO": "✓"}), "Results limited by each role's services and restrictions; fuzzy fields per AI-D07"),
    ("Joule", "§2, §12J", "Joule after BTP onboarding – Joule Enablement, allowed business roles under Self Service User Configuration (verify in tenant)",
     _marks(adm="?", codes={"CCC": "?", "SUP": "?"}), "Phase 3: confirm entitlement (SKU 8019164 = AI Units, AI-D06); pilot CCC and SUP; only route to natural-language search and conversational case creation"),
    ("Business Interaction Intelligence – Pre- / Post-Meeting Brief on appointments and visits (GenAI)", "§3, §12L", "Appointment and Visit services (sap.crm.service.appointmentService, sap.crm.service.visitService + UI apps); GenAI switched on",
     _marks(codes={"BCS": "?", "BCA": "?", "BCM": "?"}), "Phase 3 option, business desk only (AI-D13); not for contact-centre or read-only roles; consumes AI Units"),
    ("SAP CX AI Toolkit", "§2", "None – separate licence, out of scope",
     _marks(adm="–"), "Not licensed"),
]
PROMPT_ROLES = [  # prompt, roles (max 3), why
    ("P01 High-bill response", "CCC, CCS, RSO", "Front office and billing / collections layout"),
    ("P02 Payment arrangement confirmation", "CCC, CCS, RSO", "Roles that create payment arrangements"),
    ("P03 Move-in confirmation", "CCC, DIG", "Agents and digital support (portal moves)"),
    ("P04 Water-quality acknowledgement", "CCC, SUP, FE", "Agents, supervisor, field engineering"),
    ("P05 Complaint acknowledgement", "CCC, SUP, BCS", "Complaints in the contact centre and business desk"),
    ("P06 Leak alert follow-up", "CCC, CCS, FE", "AMI leak alerts and field follow-up"),
]
AI_DECISIONS = [
    ("AI-D01", "Does a user need 'Machine Learning Management Generative AI' (sap.crm.service.mlScenarioManagementGenAIService) on the business role to use GenAI features? SAP Solution Guide: 'assign … to your role'; the Text Prompting guide assigns it to administrator and CSR roles", "Assign to the administrator and the case-working roles (CCC, CCS, SUP, DIG, RSO, BCS, FE) as the Text Prompting and Search Design proposes; in the test tenant check whether a case-working role works without it, and remove it if so"),
    ("AI-D02", "Who trains and activates Predictive AI models – administrator only, or also the CCC BI super user (CCS)?", "Administrator activates; CCS reviews readiness reports and accuracy (no admin service)"),
    ("AI-D03", "GenAI for read-only roles (PMS, PMA, IQP)?", "No – keeps the AI Unit pool (50 on the latest BOM) for case-working roles"),
    ("AI-D04", "E-mail Drafter prompts: restrict a prompt to ≤3 business roles or leave it unassigned (available to all roles)?", "Leave general prompts unassigned; restrict only role-specific prompts as in the table; duplicate a prompt if more than 3 roles need a restricted one"),
    ("AI-D06", "Joule: is it covered by SKU 8019164 (AI Units on the latest BOM)? Which roles get it?", "Confirm with SAP; if yes, early-adopter sign-up after hypercare, starting with agents and supervisors"),
    ("AI-D05", "Owner of the AI duplicate-check review", "CCS as data steward; administrator as back-up"),
    ("AI-D10", "Duplicate check variant at go-live: Generative AI (custom instructions ZNN_DC_01) or non-AI (field weights)?", "Gen AI if AI Units and Gen AI activation are in place; otherwise non-AI with Name 70/3, E-mail 100/5, Phone 90/5 (AI design decision 14; demo prototype ZNN_DC_01)"),
    ("AI-D11", "What do CSRs do with a duplicate result?", "≥40: open and compare, use the existing customer if it matches; 15–40: same address – confirm with the caller (household member or new tenant is a separate customer); <15: ignore (AI design decision 15)"),
    ("AI-D13", "Business Interaction Intelligence meeting briefs – which roles, and when?", "Out of scope at go-live; phase-3 pilot for business desk roles (BCS, BCA, BCM) only if they schedule appointments in SCv2 (AI design decision 17)"),
    ("AI-D12", "Prompt-to-record customer creation (custom Joule skill) – which roles pilot it?", "CCC pilot (10 users) in phase 3 after Joule entitlement and privacy review; administrator maintains the skill (AI design decision 16)"),
    ("AI-D07", "Fuzzy search: which up to 5 fields per entity (Account, Individual Customer, Contact)?", "Last name, first name, street, city, phone – applies to every role (tenant-wide setting, AI design decision 11)"),
    ("AI-D09", "Which roles get the Search for Utilities Objects work center?", "CCC, billing and business desk roles and field engineering (FE) – meter-number calls for leaks and reads"),
    ("AI-D08", "Business Information Extraction on cases a CSR types manually (SAP documents e-mail-to-case)", "Test in the test tenant; if it does not fire, CCC agents choose case type and category manually until model ZNN_CASE_CAT_01 (wave 2) or Joule (AI design decision 12)"),
]
