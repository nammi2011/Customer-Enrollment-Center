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
                 "userAdmin", "roleAdmin", "commonadminui"}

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

LAYOUTS = [  # id, page layout name, roles, purpose
    ("L1", "ZUC_CA_AGENT", ["CCC"], "Contact centre agent – payment arrangements and cases, bank data read-only, no exceptions"),
    ("L2", "ZUC_CA_BILLING_COLL", ["CCS", "SUP", "DIG", "RSO"], "Billing & collections, supervisors and digital support – all tabs"),
    ("L3", "ZUC_CA_BUSINESS_DESK", ["BCS", "BCA", "BCM", "FE", "CR", "RA", "TM"], "Commercial desk and engineering roles – overview, financials, cases and locks (read)"),
    ("L4", "ZUC_CA_READ_ONLY", ["PMS", "PMA", "IQP"], "Read-only roles – overview, financials and cases"),
    ("STD", "SAP standard (no rule)", ["ADM"], "Administrator – standard layout with every tab"),
]
# tab, service key behind it, layouts that show it, cap (max access shown in the layout, None = service access)
TABS = [
    ("Central", "CA", {"L1", "L2", "L3", "L4", "STD"}, None, "Overview cards: Open Items (Make Payments), Payment Plan, Installment Plan, Promise to Pay"),
    ("Payment Arrangement", "COL", {"L1", "L2", "STD"}, None, "Installment plan, promise to pay, budget billing / payment plan"),
    ("Financials", "FIN", {"L1", "L2", "L3", "L4", "STD"}, None, "Open items, invoices, payments, one-time payment, deferral"),
    ("Exceptions", "BALRT", {"L2", "STD"}, None, "BPEM / external alerts from S/4HANA"),
    ("Cases", "CASE", {"L1", "L2", "L3", "L4", "STD"}, None, "Cases linked to the contract account"),
    ("Locks", "CA", {"L1", "L2", "L3", "STD"}, {"L3": "R"}, "Invoicing, dunning and payment locks"),
    ("Bank Data", "CA", {"L1", "L2", "STD"}, {"L1": "R"}, "Bank accounts and payment cards (sensitive – control by service access, not only by layout)"),
]
CARDS = [  # Central card, shown in layouts, action needs
    ("Open Items – Make Payments", {"L1", "L2", "STD"}, "Financials W"),
    ("Payment Plan (+)", {"L1", "L2", "STD"}, "Contract Account W"),
    ("Installment Plan (+)", {"L1", "L2", "STD"}, "Contract Account + Collections W"),
    ("Promise to Pay (+)", {"L1", "L2", "STD"}, "Collections W"),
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
