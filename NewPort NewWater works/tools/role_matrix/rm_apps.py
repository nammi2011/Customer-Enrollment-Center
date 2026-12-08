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
