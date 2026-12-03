# -*- coding: utf-8 -*-
"""NNWW - Functional Specifications (v0.1) for the 6 SCv2 interfaces SC-I01 … SC-I06, with test cases and
step-by-step test scripts; plus a combined interface test-script workbook.

Master data: Solution Design DEVS, Development Specifications SPEC, SAFe backlog (enabler stories),
processes, RICEFW register. Values in [brackets] are proposals to be confirmed with NNWW / partners.

Usage: python build_nnww_scv2_interface_fs.py
"""
import os, sys, re, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUTDIR = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Functional Specifications")
OUT_X = os.path.join(OUTDIR, "NNWW_SCv2_Interface_Test_Scripts_v1.0.xlsx")
os.makedirs(OUTDIR, exist_ok=True)
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
CAT = load("build_nnww_scv2_bpd_catalogue.py", "# ---------------------------------------------------------------- SAFe backlog")
DS = load("build_nnww_scv2_development_specs.py", "# ================================================================== document")
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
REG = SD["REG"]
BACKLOG = BL.build_backlog(CAT["CONSOLIDATED"], CAT["BYID"], DEV, PROC)
STORY = {st["ref"]: (b, st) for b, v in BACKLOG.items() for st in v["stories"] if st["type"] == "Enabler story"}
SPEC = DS["SPEC"]
PROCS_BY_DEV = collections.defaultdict(list)
for pid, p in PROC.items():
    for d in [t.strip() for t in p[4].split(",")]:
        PROCS_BY_DEV[d].append(pid)


def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return sorted(i for i in out if i in REG)


def std_script(tc, logon, verify):
    return [(logon, "Session / client ready"), (f"Prepare test data: {tc[1]}", "Data available"), (f"Execute: {tc[2]}", "Request processed"),
            ("Check the response / screen result", tc[3]), (verify, "Message status and payload as expected")]


# ================================================================== interface FS content
FS = {
"SC-I01": dict(
    title="CTI / Contact-Centre Integration",
    req="When a customer calls, the SCv2 agent desktop must identify the caller, open the Customer Hub, carry the IVR context (authenticated account, intent) and log the call with its recording – for the new contact-centre platform that replaces NNWW's phone system and IVR.",
    asis="Phone system and IVR are being replaced (Attachment A §1.5); CRM 7.0 has no NNWW CTI integration in the custom inventory.",
    overview=[("Source → target", "Contact-centre platform (vendor TBD; City voice standard Mitel) → SCv2 agent desktop"), ("Direction / pattern", "Inbound events, real time, client-side (browser)"),
              ("Middleware / protocol", "SCv2 live-interaction widget; window.postMessage (JSON)"), ("Volume", "≈9,600 calls / month; peak [x] per hour"), ("Security", "Provider domain in Content Security Policy; vendor tokens; no card data in CAD")],
    ops=[("NOTIFY", "Call offered to agent", "Identify customer by ANI / CustomerID / Custom_1; show caller"), ("ACCEPT", "Agent answers", "Screen-pop Customer Hub; create phone-call interaction"),
         ("TRANSFER", "Call transferred", "Pass interaction context to receiving agent"), ("END", "Call ends", "Complete interaction with duration, disposition, RecordingId"),
         ("Click-to-call", "Agent dials from SCv2", "Outbound call started through the widget")],
    mapping=[("ANI", "Phone number", "Customer identification"), ("CustomerID", "Account / individual customer ID", "If the IVR identified the customer"), ("Custom_1", "Contract account", "IVR-authenticated account"),
             ("Custom_2", "IVR intent", "e.g., balance, payment, move, outage"), ("Custom_3", "IVR authentication flag", "Y / N"), ("ExternalID", "Call ID", "Reference to vendor call"), ("RecordingId", "Recording link", "Playback in widget")],
    tests=[("Known caller screen-pop", "ANI linked to one customer", "Inbound call NOTIFY / ACCEPT", "Customer Hub opens; interaction created", "Positive"),
           ("IVR-authenticated caller", "IVR sets Custom_1 and Custom_3 = Y", "Transfer from IVR", "Contract account and intent displayed", "Positive"),
           ("Ambiguous ANI", "ANI linked to 3 customers", "Inbound call", "Selection list shown", "Negative"),
           ("Unknown ANI", "Number not in SCv2", "Inbound call", "Customer search opens; interaction created unlinked", "Negative"),
           ("Transfer", "Active call", "TRANSFER to supervisor", "Receiving agent sees context", "Positive"),
           ("Call end with recording", "Active call", "END event", "Interaction completed with recording link", "Positive"),
           ("Click-to-call", "Customer with phone", "Agent clicks phone number", "Outbound call placed; interaction logged", "Positive"),
           ("Widget unavailable", "Vendor widget down", "Inbound call", "Agent works manually; no SCv2 errors", "Negative")],
    logon="Log on to SCv2 as Z_CSR with the CTI widget connected (vendor test environment)", verify="Check the interaction on the customer timeline and widget event log",
),
"SC-I02": dict(
    title="IVR Self-Service APIs",
    req="The new IVR must give customers their balance, last payment and bill due date, check arrangement eligibility and create promises to pay in S/4 – using the same rules as agents.",
    asis="Customers reach account information and payment arrangements through the Waterworks IVR and the SEW IVR, which connects to SAP (Attachment A §1.5; interface #52).",
    overview=[("Source → target", "New IVR → SAP API Management → Cloud Integration → S/4HANA Utilities"), ("Direction / pattern", "Synchronous request / response"),
              ("Middleware / protocol", "REST / JSON (API Management); SOAP to S/4 isu_c4c_v2 services"), ("Volume", "[x] calls / month; peak [x] per minute"),
              ("Security", "OAuth 2.0 client credentials; rate limit [x] / min; IP allow-list; TLS 1.2+")],
    ops=[("POST /ivr/v1/verify", "Verify caller (contract account + ZIP / PIN)", "S/4 BP / CA check"), ("GET /ivr/v1/accounts/{ca}/balance", "Amount due and due date", "isu_c4c_v2_financial_amount, _open_items"),
         ("GET /ivr/v1/accounts/{ca}/last-payment", "Last payment amount and date", "isu_c4c_v2_payments"), ("GET /ivr/v1/accounts/{ca}/arrangement-eligibility", "Promise-to-pay / instalment eligibility", "isu_c4c_v2_promise_to_pay (simulate)"),
         ("POST /ivr/v1/accounts/{ca}/promise-to-pay", "Create promise to pay", "isu_c4c_v2_promise_to_pay (create)")],
    mapping=[("ca", "Contract account", "Path parameter"), ("zip / pin", "Verification data", "Never logged"), ("amountDue", "Open amount due", "From S/4"), ("dueDate", "Next due date", "From S/4"),
             ("lastPaymentAmount / Date", "Last payment", "From S/4"), ("eligible / maxDate", "Arrangement eligibility", "From S/4 simulation"), ("promiseId", "Created promise to pay", "From S/4"),
             ("errorCode", "IVR message code", "e.g., NOT_VERIFIED, NOT_ELIGIBLE, TECH_ERROR")],
    tests=[("Verify caller", "Valid CA + ZIP", "POST /verify", "200 verified", "Positive"), ("Wrong verification data", "Wrong ZIP", "POST /verify", "401 NOT_VERIFIED", "Negative"),
           ("Balance", "CA with open items", "GET /balance", "Amount and due date match S/4 within [2] s", "Positive"), ("Last payment", "CA with payments", "GET /last-payment", "Matches S/4", "Positive"),
           ("Eligible promise to pay", "Eligible CA", "POST /promise-to-pay", "201; promise created in S/4; dunning suspended", "Positive"),
           ("Ineligible promise to pay", "CA with broken promise", "POST /promise-to-pay", "422 NOT_ELIGIBLE; nothing created", "Negative"),
           ("Invalid token", "Expired OAuth token", "Any call", "401 rejected", "Negative"), ("Load", "[x] calls / minute", "Mixed GET calls", "p90 < [2] s; no errors", "Performance")],
    logon="Obtain an OAuth token for the IVR client in API Management (test tenant)", verify="Check API Management analytics and Cloud Integration message monitoring",
),
"SC-I03": dict(
    title="Service Order – Utilities Extension",
    req="Service orders created in SCv2 must reach S/4HANA Service as maintenance service orders carrying the utilities reference objects (premise, installation, device), generate the PM order executed in Clevest, and return status to SCv2.",
    asis="Field orders are created in ECC and sent to Clevest by custom RFC programs (#343–#346); CSRs have no order status in CRM.",
    overview=[("Source → target", "SCv2 service order ↔ Cloud Integration ↔ S/4HANA Service (MSO1 / MSI1) → PM order"), ("Direction / pattern", "Outbound create / change / cancel (asynchronous with confirmation); inbound status notification"),
              ("Middleware / protocol", "SAP package 'SAP Service Cloud Integration with SAP S/4HANA Private Edition': OData API_SERVICE_ORDER_SRV, API_BUSINESS_PARTNER; SOAP ServiceOrderNotification_Out; NNWW extensibility and utilities application-extension iFlows (ProcessDirect)"),
              ("Volume", "[x] orders / month from SCv2"), ("Security", "Technical users per SAP guide; value mappings; Cloud Connector")],
    ops=[("Create", "SCv2 service order saved / released", "Replicate to S/4; confirmation returns S/4 ID"), ("Change", "Header change before completion", "Replicate change"),
         ("Cancel", "Agent cancels in SCv2", "S/4 order rejected; PM order 'do not execute'"), ("Status notification", "S/4 status / user status / planned dates change", "Update SCv2 order")],
    mapping=[("Service order type", "Transaction type MSO1 + item category (value mapping)", "e.g., ZLK → leak investigation item category"), ("Priority", "Service priority → PM priority", "Value mapping"),
             ("Account", "Sold-to party (BP)", "External ID mapping"), ("Requested start / end", "Requested dates", "Direct"), ("Item product", "Maintenance-service product (SERV)", "Replicated product"),
             ("Premise (extension)", "Reference object – premise", "Extensibility iFlow"), ("Installation (extension)", "Reference object – installation", "Extensibility iFlow"),
             ("Device (extension)", "Reference object – device / equipment", "Extensibility iFlow"), ("Customer / internal memo", "Notes", "Direct"), ("Status (inbound)", "Lifecycle / user status", "Application extension")],
    tests=[("Create leak investigation order", "Case ZFLD with premise and AMI meter", "Create ZLK order", "MSO + PM order in S/4; S/4 ID in SCv2", "Positive"),
           ("Reference objects mapped", "Order with premise, installation, device", "Replicate", "Reference objects present on MSO / PM order", "Positive"),
           ("Status back", "PM order confirmed in Clevest", "Completion", "SCv2 status and planned dates updated; case moves to Z5", "Positive"),
           ("Cancel", "Released order", "Cancel in SCv2", "S/4 rejected; PM do not execute; Clevest job withdrawn", "Positive"),
           ("Missing premise", "Order without premise", "Save", "Validation error (SC-X04); not replicated", "Negative"),
           ("Unmapped order type", "Order type without value mapping", "Replicate", "Error in message monitoring; retry after mapping", "Negative"),
           ("Chargeable new connection", "ZNC order with product price", "Complete", "Billing document request → FI-CA posting", "Positive")],
    logon="Log on to SCv2 as Z_FIELD / Z_CSR", verify="Check SCv2 message monitoring, Cloud Integration monitor and the S/4 MSO / PM order",
),
"SC-I04": dict(
    title="S/4 Events to SCv2 Cases and Interactions",
    req="Back-office events in S/4 that need customer follow-up must create or update SCv2 cases or timeline interactions automatically, once per event.",
    asis="Batch reports create CRM interaction records (#211, #222–#224); follow-up depends on manual checks.",
    overview=[("Source → target", "S/4HANA Utilities → Cloud Integration → SCv2 case / interaction APIs"), ("Direction / pattern", "Asynchronous, event-driven"),
              ("Middleware / protocol", "S/4 outbound SOAP / bgRFC → Cloud Integration → SCv2 REST (case / interaction service)"), ("Volume", "[x] events / day"), ("Security", "SCv2 communication user with case / interaction create rights only")],
    ops=[("BPEM escalation (contact needed)", "BPEM case flagged for customer contact", "Create ZBPM case"), ("AMI leak / continuous flow", "AMI event processed in S/4", "Create ZMTR (or ZHBL) case + customer e-mail"),
         ("Instalment plan deactivated", "Plan deactivated in S/4", "Create timeline interaction"), ("Portal move exception", "SEW move rejected by S/4 rules", "Create ZMOV case"),
         ("Cityworks repair order", "Repair work order linked to customer", "Create timeline interaction")],
    mapping=[("Event type", "Case type + category / interaction type", "Mapping table"), ("Business partner", "Account / individual customer", "External ID mapping"),
             ("Contract account, premise", "Case extension fields", "Direct"), ("Reference document", "External reference (de-duplication key)", "BPEM / event ID"), ("Text", "Subject / description", "Template per event type")],
    tests=[("BPEM escalation", "BPEM case flagged", "Trigger event", "ZBPM case created and routed", "Positive"), ("Leak event", "Sentryx continuous-flow event", "Process AMI event", "ZMTR case + e-mail", "Positive"),
           ("Plan deactivated", "Active instalment plan", "Deactivate in S/4", "Interaction on timeline", "Positive"), ("Portal exception", "Invalid portal move", "SEW request", "ZMOV case", "Positive"),
           ("Duplicate event", "Same event sent twice", "Resend", "Only one case", "Negative"), ("SCv2 unavailable", "SCv2 endpoint blocked", "Trigger event", "3 retries then alert; delivered after recovery", "Negative")],
    logon="Log on to S/4 test system as a back-office user", verify="Check Cloud Integration monitor and the SCv2 case / timeline",
),
"SC-I05": dict(
    title="USPS Address Validation",
    req="Addresses entered or changed for customers, contract accounts and premises must be standardised to USPS format at entry.",
    asis="24 custom programs load USPS files and correct address data monthly (#176–#205).",
    overview=[("Source → target", "SCv2 (external hook / address change) and S/4 → Cloud Integration → address-validation service (provider TBD)"), ("Direction / pattern", "Synchronous request / response"),
              ("Middleware / protocol", "REST / JSON"), ("Volume", "[x] address changes / month"), ("Security", "Only address data sent; no customer identifiers; OAuth / API key per provider")],
    ops=[("Validate address", "Address create / change", "Return standardised address, ZIP+4 and status"), ("Suggest", "Partial or invalid address", "Return candidate list")],
    mapping=[("Street, house number", "Address line", "Standardised"), ("City", "City", "Standardised"), ("State", "State", "2-letter code"), ("ZIP", "ZIP + 4", "Returned"), ("Status", "Valid / corrected / invalid", "Message to user")],
    tests=[("Valid address", "Correct address", "Save", "Standardised address returned and saved", "Positive"), ("Corrected address", "Misspelt street", "Save", "Corrected proposal shown", "Positive"),
           ("Invalid address", "Non-existent address", "Save", "Rejected with message", "Negative"), ("Service down", "Provider unavailable", "Save", "Warning; saved as unvalidated", "Negative")],
    logon="Log on to SCv2 as Z_CSR", verify="Check Cloud Integration monitor and the saved address in SCv2 / S/4",
),
"SC-I06": dict(
    title="SEW Portal APIs",
    req="SEW portal move-in, move-out, transfer and budget-billing requests must be processed in S/4 with the same rules as agent requests; business errors must raise an SCv2 case.",
    asis="Portal requests use custom SEW interfaces and a custom program processing MCF move-ins (#56–#59, #380).",
    overview=[("Source → target", "SEW portal → SAP API Management → Cloud Integration → S/4HANA Utilities"), ("Direction / pattern", "Synchronous request / response; asynchronous case creation on error (SC-I04)"),
              ("Middleware / protocol", "REST / JSON; SOAP to S/4 move and budget-billing services"), ("Volume", "[x] portal requests / month (≈111,000 registered users)"),
              ("Security", "OAuth 2.0 (SEW client); TLS 1.2+; payload validation")],
    ops=[("POST /sew/v1/moves/move-in", "Portal move-in", "isu_c4c_v2_move (create) with SC-E01 / SC-E02 rules"), ("POST /sew/v1/moves/move-out", "Portal move-out", "isu_c4c_v2_move"),
         ("POST /sew/v1/moves/transfer", "Portal transfer", "isu_c4c_v2_move / transfer_sec"), ("POST /sew/v1/accounts/{ca}/budget-billing", "Budget-billing request", "isu_c4c_v2_budget_bill_plan")],
    mapping=[("customerId / ca", "Business partner / contract account", "SEW → S/4 IDs"), ("premiseAddress / premiseId", "Premise", "Resolved via object search"), ("moveDate", "Move-in / move-out date", "Direct"),
             ("forwardingAddress", "Forwarding address", "SC-E07 rules"), ("services", "Divisions to move", "SC-E04 if needed"), ("result / errors", "S/4 document ID or messages", "Returned to SEW; error → case")],
    tests=[("Portal move-in", "Valid request", "POST move-in", "Move created in S/4; order / AMI action per SC-E01", "Positive"), ("Portal move-out", "Active customer", "POST move-out", "Move-out created; final-account rules applied", "Positive"),
           ("Portal transfer", "Active customer", "POST transfer", "Both legs created; deposit transferred", "Positive"), ("Budget billing", "Eligible CA", "POST budget-billing", "Plan created in S/4", "Positive"),
           ("Business error", "Backdated beyond limit", "POST move-in", "422 with message; ZMOV case created", "Negative"), ("Invalid token", "Expired token", "Any call", "401", "Negative")],
    logon="Obtain an OAuth token for the SEW client in API Management (test tenant)", verify="Check API Management analytics, Cloud Integration monitor, S/4 documents and SCv2 cases",
),
}
assert sorted(FS) == sorted(d for d in DEV if d.startswith("SC-I"))

TS_ROWS = []
for d, f in FS.items():
    dv = DEV[d]
    bpd, st = STORY.get(d, ("—", None))
    sp = SPEC[d]
    D = BrandedDoc(f"Newport News Waterworks  |  FS {d} {f['title']}", "v0.1  |  26 September 2026")
    D.title(f"Functional Specification – {d} {f['title']}", "SAP Service Cloud V2 interface – with test cases and test scripts",
            "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / Interface (I)"], ["Complexity", dv[5]], ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{bpd} / {st['id'] if st else '—'} (feature {st['feature'] if st else '—'})"],
        ["Processes supported", ", ".join(f"{p} {PROC[p][1]}" for p in sorted(PROCS_BY_DEV.get(d, []), key=lambda v: [int(t) for t in v.split('.')])) or "—"],
        ["Legacy objects replaced", ", ".join(f"#{k} {REG[k][3]}" for k in nums(dv[6])) or "—"],
        ["Status", "Draft v0.1 for functional review; values in [brackets] confirmed with NNWW / partner"],
    ], [1.8, 5.2], size=8)
    D.table(["Version", "Description", "Date", "Author"], [["0.1", "Initial draft from Development Specifications v1.0", DATE, "Nammiai"], ["1.0", "[Approved]", "[Date]", "[Author]"]], [0.8, 3.6, 1.3, 1.3], size=8)
    D.h("1. Business Requirement", 1)
    D.body(f["req"])
    D.h("2. Current Process (As-Is)", 1)
    D.body(f["asis"])
    D.h("3. Interface Overview", 1)
    D.table(["Attribute", "Value"], [list(x) for x in f["overview"]], [1.8, 5.2], size=8)
    D.h("4. Functional Design", 1)
    D.h("4.1 Trigger", 2)
    D.body(sp["trigger"])
    D.h("4.2 Operations / Endpoints", 2)
    D.table(["Operation", "Business meaning", "Processing / backend"], [list(x) for x in f["ops"]], [2.2, 2.2, 2.6], size=7.6)
    D.h("4.3 Field Mapping", 2)
    D.table(["Source field", "Target field", "Rule"], [list(x) for x in f["mapping"]], [1.8, 2.8, 2.4], size=7.6)
    D.h("4.4 Processing Logic", 2)
    for i, s in enumerate(sp["logic"], start=1):
        D.bullet(s, f"Step {i}.")
    D.h("4.5 Output", 2)
    D.body(sp["outputs"])
    D.h("5. Error Handling and Monitoring", 1)
    D.body(sp["errors"])
    for t in ["Failed messages visible in Cloud Integration message monitoring (and API Management analytics for APIs); alerts to the 24/7 support team (RFP §2.2.8)",
              "Retries for asynchronous flows: [3] attempts with back-off, then alert; synchronous flows return a clear error code to the caller",
              "Certificate and credential expiry alerts"]:
        D.bullet(t)
    D.h("6. Security", 1)
    D.body(sp["security"])
    D.h("7. Dependencies", 1)
    D.body(sp["deps"])
    D.h("8. Assumptions and Open Points", 1)
    for t in sp["open"] or ["None"]:
        D.bullet(t)
    D.h("9. Test Cases", 1)
    tcs = [(f"TC-{d[3:]}-{i + 1:02d}", *t) for i, t in enumerate(f["tests"])]
    D.table(["ID", "Scenario", "Preconditions / test data", "Input", "Expected result", "Type"], [list(t) for t in tcs], [0.75, 1.3, 1.6, 1.1, 1.65, 0.6], size=7)
    if st:
        D.body("; ".join(f"Given {g}, when {w}, then {t}." for g, w, t in st["ac"]), bold_lead=f"Enabler story {st['id']} acceptance criteria covered:")
    D.h("10. Test Scripts", 1)
    for t in tcs:
        D.h(f"{t[0]} {t[1]}", 2)
        steps = std_script(t[1:], f["logon"], f["verify"])
        D.table(["Step", "Action", "Expected result", "Actual / pass-fail"], [[i + 1, a, e, ""] for i, (a, e) in enumerate(steps)], [0.45, 3.0, 2.6, 0.95], size=7.4)
        for i, (a, e) in enumerate(steps, start=1):
            TS_ROWS.append([d, t[0], t[1], t[5], i, a, e, "", "Not run"])
    D.h("11. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW process owner", "[Name]", "[Date]"], ["Partner representative (if applicable)", "[Name]", "[Date]"],
                                        ["Nammiai functional lead", "[Name]", "[Date]"], ["Nammiai integration lead", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"FS {d} {f['title'].replace('/', '-')} v0.1.docx")
    D.save(path)
    print(path)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Test Scripts"
hdr = ["Interface", "Test case", "Scenario", "Type", "Step", "Action", "Expected result", "Actual result", "Status"]
wid = [10, 13, 36, 12, 6, 60, 55, 30, 10]
for j, (h, w) in enumerate(zip(hdr, wid), start=1):
    c = ws.cell(row=1, column=j, value=h)
    c.fill, c.font = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
for i, r in enumerate(TS_ROWS, start=2):
    for j, v in enumerate(r, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.font = Font(name="Segoe UI", size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
ws.freeze_panes = "A2"
wb.save(OUT_X)
print(OUT_X, len(TS_ROWS), "steps", sum(len(f["tests"]) for f in FS.values()), "test cases")
