# -*- coding: utf-8 -*-
"""NNWW - SCv2 Development Inventory and Functional Specification Summaries (22 FRICE-W objects).

Development master data comes from the Solution Design generator (+ BL.EXTRA_DEVS); BPD ownership
and test scenarios from the shared SAFe backlog module; processes from the Solution Design catalogue.

Usage: python build_nnww_scv2_development_specs.py
"""
import os, sys, re, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
os.environ.setdefault("NNWW_SC_LEGACY", "1")  # superseded SC-era document: keeps its SC data (Development Register v1.0)
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_SCv2_Development_Specifications_v1.0.docx")


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
CAT = load("build_nnww_scv2_bpd_catalogue.py", "# ---------------------------------------------------------------- SAFe backlog")
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
REG = SD["REG"]
BACKLOG = BL.build_backlog(CAT["CONSOLIDATED"], CAT["BYID"], DEV, PROC)
OWNER = {st["ref"]: (b, st["id"], st["feature"]) for b, v in BACKLOG.items() for st in v["stories"] if st["type"] == "Enabler story"}
USERS = collections.defaultdict(list)          # dev -> BPDs using it
for x in CAT["CONSOLIDATED"]:
    for c in x[2]:
        for d in [t.strip() for t in CAT["BYID"][c][7].split(",")]:
            if d.startswith("SC-") and x[0] not in USERS[d]:
                USERS[d].append(x[0])
PROCS_BY_DEV = collections.defaultdict(list)
for pid, p in PROC.items():
    for d in [t.strip() for t in p[4].split(",")]:
        if d.startswith("SC-"):
            PROCS_BY_DEV[d].append(pid)


def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return sorted(i for i in out if i in REG)


TYPE = {"E": "Enhancement", "E/I": "Enhancement + interface", "I": "Interface", "X": "Extension", "W": "Workflow", "F": "Form / page", "R": "Report / analytics", "C": "Conversion"}
ORDER = ["SC-E01", "SC-E02", "SC-E03", "SC-E04", "SC-E05", "SC-E06", "SC-E07", "SC-I01", "SC-I02", "SC-I03", "SC-I04", "SC-I05", "SC-I06",
         "SC-X01", "SC-X02", "SC-X03", "SC-X04", "SC-W01", "SC-F01", "SC-R01", "SC-C01", "SC-C02"]

# id -> dict(trigger, inputs, logic[], outputs, errors, security, deps, extra_tests[(g,w,t)], open[])
SPEC = {
    "SC-E01": dict(
        trigger="Move-in, move-out or transfer created or changed through the S/4 move services used by SCv2 (isu_c4c_v2_move), the SEW portal API (SC-I06) or mass-move processing",
        inputs="Installation, premise, device and AMI flag (SC-E06), division, move date, move reason, owner allocation, hydrant flag, open orders for the device location",
        logic=["Read installation, device and premise data per installation of the move", "Call BRFplus application Z_CS_MOVE_SO_DET (functions for move-in and move-out)",
               "Decision table returns one action: AMI connection-status change (valve open / close + read order), turn-on, turn-off, install meter, remove meter (hydrant) or none",
               "Create the S/4 PM order or the AMI connection-status change request with the move date (system date if backdated)", "Return order / document ID and message to the move result shown in SCv2"],
        outputs="PM order or AMI connection-status change document; message in the SCv2 move result; case timeline entry via standard move status",
        errors="No matching rule → default field order and BPEM case; order creation failure → BPEM case and warning in SCv2; duplicate open order → no new order, message returned",
        security="Runs under the integration user; decisions logged in the BRFplus trace; change documents on orders",
        deps="SC-E06 AMI flag; S/4 AMI framework and Sentryx connection-status services; NNWW PM order types; exact S/4 move hook point to be confirmed in the target release",
        extra=[("a move-in on a premise with an open turn-on order", "the move is saved", "no duplicate order is created and a message is returned")],
        open=["Confirm the released hook point in the target S/4 release", "Final decision-table rules from BPD-02 workshop 2"]),
    "SC-E02": dict(
        trigger="SCv2 move wizard dry-run checkpoints (initial load, BP selection, date selection, Next / Previous) and final save",
        inputs="Business partner, contract account, premise, move date, move reason, deposit data, bankruptcy / critical-need attributes (SC-X03)",
        logic=["Request exit on the Simulate / Create Move iFlow passes NNWW attributes to S/4", "BRFplus validation function checks open orders, bankruptcy, deposit rules and date limits",
               "Messages (error / warning / info) returned through the response exit and shown in the wizard", "At move-out, S/4 determination sets final-account payment method and dunning procedure"],
        outputs="Validation messages in SCv2; final-account attributes on the S/4 contract account",
        errors="Service timeout → standard wizard error, nothing saved; rule error → logged and generic message",
        security="No additional authorisation; messages must not expose other customers' data",
        deps="SC-X03 extension fields; iFlow request / response exits; BRFplus transports",
        extra=[("a backdated move beyond the limit", "the date step runs", "an error message blocks the move")],
        open=["Deposit and backdating rules from BPD-02 workshops"]),
    "SC-E03": dict(
        trigger="Customer Hub load for a contract account, premise, account or individual customer (called on every load)",
        inputs="Context entity and ID, user, logon language (SAP external-alert request)",
        logic=["S/4 function module (copy of demo ISU_C4C_V2_ALERTS_GET, Note 3618340) reads NNWW flags: critical-need, bankruptcy, PromisePay enrolment / lock, returned payments, safety",
               "Builds alert list with signalType, object, message, icon and colour (red / yellow / green)", "Integration flow from SAP sample 'Get Alerts' returns the list to SCv2"],
        outputs="Alerts section on Customer Hub, contract account and premise",
        errors="Timeout or error → no alerts shown, error logged in Cloud Integration; never blocks the Customer Hub",
        security="Alert text must not include sensitive medical details – code only",
        deps="Communication configuration 'Integrate Customer Insights with Alerts'; Alerts section enabled by adaptation",
        extra=[("no alert conditions for the customer", "the hub loads", "no alerts section entries are shown")],
        open=["Final alert list, wording and priorities (BPD-03 workshop 5)"]),
    "SC-E04": dict(
        trigger="Services step of the move wizard (build only if SAP confirms NNWW division categories are excluded)",
        inputs="Installations and divisions of the premise",
        logic=["Option A: response exit maps NNWW sewer / solid-waste installations into the services list", "Option B: S/4 determination adds sewer / solid-waste contracts automatically when water is moved in"],
        outputs="Sewer and solid-waste services moved in with water",
        errors="Unknown division → service shown as read-only with message",
        security="—", deps="SAP confirmation of supported division categories (01, 02, 03, 91)",
        extra=[], open=["SAP / NNWW decision between option A and B"]),
    "SC-E05": dict(
        trigger="Meter-reading entry in the Premise workspace; code-list import",
        inputs="NNWW meter-reading reason codes",
        logic=["Extend report ISU_C4C_V2_CODE_LIST_MAPPING output with NNWW reasons", "S/4 enhancement accepts the additional reasons in the meter-read service"],
        outputs="Additional reasons selectable in SCv2", errors="Unsupported reason → S/4 message returned", security="Override reasons restricted by role",
        deps="Code-list import", extra=[], open=["List of reasons NNWW agents need"]),
    "SC-E06": dict(
        trigger="Premise device view load; Remote Reconnect action",
        inputs="Device, device category, AMI (Sentryx) assignment, disconnection document",
        logic=["EHP_ISU_C4C_DEVICE_AMI (spot ES_DEVICE_DATA) flags Sentryx meters as AMI", "EHP_ISU_C4C_AMI_RECONNECT_DER (spot ES_ISU_C4C_PREMISE) derives reconnect eligibility"],
        outputs="AMI features and Remote Reconnect available for Sentryx meters", errors="Missing AMI assignment → treated as non-AMI",
        security="Remote Reconnect restricted to collections role", deps="S/4 AMI framework (Sentryx AMS)", extra=[], open=[]),
    "SC-E07": dict(
        trigger="Mailing-address step of move-in and move-out (build only if SAP defaults don't fit)",
        inputs="Premise, customer and forwarding addresses; NNWW address rules",
        logic=["EHP_ISU_C4C_ADDRESS_LOGIC_MI (spot ES_ISU_C4C_MOVE_EDIT) applies move-in mailing rules", "EHP_ISU_C4C_ADDRESS_LOGIC_MO (spot ES_ISU_C4C_MOVEOUT_EDIT) applies forwarding rules"],
        outputs="Mailing / forwarding address on the contract account", errors="Invalid address → message (with SC-I05 validation)", security="—",
        deps="SC-I05", extra=[], open=["Confirm whether standard defaults suffice"]),
    "SC-I01": dict(
        trigger="Telephony events from the contact-centre platform (NOTIFY, ACCEPT, END, TRANSFER)",
        inputs="ANI, CAD fields (CustomerID, Custom_1 contract account, Custom_2 IVR intent, Custom_3 IVR authentication flag), recording ID",
        logic=["Vendor widget posts events to SCv2 (postMessage JSON)", "NOTIFY: SCv2 identifies customer by ANI / contract account", "ACCEPT: screen-pop Customer Hub and create interaction",
               "END: complete interaction with duration and recording link; TRANSFER: pass context to next agent"],
        outputs="Screen-pop, interaction with channel data and recording link", errors="Unknown ANI → customer search opens; widget unavailable → agent works without screen-pop, calls logged manually",
        security="Provider domain in Content Security Policy; SSO / short-lived tokens; no card data in CAD", deps="Contact-centre vendor selection with SCv2 widget support",
        extra=[("an ANI linked to several customers", "the call is offered", "a selection list is shown")], open=["Vendor and adapter availability"]),
    "SC-I02": dict(
        trigger="IVR self-service requests from the new IVR",
        inputs="Authenticated contract account / PIN, request type, amount / date for arrangements",
        logic=["API Management exposes: balance, last payment, bill due date, promise to pay, instalment plan eligibility", "Cloud Integration calls S/4 services (isu_c4c_v2 financial / collections services or released APIs)",
               "Responses mapped to IVR-friendly JSON; promise to pay created in S/4 within NNWW rules"],
        outputs="IVR answers and S/4 promise-to-pay / instalment documents", errors="Business rule rejection → IVR message code; technical error → transfer to agent with context",
        security="OAuth 2.0 client credentials; rate limiting; no PII beyond account masked data", deps="IVR vendor; S/4 services active",
        extra=[("an ineligible account", "a promise to pay is requested", "a rejection code is returned and nothing is created")], open=["Final IVR function list"]),
    "SC-I03": dict(
        trigger="Save / replication of an SCv2 service order; S/4 service-order status notification",
        inputs="SCv2 service order header (type, priority, account, dates) and extension fields (premise, installation, device, connection object)",
        logic=["Outbound: SAP iFlow 'Replicate service order from SCv2 to S/4HANA' calls the NNWW extensibility iFlow (ProcessDirect) to map utilities reference objects",
               "S/4 creates maintenance service order MSO1 / MSI1; order-type mapping creates the PM order", "Inbound: ServiceOrderNotification_Out → SAP iFlow with 'Support for Utilities' application extension maps status back"],
        outputs="S/4 maintenance service order and PM order; S/4 order number and status in SCv2", errors="Replication failure → SCv2 message monitoring with retry; missing premise → SCv2 validation (SC-X04) prevents save",
        security="Technical users per SAP guide; value mappings controlled", deps="S/4HANA Service configuration (Maintenance Service for Utilities); value mappings; Clevest PM interface",
        extra=[("a cancelled SCv2 service order", "it replicates", "the S/4 order is rejected and the PM order set to do not execute")], open=["Name of SAP's utilities extension iFlow (raise with SAP)"]),
    "SC-I04": dict(
        trigger="S/4 events: BPEM escalation needing contact, AMI alert case, instalment-plan deactivation, portal move exception, Cityworks repair",
        inputs="Event type, business partner, contract account, premise, reference document",
        logic=["S/4 outbound message (SOAP / bgRFC) to Cloud Integration", "Map event to SCv2 case type / category or interaction", "Call SCv2 case or interaction API; de-duplicate by reference document"],
        outputs="SCv2 case (e.g., ZBPM, ZMTR, ZMOV) or timeline interaction", errors="SCv2 unavailable → retry 3 times, then alert to support",
        security="Communication user with case-create rights only", deps="Case types and catalogs configured; S/4 event triggers",
        extra=[("the same event received twice", "it is processed", "only one case exists")], open=["Final event list"]),
    "SC-I05": dict(
        trigger="Address create / change in SCv2 (account, individual customer, contract-account mailing address) and new premises",
        inputs="Street, city, state, ZIP",
        logic=["Call address-validation service through Cloud Integration", "Return standardised address or error", "Apply premise address formatting (CL_ISU_C4C_V2_OBJECT_ADDRESS) where needed"],
        outputs="USPS-standardised address", errors="Service unavailable → warning, address saved with 'unvalidated' flag",
        security="No customer identifiers sent to the service beyond the address", deps="Address-validation provider decision; retires monthly USPS table loads if agreed",
        extra=[], open=["Validation provider and licence"]),
    "SC-I06": dict(
        trigger="SEW portal requests: move-in, move-out, transfer, budget billing, payment posting",
        inputs="Portal customer / account, premise, dates, plan and payment data",
        logic=["API Management endpoints for SEW", "Cloud Integration calls the same S/4 move / budget-billing / payment services as SCv2", "Business errors create an SCv2 case (pattern SC-I04)"],
        outputs="S/4 documents; portal response; SCv2 case on exception", errors="Validation error → portal message + case; technical error → retry and alert",
        security="OAuth 2.0; SEW-specific client; payload encryption in transit", deps="SEW API contract; SC-E01 / SC-E02 rules",
        extra=[], open=["SEW API specifications"]),
    "SC-X01": dict(
        trigger="Agent action 'Request Letter' on a case or contract account",
        inputs="Letter type (13 CSR letters), case, contract account, delivery channel",
        logic=["Entity-based custom service 'Letter Request' in SCv2", "On save, event to Cloud Integration → S/4 correspondence / output request", "Correspondence ID returned; timeline entry created"],
        outputs="Letter produced by S/4 output management (print via Datamatx or e-mail); correspondence history", errors="S/4 error → request status 'Failed' with message; agent retries",
        security="Letter types restricted by role", deps="S/4 Adobe forms (retained, clean-core rebuild)", extra=[], open=["Final letter catalogue (BPD-08 workshop 1)"]),
    "SC-X02": dict(
        trigger="Agent clicks a mashup / deep link in the Customer Hub, case or premise",
        inputs="Context IDs (premise, contract account, BPEM case, device, order)",
        logic=["URL mashups to S/4 Fiori apps (owner allocation, BPEM processing, implausible reads, backflow device, service-order list) with parameters", "Read-only Sentryx hourly-usage mashup via API Management"],
        outputs="S/4 / Sentryx screens in context under SSO", errors="Target unavailable → browser message; no data change in SCv2",
        security="SSO through IAS; S/4 authorisations apply", deps="Work Zone / Fiori launchpad; Sentryx API", extra=[], open=[]),
    "SC-X03": dict(
        trigger="Create / change of extended entities and replication in both directions",
        inputs="Extension fields on case, account / individual customer, contract account, premise, move and service order",
        logic=["Create extension fields in SCv2 (≤150 per root entity)", "Map in iFlow custom / request / response exits (ProcessDirect)", "S/4 proxy extension (e.g., Premise_ConnOBJ) and BAdI ISU_C4C_V2_TECH_OBJS_REPL for replication"],
        outputs="NNWW attributes available in SCv2 screens, rules, routing and analytics", errors="Mapping error → replication message in monitoring",
        security="Sensitive flags visible by role only", deps="SAP iFlows copied (not edited)", extra=[], open=["Final field list per entity"]),
    "SC-X04": dict(
        trigger="Save of case, move, contract account, customer or service order",
        inputs="Entity data and extension fields",
        logic=["Validations (≤20 per entity): e.g., adjustment amount / reason mandatory, premise mandatory for field cases, no duplicate open order", "Determinations (≤10 per entity): priority from category / critical-need, regulatory flag",
               "External pre-hook on Case to a Cloud Integration endpoint checking open S/4 orders / BPEM"],
        outputs="Blocking errors or warnings; derived field values", errors="Hook timeout → save proceeds with warning (non-blocking)",
        security="Custom logic enabled by SAP support ticket", deps="Custom-logic enablement; not transported by change project – re-key per tenant", extra=[], open=[]),
    "SC-W01": dict(
        trigger="Manual posting, credit or refund above threshold initiated from SCv2 outside a case approval",
        inputs="Contract account, amount, reason, requester",
        logic=["S/4 flexible workflow (or SAP Build Process Automation) starts approval by amount band", "Approver decides in My Inbox", "Posting executed on approval; status back to SCv2"],
        outputs="Approved posting in S/4; audit trail", errors="Rejection → requester notified; no posting",
        security="Segregation of duties: requester ≠ approver", deps="Approval matrix from NNWW Finance", extra=[], open=["Thresholds"]),
    "SC-F01": dict(
        trigger="Agent chooses card payment in SCv2",
        inputs="Contract account, amount (token / reference only)",
        logic=["SCv2 mashup opens the SEW hosted payment page with account reference", "Customer card data entered only in SEW", "SEW posts the payment through the existing SEW → S/4 payment interface"],
        outputs="Payment confirmation; payment visible in SCv2 Financials", errors="Declined → SEW message; no SAP posting",
        security="PCI: no card data in SCv2, Integration Suite or S/4", deps="SEW hosted-page capability", extra=[], open=["SEW confirmation of hosted page for agents"]),
    "SC-R01": dict(
        trigger="Scheduled / on-demand analytics",
        inputs="SCv2 cases and interactions; S/4 move and portal data",
        logic=["Copy SAP standard stories (Case Insights, Agents Performance, Case Escalation, SLA Compliance)", "S/4 CDS views for move and portal statistics"],
        outputs="Supervisor dashboards", errors="—", security="Stories published to supervisor role", deps="SAC single sign-on", extra=[], open=["KPI list"]),
    "SC-C01": dict(
        trigger="Migration cycle (mock loads and cutover)",
        inputs="CRM interaction records, notes and statuses for the last 24 months",
        logic=["Extract from CRM 7.0", "Map class / action to SCv2 categories; map BP / contract account to SCv2 IDs", "Load via SCv2 Data Import as interactions / cases with notes; keep original date in an extension field",
               "Reconcile counts"],
        outputs="Historic contacts on SCv2 timelines", errors="Rejected records reported and corrected between mocks",
        security="Imported records take the importing user – original user and date stored in extension fields", deps="Initial load (SC-C02) complete", extra=[], open=["Archive approach for history older than 24 months"]),
    "SC-C02": dict(
        trigger="Initial load after S/4 conversion and CVI",
        inputs="Contract accounts, technical objects, business partners, products",
        logic=["Cleanse BP address usage, account locks and technical master data (reuse logic of legacy sync programs as checks)", "Load contract accounts (DRF_0036) → technical objects (ISU_C4C_V2_TECH_OBJECTS_REPL) → BPs (DRF 986_3) → products",
               "Verify External ID mapping and message monitoring"],
        outputs="Replicated master data in SCv2", errors="Failed messages reprocessed; data fixes in S/4",
        security="Loads under integration users", deps="CVI for 357,078 customers; SAP notes and proxies", extra=[], open=[]),
}
assert set(SPEC) == set(ORDER) == set(DEV), (set(DEV) ^ set(ORDER))

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Development Specifications", "v1.0  |  26 September 2026")
D.title("Development Inventory and Functional Specifications", "22 FRICE-W developments for the SAP Service Cloud V2 front office – one specification summary per object",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Development Specifications v1.0 – functional specification summaries (input to detailed FS / TS)"],
    ["Basis", "Solution Design v1.1 (§6), Case Management and Extensibility Design v1.1, BPD Catalogue v1.3, BPD Workshop Pack v1.1, SAFe backlog (enabler stories), RICEFW Register v1.0"],
    ["Principles", "Clean core: released APIs, enhancement points, BRFplus, SAP iFlow extension points; no modification of SAP code or SAP iFlows"],
], [1.5, 5.5], size=8.5)

D.h("1. Inventory", 1)
cnt_t = collections.Counter(TYPE[DEV[d][1]] for d in ORDER)
cnt_c = collections.Counter(DEV[d][5] for d in ORDER)
D.body(f"{len(ORDER)} developments: " + ", ".join(f"{v} {k.lower()}" for k, v in cnt_t.items()) + f". Complexity: {cnt_c['High']} High, {cnt_c['Medium']} Medium, {cnt_c['Low']} Low.")
D.table(["ID", "Type", "Development", "Owning BPD", "Used by", "Cmplx", "Enabler story"],
        [[d, TYPE[DEV[d][1]], DEV[d][2], OWNER[d][0] if d in OWNER else "—", ", ".join(USERS.get(d, [])) or "—", DEV[d][5], OWNER[d][1] if d in OWNER else "—"] for d in ORDER],
        [0.6, 1.15, 2.0, 0.75, 1.2, 0.6, 0.7], size=7.2, bold_col=5, bold_vals=("High",))

for d in ORDER:
    dv, sp = DEV[d], SPEC[d]
    D.page_break()
    D.h(f"{d} {dv[2]}", 1)
    D.table(["Attribute", "Value"], [
        ["Type / complexity", f"{TYPE[dv[1]]} / {dv[5]}"],
        ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{OWNER[d][0]} / {OWNER[d][1]} (feature {OWNER[d][2]})" if d in OWNER else "—"],
        ["BPDs using it", ", ".join(USERS.get(d, [])) or "—"],
        ["Processes supported", ", ".join(f"{p} {PROC[p][1]}" for p in sorted(PROCS_BY_DEV.get(d, []), key=lambda v: [int(t) for t in v.split('.')])) or "—"],
        ["Legacy objects replaced", ", ".join(f"#{k} {REG[k][3]}" for k in nums(dv[6])) or dv[6]],
    ], [1.7, 5.3], size=7.6)
    D.body(dv[3], bold_lead="Purpose / scope:")
    D.table(["Aspect", "Specification"], [
        ["Trigger", sp["trigger"]],
        ["Inputs", sp["inputs"]],
        ["Processing logic", "\n".join(f"{i + 1}. {s}" for i, s in enumerate(sp["logic"]))],
        ["Outputs", sp["outputs"]],
        ["Error handling", sp["errors"]],
        ["Security / authorisation", sp["security"]],
        ["Dependencies / prerequisites", sp["deps"]],
    ], [1.7, 5.3], size=7.6)
    tests = list(BL.ENABLERS.get(d, [])) + sp["extra"]
    if tests:
        D.table(["#", "Test scenario (Given / When / Then)"], [[i + 1, f"Given {g}, when {w}, then {t}."] for i, (g, w, t) in enumerate(tests)], [0.4, 6.6], size=7.6)
    if sp["open"]:
        D.body("; ".join(sp["open"]), bold_lead="Open points:")

D.save(OUT)
print(OUT, len(ORDER))
