# -*- coding: utf-8 -*-
"""Communication Configuration Service Checklist v1.3: adds, for every service row,
'What the service is used for' and 'Configuration steps', plus a 'Setup Steps' sheet with the
steps shared by all services and the SAP-delivered template list seen in the tenant (10 Dec 2026).

Input : ...Checklist (Meter-to-Cash) v1.2.xlsx (not modified)
Output: ...Checklist (Meter-to-Cash) v1.3.xlsx
Sources: SAP Utilities_V2_ServiceList_April_2026 (SAP Note 3253818 attachment) for API paths and iFlows;
SAP_Utilities_Integration_Complete_Guide.docx (sections 3, 4, 6); Solution Guide SC V2 (35.2, 47.5);
project Integration Guide v1.5.
"""
import os, copy
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
CC = os.path.join(ROOT, "Comunication Configuration")
SRC = os.path.join(CC, "SC V2 Utilities - Communication Configuration Service Checklist (Meter-to-Cash) v1.2.xlsx")
DST = SRC.replace("v1.2.xlsx", "v1.3.xlsx")
SVC_LIST = os.path.join(os.path.dirname(ROOT), "Service Cloud v2 Latest Material", "SAP Utilities_V2_ServiceList_April_2026 (1) (1).xlsx")

# ------------------------------------------------------------------ API paths from SAP service list
paths, iflows = {}, {}
sl = openpyxl.load_workbook(SVC_LIST, data_only=True).active
for r in sl.iter_rows(min_row=2, values_only=True):
    if r[7]:
        k = str(r[7]).replace("\xa0", " ").strip().lower()
        paths[k] = r[2]; iflows[k] = r[1]

# ------------------------------------------------------------------ what each service is used for (row # -> text)
USE = {
1: "Copies every contract account (with business partner, account type, payment terms) from S/4HANA into SC V2, so agents can open the Contract Account workspace and cases can reference it. Initial load plus delta on every create or change.",
2: "Copies points of delivery (the service point per division) from S/4HANA, so the premise shows its water, sewer and other points of delivery.",
3: "Copies connection objects and premises (address, premise type) from S/4HANA. The premise is the anchor for the Premise workspace, utilities search, moves and cases.",
4: "Links each point of delivery to its premise in SC V2, so the premise shows which services it has.",
5: "Agent clicks 'Ping' on an AMI meter (Premise › Devices) to check the meter is communicating before promising a remote reconnect or read.",
6: "Agent sends a remote reconnect (or disconnect) to an AMI meter with the remote-switch flag, e.g. after payment of a disconnected account.",
7: "Agent enters a meter reading (customer read, missed read) on Premise › Meter Reading; S/4HANA creates the meter reading result.",
8: "Agent corrects an existing reading (e.g. implausible or wrongly entered read) on the Meter Reading tab. Replaces the CRM 'Billing Dashboard – correct reading' and implausible-read correction.",
9: "Agent asks S/4HANA to estimate a reading when no actual read is available (e.g. for a bill inquiry).",
10: "Shows the history of AMI pings for the meter, so the agent can see recent communication results.",
11: "Lists the active utilities contracts at the premise (division, move-in date, contract account) on the Premise workspace.",
12: "Shows who is or was the customer at a premise (active and inactive, with move-in and move-out dates) – used to identify the caller and in move checks.",
13: "Shows billed consumption per period (table and graph) on Premise › Billed Consumption. Replaces CRM ZCSMCONS consumption history.",
14: "Shows device details (meter type, serial number, AMI flag, disconnection status) on the premise; used for 'search by meter number'.",
15: "Shows disconnection and reconnection documents for the premise (last ones on the overview), so the agent can answer 'why is my water off'.",
16: "Shows the reading history (actual, estimated, reason, consumption) on the Meter Reading tab.",
17: "Shows the services per division at the premise (installation, rate, billed consumption). Basis of the Premise workspace and the Data Environment replacement.",
18: "Checks a reading against S/4HANA plausibility rules before it is saved, so the agent sees an implausible-read warning immediately.",
19: "Calculates the security deposit during move-in (amount by S/4HANA rules) so the agent can quote and request it.",
20: "Creates the move (move-in, move-out or transfer) in S/4HANA from the guided move wizard – the main move service.",
21: "Dry run of the move: S/4HANA runs all checks and returns errors or warnings before anything is created. Custom NNWW validations surface here.",
22: "Deprecated by SAP – do not add. Move-outs are created with 'Create Move'.",
23: "Changes an existing move (e.g. move date) from Premise › Moving In & Out.",
24: "Changes an existing move-in document (date, readings).",
25: "Changes an existing move-out document (date, final readings).",
26: "Proposes default values (payment terms, account determination, correspondence) when a new contract account is created in the move-in.",
27: "Reads an existing move so the agent can view, change or reverse it.",
28: "Lists the premises linked to a business partner (Account Data Tab), so the agent sees where the customer has or had service.",
29: "Reads the rate category options for the installation so the agent can choose or confirm the rate in the move-in.",
30: "Reads the security deposit that can be transferred to the new premise during a transfer.",
31: "Reads the address of a utilities object (connection object, premise) to show and validate it in the move.",
32: "Utilities search: finds premises, contract accounts, devices or points of delivery by ID, address or meter number (Object Search).",
33: "Assigns or removes a bank account (direct debit / refunds) on a contract account.",
34: "Agent adds a note to a BPEM exception (clarification case) from SC V2.",
35: "Creates a new bank account for the business partner (e.g. to set up direct debit).",
36: "Creates a new contract account, or changes one, from SC V2 (also used in move-in with new account).",
37: "Deletes a bank account of the business partner.",
38: "Generates the IBAN from bank details (mainly non-US; low relevance for NNWW).",
39: "Shows open BPEM exceptions (clarification cases) for the contract account, so the agent sees pending back-office issues.",
40: "Looks up bank master data (bank name, routing/BIC, country) when bank details are entered.",
41: "Shows the business partner's bank accounts.",
42: "Shows the full contract account profile (account type, payment terms, dunning procedure, billing class, correspondence).",
43: "Shows contract account details needed on the bank/payment-method screen.",
44: "Contract account overview: total due, open and payable, future due, ageing buckets – the first financial view the agent sees. Replaces part of the CRM FI Dashboard.",
45: "Shows the incoming/outgoing payment method and bank used on the contract account.",
46: "Changes a bank account of the business partner.",
47: "Calculates charges for a promise to pay before it is created.",
48: "Changes the status of a promise to pay (e.g. kept, broken).",
49: "Creates billing documents (bill a contract) from SC V2. Part of the Billing Dashboard replacement – restrict by role.",
50: "Creates a budget billing plan for the contract account.",
51: "Creates an installment plan for open items.",
52: "Creates an invoice from billing documents. Hidden by default; enable by adaptation for billing super-users only.",
53: "Posts a manual charge or credit on the contract account (FI-CA document). NNWW design keeps postings by S/4 link unless approved otherwise.",
54: "Takes a one-time payment on the contract account (amount due, open items or other amount).",
55: "Creates a payment plan (levelised billing) for the contract account.",
56: "Creates a promise to pay for overdue amounts.",
57: "Deactivates an installment plan.",
58: "Deactivates a payment plan.",
59: "Defers the due date of open items (inline on the Open Items list).",
60: "Deletes a budget billing plan.",
61: "Deletes a payment plan.",
62: "Changes a budget billing plan (amounts, dates).",
63: "Changes an installment plan.",
64: "Changes a payment plan.",
65: "Generates a proposed promise-to-pay schedule the agent can accept or change.",
66: "Monthly bill amounts for the KPI card on the contract account.",
67: "Shows billing documents for the contract account.",
68: "Shows the budget billing plan.",
69: "Shows dunning details on the Collections view.",
70: "Financial KPI data: payment behaviour, monthly bill amounts, number of active plans.",
71: "Financials overview: all financial documents of the last 365 days (payments, invoices, clearings, adjustments).",
72: "Shows installment plans.",
73: "Reads installment plan types and defaults for creating a plan.",
74: "Opens the invoice PDF (bill image) for the agent – key for bill inquiries.",
75: "Lists invoices of the last 365 days on Contract Account › Invoices.",
76: "Lists open items of the last 365 days.",
77: "Open items ageing graph (future due, 0–30, 30–60, 60+ days).",
78: "Lists payments with amount, date, method and clearing status.",
79: "Shows payment plans.",
80: "Payment summary for the financials KPI card.",
81: "Shows promises to pay.",
82: "Shows subsequent billing documents (after reversal and rebill).",
83: "Shows subsequent invoices (after reversal and rebill).",
84: "Reactivates a promise to pay.",
85: "Replaces a promise to pay with a new one.",
86: "Full invoice reversal from Contract Account › Invoices. Restrict to billing super-users.",
87: "Adjustment (partial) reversal of the billing documents of an invoice.",
88: "Reverses open items (FI-CA document reversal).",
89: "Simulates a budget billing plan before creating it.",
90: "Simulates a payment plan before creating it.",
91: "Withdraws a promise to pay.",
92: "Shows correspondence history (letters, notices) on the contract account. Part of the Customer Letter Dashboard replacement.",
93: "Shows dunning history (steps, amounts, dates).",
94: "Simulates the next dunning run for the account, so the agent can tell the customer what happens next.",
95: "Shows returned payments (NSF, returned direct debit).",
96: "Shows security deposits on the contract account.",
97: "Shows write-offs on the contract account.",
98: "Releases, partially releases or reverses a security deposit (status-driven).",
99: "Sets a billing block on a contract.",
100: "Sets a lock (dunning, payment, posting, invoice, interest) on the contract account.",
101: "Removes a lock.",
102: "Reads contract details needed for lock and billing-block handling.",
103: "Shows locks on the contract account.",
104: "Shows utilities data for the business partner (contracts, premises) in the account side panel.",
105: "Removes a billing block.",
106: "Changes a billing block (reason, dates).",
107: "Changes an existing lock (reason, validity).",
108: "Shows external alerts from S/4HANA (e.g. payment arrangement, critical-need, field order) on the customer in Agent Desktop. Replaces CRM 'Customer Alert Count' / 'Set Priority for IC Alerts'.",
109: "Not a SC V2 service: Integration Suite helper that stores Cloud Connector location, S/4 client and host for 'Deploy All'.",
110: "Reads credit worthiness from S/4HANA (e.g. for deposit decisions). Verify availability.",
111: "Reads utilities details (premise, device) when a service order is created in SC V2. Verify availability.",
}

# ------------------------------------------------------------------ service-specific extra steps (by S/4 service, then by row)
EXTRA = {
 "isu_c4c_v2_meter_read": "Reading reasons scoped in S/4 (NNWW: 02, 09, 10). Hide override/estimate for roles that must not use them (adaptation).",
 "isu_c4c_v2_ami": "Only for meters with the AMI remote-switch flag in S/4HANA; AMI head-end integration must work end to end.",
 "isu_c4c_v2_ami_ping": "Only for AMI meters; AMI head-end integration must work end to end.",
 "isu_c4c_v2_consumption": "Optional: Feature Activation Hub › 'Utilities Insights' for the Generate Summary option.",
 "isu_c4c_v2_move": "SC V2: Settings › Utilities › Move Process › General Settings (date limits, country, currency, services per division); move reasons. S/4: move-in/out configuration, BRFplus/dry-run checks for NNWW validations.",
 "isu_c4c_v2_move_in": "As Create Move: Move Process settings in SC V2.",
 "isu_c4c_v2_move_out": "As Create Move: Move Process settings in SC V2. See move-out troubleshooting in SC V2 Move-Out Configuration Guide.",
 "isu_c4c_v2_bp_security_dep": "S/4: security deposit rules (FI-CA) and request types.",
 "isu_c4c_v2_transfer_sec": "S/4: security deposit rules.",
 "isu_c4c_v2_rate_category": "S/4: rate categories per division.",
 "isu_c4c_v2_object_search": "SC V2: enable utilities search / Object Search (work center and mashup as per Solution Guide).",
 "isu_c4c_v2_invoices": "SC V2: Feature Activation Hub › 'Utilities – Invoice Reversal'; import code list Invoice Reversal Reason (Settings › Utilities › General › Import Codelists). Subsequent invoices: SAP Note 3674953. Create Invoice hidden by default – enable by adaptation for authorised roles.",
 "isu_c4c_v2_bill_document": "Subsequent documents: SAP Note 3674953.",
 "isu_c4c_v2_bill_amount": "Prerequisite SAP Note 3431888.",
 "isu_c4c_v2_installment_plan": "SAP Notes 3712828, 3625979. S/4: installment plan types.",
 "isu_c4c_v2_payment_plan": "SAP Notes 3710061, 3669455. Mutually exclusive with budget billing (billing procedure on the account).",
 "isu_c4c_v2_budget_bill_plan": "Mutually exclusive with payment plan (billing procedure on the account).",
 "isu_c4c_v2_promise_to_pay": "S/4: promise-to-pay categories and charges.",
 "isu_c4c_v2_open_items": "SAP Note 3675006 (reversal, deferral).",
 "isu_c4c_v2_dunning": "SAP Note 3677508.",
 "isu_c4c_v2_ca_payment_data": "SAP Note 3691975: new service definition ISU_C4C_V2_CA_PAYMENT_DATA must be created in S/4.",
 "isu_c4c_v2_bank_data": "SAP Notes 3343911, 3681432 (BANK_DELETE, BANK_CHANGE operations). Extensible by Request/Response Exit scripts.",
 "isu_c4c_v2_locks": "SC V2: import lock reason code lists (dunning, payment, interest, invoice, posting, correspondence) – values must match S/4.",
 "isu_c4c_v2_contracts_get": "",
 "isu_c4c_v2_manual_posting": "S/4: main/sub transactions allowed for manual postings; posting authorisation for the integration user's role design.",
 "isu_c4c_v2_otp_create": "S/4: payment lot / clearing settings for one-time payments; payment gateway is outside this service.",
 "isu_c4c_v2_bpem": "S/4: BPEM case categories visible to customer service.",
}
ROW_EXTRA = {
 99: "SC V2: import code lists Billing Block Reason and Release Block Reason.",
 105: "SC V2: import code lists Billing Block Reason and Release Block Reason.",
 106: "SC V2: import code lists Billing Block Reason and Release Block Reason. (Column E of this row reads 'su_c4c_v2_contracts_get' – typo for isu_c4c_v2_contracts_get.)",
}

def steps_for(r, cfg, svc, where, s4, iflow_col, pkg):
    key = str(svc).replace("\xa0", " ").strip().lower()
    path = paths.get(key)
    ifl = iflows.get(key) or iflow_col
    if r in (1, 2, 3, 4):
        proxy = {1: "CO_FKK_MDG_CONTRACT_ACCOUNT_BU", 2: "CO_ISU_C4C_V2_POD_REPL", 3: "CO_ISU_C4C_V2_PREM_CONNOBJ_REP", 4: "CO_ISU_C4C_V2_UTIL_PREMISE_POD"}[r]
        load = {1: "Initial load: DRFIMG business system, BO type DRF_0036, replication model with implementation DRF_0036_3 (PACK_SIZE_BULK 20), run DRF in small chunks. Delta: FQEVENTS event 1031 → FKK_MDG_OUTBOUND.",
                2: "Initial load: report ISU_C4C_V2_TECH_OBJECTS_REPL. Delta: SWE2 event linkage (class CL_ISU_C4C_V2_TECH_OBJ_REP). SAP Note 3484932.",
                3: "Initial load: report ISU_C4C_V2_TECH_OBJECTS_REPL (premise / connection object IDs, logical port, max size). Delta: SWE2 – CONNOBJ CHANGED, PREMISES CREATED + CHANGED, receiver type ISU_C4C_V2_TECHOBJ_REP, class CL_ISU_C4C_V2_TECH_OBJ_REP, linkage active. SAP Note 3484932; BAdI ISU_C4C_V2_TECH_OBJS_REPL optional.",
                4: "Sent with the technical-object replication (report ISU_C4C_V2_TECH_OBJECTS_REPL / SWE2 delta)."}[r]
        return (f"1. SC V2: in your copy of '{cfg}' → Asynchronous Inbound Configurations → Search and Add '{svc}' → communication system U03 → save, activate.\n"
                f"2. Integration Suite: Master Data package → iFlow '{ifl}' → Configure: sender role ESBMessaging.send; receiver = SC V2 tenant host, port 443, Basic auth with the SC V2 inbound credential → Deploy; copy the endpoint ({path}).\n"
                f"3. S/4HANA: SOAMANAGER consumer proxy {proxy} ({s4}) → logical port (default) → URL = iFlow endpoint, SAP RM, SAP Message ID → ping.\n"
                f"4. S/4HANA: {load}\n"
                f"5. Test: create or change one test object in S/4 → check SC V2 Message Monitoring and the record in SC V2.")
    if r == 108:
        return ("1. SC V2: copy SAP-delivered template 'Integrate Customer Insights with Alerts' (do not use Create) → communication system U03 → HTTP Data: Get Alert messages, path /v2/alert → save, activate.\n"
                "2. Integration Suite: deploy 'Get Alerts_Reference Integration Flow' (endpoint /v2/alert) with S/4 receiver.\n"
                "3. S/4HANA: SOAMANAGER binding for isu_c4c_v2_alerts; alert types and texts.\n"
                "4. Test: open a test customer in Agent Desktop (account, individual customer, contact, contract account or premise).")
    if r == 109:
        return ("1. Integration Suite: in each copied Premise and Contract Account package → artifact 'Automated Integration flow Deployment Configurator' → Configure CloudConnectorLocationID, S4Client, S4Host (virtual host), S4Port 443 → Deploy (runtime variables, auto-renewed).\n"
                "2. Then configure all iFlows (sender role ESBMessaging.send; S/4 receiver on-premise proxy, credential) → Deploy All.")
    if r in (110, 111):
        return ("1. Confirm the service in the latest SAP Note 3253818 attachment before configuring.\n"
                f"2. If available: SC V2 HTTP Data → Search and Add '{svc}'; Integration Suite iFlow '{ifl}' deployed; S/4 binding for {s4}.\n"
                "3. Test with a test customer.")
    ex = (EXTRA.get(s4) or "")
    if r in ROW_EXTRA:
        ex = (ex + " " + ROW_EXTRA[r]).strip()
    deprecated = (r == 22)
    if deprecated:
        return "Do not add this service (deprecated by SAP). Use 'Create Move' (row 20) for move-outs."
    s = (f"1. SC V2: in your copy of '{cfg}' → HTTP Data → Search and Add '{svc}' → check API path = {path or '(see SAP Note 3253818)'} → save, activate.\n"
         f"2. Integration Suite: package '{pkg}' → iFlow '{ifl}' configured (Deployment Configurator values, S/4 receiver credential) and deployed.\n"
         f"3. S/4HANA: SE80 package ISU_C4C_PROXY – service definition {s4} active with its operations; SOAMANAGER simplified configuration → binding for {s4} (basic or X.509).\n")
    n = 4
    if ex:
        s += f"{n}. Service-specific: {ex}\n"; n += 1
    s += f"{n}. Test: open a test customer in SC V2 and use the function; errors in Integration Suite monitor and S/4 SRT_UTIL / SLG1."
    return s

# ------------------------------------------------------------------ build workbook
wb = openpyxl.load_workbook(SRC)
ws = wb["Service Checklist"]
hdr_font = copy.copy(ws["Q1"].font); hdr_fill = copy.copy(ws["Q1"].fill); hdr_align = copy.copy(ws["Q1"].alignment)
for col, title, width in ((18, "What the service is used for (agent screen and business use)", 60), (19, "Configuration steps (SC V2 → Integration Suite → S/4HANA)", 95)):
    c = ws.cell(1, col, title); c.font = copy.copy(hdr_font); c.fill = copy.copy(hdr_fill); c.alignment = copy.copy(hdr_align)
    ws.column_dimensions[get_column_letter(col)].width = width
wrap = Alignment(wrap_text=True, vertical="top")
missing = []
for r in range(2, ws.max_row + 1):
    n = ws.cell(r, 1).value
    if not isinstance(n, int):
        continue
    cfg, svc, where, s4, ifl, pkg = (ws.cell(r, c).value for c in (2, 3, 4, 5, 8, 9))
    if s4 == "su_c4c_v2_contracts_get": s4 = "isu_c4c_v2_contracts_get"
    ws.cell(r, 18, USE.get(n, "")).alignment = wrap
    st = steps_for(n, cfg, svc, where, s4, ifl, pkg)
    ws.cell(r, 19, st).alignment = wrap
    if n not in USE: missing.append(n)
    if "(see SAP Note 3253818)" in st and n not in (110, 111): missing.append(("path", n, svc))
ws.auto_filter.ref = f"A1:S{ws.max_row}"

# ------------------------------------------------------------------ Setup Steps sheet (shared steps)
ss = wb.create_sheet("Setup Steps", index=2)
rows = [
 ("Layer", "Step", "What to do", "Where"),
 ("SC V2", "S1 Communication system", "Create communication system U03: Display ID = S/4 business system; Inbound tab: communication user + password or certificate (used as the SC V2 credential in Integration Suite); Outbound tab: HTTPS, host = Integration Suite runtime host (no https://), Basic or certificate → save, activate.", "User Menu › System Settings › Integration › Communication Systems"),
 ("SC V2", "S2 Copy templates", "Filter 'SAP Delivered Communication Configurations'. For each utilities template open → Copy (templates are inactive and can't be changed). Templates confirmed in the tenant on 10 Dec 2026: Utilities Master Data, – Premise, – Move, – Common, – Financials, – Collections, – Contract Account, – Utilities Sales (name truncated), Customer Insights with Alerts.", "System Settings › Integration › Communication Configurations"),
 ("SC V2", "S3 Fill the copy", "Communication system U03; value mapping group 'Integration with SAP S/4HANA'. Master Data: Asynchronous Inbound Configurations → Search and Add the replication services. All others: HTTP Data → Search and Add the services of this checklist; API path must equal the iFlow endpoint path. Save → activate.", "Copied configuration"),
 ("SC V2", "S4 Code lists", "Import S/4 code lists: lock reasons, billing block / release block reasons, invoice reversal reason. Values must match S/4.", "Settings › Utilities › General › Import Codelists"),
 ("SC V2", "S5 Feature Activation Hub", "Activate 'Utilities – Invoice Reversal'; optionally 'Utilities Insights'. Move Process general settings (date limits, country, currency, services).", "Settings › Utilities › Feature Activation Hub / Move Process"),
 ("Integration Suite", "C1 Copy packages", "Discover › Integration → copy the 3 packages: Utilities Master Data Integration, Premise Integration, Contract Account Integration with SAP S/4HANA. Never change SAP originals; extend only with Request/Response Exit scripts.", "Integration Suite › Discover"),
 ("Integration Suite", "C2 Credentials", "Monitor › Manage Security › Security Material: user credential for SC V2 (U03 inbound user) and for S/4 (technical SOAP user). Names must match the iFlow receiver fields.", "Integration Suite › Monitor"),
 ("Integration Suite", "C3 Master Data iFlows", "Configure each replication iFlow: sender role ESBMessaging.send; SC V2 receiver host, port 443, proxy Internet, Basic with SC V2 credential → Deploy; copy endpoint for S/4 logical ports.", "Copied Master Data package"),
 ("Integration Suite", "C4 Premise + CA packages", "Deployment Configurator: CloudConnectorLocationID, S4Client, S4Host, S4Port 443 → Deploy. Configure all iFlows (sender role; S/4 receiver on-premise, S/4 credential; SC V2 receiver) → Deploy All.", "Copied Premise / Contract Account packages"),
 ("Cloud Connector", "K1 Mapping", "Cloud to on-premise: ABAP system, HTTPS, internal host:port → virtual host:443; resource /sap/bc/srt/ (path and sub-paths).", "SCC admin UI"),
 ("S/4HANA", "H1 Certificates", "STRUST: import Integration Suite certificate into SSL client PSE (each client).", "STRUST"),
 ("S/4HANA", "H2 Outbound (replication)", "SOAMANAGER consumer proxies CO_ISU_C4C_V2_PREM_CONNOBJ_REP, CO_FKK_MDG_CONTRACT_ACCOUNT_BU, CO_ISU_C4C_V2_POD_REPL, CO_ISU_C4C_V2_UTIL_PREMISE_POD → default logical port to the iFlow endpoint, SAP RM.", "SOAMANAGER"),
 ("S/4HANA", "H3 Service definitions", "SE80 package ISU_C4C_PROXY: check each isu_c4c_v2_* service definition and its operations; apply SAP Notes (3674953, 3625979, 3669455, 3691975, 3343911, 3681432 …). V1 BAdIs do not apply to V2.", "SE80"),
 ("S/4HANA", "H4 Inbound bindings", "SOAMANAGER › Simplified Web Service Configuration: binding for every isu_c4c_v2_* service used (basic or X.509).", "SOAMANAGER"),
 ("S/4HANA", "H5 Replication", "Contract accounts: DRFIMG + FQEVENTS 1031. Premise / POD: SAP Note 3484932, SWE2 event linkage, report ISU_C4C_V2_TECH_OBJECTS_REPL for initial load.", "DRFIMG, FQEVENTS, SWE2, SE38"),
 ("All", "T1 Test and monitor", "SC V2 Message Monitoring; Integration Suite message monitor; S/4 SRT_UTIL and SLG1. Use test customers only.", "—"),
]
for i, row in enumerate(rows, 1):
    for j, v in enumerate(row, 1):
        c = ss.cell(i, j, v); c.alignment = wrap
        if i == 1:
            c.font = copy.copy(hdr_font); c.fill = copy.copy(hdr_fill)
for col, w in zip("ABCD", (16, 24, 100, 40)):
    ss.column_dimensions[col].width = w
ss.freeze_panes = "A2"

# ------------------------------------------------------------------ Configurations sheet: template status from screenshots
cf = wb["Configurations"]
for r in range(2, cf.max_row + 1):
    b = str(cf.cell(r, 2).value or "")
    if "Collections" in b or "Contract Account" in b:
        cf.cell(r, 4, "SAP template present (10 Dec 2026) – copy and activate")
    if "Utilities Sales" in b:
        cf.cell(r, 4, "SAP template present (name truncated 'Utilit…', 10 Dec 2026) – only if utilities sales in scope")

rm = wb["Read Me"]
rm["B2"] = ("1.3 – 2026-12-10 (Service Checklist: new columns R 'What the service is used for' and S 'Configuration steps' for every service; new Setup Steps sheet "
            "with the shared SC V2 / Integration Suite / Cloud Connector / S/4 steps; SAP-delivered templates confirmed in tenant). " + str(rm["B2"].value))
wb.save(DST)
print(DST, "missing:", missing)
