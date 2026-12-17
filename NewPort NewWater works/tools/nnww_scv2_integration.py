# -*- coding: utf-8 -*-
"""Single source for the SCv2 integration deliverables (11 December 2026).

Facts come from the BPD drafts v0.2, the Configuration Guide v1.4 and the alignment module. Used by the gap designs
v1.1, CDD 08 v0.2, the Integration Design, the interface register / test scripts and the communication-configuration
checklist, so that all of them tell the same story.
"""
import nnww_scv2_alignment as AL

# designs revised to v1.1 by this alignment (the integration builds); D1, D2 and D9 stay as issued (v1.0)
FDD_V11 = ("D3", "D4", "D5", "D6", "D7", "D8", "G10", "G11", "G12")


def fdd_ver(g):
    return "v1.2" if g == "G10" else "v1.1" if g in FDD_V11 else "v1.0"


def fdd_name(g):
    return f"Utility_Client_SCv2_{g}_FDD_TDD_{fdd_ver(g)}.docx"


# ------------------------------------------------------------------ S/4HANA events to SvC (D4)
# id, event, source in S/4HANA, SvC result, case type, priority, routed to, BPD, anchor of the timeline entry
EVENTS = [
    ("EV-01", "Instalment plan deactivated by dunning", "FI-CA (instalment plan)", "Timeline entry", "–", "–", "–", "BPD-05"),
    ("EV-02", "Move date changed outside SvC", "IS-U move-in / move-out", "Timeline entry", "–", "–", "–", "BPD-02"),
    ("EV-03", "Charge or credit posted to the account in S/4HANA", "FI-CA posting", "Timeline entry", "–", "–", "–", "BPD-04"),
    ("EV-04", "Bankruptcy processed", "FI-CA lock / bankruptcy move", "Timeline entry + case", "ZBPM", "Normal", "Billing by the team rule; back-office specialist by the employee rule (confirm Credit & Collections)", "BPD-05"),
    ("EV-05", "BPEM exception escalated because the customer must be contacted (billing outsort, implausible read, move-in without meter)", "BPEM clarification case", "Case", "ZBPM", "Normal", "Billing", "BPD-03"),
    ("EV-06", "BPEM exception related to a disconnection", "BPEM clarification case", "Case", "ZBPM", "Urgent", "Billing (confirm Credit & Collections)", "BPD-05"),
    ("EV-07", "Portal, mass or hydrant move that S/4HANA could not process", "BPEM clarification case raised by the portal interface or the move run", "Case", "ZMOV", "Normal", "Customer Service Center", "BPD-02"),
    ("EV-08", "Letter produced or failed", "FI-CA correspondence", "Timeline entry and letter status on the case", "–", "–", "–", "BPD-08"),
]
EVENT_HEAD = ["ID", "Event", "Source in S/4HANA", "Result in SvC", "Case type", "Priority", "Team", "BPD"]
NOT_D4 = [
    ("Service-order status (created, completed, cancelled)", "SAP-delivered service-order integration; autoflow sets the case to Z2 / Z5"),
    ("AMI alerts, leak events and connection status", "Outside SvC – handled in S/4HANA and Sentryx; only a BPEM exception that needs customer contact arrives as EV-05"),
    ("Portal transactions and IVR self-service", "Outside SvC – SEW portal and Zoom IVR integrate with S/4HANA; the result is read live from S/4HANA"),
    ("Alerts (critical need, disconnection, bankruptcy …)", "G12 – read live on every panel load, not pushed as events"),
]

# ------------------------------------------------------------------ value mappings
VALUE_MAPS = [
    ("ZCS_EVENT_ACTION", "D4", "S/4HANA event type → timeline event or case type, priority", "EV-01 … EV-08; unknown event: no case, log and alert", "BPD-03"),
    ("UC_SCV2_S4_LETTER", "D3 / D7", "Letter code L01–L13 → S/4HANA correspondence type Z3xx", "Letter list to be reconciled (13 or 16) before the build", "BPD-08"),
    ("ZCS_WRAPUP_REASON", "D8", "Zoom wrap-up code → interaction reason (phone catalog)", "Only if the wrap-up stays in Zoom – one place, not both", "BPD-03"),
    ("Service-order type", "Configuration", "ZLK, ZPF, ZTO, ZMT, ZMS, ZWQ, ZNC, ZHY → MSO1 with the item category per process", "Final order types with the S/4HANA team", "BPD-06"),
    ("Service-order priority", "Configuration", "Immediate / Urgent / Normal / Low → PM priority 1 / 2 / 3 / 4", "No 'High'", "BPD-06"),
    ("Service-order user status", "Configuration", "Released, Dispatched, En route, On site, Completed, Unable to complete ← S/4HANA", "Set from S/4HANA only", "BPD-06"),
    ("Service-order rejection reason", "Configuration", "Customer cancelled, Duplicate, No access, Resolved by phone, Created in error → S/4HANA reason", "Cancel in SvC rejects the S/4HANA order", "BPD-06"),
    ("Party role / relationship", "Configuration", "Z01 property manager / landlord, Z02 authorised party, Z03 third-party agency, Z04 contractor / plumber ↔ S/4HANA relationship types", "Rule for missing mapping: Raise Error. No automatic e-mails to Z02", "BPD-01"),
    ("Region / county, title", "Configuration", "Only where S/4HANA keys differ from SvC", "Region: Raise Error; title: Pass-Through", "BPD-01"),
]

# ------------------------------------------------------------------ interface register of the SvC scope
# id, name, direction, pattern, delivery, owner BPD, case types touched, trigger, error owner
REGISTER = [
    ("STD-01", "Business partner and relationships", "S/4HANA ↔ SvC", "Asynchronous replication", "SAP-delivered (master-data integration)", "BPD-01", "ZACC", "DRF outbound 986_3; change in SvC", "Master data"),
    ("STD-02", "Contract account", "S/4HANA → SvC", "Asynchronous replication", "SAP-delivered (utilities master data)", "BPD-01", "–", "DRF_0036_3; FQEVENTS 1031", "Master data"),
    ("STD-03", "Premise, connection object, point of delivery and premise–PoD link", "S/4HANA → SvC", "Asynchronous replication", "SAP-delivered (utilities master data)", "BPD-01", "–", "ISU_C4C_V2_TECH_OBJECTS_REPL; SWE2", "Master data"),
    ("STD-04", "Service products", "S/4HANA → SvC", "Asynchronous replication", "SAP-delivered (product replication)", "BPD-06", "ZFLD, ZNSV", "Product change", "Master data"),
    ("STD-05", "Move services", "SvC → S/4HANA", "Synchronous", "SAP-delivered (Move, 14 operations)", "BPD-02", "ZMOV (exceptions only)", "Move wizard", "Billing back office"),
    ("STD-06", "Premise, meter-reading and consumption services", "SvC → S/4HANA", "Synchronous", "SAP-delivered (Premise, 14 operations)", "BPD-06", "ZHBL, ZMTR", "Premise and meter tabs", "Metering"),
    ("STD-07", "Financial services", "SvC → S/4HANA", "Synchronous", "SAP-delivered (Financials, 45 operations)", "BPD-04 / BPD-05", "ZBIL, ZADJ, ZPAY", "Financials tab", "Billing"),
    ("STD-08", "Contract account, bank and BPEM services", "SvC → S/4HANA", "Synchronous", "SAP-delivered (Common, 14 operations)", "BPD-01 / BPD-05", "ZACC, ZPAY, ZBPM", "Contract account", "Billing"),
    ("STD-09", "Locks and billing blocks", "SvC → S/4HANA", "Synchronous", "SAP-delivered (Contract Account, 9 operations)", "BPD-05", "ZCOL, ZADJ", "Locks tab", "Credit & Collections"),
    ("STD-10", "Collections, deposits and correspondence history", "SvC → S/4HANA", "Synchronous", "SAP-delivered (Collections, 7 operations)", "BPD-05", "ZCOL, ZPAY", "Collections tabs", "Credit & Collections"),
    ("STD-11", "Service order", "SvC → S/4HANA", "Asynchronous with ID return", "SAP-delivered (service-order integration) + extension mapping by configuration", "BPD-06", "ZFLD, ZMTR, ZHBL, ZNSV, ZINC, ZWQL", "Service order created from the case", "Field Services Dispatch"),
    ("STD-12", "Service-order status", "S/4HANA → SvC", "Asynchronous", "SAP-delivered (ServiceOrderNotification_Out + 'Support for Utilities')", "BPD-06", "as STD-11", "S/4HANA order status", "Field Services Dispatch"),
    ("D3", "Letters and forms in S/4HANA correspondence", "S/4HANA → Datamatx / e-mail", "File / e-mail output", "Build – S/4HANA workstream", "BPD-08", "ZADJ, ZHBL, ZCMP, ZBKF, ZPAY, ZMOV, ZWQL", "Letter request or S/4HANA user", "Forms team"),
    ("D4", "S/4HANA events to the timeline and ZBPM / ZMOV cases", "S/4HANA → SvC", "Asynchronous", "Build – Integration Suite (SOW agreement needed)", "BPD-03", "ZBPM, ZMOV", "EV-01 … EV-08", "Integration support"),
    ("D5", "Cityworks work-order number to the case", "Cityworks → SvC", "Asynchronous", "Build – Integration Suite (SOW agreement needed)", "BPD-06", "ZINC, ZNSV, ZFLD", "Work order created / closed", "Field Services Dispatch"),
    ("D6", "PromisePay plan status on the contract account", "S/4HANA → SvC", "Synchronous (response exit)", "Optional build", "BPD-05", "ZPAY", "Contract account opened", "Credit & Collections"),
    ("D7", "Letter request from the case", "SvC → S/4HANA", "Synchronous", "Optional build", "BPD-08", "ZADJ, ZHBL, ZCMP, ZBKF, ZPAY, ZMOV, ZWQL", "Request Letter", "Integration support"),
    ("D8", "Zoom Contact Center adapter", "Zoom ↔ SvC", "Browser events + API", "Build only if Zoom has no delivered adapter", "BPD-03", "all agent-created types", "Call events", "Contact-center administrator"),
    ("G10", "USPS postal reference data", "USPS → S/4HANA", "Monthly file", "Option A: S/4HANA data task; option B: SAP standard integration with SAP Data Quality Management; option C: HERE Maps, no integration", "BPD-01", "ZACC", "Monthly job; address change", "Master data"),
    ("G11", "Secure card-payment page", "SvC → gateway → S/4HANA", "Hosted page", "Optional build", "BPD-05", "ZPAY", "Take card payment", "Finance"),
    ("G12", "External business alerts A01–A08", "SvC → S/4HANA", "Synchronous", "S/4HANA function module + delivered iFlow", "BPD-03", "–", "Agent Desktop, premise, contract account, move wizard", "Integration support"),
]
REG_HEAD = ["ID", "Interface", "Direction", "Pattern", "Delivery", "BPD", "Case types", "Trigger", "Error owner"]

OUTSIDE = [
    ("AMI: Sentryx / MDM", "S/4HANA AMI services", "BPD-06", "Usage seen by link to Sentryx; results arrive through the S/4HANA data SvC reads"),
    ("SEW portal and payments", "S/4HANA (move, budget billing, payment, correspondence)", "BPD-02 / BPD-05 / BPD-08", "Failed portal moves arrive as ZMOV (EV-07), other exceptions as ZBPM (EV-05), both through D4"),
    ("Zoom IVR self-service", "S/4HANA", "BPD-05 / BPD-08", "SvC receives only the caller context on the call (D8)"),
    ("Clevest", "S/4HANA PM orders", "BPD-06", "Status returns with the standard service-order integration"),
    ("Cityworks work orders, GIS, AME", "S/4HANA", "BPD-06", "Only the work-order number comes to the case (D5)"),
    ("PromisePay, Bank of America, City Finance / MUNIS", "S/4HANA FI-CA", "BPD-05", "Plan status visible only if D6 is agreed"),
    ("HRSD and James City County", "S/4HANA third-party disconnection documents and extracts", "BPD-05", "Documents visible on the contract account; ZTPJ cases are created by agents"),
    ("Datamatx", "S/4HANA output management", "BPD-04 / BPD-08", "Correspondence history read from S/4HANA"),
]

# ------------------------------------------------------------------ open decisions
DECISIONS = [
    ("IN-01", "ZBPM has no category codes in the Configuration Guide, so bankruptcy and disconnection exceptions cannot be routed by category. Define the categories or let the interface set the team.", "BPD-03", "Before the D4 build"),
    ("IN-02", "Team for bankruptcy and disconnection exceptions: the rule table sends every ZBPM to Billing; the business may prefer Credit & Collections.", "BPD-05", "Before the D4 build"),
    ("IN-03", "Confirm that case routing runs for cases created by API. If not, the interface sets the team from the mapping.", "Integration / BPD-03", "D4 prototype"),
    ("IN-04", "Agreement under the SOW (change control §4.5.1) for D4, D5 and the optional D6, D7, D8 and G11.", "City / SI", "Design sign-off"),
    ("IN-05", "Event Mesh is not confirmed on the Bill of Materials; D4 uses S/4HANA outbound messages to Cloud Integration.", "Integration", "Design"),
    ("IN-06", "How Cityworks receives the SvC case ID (through the S/4HANA order reference or entered by the agent).", "BPD-06", "Before the D5 build"),
    ("IN-07", "Target system for main-break work orders: Cityworks or S/4HANA.", "BPD-06", "BPD-06 workshop"),
    ("IN-08", "AMI ping and reconnect: BPD-06 describes them as standard functions, but they work only when the S/4HANA programme delivers the AMI services. Switch on or leave out at go-live.", "BPD-06", "BPD-06 workshop"),
    ("IN-09", "Address check: choose the option. The decision on file is option A (postal data in S/4HANA, no suggestions); BPD-01 process 3.2 describes a live check with suggestions (option B). Option B is now an SAP standard integration with DQM, and option C (HERE Maps) is new. See the G10 design v1.2.", "BPD-01", "BPD-01 workshop"),
    ("IN-10", "An address rejected by S/4HANA after replication is not shown to the agent at once. Agree who corrects it and how the agent is told. Options B and C reduce these cases for addresses typed by agents.", "BPD-01", "BPD-01 workshop"),
    ("IN-11", "Letter list: 13 or 16 letters, and which correspondence type each one uses.", "BPD-08", "Before the D3 / D7 build"),
    ("IN-12", "Letter request: the inventory names an external hook, the Configuration Guide a custom service. This design uses the custom service.", "BPD-08", "Design"),
    ("IN-13", "Zoom connector option and whether recording and transcript are licensed.", "City IT / BPD-03", "Before the D8 decision"),
    ("IN-14", "Standard events sent from SvC: none needed at go-live unless case status on the portal is approved.", "BPD-08", "BPD-08 workshop"),
    ("IN-15", "Service-order organisation model (legacy or enterprise) for the S/4HANA integration.", "S/4HANA team", "Before the service-order build"),
]


# ------------------------------------------------------------------ delivered services: BPD, scope, control
def service_scope(cfg, svc, step):
    """(BPD, scope, read/write, control) for one row of the communication-configuration checklist."""
    s = svc.lower()
    rw = "Read" if s.startswith(("get", "calculate", "simulate", "validate", "generate")) else "Write"
    if "ami " in s + " ":
        return "BPD-06", "Conditional – works only if the S/4HANA programme delivers the AMI services", ("Read" if "ping" in s else "Write"), "Decision IN-08; do not activate before the BPD-06 workshop"
    if step == "Master data":
        return "BPD-01", "In scope – SAP-delivered", "Replication", "Load order: contract accounts → technical objects → business partners"
    if "deprecated" in (svc + step).lower() or svc == "Create Move Out":
        return "BPD-02", "Do not use – deprecated", "Write", "Use Create Move"
    if "alert" in s:
        return "BPD-03", "In scope – build G12", "Read", "Alerts A01–A08; delivered iFlow with the S/4HANA function module of G12"
    if "service order" in s:
        return "BPD-06", "In scope – SAP-delivered (verify name in the tenant)", "Read", "Service-order integration"
    if "credit worthiness" in s:
        return "BPD-05", "To verify in the tenant", "Read", "Credit & Collections and Billing only"
    if svc.startswith("Stores CloudConnector"):
        return "–", "Deployment helper", "–", "Integration Suite only"
    m = {"Move-in / move-out": "BPD-02", "Contract account / premise view": "BPD-01", "Meter reading / device": "BPD-06",
         "Disconnection / reconnection": "BPD-05", "Security deposit": "BPD-05", "Payments / bank data": "BPD-05",
         "Exceptions (BPEM)": "BPD-03", "Payment arrangements": "BPD-05", "Billing / invoicing": "BPD-04",
         "Accounts receivable (FI-CA)": "BPD-05", "Collections / dunning": "BPD-05", "Locks / billing blocks": "BPD-05"}
    bpd = m.get(step, "BPD-03")
    ctl = "–"
    if "security deposit" in s and "move" in cfg.lower():
        bpd = "BPD-02"
    if "consumption" in s or "budget billing" in s or "billing block" in s:
        bpd = "BPD-04"
    if "correspondence" in s:
        bpd = "BPD-08"
    if svc == "Create Manual Posting":
        bpd, ctl = "BPD-04", "Only after the ZADJ approval (amount bands)"
    elif s.startswith("reversal"):
        ctl = "Billing role; reason code mandatory"
    elif svc == "Reverse Open Items":
        ctl = "Billing role"
    elif svc in ("Create Lock", "Change Lock", "Delete Lock"):
        ctl = "Medical hold needs the ZCOL approval"
    elif "bank" in s and rw == "Write":
        ctl = "Bank data masked to the last four digits"
    elif svc == "Create Exception Note":
        ctl = "Note is synchronised with the S/4HANA clarification case"
    return bpd, "In scope – SAP-delivered", rw, ctl


# ------------------------------------------------------------------ interface tests
# id, interface, title, type, preparation, action, expected, E2E
TESTS = [
    ("TC-STD01-01", "STD-01", "New business partner replicated", "Positive", "Business partner created in S/4HANA (test data)", "Run the delta replication", "Individual customer in SvC with the S/4HANA number; roles and relationships present", "E2E-20"),
    ("TC-STD01-02", "STD-01", "Party roles mapped", "Positive", "Partner with landlord and authorised-party relationships", "Replicate and open the customer", "Landlord shown as Z01, authorised party as Z02", "E2E-26"),
    ("TC-STD01-03", "STD-01", "Unmapped relationship type", "Negative", "Relationship type without a value mapping", "Replicate", "Message in error in message monitoring; succeeds after the mapping is added and the message retried", "E2E-20"),
    ("TC-STD02-01", "STD-02", "Contract account delta", "Positive", "Change a replicated contract account", "Wait for event 1031", "Change visible in SvC", "E2E-20"),
    ("TC-STD03-01", "STD-03", "Premise and point of delivery", "Positive", "New premise in S/4HANA", "Run the technical-object replication", "Premise with address and point of delivery in SvC", "E2E-20"),
    ("TC-STD04-01", "STD-04", "Service product", "Positive", "Service product used on an order type", "Replicate the product", "Product selectable on the service order", "E2E-13"),
    ("TC-STD05-01", "STD-05", "Move-in from the wizard", "Positive", "Premise ready for move-in", "Simulate, then create the move", "Move document in S/4HANA; no case created for a normal move", "E2E-01"),
    ("TC-STD06-01", "STD-06", "Meter reading from the premise", "Positive", "Meter that needs a customer read", "Validate, then create the reading", "Reading in S/4HANA; an implausible reading shows the message", "E2E-08"),
    ("TC-STD07-01", "STD-07", "Manual posting after approval", "Positive", "ZADJ case approved", "Post the credit from the Financials tab", "Document in S/4HANA; SvC user in the audit log", "E2E-08"),
    ("TC-STD08-01", "STD-08", "Bank data", "Positive", "Customer without bank data", "Add bank data on the contract account", "Saved in S/4HANA; only the last four digits shown", "E2E-21"),
    ("TC-STD09-01", "STD-09", "Lock after medical-hold approval", "Positive", "ZCOL case with approved medical hold", "Create the dunning lock", "Lock in S/4HANA with reason and end date", "E2E-28"),
    ("TC-STD10-01", "STD-10", "Dunning and deposit data", "Positive", "Account with dunning history and deposit", "Open the Collections tabs", "Values equal S/4HANA", "E2E-09"),
    ("TC-STD11-01", "STD-11", "Service order from the case", "Positive", "ZFLD case with premise", "Create order ZLK", "S/4HANA order and PM order exist; number returned; case Z2 Field Order Created", "E2E-13"),
    ("TC-STD11-02", "STD-11", "Unmapped order type", "Negative", "Remove one order-type mapping in TEST", "Create the order", "Error in message monitoring; Replicate works after the mapping is restored", "E2E-13"),
    ("TC-STD12-01", "STD-12", "Order completed", "Positive", "Order from TC-STD11-01 in the field", "Confirm completion in S/4HANA", "Order completed in SvC; case Z5 Field Work Completed", "E2E-13"),
    ("TC-STD12-02", "STD-12", "Order cancelled in SvC", "Positive", "Released order", "Cancel with 'Customer cancelled'", "S/4HANA order rejected; PM order set to do-not-execute", "E2E-14"),
    ("TC-D3-01", "D3", "Letter output by Datamatx", "Positive", "Test account with a mailing address", "Create each letter on the agreed list", "Print file accepted by Datamatx; letter in the correspondence history", "E2E-08"),
    ("TC-D3-02", "D3", "Paperless customer", "Positive", "Customer with e-mail delivery", "Create a letter", "Sent by e-mail only; no print file entry", "E2E-30"),
    ("TC-D4-01", "D4", "Instalment plan deactivated", "Positive", "Account with an instalment plan in dunning", "Run dunning so that the plan is deactivated", "Timeline entry on the customer with the contract account number; no case", "E2E-22"),
    ("TC-D4-02", "D4", "BPEM exception creates ZBPM", "Positive", "Billing outsort that needs customer contact", "Escalate the exception", "One ZBPM case, priority Normal, status 01 then Z1, team Billing", "E2E-22"),
    ("TC-D4-03", "D4", "Disconnection exception", "Positive", "Exception related to a disconnection", "Escalate the exception", "ZBPM case with priority Urgent and service level SL-STD-H", "E2E-28"),
    ("TC-D4-04", "D4", "Bankruptcy processed", "Positive", "Test account with bankruptcy lock", "Process the bankruptcy in S/4HANA", "Timeline entry and one ZBPM case for the back-office specialist; alert A03 shown", "E2E-26"),
    ("TC-D4-10", "D4", "Portal move failed", "Negative", "Invalid portal move-in in the S/4HANA test system", "Let the interface raise the exception", "One ZMOV case in the Customer Service Center queue", "E2E-05"),
    ("TC-D4-05", "D4", "Same event twice", "Negative", "Event from TC-D4-02", "Send the same message again", "No second case or timeline entry", "E2E-22"),
    ("TC-D4-06", "D4", "Second event for an open exception", "Negative", "Open ZBPM case from TC-D4-02", "Change the same BPEM case in S/4HANA", "The open case is updated with a note; no new case", "E2E-22"),
    ("TC-D4-07", "D4", "Customer not in SvC", "Negative", "Business partner not replicated", "Send an event", "No case; message in error with an alert to integration support", "–"),
    ("TC-D4-08", "D4", "SvC not available", "Recovery", "Deactivate the receiver in TEST", "Send ten events, then reactivate", "Messages retried; all ten processed once and in order per customer", "–"),
    ("TC-D4-09", "D4", "Agent tries to create ZBPM", "Security", "User with Z_CSR", "Create a case", "ZBPM not offered", "E2E-27"),
    ("TC-D5-01", "D5", "Work order created", "Positive", "ZINC case", "Create the Cityworks work order with the case ID", "Number on the case, read-only for agents", "E2E-18"),
    ("TC-D5-02", "D5", "Work order closed", "Positive", "Case from TC-D5-01", "Close the work order in Cityworks", "Timeline entry; case Z5 Field Work Completed; the agent completes the case", "E2E-18"),
    ("TC-D5-03", "D5", "Unknown case ID", "Negative", "Case ID that does not exist", "Send the work order", "Error returned to Cityworks; alert; no case changed", "E2E-15"),
    ("TC-D6-01", "D6", "Plan status shown", "Positive", "Account with a PromisePay plan (only if D6 is agreed)", "Open the contract account", "Plan ID, status and next due date filled", "E2E-24"),
    ("TC-D6-02", "D6", "PromisePay data not available", "Recovery", "Block the read in TEST", "Open the contract account", "Account opens normally; fields empty", "E2E-24"),
    ("TC-D7-01", "D7", "Letter requested after approval", "Positive", "Approved ZADJ case (only if D7 is agreed)", "Request letter L01", "Correspondence ID on the case; letter in the history", "E2E-08"),
    ("TC-D7-02", "D7", "Letter requested before approval", "Negative", "ZADJ case in Z3 Pending Approval", "Open the case", "Request Letter hidden or blocked", "E2E-08"),
    ("TC-D7-03", "D7", "Duplicate request", "Negative", "Letter already requested", "Request the same letter again", "Message 'letter already requested'; one correspondence only", "E2E-23"),
    ("TC-D7-04", "D7", "Role restriction", "Security", "User with Z_CSR only", "Open the letter list", "Shut-off letter L04 and estate letter L05 not offered", "E2E-23"),
    ("TC-D8-01", "D8", "Identified caller", "Positive", "Call with contract account in the IVR context", "Answer the call", "Customer Hub opens on the right customer; phone-call activity with start time", "E2E-06"),
    ("TC-D8-02", "D8", "Unverified caller", "Negative", "Custom_3 = N", "Answer the call", "Agent asked to verify the caller; account not assumed", "E2E-06"),
    ("TC-D8-03", "D8", "Transfer", "Positive", "Open call", "Transfer to Collections", "Second agent receives the caller context", "E2E-06"),
    ("TC-D8-04", "D8", "Abandoned call", "Negative", "Caller hangs up while ringing", "Check SvC", "No activity in SvC; call counted in Zoom", "E2E-06"),
    ("TC-D8-05", "D8", "Card payment during a call", "Security", "Recording on", "Take a payment", "Recording paused; no card data in SvC or the transcript", "E2E-10"),
    ("TC-G10-01", "G10", "Monthly postal data", "Positive", "USPS test file", "Run the load", "New ZIP codes available in S/4HANA", "E2E-20"),
    ("TC-G10-02", "G10", "Invalid ZIP code", "Negative", "Address with a wrong ZIP code", "Change the address in SvC", "S/4HANA rejects the change; message visible in monitoring; correction by the agreed owner", "E2E-20"),
    ("TC-G11-01", "G11", "Card payment approved", "Positive", "Gateway test card (only if G11 is agreed)", "Open the payment page from the contract account and pay", "Payment in S/4HANA and in the SvC payment list; no card data in SvC", "E2E-10"),
    ("TC-G11-02", "G11", "Card payment declined", "Negative", "Gateway test card that declines", "Pay", "Decline shown in the gateway page; no posting", "E2E-10"),
    ("TC-G12-01", "G12", "Each alert A01–A08", "Positive", "One test customer per alert", "Open the Agent Desktop", "Alert with the agreed text and colour, red first", "E2E-24"),
    ("TC-G12-02", "G12", "Condition removed", "Positive", "Customer from TC-G12-01", "Remove the condition in S/4HANA and reload", "Alert gone", "E2E-24"),
    ("TC-G12-03", "G12", "S/4HANA not reachable", "Recovery", "Stop the iFlow in TEST", "Open the Agent Desktop", "Panel loads without alerts; error in message monitoring", "E2E-24"),
    ("TC-G12-04", "G12", "Panel performance", "Performance", "Peak load profile", "Load the four panels", "Panel with alerts loads in under 2 seconds", "–"),
]
TEST_HEAD = ["Test case", "Interface", "BPD", "Title", "Type", "Preparation", "Action", "Expected result", "E2E scenario"]
BPD_OF = {r[0]: r[5] for r in REGISTER}


TESTS.sort(key=lambda t: ([r[0] for r in REGISTER].index(t[1]), t[0]))


def coverage():
    ids = [r[0] for r in REGISTER]
    return [i for i in ids if not any(t[1] == i for t in TESTS)]


assert all(t[1] in BPD_OF for t in TESTS)
assert {r[0] for r in REGISTER if r[0][0] in "DG"} == set(FDD_V11)
for r in EVENTS:
    assert r[4] == "–" or r[4] in AL.CASE_TYPES
