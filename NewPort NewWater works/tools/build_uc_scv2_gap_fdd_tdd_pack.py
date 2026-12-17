# -*- coding: utf-8 -*-
"""Functional Design (FDD) and Technical Design (TDD) per required development – gaps D1–D9, G10, G11 of the
SOP and CRM Inventory Fit-Gap v1.1. One Word document per gap (Part A functional, Part B technical) plus an
index document and a workbook.

Object names are proposals (customer namespace Z*) and must be confirmed against the S/4HANA 2025 and Service
Cloud V2 releases in use; SAP APIs are named generically where the released API is still to be confirmed.

Usage: python build_uc_scv2_gap_fdd_tdd_pack.py
"""
import os, sys, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_client_alias as CA

ROOT = os.path.dirname(HERE)
OUTDIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Gap Designs FDD-TDD")
os.makedirs(OUTDIR, exist_ok=True)
DATE = datetime.date.today().strftime("%d %B %Y")

src = open(os.path.join(HERE, "build_uc_scv2_sop_inventory_fit_gap.py"), encoding="utf-8").read()
F = {"__file__": os.path.join(HERE, "build_uc_scv2_sop_inventory_fit_gap.py")}
exec(compile(src[:src.rindex("# ---------------------------------------------------------------- document")], "fitgap", "exec"), F)
gap_row, gap_sow, use, DETAIL = F["gap_row"], F["gap_sow"], F["use"], F["DETAIL"]
# G12 added by the alignment of 11 Dec 2026 (S/4 side of the external alert catalogue, Configuration Guide 5.0.0J / 5.0.0JA)
import nnww_scv2_alignment as AL
_g = AL.DEVS["G12"]
F["EXTRA"]["G12"] = ("G12", _g[0], "SC-E03", _g[1], _g[2], _g[4], _g[3])
use["G12"] = ["CRM A: Set Priority for IC Alerts (Note 2388153)", "CRM A: Customer Alert Count report"]
DETAIL["G12"] = dict(
  fun=[("Business need", "Agents see the City's customer, premise and contract-account alerts (critical need, disconnection pending, bankruptcy, payment arrangement, cash only, estimated reads, lead service line, backflow overdue) with the agreed colour and wording, evaluated live in S/4HANA – replacing the CRM IC alert prioritisation."),
       ("No-development fallback", "No external alerts: agents check locks, disconnection documents and notes manually on each tab; only SvC internal alerts (A09–A12) are shown")],
  tec=[("Effort / open points", "5–8 person-days. Open: confirm the critical-need indicator field and the LCRR service-line attribute in S/4HANA; confirm the delivered alert interface (Note 3618340) for S/4HANA 2025 and the response fields; load test on four panels (overview, premise, contract account, move wizard)")])
# full (untruncated) CRM object names for the "Used by" line
for g in use:
    use[g] = [u for u in use[g] if u.startswith("SOP ")]
for grp, obj, n, ans, fit, gap in F["INV"]:
    for g in [x.split()[0] for x in gap.split(",") if x.strip()]:
        use[g].append(f"CRM {grp}: {obj.split(';')[0]}")

# =============================================================== design content per gap
G = {}

G["D1"] = dict(
    req=[("D1-R01", "The move-in creates a turn-on order when a meter is installed at the device location, and an install-meter order when none is installed", "Must"),
         ("D1-R02", "At move-out the final contract account gets the outgoing payment method for refunds per City rule", "Must"),
         ("D1-R03", "The new contract account gets the dunning procedure by customer class and division", "Must"),
         ("D1-R04", "The same rules apply to moves from SvC, SEW and mass runs", "Must"),
         ("D1-R05", "Rule values can be maintained by the business without a transport of code", "Should")],
    current="CRM reports and six business workflows decide the service-order type (install-meter scenario report), update the final contract account (CA update at move-out) and validate moves. The logic exists separately for CRM, the portal and mass runs.",
    steps=[("CSR", "Starts the guided move-in or move-out from the account or premise in SvC", "SvC"),
           ("CSR", "Runs the dry run; reviews services, deposit and the proposed field order", "SvC → S/4HANA"),
           ("System", "On submit the add-on calls the S/4HANA move service; the D1 rules determine order type and account defaults", "S/4HANA"),
           ("System", "Service order created and sent to Clevest as today; final / new contract account updated", "S/4HANA"),
           ("CSR", "Sees the service order on the premise and the move result on the case", "SvC")],
    rules=[("BR-01", "Device installed at the device location of the premise → order type TURN-ON; none installed → INSTALL-METER", "Metering / BPD-02"),
           ("BR-02", "Move-out with expected credit balance → outgoing payment method from table by customer class (cheque or ACH refund to bank on file)", "Billing / BPD-05"),
           ("BR-03", "New contract account → dunning procedure by customer class and division (water, sewer, solid waste)", "Collections / BPD-05"),
           ("BR-04", "Hydrant premise (premise type hydrant) → hydrant order type", "Metering"),
           ("BR-05", "No rule found → default order type TURN-ON and BPEM clarification case for the billing team", "Design")],
    ui=[("Guided move (SvC)", "No change – standard add-on screens; the proposed order shows in the dry run if the Work Orders card supports it"),
        ("Decision tables (S/4HANA)", "BRFplus Fiori / workbench maintenance of order-type, payment-method and dunning tables")],
    auth=[("CSR", "Execute moves (standard add-on role)"), ("Billing super-user", "Maintain D1 decision tables"), ("Developer", "Display only in production")],
    exc=[("No device location found", "Order type INSTALL-METER; clarification case"), ("Rule table incomplete", "Default per BR-05; never block the move"), ("Service order creation fails", "Standard move error returned to SvC; BPEM case")],
    accept=[("AT-01", "Move-in on premise with installed meter", "TURN-ON order created; visible on premise in SvC"),
            ("AT-02", "Move-in on premise without meter", "INSTALL-METER order created"),
            ("AT-03", "Move-out with credit balance, residential", "Final CA payment method per table"),
            ("AT-04", "New residential sewer account", "Dunning procedure per table"),
            ("AT-05", "SEW portal move-in", "Same order type as agent move")],
    assume=["The add-on move services pass through released IS-U move-in / move-out enhancement spots (confirm in Discover)", "Clevest interface for service orders unchanged", "Customer classes and dunning procedures defined in the S/4HANA FI-CA design"],
    arch="SvC guided move → SAP-delivered move iFlow → S/4HANA move service (isu_c4c_v2_move*) → IS-U move-in / move-out processing → enhancement implementation ZCL_CS_MOVE_DEFAULTS → BRFplus function Z_CS_MOVE_SO_DET → service order (S/4HANA Service / PM) and contract-account update",
    objects=[("BRFplus application", "Z_CS_MOVE_RULES", "Container for the three decision tables"),
             ("BRFplus function", "Z_CS_MOVE_SO_DET", "Returns order type, payment method, dunning procedure"),
             ("Decision table", "Z_DT_ORDER_TYPE / Z_DT_PAYMETH / Z_DT_DUNNING", "Rule values maintained by the business"),
             ("Enhancement implementation", "ZEI_CS_MOVE_DEFAULTS", "Implements the released move-in / move-out enhancement spots"),
             ("ABAP class", "ZCL_CS_MOVE_DEFAULTS", "Reads premise, devices, customer class; calls BRFplus; sets results"),
             ("Message class", "ZCS_MOVE", "Messages for clarification and logs")],
    logic=["Read premise, installation, device location and installed devices for the move date",
           "Read customer class and divisions of the contracts being created",
           "Call BRFplus Z_CS_MOVE_SO_DET with premise type, device-installed flag, division, customer class, move type",
           "Move-in: set the service-order type in the move-in processing before order creation",
           "Move-out: set the outgoing payment method on the final contract account",
           "New contract account: set the dunning procedure",
           "On empty result: apply defaults (BR-05), write application log and raise a BPEM clarification case"],
    mapping=[("Premise / device location", "BRFplus input PREMISE_TYPE, DEVICE_INSTALLED", "Derived from installation and device data"),
             ("Contract division", "BRFplus input DIVISION", "One call per division"),
             ("BP customer class", "BRFplus input CUST_CLASS", "From business partner / contract account"),
             ("BRFplus output ORDER_TYPE", "Service-order type of the move order", "—"),
             ("BRFplus output PAY_METHOD", "Outgoing payment method on final CA", "Move-out only"),
             ("BRFplus output DUNN_PROC", "Dunning procedure on new CA", "Move-in only")],
    config=["Create BRFplus application and tables in DEV; agree initial values with the BPD-02 / BPD-05 owners", "Activate enhancement implementation; switch per company code if needed", "Define BPEM clarification case category for 'move rule not found'"],
    errors=[("BRFplus exception", "Default values; application log object ZCS / sub-object MOVE; BPEM case"), ("Enhancement dump", "Prevented by TRY/CATCH; move continues with standard values")],
    security=["No new RFC or API exposure", "Decision-table maintenance restricted by BRFplus authorisation to the billing super-user role"],
    perf="Executed once per move; volume per day to confirm in Discover. BRFplus call buffered; no impact on add-on response time expected (< 100 ms).",
    unit=[("UT-01", "BRFplus simulation per table row", "Expected output per row"), ("UT-02", "ABAP Unit for ZCL_CS_MOVE_DEFAULTS with test doubles", "Correct values set; defaults on empty result"), ("UT-03", "Move with mass program (D2)", "Same results as agent move")],
    transport="BRFplus application and code in one transport; decision-table content maintained in production as business data (or transported, per City decision).")

G["D2"] = dict(
    req=[("D2-R01", "Mass move-in / move-out programs run without CRM after go-live", "Must"),
         ("D2-R02", "SEW online move-outs and MCF move-in requests are processed automatically in S/4HANA", "Must"),
         ("D2-R03", "Hydrant full install remains available as a one-step tool", "Should"),
         ("D2-R04", "Owner-allocation mass tool remains available", "Should"),
         ("D2-R05", "Results visible to agents in SvC", "Should")],
    current="About seven custom programs create move-in / move-out orders in mass, process portal requests and hydrant installs; each writes interaction records and order status into CRM.",
    steps=[("Back office", "Starts the mass program or the scheduled job in S/4HANA", "S/4HANA"),
           ("System", "Creates move-in / move-out documents through the standard BAPIs; D1 rules set order type and defaults", "S/4HANA"),
           ("System", "Writes the application log; optional D4 event for the SvC timeline", "S/4HANA → SvC"),
           ("CSR", "Sees the resulting contracts and orders on the premise", "SvC")],
    rules=[("BR-01", "All CRM calls (IR creation, CRM order status, CRM RFC destinations) removed", "Design"),
           ("BR-02", "Standard IS-U move BAPIs replace direct table updates", "Clean core"),
           ("BR-03", "Selection screens and file formats unchanged for the users", "Change impact")],
    ui=[("Selection screens", "Unchanged S/4HANA reports"), ("Hydrant", "Report opened by link from the Hydrant case in SvC")],
    auth=[("Back office", "Execute programs"), ("Scheduler", "Background jobs")],
    exc=[("Move BAPI error", "Item skipped, logged, BPEM case"), ("Input file error", "Run stops with log; no partial posting of a document")],
    accept=[("AT-01", "Mass move-in file of 50 premises", "50 move-ins, orders created, log clean"), ("AT-02", "SEW move-out request", "Move-out created; order to Clevest"), ("AT-03", "Hydrant full install", "Device installed and move-in in one run")],
    assume=["Custom-code assessment confirms which programs are remediated or retired", "Converted data available for regression"],
    arch="Existing Z programs in S/4HANA → standard IS-U move-in / move-out BAPIs → D1 rules → service orders; optional business event to D4",
    objects=[("ABAP report (existing)", "About seven programs from the custom-code worklist", "Remediated, CRM calls removed"),
             ("ABAP class", "ZCL_CS_MOVE_MASS", "Shared wrapper around the standard move BAPIs"),
             ("Application log", "ZCS / MASSMOVE", "Run log")],
    logic=["Replace CRM RFC calls and CRM order updates by no-ops or the D4 event", "Call ZCL_CS_MOVE_MASS for each record (standard BAPI + commit per document)", "Collect messages in the application log; raise BPEM case per failed record"],
    mapping=[("Input file / portal request", "Move-in / move-out BAPI structures", "Field mapping per program, unchanged from today")],
    config=["Delete CRM RFC destinations from the programs' customising", "Schedule jobs as today"],
    errors=[("BAPI return type E", "Rollback of that document; log; BPEM case")],
    security=["No new interfaces"],
    perf="Same volumes as today; commit per document; parallel processing where the current program supports it.",
    unit=[("UT-01", "ATC clean-core check per program", "No priority 1 / 2 findings"), ("UT-02", "Regression run per program on converted data", "Same results as ECC baseline")],
    transport="Programs transported with the Track 1 remediation transports.")

G["D3"] = dict(
    req=[("D3-R01", "The seven customer letters can be produced for a contract account", "Must"),
         ("D3-R02", "Print output goes to Datamatx as today; e-mail output possible", "Must"),
         ("D3-R03", "Letters appear in correspondence history visible in SvC", "Must"),
         ("D3-R04", "Agents start the letter from SvC with the contract account pre-filled", "Should")],
    current="Seven letter reports launched from the CRM Customer Letter Dashboard with 11 Smart Forms / Adobe forms; output to Datamatx.",
    steps=[("CSR", "Handles the case; opens S/4HANA correspondence by link from the contract account", "SvC → S/4HANA"),
           ("CSR", "Selects the letter and variables; previews; confirms", "S/4HANA"),
           ("System", "Creates the correspondence; output to Datamatx or e-mail", "S/4HANA"),
           ("CSR", "Sees the letter in correspondence history; notes on the case", "SvC")],
    rules=[("BR-01", "One correspondence type per letter", "Design"), ("BR-02", "Letter texts approved by BPD-04 / BPD-08 owners", "Governance"), ("BR-03", "Mandatory fields per letter (for example adjustment amount)", "Per letter")],
    ui=[("Correspondence app", "Selection screen with contract account parameter (from SvC link)"), ("Form preview", "Standard print preview")],
    auth=[("CSR / billing", "Create correspondence for allowed types"), ("Forms admin", "Maintain texts")],
    exc=[("Missing address / correspondence lock", "Letter not produced; message to the user"), ("Output error", "Output monitor; reprint")],
    accept=[("AT-01..07", "Each of the seven letters for a test account", "Layout signed off; print file accepted by Datamatx"), ("AT-08", "E-mail output", "PDF received; history entry")],
    assume=["Letter catalogue confirmed in BPD-08 workshop", "Datamatx file format unchanged"],
    arch="SvC link → S/4HANA correspondence (print workbench application form) → Adobe form → output management → Datamatx print file / e-mail; correspondence history read by the add-on",
    objects=[("Correspondence type", "Z1..Z7 (one per letter)", "FI-CA / IS-U correspondence"),
             ("Print workbench application form", "ZCS_LTR_<letter>", "Data retrieval per letter"),
             ("Adobe form", "ZCS_<letter>_AF (11 layouts)", "Rebuilt from Smart Forms"),
             ("Report (optional)", "ZCS_LETTER_REQUEST", "Selection screen with contract-account parameter if no standard app fits")],
    logic=["Selection by contract account (from URL parameter)", "Read BP, address, premise, invoice and amount data per letter", "Create correspondence record; trigger output", "Log in correspondence history"],
    mapping=[("Contract account", "Correspondence header", "—"), ("Letter variables (amount, dates, meter)", "Form fields", "Per letter specification")],
    config=["Correspondence types and output channels", "Datamatx output device / file", "Launchpad tile / URL for the SvC link"],
    errors=[("Output failure", "Output-management monitor; reprint")],
    security=["Authorisation per correspondence type"],
    perf="156,987 correspondence documents a year in total (all types); agent-triggered share to confirm.",
    unit=[("UT-01", "Form rendering per letter with test data", "Matches signed layout"), ("UT-02", "Print file to Datamatx test", "Accepted")],
    transport="Forms and customising in the forms workstream transports.")

G["D4"] = dict(
    req=[("D4-R01", "Back-office events relevant to the customer appear on the SvC timeline of the account and contract account", "Must"),
         ("D4-R02", "Selected events open a case routed to the right team", "Must"),
         ("D4-R03", "No duplicate entries when an event is re-sent", "Must"),
         ("D4-R04", "The event-to-action mapping is maintainable without code", "Should")],
    current="CRM reports create interaction records or BP contacts on instalment-plan deactivation, move date change, bankruptcy moves and postings.",
    steps=[("System", "S/4HANA raises a business event (for example instalment plan deactivated by dunning)", "S/4HANA"),
           ("System", "Integration Suite maps the event and calls the SvC API", "Integration Suite"),
           ("System", "Timeline entry created; for mapped events a case is created and routed", "SvC"),
           ("CSR", "Sees the event on the timeline or works the case", "SvC")],
    rules=[("BR-01", "Instalment plan deactivated → timeline entry", "BPD-05"), ("BR-02", "Move date changed outside SvC → timeline entry", "BPD-02"),
           ("BR-03", "Bankruptcy processed → timeline + case 'Bankruptcy' to Credit & Collections", "BPD-05"), ("BR-04", "FI-CA posting from D2 / D9 → timeline entry", "BPD-04"),
           ("BR-05", "BPEM escalation needing contact → case to the owning team", "BPD-03")],
    ui=[("Timeline", "Standard; event text and source system shown"), ("Case", "Standard case created by API with case type and priority from mapping")],
    auth=[("Technical user", "SvC API: create case and timeline entries only"), ("Integration admin", "Maintain value mapping")],
    exc=[("SvC API unavailable", "Retry with back-off; dead-letter queue after 5 attempts; alert"), ("Account not found in SvC", "Log and alert; no case")],
    accept=[("AT-01", "Dunning run deactivates a plan", "Timeline entry on the contract account"), ("AT-02", "Bankruptcy processed", "Case created and routed"), ("AT-03", "Same event sent twice", "One entry only")],
    assume=["Custom timeline events on standard entities available in the SvC release used", "S/4HANA business events available for the listed objects or raised by a small enhancement"],
    arch="S/4HANA event (enterprise event enablement or outbound call) → SAP Event Mesh → Integration Suite iFlow ZCS_S4_EVENTS_TO_SVC (separate from SAP-delivered iFlows) → SvC case / timeline REST APIs",
    objects=[("iFlow", "ZCS_S4_EVENTS_TO_SVC", "Event routing, mapping, idempotency"),
             ("Value mapping", "ZCS_EVENT_ACTION", "Event type → timeline / case, case type, priority, team"),
             ("Event Mesh queue", "zcs/s4/customer-events", "Subscription to the S/4HANA topics"),
             ("Data store", "ZCS_EVENT_IDS", "Processed event IDs (idempotency, 30 days)"),
             ("S/4HANA enhancement (if no standard event)", "ZCL_CS_EVENT_RAISE", "Raises the event for objects without a standard event")],
    logic=["Receive event; read event type, business partner, contract account, event ID", "Check data store for the event ID – stop if processed", "Look up value mapping; build the timeline payload", "Call SvC timeline API; if mapped, call the case API with case type, priority, team", "Store event ID; on error retry, then dead-letter and alert"],
    mapping=[("event.type", "Timeline event type / case type", "Value mapping"), ("event.data.BusinessPartner", "Account (external ID)", "SvC account lookup by S/4HANA BP"),
             ("event.data.ContractAccount", "Contract account reference", "—"), ("event.id", "Idempotency key", "Data store"), ("event.time", "Timeline timestamp", "UTC → local")],
    config=["Event Mesh service and queue", "Communication arrangement / OAuth client for the SvC API", "Value-mapping content agreed with BPD owners"],
    errors=[("HTTP 4xx", "No retry; alert with payload reference"), ("HTTP 5xx / timeout", "Retry 5× exponential; dead-letter queue"), ("Mapping missing", "Default timeline-only; alert")],
    security=["OAuth 2.0 client credentials, scope limited to case and timeline", "No personal data beyond IDs in message logs (log level 'info')"],
    perf="Dunning and batch runs can raise bursts of thousands of events; iFlow uses parallel processing with a concurrency limit agreed with SvC API rate limits.",
    unit=[("UT-01", "iFlow simulation per event type", "Correct payload"), ("UT-02", "Duplicate event", "Skipped"), ("UT-03", "SvC API 503", "Retries and dead-letter")],
    transport="Integration Suite content via transport management (TMS) DEV → QAS → PRD.")

G["D5"] = dict(
    req=[("D5-R01", "The Cityworks work-order number is stored on the case that requested the work", "Must"), ("D5-R02", "Work-order closure appears on the case timeline", "Must")],
    current="A CRM report updates the interaction record with the Cityworks work-order number.",
    steps=[("CSR", "Raises the repair / service request on a case", "SvC"), ("System", "Cityworks creates the work order and calls Integration Suite", "Cityworks"),
           ("System", "Work-order number written to the case; on closure a timeline entry", "SvC")],
    rules=[("BR-01", "Case ID passed to Cityworks when the request is raised", "Open point"), ("BR-02", "Closure sets case status 'Work completed' if no other open activity", "BPD-06")],
    ui=[("Case field", "'Cityworks work order' extension field, read-only for agents")],
    auth=[("Cityworks technical user", "Integration Suite endpoint only")],
    exc=[("Unknown case ID", "Error response to Cityworks; alert")],
    accept=[("AT-01", "Work order created", "Number on case"), ("AT-02", "Work order closed", "Timeline entry, status updated")],
    assume=["Cityworks can call a REST endpoint at create and close"],
    arch="Cityworks → Integration Suite endpoint (iFlow ZCS_CITYWORKS_TO_CASE) → SvC case API (update extension field, add timeline entry)",
    objects=[("Extension field", "Case.CityworksWorkOrder", "Key-user field"), ("iFlow", "ZCS_CITYWORKS_TO_CASE", "Inbound REST")],
    logic=["Validate payload (case ID, work-order number, status)", "PATCH case extension field", "On status CLOSED: add timeline entry and update status per BR-02"],
    mapping=[("caseId", "Case ID", "—"), ("workOrderNo", "Case.CityworksWorkOrder", "—"), ("status / closedDate", "Timeline entry", "—")],
    config=["Extension field", "Endpoint and credentials for Cityworks"],
    errors=[("Case not found", "HTTP 404 to Cityworks; alert")],
    security=["Client certificate or OAuth for Cityworks"],
    perf="Low volume (work orders raised from cases).",
    unit=[("UT-01", "Create and close payloads", "Field and timeline updated")],
    transport="Integration Suite TMS; extension field via SvC change project.")

G["D6"] = dict(
    req=[("D6-R01", "Agent sees PromisePay plan ID, status and next due date on the contract account", "Could")],
    current="Agents check PromisePay separately.",
    steps=[("CSR", "Opens the contract account", "SvC"), ("System", "Post-exit reads the PromisePay values from S/4HANA and fills three fields", "Integration Suite")],
    rules=[("BR-01", "Read-only; empty when no plan", "BPD-05")],
    ui=[("Contract account", "Three extension fields")],
    auth=[("CSR", "Display")],
    exc=[("Read fails", "Fields empty; standard read continues")],
    accept=[("AT-01", "Account with active plan", "Fields filled"), ("AT-02", "Without plan", "Fields empty")],
    assume=["PromisePay interfaces store plan data in an S/4HANA object readable by API"],
    arch="SAP-delivered contract-account read iFlow → extension exit (post-exit script) → S/4HANA read of PromisePay data → extension fields",
    objects=[("Extension fields", "ContractAccount.PPPlanID / PPStatus / PPNextDue", "Key-user fields"), ("Script", "ZCS_CA_POSTEXIT_PROMISEPAY", "Post-exit in the extension point of the delivered flow")],
    logic=["After the standard read, call S/4HANA for PromisePay data", "Map to the three fields; on error leave empty"],
    mapping=[("Plan ID / status / next due", "Extension fields", "—")],
    config=["Extension fields; extension-point registration"],
    errors=[("Timeout > 2 s", "Skip enrichment")],
    security=["Same technical user as the delivered flow"],
    perf="Executed on each contract-account read; must add < 300 ms.",
    unit=[("UT-01", "With / without plan", "Correct fields")],
    transport="Integration Suite TMS; fields via change project.")

G["D7"] = dict(
    req=[("D7-R01", "Agent sends a standard letter from the case in one click", "Could"), ("D7-R02", "'Letter sent' appears on the timeline", "Could")],
    current="Letters selected in the CRM Customer Letter Dashboard.",
    steps=[("CSR", "Chooses 'Send letter' and the letter type on the case", "SvC"), ("System", "External hook → Integration Suite → S/4HANA correspondence request", "Integration Suite"), ("System", "Timeline entry via D4", "SvC")],
    rules=[("BR-01", "Letter types allowed per case type", "BPD-08"), ("BR-02", "One request per case and letter type", "Design")],
    ui=[("Case action", "'Send letter' with letter-type picklist")],
    auth=[("CSR", "Execute action for allowed letter types")],
    exc=[("S/4HANA error", "Message to the agent; no request created")],
    accept=[("AT-01", "Each letter type", "Correspondence created; timeline entry")],
    assume=["Released S/4HANA service to create a correspondence request, else wrapper in D3"],
    arch="SvC case action → external hook → iFlow ZCS_CASE_LETTER_REQUEST → S/4HANA correspondence request → D4 confirmation",
    objects=[("Case action / external hook", "SendLetter", "SvC configuration"), ("iFlow", "ZCS_CASE_LETTER_REQUEST", "Synchronous"), ("ABAP wrapper (if needed)", "ZCS_LETTER_REQUEST_API", "Creates correspondence request")],
    logic=["Receive case ID, contract account, letter type", "Check duplicate (case + type)", "Call S/4HANA; return result synchronously"],
    mapping=[("letterType", "Correspondence type", "Value mapping"), ("contractAccount", "Contract account", "—")],
    config=["Case action, picklist, hook endpoint"],
    errors=[("Duplicate", "Message 'letter already requested'")],
    security=["OAuth between SvC and Integration Suite"],
    perf="Low; synchronous < 3 s.",
    unit=[("UT-01", "Each letter type", "Request created")],
    transport="SvC change project; Integration Suite TMS; ABAP transport if wrapper.")

G["D8"] = dict(
    req=[("D8-R01", "Inbound calls pop the customer in SvC", "Must"), ("D8-R02", "Calls logged automatically with wrap-up code", "Must"), ("D8-R03", "Recording link and transcript on the timeline", "Should"), ("D8-R04", "Transfers keep the context", "Should")],
    current="ICWeb CTI with the previous phone system.",
    steps=[("Customer", "Calls; may key the account number in the Zoom IVR", "Zoom"), ("System", "Screen-pop of the account in SvC", "SvC"), ("CSR", "Handles the call; selects the wrap-up code", "SvC / Zoom"), ("System", "Phone-call activity with recording link and transcript", "SvC")],
    rules=[("BR-01", "Identify by IVR account number, then caller number, then manual search", "BPD-03"), ("BR-02", "Wrap-up code → interaction reason mapping", "BPD-03"), ("BR-03", "Recording paused during card payments", "PCI")],
    ui=[("Agent desktop", "Zoom widget in the SvC live-activity area")],
    auth=[("CSR", "Zoom agent and SvC agent roles; SSO")],
    exc=[("No match", "Search screen with caller number"), ("Transcript missing", "Activity saved without transcript")],
    accept=[("AT-01", "Inbound with IVR account", "Correct screen-pop"), ("AT-02", "Transfer", "Context kept"), ("AT-03", "Wrap-up", "Interaction reason set")],
    assume=["Zoom Contact Center provides an embeddable widget compatible with SvC third-party CTI"],
    arch="Zoom Contact Center → Zoom widget in SvC (third-party CTI / live activity) → SvC phone-call activity; Zoom API → Integration Suite → SvC transcript API for recording link and transcript",
    objects=[("CTI configuration", "Live activity provider 'Zoom'", "SvC administration"), ("iFlow", "ZCS_ZOOM_TRANSCRIPT", "Recording link and transcript"), ("Value mapping", "ZCS_WRAPUP_REASON", "Wrap-up → interaction reason")],
    logic=["Widget receives call event with ANI and IVR data", "SvC search by account / phone; open account", "On call end: create phone-call activity; Integration Suite attaches recording link and transcript"],
    mapping=[("ANI", "Phone-call activity phone number", "—"), ("IVR account", "Account search", "—"), ("Wrap-up code", "Interaction reason", "Value mapping"), ("Recording URL / transcript", "Activity / transcript", "—")],
    config=["CTI provider settings", "Zoom app registration and OAuth"],
    errors=[("Zoom API error", "Retry; activity kept without transcript")],
    security=["SSO; recording links require Zoom authentication"],
    perf="About 9,571 calls a month.",
    unit=[("UT-01", "Screen-pop variants", "Correct account"), ("UT-02", "Transcript attach", "On activity")],
    transport="SvC change project; Integration Suite TMS.")

G["D9"] = dict(
    req=[("D9-R01", "Credits and refunds above a threshold need approval before posting", "Should"), ("D9-R02", "Request and approval are recorded on the case", "Should"), ("D9-R03", "Requester cannot approve own request", "Must")],
    current="Post Credit / Post Refund workflows route approvals to the business lead's SAP inbox.",
    steps=[("CSR", "Captures amount, contract account and reason with the case action", "SvC"), ("System", "Workflow routes to approver by threshold", "Build Process Automation"),
           ("Approver", "Approves or rejects in the inbox", "Build Work Zone"), ("System", "On approval posts the FI-CA document; outcome on the timeline (D4)", "S/4HANA / SvC")],
    rules=[("BR-01", "Thresholds and approvers by amount and type (decision table)", "Finance"), ("BR-02", "Requester ≠ approver", "SoD"), ("BR-03", "Rejected requests return to the case owner", "BPD-04")],
    ui=[("Case action", "'Request credit / refund' form"), ("Approver inbox", "Task with case link")],
    auth=[("CSR", "Request"), ("Approver", "Approve within limit"), ("Back office", "Handle posting failures")],
    exc=[("Posting failure", "Task to back office"), ("No approver", "Escalation to finance lead")],
    accept=[("AT-01", "Below threshold", "Posted directly or auto-approved per rule"), ("AT-02", "Above threshold approved", "Posted; timeline"), ("AT-03", "Rejected", "Back to agent")],
    assume=["Approvers fit the 10 Build Process Automation users", "Released FI-CA posting API available"],
    arch="SvC case action → Build Process Automation process ZCS_CREDIT_REFUND_APPROVAL (decision table) → S/4HANA FI-CA posting API → D4 timeline",
    objects=[("BPA process", "ZCS_CREDIT_REFUND_APPROVAL", "Approval workflow"), ("BPA decision", "ZCS_APPROVAL_LIMITS", "Thresholds and approvers"), ("Case action", "RequestCreditRefund", "SvC configuration")],
    logic=["Start process with case ID, contract account, amount, reason", "Determine approver; create task", "On approval call FI-CA posting; store document number; notify case"],
    mapping=[("amount / reason", "FI-CA document items", "Reason → main / sub-transaction"), ("caseId", "Process context", "—")],
    config=["BPA destinations to SvC and S/4HANA", "Decision-table values"],
    errors=[("API failure", "Retry; back-office task")],
    security=["SoD enforced in process; approver roles in Build Work Zone"],
    perf="Low volume.",
    unit=[("UT-01", "Threshold paths", "Correct routing")],
    transport="BPA content via TMS.")

G["G10"] = dict(
    req=[("G10-R01", "Addresses entered from SvC are checked against USPS reference data", "Must"), ("G10-R02", "CRM USPS tables retired", "Must"), ("G10-R03", "Suggestions for corrected addresses", "Could (option B)")],
    current="USPS city / ZIP / ZIP+4 loaded monthly into CRM tables zcrm_city_state and zcrm_zip_plus_4; validation on the CRM UI; fix reports.",
    steps=[("CSR", "Changes the address in SvC", "SvC"), ("System", "Change sent to the S/4HANA business partner; postal check against reference data", "S/4HANA"), ("CSR", "Corrects the address if rejected", "SvC")],
    rules=[("BR-01", "City / ZIP / ZIP+4 must exist in reference data", "BPD-01"), ("BR-02", "PO-box and floor / extension rules as today", "BPD-01")],
    ui=[("Account address", "Standard SvC maintenance; S/4HANA message on rejection")],
    auth=[("Master-data team", "Load reference data")],
    exc=[("Rejected address", "Message to the agent"), ("Load failure", "Job log; previous data kept")],
    accept=[("AT-01", "Valid address", "Accepted"), ("AT-02", "Invalid ZIP", "Rejected with message"), ("AT-03", "Monthly delta load", "New ZIPs available")],
    assume=["Option A chosen unless DQM is licensed"],
    arch="Option A: USPS files → S/4HANA regional-structure load (initial + monthly delta) → postal check in business-partner address maintenance. Option B: Service Cloud V2 → Integration Suite (SAP standard package) → SAP Data Quality Management on BTP. Option C: HERE Maps in Service Cloud V2",
    objects=[("Load program (option A)", "ZCS_USPS_REGIO_LOAD", "Loads cities and postal codes into the regional structure"), ("Job", "ZCS_USPS_MONTHLY", "Monthly delta"), ("Integration package (option B)", "SAP Sales Cloud and SAP Service Cloud Version 2 Integration with SAP DQM", "SAP standard; two integration flows")],
    logic=["Read USPS file", "Insert / update cities, postal codes and streets in the regional structure", "Activate postal-code check for the US"],
    mapping=[("USPS city / state / ZIP", "Regional structure city / region / postal code", "—")],
    config=["Country-specific checks for US addresses", "Regional-structure activation"],
    errors=[("File format error", "Job stops; mail to master-data team")],
    security=["File drop on secured SFTP"],
    perf="Monthly file; load in a background job.",
    unit=[("UT-01", "Load test file", "Records created"), ("UT-02", "Address checks", "Valid / invalid behaviour")],
    transport="Program via ABAP transport; data loaded per environment.")

G["G11"] = dict(
    req=[("G11-R01", "Agent takes card payments without card data entering SvC or S/4HANA", "Must"), ("G11-R02", "Payment posted to S/4HANA and visible in SvC", "Must")],
    current="Card payments and payment accounts maintained in CIS with the gateway.",
    steps=[("CSR", "Opens the secure payment page from the contract account", "SvC"), ("Customer", "Card entered in the gateway page or by IVR DTMF", "Gateway"), ("System", "Gateway posts the payment to S/4HANA", "Gateway → S/4HANA"), ("CSR", "Sees the payment in payment history", "SvC")],
    rules=[("BR-01", "Amount defaults to balance due; editable", "BPD-05"), ("BR-02", "No card number stored or logged outside the gateway", "PCI DSS"), ("BR-03", "Recording paused during card entry", "PCI DSS")],
    ui=[("Contract account", "Button / mashup 'Take card payment'")],
    auth=[("CSR", "Open payment page")],
    exc=[("Declined", "Shown in gateway page"), ("Not posted", "S/4HANA clarification")],
    accept=[("AT-01", "Approved payment", "Posted; visible in SvC"), ("AT-02", "Declined", "No posting")],
    assume=["Gateway offers a hosted page with pre-filled parameters"],
    arch="SvC URL mashup (contract account, amount) → gateway hosted payment page → gateway → existing payment interface → S/4HANA FI-CA",
    objects=[("URL mashup", "TakeCardPayment", "SvC configuration"), ("Gateway configuration", "Hosted page profile", "Gateway")],
    logic=["Build URL with contract account and amount (no personal card data)", "Gateway handles card capture and posting"],
    mapping=[("Contract account / amount", "Gateway reference / amount", "—")],
    config=["Mashup; gateway profile"],
    errors=[("Gateway unavailable", "Fallback: IVR payment transfer")],
    security=["PCI scope with the gateway; HTTPS only"],
    perf="Low.",
    unit=[("UT-01", "Approved / declined", "Correct posting")],
    transport="SvC change project.")
G["G12"] = dict(
    req=[("G12-R01", "Alerts A01–A08 of the catalogue are returned for the account, contract account and premise in context", "Must"),
         ("G12-R02", "Each alert carries the agreed group (HIGH red / MEDIUM yellow / INFO green), message (≤80 characters, no sensitive detail) and navigation", "Must"),
         ("G12-R03", "Alert texts and switches are maintained in S/4HANA customizing without code changes", "Should"),
         ("G12-R04", "Response time fits a live call on every panel load", "Must")],
    current="CRM 7.0 Interaction Center alerts with a custom prioritisation (Note 2388153) and an alert count report.",
    steps=[("CSR", "Opens the Agent Desktop overview, premise, contract account or move wizard", "SvC"),
           ("System", "SvC calls the external alert service with the entity in context", "SvC → Integration Suite"),
           ("System", "The delivered 'Get Alerts' iFlow calls the S/4HANA alert function module", "Integration Suite → S/4HANA"),
           ("System", "The function module evaluates A01–A08 and returns the active alerts with group and message", "S/4HANA"),
           ("CSR", "Sees the alerts grouped by priority and follows the agreed action (Configuration Guide 5.0.0JA)", "SvC")],
    rules=[("BR-01", "A01 critical need: indicator on BP or premise valid today → HIGH", "BPD-03 / CS manager"),
           ("BR-02", "A02 disconnection pending: open disconnection document → HIGH; 'Disconnected' if completed and not reconnected", "BPD-05"),
           ("BR-03", "A03 bankruptcy: FI-CA lock with bankruptcy reason valid today → HIGH", "BPD-05"),
           ("BR-04", "A04 arrangement: open promise to pay / instalment plan → MEDIUM; broken within 12 months → 'Broken arrangement'", "BPD-05"),
           ("BR-05", "A05 cash only: incoming-payment lock after returned payments → MEDIUM", "BPD-05"),
           ("BR-06", "A06 last 3 billing reads estimated → MEDIUM", "BPD-04"),
           ("BR-07", "A07 lead / galvanised service line on the premise → MEDIUM", "BPD-07"),
           ("BR-08", "A08 backflow test past due → MEDIUM", "BPD-07")],
    ui=[("Agent Desktop overview", "Alerts section (grouped by priority)"), ("Premise / contract account left panel", "External alerts unhidden by adaptation"), ("Move wizard", "Alerts expanded by default")],
    auth=[("All CSR roles", "See alerts; no maintenance"), ("S/4 billing super-user", "Maintains alert texts and switches in customizing")],
    exc=[("S/4HANA not reachable", "No alerts shown; panel still loads; message monitoring entry"), ("Condition data missing", "Alert not returned; logged for the data owner")],
    accept=[("AT-01", "Customer with critical-need indicator", "A01 red on overview, premise and contract account"),
            ("AT-02", "Open disconnection document", "A02 red"), ("AT-03", "Customer with five alerts", "Grouped, red first, Show More"),
            ("AT-04", "Alert text changed in customizing", "New text shown without transport of code")],
    assume=["SAP Note 3618340 delivers the alert interface for the S/4HANA release in use", "Critical-need and LCRR attributes exist in S/4HANA (confirm fields)"],
    arch="SvC external alerts → delivered 'Get Alerts' iFlow (Integration Suite, configured not copied) → S/4HANA function module in the customer namespace following the ISU_C4C_V2_ALERTS_GET pattern → condition checks on IS-U / FI-CA data → alert list back to SvC",
    objects=[("Function module", "Z_ISU_C4C_V2_ALERTS_GET", "Evaluates A01–A08 and returns the alert list"),
             ("Customizing table", "ZCS_ALERT_CAT", "Alert ID, group, message text, active switch, navigation"),
             ("Class", "ZCL_CS_ALERT_RULES", "One method per alert condition (testable)"),
             ("iFlow configuration", "Get Alerts (SAP sample)", "Endpoint and mapping parameters only")],
    logic=["Read the context entity (BP, contract account or premise) and resolve the related objects",
           "Run the active alert checks in ZCL_CS_ALERT_RULES (A01–A08); stop early when the entity has no relevant data",
           "Read group, message and navigation from ZCS_ALERT_CAT", "Return the list sorted by group (HIGH, MEDIUM, INFO)"],
    mapping=[("ZCS_ALERT_CAT-GROUP", "Alert group / colour", "HIGH red, MEDIUM yellow, INFO green"), ("ZCS_ALERT_CAT-TEXT", "Alert message", "≤80 characters"), ("Context entity", "Display ID", "As sent by SvC")],
    config=["Communication arrangement for the alert service (Utilities add-on)", "Unhide external alerts on premise and contract account panels (adaptation)", "Move wizard: alerts expanded"],
    errors=[("Timeout", "Return no alerts within the timeout; log in message monitoring"), ("Rule exception", "Skip that alert; log; return the others")],
    security=["Read-only access to IS-U / FI-CA data with the technical user", "No sensitive detail (medical condition, bankruptcy case number) in message texts"],
    perf="Live call on four panels; target < 1 s at peak; load test BT-8 / BT-15 (Configuration Guide 5.0.0J / 5.0.0JA). Cache in Integration Suite only if the target is missed.",
    unit=[("UT-01", "Each rule with and without condition data", "Alert returned / not returned"), ("UT-02", "Inactive switch in ZCS_ALERT_CAT", "Alert not returned"), ("UT-03", "Entity with all eight conditions", "Eight alerts, sorted by group")],
    transport="S/4HANA transport (function module, class, table); customizing entries by customizing transport; iFlow configuration per tenant.")
assert set(G) == set(use)
import nnww_scv2_integration as IN  # v1.1: integration builds on the latest BPD details
from nnww_scv2_gap_v11 import CTX, OPEN, apply as _v11
_v11(G)


# =============================================================== writer
def doc_for(g):
    r = gap_row(g)
    d = G[g]
    name, ver = IN.fdd_name(g), IN.fdd_ver(g)
    D = BrandedDoc(f"Utility Client  |  {g} {r[1]}", f"FDD / TDD {ver}  |  {DATE}")
    D.title(f"{g} – {r[1]}", "Functional Design (Part A) and Technical Design (Part B)",
            "Utility Client – S/4HANA Migration Project, Service Cloud V2 scope")
    D.table(["Item", "Detail"], [
        ["Development ID", g], ["Register ID", r[2]] if ver == "v1.0" else ["Owning BPD", f"{AL.OWNER[g]} (earlier ID: {AL.DEVS[g][5]})"], ["Where", r[3]], ["Needed?", r[4]], ["SOW classification", gap_sow(g)],
        ["Indicative effort", f"{r[5]} person-days (±30 %, build and unit test)"], ["Used by", "; ".join(use[g])], ["Status", "Draft for review in the Design phase"],
    ], [1.5, 5.5], size=7.6)
    D.table(["Version", "Description", "Date", "Author"], [["1.0", "Initial FDD / TDD from the SOP and CRM Inventory Fit-Gap v1.1", DATE if ver == "v1.0" else "December 2026", "Integrator"]] + ([["1.1", "Integration content on the latest BPD details: BPD drafts v0.2, Configuration Guide v1.4, development list D1–D9 and G10–G12", DATE, "Integrator"]] if ver == "v1.1" else []), [0.8, 3.6, 1.3, 1.3], size=7.6)

    D.h("Part A – Functional Design", 1)
    D.h("A1. Purpose and scope", 2)
    D.body(dict(DETAIL[g]["fun"])["Business need"])
    if g in CTX:
        c = CTX[g]
        D.table(["BPD detail", "Value"], [["Owning BPD", AL.OWNER[g]], ["Case types", c[0]], ["Status and priority", c[1]], ["Alerts", c[2]], ["Configuration Guide v1.4", c[3]]], [1.8, 5.2], size=7.4)
    D.h("A2. Current process (CRM / ECC)", 2)
    D.body(d["current"])
    D.h("A3. Business requirements", 2)
    D.table(["ID", "Requirement", "Priority"], [list(x) for x in d["req"]], [0.8, 5.2, 1.0], size=7.4)
    D.h("A4. Future process", 2)
    D.table(["#", "Actor", "Step", "System"], [[str(i + 1), a, s, sy] for i, (a, s, sy) in enumerate(d["steps"])], [0.3, 1.0, 4.4, 1.3], size=7.4)
    if g == "D4":
        D.h("A4a. Event list", 2)
        D.table(["ID", "Event", "Result", "Case", "Priority", "Team", "BPD"], [[r[0], r[1], r[3], r[4], r[5], r[6], r[7]] for r in IN.EVENTS], [0.5, 2.1, 1.1, 0.6, 0.7, 1.35, 0.65], size=7)
        D.body("Not part of this build:")
        for a, b in IN.NOT_D4:
            D.bullet(b, a + ":")
    D.h("A5. Business rules", 2)
    D.table(["ID", "Rule", "Source / owner"], [list(x) for x in d["rules"]], [0.6, 4.9, 1.5], size=7.4)
    D.h("A6. User interface and fields", 2)
    D.table(["Element", "Description"], [list(x) for x in d["ui"]], [1.8, 5.2], size=7.4)
    D.h("A7. Roles and authorisations", 2)
    D.table(["Role", "Access"], [list(x) for x in d["auth"]], [1.8, 5.2], size=7.4)
    D.h("A8. Exceptions", 2)
    D.table(["Situation", "Handling"], [list(x) for x in d["exc"]], [2.2, 4.8], size=7.4)
    D.h("A9. No-development fallback", 2)
    D.body(dict(DETAIL[g]["fun"])["No-development fallback"])
    D.h("A10. Acceptance criteria", 2)
    D.table(["ID", "Scenario", "Expected result"], [list(x) for x in d["accept"]], [0.8, 3.0, 3.2], size=7.4)
    D.h("A11. Assumptions and dependencies", 2)
    for x in d["assume"]:
        D.bullet(x)

    D.h("Part B – Technical Design", 1)
    D.h("B1. Solution architecture", 2)
    D.body(d["arch"])
    D.h("B2. Object list (proposed names)", 2)
    D.table(["Object type", "Name", "Purpose"], [list(x) for x in d["objects"]], [1.7, 2.3, 3.0], size=7.2)
    D.h("B3. Processing logic", 2)
    for i, x in enumerate(d["logic"], start=1):
        D.body(f"{i}. {x}")
    D.h("B4. Data mapping", 2)
    D.table(["Source", "Target", "Rule"], [list(x) for x in d["mapping"]], [2.4, 2.6, 2.0], size=7.2)
    D.h("B5. Configuration steps", 2)
    for x in d["config"]:
        D.bullet(x)
    D.h("B6. Error handling and monitoring", 2)
    D.table(["Error", "Handling"], [list(x) for x in d["errors"]], [2.0, 5.0], size=7.2)
    D.h("B7. Security", 2)
    for x in d["security"]:
        D.bullet(x)
    D.h("B8. Performance and volumes", 2)
    D.body(d["perf"])
    D.h("B9. Unit tests", 2)
    D.table(["ID", "Test", "Expected"], [list(x) for x in d["unit"]], [0.8, 3.4, 2.8], size=7.2)
    D.h("B10. Transport and deployment", 2)
    D.body(d["transport"])
    D.h("B11. Open points", 2)
    D.body(dict(DETAIL[g]["tec"]).get("Effort / open points", "—"))
    for did, txt, own, when in IN.DECISIONS:
        if did in OPEN.get(g, ()):
            D.bullet(f"{txt} Owner: {own}. Needed: {when}.", did)
    if ver == "v1.1":
        D.h("B12. Interface tests", 2)
        D.table(["Test case", "Title", "Expected result", "E2E"], [[t[0], t[2], t[6], t[7]] for t in IN.TESTS if t[1] == g], [1.0, 1.7, 3.5, 0.8], size=7.2)
    D.h("Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["BPD owner (City)", "[Name]", "[Date]"], ["City IT lead", "[Name]", "[Date]"], ["Integrator solution architect", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, name)
    D.save(path)
    CA.alias_docx(path)
    return name


ONLY = sys.argv[1:]  # e.g. "G12" – rebuild only these; the other v1.0 documents are kept as issued
# G10 v1.2 has its own script: build_uc_scv2_g10_design_v12.py
names = {g: (doc_for(g) if g != "G10" and (not ONLY or g in ONLY) else IN.fdd_name(g)) for g in G}

# index
D = BrandedDoc("Utility Client  |  SCv2 Gap Designs – FDD / TDD Index", f"v1.3  |  {DATE}")
D.title("Gap Designs – Functional and Technical Design Index", "Developments still required after the standard-feature replacement, with their FDD / TDD documents",
        "Utility Client – S/4HANA Migration Project, Service Cloud V2 scope")
D.body("Standard replacements are in the Standard Feature Replacement Guide v1.0. This pack covers only what standard cannot: D1–D3 and G10 option A are S/4HANA work "
       "needed with any front office; the remaining items are Service Cloud V2-side integrations that need explicit agreement under the SOW before build.")
D.table(["ID", "Development", "Where", "Needed?", "Effort (d)", "Document"], [[g, gap_row(g)[1], gap_row(g)[3], gap_row(g)[4], gap_row(g)[5], names[g]] for g in G],
        [0.45, 1.8, 1.4, 1.1, 0.6, 1.65], size=6.8)
D.body("Object names are proposals in the customer namespace; confirm released SAP APIs and enhancement spots for S/4HANA 2025 and the Service Cloud V2 release in Discover.")
D.body("v1.1 (11 December 2026): G12 added – S/4HANA logic for the external alert catalogue A01–A08 (Configuration Guide 5.0.0J / 5.0.0JA), replacing the earlier SC-E03. D1–D9, G10–G12 are the master development list; earlier SC IDs are reconciled in the Development Register v1.0.")
D.body("v1.2 (11 December 2026): the integration builds D3–D8 and G10–G12 are issued as v1.1 on the latest BPD details. D1, D2 and D9 are unchanged (v1.0).")
D.body("v1.3 (16 December 2026): G10 is issued as v1.2. Option B uses SAP's standard integration with SAP Data Quality Management (5–7 instead of 8–12 person-days), and option C (HERE Maps) is new. The other designs are unchanged.")
ipath = os.path.join(OUTDIR, "Utility_Client_SCv2_Gap_Designs_Index_v1.3.docx")
D.save(ipath); CA.alias_docx(ipath)

xlsx(os.path.join(OUTDIR, "Utility_Client_SCv2_Gap_Designs_Objects_v1.3.xlsx"), [
    ("Requirements", ["Gap", "ID", "Requirement", "Priority"], [[g, *x] for g in G for x in G[g]["req"]]),
    ("Objects", ["Gap", "Object type", "Name", "Purpose"], [[g, *x] for g in G for x in G[g]["objects"]]),
    ("Acceptance tests", ["Gap", "ID", "Scenario", "Expected"], [[g, *x] for g in G for x in G[g]["accept"]]),
    ("Unit tests", ["Gap", "ID", "Test", "Expected"], [[g, *x] for g in G for x in G[g]["unit"]]),
])
print(OUTDIR, len(names), "FDD/TDD documents")
