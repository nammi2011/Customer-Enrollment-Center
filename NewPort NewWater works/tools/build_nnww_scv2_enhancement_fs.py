# -*- coding: utf-8 -*-
"""NNWW - Functional Specifications (v0.1) for the 7 SCv2 enhancements SC-E01 … SC-E07, with test cases
and step-by-step test scripts; plus a combined test-script workbook.

Master data: Solution Design DEVS (+ BL.EXTRA_DEVS), Development Specifications SPEC, SAFe backlog
(enabler stories), Solution Design processes, RICEFW register. Rule values in [brackets] are proposals
to be confirmed in the BPD workshops.

Usage: python build_nnww_scv2_enhancement_fs.py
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
OUT_X = os.path.join(OUTDIR, "NNWW_SCv2_Enhancement_Test_Scripts_v1.0.xlsx")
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
    if any(t.strip() == "" for t in [p[4]]):
        continue
    for d in [t.strip() for t in p[4].split(",")]:
        PROCS_BY_DEV[d].append(pid)


def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return sorted(i for i in out if i in REG)


# ================================================================== enhancement FS content
FS = {
"SC-E01": dict(
    title="Move Service-Order Determination",
    req="When a customer moves in, moves out or transfers, NNWW must automatically start the right field or AMI action for each installation – open or close the Sentryx valve and take a read for AMI meters, or create a turn-on, turn-off, install-meter or hydrant order for non-AMI meters – without the agent creating orders manually. The same rules must apply to agent, SEW portal and mass moves.",
    asis="CRM 7.0 move screens call custom programs that create move-in / move-out service orders and interaction records (#213, #217–#220); ECC workflows validate moves (#72, #75); AMI valve actions depend on the custom AMI-BR3 layer and Sentryx API programs.",
    tobe="The S/4 move-in / move-out processing used by the SCv2 move services (isu_c4c_v2_move), the SEW portal API (SC-I06) and mass moves calls one BRFplus application, Z_CS_MOVE_SO_DET, per installation. The decision tables return one action; the enhancement then creates the PM order or the AMI connection-status change request and returns the result to the move.",
    scope_in=["Move-in, move-out and transfer (both legs) for water, sewer and solid-waste installations with devices", "AMI and non-AMI meters, hydrant installations, owner-allocated premises", "Agent (SCv2), SEW portal and S/4 mass-move channels"],
    scope_out=["Dunning disconnection / reconnection (standard AMI and disconnection processes)", "Periodic meter replacement orders", "Scheduling in Clevest"],
    fields=[("Move type", "Move-in / move-out / transfer", "Move document"), ("Installation", "IS-U installation of the moved contract", "Contract"), ("Premise", "Premise of the move", "Move document"),
            ("Device / device location", "Installed meter and its location", "Installation structure"), ("AMI indicator", "Sentryx AMI meter with remote valve", "SC-E06 determination"),
            ("Connection status", "Connected / disconnected at the installation", "Installation status determination"), ("Division", "Water, sewer, solid waste", "Installation"),
            ("Move date", "Move-in / move-out date", "Move document"), ("Move reason", "Standard / backdated / bankruptcy / deceased", "Move document (extension field)"),
            ("Follow-up tenant", "Another move-in on the same premise and date", "Move documents"), ("Owner allocation", "Landlord agreement on the premise", "Owner allocation"),
            ("Hydrant flag", "Hydrant account / installation", "Extension field (SC-X03)"), ("Open orders", "Open turn-on / turn-off / install orders for the device location", "PM orders")],
    rules=[("Move-in", "1", "Hydrant installation without device", "HYDRANT – hydrant install order"),
           ("Move-in", "2", "No device installed", "INSTALL – install-meter order"),
           ("Move-in", "3", "Open turn-on / install order exists for the device location", "NONE – reuse open order (message W003)"),
           ("Move-in", "4", "AMI = yes and status disconnected", "AMI_OPEN – connection-status change (valve open) + move-in read"),
           ("Move-in", "5", "AMI = yes and status connected", "AMI_READ – move-in read only"),
           ("Move-in", "6", "AMI = no and status disconnected", "TURN_ON – turn-on order"),
           ("Move-in", "7", "AMI = no and status connected", "NONE – read by standard move-in reading"),
           ("Move-out", "1", "Owner allocation on premise", "NONE – revert to owner; service stays on"),
           ("Move-out", "2", "Hydrant installation", "HYDRANT – hydrant meter removal order"),
           ("Move-out", "3", "Follow-up tenant on the same date", "AMI_READ or NONE – final read only"),
           ("Move-out", "4", "AMI = yes and vacancy", "AMI_CLOSE – connection-status change (valve close) + final read"),
           ("Move-out", "5", "AMI = no and vacancy", "TURN_OFF – turn-off order")],
    rules_note="Rules are evaluated per installation, first match wins. Values are proposals to be confirmed in BPD-02 workshop 2 ('Move rules').",
    msgs=[("S", "ZCS_MOVE 001", "Order &1 created for installation &2"), ("S", "ZCS_MOVE 002", "AMI connection change requested for device &1"),
          ("W", "ZCS_MOVE 003", "Open order &1 reused – no new order created"), ("W", "ZCS_MOVE 004", "No determination rule found – exception case &1 created"),
          ("W", "ZCS_MOVE 005", "Order could not be created (&1) – exception case &2 created")],
    tech=["BRFplus application Z_CS_MOVE_SO_DET: functions FN_MOVE_IN_DET, FN_MOVE_OUT_DET; decision tables DT_MOVE_IN, DT_MOVE_OUT; procedure call for AMI indicator (SC-E06)",
          "Hook: released enhancement in the S/4 move-in / move-out document processing used by isu_c4c_v2_move – exact BAdI / enhancement spot confirmed in the technical design for the target release",
          "Order creation through released APIs (PM order; AMI connection-status change request of the S/4 AMI framework); order date = move date, or system date if backdated",
          "Clean core: no modification; BRFplus and enhancement implementation transported via standard transports"],
    nfr=["Adds < [1] s per installation to move save", "Idempotent: re-processing a move does not create duplicate orders"],
    auth="Runs in the move transaction under the integration user (SCv2) or the back-office user (mass moves); order creation authorisations for the integration user limited to NNWW move order types.",
    tests=[("Move-in, AMI meter, disconnected", "Vacant premise with Sentryx meter, status disconnected", "Customer C1, date = today", "Valve-open connection change requested; move-in read created; message 002", "Positive"),
           ("Move-in, non-AMI meter, disconnected", "Premise with non-AMI meter, disconnected", "Customer C2", "Turn-on order created; message 001 with order number", "Positive"),
           ("Move-in, no meter", "Premise without installed device", "Customer C3", "Install-meter order created", "Positive"),
           ("Move-in, hydrant", "Hydrant installation without device", "Hydrant customer H1", "Hydrant install order created", "Positive"),
           ("Move-in with open turn-on order", "Premise with open turn-on order", "Customer C4", "No new order; message 003 with existing order", "Negative"),
           ("Move-out, AMI, vacancy", "Active customer, AMI meter, no follow-up tenant", "Move-out date = today + 2", "Valve-close request and final read on move-out date", "Positive"),
           ("Move-out, owner allocation", "Premise with landlord agreement", "Tenant move-out", "No order; premise reverts to owner", "Positive"),
           ("No matching rule", "Installation with unmapped combination (test rule removed)", "Customer C5", "Exception case created; message 004; move saved", "Negative"),
           ("Portal move-in", "Same data as test 1 via SEW API", "Portal request", "Same result as test 1", "Positive"),
           ("Backdated move-in", "Move-in date 10 days in the past, non-AMI disconnected", "Customer C6", "Turn-on order dated today (system date)", "Positive")],
    script=lambda tc: [("Log on to SCv2 as a user with role Z_CSR (or submit the SEW API request for portal tests)", "Agent desktop opens"),
                       (f"Search the test premise ({tc[1]})", "Premise workspace shows service status and devices"),
                       (f"Start the guided move ({tc[0].split(',')[0]}) and enter {tc[2]}", "Dry-run checkpoints pass"),
                       ("Complete services, deposit, contract account and mailing steps; submit", "Move saved; confirmation shown"),
                       ("Check the message returned in the move result / case timeline", "Message as expected"),
                       ("In S/4, display the move document and related orders / AMI requests for the installation", tc[3])],
),
"SC-E02": dict(
    title="Move Validations and Final-Account Rules",
    req="Agents must see NNWW move rules at each step of the SCv2 move wizard before submitting, and move-outs must leave the final contract account correctly set up for the final bill and collections.",
    asis="Seven ECC workflows validate move-in / move-out creation, date changes and reversals (#72–#77); a custom report sets payment method and dunning procedure on final accounts (#373).",
    tobe="The SCv2 move wizard's dry-run checkpoints call S/4 through the SAP 'Simulate Move' iFlow; an NNWW request / response exit passes NNWW attributes and returns messages from a BRFplus validation function. At move-out, an S/4 determination sets the final-account attributes.",
    scope_in=["Move-in, move-out, transfer, date change and reversal validations", "Final-account payment method, dunning procedure and invoice delivery at move-out"],
    scope_out=["Standard date-threshold settings (configured in SCv2 Move Processes)", "Deposit calculation itself (standard)"],
    fields=[("Business partner", "Customer moving", "SCv2 move"), ("Contract account", "Existing or new", "SCv2 move"), ("Premise", "Move premise", "SCv2 move"), ("Move date", "Requested date", "SCv2 move"),
            ("Move reason", "Standard / backdated / bankruptcy / deceased", "Extension field"), ("Bankruptcy flag", "BP / CA indicator", "Extension field (S/4)"), ("Critical-need flag", "BP indicator", "Extension field (S/4)"),
            ("Deposit decision", "Calculated / waived", "SCv2 move"), ("Open balance", "Debt on other contract accounts of the BP", "S/4 FI-CA")],
    rules=[("Validation", "V1", "Move date more than [30] days in the past without reason 'backdated'", "Error – enter reason or change date"),
           ("Validation", "V2", "Open, not completed move-out on the premise for another customer", "Error – complete the other move first"),
           ("Validation", "V3", "Business partner flagged bankrupt and reason ≠ bankruptcy", "Warning – select bankruptcy reason"),
           ("Validation", "V4", "Open balance on other accounts above [$ x]", "Warning – deposit required per policy"),
           ("Validation", "V5", "Deposit waived without approval reference", "Error – approval required"),
           ("Validation", "V6", "Critical-need flag set", "Information – follow critical-need rules for valve actions"),
           ("Validation", "V7", "Date change on a move with completed order", "Error – reverse order first"),
           ("Final account", "F1", "Move-out saved", "Remove direct-debit incoming payment method; set dunning procedure 'Final' [code]; invoice delivery to forwarding address")],
    rules_note="Proposals to be confirmed in BPD-02 workshops 2–4.",
    msgs=[("E", "ZCS_MVAL 001", "Move date &1 is more than &2 days in the past – select reason 'Backdated'"), ("E", "ZCS_MVAL 002", "Premise &1 has an open move-out – complete it first"),
          ("W", "ZCS_MVAL 003", "Customer is flagged bankrupt – select move reason 'Bankruptcy'"), ("W", "ZCS_MVAL 004", "Open balance &1 on other accounts – deposit required"),
          ("E", "ZCS_MVAL 005", "Deposit waiver needs an approval reference"), ("I", "ZCS_MVAL 006", "Critical-need customer – follow critical-need valve rules"), ("E", "ZCS_MVAL 007", "Reverse completed order &1 before changing the date")],
    tech=["NNWW local iFlows on the Request / Response Exit of SAP iFlows 'Simulate Move' and 'Create Move' (ProcessDirect)", "S/4 BRFplus function FN_MOVE_VALIDATE returning message table", "Final-account determination at move-out via released enhancement / BRFplus (confirm hook in technical design)"],
    nfr=["Each dry-run checkpoint answers in < [2] s", "Messages shown in the wizard in plain language"],
    auth="No extra authorisation; messages never expose other customers' data.",
    tests=[("Backdated move without reason", "Move date 40 days in the past", "Reason standard", "Error ZCS_MVAL 001; cannot proceed", "Negative"),
           ("Backdated move with reason", "Move date 40 days in the past", "Reason backdated", "No error; move can proceed", "Positive"),
           ("Open move-out on premise", "Another customer's move-out not completed", "New move-in", "Error ZCS_MVAL 002", "Negative"),
           ("Bankrupt customer", "BP bankruptcy flag set", "Reason standard", "Warning ZCS_MVAL 003", "Negative"),
           ("Deposit waiver without approval", "Deposit waived", "No approval reference", "Error ZCS_MVAL 005", "Negative"),
           ("Critical-need customer", "Critical-need flag set", "Normal move-in", "Information ZCS_MVAL 006", "Positive"),
           ("Final account at move-out", "Customer on direct debit", "Move-out with forwarding address", "Direct debit removed; dunning procedure Final; invoices to forwarding address", "Positive"),
           ("Date change after completed order", "Move-in with completed turn-on order", "Change move-in date", "Error ZCS_MVAL 007", "Negative")],
    script=lambda tc: [("Log on to SCv2 as Z_CSR", "Agent desktop opens"), (f"Open the test customer / premise ({tc[1]})", "Customer Hub opens"),
                       (f"Start the guided move and enter: {tc[2]}", "Wizard runs dry-run checkpoint"), ("Press Next / Submit", tc[3]),
                       ("If saved, verify the contract account in the Customer Hub / S/4", "Values as expected")],
),
"SC-E03": dict(
    title="Business Alerts with Priority",
    req="Agents must see NNWW conditions that change how they handle a customer – critical need, bankruptcy, PromisePay, returned payments, safety, pending disconnection – as prioritised alerts when the customer, contract account or premise opens.",
    asis="CRM 7.0 shows Interaction Center alerts; alert count and a custom priority field were added by report #214 and a modification #221.",
    tobe="SCv2 external alerts call S/4 through the SAP sample iFlow 'Get Alerts'. An NNWW function module (copied from demo ISU_C4C_V2_ALERTS_GET, SAP Note 3618340) evaluates the NNWW conditions and returns alerts with signal type, message, icon and colour.",
    scope_in=["Contract account, premise, account and individual-customer context in the Agent Desktop", "Seven NNWW alert conditions"],
    scope_out=["Internal SCv2 alerts (configured separately)", "Alerts in list views (SAP: agent desktop only)"],
    fields=[("Context entity", "Contract account / premise / account / individual customer", "SCv2 request"), ("Context ID", "ID of the entity", "SCv2 request"), ("User, language", "Logged-on user, language", "SCv2 request")],
    rules=[("Alert", "A1", "Critical-need (medical) flag on BP / contract account", "Red – 'Critical-need customer – special disconnection rules'"),
           ("Alert", "A2", "Bankruptcy flag active", "Red – 'Bankruptcy – do not pursue collection'"),
           ("Alert", "A3", "Safety / access hazard note on premise", "Red – 'Safety note at premise – see access notes'"),
           ("Alert", "A4", "Disconnection document open or pending", "Yellow – 'Disconnection pending since &date'"),
           ("Alert", "A5", "PromisePay enrolment lock", "Yellow – 'Enrolled in PromisePay'"),
           ("Alert", "A6", "≥ [2] returned payments in 12 months", "Yellow – 'Returned payments – check payment method'"),
           ("Alert", "A7", "Active promise to pay", "Green – 'Promise to pay due &date'")],
    rules_note="Alert list, wording and priority to be confirmed in BPD-03 workshop 5. Alert text never contains medical detail.",
    msgs=[("—", "Response", "signalType, object, message, icon, colour (red / yellow / green)")],
    tech=["S/4 function module Z_ISU_C4C_V2_ALERTS_GET (copy of demo ISU_C4C_V2_ALERTS_GET) exposed as web service", "Integration flow from SAP sample 'Get Alerts' (Premise package) in an NNWW package",
          "SCv2 communication configuration 'Integrate Customer Insights with Alerts'; Alerts section enabled by adaptation"],
    nfr=["Response ≤ [1] s – called on every Customer Hub load", "Failure returns no alerts and never blocks the hub"],
    auth="Read-only; alert texts reveal no sensitive details.",
    tests=[("Critical-need alert", "CA with critical-need flag", "Open CA", "Red alert A1 at top", "Positive"), ("Bankruptcy alert", "BP bankrupt", "Open account", "Red alert A2", "Positive"),
           ("PromisePay alert", "CA with PromisePay lock", "Open CA", "Yellow alert A5", "Positive"), ("Multiple alerts ordered", "CA with A1, A5, A7", "Open CA", "Red first, then yellow, then green", "Positive"),
           ("No alerts", "Clean CA", "Open CA", "No alert entries", "Negative"), ("Back-end timeout", "S/4 service stopped in test", "Open CA", "Hub opens without alerts; error in CPI monitoring", "Negative"),
           ("Response time", "CA with all conditions", "Open 20 times", "90th percentile ≤ [1] s", "Performance")],
    script=lambda tc: [("Log on to SCv2 as Z_CSR", "Agent desktop opens"), (f"Prepare data in S/4: {tc[1]}", "Condition set"), (f"{tc[2]} in the Customer Hub", "Hub loads"),
                       ("Check the Alerts section", tc[3]), ("For negative tests, check Cloud Integration message monitoring", "Error logged, no user impact")],
),
"SC-E04": dict(
    title="Sewer and Solid-Waste Services in the Move Wizard",
    req="Sewer and solid-waste services (Newport News, Hampton, HRSD) must start and stop with water in the SCv2 move wizard.",
    asis="Moves in CRM / ECC create all NNWW contracts of the premise.",
    tobe="Build only if SAP confirms that NNWW's sewer / solid-waste division categories are not among the categories the wizard shows (01, 02, 03, 91). Option A: response exit adds these installations to the services list. Option B: S/4 determination moves in sewer / solid-waste contracts automatically with water.",
    scope_in=["Services step of move-in, move-out and transfer"], scope_out=["Billing of sewer / solid waste (S/4 standard)"],
    fields=[("Installations of premise", "All installations and divisions", "S/4 premise services"), ("Division category", "IS-U division category", "S/4 customising")],
    rules=[("Option A", "S1", "Installation with NNWW sewer / solid-waste division", "Shown in services list with Activate switch"),
           ("Option B", "S2", "Water moved in and sewer / solid-waste installation exists", "Contract created automatically for the same customer and date")],
    rules_note="Decision between option A and B after SAP confirmation (open point).",
    msgs=[("I", "ZCS_DIV 001", "Sewer / solid-waste service &1 added with water")],
    tech=["Option A: NNWW local iFlow on response exit of the premise services / move iFlows", "Option B: S/4 enhancement in move-in processing adding contracts"],
    nfr=["No additional wizard latency > [0.5] s"], auth="No additional authorisation.",
    tests=[("Water + sewer + solid waste premise", "Premise with three installations", "Move-in", "All three services moved in", "Positive"),
           ("Water only premise", "Single installation", "Move-in", "Only water", "Positive"),
           ("Move-out", "Customer with three services", "Move-out", "All three services moved out", "Positive"),
           ("Unsupported division", "Installation with unknown division", "Move-in", "Service shown read-only with message", "Negative")],
    script=lambda tc: [("Log on to SCv2 as Z_CSR", "Agent desktop opens"), (f"Open premise ({tc[1]})", "Premise shows services"), (f"Start {tc[2]} and open the Services step", "Services listed"),
                       ("Submit", tc[3]), ("Verify contracts in S/4", "Contracts as expected")],
),
"SC-E05": dict(
    title="Additional Meter-Reading Reasons",
    req="Agents must record customer and CSR reads with NNWW reading reasons beyond the SAP standard 02, 09 and 10.",
    asis="CRM / ECC read entry with NNWW reasons.",
    tobe="Extend the code-list mapping (report ISU_C4C_V2_CODE_LIST_MAPPING) with NNWW reasons and enable their use in the SCv2 meter-read service.",
    scope_in=["Meter-reading entry in the Premise workspace"], scope_out=["AMI reads (cannot be created or edited in SCv2 – SAP restriction)"],
    fields=[("Reading reason", "NNWW reason codes [list from BPD-06 workshop 1]", "S/4 customising"), ("Reading value, date", "Entered by agent", "SCv2")],
    rules=[("Reason", "R1", "Customer-provided read", "Allowed for Z_CSR"), ("Reason", "R2", "Re-read after dispute", "Allowed for Z_METERING"), ("Reason", "R3", "Override of implausible read", "Only Z_METERING / Z_SUPERVISOR")],
    rules_note="Reason list to be confirmed in BPD-06 workshop 1.",
    msgs=[("E", "S/4 standard", "Reason not allowed for this reading")],
    tech=["Code-list mapping extension and import", "S/4 enhancement allowing the reasons in isu_c4c_v2_meter_read (confirm hook)"],
    nfr=["—"], auth="Override reasons restricted by role (SCv2 code-list restriction).",
    tests=[("Import code list", "NNWW reasons configured in S/4", "Run mapping report and import", "Reasons available in SCv2", "Positive"),
           ("Customer read with new reason", "Non-AMI meter", "Reason R1", "Read saved in S/4 with reason", "Positive"),
           ("Override by CSR", "Implausible read", "Reason R3 as Z_CSR", "Reason not offered / rejected", "Negative")],
    script=lambda tc: [("Log on to SCv2 with the role in the test", "Agent desktop opens"), (f"Prepare: {tc[1]}", "Ready"), (f"Execute: {tc[2]}", "System responds"), ("Verify result", tc[3])],
),
"SC-E06": dict(
    title="Sentryx AMI Determination",
    req="SCv2 AMI features (AMI details, ping, remote reconnect) must recognise Sentryx meters with remote valves.",
    asis="AMI status and valve actions via custom AMI-BR3 tools.",
    tobe="Implement enhancement point EHP_ISU_C4C_DEVICE_AMI (spot ES_DEVICE_DATA) to flag Sentryx meters as AMI, and EHP_ISU_C4C_AMI_RECONNECT_DER (spot ES_ISU_C4C_PREMISE) to derive remote-reconnect eligibility.",
    scope_in=["Premise device view, AMI ping, remote reconnect"], scope_out=["AMI communication itself (standard AMI services)"],
    fields=[("Device", "Installed meter", "S/4"), ("AMI assignment", "Sentryx AMS / device category", "S/4 AMI framework"), ("Valve capability", "Remote disconnect valve present", "Device attribute"), ("Disconnection document", "Status", "S/4")],
    rules=[("AMI flag", "D1", "Device assigned to Sentryx AMS", "AMI = yes"), ("AMI flag", "D2", "No AMS assignment", "AMI = no"),
           ("Reconnect", "D3", "AMI = yes, valve = yes, disconnection document 'carried out'", "Remote Reconnect enabled"), ("Reconnect", "D4", "Valve = no", "Remote Reconnect disabled")],
    rules_note="Attribute source for valve capability confirmed with the AMI workstream.",
    msgs=[("—", "UI", "Remote Reconnect button enabled / disabled")],
    tech=["Enhancement implementations for EHP_ISU_C4C_DEVICE_AMI and EHP_ISU_C4C_AMI_RECONNECT_DER"], nfr=["No noticeable impact on premise load"],
    auth="Remote Reconnect only for collections / metering / supervisor roles.",
    tests=[("Sentryx meter", "Device with Sentryx AMS", "Open premise", "AMI details and ping available", "Positive"), ("Non-AMI meter", "No AMS", "Open premise", "No AMI actions", "Positive"),
           ("AMI without valve", "Sentryx meter, no valve, disconnected", "Open premise", "Remote Reconnect disabled", "Negative"),
           ("Remote reconnect", "AMI with valve, document carried out", "Remote Reconnect as Z_COLLECTIONS", "Reconnection order created; status updated", "Positive")],
    script=lambda tc: [("Log on to SCv2 (Z_COLLECTIONS for reconnect tests, else Z_CSR)", "Agent desktop opens"), (f"Open premise with: {tc[1]}", "Premise workspace"), (f"Action: {tc[2]}", "System responds"), ("Verify", tc[3])],
),
"SC-E07": dict(
    title="Move Mailing / Forwarding Address Logic",
    req="Move-ins default the right mailing address and move-outs capture a forwarding address for the final bill, per NNWW rules.",
    asis="CRM move screens and ECC programs maintain addresses (#373 sets account data at move-out).",
    tobe="Build only if SCv2 standard defaults don't fit: EHP_ISU_C4C_ADDRESS_LOGIC_MI (spot ES_ISU_C4C_MOVE_EDIT) for move-in mailing address and EHP_ISU_C4C_ADDRESS_LOGIC_MO (spot ES_ISU_C4C_MOVEOUT_EDIT) for forwarding address.",
    scope_in=["Mailing step of move-in, move-out and transfer"], scope_out=["Address validation service (SC-I05)"],
    fields=[("Premise address", "Service address", "S/4"), ("Customer address", "BP address", "S/4"), ("PO box / mailing address", "Alternative mailing address", "SCv2 move"), ("Forwarding address", "Address after move-out", "SCv2 move")],
    rules=[("Move-in", "M1", "Customer has a PO box mailing address", "Default mailing = PO box"), ("Move-in", "M2", "Otherwise", "Default mailing = premise address"),
           ("Move-out", "M3", "No forwarding address entered", "Error – forwarding address required for final bill"), ("Move-out", "M4", "Forwarding address entered", "Set as fixed address on final account")],
    rules_note="Confirm in BPD-02 workshop 3 whether standard defaults suffice.",
    msgs=[("E", "ZCS_ADDR 001", "Forwarding address required for the final bill")],
    tech=["Enhancement implementations for EHP_ISU_C4C_ADDRESS_LOGIC_MI / _MO", "USPS validation via SC-I05"], nfr=["—"], auth="No additional authorisation.",
    tests=[("PO box customer move-in", "BP with PO box", "Move-in", "Mailing address = PO box", "Positive"), ("Standard move-in", "BP without PO box", "Move-in", "Mailing = premise", "Positive"),
           ("Move-out without forwarding address", "Active customer", "Move-out, no address", "Error ZCS_ADDR 001", "Negative"),
           ("Move-out with forwarding address", "Active customer", "Move-out with address", "Final account fixed address set", "Positive")],
    script=lambda tc: [("Log on to SCv2 as Z_CSR", "Agent desktop opens"), (f"Open customer ({tc[1]})", "Customer Hub"), (f"Run {tc[2]}", "Mailing step shown"), ("Submit", tc[3])],
),
}
assert sorted(FS) == sorted(d for d in DEV if d.startswith("SC-E"))

# ================================================================== documents
TS_ROWS = []
for d, f in FS.items():
    dv = DEV[d]
    bpd, st = STORY.get(d, ("—", None))
    D = BrandedDoc(f"Newport News Waterworks  |  FS {d} {f['title']}", "v0.1  |  26 September 2026")
    D.title(f"Functional Specification – {d} {f['title']}", "SAP Service Cloud V2 / S/4HANA Utilities enhancement – with test cases and test scripts",
            "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / Enhancement (E)"], ["Complexity", dv[5]], ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{bpd} / {st['id'] if st else '—'} (feature {st['feature'] if st else '—'})"],
        ["Processes supported", ", ".join(f"{p} {PROC[p][1]}" for p in sorted(PROCS_BY_DEV.get(d, []), key=lambda v: [int(t) for t in v.split('.')])) or "—"],
        ["Legacy objects replaced", ", ".join(f"#{k} {REG[k][3]}" for k in nums(dv[6])) or "—"],
        ["Status", "Draft v0.1 for functional review; rule values in [brackets] confirmed in the BPD workshops"],
    ], [1.8, 5.2], size=8)
    D.table(["Version", "Description", "Date", "Author"], [["0.1", "Initial draft from Development Specifications v1.0", DATE, "Nammiai"], ["1.0", "[Approved]", "[Date]", "[Author]"]], [0.8, 3.6, 1.3, 1.3], size=8)

    D.h("1. Business Requirement", 1)
    D.body(f["req"])
    D.h("2. Current Process (As-Is)", 1)
    D.body(f["asis"])
    D.h("3. Proposed Solution (To-Be)", 1)
    D.body(f["tobe"])
    D.h("3.1 Scope", 2)
    D.table(["In scope", "Out of scope"], [[a, b] for a, b in zip(f["scope_in"] + [""] * 5, f["scope_out"] + [""] * 5) if a or b], [3.5, 3.5], size=8)
    D.h("4. Functional Design", 1)
    sp = SPEC[d]
    D.h("4.1 Trigger", 2)
    D.body(sp["trigger"])
    D.h("4.2 Input Data", 2)
    D.table(["Field", "Description", "Source"], [list(x) for x in f["fields"]], [1.6, 3.2, 2.2], size=7.8)
    D.h("4.3 Processing Logic", 2)
    for i, s in enumerate(sp["logic"], start=1):
        D.bullet(s, f"Step {i}.")
    D.h("4.4 Rules / Decision Table", 2)
    D.table(["Area", "Rule", "Condition", "Result"], [list(x) for x in f["rules"]], [0.9, 0.6, 2.9, 2.6], size=7.6)
    D.body(f["rules_note"], bold_lead="Note.")
    D.h("4.5 Output", 2)
    D.body(sp["outputs"])
    D.h("4.6 Messages", 2)
    D.table(["Type", "Message", "Text"], [list(x) for x in f["msgs"]], [0.6, 1.4, 5.0], size=7.8)
    D.h("4.7 Error Handling", 2)
    D.body(sp["errors"])
    D.h("5. Technical Considerations", 1)
    for t in f["tech"]:
        D.bullet(t)
    D.body(sp["deps"], bold_lead="Dependencies:")
    D.h("6. Security and Authorisation", 1)
    D.body(f["auth"])
    D.h("7. Non-Functional Requirements", 1)
    for t in f["nfr"]:
        D.bullet(t)
    D.h("8. Assumptions and Open Points", 1)
    for t in sp["open"] or ["None"]:
        D.bullet(t)
    D.h("9. Test Cases", 1)
    tcs = [(f"TC-{d[3:]}-{i + 1:02d}", *t) for i, t in enumerate(f["tests"])]
    D.table(["ID", "Scenario", "Preconditions / test data", "Input", "Expected result", "Type"], [[t[0], t[1], t[2], t[3], t[4], t[5]] for t in tcs],
            [0.75, 1.3, 1.6, 1.1, 1.65, 0.6], size=7)
    if st:
        D.body("; ".join(f"Given {g}, when {w}, then {t}." for g, w, t in st["ac"]), bold_lead=f"Enabler story {st['id']} acceptance criteria covered:")
    D.h("10. Test Scripts", 1)
    for t in tcs:
        D.h(f"{t[0]} {t[1]}", 2)
        steps = f["script"](t[1:])
        D.table(["Step", "Action", "Expected result", "Actual / pass-fail"], [[i + 1, a, e, ""] for i, (a, e) in enumerate(steps)], [0.45, 3.0, 2.6, 0.95], size=7.4)
        for i, (a, e) in enumerate(steps, start=1):
            TS_ROWS.append([d, t[0], t[1], t[5], i, a, e, "", "Not run"])
    D.h("11. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW process owner", "[Name]", "[Date]"], ["Nammiai functional lead", "[Name]", "[Date]"], ["Nammiai technical lead", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"FS {d} {f['title'].replace('/', '-')} v0.1.docx")
    D.save(path)
    print(path)

# ================================================================== workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Test Scripts"
hdr = ["Enhancement", "Test case", "Scenario", "Type", "Step", "Action", "Expected result", "Actual result", "Status"]
wid = [11, 13, 36, 11, 6, 60, 55, 30, 10]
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
