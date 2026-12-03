# -*- coding: utf-8 -*-
"""NNWW - Technical Design Documents (v1.0 draft) for the 7 SCv2 enhancements SC-E01 … SC-E07.

Builds on the enhancement FS content (fields, rules, messages, technical notes, tests) and reuses the helpers /
common content of the interface TDD generator. Custom object names are proposals (customer namespace); hook
points marked 'confirm' are verified in the target S/4HANA release during build.

Usage: python build_nnww_scv2_enhancement_tdd.py
"""
import os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


EN = load("build_nnww_scv2_enhancement_fs.py", "assert sorted(FS)")
T = load("build_nnww_scv2_interface_tdd.py", "# ================================================================== interface technical content")
BrandedDoc, code, flow_figure = T["BrandedDoc"], T["code"], T["flow_figure"]
LANDSCAPE, NAMING, OUTDIR, FIGDIR = T["LANDSCAPE"], T["NAMING"], T["OUTDIR"], T["FIGDIR"]
FS, DEV, SPEC, STORY = EN["FS"], EN["DEV"], EN["SPEC"], EN["STORY"]

ABAP_STD = [
    ("Language version", "ABAP for Cloud Development where released APIs exist; classic ABAP only in a tier-2 wrapper class (ZCL_SC_*_WRAPPER) around non-released APIs"),
    ("Modifications", "None – only BAdI / enhancement-spot implementations, BRFplus and new Z objects (clean core)"),
    ("Package", "ZSC_<dev> per enhancement, software component NNWW_SCV2"),
    ("Code quality", "ATC with SAP S/4HANA readiness and clean-core checks – no priority 1 / 2 findings; ABAP Unit coverage ≥ [80] % of rule logic"),
    ("Messages", "Message class per enhancement; texts in English, short and plain"),
    ("Logging", "Application log (BAL) object ZSC, sub-object per enhancement; BRFplus trace off in production (on demand)"),
]

# ================================================================== enhancement technical content
TD = {
"SC-E01": dict(
    pattern="Rule-driven enhancement in S/4: an implementation in the move-in / move-out processing calls the BRFplus application Z_CS_MOVE_SO_DET per installation; a determination class creates the PM order or the AMI connection-status change and returns messages to the move result shown in SCv2.",
    nodes=[("SCv2 / SEW / mass move", "Move wizard (isu_c4c_v2_move)\nSEW API (SC-I06)\nMass-move program", "scv2"), ("S/4 move processing", "Hook implementation\nZCL_SC_E01_MOVE_HOOK\n(hook confirmed)", "s4"),
           ("BRFplus", "Z_CS_MOVE_SO_DET\nFN_MOVE_IN_DET\nFN_MOVE_OUT_DET", "s4"), ("S/4 PM / AMI", "PM order (Clevest)\nAMI connection-status\nchange + read", "s4")],
    links=[(0, 1, "move create", False), (1, 2, "per installation", True), (1, 3, "create order / request", False)],
    decisions=[("D1", "Synchronous determination inside move save through a released BAdI in move-in / move-out processing; fallback: asynchronous handler on the move-document CREATED workflow event (SWE2) with result posted to the case timeline", "Synchronous gives the agent the order number in the move result; fallback keeps clean core if no suitable released hook exists in the target release"),
               ("D2", "All decisions in BRFplus decision tables; ABAP only reads data and executes the action", "Business can review rules; changes without code"),
               ("D3", "Idempotency check against open orders for the device location before creating", "Re-processing and portal retries never duplicate orders"),
               ("D4", "Orders created with the move date, or system date if backdated", "Clevest schedules only current or future work")],
    objects=[("ZCL_SC_E01_MOVE_HOOK", "BAdI implementation class (hook confirmed in release)", "Entry point; loops installations of the move; calls determination"),
             ("ZCL_SC_E01_SO_DETERMINATION", "Class", "Builds BRFplus context, calls function, executes action, collects messages"),
             ("ZCL_SC_E01_ACTION_EXECUTOR", "Class", "Creates PM order (BAPI_ALM_ORDER_MAINTAIN via wrapper) or AMI connection-status change request (AMI framework API – confirmed in build)"),
             ("ZCL_SC_E01_DATA_READER", "Class", "Reads installation, device, premise, owner allocation, hydrant flag, open orders; calls SC-E06 AMI indicator"),
             ("Z_CS_MOVE_SO_DET", "BRFplus application", "Functions FN_MOVE_IN_DET, FN_MOVE_OUT_DET; decision tables DT_MOVE_IN, DT_MOVE_OUT; result element ACTION"),
             ("ZSC_E01_ORDTYP", "Customising table", "Action (incl. DEFAULT) → PM order type, activity type, priority, planner group"),
             ("ZCS_MOVE", "Message class", "Messages 001–005 (§6)"), ("ZSC / E01", "Application log object / sub-object", "Decision log per move")],
    signature="""CLASS zcl_sc_e01_so_determination DEFINITION PUBLIC FINAL CREATE PUBLIC.
  PUBLIC SECTION.
    TYPES: BEGIN OF ty_result,
             anlage   TYPE anlage,         " installation
             action   TYPE char10,         " AMI_OPEN / AMI_CLOSE / AMI_READ / TURN_ON / TURN_OFF / INSTALL / HYDRANT / NONE
             document TYPE char20,         " PM order or AMI request ID
             messages TYPE bapiret2_t,
           END OF ty_result,
           tt_result TYPE STANDARD TABLE OF ty_result WITH EMPTY KEY.
    METHODS determine
      IMPORTING iv_move_type   TYPE char1          " I = move-in, O = move-out
                iv_move_doc    TYPE char12         " move-in / move-out document
                iv_move_date   TYPE dats
                it_anlage      TYPE string_table   " installations of the move
                iv_simulate    TYPE abap_bool DEFAULT abap_false
      RETURNING VALUE(rt_result) TYPE tt_result.
ENDCLASS.""",
    pseudo="""FOR EACH installation IN move:
  ctx = data_reader->read( installation )            " device, premise, division, status, owner, hydrant, open orders
  ctx-ami = sc_e06->is_ami( ctx-device )              " SC-E06
  action = BRFplus( FN_MOVE_IN_DET | FN_MOVE_OUT_DET, ctx )   " first match wins
  IF action = NONE AND ctx-open_order IS NOT INITIAL -> message ZCS_MOVE 003 (reuse)
  ELSEIF action IS INITIAL -> action = DEFAULT (default field order) + BPEM exception case + ZCS_MOVE 004
  ELSEIF simulate = false:
     date = COND( move_date < sy-datum THEN sy-datum ELSE move_date )
     doc  = executor->execute( action, ctx, date )    " PM order or AMI request
     IF error -> BPEM exception case + ZCS_MOVE 005 ELSE ZCS_MOVE 001 / 002
  write application log ( installation, inputs, action, document )
RETURN results -> move result messages (shown in SCv2)""",
    errors=[("No rule matched", "Default field order created (default row in ZSC_E01_ORDTYP) and BPEM exception case; warning ZCS_MOVE 004", "BPEM worklist"),
            ("PM order / AMI request fails", "Move is saved; BPEM exception case with error text; warning ZCS_MOVE 005", "BPEM + application log"),
            ("BRFplus runtime error", "Treated as 'no rule matched'; log entry with exception text", "Application log"),
            ("Duplicate processing", "Open-order check returns existing order; no new order", "—")],
    perf=[("Runtime", "< [1] s per installation incl. order creation"), ("Reads", "Buffered reads per move; no SELECT in loops"), ("Mass moves", "Same logic; package processing in mass-move program")],
    unit=[("UT-E01-01", "ABAP Unit: BRFplus decision table – each rule row (12)", "Expected action per row"), ("UT-E01-02", "Test double for executor: AMI_OPEN", "AMI request called with move date"),
          ("UT-E01-03", "Backdated move", "Order date = system date"), ("UT-E01-04", "Open order exists", "No create; message 003"),
          ("UT-E01-05", "Executor error", "BPEM case + message 005"), ("UT-E01-06", "Simulate mode", "No documents created; action returned")],
    open=["Released hook point in move-in / move-out processing for the target S/4 release (else fallback D1)", "AMI connection-status change API of the S/4 AMI framework for Sentryx", "NNWW PM order types / activity types per action"],
),
"SC-E02": dict(
    pattern="Validation enhancement across the SCv2 move wizard: NNWW local iFlows on the request / response exits of SAP's 'Simulate Move' and 'Create Move' iFlows pass NNWW attributes to S/4; an S/4 implementation calls the BRFplus validation function and appends messages to the move response; at move-out a determination sets final-account attributes.",
    nodes=[("SCv2 move wizard", "Dry-run checkpoints\nand final save", "scv2"), ("Cloud Integration", "SAP Simulate / Create Move\n+ NNWW_E02_Move_ReqExit\n+ NNWW_E02_Move_RespExit", "btp"),
           ("S/4 move service", "isu_c4c_v2_move\nZCL_SC_E02_MOVE_VALIDATE\n(ES_ISU_C4C_MOVE_EDIT – confirm)", "s4"), ("BRFplus", "Z_CS_MOVE_VALIDATE\nFN_MOVE_VALIDATE\nFN_FINAL_ACCOUNT", "s4")],
    links=[(0, 1, "simulate / create", True), (1, 2, "SOAP + extension", True), (2, 3, "validate", True)],
    decisions=[("D1", "Validations run in S/4 (single rule set), not in SCv2 custom logic", "Same rules for SCv2, SEW portal and mass moves"),
               ("D2", "NNWW attributes travel in the proxy extension of the move request (request exit)", "No second service call per checkpoint"),
               ("D3", "Messages returned in the standard response message list (response exit maps severity)", "Wizard shows them without UI changes"),
               ("D4", "Final-account attributes set with BAPI_ISUACCOUNT_CHANGE after move-out save", "Released, documented API")],
    objects=[("NNWW_E02_Move_ReqExit / RespExit", "iFlows (exits, ProcessDirect)", "Map extension fields in; map messages out"),
             ("ZCL_SC_E02_MOVE_VALIDATE", "BAdI implementation class (spot confirmed)", "Calls FN_MOVE_VALIDATE at simulate and create"),
             ("ZCL_SC_E02_FINAL_ACCOUNT", "Class", "Move-out: payment method, dunning procedure, invoice delivery via BAPI_ISUACCOUNT_CHANGE"),
             ("Z_CS_MOVE_VALIDATE", "BRFplus application", "FN_MOVE_VALIDATE (rules V1–V7), FN_FINAL_ACCOUNT (F1)"),
             ("ZSC_E02_PARAM", "Customising table", "Backdating days, balance threshold, final dunning procedure code"),
             ("ZCS_MVAL", "Message class", "Messages 001–007 (§6)")],
    signature="""METHODS validate
  IMPORTING is_move      TYPE zsc_s_e02_move      " BP, CA, premise, date, reason, deposit decision, flags
            iv_step      TYPE char10              " INIT / BP / DATE / NEXT / CREATE
  RETURNING VALUE(rt_msg) TYPE bapiret2_t.

METHODS set_final_account
  IMPORTING iv_vkont     TYPE vkont_kk
            is_fwd_addr  TYPE bapiaddr1
  RETURNING VALUE(rt_msg) TYPE bapiret2_t.""",
    pseudo="""ON simulate / create of move (request contains NNWW extension: reason, bankruptcy, critical-need, deposit approval):
  ctx = build_context( request, open balance from FI-CA, open move-outs on premise, completed orders )
  msgs = BRFplus( FN_MOVE_VALIDATE, ctx, step )        " V1..V7 -> E / W / I
  append msgs to service response
  IF any E -> standard move not created (create step)
ON move-out created:
  final = BRFplus( FN_FINAL_ACCOUNT, ctx )             " F1
  BAPI_ISUACCOUNT_CHANGE( remove incoming payment method, dunning proc = final, invoice to forwarding address )
  BAPI_TRANSACTION_COMMIT only within the move LUW (no separate commit)""",
    errors=[("Validation error", "Message in wizard; move not created", "—"), ("BRFplus / S/4 technical error", "Generic message 'Move rules unavailable'; logged; create blocked", "Application log"),
            ("Final-account update fails", "Move-out saved; BPEM exception case for back office", "BPEM"), ("iFlow exit error", "Standard wizard error; nothing saved", "CPI monitoring")],
    perf=[("Checkpoint response", "< [2] s end to end"), ("Reads", "FI-CA balance read once per session step via buffered API")],
    unit=[("UT-E02-01", "ABAP Unit: V1–V7 each true / false", "Correct severity and message"), ("UT-E02-02", "Exit iFlow mapping", "Extension elements and messages mapped"),
          ("UT-E02-03", "Final account", "Payment method removed, dunning procedure set"), ("UT-E02-04", "Error in create step", "No move document")],
    open=["Suitability of ES_ISU_C4C_MOVE_EDIT for validations vs. another released hook", "Deposit and backdating parameters (BPD-02 workshops)"],
),
"SC-E03": dict(
    pattern="SCv2 external alerts: on each Customer Hub load SCv2 calls the NNWW copy of SAP's 'Get Alerts' sample iFlow, which calls the S/4 function module Z_ISU_C4C_V2_ALERTS_GET (copy of demo ISU_C4C_V2_ALERTS_GET, SAP Note 3618340) returning prioritised alerts.",
    nodes=[("SCv2 Customer Hub", "Alerts section\n(external alerts)", "scv2"), ("Cloud Integration", "NNWW_E03_Get_Alerts\n(copy of SAP sample)", "btp"),
           ("S/4HANA", "Z_ISU_C4C_V2_ALERTS_GET\nZCL_SC_E03_ALERT_RULES", "s4")],
    links=[(0, 1, "HTTPS (sync)", True), (1, 2, "SOAP / RFC", True)],
    decisions=[("D1", "Copy SAP demo function module and sample iFlow into NNWW namespace", "SAP demo objects are not to be changed"),
               ("D2", "Rules as ABAP class with one method per alert, ordered by priority", "Fast (called on every hub load); simple unit tests"),
               ("D3", "Fail silent: errors return an empty list", "Hub must never be blocked")],
    objects=[("Z_ISU_C4C_V2_ALERTS_GET", "Function module (RFC / web service)", "Copy of demo; calls rule class"), ("ZCL_SC_E03_ALERT_RULES", "Class", "A1–A7 checks; builds alert list"),
             ("NNWW_E03_Get_Alerts", "iFlow", "From SAP sample 'Get Alerts' (Premise package)"), ("ZSC_E03_ALERT", "Customising table", "Alert ID, active flag, colour, icon, message text ID"),
             ("Communication configuration 'Integrate Customer Insights with Alerts'", "SCv2", "Endpoint to iFlow"), ("Alerts section", "SCv2 adaptation", "Customer Hub, contract account, premise")],
    signature="""FUNCTION z_isu_c4c_v2_alerts_get
  IMPORTING
    VALUE(iv_entity)   TYPE string     " CONTRACT_ACCOUNT / PREMISE / ACCOUNT / INDIVIDUAL_CUSTOMER
    VALUE(iv_id)       TYPE string
    VALUE(iv_user)     TYPE string
    VALUE(iv_language) TYPE laiso
  EXPORTING
    VALUE(et_alerts)   TYPE zsc_t_e03_alert.   " signalType, object, message, icon, colour""",
    pseudo="""resolve context -> BP, contract accounts, premise
FOR EACH active alert IN ZSC_E03_ALERT ORDER BY priority:
  A1 critical-need flag   A2 bankruptcy flag   A3 premise safety note
  A4 open disconnection   A5 PromisePay lock   A6 >= [2] returned payments in 12 months
  A7 active promise to pay
  IF condition true -> append ( signalType, object, text with &date, icon, colour )
EXCEPTION -> log, return empty list""",
    errors=[("S/4 error / timeout", "Empty alert list; CPI log", "CPI monitoring"), ("Alert text missing", "Fallback text 'Check account'", "—")],
    perf=[("Response", "≤ [1] s p95 – called on every hub load"), ("Reads", "Single read per data source; no reads of line items beyond 12-month returned-payment count (aggregate)")],
    unit=[("UT-E03-01", "ABAP Unit: each alert true / false", "Alert present / absent"), ("UT-E03-02", "Ordering", "Red before yellow before green"),
          ("UT-E03-03", "Exception in a check", "Other alerts still returned"), ("UT-E03-04", "iFlow round-trip", "SCv2 shows alerts")],
    open=["Final alert list, wording and priorities (BPD-03 workshop 5)"],
),
"SC-E04": dict(
    pattern="Contingent enhancement (build only if SAP confirms NNWW sewer / solid-waste division categories are not shown by the move wizard). Option A adds the installations to the services list through a response exit; option B adds the contracts in S/4 when water is moved in.",
    nodes=[("SCv2 move wizard", "Services step", "scv2"), ("Cloud Integration", "Option A:\nNNWW_E04_Services_RespExit", "btp"), ("S/4 move-in", "Option B:\nZCL_SC_E04_ADD_CONTRACTS", "s4")],
    links=[(0, 1, "services list", True), (1, 2, "move create", True)],
    decisions=[("D1", "Decide option after SAP confirmation (open point)", "Avoid building what the standard already supports"),
               ("D2", "Recommended: option B (S/4) if agents need no choice per service", "Rule in one place; also covers SEW and mass moves"),
               ("D3", "Option A only if agents must be able to deselect a service", "UI choice needs the wizard list")],
    objects=[("NNWW_E04_Services_RespExit", "iFlow (option A)", "Adds NNWW division installations to services response"),
             ("ZCL_SC_E04_ADD_CONTRACTS", "Class (option B) in move-in hook (shared with SC-E01 hook)", "Creates sewer / solid-waste contracts with water"),
             ("ZSC_E04_DIV", "Customising table", "Division / division category → handled by option"), ("ZCS_DIV", "Message class", "Message 001")],
    signature="""METHODS add_linked_contracts            " option B
  IMPORTING iv_move_in_doc TYPE char12
            iv_premise     TYPE vstelle
            iv_move_date   TYPE dats
  RETURNING VALUE(rt_msg)  TYPE bapiret2_t.""",
    pseudo="""OPTION A (response exit): FOR EACH installation OF premise WITH division IN ZSC_E04_DIV -> add to services list (Activate = true)
OPTION B (S/4): AFTER water move-in created:
  FOR EACH installation OF premise WITH division IN ZSC_E04_DIV AND no active contract:
     add contract to the same move-in document (standard move-in API) -> message ZCS_DIV 001""",
    errors=[("Unknown division", "Service shown read-only with message", "—"), ("Contract creation fails (B)", "Water move-in stays; BPEM exception case", "BPEM")],
    perf=[("Latency", "< [0.5] s added to services step / move save")],
    unit=[("UT-E04-01", "Premise with water + sewer + solid waste", "All three moved in"), ("UT-E04-02", "Premise with water only", "No change"), ("UT-E04-03", "Contract creation error (B)", "BPEM case")],
    open=["SAP confirmation of supported division categories", "Option A vs. B decision"],
),
"SC-E05": dict(
    pattern="Code-list and S/4 enhancement: NNWW meter-reading reasons are added to the code-list mapping for SCv2 and accepted by the S/4 meter-read service; role restriction limits override reasons.",
    nodes=[("SCv2 Premise workspace", "Meter-read entry\nReason code list\n(restricted by role)", "scv2"), ("Cloud Integration", "SAP meter-read iFlow\n(value mapping)", "btp"),
           ("S/4HANA", "isu_c4c_v2_meter_read\nZCL_SC_E05_READ_REASON\n(hook confirmed)", "s4")],
    links=[(0, 1, "create read", True), (1, 2, "SOAP", True)],
    decisions=[("D1", "Extend code list via report ISU_C4C_V2_CODE_LIST_MAPPING and import", "Standard mechanism"),
               ("D2", "S/4 enhancement only to allow additional reasons in the meter-read service", "Validation of reads stays standard")],
    objects=[("ZSC_E05_REASON", "Customising table", "Allowed NNWW reasons for SCv2 entry"), ("ZCL_SC_E05_READ_REASON", "BAdI / enhancement implementation (confirm)", "Accepts reasons from ZSC_E05_REASON"),
             ("Reading-reason code list", "SCv2 code list + restriction", "NNWW reasons; override reasons only for Z_METERING / Z_SUPERVISOR")],
    signature="""METHODS is_reason_allowed
  IMPORTING iv_reason         TYPE ablesgr
  RETURNING VALUE(rv_allowed) TYPE abap_bool.""",
    pseudo="""ON meter-read create from SCv2:
  IF reason IN standard (02, 09, 10) -> standard
  ELSEIF reason IN ZSC_E05_REASON -> accept, pass to standard read entry (plausibility unchanged)
  ELSE -> standard error 'Reason not allowed'""",
    errors=[("Reason not allowed", "Standard S/4 message returned to SCv2", "—"), ("Implausible read", "Standard plausibility / BPEM", "BPEM")],
    perf=[("Latency", "No measurable change")],
    unit=[("UT-E05-01", "Each NNWW reason", "Read accepted"), ("UT-E05-02", "Unknown reason", "Rejected"), ("UT-E05-03", "Override reason as Z_CSR", "Not selectable in SCv2")],
    open=["Reason list from BPD-06 workshop 1", "Hook in meter-read service for additional reasons"],
),
"SC-E06": dict(
    pattern="Implementation of the two SAP-provided enhancement points of the Utilities add-on so SCv2 AMI features recognise Sentryx meters: EHP_ISU_C4C_DEVICE_AMI (spot ES_DEVICE_DATA) and EHP_ISU_C4C_AMI_RECONNECT_DER (spot ES_ISU_C4C_PREMISE).",
    nodes=[("SCv2 Premise", "Device view\nAMI ping\nRemote Reconnect", "scv2"), ("Cloud Integration", "SAP premise /\nAMI iFlows", "btp"),
           ("S/4HANA", "ZEI_SC_E06_DEVICE_AMI\nZEI_SC_E06_RECONNECT\nZCL_SC_E06_AMI", "s4")],
    links=[(0, 1, "premise load / action", True), (1, 2, "SOAP", True)],
    decisions=[("D1", "Use SAP's designated enhancement points only", "Supported extension of the add-on"),
               ("D2", "One reusable class ZCL_SC_E06_AMI=>IS_AMI used also by SC-E01", "Single AMI definition")],
    objects=[("ZEI_SC_E06_DEVICE_AMI", "Enhancement implementation (ES_DEVICE_DATA / EHP_ISU_C4C_DEVICE_AMI)", "Sets AMI flag"),
             ("ZEI_SC_E06_RECONNECT", "Enhancement implementation (ES_ISU_C4C_PREMISE / EHP_ISU_C4C_AMI_RECONNECT_DER)", "Derives reconnect eligibility"),
             ("ZCL_SC_E06_AMI", "Class", "IS_AMI( device ), HAS_VALVE( device ), CAN_RECONNECT( device, disconnection doc )")],
    signature="""CLASS zcl_sc_e06_ami DEFINITION PUBLIC FINAL CREATE PRIVATE.
  PUBLIC SECTION.
    CLASS-METHODS is_ami        IMPORTING iv_equnr TYPE equnr RETURNING VALUE(rv) TYPE abap_bool.
    CLASS-METHODS has_valve     IMPORTING iv_equnr TYPE equnr RETURNING VALUE(rv) TYPE abap_bool.
    CLASS-METHODS can_reconnect IMPORTING iv_equnr TYPE equnr iv_discno TYPE discno RETURNING VALUE(rv) TYPE abap_bool.
ENDCLASS.""",
    pseudo="""IS_AMI: device assigned to the Sentryx AMS in the S/4 AMI framework (D1) -> true, else false (D2)
HAS_VALVE: device attribute / characteristic for remote valve (source confirmed with AMI workstream)
CAN_RECONNECT: IS_AMI AND HAS_VALVE AND disconnection document status 'carried out' (D3); valve = no -> false (D4)""",
    errors=[("Missing AMS assignment", "Treated as non-AMI", "—"), ("Attribute not found", "HAS_VALVE = false (reconnect disabled)", "Application log")],
    perf=[("Premise load", "No noticeable impact (buffered reads)")],
    unit=[("UT-E06-01", "Sentryx device", "AMI = yes"), ("UT-E06-02", "Non-AMI device", "AMI = no"), ("UT-E06-03", "Reconnect rules D3 / D4", "Enabled / disabled")],
    open=["Attribute source for valve capability (AMI workstream)"],
),
"SC-E07": dict(
    pattern="Implementation of the Utilities add-on enhancement points for move address defaults, built only if SCv2 standard defaults don't fit: EHP_ISU_C4C_ADDRESS_LOGIC_MI (spot ES_ISU_C4C_MOVE_EDIT) and EHP_ISU_C4C_ADDRESS_LOGIC_MO (spot ES_ISU_C4C_MOVEOUT_EDIT).",
    nodes=[("SCv2 move wizard", "Mailing / forwarding\naddress step", "scv2"), ("Cloud Integration", "SAP move iFlows", "btp"),
           ("S/4HANA", "ZEI_SC_E07_ADDR_MI\nZEI_SC_E07_ADDR_MO", "s4"), ("Address validation", "SC-I05", "btp")],
    links=[(0, 1, "move edit", True), (1, 2, "SOAP", True), (2, 3, "validate", True)],
    decisions=[("D1", "Build only after BPD-02 workshop 3 confirms standard defaults don't fit", "Avoid unnecessary code"),
               ("D2", "Forwarding address validated by SC-I05 before setting on final account", "Final bill reaches the customer")],
    objects=[("ZEI_SC_E07_ADDR_MI", "Enhancement implementation (ES_ISU_C4C_MOVE_EDIT / EHP_ISU_C4C_ADDRESS_LOGIC_MI)", "Default mailing address (M1, M2)"),
             ("ZEI_SC_E07_ADDR_MO", "Enhancement implementation (ES_ISU_C4C_MOVEOUT_EDIT / EHP_ISU_C4C_ADDRESS_LOGIC_MO)", "Forwarding address rules (M3, M4)"), ("ZCS_ADDR", "Message class", "Message 001")],
    signature="""METHODS default_mailing_address     " move-in (M1 / M2)
  IMPORTING iv_partner TYPE bu_partner iv_premise TYPE vstelle
  RETURNING VALUE(rs_addr) TYPE bapiaddr1.
METHODS check_forwarding_address    " move-out (M3 / M4)
  IMPORTING is_fwd TYPE bapiaddr1
  RETURNING VALUE(rt_msg) TYPE bapiret2_t.""",
    pseudo="""MOVE-IN: IF BP has PO-box mailing address -> default = PO box (M1) ELSE default = premise address (M2)
MOVE-OUT: IF forwarding address initial -> error ZCS_ADDR 001 (M3)
          ELSE validate (SC-I05) and set as fixed address on final contract account (M4)""",
    errors=[("Forwarding address missing", "Error ZCS_ADDR 001 in wizard", "—"), ("Validation service unavailable", "Address saved unvalidated (SC-I05 fail-open)", "SC-I05 monitoring")],
    perf=[("Latency", "< [0.5] s per step excl. SC-I05")],
    unit=[("UT-E07-01", "BP with PO box", "PO box defaulted"), ("UT-E07-02", "Move-out without forwarding address", "Error 001"), ("UT-E07-03", "Forwarding address entered", "Fixed address on final account")],
    open=["Confirm whether standard defaults suffice (BPD-02 workshop 3)"],
),
}
assert sorted(TD) == sorted(FS)

# ================================================================== documents
for d, f in FS.items():
    t, dv, sp = TD[d], DEV[d], SPEC[d]
    bpd, st = STORY.get(d, ("—", None))
    fig = os.path.join(FIGDIR, f"fig_tdd_{d.lower().replace('-', '_')}.png")
    flow_figure(d, f["title"], t["nodes"], t["links"], fig)
    D = BrandedDoc(f"Newport News Waterworks  |  TDD {d} {f['title']}", f"v1.0 draft  |  {DATE}")
    D.title(f"Technical Design – {d} {f['title']}", "SAP Service Cloud V2 enhancement – technical design", "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / Enhancement ({dv[1]})"], ["Complexity", dv[5]], ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{bpd} / {st['id'] if st else '—'}"], ["Functional specification", f"FS {d} {f['title']} v0.1"],
        ["Status", "Draft for technical review; object names are proposals; hook points marked 'confirm' verified in the target S/4 release"],
    ], [1.8, 5.2], size=8)
    D.table(["Version", "Description", "Date", "Author"], [["1.0 draft", f"Initial technical design from FS {d} v0.1", DATE, "Nammiai"], ["1.0", "[Approved]", "[Date]", "[Author]"]], [1.0, 3.4, 1.3, 1.3], size=8)

    D.h("1. Introduction", 1)
    D.body(f["req"], bold_lead="Business requirement:")
    D.body(t["pattern"], bold_lead="Technical approach:")
    D.table(["Reference", "Document"], [[f"FS {d} v0.1", "Functional specification incl. test cases and scripts"], ["DS v1.0", "NNWW SCv2 Development Specifications"],
                                        ["SRD v1.0", "NNWW SCv2 Security and Roles Design"], ["TS v1.0", "NNWW SCv2 Test Strategy"]], [1.6, 5.4], size=8)

    D.h("2. Technical Architecture", 1)
    D.figure(fig, f"Figure 1 – {d} component flow", width=7.0)
    D.h("2.1 Design decisions", 2)
    D.table(["ID", "Decision", "Rationale"], [list(x) for x in t["decisions"]], [0.4, 3.4, 3.2], size=7.6)
    D.h("2.2 Development standards", 2)
    D.table(["Area", "Standard"], [list(x) for x in ABAP_STD], [1.5, 5.5], size=7.4)

    D.h("3. Functional Summary (from FS)", 1)
    D.table(["Data", "Meaning", "Source"], [list(x) for x in f["fields"]], [1.8, 3.2, 2.0], size=7.2)
    D.table(["Group", "Rule", "Condition", "Result"], [list(x) for x in f["rules"]], [0.9, 0.5, 3.0, 2.6], size=7.2)
    D.body(f["rules_note"])

    D.h("4. Object Design", 1)
    D.table(["Object", "Type", "Responsibility"], [list(x) for x in t["objects"]], [2.2, 2.1, 2.7], size=7.3)
    D.h("4.1 Interface / signature", 2)
    code(D, t["signature"], size=6.8)
    D.h("4.2 Processing logic (pseudo-code)", 2)
    code(D, t["pseudo"], size=6.8)
    D.h("4.3 Technical notes from FS", 2)
    for x in f["tech"]:
        D.bullet(x)

    D.h("5. Configuration and Customising", 1)
    cust = [o for o in t["objects"] if "Customising" in o[1] or "BRFplus" in o[1] or "code list" in o[1].lower() or "SCv2" in o[1]]
    D.table(["Object", "Type", "Content"], [list(x) for x in cust] or [["—", "—", "No customising objects"]], [2.2, 2.1, 2.7], size=7.3)

    D.h("6. Messages", 1)
    D.table(["Type", "Message", "Text"], [list(x) for x in f["msgs"]], [0.6, 1.4, 5.0], size=7.4)

    D.h("7. Error Handling and Logging", 1)
    D.table(["Situation", "Handling", "Monitoring"], [list(x) for x in t["errors"]], [1.7, 3.8, 1.5], size=7.4)
    D.body(sp["errors"], bold_lead="From FS:")

    D.h("8. Security and Authorisation", 1)
    D.body(f["auth"])
    D.bullet("No authorisation checks bypassed; standard S/4 authorisation objects apply to order, contract-account and move APIs")
    D.bullet("Application-log entries contain IDs only – no names, addresses or medical detail")

    D.h("9. Performance", 1)
    D.table(["Aspect", "Target / approach"], [list(x) for x in t["perf"]] + [["FS NFR", "; ".join(f["nfr"])]], [1.6, 5.4], size=7.6)

    D.h("10. Transport and Deployment", 1)
    for x in ["S/4 objects (classes, enhancement implementations, BRFplus, customising, message classes) in one transport request per enhancement: DEV → QAS → PRD",
              "BRFplus applications of storage type 'customising' where business maintains rule values; 'system' otherwise",
              "Cloud Integration exits (where used) via SAP Cloud Transport Management; SCv2 code lists / adaptations via tenant transport",
              "Deployment checklist: ATC clean, ABAP Unit green, customising values present, application-log object active"]:
        D.bullet(x)
    D.h("10.1 Naming conventions", 2)
    D.table(["Object", "Convention", "Note"], [list(x) for x in NAMING], [1.6, 2.2, 3.2], size=7.4)

    D.h("11. Unit Test Plan", 1)
    D.table(["ID", "Test", "Expected result"], [list(x) for x in t["unit"]], [0.9, 3.4, 2.7], size=7.6)
    D.body(f"Functional test cases TC-{d[3:]}-01 … TC-{d[3:]}-{len(f['tests']):02d} and scripts are in FS {d} and NNWW_SCv2_Enhancement_Test_Scripts_v1.0.xlsx.")

    D.h("12. Open Points", 1)
    for x in dict.fromkeys(t["open"] + (sp["open"] or [])):
        D.bullet(x)

    D.h("13. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW IT lead", "[Name]", "[Date]"], ["NNWW process owner", "[Name]", "[Date]"],
                                        ["Nammiai technical lead", "[Name]", "[Date]"], ["Nammiai solution architect", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"TDD {d} {f['title'].replace('/', '-')} v1.0.docx")
    try:
        D.save(path)
        print(path)
    except PermissionError:
        print("SKIPPED (open in Word):", path)
