# -*- coding: utf-8 -*-
"""NNWW AMI – Functional Specifications and Technical Design Documents for the 22 AMI developments, FS test-case
workbook, Technical Design Index and Development Design Register.

Usage: python build_nnww_ami_fs_tdd.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx.shared import Pt
import nnww_ami_master as M
import nnww_ami_figs as F
from nnww_ami_common import new_doc, doc_control, xlsx, devs_of
import nnww_ami_sapref as R
ALL_SERVICES = R.MR_SERVICES + R.DISC_SERVICES + R.DEVICE_SERVICES


def services_of(d):
    return [x for x in ALL_SERVICES if d in x[7]]


def facts_of(d):
    key = {'AM-I01': ('SMDS', 'MDE orchestration', 'Initial sync', 'FEH activation'), 'AM-E01': ('SMDS', 'MDE orchestration'), 'AM-E02': ('FEH activation', 'FEH for MR results', 'FEH categories'),
           'AM-E03': ('Device category AMI data', 'Activation groups', 'Device AMI attributes'), 'AM-C01': ('Existing devices', 'Initial sync', 'Device category AMI data'),
           'AM-I02': ('Result upload', 'Document identification', 'Performance', 'FEH for MR results'), 'AM-I03': ('Order sending', 'Bulk flow (use case 3a)', 'Manual reads to MDUS (use case 3b)'),
           'AM-I04': ('On-demand read (use case 4)',), 'AM-E04': ('MR BAdIs',), 'AM-E05': ('MR BAdIs', 'MR monitoring'), 'AM-E06': ('Sending results to MDUS', 'Manual reads to MDUS (use case 3b)'),
           'AM-I05': ('Order status flow', 'Remote flag', 'Timeouts', 'FEH categories', 'Reason codes (service)'), 'AM-E07': ('Remote flag', 'Manual handling', 'Capabilities', 'Processing variants'),
           'AM-W01': ('Workflow', 'Work items', 'Manual handling', 'Mass activities'), 'AM-C02': ('Order status flow', 'Mass activities'),
           'AM-E08': ('Event processing', 'Event statuses', 'Transactions', 'Custom result structures', 'Customizing'), 'AM-I06': ('Event statuses', 'Event processing'), 'AM-I07': ('Event statuses', 'Transactions'),
           'AM-X01': ('Device AMI attributes',), 'AM-X02': ('Message monitoring', 'Monitoring', 'CDS views'), 'AM-R01': ('CDS views', 'Fiori apps'), 'AM-I08': ('Device AMI attributes',)}.get(d, ())
    pool = R.MR_FACTS + R.DISC_FACTS + R.DEVICE_FACTS + R.EVENT_FACTS + R.MR_FLOW_FACTS
    return [f for f in pool if f[0] in key]


FSDIR = os.path.join(M.OUT, "Functional Specifications"); os.makedirs(FSDIR, exist_ok=True)
TDDIR = os.path.join(M.OUT, "Technical Designs"); os.makedirs(TDDIR, exist_ok=True)
BACKLOG = M.build_backlog()
STORY = {s["ref"]: s for v in BACKLOG.values() for s in v["stories"]}

# ------------------------------------------------------------------ technical design content per development
# objects: list of (object type, name, purpose); code: pseudocode / ABAP / Groovy sketch; mapping: rows (source, target, rule)
TD = {
    "AM-E01": dict(objects=[("Enhancement implementation", "ZEI_AMI_SMDS_ACTIVITY", "BAdI ISU_SE_DEVICESMREPLBLKRCO_ASYN – stamp activity"), ("Class", "ZCL_AMI_SMDS_ACTIVITY", "Classification logic"),
                            ("Table", "ZAMI_SMDS_SENT", "Watermark per device (last change number sent)")],
                   code="""METHOD if_isu_se_devicesmreplblkrco~outbound_processing.
  LOOP AT ch_output-message ASSIGNING FIELD-SYMBOL(<msg>).
    DATA(lv_act) = zcl_ami_smds_activity=>classify(
                     iv_device = <msg>-utilities_device-id
                     iv_since  = zcl_ami_smds_activity=>watermark( <msg>-utilities_device-id ) ).
    " precedence: RETIRE > REMOVE > REPLACE > INSTALL > CREATION > MODIFY
    APPEND VALUE #( type_code = 'ZAMI_ACTIVITY' value = lv_act ) TO <msg>-message_header-business_scope.
  ENDLOOP.
ENDMETHOD.""", mapping=[("CDHDR / CDPOS EQUI, EGERH", "Activity", "Change classes → CREATION / INSTALL / MODIFY / REMOVE / REPLACE / RETIRE"), ("Activity", "MessageHeader/BusinessScope", "TypeCode ZAMI_ACTIVITY")]),
    "AM-E02": dict(objects=[("Enhancement implementation", "ZEI_AMI_FEH", "BAdI ISU_SE_FEH_EXCEPTION"), ("Customizing", "FEH / PPO for UDEV002, UDEV008, MRDOC002", "Error categories and resolution strategy")],
                   code="""METHOD if_isu_se_feh_exception~check_feh_usage.
  cv_use_feh = xsdbool( iv_service_operation = 'UDEV002' OR
                        iv_service_operation = 'UDEV008' OR
                        iv_service_operation = 'MRDOC002' ).
ENDMETHOD.""", mapping=[("Service operation", "FEH usage", "UDEV002 / UDEV008 / MRDOC002 → FEH on; others standard")]),
    "AM-E03": dict(objects=[("Enhancement implementation", "ZEI_AMI_DM", "BAdI ISU_AMI_DM – defaults"), ("Enhancement implementation", "ZEI_AMI_DEVICE_MDE", "BAdI ISU_AMI_DEVICE_MDE – registration"), ("Custom table", "ZAMI_CAT_CAPGRP", "Device category → AMS / capability group")],
                   code="""METHOD if_isu_ami_dm~set_default_values.
  SELECT SINGLE ams, capgroup FROM zami_cat_capgrp
    WHERE matnr = @is_device-matnr INTO @DATA(ls_map).
  IF sy-subrc = 0.
    cs_ami-ams      = ls_map-ams.        " SENTRYX
    cs_ami-capgroup = ls_map-capgroup.   " WATER_RDM / WATER_RD / WATER_CELL
  ENDIF.
ENDMETHOD.""", mapping=[("Material / device category", "AMS", "SENTRYX for all Mueller categories"), ("Material / device category", "Capability group", "RDM → WATER_RDM; node → WATER_RD; cellular → WATER_CELL")]),
    "AM-E04": dict(objects=[("Enhancement implementation", "ZEI_AMI_ATTR_MR", "BAdI ISU_AMI_ATTR_MR"), ("Table", "ZAMI_ODR_QUOTA", "Quota per role and device")],
                   code="""METHOD if_isu_ami_attr_mr~check_on_demand_allowed.
  IF zcl_ami_auth=>has_role( 'Z_CSR' ) = abap_false AND zcl_ami_auth=>has_role( 'Z_METERING' ) = abap_false.
    RAISE EXCEPTION TYPE cx_isu_ami_attr_mr EXPORTING textid = zcx_ami=>not_authorised.
  ENDIF.
  IF zcl_ami_quota=>exceeded( iv_user = sy-uname iv_device = iv_device ).  " 10 / user / hour
    RAISE EXCEPTION TYPE cx_isu_ami_attr_mr EXPORTING textid = zcx_ami=>quota.
  ENDIF.
ENDMETHOD.""", mapping=[("User role", "Allowed", "Z_CSR, Z_METERING, Z_BILLING"), ("Requests per hour", "Throttle", "> 10 per user or open order on device → reject")]),
    "AM-E05": dict(objects=[("Enhancement implementation", "ZEI_AMI_MR", "BAdI ISU_AMI_MR – order context"), ("Enhancement implementation", "ZEI_AMI_MR_2", "BAdI ISU_AMI_MR_2 – result annotations"), ("Table", "ZAMI_EST_STREAK", "Estimation streak per register")],
                   code="""METHOD if_isu_ami_mr_2~before_result_processing.
  LOOP AT ct_results ASSIGNING FIELD-SYMBOL(<r>).
    zcl_ami_mr_rules=>annotate( CHANGING cs_result = <r> ).   " NNWW annotations only
  ENDLOOP.
ENDMETHOD.
" estimation streak: on 3rd consecutive estimate → create on-demand MR order""", mapping=[("Result", "Annotation", "Rules R01–R16 subset (zero consumption, reverse flow, spike)"), ("Estimate count", "Action", "3 → on-demand read order")]),
    "AM-E06": dict(objects=[("Enhancement implementation", "ZEI_AMI_SEND_MR", "BAdI ISU_AMI_SEND_MR")],
                   code="""METHOD if_isu_ami_send_mr~send_corrected_result.
  cv_send = xsdbool( is_mrdoc-ablstat = '1'              " billing relevant
                 AND zcl_ami_device=>is_ami( is_mrdoc-equnr )
                 AND is_mrdoc-istablart <> 'Z9' ).       " not rejected
ENDMETHOD.""", mapping=[("MR document status", "Send", "Billing-relevant, AMI device, not rejected")]),
    "AM-E07": dict(objects=[("Enhancement implementation", "ZEI_AMI_DISC_ELIG", "BAdI ISU_AMI_MANUAL_DISCONNECT / _AMISTAT"), ("Class", "ZCL_AMI_DISC_RULES", "Eligibility checks"), ("Table", "ZAMI_CMD_HOLD", "Command holds per device"), ("Table", "ZAMI_MORATORIUM", "Moratorium calendar")],
                   code="""METHOD if_isu_ami_manual_disconnect~decide_remote.
  DATA(ls_chk) = zcl_ami_disc_rules=>check( is_discdoc ).
  " valve capable (AMCG W10, activation group W1S), protected customer, notice complete,
  " open arrangement, moratorium day, command hold
  cv_remote = ls_chk-remote_allowed.
  IF ls_chk-blocked = abap_true.
    cv_reason = ls_chk-reason.            " shown on the disconnection document
  ENDIF.
ENDMETHOD.""", mapping=[("Capability group / activation group", "Remote", "W10 with W1S only (capabilities 1 / 2 operational)"), ("Hold / moratorium / protected", "Block", "Reason on document; no command"), ("Final remote failure", "Fallback", "AM-W01 service order")]),
    "AM-E08": dict(objects=[("Enhancement implementation", "ZEI_AMI_EM_CORE", "BAdI ISU_AMI_EM_CORE"), ("BRFplus", "ZAMI_EVENT_RULES", "Category → action decision table"), ("BPEM case categories", "LEAK_FOLLOWUP, TAMPER_RP, STORM_SUMMARY, RECON_VALVE", "Case creation")],
                   code="""METHOD if_isu_ami_em_core~process_event.
  DATA(ls_action) = zcl_ami_event_rules=>decide( is_event ).   " BRFplus ZAMI_EVENT_RULES
  CASE ls_action-action.
    WHEN 'CASE'. zcl_ami_bpem=>create( is_event ls_action-casecat ).
    WHEN 'HOLD'. zcl_ami_hold=>set( is_event-device ).
    WHEN 'ODR'.  zcl_ami_mr=>on_demand( is_event-device ).
  ENDCASE.
ENDMETHOD.""", mapping=[("LEAK / HIGHUSE", "BPEM / SEW", "Severity high or > 72 h → LEAK_FOLLOWUP"), ("TAMPER", "Case + hold", "TAMPER_RP"), ("COMM", "Storm-aware", "Summary case per collector"), ("VALVE unsolicited", "Case + hold", "RECON_VALVE")]),
}
IFLOW = {  # interface developments: (iFlows, SAP service, Sentryx API, queues)
    "AM-I01": (["NNWW_AMI01_DeviceReplication", "NNWW_AMI03_EndpointRegistered"], "UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out / ConfirmationBulk_In; UtilitiesDeviceERPSmartMeterRegisteredNotification_In", "Installation API (upsert, retire)", ["JMS AMI01_OUT", "JMS AMI03_IN"]),
    "AM-I02": (["NNWW_AMI04_MidnightReads"], "MeterReadingDocumentERPResultBulkCreateRequest_In", "Billing API bulk export / SFTP file", ["JMS AMI04_BATCH (500 items)"]),
    "AM-I03": (["NNWW_AMI05_MROrders", "NNWW_AMI06_MRResults", "NNWW_AMI11_CorrectedReads"], "SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out / CancellationRequest_Out; ResultCreateRequest_Out", "Billing API", ["JMS AMI05_OUT", "JMS AMI11_OUT"]),
    "AM-I04": (["NNWW_AMI07_OnDemandRead", "NNWW_AMI14_StatusQuery"], "On-demand MR order create (sync) + result bulk create; status query", "On-demand read / ping endpoint", ["JMS AMI07_RESULT"]),
    "AM-I05": (["NNWW_AMI08_ConnStatusChange", "NNWW_AMI09_ConnStatusResult", "NNWW_AMI10_ConnStatusCancel", "NNWW_AMI16_ManualValveState"], "SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out / ConfirmationCreate_In / CancellationRequest_Out", "Device Control API (close / open valve, status)", ["JMS AMI08_CMD", "Data Store AMI_IDEMPOTENCY (90 d)"]),
    "AM-I06": (["NNWW_AMI12_LeakHighUsage"], "UtilitiesSmartMeterEventERPBulkCreateRequest_In; account lookup OData", "Alerts webhook; SEW notification API", ["JMS AMI12_IN", "JMS AMI12_SEW", "Data Store AMI12_DEDUPE (7 d)"]),
    "AM-I07": (["NNWW_AMI13_MeterEvents"], "UtilitiesSmartMeterEventERPBulkCreateRequest_In", "Events / Networking API", ["JMS AMI13_IN", "Data Store AMI13_STORM"]),
    "AM-I08": (["NNWW_AMI15_Reconciliation"], "OData ZAMI_RECON_SRV", "Installation / Networking APIs (inventory)", ["—"]),
}
TD["AM-E03"] = dict(objects=[("Customizing", "Device category AMI Data tab", "Advanced Meter indicator, AMS and capability-group determination groups (no code)"),
                             ("Enhancement implementation", "ZEI_AMI_DM", "BAdI ISU_AMI_DM – default activation group"), ("Enhancement implementation", "ZEI_AMI_DEVICE_MDE", "BAdI ISU_AMI_DEVICE_MDE – service selection per trigger"),
                             ("Custom table", "ZAMI_CAT_ACTGRP", "Category / premise type → activation group")],
                    code="""METHOD if_isu_ami_dm~set_default_activation_group.   " method name per BAdI definition in the target release
  SELECT SINGLE actgrp FROM zami_cat_actgrp
    WHERE devcat = @is_device-matnr AND premtype = @is_premise-vbsart INTO @DATA(lv_grp).
  cv_amicag = COND #( WHEN sy-subrc = 0 THEN lv_grp ELSE 'W1N' ).   " W1N until commissioned; W1S commissioned location; W1C protected
ENDMETHOD.""", mapping=[("Device category", "AMS / capability group", "Standard determination groups: SX → SENTRYX; W10 / W20 / W30"),
                         ("Category + premise type", "Activation group", "W1N new (reads only), W1S commissioned (all), W1C protected (no remote disconnection)"), ("MDE trigger", "Service", "SMDS covers device, location, register, PoD")])
TD["AM-E08"] = dict(objects=[("Customizing", "Event Management settings", "Event types with BRFplus function and reject flag"), ("BRFplus application", "ZAMI_EM_EXPR (copy of ISU_AMI_EM_EXPR)", "Event type → action"),
                             ("Custom expression", "ZAMI_SET_COMMAND_HOLD", "Command hold for tamper / valve mismatch"), ("BPEM case categories", "LEAK_FOLLOWUP, TAMPER_RP, STORM_SUMMARY, RECON_VALVE", "Case creation"),
                             ("BAdI (optional)", "ISU_AMI_EM_CORE (PARSE_LEAN_TRACE)", "Only if a custom result structure is used")],
                    code="""BRFplus function per event type (decision table):
  event type LEAK   : severity >= HIGH or duration > 72 h -> Create BPEM case LEAK_FOLLOWUP
  event type TAMPER : Create BPEM case TAMPER_RP + custom expression ZAMI_SET_COMMAND_HOLD
  event type COMM   : collector in storm mode -> No action (summary case from Integration Suite)
  event type VALVE  : unsolicited change -> Create BPEM case RECON_VALVE + command hold
Scheduling: EAMIEVTPROC02 every 15 min; REAMIEM_EVENT_BATCH_PROC hourly for interrupted / error events""",
                    mapping=[("LEAK / HIGHUSE", "BPEM / SEW", "Severity high or > 72 h → LEAK_FOLLOWUP"), ("TAMPER", "Case + hold", "TAMPER_RP"), ("COMM", "Storm-aware", "Summary case per collector"),
                             ("VALVE unsolicited", "Case + hold", "RECON_VALVE"), ("Unknown equipment / reject type", "Status Rejected", "Standard")])
IFLOW["AM-I04"] = (["NNWW_AMI07_OnDemandRead", "NNWW_AMI14_OperationalState"], "SmartMeterMeterReadingDocumentERPCreateRequest_Out (async) → MeterReadingDocumentERPResultCreateRequest_In; OperationalStateByIDQuery_Out / Response_In",
                   "On-demand read / endpoint status endpoints", ["JMS AMI07_RESULT"])
IFLOW["AM-I05"] = (["NNWW_AMI08_ConnStatusChange", "NNWW_AMI09_ConnStatusResult", "NNWW_AMI10_ConnStatusCancel", "NNWW_AMI16_ManualValveState"],
                   "SmartMeterUtilitiesConnectionStatusChangeRequestERPBulkCreateRequest_Out / BulkCreateConfirmation_In / CancellationRequest_Out / CancellationConfirmation_In / BulkNotification_Out",
                   "Device Control API (close / open valve, status)", ["JMS AMI08_CMD", "Data Store AMI_IDEMPOTENCY (90 d)"])
TD_X = {
    "AM-X01": [("CDS view", "ZI_AMI_ReconInventory", "SAP device / POD / disconnection inventory"), ("OData V4 service", "ZAMI_RECON_SRV", "Inventory for AM-I08 and discrepancy post"), ("Report", "ZAMI_RECON", "Compare, categorise, BPEM"), ("Table", "ZAMI_RECON_RUN", "Run log")],
    "AM-X02": [("CDS views", "ZI_AMI_DeviceTimeline, ZC_AMI_Cockpit", "Union of MR documents, disconnection documents, events, holds"), ("RAP BO", "ZR_AMI_COCKPIT (read-only)", "Behaviour: ping action"), ("Fiori elements app", "AMI Operations Cockpit", "List report + object page with timeline")],
    "AM-W01": [("RAP business object", "ZR_AMI_CMD_APPROVAL + Fiori approval app", "Dual approval record (SAP Business Workflow is not available for remote AMI activities)"), ("Class", "ZCL_AMI_CMD_HOLD", "Hold check before EAMIDISCSEND01 dispatch"), ("Class", "ZCL_AMI_FALLBACK_SO", "Clevest service order with AMI context")],
    "AM-R01": [("CDS analytical queries", "ZC_AMI_ReadCompletenessQ, ZC_AMI_CommandKPIQ, ZC_AMI_EventQ, ZC_AMI_AuditQ", "KPIs and audit"), ("DCL", "ZC_AMI_*", "Role-based access"), ("Fiori", "KPI tiles / query browser", "Operations dashboard")],
    "AM-C01": [("Standard reports", "REAMI_FILL_AMS_AMCG_IN_DEVICE, EAMICAG (REAMI_FILL_AMICAG_IN_DEV)", "AMS, capability group, activation group for converted devices"), ("Migration object", "ZAMI_MIG_DEVICE_ATTR", "Endpoint ids and PoD external ids"), ("Report", "ZAMI_CROSSWALK_RECON", "Crosswalk reconciliation vs Sentryx export"), ("Job", "EAMISYNC", "SMDS initial load")],
    "AM-C02": [("Report", "ZAMI_MIG_OPEN_DISC", "Open disconnection documents and order status check"), ("Report", "ZAMI_MIG_HOLDS", "Holds and protected flags"), ("Procedure", "Command authority switch", "Emergency stop, re-point, release")],
}


def test_cases(d):
    s = M.SPEC[d]
    tcs = []
    for i, l in enumerate(s["logic"], 1):
        tcs.append((f"{d}-TC{i:02d}", f"Positive: {l}", s["inputs"], f"{l} – result as specified", "Functional"))
    tcs.append((f"{d}-TC{len(tcs) + 1:02d}", "Negative: " + s["errors"], "Invalid / failing input", s["errors"], "Negative"))
    st = STORY.get(d)
    if st:
        g, w, t = st["ac"][0]
        tcs.append((f"{d}-TC{len(tcs) + 1:02d}", "Acceptance: " + f"given {g}, when {w}", "QAS test data", t, "Acceptance"))
    return tcs


def fs(d):
    x, s = M.DEVS[d], M.SPEC[d]
    D = new_doc(f"FS {d} {x[2]}", f"Functional Specification – {M.TYPE_NAME[x[1]]}")
    doc_control(D)
    procs = [p for p in M.PROC if d in devs_of(p)]
    D.h("1. Overview")
    D.table(["Item", "Value"], [("Development", f"{d} – {x[2]}"), ("Type", M.TYPE_NAME[x[1]]), ("Complexity", x[5]), ("Owning BPD", x[7]), ("Processes", ", ".join(procs) or "Cutover / migration"),
                                ("Technology", x[4]), ("Legacy objects replaced", x[6]), ("Backlog", STORY[d]["id"] if d in STORY else "—")], [1.8, 5.2])
    D.h("2. Business requirement")
    D.body(x[3] + ".")
    for p in procs:
        D.bullet(M.STORIES[p][0] + " – " + M.STORIES[p][1], f"{p}:")
    D.h("3. Functional design")
    D.table(["Aspect", "Specification"], [("Trigger", s["trigger"]), ("Inputs", s["inputs"]), ("Outputs", s["outputs"]), ("Error handling", s["errors"]), ("Security", s["security"]), ("Dependencies", s["deps"])], [1.6, 5.4])
    D.h("Processing logic", 2)
    for i, l in enumerate(s["logic"], 1):
        D.bullet(l, f"Step {i}.")
    if procs:
        D.h("Process context", 2)
        D.figure(F.flow_png(procs[0]), f"Figure – {procs[0]} {M.PROC[procs[0]][1]}", 6.6)
    D.h("4. SAP standard reference")
    for r in (M.sapref(procs[0]) if procs else [M.REF_HELP]):
        D.bullet(r)
    if services_of(d):
        D.h("SAP standard services used", 2)
        D.table(["Service operation", "Direction / mode", "Mapping BAdI", "FEH", "Purpose"], [(x[0], f"{x[1]}; {x[2]}", x[4], x[5], x[6]) for x in services_of(d)], [2.3, 1.0, 1.6, 0.6, 1.5], size=7)
    if facts_of(d):
        D.h("SAP standard behaviour relied on", 2)
        D.table(["Topic", "SAP standard", "Source"], facts_of(d), [1.2, 4.3, 1.5], size=7.5)
    if d in ("AM-E07", "AM-W01", "AM-R01", "AM-I05"):
        D.h("Remote disconnection operating rules", 2)
        D.table(["Rule", "Design", "Configured in"], M.RCD_MODEL, [1.3, 4.2, 1.5], size=7)
    if d in ("AM-X01", "AM-I08"):
        D.h("Mismatch categories", 2)
        D.table(["Code", "Mismatch", "Action"], M.RECON_CATEGORIES, [0.6, 3.4, 3.0], size=7.5)
    D.h("5. Test cases")
    D.table(["Id", "Scenario", "Data", "Expected", "Type"], test_cases(d), [0.9, 2.3, 1.2, 2.0, 0.6], size=7.5)
    D.h("6. Open points")
    for o in s["open"] or ["None"]:
        D.bullet(o)
    path = os.path.join(FSDIR, f"FS_{d}_{x[2].replace('/', '-').replace(' ', '_')}_v1.0.docx")
    D.save(path)
    return path


def tdd(d):
    x, s = M.DEVS[d], M.SPEC[d]
    D = new_doc(f"TDD {d} {x[2]}", f"Technical Design – {M.TYPE_NAME[x[1]]}")
    doc_control(D, ["FS " + d + " v1.0"])
    D.h("1. Technical overview")
    D.table(["Item", "Value"], [("Development", f"{d} – {x[2]}"), ("Type / technology", f"{M.TYPE_NAME[x[1]]} – {x[4]}"), ("Landscape", "S/4 DEV → QAS → PRD; Integration Suite DEV / QAS / PRD tenants; Sentryx sandbox → production"),
                                ("Naming", "Z / ZAMI_ prefix in S/4; NNWW_AMIxx_ for iFlows"), ("Transport", "S/4 transport + Integration Suite package NNWW AMI (Cloud TMS)")], [1.8, 5.2])
    D.h("2. Objects")
    if x[1] == "I":
        fl, svc, api, q = IFLOW[d]
        D.table(["Object type", "Name", "Purpose"], [("iFlow", f, "Integration flow") for f in fl] + [("SAP enterprise service", svc, "S/4 side (SOAMANAGER logical port)"), ("Sentryx API", api, "Partner side via API Management"), ("Queues / stores", ", ".join(q), "Reliability")], [1.5, 3.2, 2.3], size=8)
    elif x[1] == "E":
        D.table(["Object type", "Name", "Purpose"], TD[d]["objects"], [1.6, 2.6, 2.8], size=8)
    else:
        D.table(["Object type", "Name", "Purpose"], TD_X[d], [1.6, 2.6, 2.8], size=8)
    D.h("3. Design")
    for i, l in enumerate(s["logic"], 1):
        D.bullet(l, f"{i}.")
    if x[1] == "I":
        fl, svc, api, q = IFLOW[d]
        D.h("Integration flow steps", 2)
        steps = ["Sender adapter (SOAP from S/4 via Cloud Connector / HTTPS webhook / timer)", "Validate payload and correlation id; idempotency check (Data Store)", "Content enricher: crosswalk lookup (value mapping / S/4 OData)",
                 "Message mapping SAP ↔ Sentryx JSON (Groovy for bulk splitting)", "Request-reply to Sentryx through API Management (OAuth)", "Map response to SAP confirmation service", "Exception subprocess: retry 3 × 10 min via JMS, then dead-letter + alert"]
        D.table(["#", "Step"], [(i + 1, t) for i, t in enumerate(steps)], [0.4, 6.6])
        D.h("Groovy sketch – idempotency", 2)
        p = D.body("def cid = message.getHeaders().get('SAP_CorrelationId')\n"
                   "def ds = new DataStoreService(...)          // store AMI_IDEMPOTENCY\n"
                   "if (ds.get(cid)) { message.setProperty('duplicate', true) }  // no second call to Sentryx\n"
                   "else { ds.put(cid, now(), 90 * 24 * 3600) }")
        for r in p.runs:
            r.font.name = "Consolas"; r.font.size = Pt(8)
        if services_of(d):
            D.h("SAP standard service operations", 2)
            D.table(["Service operation", "Web service definition", "Mapping BAdI (enhancement spot)", "FEH / PPO"], [(x[0], x[3], x[4], x[5]) for x in services_of(d)], [2.6, 1.3, 2.1, 1.0], size=7)
            D.body(f"Namespace {R.NS}; service groups and logical ports in SOAMANAGER (CDD-A06). Mapping BAdIs are only implemented where NNWW needs extra logic.")
        if d in ("AM-I02", "AM-I03", "AM-I04"):
            D.h("Field mapping – meter reading result (SAP message element paths)", 2)
            D.table(["SAP element", "Sentryx field", "Rule"], R.MR_RESULT_MAPPING, [2.8, 1.6, 2.6], size=7.5)
        D.h("Field mapping (key fields)", 2)
        D.table(["SAP field", "Sentryx field", "Rule"], [("UtilitiesDeviceID", "meterId", "Crosswalk: S/4 device ↔ Sentryx meter"), ("UtilitiesPointOfDeliveryPartyID / external id", "serviceLocationId", "POD external id"),
                 ("SmartMeterID / endpoint", "endpointId", "From device AMI attributes"), ("MessageHeader/UUID", "correlationId", "End-to-end id"), ("Timestamp (UTC)", "timestamp (ISO 8601)", "Local time Eastern for reads at midnight")], [2.4, 1.8, 2.8], size=8)
    elif x[1] == "E":
        D.h("Code sketch", 2)
        p = D.body(TD[d]["code"])
        for r in p.runs:
            r.font.name = "Consolas"; r.font.size = Pt(8)
        D.h("Mapping / rules", 2)
        D.table(["Input", "Output", "Rule"], TD[d]["mapping"], [2.0, 1.6, 3.4], size=8)
    if facts_of(d):
        D.h("SAP standard behaviour relied on", 2)
        D.table(["Topic", "SAP standard", "Source"], facts_of(d), [1.2, 4.3, 1.5], size=7.5)
    D.h("4. Error handling and logging")
    D.body(s["errors"] + ". All messages carry the correlation id; application log object ZAMI with sub-object per development.")
    D.h("5. Security")
    D.body(s["security"] + ".")
    D.h("6. Performance")
    D.body({"AM-I02": "133,500 items in 500-item batches with 8 parallel JMS consumers; target posting complete within 30 minutes.", "AM-I05": "Up to 400 commands per run; package size per Mueller quota; polling 60 s for 30 min."}.get(d,
           "Volumes per Solution Design §6; no full table scans; package processing for mass runs."))
    D.h("7. Unit tests")
    D.table(["Id", "Test", "Expected"], [(t[0].replace("TC", "UT"), t[1], t[3]) for t in test_cases(d)], [0.9, 3.3, 2.8], size=7.5)
    D.h("8. Deployment")
    D.bullet("Transport sequence after CDD-A01 / CDD-A02 configuration; iFlows deployed with externalised parameters per tenant")
    D.bullet("Post-deployment check: test message per interface / unit test run in QAS")
    path = os.path.join(TDDIR, f"TDD_{d}_{x[2].replace('/', '-').replace(' ', '_')}_v1.0.docx")
    D.save(path)
    return path


def index():
    D = new_doc("NNWW AMI Technical Design Index", "All 22 AMI developments with FS, TDD, backlog and test references")
    doc_control(D)
    D.h("1. Index")
    rows = []
    for d, x in M.DEVS.items():
        procs = [p for p in M.PROC if d in devs_of(p)]
        rows.append((d, M.TYPE_NAME[x[1]], x[2], x[5], x[7], ", ".join(procs) or "—", STORY[d]["id"] if d in STORY else "—", len(test_cases(d)), x[6]))
    D.table(["Id", "Type", "Title", "Cx", "BPD", "Processes", "Story", "Tests", "Legacy"], rows, [0.6, 0.8, 1.8, 0.5, 0.8, 0.9, 0.8, 0.4, 0.9], size=7)
    D.h("2. Dependencies")
    D.table(["Development", "Depends on"], [(d, M.SPEC[d]["deps"]) for d in M.DEVS], [1.2, 5.8], size=8)
    D.h("3. Open points")
    D.table(["Development", "Open point"], [(d, o) for d in M.DEVS for o in M.SPEC[d]["open"]], [1.2, 5.8], size=8)
    D.save(os.path.join(M.OUT, "NNWW_AMI_Technical_Design_Index_v1.0.docx"))
    xlsx(os.path.join(M.OUT, "NNWW_AMI_Development_Design_Register_v1.0.xlsx"),
         [("Register", ["Id", "Type", "Title", "Complexity", "BPD", "Processes", "Story", "Tests", "Legacy", "Technology", "FS", "TDD", "FS status", "TDD status"],
           [r + (M.DEVS[r[0]][4], f"FS_{r[0]}", f"TDD_{r[0]}", "Draft v1.0", "Draft v1.0") for r in rows])])
    xlsx(os.path.join(M.OUT, "NNWW_AMI_FS_Test_Cases_v1.0.xlsx"),
         [("Test cases", ["Id", "Development", "Scenario", "Data", "Expected", "Type", "Status", "Tester", "Date", "Defect"], [(t[0], d, t[1], t[2], t[3], t[4], "Not run", "", "", "") for d in M.DEVS for t in test_cases(d)])])


if __name__ == "__main__":
    n = 0
    for d in M.DEVS:
        fs(d); tdd(d); n += 2
    index()
    print(n, "FS/TDD documents +", "index, register, FS test cases")
