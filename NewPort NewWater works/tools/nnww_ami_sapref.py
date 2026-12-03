# -*- coding: utf-8 -*-
"""SAP standard AMI reference data for the NNWW AMI document set.

Taken only from SAP standard material in the AMI reference library (SAP service-operation documentation and the SAP
message WSDL / XML samples for the Utilities Measurement Processing business object, plus SAP help / guides).
Documents are cited by title; nothing client-specific is used.
"""
NS = "http://sap.com/xi/IS-U/Global2"
SRC_SO = "SAP service-operation documentation – Business Object Utilities Measurement Processing"
SRC_MSG = "SAP enterprise service message samples (WSDL / XML) – Utilities Measurement Processing"

# operation -> (direction, mode, web service definition, mapping BAdI (enhancement spot), FEH, purpose, NNWW development)
MR_SERVICES = [
    ("SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out", "S/4 → MDUS", "Async, bulk", "ISU_MRDOCSMCRTBLKCO", "ISU_SE_MRDOCSMCRTBLKRCO_ASYN (ISU_SPOT_SE_MRD)", "—",
     "Send AMI meter reading orders (bill-cycle, on-demand) to Sentryx", "AM-I03, AM-I04"),
    ("SmartMeterMeterReadingDocumentERPBulkCreateConfirmation_In", "MDUS → S/4", "Async, bulk", "ISU_MRDOCSMCRTBLKCO", "ISU_SE_MRDOCSMCRTBLKRCO_ASYN (ISU_SPOT_SE_MRD)", "—",
     "Sentryx confirms receipt of the orders", "AM-I03"),
    ("SmartMeterMeterReadingDocumentERPBulkCancellationRequest_Out", "S/4 → MDUS", "Async, bulk", "ISU_MRDOCSMCNCBLKCO", "ISU_SE_MRDOCSMCNCBLKRCO_ASYN (ISU_SPOT_SE_MRD)", "—",
     "Cancel MR orders (move, replacement, reversal)", "AM-I03"),
    ("SmartMeterMeterReadingDocumentERPBulkCancellationConfirmation_In", "MDUS → S/4", "Async, bulk", "ISU_MRDOCSMCNCBLKCO", "ISU_SE_MRDOCSMCNCBLKRCO_ASYN (ISU_SPOT_SE_MRD)", "—",
     "Sentryx confirms the cancellation", "AM-I03"),
    ("MeterReadingDocumentERPResultBulkCreateRequest_In", "MDUS → S/4", "Async, bulk", "ISU_MRDRESULTCRTBLKRQ", "ISU_SE_MRDRESULTCRTBLKRCI_ASYN (ISU_SPOT_SE_MRD)", "Yes (as of EHP5)",
     "Upload midnight reads and order results; calls BAPI_MTRREADDOC_UPLOAD", "AM-I02, AM-I03, AM-I04"),
    ("MeterReadingDocumentERPResultBulkCreateConfirmation_Out", "S/4 → MDUS", "Async, bulk", "ISU_MRDRESULTCRTBLKRQ", "ISU_SE_MRDRESULTCRTBLKRCI_ASYN (ISU_SPOT_SE_MRD)", "—",
     "Item-level result log back to Sentryx (BusinessDocumentProcessingResultCode, MaximumLogItemSeverityCode)", "AM-I02"),
    ("MeterReadingDocumentERPResultCreateRequest_In", "MDUS → S/4", "Async, single", "ISU_MRDRESULTCRTRQ", "ISU_SE_MRDRESULTCRTRCI_ASYN (ISU_SPOT_SE_MRD)", "Yes (as of EHP5)",
     "Single result, e.g. the asynchronous on-demand read result", "AM-I04"),
    ("MeterReadingDocumentERPResultBulkChangeRequest_In", "MDUS → S/4", "Async, bulk", "ISU_MRDRESULTCHGBLKRQ", "ISU_SE_MRDRESULTCHGBLKRCI_ASYN (ISU_SPOT_SE_MRD)", "Yes",
     "Sentryx corrects a result already sent", "AM-I03"),
    ("SmartMeterMeterReadingDocumentERPResultBulkCreateRequest_Out", "S/4 → MDUS", "Async, bulk", "[confirm in SOAMANAGER]", "ISU_SE_MRDRESSMCRTBLKRCO_ASYN (ISU_SPOT_SE_MRD)", "Yes",
     "Send S/4-entered or corrected results to Sentryx – only when BAdI ISU_AMI_SEND_MR is implemented", "AM-I03, AM-E06"),
    ("SmartMeterMeterReadingDocumentERPResultBulkChangeRequest_Out", "S/4 → MDUS", "Async, bulk", "ISU_MRDRESSMCHGBLKCO", "ISU_SE_MRDRESSMCHGBLKRCO_ASYN (ISU_SPOT_SE_MRD)", "Yes",
     "Send changed results to Sentryx – only when BAdI ISU_AMI_SEND_MR is implemented", "AM-E06"),
    ("MeterReadingDocumentERPResultBulkNotification_Out", "S/4 → MDUS", "Async, bulk", "—", "ISU_SE_MRDRESULTBLKNO_ASYN (ISU_SPOT_SE_MRD)", "—",
     "Optional: notify results / consumption via data exchange task EXPMRCONS and mass activity EDATEXEXECUTEMA – not used by NNWW (reads mastered in Sentryx)", "—"),
]
MR_FACTS = [
    ("Result upload", "Inbound result services call BAPI_MTRREADDOC_UPLOAD – the same logic as the standard MR upload, so standard plausibility and validation apply", SRC_SO),
    ("Namespace", f"All Utilities Measurement Processing services use namespace {NS}; category SAP A2A; point-to-point enabled for the inbound result services", SRC_SO),
    ("FEH", "Result create / change inbound services support Forward Error Handling; error categories follow the LogItemCategoryCode code list", SRC_SO),
    ("Sending results to MDUS", "The outbound result create / change services are not triggered automatically – BAdI ISU_AMI_SEND_MR (enhancement spot ISU_AMI_SEND_MR) must be implemented", SRC_SO),
    ("Mapping enhancements", "Each service has a mapping BAdI in enhancement spot ISU_SPOT_SE_MRD for customer-specific inbound / outbound mapping; several implementations allowed, ordered by layer", SRC_SO),
    ("Message keys", "Key elements: MeterReadingDocument/ID, MeterReadingReasonCode, ScheduledMeterReadingDate, UtilitiesAdvancedMeteringDataSourceTypeCode, UtilitiesMeasurementTaskID, UtilitiesDeviceID, SmartMeter/UtilitiesAdvancedMeteringSystemID, UtilitiesPointOfDeliveryPartyID, Result/ActualMeterReadingDate / Time, MeterReadingTypeCode, MeterReadingResultValue", SRC_MSG),
    ("Confirmation log", "Confirmations carry Log/BusinessDocumentProcessingResultCode, MaximumLogItemSeverityCode and Item (TypeID, CategoryCode, SeverityCode, Note) per document", SRC_MSG),
]
# field mapping for the MR result upload (Sentryx JSON -> SAP XML) used in AM-I02 / AM-I03 TDDs
MR_RESULT_MAPPING = [
    ("MeterReadingDocument/ID", "(blank for midnight reads) / SAP order id echoed for order results", "Order results must return the SAP MR document id"),
    ("MeterReadingDocument/MeterReadingReasonCode", "reason", "Periodic / on-demand / move reason as sent in the order"),
    ("MeterReadingDocument/ScheduledMeterReadingDate", "scheduledDate", "Due date of the order"),
    ("UtiltiesMeasurementTask/UtilitiesMeasurementTaskID", "registerId → crosswalk", "S/4 measurement task (register) id from the crosswalk"),
    ("UtiltiesMeasurementTask/UtiltiesDevice/UtilitiesDeviceID", "meterSerial → crosswalk", "S/4 device id (note SAP spelling 'Utilties')"),
    ("UtiltiesDevice/SmartMeter/UtilitiesAdvancedMeteringSystemID", "constant", "SENTRYX"),
    ("UtilitiesPointOfDelivery/UtilitiesPointOfDeliveryPartyID", "serviceLocationId", "POD external id"),
    ("Result/ActualMeterReadingDate / ActualMeterReadingTime", "readTimestamp (local)", "Midnight read: date of the day, 00:00 Eastern"),
    ("Result/MeterReadingTypeCode", "constant", "AMI automatic read type (configured value)"),
    ("Result/MeterReadingResultValue", "registerValue", "Register value with the configured decimal places"),
    ("MessageHeader/UUID", "correlationId", "End-to-end id; also idempotency key"),
]
SAP_REFS = [  # title, what it is used for
    ("SAP: Service operations – Create / Change Meter Reading Document Result (Utilities Measurement Processing)", "Result upload services, web service definitions, mapping BAdIs, FEH"),
    ("SAP: Service operations – Request and Confirmation for Smart Meter Meter Reading Document Creation / Cancellation / Result Creation / Result Change", "Order sending, cancellation, results to MDUS, ISU_AMI_SEND_MR"),
    ("SAP: Service operation – Notify Meter Reading Document Result as Bulk", "Optional result notification via EXPMRCONS / EDATEXEXECUTEMA (not used)"),
    ("SAP: Utilities Measurement Processing message WSDL / XML samples", "Field names and cardinality for TDD mappings"),
    ("SAP: Advanced Metering Infrastructure – technical documentation of AMI use cases supported by SAP S/4HANA", "Use cases 1–8"),
    ("SAP Help: SAP S/4HANA 2023 – Advanced Metering Infrastructure (reference edition; target S/4HANA 2025)", "AMI configuration and processes"),
    ("SAP: SAP Utilities Enterprise Services – AMI Services / Device Management AMI Services", "Device, registration, connection status and event services"),
    ("SAP: MDUS integration – implementation guide and functional overview", "MDUS integration scenarios"),
    ("SAP: How to enhance Utilities enterprise services", "Extending messages and mapping BAdIs"),
    ("SAP: AMI performance recommendations", "Package sizes and parallel processing"),
]

# ------------------------------------------------------------------ remote disconnection / reconnection (SAP standard)
SRC_ES = "SAP Utilities Enterprise Services (ERP 6.0 EhP8) – AMI Services"
SRC_S4 = "SAP Help: SAP S/4HANA 2023 – Advanced Metering Infrastructure"
SRC_KT = "SAP knowledge-transfer: AMI disconnection and reconnection (ERP 6.0 EhP5)"
DISC_SERVICES = [
    ("SmartMeterUtilitiesConnectionStatusChangeRequestERPBulkCreateRequest_Out", "S/4 → MDUS", "Async, bulk", "—", "ISU_SE_CNSTSRQSMCRTBLKRCO_ASYN (ISU_SPOT_SE_CONNSTSREQ)", "—",
     "Remote disconnect / reconnect command: request id, reason code, planned date-time, device, AMS", "AM-I05"),
    ("SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out", "S/4 → MDUS", "Async, single", "—", "ISU_SE_CONNSTSREQSMCRTRCO_ASYN (ISU_SPOT_SE_CONNSTSREQ)", "—",
     "Single command – immediate trigger from the disconnection document", "AM-I05"),
    ("SmartMeterUtilitiesConnectionStatusChangeRequestERPBulkCreateConfirmation_In", "MDUS → S/4", "Async, bulk", "ISU_CONNSTSREQSMCRTBLKCO", "—", "Yes",
     "Executed or failed per order", "AM-I05"),
    ("SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateConfirmation_In", "MDUS → S/4", "Async, single", "ISU_CONNSTSREQSMCRTCO", "—", "Yes",
     "Executed or failed – results cannot be entered manually for AMI devices", "AM-I05"),
    ("SmartMeterUtilitiesConnectionStatusChangeRequestERPCancellationRequest_Out", "S/4 → MDUS", "Async", "—", "ISU_SE_CONNSTSREQSMCNCRCO_ASYN (ISU_SPOT_SE_CONNSTSREQ)", "—",
     "Cancel a command not yet executed (reverse in EC86 or EAMIDISCSEND01); open work item closed automatically", "AM-I05"),
    ("SmartMeterUtilitiesConnectionStatusChangeRequestERPCancellationConfirmation_In", "MDUS → S/4", "Async", "ISU_CONNSTSREQSMCNCCO", "—", "Yes",
     "Cancellation executed or failed", "AM-I05"),
    ("SmartMeterUtilitiesConnectionStatusChangeRequestERPBulkNotification_Out", "S/4 → MDUS", "Async, bulk", "—", "ISU_SE_CNSTSRQSMBLKNOO_ASYN", "—",
     "Manual (field) disconnect / reconnect notified to Sentryx; category 1 disconnection, 2 reconnection (switch ISU_AMI_4_DIS)", "AM-I05, AM-W01"),
    ("UtilitiesDeviceERPSmartMeterOperationalStateByIDQuery_Out / …ByIDResponse_In", "S/4 ↔ MDUS", "Async query / response", "ISU_DEVSMOPLSTATEIDRP", "ISU_SE_DEVSMOPLSTATEIDQRO_ASYN", "—",
     "Operational state query (Unknown / Inactive / Active); authorization E_AMI_OPST; clean-up REAMI_DELETE_OPERATIONAL_STATE", "AM-I04"),
]
DISC_FACTS = [
    ("Business object", "UtilitiesConnectionStatusChangeRequest (process component Utilities Connection Processing); needs business function set ISU_UTIL_1", SRC_ES),
    ("Order status flow", "To be requested (after the notification work item is closed) → 26 Remote Disconnection Requested → 27 Remote Disconnection Executed; failed / cancellation statuses exist – confirm numeric values in the target release", SRC_KT),
    ("Device status", "After execution the device disconnection status and AMI device status show disconnected", SRC_KT),
    ("Remote flag", "Flag 'Remote Disconnection/Reconnection' per object; one advanced meter per order; no service order and no PM order for remote execution; cancel possible until MDUS confirms", SRC_S4),
    ("Manual handling", "Without the remote flag, Enter Disconnection / Reconnection in EC85 / EC86 sends the manual notification (switch ISU_AMI_4_DIS, enhancement spot ISU_AMI_MANUAL_DISCONNECT); BAdI ISU_AMI_MANUAL_DISC_AMISTAT sets the AMI device status; resend with REAMI_MANUAL_DISC_SEND (log object IUAMI_SYNC)", SRC_S4),
    ("Workflow", "Remote AMI disconnection / reconnection activities cannot be integrated in SAP Business Workflow – approvals are designed around the document (work item / check before sending)", SRC_S4),
    ("Work items", "'Notification required' creates a notification work item; the order stays locked while it is in process; managed in FPWLMN; statuses New, In processing, For resubmission, Closed with / without notification, Closed without agreement, Closed by reversal", SRC_KT),
    ("Mass activities", "EAMIDISCSEND01 sends disconnections, reconnections and reversals (simulation run available); EAMIDISCMON01 monitors orders; EAMIDISCRESCH01 (REAMIDISCRESCHEDULE) reschedules", SRC_KT),
    ("Dunning", "A dunning activity can create the disconnection document and orders immediately, one order per advanced meter; a reconnection order can be generated from an incoming payment", SRC_S4),
    ("Processing variants", "Define Processing Variants for Disconnection Documents (e.g. DUNN, CUST): notification, start / due offsets, advanced-meter presettings, rescheduling offset, optional MR request after execution", SRC_S4),
    ("Capabilities", "Define Advanced Meter Capabilities / Activation Groups for AMI Capabilities – remote disconnection can be deactivated per contract; default activation group via BAdI ISU_AMI_DM", SRC_S4),
    ("BAdI ISU_AMI_DISCONNECT", "Disconnect / reconnect for AMI – with business function ISU_AMI_2 active the services are called automatically", SRC_S4),
    ("FEH categories", "Confirmations use FEH categories PRE.AUE (authorization), PRE.TEE.LRE (lock), PRE.IDE (identification), PRE (processing) → Post Processing Office", SRC_ES),
    ("Monitoring", "Display AMI Monitoring from the document or order; EAMIMON01 monitors AMI communication (authorization object E_AMI_MON)", SRC_S4),
    ("Timeouts", "SAP documents no standard timeout / automatic retry for unanswered commands – NNWW design: monitor orders still 'Requested' after 30 min, status query, BPEM case (AM-I05, AM-W01)", SRC_S4),
    ("Reason codes (service)", "UtilitiesServiceDisconnectionReasonCode 00 other, 01 dunning, 02 unoccupied, 03 customer request, 04 technical, 05 activation reason obsolete", SRC_ES),
]
SAP_REFS += [
    ("SAP Utilities Enterprise Services – Utilities Connection Status Change Request (in / out, notification)", "Remote disconnect / reconnect services, BAdIs, FEH"),
    ("SAP knowledge-transfer: AMI disconnection and reconnection", "Order statuses, work items, EAMIDISC* transactions, processing variants"),
]

# ------------------------------------------------------------------ device, SMDS, registration, events (SAP standard)
SRC_DM = "SAP Utilities Enterprise Services (ERP 6.0 EhP8) – Device Management AMI Services"
SRC_CDM = "SAP course: Configuring Device Management in SAP S/4HANA Utilities (AMI unit)"
DEVICE_SERVICES = [
    ("UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out", "S/4 → MDUS", "Async, bulk", "—", "ISU_SE_DEVICESMREPLBLKRCO_ASYN (ISU_SPOT_SE_DEVICE)", "—",
     "SMDS / sync: device, allocations, registers, location and PoD with complete-transmission indicators", "AM-I01, AM-E01"),
    ("UtilitiesDeviceERPSmartMeterReplicationBulkConfirmation_In", "MDUS → S/4", "Async, bulk", "ISU_DEVICESMREPLBLKCO", "ISU_SE_DEVICESMREPLBLKRCO_ASYN", "Yes – PPO process UDEV002",
     "Sentryx confirms per device", "AM-I01, AM-E02"),
    ("UtilitiesDeviceERPSmartMeterRegisteredNotification_In", "MDUS → S/4", "Async, single", "ISU_DEVICESMREGEDNO", "ISU_SE_DEVICESMREGEDNOI_ASYNC", "Yes – PPO process UDEV004",
     "Device registered at the AMS (needs UtilitiesDeviceID and UtilitiesAdvancedMeteringSystemID)", "AM-I01, AM-E03"),
    ("UtilitiesDeviceERPSmartMeterRegisteredBulkNotification_In", "MDUS → S/4", "Async, bulk", "[confirm in SOAMANAGER]", "ISU_SE_DEVICESMRGDBLKNOI_ASYNC", "Yes – PPO process UDEV008",
     "Bulk registration (initial load)", "AM-I01, AM-E02"),
    ("UtilitiesDeviceERPSmartMeterCancellationBulkRequest_Out / …Confirmation_In", "S/4 ↔ MDUS", "Async, bulk", "ISU_DEVICESMCNCBLKCO", "ISU_SE_DEVICESMCNCBLKRCO_ASYN", "Yes – PPO process UDEV003",
     "Retire / cancel devices at the MDUS (authorization EAMI_CO_IN)", "AM-I01"),
    ("UtilitiesDeviceERPSmartMeterLocationBulkNotification_Out", "S/4 → MDUS", "Async, bulk", "—", "ISU_SE_DEVICESMLOCBLKNOO_ASYN", "—",
     "Address / connection object on install, removal, replacement, reversal (covered by SMDS)", "AM-I01"),
    ("SmartMeterUtilitiesMeasurementTaskERPPointOfDeliveryBulkAssignedNotification_Out", "S/4 → MDUS", "Async, bulk", "—", "ISU_SE_MTSMPODBLKNOO_ASYN (ISU_SPOT_SE_MEASTASK)", "—",
     "Old and new external PoD ids (covered by SMDS)", "AM-I01"),
    ("UtilitiesDeviceERPSmartMeterOperationalStateByIDQuery_Out / …Response_In", "S/4 ↔ MDUS", "Async", "ISU_DEVSMOPLSTATEIDRP", "ISU_SE_DEVSMOPLSTATEIDQRO_ASYN", "Yes – PPO process UDEV001",
     "Operational state (ping)", "AM-I04"),
    ("UtilitiesSmartMeterEventERPBulkCreateRequest_In / …Confirmation_Out", "MDUS → S/4", "Async, bulk", "ISU_SMEVENTCRTBLKRQ", "ISU_SE_SMEVENTCRTBLKRCI_ASYN (ISU_SPOT_SE_SMEVENT)", "Yes (PRE.AUE, PRE)",
     "AMI events (authorization E_AMI_EM); stored as New, FEH or Rejected", "AM-I06, AM-I07, AM-E08"),
]
DEVICE_FACTS = [
    ("MDE orchestration", "Saving a device hands over to class CL_ISU_AMI_DEVICE_MDE_MANAGER, which calls the services defined in BAdI ISU_AMI_DEVICE_MDE; every call is logged; triggers: create, install, remove, replace, reverse, modify, PoD change, logical register change, AMS update", SRC_S4),
    ("SMDS", "Transaction EAMISMDS / report REAMI_SIMPLEMDSYNC sends new or changed master data via the synchronization service; delta via trigger table TEAMI_SMDSTRIGG; business function ISU_AMI_5 with switch ISU_AMI_5_SMDS; authorization E_AMI_SMDS; can run every few minutes", SRC_S4),
    ("SMDS customizing", "SAP Utilities → Advanced Metering Infrastructure → Basic Settings → Define Simplified Master Data Synchronization", SRC_S4),
    ("Initial sync", "Mass activity EAMISYNC (AMI Device Synchronization) calls the replication bulk service; profiles via EAMIPROFSYNC", SRC_S4),
    ("Device category AMI data", "AMI Data tab: Advanced Meter indicator, AMS determination group, AMCG (capability group) determination group, message attribute determination group", SRC_S4),
    ("Existing devices", "Report REAMI_FILL_AMS_AMCG_IN_DEVICE fills AMS, capability group and initial AMI status for devices converted to advanced meters", SRC_S4),
    ("Device AMI attributes", "AMI device status (EAMI_DEVICE_STAT-STAT), active flag, AMS (routing key sent in every service), capability group, activation group AMICAG (SAP-internal, not sent), message attribute", SRC_CDM),
    ("Capabilities", "Standard capabilities: remote disconnection, remote reconnection, remote meter reading, on-demand meter reading, request operational state, receive messages, manual MR using AMS; customer capabilities allowed but not evaluated by SAP processes", SRC_S4),
    ("Activation groups", "Define Activation Groups for AMI Capabilities; transaction EAMICAG (REAMI_FILL_AMICAG_IN_DEV, business function ISU_AMI_4B); default via BAdI ISU_AMI_DM; changing AMICAG sends no service", SRC_S4),
    ("FEH activation", "BAdI ISU_SE_FEH_EXCEPTION method CHECK_FEH_USAGE: set FEH per business object DEVICE and operation code; PPO component CA-SOA-ESM-ERP-MD; outbound services do not use FEH", SRC_DM),
    ("Business functions", "ISU_AMI_1 remote MR; ISU_AMI_2 monitoring, operational state, messaging, automatic disconnect / reconnect; ISU_AMI_3 profile upload; ISU_AMI_4A send MR results; ISU_AMI_4B activation groups; switch ISU_AMI_4_DIS manual disconnect notification; ISU_AMI_5 SMDS", SRC_S4),
    ("MR BAdIs", "ISU_AMI_ATTR_MR overrides AMI restrictions on MR orders / results in dialog; ISU_AMI_SEND_MR decides which plausible results (install / removal / replacement reasons) go to the MDUS", SRC_S4),
    ("Monitoring", "EAMIMON01 Monitoring of AMI Communication (ISU_AMI_2, authorization E_AMI_MON); archiving objects ISU_AMILOG, ISU_AMIMSG; SAP Note 1754249 (FAQ AMI integration with MDUS)", SRC_S4),
    ("MR data", "Table EABL holds AMS, transfer status, date and time for AMI MR documents", SRC_CDM),
]
EVENT_FACTS = [
    ("Event processing", "Each event type maps to a BRFplus function (delivered application ISU_AMI_EM_EXPR); expressions: create notification, service order, BPEM case, CU order, contact, no action; workflow start / event", SRC_S4),
    ("Event statuses", "On receipt: New, FEH or Rejected (event type set to reject or unknown equipment); after processing: Interrupted, Error, Cancelled", SRC_S4),
    ("Transactions", "EAMIEVTMON01 event monitor; EAMIEVTPROC02 process new events (schedulable); EAMIEVTPROC01 mass activity for new / interrupted / error events; job REAMIEM_EVENT_BATCH_PROC", SRC_S4),
    ("Custom result structures", "BAdI ISU_AMI_EM_CORE (spot ISU_AMI_EM), method PARSE_LEAN_TRACE – only needed for custom BRFplus result structures", SRC_S4),
    ("Customizing", "SAP Utilities → Advanced Metering Infrastructure → Event Management → Define Settings for Event Management (event types, BRFplus function, document types)", SRC_S4),
]
SAP_REFS += [("SAP Utilities Enterprise Services – Device Management AMI Services", "Device, registration, replication, location, PoD, operational state services"),
             ("SAP course: Configuring Device Management in SAP S/4HANA Utilities – AMI unit", "Device category AMI data, device AMI attributes, SAP Note 1754249")]

# ------------------------------------------------------------------ MR flow, monitoring, analytics, simplification (SAP standard)
SRC_UC = "SAP: AMI use cases supported by SAP S/4HANA"
SRC_ENH = "SAP: How to enhance Utilities enterprise services"
SRC_FIORI = "SAP: Fiori apps for Utilities; CDS views for Utilities (parts 1–3)"
SRC_SIMPL = "SAP: Simplification list for SAP S/4HANA 2023 (Utilities)"
SRC_PERF = "SAP: AMI performance test report"
MR_FLOW_FACTS = [
    ("Order sending", "A new MR order for an AMI device triggers SmartMeterMeterReadingDocumentERPCreateRequest_Out; mass order creation triggers the bulk request; payload: document id, reason, scheduled date, measurement task, device, AMS, PoD; needs ISU_AMI_1", SRC_ES),
    ("Bulk flow (use case 3a)", "Bulk request for a group of meters; MDUS confirms as bulk with exceptions (e.g. unknown PoD); results via Create Meter Reading Document Result as Bulk; SAP confirms as bulk; cancellations via the cancellation services", SRC_UC),
    ("Document identification", "Inbound results identify the MR document by exactly one key – document id, measurement task, device or PoD – each with an identification system code", SRC_ES),
    ("Manual reads to MDUS (use case 3b)", "Install / replace / remove reads go to the MDUS only with BAdIs ISU_AMI_ATTR_MR and ISU_AMI_SEND_MR; later changes and cancellations must also be sent", SRC_UC),
    ("On-demand read (use case 4)", "Single-meter version of use case 3 (move-out, switch): request → MDUS confirms or rejects → reads ASAP or on a date → result create → SAP confirms; all operations are asynchronous in SAP – no synchronous meter read service", SRC_UC),
    ("MR monitoring", "EL32 automatic MR monitoring with follow-up actions; EL43 device overview with 'On-demand meter reading' and 'AMI monitor' buttons (ISU_AMI_1 / ISU_AMI_2)", SRC_S4),
    ("Performance", "Scale with parallel jobs up to the core count (hyper-threading adds 22–37 %); package intervals as a multiple of the job count; run own performance tests before go-live (2011 test on ECC – directional for HANA)", SRC_PERF),
    ("FEH for MR results", "ISU_SE_FEH_EXCEPTION with business object MRDOC and operations MRDRESULTCRTRQ / MRDRESULTCRTBLKRQ; PPO component CA-SOA-ESM-ERP-SCE, process MRDOC002; categories PRE, PRE.AUE, PRE.TEE.LPE, PRE.TEE.LRE", SRC_ES),
    ("Message monitoring", "SXMB_MONI / SRT_MONI in S/4 for the web service messages; AMI log tables TEAMI_LOG_DATA (one row per object per exchange, outbound and inbound message ids, service, status, AMS) and TEAMI_LOG_MSG (application messages per log id)", SRC_SIMPL),
    ("Enhancing services", "SAP recommends the Enhance method: enhancement SWCV, enhancement data type in own namespace, SPROXY append (optional WSDL fields), then the mapping BAdI of the service", SRC_ENH),
    ("Fiori apps", "F2185 Resolve Implausible Meter Readings (optional ML release confidence), F2786 Periodic Meter Reading Overview, F7255 / F7256 BPEM case overview and management; roles SAP_BR_METERDATA_SPEC_ISU, SAP_BR_BILLING_SPECIALIST_ISU; no AMI- or disconnection-specific app", SRC_FIORI),
    ("CDS views", "I_MeterReadingDocumentCube / C_MeterReadingDocumentQuery (MR requests sent to MDUS), I_MissingMtrRdngOrderCube, I_UtilsInstalledDevice (advanced meters by AMS / capability group), I_UtilsAdvncdMeteringSystem, I_MeterReadingTransferSts, I_MeterReadingValdtnInfo, I_BPEMCaseCube / C_BPEMCaseQuery; no disconnection CDS view", SRC_FIORI),
    ("Simplification", "Older UtilitiesConnectionStatusChangeRequest* services removed as of 1511 – use the SmartMeterUtilitiesConnectionStatusChangeRequestERP* services; Backlog Reduction Engine replaced by BPEM; EDM1 → EDM1N; EA22_TOOL deprecated", SRC_SIMPL),
]
SAP_REFS += [("SAP: Simplification list for SAP S/4HANA 2023 – Utilities (check against the 2025 list for the S/4HANA 2025 target)", "Removed services, BPEM, EDM1N"), ("SAP: Fiori apps / CDS views for Utilities", "F2185, F2786, F7255/F7256; MR, device and BPEM views")]
