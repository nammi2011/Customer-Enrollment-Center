# -*- coding: utf-8 -*-
"""NNWW AMI – v1.1 alignment with the SAP standard AMI reference library (service documentation, message
definitions, SAP Help S/4HANA 2023 AMI, device management AMI services, SAP course material) and with design
patterns from earlier remote-disconnection projects (used as reference only, nothing client-specific).

Applied by nnww_ami_master at import time: overrides processes, flows, developments, specifications,
configuration (CDDs), SAP references and decisions where the SAP standard differs from the v1.0 assumptions.
"""
import nnww_ami_sapref as R


def apply(M):
    import nnww_ami_rcd_model as RCD
    _apply_base(M)
    RCD.apply_rcd(M, CONFIG)
    import nnww_ami_basic_config as BC
    BC.apply_basic(M, CONFIG, R)


def _apply_base(M):
    P, F, D, S, O, ST = M.PROC, M.FLOWS, M.DEVS, M.SPEC, M.SAP_OBJ, M.STORIES
    # ---------------------------------------------------------------- processes and flows
    P["A1.1"] = ("A1.1", "AMI device master data and capability defaults", "CFG",
                 "Device creation (EG01 / IQ01 / mass upload) with an AMI device category: Advanced Meter indicator, AMS and capability-group determination groups set AMS SENTRYX and "
                 "capability group W10 (WATER_RDM) / W20 (WATER_RD) / W30 (WATER_CELL) (standard configuration); activation group W1N → W1S after commissioning via BAdI ISU_AMI_DM / EAMICAG", "AM-E03", "#88, #320, #321")
    F["A1.1"] = [("A", "Create device with AMI device category"), ("S", "Determination groups set AMS SENTRYX + capability group"), ("S", "ISU_AMI_DM sets activation group; AMI status written"),
                 ("S", "SMDS trigger (TEAMI_SMDSTRIGG) written")]
    O["A1.1"] = "Device (EG01 / IQ01), device category AMI Data tab (AMS / capability-group determination groups), BAdI ISU_AMI_DM (activation group)"
    P["A1.5"] = ("A1.5", "Simplified master data synchronization (SMDS)", "STD",
                 "Business function ISU_AMI_5 (switch ISU_AMI_5_SMDS); EAMISMDS / REAMI_SIMPLEMDSYNC every 15 min from trigger table TEAMI_SMDSTRIGG; EAMISYNC for the initial load; "
                 "UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out with FEH on the confirmation (PPO process UDEV002) and activity stamp (AM-E01)", "AM-I01, AM-E01, AM-E02", "#3, #9, #79")
    F["A1.5"] = [("S", "Device / installation change → TEAMI_SMDSTRIGG"), ("S", "EAMISMDS (REAMI_SIMPLEMDSYNC) every 15 min; activity stamp AM-E01"), ("I", "Replication bulk → Installation API upsert"),
                 ("P", "Sentryx records updated"), ("S", "Replication confirmation; FEH / PPO UDEV002 on error")]
    O["A1.5"] = "EAMISMDS / REAMI_SIMPLEMDSYNC, EAMISYNC, TEAMI_SMDSTRIGG, ReplicationBulkRequest_Out / Confirmation_In"
    P["A1.4"] = ("A1.4", "Endpoint registration on the network", "STD",
                 "UtilitiesDeviceERPSmartMeterRegisteredNotification_In (bulk variant for the initial load) sets the device AMI active; FEH / PPO processes UDEV004 / UDEV008; opening read validated",
                 "AM-I01, AM-E03", "#9")
    P["A2.4"] = ("A2.4", "On-demand read", "STD",
                 "MR order with reason on-demand sent asynchronously (SmartMeterMeterReadingDocumentERPCreateRequest_Out); Integration Suite calls Sentryx in near real time and posts the result "
                 "(MeterReadingDocumentERPResultCreateRequest_In) – target ≤ 60 s; ISU_AMI_ATTR_MR for authorisation and throttling; EL43 on-demand button", "AM-I04, AM-E04", "#85")
    F["A2.4"] = [("A", "CSR / clerk requests on-demand read (EL43 / SCv2)"), ("S", "ISU_AMI_ATTR_MR checks role and quota"), ("S", "Async MR order request to Sentryx"),
                 ("I", "Near-real-time call to Sentryx on-demand read"), ("P", "Reads meter over LoRaWAN"), ("S", "Result create _In posted (target ≤ 60 s)")]
    P["A3.7"] = ("A3.7", "Dual approval, command hold and emergency stop", "EXT",
                 "Approval record checked before EAMIDISCSEND01 sends the order (SAP Business Workflow cannot be used on remote AMI activities); device-level command hold (tamper, mismatch, "
                 "open field order); Integration Suite emergency-stop flag", "AM-W01", "#86, #104")
    F["A3.7"] = [("S", "Order above threshold → approval record created"), ("A", "Approver approves / rejects in Fiori app"), ("S", "Send run checks approval and command hold"),
                 ("I", "Emergency-stop flag blocks all commands")]
    O["A3.7"] = "Approval record + check before EAMIDISCSEND01; command hold; no SAP Business Workflow on remote activities"
    P["A4.3"] = ("A4.3", "Meter and network events", "STD",
                 "UtilitiesSmartMeterEventERPBulkCreateRequest_In (ISU_SMEVENTCRTBLKRQ); AMI Event Management: event type → BRFplus function (based on ISU_AMI_EM_EXPR) creating BPEM case, "
                 "notification, service order or contact; EAMIEVTMON01 monitor, EAMIEVTPROC02 processing", "AM-I07, AM-E08", "#4, #89")
    F["A4.3"] = [("P", "Tamper / comm loss / reverse flow"), ("I", "Normalise to SAP event types"), ("S", "Event bulk create _In (New / FEH / Rejected)"),
                 ("S", "BRFplus per event type: case, on-demand read, hold, service order"), ("A", "EAMIEVTMON01 for errors")]
    O["A4.3"] = "Event bulk create _In; Event Management customizing; BRFplus (ISU_AMI_EM_EXPR); EAMIEVTMON01 / EAMIEVTPROC02"
    P["A5.1"] = ("A5.1", "AMI message and command monitoring", "STD",
                 "EAMIMON01 (AMI communication, TEAMI_LOG_DATA / _MSG), EAMIDISCMON01, EAMIEVTMON01, FEH / PPO (UDEV001–008, MRDOC002), SRT_MONI, Cloud Integration monitoring and alert e-mails",
                 "AM-E02", "#87, #97")
    O["A5.1"] = "EAMIMON01, EAMIDISCMON01, EAMIEVTMON01, PPO, SRT_MONI"
    P["A5.6"] = ("A5.6", "Status query and operational ping", "STD",
                 "Operational state query UtilitiesDeviceERPSmartMeterOperationalStateByIDQuery_Out / Response_In (Unknown / Inactive / Active; authorization E_AMI_OPST) for diagnostics",
                 "AM-I04", "#81")
    O["A5.6"] = "Operational state by ID query / response; REAMI_DELETE_OPERATIONAL_STATE"
    P["A3.1"] = ("A3.1", "Non-payment remote disconnection", "STD",
                 "Dunning activity for advanced meters creates the disconnection document (processing variant DUNN), one order per advanced meter with the remote flag and the notification work item; "
                 "EAMIDISCSEND01 sends released orders (SmartMeterUtilitiesConnectionStatusChangeRequestERPBulkCreateRequest_Out) – status 26 requested, 27 executed", "AM-I05, AM-E07, AM-W01",
                 "#7, #12, #84, #86, #96, #101")
    ST["A2.4"] = ("CSR", "a current meter read on demand", "I can answer the customer in the same call",
                  [("an AMI-active device", "I request an on-demand read", "the result is posted and shown within about 60 seconds, or the open order tells me it will follow")])
    # ---------------------------------------------------------------- developments
    D["AM-E03"] = ("AM-E03", "E", "AMI activation group default and master data exchange",
                   "Default activation group (AMICAG) on create / install / replace via ISU_AMI_DM and NNWW rules in ISU_AMI_DEVICE_MDE (service selection, registered notification handling); "
                   "AMS and capability group come from standard device-category determination groups (EN-03, EN-04)", "BAdI ISU_AMI_DM, ISU_AMI_DEVICE_MDE", "Low", "#88", "AMI-BPD-01")
    D["AM-E08"] = ("AM-E08", "E", "AMI event processing rules and BPEM mapping",
                   "Event types and BRFplus functions (copy of ISU_AMI_EM_EXPR) mapping Sentryx event categories to BPEM cases, holds, on-demand reads and service orders; ISU_AMI_EM_CORE only for a "
                   "custom result structure (EN-09)", "Event Management customizing + BRFplus; BAdI ISU_AMI_EM_CORE (optional)", "Medium", "#4, #89", "AMI-BPD-04")
    D["AM-I04"] = ("AM-I04", "I", "On-demand read and operational state query",
                   "Asynchronous on-demand MR order with near-real-time result (target ≤ 60 s) and operational state query (AMI-07, AMI-14)", "Cloud Integration + API Management", "Medium", "#81, #85", "AMI-BPD-02")
    D["AM-W01"] = ("AM-W01", "W", "Command approval, command hold and field fallback",
                   "Approval record for orders above threshold checked before EAMIDISCSEND01 sends (SAP Business Workflow is not available for remote AMI activities); command hold check; automatic "
                   "Clevest service order on final failure (EN-10)", "RAP approval object + Fiori app, BAdI checks on send, service order creation", "Medium", "#86, #89, #104, #343", "AMI-BPD-03")
    D["AM-C01"] = ("AM-C01", "C", "AMI device attributes and identifier crosswalk migration",
                   "Set device-category AMI data, run REAMI_FILL_AMS_AMCG_IN_DEVICE and EAMICAG for converted devices, load endpoint ids and PoD external ids, freeze and reconcile the crosswalk, "
                   "initial synchronisation with EAMISYNC", "Standard fill reports + migration + EAMISYNC + reconciliation", "Medium", "#79, #88", "AMI-BPD-01")
    S["AM-E03"] = dict(trigger="Device create, install, replace; registered notification", inputs="Device category, material, installation",
                       logic=["AMS SENTRYX and capability group from the device-category determination groups (configuration, no code)",
                              "ISU_AMI_DM: default activation group per category / premise type", "ISU_AMI_DEVICE_MDE: NNWW rules on which services are called on each trigger (SMDS replaces most)",
                              "Registered notification: set AMI active and trigger opening-read validation"],
                       outputs="AMI-ready device attributes", errors="Missing determination group → error at save", security="Device management roles",
                       deps="CDD-A01 device-category AMI data", open=["Activation-group scheme per category"])
    S["AM-E08"] = dict(trigger="Inbound AMI event bulk (status New)", inputs="Event type, device, attributes, severity",
                       logic=["Event types per Sentryx category in Event Management customizing", "BRFplus function per event type (copy of ISU_AMI_EM_EXPR): BPEM case, notification, service order, contact, no action",
                              "Command hold for tamper / valve mismatch via custom expression", "EAMIEVTPROC02 every 15 min; REAMIEM_EVENT_BATCH_PROC for interrupted / error events"],
                       outputs="Processed events, BPEM cases, holds", errors="Unknown equipment / type set to reject → Rejected; missing attribute → FEH case", security="Authorization E_AMI_EM",
                       deps="AM-I06, AM-I07", open=["Final event-type mapping (F06)"])
    S["AM-I04"] = dict(trigger="On-demand MR order; operational state query", inputs="MR order request, device, AMS, correlation id",
                       logic=["S/4 sends SmartMeterMeterReadingDocumentERPCreateRequest_Out (asynchronous, standard)", "Integration Suite calls the Sentryx on-demand endpoint immediately",
                              "Result posted with MeterReadingDocumentERPResultCreateRequest_In; target ≤ 60 s end to end", "Operational state query / response for the ping"],
                       outputs="Posted read or state", errors="No result in 15 min → order stays open; STALE flag in cockpit", security="API Management quota 10 / user / hour; E_AMI_OPST",
                       deps="AM-E04", open=["Sentryx on-demand latency (F04)"])
    S["AM-W01"] = dict(trigger="Order released above threshold; send run; final remote failure", inputs="Disconnection document and order, holds, approval records",
                       logic=["Create an approval record when an order meets the dual-approval criteria", "Approver ≠ requester approves in a Fiori app",
                              "Check approval and command hold before EAMIDISCSEND01 selects the order (orders wait in 'to be requested')",
                              "On final failure create the Clevest service order with AMI context and notify Sentryx of the manual result (bulk notification service)"],
                       outputs="Approved / held orders; fallback orders", errors="Approval overdue → escalation e-mail", security="Z_AMI_SUPERVISOR approves",
                       deps="AM-E07", open=["Dual-approval criteria and thresholds (B07)"])
    S["AM-C01"] = dict(trigger="Mocks and cutover", inputs="ECC devices, Sentryx export",
                       logic=["Maintain device-category AMI data; run REAMI_FILL_AMS_AMCG_IN_DEVICE and EAMICAG", "Load endpoint ids and PoD external ids; cleanse crosswalk",
                              "EAMISYNC initial synchronisation; reconcile 100 %"],
                       outputs="Reconciled crosswalk in S/4 and Sentryx", errors="Mismatches corrected between mocks", security="Migration user", deps="S/4 conversion", open=["Crosswalk quality today (E02)"])
    for d, t in (("AM-I01", "SMDS (EAMISMDS) every 15 min and EAMISYNC initial load; Sentryx registration"),):
        S[d]["trigger"] = t
    # ---------------------------------------------------------------- SAP references per chapter
    M.SAPREF["A1"] = M.SAPREF["A1"] + [f"{R.SRC_DM} – replication, registration, location, PoD services", f"{R.SRC_CDM}", "SAP Note 1754249 – FAQ AMI integration with MDUS"]
    M.SAPREF["A2"] = M.SAPREF["A2"] + [f"{R.SRC_SO} – create / change result, smart meter MR document request / cancellation / result", R.SRC_MSG]
    M.SAPREF["A3"] = M.SAPREF["A3"] + [f"{R.SRC_ES} – Utilities Connection Status Change Request (in / out, notification)", R.SRC_KT]
    M.SAPREF["A4"] = M.SAPREF["A4"] + [f"{R.SRC_ES} – Utilities Smart Meter Event", f"{R.SRC_S4} – Event Management (BRFplus ISU_AMI_EM_EXPR)"]
    M.SAPREF["A5"] = M.SAPREF["A5"] + [R.SRC_FIORI, R.SRC_SIMPL]
    # ---------------------------------------------------------------- configuration (CDDs)
    M.CONFIG = CONFIG
    M.AUTH_OBJECTS = AUTH_OBJECTS
    M.JOBS = JOBS


REF_S4, REF_ES, REF_DM, REF_SO, REF_KT = R.SRC_S4, R.SRC_ES, R.SRC_DM, R.SRC_SO, R.SRC_KT
CONFIG = [  # (cdd id, title, areas, team, [(activity, where, setting, reference)])
    ("CDD-A01", "AMI Foundation and Advanced Metering System", ["Device Management (DM)", "Technical"], "AMI S/4 team", [
        ("Activate AMI business functions", "SFW5",
         "ISU_UTIL_1 (Utilities business function set); ISU_AMI_1 remote MR; ISU_AMI_2 monitoring, operational state, automatic disconnect / reconnect; ISU_AMI_4A send MR results; ISU_AMI_4B activation groups; "
         "ISU_AMI_5 with switch ISU_AMI_5_SMDS; switch ISU_AMI_4_DIS (manual disconnect notification); ISU_AMI_3 not activated (no interval data, D3)", REF_S4),
        ("Implement SAP notes", "SNOTE", "SAP Note 1754249 (FAQ AMI integration with MDUS) reviewed; AMI SMDS / cancellation notes per target release [confirm list with Basis]", "SAP notes"),
        ("Define advanced metering system", "SPRO › SAP Utilities › Advanced Metering Infrastructure › Basic Settings",
         "AMS SENTRYX – Mueller Sentryx via SAP Integration Suite; used as routing key in every service (UtilitiesAdvancedMeteringSystemID)", REF_S4),
        ("Define advanced meter capabilities and capability groups", "SPRO › … › Basic Settings › Define Advanced Meter Capabilities",
         "Standard capabilities only (remote disconnection, remote reconnection, remote MR, on-demand MR, request operational state, receive messages); capability groups WATER_RDM (all), "
         "WATER_RD (no valve), WATER_CELL; AMS and capability-group determination groups", REF_S4),
        ("Define activation groups for AMI capabilities", "SPRO › … › Basic Settings › Define Activation Groups for AMI Capabilities",
         "Purpose: switches individual AMI capabilities on or off per device without changing its capability group (capability group = what the meter can do; activation group = what SAP may use) – "
         "SAP uses a capability only if it is in the capability group AND active in the activation group; the activation group is SAP-internal and never sent to Sentryx; "
         "NNWW_STD – Standard: remote read, on-demand read, remote disconnection, remote reconnection and operational-state query all active – default for every AMI device; "
         "NNWW_NOCUT – No remote cut: remote disconnection inactive, all other capabilities active (remote reconnection stays active) – protected / medical-need customers, valve failed or under investigation, disputed accounts; "
         "Example: medical-need premise with a valve meter (WATER_RDM + NNWW_NOCUT) – a dunning disconnection order is not flagged remote and AM-E07 routes it to the protected-customer process; "
         "Default assignment: BAdI ISU_AMI_DM sets NNWW_STD on device create / install / replace, NNWW_NOCUT when the premise is flagged protected; "
         "Mass change: transaction EAMICAG (report REAMI_FILL_AMICAG_IN_DEV, business function ISU_AMI_4B) at migration and when the protected-customer list changes – log in SLG1 (object IUAMI_SYNC, sub-object SYNC_AMICAG); "
         "Single change: device maintenance by Z_AMI_SUPERVISOR; changing the group sends no message to Sentryx", REF_S4),
        ("Device category AMI data", "Device category maintenance (AMI Data tab)",
         "Advanced Meter indicator; AMS determination group; capability-group determination group; message attribute group – for all Mueller water meter categories with node", REF_S4),
        ("Define status codes", "SPRO › … › Basic Settings › Define Status Codes", "Operational state codes Unknown / Inactive / Active mapped from Sentryx endpoint states", REF_S4),
        ("Selection criteria for monitoring", "SPRO › … › Utilities › Define Selection Criteria for Monitoring", "EAMIMON01 default selections for AMI operations", REF_S4)]),
    ("CDD-A02", "Device Management and Master Data Synchronization", ["Device Management (DM)", "Technical"], "AMI S/4 team", [
        ("Define simplified master data synchronization", "SPRO › … › Basic Settings › Define Simplified Master Data Synchronization",
         "SMDS active for AMS SENTRYX; objects device, installation, register, PoD; replication bulk service", REF_S4),
        ("Schedule SMDS", "SM36 / EAMISMDS", "REAMI_SIMPLEMDSYNC every 15 min (delta from TEAMI_SMDSTRIGG); authorization E_AMI_SMDS for the batch user", REF_S4),
        ("Initial synchronisation", "EAMISYNC (mass activity)", "Initial load and resync by selection; parallel jobs sized in mock 2", REF_S4),
        ("Fill AMI attributes for converted devices", "REAMI_FILL_AMS_AMCG_IN_DEVICE; EAMICAG", "Run after device-category AMI data is set (migration AM-C01)", REF_S4),
        ("PoD external id", "Point of delivery", "External id type for the Sentryx service location, filled for every installation; sent in MR and replication services", REF_DM),
        ("FEH for device services", "BAdI ISU_SE_FEH_EXCEPTION (CHECK_FEH_USAGE) + PPO",
         "Business object DEVICE: replication confirmation (UDEV002), cancellation confirmation (UDEV003), registered notification (UDEV004), bulk registered (UDEV008), operational state (UDEV001); "
         "PPO component CA-SOA-ESM-ERP-MD; reprocessing role Z_AMI_OPS", REF_DM),
        ("BAdI implementations", "SE19",
         "ISU_AMI_DM (activation group), ISU_AMI_DEVICE_MDE (service selection), ISU_SE_DEVICESMREPLBLKRCO_ASYN (activity stamp, AM-E01)", REF_DM)]),
    ("CDD-A03", "AMI Meter Reading", ["Billing (BI)", "Device Management (DM)"], "AMI S/4 team", [
        ("MR order sending to the AMS", "AMI meter reading settings / MR reasons",
         "Periodic and interim orders for AMI devices sent with SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out; cancellation with the bulk cancellation request", REF_SO),
        ("Result upload", "Inbound result services",
         "MeterReadingDocumentERPResultBulkCreateRequest_In (BAPI_MTRREADDOC_UPLOAD) for midnight reads and order results; bulk change for Sentryx corrections; one identifier per document", REF_SO),
        ("On-demand read reasons", "MR reasons", "On-demand (CSR request) and move-out final read; asynchronous request with near-real-time result (target ≤ 60 s)", R.SRC_UC),
        ("Send results to the MDUS", "BAdI ISU_AMI_SEND_MR (+ ISU_AMI_ATTR_MR)",
         "Plausible install / removal / replacement reads and billing-relevant corrections sent to Sentryx (AM-E06); ISU_AMI_ATTR_MR for on-demand restrictions (AM-E04)", REF_S4),
        ("Validation and estimation", "SPRO › Device Management › Meter Reading › Validation / Estimation",
         "Standard plausibility (VEE stays in S/4 for register reads); estimation after policy days; F2185 Resolve Implausible Meter Readings; EL32 monitoring", R.SRC_FIORI),
        ("FEH for MR results", "BAdI ISU_SE_FEH_EXCEPTION",
         "Business object MRDOC, operations MRDRESULTCRTBLKRQ / MRDRESULTCRTRQ / change; PPO process MRDOC002 (component CA-SOA-ESM-ERP-SCE)", REF_ES)]),
    ("CDD-A04", "AMI Disconnection and Reconnection", ["Contract Account Receivables (FICA)", "Device Management (DM)", "Customer Service (CS)"], "AMI S/4 team", [
        ("Processing variants for disconnection documents", "SPRO › SAP Utilities › Customer Service › Process Execution › Disconnection/Reconnection › Define Processing Variants for Disconnection Documents",
         "DUNN (non-payment, notification required, remote presetting), MOVE (vacancy), CUST (customer request), EMRG (emergency), MAINT; start / due offsets; rescheduling offset; MR request after execution", REF_KT),
        ("Worklists and work items", "SPRO › … › Disconnection/Reconnection › Worklists and Work Items",
         "Notification work item for DUNN; worklist for notification specialists (FPWLMN); statuses new, in processing, resubmission, closed with / without notification", REF_KT),
        ("Confirmation statuses", "SPRO › … › Disconnection/Reconnection › Define Confirmation Status", "Remote executed / failed / cancelled statuses mapped to Sentryx results", REF_KT),
        ("Dunning activity for advanced meters", "SPRO › FI-CA › Business Transactions › Dunning › Dunning Activities",
         "Create disconnection document and one remote order per advanced meter; reconnection order generated from incoming payment", REF_S4),
        ("Mass activity variants", "EAMIDISCSEND01 / EAMIDISCRESCH01 / EAMIDISCMON01",
         "Send run every 30 min in the business window (simulation for checks); reschedule run daily for moratorium days; monitor variants for operations", REF_KT),
        ("Manual disconnection notification", "Switch ISU_AMI_4_DIS; BAdI ISU_AMI_MANUAL_DISC_AMISTAT; REAMI_MANUAL_DISC_SEND",
         "Field (Clevest) disconnect / reconnect results notified to Sentryx and AMI status set", REF_S4),
        ("BAdI implementations", "SE19", "ISU_AMI_MANUAL_DISCONNECT (eligibility, AM-E07); approval / hold check before sending (AM-W01); ISU_AMI_DISCONNECT not needed with ISU_AMI_2", REF_S4)]),
    ("CDD-A05", "AMI Event Management and BPEM", ["Customer Service (CS)", "Device Management (DM)"], "AMI S/4 team", [
        ("Define settings for event management", "SPRO › … › Advanced Metering Infrastructure › Event Management › Define Settings for Event Management",
         "Event types LEAK, HIGHUSE, COMM, TAMPER, HEALTH, VALVE, DATAQ with BRFplus function, reject flag and confirmation behaviour", REF_S4),
        ("BRFplus application", "BRFplus (copy of ISU_AMI_EM_EXPR)", "Per event type: BPEM case, notification, service order, contact or no action; custom expression for command hold", REF_S4),
        ("BPEM case categories", "SPRO › Cross-Application › BPEM",
         "LEAK_FOLLOWUP, MD_AMI_CREATE, AMI_NOT_REGISTERED, RECON_VALVE, TAMPER_RP, STORM_SUMMARY; F7255 / F7256 for case work", R.SRC_FIORI),
        ("Event processing jobs", "EAMIEVTPROC02; REAMIEM_EVENT_BATCH_PROC", "New events every 15 min; interrupted / error events hourly; EAMIEVTMON01 monitor", REF_S4),
        ("Event service FEH", "BAdI ISU_SE_FEH_EXCEPTION", "UtilitiesSmartMeterEventERPBulkCreateRequest_In (ISU_SMEVENTCRTBLKRQ) – missing attribute → FEH case; authorization E_AMI_EM", REF_ES)]),
    ("CDD-A06", "AMI Integration", ["Technical", "Basis"], "AMI Integration", [
        ("Service configuration", "SOAMANAGER",
         "Logical ports / service endpoints for the services in the SAP Standard AMI Service Catalogue (device, MR, connection status, events, operational state) – namespace http://sap.com/xi/IS-U/Global2", REF_SO),
        ("Mapping BAdIs", "Enhancement spots ISU_SPOT_SE_DEVICE, ISU_SPOT_SE_MRD, ISU_SPOT_SE_CONNSTSREQ, ISU_SPOT_SE_SMEVENT",
         "Only where NNWW fields are needed (activity stamp); additional fields via the SAP 'Enhance' method (enhancement SWCV, SPROXY append)", R.SRC_ENH),
        ("Integration Suite package", "Cloud Integration", "Package NNWW AMI: iFlows per interface; JMS queues per asynchronous leg; Data Store idempotency (90 days)", "SAP Integration Suite documentation"),
        ("API Management", "API Management", "Proxies for Sentryx APIs: OAuth client credentials, quota, spike arrest, JSON threat protection", "SAP Integration Suite documentation"),
        ("Security material", "Cloud Integration › Security", "Separate OAuth clients: read and device-control scopes; certificates; quarterly rotation", "Security design"),
        ("Emergency-stop flag", "Cloud Integration externalised parameter", "Global flag blocks valve commands", "E2E design")]),
    ("CDD-A07", "AMI Monitoring, Security and Analytics", ["Technical", "Customer Service (CS)"], "AMI S/4 team", [
        ("Business roles and authorization objects", "PFCG",
         "Z_AMI_OPS, Z_AMI_SUPERVISOR, Z_MD_AMI, Z_METERING, Z_COLLECTIONS, Z_CSR built on SAP_BR_METERDATA_SPEC_ISU / SAP_BR_BILLING_SPECIALIST_ISU; objects E_AMI_MON, E_AMI_SMDS, E_AMI_EM, E_AMI_OPST, EAMI_CO_IN", REF_S4),
        ("AMI monitors", "EAMIMON01, EAMIDISCMON01, EAMIEVTMON01, SRT_MONI", "Operations variants; AMI log TEAMI_LOG_DATA / TEAMI_LOG_MSG feeds the cockpit (AM-X02)", REF_S4),
        ("Fiori apps", "Launchpad content", "F2185, F2786, F7255 / F7256 plus the NNWW AMI cockpit and approval app", R.SRC_FIORI),
        ("CDS analytics", "ADT / Fiori", "Built on I_MeterReadingDocumentCube, I_UtilsInstalledDevice, I_MeterReadingTransferSts, I_BPEMCaseCube (AM-R01)", R.SRC_FIORI),
        ("Archiving and retention", "SARA", "ISU_AMILOG, ISU_AMIMSG (AMI log / messages), FI_MKKWLA / FI_MKKWLIA (work items); command audit 7 years", REF_S4)]),
]
AUTH_OBJECTS = [("E_AMI_MON", "AMI communication monitor (EAMIMON01)"), ("E_AMI_SMDS", "Simplified master data synchronization"), ("E_AMI_EM", "AMI event management / event service"),
                ("E_AMI_OPST", "Operational state query"), ("EAMI_CO_IN", "Inbound AMI confirmations"), ("E_AMI_MSG", "AMI messaging (not used)")]
JOBS = [  # job, program / transaction, frequency, dependency
    ("SMDS delta", "EAMISMDS / REAMI_SIMPLEMDSYNC", "Every 15 min", "—"),
    ("MR order sending", "MR order creation (EL01 mass) → bulk request", "Daily per portion schedule", "Schedule records"),
    ("Midnight read upload monitor", "EL32 / MR monitoring", "Daily 07:00", "MNRR upload 06:00–06:30"),
    ("Disconnection send run", "EAMIDISCSEND01", "Every 30 min, 07:00–15:00 working days", "Dunning run; approvals"),
    ("Disconnection reschedule", "EAMIDISCRESCH01", "Daily 05:00", "Moratorium calendar"),
    ("Event processing", "EAMIEVTPROC02", "Every 15 min", "Event upload"),
    ("Event error reprocessing", "REAMIEM_EVENT_BATCH_PROC", "Hourly", "—"),
    ("Manual disconnect notification resend", "REAMI_MANUAL_DISC_SEND", "Hourly", "Clevest completions"),
    ("Operational state clean-up", "REAMI_DELETE_OPERATIONAL_STATE", "Weekly", "—"),
    ("Reconciliation", "ZAMI_RECON (AM-X01) + AM-I08", "Daily 04:00", "Sentryx inventory export"),
]

# ------------------------------------------------------------------ additions from SAP customizing research and configuration-workbook patterns
_C = {c[0]: c for c in CONFIG}
_C["CDD-A01"][4].extend([
    ("AMI register groups", "Device Management › Register groups",
     "One cumulative consumption register per water meter group; unit (gallons / CCF / m³ – NNWW standard), dials and decimals; external register code aligned with the Sentryx read code; no interval, TOU or demand registers", REF_S4),
    ("Define external VEE codes", "SPRO › … › Advanced Metering Infrastructure › Basic Settings › Define External VEE Codes",
     "VEE code per customer class (residential, commercial, irrigation) at register level; mass update REAMI_FILL_VEE_CODE_IN_DEV – Sentryx validates, S/4 keeps plausibility as second check", REF_S4),
    ("Number ranges", "Disconnection documents, FI-CA worklists / work items, BPEM cases, service-order types", "Standard internal ranges; check AMI event ids in the target release", "SAP standard"),
])
_C["CDD-A04"][4].extend([
    ("Disconnection reasons → service reason code", "Customer Service › Process Execution › Disconnection/Reconnection (reasons) [confirm node in target release]",
     "Map each NNWW reason to UtilitiesServiceDisconnectionReasonCode: 01 dunning, 02 unoccupied (vacancy), 03 customer request, 04 technical, 00 other", REF_ES),
    ("Dunning run", "FPVA (dunning proposal) / FPVB (dunning activity)", "Daily in the morning after payment posting; dunning level with the disconnection activity creates document + remote order", REF_KT),
    ("Send-slot job chain", "Job scheduling (SM36 / scheduler)",
     "Pre-checks (moratorium / weather / holiday calendar) → dunning activity → volume control into time slots → EAMIDISCSEND01 per slot every 30 min → 15 min wait → EAMIDISCMON01 check → final retry slot → "
     "failed orders to Clevest service order; reconnection send every 15 min, 24 × 7", "Design pattern"),
])
_C["CDD-A07"][4].append(("Archiving retention", "SPRO › SAP Utilities › Tools › Archiving › Define Retention Period for Archiving Objects",
                         "ISU_AMILOG 180 days (AMI service log); work items FI_MKKWLA / FI_MKKWLIA 2 years; disconnection documents per FI-CA policy; command audit 7 years in the CDS audit extract", REF_S4))
JOBS[:] = [
    ("SMDS delta", "EAMISMDS / REAMI_SIMPLEMDSYNC", "Every 15 min", "—"),
    ("Initial / recovery sync", "EAMISYNC", "On demand", "Outage or mismatch recovery"),
    ("MR order creation and send", "MR order mass creation → bulk request", "Daily per portion schedule", "Schedule records"),
    ("Midnight-read monitoring", "EL32 / F2786", "Daily 07:00", "MNRR upload 06:00–06:30"),
    ("Billing", "Mass billing / invoicing", "Daily after 07:00", "Reads posted"),
    ("Dunning proposal and activity", "FPVA / FPVB", "Daily 06:00", "Payment runs"),
    ("Disconnection pre-checks", "Moratorium / weather / holiday calendar check (AM-E07)", "Daily before the first slot", "Dunning activity"),
    ("Remote disconnection send", "EAMIDISCSEND01 (disconnection variant)", "Slots every 30 min, 08:00–14:00 working days", "Pre-checks, approvals (AM-W01)"),
    ("Remote reconnection send", "EAMIDISCSEND01 (reconnection variant)", "Every 15 min, 24 × 7", "Payment posting"),
    ("Order monitoring", "EAMIDISCMON01 (+ AM-W01 timeout check)", "After each slot / hourly", "Send runs"),
    ("Reschedule", "EAMIDISCRESCH01", "Daily 05:00", "Moratorium calendar"),
    ("Manual-disconnect sync", "REAMI_MANUAL_DISC_SEND", "Hourly", "Clevest completions"),
    ("Event processing", "EAMIEVTPROC02", "Every 5–15 min", "Event upload"),
    ("Event reprocessing", "EAMIEVTPROC01 / REAMIEM_EVENT_BATCH_PROC", "Nightly / hourly", "—"),
    ("Operational-state clean-up", "REAMI_DELETE_OPERATIONAL_STATE", "Weekly", "—"),
    ("Reconciliation", "ZAMI_RECON (AM-X01) + AM-I08", "Daily 04:00", "Sentryx inventory export"),
    ("Archiving", "SARA ISU_AMILOG, FI_MKKWL*", "Monthly", "Retention periods"),
]
