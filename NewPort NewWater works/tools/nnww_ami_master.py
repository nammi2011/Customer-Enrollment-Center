# -*- coding: utf-8 -*-
"""NNWW AMI programme – master data for the full AMI delivery document set (mirror of the SCv2 set).

Architecture (confirmed): two-tier, reduced scope – Mueller Sentryx as MDUS / operational tier (endpoints, interval
data, analytics, command execution), SAP S/4HANA Utilities AMI framework as commercial tier (device, meter reading,
disconnection, billing, BPEM, event management); SAP Integration Suite is the only BTP service (decision D17; no Event
Mesh – Cloud Integration JMS queues; AI agent and Datasphere deferred). Timeline: parallel track on the same 26-sprint
calendar as SCv2, one combined cutover on the S/4HANA conversion weekend.

Sources: Sentryx–SAP E2E Integration Design v1.4 (processes P1–P11, interfaces AMI-01…18, BAdIs EN-01…10, SMDS),
Integration Design Delta – Reduced Scope (D17), Two-Tier BoM Rework (B-1…B-8), AMI Discovery Workshop Questionnaire
(A01…F12), RICEFW Disposition Register (AMI objects #1–#13, #79–#110, #343–#344), SAP standard AMI documentation.
"""
import os, re

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SOLN = os.path.join(ROOT, "Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design")
AMI_DIR = os.path.join(SOLN, "AMi Solution")
OUT = os.path.join(AMI_DIR, "AMI Delivery")
FIGS = os.path.join(OUT, "figures_ami")
QUESTIONNAIRE = next(iter(sorted(__import__("glob").glob(os.path.join(SOLN, "**", "NNWW_AMI_SAP_Discovery_Workshop_Questionnaire_v1.0.docx"), recursive=True))),
                     os.path.join(AMI_DIR, "NNWW_AMI_SAP_Discovery_Workshop_Questionnaire_v1.0.docx"))   # location-independent
PROGRAMME = "Mueller Sentryx AMI – SAP S/4HANA Utilities (two-tier)"
DATE = "26 September 2026"

# ================================================================== BPDs and process chapters
CONS = [  # id, name, chapters, owner, co-owner, wave (1 = PI 1, 2 = PI 2), rationale
    ("AMI-BPD-01", "AMI Device and Endpoint Lifecycle", ["A1"], "Metering & AMI", "Field Services", 1,
     "Device, endpoint and crosswalk are the foundation every other AMI process depends on; one owner for SAP ↔ Sentryx master data"),
    ("AMI-BPD-02", "AMI Meter Reading and Validation", ["A2"], "Metering & AMI", "Billing", 1,
     "Daily midnight reads, bill-cycle reads, on-demand and corrected reads share one read path and one validation design"),
    ("AMI-BPD-03", "Remote Disconnection and Reconnection", ["A3"], "Credit & Collections", "Customer Service", 2,
     "Valve commands carry customer, safety and regulatory risk: one policy owner for disconnect, reconnect, moves and fallback"),
    ("AMI-BPD-04", "AMI Events, Leak and High-Usage Alerts", ["A4"], "Metering & AMI", "Customer Service", 2,
     "Event classification, customer notification and case creation need one mapping owner"),
    ("AMI-BPD-05", "AMI Operations, Monitoring and Analytics", ["A5"], "NNWW IT (AMI operations)", "Metering & AMI", 2,
     "Integration operations, command audit, cockpit and KPIs are run by the AMI operations team"),
]
CH = {  # chapter id -> (id, title, bpd, description, processes, decisions to confirm)
    "A1": ("A1", "Device and Endpoint Lifecycle", "AMI-BPD-01", "Meter and endpoint create, install, replace, remove and retire in S/4HANA with Simplified Master Data Synchronization (SMDS) to Sentryx; registration, crosswalk and daily reconciliation.",
           ["A1.1", "A1.2", "A1.3", "A1.4", "A1.5", "A1.6"], "Endpoint pairing at factory vs field; Sentryx Installation API upsert capability (EN-01 scope); reconciliation tolerances"),
    "A2": ("A2", "Meter Reading and Validation", "AMI-BPD-02", "Daily midnight register reads (MNRR) for all 133,500 meters, bill-cycle reads through meter reading orders, validation and estimation, on-demand reads and corrected reads back to Sentryx. Hourly interval data stays in Sentryx (decision D3).",
           ["A2.1", "A2.2", "A2.3", "A2.4", "A2.5", "A2.6"], "MNRR via API or SFTP file; estimation streak rule; on-demand quota per user"),
    "A3": ("A3", "Remote Disconnection and Reconnection", "AMI-BPD-03", "Non-payment remote disconnect from dunning with notification gate, remote reconnect on payment, move-in / move-out valve actions, rescheduling and cancellation, fallback to Clevest, dual approval, command hold and emergency stop.",
           ["A3.1", "A3.2", "A3.3", "A3.4", "A3.5", "A3.6", "A3.7"], "Notice period and release gate; protected customers; unattended reconnect conditions; retries before truck roll; dual-approval scope"),
    "A4": ("A4", "Events, Leak and High-Usage Alerts", "AMI-BPD-04", "Sentryx analytics raise leak, high-usage and device / network events; Integration Suite classifies and routes them to S/4 AMI Event Management, BPEM and the SEW portal; storm mode and valve-mismatch handling.",
           ["A4.1", "A4.2", "A4.3", "A4.4", "A4.5"], "Leak ownership; event batch vs continuous; storm thresholds; tamper handling"),
    "A5": ("A5", "Operations, Monitoring and Analytics", "AMI-BPD-05", "Message and command monitoring, AMI operations cockpit, customer usage in portal and SCv2, AMI KPIs, command audit and the operational ping.",
           ["A5.1", "A5.2", "A5.3", "A5.4", "A5.5", "A5.6"], "Cockpit scope; KPI targets; audit retention; monitoring and paging model"),
}
BYID = {b[0]: b for b in CONS}

# process: id -> (id, name, fit, SAP standard solution, developments, legacy objects)
PROC = {
    "A1.1": ("A1.1", "AMI device master data and capability defaults", "CFG", "Device creation (EG01 / mass upload) with AMI device category; AMS SENTRYX and capability groups WATER_RDM / WATER_RD / WATER_CELL defaulted by BAdI ISU_AMI_DM", "AM-E03", "#88, #320, #321"),
    "A1.2": ("A1.2", "Meter installation with endpoint pairing", "STD", "Clevest completion posts installation (EG31) with endpoint id and install read; SMDS sends location, measurement task and POD external id to Sentryx", "AM-I01, AM-E01", "#3, #79, #92"),
    "A1.3": ("A1.3", "Meter replacement, removal and retirement", "STD", "Replacement (EG30) and removal (EG32) with final read; Sentryx endpoint retired through SMDS change / cancellation (Note 2470694)", "AM-I01, AM-E01", "#93, #94, #95"),
    "A1.4": ("A1.4", "Endpoint registration on the network", "STD", "UtilitiesDeviceERPSmartMeterRegisteredNotification_In sets device 'AMI active' and validates the opening read (BAdI ISU_AMI_DEVICE_MDE)", "AM-I01, AM-E03", "#9"),
    "A1.5": ("A1.5", "Simplified master data synchronization (SMDS)", "STD", "Business function ISU_AMI_5; REAMI_SIMPLEMDSYNC delta every 15 min; EAMISYNC initial load; replication bulk request with FEH (EN-02) and activity stamp (EN-01)", "AM-I01, AM-E01, AM-E02", "#3, #9, #79"),
    "A1.6": ("A1.6", "Daily master data and valve-state reconciliation", "EXT", "Daily 04:00 comparison of S/4 devices, POD external ids and disconnection status with the Sentryx inventory; discrepancies as BPEM cases", "AM-I08, AM-X01", "#80, #98"),
    "A2.1": ("A2.1", "Daily midnight register reads (MNRR)", "EXT", "Sentryx daily export for 133,500 meters by 06:00 → MeterReadingDocumentERPResultBulkCreateRequest_In; standard validation; FEH MRDOC002", "AM-I02, AM-E05, AM-E02", "#1, #2"),
    "A2.2": ("A2.2", "Bill-cycle meter reading orders and results", "STD", "MR orders (EL06 / EL09) sent by SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out; results from the midnight read of the due date", "AM-I03, AM-E05", "#1, #2, #106"),
    "A2.3": ("A2.3", "Meter reading validation and exceptions", "CFG", "Standard plausibility and validation; NNWW annotations in ISU_AMI_MR_2 result hook; implausible reads to MR monitoring and BPEM", "AM-E05", "#107, #110"),
    "A2.4": ("A2.4", "On-demand read", "STD", "MR order with reason on-demand; synchronous request (60 s) with asynchronous result; authorisation and throttling in ISU_AMI_ATTR_MR", "AM-I04, AM-E04", "#85"),
    "A2.5": ("A2.5", "Corrected reads to Sentryx", "EXT", "ISU_AMI_SEND_MR triggers SmartMeterMeterReadingDocumentERPResultCreateRequest_Out for billing-relevant corrections", "AM-I03, AM-E06", "#107"),
    "A2.6": ("A2.6", "Missing reads and estimation", "CFG", "Standard estimation after policy days; estimation streak counted; on-demand read after the third consecutive estimate", "AM-E05", "#99"),
    "A3.1": ("A3.1", "Non-payment remote disconnection", "STD", "Dunning activity for advanced meters creates disconnection document (reason DUNN), order and notification work item; EAMIDISCSEND01 sends released orders (status 26 → 27)", "AM-I05, AM-E07, AM-W01", "#7, #12, #84, #86, #96, #101"),
    "A3.2": ("A3.2", "Customer notification before disconnection", "STD", "Notification work item and worklist as release gate; agreement recorded; SEW / SMS notice optional", "AM-W01", "#101"),
    "A3.3": ("A3.3", "Remote reconnection after payment", "STD", "Reconnection order on the disconnection document; immediate 'Trigger Remote Reconnection' or batch with priority; reconnection charge; document status 99", "AM-I05, AM-E07", "#8, #13, #100"),
    "A3.4": ("A3.4", "Move-in and move-out with AMI", "STD", "Move-out final read (on-demand), vacancy disconnect after policy days; move-in reconnect and read – orchestrated with the S/4 move determination (D1)", "AM-I04, AM-I05", "#5, #6, #10, #11, #82"),
    "A3.5": ("A3.5", "Command rescheduling and cancellation", "STD", "EAMIDISCRESCH01 reschedule (weather, holiday, moratorium); cancellation request (AMI-10); cancellation race handled by immediate reconnect", "AM-I05", "#98, #102, #103"),
    "A3.6": ("A3.6", "Remote failure fallback to Clevest", "EXT", "Automatic service order with AMI context after final remote failure; completion updates the disconnection document; valve state notified to Sentryx", "AM-W01, AM-E07", "#83, #89, #90, #343, #344"),
    "A3.7": ("A3.7", "Dual approval, command hold and emergency stop", "EXT", "Workflow on the disconnection document above threshold; device-level command hold (tamper, mismatch, open field order); Integration Suite emergency-stop flag", "AM-W01", "#86, #104"),
    "A4.1": ("A4.1", "Leak and continuous-flow alerts", "EXT", "Sentryx alert → Cloud Integration (JMS) classification → SEW notification and S/4 AMI event; BPEM case LEAK_FOLLOWUP for severity high or > 72 h", "AM-I06, AM-E08", "#4, #89"),
    "A4.2": ("A4.2", "High-usage alerts and customer notification", "EXT", "High-usage alert to SEW (opt-in) and optional case; suppression for irrigation / vacant premises", "AM-I06, AM-E08", "#4"),
    "A4.3": ("A4.3", "Meter and network events", "STD", "UtilitiesSmartMeterEventERPBulkCreateRequest_In; AMI Event Management rules: BPEM case, on-demand read, command hold, service order (ISU_AMI_EM_CORE)", "AM-I07, AM-E08", "#4, #89"),
    "A4.4": ("A4.4", "Storm mode for mass communication loss", "EXT", "Integration Suite detects mass communication loss per collector; one summary case; individual cases suppressed", "AM-I07", "—"),
    "A4.5": ("A4.5", "Unsolicited valve state change and valve mismatch", "EXT", "Valve state change without SAP command → reconciliation case and command hold until resolved", "AM-I07, AM-I08, AM-X01", "#98"),
    "A5.1": ("A5.1", "AMI message and command monitoring", "STD", "AMI message monitor (EAMIMON01), EAMIDISCMON01, FEH / PPO reprocessing, Cloud Integration monitoring and alert e-mails", "AM-E02", "#87, #97"),
    "A5.2": ("A5.2", "AMI operations cockpit", "EXT", "Fiori tile set per device: reads, commands, events, holds, crosswalk status (S/4 RAP / CDS)", "AM-X02", "#97"),
    "A5.3": ("A5.3", "Customer usage in portal and SCv2", "3P", "SEW portal fed from Sentryx Consumption API with SAP account crosswalk; hourly usage stays in Sentryx (AMI outside the SvC scope)", "—", "—"),
    "A5.4": ("A5.4", "AMI KPIs and embedded analytics", "EXT", "CDS analytical queries over MR documents, disconnection documents, AMI events and BPEM (Datasphere deferred)", "AM-R01", "#112"),
    "A5.5": ("A5.5", "Command audit and compliance", "CFG", "Disconnection document history + Cloud Integration audit (correlation id, command id, requester, states) + Sentryx history; 7-year retention", "AM-R01", "—"),
    "A5.6": ("A5.6", "Status query and operational ping", "STD", "Operational ping / connection status query (FDD INT_MDM_2.6_021) for diagnostics", "AM-I04", "#81"),
}
SAP_OBJ = {
    "A1.1": "Device (EG01), device category, AMS / capability group (BAdI ISU_AMI_DM)", "A1.2": "Installation EG31; SMDS replication (UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out)",
    "A1.3": "Replacement EG30, removal EG32; SMDS cancellation", "A1.4": "RegisteredNotification_In; device AMI status", "A1.5": "REAMI_SIMPLEMDSYNC, EAMISYNC, TEAMI_SMDSTRIGG",
    "A1.6": "OData ZAMI_RECON_SRV; BPEM", "A2.1": "MR result bulk create _In; MR monitoring", "A2.2": "MR orders EL06 / EL09; bulk create _Out", "A2.3": "MR validation; ISU_AMI_MR_2; BPEM",
    "A2.4": "MR order on-demand; ISU_AMI_ATTR_MR", "A2.5": "ISU_AMI_SEND_MR; result create _Out", "A2.6": "Estimation; MR monitoring", "A3.1": "Dunning activity; disconnection document EC85; EAMIDISCSEND01",
    "A3.2": "Notification work item / worklist", "A3.3": "Reconnection order; Trigger Remote Reconnection", "A3.4": "Move-in / move-out; on-demand read; disconnection document",
    "A3.5": "EAMIDISCRESCH01; cancellation request", "A3.6": "Service order (Clevest) from disconnection processing", "A3.7": "Disconnection-document workflow; command hold",
    "A4.1": "AMI Event Management; BPEM LEAK_FOLLOWUP", "A4.2": "AMI event; SEW notification", "A4.3": "Event bulk create _In; ISU_AMI_EM_CORE", "A4.4": "Summary BPEM case per collector",
    "A4.5": "Reconciliation case; command hold", "A5.1": "EAMIMON01, EAMIDISCMON01, PPO", "A5.2": "Fiori AMI cockpit (RAP / CDS)", "A5.3": "SEW portal; SCv2 usage mashup",
    "A5.4": "CDS analytical queries", "A5.5": "Disconnection history; Cloud Integration audit", "A5.6": "Status query / ping service",
}

# ================================================================== SAP standard process flows (lanes)
LANES = {"C": "Customer", "A": "NNWW user (S/4 Fiori / SCv2)", "S": "S/4HANA Utilities", "I": "Integration Suite", "P": "Sentryx (Mueller)", "F": "Clevest (field)"}
FLOWS = {
    "A1.1": [("A", "Create device with AMI category"), ("S", "BAdI ISU_AMI_DM defaults AMS SENTRYX + capability group"), ("S", "Device AMI-pending; SMDS trigger written")],
    "A1.2": [("S", "Service order for installation"), ("F", "Technician installs meter + node; install read, endpoint id"), ("S", "EG31 installation posted from Clevest completion"),
             ("S", "SMDS delta: device, location, measurement task, POD"), ("I", "Replication bulk → Sentryx Installation API"), ("P", "Meter linked to endpoint and service location")],
    "A1.3": [("F", "Replacement / removal completed"), ("S", "EG30 / EG32 with final read (on-demand if possible)"), ("S", "SMDS change + cancellation for old device"), ("I", "Mapped to Installation API"), ("P", "Old endpoint retired; new linked")],
    "A1.4": [("P", "Endpoint joins LoRaWAN; first read"), ("I", "Registered notification mapped"), ("S", "RegisteredNotification_In: device AMI active"), ("S", "Opening read validated")],
    "A1.5": [("S", "Device / installation change → TEAMI_SMDSTRIGG"), ("S", "REAMI_SIMPLEMDSYNC every 15 min (activity stamp EN-01)"), ("I", "Replication bulk → Installation API upsert"), ("P", "Sentryx records updated"), ("S", "Confirmation _In; FEH / PPO on error")],
    "A1.6": [("I", "04:00 pull Sentryx inventory"), ("S", "ZAMI_RECON_SRV returns SAP inventory"), ("I", "Compare: unmatched, status, valve, location"), ("S", "Discrepancy BPEM cases by category"), ("A", "AMI operations resolves")],
    "A2.1": [("P", "Daily export: midnight register reads"), ("I", "Validate crosswalk; batches of 500"), ("S", "Result bulk create _In"), ("S", "Validation; implausible → BPEM"), ("I", "Item confirmations to Sentryx")],
    "A2.2": [("S", "MR orders for portion (EL06)"), ("I", "Bulk order → Sentryx Billing API"), ("P", "Result from midnight read of due date"), ("S", "Result posted; billing proceeds")],
    "A2.3": [("S", "Result received"), ("S", "Standard plausibility + NNWW annotations (EN-06)"), ("S", "Implausible → MR monitoring / BPEM"), ("A", "Metering clerk corrects or accepts")],
    "A2.4": [("A", "CSR / clerk requests on-demand read"), ("S", "ISU_AMI_ATTR_MR checks role and quota"), ("I", "Sync call to Sentryx (60 s)"), ("P", "Reads meter over LoRaWAN"), ("S", "Result posted and shown")],
    "A2.5": [("A", "Billing corrects a read"), ("S", "ISU_AMI_SEND_MR selects qualifying correction"), ("I", "Result create _Out → Billing API"), ("P", "Sentryx record corrected")],
    "A2.6": [("S", "No read by due date + policy days"), ("S", "Standard estimation; streak counted"), ("S", "On-demand read after third estimate"), ("A", "Exception case if still missing")],
    "A3.1": [("S", "Dunning activity: document DUNN, order, work item"), ("A", "Notification specialist informs customer; releases"), ("S", "Eligibility (EN-08) and dual approval (W01)"), ("S", "EAMIDISCSEND01 sends order (status 26)"),
             ("I", "Command → Sentryx Device Control (idempotent)"), ("P", "Valve closed; result"), ("S", "Confirmation: status 27; document 21")],
    "A3.2": [("S", "Work item created with document"), ("A", "Customer contacted; agreement recorded"), ("S", "Work item completed = release gate"), ("C", "Notice via SEW / SMS (optional)")],
    "A3.3": [("C", "Pays / arrangement"), ("S", "Reconnection order; safety checks"), ("I", "Reconnect command (priority)"), ("P", "Valve opened"), ("S", "Status 27; reconnection charge; document 99")],
    "A3.4": [("A", "Move-out / move-in in SCv2"), ("S", "Final or move-in read (on-demand)"), ("S", "Vacancy disconnect or move-in reconnect"), ("I", "Command / read to Sentryx"), ("P", "Executed; result back")],
    "A3.5": [("A", "Reschedule or cancel"), ("S", "EAMIDISCRESCH01 / cancellation request"), ("I", "Cancellation → Device Control"), ("S", "If already executed → reconnect")],
    "A3.6": [("S", "Remote command failed after retry"), ("S", "Service order with AMI context (W01)"), ("F", "Technician operates valve / meter"), ("S", "Completion updates document"), ("I", "Valve state notified to Sentryx")],
    "A3.7": [("S", "Order above threshold → approval workflow"), ("A", "Approver approves / rejects"), ("S", "Command hold check before send"), ("I", "Emergency-stop flag blocks all commands")],
    "A4.1": [("P", "Continuous-flow alert"), ("I", "Classify: notify / case / suppress (JMS)"), ("C", "SEW notification with usage link"), ("S", "AMI event; BPEM LEAK_FOLLOWUP"), ("A", "CSR contacts customer")],
    "A4.2": [("P", "High-usage alert"), ("I", "Suppression rules; enrich with account"), ("C", "SEW notification (opt-in)"), ("S", "AMI event; case if configured")],
    "A4.3": [("P", "Tamper / comm loss / reverse flow"), ("I", "Normalise to SAP categories"), ("S", "Event bulk create _In"), ("S", "Rules: case, on-demand read, hold, service order")],
    "A4.4": [("P", "Mass communication loss"), ("I", "Storm detection per collector"), ("S", "One summary case"), ("A", "AMI operations / NOC informed")],
    "A4.5": [("P", "Valve state change without command"), ("I", "Event / reconciliation detects mismatch"), ("S", "Reconciliation case; command hold"), ("A", "AMI operations resolves")],
    "A5.1": [("S", "AMI message monitor / EAMIDISCMON01"), ("S", "FEH / PPO reprocessing"), ("I", "Cloud Integration monitor; alert e-mail"), ("A", "Support resolves; replay")],
    "A5.2": [("A", "Opens AMI cockpit for device"), ("S", "CDS / RAP: reads, commands, events, holds"), ("I", "Live status via ping (optional)"), ("A", "Drill into document / case")],
    "A5.3": [("C", "Views usage in SEW portal"), ("P", "Consumption API feeds portal"), ("A", "CSR sees hourly usage mashup in SCv2")],
    "A5.4": [("S", "MR, disconnection, event, BPEM data"), ("S", "CDS analytical queries (AM-R01)"), ("A", "KPI tiles for operations")],
    "A5.5": [("S", "Disconnection document history"), ("I", "Audit log per command (correlation id)"), ("P", "Sentryx command history"), ("A", "Audit report on request")],
    "A5.6": [("A", "Requests status / ping"), ("I", "Sync REST to Sentryx (10 s)"), ("P", "Endpoint status returned"), ("A", "Status shown")],
}
REF_UC = "SAP: Advanced Metering Infrastructure – Technical documentation of AMI-related use cases supported by SAP S/4HANA"
REF_HELP = "SAP Help: SAP S/4HANA 2023 – Advanced Metering Infrastructure"
REF_ES = "SAP: SAP Utilities Enterprise Services Documentation – AMI Services / Device Management AMI Services"
SAPREF = {
    "A1": [f"{REF_UC}: Use Case 1 Device Initialization (p. 1), Use Case 2 Change Technical Master Data (p. 2)", f"{REF_ES} – device management services", REF_HELP + " – Simplified Master Data Synchronization"],
    "A2": [f"{REF_UC}: Use Case 3a/3b Discrete Meter Reading (p. 3–4), Use Case 4 On Demand Read (p. 6)", f"{REF_ES} – meter reading services"],
    "A3": [f"{REF_UC}: Use Case 6a Remotely Disconnecting and Reconnecting (p. 7), 6b Manual (p. 9)", REF_HELP + " – disconnection and reconnection with AMI"],
    "A4": [f"{REF_UC}: Use Case 8 Event Management (p. 11)", REF_HELP + " – AMI event management"],
    "A5": [REF_HELP + " – monitoring and message handling", "SAP: CDS Views for SAP S/4HANA Utilities (SAP Help)"],
}


def sapref(pid):
    return SAPREF[pid.split(".")[0]]


def pkey(pid):
    a, b = pid[1:].split(".")
    return (int(a), int(b))


# ================================================================== developments
# id: (id, type, title, description, technology, complexity, legacy, owning BPD)
DEVS = {
    "AM-E01": ("AM-E01", "E", "SMDS activity stamping", "Classify each device change (creation, install, modify, remove, replace, retire) in the SMDS replication bulk message so Sentryx applies it correctly (EN-01)", "BAdI ISU_SE_DEVICESMREPLBLKRCO_ASYN + table ZAMI_SMDS_SENT", "Medium", "#3, #79", "AMI-BPD-01"),
    "AM-E02": ("AM-E02", "E", "Forward error handling for AMI inbound", "Activate FEH / PPO for replication confirmation (UDEV002), registered notification (UDEV008) and MR result bulk upload (MRDOC002) (EN-02)", "BAdI ISU_SE_FEH_EXCEPTION", "Low", "#87", "AMI-BPD-05"),
    "AM-E03": ("AM-E03", "E", "AMI device defaults and master data exchange", "Default AMS and capability group on create / replace; field control on registered notification (EN-03, EN-04)", "BAdI ISU_AMI_DM, ISU_AMI_DEVICE_MDE", "Low", "#88", "AMI-BPD-01"),
    "AM-E04": ("AM-E04", "E", "On-demand read authorisation and throttling", "Role check, AMI-active check and per-device / per-user throttling for on-demand reads (EN-05)", "BAdI ISU_AMI_ATTR_MR", "Low", "#85", "AMI-BPD-02"),
    "AM-E05": ("AM-E05", "E", "Meter reading order and result hooks", "Tag on-demand orders with requester context; NNWW plausibility annotations and estimation-streak count before standard validation (EN-06)", "BAdI ISU_AMI_MR / ISU_AMI_MR_2", "Medium", "#106, #107, #110", "AMI-BPD-02"),
    "AM-E06": ("AM-E06", "E", "Corrected reads to Sentryx", "Select billing-relevant corrections on AMI devices and trigger the result create service to Sentryx (EN-07)", "BAdI ISU_AMI_SEND_MR", "Low", "#107", "AMI-BPD-02"),
    "AM-E07": ("AM-E07", "E", "Remote disconnection eligibility and fallback", "Valve-capability, protection, notice, moratorium and hold checks; fallback routing to Clevest (EN-08)", "BAdI ISU_AMI_MANUAL_DISCONNECT / _AMISTAT", "Medium", "#84, #86, #96", "AMI-BPD-03"),
    "AM-E08": ("AM-E08", "E", "AMI event processing and BPEM mapping", "Map Sentryx event categories to IS-U event types, BPEM case rules and leak notification triggers (EN-09)", "BAdI ISU_AMI_EM_CORE; event types; BRFplus", "Medium", "#4, #89", "AMI-BPD-04"),
    "AM-I01": ("AM-I01", "I", "Device master data replication and registration", "SMDS replication bulk to Sentryx Installation API with confirmation; cancellation / retire; endpoint registered notification (AMI-01, AMI-02, AMI-03)", "Cloud Integration + API Management", "High", "#3, #9", "AMI-BPD-01"),
    "AM-I02": ("AM-I02", "I", "Daily midnight reads (MNRR) upload", "133,500 midnight register reads by 06:00 from Sentryx Billing API or SFTP into the MR result bulk service with crosswalk validation (AMI-04)", "Cloud Integration (+ SFTP adapter)", "High", "#1, #2", "AMI-BPD-02"),
    "AM-I03": ("AM-I03", "I", "Meter reading orders, results and corrected reads", "Bill-cycle MR orders and cancellations to Sentryx, order results back, corrected reads to Sentryx (AMI-05, AMI-06, AMI-11)", "Cloud Integration", "Medium", "#1, #2", "AMI-BPD-02"),
    "AM-I04": ("AM-I04", "I", "On-demand read and status query", "Synchronous on-demand read (60 s) with asynchronous result; operational ping (AMI-07, AMI-14)", "API Management + Cloud Integration", "Medium", "#81, #85", "AMI-BPD-02"),
    "AM-I05": ("AM-I05", "I", "Connection status change, results and cancellation", "Disconnect / reconnect commands to Sentryx Device Control with idempotency, result polling (60 s × 30 min), cancellation and manual valve-state notification (AMI-08, AMI-09, AMI-10, AMI-16)", "Cloud Integration (JMS, Data Store) + API Management", "High", "#5–#8, #10–#13, #84", "AMI-BPD-03"),
    "AM-I06": ("AM-I06", "I", "Leak and high-usage alerts", "Alert intake, classification (notify / case / suppress) and fan-out to SEW notification and S/4 event create in one JMS-based flow (AMI-12)", "Cloud Integration (JMS)", "Medium", "#4", "AMI-BPD-04"),
    "AM-I07": ("AM-I07", "I", "Meter and network events with storm mode", "Device and network events normalised to SAP categories, storm-mode suppression, bulk event create (AMI-13)", "Cloud Integration", "Medium", "#4", "AMI-BPD-04"),
    "AM-I08": ("AM-I08", "I", "Reconciliation extract", "Daily pull of Sentryx inventory and SAP inventory (ZAMI_RECON_SRV), compare and post discrepancies (AMI-15, reduced scope: logic in SAP)", "Cloud Integration + ABAP report", "Medium", "#80, #98", "AMI-BPD-01"),
    "AM-X01": ("AM-X01", "X", "AMI reconciliation service and report", "OData ZAMI_RECON_SRV and report ZAMI_RECON with discrepancy categories and BPEM posting", "ABAP (RAP / OData) + BPEM", "Medium", "#80, #98, #102, #103", "AMI-BPD-05"),
    "AM-X02": ("AM-X02", "X", "AMI operations cockpit", "Fiori tile set: device timeline of reads, commands, events, holds and crosswalk status; drill-down to documents and cases", "S/4 Fiori (RAP / CDS)", "Medium", "#97", "AMI-BPD-05"),
    "AM-W01": ("AM-W01", "W", "Dual approval, command hold and field fallback", "Disconnection-document workflow above threshold, command hold check before dispatch, automatic Clevest service order on final failure (EN-10)", "S/4 workflow + BAdI checks", "Medium", "#86, #89, #104, #343", "AMI-BPD-03"),
    "AM-R01": ("AM-R01", "R", "AMI KPIs and command audit analytics", "CDS analytical queries: read completeness, command success and timing, events, fallback rate, audit trail", "S/4 CDS analytical queries + Fiori", "Low", "#112", "AMI-BPD-05"),
    "AM-C01": ("AM-C01", "C", "AMI device attributes and identifier crosswalk migration", "Migrate AMS, capability group, endpoint id and POD external ids; freeze and reconcile the crosswalk; SMDS initial load (EAMISYNC)", "Migration cockpit / LSMW + EAMISYNC + reconciliation", "Medium", "#79, #88", "AMI-BPD-01"),
    "AM-C02": ("AM-C02", "C", "Open disconnection documents and command authority", "Migrate open disconnection documents / orders and holds; single command authority switch ECC → S/4 with the emergency-stop flag", "Migration + cutover procedure", "Medium", "#98, #105", "AMI-BPD-03"),
}
TYPE_NAME = {"E": "Enhancement", "I": "Interface", "X": "Extension", "W": "Workflow", "R": "Report", "C": "Conversion"}

# ================================================================== development specifications
SPEC = {
    "AM-E01": dict(trigger="REAMI_SIMPLEMDSYNC / EAMISYNC assembling the replication bulk message", inputs="Change documents on device and installation since the last send (watermark ZAMI_SMDS_SENT)",
                   logic=["Read change documents per device since the watermark", "Classify CREATION / INSTALL / MODIFY / REMOVE / REPLACE / RETIRE with agreed precedence", "Write activity to MessageHeader/BusinessScope (TypeCode ZAMI_ACTIVITY)", "Update the watermark after successful send"],
                   outputs="Activity-stamped replication message", errors="Unclassifiable change → MODIFY with log entry; Integration Suite verifies from the state diff", security="Runs in background job user", deps="Mueller answer on Installation API upsert capability (scope gate)",
                   open=["Final scope depends on Sentryx upsert capability (EN-01 decision tree)"]),
    "AM-E02": dict(trigger="Inbound processing error in UDEV002, UDEV008 or MRDOC002", inputs="Inbound message and error", logic=["CHECK_FEH_USAGE sets FEH processing for the filter combinations", "Failed items land in PPO for guided reprocessing", "Bulk continues for the remaining items"],
                   outputs="PPO orders instead of dropped bulks", errors="PPO entries worked by AMI operations", security="PPO authorisation for AMI operations role", deps="PPO configuration", open=[]),
    "AM-E03": dict(trigger="Device create / replacement; registered notification", inputs="Device category, material", logic=["Derive AMS SENTRYX and capability group from the category mapping", "Reject AMI attributes on non-AMI categories", "On registered notification set AMI status and trigger opening-read validation"],
                   outputs="SMDS-ready AMI attributes", errors="Unknown category → error message at save", security="Device management roles", deps="Capability group configuration (CDD-A01)", open=["Final category → capability group mapping"]),
    "AM-E04": dict(trigger="On-demand read request", inputs="User, device, open orders", logic=["Allow on-demand button only for authorised roles and AMI-active devices", "Block if an open on-demand order exists", "Throttle per user (10 / hour) and per device"],
                   outputs="Allowed / rejected request with message", errors="Clear message in the CSR transaction", security="Roles Z_CSR, Z_METERING, Z_BILLING", deps="AM-I04", open=["On-demand quota per role"]),
    "AM-E05": dict(trigger="MR order creation and result processing", inputs="MR order, result, device history", logic=["Order hook: tag on-demand orders with requester context", "Result hook: NNWW plausibility annotations before standard validation", "Count estimation streak; request on-demand read on the third estimate"],
                   outputs="Annotated MR results; estimation-streak actions", errors="Never override standard validation outcomes", security="Standard", deps="AM-I02, AM-I03", open=["Annotation rules R01–R16 subset for S/4"]),
    "AM-E06": dict(trigger="Meter reading correction saved", inputs="Corrected MR document", logic=["Select billing-relevant corrections on AMI devices", "Trigger SmartMeterMeterReadingDocumentERPResultCreateRequest_Out", "Never send rejected reads"],
                   outputs="Corrected reads sent to Sentryx", errors="Send failure → FEH / monitor", security="Standard", deps="AM-I03", open=[]),
    "AM-E07": dict(trigger="Disconnection / reconnection request for an advanced meter", inputs="Document, device, customer flags, calendar, holds", logic=["Check valve capability (RDM commissioned)", "Check protected customer, notice period, open arrangement, moratorium calendar", "Check command hold (tamper, mismatch, open field order)", "Route to remote or to Clevest fallback"],
                   outputs="Remote order released or fallback service order", errors="Blocked with reason on the document", security="Collections roles", deps="AM-W01; disconnection configuration", open=["Protected-customer flags and moratorium calendar"]),
    "AM-E08": dict(trigger="Inbound AMI event bulk", inputs="Event category, device, severity", logic=["Map category to IS-U event type", "Create BPEM case per rule; command hold for tamper / mismatch", "Trigger leak notification path where configured"],
                   outputs="AMI events, BPEM cases, holds", errors="Unmapped code → integration case", security="Standard", deps="AM-I06, AM-I07", open=["Final event mapping table"]),
    "AM-I01": dict(trigger="SMDS delta job (every 15 min) and initial load; Sentryx registration", inputs="Replication bulk message; registered notification", logic=["Map replication bulk to Installation API upsert", "Return confirmation per item", "Map registration webhook to RegisteredNotification_In"],
                   outputs="Sentryx meter records linked; SAP device AMI active", errors="Item errors → FEH / BPEM MD_AMI_CREATE", security="OAuth client (installation scope)", deps="AM-E01, AM-E02; Mueller API spec", open=["Sentryx Installation API contract"]),
    "AM-I02": dict(trigger="Daily 06:00 job after Sentryx export (05:30)", inputs="Midnight register reads for 133,500 meters", logic=["Fetch via Billing API bulk or SFTP", "Validate crosswalk against mapping cache; quarantine unmatched", "Split into 500-item batches; 8 parallel instances", "Bulk result create; item confirmations back"],
                   outputs="Daily reads posted by 06:30", errors="Retry 3 × 10 min; replay with duplicate check", security="OAuth read scope; SFTP key", deps="AM-E05; Mueller export capacity", open=["API vs SFTP decision (question F05)"]),
    "AM-I03": dict(trigger="MR order creation / cancellation; result; correction", inputs="MR orders and results", logic=["Bulk orders to Billing API", "Results from midnight read of due date", "Corrected reads (AM-E06) to Billing API"],
                   outputs="Bill-cycle reads; corrected Sentryx records", errors="Retry 3 ×; MR monitoring", security="OAuth", deps="AM-I02", open=[]),
    "AM-I04": dict(trigger="On-demand read request; status query", inputs="Device, endpoint, correlation id", logic=["Synchronous call (60 s) to Sentryx on-demand endpoint", "Asynchronous result within 15 min", "Ping / status query sync (10 s)"],
                   outputs="Current read or status", errors="Timeout → order open 24 h; STALE read shown with age", security="API Management quota 10 / user / hour", deps="AM-E04", open=[]),
    "AM-I05": dict(trigger="EAMIDISCSEND01 / Trigger Remote (Re)connection; cancellation; manual valve change", inputs="Connection status change request with correlation id", logic=["Idempotency store keyed by correlation id", "Call Device Control (close / open valve)", "Poll status every 60 s for 30 min or webhook", "Map to confirmation _In (status 27 or error)", "Cancellation and manual valve-state notification"],
                   outputs="Confirmed valve state in SAP", errors="Timeout → UNKNOWN, status query, BPEM; no automatic command retry", security="Separate OAuth client (device-control scope); emergency-stop flag", deps="AM-E07, AM-W01", open=["Sentryx command state model and failure codes (F04)"]),
    "AM-I06": dict(trigger="Sentryx leak / high-usage alert", inputs="Alert with meter, type, flow, duration, severity", logic=["Enrich with account and contact preference (OData)", "Classify notify / case / both / suppress", "SEW notification and S/4 event create in sequence (JMS)"],
                   outputs="Customer notification; AMI event; BPEM case", errors="At-least-once with dedupe on event id (7 days)", security="No PII beyond ids; SEW client", deps="AM-E08; SEW notification API", open=["SEW notification API contract"]),
    "AM-I07": dict(trigger="Sentryx device / network events (daily 06:00; continuous for tamper / valve)", inputs="Event batch", logic=["Normalise to SAP categories", "Storm-mode suppression per collector", "Bulk event create"],
                   outputs="AMI events and cases", errors="Unmapped code → integration case", security="OAuth", deps="AM-E08", open=["Vendor event catalogue (F06)"]),
    "AM-I08": dict(trigger="Daily 04:00", inputs="Sentryx inventory; SAP inventory", logic=["Pull Sentryx Installation / Networking APIs", "Call ZAMI_RECON_SRV", "Compare and post discrepancies"],
                   outputs="Discrepancy cases; summary report", errors="Retry; report marked incomplete", security="Read-only clients", deps="AM-X01", open=[]),
    "AM-X01": dict(trigger="Reconciliation run", inputs="Devices, POD external ids, disconnection status", logic=["Expose SAP inventory via OData", "Categorise discrepancies (unmatched, status, valve, location, retired-active)", "Post BPEM cases by category"],
                   outputs="Cases and report", errors="Logged per run", security="AMI operations", deps="AM-I08", open=[]),
    "AM-X02": dict(trigger="User opens cockpit", inputs="Device / premise", logic=["CDS views over MR documents, disconnection documents, events, BPEM", "Tile set and device timeline", "Drill-down navigation"],
                   outputs="Cockpit per device", errors="Read-only", security="Z_AMI_OPS, Z_METERING", deps="AM-R01 CDS", open=["Cockpit scope confirmation (B-5)"]),
    "AM-W01": dict(trigger="Order above threshold; order release; final remote failure", inputs="Disconnection document, holds", logic=["Start approval workflow on the document", "Check command hold before dispatch", "Create Clevest service order with AMI context on final failure"],
                   outputs="Approved / blocked orders; fallback orders", errors="Workflow escalation after [x] h", security="Approver ≠ requester", deps="AM-E07", open=["Dual-approval scope and thresholds (B07)"]),
    "AM-R01": dict(trigger="On demand / scheduled", inputs="MR documents, disconnection documents, events, BPEM, audit", logic=["CDS analytical queries per KPI", "Fiori tiles / query browser"],
                   outputs="KPI dashboards and audit report", errors="—", security="DCL by role", deps="—", open=["KPI targets"]),
    "AM-C01": dict(trigger="Mocks and cutover", inputs="ECC device AMI attributes, Sentryx export", logic=["Extract and cleanse crosswalk", "Load AMI attributes with device migration", "EAMISYNC initial load to Sentryx; reconcile 100 %"],
                   outputs="Reconciled crosswalk in S/4 and Sentryx", errors="Mismatches corrected between mocks", security="Migration user", deps="S/4 device migration", open=["Crosswalk quality today (E02)"]),
    "AM-C02": dict(trigger="Cutover weekend", inputs="Open disconnection documents, orders, holds", logic=["Freeze valve commands (emergency stop) Friday 18:00", "Migrate open documents / orders with status", "Switch command authority to S/4 and release"],
                   outputs="Open processes continue in S/4", errors="Rollback keeps ECC authority", security="Cutover roles", deps="AM-I05", open=["Treatment of orders in status 26 at freeze"]),
}

# ================================================================== SAFe backlog
EPICS = {
    "AMI-BPD-01": dict(id="AEP-01", name="One synchronised meter and endpoint master between S/4HANA and Sentryx",
                       hyp=("NNWW metering and master data teams", "must keep 133,500 meters and endpoints aligned between SAP and Sentryx", "SMDS-based device lifecycle", "standard S/4 AMI master data synchronisation", "keeps the crosswalk correct automatically and reconciles daily", "today's AMI-BR3 upload tools and manual crosswalk fixes"),
                       outcomes=["Crosswalk mismatches < 0.1 %", "No manual device uploads"], leading=["Daily reconciliation discrepancies", "Registration within 48 h of install"], mvp="SMDS delta + registration + daily reconciliation", nfr=["Delta within 15 min", "Reconciliation by 05:00"]),
    "AMI-BPD-02": dict(id="AEP-02", name="Reliable daily and billing reads from Sentryx into S/4HANA",
                       hyp=("NNWW billing and metering", "need validated reads for billing and service every morning", "MNRR and bill-cycle read path", "standard AMI meter reading services", "posts 133,500 reads by 06:30 and bills without truck rolls", "today's billing request/response files"),
                       outcomes=["Daily read completeness ≥ 98.5 % by 06:30", "Billing first-pass ≥ 97 %"], leading=["Read completeness", "Estimation streaks"], mvp="MNRR upload + bill-cycle orders", nfr=["Upload complete by 06:30", "On-demand ≤ 60 s"]),
    "AMI-BPD-03": dict(id="AEP-03", name="Safe, auditable remote disconnection and reconnection",
                       hyp=("NNWW collections and customer service", "must disconnect and reconnect remotely within policy", "standard AMI disconnection process", "dunning-driven, notice-gated, idempotent valve commands", "completes ≥ 95 % remotely within 30 minutes with full audit", "AMI-BR3 disconnection tools and status repair programs"),
                       outcomes=["Remote success ≥ 95 % within 30 min", "Truck rolls avoided"], leading=["Command success", "Fallback rate"], mvp="Disconnect + reconnect + fallback", nfr=["Median completion < 5 min", "No duplicate physical actions"]),
    "AMI-BPD-04": dict(id="AEP-04", name="Actionable leak, usage and device events",
                       hyp=("NNWW customers and metering", "need timely leak and event follow-up", "event classification and routing", "S/4 AMI Event Management with BPEM", "notifies customers and creates the right case once", "today's event file and manual service orders"),
                       outcomes=["Leak alerts acknowledged ≥ 90 % within 48 h", "No event floods in storms"], leading=["Alerts per day", "Cases per event type"], mvp="Leak alerts + tamper / comm events", nfr=["Storm mode within 15 min"]),
    "AMI-BPD-05": dict(id="AEP-05", name="Operable, observable AMI integration",
                       hyp=("NNWW AMI operations and IT", "must run and support the AMI integration", "monitoring, cockpit and KPIs", "standard monitors plus a focused cockpit", "shows every read, command and event per device", "AMI exception dashboard and performance tools"),
                       outcomes=["Integration backlog 0 at 07:00", "KPIs visible daily"], leading=["Dead-letter depth", "Command audit completeness"], mvp="Monitoring + KPIs + audit", nfr=["Alert within 15 min"]),
}
FEATURES = {"A1": ("AFE-01.1", "Device and endpoint lifecycle with SMDS"), "A2": ("AFE-02.1", "Read path from Sentryx to billing"), "A3": ("AFE-03.1", "Remote connection management"),
            "A4": ("AFE-04.1", "Event and alert routing"), "A5": ("AFE-05.1", "AMI operations and analytics")}
STORIES = {  # process -> (role, want, so that, acceptance criteria [(given, when, then)])
    "A1.1": ("metering specialist", "AMI attributes defaulted when I create a meter", "devices are SMDS-ready without manual entry", [("a Mueller RDM device category", "I create the device", "AMS SENTRYX and capability group W10 (WATER_RDM) are set, activation group W1N until commissioning")]),
    "A1.2": ("metering specialist", "installations from Clevest to reach Sentryx automatically", "the endpoint is linked to the service location", [("a completed Clevest installation", "EG31 is posted", "SMDS sends device, location and POD within 15 minutes and Sentryx confirms")]),
    "A1.3": ("metering specialist", "replacements and removals to retire the old endpoint", "Sentryx never reads a removed meter", [("a meter replacement", "EG30 full replacement is posted", "the old endpoint is retired and the new one linked in Sentryx")]),
    "A1.4": ("metering specialist", "devices to become AMI active when the endpoint registers", "reads and commands can start", [("a newly installed meter", "Sentryx sends the registered notification", "the device status is AMI active and the opening read is validated")]),
    "A1.5": ("master data analyst", "device changes synchronised by SMDS with the activity stamped", "Sentryx applies each change correctly", [("a device modified in S/4", "the SMDS job runs", "one replication message with activity MODIFY reaches Sentryx and is confirmed")]),
    "A1.6": ("AMI operations analyst", "a daily reconciliation of devices and valve states", "mismatches are fixed before they cause errors", [("a valve open in Sentryx but disconnected in SAP", "the 04:00 reconciliation runs", "a priority-1 case is created and a command hold is set")]),
    "A2.1": ("billing specialist", "all midnight reads posted by 06:30", "billing and service use validated daily reads", [("the Sentryx export at 05:30", "the 06:00 upload runs", "≥ 98.5 % of meters have a posted read by 06:30 and unmatched rows are quarantined")]),
    "A2.2": ("billing specialist", "bill-cycle orders fulfilled from the midnight read", "billing runs without field reads", [("MR orders for a portion", "the due date arrives", "each order is fulfilled with the midnight read of that date")]),
    "A2.3": ("metering specialist", "implausible reads routed to monitoring with NNWW annotations", "I correct only real exceptions", [("an implausible read", "the result is posted", "it appears in MR monitoring with the NNWW annotation and a BPEM case")]),
    "A2.4": ("CSR", "a current meter read on demand", "I can answer the customer in the same call", [("an AMI-active device", "I request an on-demand read", "the read is shown within 60 seconds or I am told it will follow")]),
    "A2.5": ("billing specialist", "corrected reads sent to Sentryx", "both systems hold the same billing read", [("a billing-relevant correction", "I save it", "the corrected read is sent to Sentryx and confirmed")]),
    "A2.6": ("metering specialist", "estimation streaks trigger an on-demand read", "long estimation periods are avoided", [("a third consecutive estimate", "billing estimates the read", "an on-demand read is requested automatically")]),
    "A3.1": ("collections specialist", "non-payment disconnects executed remotely within policy", "no truck roll is needed", [("an eligible released order", "EAMIDISCSEND01 runs", "the valve is closed and the order moves to status 27 with the confirmation time")]),
    "A3.2": ("collections specialist", "the notice work item to gate the disconnect", "customers are always informed first", [("a disconnection order", "the notification work item is not completed", "the order is not sent to Sentryx")]),
    "A3.3": ("CSR", "service reconnected remotely after payment", "the customer has water again quickly", [("a paid disconnected account", "the reconnection is triggered", "the valve opens and the document completes with the reconnection charge")]),
    "A3.4": ("CSR", "move-out final read and move-in reconnect handled automatically", "moves need no field visit", [("a move-in on a disconnected AMI premise", "the move-in is saved", "a reconnect and a move-in read are executed")]),
    "A3.5": ("collections specialist", "orders rescheduled or cancelled safely", "weather and payments are respected", [("a payment before execution", "the order is cancelled", "no valve action happens, or an immediate reconnect follows if already executed")]),
    "A3.6": ("field dispatcher", "failed remote commands to become Clevest orders", "customers are never left in an unknown state", [("a disconnect that failed after one retry", "the retry fails", "a service order with AMI context is sent to Clevest")]),
    "A3.7": ("AMI supervisor", "dual approval, command holds and an emergency stop", "valve commands stay under control", [("the emergency-stop flag set", "a command is sent", "Integration Suite blocks it with a clear message")]),
    "A4.1": ("CSR", "leak alerts to notify customers and create cases", "leaks are fixed early", [("a continuous-flow alert over 72 hours", "the alert arrives", "the customer is notified via SEW and a LEAK_FOLLOWUP case is created")]),
    "A4.2": ("CSR", "high-usage alerts with suppression rules", "customers get relevant notices only", [("an irrigation account", "a seasonal high-usage alert arrives", "it is suppressed")]),
    "A4.3": ("metering specialist", "device events mapped to actions", "tamper and comm loss are handled", [("a tamper event", "it is processed", "a revenue-protection case and a command hold are created")]),
    "A4.4": ("AMI operations analyst", "storm mode for mass communication loss", "I get one case per collector, not thousands", [("200 comm-loss events from one collector", "they arrive within 15 minutes", "one summary case is created")]),
    "A4.5": ("AMI operations analyst", "unsolicited valve changes detected", "valve state in SAP is always true", [("a valve state change without SAP command", "it is detected", "a reconciliation case and command hold are created")]),
    "A5.1": ("AMI operations analyst", "one place to monitor and reprocess AMI messages", "nothing is silently lost", [("a failed inbound item", "FEH is active", "the item appears in PPO for reprocessing")]),
    "A5.2": ("AMI operations analyst", "a cockpit per device", "I see reads, commands, events and holds together", [("a device with recent commands", "I open the cockpit", "reads, commands, events and holds are shown on one timeline")]),
    "A5.3": ("customer", "my hourly usage and alerts in the portal", "I can manage my water use", [("a linked portal account", "I open usage", "hourly and daily usage from Sentryx is shown")]),
    "A5.4": ("AMI supervisor", "daily AMI KPIs", "I steer the operation", [("yesterday's activity", "I open the KPI tiles", "read completeness, command success and fallback rate are shown")]),
    "A5.5": ("auditor", "a complete audit trail per valve command", "disputes and regulators can be answered", [("a completed disconnect", "I run the audit report", "requester, reason, command id, timestamps and valve state are shown")]),
    "A5.6": ("AMI operations analyst", "a status query on any endpoint", "I can diagnose issues quickly", [("an endpoint", "I request a ping", "status and last communication are returned within 10 seconds")]),
}
ENABLER_AC = {d: [(f"the {DEVS[d][2][0].lower() + DEVS[d][2][1:]} built", "the FS test cases run in QAS", "all pass and the TDD unit tests are green")] for d in DEVS}
DOD_STORY = ["Acceptance criteria met in QAS", "Configuration documented (CDD)", "Unit and FS tests passed", "Demonstrated in the sprint review", "No open P1 / P2 defects"]


def gwt(ac):
    return "; ".join(f"Given {g}, when {w}, then {t}" for g, w, t in ac)


def hyp_text(h):
    return f"For {h[0]} who {h[1]}, the {h[2]} is a {h[3]} that {h[4]}. Unlike {h[5]}, it is standard SAP."


def build_backlog():
    out = {}
    for b in CONS:
        bid = b[0]
        e = EPICS[bid]
        stories, n = [], 0
        feats = []
        for c in b[2]:
            fid, fname = FEATURES[c]
            feats.append(dict(id=fid, name=fname, type="Business", chapter=c))
            for pid in CH[c][4]:
                n += 1
                role, want, so, ac = STORIES[pid]
                stories.append(dict(id=f"AST-{bid[-2:]}.{n:03d}", feature=fid, type="User story", ref=pid, text=f"As a {role}, I want {want} so that {so}.", ac=ac))
        en_id = f"AEN-{bid[-2:]}"
        feats.append(dict(id=en_id, name=f"{b[1]} – developments", type="Enabler", chapter="—"))
        for d in sorted(x for x in DEVS if DEVS[x][7] == bid):
            n += 1
            stories.append(dict(id=f"AST-{bid[-2:]}.{n:03d}", feature=en_id, type="Enabler story", ref=d, text=f"As the solution team, we need the {DEVS[d][2][0].lower() + DEVS[d][2][1:]} ({d}) so that {DEVS[d][3][0].lower() + DEVS[d][3][1:]}.", ac=ENABLER_AC[d]))
        out[bid] = dict(epic_id=e["id"], epic=e, features=feats, stories=stories)
    return out


# ================================================================== workshops and questionnaires
WS = {
    "AMI-BPD-01": [("Device and endpoint lifecycle end to end", "Fit-to-standard demo", "A1.1, A1.2, A1.3, A1.4", "3 h", "Metering & AMI, Field Services, IT, Mueller"),
                   ("SMDS master data synchronisation and crosswalk", "Design", "A1.5, A1.6", "2 h", "Metering & AMI, IT, Mueller"),
                   ("AMI-BPD-01 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver")],
    "AMI-BPD-02": [("Daily midnight reads and bill-cycle reads", "Fit-to-standard demo", "A2.1, A2.2, A2.6", "3 h", "Metering & AMI, Billing, IT, Mueller"),
                   ("Validation, on-demand and corrected reads", "Design", "A2.3, A2.4, A2.5", "2 h", "Metering & AMI, Billing, Customer Service"),
                   ("AMI-BPD-02 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver")],
    "AMI-BPD-03": [("Remote disconnect policy, notice and approvals", "Fit-to-standard demo + design", "A3.1, A3.2, A3.7", "3 h", "Credit & Collections, Customer Service, Legal / Compliance"),
                   ("Reconnect, moves, rescheduling and cancellation", "Design", "A3.3, A3.4, A3.5", "2 h", "Credit & Collections, Customer Service, Metering & AMI"),
                   ("Remote failure fallback to Clevest", "Design", "A3.6", "1.5 h", "Field Services, Credit & Collections, Clevest admin"),
                   ("AMI-BPD-03 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver")],
    "AMI-BPD-04": [("Leak and high-usage alerts", "Fit-to-standard demo + design", "A4.1, A4.2", "2 h", "Metering & AMI, Customer Service, Communications, SEW"),
                   ("Meter and network events, storm mode, valve mismatch", "Design", "A4.3, A4.4, A4.5", "2 h", "Metering & AMI, IT, Mueller"),
                   ("AMI-BPD-04 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver")],
    "AMI-BPD-05": [("Integration operations and monitoring", "Design", "A5.1, A5.6", "2 h", "IT, Metering & AMI, Mueller"),
                   ("AMI cockpit, KPIs and customer usage", "Fit-to-standard demo + design", "A5.2, A5.3, A5.4", "2 h", "Metering & AMI, Customer Service, IT"),
                   ("Security, roles and command audit", "Design", "A5.5", "1.5 h", "IT, Credit & Collections, Legal / Compliance"),
                   ("AMI-BPD-05 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver")],
}
QMAP = {  # bpd -> list per non-playback workshop of questionnaire ids (AMI discovery questionnaire)
    "AMI-BPD-01": [["E01", "E03", "E05", "A06"], ["E02", "A01", "A02", "A10", "F10"]],
    "AMI-BPD-02": [["C01", "C02", "C03", "C05", "C09", "F05"], ["C04", "C06", "C07", "C08", "C10", "F09"]],
    "AMI-BPD-03": [["B01", "B02", "B03", "B05", "B07", "B10", "D08", "D13"], ["B04", "B08", "B11", "B12"], ["B06", "B09", "E04", "F04", "D11"]],
    "AMI-BPD-04": [["D01", "D02", "D06", "D07", "E10"], ["D03", "D04", "D05", "F06", "F11"]],
    "AMI-BPD-05": [["A03", "A04", "A07", "A08", "A09", "F01", "F02", "F03", "F07", "D12"], ["A05", "E06", "E07", "E08", "E09", "F08", "D10"], ["E11", "E12", "F12", "D14"]],
}


def load_questions():
    """Read question texts (A01…F12) from the NNWW AMI discovery questionnaire."""
    import docx
    q = {}
    try:
        d = docx.Document(QUESTIONNAIRE)
        for t in d.tables:
            for r in t.rows[1:]:
                cells = [c.text.strip() for c in r.cells]
                if len(cells) >= 2 and re.fullmatch(r"[A-F]\d\d", cells[0]):
                    q[cells[0]] = cells[1]
    except Exception as e:
        print("WARNING: AMI discovery questionnaire not loaded:", e)
    if not q:
        print("WARNING: no discovery questions loaded from", QUESTIONNAIRE)
    return q


QTEXT = load_questions()

# ================================================================== build plan (iterations 1–10 = sprints 6–15; 5 and 10 are IP)
TEAMS = ["AMI S/4 team", "AMI Integration", "Data migration", "Platform"]
VELOCITY = {"AMI S/4 team": 40, "AMI Integration": 32, "Data migration": 24, "Platform": 24}
PLAN = {  # dev: (start iteration, end iteration, team, (config, ABAP, integration, Fiori / CDS, unit test, FUT + docs), contingent)
    "AM-E03": (1, 1, "AMI S/4 team", (1, 2, 0, 0, 1, 1), False), "AM-E02": (1, 1, "AMI S/4 team", (1, 1, 0, 0, 1, 0), False),
    "AM-E01": (1, 3, "AMI S/4 team", (1, 4, 0, 0, 1, 1), False), "AM-I01": (1, 4, "AMI Integration", (2, 1, 14, 0, 4, 3), False),
    "AM-E05": (2, 3, "AMI S/4 team", (1, 3, 0, 0, 1, 1), False), "AM-I02": (2, 4, "AMI Integration", (1, 1, 14, 0, 4, 3), False),
    "AM-I03": (3, 4, "AMI Integration", (1, 1, 9, 0, 3, 2), False), "AM-E06": (4, 4, "AMI S/4 team", (0, 2, 0, 0, 1, 1), False),
    "AM-X01": (3, 4, "AMI S/4 team", (1, 6, 2, 0, 2, 2), False),
    "AM-E04": (6, 6, "AMI S/4 team", (1, 1, 0, 0, 1, 1), False), "AM-I04": (6, 7, "AMI Integration", (1, 1, 8, 0, 3, 2), False),
    "AM-E07": (6, 8, "AMI S/4 team", (1, 2, 0, 0, 1, 1), False), "AM-I05": (6, 9, "AMI Integration", (2, 2, 18, 0, 5, 4), False),
    "AM-E08": (6, 7, "AMI S/4 team", (1, 3, 0, 0, 1, 1), False), "AM-I08": (6, 7, "AMI Integration", (1, 2, 6, 0, 2, 2), False),
    "AM-W01": (6, 9, "AMI S/4 team", (2, 6, 0, 0, 2, 2), False), "AM-I06": (6, 8, "AMI Integration", (1, 1, 9, 0, 3, 2), False),
    "AM-I07": (8, 9, "AMI Integration", (1, 1, 10, 0, 3, 2), False), "AM-X02": (8, 9, "AMI S/4 team", (1, 6, 0, 6, 2, 2), False),
    "AM-R01": (8, 9, "AMI S/4 team", (1, 3, 0, 3, 1, 1), False), "AM-C01": (6, 7, "Data migration", (2, 8, 2, 0, 2, 2), False),
    "AM-C02": (7, 9, "Data migration", (2, 6, 0, 0, 2, 2), False),
}
assert sorted(PLAN) == sorted(DEVS)
IT2S = lambda i: 5 + i
BLOCKING = [
    ("AM-E01 / AM-I01", "Sentryx Installation API contract and upsert capability (F01, F10)", "Iteration 1.1"),
    ("AM-I02", "MNRR delivery via API or SFTP; capacity for 133,500 reads in 30 min (F05)", "Iteration 1.2"),
    ("AM-E05", "Validation annotation rules and estimation-streak threshold (C04, C07)", "Iteration 1.2"),
    ("AM-I05 / AM-E07", "Sentryx command state model and failure codes (F04); valve policy (B01–B07)", "Iteration 2.1"),
    ("AM-W01", "Dual-approval scope, thresholds and approvers (B07)", "Iteration 2.2"),
    ("AM-I06 / AM-I07", "Vendor event catalogue (F06); SEW notification API; leak ownership (D02)", "Iteration 2.2"),
    ("AM-C01 / AM-C02", "Crosswalk quality (E02); treatment of orders in status 26 at freeze", "Iteration 2.1"),
]
RUNWAY = [
    ("ARW-01", "Integration Suite AMI package, Cloud Connector, OAuth clients for Sentryx sandbox", "AMI Integration", 8, [1, 2]),
    ("ARW-02", "S/4 AMI business functions ISU_AMI_1–5, notes 2347977 / 2470694 / 2431672 / 2455319, SOAMANAGER logical ports", "AMI S/4 team", 10, [1, 2]),
    ("ARW-03", "Sentryx sandbox tenant with test meters and command simulation (F07)", "AMI Integration", 5, [1]),
]

# ================================================================== end-to-end scenarios (AMI)
E2E = [
    ("AE2E-01", "New meter installation with endpoint registration", "AMI-BPD-01", "S/4, Clevest, Integration Suite, Sentryx", "Clevest install → EG31 → SMDS replication → Sentryx confirmation → registered notification → AMI active", "Critical"),
    ("AE2E-02", "Meter exchange with final and opening read", "AMI-BPD-01, AMI-BPD-02", "S/4, Clevest, Sentryx", "On-demand final read → EG30 → old endpoint retired → new endpoint registered → opening read", "Critical"),
    ("AE2E-03", "Daily MNRR upload and bill-cycle billing", "AMI-BPD-02", "Sentryx, Integration Suite, S/4", "05:30 export → 06:00 upload → validation → MR orders fulfilled → billing", "Critical"),
    ("AE2E-04", "On-demand read requested by a CSR in SCv2", "AMI-BPD-02", "SCv2, S/4, Integration Suite, Sentryx", "CSR request → ISU_AMI_ATTR_MR check → sync call → read shown ≤ 60 s", "High"),
    ("AE2E-05", "Corrected read sent to Sentryx", "AMI-BPD-02", "S/4, Integration Suite, Sentryx", "Correction → ISU_AMI_SEND_MR → result create → Sentryx updated", "Medium"),
    ("AE2E-06", "Non-payment remote disconnect with notice", "AMI-BPD-03", "S/4, Integration Suite, Sentryx", "Dunning → document + work item → release → EAMIDISCSEND01 → valve closed → status 27", "Critical"),
    ("AE2E-07", "Payment and remote reconnect", "AMI-BPD-03", "S/4, Integration Suite, Sentryx", "Payment → reconnection order → reconnect command → valve open → document 99", "Critical"),
    ("AE2E-08", "Move-out vacancy disconnect and move-in reconnect", "AMI-BPD-03, AMI-BPD-02", "SCv2, S/4, Sentryx", "Move-out final read → vacancy disconnect → move-in → reconnect + read", "High"),
    ("AE2E-09", "Remote failure fallback to Clevest", "AMI-BPD-03", "S/4, Sentryx, Clevest", "Command failed → retry → service order with AMI context → Clevest completion → Sentryx state updated", "Critical"),
    ("AE2E-10", "Dual approval and emergency stop", "AMI-BPD-03, AMI-BPD-05", "S/4, Integration Suite", "Order above threshold → approval → emergency stop blocks send → release", "High"),
    ("AE2E-11", "Leak alert to customer and case", "AMI-BPD-04", "Sentryx, Integration Suite, SEW, S/4", "Continuous flow → classification → SEW notification → AMI event → BPEM case → clear event closes", "High"),
    ("AE2E-12", "Tamper event with command hold", "AMI-BPD-04, AMI-BPD-03", "Sentryx, Integration Suite, S/4", "Tamper event → revenue-protection case → command hold → disconnect blocked", "High"),
    ("AE2E-13", "Storm mode mass communication loss", "AMI-BPD-04, AMI-BPD-05", "Sentryx, Integration Suite, S/4", "Collector outage → storm detection → one summary case", "Medium"),
    ("AE2E-14", "Daily reconciliation with valve mismatch", "AMI-BPD-01, AMI-BPD-05", "Sentryx, Integration Suite, S/4", "04:00 pulls → compare → priority-1 case → hold → resolved", "High"),
]

# ================================================================== configuration guide sections (CDDs)
CONFIG = [  # (cdd id, title, areas, team, [(activity, where, setting, reference)])
    ("CDD-A01", "AMI Foundation and Advanced Metering System", ["Device Management (DM)", "Technical"], "AMI S/4 team", [
        ("Activate AMI business functions", "SFW5", "ISU_AMI_1, ISU_AMI_2, ISU_AMI_3, ISU_AMI_4, ISU_AMI_5 (SMDS)", REF_HELP),
        ("Implement SAP notes for AMI SMDS", "SNOTE", "2347977; 2470694 (cancellation); 2431672; 2455319", "SAP notes"),
        ("Define advanced metering system", "SPRO › SAP Utilities › Advanced Metering Infrastructure › Basic Settings › Define Advanced Metering Systems", "AMS SENTRYX – Mueller Sentryx via Integration Suite; communication channel web service", REF_UC + ", Use Case 1"),
        ("Define AMI capability groups", "SPRO › … › Define AMI Capability Groups", "WATER_RDM: remote read, remote disconnect / reconnect, on-demand read, events; WATER_RD: without valve; WATER_CELL: cellular node", REF_HELP),
        ("Device category AMI attributes", "SPRO › Device Management › Device Categories", "Mueller RDM categories → WATER_RDM; encoded meters with node → WATER_RD; cellular → WATER_CELL; AMI-capable flag", REF_HELP),
        ("Number ranges", "SPRO › … › Number Ranges", "AMI events ISU_AMIEVT; AMI messages – standard", REF_HELP)]),
    ("CDD-A02", "Device Management and Master Data Synchronization", ["Device Management (DM)", "Technical"], "AMI S/4 team", [
        ("Activate SMDS switch", "SPRO › … › Simplified Master Data Synchronization", "Switch on; trigger table TEAMI_SMDSTRIGG active for device, installation, POD", REF_HELP + " – SMDS"),
        ("Schedule SMDS delta job", "SM36", "REAMI_SIMPLEMDSYNC every 15 minutes; initial load EAMISYNC for rollout", REF_HELP),
        ("POD external id", "SPRO › … › Point of Delivery", "External id type for Sentryx service-location reference; populated for every installation", REF_ES),
        ("FEH / PPO for device services", "SPRO › Cross-Application › Processes and Tools for Enterprise Applications › FEH", "UDEV002, UDEV008 with PPO; reprocessing role AMI operations", REF_ES),
        ("BAdI implementations", "SE19", "ISU_AMI_DM, ISU_AMI_DEVICE_MDE, ISU_SE_DEVICESMREPLBLKRCO_ASYN (AM-E03, AM-E01)", "SAP BAdI documentation")]),
    ("CDD-A03", "AMI Meter Reading", ["Billing (BI)", "Device Management (DM)"], "AMI S/4 team", [
        ("MR order sending for AMI devices", "SPRO › … › Meter Reading › AMI Meter Reading", "Send MR orders for AMI devices to AMS SENTRYX; bulk create", REF_UC + ", Use Case 3a"),
        ("Result upload", "SPRO › … › AMI Meter Reading", "Result upload via bulk create / change services; reason 'periodic AMI read'", REF_UC + ", Use Case 3b"),
        ("On-demand read reasons and timeout", "SPRO › … › AMI Meter Reading", "Reasons 'CSR request', 'move-out final read'; timeout 60 s sync then asynchronous (15 min device timeout)", REF_UC + ", Use Case 4"),
        ("Validation and estimation", "SPRO › Device Management › Meter Reading › Validation / Estimation", "Standard plausibility; estimation after policy days; NNWW annotations in ISU_AMI_MR_2", REF_HELP),
        ("FEH for MR results", "FEH customizing", "MRDOC002 with PPO", REF_ES)]),
    ("CDD-A04", "AMI Disconnection and Reconnection", ["Contract Account Receivables (FICA)", "Device Management (DM)", "Customer Service (CS)"], "AMI S/4 team", [
        ("Disconnection reasons for remote execution", "SPRO › Device Management › Disconnection / Reconnection", "DUNN (non-payment), MOVEOUT, CUSTREQ, EMERG, MAINT; automatic remote execution when valve-capable", REF_UC + ", Use Case 6a"),
        ("Work item categories", "SPRO › … › Disconnection", "'Notification required' for DUNN; worklist for notification specialists", REF_HELP),
        ("Dunning activity for advanced meters", "SPRO › FI-CA › Dunning › Dunning Activities", "Create disconnection document and order 1:1 per meter", REF_HELP),
        ("Mass activity variants", "EAMIDISCSEND01 / EAMIDISCRESCH01", "Daily send after notice period; package size by Mueller quota; reconnect priority", REF_HELP),
        ("Reconnection charge", "SPRO › … › Charges", "Reconnection fee from the charge tab configuration", REF_HELP),
        ("BAdI implementations", "SE19", "ISU_AMI_MANUAL_DISCONNECT / _AMISTAT (AM-E07); workflow AM-W01", "SAP BAdI documentation")]),
    ("CDD-A05", "AMI Event Management and BPEM", ["Customer Service (CS)", "Device Management (DM)"], "AMI S/4 team", [
        ("Event types and categories", "SPRO › … › AMI Event Management", "LEAK, HIGHUSE, COMM, TAMPER, HEALTH, VALVE, DATAQ mapped from Sentryx codes", REF_UC + ", Use Case 8"),
        ("Event rules", "BRFplus / Event Management", "Case, on-demand read, command hold or service order per category", REF_HELP),
        ("BPEM case categories", "SPRO › Cross-Application › BPEM", "LEAK_FOLLOWUP, MD_AMI_CREATE, AMI_NOT_REGISTERED, RECON_VALVE, TAMPER_RP, STORM_SUMMARY", REF_HELP),
        ("Processing chunk", "ISU_AMI_EM_CORE", "Chunk size with storm mode (AM-E08)", "SAP BAdI documentation")]),
    ("CDD-A06", "AMI Integration", ["Technical", "Basis"], "AMI Integration", [
        ("Logical ports", "SOAMANAGER", "All AMI outbound services → Integration Suite endpoints; inbound via Cloud Connector", REF_ES),
        ("Integration Suite package", "Cloud Integration", "Package NNWW AMI: iFlows per interface; JMS queues per asynchronous leg; Data Store idempotency (90 days)", "SAP Integration Suite documentation"),
        ("API Management", "API Management", "Proxies for Sentryx APIs: OAuth client credentials, quota, spike arrest, JSON threat protection", "SAP Integration Suite documentation"),
        ("Security material", "Cloud Integration › Security", "Separate OAuth clients: read and device-control scopes; certificates; quarterly rotation", "Security design"),
        ("Emergency-stop flag", "Cloud Integration externalised parameter", "Global flag blocks valve commands (503 to SAP)", "E2E design §11")]),
    ("CDD-A07", "AMI Monitoring, Security and Analytics", ["Technical", "Customer Service (CS)"], "AMI S/4 team", [
        ("Business roles", "PFCG", "Z_AMI_OPS, Z_AMI_SUPERVISOR, Z_MD_AMI; collections release; CSR on-demand", "Security design"),
        ("AMI monitors", "EAMIMON01, EAMIDISCMON01", "Operations variants with correlation id columns (ISU_AMI_LOG_MONITORING)", REF_HELP),
        ("CDS analytical queries", "ADT / Fiori", "Read completeness, command success, events, fallback, audit (AM-R01)", "SAP CDS documentation"),
        ("Audit retention", "Archiving", "Disconnection documents standard; AMI events 25 months; command audit 7 years", "E2E design §12")]),
]

# ================================================================== security roles (AMI)
ROLES = [
    ("Z_AMI_OPS", "AMI operations analyst", "AMI operations / NNWW IT", "Monitors, PPO, reconciliation, cockpit, ping; no billing or collections postings", "[x]"),
    ("Z_AMI_SUPERVISOR", "AMI supervisor", "Metering / collections supervisors", "Dual approval, emergency stop, command hold release", "[x]"),
    ("Z_MD_AMI", "AMI master data analyst", "Metering master data team", "Device create / change, AMI attributes, SMDS monitor", "[x]"),
    ("Z_METERING", "Metering & AMI specialist", "Metering team", "MR validation, on-demand reads, event cases", "[x]"),
    ("Z_COLLECTIONS", "Credit & collections specialist", "Collections team", "Disconnection documents, notification work items, release, reconnect", "[x]"),
    ("Z_CSR", "Customer service representative", "Contact centre (SCv2)", "On-demand read and AMI status from SCv2; no valve commands", "[x]"),
    ("Z_AMI_INTEGRATION", "AMI integration administrator", "NNWW IT / integrator support", "Integration Suite AMI package, security material; no business data", "[2–3]"),
]
TRAIN = [  # module id, title, hours, roles, processes, objectives
    ("AM00", "AMI overview: two-tier model, Sentryx and S/4 roles", 1.0, ["Z_AMI_OPS", "Z_AMI_SUPERVISOR", "Z_MD_AMI", "Z_METERING", "Z_COLLECTIONS", "Z_CSR"], [], ["Explain the two-tier AMI model", "Know which system owns which data"]),
    ("AM01", "Device and endpoint lifecycle with SMDS", 2.5, ["Z_MD_AMI", "Z_METERING", "Z_AMI_OPS"], ["A1.1", "A1.2", "A1.3", "A1.4", "A1.5"], ["Create and install AMI devices", "Monitor SMDS and registration"]),
    ("AM02", "Meter reading, validation and on-demand reads", 2.5, ["Z_METERING", "Z_MD_AMI"], ["A2.1", "A2.2", "A2.3", "A2.4", "A2.5", "A2.6"], ["Work MR monitoring and BPEM", "Request on-demand reads"]),
    ("AM03", "Remote disconnection and reconnection", 3.0, ["Z_COLLECTIONS", "Z_AMI_SUPERVISOR"], ["A3.1", "A3.2", "A3.3", "A3.5", "A3.7"], ["Process notification work items and release", "Reconnect after payment; reschedule"]),
    ("AM04", "Moves and field fallback with AMI", 1.5, ["Z_COLLECTIONS", "Z_METERING", "Z_CSR"], ["A3.4", "A3.6"], ["Understand move valve actions", "Follow a fallback order"]),
    ("AM05", "Events, leaks and alerts", 2.0, ["Z_METERING", "Z_CSR", "Z_AMI_OPS"], ["A4.1", "A4.2", "A4.3", "A4.4", "A4.5"], ["Work leak and tamper cases", "Recognise storm mode"]),
    ("AM06", "AMI operations: monitoring, PPO, reconciliation, cockpit", 3.0, ["Z_AMI_OPS", "Z_AMI_SUPERVISOR"], ["A1.6", "A5.1", "A5.2", "A5.6"], ["Reprocess failed messages", "Resolve reconciliation cases"]),
    ("AM07", "KPIs, audit and emergency stop", 1.5, ["Z_AMI_SUPERVISOR", "Z_AMI_OPS"], ["A5.4", "A5.5", "A3.7"], ["Read KPIs", "Run the audit report; use the emergency stop"]),
    ("AM08", "AMI in the contact centre (SCv2)", 1.0, ["Z_CSR"], ["A2.4", "A5.3"], ["Request an on-demand read from SCv2", "Explain usage and alerts to customers"]),
]
AUD = [("Z_AMI_OPS", "AMI operations", 4, 22), ("Z_AMI_SUPERVISOR", "AMI supervisor", 3, 22), ("Z_MD_AMI", "AMI master data", 3, 22), ("Z_METERING", "Metering", 6, 23), ("Z_COLLECTIONS", "Collections", 6, 23), ("Z_CSR", "CSR (AMI module only)", 28, 23)]

# ================================================================== data migration (AMI)
MIG = [  # id, object, source, target, method, volume, note
    ("AM01", "Device AMI attributes (AMS, capability group, endpoint id)", "ECC IS-U device", "S/4 device AMI attributes", "With S/4 conversion + AM-C01 correction", "≈133,500 devices", "Crosswalk freeze at T-7"),
    ("AM02", "Identifier crosswalk (serial, device, endpoint, POD external id)", "ECC + Sentryx export", "S/4 + Sentryx", "Reconcile and correct (AM-C01)", "≈133,500", "100 % match target"),
    ("AM03", "SMDS initial synchronisation", "S/4", "Sentryx", "EAMISYNC initial load", "≈133,500", "Replaces the Sentryx built-in sync"),
    ("AM04", "Open disconnection documents and orders", "ECC IS-U", "S/4", "Conversion + AM-C02 status check", "[x] open documents", "No orders in status 26 at freeze"),
    ("AM05", "Command holds and protected-customer flags", "ECC / custom tables", "S/4 extension fields", "AM-C02", "[x]", "Protected flags mandatory"),
    ("AM06", "AMI event and command history", "Sentryx", "Stays in Sentryx", "Not migrated", "—", "Available via Sentryx APIs"),
    ("AM07", "Hourly interval data", "Sentryx", "Stays in Sentryx (decision D3)", "Not migrated", "3.2 M / day", "Never loaded to SAP"),
    ("AM08", "AMI-BR3 custom tables and programs", "ECC", "Retired", "Not migrated", "—", "Replaced by standard AMI services"),
]
RECON = [("Crosswalk match", "S/4 devices vs Sentryx meters by serial / endpoint / POD", "100 %"), ("Valve state", "S/4 disconnection status vs Sentryx valve state", "100 %"),
         ("Open documents", "ECC vs S/4 open disconnection documents by status", "100 %"), ("SMDS confirmations", "Initial load confirmations without error", "≥ 99.9 %; errors resolved")]

# ================================================================== cutover (AMI track in the combined weekend)
CUTOVER = [  # phase, day offset (go-live Monday = 0), time, task, system, owner, duration, check
    ("Preparation", -42, "—", "Sentryx production OAuth clients, allow-lists and Integration Suite PRD AMI package deployed (disabled)", "Integration Suite / Sentryx", "AMI integration lead", "[x] d", "Connectivity test to Sentryx PRD"),
    ("Preparation", -28, "—", "Mock 3 with AMI: SMDS initial load, crosswalk reconciliation, command test on test meters", "All", "AMI lead", "[x] d", "Crosswalk 100 %; test commands OK"),
    ("Preparation", -21, "—", "Mueller confirms go-live window; switch-off plan for the built-in Sentryx–ECC integration (F10)", "Sentryx", "AMI lead", "—", "Written confirmation"),
    ("Freeze", -7, "—", "Crosswalk freeze: no device changes except emergencies; final reconciliation", "ECC / Sentryx", "Metering master data", "—", "Reconciliation 100 %"),
    ("Freeze", -5, "—", "Disconnection orders in status 26 worked off; no new non-payment disconnects scheduled for Fri–Sun", "ECC", "Collections", "—", "Zero orders in status 26"),
    ("Cutover weekend", -3, "17:30", "Emergency-stop flag set; ECC AMI jobs (send, MR orders, events) stopped", "Integration Suite / ECC", "AMI integration lead", "0.5 h", "No valve commands possible"),
    ("Cutover weekend", -2, "—", "After S/4 hand-over: AMI business functions, logical ports and SMDS switch verified in S/4 PRD", "S/4", "AMI S/4 lead", "[x] h", "Checklist"),
    ("Cutover weekend", -2, "—", "Open disconnection documents and holds migrated and verified (AM-C02)", "S/4", "Data migration lead", "[x] h", "Counts reconciled"),
    ("Cutover weekend", -2, "—", "SMDS initial synchronisation / delta check against Sentryx (AM-C01)", "S/4 → Sentryx", "AMI integration lead", "[x] h", "Confirmations without error"),
    ("Cutover weekend", -1, "08:00", "iFlows re-pointed from ECC to S/4 PRD endpoints; built-in Sentryx–ECC integration switched off", "Integration Suite / Sentryx", "AMI integration lead", "1 h", "Test message per interface"),
    ("Cutover weekend", -1, "11:00", "Command authority switched to S/4; test disconnect / reconnect on two test meters", "S/4 / Sentryx", "AMI lead", "1 h", "Both commands confirmed"),
    ("Cutover weekend", -1, "15:00", "AMI go-live decision within CP4; emergency-stop flag released", "—", "Steering committee", "0.5 h", "Decision minutes"),
    ("Go-live", 0, "06:00", "First MNRR upload into S/4 PRD", "Sentryx → S/4", "AMI operations", "0.5 h", "≥ 98.5 % posted by 06:30"),
    ("Go-live", 0, "08:00", "EAMIDISCSEND01 and event jobs re-activated; reconnect backlog prioritised", "S/4", "Collections / AMI operations", "—", "Queues empty by noon"),
    ("Stabilisation", 1, "—", "Daily AMI KPI review: read completeness, command success, reconciliation", "S/4", "AMI supervisor", "—", "KPIs within target"),
    ("Stabilisation", 14, "—", "First bill cycle on AMI reads fully checked; parallel validation closed", "S/4", "Billing lead", "—", "Billing first-pass ≥ 97 %"),
]

# ================================================================== process impact (ECC today vs S/4HANA with SAP AMI)
from nnww_ami_impact import *  # noqa: E402,F401,F403
LANES.update(IMPACT_LANES)
QTEXT.update(IMPACT_Q)
CUTOVER = sorted(CUTOVER + IMPACT_CUTOVER, key=lambda t: (t[1], "00:00" if t[2] == "—" else t[2]))

# ================================================================== v1.1 alignment with the SAP standard AMI reference library
import sys as _sys
import nnww_ami_sap_alignment as _AL
_AL.apply(_sys.modules[__name__])
