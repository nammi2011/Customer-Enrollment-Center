# -*- coding: utf-8 -*-
"""NNWW AMI – process impact: ECC device management today (no SAP AMI framework) vs S/4HANA Utilities with SAP AMI
integration. Imported by nnww_ami_master (extends LANES, QTEXT, CUTOVER).

As-is comes from the RICEFW Disposition Register (legacy AMI objects) and the discovery material and is confirmed with
NNWW in the impact workshop (questions I01–I12). ECC today does not use the SAP AMI framework: Sentryx is connected
through custom programs (AMI-BR3 tools, Sentryx billing request / response programs) around standard IS-U device
management.
"""
IMPACT_LANES = {"E": "ECC IS-U (today)", "X": "Custom AMI layer (today)"}

IMPACT_AREAS = [
    dict(id="IA1", name="Device master data creation and installation", bpd="AMI-BPD-01", procs=["A1.1", "A1.2", "A1.3", "A1.4", "A1.5", "A1.6"],
         asis=[("A", "Create device (EG01 / IQ01) or mass upload with custom programs (#320, #321)"), ("F", "Clevest installs meter and node"),
               ("E", "EG31 installation posted from Clevest completion"), ("X", "Custom AMI-BR3 upload sends device / endpoint to Sentryx (#79, #92)"),
               ("P", "Sentryx built-in sync keeps its own crosswalk (#3)"), ("A", "Mismatches fixed manually with custom repair tools (#80, #98)")],
         tobe=[("A", "Create device – AMI attributes defaulted (AM-E03)"), ("F", "Clevest installs meter and node"), ("S", "EG31 installation posted"),
               ("S", "SMDS replication every 15 min (AM-I01, AM-E01)"), ("P", "Sentryx confirms; endpoint registers"), ("S", "Device AMI active; daily reconciliation (AM-X01)")],
         changes=[("Device category", "No AMI attributes; Sentryx link only in custom tables", "Device category AMI-capable; AMS SENTRYX and capability group defaulted (AM-E03)", "M", "Metering master data"),
                  ("Sync to Sentryx", "Custom AMI-BR3 uploads plus the Sentryx built-in sync (#3, #79, #92)", "Standard SMDS replication with confirmation and FEH (AM-I01, AM-E01, AM-E02)", "H", "Metering, IT"),
                  ("Endpoint registration", "Not tracked in ECC", "Registered notification sets the device AMI active; opening read validated", "M", "Metering"),
                  ("Replacement / removal", "Old endpoint retired manually in Sentryx", "SMDS change / cancellation retires the old endpoint automatically", "M", "Metering, Field Services"),
                  ("Crosswalk quality", "Manual fixes with custom repair tools (#80, #98)", "Daily reconciliation with discrepancy cases (AM-I08, AM-X01)", "M", "AMI operations"),
                  ("Transactions", "EG01 / IQ01, EG31, EG30, EG32 plus custom Z tools", "Same IS-U device transactions and Fiori apps plus AMI monitors; custom tools retired", "L", "All device users")]),
    dict(id="IA2", name="Meter reading order (MRO) process", bpd="AMI-BPD-02", procs=["A2.1", "A2.2", "A2.3", "A2.4", "A2.5", "A2.6"],
         asis=[("E", "MR orders created per portion (EL01)"), ("X", "Custom program writes the billing request for Sentryx (#1)"), ("P", "Sentryx returns reads in the billing response"),
               ("X", "Custom program uploads results (#2)"), ("E", "Plausibility checks; implausible reads monitored"), ("A", "Clerk corrects or estimates; nothing sent back to Sentryx")],
         tobe=[("S", "MR orders created per portion (EL01)"), ("S", "Orders sent automatically by the AMI bulk service (AM-I03)"), ("P", "Midnight read of the due date (MNRR)"),
               ("S", "Results posted by 06:30 (AM-I02)"), ("S", "Validation + NNWW annotations (AM-E05); BPEM"), ("S", "Corrections sent to Sentryx (AM-E06)")],
         changes=[("Order dispatch", "EL01 orders plus custom request file (#1)", "EL01 orders sent by the standard AMI bulk service (AM-I03)", "M", "Metering"),
                  ("Read receipt", "Custom response upload once per cycle (#2)", "Midnight reads for all 133,500 meters every day by 06:30; bill-cycle order filled from the due-date read (AM-I02)", "H", "Metering, Billing"),
                  ("Validation", "Standard plausibility plus custom tools (#106–#110)", "Standard validation with NNWW annotations (AM-E05), MR monitoring and BPEM", "M", "Metering"),
                  ("On-demand read", "Custom API program (#85) or field visit", "Standard on-demand read from S/4 or SCv2 within 60 s (AM-I04, AM-E04)", "H", "Customer Service, Metering"),
                  ("Corrected reads", "Not sent back to Sentryx", "Billing-relevant corrections sent to Sentryx (AM-E06)", "L", "Billing"),
                  ("Estimation", "Estimate when the file or read is missing", "Estimation-streak rule: on-demand read on the 3rd estimate", "M", "Metering, Billing"),
                  ("Field reads", "Field MR for non-communicating meters", "Field MR orders only for non-AMI or failed endpoints", "M", "Field Services")]),
    dict(id="IA3", name="Disconnection and reconnection process", bpd="AMI-BPD-03", procs=["A3.1", "A3.2", "A3.3", "A3.4", "A3.5", "A3.6", "A3.7"],
         asis=[("E", "Dunning creates the disconnection document (EC85)"), ("A", "Collections releases the disconnection order"), ("X", "Custom programs send the command to Sentryx or an order to Clevest (#5–#8, #84)"),
               ("P", "Valve closed or crew visit"), ("X", "Custom status repair programs (#96, #102, #103)"), ("A", "Reconnection after payment by manual order / custom program (#8, #13)")],
         tobe=[("S", "Dunning activity: document, order and notification work item"), ("A", "Customer notified; work item completed; approval if needed"), ("S", "Eligibility and hold checks (AM-E07); EAMIDISCSEND01"),
               ("I", "Idempotent command to Sentryx (AM-I05)"), ("P", "Valve closed; confirmation"), ("S", "Status 27; reconnect on payment with priority")],
         changes=[("Trigger", "Dunning → EC85 document; order released manually", "Dunning activity for advanced meters creates document, order and notification work item", "M", "Credit & Collections"),
                  ("Execution", "Custom API programs or Clevest crew", "Standard remote command via EAMIDISCSEND01 and Integration Suite (AM-I05)", "H", "Credit & Collections, IT"),
                  ("Controls", "No dual approval, hold or emergency stop", "Eligibility checks, dual approval, command hold, emergency stop (AM-E07, AM-W01)", "H", "Collections supervisors"),
                  ("Status tracking", "Custom status repair (#96, #102, #103)", "Standard order statuses 26 / 27 and document statuses from Sentryx confirmations", "M", "Credit & Collections"),
                  ("Reconnection", "Manual order after payment", "Reconnection order with priority or immediate trigger; reconnection charge", "H", "Customer Service, Collections"),
                  ("Fallback", "Manual decision to send a crew", "Automatic Clevest service order with AMI context after final failure (AM-W01)", "M", "Field Services"),
                  ("Moves", "Custom programs for move valve actions (#5, #6, #10, #11)", "Standard move-in / move-out with on-demand read and vacancy disconnect", "M", "Customer Service")]),
    dict(id="IA4", name="Billing process", bpd="AMI-BPD-02", procs=["A2.2", "A2.3", "A2.5", "A2.6", "A3.4"],
         asis=[("X", "Reads arrive through the custom response upload"), ("E", "Billing mass activity for the portion"), ("E", "Outsorts and implausible reads stop billing"),
               ("A", "Billing specialist works outsorts, estimates missing reads"), ("E", "Invoicing and bill print")],
         tobe=[("P", "Midnight read of the due date"), ("S", "Validated read posted by 06:30"), ("S", "Billing and invoicing mass activities (unchanged engine)"),
               ("S", "Outsorts with AMI annotations; BPEM"), ("A", "Specialist works exceptions; corrections flow to Sentryx")],
         changes=[("Billing engine", "IS-U register-based billing", "Unchanged register-based billing in S/4; no interval billing (decision D3)", "L", "Billing"),
                  ("Read timing", "Reads available when the response file is loaded", "Validated reads every day by 06:30; billing can run on the due date", "M", "Billing"),
                  ("Estimates", "Estimates when files or reads are missing", "Fewer estimates; estimation-streak control", "M", "Billing"),
                  ("Outsorts", "Outsort work without AMI context", "Outsorts with AMI annotations and links to events", "L", "Billing"),
                  ("Final bills on moves", "Field read or estimate", "On-demand final read at move-out", "M", "Customer Service, Billing"),
                  ("Usage inquiries", "CSR checks the Sentryx portal separately", "Hourly usage mashup in SCv2 and SEW portal (Sentryx data, D3)", "M", "Customer Service")]),
    dict(id="IA5", name="Exception process", bpd="AMI-BPD-05", procs=["A4.1", "A4.3", "A4.4", "A4.5", "A5.1", "A5.2", "A5.4"],
         asis=[("P", "Sentryx alerts in a daily file (#4)"), ("X", "Custom AMI exception dashboard (#97)"), ("A", "Manual review; service orders created by hand"), ("E", "Implausible reads monitored; limited BPEM")],
         tobe=[("I", "Integration monitoring and alert e-mail"), ("S", "FEH / PPO, AMI message monitor, EAMIDISCMON01"), ("S", "Event rules create BPEM cases and holds (AM-E08)"), ("A", "AMI cockpit and KPIs (AM-X02, AM-R01)")],
         changes=[("Integration errors", "Found in files and custom logs", "FEH / PPO reprocessing and Cloud Integration monitoring (AM-E02)", "H", "IT, AMI operations"),
                  ("Alerts and events", "Daily file with manual follow-up (#4)", "Classified events, BPEM cases and SEW notifications (AM-I06, AM-I07, AM-E08)", "H", "Metering, Customer Service"),
                  ("Dashboard", "Custom AMI exception dashboard (#97)", "AMI operations cockpit and KPI tiles (AM-X02, AM-R01)", "M", "AMI operations"),
                  ("Valve mismatch", "Found ad hoc", "Daily reconciliation and command hold (AM-I08, AM-X01)", "M", "AMI operations"),
                  ("Ownership", "Metering team handles everything", "Named owner per case category (Metering, Collections, CSR, AMI operations)", "M", "All AMI teams")]),
]
IMPACT_BY_ID = {a["id"]: a for a in IMPACT_AREAS}
IMPACT_BY_BPD = {}
for _a in IMPACT_AREAS:
    IMPACT_BY_BPD.setdefault(_a["bpd"], []).append(_a["id"])
IMPACT_BY_BPD.setdefault("AMI-BPD-04", []).append("IA5")   # events and alerts share the exception area
IMPACT_DIM = ["Process", "People / roles", "Technology", "Data"]
IMPACT_HEAT = {"IA1": ["M", "M", "H", "H"], "IA2": ["H", "M", "H", "M"], "IA3": ["H", "H", "H", "M"], "IA4": ["M", "L", "L", "M"], "IA5": ["H", "H", "H", "L"]}
LEVEL = {"H": "High", "M": "Medium", "L": "Low"}
IMPACT_SAME = ["IS-U device, installation, register and point-of-delivery model", "MR units, portions and schedule records", "Billing and invoicing engine and rates",
               "FI-CA dunning and collections", "Clevest work orders for field work", "Move-in / move-out in SCv2 with the S/4 back end"]
IMPACT_RETIRE = ["Sentryx billing request / response programs (#1, #2)", "Custom move and connection-status programs (#5–#8, #10–#13)", "AMI-BR3 upload, repair and status tools (#79–#105)",
                 "Meter reading helper tools (#106–#110)", "Custom AMI exception dashboard (#97)", "Sentryx built-in ECC sync after cutover (#3)"]
IMPACT_Q = {
    "I01": "How are devices created today (manual, mass upload program, from procurement) and how many per month?",
    "I02": "How is the Sentryx meter / endpoint record created today and who fixes crosswalk mismatches?",
    "I03": "Which MR schedule and portions are used, and how many meters are still read in the field?",
    "I04": "How does the billing request / response exchange with Sentryx run today (timing, failures, manual steps)?",
    "I05": "How many estimates per bill cycle and what are the main reasons?",
    "I06": "Who releases disconnection orders today and how are they executed (API program or crew)?",
    "I07": "How are reconnections after payment triggered today and how long do they take?",
    "I08": "Which status repair steps are run on disconnection documents today and how often?",
    "I09": "Which billing outsorts relate to AMI reads today?",
    "I10": "How are Sentryx alerts reviewed today and who owns the follow-up?",
    "I11": "Which reports or dashboards do teams use today for AMI exceptions?",
    "I12": "Which role changes are acceptable (collections releasing remote commands, a dedicated AMI operations role)?",
}
IMPACT_WS = ("AMI process impact: ECC device management today vs S/4HANA with SAP AMI", "Impact assessment", "IA1–IA5", "3.5 h",
             "Metering & AMI, Billing, Credit & Collections, Customer Service, Field Services, IT")
TRAIN_IMPACT = {
    "AM00": "Why the custom Sentryx programs go away; who owns what in S/4 vs Sentryx",
    "AM01": "AMI attributes defaulted on device create; no more manual Sentryx uploads; watch SMDS and registration status",
    "AM02": "Daily midnight reads replace the cycle file; on-demand read from S/4; corrections flow back to Sentryx",
    "AM03": "Remote commands from EAMIDISCSEND01 instead of custom programs; notification work item and approvals gate release",
    "AM04": "Move valve actions and fallback orders are automatic",
    "AM05": "Events arrive as BPEM cases with owners instead of a daily file",
    "AM06": "FEH / PPO and the AMI cockpit replace the custom exception dashboard",
    "AM07": "New controls: dual approval, command hold, emergency stop, audit report",
    "AM08": "On-demand read and hourly usage directly in SCv2",
}
IMPACT_TEST = [  # impact-driven test focus
    ("IA1", "Device create / install / replace with SMDS end to end; crosswalk reconciliation on mock data", "AE2E-01, AE2E-02, AE2E-14"),
    ("IA2", "Midnight-read upload vs legacy cycle file for the same portion; estimation streak; on-demand read", "AE2E-03, AE2E-04, AE2E-05"),
    ("IA3", "Remote disconnect / reconnect with notice, approval, hold, fallback; no legacy program triggered", "AE2E-06 … AE2E-10"),
    ("IA4", "Billing regression: same portion billed from legacy reads (ECC) and midnight reads (S/4) – amounts compared", "Parallel read validation, AE2E-03"),
    ("IA5", "Every legacy exception type reproduced and routed to its new owner (FEH, BPEM, cockpit)", "AE2E-11 … AE2E-14"),
]
IMPACT_CUTOVER = [
    ("Freeze", -4, "—", "Open MR orders already sent to Sentryx through the legacy request file completed and uploaded, or reversed; no new legacy request files", "ECC / Sentryx", "Metering", "—", "Zero open legacy MR orders"),
    ("Go-live", 0, "—", "Legacy custom AMI programs and jobs (#1, #2, #5–#13, AMI-BR3 tools) locked in S/4 and removed from the job schedule", "S/4", "AMI S/4 lead", "—", "Job schedule checked"),
]
