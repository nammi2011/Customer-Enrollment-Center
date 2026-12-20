# -*- coding: utf-8 -*-
"""NNWW - S/4HANA Utilities -> SAP Service Cloud V2: initial load of master data, code lists and the check of
transactional data, step by step.

Companion to the Data Migration Step-by-Step Guide v1.8 (which keeps the CRM 7.0 history load, Part D). This guide
details its steps A5, A6 and B0-B7 for the S/4HANA side: code lists (incl. contract-account lock reasons and meter
reading reasons), value mapping, contract accounts, premises / connection objects, points of delivery, business
partners, products, deltas, and the proof that S/4 transactional data (locks, reads, bills, payments ...) shows live.

SAP sources (SAP-authored, on file): SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA (2026-10-22)
ch. 5-8; SAP Service Cloud Version 2, Add-On for Utilities (2026-11-03) §1.1.1-1.1.3, §1.4.4-1.4.5, §1.5.4, §1.5.8,
SAP Notes tables; Set Up Guide for SAP Service Cloud Version 2 (2026-11-03) ch. 6 and §27.7-27.9; SAP Utilities V2
service list (April 2026). NNWW values come from the BPD drafts and are marked [confirm] until the S/4 team confirms.

Usage: python tools/build_nnww_scv2_s4_initial_load_guide.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VER, DATE = "v1.4", "20 December 2026"
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "Data Migration",
                   f"NNWW_SCv2_S4_Initial_Load_and_Code_Lists_Guide_{VER}.docx")

UG = "SAP Utilities Integration guide"          # SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA
AO = "SAP Add-On for Utilities guide"           # SAP Service Cloud Version 2, Add-On for Utilities
SG = "SAP Set Up Guide"                         # Set Up Guide for SAP Service Cloud Version 2
SET = "User Menu › System Settings › All Settings"

# ================================================================== content
WHAT = [
    # object, S/4 source, how it reaches SCv2, phase
    ("Utilities code lists (lock and block reasons, invoice reversal reasons, meter reading reasons, process variant, disconnection activity status)",
     "IS-U / FI-CA customizing", "Export with report ISU_C4C_V2_CODE_LIST_MAPPING, import the Excel file in SCv2", "1"),
    ("Business-partner code lists (industries, titles, legal forms, relationship types, ID types)", "BP customizing",
     "Maintained in SCv2 Business Partner settings with the same keys as S/4", "1"),
    ("Value mapping (party role, partner number type, region and any key that differs)", "—",
     "SCv2 Integration › Value Mapping; group assigned to the communication configuration", "1"),
    ("Dynamic code lists (extra meter reading reasons, AMI status)", "—", "Maintained by hand in SCv2 (only if used)", "1"),
    ("Contract accounts", "FI-CA", "DRF replication (BO DRF_0036), initial load, then delta by FQEVENTS 1031", "3"),
    ("Connection objects and premises", "IS-U", "Report ISU_C4C_V2_TECH_OBJECTS_REPL, then delta by SWE2 events", "4"),
    ("Points of delivery and the premise–POD link", "IS-U", "DRF replication (BO ISU_POD), then delta by SWE2 event ISUPOD", "4"),
    ("Business partners, relationships, contacts (incl. Z-field values for alerts)", "BP (after CVI)",
     "DRF replication, outbound implementation 986_3", "5"),
    ("Service products", "Product master", "Product replication (Data Migration Design M06)", "6"),
    ("Contracts, meter readings, consumption, invoices, payments, open items, locks, dunning, plans, deposits, BPEM, disconnection documents",
     "IS-U / FI-CA", "Not loaded. SCv2 reads them live from S/4 through the isu_c4c_v2_* services", "9"),
    ("Service orders / field work", "S/4 (PM / IS-U)", "Not loaded. Stay in S/4; SCv2 creates new ones through the integration", "9"),
]

ORDER = [
    ("0", "Prerequisites", "Notes, trust, Cloud Connector, SOAMANAGER, Integration Suite packages, SCv2 communication set-up, extensions", "Every tenant, once"),
    ("1", "Code lists and value mapping", "Before any data, so replicated records and live screens find their codes", "Every tenant; again when S/4 customizing changes"),
    ("2", "Cleanse in S/4", "Duplicates, addresses, locks, technical objects, Z-fields", "Before every mock and cutover"),
    ("3", "Contract accounts", "SAP's first object in the initial load", "Every load"),
    ("4", "Connection objects, premises, points of delivery", "SAP's second object; PODs after premises", "Every load"),
    ("5", "Business partners and relationships", "SAP's third object", "Every load"),
    ("6", "Service products", "Independent; after the BP load in the NNWW runbook", "Every load"),
    ("7", "Reconcile and External ID Mapping", "Counts, samples, links, no unmapped IDs", "Every load"),
    ("8", "Switch on the deltas", "Only after phase 7 is clean", "Cutover only (and test tenants after mocks)"),
    ("9", "Prove live transactional data", "Locks, reads, bills, payments, dunning … show correctly", "Every load"),
]

PREREQ = [
    ("L0.1", "Release and SAP Notes",
     "IS-UT 808 SP0 or higher and Note 3484932 (new technical-object replication). Code lists: 3572538, 3659632, 3691714 (context fields in the code list download), "
     "3675547 (Process Variant and Disconnection Activity Status). Locks: 3664153, 3691715, 3691720, 3691733 (prerequisite 3555616). After each note adjust the service "
     "definition named in the note in SE80 and refresh the SOAMANAGER binding (Appendix A).", "S/4 Basis + ABAP", "SNOTE shows all notes completely implemented"),
    ("L0.2", "Trust and connectivity",
     "Upload the Integration Suite certificate in STRUST. Cloud Connector: map the S/4 host (HTTPS) and expose the resource /sap/bc/srt/. Check the back end appears under "
     "Exposed Back-End Systems in the BTP cockpit.", "Basis + BTP admin", "Cloud Connector entry green"),
    ("L0.3", "Integration Suite packages",
     "Copy the SAP packages to the workspace (never change the SAP originals): 'SAP Service Cloud V2 for Utilities Master Data Integration with SAP S/4HANA' (replication "
     "of contract accounts, premises / connection objects, PODs and the premise–POD link) and the utilities packages for the live services, as listed in the Integration "
     "Guide v1.5. Deploy 'Replicate Utilities Premise Connection Object from S4HANA'; undeploy the old 'Replicate Utilities Technical Master Data' iFlows if present. "
     "Receiver of each replication iFlow: SCv2 host (without https://), port 443, proxy Internet, Allow Chunking, Basic authentication with the deployed credential.",
     "Integrator", "All iFlows Started; no old technical-master-data iFlow"),
    ("L0.4", "SCv2 communication set-up",
     f"{SET} › Integration: communication system for S/4 (via Integration Suite). Communication configuration 'Integrate Service Cloud Utilities Master Data with SAP S/4HANA': "
     "delete 'Replicate Utilities Technical Master Data from SAP S/4HANA' (if present) and add 'Replicate Premise from SAP S/4HANA'. Copy 'Integrate Master Data with SAP S/4HANA' "
     "for business partners and select the NNWW value mapping group (L1.7).", "SCv2 admin + integrator", "Configurations active; test BP arrives"),
    ("L0.5", "SOAMANAGER – outbound (S/4 → Integration Suite)",
     "Web Service Configuration › consumer proxies, manual logical port, Logical Port is Default, consumer security Basic or X.509, SOAP: RM Protocol SAP RM, Message ID Protocol "
     "SAP Message ID, Data transfer scope Basic Data Transfer. CO_FKK_MDG_CONTRACT_ACCOUNT_BU → <runtime URL>/cxf/Utilities/contractAccountReplication; "
     "CO_ISU_C4C_V2_POD_REPL → <runtime URL>/cxf/Utilities/PremiseAndConnectionObjectReplication; CO_ISU_C4C_V2_PREM_CONNOBJ_REP and CO_ISU_C4C_V2_UTIL_PREMISE_POD → the "
     "paths of their iFlows (see the deployed iFlow endpoint).", "Basis", "Ping of each logical port succeeds"),
    ("L0.6", "SOAMANAGER – inbound (live services)",
     "Simplified Web Service Configuration: bind every isu_c4c_v2_* service in scope (locks, contracts, CA overview, meter read, invoices, payments …) with Basic or X.509. "
     "These are needed for phase 9, not for the load itself.", "Basis", "No 'binding key' errors in phase 9"),
    ("L0.7", "Extensions BEFORE the first load",
     "Premise and connection-object address format: CL_ISU_C4C_V2_OBJECT_ADDRESS, methods PREMISE_ADDRESS and CONNECTION_OBJECT_ADDRESS. BAdI ISU_C4C_V2_TECH_OBJS_REPL: "
     "RECEIVER_ADJUST_DATA (receiver system) and Z-field mapping. SCv2 extension fields for the alert values (Data Migration Design M13) exist before the BP and CA load. "
     "If data was replicated before an extension, re-replicate it.", "ABAP + SCv2 admin", "10 test premises show the agreed address format and Z-fields"),
    ("L0.8", "DRF business system",
     "DRFIMG › Data Replication › Define Custom Settings for Data Replication › Define Technical Settings › Define Technical Settings for Business Systems: add the SCv2 business "
     "system (SAP's text says 'SAP Marketing Cloud' – use the SCv2 business system).", "Integrator", "Business system saved"),
    ("L0.9", "Users, volume and monitoring",
     "S/4 user ZMIG_LOAD (DRFOUT, report runs, no master-data change). SCv2 integration support role with Message Monitoring and External ID Mapping. Agree the message "
     "volume: messages ≈ records ÷ package size; the load uses the Integration Suite message budget (51 × 10,000 a month).", "Security + migration lead", "Users log on; volume plan signed"),
]

CL_KINDS = [
    ("A. Utilities code lists (S/4 import file)", "13 lists: 9 lock and block reasons, invoice reversal reason, meter reading reason, process variant, disconnection activity status",
     f"S/4 report ISU_C4C_V2_CODE_LIST_MAPPING → Excel → {SET} › Utilities › General Settings › Browse File › Import", "L1.1–L1.4"),
    ("B. Dynamic code lists (maintained in SCv2)", "Extra meter reading reasons; AMI Status; Advanced Meter Status",
     f"{SET} › Entity (field in the left pane › Add), or Administration › Utilities › Premise › <list>", "L1.5"),
    ("C. Business-partner code lists (SCv2 settings)", "Industries, Titles, Academic Titles, Legal Forms, Relationships, Identification Types, Marital Status, Name Prefixes, BP Number Range",
     f"{SET} › Business Partners › <list>; codes identical to the S/4 keys", "L1.6"),
    ("D. Value mapping", "Party Role and Partner Number Type (SAP default group), Region (local context US), any code whose key differs",
     f"{SET} › Integration › Value Mapping; group assigned on the communication configuration", "L1.7"),
]

CL_STEPS = [
    ("L1.1", "Freeze the S/4 customizing",
     "The S/4 FI-CA / IS-U team confirms that the lock reasons, block and release reasons, reversal reasons and reading reasons in the source client are final for this tenant "
     "(table L1-A gives the NNWW values to confirm). New reasons added later need a new import (L1.8).", "S/4 FI-CA lead", "Signed list"),
    ("L1.2", "Run the export report",
     "In the S/4 client that feeds this tenant: SE38 or SA38 › ISU_C4C_V2_CODE_LIST_MAPPING › execute with logon language EN › download the Excel file. Save it as "
     "NNWW_CodeLists_<S/4 system+client>_<yyyymmdd>.xlsx in the migration folder (evidence).", "Integrator", "File saved"),
    ("L1.3", "Review the file",
     "Check each list against table L1-A: every code in use is present; descriptions are filled. A value without an S/4 description is imported with a hyphen – fix the "
     "description in S/4 (EN) and export again rather than editing the file. Meter reading reasons contain only 02, 09 and 10 (SAP default).", "S/4 FI-CA lead + SCv2 functional lead", "File accepted"),
    ("L1.4", "Import in SCv2",
     f"{SET} › Utilities › General Settings › Browse File › select the Excel file › Import. All lists are added to their collections. Then, in General Settings › Settings, set "
     "the switches agreed in the Configuration Guide (Meter Reading Table, Reconnect Terms & Conditions, Point of Delivery – on if the POD tab is shown).", "SCv2 admin",
     "Import message without errors"),
    ("L1.5", "Dynamic code lists (only if used)",
     "Meter reading reasons other than 02 / 09 / 10 must be added by hand (Administration › Utilities › Premise › Meter Reading Reason) AND need an enhancement in S/4 for the "
     "meter reading service – NNWW decision: not needed (BPD-06). AMI Status (01 Unknown, 02 Power On, 03 Power Off) and Advanced Meter Status (values equal to S/4 table "
     "TEAMI_STAT_CODE) are needed only if the AMI ping feature is switched on – NNWW: AMI stays in S/4 and Sentryx, so not maintained.", "SCv2 admin", "Decision recorded"),
    ("L1.6", "Business-partner code lists",
     f"{SET} › Business Partners: Industries (S130), Titles (S134), Legal Forms (S135), Relationships (S136, incl. landlord Z01 and authorised party Z02), Identification Types "
     "(S137); Marital Status, Academic Titles and Name Prefixes only if used in S/4. Code = S/4 key. Set the SCv2 BP Number Range (S131) so it cannot collide with S/4 numbers. "
     "Find the keys in use with SE16 on the BP tables (for example BUT000 title and legal form, BUT0IS industry, BUT050 relationship category, BUT0ID ID type).",
     "SCv2 functional lead + S/4 BP lead", "Every key in use exists in SCv2"),
    ("L1.7", "Value mapping group",
     f"{SET} › Integration › Value Mapping › Create › Add New Mapping Group 'NNWW_S4' with parent 'Integration with SAP S/4HANA'. Add a definition only where a key differs "
     "(Region: local context US). Rule for Missing Mapping: Raise Error for codes that must match, Pass-Through where keys are identical. Assign the group on the copied "
     "communication configuration (L0.4). After a transport to the next tenant, check the communication system and value mapping group on each configuration.",
     "Integrator", "No 'value mapping not found' in a 100-record BP pilot"),
    ("L1.8", "Keep them current",
     "Repeat L1.2–L1.4 in every tenant (development, test, production) and whenever S/4 customizing changes. Owner: SCv2 admin, triggered by the S/4 change request.",
     "SCv2 admin", "Re-import logged in the change record"),
]

# 13 utilities code lists (SAP Add-On guide §1.1.2, §1.4.5, §1.4.4, §1.5.4.2, §1.5.8) with the NNWW values from the BPD drafts
CL13 = [
    ("Dunning Lock Reason", "FI-CA dunning lock reasons", "Locks tab – lock type Dunning (contract account and contract)",
     "B Billing inquiry (30 d), H Pending correction (30 d), P Payment research (5 d), T Third-party payment plan (to plan end), G Payment guarantee – agency pledge (10 d) [confirm codes] – BPD-04, BPD-05"),
    ("Interest Lock Reason", "FI-CA interest lock reasons", "Locks tab – Interest", "Mirror the dunning lock reasons (BPD-05) [confirm]"),
    ("Incoming Payment Lock Reason", "FI-CA payment lock reasons", "Locks tab – Incoming Payment", "Cash-only after two returned payments in 12 months (BPD-05) [confirm lock or payment-method rule]"),
    ("Outgoing Payment Lock Reason", "FI-CA payment lock reasons", "Locks tab – Outgoing Payment", "Refund on hold [confirm]"),
    ("Invoice Lock Reason", "FI-CA / IS-U invoicing lock reasons", "Locks tab – Invoicing", "Pending correction (BPD-04) [confirm code]"),
    ("Correspondence Dunning Reason", "FI-CA correspondence dunning lock reasons", "Locks tab – Correspondence Dunning", "[confirm whether used]"),
    ("Posting Lock Reason", "FI-CA posting lock reasons", "Locks tab – Posting", "[confirm whether used]"),
    ("Billing Block Reason", "IS-U billing block reasons", "Locks tab – contract – Create Billing Block",
     "Same party in (prior debt); identity verification pending (BPD-02) [confirm codes]. Note 3691720 allows a blank reason"),
    ("Release Block Reason", "IS-U release reasons", "Locks tab – Remove Billing Block", "Credit cleared; documents received [confirm]"),
    ("Invoice Reversal Reason", "IS-U invoice reversal reasons", "Financials › Invoices › Full Reversal / Adjustment Reversal",
     "Reason is mandatory for a reversal (BPD-04); values [confirm]. Without the import the reversal dropdown is empty"),
    ("Meter Reading Reason", "IS-U meter reading reasons", "Premise › Services › Meter Reading › Create",
     "02 interim with billing, 09 interim without billing, 10 control reading – the only reasons agents enter (BPD-06)"),
    ("Process Variant", "IS-U disconnection process variants (Note 3675547)", "Disconnection Document tab / card (hidden by default; enable by adaptation)", "[confirm values]"),
    ("Disconnection Activity Status", "IS-U disconnection activity status (Note 3675547)", "Disconnection Document tab / card", "[confirm values]"),
]

MR_REASONS = [
    ("01", "Periodic reading", "Created by S/4 meter reading orders (Sentryx / route reads)", "No", "Shows in reading history"),
    ("02", "Interim reading with billing", "Agent enters a customer read that should trigger a bill", "Yes", "Imported"),
    ("03", "Final reading (move-out)", "Created by the move-out in S/4", "No", "Shows in reading history"),
    ("06", "Move-in reading", "Created by the move-in in S/4", "No", "Shows in reading history"),
    ("09", "Interim reading without billing", "Agent enters a read for information or estimate correction", "Yes", "Imported"),
    ("10", "Control reading", "Agent records a check read (high-bill review)", "Yes", "Imported"),
]

CLEANSE = [
    ("L2.1", "Duplicate business partners", "ZSC_MIG_CHK_DUP; merge confirmed pairs in S/4 (keep the BP with the active contract)", "NNWW Customer Service"),
    ("L2.2", "Addresses", "ZSC_MIG_CHK_ADDR; address usages and postal format corrected in S/4 (DQM rules)", "NNWW Customer Service"),
    ("L2.3", "Contract-account locks",
     "ZSC_MIG_CHK_LOCK lists: (a) locks whose reason is not in the customizing exported in L1.2; (b) locks whose end date is past but still active; (c) open-ended locks "
     "(to 31.12.9999) – each needs an owner decision; (d) locks set for CRM follow-ups that end with CRM; (e) more than one lock of the same type on the same items. "
     "Correct in S/4 – SCv2 shows the S/4 locks as they are.", "Integrator + Billing / Collections"),
    ("L2.4", "Billing blocks on contracts", "List contracts with a billing block and reason; confirm each is still needed (same-party-in, identity) or release it", "Credit & Collections"),
    ("L2.5", "Technical objects", "ZSC_MIG_CHK_TMD: premise – connection object – installation – POD; fix orphans", "Integrator + Metering"),
    ("L2.6", "Z-fields and alert values", "ZSC_MIG_CHK_ZFLD: move bankruptcy, critical-need, jurisdiction values from CRM into the S/4 Z-fields so they replicate (alerts A01–A08)", "Integrator + data owner"),
    ("L2.7", "Re-run", "Repeat L2.1–L2.6 until zero open items or accepted by the data owner", "Data owner"),
]

CA_STEPS = [
    ("L3.1", "Logical port", "SOAMANAGER: CO_FKK_MDG_CONTRACT_ACCOUNT_BU, as in L0.5", "Ping OK"),
    ("L3.2", "DRF customizing",
     "DRFIMG › Define Technical Settings for Business Systems › SCv2 business system › Define Bus. Systems, BOs: BO Type DRF_0036, System Filter on › Communication Channel: "
     "Replication via Services. Define Replication Models: new model ZSC_INIT_CA, description, Log Days 50 › Assign Outbound Implementation DRF_0036_3, Sequence 1 › "
     "Assign Target Systems: the SCv2 business system › Assign Outbound Parameter PACK_SIZE_BULK = 20 › Activate the model.", "Model active"),
    ("L3.3", "Filter", "With System Filter on, maintain the filter (DRFF) for the scope agreed in the Configuration Guide: all accounts or active accounts only. "
     "Record the S/4 count for the same filter.", "Count recorded"),
    ("L3.4", "Pilot", "DRFOUT › model ZSC_INIT_CA › outbound implementation DRF_0036_3 › Replication Mode Manual › filter 50 contract accounts › execute.",
     "50 in SCv2; each shows its account, category and dunning data; Locks tab lists the S/4 locks with descriptions"),
    ("L3.5", "Initial load", "DRFOUT › model ZSC_INIT_CA › Replication Mode Initialization › run in background, parallel processing as agreed (start [4] tasks) › "
     "monitor DRFLOG and SRT_MONI in S/4, Monitor Message Processing in Integration Suite, Message Monitoring in SCv2.", "0 failed messages; SCv2 count = S/4 count"),
    ("L3.6", "Delta (prepare, switch on in phase 8)", "FQEVENTS › event 1031 › Function Modules › Installation-Specific › Change Customizing › add FKK_MDG_OUTBOUND.", "Entry saved, active in phase 8"),
]

TECH_STEPS = [
    ("L4.1", "Logical ports", "CO_ISU_C4C_V2_PREM_CONNOBJ_REP, CO_ISU_C4C_V2_POD_REPL, CO_ISU_C4C_V2_UTIL_PREMISE_POD (L0.5)", "Ping OK"),
    ("L4.2", "BAdI and address", "BAdI ISU_C4C_V2_TECH_OBJS_REPL active (receiver data, Z-fields); address methods in place (L0.7)", "Test object correct"),
    ("L4.3", "Pilot premises", "SE38 › ISU_C4C_V2_TECH_OBJECTS_REPL › a range of 100 connection objects › logical port › small package size › execute in background.",
     "Connection objects and their premises in SCv2; if premises are missing, run the same range by premise ID and note it for the full load"),
    ("L4.4", "Full load – premises and connection objects", "Same report in background jobs by number range (e.g. 10 jobs of 20,000), package size as measured in the pilot.",
     "0 failed messages; counts equal S/4"),
    ("L4.5", "POD DRF customizing",
     "DRFIMG: business system › BO Type ISU_POD, System Filter on › Replication via Services. Replication model ZSC_INIT_POD, Log Days 50 › Outbound Implementation ISU_POD, "
     "Sequence 1 › target system › PACK_SIZE_BULK = 20 › Activate.", "Model active"),
    ("L4.6", "POD load", "DRFOUT › ZSC_INIT_POD › pilot (Manual, 50 PODs), then Initialization (≈130,000 PODs).",
     "Each premise shows its POD (with General Settings › Point of Delivery switched on); orphan list empty"),
    ("L4.7", "Delta (prepare)",
     "SWE2: CONNOBJ CHANGED and PREMISES CREATED / CHANGED with receiver type ISU_C4C_V2_TECHOBJ_REP and class CL_ISU_C4C_V2_TECH_OBJ_REP; ISUPOD with class "
     "CL_ISU_C4C_V2_POD_DRF_OUT. Leave 'Linkage Activated' off until phase 8.", "Entries saved"),
]

BP_STEPS = [
    ("L5.1", "Prerequisites", "L1.6 BP code lists and L1.7 value mapping done; relationship types Z01 / Z02 exist in SCv2; extension fields exist", "Checklist ticked"),
    ("L5.2", "Pilot", "DRFOUT › replication model ZSC_INIT_BP › Outbound Implementation 986_3 › Replication Mode Manual › Manual Replication Filter Criteria: 100 BPs of each "
     "grouping with their relationships › execute.", "Persons → Individual Customers, organisations → Accounts, contact persons → Contacts; titles, industries, legal forms correct"),
    ("L5.3", "Full load", "Same, by BP number range and grouping (residential, commercial, contacts) in background packages. Scope: [x] active BPs of 357,078 converted BPs.",
     "0 failed messages; counts per grouping equal S/4"),
    ("L5.4", "Relationships", "Relationships travel with the BP selection; check landlord (Z01) and authorised party (Z02) on 50 accounts against S/4 BUT050", "No Z01 / Z02 swap"),
    ("L5.5", "Contract account link", "Open 50 contract accounts loaded in phase 3: each now shows its account / individual customer", "100 % linked"),
]

TX = [
    # data, where in SCv2, S/4 service, code list needed, check
    ("Contract-account and contract locks", "Contract Account › Locks tab (enable by adaptation)", "isu_c4c_v2_locks (Get / Create / Change / Delete Lock); isu_c4c_v2_contracts_get (locks per contract, billing blocks)",
     "9 lock and block reasons (L1)", "Locks on 10 accounts per lock type equal FPL9 / the contract in S/4, with descriptions"),
    ("Meter readings and consumption", "Premise › Services › Meter Reading", "isu_c4c_v2_meter_read, isu_c4c_v2_consumption, isu_c4c_v2_device", "Meter Reading Reason",
     "Last read on 10 premises = S/4; history shows reasons 01, 03, 06, 09, 10; create with 02 / 09 / 10 works"),
    ("Contracts and move history", "Premise › Services; customer views", "isu_c4c_v2_contracts_get, isu_c4c_v2_premise_bp, isu_c4c_v2_premise_service", "—", "Contract list on 10 customers = S/4"),
    ("Invoices, bills, reversal", "Contract Account › Financials", "isu_c4c_v2_invoices, isu_c4c_v2_bill_document, isu_c4c_v2_bill_amount", "Invoice Reversal Reason",
     "Invoice PDF opens; reversal dropdown filled"),
    ("Payments, open items, balance", "Contract Account › Financials / KPI cards", "isu_c4c_v2_payments, isu_c4c_v2_open_items, isu_c4c_v2_financial_amount", "—", "Balance on 10 accounts = FPL9"),
    ("Dunning, returns, correspondence, write-offs", "Contract Account › Collections", "isu_c4c_v2_dunning, isu_c4c_v2_collections, isu_c4c_v2_returns, isu_c4c_v2_corresp_hist_get, isu_c4c_v2_write_off",
     "—", "Dunning history on 10 accounts = S/4"),
    ("Installment plans, promises to pay, budget billing", "Contract Account › Payment Arrangements", "isu_c4c_v2_installment_plan, isu_c4c_v2_promise_to_pay, isu_c4c_v2_budget_bill_plan, isu_c4c_v2_payment_plan",
     "—", "Active plans on 10 accounts = S/4"),
    ("Security deposits", "Contract Account › Financials › Security Deposit", "isu_c4c_v2_bp_security_dep", "—", "Deposits on 10 accounts = S/4"),
    ("BPEM exceptions", "Exceptions tab", "isu_c4c_v2_bpem", "—", "Open cases visible; stay in S/4 (new ones reach SCv2 as ZBPM through D4)"),
    ("Disconnection documents", "Disconnection Document tab / card (enable by adaptation)", "isu_c4c_v2_disconn_doc", "Process Variant, Disconnection Activity Status",
     "Documents on 5 disconnected premises with status text"),
    ("Alerts A01–A08", "Customer header", "S/4 alert logic (G12) from the Z-field values (L2.6)", "—", "Alerts on 20 sample customers equal S/4"),
    ("Service orders / field work", "Case › related orders", "Standard service-order integration", "—", "A test order from SCv2 appears in S/4"),
]

OTHER = [
    ("Rate category", "Move-in / rate change", "Read live from S/4 (Get Rate Category)"),
    ("Installment plan types and defaults", "Create installment plan", "Read live (Get Installment Plan Type Details)"),
    ("Contract-account defaults (category, dunning procedure, payment terms …)", "Create / change contract account", "Read live (Get Default Contract Account Details) and the MDT template in S/4 (SPRO › SAP Utilities › Cloud for Customer Utilities)"),
    ("Banks", "Bank data", "Read live (Get Bank Details)"),
    ("Manual posting reasons (38 NNWW charge reasons → main / sub-transactions, BPD-04)", "Create Manual Posting", "Not in SAP's import list – check in the test tenant how the dropdown is filled; if not from S/4, raise with SAP before UAT"),
    ("Promise-to-pay categories and reasons; deactivation reasons", "Payment arrangements", "Not in SAP's import list – check in the test tenant [confirm]"),
    ("Security deposit request, reversal and waiver reasons (BPD-05: 0001–0005, 9999)", "Security deposit actions, move-in", "Not in SAP's import list – check in the test tenant [confirm]"),
    ("Move-out reasons", "Move-out", "Not in SAP's import list – check in the test tenant [confirm]"),
]

RECON = [
    ("L7.1", "Counts", "ZSC_MIG_RECON per object and status vs SCv2 (contract accounts, connection objects, premises, PODs, BPs by grouping, relationships, products)", "100 % or explained"),
    ("L7.2", "Field sample", "200 records per object, field by field (SCv2 export vs S/4)", "≥ [99] %; 100 % on mandatory fields"),
    ("L7.3", "Links", "Every CA has its account; every premise its connection object and POD; no orphan", "100 %"),
    ("L7.4", "External ID Mapping", f"{SET} › Integration › External ID Mapping › Mapping of = Account, Individual Customer, Contact, Contract Account, Premise, Point of Delivery › "
     "Communication System = S/4 › Search › export. Data Import and Export › ID Mapping › Export for staging table MIG_IDMAP.", "100 % mapped; 0 duplicates"),
    ("L7.5", "Code lists in use", "For each of the 13 lists: every code found on S/4 data (locks, blocks, reads) exists in SCv2 with a description", "0 missing"),
    ("L7.6", "Messages", "Message Monitoring free of failed initial-load messages (restart after fixing the cause)", "0 open"),
]

DELTA = [
    ("L8.1", "Contract accounts", "FQEVENTS 1031 FKK_MDG_OUTBOUND active", "Change a test CA in S/4 → changed in SCv2 within minutes"),
    ("L8.2", "Premises / connection objects", "SWE2: set 'Linkage Activated' for CONNOBJ CHANGED, PREMISES CREATED and CHANGED", "Change a test premise → changed in SCv2"),
    ("L8.3", "PODs", "SWE2: ISUPOD linkage (CL_ISU_C4C_V2_POD_DRF_OUT) active", "Create a test POD → in SCv2"),
    ("L8.4", "Business partners", "DRF delta for the BP model (change pointers / replication mode Changes) as set in the Configuration Guide", "Change a test BP → in SCv2"),
    ("L8.5", "Code lists", "No delta – re-import (L1.8) after every S/4 customizing change", "Change procedure includes the re-import"),
]

# Contracts and move documents: not loaded (Add-On guide §1.5.9; Utilities Integration guide ch. 8 replicates only CA, technical objects, POD, BP)
NOT_LOADED = [
    ("Utility contracts (S/4 EVER) – active and historical", "Not loaded",
     "Read live from S/4 when the agent opens the customer, contract account or premise (isu_c4c_v2_contracts_get; locks and active contracts after Note 3664153)",
     "Contract list on 10 customers = S/4 (L9)"),
    ("Move-in and move-out documents – completed", "Not loaded",
     "Read live. Central tab › Moving In & Out shows the S/4 move documents; Change Move-In edits the S/4 document directly",
     "Move documents on 10 premises = S/4"),
    ("New move-ins, move-outs and transfers after go-live", "Not applicable",
     "Created in S/4 by the SCv2 move wizard (isu_c4c_v2_move_create); S/4 creates the contract, SCv2 shows it live",
     "Smoke tests: move-in, move-in without meter, move-out"),
    ("CRM 7.0 contract items (the CRM side of the utility contract)", "Not migrated",
     "Not needed: S/4 stays the master of the contract. The CRM item ends with CRM", "—"),
    ("Moves started in CRM but not yet posted in S/4", "Not migrated as moves",
     "Post in S/4 before the CRM freeze, or re-enter in SCv2 after go-live (freeze rule below)",
     "Open-move list empty at C025"),
    ("Move history in CRM (interaction records, notes about moves)", "Migrated as history",
     "Interaction history of 24 months: phone calls, tasks, e-mails and notes (note type ZMIG) (Step-by-Step Guide v1.8, Part D); open follow-ups as open ZMOV cases (M10)",
     "Runbook C036"),
]

FREEZE = [
    ("Day −7 (C022)", "List all CRM move requests not yet posted in S/4 (status open or in process). Owner: CRM lead with the move team."),
    ("Day −7 to −4", "Post each one in S/4 (move-in / move-out document and the service order), or close it with the reason recorded. "
                     "A request that cannot be finished is flagged as an open ZMOV case for migration (M10)."),
    ("Day −4 (C025)", "CRM master-data freeze: no new moves in CRM. Urgent move requests are logged by hand (date, customer, premise, move type)."),
    ("After go-live", "Agents enter each logged request in the SCv2 move wizard on day 1. S/4 does not allow two contracts on one installation for the same period, so a move entered twice is rejected."),
    ("Check", "Count of open CRM moves at C025 = moves posted + open ZMOV cases + manual log entries; 0 lost."),
]

TENANTS = [
    ("Development", "Build", "Pilot sizes only (L3.4, L4.3, L4.6, L5.2); all code lists", "S/4 development client"),
    ("Test", "Mock 1 and mock 2", "Full load; timing measured; deltas on after mock", "S/4 test (QA) client"),
    ("Production", "Mock 3 then cutover", "Full load in the cutover weekend: code lists day −9 (C017) and −2 (C028); loads C029–C033; reconcile and deltas C034", "S/4 production client"),
]

XREF = [
    ("L0.3–L0.6", "A5", "—"), ("L1.1–L1.8", "A6", "C017, C028"), ("L2", "B0.1–B0.6", "before C029"), ("L3", "B1", "C029"),
    ("L4.3–L4.4", "B2", "C030"), ("L4.5–L4.6", "B3", "C031"), ("L5", "B4", "C032"), ("L6", "B5", "C033"), ("L7", "B6", "C034"), ("L8", "B7", "C034"),
    ("L9", "Part E", "Smoke tests"),
]

ISSUES = [
    ("Lock reason not in the dropdown, or shown as '-'", "Reason missing in the import, or no S/4 description: fix in S/4, export again (L1.2) and re-import (L1.4)"),
    ("Invoice reversal dropdown empty", "Invoice Reversal Reason not imported: run L1.2–L1.4"),
    ("Meter reading reason missing in Create", "Only 02, 09 and 10 are supported by default; other reasons need a dynamic code list entry and an S/4 enhancement (L1.5)"),
    ("Locks tab or Disconnection Document tab not visible", "Hidden by default – enable by adaptation for the agent roles"),
    ("POD tab missing on the premise", f"{SET} › Utilities › General Settings › Settings › Point of Delivery on"),
    ("Contract accounts not sent", "DRF model not active, DRF_0036 channel missing, or logical port not default: check DRFIMG and SOAMANAGER; see DRFLOG"),
    ("Contract-account delta missing", "FQEVENTS 1031 without FKK_MDG_OUTBOUND, or model inactive"),
    ("Premises arrive in the old format or without Z-fields", "Address methods / BAdI implemented after the load: implement, then re-replicate the range"),
    ("Premise messages fail after an upgrade", "Old 'Replicate Utilities Technical Master Data' configuration or iFlow still active – remove it (L0.3, L0.4)"),
    ("'Value mapping not found'", "Add the code to group NNWW_S4 (L1.7) or to the BP code list (L1.6); restart the failed messages"),
    ("'Message … not supported (interface … binding key …)' in a live screen", "Delete and re-create the SOAMANAGER binding of that isu_c4c_v2_* service"),
    ("Duplicate accounts after a re-run", "External ID Mapping shows two SCv2 IDs for one S/4 ID: keep one, merge or delete the other, fix the mapping (L7.4)"),
    ("Contract list or Moving In & Out empty for a loaded customer", "Not a load error: check the contract service binding (L0.6) and Note 3664153, then the External ID Mapping of the CA and premise (L7.4)"),
    ("Load slower than planned", "Raise parallel tasks or package size within the agreed message volume; split by number range"),
]

NOTES = [
    ("3484932", "New technical-object replication (premise and connection object, V2 service)", "Before L4"),
    ("3572538, 3659632", "Code list mapping download utility (prerequisites of 3691714)", "Before L1.2"),
    ("3691714", "New context fields in the code list mapping download", "Before L1.2"),
    ("3675547", "Code lists Process Variant and Disconnection Activity Status (manual activities in the note)", "Before L1.2"),
    ("3664153", "Locks and active contracts – adjust service definition ISU_C4C_V2_CONTRACTS_GET", "Before L9"),
    ("3691715", "Correct lock status from Get Contract", "Before L9"),
    ("3691733", "Lock status in the contract account (prerequisite 3555616; adjust the service as in the note)", "Before L9"),
    ("3691720", "Blank billing / release reason allowed – adjust ISU_C4C_V2_CA_OVERVIEW (prerequisite 3664153)", "Before L9"),
]

TX_CODES = [
    ("S/4", "SNOTE, SE80, SOAMANAGER, STRUST", "Notes, service definitions, web services, certificates"),
    ("S/4", "SE38 / SA38", "ISU_C4C_V2_CODE_LIST_MAPPING (code lists), ISU_C4C_V2_TECH_OBJECTS_REPL (premises / connection objects)"),
    ("S/4", "DRFIMG, DRFF, DRFOUT, DRFLOG", "DRF customizing, filters, initial load, replication log"),
    ("S/4", "FQEVENTS, SWE2", "Delta: event 1031 (contract account); event linkages (CONNOBJ, PREMISES, ISUPOD)"),
    ("S/4", "SRT_MONI", "Web service message monitor"),
    ("S/4", "SE16, FPL9", "Counts and checks (BUT000, BUT050, BUT0ID, BUT0IS; account balance and locks)"),
    ("Integration Suite", "Monitor › Integrations and APIs › Monitor Message Processing", "iFlow messages"),
    ("SCv2", f"{SET} › Utilities › General Settings", "Code list import; Settings switches"),
    ("SCv2", f"{SET} › Entity; Administration › Utilities › Premise", "Dynamic code lists"),
    ("SCv2", f"{SET} › Business Partners", "BP code lists"),
    ("SCv2", f"{SET} › Integration › Value Mapping / Communication Configurations / External ID Mapping / Message Monitoring", "Integration set-up and checks"),
]

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  S/4HANA to SCv2 Initial Load and Code Lists", f"{VER}  |  {DATE}")
D.title("S/4HANA to SCv2 Initial Load – Step-by-Step Guide",
        "Master data, code lists (lock reasons, meter reading reasons and other codes) and the check of transactional data",
        "Newport News Waterworks – SAP S/4HANA Utilities and SAP Service Cloud V2")
D.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 – S/4HANA Initial Load and Code Lists Guide {VER} ({DATE})"],
    ["Purpose", "The steps to load S/4HANA Utilities master data into SCv2, to bring in every code list the utility screens need, and to prove that S/4 "
                "transactional data (locks, reads, bills, payments, dunning …) shows correctly. One table per phase: step, where, how, check."],
    ["Relation to other documents", "Details steps A5, A6 and B0–B7 of the Data Migration Step-by-Step Guide v1.8 and tasks C017 and C028–C034 of the Cutover Runbook v1.8 "
                                    "(cross-reference in section 12). The CRM 7.0 history load stays in the Step-by-Step Guide v1.8, Part D."],
    ["SAP sources", f"{UG}: 'SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA' (2026-10-22), ch. 5–8. {AO}: 'SAP Service Cloud Version 2, Add-On for "
                    f"Utilities' (2026-11-03), §1.1.1–1.1.3, §1.4.4–1.4.5, §1.5.4, §1.5.8 and the SAP Notes tables. {SG}: 'Set Up Guide for SAP Service Cloud Version 2' "
                    "(2026-11-03), ch. 6 and §27.7–27.9. SAP Utilities V2 service list (April 2026)."],
    ["NNWW sources", "Data Migration Design v1.5 (objects M01–M19), Configuration Guide volumes CG-02 v1.0 (13.2, business-partner code lists S130–S139) and CG-06 v1.0 (7.3 value mapping and code lists; 13.6 lock reasons, meter-reading reasons, Locks tab), BPD-02, BPD-04, BPD-05 and BPD-06 drafts (lock, block and reading reasons)"],
    ["Change in v1.4", "Sources point to the split Configuration Guide volumes: CG-02 for the business-partner code lists (S130–S139) and CG-06 for the "
                       "utilities code lists, locks and meter-reading reasons (7.3, 13.6). The Locks-tab note cites CG-06. Nothing else changed."],
    ["Change in v1.3", "Cross-references updated to the Step-by-Step Guide v1.8, the Cutover Runbook v1.8 and the Data Migration Design v1.5. The steps and tasks "
                       "this guide cites are unchanged; the newer versions align migration timing and attachment codes. Nothing else changed."],
    ["Change in v1.2", "Cross-references point to the Step-by-Step Guide v1.6 and the Cutover Runbook v1.7, which now load points of delivery with the DRF model "
                       "(step B3, task C031, POD delta in B7 / C034). The 'Correction' note in section 12 is replaced by a note that the three documents agree."],
    ["Change in v1.1", "New section 11.1: utility contracts and move documents are not loaded. They are read live from S/4. Includes the cutover rule for moves still "
                       "open in CRM (runbook C022, C025, C036), plus one checklist item and one problem row."],
    ["Notation", "[confirm] = value proposed in a BPD, to be confirmed by the S/4 team. [x] = measured in mock 1. Paths use › between menu levels."],
], [1.6, 5.4], size=8.3)

D.h("1. What Is Loaded, What Is Configured, What Is Read Live", 1)
D.body("S/4HANA is the system of record. Master data reaches SCv2 only by SAP's standard replication. Code lists are exported from S/4 or kept identical by hand. "
       "Utilities transactional data is not copied: SCv2 reads it live from S/4 each time an agent opens a screen. So for transactional data the task is to make it show "
       "correctly, and that depends on the code lists and the master data.")
D.table(["Object", "S/4 source", "How it reaches SCv2", "Phase"], [list(r) for r in WHAT], [2.6, 1.0, 2.9, 0.5], size=7.4)

D.h("2. Order of the Load", 1)
D.body(f"SAP's initial-load order is: contract accounts, then technical objects, then business partners and relationships ({UG} ch. 8). SAP advises starting with "
       "small chunks, checking Message Monitoring, and then increasing the size. Code lists come first because the load and the live screens need them.")
D.table(["Phase", "What", "Why here", "When"], [list(r) for r in ORDER], [0.5, 2.0, 2.9, 1.6], size=7.6)
D.body("Gate rule: start the next phase only when the previous one has 0 failed messages and its check is signed.", bold_lead="Gate.")

D.h("3. Phase 0 – Prerequisites", 1)
D.table(["Step", "What", "How", "Who", "Done when"], [list(r) for r in PREREQ], [0.45, 1.1, 3.55, 0.9, 1.0], size=6.9)

D.h("4. Phase 1 – Code Lists and Value Mapping", 1)
D.body("Four kinds of code list feed the utility screens. Each has its own place. Do not put the utilities lock, block, reversal or reading reasons into "
       "Integration › Value Mapping – they come only from the S/4 import file.")
D.table(["Kind", "Lists", "Where and how", "Steps"], [list(r) for r in CL_KINDS], [1.5, 2.3, 2.6, 0.6], size=7.2)
D.h("4.1 Steps", 2)
D.table(["Step", "What", "How", "Who", "Done when"], [list(r) for r in CL_STEPS], [0.45, 1.0, 3.75, 0.9, 0.9], size=6.9)
D.h("4.2 Table L1-A – The 13 utilities code lists and the NNWW values to confirm", 2)
D.body(f"The list names are SAP's ({AO} §1.4.5 Locks; §1.4.4 invoice reversal; §1.5.4.2 meter reading; §1.5.8 disconnection documents). The NNWW column holds the "
       "values proposed in the BPD drafts. The S/4 team confirms the codes before L1.2.")
D.table(["Code list", "S/4 origin", "Used in SCv2", "NNWW values"], [list(r) for r in CL13], [1.35, 1.35, 1.7, 2.6], size=6.9)
D.h("4.3 Contract-account locks – how they work after the load", 2)
for t in [
    "Locks are not loaded. The Locks tab reads every lock of the contract account and its contracts live from S/4 (Get Locks, Get Contract Details for Locks).",
    "The tab is hidden by default. Enable it by adaptation for the roles that may see or set locks (Configuration Guide CG-06, 13.6 – Contract Account Guide and Collections Config Guide).",
    "The import (L1.4) gives each lock type its reasons. An existing S/4 lock whose reason is missing from the import shows without a proper description, and agents cannot choose that reason.",
    "Agents create, change and delete locks in SCv2 (lock type, reason, start and end date). S/4 stores them (Create / Change / Delete Lock). Billing blocks on contracts use Create, Update and Remove Billing Block with the billing block and release reasons.",
    "Clean the S/4 locks before the load (L2.3, L2.4): SCv2 shows them as they are, including expired or open-ended ones.",
]:
    D.bullet(t)
D.h("4.4 Meter reading reasons", 2)
D.body(f"The export report and the import support reasons 02, 09 and 10 by default ({AO} §1.1.2, §1.5.4.2). These are the only reasons agents enter at NNWW (BPD-06). "
       "Other reasons are created by S/4 processes and only show in the reading history.")
D.table(["Reason", "Meaning", "Created by", "Agent can choose", "In SCv2"], [list(r) for r in MR_REASONS], [0.6, 1.7, 2.6, 0.9, 1.2], size=7.4)
D.body("Adding a reason (for example a customer-read reason) means a dynamic code list entry in SCv2 and an enhancement of the S/4 meter reading service. Raise a change "
       "request first.", bold_lead="Extra reasons.")
D.h("4.5 Other codes the utility screens use", 2)
D.body("These codes are not in SAP's list of imported code lists. Most are read live from S/4. The rows marked 'check' must be tested in the test tenant before UAT.")
D.table(["Codes", "Used in", "How SCv2 gets them"], [list(r) for r in OTHER], [2.6, 1.4, 3.0], size=7.2)

D.h("5. Phase 2 – Cleanse in S/4", 1)
D.body("Run before every mock and the cutover. The Z reports are the migration checks of the Conversion Technical Design.")
D.table(["Step", "Issue", "Action", "Owner"], [list(r) for r in CLEANSE], [0.45, 1.4, 3.85, 1.3], size=7.2)

D.h("6. Phase 3 – Contract Accounts", 1)
D.body(f"Source: {UG} §8.1. Business object DRF_0036, outbound implementation DRF_0036_3, consumer proxy CO_FKK_MDG_CONTRACT_ACCOUNT_BU.")
D.table(["Step", "What", "How", "Check"], [list(r) for r in CA_STEPS], [0.45, 1.0, 3.75, 1.8], size=7.0)

D.h("7. Phase 4 – Connection Objects, Premises and Points of Delivery", 1)
D.body(f"Source: {UG} §8.3 (premise and connection object, new V2 procedure) and §8.4 (POD). The deprecated report ISU_C4C_TECH_OBJECTS_REPL and proxy "
       "CO_UTILITIES_TECHNICAL_OBJEST are not used. PODs use their own DRF model (BO ISU_POD), not the premise report.")
D.table(["Step", "What", "How", "Check"], [list(r) for r in TECH_STEPS], [0.45, 1.1, 3.65, 1.8], size=7.0)

D.h("8. Phase 5 – Business Partners and Relationships", 1)
D.body(f"Source: {UG} §8.5: business partners must use the data replication framework, outbound implementation 986_3.")
D.table(["Step", "What", "How", "Check"], [list(r) for r in BP_STEPS], [0.45, 1.0, 3.55, 2.0], size=7.0)

D.h("9. Phase 6 – Service Products", 1)
D.body("Replicate the service products (Data Migration Design M06) with the product communication configuration. Check that the count equals S/4 and that the products "
       "are visible. Products do not depend on phases 3–5.")

D.h("10. Phase 7 and 8 – Reconcile, Then Switch On the Deltas", 1)
D.table(["Step", "Check", "Method", "Target"], [list(r) for r in RECON], [0.45, 1.1, 4.0, 1.45], size=7.2)
D.body("Switch on the deltas only after L7 is clean, so changes do not overtake the initial load.")
D.table(["Step", "Object", "Switch on", "Test"], [list(r) for r in DELTA], [0.45, 1.3, 3.0, 2.25], size=7.2)

D.h("11. Phase 9 – Transactional Data: Prove It Shows Live", 1)
D.body("Nothing is loaded here. Each row shows where agents see the data, which S/4 service reads it, which code list it needs, and the check after the load.")
D.table(["Data", "Where in SCv2", "S/4 service (isu_c4c_v2_*)", "Code list", "Check"], [list(r) for r in TX], [1.25, 1.25, 1.9, 1.0, 1.6], size=6.6)

D.h("11.1 Utility Contracts and Move Documents Are Not Loaded", 2)
D.body("S/4HANA holds every utility contract and every move-in and move-out document. SCv2 has no contract or move object of its own to load. SAP's initial load covers only "
       f"contract accounts, technical objects, points of delivery and business partners ({UG} ch. 8). Agents see contracts and moves live ({AO} §1.5.9).")
D.table(["Data", "Loaded?", "How SCv2 gets it", "Check"], [list(r) for r in NOT_LOADED], [1.8, 0.9, 3.0, 1.3], size=7.0)
D.body("Contracts and moves show correctly only when the contract account, premise, POD and business partner are loaded and mapped (L7.3, L7.4), and the contract service "
       "binding works (L0.6, Note 3664153).", bold_lead="Dependency.")
D.h("11.2 Cutover Rule for Moves Still Open in CRM", 2)
D.table(["When", "What"], [list(r) for r in FREEZE], [1.3, 5.7], size=7.2)

D.h("12. Tenants, Cutover and Cross-Reference", 1)
D.table(["Tenant", "Run", "Scope", "S/4 source"], [list(r) for r in TENANTS], [1.0, 1.2, 3.4, 1.4], size=7.4)
D.table(["This guide", "Step-by-Step Guide v1.8", "Cutover Runbook v1.8"], [list(r) for r in XREF], [2.3, 2.3, 2.4], size=7.6)
D.body("Step B3 of the Step-by-Step Guide v1.8 and task C031 of the Cutover Runbook v1.8 load the points of delivery with the DRF model (business object ISU_POD, "
       f"model ZSC_INIT_POD), as in L4.5–L4.6 here ({UG} §8.4). The POD delta (SWE2 event ISUPOD) is switched on in B7 / C034. The three documents agree.", bold_lead="POD model.")

D.h("13. Common Problems and Fixes", 1)
D.table(["Problem", "Fix"], [list(r) for r in ISSUES], [2.6, 4.4], size=7.3)

D.h("14. Checklist per Load", 1)
for t in ["L0 prerequisites done in this tenant; all notes implemented; old technical-master-data flow removed.",
          "Code list file exported from the right S/4 client, reviewed and imported; BP code lists and value mapping group in place.",
          "Cleansing L2.1–L2.7 at zero or accepted; locks and billing blocks reviewed.",
          "Contract accounts, premises / connection objects, PODs, business partners and products loaded in order, each with 0 failed messages.",
          "L7 reconciliation signed; External ID Mapping exported; code lists in use all present.",
          "Deltas switched on and tested (cutover and test tenants after mocks).",
          "Phase 9 checks passed: locks, reads, invoices, balances, dunning, plans, deposits, disconnection documents.",
          "Contracts and move documents show live on 10 customers; open CRM moves at C025 fully accounted for (11.2)."]:
    D.bullet(t)

D.h("Appendix A – SAP Notes for Code Lists, Locks and Technical Objects", 1)
D.body(f"From {UG} §8.3.2 and the SAP Notes tables of the {AO}. After each note, adjust the service definition in SE80 as the note says and refresh the SOAMANAGER binding.")
D.table(["SAP Note", "Content", "When"], [list(r) for r in NOTES], [1.3, 4.5, 1.2], size=7.4)

D.h("Appendix B – Transactions and Paths", 1)
D.table(["System", "Transaction / path", "Use"], [list(r) for r in TX_CODES], [1.1, 3.0, 2.9], size=7.2)

D.save(OUT)
print(OUT)
