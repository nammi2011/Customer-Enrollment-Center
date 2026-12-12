# -*- coding: utf-8 -*-
"""NNWW - SCv2 Data Migration Step-by-Step Guide (CRM 7.0 and S/4HANA -> SAP Service Cloud V2).

Operational companion to the Data Migration Design v1.0 (objects M01-M19) and the Conversion
Technical Design v1.0 (SC-C01, SC-C02). SAP facts: Solution Guide for SAP Service Cloud Version 2
ch.45 Data Import and Export (pp.809-824), ch.22 Service Categories (p.497); SCv2 Utilities Integration
with SAP S/4HANA (initial load). Values in [brackets] are measured in mock 1.

Usage: python build_nnww_scv2_data_migration_step_guide.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as _AL; _AL.hook_saves()  # SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"),
                   "Service Cloud", "Latest Docs", "Data Migration", "NNWW_SCv2_Data_Migration_Step_by_Step_Guide_v1.4.docx")
VER, DATE = "v1.4", "12 December 2026"


def _load(fname, stop):
    src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(os.path.dirname(os.path.abspath(__file__)), fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


DMD = _load("build_nnww_scv2_data_migration_design.py", "\n# ================================================================== document\n")
IMP_PATH = "User Menu › System Settings › All Settings › Data Import and Export › Import and Export Data"
IDM_PATH = "User Menu › System Settings › All Settings › Data Import and Export › ID Mapping"

# ---------------------------------------------------------------- content
WHAT_MOVES = [
    # data, source, how it reaches SCv2, part
    ("Business partners (individual customers, accounts), relationships, contacts", "S/4HANA (after CVI)", "Replication – DRF initial load, then delta", "B"),
    ("Contract accounts", "S/4HANA FI-CA", "Replication – DRF initial load, then delta (FQEVENTS)", "B"),
    ("Premises, connection objects, points of delivery", "S/4HANA IS-U", "Replication – ISU_C4C_V2_TECH_OBJECTS_REPL, then delta", "B"),
    ("Service products", "S/4HANA", "Replication – product communication configuration", "B"),
    ("Code lists and value mappings", "S/4HANA customising", "Report ISU_C4C_V2_CODE_LIST_MAPPING + Integration Suite value mapping", "B"),
    ("Org units, employees, business users", "NNWW HR / City directory", "SCv2 Data Import", "C"),
    ("Service catalogs and categories", "Workshop workbook (BPD-03)", "SCv2 Data Import or manual build", "C"),
    ("Interaction history – last 24 months (calls, e-mails, walk-ins, letters) with notes", "CRM 7.0", "Extract → staging → SCv2 Data Import", "D"),
    ("Open CRM follow-ups / service requests that still need work", "CRM 7.0", "Extract → staging → SCv2 Data Import as open Cases, mapped to the 16 case types (Design §5A)", "D"),
    ("Attachments; history older than 24 months", "CRM 7.0 / content server", "Archive (Laserfiche) – linked, not imported", "D"),
    ("Contracts, meter reads, bills, payments, dunning, BPEM, service orders", "S/4HANA", "Not migrated – read live in SCv2 (federated)", "E"),
    ("CRM alerts, IC configuration, CRM middleware tables, CRM products / templates", "CRM 7.0", "Not migrated – retired with CRM", "—"),
]

PREP = [
    # step, what, where / how, who, done when
    ("A1", "Freeze the scope and volumes", "Confirm objects M01–M19 (Data Migration Design §2) and count each in CRM and S/4 (SE16 / reports); record in the migration tracker", "Migration lead + NNWW data owner", "Signed scope list with counts"),
    ("A2", "Set up the migration users", "CRM: ZMIG_EXTRACT (display one-order data and texts, write ZMIG_OUT only). S/4: ZMIG_LOAD (DRFOUT, ISU_C4C_V2_TECH_OBJECTS_REPL, Z reports). SCv2: business role ZMIG_DATA_IMPORT with service sap.crm.service.dataImpexService (SG p.809), External ID Mapping and read of migrated objects", "Security / Basis + SCv2 admin", "Users can log on; no master-data change access"),
    ("A3", "Build the staging area", "Schema MIG_SC on the secured NNWW server: MIG_IR_RAW, MIG_IR_NOTE, MIG_IR_ATT, ZMIG_CHANNEL, ZMIG_CATEGORY, MIG_IDMAP, MIG_IR_TGT, MIG_IR_ERR, ZMIG_NOTETYPE, ZMIG_CASETYPE, ZMIG_STATUS, ZMIG_PRIO (+ ZMIG_RUNLOG in CRM); encrypted, named access only; SFTP with key authentication", "Integrator", "Tables created; SFTP test file transferred"),
    ("A4", "Transport SCv2 configuration", "Extension fields Original Date, Original Agent, CRM Reference, Contract Account, Premise on Phone Call, Task, Email, Case; note type ZMIG (assignment and rules in A4a); link type ZLFC with attachment types ZDTH / ZBNK; category 'Migrated – other'; the 16 case types with status schemas ZA / ZF / ZR, priorities (no High) and routing rule tables (Configuration Guide v1.4)", "SCv2 admin", "Fields visible in the import templates (download one to check)"),
    ("A4a", "Set up note types for migrated notes", "Note Types Assignment: assign ZMIG to Phone Call, Email, Task and Case (plus Account and Individual Customer if customer-level CRM notes are migrated) – Enabled on, Internal on, Updatable By None, Deletable By None, no Max Count, so migrated history cannot be changed. Map the CRM 7.0 text types (text determination procedures of the interaction-record and service-request transaction types, BP texts) in table ZMIG_NOTETYPE: default every text type → ZMIG, keeping the CRM text type as the first line of the note; map a text type to a live type (e.g. ZRES) only where the BPD-03 workshop asks for it. A note type cannot be unassigned once a note exists, so do this before Mock 1", "SCv2 admin + NNWW Customer Service", "Assignment screenshot filed; ZMIG_NOTETYPE signed in the BPD-03 workshop (forms, notes, attachments)"),
    ("A5", "Set up the S/4 → SCv2 integration", "Communication system and arrangements, isu_c4c_v2_* iFlows deployed in Integration Suite, custom exits for Z-fields (configuration); message log level Info; one-off initial-load message volume agreed with SAP", "Integrator + Basis", "Test BP replicates end to end; no failed messages"),
    ("A6", "Load code lists and value mappings first", "Run report ISU_C4C_V2_CODE_LIST_MAPPING in S/4; load value-mapping groups in Integration Suite; check that every S/4 code used in active data has a SCv2 value", "Integrator", "No 'value mapping not found' errors in a 100-record sample"),
    ("A7", "Agree the mapping tables", "ZMIG_CHANNEL (IR category → Phone Call / Email / Task / Case) and ZMIG_CATEGORY (CRM class / action → SCv2 category path) signed off in the BPD-03 workshop; for open items ZMIG_CASETYPE (CRM transaction / category → one of the 16 case types), ZMIG_STATUS (open status → Open / In Process / Z3 / Z7) and ZMIG_PRIO (→ Immediate / Urgent / Normal / Low, no High) signed by each BPD owner (Design §5A)", "NNWW Customer Service + BPD owners + integrator", "All five tables signed"),
    ("A8", "Plan the mocks", "Mock 1 (build, 1 sample month), Mock 2 (full, before UAT), Mock 3 (timed dress rehearsal on PRD, then reset)", "Migration lead", "Dates in the project plan"),
]

CLEANSE = [
    ("B0.1", "Duplicate business partners", "Run ZSC_MIG_CHK_DUP; merge confirmed pairs in S/4 (keep the BP with the active contract)", "NNWW Customer Service"),
    ("B0.2", "Addresses", "Run ZSC_MIG_CHK_ADDR (address usages, USPS); correct in S/4", "NNWW Customer Service"),
    ("B0.3", "Contract-account locks", "Run ZSC_MIG_CHK_LOCK; correct lock inconsistencies in S/4", "Integrator + Billing"),
    ("B0.4", "Technical master data", "Run ZSC_MIG_CHK_TMD (premise – connection object – installation – PoD); fix orphans in S/4", "Integrator + Metering"),
    ("B0.5", "Z-fields only in CRM; alert values", "Run ZSC_MIG_CHK_ZFLD; move bankruptcy, critical-need, jurisdiction and other values into the S/4 Z-fields so they replicate; check the values behind alerts A01–A08 (critical need, disconnection pending, bankruptcy, arrangement, cash only, estimated reads, lead service line, backflow overdue) are complete – the S/4 alert logic G12 reads them live", "Integrator + NNWW data owner"),
    ("B0.6", "Re-run all checks", "Repeat B0.1–B0.5 until the open-item count is zero or accepted by the data owner", "NNWW data owner"),
]

S4_LOAD = [
    # step, object, how (transaction / report and settings), check
    ("B1", "Contract accounts (M03)", "S/4 transaction DRFOUT › replication model ZSC_INIT_CA (outbound implementation DRF_0036_3, BO DRF_0036) › Replication Mode = Initial › filter: active accounts › run in background, parallel tasks [4], PACK_SIZE_BULK 20",
     "Integration Suite Message Monitoring: no failed messages; SCv2 Contract Accounts count = S/4 count (ZSC_MIG_RECON)"),
    ("B2", "Premises and connection objects (M04)", "S/4 report ISU_C4C_V2_TECH_OBJECTS_REPL in background (SE38 / SM36) › object type Premise, then Connection Object › package size [500]; BAdI ISU_C4C_V2_TECH_OBJS_REPL fills Z-fields",
     "Counts match; open 10 premises in SCv2 and compare address and Z-fields"),
    ("B3", "Points of delivery and premise links (M05)", "Same report, object type Point of Delivery – only after B2 has finished without errors",
     "Every premise has its PoD (ZSC_MIG_RECON orphan list empty)"),
    ("B4", "Business partners, relationships, contacts (M01, M02, M13)", "DRFOUT › replication model ZSC_INIT_BP (outbound implementation 986_3) › Mode Initial › filter per BP grouping (residential, business, contacts) › parallel tasks [4]",
     "BP counts per grouping match; Z-field values present on a 50-record sample; landlord (Z01) and authorised-party (Z02) relationships present per the relationship mapping (Design §5B)"),
    ("B5", "Service products (M06)", "SCv2 communication configuration 'Replicate Product from SAP S/4HANA' › initial replication run (service products only)",
     "Products visible in SCv2; count matches"),
    ("B6", "Reconcile and export the ID mapping", "S/4 report ZSC_MIG_RECON (counts by object and status vs. SCv2) › in SCv2: " + IDM_PATH + " › Export (Accounts, Individual Customers, Contacts, Products) › load the file into staging table MIG_IDMAP",
     "No S/4 ID without a SCv2 mapping; MIG_IDMAP loaded"),
    ("B7", "Switch on the deltas", "FQEVENTS event 1031 active (contract account); SWE2 event linkage for premise / connection-object events; DRF change pointers for BP (BDCP2) – only after B6 is clean",
     "Change a test BP and a test contract account in S/4 → change arrives in SCv2 within minutes"),
]

SCV2_MASTER = [
    ("C1", "Enable ID mapping", IDM_PATH + " › Configuration › Enable ID Mapping for Organizational Unit, Employees, Products (SG p.823). External keys used in the create file are then kept and can be referenced by other imports",
     "Switch on for each entity"),
    ("C2", "Org units (M07)", IMP_PATH + " › Download Template › entity Organizational Unit › CSV › fill (external key = NNWW org code; parent external key for the hierarchy) – including the nine service-unit queues used by the routing rule tables › Import › Create",
     "Org tree visible under Organization; parent links correct; nine queues present"),
    ("C3", "Employees (M07)", "Same path › entity Employee › external key = NNWW employee number; org unit by external key; secondary org units for cross-trained staff (BPD-03)",
     "Employees assigned to the right org units and secondary queues"),
    ("C4", "Business users (M07)", "Same path › entity User (or create from employee) › assign business roles from the Business Role Matrix; IAS federation for log-on",
     "Test user logs on with City SSO and sees the right workspace"),
    ("C5", "Service catalogs and categories (M08)", "Build the four catalogs (Billing & Payments, Customer & Account, Metering & Field, Regulatory) in Service Categories or export the template, fill the hierarchy (max 4 levels) and import (SG p.497) › Activate the catalog",
     "Category IDs are permanent and a deactivated category can't be reactivated – import into the test tenant first and check before activating in production"),
]

IMPORT_HOWTO = [
    ("1", "Download a fresh template", IMP_PATH + " › Download Template › choose the entity › File Type CSV › Complete Entity on (root + sub-entities, zip) or off (root only / selected sub-entities). Download a new template for every import and never rename it (SG p.810–811)"),
    ("2", "Fill the template", "UTF-8 CSV (check by Save As › Encoding UTF-8 in Notepad); external_key on every row (mandatory for complete-entity import); parent_external_key links sub-entities; extension-field labels without commas or semicolons; max 50,000 rows per CSV or 25,000 per XLSX (SG p.814)"),
    ("3", "Build the zip", "Select the CSV files themselves (not the folder, not the code-list files) › right-click › compress. Keep the blank attachment template in the zip – attachments themselves can't be imported (SG p.814)"),
    ("4", "Simulate", "Import › Create › Complete Entity or Individual Entities › Simulation Mode on › upload › Preview Sample Data shows the first 10 rows › Import Data. Simulation checks file and data types, not hierarchy links"),
    ("5", "Import", "Repeat with Simulation Mode off; Initial Load switch on for migration files (relaxes checks); Import Data"),
    ("6", "Monitor", "Task list: New › In Process › Completed or Completed With Errors › download the error file, fix the rows, re-import only those rows. A task can be cancelled while New or In Process"),
    ("7", "Keep the evidence", "Task logs are kept about one month – download each log and error file to the staging area after every run (SG p.810)"),
    ("Note", "Audit fields", "Created by / on are set to the import user and time; originals go into the Original Date and Original Agent extension fields (SG p.811)"),
]

CRM_TX = [
    # step, what, how, check
    ("D1", "Test extract", "CRM: SE38 › ZSC_MIG_IR_EXTRACT › P_FROM = today − 24 months, P_TO = cut-off D1, S_PROCTY / S_CHANNEL = in-scope types, P_TEST = X (counts only)",
     "Counts per process type equal SE16 counts on CRMD_ORDERADM_H"),
    ("D2", "Bulk extract – history", "Same report, P_TEST blank, P_PATH = ZMIG_OUT, P_PACK 5,000, background job › files: interactions, notes, attachment links › SFTP to staging",
     "ZMIG_RUNLOG shows the run with counts; files arrive in staging"),
    ("D3", "Extract open follow-ups", "Same report with P_OPEN = X (separate file for open service requests M10). First ask supervisors to close what can be closed in CRM – routine inquiries are closed, not migrated as cases (BPD-03)",
     "Open-item list agreed with NNWW supervisors, each item with a target case type"),
    ("D4", "Load to staging", "Load files into MIG_IR_RAW, MIG_IR_NOTE, MIG_IR_ATT with RUN_ID",
     "Row counts in staging = extract counts"),
    ("D5", "Transform", "Run rules T01–T11: T01 resolve BP via MIG_IDMAP (no hit → MIG_IR_ERR); T02 entity via ZMIG_CHANNEL; T03 category via ZMIG_CATEGORY (default 'Migrated – other'); T04 subject; T05 Original Date / Agent; T06 notes as HTML, note type via ZMIG_NOTETYPE (default ZMIG), first line '[CRM <text ID> <description>]'; T07 status; T08 contract account / premise; T09 external_key = CRM object ID; T10 UTF-8 clean-up; T11 chunk by entity and month (≤45,000 rows CSV); open items only: T12 case type via ZMIG_CASETYPE (no hit → MIG_IR_ERR), T13 status via ZMIG_STATUS, T14 priority via ZMIG_PRIO plus the save rules imports do not trigger (critical need or disconnection pending → Urgent; ZINC → Immediate)",
     "MIG_IR_RAW = MIG_IR_TGT + MIG_IR_ERR for every entity"),
    ("D6", "Decide the rejects", "NNWW Customer Service reviews MIG_IR_ERR (mainly 'BP not in SCv2'): link to another BP, or archive only",
     "Every reject has a decision"),
    ("D7", "Import Phone Calls", IMP_PATH + " › Import › Create › entity Phone Call › Initial Load on › one file per month (IR_PhoneCall_yyyymm_nn); several import tasks in parallel",
     "Each task Completed; error rows fixed and re-imported"),
    ("D8", "Import Tasks (walk-in, letter, other)", "Same, entity Task, status Completed, due date = original date",
     "As D7"),
    ("D9", "Import E-mails", "Same, entity Email – create only, no update. Before re-running a file, check which rows already exist (no duplicate protection on update)",
     "As D7; no duplicate e-mails"),
    ("D10", "Import notes", "Notes sub-entity with parent external_key and note type ZMIG – after the parent entity file has completed (or in the same complete-entity zip)",
     "Sample of 50 interactions shows the notes"),
    ("D11", "Import open cases (M10)", "Entity Case › case type (T12), status (T13), priority (T14), category, extension fields CRM Reference, Contract Account, Premise › notes as above. No ZBPM cases are imported – back-office exceptions reach SvC from S/4 events (D4) after go-live",
     "Open-case count per case type = agreed open-item list; cases appear in the right queues"),
    ("D12", "Link attachments and old history", "Attachment-link file (MIG_IR_ATT) → archive / Laserfiche; link type ZLFC on the SCv2 record points to the archive document; deceased and bankruptcy evidence carry attachment types ZDTH / ZBNK (BPD-01). History older than 24 months is extracted to the archive only",
     "Archive link opens from a sample record"),
    ("D13", "Delta at cutover", "ZSC_MIG_IR_EXTRACT with P_DELTA = X (D1 → freeze) › repeat D4–D11 for the delta only. CRM is already read-only (Friday 18:00), so no record can be missed",
     "Delta counts reconcile; no CRM activity after freeze"),
]

S4_TX = [
    ("Contracts, move-in / move-out history", "Read live from S/4 in the customer and premise views", "Open 10 customers; contract list matches S/4 (EC60 / ES20)"),
    ("Bills, invoices, payments, balances", "Read live (Contract Account › Financials)", "Balance on 10 accounts = FPL9"),
    ("Meter reads and consumption", "Read live (premise / PoD); Utilities Insights summary uses 12 billed cycles. AMI interval data stays in Sentryx / S/4 (outside SvC) – agents open Sentryx by link", "Last read on 10 premises = EL31 / EA60; Sentryx link opens"),
    ("Dunning, locks, installment plans, BPEM cases", "Read live (Contract Account tabs, Exceptions tab); open BPEM stays in S/4 – new exceptions reach SvC as ZBPM cases through D4 after go-live", "Locks on 10 accounts match S/4"),
    ("Alerts A01–A08", "Calculated live by the S/4 alert logic (G12) from the values checked in B0.5; A09–A12 calculated in SvC", "Alerts on 20 sample customers match their S/4 values"),
    ("Service orders / notifications (field work)", "Stay in S/4; SCv2 creates new ones through the integration and reads status", "Create a test order from SCv2 and see it in S/4"),
    ("Open S/4 workflow items", "Stay in S/4 – no copy to SCv2", "—"),
]

RECON = [
    ("R1", "Record counts", "Source vs. SCv2 per object and status (ZSC_MIG_RECON for S/4 objects; MIG_IR_RAW vs. MIG_IR_TGT vs. import task logs for CRM history)", "100 % or every difference explained"),
    ("R2", "Field sample", "200 random records per object compared field by field (SCv2 export vs. source)", "≥ [99] %; 100 % on mandatory fields"),
    ("R3", "Referential integrity", "Every interaction and case has an account; every premise has a PoD; no unmapped S/4 ID", "100 %"),
    ("R3a", "External ID Mapping reconciliation", "SCv2: User Menu › System Settings › All Settings › Integration › External ID Mapping › Mapping of = Account, Individual Customer, Contact, Contract Account, Premise, Point of Delivery › Communication System = S/4 PRD › Search › export per entity. Compare with ZSC_MIG_RECON and MIG_IDMAP: (1) every in-scope S/4 ID has exactly one mapping (unmapped); (2) no S/4 ID mapped to two SCv2 records and no SCv2 record holding two S/4 IDs (duplicates); (3) no SCv2 customer without an S/4 mapping other than agreed SCv2-only records (orphans, e.g. created manually before replication); (4) every migrated interaction and open case sits on a mapped customer. Open 20 records per entity in SCv2 and check that utilities data loads from S/4. Fix: correct the external ID or merge the duplicate, then reprocess the failed messages; log every manual change", "100 % mapped; 0 duplicates; 0 orphans; manual fixes logged"),
    ("R3b", "Open cases by case type", "Open cases per case type, status, priority and queue vs. the agreed open-item list (Design §5A); no ZBPM imported; no High priority", "100 %; every case in the right queue"),
    ("R3c", "Relationships and alerts", "Landlord (Z01) and authorised-party (Z02) relationships per account vs. the source, with no Z01 / Z02 swap; alerts on 20 sample customers whose S/4 values are set (E5)", "100 % on the sample"),
    ("R4", "Integration messages", "Message Monitoring free of failed initial-load messages", "0 unresolved"),
    ("R5", "Business validation", "NNWW users open 50 customers and compare CRM and S/4 with SCv2 (history, notes, contract account, premise, balances)", "Signed by the NNWW data owner"),
    ("R6", "Evidence", "Import logs, error files, recon reports and sign-offs stored in the migration folder", "Complete per mock and go-live"),
]

CUTOVER = [  # offsets count back from go-live Monday; task numbers of the Cutover Plan v1.4
    ("T-28 (C007, C008)", "Mock 3 signed off. Bulk CRM history (24 months → D1) extracted, loaded to staging and transformed (D1, D2, D4, D5). Nothing is imported into SCv2 production yet", "Integrator"),
    ("T-21 (C009)", "Rejected rows decided (D6)", "NNWW Customer Service"),
    ("T-9 (C017)", "Code lists, value mappings, catalogs and case types re-checked in production (A6, C5)", "Integrator"),
    ("T-7 (C022)", "Open CRM follow-ups closed or flagged for migration (D3)", "NNWW supervisors"),
    ("T-5 (C023)", "Final cleansing-check runs (B0.1–B0.6)", "NNWW + integrator"),
    ("Fri 18:00 (C026)", "CRM set to read-only for users; S/4HANA conversion runs", "Cutover manager"),
    ("Sat (C029–C033)", "S/4 initial loads B1 → B2 → B3 → B4 → B5", "Integrator"),
    ("Sat (C034)", "B6 reconcile + ID-mapping export; B7 deltas on. No history import before the mapping is complete", "Integrator"),
    ("Sat (C035)", "Delta extract D1 → freeze (D13). Run rule T01 again for the bulk history with the production ID mapping. Then import bulk and delta: D7 → D8 → D9 → D10", "Integrator"),
    ("Sat (C036)", "Open cases with notes and archive links (D11, D12)", "Integrator"),
    ("Sat 20:00 (CP3)", "Reconciliation R1–R4 incl. R3a External ID Mapping, R3b and R3c", "Integrator"),
    ("Sun (C042, CP4)", "Business validation R5; go-live decision", "NNWW data owner, steering committee"),
    ("Sun 17:00 (C044)", "E-mail channels and Zoom switched to SCv2", "Integrator + City IT"),
    ("Mon 08:00 (C047)", "Go-live", "Cutover manager"),
    ("T+60 (C056)", "CRM read-only period ends; archive extract (history > 24 months, attachments) verified; CRM decommissioned; staging data deleted (≤90 days)", "Integrator + City IT"),
]

ISSUES = [
    ("'Value mapping not found' in Message Monitoring", "Add the missing code to the value-mapping group (A6) and restart the failed messages"),
    ("BP not in SCv2 (rule T01)", "Row stays in MIG_IR_ERR; check the BP replicated (B4) – if it should exist, re-replicate the BP and re-run the chunk"),
    ("Import task 'Completed With Errors'", "Download the error file, fix the rows in staging, regenerate and import only the affected rows"),
    ("'Operation failed. Please contact the support team'", "Import the file again; if it persists, raise an SAP incident (SG p.815)"),
    ("Hierarchy errors after a clean simulation", "Simulation doesn't check parent links – load parents first (org units before employees, entity before notes)"),
    ("Duplicate e-mails after a re-run", "Email is create-only: delete duplicates via Import › Delete with the technical IDs, then fix the run procedure"),
    ("Category mapped to 'Migrated – other'", "Extend ZMIG_CATEGORY for the next mock; for go-live, accept or correct in SCv2"),
    ("Initial load slower than planned", "Raise parallel tasks / package size within the agreed message volume; split by BP grouping or region"),
]

# ---------------------------------------------------------------- document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Data Migration Step-by-Step Guide", f"{VER}  |  {DATE}")
D.title("Data Migration – Step-by-Step Guide", "Moving master data and transactional data from CRM 7.0 and SAP S/4HANA into SAP Service Cloud V2",
        "Newport News Waterworks – CRM 7.0 replacement")
D.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 Data Migration Step-by-Step Guide {VER} ({DATE})"],
    ["Purpose", "The run book a migration consultant follows in each mock and at cutover: what to do, where, in which order, and how to check it"],
    ["Basis", "Data Migration Design v1.3 (objects M01–M19, BPD mapping §2A / §5A / §5B, mocks, reconciliation); Conversion Technical Design v1.1; Cutover Plan v1.4; Configuration Guide v1.4 (BPD decisions); SAP Solution Guide for SCv2 ch.45 Data Import and Export; SCv2 Utilities Integration with SAP S/4HANA (initial load)"],
    ["Values in [brackets]", "Measured in mock 1 and updated before mock 2"],
    ["Change in v1.4", "Part G aligned with the Cutover Plan v1.4: the bulk history is staged four weeks before go-live and imported on the cutover Saturday, after the ID mapping (v1.3 showed the import at T-4 weeks). CRM becomes read-only before the delta extract, not after it (D13). Rule T01 runs again with the production ID mapping"],
    ["Change in v1.3", "Aligned with the latest BPD details (Data Migration Design v1.2, Configuration Guide v1.4): BPD rules in the migration (§1A); open items mapped to the 16 case types with status and priority tables (A7, rules T12–T14, D11); nine service-unit queues and secondary org units (C2, C3); four catalogs (C5); Z01 landlord / Z02 authorised party relationships (B4; role codes corrected 11 December 2026); alert values A01–A08 (B0.5, E5); evidence attachment types ZDTH / ZBNK (D12); checks R3b and R3c"],
    ["Change in v1.2", "Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)"],
    ["Change in v1.1", "Step R3a External ID Mapping reconciliation (unmapped, duplicate and orphan checks per entity; fix-and-reprocess rule); step A4a note types for migrated notes (ZMIG assignment and read-only rules, CRM text type mapping table ZMIG_NOTETYPE, rule T06)"],
], [1.5, 5.5], size=8.5)

D.h("1. What Moves, From Where, and How", 1)
D.body("Three rules decide the method. S/4HANA is the system of record, so customer, contract-account, premise and product master data reach SCv2 only by standard replication from S/4 – never by importing CRM copies. Utilities transactional data (contracts, reads, bills, payments, dunning) is not migrated: SCv2 reads it live from S/4. Only data SCv2 owns – interaction history, open follow-ups, notes, organisation, catalogs – is imported with SCv2 Data Import.")
D.table(["Data", "Source", "How it reaches SCv2", "Part"], [list(r) for r in WHAT_MOVES], [2.5, 1.3, 2.6, 0.6], size=7.4)
D.h("Order at a glance", 2)
for t in ["Part A – prepare users, staging, configuration, integration, code lists and mapping tables.",
          "Part B – cleanse in S/4, then replicate contract accounts → premises / connection objects → points of delivery → business partners → products; reconcile; switch on deltas.",
          "Part C – import SCv2-owned master data: org units → employees → users → catalogs.",
          "Part D – extract CRM interaction history and open follow-ups, transform in staging, import phone calls, tasks, e-mails, notes and open cases; archive attachments and older history.",
          "Part E – check that S/4 transactional data shows live in SCv2 (nothing to load).",
          "Part F – reconcile and sign off. Part G – cutover sequence."]:
    D.bullet(t)

D.h("1A. BPD Rules in the Migration", 1)
D.body("The Configuration Guide v1.4 decisions that change what is loaded or how. Mapping detail is in the Data Migration Design v1.3, §5A (case types, statuses, priorities) and §5B (relationships, evidence, alert values).")
D.table(["BPD", "What the migration delivers", "Decisions that shape it"], [list(r) for r in DMD["MIG_BPD"]], [0.7, 2.8, 3.5], size=7.2)

D.h("2. Part A – Preparation", 1)
D.table(["Step", "What", "Where / how", "Who", "Done when"], [list(r) for r in PREP], [0.4, 1.2, 3.0, 1.2, 1.2], size=7.0)

D.h("3. Part B – Master Data from S/4HANA (Replication)", 1)
D.h("B0. Cleanse in S/4 before every load", 2)
D.table(["Step", "Issue", "Action", "Owner"], [list(r) for r in CLEANSE], [0.5, 1.5, 3.6, 1.4], size=7.4)
D.h("B1–B7. Initial load and deltas", 2)
D.body("Run strictly in this order – each object references the one before it. Start the next step only when the previous one has no failed messages.")
D.table(["Step", "Object", "How (transaction, report, settings)", "Check before the next step"], [list(r) for r in S4_LOAD], [0.4, 1.3, 3.3, 2.0], size=7.0)

D.h("4. Part C – SCv2-Owned Master Data (Data Import)", 1)
D.table(["Step", "Object", "How", "Check"], [list(r) for r in SCV2_MASTER], [0.4, 1.3, 3.5, 1.8], size=7.2)
D.h("How to run any SCv2 import", 2)
D.table(["#", "Action", "Detail"], [list(r) for r in IMPORT_HOWTO], [0.4, 1.3, 5.3], size=7.4)

D.h("5. Part D – Transactional Data from CRM 7.0", 1)
D.body("Scope: 24 months of interaction history (≈230,000+ records with notes) and the CRM follow-ups still open at freeze. Each record keeps its CRM object ID as the external key, so a re-run updates instead of duplicating (except Email, which is create-only).")
D.table(["Step", "What", "How", "Check"], [list(r) for r in CRM_TX], [0.4, 1.2, 3.6, 1.8], size=7.0)
D.h("Note types for migrated notes", 2)
D.body("Every migrated note needs a note type that is assigned to its parent object, or the notes file (D10) fails. The design keeps history read-only and separate from live notes:")
D.table(["CRM 7.0 source text", "SCv2 note type", "Rules (Note Types Assignment)", "Decision"], [
    ["All interaction-record texts (call notes, e-mail body summary, internal notes)", "ZMIG Migrated note", "Internal on; Updatable By None; Deletable By None", "Default"],
    ["Service-request / follow-up texts on records migrated as open cases (D11)", "ZMIG", "Same – agents add new notes with the live types (ZINT, ZRES …)", "Default"],
    ["Resolution or reply text, if NNWW wants it searchable as a resolution", "ZRES Resolution (optional)", "Live rules from the Configuration Guide §4.4", "BPD-03 workshop"],
    ["Business-partner texts (customer remarks) – only if in migration scope", "ZMIG on Account / Individual Customer", "Internal on; Updatable By None; Deletable By None", "BPD-01 workshop"],
], [2.3, 1.4, 2.0, 1.3], size=7.0)
D.body("Fill ZMIG_NOTETYPE from the text determination procedures in CRM (SPRO › CRM › Basic Functions › Text Management) for the transaction types in scope; list each text ID with its count from Mock 1 extraction. A text type without an entry falls back to ZMIG.")
D.h("Load order inside Part D", 2)
D.body("Business partners (Part B) → Phone Calls → Tasks → E-mails → Notes → open Cases → archive links. Bulk history is loaded four weeks before go-live; only the delta from D1 to freeze is loaded on the cutover weekend.")

D.h("6. Part E – Transactional Data from S/4HANA (Not Migrated)", 1)
D.body("Nothing is loaded for these objects. The migration task is to prove that SCv2 shows them live and correctly after the master data is replicated.")
D.table(["Data", "In SCv2", "Check after Part B"], [list(r) for r in S4_TX], [2.0, 2.8, 2.2], size=7.4)

D.h("7. Part F – Reconciliation and Sign-off", 1)
D.table(["Step", "Check", "Method", "Target"], [list(r) for r in RECON], [0.4, 1.3, 3.7, 1.6], size=7.4)

D.h("8. Part G – Cutover Sequence", 1)
D.table(["When", "Activity", "Owner"], [list(r) for r in CUTOVER], [1.1, 4.6, 1.3], size=7.4)
D.body("Mock runs follow the same order: mock 1 with one sample month in the test tenant, mock 2 full in the test tenant (UAT data), mock 3 timed in production and then reset. Record the duration of every step in mock 1 and replace the [x] values.")

D.h("9. Common Problems and Fixes", 1)
D.table(["Problem", "Fix"], [list(r) for r in ISSUES], [2.6, 4.4], size=7.4)

D.h("10. Checklist per Run", 1)
for t in ["Migration users active; staging cleared for the new RUN_ID.",
          "Cleansing checks B0.1–B0.5 at zero or accepted.",
          "Code lists and value mappings current (A6).",
          "B1–B5 done in order without failed messages; B6 clean; B7 deltas on (cutover only).",
          "C1–C5 done (first run per tenant only).",
          "D1–D12 done; rejects decided; every open item has a case type; evidence downloaded within the 1-month log window.",
          "R1–R6 met and signed; durations recorded for the next mock."]:
    D.bullet(t)

D.save(OUT)
print(OUT)
