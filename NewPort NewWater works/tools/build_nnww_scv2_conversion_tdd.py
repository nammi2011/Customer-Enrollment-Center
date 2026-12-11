# -*- coding: utf-8 -*-
"""NNWW - Technical Design Document (v1.0 draft) for the SCv2 conversions SC-C01 (interaction history migration)
and SC-C02 (initial load and data cleansing).

Reuses the Data Migration Design data (objects, mapping, cleansing, sequence, mocks, reconciliation, cutover)
and the conversion FS, so all documents stay aligned. Custom object names are proposals (Z namespace).

Usage: python build_nnww_scv2_conversion_tdd.py
"""
import os, sys
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_scv2_alignment as _AL; _AL.hook_saves()  # any remaining SC ID → master-list wording

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Conversion_Technical_Design_v1.1.docx")
FIG = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2", "fig_conversion_dataflow.png")
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


DM = load("build_nnww_scv2_data_migration_design.py", "# ================================================================== document")
FG = load("build_nnww_scv2_solution_design_figures.py", "# ---------------------------------------------------------------- Figure 1")
OBJ = {o[0]: o for o in DM["OBJECTS"]}

# ================================================================== figure: conversion data flow
box, arrow, legend = FG["box"], FG["arrow"], FG["legend"]
fig, ax = plt.subplots(figsize=(16, 8.2), dpi=170)
ax.set_xlim(0, 16); ax.set_ylim(0.5, 9.4); ax.axis("off")
ax.text(0.2, 9.3, "Conversion data flow – initial load (top) and interaction history migration (bottom)",
        fontsize=11.5, fontweight="bold", color=FG["TXT"], va="top")
legend(ax, 0.3, 8.62, [("s4", "S/4HANA Utilities"), ("btp", "SAP Integration Suite"), ("scv2", "SAP Service Cloud V2"),
                       ("ext", "CRM 7.0 / staging"), ("retire", "Archive")], step=3.0)
# SC-C02 lane
box(ax, 0.3, 5.3, 3.4, 2.9, "S/4HANA Utilities", "Cleansing checks\n ZSC_MIG_CHK_ADDR / LOCK / TMD\n\nDRF_0036 contract accounts\nISU_C4C_V2_TECH_OBJECTS_REPL\nDRF 986_3 business partners\nProduct replication", "s4")
box(ax, 4.6, 5.3, 3.2, 2.9, "Integration Suite", "isu_c4c_v2_* iFlows\nCustom exits for Z-fields\nValue mapping\nMessage monitoring", "btp")
box(ax, 8.7, 5.3, 3.4, 2.9, "SCv2 tenant", "Contract Account\nPremise / PoD\nAccount / Individual Customer\nProduct\nExternal ID Mapping", "scv2")
box(ax, 12.9, 5.3, 2.8, 2.9, "Reconciliation", "ZSC_MIG_RECON (S/4)\nID-mapping export\ncompare\nCount + sample checks", "ext")
arrow(ax, 3.7, 6.75, 4.6, 6.75, label="SOAP (bulk)", lfs=7)
arrow(ax, 7.8, 6.75, 8.7, 6.75, label="SOAP", lfs=7)
arrow(ax, 12.1, 6.75, 12.9, 6.75, label="export", lfs=7)
# SC-C01 lane
box(ax, 0.3, 1.0, 3.4, 3.4, "CRM 7.0", "ZSC_MIG_IR_EXTRACT\n one-order header, partner,\n status, category, texts\n\nBulk: 24 months → D1\nDelta: D1 → freeze", "ext")
box(ax, 4.6, 1.0, 3.2, 3.4, "Migration staging", "Schema MIG_SC\n MIG_IR_RAW / MIG_IR_NOTE\n MIG_IR_TGT / MIG_IR_ERR\nMapping tables\n ZMIG_CHANNEL / ZMIG_CATEGORY\nChunker ≤25k XLSX / ≤50k CSV", "ext")
box(ax, 8.7, 1.0, 3.4, 3.4, "SCv2 Data Import", "Phone Call / Task / Email\n+ Notes (ZMIG)\nOpen items → Case\nExternal key = CRM ID\nOriginal date / agent\n in extension fields", "scv2")
box(ax, 12.9, 1.0, 2.8, 3.4, "Archive", "History > 24 months\nAttachments (ZLFC link)\nRead-only, City\nretention policy", "retire", dashed=True)
arrow(ax, 3.7, 2.7, 4.6, 2.7, label="CSV (SFTP)", lfs=7)
arrow(ax, 7.8, 2.7, 8.7, 2.7, label="files / API", lfs=7)
ax.plot([2.0, 2.0, 14.3], [1.0, 0.72, 0.72], ls="--", color="#3D4A42", lw=1.3)
arrow(ax, 14.3, 0.72, 14.3, 1.0, ls="--", label="M12 / M17 archive extract", lx=8.2, ly=0.72, lfs=7)
arrow(ax, 10.4, 5.3, 10.4, 4.4, ls="--", label="ID-mapping export (BP → SCv2 ID)", lx=10.4, ly=4.85, lfs=7)
arrow(ax, 10.2, 4.4, 6.2, 4.4, ls="--")
fig.savefig(FIG, bbox_inches="tight", facecolor="white")
plt.close(fig)

# ================================================================== data
COMPONENTS = [
    ("Source – CRM 7.0", "Production client (read-only extract user)", "History", "Extract program ZSC_MIG_IR_EXTRACT writes UTF-8 CSV to the application server; transferred by SFTP to staging"),
    ("Source – S/4HANA Utilities", "QAS for mocks 1–2, PRD for mock 3 copy and go-live", "Initial load", "Standard replication (DRF, ISU_C4C_V2_TECH_OBJECTS_REPL) plus Z cleansing-check and reconciliation reports"),
    ("Migration staging", "Integrator-managed database schema MIG_SC on a secured NNWW server (tool to be confirmed: SQL database or SAP HANA Cloud)", "History", "Holds raw extract, mapping tables, transformed rows, errors; generates load files"),
    ("SAP Integration Suite", "NNWW tenant – dev / test / prod", "Initial load", "Standard isu_c4c_v2_* iFlows, value mapping, custom exits for Z-fields; message monitoring"),
    ("SAP Service Cloud V2", "Test tenant for mocks 1–2, production tenant for mock 3 (then reset) and go-live", "Both", "Replication inbound, Data Import (UI or API), External ID Mapping, extension fields"),
    ("Archive / Laserfiche", "City content platform", "History", "History > 24 months (M17) and CRM attachments (M12), linked from SCv2 via link type ZLFC"),
]
LANDSCAPE = [
    ("Mock 1", "CRM PRD copy (sample month)", "S/4 QAS", "SCv2 test", "Build – mapping validation"),
    ("Mock 2", "CRM PRD (full 24 months)", "S/4 QAS (refreshed from PRD after conversion rehearsal)", "SCv2 test", "UAT data basis"),
    ("Mock 3", "CRM PRD (full)", "S/4 PRD rehearsal copy", "SCv2 production (reset after run)", "Dress rehearsal, timings"),
    ("Go-live", "CRM PRD (bulk to D1 + delta)", "S/4 PRD", "SCv2 production", "Cutover"),
]
EXTRACT_SEL = [
    ("P_FROM / P_TO", "Date", "Created-on range; default today − 24 months to cut-off D1"),
    ("P_DELTA", "Flag", "Delta mode: records created or changed since last run (stored in ZMIG_RUNLOG)"),
    ("S_PROCTY", "Select-option", "Transaction types of interaction records in scope (confirmed in BPD-03 workshop)"),
    ("S_CHANNEL", "Select-option", "IR categories / channels (phone, e-mail, walk-in, letter, other)"),
    ("P_OPEN", "Flag", "Extract open follow-ups only (M10) – separate file"),
    ("P_PACK", "Integer", "Package size for database reads (default 5,000)"),
    ("P_PATH", "Path", "Logical file path ZMIG_OUT on the application server"),
    ("P_TEST", "Flag", "Test run – counts only, no file"),
]
EXTRACT_SRC = [
    ("CRMD_ORDERADM_H", "Header: object ID, GUID, process type, description, created on / by, changed on", "Selection by process type and created-on"),
    ("CRMD_ACTIVITY_H", "Activity: category, direction, priority", "Join on header GUID"),
    ("CRM_JEST / CRM_JSTO", "System and user status", "Open vs. completed; open → M10 file"),
    ("CRMD_LINK / CRMD_PARTNER", "Partner functions: sold-to (BP), responsible employee", "BP number and agent user"),
    ("CRMD_BRELVONAE / CRMD_ORDER_INDEX", "Reference objects: business agreement / contract account, premise, installation", "Best available reference; blank if none"),
    ("Categorisation (subject profile / multilevel categorisation)", "Category / reason codes (class / action)", "Resolved to code path"),
    ("STXH / READ_TEXT", "Long texts (all text IDs on the record)", "Concatenated with text-type headers into notes file"),
    ("SOOD / content server links", "Attachment metadata only", "Written to attachment-link file for archive (M12)"),
]
FILE_LAYOUT = [
    ("CRM_OBJECT_ID", "CHAR 10", "Header object ID", "Key; → external_key and CRM Reference"),
    ("CRM_GUID", "RAW 16 (hex)", "Header GUID", "Technical key for notes / attachment files"),
    ("PROCESS_TYPE", "CHAR 4", "Transaction type", "Channel / entity determination"),
    ("IR_CATEGORY", "CHAR 3", "Activity category", "ZMIG_CHANNEL lookup"),
    ("DIRECTION", "CHAR 1", "Inbound / outbound", "Direction"),
    ("BP_NUMBER", "CHAR 10", "Sold-to partner", "External ID Mapping lookup"),
    ("CONTRACT_ACCOUNT", "CHAR 12", "Business agreement / contract account", "Extension field Contract Account"),
    ("PREMISE", "CHAR 10", "Premise (if referenced)", "Extension field Premise"),
    ("CAT_PATH", "CHAR 60", "Category code path (class / action)", "ZMIG_CATEGORY lookup"),
    ("DESCRIPTION", "CHAR 40", "Description", "Subject"),
    ("CREATED_AT", "TIMESTAMP (UTC)", "Created on", "Extension field Original Date (converted to US Eastern for display)"),
    ("CREATED_BY", "CHAR 12", "Created by user", "Extension field Original Agent (name resolved from user master)"),
    ("STATUS", "CHAR 5", "Status (open / completed)", "Completed or → case file"),
    ("CHANGED_AT", "TIMESTAMP (UTC)", "Last changed", "Delta selection"),
]
STAGING = [
    ("MIG_IR_RAW", "One row per extracted record (layout §4.3) + RUN_ID, LOAD_TS", "Truncated per mock; kept for reconciliation"),
    ("MIG_IR_NOTE", "CRM_GUID, TEXT_ID, SEQ, TEXT", "Concatenated per record in transformation"),
    ("MIG_IR_ATT", "CRM_GUID, document ID, file name, archive URL", "Feeds archive link import (M12)"),
    ("ZMIG_CHANNEL", "IR_CATEGORY, PROCESS_TYPE → target entity, direction", "Maintained by integrator; signed off in BPD-03"),
    ("ZMIG_CATEGORY", "CAT_PATH → SCv2 service category ID (catalog level 1–3)", "Default 'Migrated – other'; signed off in BPD-03"),
    ("ZMIG_CASETYPE", "CRM transaction type / category → SvC case type (16 types, no ZBPM)", "Signed by the BPD owners (DMD §5A)"),
    ("ZMIG_STATUS", "CRM open user status → Open / In Process / Z3 / Z7", "Signed in BPD-03"),
    ("ZMIG_PRIO", "CRM priority → Immediate / Urgent / Normal / Low (no High)", "Signed in BPD-03"),
    ("MIG_IDMAP", "S/4 ID, object type, SCv2 UUID / display ID", "Loaded from SCv2 External ID Mapping export after the initial load"),
    ("MIG_IR_TGT", "Transformed rows per target entity, CHUNK_NO, FILE_NAME", "Source of load files"),
    ("MIG_IR_ERR", "CRM_OBJECT_ID, rule, message, decision", "Rejects and decisions between mocks"),
    ("ZMIG_RUNLOG", "RUN_ID, mode, from / to, counts, timestamps", "Delta watermark and audit"),
]
TRANSFORM = [
    ("T01", "Resolve BP", "Look up BP_NUMBER in MIG_IDMAP (object type BP); no hit → MIG_IR_ERR 'BP not in SCv2', record not loaded"),
    ("T02", "Determine target entity", "ZMIG_CHANNEL: phone → Phone Call; e-mail → Email (create only); walk-in, letter, other → Task; open follow-up → Case (M10)"),
    ("T03", "Map category", "ZMIG_CATEGORY on CAT_PATH (longest match); no hit → 'Migrated – other' and warning"),
    ("T04", "Subject", "DESCRIPTION trimmed; blank → '<channel> – <category text>'; cut to SCv2 field length"),
    ("T05", "Original date / agent", "CREATED_AT → Original Date (ISO 8601, UTC); CREATED_BY → Original Agent full name (user master); unknown → user ID"),
    ("T06", "Notes", "MIG_IR_NOTE ordered by TEXT_ID, SEQ; each text type as <p><b>type</b></p> block; HTML-escaped; note type ZMIG"),
    ("T07", "Status", "History → Completed; open items → see T13"),
    ("T08", "References", "CONTRACT_ACCOUNT, PREMISE copied to extension fields when present in MIG_IDMAP; otherwise blank + warning"),
    ("T09", "Key", "external_key = CRM_OBJECT_ID; CRM Reference extension field = CRM_OBJECT_ID"),
    ("T10", "Encoding", "UTF-8; strip control characters; CR/LF inside text preserved as <br>"),
    ("T11", "Chunking", "Group by entity and month; split at 45,000 rows (CSV) or 24,000 (XLSX) to stay under import limits; file name IR_<entity>_<yyyymm>_<nn>"),
    ("T12", "Case type (open items)", "ZMIG_CASETYPE on transaction type / category; no hit → MIG_IR_ERR 'no case type'; ZBPM never assigned"),
    ("T13", "Case status (open items)", "ZMIG_STATUS: open / new → Open; in process → In Process; awaiting approval → Z3; awaiting third party → Z7"),
    ("T14", "Priority (open items)", "ZMIG_PRIO; then the save rules imports do not trigger: critical need (A01) or disconnection pending (A02) → Urgent; ZINC → Immediate; never High"),
]
LOAD_FILES = [
    ("Phone Call", "external_key, subject, direction, account (SCv2 ID), start / end time = original date, status, category, Original Date, Original Agent, Contract Account, Premise, CRM Reference", "Initial Load flag set; notes file linked by external_key"),
    ("Task", "external_key, subject, account, due date = original date, status Completed, category, extension fields as above", "Walk-in, letter, other"),
    ("Email", "external_key, subject, account, direction, sent date = original date, extension fields", "Create only – no update on re-run; body in note"),
    ("Case (open, M10)", "external_key, case type (T12), subject, account, status (T13), priority (T14), category, extension fields", "Only items still open at freeze that need tracking; routing rule tables assign the queue"),
    ("Notes", "parent external_key, note type ZMIG, HTML content", "Loaded after the parent entity"),
]
CHECKS = [
    ("ZSC_MIG_CHK_ADDR", "BP address usages (standard, bill-to, mail-to) consistent and USPS-valid", "Legacy #244 logic reused as a read-only check", "ALV + CSV: BP, usage, issue, proposed fix"),
    ("ZSC_MIG_CHK_LOCK", "Contract-account locks (dunning, payment, invoicing) consistent after conversion", "Legacy #246 logic reused as a check", "ALV: account, lock type, issue"),
    ("ZSC_MIG_CHK_TMD", "Premise, connection object, installation, PoD relationships complete; no orphan PoD", "Legacy #243 logic reused as a check", "ALV: object, relation missing"),
    ("ZSC_MIG_CHK_ZFLD", "Z-field values required in SCv2 (bankruptcy, critical-need, jurisdiction …) filled in S/4 (M13); values behind alerts A01–A08 complete for the S/4 alert logic G12", "New", "ALV: object, field, value"),
    ("ZSC_MIG_CHK_DUP", "Duplicate business partners (name + address + phone) after CVI", "Standard duplicate check + report", "Candidate pairs for merge"),
]
REPL = [
    ("1", "Contract accounts (M03)", "DRFOUT: replication model ZSC_INIT_CA, outbound implementation DRF_0036_3, BO DRF_0036; mode Initial; PACK_SIZE_BULK 20; parallel tasks [4]", "Filter: all active accounts; inactive per decision"),
    ("2", "Premises, connection objects, PoDs (M04, M05)", "Report ISU_C4C_V2_TECH_OBJECTS_REPL in background; BAdI ISU_C4C_V2_TECH_OBJS_REPL for Z-fields; package size [500]", "Run by object type; premises before PoDs"),
    ("3", "Business partners and relationships (M01, M02, M13)", "DRFOUT: replication model ZSC_INIT_BP, outbound implementation 986_3; mode Initial; parallel tasks [4]", "Filter per BP grouping; contacts with relationships"),
    ("4", "Products (M06)", "Communication configuration 'Replicate Product from SAP S/4HANA'; initial replication run", "Service products only"),
    ("5", "Deltas", "FQEVENTS event 1031 active (contract account); SWE2 linkage for premise / connection object events; DRF change pointers for BP (BDCP2)", "Activated only after step 1–4 reconcile"),
]
CPI = [
    ("iFlows", "Standard isu_c4c_v2_* packages deployed; custom exits for Z-fields"),
    ("Throttling", "Worker / JMS queue settings sized for bulk; retries 3 with back-off; no message loss on SCv2 maintenance"),
    ("Monitoring", "Message processing log level 'Info' during load (not 'Trace'); alert on failed messages; daily count report"),
    ("Volume", "One-off initial-load message volume agreed with SAP (licence 51 × 10,000 messages / month)"),
    ("Value mapping", "Code lists from report ISU_C4C_V2_CODE_LIST_MAPPING (M14) loaded before step 1"),
]
RECON_TECH = [
    ("ZSC_MIG_RECON", "S/4", "Counts by object type and status from S/4 (BUT000, FKKVK, EVBS, EHAUISU / EUIHEAD) vs. SCv2 ID-mapping export (uploaded file)", "List of S/4 IDs without SCv2 mapping and vice versa"),
    ("IR count reconciliation", "Staging", "MIG_IR_RAW vs. MIG_IR_TGT vs. SCv2 import task logs (success / error per file)", "Per entity and month; explains every difference (rejects in MIG_IR_ERR)"),
    ("Field sample", "Staging + SCv2", "Random 200 records per object; compare mapped fields via SCv2 OData query / export", "Mismatch list"),
    ("Referential integrity", "SCv2 export", "Every migrated interaction has an account; every premise has a PoD", "Orphans list"),
]
PERF = [
    ("Contract accounts", "[x]", "[x] / hour (measured in mock 1)", "[x] h"),
    ("Premises / connection objects / PoDs", "≈130,000 PoDs", "[x] / hour", "[x] h"),
    ("Business partners + relationships", "357,078 customers (+ contacts)", "[x] / hour", "[x] h"),
    ("Interaction history", "230,000+ records (+ notes)", "[x] files in parallel import tasks", "[x] h (bulk loaded T-4 weeks)"),
    ("Delta history + open cases", "[x]", "—", "[x] h at T-0"),
]
SECURITY = [
    ("CRM extract user", "Technical user ZMIG_EXTRACT: display access to one-order data and texts; write only to logical path ZMIG_OUT"),
    ("S/4 migration user", "ZMIG_LOAD: DRFOUT, ISU_C4C_V2_TECH_OBJECTS_REPL, Z check / recon reports; no change access to master data"),
    ("SCv2 migration user", "Business role ZMIG_DATA_IMPORT: Data Import, External ID Mapping, read of migrated objects; removed after hypercare"),
    ("Staging", "Access limited to named migration staff; encrypted at rest; data deleted after sign-off (retention ≤ 90 days)"),
    ("Transfer", "SFTP with key authentication; no customer data in e-mail or shared drives"),
    ("Data protection", "Test tenants loaded with production data only with NNWW approval; masking of SSN / bank data not required as these fields are not migrated"),
]
OBJECTS_LIST = [
    ("ZSC_MIG_IR_EXTRACT", "ABAP report", "CRM 7.0", "History", "Extract interaction records, notes, attachment links"),
    ("ZMIG_RUNLOG", "Table", "CRM 7.0", "History", "Run log and delta watermark"),
    ("ZMIG_OUT", "Logical file path", "CRM 7.0", "History", "Extract directory"),
    ("MIG_SC schema (9 tables §4.4)", "Staging", "Staging", "History", "Transformation"),
    ("Load-file generator", "SQL / script", "Staging", "History", "Rules T01–T11, chunking"),
    ("Original Date, Original Agent, CRM Reference, Contract Account, Premise", "Extension fields", "SCv2", "History", "On Phone Call, Task, Email, Case"),
    ("ZMIG", "Note type", "SCv2", "History", "Migrated notes"),
    ("ZLFC", "Link type", "SCv2", "History", "Archive / Laserfiche link"),
    ("Migrated – other", "Service category", "SCv2", "History", "Default category"),
    ("ZSC_MIG_CHK_ADDR / LOCK / TMD / ZFLD / DUP", "ABAP reports", "S/4", "Initial load", "Cleansing checks"),
    ("ZSC_MIG_RECON", "ABAP report", "S/4", "Initial load", "Count and ID-mapping reconciliation"),
    ("ZSC_INIT_CA, ZSC_INIT_BP", "DRF replication models", "S/4", "Initial load", "Initial load"),
    ("ZMIG_LOAD, ZMIG_EXTRACT", "Roles", "S/4, CRM", "Both", "Technical users"),
    ("ZMIG_DATA_IMPORT", "Business role", "SCv2", "Both", "Migration user"),
]
UNIT = [
    ("UT-01", "ZSC_MIG_IR_EXTRACT test mode", "Counts per process type equal SE16 counts for the period"),
    ("UT-02", "Extract file layout", "All 14 columns, UTF-8, header row, no truncation of IDs"),
    ("UT-03", "Delta extract", "Only records created / changed after watermark; watermark updated"),
    ("UT-04", "Rule T01 (BP not mapped)", "Record written to MIG_IR_ERR, not to MIG_IR_TGT"),
    ("UT-05", "Rules T02 / T03", "Every row has entity and category; unmapped → default + warning"),
    ("UT-06", "Rule T06 notes", "Special characters escaped; text order preserved"),
    ("UT-07", "Rule T11 chunking", "No file above limit; file row counts sum to MIG_IR_TGT"),
    ("UT-08", "Cleansing checks", "Seeded defects found by each ZSC_MIG_CHK_* report"),
    ("UT-09", "DRF initial load (sample)", "100 records replicated; no failed messages"),
    ("UT-10", "ZSC_MIG_RECON", "Seeded missing ID reported"),
    ("UT-11", "Rule T12 case type", "Every open item has one of the 15 migration case types; unmapped → MIG_IR_ERR; no ZBPM"),
    ("UT-12", "Rules T13 / T14", "Statuses only Open / In Process / Z3 / Z7; no High priority; critical-need and disconnection-pending items Urgent; ZINC Immediate"),
]
RUNSHEET = [
    ("T-4 weeks", "Run ZSC_MIG_IR_EXTRACT bulk (24 months → D1); transform; generate files", "Integrator", "[x] h"),
    ("T-4 weeks", "Import bulk history into SCv2 PRD (requires BPs – loaded to PRD in rehearsal state, see note)", "Integrator", "[x] h"),
    ("T-1 week", "Final cleansing-check runs; open items closed in CRM", "NNWW + integrator", "—"),
    ("T-0 step 1", "S/4 go-live confirmed; code lists / value mappings verified", "Integrator", "0.5 h"),
    ("T-0 step 2", "Initial load contract accounts → technical objects → BPs → products", "Integrator", "[x] h"),
    ("T-0 step 3", "ZSC_MIG_RECON + ID-mapping export; load MIG_IDMAP; activate deltas", "Integrator", "[x] h"),
    ("T-0 step 4", "Delta history extract (D1 → freeze) and open cases; import", "Integrator", "[x] h"),
    ("T-0 step 5", "Reconciliation reports; business validation (50 customers); go / no-go", "NNWW data owner", "[x] h"),
    ("T+60 days", "Archive extract (M17, M12); CRM decommission", "Integrator + City IT", "—"),
]
OPEN = [
    "Staging platform (SQL database on NNWW server vs. SAP HANA Cloud) and file-transfer route",
    "Bulk history before go-live requires BPs in SCv2 PRD at T-4 weeks – confirm approach (early BP load with deltas, or move bulk history to T-0 and size the window)",
    "Process types, IR categories and category codes in scope (BPD-03 mapping workshop)",
    "Case-type, status and priority mapping for open items signed by each BPD owner (DMD §5A); CRM High → Urgent or Normal",
    "SCv2 Data Import API usage vs. UI for parallel runs; tenant import throughput",
    "Timeline display of the Original Date field vs. system created-on",
    "Retention and access for the archive (M17) and attachments (M12)",
    "Message-volume agreement with SAP for the one-off initial load",
]

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Conversion Technical Design", f"v1.1  |  11 December 2026")
D.title("Technical Design – SAP Service Cloud V2 Conversions", "Interaction History Migration and Initial Load and Data Cleansing",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Version", "Description", "Date", "Author"], [["1.0 draft", "Initial technical design from the functional specifications and Data Migration Design v1.0", DATE, "Nammiai"],
    ["1.1", "Aligned with the latest BPD details and Data Migration Design v1.2: open items mapped to the 16 case types with status and priority tables (staging tables ZMIG_CASETYPE / ZMIG_STATUS / ZMIG_PRIO, rules T12–T14, section 4.9); no ZBPM imported (D4 after go-live); alert values A01–A08 in the Z-field check; references and unit tests updated; earlier SC IDs replaced (data migration – not a master-list development; extension fields are configuration)", "11 December 2026", "Nammiai"],
    ["1.2", "[Approved]", "[Date]", "[Author]"]], [1.0, 3.4, 1.3, 1.3], size=8)

D.h("1. Introduction", 1)
D.body("This document describes how the two Service Cloud V2 conversions are built and run: the extract program, staging and transformation for the interaction history, and the cleansing checks, replication set-up, Integration Suite settings and reconciliation for the initial load. It turns the functional specifications into objects that developers can build and that the cutover team can execute.")
D.table(["Reference", "Document"], [
    ["DMD v1.2", "NNWW SCv2 Data Migration Design (objects M01–M19, migration by BPD, case-type / status / priority mapping, relationships, alert values, mocks, reconciliation)"],
    ["DMG v1.3", "NNWW SCv2 Data Migration Step-by-Step Guide and Run Sheet (steps A1–R6)"],
    ["CG v1.4", "NNWW SCv2 Configuration Guide (BPD decisions: case types, statuses, priorities, routing, alerts)"],
    ["TS v1.2", "NNWW SCv2 Test Strategy (mock and migration testing; E2E-25 migrated history)"],
    ["SRD v1.0", "NNWW SCv2 Security and Roles Design"],
], [1.6, 5.4], size=8)
D.body("Custom object names in this document are proposals in the customer namespace and are fixed at build. Values in square brackets are measured in mock 1 or confirmed in workshops.", bold_lead="Conventions:")

D.h("2. Technical Architecture", 1)
D.figure(FIG, "Figure 1 – Conversion data flow", width=7.0)
D.table(["Component", "Environment", "Used by", "Role"], [list(c) for c in COMPONENTS], [1.4, 2.0, 0.7, 2.9], size=7.4)
D.h("2.1 Landscape per migration cycle", 2)
D.table(["Cycle", "CRM source", "S/4 source", "SCv2 target", "Purpose"], [list(r) for r in LANDSCAPE], [0.8, 1.6, 1.8, 1.4, 1.4], size=7.4)

D.h("3. Objects in Scope", 1)
D.table(["ID", "Object", "Conversion", "Method", "Volume"], [[o[0], o[1], "History" if o[0] in ("M09", "M10", "M11", "M12", "M17") else "Initial load", o[4], o[5]]
        for o in DM["OBJECTS"] if o[0] in ("M01", "M02", "M03", "M04", "M05", "M06", "M13", "M09", "M10", "M11", "M12", "M17")], [0.45, 2.2, 0.8, 1.2, 2.35], size=7.2)

D.h("4. Interaction History Migration", 1)
D.h("4.1 Extract program ZSC_MIG_IR_EXTRACT – selection screen", 2)
D.table(["Parameter", "Type", "Use"], [list(r) for r in EXTRACT_SEL], [1.3, 1.0, 4.7], size=7.6)
D.h("4.2 Source tables and read logic", 2)
D.table(["Table / API", "Data", "Logic"], [list(r) for r in EXTRACT_SRC], [1.9, 2.8, 2.3], size=7.4)
D.body("Headers are read in packages of P_PACK GUIDs with OPEN CURSOR / FETCH; dependent data is read per package with FOR ALL ENTRIES. Long texts are read with READ_TEXT per record. The program writes three files per run – interactions, notes, attachment links – and a run-log entry with counts per process type. It runs in background (one job per process type in parallel if needed) and makes no updates to CRM data.", bold_lead="Processing:")
D.h("4.3 Extract file layout – interactions", 2)
D.table(["Field", "Format", "Source", "Target use"], [list(r) for r in FILE_LAYOUT], [1.5, 1.1, 1.8, 2.6], size=7.2)
D.h("4.4 Staging model", 2)
D.table(["Table", "Content", "Note"], [list(r) for r in STAGING], [1.3, 3.4, 2.3], size=7.4)
D.h("4.5 Transformation rules", 2)
D.table(["Rule", "Name", "Logic"], [list(r) for r in TRANSFORM], [0.5, 1.4, 5.1], size=7.4)
D.h("4.6 Field mapping (from Data Migration Design)", 2)
D.table(["CRM source", "SCv2 target", "Rule", "Required"], [list(m) for m in DM["IR_MAP"]], [1.6, 2.0, 2.7, 0.7], size=7.2)
D.h("4.7 Load files and execution", 2)
D.table(["SCv2 entity", "Key columns", "Note"], [list(r) for r in LOAD_FILES], [1.1, 4.0, 1.9], size=7.2)
for t in ["Load order: Phone Call, Task, Email files per month → Notes → open Cases (M10) → attachment links (ZLFC).",
          "Import mode: create for the first run; re-runs use the external_key to update (Phone Call, Task, Case) – Email is create only, so failed Email rows are corrected and re-imported only once.",
          "Parallelism: up to [4] import tasks at a time; throughput measured in mock 1.",
          "Each import task log is downloaded and loaded into MIG_IR_ERR (errors) and the reconciliation table (successes).",
          "Delta at T-0: same program with P_DELTA; records changed since D1 are updated using the external_key."]:
    D.bullet(t)
D.h("4.8 Error handling and restart", 2)
D.table(["Situation", "Handling"], [
    ["Extract job cancelled", "Restart with same parameters; file overwritten; run log shows the last complete run"],
    ["BP not mapped (T01)", "Rejected to MIG_IR_ERR; NNWW Customer Service decides: link to another BP, or archive only"],
    ["Import row error", "Import log → MIG_IR_ERR; fix rule or data; regenerate only the affected chunk"],
    ["Import task fails as a whole", "Re-run the file; external_key prevents duplicates (except Email – check before re-run)"],
    ["Unmapped category", "Loaded as 'Migrated – other'; mapping table extended for the next mock"],
], [2.0, 5.0], size=7.6)

D.h("4.9 Open items: case type, status and priority", 2)
D.table(["Case type", "Name", "Schema", "Catalog", "First queue", "BPD", "Migration rule"], [list(r) for r in DM["CASE_MAP"]], [0.55, 1.15, 0.5, 1.15, 1.25, 0.55, 1.85], size=6.8)
D.table(["CRM open status", "SvC status", "Note"], [list(r) for r in DM["STATUS_MAP"]], [1.7, 1.6, 3.7], size=7.2)
D.table(["CRM priority", "SvC priority", "Rule"], [list(r) for r in DM["PRIO_MAP"]], [1.5, 1.3, 4.2], size=7.2)

D.h("5. Initial Load and Data Cleansing", 1)
D.h("5.1 Cleansing check reports", 2)
D.table(["Report", "Checks", "Basis", "Output"], [list(r) for r in CHECKS], [1.4, 2.6, 1.5, 1.5], size=7.3)
D.body("All checks are read-only; corrections are made in S/4 by the data owner. Checks run weekly from mock 1 and daily in the last two weeks before cutover; target is zero open findings for mandatory fields.", bold_lead="Use:")
D.h("5.2 Cleansing rules (from Data Migration Design)", 2)
D.table(["Issue", "Action", "Owner", "Objects"], [list(c) for c in DM["CLEANSE"]], [1.8, 2.7, 1.6, 0.9], size=7.2)
D.h("5.3 Replication set-up and run sequence", 2)
D.table(["Step", "Objects", "Technical set-up", "Selection / note"], [list(r) for r in REPL], [0.4, 1.5, 3.3, 1.8], size=7.3)
D.body("Each step starts with a small chunk (e.g., 100 objects), is checked in Integration Suite and SCv2 message monitoring, then runs in full. A step starts only when the previous one has no unresolved failed messages.", bold_lead="Control:")
D.h("5.4 Integration Suite settings for the load", 2)
D.table(["Area", "Setting"], [list(r) for r in CPI], [1.4, 5.6], size=7.6)
D.h("5.5 ID mapping and delta activation", 2)
for t in ["Export SCv2 External ID Mapping per object type (Account, Individual Customer, Contract Account, Premise, PoD, Product).",
          "Upload the export to ZSC_MIG_RECON in S/4; report lists S/4 IDs without SCv2 ID and SCv2 IDs without S/4 source.",
          "Load the same export into staging table MIG_IDMAP for rule T01.",
          "Activate deltas (FQEVENTS 1031, SWE2 linkages, DRF change pointers) only after 100 % mapping; test with one change per object type."]:
    D.bullet(t)

D.h("6. Reconciliation", 1)
D.table(["Check", "Method", "Target"], [list(r) for r in DM["RECON"]], [1.5, 3.7, 1.8], size=7.4)
D.h("6.1 Reconciliation tooling", 2)
D.table(["Tool", "Runs in", "Logic", "Output"], [list(r) for r in RECON_TECH], [1.4, 0.9, 3.0, 1.7], size=7.3)

D.h("7. Performance and Volumes", 1)
D.table(["Load", "Volume", "Throughput", "Duration"], [list(r) for r in PERF], [2.0, 1.8, 1.8, 1.4], size=7.6)
D.body("Durations are measured in mock 1, confirmed in mock 3 and must fit the conversion-weekend window agreed with the S/4 programme.")

D.h("8. Security and Data Protection", 1)
D.table(["Area", "Design"], [list(r) for r in SECURITY], [1.6, 5.4], size=7.6)

D.h("9. Mock Cycles", 1)
D.table(["Mock", "Timing", "Scope", "Exit criteria"], [list(m) for m in DM["MOCKS"]], [0.8, 1.1, 2.6, 2.5], size=7.6)

D.h("10. Cutover Run Sheet (technical)", 1)
D.table(["When", "Step", "Owner", "Duration"], [list(r) for r in RUNSHEET], [1.0, 4.0, 1.3, 0.7], size=7.4)

D.h("11. Custom Object Inventory", 1)
D.table(["Object", "Type", "System", "Conversion", "Purpose"], [list(r) for r in OBJECTS_LIST], [2.2, 1.1, 0.8, 0.8, 2.1], size=7.2)

D.h("12. Unit Test Plan", 1)
D.table(["ID", "Test", "Expected result"], [list(r) for r in UNIT], [0.6, 2.2, 4.2], size=7.6)
D.body("Migration tests are in the Test Strategy v1.2 (mocks, E2E-25 migrated history) and the checks R1–R6 (incl. R3b open cases by case type, R3c relationships and alerts) of the Data Migration Run Sheet v1.3.")

D.h("13. Risks and Open Points", 1)
D.table(["Risk", "Impact", "Mitigation"], [list(r) for r in DM["RISKS"]], [1.5, 2.8, 2.7], size=7.3)
D.h("13.1 Open points", 2)
for t in OPEN:
    D.bullet(t)

D.h("14. Sign-off", 1)
D.table(["Role", "Name", "Date"], [["NNWW IT lead", "[Name]", "[Date]"], ["NNWW data owner", "[Name]", "[Date]"], ["Nammiai technical lead", "[Name]", "[Date]"], ["Nammiai migration lead", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
D.save(OUT)
print(OUT)
