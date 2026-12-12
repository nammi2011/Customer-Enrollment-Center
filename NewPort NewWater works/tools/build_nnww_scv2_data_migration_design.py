# -*- coding: utf-8 -*-
"""NNWW - SCv2 Data Migration Design (CRM 7.0 → SAP Service Cloud V2; S/4HANA → SCv2 initial load).

SAP facts: Solution Guide for SAP Service Cloud Version 2 (Jan 2026) ch.41 Data Import / Export and ch.17
Timeline; SCv2 Utilities Integration with SAP S/4HANA (Jan 2026) initial load; SAP Readiness Check (PU1).
Values in [brackets] are to be measured in discovery.

Usage: python build_nnww_scv2_data_migration_design.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as _AL; _AL.hook_saves()  # SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "Data Migration", "NNWW_SCv2_Data_Migration_Design_v1.3.docx")

REPL, IMP, CFG, NOT, ARC = "Replication from S/4", "SCv2 Data Import", "Configuration load", "Not migrated", "Archive (read-only)"
OBJECTS = [
    # id, object, source, target, method, volume, dependency / note, BPD
    ("M01", "Business partners – individual customers and accounts", "S/4HANA (after CVI)", "SCv2 Account / Individual Customer", REPL, "[x] active BPs (357,078 customers to convert per Readiness Check, incl. inactive)", "DRF outbound implementation 986_3; CVI complete", "BPD-01"),
    ("M02", "BP relationships and contacts", "S/4HANA", "SCv2 relationships / Contact", REPL, "[x]", "With M01; landlord Z01 and authorised party Z02 by relationship mapping (§5B)", "BPD-01, BPD-02"),
    ("M03", "Contract accounts", "S/4HANA FI-CA", "SCv2 Contract Account", REPL, "[x]", "DRF BO DRF_0036, implementation DRF_0036_3, PACK_SIZE_BULK 20", "BPD-01"),
    ("M04", "Premises and connection objects", "S/4HANA IS-U", "SCv2 Premise", REPL, "≈130,000 points of delivery (BoM sizing)", "Report ISU_C4C_V2_TECH_OBJECTS_REPL; BAdI ISU_C4C_V2_TECH_OBJS_REPL", "BPD-01"),
    ("M05", "Points of delivery and premise–PoD links", "S/4HANA IS-U", "SCv2 PoD", REPL, "≈130,000", "With M04", "BPD-01"),
    ("M06", "Service products", "S/4HANA", "SCv2 Product", REPL, "[x] (tens)", "Communication configuration 'Replicate Product from SAP S/4HANA'", "BPD-06"),
    ("M07", "Org units, employees, business users", "NNWW HR / City directory", "SCv2 Org Unit, Employee, User", IMP, "[x] (≤50 SCv2 users + back-office employees)", "Data Import (Org Unit, Employee, User); nine service-unit queues and secondary org units for cross-trained staff (BPD-03 routing); IAS federation", "BPD-03"),
    ("M08", "Service catalogs and categories", "Workshop workbook", "SCv2 Service Catalog / Category", IMP, "4 catalogs (Billing & Payments, Customer & Account, Metering & Field, Regulatory), ≤4 levels", "IDs permanent; deactivation irreversible; ZCMP uses Regulatory as primary and Customer & Account as additional catalog", "BPD-03"),
    ("M09", "Interaction history – last 24 months", "CRM 7.0 interaction records", "SCv2 Phone Call / Email / Task with notes", IMP, "[x] (≈115,000 account-inquiry calls a year → order of 230,000+ records)", "Decision S-3; SC-C01", "BPD-03"),
    ("M10", "Open CRM follow-ups / service requests", "CRM 7.0", "SCv2 Case (open)", IMP, "[x] – minimise by closing before cutover", "Only open items that need tracking (BPD-03: routine inquiries stay timeline entries); case type, status and priority by mapping (§5A)", "BPD-01 – BPD-07"),
    ("M11", "Notes on interactions", "CRM 7.0 texts", "Notes sub-entity (note type ZMIG)", IMP, "With M09 / M10", "HTML content + note type", "BPD-03"),
    ("M12", "Attachments on interactions", "CRM 7.0 / content server", "Link to archive / Laserfiche (link type ZLFC)", ARC, "[x]", "SCv2 Data Import cannot import attachments; deceased / bankruptcy evidence linked with attachment types ZDTH / ZBNK (BPD-01)", "BPD-01, BPD-03"),
    ("M13", "Extension-field values (bankruptcy, critical-need, jurisdiction …)", "S/4 Z-fields (FKKVKP, BP, premise)", "SCv2 extension fields", REPL, "With M01–M05", "Custom exits for Z-fields (configuration); values must be mastered in S/4 – they drive the S/4 alert logic G12 (A01–A08, §5B)", "BPD-01, BPD-05"),
    ("M14", "Code lists and value mappings", "S/4 customising", "SCv2 code lists / value mapping", CFG, "—", "Report ISU_C4C_V2_CODE_LIST_MAPPING; value-mapping groups", "All"),
    ("M15", "Knowledge articles and scripts", "CRM / desk guides", "Knowledge base (Work Zone)", CFG, "[x]", "Re-authored, not migrated", "BPD-03"),
    ("M16", "Consent / marketing permissions", "CRM 7.0 (if used)", "SCv2 consent", IMP, "[x] – confirm use", "Open decision: SCv2 consent import path", "BPD-01"),
    ("M17", "Interaction history older than 24 months", "CRM 7.0", "City archive / Laserfiche", ARC, "[x]", "Read-only extract; retention per City policy", "—"),
    ("M18", "CRM alerts, IC configuration, CRM products / master-data templates, middleware tables (e.g., ZCS_ECC_CRM_BP)", "CRM 7.0", "—", NOT, "—", "Retired with CRM; alerts derived live from S/4 (SC-E03)", "—"),
    ("M19", "Utilities transactional data (contracts, reads, bills, payments, dunning, BPEM)", "S/4HANA", "Federated – read live", NOT, "—", "Never stored in SCv2", "—"),
]
IR_MAP = [
    ("Business partner (CRM)", "Account / Individual Customer", "Via SCv2 External ID Mapping of the S/4 BP number", "Mandatory"),
    ("Contract account (business agreement)", "Extension field Contract Account", "S/4 contract account number", "Optional"),
    ("Premise / installation (from IR reference)", "Extension field Premise", "S/4 premise number", "Optional"),
    ("IR category (channel)", "Target entity: Phone Call (phone), Email (e-mail, create only), Task (walk-in, letter, other)", "Channel mapping table", "Mandatory"),
    ("Class / action", "Service category (catalog level 1–3)", "Class / action → category mapping table (Appendix A)", "Mandatory"),
    ("Description / subject", "Subject", "Truncate per SCv2 field length", "Mandatory"),
    ("Notes / long texts", "Notes (note type ZMIG, HTML content)", "Concatenate text types with headers", "Optional"),
    ("Created on / by", "Extension fields Original Date / Original Agent", "SCv2 sets created-on / by to the import user and time – originals kept in extension fields", "Mandatory"),
    ("Status", "Completed", "All migrated history completed; open items → M10 cases", "Mandatory"),
    ("Direction", "Direction (inbound / outbound)", "From IR category", "Optional"),
    ("CRM IR number", "External key / extension field CRM Reference", "external_key = CRM object ID", "Mandatory"),
]
CLEANSE = [
    ("Duplicate business partners", "CVI and S/4 duplicate check; merge before initial load", "NNWW Customer Service + data team", "M01"),
    ("Addresses not USPS-standard", "USPS validation run on S/4 addresses; correct in S/4", "NNWW Customer Service", "M01, M04"),
    ("BP address-usage differences ECC ↔ CRM", "Reuse logic of legacy #244 as a check; S/4 is the master", "Integrator", "M01"),
    ("Account locks differing ECC ↔ CRM", "Reuse logic of legacy #246 as a check; S/4 is the master", "Integrator", "M03"),
    ("Technical master data out of sync", "Reuse logic of legacy #243 as a check; correct in S/4", "Integrator + Metering", "M04, M05"),
    ("Contracts with CRM error statuses", "Clear before extract (legacy #237 logic)", "Integrator", "M09"),
    ("Interaction records without a valid BP", "Report and decide: link to BP or archive only", "NNWW Customer Service", "M09"),
    ("Open CRM activities", "Close or complete before cutover; remaining → M10 with a target case type (§5A); routine inquiries closed, not migrated as cases", "NNWW supervisors", "M10"),
    ("Alert-driving values (critical need, bankruptcy, cash only, lead service line, backflow …)", "Complete and correct in S/4 before the load (§5B) – the S/4 alert logic G12 reads them live", "NNWW Customer Service + Billing + Water Quality", "M13"),
    ("Relationship categories", "Map CRM / S/4 relationship categories to party roles Z01 property manager / landlord and Z02 authorised party (§5B)", "NNWW Customer Service", "M02"),
    ("Z-field values only in CRM", "Move to S/4 Z-fields before conversion so they replicate (M13)", "Integrator", "M13"),
]
SEQ = [
    ("1", "S/4HANA conversion complete; CVI done for all customers", "S/4 programme", "—"),
    ("2", "Data cleansing in S/4 (table §6)", "NNWW + integrator", "1"),
    ("3", "SCv2 configuration transported; code lists, value mappings, catalogs (M08, M14)", "Integrator", "—"),
    ("4", "Org units, employees, users (M07); IAS active", "Integrator", "3"),
    ("5", "Initial load 1: contract accounts (M03)", "Integrator", "2, 3"),
    ("6", "Initial load 2: premises, connection objects, PoDs (M04, M05)", "Integrator", "5"),
    ("7", "Initial load 3: business partners and relationships (M01, M02) incl. extension fields (M13)", "Integrator", "6"),
    ("8", "Products (M06)", "Integrator", "3"),
    ("9", "Verify External ID mapping and message monitoring; activate deltas (FQEVENTS, SWE2, DRF)", "Integrator", "5–8"),
    ("10", "Import interaction history (M09) with notes (M11) in chunks: bulk staged at T-28, then the delta; only after the ID mapping is complete", "Integrator", "9"),
    ("11", "Import open cases (M10)", "Integrator", "9"),
    ("12", "Reconcile and business validation; sign-off", "NNWW data owner", "10, 11"),
]
MOCKS = [
    ("Mock 1", "Build phase", "Initial loads M03–M07, M13; sample of M09 (1 month)", "Load runs end to end; mapping rules validated"),
    ("Mock 2", "Before UAT", "Full initial load + full 24-month history + open cases by case type", "Counts reconcile 100 %; sample checks ≥ [99] %; UAT data basis for the UAT Test Scripts v1.1 of all 8 BPDs"),
    ("Mock 3", "Dress rehearsal", "Production-like run with cutover timings", "Within cutover window; go / no-go input"),
]
RECON = [
    ("Record counts", "Source vs. target by object and status", "100 % (or explained)"),
    ("Key fields", "Random sample (e.g., 200 per object) compared field by field", "≥ [99] % match; 100 % on mandatory fields"),
    ("Referential integrity", "Every interaction linked to a replicated BP; every premise to a PoD", "100 %"),
    ("External ID mapping", "All S/4 IDs mapped in SCv2", "100 %"),
    ("Open cases by case type", "Open cases per case type, status and queue vs. the agreed open-item list (§5A)", "100 %; every case in the right queue"),
    ("Relationships and alerts", "Landlord (Z01) and authorised-party (Z02) relationships per account, with no Z01 / Z02 swap; alerts A01–A08 shown on 20 sample customers whose S/4 values are set", "100 % on the sample"),
    ("Business validation", "NNWW users open 50 customers and compare CRM vs. SCv2 history", "Signed by data owner"),
    ("Integration messages", "Message Monitoring free of failed initial-load messages", "0 unresolved"),
]
CUTOVER = [  # offsets count back from go-live Monday, as in the Cutover Plan v1.4
    ("T-28 (C007, C008)", "Mock 3 signed off (CP1). Bulk history (24 months up to cut-off date D1) extracted, loaded to staging and transformed. Nothing is imported into SCv2 production yet"),
    ("T-21 (C009)", "Every rejected record decided: link to another BP or archive only"),
    ("T-9 (C017)", "Final check of code lists, value mappings, catalogs and the 16 case types in production"),
    ("T-7 (C022)", "Open CRM activities closed or flagged for migration as open cases (M10)"),
    ("Fri 18:00 (C026, C027)", "CRM set to read-only; S/4HANA conversion completed and handed over"),
    ("Sat (C029–C034)", "Initial loads M03 → M04 → M05 → M01 / M02 / M13 → M06; ID-mapping check 100 %; deltas activated"),
    ("Sat (C035)", "Interaction history imported: bulk (already transformed) and delta extract (D1 → freeze)"),
    ("Sat (C036)", "Open cases (M10) imported with notes and archive links"),
    ("Sat 20:00 (CP3)", "Technical reconciliation complete and signed"),
    ("Sun (C041–C043)", "Smoke tests; 50 customers compared; go-live decision CP4 (point of no return)"),
    ("Sun 17:00 (C044)", "Zoom routing and shared-mailbox forwarding switched to SCv2"),
    ("Mon 08:00 (C047)", "Go-live"),
    ("T+60 (C056)", "CRM read-only period ends; archive extract (M12, M17) completed; CRM decommissioned"),
]
RACI = [
    ("Migration design and mapping rules", "A / R", "C", "I"),
    ("Source extracts from CRM 7.0", "R", "A", "I"),
    ("Data cleansing in S/4", "R (tools)", "A / R (decisions)", "I"),
    ("Loads and ID mapping", "A / R", "I", "C (support)"),
    ("Reconciliation", "R", "A", "I"),
    ("Business validation and sign-off", "C", "A / R", "I"),
    ("Archive and retention", "R", "A", "I"),
]
RISKS = [
    ("Initial-load message volume", "Replication of all BPs, contract accounts and premises consumes Integration Suite messages against 51 × 10,000 / month", "Plan initial load with SAP (one-off volume), chunk the load, monitor usage"),
    ("Audit fields not preserved", "Imported records show the import user and date", "Original date / agent in extension fields; timeline shows original date field"),
    ("Attachments not importable", "CRM attachments cannot be imported into SCv2", "Link to archive / Laserfiche; decide which attachments are needed"),
    ("Timeline retention", "SCv2 production timeline keeps events 2 years", "Confirm with SAP how imported history ages; archive holds the full history"),
    ("CVI delays", "SCv2 loads depend on CVI and S/4 cleansing", "Track CVI as a critical-path milestone"),
    ("Category mapping quality", "CRM class / action codes may not map 1:1 to new categories", "Mapping workshop in BPD-03; default 'Migrated – other' category"),
    ("Import volume limits", "SCv2 recommends ≤25,000 records per XLSX / ≤50,000 per CSV file", "Chunk files; parallel import tasks; test throughput in mock 1"),
    ("History import on the cutover weekend", "Bulk and delta history are imported on Saturday; a slow import puts checkpoint CP3 at risk", "Transform before the weekend; measure the import in mocks 2 and 3; fallback is decision C-D1 (customers replicated early, bulk import before the weekend)"),
]

# ------------------------------------------------------------------ v1.2: BPD alignment (Configuration Guide v1.4 decisions)
NOT_MIGRATED_CT = {"ZBPM": "Not a migration target – created after go-live by S/4 events (D4); open BPEM cases stay in S/4"}
CT_RULE = {"ZBIL": "Open billing inquiries that need follow-up; routine ones closed", "ZHBL": "Open high-bill investigations; an open adjustment becomes a ZADJ sub-case",
           "ZADJ": "Awaiting approval → Z3; approval runs again in SvC by amount band", "ZPAY": "Open arrangement requests; agreed plans stay in S/4",
           "ZCOL": "Medical hold awaiting approval → Z3; disconnection pending → Urgent", "ZMOV": "Open move exceptions only; normal moves run in S/4",
           "ZACC": "Open account maintenance; deceased / bankruptcy evidence linked as ZDTH / ZBNK", "ZMTR": "Open meter inquiries; AMI data stays in Sentryx / S/4",
           "ZFLD": "Open field requests; the S/4 service order stays in S/4", "ZNSV": "Open new-service requests; Cityworks work-order number carried",
           "ZINC": "Open incidents always Immediate; child cases keep the parent link", "ZWQL": "Health-risk items → SL-URG; regulatory schema ZR",
           "ZBKF": "Open backflow cases; regulatory schema ZR", "ZCMP": "Response awaiting approval → Z3; primary catalog Regulatory",
           "ZTPJ": "Awaiting HRSD / third party → Z7"}
CASE_MAP = [  # case type, name, schema, catalog, first queue, BPD, migration rule
    (k, v[0], v[1], v[4], v[3], v[7], NOT_MIGRATED_CT.get(k) or CT_RULE[k])
    for k, v in _AL.CASE_TYPES.items()]
STATUS_MAP = [  # CRM open status, SvC status, note
    ("Open / new", "Open", "All schemas (ZA, ZF, ZR)"),
    ("In process", "In Process", "All schemas"),
    ("Waiting for approval", "Z3 Awaiting approval", "ZADJ amount bands, ZCOL medical hold, ZCMP response – the case stays locked while awaiting approval"),
    ("Waiting for third party / external", "Z7 Awaiting third party", "e.g. ZTPJ (HRSD), field work by Cityworks"),
    ("Waiting for customer", "In Process + note", "No customer-wait status in the agreed schemas [confirm in BPD-03]"),
    ("Completed / cancelled", "Not migrated as a case", "Closed items are history (M09); Z8 Cancelled is not used for migrated cases"),
]
PRIO_MAP = [  # CRM priority, SvC priority, rule
    ("Very high / emergency", "Immediate", "ZINC main break is always Immediate"),
    ("High", "Urgent [confirm]", "SvC has no High (BPD-03 decision); critical-need customers and disconnection pending are Urgent"),
    ("Medium / normal", "Normal", "Default"),
    ("Low", "Low", "—"),
]
REL_MAP = [  # source relationship, SvC target, BPD, note
    ("Authorised contact / power of attorney", "Relationship with party role Z02 Authorised party", "BPD-01", "Alert A12 'authorised party on file' shows after load; no automatic e-mails to Z02 (privacy)"),
    ("Landlord / property owner", "Relationship with party role Z01 Property manager / landlord", "BPD-01, BPD-02", "Owner allocation itself stays in S/4 (by link)"),
    ("Contact person of a business account", "Standard contact-person relationship", "BPD-01", "—"),
    ("Other CRM relationship categories", "Not migrated or mapped in S/4 first [BPD-01 workshop]", "BPD-01", "S/4 is the master – relationships reach SvC by replication only"),
]
ATT_MAP = [  # CRM attachment / evidence, target, BPD
    ("Death certificate / deceased evidence", "Archive link (ZLFC) with attachment type ZDTH on the account or ZACC case", "BPD-01"),
    ("Bankruptcy notice", "Archive link (ZLFC) with attachment type ZBNK", "BPD-01"),
    ("Medical certificate (critical need / medical hold)", "Archive link (ZLFC) on the ZCOL case; critical-need flag mastered in S/4 (A01)", "BPD-05"),
    ("All other attachments", "Archive link (ZLFC) – not imported", "All"),
]
ALERT_FIELDS = [  # S/4 value that must be complete before the load, alert, BPD
    ("Critical-need / medical flag", "A01 critical need", "BPD-02, BPD-05"),
    ("Disconnection pending (dunning / disconnection document)", "A02 disconnection pending", "BPD-05"),
    ("Bankruptcy indicator", "A03 bankruptcy", "BPD-05"),
    ("Payment arrangement / installment plan", "A04 arrangement", "BPD-05"),
    ("Cash-only indicator", "A05 cash only", "BPD-05"),
    ("Estimated reads", "A06 estimated reads", "BPD-04"),
    ("Lead service line on the premise", "A07 lead service line", "BPD-02, BPD-07"),
    ("Backflow test overdue (device)", "A08 backflow overdue", "BPD-07"),
]
MIG_BPD = [  # BPD, what the migration delivers, decisions that shape it
    ("BPD-01", "Accounts, contacts, contract accounts, premises by replication (M01–M05); Z-fields (M13)", "S/4 number ranges kept (SvC ranges unset); landlord Z01 / authorised party Z02; USPS addresses cleansed in S/4 (G10 option A); evidence as ZDTH / ZBNK; alerts A11 / A12 after load"),
    ("BPD-02", "No move data migrated – moves run live in S/4", "Open move exceptions → ZMOV; landlord relationships Z01; owner allocation by link"),
    ("BPD-03", "Interaction history (M09, M11), org units and queues (M07), catalogs (M08)", "History as timeline entries, not cases; routing by case type and category to the nine queues; priorities without High; statuses Z3 / Z7; ZBPM only from D4 after go-live"),
    ("BPD-04", "Open billing items → ZBIL / ZHBL / ZADJ", "Open adjustments awaiting approval → Z3, approval re-run in SvC by amount band"),
    ("BPD-05", "Open payment and collections items → ZPAY / ZCOL / ZTPJ", "Medical hold awaiting approval → Z3; disconnection pending → Urgent; alert values A01–A05 complete in S/4"),
    ("BPD-06", "Open field, meter, new-service and incident items → ZFLD / ZMTR / ZNSV / ZINC", "Service orders and AMI data stay in S/4 (AMI / MDM outside SvC); Cityworks work-order number on open ZNSV / ZINC cases"),
    ("BPD-07", "Open water-quality and backflow items → ZWQL / ZBKF", "Regulatory schema ZR; health-risk items SL-URG; alerts A07 / A08 values in S/4"),
    ("BPD-08", "Consent / marketing permissions (M16), if used", "Letters stay in S/4 correspondence (D3) – correspondence history is not migrated to SvC; surveys start after go-live"),
]
assert len(CASE_MAP) == 16 and {r[0] for r in MIG_BPD} == set(_AL.BPD_DECISIONS)

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Data Migration Design", "v1.3  |  12 December 2026")
D.title("Data Migration Design", "CRM 7.0 to SAP Service Cloud V2 and S/4HANA initial load (companion document SDD-04)",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Data Migration Design v1.3 – for approval with the Solution Design"],
    ["Basis", "Solution Design v1.2 (decision S-3: 24 months of interaction history); BPD Catalogue v1.5; Configuration Guide v1.4 (BPD decisions); Development Register v1.0 (master list D1–D9, G10–G12); Test Strategy v1.2 (mocks, E2E-25 migrated history); Cutover Plan v1.4; SAP SCv2 Solution Guide ch.41 Data Import; SCv2 Utilities Integration guide (initial load); SAP Readiness Check"],
    ["Related work", "Data migration (interaction history; initial load and cleansing) – not a master-list development. Builds that touch the migration: G10 (USPS addresses, option A in S/4), G12 (alerts from S/4 values), D4 (back-office exceptions as ZBPM cases after go-live)"],
    ["Change in v1.3", "Section 10 aligned with the Cutover Plan v1.4: the bulk history is staged four weeks before go-live and imported on the cutover weekend, after the customers exist in SCv2 (v1.2 showed the import at T-4 weeks). Load sequence (§7), risks (§14) and open decision C-D1 (§15) follow"],
    ["Change in v1.2", "Aligned with the latest BPD details: migration by BPD (§2A); open CRM items mapped to the 16 case types with status and priority rules (§5A); relationships Z01 landlord / Z02 authorised party (role codes corrected 11 December 2026), evidence attachment types ZDTH / ZBNK and alert-driving S/4 values (§5B); org units and queues, catalogs; cleansing, reconciliation and open decisions extended; AMI sizing removed (AMI / MDM outside SvC)"],
], [1.5, 5.5], size=8.5)

D.h("1. Principles", 1)
for lead, txt in [
    ("S/4HANA is the system of record.", "Business partners, contract accounts, premises, points of delivery and products reach SCv2 only through SAP standard replication from the converted S/4 system – never by importing CRM data."),
    ("Federated data is not migrated.", "Contracts, reads, bills, payments, dunning and BPEM stay in S/4 and are read live."),
    ("Only SCv2-owned objects are imported.", "Interaction history, open follow-ups, notes, catalogs and organisation data are loaded with SCv2 Data Import."),
    ("History is limited.", "24 months of interaction history move to SCv2; older history goes to a read-only archive (decision S-3)."),
    ("Cleanse at the source.", "Data quality issues are fixed in S/4 before the initial load; the logic of the legacy ECC↔CRM sync programs is reused as checks."),
    ("Rehearse.", "Three mock migrations, the last one a timed dress rehearsal."),
]:
    D.bullet(txt, lead)

D.h("2. Migration Object Inventory", 1)
D.table(["ID", "Object", "Source", "Target", "Method", "Volume", "Dependency / note", "BPD"], [list(o) for o in OBJECTS],
        [0.35, 1.3, 0.85, 1.0, 0.8, 1.05, 1.25, 0.45], size=6.6)
D.body("Volumes in [brackets] are measured in discovery from CRM 7.0 and S/4. Known sizing: ≈130,000 points of delivery (Bill of Materials), 114,852 account-inquiry calls a year (RFP §1.2).")

D.h("2A. Migration by BPD", 1)
D.body("What the migration delivers for each business process design and which Configuration Guide v1.4 decisions shape it.")
D.table(["BPD", "What the migration delivers", "Decisions that shape it"], [list(r) for r in MIG_BPD], [0.7, 2.8, 3.5], size=7.4)

D.h("3. SAP Service Cloud V2 Data Import Capabilities and Limits", 1)
D.table(["Topic", "SAP behaviour (SG ch.41)", "Design response"], [
    ["File format", "CSV or XLSX, UTF-8; external_key and parent_external_key link records", "External key = CRM object ID"],
    ["Volume per file", "Recommended ≤25,000 records per XLSX, ≤50,000 per CSV; export ≤50,000", "Chunk by month and channel"],
    ["Supported entities", "Accounts, Cases, Chat, Contacts, Email (create only), Employees, Individual Customers, Org Unit, Phone Call, Products, Service Catalog / Category, Task, User and others", "Phone Call, Email, Task, Case, Org Unit, Employee, User, Catalog, Category used"],
    ["Initial Load flag", "Only Chat and Phone Call", "Use for phone-call history to speed the load"],
    ["Audit fields", "Created / changed by and on cannot be preserved – set to importing user and time", "Original date and agent in extension fields"],
    ["Attachments", "Cannot be imported", "Link to archive / Laserfiche"],
    ["Notes", "Case notes importable (HTML content + note type)", "Note type ZMIG 'Migrated note'"],
    ["ID mapping", "Available for accounts, contacts, individual customers, employees, org units, products", "BP link via mapping created by replication"],
    ["Task log", "Kept 30 days", "Export logs after each load for audit"],
], [1.2, 3.0, 2.8], size=7.4)

D.h("4. Target Architecture for Migration", 1)
D.table(["Step", "Component", "Purpose"], [
    ["Extract", "ABAP extract programs in CRM 7.0 (interaction records, texts, statuses, references)", "Full extract to cut-off D1 and delta to freeze"],
    ["Stage and transform", "Integrator staging area (ETL tool / database)", "Apply mapping tables, cleansing flags, chunking; resolve BP / contract-account / premise IDs using the SCv2 External ID Mapping export"],
    ["Load – replicated objects", "S/4 DRF, ISU_C4C_V2_TECH_OBJECTS_REPL, product replication via SAP Integration Suite", "Standard initial load"],
    ["Load – SCv2 objects", "SCv2 Data Import (UI or API)", "Interactions, cases, notes, catalogs, organisation"],
    ["Reconcile", "Staging area reports + SCv2 exports + S/4 counts", "Counts, samples, referential integrity"],
    ["Archive", "City archive / Laserfiche", "History older than 24 months and attachments"],
], [1.3, 2.9, 2.8], size=7.6)

D.h("5. Mapping – CRM Interaction Records to SCv2", 1)
D.table(["CRM source", "SCv2 target", "Rule", "Required"], [list(m) for m in IR_MAP], [1.6, 2.0, 2.7, 0.7], size=7.4)
D.body("Extension fields added for migration (configuration): Original Date, Original Agent, CRM Reference, Contract Account, Premise on Phone Call / Email / Task / Case.")

D.h("5A. Open CRM Items to Case Types (M10)", 1)
D.body("Only follow-ups that still need work at freeze become cases (BPD-03: a routine inquiry is a timeline entry). Each is mapped to one of the 16 case types; the case type sets the status schema, the catalog and – through the routing rule tables – the queue. Rules that fire on save (e.g. Urgent for disconnection pending) are applied in the load file, because imports do not trigger them.")
D.table(["Case type", "Name", "Schema", "Catalog", "First queue", "BPD", "Migration rule"], [list(r) for r in CASE_MAP], [0.55, 1.15, 0.5, 1.15, 1.25, 0.55, 1.85], size=6.8)
D.table(["CRM open status", "SvC status", "Note"], [list(r) for r in STATUS_MAP], [1.7, 1.6, 3.7], size=7.2)
D.table(["CRM priority", "SvC priority", "Rule"], [list(r) for r in PRIO_MAP], [1.5, 1.3, 4.2], size=7.2)

D.h("5B. Relationships, Evidence and Alert Values", 1)
D.table(["Source relationship", "SvC target", "BPD", "Note"], [list(r) for r in REL_MAP], [1.8, 2.3, 0.9, 2.0], size=7.2)
D.table(["CRM attachment / evidence", "Target", "BPD"], [list(r) for r in ATT_MAP], [2.0, 4.0, 1.0], size=7.2)
D.body("Alerts A01–A08 are calculated live by the S/4 alert logic (G12) and A09–A12 in SvC; none is migrated. The S/4 values behind them must be complete before the load:")
D.table(["S/4 value", "Alert", "BPD"], [list(r) for r in ALERT_FIELDS], [3.2, 2.2, 1.6], size=7.2)

D.h("6. Data Cleansing", 1)
D.table(["Issue", "Action", "Owner", "Objects"], [list(c) for c in CLEANSE], [1.8, 2.7, 1.6, 0.9], size=7.4)

D.h("7. Load Sequence and Dependencies", 1)
D.table(["#", "Step", "Owner", "Depends on"], [list(s) for s in SEQ], [0.3, 4.5, 1.3, 0.9], size=7.6)

D.h("8. Mock Migrations", 1)
D.table(["Mock", "Timing", "Scope", "Exit criteria"], [list(m) for m in MOCKS], [0.8, 1.1, 2.6, 2.5], size=7.8)

D.h("9. Reconciliation and Validation", 1)
D.table(["Check", "Method", "Target"], [list(r) for r in RECON], [1.5, 3.7, 1.8], size=7.8)

D.h("10. Cutover Plan (Migration View)", 1)
D.body("T-days count back from go-live Monday. C- and CP-numbers refer to the Cutover Plan v1.4, which leads if the two differ. An interaction needs its customer in SCv2, so no history is imported before the ID mapping is complete.")
D.table(["When", "Activity"], [list(c) for c in CUTOVER], [1.4, 5.6], size=7.8)

D.h("11. Archiving and Retention", 1)
for txt in [
    "Interaction history older than 24 months, and attachments, are extracted to the City archive (Laserfiche) in a searchable format before CRM is decommissioned.",
    "CRM 7.0 stays read-only for 60 days after go-live, then is decommissioned after the archive extract is verified.",
    "Retention periods follow the City records policy; SCv2 records are deleted or anonymised per the same policy.",
    "Staging-area copies of customer data are deleted after the migration sign-off.",
]:
    D.bullet(txt)

D.h("12. Security and Privacy", 1)
for txt in [
    "Extracts and staging data are encrypted at rest and in transit; access limited to named migration staff.",
    "Non-production loads use anonymised customer data; no card data is migrated (none exists in CRM target scope).",
    "Loads run under dedicated technical users; all load files and task logs are retained for audit.",
]:
    D.bullet(txt)

D.h("13. Roles and Responsibilities", 1)
D.table(["Activity", "Integrator", "NNWW", "SAP"], [list(r) for r in RACI], [3.3, 1.2, 1.4, 1.1], size=8)

D.h("14. Risks and Mitigations", 1)
D.table(["Risk", "Description", "Mitigation"], [list(r) for r in RISKS], [1.5, 2.9, 2.6], size=7.6)

D.h("15. Open Decisions", 1)
D.table(["#", "Decision", "Owner"], [
    ["1", "Confirm 24-month history window and archive format", "NNWW Customer Service + Records"],
    ["2", "Which CRM attachments must remain accessible (link) vs. archive only", "NNWW Customer Service"],
    ["3", "Consent / marketing permissions in CRM – migrate or re-capture", "NNWW Customer Service + Legal"],
    ["4", "Initial-load message volume approach with SAP", "Integrator + SAP"],
    ["5", "Treatment of interaction records without a valid BP", "NNWW data owner"],
    ["6", "CRM priority High → Urgent or Normal (SvC has no High)", "NNWW Customer Service (BPD-03)"],
    ["7", "CRM / S/4 relationship categories that map to Z01 property manager / landlord and Z02 authorised party", "NNWW Customer Service (BPD-01)"],
    ["8", "Customer-wait status for migrated open cases (no such status in the agreed schemas)", "NNWW Customer Service (BPD-03)"],
    ["9", "C-D1: import the bulk history on the cutover weekend (plan), or replicate customers about T-5 weeks and import it at T-4 weeks. Decide before mock 3", "Data migration lead + S/4HANA programme"],
], [0.3, 4.9, 1.8], size=8)

D.h("Appendix A – Category Mapping Template", 1)
D.body("Completed in BPD-03 workshop 3; one row per CRM class / action combination in use. Catalogs: Billing & Payments, Customer & Account, Metering & Field, Regulatory. Case types for open items: " + ", ".join(r[0] for r in CASE_MAP if r[0] not in NOT_MIGRATED_CT) + ".")
D.table(["CRM class", "CRM action", "Records (24 months)", "SCv2 catalog", "Category L1", "Category L2", "Case type (open items)"],
        [["[class]", "[action]", "[n]", "[catalog]", "[L1]", "[L2]", "[type]"] for _ in range(6)], [0.9, 0.9, 1.0, 1.1, 1.0, 1.0, 1.1], size=7.6)
D.save(OUT)
print(OUT)
