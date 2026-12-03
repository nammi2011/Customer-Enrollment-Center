# -*- coding: utf-8 -*-
"""NNWW - Functional Specifications (v0.1) for the SCv2 conversions SC-C01 (interaction history migration)
and SC-C02 (initial load and data cleansing), with test cases and test scripts; plus a combined workbook.

Content reuses the Data Migration Design data (mapping, cleansing, sequence, mocks, reconciliation).
Source table names are to be confirmed in the technical design.

Usage: python build_nnww_scv2_conversion_fs.py
"""
import os, sys, re, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUTDIR = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Functional Specifications")
OUT_X = os.path.join(OUTDIR, "NNWW_SCv2_Conversion_Test_Scripts_v1.0.xlsx")
os.makedirs(OUTDIR, exist_ok=True)
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
CAT = load("build_nnww_scv2_bpd_catalogue.py", "# ---------------------------------------------------------------- SAFe backlog")
DS = load("build_nnww_scv2_development_specs.py", "# ================================================================== document")
DM = load("build_nnww_scv2_data_migration_design.py", "# ================================================================== document")
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
REG = SD["REG"]
BACKLOG = BL.build_backlog(CAT["CONSOLIDATED"], CAT["BYID"], DEV, PROC)
STORY = {st["ref"]: (b, st) for b, v in BACKLOG.items() for st in v["stories"] if st["type"] == "Enabler story"}
SPEC = DS["SPEC"]
OBJ = {o[0]: o for o in DM["OBJECTS"]}


def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return sorted(i for i in out if i in REG)


FS = {
"SC-C01": dict(
    title="Interaction History Migration",
    req="Agents must see the customer's last 24 months of CRM contact history on the SCv2 timeline from go-live, with the original contact date and agent, so that service continues without gaps (decision S-3).",
    objects=["M09", "M10", "M11", "M12", "M17"],
    source=[("Interaction record header, type, dates, status", "CRM 7.0 one-order tables (e.g., CRMD_ORDERADM_H, CRMD_ACTIVITY_H, CRM_JEST)"),
            ("Business partner and business agreement links", "CRM partner / link tables (e.g., CRMD_PARTNER, CRMD_LINK)"),
            ("Categorisation (class / action)", "CRM categorisation of the interaction record"), ("Notes / long texts", "CRM texts (READ_TEXT)"),
            ("Selection", "Created in the last 24 months up to cut-off D1 (bulk) and D1 → freeze (delta); excludes technical / system records agreed in workshop")],
    mapping=[list(m) for m in DM["IR_MAP"]], mapping_hdr=["CRM source", "SCv2 target", "Rule", "Required"],
    load=[("Tool", "SCv2 Data Import (UI or API); Initial Load flag for phone calls"), ("Files", "CSV / XLSX UTF-8, ≤25,000 records per XLSX / ≤50,000 per CSV; chunked by month and channel"),
          ("Keys", "external_key = CRM object ID; BP / contract account resolved via SCv2 External ID Mapping export"), ("Order", "After initial load of BPs (SC-C02); open follow-ups (M10) after history"),
          ("Volume", "[x] records (order of 230,000+ for calls alone)"), ("Timing", "Bulk at T-4 weeks to cut-off D1; delta at cutover")],
    recon=[list(r) for r in DM["RECON"]],
    tests=[("Extract counts", "CRM test client with known volumes", "Run extract for one month", "Extract count = CRM count for the period", "Positive"),
           ("Channel mapping", "Phone, e-mail, walk-in records", "Transform", "Phone → Phone Call, e-mail → Email, walk-in → Task", "Positive"),
           ("Category mapping", "Class / action codes in use", "Transform with mapping table", "Every record has an SCv2 category; unmapped → 'Migrated – other'", "Positive"),
           ("BP link", "Records for replicated BPs", "Load", "Each record linked to the SCv2 account / individual customer", "Positive"),
           ("Original date preserved", "Record from 2025", "Load and open timeline", "Original Date extension field shows the CRM date", "Positive"),
           ("Notes imported", "Record with long text", "Load", "Note of type ZMIG with the text", "Positive"),
           ("BP not replicated", "Record for BP without SCv2 account", "Load", "Record rejected and listed for decision", "Negative"),
           ("File size limit", "Chunk of 30,000 rows XLSX", "Load", "Split into ≤25,000-row files before load", "Negative"),
           ("Reconciliation", "Full mock 2 load", "Reconcile", "Counts 100 % (or explained); samples ≥ [99] %", "Positive")],
    logon="Log on to the staging area and SCv2 test tenant (Data Import) as the migration user", verify="Check SCv2 import task log, timeline and reconciliation report",
),
"SC-C02": dict(
    title="Initial Load and Data Cleansing",
    req="SCv2 must start with a complete, clean copy of NNWW's customers, contract accounts, premises, points of delivery and products replicated from S/4HANA, with ID mappings in place and deltas active.",
    objects=["M01", "M02", "M03", "M04", "M05", "M06", "M13"],
    source=[("Business partners and relationships", "S/4 BP (after CVI) – DRF outbound implementation 986_3"), ("Contract accounts", "S/4 FI-CA – DRF BO DRF_0036, implementation DRF_0036_3, PACK_SIZE_BULK 20"),
            ("Premises, connection objects, PoDs", "S/4 IS-U – report ISU_C4C_V2_TECH_OBJECTS_REPL; BAdI ISU_C4C_V2_TECH_OBJS_REPL"), ("Products", "S/4 service products – product replication"),
            ("Extension-field values", "S/4 Z-fields replicated through custom exits (SC-X03)")],
    mapping=[list(c) for c in DM["CLEANSE"]], mapping_hdr=["Cleansing issue", "Action", "Owner", "Objects"],
    load=[("Sequence", "Contract accounts (M03) → premises, connection objects, PoDs (M04, M05) → business partners and relationships (M01, M02) → products (M06) → verify External ID mapping and message monitoring → activate deltas"), ("Method", "SAP standard replication (no file import) through Integration Suite"),
          ("Chunking", "Small chunks first; monitor after each load; PACK_SIZE_BULK tuned"), ("Deltas", "FQEVENTS 1031 (contract accounts), SWE2 events (premise / connection object), DRF change pointers (BP)"),
          ("Message volume", "One-off initial-load messages planned with SAP against 51 × 10,000 / month"), ("Timing", "Mock 1 during build, mock 2 before UAT, mock 3 dress rehearsal; production at conversion weekend")],
    recon=[list(r) for r in DM["RECON"]],
    tests=[("Contract-account load", "Cleansed S/4 QAS", "Run DRF initial load", "All CAs in SCv2; no failed messages", "Positive"),
           ("Technical-object load", "After CA load", "Run ISU_C4C_V2_TECH_OBJECTS_REPL", "Premises, connection objects, PoDs in SCv2", "Positive"),
           ("BP load", "After technical objects", "Run DRF for BPs", "Accounts / individual customers and relationships in SCv2", "Positive"),
           ("Extension fields", "Z-field values in S/4", "Load", "Values populated in SCv2 extension fields", "Positive"),
           ("ID mapping", "Loads complete", "Export External ID Mapping", "100 % of S/4 IDs mapped", "Positive"),
           ("Delta after load", "Change a premise in S/4", "Save", "Change replicated via SWE2 event", "Positive"),
           ("Cleansing check", "Known address-usage mismatch", "Run check report", "Mismatch listed before load", "Negative"),
           ("Load time", "Mock 3 volumes", "Timed run", "Within cutover window", "Performance")],
    logon="Log on to S/4 QAS (DRF / report) and SCv2 test tenant as the migration user", verify="Check Cloud Integration monitor, SCv2 message monitoring and ID-mapping export",
),
}
assert sorted(FS) == sorted(d for d in DEV if DEV[d][1] == "C")


def std_script(tc, logon, verify):
    return [(logon, "Session ready"), (f"Prepare: {tc[1]}", "Data available"), (f"Execute: {tc[2]}", "Run completes"), ("Check the result", tc[3]), (verify, "As expected")]


TS = []
for d, f in FS.items():
    dv, sp = DEV[d], SPEC[d]
    bpd, st = STORY.get(d, ("—", None))
    D = BrandedDoc(f"Newport News Waterworks  |  FS {d} {f['title']}", "v0.1  |  26 September 2026")
    D.title(f"Functional Specification – {d} {f['title']}", "SAP Service Cloud V2 conversion – with test cases and test scripts", "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / Conversion (C)"], ["Complexity", dv[5]], ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{bpd} / {st['id'] if st else '—'} (feature {st['feature'] if st else '—'})"],
        ["Migration objects", ", ".join(f"{o} {OBJ[o][1]}" for o in f["objects"])],
        ["Legacy logic reused", ", ".join(f"#{k} {REG[k][3]}" for k in nums(dv[6])) or dv[6]],
        ["Basis", "NNWW SCv2 Data Migration Design v1.0; Test Strategy v1.0 (mocks)"],
        ["Status", "Draft v0.1 for functional review; source table names confirmed in the technical design"],
    ], [1.8, 5.2], size=8)
    D.table(["Version", "Description", "Date", "Author"], [["0.1", "Initial draft from Development Specifications and Data Migration Design", DATE, "Nammiai"], ["1.0", "[Approved]", "[Date]", "[Author]"]], [0.8, 3.6, 1.3, 1.3], size=8)
    D.h("1. Business Requirement", 1)
    D.body(f["req"])
    D.h("2. Objects in Scope", 1)
    D.table(["ID", "Object", "Source", "Target", "Method", "Volume"], [[OBJ[o][0], OBJ[o][1], OBJ[o][2], OBJ[o][3], OBJ[o][4], OBJ[o][5]] for o in f["objects"]],
            [0.4, 1.6, 1.1, 1.4, 1.0, 1.5], size=7.2)
    D.h("3. Source and Extraction", 1)
    D.table(["Data", "Source / selection"], [list(x) for x in f["source"]], [2.3, 4.7], size=7.8)
    D.h("4. Transformation and Mapping" if d == "SC-C01" else "4. Data Cleansing Rules", 1)
    widths = [1.6, 2.0, 2.7, 0.7] if d == "SC-C01" else [1.8, 2.7, 1.6, 0.9]
    D.table(f["mapping_hdr"], f["mapping"], widths, size=7.4)
    D.h("5. Load Approach", 1)
    D.table(["Aspect", "Design"], [list(x) for x in f["load"]], [1.4, 5.6], size=7.8)
    D.h("6. Processing Logic", 1)
    D.body(sp["trigger"], bold_lead="Trigger:")
    for i, s in enumerate(sp["logic"], start=1):
        D.bullet(s, f"Step {i}.")
    D.body(sp["outputs"], bold_lead="Output:")
    D.h("7. Reconciliation and Validation", 1)
    D.table(["Check", "Method", "Target"], f["recon"], [1.5, 3.7, 1.8], size=7.6)
    D.h("8. Error Handling", 1)
    D.body(sp["errors"])
    D.h("9. Security", 1)
    D.body(sp["security"] + ". Extracts and staging data encrypted; access limited to named migration staff; staging deleted after sign-off.")
    D.h("10. Dependencies, Assumptions and Open Points", 1)
    D.body(sp["deps"], bold_lead="Dependencies:")
    for t in (sp["open"] or []) + ["Source table names and selection rules confirmed in the technical design"]:
        D.bullet(t)
    D.h("11. Test Cases", 1)
    tcs = [(f"TC-{d[3:]}-{i + 1:02d}", *t) for i, t in enumerate(f["tests"])]
    D.table(["ID", "Scenario", "Preconditions / test data", "Input", "Expected result", "Type"], [list(t) for t in tcs], [0.75, 1.3, 1.6, 1.1, 1.65, 0.6], size=7)
    if st:
        D.body("; ".join(f"Given {g}, when {w}, then {t}." for g, w, t in st["ac"]), bold_lead=f"Enabler story {st['id']} acceptance criteria covered:")
    D.h("12. Test Scripts", 1)
    for t in tcs:
        D.h(f"{t[0]} {t[1]}", 2)
        steps = std_script(t[1:], f["logon"], f["verify"])
        D.table(["Step", "Action", "Expected result", "Actual / pass-fail"], [[i + 1, a, e, ""] for i, (a, e) in enumerate(steps)], [0.45, 3.0, 2.6, 0.95], size=7.4)
        for i, (a, e) in enumerate(steps, start=1):
            TS.append([d, t[0], t[1], t[5], i, a, e, "", "Not run"])
    D.h("13. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW data owner", "[Name]", "[Date]"], ["Nammiai migration lead", "[Name]", "[Date]"], ["Nammiai functional lead", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"FS {d} {f['title']} v0.1.docx")
    D.save(path)
    print(path)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Test Scripts"
for j, (h, w) in enumerate(zip(["Conversion", "Test case", "Scenario", "Type", "Step", "Action", "Expected result", "Actual result", "Status"], [11, 13, 36, 12, 6, 60, 55, 30, 10]), start=1):
    c = ws.cell(row=1, column=j, value=h)
    c.fill, c.font = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
for i, r in enumerate(TS, start=2):
    for j, v in enumerate(r, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.font = Font(name="Segoe UI", size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
ws.freeze_panes = "A2"
wb.save(OUT_X)
print(OUT_X, len(TS), "steps", sum(len(f["tests"]) for f in FS.values()), "test cases")
