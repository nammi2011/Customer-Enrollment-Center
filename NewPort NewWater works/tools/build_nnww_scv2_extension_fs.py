# -*- coding: utf-8 -*-
"""NNWW - Functional Specifications (v0.1) for the 4 SCv2 extensions SC-X01 … SC-X04, with test cases and
step-by-step test scripts; plus a combined extension test-script workbook.

Master data: Solution Design DEVS (+ BL.EXTRA_DEVS), Development Specifications SPEC, SAFe backlog,
processes, RICEFW register. SAP limits from the SCv2 Solution Guide ch.11. Values in [brackets] are proposals.

Usage: python build_nnww_scv2_extension_fs.py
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
OUT_X = os.path.join(OUTDIR, "NNWW_SCv2_Extension_Test_Scripts_v1.0.xlsx")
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
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
REG = SD["REG"]
BACKLOG = BL.build_backlog(CAT["CONSOLIDATED"], CAT["BYID"], DEV, PROC)
STORY = {st["ref"]: (b, st) for b, v in BACKLOG.items() for st in v["stories"] if st["type"] == "Enabler story"}
SPEC = DS["SPEC"]
PROCS_BY_DEV = collections.defaultdict(list)
for pid, p in PROC.items():
    for d in [t.strip() for t in p[4].split(",")]:
        PROCS_BY_DEV[d].append(pid)


def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return sorted(i for i in out if i in REG)


NOT_LETTERS = {305: "cash-desk receipt (cash desk)", 316: "archiving of Adobe form data (S/4 ILM)", 317: "spool merge for print vendor (S/4 output / Datamatx)"}
RENAME = {307: "Customer Follow-Up Letter – Adjustment Letter (Frozen Pipes)", 308: "Customer Follow-Up Letter – Change Out Meter"}
LETTERS = [(f"L{i + 1:02d}", RENAME.get(k, REG[k][3]), f"#{k}") for i, k in enumerate([k for k in range(304, 320) if k in REG and k not in NOT_LETTERS])]

FS = {
"SC-X01": dict(
    title="Letter Request Service",
    req="Agents must request any of the standard CSR letters from a case or contract account; the letter must be produced by S/4 output management (print via Datamatx or e-mail) and appear in correspondence history and on the timeline.",
    asis="Custom programs produce CSR letters and a custom CRM dashboard triggers them (#215, #304, #306–#315, #318, #319).",
    design_title="Custom service and UI design",
    design=[("Entity", "Entity-based custom service 'Letter Request' (SCv2 custom services, ≤30 per tenant)"),
            ("Fields", "Letter type (code list), case ID, contract account, business partner, delivery channel (print / e-mail), language, status (Requested / Sent / Produced / Failed), S/4 correspondence ID, requested by / on, error text"),
            ("UI", "Custom button 'Request Letter' on case and contract account; quick-create form; list on the case 'Letters' tab"),
            ("Processing", "Autoflow on create → event notification to Cloud Integration → S/4 correspondence / output request (API confirmed in technical design) → response updates status and correspondence ID"),
            ("Timeline", "Custom timeline event 'Letter requested / produced'")],
    catalogue_title="Letter catalogue (from RFP Attachment A)",
    catalogue=[list(l) for l in LETTERS], catalogue_hdr=["Code", "Letter", "Legacy object"],
    tests=[("Request letter from case", "ZADJ case", "Request 'Adjustment Letter'", "Request status Sent; S/4 correspondence created; timeline entry", "Positive"),
           ("Request letter from contract account", "Contract account", "Request 'Customer Credit Reference Letter'", "Letter produced; history updated", "Positive"),
           ("E-mail channel", "Customer with e-mail consent", "Delivery channel e-mail", "Letter e-mailed; logged", "Positive"),
           ("Role restriction", "Z_CSR requests restricted letter type", "Open letter type list", "Restricted type not offered", "Negative"),
           ("S/4 failure", "S/4 output service stopped", "Request letter", "Status Failed with message; retry possible", "Negative")],
    logon="Log on to SCv2 as Z_CSR", verify="Check the Letter Request record, S/4 correspondence history and the timeline",
),
"SC-X02": dict(
    title="Customer Hub Mashups and Deep Links",
    req="Agents must open the S/4 back-office apps and the Sentryx hourly-usage view in context from SCv2, without re-searching, for processes that stay in S/4.",
    asis="CRM dashboards and transaction-launcher entries open ECC transactions (#206, #208, #209, #212, #216, #225, #229).",
    design_title="Mashup design",
    design=[("Type", "URL mashups (buttons / links) and HTML mashup (Sentryx usage) – SCv2 adaptation"), ("Authentication", "Single sign-on through IAS; S/4 authorisations apply"),
            ("Parameters", "Context IDs bound from the SCv2 object (premise, contract account, BPEM case, device, order)"), ("Rule", "Read / navigate only – no data written back to SCv2")],
    catalogue_title="Mashup catalogue",
    catalogue=[["M01", "Owner allocation (S/4 Fiori)", "Premise › button", "premise ID"], ["M02", "BPEM processing (S/4 Fiori)", "Contract account › Exceptions", "BPEM case / CA"],
               ["M03", "Implausible-read correction (S/4 Fiori)", "Premise › Services", "installation / premise"], ["M04", "Device / hydrant (S/4)", "Premise › device", "device ID"],
               ["M05", "Backflow device (S/4 EAM)", "Case ZBKF step", "premise / equipment"], ["M06", "Service-order list (S/4)", "Premise › service orders", "premise"],
               ["M07", "Sentryx hourly usage (HTML via API Management)", "Premise › Services tab", "device / premise"], ["M08", "Contract-account create CAA1 web GUI (optional)", "Contract account › create", "BP"]],
    catalogue_hdr=["ID", "Target", "Placement", "Parameters"],
    tests=[("Owner allocation link", "Landlord premise", "Click M01", "S/4 app opens for the premise under SSO", "Positive"), ("BPEM link", "CA with BPEM", "Click M02", "BPEM case opens", "Positive"),
           ("Sentryx usage", "AMI premise", "Open Services tab", "Hourly usage chart shown", "Positive"), ("No S/4 authorisation", "User without S/4 role", "Click M01", "S/4 denies access; SCv2 unaffected", "Negative"),
           ("Target unavailable", "S/4 down", "Click M06", "Browser error; no SCv2 data change", "Negative")],
    logon="Log on to SCv2 as Z_CSR with SSO", verify="Check the opened app shows the correct context",
),
"SC-X03": dict(
    title="NNWW Extension Fields and Mappings",
    req="NNWW-specific attributes must be available in SCv2 screens, rules, routing and analytics, and stay synchronised with S/4 where S/4 is the master.",
    asis="Z-fields on CRM business agreement / BP and custom tables (e.g., bankruptcy status in FKKVKP Z-fields, ZCS_ECC_CRM_BP).",
    design_title="Extension design",
    design=[("Limits", "≤150 extension fields per root entity, ≤30 per child entity; ≤10 searchable fields; code lists ≤100 codes (SAP)"),
            ("Replication", "Values mastered in S/4 replicate via custom exits on SAP iFlows (ProcessDirect) and S/4 proxy extension (e.g., Premise_ConnOBJ, namespace http://sap.com/xi/C4CS4/IS-UT) with BAdI ISU_C4C_V2_TECH_OBJS_REPL"),
            ("Naming", "Z_ prefix; S/4 source fields confirmed in technical design"), ("Transport", "Extension fields transported with change project (Extensibility Administrator first)")],
    catalogue_title="Extension field catalogue",
    catalogue=[["Case", "Contract account, premise, installation, division, S/4 order no. and status, BPEM case no., device no., AMI alert type, adjustment amount, adjustment reason, jurisdiction, regulatory flag, letter type, callback date", "SCv2 (S/4 references)"],
               ["Account / individual customer", "Language preference, critical-need flag, bankruptcy status, owner / tenant", "S/4 → SCv2"],
               ["Contract account", "Bankruptcy status, collection strategy, PromisePay enrolled, third-party flag, deposit-waiver reason", "S/4 → SCv2"],
               ["Premise", "Hydrant flag, backflow device, LCRR service-line material, access notes, jurisdiction (HRSD / JCSA / York), critical customer", "S/4 → SCv2"],
               ["Move", "Resident type (owner / tenant), ID verified, move reason, paperless opt-in", "SCv2 → S/4 (request exit)"],
               ["Service order (header)", "Premise, installation, device, connection object", "SCv2 → S/4 (SC-I03)"],
               ["Phone call / e-mail / task (migration)", "Original date, original agent, CRM reference, contract account, premise", "Import (SC-C01)"]],
    catalogue_hdr=["Entity", "Fields", "Direction"],
    tests=[("Premise field replication", "Hydrant flag set in S/4", "Run delta replication", "Flag visible on SCv2 premise", "Positive"), ("CA field replication", "Bankruptcy status in S/4", "Delta", "Value on SCv2 contract account", "Positive"),
           ("Move field to S/4", "Move with resident type 'tenant'", "Submit move", "Value passed via request exit", "Positive"), ("Case field in routing", "Case with jurisdiction HRSD", "Save case", "Routing rule uses the field", "Positive"),
           ("Wrong data type", "Text in a number field", "Save", "Validation error", "Negative"), ("Mapping error", "Unmapped code value", "Replicate", "Error in message monitoring", "Negative")],
    logon="Log on to SCv2 as Z_ADMIN / Z_CSR and to S/4 test system", verify="Check SCv2 record, Cloud Integration monitor and S/4 source field",
),
"SC-X04": dict(
    title="Case and Object Custom Logic",
    req="NNWW business rules must be enforced when agents save cases, service orders, contract accounts and customers, with defaults derived automatically.",
    asis="Rules enforced by custom CRM / ECC programs and workflows.",
    design_title="Custom-logic design",
    design=[("Types", "Validations (block or warn), determinations (default / derive), external pre / post hooks"), ("Limits", "≤20 validations and ≤10 determinations per entity (SAP)"),
            ("Enablement", "Restricted availability – SAP support ticket per entity (Case, Service Order, Contract Account, Individual Customer, Account)"),
            ("Transport", "Not transported by change project – re-key per tenant from this catalogue"), ("External hook", "HTTPS endpoint implemented as a Cloud Integration iFlow (BTP limited to Integration Suite)")],
    catalogue_title="Rule catalogue",
    catalogue=[["V-CASE-01", "Validation – Case", "ZADJ: adjustment amount and reason mandatory", "Error"], ["V-CASE-02", "Validation – Case", "ZFLD, ZWQL, ZMTR, ZNSV, ZINC: premise mandatory", "Error"],
               ["V-CASE-03", "Validation – Case", "Cannot complete while linked S/4 order status is open", "Error"], ["V-SO-01", "Validation – Service order", "Premise mandatory", "Error"],
               ["V-CA-01", "Validation – Contract account", "Paperless requires an e-mail address", "Error"], ["V-BP-01", "Validation – Individual customer", "Identification number must be masked (no full SSN pattern)", "Error"],
               ["D-CASE-01", "Determination – Case", "Priority from category and critical-need flag", "Default"], ["D-CASE-02", "Determination – Case", "Regulatory flag for ZWQL, ZBKF, formal ZCMP", "Default"],
               ["D-CASE-03", "Determination – Case", "Division from premise", "Default"], ["H-CASE-01", "External pre-hook – Case", "Check open S/4 orders / BPEM for the premise; return warning", "Warning"],
               ["H-SO-01", "External pre-hook – Service order", "Warn if an open order of the same type exists for the premise", "Warning"]],
    catalogue_hdr=["Rule", "Type / entity", "Logic", "Effect"],
    tests=[("ZADJ without amount", "New ZADJ case", "Save without amount", "Save blocked (V-CASE-01)", "Negative"), ("Field case without premise", "ZFLD case", "Save without premise", "Save blocked (V-CASE-02)", "Negative"),
           ("Priority determination", "Critical-need customer", "Create ZCOL case", "Priority set to Urgent (D-CASE-01)", "Positive"), ("Paperless without e-mail", "CA without e-mail", "Switch to paperless", "Error (V-CA-01)", "Negative"),
           ("Duplicate order warning", "Open ZLK order on premise", "Create another ZLK", "Warning (H-SO-01)", "Negative"), ("Hook timeout", "Hook endpoint stopped", "Save case", "Saved with warning (non-blocking)", "Negative")],
    logon="Log on to SCv2 as Z_CSR", verify="Check the saved record and Extensibility Administration logs",
),
}
assert sorted(FS) == sorted(d for d in DEV if d.startswith("SC-X"))


def std_script(tc, logon, verify):
    return [(logon, "Session ready"), (f"Prepare test data: {tc[1]}", "Data available"), (f"Execute: {tc[2]}", "System responds"), ("Check the result", tc[3]), (verify, "As expected")]


TS_ROWS = []
for d, f in FS.items():
    dv, sp = DEV[d], SPEC[d]
    bpd, st = STORY.get(d, ("—", None))
    D = BrandedDoc(f"Newport News Waterworks  |  FS {d} {f['title']}", "v0.1  |  26 September 2026")
    D.title(f"Functional Specification – {d} {f['title']}", "SAP Service Cloud V2 extension – with test cases and test scripts", "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / Extension (X)"], ["Complexity", dv[5]], ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{bpd} / {st['id'] if st else '—'} (feature {st['feature'] if st else '—'})"],
        ["Processes supported", ", ".join(f"{p} {PROC[p][1]}" for p in sorted(PROCS_BY_DEV.get(d, []), key=lambda v: [int(t) for t in v.split('.')])) or "—"],
        ["Legacy objects replaced", ", ".join(f"#{k} {REG[k][3]}" for k in nums(dv[6])) or dv[6]],
        ["Status", "Draft v0.1 for functional review; values in [brackets] confirmed in the BPD workshops"],
    ], [1.8, 5.2], size=8)
    D.table(["Version", "Description", "Date", "Author"], [["0.1", "Initial draft from Development Specifications v1.0", DATE, "Nammiai"], ["1.0", "[Approved]", "[Date]", "[Author]"]], [0.8, 3.6, 1.3, 1.3], size=8)
    D.h("1. Business Requirement", 1)
    D.body(f["req"])
    D.h("2. Current Process (As-Is)", 1)
    D.body(f["asis"])
    D.h("3. Proposed Solution", 1)
    D.body(dv[3])
    D.h(f"4. {f['design_title']}", 1)
    D.table(["Aspect", "Design"], [list(x) for x in f["design"]], [1.6, 5.4], size=7.8)
    D.h(f"5. {f['catalogue_title']}", 1)
    n = len(f["catalogue_hdr"])
    widths = {2: [1.6, 5.4], 3: [1.5, 4.0, 1.5], 4: [0.9, 1.8, 3.2, 1.1]}[n]
    D.table(f["catalogue_hdr"], f["catalogue"], widths, size=7.4)
    if d == "SC-X01":
        D.body("; ".join(f"#{k} {v}" for k, v in NOT_LETTERS.items()) + " – these objects in the same Attachment A range are not customer letters and are not requested through this service.",
               bold_lead="Excluded:")
    D.h("6. Processing Logic", 1)
    D.body(sp["trigger"], bold_lead="Trigger:")
    for i, s in enumerate(sp["logic"], start=1):
        D.bullet(s, f"Step {i}.")
    D.body(sp["outputs"], bold_lead="Output:")
    D.h("7. Error Handling", 1)
    D.body(sp["errors"])
    D.h("8. Security", 1)
    D.body(sp["security"])
    D.h("9. Dependencies, Assumptions and Open Points", 1)
    D.body(sp["deps"], bold_lead="Dependencies:")
    for t in sp["open"] or ["None"]:
        D.bullet(t)
    D.h("10. Test Cases", 1)
    tcs = [(f"TC-{d[3:]}-{i + 1:02d}", *t) for i, t in enumerate(f["tests"])]
    D.table(["ID", "Scenario", "Preconditions / test data", "Input", "Expected result", "Type"], [list(t) for t in tcs], [0.75, 1.3, 1.6, 1.1, 1.65, 0.6], size=7)
    if st:
        D.body("; ".join(f"Given {g}, when {w}, then {t}." for g, w, t in st["ac"]), bold_lead=f"Enabler story {st['id']} acceptance criteria covered:")
    D.h("11. Test Scripts", 1)
    for t in tcs:
        D.h(f"{t[0]} {t[1]}", 2)
        steps = std_script(t[1:], f["logon"], f["verify"])
        D.table(["Step", "Action", "Expected result", "Actual / pass-fail"], [[i + 1, a, e, ""] for i, (a, e) in enumerate(steps)], [0.45, 3.0, 2.6, 0.95], size=7.4)
        for i, (a, e) in enumerate(steps, start=1):
            TS_ROWS.append([d, t[0], t[1], t[5], i, a, e, "", "Not run"])
    D.h("12. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW process owner", "[Name]", "[Date]"], ["Nammiai functional lead", "[Name]", "[Date]"], ["Nammiai technical lead", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"FS {d} {f['title']} v0.1.docx")
    D.save(path)
    print(path)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Test Scripts"
hdr = ["Extension", "Test case", "Scenario", "Type", "Step", "Action", "Expected result", "Actual result", "Status"]
wid = [10, 13, 36, 11, 6, 60, 55, 30, 10]
for j, (h, w) in enumerate(zip(hdr, wid), start=1):
    c = ws.cell(row=1, column=j, value=h)
    c.fill, c.font = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
for i, r in enumerate(TS_ROWS, start=2):
    for j, v in enumerate(r, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.font = Font(name="Segoe UI", size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
ws.freeze_panes = "A2"
wb.save(OUT_X)
print(OUT_X, len(TS_ROWS), "steps", sum(len(f["tests"]) for f in FS.values()), "test cases", len(LETTERS), "letters")
