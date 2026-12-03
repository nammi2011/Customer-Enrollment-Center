# -*- coding: utf-8 -*-
"""NNWW - Functional Specifications (v0.1) for the SCv2 workflow (SC-W01), form / page (SC-F01) and report
(SC-R01) developments, with test cases and test scripts; plus a combined test-script workbook.

Usage: python build_nnww_scv2_wfr_fs.py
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
OUT_X = os.path.join(OUTDIR, "NNWW_SCv2_Workflow_Form_Report_Test_Scripts_v1.0.xlsx")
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
TYPE = {"W": "Workflow (W)", "F": "Form / page (F)", "R": "Report / analytics (R)"}


def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return sorted(i for i in out if i in REG)


FS = {
"SC-W01": dict(
    title="Charge, Credit and Refund Approval Workflow",
    req="Manual charges, credits and refunds above NNWW thresholds must be approved by an authorised person other than the requester before they post in S/4, whether requested from an SCv2 case or directly from the Customer Hub.",
    asis="ECC workflows 'Post Credit' and 'Post Refund' perform validations and approvals in the SAP Inbox (#70, #71).",
    design_title="Workflow design",
    design=[("Engine", "S/4 flexible workflow for the posting request (alternative: SAP Build Process Automation, 10 users licensed) – SCv2 case approvals cover requests raised inside cases"),
            ("Start condition", "Manual posting, credit or refund request with amount above the band threshold, or refund to a closed account"),
            ("Approver determination", "By amount band and team (see catalogue); requester excluded (segregation of duties)"),
            ("Inbox", "SAP Fiori My Inbox in SAP Build Work Zone; e-mail notification"), ("Result", "Approved → posting executed and document number returned to SCv2; rejected → requester notified with reason"),
            ("Escalation", "Reminder after [2] business days; escalation to the next level after [4]")],
    catalogue_title="Approval matrix (proposed)", catalogue_hdr=["Band", "Amount / condition", "Approver", "Notes"],
    catalogue=[["A1", "≤ $[250]", "No approval", "Posting direct"], ["A2", "$[250] – $[1,000]", "Team supervisor", "Billing / Collections"],
               ["A3", "$[1,000] – $[5,000]", "Customer Service manager", "—"], ["A4", "> $[5,000] or refund to closed account", "Finance manager", "Refund paid via City Finance (MUNIS)"]],
    tests=[("Below threshold", "Credit $[100]", "Request credit", "Posted without approval", "Positive"), ("Supervisor approval", "Credit $[500]", "Request credit", "Workflow to supervisor; posted after approval", "Positive"),
           ("Rejection", "Credit $[500]", "Supervisor rejects", "No posting; requester notified", "Negative"), ("Self-approval blocked", "Supervisor requests $[500]", "Approve own request", "Not allowed; routed to another approver", "Negative"),
           ("Escalation", "Pending [4] days", "No action", "Escalated to next level", "Positive"), ("Refund to closed account", "Closed CA with credit", "Request refund", "Finance manager approval; refund via payment run", "Positive")],
    logon="Log on to SCv2 as Z_BILLING (requester) and to My Inbox as approver", verify="Check S/4 posting document and workflow log",
),
"SC-F01": dict(
    title="Agent Card-Payment Page",
    req="Agents must take card payments over the phone or at the counter without card data ever entering SCv2, Integration Suite or S/4 (PCI).",
    asis="Card payments are keyed through SEW payment tools; POS payments interface #50; manual card-payment postings (#386, #389).",
    design_title="Page design",
    design=[("UI", "Button 'Take card payment' on the Customer Hub and payment arrangements; opens the SEW hosted payment page as URL mashup / pop-up"),
            ("Data passed", "Payment token / reference with contract account and amount – no card data"), ("Card entry", "Only on the SEW page; SEW validates and authorises"),
            ("Posting", "SEW posts the payment to S/4 through the existing SEW payment interface (re-platformed); visible in SCv2 Financials after posting"),
            ("Confirmation", "SEW confirmation number shown to the agent and noted on the interaction")],
    catalogue_title="Data exchanged", catalogue_hdr=["Element", "Direction", "Notes"],
    catalogue=[["Contract account", "SCv2 → SEW", "Reference only"], ["Amount", "SCv2 → SEW", "Editable by agent"], ["Agent ID", "SCv2 → SEW", "Audit"],
               ["Confirmation number, status", "SEW → agent", "Displayed in page; agent notes it"], ["Card number, CVV, expiry", "Never in SAP", "Entered only on SEW page"]],
    tests=[("Successful card payment", "CA with balance", "Take payment $[50]", "SEW confirmation; payment posted in S/4 and visible in SCv2", "Positive"),
           ("Declined card", "SEW test card declined", "Take payment", "Decline shown; no posting", "Negative"), ("PCI check", "Payment completed", "Inspect SCv2 records, CPI payloads, logs", "No card data anywhere in SAP", "Positive"),
           ("Page unavailable", "SEW page down", "Open page", "Message; agent offers IVR / portal", "Negative")],
    logon="Log on to SCv2 as Z_CSR; use SEW test cards", verify="Check S/4 payment document, SCv2 Financials and payload inspection",
),
"SC-R01": dict(
    title="Front-Office Analytics",
    req="Supervisors and managers need daily visibility of case backlog, SLA compliance, escalations, agent workload, and move / portal volumes by channel.",
    asis="Custom reports for move-in / move-out statistics and MI / MO counts across SEW and CRM (#378, #379, #383); alert count (#214).",
    design_title="Analytics design",
    design=[("SCv2", "SAP Analytics Cloud stories via SCv2 analytics (SSO configured); copies of SAP standard stories adapted with NNWW case types and teams"),
            ("S/4", "CDS-based analytical queries / Fiori apps for move and portal statistics"), ("Audience", "Supervisors, Customer Service management, Billing / Collections leads"),
            ("Refresh", "Near real time (SCv2); daily (S/4 CDS)")],
    catalogue_title="Report catalogue", catalogue_hdr=["Report", "Source", "Content", "Audience"],
    catalogue=[["R01 Case insights", "SCv2 (copy of SAP_Case Insights)", "Backlog, open / closed / escalated by type, source, priority", "Supervisors"],
               ["R02 SLA compliance", "SCv2 (copy of SAP_SLA Compliance)", "Cases beyond SLA by team and case type", "Supervisors, managers"],
               ["R03 Agent performance", "SCv2 (copy of SAP_Agents Performance)", "Open / closed per agent, by priority", "Supervisors"],
               ["R04 Escalations", "SCv2 (copy of SAP_Case Escalation)", "Escalated cases by user, account, case type", "Managers"],
               ["R05 Move statistics", "S/4 CDS", "Move-ins / move-outs by channel (agent, portal, mass) and month", "Customer Service manager"],
               ["R06 Repeat contacts", "SCv2", "Customers with ≥3 cases in 30 days", "Supervisors"]],
    tests=[("Case insights", "Test cases across types", "Open R01", "Counts match case list", "Positive"), ("SLA compliance", "Cases past SLA", "Open R02", "Overdue cases listed by team", "Positive"),
           ("Move statistics", "Moves by agent and portal", "Run R05 for month", "Counts match S/4 move documents", "Positive"), ("Access control", "CSR without analytics role", "Open R02", "Not accessible", "Negative")],
    logon="Log on to SCv2 as Z_SUPERVISOR (analytics role)", verify="Compare report figures with source lists",
),
}
assert sorted(FS) == sorted(d for d in DEV if DEV[d][1] in ("W", "F", "R"))


def std_script(tc, logon, verify):
    return [(logon, "Session ready"), (f"Prepare test data: {tc[1]}", "Data available"), (f"Execute: {tc[2]}", "System responds"), ("Check the result", tc[3]), (verify, "As expected")]


TS = []
for d, f in FS.items():
    dv, sp = DEV[d], SPEC[d]
    bpd, st = STORY.get(d, ("—", None))
    D = BrandedDoc(f"Newport News Waterworks  |  FS {d} {f['title']}", "v0.1  |  26 September 2026")
    D.title(f"Functional Specification – {d} {f['title']}", f"SAP Service Cloud V2 {TYPE[dv[1]].split(' (')[0].lower()} – with test cases and test scripts", "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / {TYPE[dv[1]]}"], ["Complexity", dv[5]], ["Technology", dv[4]],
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
    widths = {3: [1.9, 1.6, 3.5], 4: [1.5, 1.7, 2.5, 1.3]}[len(f["catalogue_hdr"])]
    D.table(f["catalogue_hdr"], f["catalogue"], widths, size=7.4)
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
            TS.append([d, t[0], t[1], t[5], i, a, e, "", "Not run"])
    D.h("12. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW process owner", "[Name]", "[Date]"], ["Nammiai functional lead", "[Name]", "[Date]"], ["Nammiai technical lead", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"FS {d} {f['title']} v0.1.docx")
    D.save(path)
    print(path)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Test Scripts"
hdr = ["Development", "Test case", "Scenario", "Type", "Step", "Action", "Expected result", "Actual result", "Status"]
for j, (h, w) in enumerate(zip(hdr, [11, 13, 36, 11, 6, 60, 55, 30, 10]), start=1):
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
