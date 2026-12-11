# -*- coding: utf-8 -*-
"""NNWW SCv2 – cutover rehearsal checklist (Word) and execution workbook (Excel) for mock 1, mock 2 and mock 3
(dress rehearsal) of the Service Cloud V2 track inside the combined S/4HANA / SCv2 / AMI cutover.

Sources: SCv2 cutover plan (tasks C001…, checkpoints CP1–CP4, freezes, partner switch-over, rollback) and the SCv2
data migration design (objects M01–M19, mocks, reconciliation checks).
Usage: python build_nnww_scv2_rehearsal.py
"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_alignment as _AL; _AL.hook_saves(legacy_data=True)  # planning data per earlier work item; SC IDs → master list D1–D9, G10–G12 in every saved file
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


CP = load("build_nnww_scv2_cutover_plan.py", "\n# ------------------------------------------------------------------ figure\n")
BrandedDoc, SC, DM = CP["BrandedDoc"], CP["SC"], CP["DM"]
T, CHECKPOINTS, SWITCH, FREEZE, ROLLBACK = CP["T"], CP["CHECKPOINTS"], CP["SWITCH"], CP["FREEZE"], CP["ROLLBACK"]
BPD_READY, N_SMOKE, E2E = CP["BPD_READY"], CP["N_SMOKE"], CP["E2E"]
DATE = "26 September 2026"
OUT_D = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Cutover_Rehearsal_Checklist_v1.2.docx")
OUT_X = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Cutover_Rehearsal_Workbook_v1.2.xlsx")


def task(fragment):
    return next((x["id"] for x in T if fragment in x["task"]), "—")


OBJ = {o[0]: o[1] for o in DM["OBJECTS"]}


def load_task(code):
    return next((x["id"] for x in T if x["task"].startswith("Initial load") and code in x["task"]), "—")
MOCKS = [  # id, when, environment, scope, exit
    ("M1", "S15 (IP sprint)", "SCv2 test tenant + Integration Suite QAS + S/4 QAS (converted copy)",
     "Initial loads M03–M07 and M13; interaction history sample (1 month of M09); mapping rules and code lists validated", "Loads run end to end; mapping rules validated; all steps timed"),
    ("M2", "S19 (before UAT)", "SCv2 test tenant + Integration Suite QAS + S/4 PRE",
     "Full initial load (M01–M08, M13) + 24-month history (M09, M11) + open cases (M10) by target case type; ID mapping; delta activation; BPD configuration check; partner test switch-over; UAT data basis",
     "Counts 100 % (or explained); samples ≥ [99] %; ID mapping 100 %; deltas working"),
    ("M3", "S24 (dress rehearsal)", "SCv2 pre-production (or PRD before go-live) + Integration Suite PRD-like + S/4 PRE",
     "Full runbook in weekend order with production-like volumes: freeze simulation, loads, reconciliation (CP3), switch-over tests, smoke tests, business verification, go / no-go (CP4), rollback drill",
     f"Within the cutover window; reconciliation 100 %; {N_SMOKE} smoke tests passed; BPD readiness signed for all 8 BPDs; business verification signed; rollback within its time box; no open P1 / P2"),
]
LOADS = [("M03", "Contract accounts"), ("M04", "Premises, connection objects"), ("M05", "Points of delivery and premise–PoD links"), ("M01", "Business partners"),
         ("M02", "BP relationships and contacts"), ("M13", "Extension-field values"), ("M06", "Service products")]
SECTIONS = [
    ("A. Readiness before the rehearsal", [
        ("Rehearsal tenants ready: SCv2, Integration Suite, API Management, Cloud Connector; S/4 rehearsal client converted and CVI complete", "Integration lead / S/4 programme", "M1 M2 M3", "Tenant checklist", "All systems reachable", "", task("Production tenants ready")),
        ("Transports / change projects of the build imported into the rehearsal tenants (SCv2 change project, TMS iFlows and API proxies, CTS S/4 objects)", "Release manager", "M2 M3", "Transport log", "Smoke test in tenant passed", "4", task("Production transports imported")),
        ("Settings that are not transported (rules, autoflows, validations from Configuration Guide v1.4) re-keyed and four-eyes checked; extension fields published", "SCv2 functional lead", "M2 M3", "Re-key checklist", "Signed", "2", task("Settings that are not transported")),
        ("BPD decisions verified per BPD (case-type schemas and statuses, routing, priorities, service levels, alerts, mailboxes, approvals, surveys, links)", "SCv2 functional lead + BPD owners", "M2 M3", "BPD readiness sheet", "All 8 BPDs signed", "3", task("BPD decisions verified")),
        ("Master-list builds in the rehearsal landscape: D1, D2, D3, G12 (and G10 option A) in S/4; D4, D5 in Integration Suite; optional builds only if agreed", "Development lead", "M2 M3", "Development Build Tracker", "Every agreed build deployed and DT passed", "", task("Master-list builds")),
        ("Code lists, value mappings, service catalogs and case types verified (M08, M14, M15)", "SCv2 functional lead", "M1 M2 M3", "Checklist; ISU_C4C_V2_CODE_LIST_MAPPING", "No missing values", "1", task("Code lists, value mappings, service catalogs")),
        ("Business users and roles provisioned (IAS federation); rehearsal users can log on per role", "NNWW IT + integrator", "M2 M3", "Test log-on per role", "All roles OK", "", task("Business users and roles")),
        ("CRM extracts taken: interaction history (24 months up to cut-off D1), open follow-ups, notes, consents", "Data migration lead", "M1 M2 M3", "Extract counts", "Counts recorded", "3", task("Bulk interaction history extract")),
        ("Runbook version frozen; task owners, backups and timekeeper named; command centre and bridge line tested", "Cutover manager", "M2 M3", "Runbook version; bridge test", "Signed off", "", task("Command centre set up")),
    ]),
    ("B. Freeze simulation", [
        ("Configuration / transport freeze applied in the rehearsal landscape", "Release manager", "M3", "Freeze notice", "No unapproved change during the rehearsal", "", task("Configuration and transport freeze")),
        ("Open CRM activities closed or flagged for migration as open cases (M10) with a target case type", "NNWW supervisors", "M2 M3", "Open-item report", "Every open item closed or flagged with a case type", "", task("Open CRM activities closed")),
        ("Final cleansing checks (addresses, locks, technical master data, Z-fields): zero open mandatory findings", "Data migration lead", "M2 M3", "ZSC_MIG_CHK_* reports", "Clean", "2", task("Final cleansing-check runs")),
        ("CRM master-data freeze and CRM read-only switch simulated; SEW / IVR maintenance mode tested", "NNWW Customer Service / NNWW IT", "M3", "Read-only confirmed; maintenance pages", "No new CRM data", "0.5", task("Cutover start; CRM set to read-only")),
    ]),
    ("C. S/4 dependency", [
        ("S/4 conversion hand-over point and time agreed with the S/4 programme; SCv2 loads start only after hand-over", "Cutover manager / S/4 programme", "M2 M3", "Hand-over record", "Hand-over time met", "", task("S/4HANA conversion completed")),
        ("Code lists / value mappings verified against the S/4 rehearsal system", "Integration lead", "M2 M3", "ISU_C4C_V2_CODE_LIST_MAPPING report", "No mismatch", "0.5", task("Code lists / value mappings verified")),
    ]),
    ("D. Initial loads", [
        *[(f"Initial load {m}: {n} – runtime and message volume recorded", "Data migration lead", "M1 M2 M3" if m in ("M03", "M04", "M05", "M13", "M06") else "M2 M3", "Load log; message monitoring",
           "No failed messages; volume within the agreed plan", "[x]", load_task(m)) for m, n in LOADS],
        ("Org units, employees and business users (M07) imported", "Data migration lead", "M1 M2 M3", "Import log", "0 errors", "1", "—"),
        ("Integration Suite message consumption of the initial load compared with the licence plan", "Integration lead", "M2 M3", "Usage report", "Within the agreed one-off volume", "", "—"),
    ]),
    ("E. ID mapping and deltas", [
        ("ZSC_MIG_RECON run and External ID Mapping export loaded (MIG_IDMAP)", "Data migration lead", "M2 M3", "Recon report; import log", "100 % of S/4 IDs mapped", "1", task("ZSC_MIG_RECON")),
        ("Deltas activated (FQEVENTS 1031, SWE2, DRF) and one delta tested per object type", "Integration lead", "M2 M3", "Delta test log", "Each object type replicates", "1", task("ZSC_MIG_RECON")),
    ]),
    ("F. History and open items", [
        ("Interaction history bulk (24 months → D1) and delta (D1 → freeze) imported (M09); notes (M11) linked", "Data migration lead", "M2 M3", "Import logs", "Counts reconciled", "[x]", task("Interaction history: bulk")),
        ("Interaction history sample (1 month) imported and checked", "Data migration lead", "M1", "Import log", "Mapping rules confirmed", "1", "—"),
        ("Open cases (M10) imported with case type, status, priority and service level and routed to the service-unit queues; attachment links (M12) resolve to the archive", "Data migration lead", "M2 M3", "Case list per case type; link test", "100 % open items present in the right queue; links open", "1", task("Open CRM follow-ups imported")),
        ("Consent / marketing permissions (M16) imported", "Data migration lead", "M2 M3", "Import log", "Counts reconciled", "0.5", "—"),
    ]),
    ("G. Reconciliation (CP3)", [
        *[(f"{r[0]}: {r[1]}", "Data migration lead", "M1 M2 M3" if r[0] in ("Record counts", "Key fields", "Integration messages") else "M2 M3", "Reconciliation report", r[2], "", task("Checkpoint CP3")) for r in DM["RECON"]],
        ("Checkpoint CP3 signed by the data migration lead", "Data migration lead", "M2 M3", "Signed reconciliation report", "Signed", "0.5", task("Checkpoint CP3")),
    ]),
    ("H. Partner switch-over tests", [
        *[(f"{s[0]}: {s[1]}", s[3], "M2 M3" if s[0].startswith(("S/4 events", "Service orders", "Cityworks", "Sentryx", "SEW", "Card")) else "M3", s[4], "Test passed; fallback confirmed: " + s[5], "", task("Integration switch-over")) for s in SWITCH],
    ]),
    ("I. Smoke tests and business verification", [
        (f"{N_SMOKE} E2E scenario checkpoints (Test Strategy v1.2) executed with test customers (no customer impact); SEW portal / IVR scenarios by the S/4 programme", "Test lead", "M2 M3", "Smoke-test checklist", f"{N_SMOKE} / {N_SMOKE} passed", "3", task("Smoke tests")),
        *[(f"{r[0]} {r[1]}: smoke scenarios {r[6]} passed", "BPD key user", "M3", "Smoke-test checklist", "All passed; BPD owner signs readiness", "", task("Smoke tests")) for r in BPD_READY],
        ("Business verification: 50 customers compared CRM vs. SCv2 (history, balances, premises)", "NNWW data owner", "M2 M3", "Signed verification sheet", "50 / 50 match or explained", "3", task("Business verification")),
    ]),
    ("J. Go / no-go simulation (CP4)", [
        ("CP1–CP4 criteria evaluated with evidence; decision minutes written as for the real weekend", "Cutover manager / steering committee", "M3", "Decision minutes", "All criteria evidenced", "0.5", task("Checkpoint CP4")),
        ("Channel switch simulated: CTI routing, shared-mailbox forwarding, SEW / IVR out of maintenance; test call, e-mail and portal request", "Integration lead + City IT", "M3", "Test call / e-mail / portal log", "All three create interactions or cases", "1", task("Switch channels")),
    ]),
    ("K. Day-1 simulation", [
        ("Agents (super-users) handle scripted calls in SCv2: identification, move-in, billing inquiry, case with S/4 follow-up", "NNWW Customer Service", "M3", "Scripted call log", "All calls completed in SCv2", "2", task("Go-live (M8)")),
        ("Integration monitoring and hypercare desk process rehearsed (status call, incident logging)", "Hypercare lead", "M3", "Status report", "Incidents logged and routed", "1", task("Status call 1")),
        ("Day-1 BPD checks rehearsed (D4 ZBPM cases, D5 work-order numbers, alerts A01–A12, D1 move orders, D3 letters, queues and service levels)", "Hypercare lead + BPD owners", "M3", "Day-1 check per BPD", "Every BPD reported", "1", task("Day-1 BPD checks")),
    ]),
    ("L. Rollback drill", [
        ("Rollback before CP4: Zoom Contact Center and e-mail stay on CRM; SEW / IVR follow the S/4 rollback; D4 / D5 flows switched off; CRM restored to read-write; SCv2 rehearsal data reset", "Cutover manager", "M3", "Rollback log", "CRM usable; channels on CRM", "2", "—"),
        ("Rollback aligned with the S/4 programme's latest point of return and with the AMI track (AMI / MDM integrates with S/4, outside SvC)", "Cutover manager / S/4 programme / AMI lead", "M3", "Joint rollback timeline", "One agreed sequence", "", "—"),
        ("Total rollback time recorded", "Timekeeper", "M3", "Timing sheet", "Within the agreed time box", "", "—"),
    ]),
    ("M. Close-out", [
        ("Actual durations vs time boxes captured; runbook updated with measured times ([x] h entries replaced)", "Cutover manager", "M1 M2 M3", "Timing sheet", "Updated runbook version", "", "—"),
        ("Defects logged with severity and owner; P1 / P2 fixed and re-tested before the next mock", "Test lead", "M1 M2 M3", "Defect log", "No open P1 / P2 for M3 exit", "", "—"),
        ("Lessons learned captured; rehearsal exit criteria signed off", "Cutover manager / data migration lead", "M1 M2 M3", "Sign-off sheet", "Signed", "", "—"),
    ]),
]
ITEMS = [(f"{sec[0]}{i:02d}", sec, *r) for sec, rows in SECTIONS for i, r in enumerate(rows, 1)]
SEVERITY = [("P1", "Blocks the cutover, loses or corrupts customer data, or breaks a channel", "Fix and re-rehearse the step before the next mock"),
            ("P2", "Step fails with a workaround or exceeds its time box", "Fix before the next mock"), ("P3", "Minor issue", "Fix before go-live"), ("P4", "Cosmetic / documentation", "Backlog")]


def word():
    D = BrandedDoc("Newport News Waterworks  |  SCv2 Cutover Rehearsal Checklist", f"v1.2  |  11 December 2026")
    D.title("NNWW SCv2 Cutover Rehearsal Checklist", "Mock 1, mock 2 and dress rehearsal (mock 3) for the Service Cloud V2 track",
            f"Newport News Waterworks  |  v1.2  |  11 December 2026  |  Combined S/4HANA, SCv2 and AMI cutover")
    D.h("Document control", 2)
    D.table(["Version", "Date", "Change", "Author"], [("1.0", DATE, "First issue for NNWW review", "Nammiai Solution Team"), ("1.1", "11 December 2026", "Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)", "Nammiai Solution Team"),
                                                ("1.2", "11 December 2026", f"Aligned with the latest BPD details and Cutover Plan v1.4: BPD configuration and master-list build checks before each rehearsal, open cases by target case type, smoke tests on the {N_SMOKE} Test Strategy v1.2 scenarios with a check per BPD, partner switch-over restated (SEW portal, IVR and AMI / MDM integrate with S/4, outside SvC; Sentryx by link; D4 / D5 flows), day-1 BPD checks, BPD readiness sheet in the workbook", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])
    D.body("Sources: NNWW SCv2 Cutover Plan v1.4 (tasks, checkpoints, freezes, partner switch-over, rollback, BPD readiness), NNWW SCv2 Data Migration Design v1.1 (objects M01–M19, mocks, reconciliation), Configuration Guide v1.4 (BPD decisions) and Test Strategy v1.2 (E2E scenarios).")
    D.h("1. Purpose and use")
    D.body("The SCv2 track rehearses its cutover three times inside the programme mock cycles, together with the S/4HANA conversion and the AMI track. Each rehearsal runs the applicable checks in "
           "runbook order, records actual start / end times and evidence, and logs defects in the execution workbook (NNWW_SCv2_Cutover_Rehearsal_Workbook_v1.2.xlsx). "
           "After every mock the runbook's [x] h durations are replaced with measured times. Rehearsals use test customers only – no customer, partner production system or live channel is touched.")
    D.h("2. Rehearsal plan")
    D.table(["Mock", "When", "Environment", "SCv2 scope", "Exit criteria"], MOCKS, [0.5, 0.9, 1.5, 2.4, 1.7], size=7.5)
    D.h("3. Roles")
    D.table(["Role", "Responsibility"], [(r[0], r[2]) for r in CP["ROLES_C"]] + [("Timekeeper", "Records actual times per check in the workbook")], [1.8, 5.2], size=8)
    D.h("4. Checklist")
    for sec, _ in SECTIONS:
        D.h(sec, 2)
        D.table(["☐", "Id", "Check", "Owner", "Mocks", "Evidence", "Pass criterion", "Time box (h)", "Task"],
                [("☐", it[0], it[2], it[3], it[4], it[5], it[6], it[7] or "—", it[8]) for it in ITEMS if it[1] == sec], [0.25, 0.4, 2.2, 0.9, 0.5, 0.8, 1.1, 0.45, 0.5], size=7)
    D.h("4A. BPD readiness per rehearsal")
    D.body("Mock 2 and mock 3 check each BPD as it will be checked on the cutover weekend (Cutover Plan v1.4, section 5A).")
    D.table(["BPD", "Case types", "Builds", "Smoke scenarios", "M2", "M3"], [(f"{r[0]} {r[1]}", r[2], r[4], r[6], "[ ]", "[ ]") for r in BPD_READY], [1.6, 1.0, 1.4, 2.0, 0.5, 0.5], size=7.4)
    D.h("5. Checkpoints")
    D.table(["Checkpoint", "When", "Criteria", "Decision by"], CHECKPOINTS, [0.8, 1.2, 3.6, 1.4], size=8)
    D.h("6. Freezes rehearsed")
    D.table(["Freeze", "From", "Until", "Handling"], FREEZE, [1.8, 1.2, 1.2, 2.8], size=8)
    D.h("7. Rollback rules")
    D.table(["Aspect", "Rule"], ROLLBACK, [1.4, 5.6], size=8)
    D.h("8. Defect severity")
    D.table(["Severity", "Definition", "Rule"], SEVERITY, [0.8, 3.6, 2.6], size=8)
    D.h("9. Sign-off per rehearsal")
    D.table(["Mock", "Result (pass / conditional / fail)", "Open P1 / P2", "Data migration lead", "Cutover manager", "Date"], [(m[0], "", "", "", "", "") for m in MOCKS], [0.6, 1.8, 1.0, 1.3, 1.3, 1.0], size=8)
    D.save(OUT_D)


HF, HFONT, BF = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=9), Font(name="Segoe UI", size=9)
WRAP = Alignment(wrap_text=True, vertical="top")


def header(ws, cols, widths):
    ws.append(cols)
    for c in ws[ws.max_row]:
        c.fill, c.font, c.alignment = HF, HFONT, WRAP
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row=ws.max_row + 1, column=1).coordinate


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def excel():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Rehearsal plan"
    header(ws, ["Mock", "When", "Environment", "SCv2 scope", "Exit criteria", "Planned date", "Result", "Signed off by"], [6, 16, 36, 60, 40, 14, 14, 20])
    for m in MOCKS:
        ws.append(list(m) + ["[date]", "", ""])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font, c.alignment = BF, WRAP
    status = DataValidation(type="list", formula1='"Not started,In progress,Passed,Failed,Not applicable"', allow_blank=True)
    for m in MOCKS:
        s = wb.create_sheet(f"{m[0]} checklist")
        header(s, ["Id", "Section", "Check", "Owner", "Evidence", "Pass criterion", "Time box (h)", "Runbook task", "Status", "Actual start", "Actual end", "Actual (h)", "Variance (h)", "Defect id", "Comment"],
               [7, 22, 60, 22, 22, 28, 9, 10, 13, 17, 17, 9, 10, 10, 30])
        s.add_data_validation(status)
        for it in [x for x in ITEMS if m[0] in x[4].split()]:
            s.append([it[0], it[1], it[2], it[3], it[5], it[6], num(it[7]), it[8], "Not started", None, None, None, None, "", ""])
            r = s.max_row
            s[f"L{r}"] = f'=IF(AND(ISNUMBER(J{r}),ISNUMBER(K{r})),ROUND((K{r}-J{r})*24,2),"")'
            s[f"M{r}"] = f'=IF(AND(ISNUMBER(L{r}),ISNUMBER(G{r})),L{r}-G{r},"")'
            s[f"J{r}"].number_format = s[f"K{r}"].number_format = "yyyy-mm-dd hh:mm"
            status.add(f"I{r}")
        for row in s.iter_rows(min_row=2):
            for c in row:
                c.font, c.alignment = BF, WRAP
        last = s.max_row
        s.conditional_formatting.add(f"I2:I{last}", CellIsRule(operator="equal", formula=['"Failed"'], fill=PatternFill("solid", fgColor="F4CCCC")))
        s.conditional_formatting.add(f"I2:I{last}", CellIsRule(operator="equal", formula=['"Passed"'], fill=PatternFill("solid", fgColor="D9EAD3")))
        s.conditional_formatting.add(f"M2:M{last}", CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="FCE5CD")))
        s.append([]); s.append(["", "Summary", "Passed", f'=COUNTIF(I2:I{last},"Passed")', "Failed", f'=COUNTIF(I2:I{last},"Failed")', "Not started", f'=COUNTIF(I2:I{last},"Not started")'])
        s.append(["", "", "Total actual (h)", f"=SUM(L2:L{last})", "Total time box (h)", f"=SUM(G2:G{last})"])
    lt = wb.create_sheet("Load timings")
    header(lt, ["Object", "Description", "Method", "M1 records", "M1 runtime (h)", "M2 records", "M2 runtime (h)", "M3 records", "M3 runtime (h)", "Records / h (M3)"], [8, 50, 22, 11, 11, 11, 11, 11, 11, 13])
    for o in DM["OBJECTS"]:
        if o[4] in ("Replication from S/4", "SCv2 Data Import"):
            lt.append([o[0], o[1], o[4], None, None, None, None, None, None, None])
            r = lt.max_row
            lt[f"J{r}"] = f'=IF(AND(ISNUMBER(H{r}),ISNUMBER(I{r}),I{r}>0),ROUND(H{r}/I{r},0),"")'
    d = wb.create_sheet("Defects")
    header(d, ["Defect id", "Mock", "Checklist id", "Description", "Severity", "Owner", "Raised", "Fix target", "Status", "Re-tested in"], [10, 7, 11, 60, 9, 20, 12, 12, 12, 12])
    sev = DataValidation(type="list", formula1='"P1,P2,P3,P4"', allow_blank=True); d.add_data_validation(sev); sev.add("E2:E500")
    l = wb.create_sheet("Lessons learned")
    header(l, ["Mock", "Area", "What happened", "Lesson", "Action", "Owner", "Due"], [7, 18, 50, 40, 40, 18, 12])
    br = wb.create_sheet("BPD readiness")
    header(br, ["BPD", "Name", "Case types", "Decisions to verify", "Builds", "Switch-over", "Smoke scenarios", "M2 config", "M2 smoke", "M3 config", "M3 smoke", "BPD owner", "Comment"], [9, 30, 22, 50, 24, 40, 30, 11, 11, 11, 11, 18, 30])
    for r in BPD_READY:
        br.append(list(r[:7]) + ["", "", "", "", "", ""])
    for row in br.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.alignment = BF, WRAP
    c = wb.create_sheet("Checkpoints")
    header(c, ["Checkpoint", "When", "Criteria", "Decision by", "M2 result", "M3 result", "Evidence"], [10, 18, 60, 20, 12, 12, 30])
    for cp in CHECKPOINTS:
        c.append(list(cp) + ["", "", ""])
    for row in c.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.alignment = BF, WRAP
    wb.save(OUT_X)


if __name__ == "__main__":
    word(); excel()
    print(OUT_D); print(OUT_X, len(ITEMS), "checks;", {m[0]: sum(1 for x in ITEMS if m[0] in x[4].split()) for m in MOCKS})
    print("unmapped tasks:", [it[0] for it in ITEMS if it[8] == "—" and "Initial load" in it[2]])
