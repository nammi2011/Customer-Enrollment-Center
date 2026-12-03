# -*- coding: utf-8 -*-
"""NNWW AMI – cutover rehearsal checklist (Word) and execution workbook (Excel) for mock 1, mock 2 and mock 3
(dress rehearsal) of the AMI track inside the combined S/4HANA / SCv2 cutover.

Sources: AMI cutover plan tasks (AC01…), data migration objects and reconciliation, SAP standard service catalogue,
configuration (CDD-A01…A07), remote-disconnection operating model.
Usage: python build_nnww_ami_rehearsal.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
import nnww_ami_master as M
import nnww_ami_sapref as R
from nnww_ami_common import new_doc, doc_control

OUT_D = os.path.join(M.OUT, "NNWW_AMI_Cutover_Rehearsal_Checklist_v1.0.docx")
OUT_X = os.path.join(M.OUT, "NNWW_AMI_Cutover_Rehearsal_Workbook_v1.0.xlsx")
AC = {t[3]: f"AC{i + 1:02d}" for i, t in enumerate(M.CUTOVER)}


def ac(fragment):
    return next((v for k, v in AC.items() if fragment in k), "—")


MOCKS = [  # id, sprint, environment, scope, exit criteria
    ("M1", "S15 (IP sprint)", "S/4 QAS (converted copy of ECC) + Sentryx sandbox",
     "Data rehearsal: AMI attribute fill, endpoint / PoD external id load, crosswalk reconciliation on full volume, open disconnection documents count",
     "Crosswalk match ≥ 99 %; all load steps timed; defects logged"),
    ("M2", "S19", "S/4 PRE + Integration Suite QAS + Sentryx sandbox",
     "M1 + EAMISYNC initial synchronisation, open documents and holds migration, iFlow re-point, midnight-read upload at full volume, partial rollback drill",
     "Crosswalk ≥ 99.9 %; sync confirmations ≥ 99.9 %; MNRR upload ≤ 30 min; timings fit the window"),
    ("M3", "S24 (dress rehearsal)", "S/4 PRE (production-like) + Integration Suite QAS + Sentryx sandbox with test meters",
     "Full AMI runbook in weekend sequence incl. emergency stop, command authority switch, test disconnect / reconnect, go / no-go simulation, day-1 simulation and full rollback drill",
     "100 % reconciliation; every AMI task within its time box; test commands confirmed; rollback ≤ 2 h; no open P1 / P2"),
]
# section, [(check, owner, mocks, evidence, pass criterion, target hours, cutover task)]
SECTIONS = [
    ("A. Readiness before the rehearsal", [
        ("S/4 rehearsal client refreshed from ECC production and converted; AMI business functions active (ISU_AMI_1, _2, _4A, _4B, _5 + ISU_AMI_5_SMDS, ISU_AMI_4_DIS)", "Basis / AMI S/4 lead", "M1 M2 M3", "SFW5 screenshot", "All listed active", "", "—"),
        ("Runbook version frozen for this rehearsal; task owners and backups named; timekeeper appointed", "Cutover manager", "M1 M2 M3", "Runbook version", "Signed off", "", "—"),
        ("ECC extracts taken: device AMI attributes, endpoint ids, PoD external ids, open disconnection documents / orders / holds", "Data migration lead", "M1 M2 M3", "Extract counts", "Counts recorded", "2", "—"),
        ("Sentryx sandbox loaded with the current meter / endpoint inventory export; test meters (RDM valves) available and registered", "AMI integration lead / Mueller", "M2 M3", "Sentryx export + test meter list", "Inventory = production count ± 0.5 %", "", "—"),
        ("Integration Suite QAS package NNWW AMI deployed with rehearsal endpoints; OAuth clients and certificates valid", "AMI integration lead", "M2 M3", "Deployed iFlow list", "All iFlows started", "", ac("OAuth clients")),
        ("Defect log, war-room bridge and communication list ready; go / no-go criteria (A-CP1…A-CP4) agreed", "Cutover manager", "M2 M3", "Checkpoint sheet", "Agreed", "", "—"),
    ]),
    ("B. Freeze simulation", [
        ("Crosswalk freeze applied (device changes only through the emergency path) and final pre-freeze reconciliation run", "Metering master data", "M2 M3", "Reconciliation report", "100 % or explained", "1", ac("Crosswalk freeze")),
        ("Disconnection orders in status 26 (requested) worked off; no non-payment disconnections scheduled Friday–Monday noon", "Collections", "M2 M3", "EAMIDISCMON01 selection", "Zero in status 26", "", ac("status 26")),
        ("Open MR orders sent through the legacy request file completed or reversed", "Metering", "M2 M3", "MR order list", "Zero open legacy orders", "", ac("legacy request file")),
    ]),
    ("C. Stop and switch-off", [
        ("Emergency-stop flag set in Integration Suite; a test command is rejected", "AMI integration lead", "M3", "Rejected test message", "No command reaches Sentryx", "0.5", ac("Emergency-stop flag set")),
        ("ECC AMI jobs stopped (send, MR orders, events, legacy Sentryx programs) and job list captured", "AMI S/4 lead", "M3", "SM37 list", "No AMI job released in ECC", "0.5", ac("Emergency-stop flag set")),
    ]),
    ("D. S/4 technical readiness", [
        ("Service configuration: logical ports / endpoints active for every service in the SAP Standard Service Catalogue", "AMI integration lead", "M2 M3", "SOAMANAGER export",
         f"{len(R.MR_SERVICES) + len(R.DISC_SERVICES) + len(R.DEVICE_SERVICES) - 1} operations configured", "1", ac("business functions, logical ports")),
        ("FEH active (ISU_SE_FEH_EXCEPTION) for DEVICE and MRDOC operations; PPO processes UDEV001–008, MRDOC002 assigned to Z_AMI_OPS", "AMI S/4 lead", "M2 M3", "PPO test entry", "Test error lands in PPO", "", "—"),
        ("SMDS customizing active; device-category AMI data (AMS / capability-group determination groups) complete for all Mueller categories", "AMI S/4 lead", "M1 M2 M3", "Customizing check list", "No category without AMI data", "", ac("business functions, logical ports")),
        ("Remote-disconnection tables filled: eligible reasons, daily limit, cut-off, slots, monitor thresholds, weather thresholds; factory calendar NW_RCD", "AMI S/4 lead", "M2 M3", "Table extracts", "Values = signed-off CDD-A04", "", "—"),
        ("AMI job schedule prepared but not released (SMDS, send slots, reconnect, events, monitors)", "AMI S/4 lead", "M3", "Job list vs CDD job schedule", "All jobs defined, status scheduled", "", "—"),
        ("Roles and AMI authorization objects (E_AMI_MON, E_AMI_SMDS, E_AMI_EM, E_AMI_OPST, EAMI_CO_IN) assigned to batch and rehearsal users", "Security", "M2 M3", "SU53 free test", "No authorization errors", "", "—"),
    ]),
    ("E. Data migration", [
        ("REAMI_FILL_AMS_AMCG_IN_DEVICE run; AMS and capability group filled for all AMI devices", "Data migration lead", "M1 M2 M3", "Report log + count", "Count = AMI devices in extract", "2", ac("SMDS initial synchronisation")),
        ("EAMICAG run: activation groups set (W1S commissioned, W1N not yet commissioned); protected premises carry W1C", "Data migration lead", "M1 M2 M3", "Log + protected list check", "100 % of protected premises W1C", "1", "—"),
        ("Endpoint ids and PoD external ids loaded (AM-C01)", "Data migration lead", "M1 M2 M3", "Load log", "Error rate 0 after fixes", "2", "—"),
        ("Open disconnection documents, orders and command holds migrated and statuses verified (AM-C02)", "Data migration lead", "M1 M2 M3", "ECC vs S/4 counts by status", "100 % by status", "2", ac("Open disconnection documents")),
    ]),
    ("F. Synchronisation with Sentryx", [
        ("EAMISYNC initial synchronisation executed with the agreed parallel jobs; runtime recorded", "AMI integration lead", "M2 M3", "Mass activity log", "Runtime ≤ time box", "6", ac("SMDS initial synchronisation")),
        ("Replication confirmations received; FEH / PPO errors (UDEV002) worked", "AMI operations", "M2 M3", "PPO statistics", "≥ 99.9 % confirmed; rest resolved", "2", ac("SMDS initial synchronisation")),
        ("SMDS delta job (EAMISMDS) runs twice without error after the initial load", "AMI operations", "M2 M3", "Job log", "No error; TEAMI_SMDSTRIGG emptied", "0.5", "—"),
    ]),
    ("G. Reconciliation", [
        *[(f"{r[0]}: {r[1]}", "Metering master data / AMI operations", "M1 M2 M3" if r[0] != "SMDS confirmations" else "M2 M3", "Reconciliation report", r[2], "1", "—") for r in M.RECON],
        ("Mismatch categories report (00…99, VS, RA) reviewed; no open valve-state (VS) mismatch", "AMI operations", "M1 M2 M3", "AM-X01 report", "Zero VS; others explained", "1", "—"),
    ]),
    ("H. Integration switch", [
        ("iFlows re-pointed from ECC to the S/4 rehearsal endpoints; legacy Sentryx–ECC integration disabled in the sandbox", "AMI integration lead", "M2 M3", "Configuration change record", "All AMI iFlows point to S/4", "1", ac("iFlows re-pointed")),
        ("Test message per interface (AMI-01 … AMI-16) passes end to end with correlation id", "AMI integration lead", "M2 M3", "Message monitor export", "All interfaces green", "1", ac("iFlows re-pointed")),
    ]),
    ("I. Command authority", [
        ("Command authority switched to S/4; emergency-stop flag released for test meters only", "AMI lead", "M3", "Change record", "Only S/4 issues commands", "0.5", ac("Command authority switched")),
        ("Test remote disconnect and reconnect on two test meters: status 26 → 27, document completed, reads received", "Collections / AMI operations", "M3", "EAMIDISCMON01 + Sentryx history", "Both confirmed within 30 min", "1", ac("Command authority switched")),
        ("Cancellation test on a third test meter before execution; approval (AM-W01) and command hold block tests", "Collections", "M3", "Order history", "Cancellation confirmed; held order not sent", "0.5", "—"),
    ]),
    ("J. Go / no-go simulation", [
        ("A-CP1 … A-CP4 evaluated with evidence; decision minutes written as in the real weekend", "Cutover manager / steering committee", "M3", "Decision minutes", "All criteria evidenced", "0.5", ac("go-live decision")),
    ]),
    ("K. Day-1 simulation", [
        ("Midnight-read upload of a full Sentryx sandbox export into S/4", "AMI operations", "M2 M3", "Upload log", "≥ 98.5 % posted within 30 min", "0.5", ac("First MNRR upload")),
        ("EAMIDISCSEND01 slot run in simulation mode and one live slot on test meters; monitor + retry step executed", "Collections / AMI operations", "M3", "Mass activity logs", "Slots, limit and cut-off behave as configured", "1", ac("EAMIDISCSEND01 and event jobs")),
        ("Event processing (EAMIEVTPROC02) on a sample event file; BPEM cases created per rule", "Metering", "M3", "EAMIEVTMON01", "Cases as expected; no FEH open", "0.5", "—"),
        ("AMI cockpit and KPI tiles show rehearsal data; legacy AMI programs locked", "AMI operations", "M3", "Screenshots; lock list", "Data visible; legacy programs locked", "0.5", ac("Legacy custom AMI programs")),
    ]),
    ("L. Rollback drill", [
        ("iFlows re-pointed back to ECC endpoints; legacy integration re-enabled in the sandbox", "AMI integration lead", "M2 M3", "Change record", "ECC receives test messages", "1", "—"),
        ("Command authority returned to ECC; one test command from ECC confirmed; emergency stop released only after the ECC check", "AMI lead", "M3", "Test command log", "Confirmed", "0.5", "—"),
        ("Total rollback time recorded against the 2-hour target", "Timekeeper", "M3", "Timing sheet", "≤ 2 h", "", "—"),
    ]),
    ("M. Close-out", [
        ("Actual durations vs time boxes captured for every task; runbook updated with measured times", "Cutover manager", "M1 M2 M3", "Timing sheet", "Updated runbook version", "", "—"),
        ("Defects logged with severity and owner; P1 / P2 fixed and re-tested before the next mock", "Test lead", "M1 M2 M3", "Defect log", "No open P1 / P2 for M3 exit", "", "—"),
        ("Lessons learned captured and rehearsal exit criteria signed off", "AMI lead / cutover manager", "M1 M2 M3", "Sign-off sheet", "Signed", "", "—"),
    ]),
]
ITEMS = []
for sec, rows in SECTIONS:
    for i, r in enumerate(rows, 1):
        ITEMS.append((f"{sec[0]}{i:02d}", sec, *r))
CHECKPOINTS = [("A-CP1 Freeze ready", "Crosswalk 100 %; previous mock passed"), ("A-CP2 Stop confirmed", "Emergency stop active; ECC AMI jobs stopped; zero orders in status 26"),
               ("A-CP3 Technical ready", "Business functions, ports, SMDS, iFlows re-pointed; test messages OK"), ("A-CP4 AMI go", "Test disconnect / reconnect confirmed; open documents reconciled")]
SEVERITY = [("P1", "Blocks the cutover or risks a wrong valve action / lost reads", "Fix and re-rehearse the step before the next mock"),
            ("P2", "Step fails with a workaround or exceeds its time box", "Fix before the next mock"), ("P3", "Minor issue", "Fix before go-live"), ("P4", "Cosmetic / documentation", "Backlog")]


# ================================================================== Word
def word():
    D = new_doc("NNWW AMI Cutover Rehearsal Checklist", "Mock 1, mock 2 and dress rehearsal (mock 3) for the AMI track in the combined cutover")
    doc_control(D, ["NNWW AMI Cutover Plan v1.0", "NNWW AMI Data Migration Design v1.0", "NNWW AMI SAP Standard Service Catalogue v1.0"])
    D.h("1. Purpose and use")
    D.body("The AMI track rehearses its cutover tasks three times inside the programme mock cycles. Each rehearsal runs the applicable checks below in runbook order, "
           "records actual start / end times and evidence, and logs defects. Results go into the execution workbook (NNWW_AMI_Cutover_Rehearsal_Workbook_v1.0.xlsx); "
           "the runbook is updated with measured durations after every mock. No command is ever sent to a customer meter during a rehearsal – only Sentryx sandbox test meters.")
    D.h("2. Rehearsal plan")
    D.table(["Mock", "When", "Environment", "AMI scope", "Exit criteria"], MOCKS, [0.5, 0.9, 1.5, 2.4, 1.7], size=7.5)
    D.h("3. Roles")
    D.table(["Role", "Responsibility"], [("Cutover manager", "Runs the rehearsal, go / no-go simulation, timing and sign-off"), ("Timekeeper", "Records actual times per task in the workbook"),
             ("AMI lead", "Owns AMI decisions and the command authority switch"), ("AMI S/4 lead", "S/4 configuration, jobs, BAdIs"), ("AMI integration lead", "Integration Suite, SOAMANAGER, Sentryx connectivity"),
             ("Data migration lead", "AM-C01 / AM-C02 loads and counts"), ("Metering master data", "Crosswalk freeze and reconciliation"), ("Collections", "Disconnection orders, test commands"),
             ("AMI operations", "Monitors, PPO, cockpit, day-1 simulation"), ("Mueller", "Sentryx sandbox, test meters, confirmation of results")], [1.8, 5.2], size=8)
    D.h("4. Checklist")
    for sec, rows in SECTIONS:
        D.h(sec, 2)
        D.table(["☐", "Id", "Check", "Owner", "Mocks", "Evidence", "Pass criterion", "Time box (h)", "Task"],
                [("☐", it[0], it[2], it[3], it[4], it[5], it[6], it[7] or "—", it[8]) for it in ITEMS if it[1] == sec], [0.25, 0.4, 2.2, 0.9, 0.5, 0.8, 1.1, 0.45, 0.5], size=7)
    D.h("5. Checkpoints used in the go / no-go simulation")
    D.table(["Checkpoint", "Criteria"], CHECKPOINTS, [1.8, 5.2], size=8)
    D.h("6. Defect severity")
    D.table(["Severity", "Definition", "Rule"], SEVERITY, [0.8, 3.6, 2.6], size=8)
    D.h("7. Sign-off per rehearsal")
    D.table(["Mock", "Result (pass / conditional / fail)", "Open P1 / P2", "AMI lead", "Cutover manager", "Date"], [(m[0], "", "", "", "", "") for m in MOCKS], [0.6, 1.8, 1.0, 1.2, 1.4, 1.0], size=8)
    D.save(OUT_D)


# ================================================================== Excel
HF, HFONT, BF = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=9), Font(name="Segoe UI", size=9)
WRAP = Alignment(wrap_text=True, vertical="top")


def header(ws, cols, widths):
    ws.append(cols)
    for c in ws[ws.max_row]:
        c.fill, c.font, c.alignment = HF, HFONT, WRAP
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row=ws.max_row + 1, column=1).coordinate


def excel():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Rehearsal plan"
    header(ws, ["Mock", "When", "Environment", "AMI scope", "Exit criteria", "Planned date", "Result", "Signed off by"], [6, 16, 36, 60, 40, 14, 14, 20])
    for m in MOCKS:
        ws.append(list(m) + ["[date]", "", ""])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font, c.alignment = BF, WRAP
    status = DataValidation(type="list", formula1='"Not started,In progress,Passed,Failed,Not applicable"', allow_blank=True)
    for m in MOCKS:
        s = wb.create_sheet(f"{m[0]} checklist")
        cols = ["Id", "Section", "Check", "Owner", "Evidence", "Pass criterion", "Time box (h)", "Runbook task", "Status", "Actual start", "Actual end", "Actual (h)", "Variance (h)", "Defect id", "Comment"]
        header(s, cols, [7, 22, 60, 22, 22, 28, 9, 10, 13, 17, 17, 9, 10, 10, 30])
        s.add_data_validation(status)
        for it in [x for x in ITEMS if m[0] in x[4].split()]:
            s.append([it[0], it[1], it[2], it[3], it[5], it[6], float(it[7]) if it[7] else None, it[8], "Not started", None, None, None, None, "", ""])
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
    d = wb.create_sheet("Defects")
    header(d, ["Defect id", "Mock", "Checklist id", "Description", "Severity", "Owner", "Raised", "Fix target", "Status", "Re-tested in"], [10, 7, 11, 60, 9, 20, 12, 12, 12, 12])
    sev = DataValidation(type="list", formula1='"P1,P2,P3,P4"', allow_blank=True); d.add_data_validation(sev); sev.add("E2:E500")
    l = wb.create_sheet("Lessons learned")
    header(l, ["Mock", "Area", "What happened", "Lesson", "Action", "Owner", "Due"], [7, 18, 50, 40, 40, 18, 12])
    c = wb.create_sheet("Checkpoints")
    header(c, ["Checkpoint", "Criteria", "M2 result", "M3 result", "Evidence"], [22, 70, 12, 12, 30])
    for cp in CHECKPOINTS:
        c.append(list(cp) + ["", "", ""])
    for row in c.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.alignment = BF, WRAP
    wb.save(OUT_X)


if __name__ == "__main__":
    word(); excel()
    print(OUT_D); print(OUT_X, len(ITEMS), "checks;", {m[0]: sum(1 for x in ITEMS if m[0] in x[4].split()) for m in MOCKS})
