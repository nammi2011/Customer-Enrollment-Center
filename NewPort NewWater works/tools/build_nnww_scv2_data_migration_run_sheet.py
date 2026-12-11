# -*- coding: utf-8 -*-
"""NNWW - SCv2 Data Migration Run Sheet (xlsx) built from the Step-by-Step Guide content.

Reads the step tables from build_nnww_scv2_data_migration_step_guide.py (content part only), so the
guide and the run sheet stay in step.

Usage: python build_nnww_scv2_data_migration_run_sheet.py
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
src = open(os.path.join(HERE, "build_nnww_scv2_data_migration_step_guide.py"), encoding="utf-8").read()
G = {"__file__": os.path.join(HERE, "build_nnww_scv2_data_migration_step_guide.py")}
exec(src.split("# ---------------------------------------------------------------- document")[0], G)

OUT = G["OUT"].replace(f"Step_by_Step_Guide_{G['VER']}.docx", f"Run_Sheet_{G['VER']}.xlsx")
NAVY, TEAL, GREY = "1F3864", "2E75B6", "F2F2F2"
HDR = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
BODY = Font(name="Calibri", size=9)
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
STATUSES = ["Not started", "In progress", "Done", "Failed", "Blocked", "N/A"]

# ---------------------------------------------------------------- run-sheet rows
# phase, step, object / what, how, owner, check, depends on
ROWS = []
for s, what, how, who, done in G["PREP"]:
    ROWS.append(("A Preparation", s, what, how, who, done))
for s, issue, action, who in G["CLEANSE"]:
    ROWS.append(("B S/4 master data – cleansing", s, issue, action, who, "Open items = 0 or accepted"))
for s, obj, how, chk in G["S4_LOAD"]:
    ROWS.append(("B S/4 master data – replication", s, obj, how, "Integrator", chk))
for s, obj, how, chk in G["SCV2_MASTER"]:
    ROWS.append(("C SCv2-owned master data", s, obj, how, "SCv2 admin", chk))
OWN_D = {"D3": "NNWW supervisors + integrator", "D6": "NNWW Customer Service", "D12": "Integrator + City IT"}
for s, what, how, chk in G["CRM_TX"]:
    ROWS.append(("D CRM transactional data", s, what, how, OWN_D.get(s, "Integrator"), chk))
for i, (data, scv2, chk) in enumerate(G["S4_TX"], 1):
    ROWS.append(("E S/4 transactional data (live check)", f"E{i}", data, scv2, "NNWW key users", chk))
for s, chk, method, target in G["RECON"]:
    ROWS.append(("F Reconciliation", s, chk, method, "NNWW data owner" if s == "R5" else "Integrator", target))

DEPENDS = {"A6": "A5", "B0.1": "A1", "B1": "A6, B0.6", "B2": "B1", "B3": "B2", "B4": "B3", "B5": "A5", "B6": "B1–B5",
           "B7": "B6", "A4a": "A4, A7", "C1": "A4", "C2": "C1", "C3": "C2", "C4": "C3", "C5": "A4", "D1": "A3", "D2": "D1", "D3": "D1",
           "D4": "D2, D3", "D5": "D4, B6", "D6": "D5", "D7": "D5, B4", "D8": "D7", "D9": "D7", "D10": "D7–D9, A4a",
           "D11": "D10", "D12": "D5", "D13": "D11, B7", "E1": "B6", "R1": "B6, D11", "R3a": "R3, B6, D11", "R3b": "R3, D11", "R3c": "B4, E5", "R5": "R1–R4", "R6": "R1–R5"}

# ---------------------------------------------------------------- helpers
def header(ws, row, cols, widths, fill=NAVY):
    for c, (name, w) in enumerate(zip(cols, widths), 1):
        cell = ws.cell(row=row, column=c, value=name)
        cell.font, cell.fill, cell.border = HDR, PatternFill("solid", fgColor=fill), BOX
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[row].height = 30

def body(ws, row, values):
    for c, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.border, cell.alignment = BODY, BOX, WRAP

def status_rules(ws, rng):
    for txt, colour in [("Done", "C6EFCE"), ("In progress", "FFEB9C"), ("Failed", "FFC7CE"), ("Blocked", "F8CBAD"), ("N/A", "D9D9D9")]:
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=colour)))

def title(ws, text, sub):
    ws["A1"] = text; ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = sub; ws["A2"].font = Font(italic=True, size=9, color="595959")

wb = Workbook()

# ---------------------------------------------------------------- Run Sheet
ws = wb.active; ws.title = "Run Sheet"
title(ws, "NNWW SCv2 Data Migration – Run Sheet", f"Built from the Data Migration Step-by-Step Guide {G['VER']} ({G['DATE']}). One copy of this sheet per run: right-click the tab › Move or Copy › Create a copy.")
ws["A3"] = "Run"; ws["B3"] = "Mock 1"; ws["D3"] = "Tenant / client"; ws["E3"] = "SCv2 test / S/4 QAS / CRM PRD copy"
ws["G3"] = "Run date"; ws["H3"] = None
for a in ("A3", "D3", "G3"):
    ws[a].font = Font(bold=True, size=9)
for a in ("B3", "E3", "H3"):
    ws[a].fill = PatternFill("solid", fgColor="FFF2CC"); ws[a].border = BOX; ws[a].font = BODY
ws["H3"].number_format = "dd-mmm-yyyy"
dv_run = DataValidation(type="list", formula1='"Mock 1,Mock 2,Mock 3,Go-live"', allow_blank=False); ws.add_data_validation(dv_run); dv_run.add("B3")

COLS = ["Phase", "Step", "Object / what", "How (transaction, report, path, settings)", "Owner", "Check / done when", "Depends on",
        "Planned (h)", "Status", "Start", "End", "Actual (h)", "Records source", "Records target", "Difference", "Errors", "Result / notes", "Evidence (file / link)"]
WID = [16, 6, 22, 60, 16, 34, 10, 8, 11, 15, 15, 8, 10, 10, 10, 8, 30, 22]
HR = 5
header(ws, HR, COLS, WID)
r = HR
for ph, s, what, how, who, chk in ROWS:
    r += 1
    body(ws, r, [ph, s, what, how, who, chk, DEPENDS.get(s, ""), None, "Not started", None, None,
                 f'=IF(AND(ISNUMBER(J{r}),ISNUMBER(K{r})),ROUND((K{r}-J{r})*24,2),"")', None, None,
                 f'=IF(AND(ISNUMBER(M{r}),ISNUMBER(N{r})),M{r}-N{r},"")', None, None, None])
    for col in ("J", "K"):
        ws[f"{col}{r}"].number_format = "dd-mmm hh:mm"
    for col in ("H", "J", "K", "M", "N", "P", "Q", "R"):
        ws[f"{col}{r}"].fill = PatternFill("solid", fgColor="FFF2CC")
    ws[f"I{r}"].fill = PatternFill("solid", fgColor="FFF2CC")
LAST = r
dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True); ws.add_data_validation(dv)
dv.add(f"I{HR+1}:I{LAST}")
status_rules(ws, f"I{HR+1}:I{LAST}")
ws.conditional_formatting.add(f"O{HR+1}:O{LAST}", FormulaRule(formula=[f'AND(ISNUMBER(O{HR+1}),O{HR+1}<>0)'], fill=PatternFill("solid", fgColor="FFC7CE")))
ws.freeze_panes = f"C{HR+1}"
ws.auto_filter.ref = f"A{HR}:{get_column_letter(len(COLS))}{LAST}"
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = f"{HR}:{HR}"

# ---------------------------------------------------------------- Summary
sm = wb.create_sheet("Summary", 0)
title(sm, "Run Summary", "Counts update from the Run Sheet. Yellow cells on the Run Sheet are filled during the run.")
sm["A3"] = "Run"; sm["B3"] = "='Run Sheet'!B3"; sm["A3"].font = Font(bold=True, size=9)
header(sm, 5, ["Phase", "Steps", "Done", "In progress", "Failed / blocked", "Not started", "% done", "Planned (h)", "Actual (h)"], [38, 8, 8, 11, 14, 11, 9, 11, 10])
phases = list(dict.fromkeys(p for p, *_ in ROWS))
rng = lambda c: f"'Run Sheet'!${c}${HR+1}:${c}${LAST}"
row = 5
for ph in phases:
    row += 1
    body(sm, row, [ph,
                   f'=COUNTIF({rng("A")},A{row})',
                   f'=COUNTIFS({rng("A")},A{row},{rng("I")},"Done")+COUNTIFS({rng("A")},A{row},{rng("I")},"N/A")',
                   f'=COUNTIFS({rng("A")},A{row},{rng("I")},"In progress")',
                   f'=COUNTIFS({rng("A")},A{row},{rng("I")},"Failed")+COUNTIFS({rng("A")},A{row},{rng("I")},"Blocked")',
                   f'=COUNTIFS({rng("A")},A{row},{rng("I")},"Not started")',
                   f'=IF(B{row}=0,0,C{row}/B{row})',
                   f'=SUMIF({rng("A")},A{row},{rng("H")})',
                   f'=SUMIF({rng("A")},A{row},{rng("L")})'])
    sm[f"G{row}"].number_format = "0%"
row += 1
body(sm, row, ["Total"] + [f"=SUM({c}6:{c}{row-1})" for c in "BCDEF"] + [f'=IF(B{row}=0,0,C{row}/B{row})', f"=SUM(H6:H{row-1})", f"=SUM(I6:I{row-1})"])
for c in range(1, 10):
    sm.cell(row=row, column=c).font = Font(bold=True, size=9)
    sm.cell(row=row, column=c).fill = PatternFill("solid", fgColor=GREY)
sm[f"G{row}"].number_format = "0%"
row += 2
sm.cell(row=row, column=1, value="Go / no-go").font = Font(bold=True, size=10, color=NAVY)
gates = [("All steps Done or N/A", f'=IF(C{row-2}=B{row-2},"Yes","No")'),
         ("No failed or blocked steps", f'=IF(E{row-2}=0,"Yes","No")'),
         ("No unexplained count differences", f'=IF(COUNTIFS({rng("O")},"<>0",{rng("O")},"<>")=0,"Yes","Check")'),
         ("Business validation signed (R5)", "Enter Yes / No"),
         ("Decision and date", "")]
for g, f in gates:
    row += 1
    body(sm, row, [g, f])
    sm.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
    sm[f"B{row}"].fill = PatternFill("solid", fgColor="FFF2CC")
sm.freeze_panes = "A6"

# ---------------------------------------------------------------- Cutover
co = wb.create_sheet("Cutover Timeline")
title(co, "Cutover Timeline", "Planned order from the guide (Part G). Fill planned and actual times on the cutover weekend.")
header(co, 4, ["When", "Activity", "Owner", "Planned start", "Planned end", "Actual start", "Actual end", "Status", "Notes"], [12, 70, 18, 15, 15, 15, 15, 11, 30])
for i, (when, act, who) in enumerate(G["CUTOVER"], 5):
    body(co, i, [when, act, who, None, None, None, None, "Not started", None])
    for c in "DEFG":
        co[f"{c}{i}"].number_format = "dd-mmm hh:mm"; co[f"{c}{i}"].fill = PatternFill("solid", fgColor="FFF2CC")
dv2 = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"'); co.add_data_validation(dv2)
dv2.add(f"H5:H{4+len(G['CUTOVER'])}"); status_rules(co, f"H5:H{4+len(G['CUTOVER'])}")
co.freeze_panes = "B5"

# ---------------------------------------------------------------- Issue log
il = wb.create_sheet("Issue Log")
title(il, "Issue Log", "One row per error or reject that needs a decision. Known problems and fixes are on the 'Known Fixes' sheet.")
header(il, 4, ["ID", "Run", "Step", "Object / file", "Description", "Records affected", "Severity", "Owner", "Decision / fix", "Status", "Raised", "Closed"], [7, 9, 7, 20, 45, 10, 10, 16, 40, 11, 12, 12])
for i in range(5, 105):
    body(il, i, [f"MI-{i-4:03d}"] + [None] * 11)
    il[f"K{i}"].number_format = il[f"L{i}"].number_format = "dd-mmm-yyyy"
dv3 = DataValidation(type="list", formula1='"High,Medium,Low"'); il.add_data_validation(dv3); dv3.add("G5:G104")
dv4 = DataValidation(type="list", formula1='"Open,In progress,Closed"'); il.add_data_validation(dv4); dv4.add("J5:J104")
dv5 = DataValidation(type="list", formula1='"Mock 1,Mock 2,Mock 3,Go-live"'); il.add_data_validation(dv5); dv5.add("B5:B104")
il.freeze_panes = "A5"; il.auto_filter.ref = "A4:L104"

# ---------------------------------------------------------------- Known fixes
kf = wb.create_sheet("Known Fixes")
title(kf, "Common Problems and Fixes", "From the guide, section 9.")
header(kf, 4, ["Problem", "Fix"], [50, 90])
for i, (p, f) in enumerate(G["ISSUES"], 5):
    body(kf, i, [p, f])

# ---------------------------------------------------------------- Scope
sc = wb.create_sheet("Scope")
title(sc, "What Moves, From Where, and How", "From the guide, section 1.")
header(sc, 4, ["Data", "Source", "How it reaches SCv2", "Part"], [60, 26, 55, 7])
for i, rowv in enumerate(G["WHAT_MOVES"], 5):
    body(sc, i, list(rowv))

wb.save(OUT)
print(OUT, len(ROWS), "steps")
