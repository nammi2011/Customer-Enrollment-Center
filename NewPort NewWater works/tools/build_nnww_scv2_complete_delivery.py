# -*- coding: utf-8 -*-
"""NNWW SCv2 – complete delivery folder and zip: the current version of every Service Cloud V2 deliverable
(design, BPDs, CDDs, FS, TDD, plans, workshops, test, training, cutover, PI planning) organised by stage, with a README
and an inventory workbook. Older document versions (v1.0 where a v1.1 exists, earlier catalogue drafts) are left out.

Usage: python build_nnww_scv2_complete_delivery.py
"""
import os, sys, re, shutil, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SD = os.path.join(ROOT, "Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design")
SRC = os.path.join(SD, "Service Cloud")
DEST_NAME = "NNWW SCv2 Complete Delivery"
import tempfile
STAGE = os.path.join(tempfile.gettempdir(), "nnww_delivery_stage")  # staged outside OneDrive (sync locks files there); only the zip goes back
DEST = os.path.join(STAGE, DEST_NAME)
ZIP = os.path.join(SD, "NNWW_SCv2_Complete_Delivery")


def latest(stem):
    """Newest version of NNWW_SCv2_<stem>_vX.Y.docx/xlsx in SRC."""
    c = [f for f in os.listdir(SRC) if re.fullmatch(rf"NNWW_SCv2_{re.escape(stem)}_v(\d+)\.(\d+)\.(docx|xlsx)", f)]
    if not c:
        raise FileNotFoundError(stem)
    return max(c, key=lambda f: tuple(int(x) for x in re.search(r"_v(\d+)\.(\d+)\.", f).groups()))


LAYOUT = [  # folder, description, [stems (latest version) or literal file / folder names]
    ("01 Solution Design", "Solution design, application architecture, functional scope, case management and extensibility, AI configuration, CRM developments assessment, development specifications, security, data migration",
     ["Solution_Design_Processes_Developments_Integration", "Functional_Scope_by_Model", "Case_Management_and_Extensibility_Design", "AI_Configuration_Design",
      "=NNWW_CRM_Developments_SCv2_Criticality_Assessment_v1.0.docx", "Development_Specifications", "Security_Roles_Design", "Data_Migration_Design", "=Utility_Client_SCv2_Application_Architecture_v1.0.docx", "=Utility_Client_SCv2_Solution_Document_v1.1.docx", "=figures_scv2",
      "=Utility_Client_SCv2_CRM_Process_Fit_No_Development_v1.1.docx", "=Utility_Client_SCv2_CRM_Process_Fit_No_Development_v1.1.xlsx",
      "=Utility_Client_SCv2_SOP_and_CRM_Inventory_Fit_Gap_v1.1.docx", "=Utility_Client_SCv2_SOP_and_CRM_Inventory_Fit_Gap_v1.1.xlsx",
      "=Utility_Client_SCv2_Standard_Feature_Replacement_Guide_v1.0.docx", "=Utility_Client_SCv2_Standard_Feature_Replacement_Guide_v1.0.xlsx"]),
    ("02 Business Process Design", "BPD catalogue, the 8 BPD drafts (Nammiai BPD template) and the SOP-to-BPD alignment", ["BPD_Catalogue", "=BPD Drafts", "=NNWW_SOP_to_SCv2_BPD_Alignment_v1.0.docx", "=NNWW_SOP_to_SCv2_BPD_Alignment_v1.0.xlsx"]),
    ("03 Configuration Design", "Configuration guide and the 9 CDD drafts (Nammiai CDD template)", ["=Utility_Client_SCv2_Configuration_Guide_v1.3.docx", "=CDD Drafts"]),
    ("04 Functional Specifications", "22 functional specifications and the FS test-script workbooks", ["=Functional Specifications"]),
    ("05 Technical Designs", "Technical designs (20 developments + conversion design), technical design index and development design register",
     ["=Technical Designs", "=Gap Designs FDD-TDD", "Conversion_Technical_Design", "Technical_Design_Index", "Development_Design_Register"]),
    ("06 Project, Backlog and Build Plan", "Project plan, SAFe backlog, sprint plan and backlog, development build plan and tracker",
     ["Project_Plan", "SAFe_Backlog", "Sprint_Plan", "Sprint_Backlog", "Development_Build_Plan", "Development_Build_Tracker"]),
    ("07 Workshops", "Fit-to-standard kickoff, workshop pack, workshop plan by sprint, questionnaires and one deck per workshop",
     ["=NNWW CRM to SCv2 Fit-to-Standard Kickoff.pdf", "BPD_Workshop_Pack", "Workshop_Plan_by_Sprint", "Workshop_Plan", "Business_Questionnaire_Pack", "BPD_PreWorkshop_Questionnaires", "=Workshop Materials"]),
    ("08 Test", "Test strategy, test cases and UAT scripts per BPD with the execution workbook", ["Test_Strategy", "Test_Cases", "=UAT Test Scripts"]),
    ("09 Training", "End-user training plan and tracker", ["End_User_Training_Plan", "Training_Tracker"]),
    ("10 Cutover", "Cutover plan, runbook (dates from the go-live date), SCv2 and combined (SCv2 + AMI) rehearsal checklists and workbooks",
     ["Cutover_Plan", "Cutover_Runbook", "Cutover_Rehearsal_Checklist", "Cutover_Rehearsal_Workbook",
      "=" + os.path.join(SD, "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Checklist_v1.0.docx"), "=" + os.path.join(SD, "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Workbook_v1.0.xlsx")]),
]
PI_FOLDERS = ["00 Workshop Programme Kickoff", "01 PI 1 - Build wave 1", "02 PI 2 - Build wave 2", "03 PI 3 - Test and harden", "04 Deploy - Parallel run and cutover"]
LINKS = [("Workshop programme kickoff", "https://claude.ai/artifact/PemkrrC4kwGizBSBvKnJGg"), ("PI 1 planning", "https://claude.ai/artifact/PPPum4MZeUnoj2k2mCr8mi"),
         ("PI 2 planning", "https://claude.ai/artifact/N5jadcoc6zbFVnkLd1jMXH"), ("PI 3 planning", "https://claude.ai/artifact/Xq2vKGGDZrdRawnsmZ3BKb"),
         ("Deploy increment planning", "https://claude.ai/artifact/NgP8tStg8ZwKASuGDb7ov3"),
         ("SAP Signavio implementation guide", "https://claude.ai/artifact/E7tZLoBhLbAwpVNyzpRjRv"), ("SAP Signavio overview deck", "https://claude.ai/artifact/M3R2P9Bb9gzV7n6fvxANtC")]
SIG = os.path.join(SD, "Signavio")  # SAP Signavio package (both tracks), built by build_nnww_signavio_package.py
IGNORE = shutil.ignore_patterns("~$*", "*.tmp", "Screenshots", "Solution Guide for SAP*")  # screenshots are embedded in the CDDs; SAP guides are not ours to ship

def _clear(path, tries=8):
    """Remove the previous staging copy; OneDrive can hold files for a moment while it syncs, so retry."""
    import time
    for k in range(tries):
        if not os.path.isdir(path):
            return
        shutil.rmtree(path, ignore_errors=True)
        if not os.path.isdir(path):
            return
        time.sleep(2)
    raise SystemExit(f"Staging folder still locked (OneDrive sync?): {path} – pause OneDrive sync and run again")


_clear(DEST)
os.makedirs(DEST)
missing = []
for folder, _, items in LAYOUT:
    d = os.path.join(DEST, folder)
    os.makedirs(d)
    for it in items:
        name = it[1:] if it.startswith("=") else latest(it)
        s = os.path.join(SRC, name)
        if not os.path.exists(s):
            missing.append(name); continue
        tgt = os.path.join(d, "figures" if name == "figures_scv2" else os.path.basename(name))
        shutil.copytree(s, tgt, ignore=IGNORE) if os.path.isdir(s) else shutil.copy2(s, tgt)
pi = os.path.join(DEST, "11 PI Planning")
os.makedirs(pi)
for f in PI_FOLDERS:
    shutil.copytree(os.path.join(SRC, "PI Planning", f), os.path.join(pi, f), ignore=IGNORE)
if os.path.isdir(SIG):
    sys.path.insert(0, HERE)
    import nnww_signavio_bpmn as SB
    SB.copy_package(SIG, os.path.join(DEST, "12 SAP Signavio"))
else:
    missing.append("Signavio package")

rows = []
for dp, _, fs in os.walk(DEST):
    for f in sorted(fs):
        rel = os.path.relpath(os.path.join(dp, f), DEST)
        rows.append((rel.split(os.sep)[0], os.path.dirname(rel), f, os.path.splitext(f)[1].lstrip(".").upper(), round(os.path.getsize(os.path.join(dp, f)) / 1024)))
rows.sort()
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Inventory"
ws.append(["Section", "Folder", "File", "Type", "Size (KB)"])
for c in ws[1]:
    c.font = Font(bold=True, color="FFFFFF", name="Segoe UI", size=9); c.fill = PatternFill("solid", fgColor="0F5132")
for r in rows:
    ws.append(list(r))
for col, w in zip("ABCDE", [30, 50, 70, 8, 10]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
wb.save(os.path.join(DEST, "NNWW_SCv2_Delivery_Inventory.xlsx"))

count = {f: sum(1 for r in rows if r[0] == f) for f, _, _ in LAYOUT}
count["11 PI Planning"] = sum(1 for r in rows if r[0] == "11 PI Planning")
count["12 SAP Signavio"] = sum(1 for r in rows if r[0] == "12 SAP Signavio")
readme = ["# NNWW – CRM 7.0 replacement with SAP Service Cloud V2 and S/4HANA Utilities – Complete Delivery", "",
          f"Generated {datetime.date.today():%d %B %Y}. Current version of every Service Cloud V2 deliverable (fit-to-standard, SAP standard first). "
          "The AMI track has its own complete delivery (NNWW AMI Complete Delivery); both share the sprint calendar and one combined cutover.", "",
          "| Section | Content | Files |", "|---|---|---|"]
readme += [f"| {f} | {d} | {count[f]} |" for f, d, _ in LAYOUT]
readme += [f"| 11 PI Planning | Workshop programme kickoff and PI 1, PI 2, PI 3 and Deploy planning decks (PDF, offline HTML, slide sources) | {count['11 PI Planning']} |",
           f"| 12 SAP Signavio | SAP Signavio package for both tracks: 89 BPMN 2.0 process models (59 SCv2, 30 AMI) with previews, process architecture workbook, implementation guide and overview deck (model folders shortened to 01 SCv2 / 02 AMI and the BPD ID) | {count['12 SAP Signavio']} |", "",
           "`NNWW_SCv2_Delivery_Inventory.xlsx` lists every file. Earlier document versions stay in `Solution Design/Service Cloud` and are not repeated here.", "",
           "## Online decks (private until shared from their Share menu)", ""]
readme += [f"- {n}: {u}" for n, u in LINKS]
readme += ["", "Values marked [x] or [confirm] are proposals for NNWW to confirm.", "",
           "## Regenerate", "", "Run the build_nnww_scv2_* generators in `tools/`, then `python tools/build_nnww_scv2_pi_planning_pack.py` and `python tools/build_nnww_scv2_complete_delivery.py`."]
open(os.path.join(DEST, "README.md"), "w", encoding="utf-8").write("\n".join(readme) + "\n")

if os.path.exists(ZIP + ".zip"):
    os.remove(ZIP + ".zip")
import nnww_media_shrink as MS  # palette PNG / JPEG q82 in the delivery copies only (sources untouched)
for sub in (os.path.join("07 Workshops", "Workshop Materials"), os.path.join("01 Solution Design", "figures")):
    if os.path.isdir(os.path.join(DEST, sub)):
        n, saved = MS.shrink_tree(os.path.join(DEST, sub))
        print(f"shrunk {sub}: {n} files, {saved / 1e6:.1f} MB saved")
shutil.make_archive(ZIP, "zip", STAGE, DEST_NAME)
print(DEST, len(rows), "files; missing:", missing or "none")
for f, _, _ in LAYOUT:
    print(f, count[f])
print("11 PI Planning", count["11 PI Planning"])
print("12 SAP Signavio", count["12 SAP Signavio"])
print(ZIP + ".zip", round(os.path.getsize(ZIP + ".zip") / 1048576, 1), "MB")
