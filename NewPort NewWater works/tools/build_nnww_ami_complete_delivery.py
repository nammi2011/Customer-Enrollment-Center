# -*- coding: utf-8 -*-
"""NNWW AMI – complete delivery folder and zip: every AMI deliverable (design, BPDs, CDDs, FS, TDD, plans, workshops,
test, training, cutover, PI planning pack) organised by stage, with a README and an inventory workbook.

Run after all AMI generators and build_nnww_ami_planning_pack.py.
Usage: python build_nnww_ami_complete_delivery.py
"""
import os, sys, shutil, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_ami_master as M
from nnww_ami_common import xlsx

SRC = M.OUT
DEST_NAME = "NNWW AMI Complete Delivery"
import tempfile
STAGE = os.path.join(tempfile.gettempdir(), "nnww_ami_delivery_stage")  # staged outside OneDrive (sync locks files there); only the zip goes back
DEST = os.path.join(STAGE, DEST_NAME)
ZIP = os.path.join(M.AMI_DIR, "NNWW_AMI_Complete_Delivery")

LAYOUT = [  # folder, description, [files or folders in AMI Delivery]
    ("01 Solution Design", "Solution design, SAP standard service catalogue, process impact vs ECC, development specifications, security, data migration",
     ["NNWW_AMI_Solution_Design_v1.0.docx", "NNWW_AMI_SAP_Standard_Service_Catalogue_v1.0.docx", "NNWW_AMI_SAP_Standard_Service_Catalogue_v1.0.xlsx",
      "NNWW_AMI_Process_Impact_Assessment_v1.0.docx", "NNWW_AMI_Development_Specifications_v1.0.docx", "NNWW_AMI_Security_Roles_Design_v1.0.docx",
      "NNWW_AMI_Data_Migration_Design_v1.0.docx", "figures_ami"]),
    ("02 Business Process Design", "BPD catalogue and the 5 AMI BPD drafts (Nammiai BPD template)", ["NNWW_AMI_BPD_Catalogue_v1.0.docx", "BPD Drafts"]),
    ("03 Configuration Design", "Configuration guide and the 7 CDD drafts (Nammiai CDD template)", ["NNWW_AMI_Configuration_Guide_v1.0.docx", "CDD Drafts"]),
    ("04 Functional Specifications", "22 functional specifications and the FS test-case workbook", ["Functional Specifications", "NNWW_AMI_FS_Test_Cases_v1.0.xlsx"]),
    ("05 Technical Designs", "22 technical designs, technical design index and development design register",
     ["Technical Designs", "NNWW_AMI_Technical_Design_Index_v1.0.docx", "NNWW_AMI_Development_Design_Register_v1.0.xlsx"]),
    ("06 Backlog and Build Plan", "SAFe backlog, sprint plan and backlog, development build plan and tracker",
     ["NNWW_AMI_SAFe_Backlog_v1.0.xlsx", "NNWW_AMI_Sprint_Plan_v1.0.docx", "NNWW_AMI_Sprint_Backlog_v1.0.xlsx", "NNWW_AMI_Development_Build_Plan_v1.0.docx", "NNWW_AMI_Development_Build_Tracker_v1.0.xlsx"]),
    ("07 Workshops", "Workshop pack, workshop plan by sprint, questionnaires and one deck per workshop",
     ["NNWW_AMI_BPD_Workshop_Pack_v1.0.docx", "NNWW_AMI_Workshop_Plan_by_Sprint_v1.0.docx", "NNWW_AMI_Workshop_Plan_v1.0.xlsx", "NNWW_AMI_Business_Questionnaire_Pack_v1.0.docx",
      "NNWW_AMI_BPD_PreWorkshop_Questionnaires_v1.0.xlsx", "Workshop Materials"]),
    ("08 Test", "Test strategy, test cases and UAT scripts per BPD with the execution workbook", ["NNWW_AMI_Test_Strategy_v1.0.docx", "NNWW_AMI_Test_Cases_v1.0.xlsx", "UAT Test Scripts"]),
    ("09 Training", "End-user training plan and tracker", ["NNWW_AMI_End_User_Training_Plan_v1.0.docx", "NNWW_AMI_Training_Tracker_v1.0.xlsx"]),
    ("10 Cutover", "Cutover plan, runbook (dates from the go-live date), AMI and combined (SCv2 + AMI) rehearsal checklists and workbooks", ["NNWW_AMI_Cutover_Plan_v1.0.docx", "NNWW_AMI_Cutover_Runbook_v1.0.xlsx", "NNWW_AMI_Cutover_Rehearsal_Checklist_v1.0.docx", "NNWW_AMI_Cutover_Rehearsal_Workbook_v1.0.xlsx",
      os.path.join(os.path.dirname(M.AMI_DIR), "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Checklist_v1.0.docx"),
      os.path.join(os.path.dirname(M.AMI_DIR), "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Workbook_v1.0.xlsx")]),
]
PI_PACK_FOLDERS = ["00 AMI Workshop Kickoff", "01 AMI PI 1 - Build wave 1", "02 AMI PI 2 - Build wave 2", "03 AMI PI 3 - Test and harden", "04 AMI Deploy - Parallel run and cutover"]
LINKS = [("Workshop kickoff", "https://claude.ai/artifact/2u52RxfAuRodp5A4jbCv2c"), ("PI 1 planning", "https://claude.ai/artifact/R7LJiCz41SsgmWNTgZtwFg"),
         ("PI 2 planning", "https://claude.ai/artifact/L3CdQtknkw7sX9R3aNotKE"), ("PI 3 planning", "https://claude.ai/artifact/79kVc65RwZqUCH48RXvUG2"),
         ("Deploy increment planning", "https://claude.ai/artifact/CcAW5m7X7ocLdMVkLH8X79"),
         ("SAP Signavio implementation guide", "https://claude.ai/artifact/E7tZLoBhLbAwpVNyzpRjRv"), ("SAP Signavio overview deck", "https://claude.ai/artifact/M3R2P9Bb9gzV7n6fvxANtC")]
SIG = os.path.join(os.path.dirname(M.AMI_DIR), "Signavio")  # SAP Signavio package (both tracks)


def copy(src, dst):
    if os.path.isdir(src):
        shutil.copytree(src, dst)
    else:
        shutil.copy2(src, dst)


def _clear(path, tries=8):
    import time
    for k in range(tries):
        if not os.path.isdir(path):
            return
        shutil.rmtree(path, ignore_errors=True)
        if not os.path.isdir(path):
            return
        time.sleep(2)
    raise SystemExit(f"Staging folder still locked: {path}")


_clear(DEST)
os.makedirs(DEST)
missing = []
for folder, _, items in LAYOUT:
    d = os.path.join(DEST, folder)
    os.makedirs(d)
    for it in items:
        s = os.path.join(SRC, it)
        if os.path.exists(s):
            copy(s, os.path.join(d, os.path.basename(it) if it != "figures_ami" else "figures"))
        else:
            missing.append(it)
pi = os.path.join(DEST, "11 PI Planning")
os.makedirs(pi)
for f in PI_PACK_FOLDERS:
    copy(os.path.join(SRC, "AMI Planning Pack", f), os.path.join(pi, f))
if os.path.isdir(SIG):
    import nnww_signavio_bpmn as SB
    SB.copy_package(SIG, os.path.join(DEST, "12 SAP Signavio"))
else:
    missing.append("Signavio package")

# inventory
rows = []
for dp, _, fs in os.walk(DEST):
    for f in sorted(fs):
        rel = os.path.relpath(os.path.join(dp, f), DEST)
        rows.append((rel.split(os.sep)[0], os.path.dirname(rel), f, os.path.splitext(f)[1].lstrip(".").upper(), round(os.path.getsize(os.path.join(dp, f)) / 1024)))
rows.sort()
xlsx(os.path.join(DEST, "NNWW_AMI_Delivery_Inventory.xlsx"), [("Inventory", ["Section", "Folder", "File", "Type", "Size (KB)"], rows)])

count = {f: sum(1 for r in rows if r[0] == f) for f, _, _ in LAYOUT}
count["11 PI Planning"] = sum(1 for r in rows if r[0] == "11 PI Planning")
count["12 SAP Signavio"] = sum(1 for r in rows if r[0] == "12 SAP Signavio")
readme = ["# NNWW – Mueller Sentryx AMI with SAP S/4HANA Utilities – Complete Delivery", "",
          f"Generated {datetime.date.today():%d %B %Y}. Two-tier reduced scope (Sentryx operational tier, S/4HANA Utilities AMI commercial tier, SAP Integration Suite only); "
          "parallel track with SAP Service Cloud V2 on the same 26-sprint calendar and one combined cutover. Version 1.1 – aligned with the SAP standard AMI reference library.", "",
          "| Section | Content | Files |", "|---|---|---|"]
readme += [f"| {f} | {d} | {count[f]} |" for f, d, _ in LAYOUT]
readme += [f"| 11 PI Planning | Workshop kickoff and PI 1, PI 2, PI 3 and Deploy planning decks (PowerPoint, PDF, offline HTML, slide sources) | {count['11 PI Planning']} |",
           f"| 12 SAP Signavio | SAP Signavio package for both tracks: 89 BPMN 2.0 process models (30 AMI, 59 SCv2) with previews, process architecture workbook, implementation guide and overview deck (model folders shortened to 01 SCv2 / 02 AMI and the BPD ID) | {count['12 SAP Signavio']} |", "",
           "`NNWW_AMI_Delivery_Inventory.xlsx` lists every file.", "", "## Online decks (private until shared from their Share menu)", ""]
readme += [f"- {n}: {u}" for n, u in LINKS]
readme += ["", "## Scope at a glance", "", f"- {len(M.CONS)} AMI BPDs, {len(M.PROC)} processes, {len(M.DEVS)} developments, {len(M.CONFIG)} CDDs",
           f"- {len(M.E2E)} end-to-end test scenarios; UAT scripts per BPD", "- Values marked [confirm] or [x] are proposals for NNWW to confirm", "",
           "## Regenerate", "", "From `tools/`: build_nnww_ami_design_docs.py, build_nnww_ami_fs_tdd.py, build_nnww_ami_plans.py, build_nnww_ami_test_cutover.py, "
           "build_nnww_ami_decks.py (also rebuilds the planning pack), then build_nnww_ami_complete_delivery.py."]
open(os.path.join(DEST, "README.md"), "w", encoding="utf-8").write("\n".join(readme) + "\n")

if os.path.exists(ZIP + ".zip"):
    os.remove(ZIP + ".zip")
shutil.make_archive(ZIP, "zip", STAGE, DEST_NAME)
print(ZIP + ".zip", len(rows), "files;", "missing:", missing or "none")
print(ZIP + ".zip", round(os.path.getsize(ZIP + ".zip") / 1048576, 1), "MB")
