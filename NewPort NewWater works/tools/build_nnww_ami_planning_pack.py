# -*- coding: utf-8 -*-
"""NNWW AMI – planning pack: workshop kickoff and the four AMI PI planning decks (PowerPoint, offline HTML, PDF,
slide sources, online links) plus supporting plans, figures, workshop materials and UAT scripts, collected in
'Solution Design/AMi Solution/AMI Delivery/AMI Planning Pack'.

Run after build_nnww_ami_plans.py, build_nnww_ami_test_cutover.py and build_nnww_ami_decks.py.
Usage: python build_nnww_ami_planning_pack.py
"""
import os, sys, json, shutil, subprocess, tempfile, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_ami_master as M

OUT = M.OUT
PACK = os.path.join(OUT, "AMI Planning Pack")
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"
ARCH = os.path.join(M.FIGS, "fig_ami_two_tier_architecture.png")
CHROME = next((p for p in (r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                           r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe") if os.path.exists(p)), None)
DECKS = [  # key, folder, title, sprints, pptx built by build_nnww_ami_decks.py, online link
    ("kickoff", "00 AMI Workshop Kickoff", "Workshop Kickoff – All Sprints", "S1–S25", "NNWW_AMI_Workshop_Kickoff_All_Sprints.pptx", "https://claude.ai/artifact/2u52RxfAuRodp5A4jbCv2c"),
    ("pi1", "01 AMI PI 1 - Build wave 1", "PI 1 Planning", "S6–S10 (W12–W21)", "NNWW_AMI_PI1_Planning.pptx", "https://claude.ai/artifact/R7LJiCz41SsgmWNTgZtwFg"),
    ("pi2", "02 AMI PI 2 - Build wave 2", "PI 2 Planning", "S11–S15 (W22–W31)", "NNWW_AMI_PI2_Planning.pptx", "https://claude.ai/artifact/L3CdQtknkw7sX9R3aNotKE"),
    ("pi3", "03 AMI PI 3 - Test and harden", "PI 3 Planning", "S16–S21 (W32–W43)", "NNWW_AMI_PI3_Planning.pptx", "https://claude.ai/artifact/79kVc65RwZqUCH48RXvUG2"),
    ("deploy", "04 AMI Deploy - Parallel run and cutover", "Deploy Increment Planning", "S22–S26 (W44–W53)", "NNWW_AMI_Deploy_Increment_Planning.pptx", "https://claude.ai/artifact/CcAW5m7X7ocLdMVkLH8X79"),
]
SUPPORT = [
    ("NNWW_AMI_SAP_Standard_Service_Catalogue_v1.0.xlsx", "SAP standard AMI services, BAdIs, FEH, standard behaviour and AMI job schedule"),
    ("NNWW_AMI_Process_Impact_Assessment_v1.0.docx", "Process impact assessment: ECC device management today vs S/4HANA with SAP AMI – device master data, MRO, disconnection / reconnection, billing, exceptions"),
    ("NNWW_AMI_Sprint_Plan_v1.0.docx", "Sprint plan: calendar S0–S26, AMI sprint goals, logical process flow, epics, features and sprint backlogs"),
    ("NNWW_AMI_Sprint_Backlog_v1.0.xlsx", "Sprint backlog: every story, enabler and runway item with team, sprints, points and status"),
    ("NNWW_AMI_SAFe_Backlog_v1.0.xlsx", "SAFe backlog: 5 epics with hypotheses, features, stories and acceptance criteria"),
    ("NNWW_AMI_Development_Build_Plan_v1.0.docx", "Build plan: 22 developments by iteration, effort, team load, blocking dependencies, runway"),
    ("NNWW_AMI_Development_Build_Tracker_v1.0.xlsx", "Build tracker: schedule, stages, blockers and status per development"),
    ("NNWW_AMI_Workshop_Plan_by_Sprint_v1.0.docx", "Workshop plan: all 55 AMI workshops per sprint with time, participants, objectives and questions"),
    ("NNWW_AMI_Workshop_Plan_v1.0.xlsx", "Workshop schedule workbook"),
    ("NNWW_AMI_Business_Questionnaire_Pack_v1.0.docx", "Discovery questions clubbed per department with the workshop they feed – ready to send"),
    ("NNWW_AMI_BPD_PreWorkshop_Questionnaires_v1.0.xlsx", "Pre-workshop questionnaire workbook per BPD and workshop for answers"),
    ("NNWW_AMI_End_User_Training_Plan_v1.0.docx", "End-user training plan: audiences, modules, sessions, readiness"),
    ("NNWW_AMI_Training_Tracker_v1.0.xlsx", "Training tracker: sessions, trainers, attendance, proficiency"),
    ("NNWW_AMI_Test_Strategy_v1.0.docx", "Test strategy: levels, 14 E2E scenarios, environments, defects"),
    ("NNWW_AMI_Test_Cases_v1.0.xlsx", "Test cases: functional, negative and E2E"),
    ("NNWW_AMI_Cutover_Plan_v1.0.docx", "Cutover plan: AMI tasks in the combined weekend, checkpoints, rollback, hypercare"),
    ("NNWW_AMI_Cutover_Rehearsal_Checklist_v1.0.docx", "Cutover rehearsal checklist: mock 1, mock 2 and dress rehearsal checks, checkpoints, rollback drill, sign-off"),
    ("NNWW_AMI_Cutover_Rehearsal_Workbook_v1.0.xlsx", "Rehearsal execution workbook: checklist per mock with timing, variance, status, defects, lessons learned"),
    (os.path.join(os.path.dirname(M.AMI_DIR), "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Checklist_v1.0.docx"), "Combined SCv2 + AMI rehearsal checklist in weekend order with joint checks and rollback matrix"),
    (os.path.join(os.path.dirname(M.AMI_DIR), "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Workbook_v1.0.xlsx"), "Combined rehearsal execution workbook with weekend timeline"),
    ("NNWW_AMI_Cutover_Runbook_v1.0.xlsx", "Cutover runbook: tasks with dates from the go-live date"),
]
FIG_FILES = ["fig_ami_two_tier_architecture.png", "fig_ami_interface_map.png", "fig_ami_build_gantt.png", "fig_ami_cutover_timeline.png"]
CSS = """body{margin:0;background:#5B635E;font-family:'Public Sans',Arial,sans-serif}
.bar{position:sticky;top:0;background:#0F3D2A;color:#F3F7F2;padding:10px 20px;font:16px Arial,sans-serif;z-index:9}
section{width:1920px;height:1080px;position:relative;box-sizing:border-box;overflow:hidden;margin:24px auto;box-shadow:0 4px 24px rgba(0,0,0,.35)}
section h1,section h2,section h3,section p{margin:0}
section table{border-collapse:collapse;width:100%}
section td,section th{padding:.35em .6em;border:1px solid #D5DED6;text-align:left;vertical-align:top}
aside{display:none}
@page{size:1920px 1080px;margin:0}
@media print{body{background:none}.bar{display:none}section{margin:0;box-shadow:none;page-break-after:always;break-after:page}}"""


def standalone(ddir, blobs, title, link):
    deck = json.load(open(os.path.join(ddir, "project", "deck.json"), encoding="utf-8"))
    parts = []
    for sid in deck["order"]:
        h = open(os.path.join(ddir, "project", "slides", f"{sid}.html"), encoding="utf-8").read()
        h = h.replace(blobs[0], "assets/logo_banner.png").replace(blobs[1], "assets/fig_ami_two_tier_architecture.png")
        parts.append(h)
    html = (f'<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>NNWW AMI {title}</title>'
            f'<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&display=swap">'
            f'<style>{CSS}</style></head><body><div class="bar">Newport News Waterworks · Sentryx AMI with SAP S/4HANA Utilities · {title} · '
            f'{len(parts)} slides · online version: {link}</div>\n' + "\n".join(parts) + "\n</body></html>")
    return html, len(parts)


tmp = tempfile.mkdtemp(prefix="nnww_ami_pack_")
env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
subprocess.run([sys.executable, os.path.join(HERE, "build_nnww_ami_pi_artifacts.py"), tmp], check=True, capture_output=True, env=env)
subprocess.run([sys.executable, os.path.join(HERE, "build_nnww_ami_kickoff_artifact.py"), tmp], check=True, capture_output=True, env=env)
sys.argv = [sys.argv[0], tmp]
import build_nnww_ami_pi_artifacts as A  # noqa: E402
BLOBS = dict(A.BLOBS)
BLOBS["kickoff"] = ("/_blob/d03335dd0441125dd1578018c0c2f056", "/_blob/0fb35858bd77255916da113fcdf34bf7")

if os.path.isdir(PACK):
    shutil.rmtree(PACK)
os.makedirs(PACK)
readme = ["# NNWW – Sentryx AMI with SAP S/4HANA Utilities – AMI Planning Pack", "",
          f"Generated {datetime.date.today():%d %B %Y}. Everything needed to run the AMI workshop kickoff and the four AMI PI planning events "
          "(parallel track with SAP Service Cloud V2, same sprint calendar, one combined cutover).", "",
          "## Decks", "", "| Folder | Deck | Sprints | Slides | Online deck (editable; PowerPoint / PDF export) |", "|---|---|---|---|---|"]
for key, folder, title, spr, pptx, link in DECKS:
    out = os.path.join(PACK, folder)
    ddir = os.path.join(tmp, key)
    shutil.copytree(os.path.join(ddir, "project"), os.path.join(out, "slide source"))
    os.makedirs(os.path.join(out, "assets"))
    shutil.copy(LOGO, os.path.join(out, "assets", "logo_banner.png"))
    shutil.copy(ARCH, os.path.join(out, "assets", "fig_ami_two_tier_architecture.png"))
    base = f"NNWW_AMI_{title.replace(' – ', '_').replace(' ', '_')}"
    html, n = standalone(ddir, BLOBS[key], title, link)
    hp = os.path.join(out, base + ".html")
    open(hp, "w", encoding="utf-8").write(html)
    pdf = os.path.join(out, base + ".pdf")
    if CHROME:
        subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-pdf-header-footer", "--virtual-time-budget=8000",
                        f"--print-to-pdf={pdf}", "file:///" + hp.replace("\\", "/")], capture_output=True, timeout=240)
    if os.path.exists(os.path.join(OUT, pptx)):
        shutil.copy(os.path.join(OUT, pptx), os.path.join(out, pptx))
    open(os.path.join(out, "Online deck.url"), "w", encoding="utf-8").write(f"[InternetShortcut]\nURL={link}\n")
    readme.append(f"| {folder} | {title} | {spr} | {n} | {link} |")
    print(folder, n, "slides", "PDF ok" if os.path.exists(pdf) else "PDF missing")

sup = os.path.join(PACK, "05 Supporting plans")
os.makedirs(os.path.join(sup, "figures"))
for f, _ in SUPPORT:
    shutil.copy(os.path.join(OUT, f), os.path.join(sup, os.path.basename(f)))
for f in FIG_FILES:
    shutil.copy(os.path.join(M.FIGS, f), os.path.join(sup, "figures", f))
shutil.copytree(os.path.join(OUT, "Workshop Materials"), os.path.join(PACK, "06 Workshop materials"))
shutil.copytree(os.path.join(OUT, "UAT Test Scripts"), os.path.join(PACK, "07 UAT test scripts"))
nws = sum(1 for _, _, fs in os.walk(os.path.join(PACK, "06 Workshop materials")) for f in fs if f.endswith(".pptx"))
readme += ["", "Each deck folder holds the editable PowerPoint, the deck as an offline HTML page (open in a browser; Ctrl+P prints), a PDF (1920 × 1080 pages), "
           "`assets/` (images), `slide source/` (the slide files as published online) and a shortcut to the online deck.", "",
           "## Supporting plans (05 Supporting plans)", "", "| File | Content |", "|---|---|"] + [f"| {os.path.basename(f)} | {d} |" for f, d in SUPPORT] + [
           "", "`figures/`: two-tier architecture, interface map, build Gantt and cutover timeline.", "",
           "## Workshop materials (06 Workshop materials)", "",
           f"One editable PowerPoint per AMI workshop ({nws}), in a folder per sprint, with `NNWW_AMI_Workshop_Materials_Index_v1.0.xlsx`. "
           "Fit-to-standard decks show the SAP standard swimlane flow and SAP reference per process, then fit, questions and decisions.", "",
           "## UAT test scripts (07 UAT test scripts)", "",
           "One UAT script document per AMI BPD (AMI-BPD-01 … 05) and `NNWW_AMI_UAT_Execution_Workbook_v1.0.xlsx`.", "",
           "## Before each event", "", "- Fill in the event date and Release Train Engineer / AMI solution lead on the covers.",
           "- Business Owners assign business value (BV 1–10) to each objective; ROAM each risk on day 2; record the confidence vote.",
           "- Enter the go-live Monday in the cutover runbook (same date as the SCv2 runbook).",
           "- The online decks are private until shared from their Share menu.", "",
           "Regenerate: `python tools/build_nnww_ami_planning_pack.py` (after the plan, test / cutover and deck generators)."]
open(os.path.join(PACK, "README.md"), "w", encoding="utf-8").write("\n".join(readme) + "\n")
shutil.rmtree(tmp, ignore_errors=True)
print(PACK)
