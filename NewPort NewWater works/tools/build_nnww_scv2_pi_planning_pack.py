# -*- coding: utf-8 -*-
"""NNWW - PI planning pack: all four PI planning decks (offline HTML + PDF + slide sources) and the supporting
sprint / build / project plans, collected in 'Solution Design/Service Cloud/PI Planning'.

Usage: python build_nnww_scv2_pi_planning_pack.py
"""
import os, sys, json, shutil, subprocess, tempfile, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SC = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud")
PACK = os.path.join(SC, "PI Planning")
FIGS = os.path.join(SC, "figures_scv2")
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"
CHROME = next((p for p in (r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                           r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe") if os.path.exists(p)), None)

DECKS = [  # (pi arg – 0 = workshop kickoff deck, folder, title, artifact link)
    (0, "00 Workshop Programme Kickoff", "Workshop Programme Kickoff", "https://claude.ai/artifact/PemkrrC4kwGizBSBvKnJGg"),
    (1, "01 PI 1 - Build wave 1", "PI 1 Planning", "https://claude.ai/artifact/PPPum4MZeUnoj2k2mCr8mi"),
    (2, "02 PI 2 - Build wave 2", "PI 2 Planning", "https://claude.ai/artifact/N5jadcoc6zbFVnkLd1jMXH"),
    (3, "03 PI 3 - Test and harden", "PI 3 Planning", "https://claude.ai/artifact/Xq2vKGGDZrdRawnsmZ3BKb"),
    (4, "04 Deploy - Parallel run and cutover", "Deploy Increment Planning", "https://claude.ai/artifact/NgP8tStg8ZwKASuGDb7ov3"),
]
BLOBS = {  # published asset url -> local file name
    "/_blob/df7d0c836d4174c3700fa4f334eaf669": "logo_banner.png", "/_blob/877d9d4a8e36d66a944476cc0264cbe6": "logo_banner.png",
    "/_blob/e9b0071bb1a6a250ff05272e36b95695": "logo_banner.png", "/_blob/e69d316856e9890019160a5843609111": "logo_banner.png",
    "/_blob/44adc41e11fe177d1ed9506d28f4de0a": "fig_sprint_e2e_flow.png", "/_blob/48b20c053a68f6a30515a4ab04f076a1": "fig_sprint_e2e_flow.png",
    "/_blob/9d6743261840efeee9caf5800e335fcc": "fig_sprint_e2e_flow.png", "/_blob/8403c534920c091bee59d4780bdbba77": "logo_banner.png",
}
SUPPORT = [
    ("NNWW_SCv2_Sprint_Plan_v1.0.docx", "Sprint plan: 2-week sprints, logical business flow, epics, features and stories"),
    ("NNWW_SCv2_Sprint_Backlog_v1.0.xlsx", "Sprint backlog: every story / enabler slice with sprint, points, team and status"),
    ("NNWW_SCv2_Development_Build_Plan_v1.0.docx", "Development build plan: iterations, effort, capacity, critical path"),
    ("NNWW_SCv2_Development_Build_Tracker_v1.0.xlsx", "Build tracker: schedule, stages, blocking open points, capacity"),
    ("NNWW_SCv2_Project_Plan_v1.0.docx", "Project plan: PIs, milestones, teams, governance, RAID"),
    ("NNWW_SCv2_Workshop_Plan_by_Sprint_v1.0.docx", "Workshop plan: every business workshop per sprint with schedule, agenda, decisions and outputs"),
    ("NNWW_SCv2_Business_Questionnaire_Pack_v1.0.docx", "Pre-workshop questionnaires clubbed per business department – ready to send"),
    ("NNWW_SCv2_Workshop_Plan_v1.0.xlsx", "Workshop schedule, content and questionnaires with dates calculated from the project start date"),
    ("NNWW_SCv2_End_User_Training_Plan_v1.0.docx", "End-user training plan: audiences, curriculum, session schedule, environment, readiness"),
    ("NNWW_SCv2_Training_Tracker_v1.0.xlsx", "Training tracker: audiences, curriculum, dated sessions, attendance and assessments"),
    ("NNWW_SCv2_Cutover_Plan_v1.0.docx", "Cutover plan: strategy, checkpoints, freezes, runbook, switch-over, communications, rollback"),
    ("NNWW_SCv2_Cutover_Rehearsal_Checklist_v1.0.docx", "Cutover rehearsal checklist: mock 1, mock 2 and dress rehearsal checks, checkpoints, rollback drill, sign-off"),
    ("NNWW_SCv2_Cutover_Rehearsal_Workbook_v1.0.xlsx", "Rehearsal execution workbook: checklist per mock with timing, variance, load timings, defects, lessons learned"),
    (os.path.join(os.path.dirname(SC), "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Checklist_v1.0.docx"), "Combined SCv2 + AMI rehearsal checklist in weekend order with joint checks and rollback matrix"),
    (os.path.join(os.path.dirname(SC), "Combined Cutover", "NNWW_Combined_Cutover_Rehearsal_Workbook_v1.0.xlsx"), "Combined rehearsal execution workbook with weekend timeline"),
    ("NNWW_SCv2_Cutover_Runbook_v1.0.xlsx", "Cutover runbook: tasks with dates from the go-live date, checkpoints, switch-over, contacts, issue log"),
]
FIG_FILES = ["fig_sprint_e2e_flow.png"] + [f"fig_sprint_flow_bpd0{i}.png" for i in range(1, 9)] + ["fig_sprint_load.png", "fig_build_plan_gantt.png", "fig_training_timeline.png", "fig_cutover_timeline.png"]

CSS = """body{margin:0;background:#5B635E;font-family:'Public Sans',Arial,sans-serif}
.bar{position:sticky;top:0;background:#0F3D2A;color:#F3F7F2;padding:10px 20px;font:16px Arial,sans-serif;z-index:9}
section{width:1920px;height:1080px;position:relative;box-sizing:border-box;overflow:hidden;margin:24px auto;box-shadow:0 4px 24px rgba(0,0,0,.35)}
section h1,section h2,section h3,section p{margin:0}
section table{border-collapse:collapse;width:100%}
section td,section th{padding:.35em .6em;border:1px solid #D5DED6;text-align:left;vertical-align:top}
aside{display:none}
@page{size:1920px 1080px;margin:0}
@media print{body{background:none}.bar{display:none}section{margin:0;box-shadow:none;page-break-after:always;break-after:page}}"""


def standalone(deck_dir, title, link):
    deck = json.load(open(os.path.join(deck_dir, "project", "deck.json"), encoding="utf-8"))
    parts = []
    for sid in deck["order"]:
        h = open(os.path.join(deck_dir, "project", "slides", f"{sid}.html"), encoding="utf-8").read()
        for blob, fn in BLOBS.items():
            h = h.replace(blob, f"assets/{fn}")
        parts.append(h)
    return (f'<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>NNWW SCv2 {title}</title>'
            f'<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&display=swap">'
            f'<style>{CSS}</style></head><body><div class="bar">Newport News Waterworks · SAP Service Cloud V2 · {title} · '
            f'{len(parts)} slides · online version: {link}</div>\n' + "\n".join(parts) + "\n</body></html>")


os.makedirs(PACK, exist_ok=True)
tmp = tempfile.mkdtemp(prefix="nnww_pi_")
readme = ["# NNWW SAP Service Cloud V2 – PI Planning Pack", "", f"Generated {datetime.date.today():%d %B %Y}. Everything needed to run the workshop programme kickoff and the four PI planning events.", "",
          "## Decks", "", "| Folder | Deck | Sprints | Slides | Online deck (editable, PowerPoint / PDF export) |", "|---|---|---|---|---|"]
SPR = {0: "S1–S26 (W2–W53)", 1: "S6–S10 (W12–W21)", 2: "S11–S15 (W22–W31)", 3: "S16–S21 (W32–W43)", 4: "S22–S26 (W44–W53)"}
for pi, folder, title, link in DECKS:
    out = os.path.join(PACK, folder)
    ddir = os.path.join(tmp, f"deck{pi}")
    cmd = [os.path.join(HERE, "build_nnww_scv2_pi_deck.py"), str(pi), ddir] if pi else [os.path.join(HERE, "build_nnww_scv2_workshop_kickoff_deck.py"), ddir]
    subprocess.run([sys.executable] + cmd, check=True, capture_output=True,
                   env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    if os.path.isdir(out):
        shutil.rmtree(out)
    shutil.copytree(os.path.join(ddir, "project"), os.path.join(out, "slide source"))
    os.makedirs(os.path.join(out, "assets"), exist_ok=True)
    shutil.copy(LOGO, os.path.join(out, "assets", "logo_banner.png"))
    shutil.copy(os.path.join(FIGS, "fig_sprint_e2e_flow.png"), os.path.join(out, "assets", "fig_sprint_e2e_flow.png"))
    base = f"NNWW_SCv2_{title.replace(' ', '_')}"
    html_path = os.path.join(out, base + ".html")
    open(html_path, "w", encoding="utf-8").write(standalone(ddir, title, link))
    n = len(json.load(open(os.path.join(ddir, "project", "deck.json"), encoding="utf-8"))["order"])
    pdf = os.path.join(out, base + ".pdf")
    if CHROME:
        subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-pdf-header-footer", "--virtual-time-budget=8000",
                        f"--print-to-pdf={pdf}", "file:///" + html_path.replace("\\", "/")], capture_output=True, timeout=180)
    readme.append(f"| {folder} | {title} | {SPR[pi]} | {n} | {link} |")
    if pi == 0:
        subprocess.run([sys.executable, os.path.join(HERE, "build_nnww_scv2_kickoff_pptx.py"), os.path.join(out, base + ".pptx")], check=True, capture_output=True,
                       env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    else:  # editable PowerPoint converted from the published slide sources
        import nnww_slides_to_pptx as S2P
        S2P.convert(ddir, os.path.join(out, base + ".pptx"), {b.split("/")[-1]: os.path.join(out, "assets", f) for b, f in BLOBS.items()})
    print(folder, n, "slides", "PDF ok" if os.path.exists(pdf) else "PDF missing")

sup = os.path.join(PACK, "05 Supporting plans")
fig = os.path.join(sup, "figures")
os.makedirs(fig, exist_ok=True)
for f, _ in SUPPORT:
    shutil.copy(os.path.join(SC, f), os.path.join(sup, os.path.basename(f)))
for f in FIG_FILES:
    shutil.copy(os.path.join(FIGS, f), os.path.join(fig, f))
for src_name, dst_name in (("Workshop Materials", "06 Workshop materials"), ("UAT Test Scripts", "07 UAT test scripts")):
    wm_src, wm_dst = os.path.join(SC, src_name), os.path.join(PACK, dst_name)
    if os.path.isdir(wm_src):
        if os.path.isdir(wm_dst):
            shutil.rmtree(wm_dst)
        shutil.copytree(wm_src, wm_dst)
readme += ["", "Each deck folder holds: the deck as an offline HTML page (open in a browser; press Ctrl+P to print), a PDF (1920 × 1080 pages), "
           "`assets/` (images used by the deck) and `slide source/` (the deck's slide files, as published). Each deck folder also holds an editable PowerPoint version.", "",
           "## Supporting plans (05 Supporting plans)", "", "| File | Content |", "|---|---|"] + [f"| {os.path.basename(f)} | {d} |" for f, d in SUPPORT] + [
           "", "`figures/`: end-to-end business flow, logical flow per BPD (BPD-01 … BPD-08), sprint load chart and development build schedule.", "",
           "## Workshop materials (06 Workshop materials)", "",
           "One editable PowerPoint per workshop (132), in a folder per sprint, with `NNWW_SCv2_Workshop_Materials_Index.xlsx` listing every deck. "
           "Process workshops show the SAP standard per process (SCv2 object, standard capability, swimlane flow, SAP source reference) followed by fit, deltas and decisions.", "",
           "## UAT test scripts (07 UAT test scripts)", "",
           "One UAT test script document per BPD (acceptance scripts from story criteria with step-by-step actions, end-to-end scenarios, test data, entry / exit criteria, sign-off) "
           "and `NNWW_SCv2_UAT_Execution_Workbook_v1.0.xlsx` for execution tracking.", "",
           "## Before each event", "", "- Workshop kickoff: fill in the kickoff date on the cover and the PMO contact on the closing slide.", "- PI planning: fill in the date and Release Train Engineer on the cover.",
           "- Business Owners assign business value (BV 1–10) to each objective.", "- Decide ROAM for each risk on day 2; record the confidence vote.",
           "- The online decks are private until shared from their Share menu; PowerPoint export is under Share › Export.", "",
           "Regenerate this pack with `python tools/build_nnww_scv2_pi_planning_pack.py`."]
open(os.path.join(PACK, "README.md"), "w", encoding="utf-8").write("\n".join(readme) + "\n")
shutil.rmtree(tmp, ignore_errors=True)
print(PACK)
