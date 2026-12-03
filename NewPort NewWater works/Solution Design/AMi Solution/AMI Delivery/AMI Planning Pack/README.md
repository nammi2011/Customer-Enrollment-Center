# NNWW – Sentryx AMI with SAP S/4HANA Utilities – AMI Planning Pack

Generated 07 October 2026. Everything needed to run the AMI workshop kickoff and the four AMI PI planning events (parallel track with SAP Service Cloud V2, same sprint calendar, one combined cutover).

## Decks

| Folder | Deck | Sprints | Slides | Online deck (editable; PowerPoint / PDF export) |
|---|---|---|---|---|
| 00 AMI Workshop Kickoff | Workshop Kickoff – All Sprints | S1–S25 | 44 | https://claude.ai/artifact/2u52RxfAuRodp5A4jbCv2c |
| 01 AMI PI 1 - Build wave 1 | PI 1 Planning | S6–S10 (W12–W21) | 32 | https://claude.ai/artifact/R7LJiCz41SsgmWNTgZtwFg |
| 02 AMI PI 2 - Build wave 2 | PI 2 Planning | S11–S15 (W22–W31) | 35 | https://claude.ai/artifact/L3CdQtknkw7sX9R3aNotKE |
| 03 AMI PI 3 - Test and harden | PI 3 Planning | S16–S21 (W32–W43) | 22 | https://claude.ai/artifact/79kVc65RwZqUCH48RXvUG2 |
| 04 AMI Deploy - Parallel run and cutover | Deploy Increment Planning | S22–S26 (W44–W53) | 20 | https://claude.ai/artifact/CcAW5m7X7ocLdMVkLH8X79 |

Each deck folder holds the editable PowerPoint, the deck as an offline HTML page (open in a browser; Ctrl+P prints), a PDF (1920 × 1080 pages), `assets/` (images), `slide source/` (the slide files as published online) and a shortcut to the online deck.

## Supporting plans (05 Supporting plans)

| File | Content |
|---|---|
| NNWW_AMI_SAP_Standard_Service_Catalogue_v1.0.xlsx | SAP standard AMI services, BAdIs, FEH, standard behaviour and AMI job schedule |
| NNWW_AMI_Process_Impact_Assessment_v1.0.docx | Process impact assessment: ECC device management today vs S/4HANA with SAP AMI – device master data, MRO, disconnection / reconnection, billing, exceptions |
| NNWW_AMI_Sprint_Plan_v1.0.docx | Sprint plan: calendar S0–S26, AMI sprint goals, logical process flow, epics, features and sprint backlogs |
| NNWW_AMI_Sprint_Backlog_v1.0.xlsx | Sprint backlog: every story, enabler and runway item with team, sprints, points and status |
| NNWW_AMI_SAFe_Backlog_v1.0.xlsx | SAFe backlog: 5 epics with hypotheses, features, stories and acceptance criteria |
| NNWW_AMI_Development_Build_Plan_v1.0.docx | Build plan: 22 developments by iteration, effort, team load, blocking dependencies, runway |
| NNWW_AMI_Development_Build_Tracker_v1.0.xlsx | Build tracker: schedule, stages, blockers and status per development |
| NNWW_AMI_Workshop_Plan_by_Sprint_v1.0.docx | Workshop plan: all 55 AMI workshops per sprint with time, participants, objectives and questions |
| NNWW_AMI_Workshop_Plan_v1.0.xlsx | Workshop schedule workbook |
| NNWW_AMI_Business_Questionnaire_Pack_v1.0.docx | Discovery questions clubbed per department with the workshop they feed – ready to send |
| NNWW_AMI_BPD_PreWorkshop_Questionnaires_v1.0.xlsx | Pre-workshop questionnaire workbook per BPD and workshop for answers |
| NNWW_AMI_End_User_Training_Plan_v1.0.docx | End-user training plan: audiences, modules, sessions, readiness |
| NNWW_AMI_Training_Tracker_v1.0.xlsx | Training tracker: sessions, trainers, attendance, proficiency |
| NNWW_AMI_Test_Strategy_v1.0.docx | Test strategy: levels, 14 E2E scenarios, environments, defects |
| NNWW_AMI_Test_Cases_v1.0.xlsx | Test cases: functional, negative and E2E |
| NNWW_AMI_Cutover_Plan_v1.0.docx | Cutover plan: AMI tasks in the combined weekend, checkpoints, rollback, hypercare |
| NNWW_AMI_Cutover_Rehearsal_Checklist_v1.0.docx | Cutover rehearsal checklist: mock 1, mock 2 and dress rehearsal checks, checkpoints, rollback drill, sign-off |
| NNWW_AMI_Cutover_Rehearsal_Workbook_v1.0.xlsx | Rehearsal execution workbook: checklist per mock with timing, variance, status, defects, lessons learned |
| NNWW_Combined_Cutover_Rehearsal_Checklist_v1.0.docx | Combined SCv2 + AMI rehearsal checklist in weekend order with joint checks and rollback matrix |
| NNWW_Combined_Cutover_Rehearsal_Workbook_v1.0.xlsx | Combined rehearsal execution workbook with weekend timeline |
| NNWW_AMI_Cutover_Runbook_v1.0.xlsx | Cutover runbook: tasks with dates from the go-live date |

`figures/`: two-tier architecture, interface map, build Gantt and cutover timeline.

## Workshop materials (06 Workshop materials)

One editable PowerPoint per AMI workshop (56), in a folder per sprint, with `NNWW_AMI_Workshop_Materials_Index_v1.0.xlsx`. Fit-to-standard decks show the SAP standard swimlane flow and SAP reference per process, then fit, questions and decisions.

## UAT test scripts (07 UAT test scripts)

One UAT script document per AMI BPD (AMI-BPD-01 … 05) and `NNWW_AMI_UAT_Execution_Workbook_v1.0.xlsx`.

## Before each event

- Fill in the event date and Release Train Engineer / AMI solution lead on the covers.
- Business Owners assign business value (BV 1–10) to each objective; ROAM each risk on day 2; record the confidence vote.
- Enter the go-live Monday in the cutover runbook (same date as the SCv2 runbook).
- The online decks are private until shared from their Share menu.

Regenerate: `python tools/build_nnww_ami_planning_pack.py` (after the plan, test / cutover and deck generators).
