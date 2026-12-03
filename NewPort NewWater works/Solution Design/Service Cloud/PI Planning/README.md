# NNWW SAP Service Cloud V2 – PI Planning Pack

Generated 07 October 2026. Everything needed to run the workshop programme kickoff and the four PI planning events.

## Decks

| Folder | Deck | Sprints | Slides | Online deck (editable, PowerPoint / PDF export) |
|---|---|---|---|---|
| 00 Workshop Programme Kickoff | Workshop Programme Kickoff | S1–S26 (W2–W53) | 45 | https://claude.ai/artifact/PemkrrC4kwGizBSBvKnJGg |
| 01 PI 1 - Build wave 1 | PI 1 Planning | S6–S10 (W12–W21) | 46 | https://claude.ai/artifact/PPPum4MZeUnoj2k2mCr8mi |
| 02 PI 2 - Build wave 2 | PI 2 Planning | S11–S15 (W22–W31) | 38 | https://claude.ai/artifact/N5jadcoc6zbFVnkLd1jMXH |
| 03 PI 3 - Test and harden | PI 3 Planning | S16–S21 (W32–W43) | 28 | https://claude.ai/artifact/Xq2vKGGDZrdRawnsmZ3BKb |
| 04 Deploy - Parallel run and cutover | Deploy Increment Planning | S22–S26 (W44–W53) | 23 | https://claude.ai/artifact/NgP8tStg8ZwKASuGDb7ov3 |

Each deck folder holds: the deck as an offline HTML page (open in a browser; press Ctrl+P to print), a PDF (1920 × 1080 pages), `assets/` (images used by the deck) and `slide source/` (the deck's slide files, as published). Each deck folder also holds an editable PowerPoint version.

## Supporting plans (05 Supporting plans)

| File | Content |
|---|---|
| NNWW_SCv2_Sprint_Plan_v1.0.docx | Sprint plan: 2-week sprints, logical business flow, epics, features and stories |
| NNWW_SCv2_Sprint_Backlog_v1.0.xlsx | Sprint backlog: every story / enabler slice with sprint, points, team and status |
| NNWW_SCv2_Development_Build_Plan_v1.0.docx | Development build plan: iterations, effort, capacity, critical path |
| NNWW_SCv2_Development_Build_Tracker_v1.0.xlsx | Build tracker: schedule, stages, blocking open points, capacity |
| NNWW_SCv2_Project_Plan_v1.0.docx | Project plan: PIs, milestones, teams, governance, RAID |
| NNWW_SCv2_Workshop_Plan_by_Sprint_v1.0.docx | Workshop plan: every business workshop per sprint with schedule, agenda, decisions and outputs |
| NNWW_SCv2_Business_Questionnaire_Pack_v1.0.docx | Pre-workshop questionnaires clubbed per business department – ready to send |
| NNWW_SCv2_Workshop_Plan_v1.0.xlsx | Workshop schedule, content and questionnaires with dates calculated from the project start date |
| NNWW_SCv2_End_User_Training_Plan_v1.0.docx | End-user training plan: audiences, curriculum, session schedule, environment, readiness |
| NNWW_SCv2_Training_Tracker_v1.0.xlsx | Training tracker: audiences, curriculum, dated sessions, attendance and assessments |
| NNWW_SCv2_Cutover_Plan_v1.0.docx | Cutover plan: strategy, checkpoints, freezes, runbook, switch-over, communications, rollback |
| NNWW_SCv2_Cutover_Rehearsal_Checklist_v1.0.docx | Cutover rehearsal checklist: mock 1, mock 2 and dress rehearsal checks, checkpoints, rollback drill, sign-off |
| NNWW_SCv2_Cutover_Rehearsal_Workbook_v1.0.xlsx | Rehearsal execution workbook: checklist per mock with timing, variance, load timings, defects, lessons learned |
| NNWW_Combined_Cutover_Rehearsal_Checklist_v1.0.docx | Combined SCv2 + AMI rehearsal checklist in weekend order with joint checks and rollback matrix |
| NNWW_Combined_Cutover_Rehearsal_Workbook_v1.0.xlsx | Combined rehearsal execution workbook with weekend timeline |
| NNWW_SCv2_Cutover_Runbook_v1.0.xlsx | Cutover runbook: tasks with dates from the go-live date, checkpoints, switch-over, contacts, issue log |

`figures/`: end-to-end business flow, logical flow per BPD (BPD-01 … BPD-08), sprint load chart and development build schedule.

## Workshop materials (06 Workshop materials)

One editable PowerPoint per workshop (132), in a folder per sprint, with `NNWW_SCv2_Workshop_Materials_Index.xlsx` listing every deck. Process workshops show the SAP standard per process (SCv2 object, standard capability, swimlane flow, SAP source reference) followed by fit, deltas and decisions.

## UAT test scripts (07 UAT test scripts)

One UAT test script document per BPD (acceptance scripts from story criteria with step-by-step actions, end-to-end scenarios, test data, entry / exit criteria, sign-off) and `NNWW_SCv2_UAT_Execution_Workbook_v1.0.xlsx` for execution tracking.

## Before each event

- Workshop kickoff: fill in the kickoff date on the cover and the PMO contact on the closing slide.
- PI planning: fill in the date and Release Train Engineer on the cover.
- Business Owners assign business value (BV 1–10) to each objective.
- Decide ROAM for each risk on day 2; record the confidence vote.
- The online decks are private until shared from their Share menu; PowerPoint export is under Share › Export.

Regenerate this pack with `python tools/build_nnww_scv2_pi_planning_pack.py`.
