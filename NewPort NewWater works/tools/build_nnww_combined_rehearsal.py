# -*- coding: utf-8 -*-
"""NNWW – combined cutover rehearsal checklist for the SCv2 and AMI tracks inside the S/4HANA conversion weekend.

Merges the two track checklists (build_nnww_scv2_rehearsal.py, build_nnww_ami_rehearsal.py) into one weekend sequence,
adds the joint checks (integrated timeline, joint gates and checkpoints, shared Integration Suite capacity, cross-track
end-to-end scenarios, rollback matrix) and produces a Word checklist and an Excel execution workbook.

Usage: python build_nnww_combined_rehearsal.py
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
import build_nnww_scv2_rehearsal as SR
import build_nnww_ami_rehearsal as AR
import nnww_ami_master as AM

BrandedDoc = SR.BrandedDoc
SD = os.path.dirname(SR.SC)
OUTDIR = os.path.join(SD, "Combined Cutover")
os.makedirs(OUTDIR, exist_ok=True)
OUT_D = os.path.join(OUTDIR, "NNWW_Combined_Cutover_Rehearsal_Checklist_v1.2.docx")
OUT_X = os.path.join(OUTDIR, "NNWW_Combined_Cutover_Rehearsal_Workbook_v1.2.xlsx")
DATE = "26 September 2026"
DAY = {-56: "T-8w", -49: "T-7w", -42: "T-6w", -35: "T-5w", -28: "T-4w", -21: "T-3w", -14: "T-2w", -10: "T-10", -9: "T-9", -7: "T-7", -5: "T-5", -4: "T-4",
       -3: "Fri", -2: "Sat", -1: "Sun", 0: "Mon (go-live)", 1: "Tue", 5: "T+5", 14: "T+14", 28: "T+28", 60: "T+60"}

PHASES = [  # key, title
    ("P1", "1. Readiness before the rehearsal"), ("P2", "2. Freeze simulation"), ("P3", "3. Friday – stop, read-only and S/4 conversion start"),
    ("P4", "4. S/4 hand-over"), ("P5", "5. Saturday – loads, migration, synchronisation and technical readiness"), ("P6", "6. Saturday 20:00 – joint reconciliation (CP3)"),
    ("P7", "7. Sunday – integration switch-over and command authority"), ("P8", "8. Sunday – smoke tests, cross-track scenarios and business verification"),
    ("P9", "9. Sunday 16:00 – joint go / no-go (CP4) and channel switch"), ("P10", "10. Monday – day-1 simulation"), ("P11", "11. Rollback drill"), ("P12", "12. Close-out"),
]
PH_T = dict(PHASES)
AMI_PH = {"A": "P1", "B": "P2", "C": "P3", "D": "P5", "E": "P5", "F": "P5", "G": "P6", "H": "P7", "I": "P7", "J": "P9", "K": "P10", "L": "P11", "M": "P12"}
SC_PH = {"A": "P1", "B": "P2", "C": "P4", "D": "P5", "E": "P5", "F": "P5", "G": "P6", "H": "P7", "I": "P8", "J": "P9", "K": "P10", "L": "P11", "M": "P12"}
SC_OVERRIDE = {"B04": "P3", "C02": "P5"}   # CRM read-only is a Friday step; code-list check runs after hand-over

AC_T = {f"AC{i + 1:02d}": (t[1], t[2]) for i, t in enumerate(AM.CUTOVER)}
SC_T = {x["id"]: (x["day"], x["time"]) for x in SR.T}
DEFAULT_WHEN = {"P1": (-28, "—"), "P2": (-7, "—"), "P3": (-3, "17:30"), "P4": (-3, "—"), "P5": (-2, "—"), "P6": (-2, "20:00"), "P7": (-1, "08:00"), "P8": (-1, "10:00"),
                "P9": (-1, "16:00"), "P10": (0, "06:00"), "P11": (-1, "18:00"), "P12": (1, "—")}


def when(phase, task_id, track):
    src = AC_T if track == "AMI" else SC_T
    if task_id in src:
        d, t = src[task_id]
        return d, t
    return DEFAULT_WHEN[phase]


JOINT = [  # phase, check, owner, mocks, evidence, pass criterion, time box, day, time
    ("P1", "One integrated cutover plan (S/4 conversion + SCv2 + AMI) with a single timeline, critical path and hand-over points", "Programme cutover manager", "M2 M3", "Integrated plan version", "Approved by all three track leads", "", -28, "—"),
    ("P1", "Same S/4 rehearsal client, Integration Suite tenant and Sentryx sandbox used by both tracks; environment versions recorded", "Programme cutover manager", "M1 M2 M3", "Environment sheet", "One landscape for all tracks", "", -28, "—"),
    ("P1", "Integration Suite: SCv2 and AMI packages deployed side by side; no shared iFlow or credential conflicts; one change sequence", "Integration lead + AMI integration lead", "M2 M3", "Package list; security material list", "No conflicts", "1", -28, "—"),
    ("P1", "Joint command centre roster (S/4, SCv2, AMI, partners) and one bridge line; status every 2 h; joint defect log", "Programme cutover manager", "M2 M3", "Roster; bridge test", "All roles staffed", "", -4, "—"),
    ("P1", "Combined go / no-go criteria agreed: CP3 and CP4 include SCv2 and AMI criteria (A-CP3 / A-CP4)", "Steering committee", "M2 M3", "Checkpoint sheet", "Agreed", "", -28, "—"),
    ("P2", "Freezes aligned: configuration / transport freeze T-14, crosswalk freeze T-7, CRM master-data freeze T-4, dunning / disconnection freeze Fri–Mon", "Programme cutover manager", "M3", "Freeze calendar", "One calendar, all freezes notified", "", -7, "—"),
    ("P3", "Joint stop gate before S/4 conversion starts: CRM read-only (SCv2), SEW / IVR maintenance (S/4 programme) + emergency stop set and ECC AMI jobs stopped (AMI)", "Programme cutover manager", "M3", "Gate record", "Both tracks confirm stop", "0.5", -3, "18:00"),
    ("P4", "Single S/4 hand-over message to both tracks; SCv2 loads and AMI checks start in parallel from the hand-over time", "S/4 programme / programme cutover manager", "M2 M3", "Hand-over record", "Hand-over time met", "", -3, "—"),
    ("P5", "Integration Suite capacity: SCv2 initial-load replication and AMI EAMISYNC replication scheduled so their peaks do not overlap; message volume tracked", "Integration lead + AMI integration lead", "M2 M3", "Message monitor / usage", "No throttling; volume within plan", "", -2, "—"),
    ("P6", "Joint CP3: SCv2 reconciliation (counts, ID mapping, history) and AMI reconciliation (crosswalk, valve state, open documents, sync) signed together", "Data migration lead + AMI lead", "M2 M3", "Signed CP3 report", "Both tracks 100 % or explained", "0.5", -2, "20:00"),
    ("P8", "Cross-track scenario: on-demand read requested in S/4 / Sentryx by the AMI track (AM-I04, AE2E-04); the SvC agent sees the posted read from S/4 and opens the meter in Sentryx by link (BPD-06, E2E-08)", "Test lead", "M3", "Scenario log", "Read visible in SvC from S/4; Sentryx link opens", "0.5", -1, "11:00"),
    ("P8", "Cross-track scenario: move-in in SvC (standard move wizard) on a disconnected AMI premise – S/4 creates the order by the D1 rule; the reconnect and move-in read run in S/4 / Sentryx (AM-I05, AE2E-08), no AMI command from SvC (BPD-02 / BPD-06, E2E-01)", "Test lead", "M3", "Scenario log", "Order per D1 rule; read posted in S/4; status visible in SvC", "1", -1, "11:30"),
    ("P8", "Cross-track scenario: Sentryx leak event processed in S/4 (AM-I06 / AM-E08, AE2E-11) → BPEM → D4 flow creates one ZBPM case in SvC (BPD-03 / BPD-06, E2E-12)", "Test lead", "M3", "Scenario log", "One ZBPM case on the customer; agent opens Sentryx by link", "0.5", -1, "12:00"),
    ("P8", "Cross-track scenario: remote-failure fallback creates a Clevest order (AM-W01, AE2E-09) through the SAP-delivered service-order content, visible on the SvC case (BPD-06, E2E-13)", "Test lead", "M3", "Scenario log", "Order visible end to end", "0.5", -1, "12:30"),
    ("P9", "Joint CP4: AMI go decision (A-CP4, 15:00) feeds the programme CP4 (16:00); one decision minute for S/4, SCv2 and AMI", "Steering committee", "M3", "Decision minutes", "Single go / no-go recorded", "0.5", -1, "16:00"),
    ("P10", "Monday sequence rehearsed: 06:00 first midnight-read upload (AMI), 07:00 command centre open, 08:00 go-live SCv2 and AMI jobs released", "Programme cutover manager", "M3", "Timeline log", "All three on time", "", 0, "06:00"),
    ("P11", "Rollback matrix walked through for each case (see section 6): S/4 rollback, SCv2 no-go, AMI no-go", "Programme cutover manager + track leads", "M3", "Walk-through record", "Every case has owner, steps and time", "1", -1, "18:00"),
    ("P12", "Combined timing sheet: critical path fits the S/4 conversion window; track overlaps and waits identified", "Programme cutover manager", "M1 M2 M3", "Combined timing sheet", "Critical path within window", "", 1, "—"),
]
ITEMS = []
for it in SR.ITEMS:
    ph = SC_OVERRIDE.get(it[0], SC_PH[it[0][0]])
    d, t = when(ph, it[8], "SCv2")
    ITEMS.append(dict(track="SCv2", src=it[0], phase=ph, check=it[2], owner=it[3], mocks=it[4], evidence=it[5], pass_=it[6], box=it[7], task=it[8], day=d, time=t))
for it in AR.ITEMS:
    ph = AMI_PH[it[0][0]]
    d, t = when(ph, it[8], "AMI")
    if it[0][0] == "I" and it[8] == "—":        # command tests without a runbook task run after the authority switch
        d, t = -1, "11:30"
    ITEMS.append(dict(track="AMI", src=it[0], phase=ph, check=it[2], owner=it[3], mocks=it[4], evidence=it[5], pass_=it[6], box=it[7], task=it[8], day=d, time=t))
for j in JOINT:
    ITEMS.append(dict(track="Joint", src="—", phase=j[0], check=j[1], owner=j[2], mocks=j[3], evidence=j[4], pass_=j[5], box=j[6], task="—", day=j[7], time=j[8]))
ORDER = {p[0]: i for i, p in enumerate(PHASES)}
TR = {"Joint": 0, "SCv2": 1, "AMI": 2}
ITEMS.sort(key=lambda x: (ORDER[x["phase"]], x["day"], "99:99" if x["time"] in ("—", "") else x["time"], TR[x["track"]]))
cnt = {}
for x in ITEMS:
    cnt[x["phase"]] = cnt.get(x["phase"], 0) + 1
    x["id"] = f"{x['phase'].replace('P', 'C')}.{cnt[x['phase']]:02d}"

MOCKS = [
    ("M1", "S15 (IP sprint)", "S/4 QAS (converted copy); SCv2 test tenant; Integration Suite QAS; Sentryx sandbox",
     "Data rehearsals of both tracks in the same S/4 client: SCv2 initial loads and history sample; AMI attribute fill, endpoint / PoD ids, crosswalk reconciliation", "Both tracks: loads run end to end; all steps timed"),
    ("M2", "S19 (before UAT)", "S/4 PRE; SCv2 test tenant; Integration Suite QAS; Sentryx sandbox",
     "Full loads and history and BPD configuration check (SCv2), sync and open documents (AMI), joint CP3, partner and AMI interface switch tests, smoke tests, partial rollback drill", "SCv2 counts 100 % and ID mapping 100 %; AMI crosswalk and sync ≥ 99.9 %; joint CP3 signed"),
    ("M3", "S24 (dress rehearsal)", "Production-like: S/4 PRE; SCv2 pre-production; Integration Suite PRD-like; Sentryx sandbox with test meters",
     "Full combined weekend in sequence: joint stop gate, S/4 hand-over, parallel track work, joint CP3, switch-over, command authority, cross-track scenarios, joint CP4, channel switch, Monday sequence, rollback matrix drill",
     "Critical path within the S/4 window; both tracks 100 % reconciled; cross-track scenarios passed; no open P1 / P2"),
]
ROLLBACK_MATRIX = [
    ("S/4 conversion rolled back (before the S/4 point of return)", "Rolls back: CRM restored read-write, channels stay on CRM, SCv2 data reset",
     "Rolls back: iFlows to ECC, built-in Sentryx–ECC integration re-enabled, command authority stays in ECC, emergency stop released after ECC check", "S/4 programme decides; both tracks follow"),
    ("S/4 live, SCv2 no-go at CP4", "No stand-alone SCv2 rollback: CRM 7.0 is not planned to run against S/4 – a SCv2 no-go means a programme no-go and S/4 rollback [confirm with S/4 programme]",
     "Follows the programme decision", "Steering committee at CP4"),
    ("S/4 live, AMI no-go at A-CP4", "Unaffected – AMI is outside SvC; agents use S/4 read data, and the Sentryx link shows the AMI status notice until AMI is live",
     "Degraded mode, fix forward: emergency stop stays on (no remote commands; disconnections / reconnections by Clevest field orders), reads loaded from the Sentryx file fallback [confirm], "
     "target fix within [x] days – ECC rollback is not possible once S/4 is live", "Steering committee at CP4; AMI lead owns the fix-forward plan"),
    ("After CP4 (point of no return)", "Fix forward in hypercare", "Fix forward; emergency stop available at all times", "Hypercare leads"),
]
DEPENDENCIES = [
    ("S/4 hand-over", "Both tracks", "SCv2 loads and AMI technical checks start only after the S/4 conversion hand-over"),
    ("Integration Suite", "Both tracks", "Shared tenant: SCv2 initial-load replication and AMI initial synchronisation must not peak together"),
    ("AMI → SCv2", "SCv2 BPD-02 / BPD-06", "No AMI service is called from SvC (BPD-06 decision): move orders follow the D1 rule in S/4; AMI operations and reads run in S/4 / Sentryx; agents open Sentryx by link"),
    ("AMI → SCv2", "SCv2 BPD-03 / BPD-06", "AMI events and leak exceptions reach SvC only as S/4 events through the D4 flow (ZBPM cases)"),
    ("Clevest", "Both tracks", "SvC service orders (SAP-delivered service-order content) and AMI fallback orders (AM-W01) share the S/4 → Clevest order flow"),
    ("Dunning freeze", "AMI BPD-03 / SCv2 BPD-05", "No non-payment disconnections Fri–Mon noon; collections work in SCv2 starts Monday"),
]
SEVERITY = [("P1", "Blocks the combined cutover, loses or corrupts data, breaks a channel or risks a wrong valve action", "Fix and re-rehearse before the next mock"),
            ("P2", "Step fails with a workaround or exceeds its time box / delays the critical path", "Fix before the next mock"), ("P3", "Minor issue", "Fix before go-live"), ("P4", "Cosmetic / documentation", "Backlog")]


def fmt_when(x):
    return f"{DAY.get(x['day'], x['day'])} {'' if x['time'] in ('—', '') else x['time']}".strip()


def word():
    D = BrandedDoc("Newport News Waterworks  |  Combined Cutover Rehearsal Checklist", f"v1.2  |  11 December 2026")
    D.title("NNWW Combined Cutover Rehearsal Checklist", "SAP Service Cloud V2 and Sentryx AMI tracks inside the S/4HANA conversion weekend",
            f"Newport News Waterworks  |  v1.2  |  11 December 2026  |  Mock 1, mock 2 and dress rehearsal")
    D.h("Document control", 2)
    D.table(["Version", "Date", "Change", "Author"], [("1.0", DATE, "First issue – merges the SCv2 and AMI rehearsal checklists and adds the joint checks", "Nammiai Solution Team"), ("1.1", "11 December 2026", "Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)", "Nammiai Solution Team"),
                                                ("1.2", "11 December 2026", "Aligned with the latest BPD details: SCv2 checks from Cutover Rehearsal Checklist v1.2 (BPD configuration and build checks, smoke tests per BPD, day-1 BPD checks); cross-track scenarios, dependencies and rollback matrix restated on the BPD-06 decision – AMI / MDM integrates with S/4, outside SvC; no AMI command or AMI service is called from SvC; AMI events reach SvC only as S/4 events (D4); Sentryx by link", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])
    D.body("Sources: NNWW SCv2 Cutover Rehearsal Checklist v1.2, NNWW AMI Cutover Rehearsal Checklist v1.0, SCv2 Cutover Plan v1.4 and the AMI cutover plan and runbooks. The track checklists remain the detailed reference; this document is the single sequence used on the rehearsal weekend.")
    D.h("1. Purpose")
    D.body("SCv2 and AMI go live in the same S/4HANA conversion weekend and share the S/4 client, the Integration Suite tenant, Clevest and the command centre. This checklist runs both tracks as one "
           f"rehearsal in weekend order: {sum(1 for x in ITEMS if x['track'] == 'SCv2')} SCv2 checks, {sum(1 for x in ITEMS if x['track'] == 'AMI')} AMI checks and "
           f"{sum(1 for x in ITEMS if x['track'] == 'Joint')} joint checks. Results go into NNWW_Combined_Cutover_Rehearsal_Workbook_v1.2.xlsx. Only test customers and Sentryx sandbox test meters are used.")
    D.h("2. Rehearsal plan")
    D.table(["Mock", "When", "Environment", "Combined scope", "Exit criteria"], MOCKS, [0.5, 0.9, 1.5, 2.5, 1.6], size=7.5)
    D.h("3. Cross-track dependencies")
    D.table(["Dependency", "Affects", "Rule"], DEPENDENCIES, [1.3, 1.5, 4.2], size=8)
    D.h("4. Governance")
    D.table(["Role", "Responsibility"], [("Programme cutover manager", "Runs the combined rehearsal, the joint gates and checkpoints, the combined timing sheet"),
             ("SCv2 cutover manager", "SCv2 track tasks and CP3 / CP4 evidence for SCv2"), ("AMI lead", "AMI track tasks, A-CP1…A-CP4, command authority"),
             ("S/4 programme", "Conversion start and hand-over, S/4 point of return"), ("Steering committee", "Joint CP4 go / no-go and rollback decisions"),
             ("Timekeeper", "Records actual times for all tracks in one workbook")], [1.8, 5.2], size=8)
    D.h("5. Combined checklist")
    for key, title in PHASES:
        rows = [x for x in ITEMS if x["phase"] == key]
        if not rows:
            continue
        D.h(title, 2)
        D.table(["☐", "Id", "Track", "When", "Check", "Owner", "Mocks", "Pass criterion", "Ref"],
                [("☐", x["id"], x["track"], fmt_when(x), x["check"], x["owner"], x["mocks"], x["pass_"], x["task"] if x["track"] != "Joint" else "Joint")
                 for x in rows], [0.25, 0.45, 0.45, 0.6, 2.2, 0.9, 0.5, 1.1, 0.45], size=6.5)
    D.h("6. Rollback matrix")
    D.table(["Situation", "SCv2 track", "AMI track", "Decision"], ROLLBACK_MATRIX, [1.4, 2.1, 2.3, 1.2], size=7.5)
    D.body("The matrix states the proposed rules; the stand-alone SCv2 and AMI cases must be confirmed with the S/4 programme and NNWW before mock 3.")
    D.h("7. Checkpoints")
    D.table(["Checkpoint", "When", "SCv2 criteria", "AMI criteria"], [
        ("CP1", "T-4 weeks (mock 3)", SR.CHECKPOINTS[0][2], "Mock 3 AMI exit met; crosswalk 100 %"),
        ("CP2", "T-1 week", SR.CHECKPOINTS[1][2], "A-CP1 freeze ready; zero status-26 orders by T-5"),
        ("CP3", "Sat 20:00", SR.CHECKPOINTS[2][2], "A-CP3 technical ready; AMI reconciliation 100 %"),
        ("CP4", "Sun 16:00", SR.CHECKPOINTS[3][2], "A-CP4 (15:00): test commands confirmed; open documents reconciled")], [0.7, 1.1, 2.6, 2.6], size=7.5)
    D.h("8. Defect severity")
    D.table(["Severity", "Definition", "Rule"], SEVERITY, [0.8, 3.6, 2.6], size=8)
    D.h("9. Sign-off per rehearsal")
    D.table(["Mock", "Result", "Open P1 / P2", "SCv2 lead", "AMI lead", "Programme cutover manager", "Date"], [(m[0], "", "", "", "", "", "") for m in MOCKS], [0.5, 1.0, 0.9, 1.1, 1.1, 1.5, 0.9], size=8)
    D.save(OUT_D)


HF, HFONT, BF = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=9), Font(name="Segoe UI", size=9)
WRAP = Alignment(wrap_text=True, vertical="top")
TRACK_FILL = {"Joint": "FFF2CC", "SCv2": "E8F4EC", "AMI": "E6EEF7"}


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
    header(ws, ["Mock", "When", "Environment", "Combined scope", "Exit criteria", "Planned date", "Result", "Signed off by"], [6, 16, 40, 60, 40, 14, 14, 20])
    for m in MOCKS:
        ws.append(list(m) + ["[date]", "", ""])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font, c.alignment = BF, WRAP
    status = DataValidation(type="list", formula1='"Not started,In progress,Passed,Failed,Not applicable"', allow_blank=True)
    for m in MOCKS:
        s = wb.create_sheet(f"{m[0]} combined")
        header(s, ["Id", "Phase", "Track", "Planned", "Check", "Owner", "Evidence", "Pass criterion", "Time box (h)", "Ref", "Status", "Actual start", "Actual end", "Actual (h)", "Variance (h)", "Defect id", "Comment"],
               [7, 26, 7, 11, 60, 22, 22, 28, 9, 8, 13, 17, 17, 9, 10, 10, 28])
        s.add_data_validation(status)
        for x in [x for x in ITEMS if m[0] in x["mocks"].split()]:
            s.append([x["id"], PH_T[x["phase"]], x["track"], fmt_when(x), x["check"], x["owner"], x["evidence"], x["pass_"], num(x["box"]), x["task"] if x["track"] != "Joint" else "Joint",
                      "Not started", None, None, None, None, "", ""])
            r = s.max_row
            s[f"N{r}"] = f'=IF(AND(ISNUMBER(L{r}),ISNUMBER(M{r})),ROUND((M{r}-L{r})*24,2),"")'
            s[f"O{r}"] = f'=IF(AND(ISNUMBER(N{r}),ISNUMBER(I{r})),N{r}-I{r},"")'
            s[f"L{r}"].number_format = s[f"M{r}"].number_format = "yyyy-mm-dd hh:mm"
            status.add(f"K{r}")
            for c in s[r]:
                c.font, c.alignment = BF, WRAP
            s[f"C{r}"].fill = PatternFill("solid", fgColor=TRACK_FILL[x["track"]])
        last = s.max_row
        s.conditional_formatting.add(f"K2:K{last}", CellIsRule(operator="equal", formula=['"Failed"'], fill=PatternFill("solid", fgColor="F4CCCC")))
        s.conditional_formatting.add(f"K2:K{last}", CellIsRule(operator="equal", formula=['"Passed"'], fill=PatternFill("solid", fgColor="D9EAD3")))
        s.conditional_formatting.add(f"O2:O{last}", CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="FCE5CD")))
        s.auto_filter.ref = f"A1:Q{last}"
        s.append([])
        for tr in ("Joint", "SCv2", "AMI"):
            s.append(["", f"Summary – {tr}", "Passed", f'=COUNTIFS(C2:C{last},"{tr}",K2:K{last},"Passed")', "Failed", f'=COUNTIFS(C2:C{last},"{tr}",K2:K{last},"Failed")',
                      "Actual (h)", f'=SUMIFS(N2:N{last},C2:C{last},"{tr}")'])
    tl = wb.create_sheet("Weekend timeline")
    header(tl, ["Day", "Time", "Track", "Id", "Check", "Owner", "Planned start", "Actual start", "Delay (min)"], [14, 8, 7, 7, 70, 24, 16, 16, 11])
    for x in [x for x in ITEMS if -3 <= x["day"] <= 0 and "M3" in x["mocks"].split()]:
        tl.append([DAY.get(x["day"], x["day"]), x["time"], x["track"], x["id"], x["check"], x["owner"], None, None, None])
        r = tl.max_row
        tl[f"I{r}"] = f'=IF(AND(ISNUMBER(G{r}),ISNUMBER(H{r})),ROUND((H{r}-G{r})*1440,0),"")'
        tl[f"G{r}"].number_format = tl[f"H{r}"].number_format = "ddd hh:mm"
        for c in tl[r]:
            c.font, c.alignment = BF, WRAP
        tl[f"C{r}"].fill = PatternFill("solid", fgColor=TRACK_FILL[x["track"]])
    rb = wb.create_sheet("Rollback matrix")
    header(rb, ["Situation", "SCv2 track", "AMI track", "Decision", "Rehearsed in", "Time needed (h)", "Confirmed by"], [34, 50, 60, 30, 12, 12, 20])
    for r in ROLLBACK_MATRIX:
        rb.append(list(r) + ["", None, ""])
    for row in rb.iter_rows(min_row=2):
        for c in row:
            c.font, c.alignment = BF, WRAP
    cp = wb.create_sheet("Checkpoints")
    header(cp, ["Checkpoint", "When", "Criteria", "M2 result", "M3 result", "Evidence"], [10, 18, 80, 12, 12, 30])
    for c_ in [("CP1", "T-4 weeks", SR.CHECKPOINTS[0][2] + " | AMI: mock 3 exit met; crosswalk 100 %"), ("CP2", "T-1 week", SR.CHECKPOINTS[1][2] + " | AMI: A-CP1; zero status-26 orders"),
               ("CP3", "Sat 20:00", SR.CHECKPOINTS[2][2] + " | AMI: A-CP3; reconciliation 100 %"), ("CP4", "Sun 16:00", SR.CHECKPOINTS[3][2] + " | AMI: A-CP4 at 15:00")]:
        cp.append(list(c_) + ["", "", ""])
    for row in cp.iter_rows(min_row=2):
        for c in row:
            c.font, c.alignment = BF, WRAP
    d = wb.create_sheet("Defects")
    header(d, ["Defect id", "Mock", "Track", "Checklist id", "Description", "Severity", "Owner", "Raised", "Fix target", "Status", "Re-tested in"], [10, 7, 8, 11, 60, 9, 20, 12, 12, 12, 12])
    sev = DataValidation(type="list", formula1='"P1,P2,P3,P4"', allow_blank=True); d.add_data_validation(sev); sev.add("F2:F500")
    trk = DataValidation(type="list", formula1='"Joint,SCv2,AMI,S/4"', allow_blank=True); d.add_data_validation(trk); trk.add("C2:C500")
    l = wb.create_sheet("Lessons learned")
    header(l, ["Mock", "Track", "Area", "What happened", "Lesson", "Action", "Owner", "Due"], [7, 8, 18, 50, 40, 40, 18, 12])
    wb.save(OUT_X)


if __name__ == "__main__":
    word(); excel()
    by = {t: sum(1 for x in ITEMS if x["track"] == t) for t in ("SCv2", "AMI", "Joint")}
    print(OUT_D); print(OUT_X, len(ITEMS), "checks", by, {m[0]: sum(1 for x in ITEMS if m[0] in x["mocks"].split()) for m in MOCKS})
