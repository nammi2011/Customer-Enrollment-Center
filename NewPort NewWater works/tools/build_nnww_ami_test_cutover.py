# -*- coding: utf-8 -*-
"""NNWW AMI – Test Strategy + test cases, UAT test scripts per AMI BPD + execution workbook, Cutover Plan + Runbook.

Usage: python build_nnww_ami_test_cutover.py
"""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import nnww_ami_master as M
import nnww_ami_figs as F
from nnww_ami_common import new_doc, doc_control, xlsx, devs_of, bpd_procs

BACKLOG = M.build_backlog()
STORY = {s["ref"]: s for v in BACKLOG.values() for s in v["stories"]}
UATDIR = os.path.join(M.OUT, "UAT Test Scripts"); os.makedirs(UATDIR, exist_ok=True)
ROLE_OF = {"A1": "Z_MD_AMI", "A2": "Z_METERING", "A3": "Z_COLLECTIONS", "A4": "Z_METERING", "A5": "Z_AMI_OPS"}
ROLE_NAME = {r[0]: r[1] for r in M.ROLES}
DATA = {"A1": "Test meters from the Sentryx sandbox pool (RDM, node, cellular); premises with and without installation",
        "A2": "AMI-active meters with MR orders due; Sentryx sandbox MNRR file with 5 % seeded exceptions",
        "A3": "Contract accounts in dunning with RDM meters; protected customer; moratorium day; test meters with simulated failure",
        "A4": "Sentryx simulated leak, high-usage, tamper and comm-loss events; collector outage scenario",
        "A5": "Messages in error (seeded), commands of the last 7 days, KPI data from SIT"}
LEVELS = [
    ("Unit test", "Developers", "S6–S14", "Per development in DEV; TDD unit tests", "All unit tests pass"),
    ("Functional unit test (FUT)", "AMI S/4 team, AMI Integration", "S6–S15", "FS test cases in QAS with Sentryx sandbox", "FS test cases pass; no P1 / P2"),
    ("SIT 1 – AMI", "Test team + Mueller", "S16–S17", "AE2E-01 … AE2E-10 with Sentryx sandbox", "≥ 95 % pass; no P1"),
    ("SIT 2 – joint", "Test team + SCv2 + Clevest + SEW", "S18–S19", "AE2E-11 … 14 and SCv2 E2E scenarios with AMI steps", "All critical pass"),
    ("Performance", "Integration + Basis", "S19", "133,500 MNRR in 30 min; 400 commands per run; storm of 30,000 events", "Within SLA"),
    ("Security", "Security team", "S19", "Role tests; OAuth scopes; emergency stop", "No critical findings"),
    ("UAT", "NNWW business", "S20–S21", "UAT scripts per AMI BPD", "BPD acceptance signed"),
    ("Parallel read validation", "Metering, Billing", "S22–S23", "Sentryx reads posted to S/4 QAS vs ECC production for 2 bill cycles", "≥ 99.9 % identical reads"),
    ("Cutover rehearsal", "Cutover team", "S24", "Mock 3 incl. command authority switch", "Within window"),
]


# ================================================================== Test strategy
def test_cases():
    rows = []
    for p in M.PROC:
        st = STORY[p]
        for i, (g, w, t) in enumerate(st["ac"], 1):
            rows.append((f"ATC-{p}-{i:02d}", p, M.PROC[p][1], "Functional", f"Given {g}", w, t, ", ".join(devs_of(p)) or "Configuration", "FUT / UAT"))
        rows.append((f"ATC-{p}-N1", p, M.PROC[p][1], "Negative", "Exception path", "Error occurs (see BPD exceptions)", "Error routed to FEH / BPEM / fallback; no data loss", ", ".join(devs_of(p)) or "Configuration", "FUT / SIT"))
    for e in M.E2E:
        rows.append((e[0], e[2], e[1], "E2E", e[3], e[4], "All steps complete; states consistent in S/4 and Sentryx", "—", "SIT"))
    return rows


def strategy():
    D = new_doc("NNWW AMI Test Strategy", "Test levels, scenarios, environments and entry / exit criteria for the AMI track")
    doc_control(D)
    D.h("1. Scope and principles")
    for b in ["All 30 AMI processes, 22 developments and 16 interfaces are tested; SAP standard functions are tested through the processes, not in isolation",
              "Sentryx sandbox with simulated meters is used up to SIT; production-like Sentryx data only in parallel read validation (read-only)",
              "No valve command is ever sent to a customer meter from a non-production system; test meters only",
              "AMI testing is joint with SCv2 where processes cross (on-demand read, moves, usage mashup)"]:
        D.bullet(b)
    D.h("2. Test levels")
    D.table(["Level", "Who", "When", "Scope", "Exit"], LEVELS, [1.3, 1.3, 0.7, 2.4, 1.3], size=7.5)
    D.h("3. End-to-end scenarios")
    D.table(["Id", "Scenario", "BPDs", "Systems", "Flow", "Priority"], M.E2E, [0.6, 1.5, 0.9, 1.1, 2.3, 0.6], size=7, bold_col=5)
    D.h("4. Environments")
    D.table(["Environment", "S/4", "Integration Suite", "Sentryx"], [("DEV", "S/4 DEV", "Tenant DEV", "Mock / sandbox"), ("QAS / SIT", "S/4 QAS", "Tenant QAS", "Sentryx sandbox + test meters"),
             ("Pre-production", "S/4 PRE (mock 3)", "Tenant QAS", "Sentryx sandbox; production read-only for validation"), ("Production", "S/4 PRD", "Tenant PRD", "Sentryx production")], [1.3, 1.8, 1.8, 2.1])
    D.h("5. Defect management")
    D.table(["Severity", "Definition", "Fix target"], [("P1", "Wrong valve action, lost reads or no commands possible", "24 h"), ("P2", "Process blocked with workaround", "3 days"), ("P3", "Minor functional issue", "Next sprint"), ("P4", "Cosmetic", "Backlog")], [0.8, 4.2, 2.0])
    D.h("6. Impact-driven test focus")
    D.body("The AMI process impact assessment (ECC today vs S/4HANA with SAP AMI) drives extra regression focus where the way of working changes most.")
    D.table(["Area", "Test focus", "Scenarios"], [(f"{t[0]} {M.IMPACT_BY_ID[t[0]]['name']}", t[1], t[2]) for t in M.IMPACT_TEST], [2.0, 3.6, 1.4], size=8)
    D.h("7. Test cases")
    D.body(f"{len(test_cases())} test cases (functional, negative and E2E) are maintained in NNWW_AMI_Test_Cases_v1.0.xlsx; FS test cases per development in NNWW_AMI_FS_Test_Cases_v1.0.xlsx.")
    D.save(os.path.join(M.OUT, "NNWW_AMI_Test_Strategy_v1.0.docx"))
    xlsx(os.path.join(M.OUT, "NNWW_AMI_Test_Cases_v1.0.xlsx"), [("Test cases", ["Id", "Process / BPD", "Name", "Type", "Precondition", "Action", "Expected", "Developments", "Level", "Status"], [r + ("Not run",) for r in test_cases()])])


# ================================================================== UAT scripts
def steps(p):
    role = ROLE_OF[p.split(".")[0]]
    out = [("Log on with a test user in role " + role + f" ({ROLE_NAME[role]})", "Launchpad shows the AMI apps for the role", role)]
    for l, txt in M.FLOWS[p]:
        who = {"A": role, "C": "Tester (customer view)", "F": "Field tester (Clevest)", "S": "System (S/4)", "I": "System (Integration Suite)", "P": "System (Sentryx sandbox)"}[l]
        act = txt if l in ("A", "C", "F") else f"Verify: {txt}"
        exp = {"S": "Document / status visible in S/4; no error in the application log", "I": "Message completed in Cloud Integration monitor with the correlation id",
               "P": "Sentryx sandbox shows the expected record / state", "A": "Action saved; confirmation message", "C": "Customer-side result visible", "F": "Order completed on the device"}[l]
        out.append((act, exp, who))
    g, w, t = STORY[p]["ac"][0]
    out.append((f"Check acceptance: {w}", t[0].upper() + t[1:], role))
    return out


def uat():
    wb_rows, runs = [], []
    for b in M.CONS:
        D = new_doc(f"UAT Test Scripts {b[0]}", b[1])
        doc_control(D, ["AMI Test Strategy v1.0", f"{b[0]} BPD v0.1"])
        D.h("1. Overview")
        D.table(["Item", "Value"], [("BPD", f"{b[0]} {b[1]}"), ("Owner / co-owner", f"{b[3]} / {b[4]}"), ("UAT sprint", "S20" if b[0] in ("AMI-BPD-01", "AMI-BPD-02", "AMI-BPD-03") else "S21"),
                                    ("Scripts", len(bpd_procs(b[0]))), ("Entry", "SIT exit (M5); test data loaded; users and roles provisioned"), ("Exit", "All scripts passed or accepted with workaround; no open P1 / P2; owner sign-off")], [1.6, 5.4])
        for i, p in enumerate(bpd_procs(b[0]), 2):
            sid = f"UAT-{p}"
            D.h(f"{i}. {sid} {M.PROC[p][1]}")
            D.body(STORY[p]["text"])
            D.table(["Item", "Value"], [("Test data", DATA[p.split(".")[0]]), ("Developments", ", ".join(devs_of(p)) or "Configuration only"), ("SAP reference", "; ".join(M.sapref(p)))], [1.3, 5.7], size=8)
            st = steps(p)
            D.table(["#", "Action", "Expected result", "Role", "Pass / Fail", "Comment"], [(k + 1, a, e, r, "", "") for k, (a, e, r) in enumerate(st)], [0.3, 2.2, 2.2, 1.0, 0.6, 0.7], size=7.5)
            wb_rows += [(sid, b[0], p, k + 1, a, e, r, "", "", "", "") for k, (a, e, r) in enumerate(st)]
        e2e = [e for e in M.E2E if b[0] in e[2]]
        D.h(f"{len(bpd_procs(b[0])) + 2}. End-to-end runs")
        D.table(["Run", "Scenario", "Flow", "Priority", "Result"], [(e[0], e[1], e[4], e[5], "") for e in e2e], [0.7, 1.8, 3.4, 0.6, 0.5], size=7.5)
        runs += [(e[0], b[0], e[1], e[4], e[5], "", "", "") for e in e2e]
        D.h("Sign-off")
        D.table(["Role", "Name", "Signature", "Date"], [("BPD owner", "", "", ""), ("Co-owner", "", "", ""), ("AMI test lead", "", "", "")], [1.8, 2.0, 2.0, 1.2])
        D.save(os.path.join(UATDIR, f"NNWW_AMI_UAT_Scripts_{b[0]}_v1.0.docx"))
    xlsx(os.path.join(UATDIR, "NNWW_AMI_UAT_Execution_Workbook_v1.0.xlsx"),
         [("Steps", ["Script", "BPD", "Process", "Step", "Action", "Expected", "Role", "Result", "Tester", "Date", "Defect"], wb_rows),
          ("E2E runs", ["Run", "BPD", "Scenario", "Flow", "Priority", "Result", "Tester", "Date"], runs)])
    return len(wb_rows)


# ================================================================== Cutover
def cutover():
    D = new_doc("NNWW AMI Cutover Plan", "AMI tasks in the combined S/4HANA and SCv2 cutover weekend")
    doc_control(D, ["NNWW SCv2 Cutover Plan v1.0 (combined weekend)"])
    D.h("1. Approach")
    D.body("The AMI cutover runs inside the combined S/4HANA conversion and SCv2 go-live weekend. ECC stops issuing AMI commands and jobs on Friday; S/4 takes over command authority on Sunday after "
           "technical checks, and the first midnight-read upload into S/4 runs on go-live Monday at 06:00. Devices, installations and disconnection documents convert with the S/4 conversion; "
           "the AMI track verifies attributes, the crosswalk and the SMDS synchronisation and re-points the integration.")
    for b in ["Emergency stop in Integration Suite from Friday 17:30 until the go decision – no valve commands possible from any system",
              "Crosswalk freeze from T-7: only emergency device changes, logged and replayed after go-live",
              "No non-payment disconnects scheduled Friday to Monday noon; emergency reconnects handled by Clevest field crews during the window",
              "Sentryx keeps collecting reads through the weekend; the Monday MNRR includes Saturday and Sunday midnight reads for back-fill"]:
        D.bullet(b)
    fig = os.path.join(M.FIGS, "fig_ami_cutover_timeline.png")
    fg, ax = plt.subplots(figsize=(10, 2.6))
    import textwrap
    pts = [(t[1], t[2], t[3].split(";")[0].split(":")[0]) for t in M.CUTOVER if -7 <= t[1] <= 1]
    for i, (d, tm, lab) in enumerate(pts):
        up = i % 2 == 0
        ax.plot(i, 0, "o", color="#1B8A4C")
        ax.plot([i, i], [0, 0.25 if up else -0.25], color="#1B8A4C", lw=0.6)
        ax.text(i, 0.3 if up else -0.3, f"D{d:+d} {tm if tm != '—' else ''}\n" + textwrap.fill(lab, 22), ha="center", va="bottom" if up else "top", fontsize=6.5, fontname="Segoe UI")
    ax.axhline(0, color="#0F5132", lw=1.2); ax.set_ylim(-1.3, 1.3); ax.set_xlim(-0.8, len(pts) - 0.2); ax.axis("off")
    ax.set_title("AMI cutover sequence (D0 = go-live Monday)", fontsize=10, color="#0F5132")
    fg.set_size_inches(len(pts) * 0.95, 3.4)
    fg.savefig(fig, dpi=150, bbox_inches="tight"); plt.close(fg)
    D.figure(fig, "Figure 1 – AMI cutover sequence", 6.8)
    D.h("2. Tasks")
    D.table(["#", "Phase", "Day", "Time", "Task", "System", "Owner", "Check"], [(f"AC{i + 1:02d}", t[0], f"D{t[1]:+d}", t[2], t[3], t[4], t[5], t[7]) for i, t in enumerate(M.CUTOVER)], [0.45, 0.8, 0.45, 0.45, 2.3, 0.9, 0.9, 0.95], size=7)
    D.h("3. Checkpoints")
    D.table(["Checkpoint", "When", "Criteria"], [("A-CP1 Freeze ready", "D-7", "Crosswalk 100 %; mock 3 passed"), ("A-CP2 Stop confirmed", "D-3 18:00", "Emergency stop active; ECC AMI jobs stopped; zero orders in status 26"),
             ("A-CP3 Technical ready", "D-1 11:00", "Business functions, ports, SMDS delta, iFlows re-pointed; test messages OK"), ("A-CP4 AMI go", "D-1 15:00 (within combined CP4)", "Test disconnect / reconnect confirmed; open documents reconciled")], [1.5, 1.6, 3.9])
    D.h("4. Rollback")
    for b in ["Before A-CP4: iFlows re-pointed to ECC, built-in Sentryx–ECC integration re-enabled, command authority stays in ECC; emergency stop released only after ECC check",
              "After go-live: no rollback of AMI alone – issues handled by fix-forward; emergency stop available at all times",
              "Read back-fill: Sentryx retains all reads; any missing day is re-requested through the MNRR replay"]:
        D.bullet(b)
    D.h("5. Hypercare (AMI)")
    D.table(["Area", "Measure", "Owner"], [("Reads", "Daily completeness ≥ 98.5 % by 06:30", "AMI operations"), ("Commands", "Success ≥ 95 % in 30 min; backlog 0 by noon", "Collections / AMI ops"),
             ("Reconciliation", "Discrepancies < 0.1 %", "Metering master data"), ("Integration", "No failed messages older than 24 h", "AMI integration")], [1.4, 3.8, 1.8])
    D.save(os.path.join(M.OUT, "NNWW_AMI_Cutover_Plan_v1.0.docx"))
    # runbook with date formulas
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Runbook"
    ws["A1"], ws["B1"] = "Go-live date (Monday)", "[enter date]"
    ws["B1"].number_format = "yyyy-mm-dd"; ws["A1"].font = Font(bold=True, name="Segoe UI")
    ws["C1"] = "Enter the go-live Monday (same date as the SCv2 runbook) as a date; task dates recalculate (Fri = -3, Sat = -2, Sun = -1)."
    wb.defined_names["GoLive"] = DefinedName("GoLive", attr_text="Runbook!$B$1")
    hdr = ["#", "Phase", "Day offset", "Date", "Time", "Task", "System", "Owner", "Duration", "Check", "Status", "Actual start", "Actual end", "Comment"]
    ws.append([]); ws.append(hdr)
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF", name="Segoe UI", size=9); c.fill = PatternFill("solid", fgColor="0F5132"); c.alignment = Alignment(wrap_text=True)
    for i, t in enumerate(M.CUTOVER):
        r = 4 + i
        ws.append([f"AC{i + 1:02d}", t[0], t[1], f'=IF(ISNUMBER(GoLive),GoLive+C{r},"")', t[2], t[3], t[4], t[5], t[6], t[7], "Planned", "", "", ""])
        ws[f"D{r}"].number_format = "ddd yyyy-mm-dd"
    for col, w in zip("ABCDEFGHIJKLMN", [6, 14, 8, 15, 7, 60, 22, 22, 9, 30, 10, 12, 12, 20]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top"); c.font = Font(name="Segoe UI", size=9)
    ws.freeze_panes = "A4"
    try:
        wb.save(os.path.join(M.OUT, "NNWW_AMI_Cutover_Runbook_v1.0.xlsx"))
    except PermissionError:
        print("SKIPPED runbook (open)")


if __name__ == "__main__":
    strategy()
    n = uat()
    cutover()
    print("test strategy, UAT steps", n, ", cutover plan + runbook")
