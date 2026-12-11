# -*- coding: utf-8 -*-
"""NNWW - UAT Test Script documents, one per BPD (v1.0), plus a combined UAT execution workbook.

Scripts: one per story acceptance criterion (Test Strategy acceptance tests AT-…); steps follow the SAP standard
process flow of the story's process (nnww_scv2_process_flows) and end with the Given / When / Then check.
End-to-end scenarios touching the BPD are added as business-flow scripts. UAT timing, approvers and severities
come from the Workshop Plan, BPD catalogue and Test Strategy. Test data IDs in [brackets] are filled by NNWW.

Usage: python build_nnww_scv2_uat_scripts.py
"""
import os, sys, re, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_process_flows as PF
DATE = "26 September 2026"
DATE11 = "11 December 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


W = load("build_nnww_scv2_workshop_plan.py", "# ------------------------------------------------------------------ Word: workshop plan")
SR = load("build_nnww_scv2_security_roles_design.py", "\n# ================================================================== document")
SP, TS = W["SP"], W["TS"]
BrandedDoc, SC = SP["BrandedDoc"], SP["SC"]
AT, E2E, PHASES, SEV = TS["AT"], TS["E2E"], TS["PHASES"], TS["SEV"]
AL, DEC_TEST = TS["_AL"], TS["DEC_TEST"]
PROC, CONS, WS, ROWS, WSH = W["PROC"], W["CONS"], W["WS"], W["ROWS"], W["WSH"]
BACKLOG = SP["BACKLOG"]
STORY = {s["id"]: s for v in BACKLOG.values() for s in v["stories"]}
ROLE = {r[0]: r[1] for r in SR["ROLES"]}
CH = {str(n): t for n, t, _ in W["WP"]["SD"]["PROCESSES"]}
OUTDIR = os.path.join(SC, "UAT Test Scripts")
os.makedirs(OUTDIR, exist_ok=True)
OUT_X = os.path.join(OUTDIR, "NNWW_SCv2_UAT_Execution_Workbook_v1.1.xlsx")

ROLE_RULES = [("CSR", "Z_CSR"), ("supervisor", "Z_SUPERVISOR"), ("Service manager", "Z_SUPERVISOR"), ("billing specialist", "Z_BILLING"), ("back-office", "Z_BILLING"),
              ("collections", "Z_COLLECTIONS"), ("metering", "Z_METERING"), ("dispatcher", "Z_FIELD_DISPATCH"), ("water-quality", "Z_WATER_QUALITY"), ("cross-connection", "Z_CROSS_CONNECTION"),
              ("engineering", "Z_NEW_SERVICE"), ("customer", "Customer (SEW portal / IVR test channel)")]
OWNER_ROLE = {"BPD-01": "Z_CSR", "BPD-02": "Z_CSR", "BPD-03": "Z_CSR", "BPD-04": "Z_BILLING", "BPD-05": "Z_COLLECTIONS", "BPD-06": "Z_METERING", "BPD-07": "Z_WATER_QUALITY", "BPD-08": "Z_CSR"}
DATA = {
    "1": "Customer with active contract account and phone number [BP / CA]", "2": "Customer with an open case of the relevant type [BP / case]",
    "3": "New customer data; existing customer [BP]; valid and invalid US addresses", "4": "Vacant premise with installed meter [premise]; vacant premise without meter [premise]; hydrant premise [premise]; occupied premise [CA]",
    "5": "Premise with Sentryx AMI meter (Sentryx link) [device]; non-AMI meter [device]; S/4 leak / implausible-read exception test data", "6": "Contract account with recent invoices [CA]; high-bill account with reading history [CA]",
    "7": "Contract account with open items [CA]; eligible and ineligible accounts [CA]; PCI payment page test card; customer with critical need / medical hold [CA]", "8": "Premise with installed device and open case [premise / case]; Clevest test order",
    "9": "Case needing a letter [case]; SEW / IVR test access", "10": "Account with third-party (HRSD) document [CA]; new-service intake data", "11": "Supervisor with team cases in several statuses",
}


# v1.1: AMI operations run in S/4HANA and Sentryx, outside SvC – these processes are tested as link / status checks only
AMI_OUT = {"5.3": "AMI meter status via the Sentryx link", "5.4": "Reconnection status after payment (S/4)"}


def pn(r):
    return AMI_OUT.get(r) or PROC[r][1]


def role_of(text, bpd):
    for k, v in ROLE_RULES:
        if k.lower() in text.lower() and "solution team" not in text:
            return v
    return OWNER_ROLE[bpd]


def proc_for(ref):
    if ref in PROC:
        return ref
    return next((r for r in PROC if ref in [t.strip() for t in PROC[r][4].split(",")]), None)


def steps_for(at, role):
    aid, b, sid, stype, ref, g, w, t = at
    pr = proc_for(ref)
    rn = ROLE.get(role, role)
    st = [(f"Log on to the UAT system as {role} ({rn})" if role.startswith("Z_") else f"Open the {role}", "Home page / agent desktop is displayed")]
    st.append((f"Prepare test data: {g} – use {DATA[pr.split('.')[0]] if pr else 'the prepared test data'}", "Precondition is met"))
    if pr and pr not in AMI_OUT:
        fl = PF.FLOWS[pr]
        first_s = next((i for i, (l, _) in enumerate(fl) if l == "S"), len(fl))
        lead = [x for l, x in fl[:first_s] if l == "A"][:2] or [x for l, x in fl if l == "A"][:1]
        for s in lead:
            st.append((f"Open / perform: {s}", "Screen and data shown as expected"))
    st.append((f"Execute: {w[0].upper() + w[1:]}", f"{t[0].upper() + t[1:]}"))
    if pr and pr not in AMI_OUT:
        s4 = [s for l, s in PF.FLOWS[pr] if l == "S"][:1]
        if s4:
            st.append((f"Verify the S/4HANA result: {s4[0]}", "Document / data present and consistent with SCv2"))
    st.append(("Check the customer timeline / record and save evidence (screenshot, document number)", "Entry present; evidence attached to the script"))
    return st, pr


def e2e_steps(e):
    parts = [p.strip() for p in e[4].split("→")]
    return [(f"Perform: {p}", "Completed as expected; data passed to the next step") for p in parts[:-1]] + [(f"Perform: {parts[-1]}", "End result reached; all systems consistent")]


def uat_ws(b):
    return next((w for w in WSH if w["cat"] == "UAT sign-off" and b in w["bpds"]), None)


# ================================================================== build
wb = openpyxl.Workbook(); wb.remove(wb.active)
HF, HFONT, BF = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10), Font(name="Segoe UI", size=10)
summary = []
uat_phase = next(p for p in PHASES if p[0].startswith("User acceptance"))
for b, c in CONS.items():
    ats = [a for a in AT if a[1] == b]
    e2es = [e for e in E2E if b in e[2]]
    so = uat_ws(b)
    k = so["sprint"] if so else (20 if b <= "BPD-04" else 21)
    scripts = []
    for i, a in enumerate(ats, start=1):
        s = STORY[a[2]]
        role = role_of(s["text"], b)
        st, pr = steps_for(a, role)
        scripts.append(dict(id=f"UAT-{b[-2:]}-{i:03d}", at=a, story=s, role=role, steps=st, proc=pr,
                            title=(AMI_OUT.get(pr) or PROC[pr][1] if pr else a[4]) + (" (development acceptance)" if a[3] == "Enabler story" else ""),
                            e2e=[e[0] for e in E2E if pr and pr in PF.FLOWS and b in e[2]][:0]))
    procs = list(dict.fromkeys([r.strip() for w_ in WS[b] for r in w_[2].split(",") if r.strip() in PROC] + [s["proc"] for s in scripts if s["proc"]]))
    procs.sort(key=lambda r: [int(x) for x in r.split(".")])
    D = BrandedDoc(f"Newport News Waterworks  |  UAT Test Scripts {b}", f"v1.1  |  {DATE11}")
    D.title(f"UAT Test Scripts – {b} {c[1]}", "SAP Service Cloud V2 and SAP S/4HANA Utilities – user acceptance test",
            "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Version", "Description", "Date", "Author"], [["1.0", "UAT scripts from story acceptance criteria, process flows and E2E scenarios", DATE, "Nammiai"],
                                                          ["1.1", "Scripts on the latest BPD details: Test Strategy v1.2 acceptance criteria and E2E scenarios (AMI outside SvC – Sentryx by link), decisions to verify (Configuration Guide v1.4), case types and master-list developments per BPD", DATE11, "Nammiai"],
                                                          ["1.2", "[Updated after UAT walkthrough]", "[Date]", "[Author]"]], [0.8, 3.6, 1.3, 1.3], size=8)
    D.h("1. Introduction", 1)
    D.body(f"This document holds the user acceptance test scripts for {b} {c[1]}. NNWW testers execute them in UAT to confirm that SAP Service Cloud V2 and SAP S/4HANA Utilities support the signed BPD. Passing all scripts, with no open P1 / P2 defects, is the basis for the {b} acceptance sign-off.")
    D.table(["Item", "Value"], [
        ["BPD / approver", f"{b} {c[1]} · approver {c[3]}" + (f" · co-approver {c[4]}" if c[4] != "—" else "")],
        ["UAT window", f"Sprint {k} ({SP['sweeks'](k)}); sign-off session {so['id'] + ' ' + W['when'](so['week'], so['day']) if so else '[date]'}"],
        ["Scope", f"{len(procs)} processes · {len(scripts)} acceptance scripts ({sum(1 for s in scripts if s['at'][3] == 'User story')} from user stories, {sum(1 for s in scripts if s['at'][3] != 'User story')} development acceptance) · {len(e2es)} end-to-end scenarios"],
        ["Systems", "SAP Service Cloud V2 (UAT tenant), SAP S/4HANA Utilities (QAS), SAP Integration Suite; partner test systems where scenarios need them"],
        ["Data", "Mock 2 data in QAS (reconciled); test data IDs per script filled in by NNWW before execution"],
    ], [1.6, 5.4], size=8)
    D.h("1.1 Processes in scope", 2)
    D.table(["Process", "Name", "Scripts"], [[r, pn(r), sum(1 for s in scripts if s["proc"] == r)] for r in procs], [0.9, 5.2, 0.9], size=7.8)

    D.h("1.2 Decisions to verify", 2)
    D.body("The BPD's proposed decisions (Configuration Guide v1.4) that UAT confirms; each is proven by the scenario or story acceptance test named.")
    D.table(["Decision", "Proposed decision", "Verified in", "OK?"], [[t, AL.relabel(d), ", ".join(DEC_TEST[b][t]), ""] for t, d, _s in AL.BPD_DECISIONS[b]], [1.3, 3.8, 1.4, 0.5], size=7.4)
    cts = [(k, v) for k, v in AL.CASE_TYPES.items() if v[7] == b]
    if cts:
        D.h("1.3 Case types", 2)
        D.table(["Case type", "Name", "Service level", "Routing", "Service unit"], [[k, v[0], v[2], v[3], v[4]] for k, v in cts], [0.9, 2.0, 1.4, 1.5, 1.2], size=7.6)
    devs = [d for d in AL.DEVS if AL.OWNER[d] == b]
    if devs:
        D.h("1.4 Developments (master list)", 2)
        D.table(["ID", "Development", "Need", "Tested in"], [[d, AL.DEVS[d][0], AL.DEVS[d][2], ", ".join(TS["DEV_TEST"][d])] for d in devs], [0.5, 3.0, 2.0, 1.5], size=7.6)
        D.body("Optional and contingent developments are tested only once agreed under the SOW; otherwise the no-development fallback is accepted in UAT.")

    D.h("2. Entry and Exit Criteria", 1)
    D.table(["Criteria", "Definition"], [["Entry", uat_phase[5]], ["Exit", uat_phase[6]], ["Scope", uat_phase[1]]], [1.2, 5.8], size=8)
    D.table(["Severity", "Definition", "Resolution target"], [list(s) for s in SEV], [1.2, 3.8, 2.0], size=7.8)

    D.h("3. Testers, Roles and Test Data", 1)
    roles = sorted({s["role"] for s in scripts})
    D.table(["Role", "Name", "Tester (NNWW)", "Test user"], [[r, ROLE.get(r, "—"), "[name]", "[user ID]"] for r in roles], [1.8, 2.6, 1.6, 1.0], size=7.8)
    D.table(["Area", "Test data needed", "Test data IDs (NNWW)"], [[f"{ch} {CH.get(ch, '')}", DATA[ch], "[ ]"]
                                                                 for ch in sorted({r.split('.')[0] for r in procs}, key=int)], [1.6, 4.0, 1.4], size=7.8)

    D.h("4. Script Overview", 1)
    D.table(["Script", "Process", "Story", "Title", "Role", "Priority"],
            [[s["id"], s["proc"] or "—", s["story"]["id"], (pn(s["proc"]).split(" (")[0] if s["proc"] else s["at"][4]) + (" (dev.)" if s["at"][3] != "User story" else ""), s["role"], "High" if s["at"][3] == "User story" else "Medium"] for s in scripts],
            [1.0, 0.6, 0.9, 2.8, 1.1, 0.6], size=7.0)

    D.h("5. Test Scripts", 1)
    for s in scripts:
        a = s["at"]
        D.h(f"{s['id']} {s['title']}", 3)
        D.table(["Item", "Detail"], [
            ["Story / criterion", f"{s['story']['id']} – {s['story']['text']}  ({a[0]})"],
            ["Role / process", f"{s['role']} · {s['proc'] + ' ' + pn(s['proc']) if s['proc'] else a[4]}"],
            ["Precondition (Given)", a[5]], ["Test data", DATA[s["proc"].split(".")[0]] if s["proc"] else "[ ]"],
            ["Expected outcome (Then)", a[7]]], [1.5, 5.5], size=7.4)
        D.table(["Step", "Action", "Expected result", "Actual result", "P / F"], [[i + 1, x, y, "", ""] for i, (x, y) in enumerate(s["steps"])],
                [0.4, 2.7, 2.3, 1.1, 0.5], size=7.1)
        D.body("Tester: ____________  Date: ________  Result: Pass / Fail  Defect ID: ________")

    D.h("6. End-to-End Scenarios", 1)
    D.body("Business-flow scripts that cross BPDs; executed in UAT by the testers of the BPDs involved (lead BPD first in the list).")
    for e in e2es:
        D.h(f"{e[0]} {e[1]}", 3)
        D.table(["Item", "Detail"], [["BPDs / systems", f"{e[2]} · {e[3]}"], ["Priority", e[5]], ["Flow", e[4]]], [1.5, 5.5], size=7.4)
        D.table(["Step", "Action", "Expected result", "Actual result", "P / F"], [[i + 1, x, y, "", ""] for i, (x, y) in enumerate(e2e_steps(e))], [0.4, 2.9, 2.1, 1.1, 0.5], size=7.1)

    D.h("7. Execution Summary and Defects", 1)
    D.table(["Measure", "Result"], [["Scripts executed", f"[ ] / {len(scripts) + len(e2es)}"], ["Passed", "[ ]"], ["Failed", "[ ]"], ["Blocked", "[ ]"],
                                    ["Open defects P1 / P2", "[ ]"], ["Open defects P3 / P4 (with workaround)", "[ ]"]], [3.5, 3.5], size=8)
    D.table(["Defect ID", "Script", "Severity", "Description", "Status"], [["", "", "", "", ""] for _ in range(6)], [0.9, 1.1, 0.8, 3.2, 1.0], size=8)
    D.h("8. Acceptance Sign-off", 1)
    D.table(["Role", "Name", "Decision", "Signature", "Date"], [[f"Approver – {c[3]}", "", "Accept / conditional / reject", "", ""]] +
            ([[f"Co-approver – {c[4]}", "", "", "", ""]] if c[4] != "—" else []) + [["NNWW test lead", "", "", "", ""], ["Nammiai test lead", "", "", "", ""]], [2.0, 1.4, 1.6, 1.2, 0.8], size=8)
    fname = f"UAT Test Scripts {b} {c[1].replace('/', '-')} v1.1.docx"
    D.save(os.path.join(OUTDIR, fname))
    summary.append([b, c[1], f"S{k}", len(procs), len(scripts), len(e2es), sum(len(s["steps"]) for s in scripts) + sum(len(e2e_steps(e)) for e in e2es), fname])

    ws = wb.create_sheet(b)
    hdr = ["Script", "Process", "Story", "Title", "Role", "Step", "Action", "Expected result", "Tester", "Date", "Actual result", "Status", "Defect ID"]
    for j, (h, wd) in enumerate(zip(hdr, [13, 8, 11, 34, 14, 6, 60, 50, 14, 11, 36, 11, 11]), start=1):
        cc = ws.cell(row=1, column=j, value=h); cc.fill, cc.font = HF, HFONT
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = wd
    rows = [[s["id"], s["proc"] or "", s["story"]["id"], s["title"], s["role"], i + 1, x, y, "", "", "", "Not run", ""] for s in scripts for i, (x, y) in enumerate(s["steps"])]
    rows += [[e[0], "", "", e[1], "", i + 1, x, y, "", "", "", "Not run", ""] for e in e2es for i, (x, y) in enumerate(e2e_steps(e))]
    for i, r in enumerate(rows, start=2):
        for j, v in enumerate(r, start=1):
            cc = ws.cell(row=i, column=j, value=v); cc.font = BF; cc.alignment = Alignment(wrap_text=True, vertical="top")
    dv = openpyxl.worksheet.datavalidation.DataValidation(type="list", formula1='"Not run,Passed,Failed,Blocked"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"L2:L{len(rows) + 1}")
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:M{len(rows) + 1}"

ws0 = wb.create_sheet("Summary", 0)
hdr = ["BPD", "Name", "UAT sprint", "Processes", "Scripts", "E2E scenarios", "Steps", "Document", "Passed", "Failed", "Not run"]
for j, (h, wd) in enumerate(zip(hdr, [9, 44, 10, 10, 9, 12, 8, 70, 9, 9, 9]), start=1):
    cc = ws0.cell(row=1, column=j, value=h); cc.fill, cc.font = HF, HFONT
    ws0.column_dimensions[openpyxl.utils.get_column_letter(j)].width = wd
for i, r in enumerate(summary, start=2):
    for j, v in enumerate(r, start=1):
        ws0.cell(row=i, column=j, value=v).font = BF
    for j, st in ((9, "Passed"), (10, "Failed"), (11, "Not run")):
        ws0.cell(row=i, column=j, value=f'=COUNTIF(\'{r[0]}\'!L:L,"{st}")').font = BF
wb.save(OUT_X)
print(OUTDIR); [print(s) for s in summary]
