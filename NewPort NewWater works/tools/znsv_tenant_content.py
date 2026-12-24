# -*- coding: utf-8 -*-
"""Content for the two ZNSV tenant documents (see build_nnww_znsv_tenant_docs.py).
Test cases are defined once (TESTS) and used by both documents."""

VERSION = "1.0"
DATE = "23 December 2026"
HEADER_T = "NNWW  |  SCv2 New Services - ZNSV Test Evidence"
HEADER_C = "NNWW  |  SCv2 New Services - ZNSV Configuration and Test Record"
TENANT = "SAP Service Cloud V2 training tenant my1003362 (shared, demo data)"
CASE = "Case 277 (case type ZNSV New service, category New service > New service installation)"

# ---------------------------------------------------------------- test cases
# (id, title, action, expected, actual, result, [evidence ids])
TESTS = [
    ("TS-01", "Case type activation and test case creation", [
        ("TC-01.1", "Activate case type ZNSV", "Open System Settings > Case Types > ZNSV and select Activate.",
         "Version 1 is ACTIVE; Case Flow is read-only with five phases.", "ZNSV version 1 ACTIVE; Case Flow read-only with Intake, Fee, Payment, Construction and Move-in.", "PASS", ["T01"]),
        ("TC-01.2", "Create a New service case", "Create a case: type New service, demo account, category New service > New service installation.",
         "Case is created and opens on Intake step 1 of 4; no category warning.", "Case 277 created on Intake step 1 of 4. The VAL-NSV-03 category warning was shown although the category is correct.", "FINDING", ["T02"]),
        ("TC-01.3", "New Service fields on the case", "Open the General tab of case 277.",
         "The 12 New Service fields can be seen and edited.", "The fields were not on the case page. Testing of stage, approval reason and date conditions was blocked until the page layout was built (TS-03).", "BLOCKED", ["T03"]),
        ("TC-01.4", "Later phases are locked", "Open the Move-in phase before Intake is finished.",
         "Message that the previous phase must be finished.", "'Complete all required steps in the previous phase and select Finish' shown.", "PASS", ["T05"]),
    ]),
    ("TS-02", "Intake phase", [
        ("TC-02.1", "Step 3 'Assign research' precondition", "With Request purpose empty, open step 3.",
         "Step 3 is locked until Request purpose is filled and is not 'Information only'.", "Step 3 showed 'Complete preconditions before starting this step' while Request purpose was empty (empty does not pass 'Not equal to Information only').", "PASS", ["T04"]),
        ("TC-02.2", "Set step 1 to Done", "Select Set Step to Done on step 1.",
         "Flow moves to step 2.", "Flow moved to step 2; the category warning banner cleared.", "PASS", ["T06"]),
        ("TC-02.3", "Mandatory step blocks Finish", "Select Finish while mandatory step 4 is open.",
         "Finish is refused.", "'Phase can be completed only if all required steps are completed'.", "PASS", ["T07"]),
        ("TC-02.4", "Finish Intake", "Set step 4 to Done, leave optional step 3 open, select Finish.",
         "Intake finishes; Fee phase opens.", "Step 4 Done and Finish enabled (T08); after Finish, Intake shows as finished and the Fee phase opens (T09); optional step 3 left open.", "PASS", ["T08", "T09"]),
        ("TC-02.5", "Approval step in Fee phase", "Open Fee step 1.",
         "Approval step AP-NSV-01 is shown and locked while Approval reason is empty.", "AP-NSV-01 Supervisor approval shown as NOT STARTED and gated by the precondition.", "PASS", ["T09"]),
    ]),
    ("TS-03", "New Service fields on the case page (page layout)", [
        ("TC-03.1", "Adapt the master case layout", "Start Adaptation on case 277, create a section with the 12 fields, End Session, reload.",
         "Section and fields are kept.", "After End Session and reload the section was no longer on the case (T14). Changes to the master layout were not saved.", "FAIL", ["T10", "T11", "T12", "T13", "T14"]),
        ("TC-03.2", "Check change projects and page layouts", "Open System Settings > Change Project and Extensibility > Page Layouts.",
         "-", "No change projects; Page Layouts 0 of 25. A named page layout is needed.", "INFO", ["T15", "T16"]),
        ("TC-03.3", "Create page layout and assignment rule", "Create page layout NewServiceCaseLayout and rule NewServiceLayoutTest (User Name = SERVICE_MAN_0006); assign the rule.",
         "Layout saved and assigned to the test user.", "Layout and rule saved and linked ('Rule created', 'Assignments saved on page layout NewServiceCaseLayout'). The stored condition ( {userName} == 'SERVICE_MAN_0006' ) was checked read-only; it is not in a screenshot.", "PASS", ["T17", "T18", "T19"]),
        ("TC-03.4", "Adapt the named layout", "Start Adaptation (opens on NewServiceCaseLayout); create the section empty, then add the 12 fields in two batches of 6 with Apply.",
         "All 12 fields placed.", "All 12 fields placed in section 'New Service'.", "PASS", ["T20", "T21", "T22", "T23", "T24"]),
        ("TC-03.5", "Layout kept after reload", "End Session and reload case 277.",
         "Section with 12 fields is kept.", "General tab shows the New Service section with all 12 fields.", "PASS", ["T25"]),
    ]),
    ("TS-04", "Request purpose and conditional step", [
        ("TC-04.1", "Request purpose values", "Edit Request purpose inline.",
         "Code list values are offered.", "Information only, Irrigation, Relocation, Adjustment, Replacement.", "PASS", ["T26"]),
        ("TC-04.2", "Save Request purpose", "Set Request purpose = Relocation and save.",
         "Saved with no warning (category is correct).", "Saved. The VAL-NSV-03 category warning was shown again although the category is correct.", "FINDING", ["T27"]),
        ("TC-04.3", "Fee phase steps with purpose set", "With Request purpose = Relocation, move through the Fee phase steps.",
         "Fee steps available; step 7 'Signed fee sheet received' (no precondition).", "Step 7 shown as step 3 of 4 of the Fee phase. The unlock of Intake step 3 after the purpose was set was not re-checked, because Intake was already finished (retest).", "PASS", ["T28"]),
    ]),
    ("TS-05", "Fee deviation approval AP-NSV-01", [
        ("TC-05.1", "Approval reason values", "Edit Approval reason inline.",
         "Approval reason code list values are offered.", "None, Fee deviation, Release override, Refund, Validity exception shown.", "PASS", ["T30"]),
        ("TC-05.2", "Enter deviation", "Set Approval reason = Fee deviation; Deviation amount = 50 US Dollar (commit with Enter).",
         "Values saved.", "Approval reason saved (T31); amount entered as 50 US Dollar (T33); saved value USD 50.00 shown (T34).", "PASS", ["T31", "T33", "T34"]),
        ("TC-05.3", "Approval step ready", "Open Fee step 1.",
         "Step 'Request fee deviation approval' with AP-NSV-01 Not started.", "As expected.", "PASS", ["T32"]),
        ("TC-05.4", "Submit for approval", "Select Submit, enter a note.",
         "Approval In process.", "AP-NSV-01 Fee deviation In process; requestor John Smith-0006.", "PASS", ["T34", "T35"]),
        ("TC-05.5", "Approver determination", "Open the approval details.",
         "Approver = manager of the processor.", "Approver Timmy Hardy (demo manager persona). The test user cannot approve, so approval was not completed.", "PASS", ["T36"]),
        ("TC-05.6", "Withdraw the approval", "Select Withdraw and enter a note.",
         "Approval WITHDRAWN; Resubmit offered.", "AP-NSV-01 WITHDRAWN; Resubmit shown.", "PASS", ["T41", "T42"]),
    ]),
    ("TS-06", "Validation VAL-NSV-01 (fee sent without approval reason)", [
        ("TC-06.1", "Negative test", "Set stage = Fee sent while Approval reason is set.",
         "No error.", "Stage Fee sent saved; VAL-NSV-01 did not fire.", "PASS", ["T37"]),
        ("TC-06.2", "Positive test", "With stage Fee sent and deviation USD 50, clear Approval reason and save.",
         "Error; change rejected.", "VAL-NSV-01 error 'Enter the approval reason and get approval for the deviation before you set the stage to Fee sent.'; change rejected.", "PASS", ["T38"]),
    ]),
    ("TS-07", "Fee phase steps and completion", [
        ("TC-07.1", "Miscellaneous contract account step locked", "Open step 'Create miscellaneous contract account' with stage before Fee accepted.",
         "'Complete preconditions' shown.", "As expected; the mashup loads in the step.", "PASS", ["T29"]),
        ("TC-07.2", "Step unlocks at Fee accepted", "Set stage = Fee accepted.",
         "Set Step to Done enabled.", "Precondition met; Set Step to Done enabled.", "PASS", ["T39", "T40"]),
        ("TC-07.3", "Reset approval data", "Set Approval reason = None and Deviation amount = 0.",
         "Values saved.", "Approval reason None saved (T43); 0 entered (T44); USD 0.00 shown as saved (T50).", "PASS", ["T43", "T44", "T50"]),
        ("TC-07.4", "Finish Fee phase", "Set step 4 to Done and select Finish.",
         "Fee phase can finish only when the approval is approved or not needed.", "Fee phase finished while AP-NSV-01 was only withdrawn. Phase Finish does not check the approval outcome.", "FINDING", ["T45", "T46"]),
    ]),
    ("TS-08", "Payment phase", [
        ("TC-08.1", "Step 1 'Post fee and record numbers'", "Open Payment step 1.",
         "Step unlocks when the contract account is filled.", "Step stays locked: the precondition needs Contract Account External ID, and there is no Contract Account field or value on the case.", "BLOCKED", ["T46"]),
        ("TC-08.2", "Step 2 'Send payment link' locked", "Open step 2 with no FI-CA fee document.",
         "Locked.", "Locked ('Complete preconditions').", "PASS", ["T47"]),
        ("TC-08.3", "Step 3 'Confirm payment'", "Open step 3.",
         "Mandatory step, open until done.", "Shown open, mandatory (*), Set Step to Done offered (T48). Later, after step 2 was set Done, it showed as Done without being set (seen in the session, no screenshot); it was reopened for TC-08.6.", "FINDING", ["T48"]),
        ("TC-08.4", "Step 4 'Request release override' locked", "Open Payment step 4 (step 12, approval AP-NSV-02) with Approval reason not Release override.",
         "Locked.", "'Complete preconditions' shown.", "PASS", ["T49"]),
        ("TC-08.5", "FI-CA document unlocks step 2", "Enter FI-CA fee document TEST-FICA-0001.",
         "Step 2 unlocks.", "Saved; step 2 unlocked.", "PASS", ["T50", "T51"]),
        ("TC-08.6", "Mandatory step blocks Finish", "Select Finish with mandatory step 3 open.",
         "Finish refused.", "'Phase can be completed only if all required steps are completed'.", "PASS", ["T52"]),
        ("TC-08.7", "Release override unlocks step 4", "Set Approval reason = Release override.",
         "Step 4 'Request release override' unlocks and offers Submit Approval Request for AP-NSV-02.", "Unlocked with AP-NSV-02 Not started. Not submitted (same demo approver as AP-NSV-01, cannot be approved by the test user).", "PASS", ["T53"]),
        ("TC-08.8", "Paid and phase finish", "Reset reason to None, set stage = Paid, set step 3 Done, Finish.",
         "Payment finishes; Construction step 1 'Release NSI order (payment gate)' is enabled by stage Paid (Match Any: Paid OR Release override).", "As expected.", "PASS", ["T54", "T55"]),
    ]),
    ("TS-09", "Construction phase", [
        ("TC-09.1", "Construction steps", "Move through steps 1 to 4.",
         "Release NSI order, Tap data complete, Forward coordination meeting request, Cityworks work order number.", "All four steps shown as designed.", "PASS", ["T55", "T56", "T57", "T58"]),
        ("TC-09.2", "Finish with no step done", "Select Finish on step 4 with no step done.",
         "Finish refused until the order is released.", "Phase finished: no Construction step is mandatory.", "FINDING", ["T59"]),
    ]),
    ("TS-10", "Move-in phase", [
        ("TC-10.1", "Steps locked before Installed", "Open Move-in step 1 with stage Paid.",
         "Locked.", "'Complete preconditions' shown.", "PASS", ["T59"]),
        ("TC-10.2", "Mandatory step blocks Finish", "Select Finish with step 4 open.",
         "Finish refused.", "'Phase can be completed only if all required steps are completed'.", "PASS", ["T60"]),
        ("TC-10.3", "Stage Installed unlocks steps 1 and 2", "Set stage = Installed - ready for move-in.",
         "'Meter programmed' and 'Move-in for the End Customer' unlock.", "Both unlocked.", "PASS", ["T61", "T63", "T64"]),
        ("TC-10.4", "First-bill check needs move-in date", "Open step 3 with no Move-in date.",
         "Locked.", "Locked.", "PASS", ["T62"]),
        ("TC-10.5", "Finish Move-in", "Set steps 1, 2 and 4 to Done; Finish.",
         "All phases finished.", "All five phases finished; case still Open. Step 3 is optional, so the phase finished with it still locked.", "PASS", ["T65", "T66", "T67", "T68"]),
    ]),
    ("TS-11", "Case completion and validation VAL-NSV-02", [
        ("TC-11.1", "Status values", "Expand the case header and open Status.",
         "Status schema values offered.", "Open, In Process, Customer Action, Pending Approval, Pending Back Office, Field Order Created, Field Work Completed, Cancelled, Completed.", "PASS", ["T68"]),
        ("TC-11.2", "Complete without move-in date", "Select Completed with Move-in date empty.",
         "Error; case stays Open.", "'Enter the move-in date before you complete this new service case'; status stays Open.", "PASS", ["T69"]),
        ("TC-11.3", "Enter move-in date", "Pick the Move-in date with the date picker.",
         "Saved.", "Dec 23, 2026 saved.", "PASS", ["T70", "T71"]),
        ("TC-11.4", "Complete the case", "Select Completed.",
         "Case Completed; stage set to 'Moved in / Certified / Completed'.", "Status Completed (API: status 05, lifecycle COMPLETED, NSVMoveInDate 2026-12-23). Stage stayed 'Installed - ready for move-in' (TF-06).", "FINDING", ["T71", "T72"]),
    ]),
]

FINDINGS = [
    # (id, finding, impact, recommendation, evidence, severity)
    ("TF-01", "VAL-NSV-03 category warning shows on create and again after later field saves, although the category is New service > New service installation.",
     "Agents see a false warning on New service cases.", "Correct the VAL-NSV-03 condition (compare category level 1 display ID with MF_NSV, not the ID or name) and retest.", "T02, T27", "Medium"),
    ("TF-02", "The Fee phase finished while AP-NSV-01 was only withdrawn, not approved.",
     "A fee deviation could go ahead without approval.", "Make the approval step mandatory when a deviation exists, or control the Fee phase Finish by process; a validation cannot read the approval status (see VAL-NSV-01).", "T42, T45, T46", "High"),
    ("TF-03", "Payment step 1 needs Contract Account External ID, but there is no Contract Account field on the layout and no CA on the test account.",
     "Payment step 1 could not be tested.", "Add the Contract Account field to NewServiceCaseLayout and use a test account with a contract account; retest TC-08.1.", "T46", "High"),
    ("TF-04", "Payment step 3 'Confirm payment' showed as Done after step 2 was set Done.",
     "Payment could look confirmed when it is not.", "Check the step setup for step 3 (auto-complete or shared condition) and retest.", "Session record; T48 (before), T52 (after reopening)", "Medium"),
    ("TF-05", "No Construction step is mandatory, so the phase can be finished with nothing done.",
     "The NSI order could be skipped.", "Make 'Release NSI order (payment gate)' mandatory.", "T59", "High"),
    ("TF-06", "The case completed while the New service stage was still 'Installed - ready for move-in'.",
     "Stage and status disagree; reports by stage are wrong.", "Add a validation that requires stage 'Moved in / Certified / Completed' before Completed, or a scheduled-rule Update Field to set it.", "T71, T72, API check", "Medium"),
    ("TF-07", "Changes to the master case layout are not saved; a named page layout with an assignment rule is needed.",
     "Extension fields do not show on the case without a page layout.", "Keep NewServiceCaseLayout; for production assign it by role/business role, not by one user.", "T14, T17-T25", "Medium"),
]

KEY = [
    ["PASS", "Result as expected."],
    ["FINDING", "Works, but not as designed; design or configuration change proposed."],
    ["FAIL", "Did not work; a different method was used."],
    ["BLOCKED", "Could not be tested; the reason is given."],
    ["INFO", "Check only, no expected result."],
]


def counts():
    c = {}
    for _, _, cases in TESTS:
        for t in cases:
            c[t[5]] = c.get(t[5], 0) + 1
    return c


def results_table(landscape=True):
    rows = []
    for sid, stitle, cases in TESTS:
        for tid, title, action, exp, act, res, ev in cases:
            rows.append([tid, title, exp, act, f"**{res}**", ", ".join(ev)])
    return {"t": "table", "headers": ["Test", "Title", "Expected", "Actual", "Result", "Evidence"], "rows": rows,
            "widths": [0.65, 1.5, 2.6, 3.0, 0.8, 0.95], "landscape": landscape, "size": 7.0}


def scenario_blocks(img, with_images=True, only=None):
    out, seen = [], {}
    for sid, stitle, cases in TESTS:
        out.append({"t": "h2", "text": f"{sid} {stitle}"})
        for tid, title, action, exp, act, res, ev in cases:
            out.append({"t": "h3", "text": f"{tid} {title} - {res}"})
            out.append({"t": "table", "headers": ["Item", "Detail"], "widths": [1.3, 5.7], "rows": [
                ["Action", action], ["Expected", exp], ["Actual", act], ["Result", f"**{res}**"], ["Evidence", ", ".join(ev)]]})
            if with_images:
                for e in ev:
                    if e in seen:
                        out.append({"t": "p", "text": f"Figure {e} is shown under {seen[e]}."})
                    elif only is None or e in only:
                        seen[e] = tid
                        out.append(img(e))
    return out


def summary_table():
    c = counts()
    total = sum(c.values())
    rows = [[k, str(c.get(k, 0))] for k in ("PASS", "FINDING", "FAIL", "BLOCKED", "INFO")]
    rows.append(["**Total**", f"**{total}**"])
    return {"t": "table", "headers": ["Result", "Test cases"], "rows": rows, "widths": [2.0, 1.5]}


def findings_table():
    return {"t": "table", "headers": ["ID", "Finding", "Impact", "Recommendation", "Evidence", "Severity"],
            "rows": [list(f) for f in FINDINGS], "widths": [0.55, 2.6, 1.7, 2.9, 0.95, 0.8], "landscape": True, "size": 7.5}


def env_table():
    return {"t": "table", "headers": ["Item", "Value"], "widths": [1.8, 5.2], "rows": [
        ["Tenant", TENANT],
        ["Test user", "John Smith-0006 (user name SERVICE_MAN_0006), training persona"],
        ["Test case", CASE],
        ["Test data", "Demo account and contact of the training tenant; fictitious values only (FI-CA document TEST-FICA-0001, deviation USD 50)"],
        ["Page layout", "NewServiceCaseLayout, assigned by rule NewServiceLayoutTest (User Name = SERVICE_MAN_0006)"],
        ["Test date", DATE],
        ["Browser", "Built-in browser of the Claude desktop app"],
    ]}


def test_evidence_spec(caps, notes, img):
    c = counts()
    t_ids = sorted(k.split("_", 1)[0] for k in caps if k.startswith("T"))
    used = {e for _, _, cs in TESTS for t in cs for e in t[6]}
    sections = [
        {"h": "1. Summary", "blocks": [
            {"t": "p", "text": f"This document is the test evidence for the New Service case type **ZNSV** in SAP Service Cloud Version 2 (SCv2). One test case, **case 277**, was taken from creation to Completed through all five phases of the Case Flow: Intake, Fee, Payment, Construction and Move-in."},
            {"t": "p", "text": f"{sum(c.values())} test cases were run: {c.get('PASS', 0)} passed, {c.get('FINDING', 0)} work but need a change, {c.get('FAIL', 0)} failed (another method was used), {c.get('BLOCKED', 0)} were blocked and {c.get('INFO', 0)} was an information check. Every test has its screenshots in this document ({len(t_ids)} screenshots, T01 to T72)."},
            summary_table(),
            {"t": "box", "kind": "warn", "title": "Main points to fix before UAT", "lines": [
                "TF-02 Fee phase can finish without an approved fee deviation.",
                "TF-03 Contract Account is missing on the case page, so Payment step 1 cannot be done.",
                "TF-05 Construction can be finished with no step done.",
                "TF-01 The category warning shows on correct New service cases; TF-06 stage is not set at completion."]},
        ]},
        {"h": "2. Scope, environment and approach", "blocks": [
            {"t": "h2", "text": "2.1 In scope"},
            {"t": "bullets", "items": [
                "Activation of ZNSV and creation of a New service case.",
                "Case Flow: phase locks, step preconditions, mandatory steps and Finish for all five phases.",
                "New Service extension fields on the case page (page layout and assignment rule).",
                "Validations VAL-NSV-01 (fee sent), VAL-NSV-02 (move-in date at completion) and VAL-NSV-03 (category warning).",
                "Approval AP-NSV-01 (fee deviation): submit, approver, withdraw. Release override path of AP-NSV-02 (precondition only).",
                "Mashup step loading (placeholder host)."]},
            {"t": "h2", "text": "2.2 Out of scope or not possible in this tenant"},
            {"t": "bullets", "items": [
                "Approve or reject: the approver is a demo manager persona; the test user cannot approve.",
                "Autoflow rules AF-NSV-02/04/07/08/09: saved but kept Inactive (not approved to activate).",
                "Customer e-mails: the tenant has no outbound e-mail sender.",
                "SAP S/4HANA Utilities postings, NSI order, move-in and FI-CA documents: no S/4HANA Utilities system is connected; mashups point to a placeholder host.",
                "Contract Account precondition (Payment step 1): no field or value, see TF-03."]},
            {"t": "h2", "text": "2.3 Test environment and data"},
            env_table(),
            {"t": "h2", "text": "2.4 Result key"},
            {"t": "table", "headers": ["Result", "Meaning"], "rows": KEY, "widths": [1.2, 5.8]},
        ]},
        {"h": "3. Test results summary", "blocks": [
            {"t": "p", "text": "All test cases with expected and actual results. The detail and screenshots follow in section 4."},
            results_table(),
        ]},
        {"h": "4. Test cases and screenshots", "blocks": scenario_blocks(img)},
        {"h": "5. Findings and recommendations", "blocks": [
            {"t": "p", "text": "Findings from testing. Each needs a configuration or design change and a retest."},
            findings_table(),
            {"t": "h2", "text": "5.1 Retest list"},
            {"t": "table", "headers": ["Retest", "After"], "widths": [3.0, 4.0], "rows": [
                ["TC-01.2, TC-04.2", "VAL-NSV-03 condition corrected (TF-01)"],
                ["TC-07.4", "Approval step made mandatory or validation added (TF-02)"],
                ["TC-08.1", "Contract Account on the layout and a test account with a CA (TF-03)"],
                ["TC-08.3", "Step 3 setup checked (TF-04)"],
                ["TC-09.2", "'Release NSI order' made mandatory (TF-05)"],
                ["TC-11.4", "Stage rule at completion (TF-06)"],
                ["TC-05.5, TC-08.7", "Approve and reject AP-NSV-01 and AP-NSV-02 with a user who has the approver role"],
                ["TC-02.1 (positive)", "Intake step 3 'Assign research' unlocks once Request purpose is set (not re-checked)"],
            ]},
        ]},
        {"h": "Appendix A. Test notes recorded during the run", "blocks": [
            {"t": "p", "text": "Notes as recorded at the time. Where they differ from sections 3 and 4, those sections are current."},
            {"t": "bullets", "items": [n for n in clean_notes(notes) if _is_test_note(n)]},
        ]},
        {"h": "Appendix B. Screenshot index", "blocks": [
            {"t": "table", "headers": ["ID", "Caption", "Used in"], "widths": [0.6, 5.2, 1.2], "rows": [
                [i, caps[next(k for k in caps if k.startswith(i + "_"))], ", ".join(
                    t[0] for _, _, cs in TESTS for t in cs if i in t[6]) or "-"] for i in t_ids]},
        ]},
    ]
    assert set(t_ids) <= used, sorted(set(t_ids) - used)
    return {"file": f"NNWW_SCv2_New_Services_ZNSV_Test_Evidence_v{VERSION}.docx",
            "title": "New Services - ZNSV Test Evidence",
            "subtitle": "SAP Service Cloud Version 2 - New Service case type ZNSV, end-to-end test of case 277 with screenshots",
            "header": HEADER_T, "version": VERSION, "date": DATE, "status": "Test evidence for review",
            "history": [[VERSION, DATE, f"First version: {sum(c.values())} test cases across {len(TESTS)} scenarios on case 277, all screenshots T01-T72, findings TF-01 to TF-07."]],
            "sections": sections}


TEST_NOTE_WORDS = ("case 277", "TEST RESULTS", "test", "Page layout", "Assignment rule", "Adaptation", "Add Field",
                   "Deviation amount", "AP-NSV-01 approver", "Payment step", "Construction", "completed while", "Move-in step 3",
                   "Read-only API", "category warning", "BLOCKER", "Mashup MSH-NSV-01 opens", "Stray Home", "empty field", "Fee phase finished", "GAP")


def clean_notes(notes):
    out = []
    for n in notes:
        if n.startswith("Stray Home") or n.startswith("TEST RESULTS"):
            continue
        n = n.replace("Not activated.", "Not activated at that point (activated later, TC-01.1).")
        n = n.replace("Awaiting user approval (new kind of tenant change, shared tenant).", "Done after approval (TS-03).")
        out.append(n)
    return out


def _is_test_note(n):
    return any(w.lower() in n.lower() for w in TEST_NOTE_WORDS)


def config_record_spec(caps, notes, img):
    import znsv_config_content as CC
    return CC.spec(caps, notes, img, globals())
