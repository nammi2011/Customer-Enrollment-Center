# -*- coding: utf-8 -*-
"""Facts of the ZNSV tenant build (training tenant my1003362), as performed and evidenced on 23 December 2026.
Source: session record, evidence log C05-C68 / F01-F12 / T01-T72, design 01_solution_design.json."""

SEQUENCE = [
    ["1", "Party schema", "ZP 'Case parties' (copy of CASE): only Account mandatory", "Saved", "3.1"],
    ["2", "Status", "Z5 Field Work Completed (from ZADJ), YB, YC, YD, Z8", "Saved", "3.2"],
    ["3", "Status schema", "YF 'New Services - design ZF', 10 statuses", "Saved", "3.2"],
    ["4", "Service catalog", "UC_MF 'Metering & Field' with MF_NSV and 8 sub-categories; Used With = Case", "Active", "3.3"],
    ["5", "Case type", "ZNSV 'New service' copied from INQY (draft)", "Draft", "3.4"],
    ["6", "Extension fields", "12 Case fields NSV* (11 core + FI-CA fee document)", "Created", "3.5"],
    ["7", "Validations", "VAL-NSV-01, 02, 03", "Active", "4"],
    ["8", "Determinations", "DET-NSV-01, 02 tried; tenant does not allow them", "Not saved", "4.2"],
    ["9", "Autoflow", "AF-NSV-02, 04, 07, 08 (scheduled), 09", "Inactive", "5"],
    ["10", "E-mail templates", "Six NSV Autoflow Response Templates", "Saved", "6"],
    ["11", "Approvals", "AP-NSV-01 to 05 (IDs 17, 13, 22, 18, 14)", "Active", "7"],
    ["12", "Mashups", "MSH-NSV-01, 03, 04, 05 (CM5011-CM5014)", "Active", "8"],
    ["13", "Case Flow", "5 phases, 20 of 21 steps", "Built", "9"],
    ["14", "Activation", "ZNSV version 1", "Active", "10"],
    ["15", "Page layout", "NewServiceCaseLayout + rule NewServiceLayoutTest; section 'New Service' with 12 fields", "Active", "10"],
    ["16", "Testing", "Case 277 end to end", "Done", "11"],
    ["17", "Version 2", "ZNSV v2 draft with fixes for TF-02, TF-05, TF-06; VAL-NSV-03 operator fixed live (TF-01)", "Draft / live", "13"],
    ["18", "E-mail channel", "Inbound channel 'New Services' with Case Type ZNSV; builder e-mail created case 278 (24 Dec 2026)", "Active", "14"],
]

NOT_BUILT = [
    "Determinations DET-NSV-01 (fee dates +30/+14/+21 days) and DET-NSV-02 (stage RCV on create): no add-days function; a code field cannot be set to a fixed value. Stage and fee dates are set by hand.",
    "Customer e-mail rules AF-NSV-01, 03, 05 and the e-mail parts of AF-NSV-04/07: the tenant has no outbound e-mail sender. AF-NSV-06: no category filter in autoflow.",
    "Activation of autoflow rules 173, 174, 175, 178, 183: not approved.",
    "Second approvers (Accounting, CS supervisor) and AP-NSV-01 step 2: no such users in the training tenant; thresholds open with Finance.",
    "Mashups MSH-NSV-02, 06, 07: launchpad intent or URL not known.",
    "Case Flow step 21 (case complete notification autoflow): needs AF-NSV-05 active.",
    "16 of the 28 designed fields (e.g. Contract account, Premise, Installation, S/4 order number, Jurisdiction, Meter size, Cityworks work order) and party role Z05 End Customer: deferred (core fields only).",
    "Determination DET-NSV-03 (Stage changed on = today): not built; depends on OD-NSV-37.",
    "VAL-NSV-02 second part (Cancelled needs stage CAN): code fields offer only Equals, so 'stage is not CAN' cannot be written.",
    "Optional scheduled autoflows AF-NSV-10 to 13: not attempted.",
    "Category MF_NSV_TAP: skipped by decision OD-NSV-03 (handled as steps inside the case).",
]

LESSONS = [
    "Typed or pasted text in some tenant inputs does not commit; type key by key, press Enter, then click an empty area before Save (status codes, assignment rule values, amount fields).",
    "Status code Z8 was first stored as 'Z'; check every code after save.",
    "While a case type is a draft, rule editors offer it only with 'Show Inactive Codelist' switched on.",
    "Extension fields count against a limit of 150 Case custom fields and cannot be deleted; they are shared by all case types.",
    "New Case Flow phases can only be added at the end; deleting a step asks for no confirmation.",
    "Typed dates in step conditions are not parsed; use the date picker.",
    "Approval processes save straight to Active; build them only when the conditions are final.",
    "Mashup saves can create a duplicate binding row; reopen and remove it after every save.",
    "Adaptation of the master case layout is not kept; use a named page layout with an assignment rule. Create sections empty, then add fields in batches.",
    "Page layout names allow no spaces or special characters.",
]

FIELDS = [
    ["NSVStage", "New service stage", "Code", "RCV Received, RES Researching, FSN Fee sent, FAC Fee accepted, AWP Awaiting payment, PAD Paid, CON In construction, INS Installed - ready for move-in, WCP Work completed, DON Moved in / Certified / Completed, CAN Cancelled"],
    ["NSVPurpose", "Request purpose", "Code", "INFO Information only, IRR Irrigation, REL Relocation, ADJ Adjustment, REPL Replacement"],
    ["NSVApprovalReason", "Approval reason", "Code", "NONE None, FDV Fee deviation, ROV Release override, RFD Refund, VEX Validity exception, DEX Demo exception"],
    ["NSVDeviationAmount", "Deviation amount", "Amount (with currency)", "-"],
    ["NSVFeeAmount", "Fee amount", "Amount (with currency)", "-"],
    ["NSVFeeSheetDate", "Fee sheet date", "Date", "-"],
    ["NSVFeeValidUntil", "Fee valid until", "Date", "-"],
    ["NSVPaymentDue", "Payment due", "Date", "-"],
    ["NSVFeeReminderDate", "Fee reminder date", "Date", "-"],
    ["NSVMoveInDate", "Move-in date", "Date", "-"],
    ["NSVInstallationDate", "Installation date", "Date", "-"],
    ["NSVFICAFeeDoc", "FI-CA fee document", "String, max 20", "-"],
]

FOUNDATION_BLOCKS = [
    {"t": "p", "text": "These objects have no build screenshots in the evidence set apart from F04 (NSVStage code values) and C36 (approval reason codes); the values below are as saved in the tenant and confirmed by the later screenshots and tests (for example T26, T30, T68)."},
    {"t": "h2", "text": "3.1 Party schema ZP"},
    {"t": "numbered", "items": [
        "System Settings > Case > Party Schemas: copy the standard schema CASE with the copy icon (there is no create button); name it ZP 'Case parties'.",
        "Keep the 13 standard roles active, one party each. Make **Account** the only mandatory role; the other 12 are optional.",
        "Save ('Changes to the party schema saved')."]},
    {"t": "box", "kind": "info", "title": "Not built", "lines": ["Party role Z05 'New Service Customer' (End Customer): depends on open point OP-02; the fallback extension field was not built either."]},
    {"t": "h2", "text": "3.2 Status codes and status schema YF"},
    {"t": "p", "text": "Codes Y1-Y3 of the design were already used by other users of the shared tenant, so YB, YC and YD were used instead (approved). Z5 was created earlier for ZADJ and reused."},
    {"t": "table", "headers": ["Tenant code", "Design code", "Description", "Lifecycle", "Assignment"], "widths": [1.0, 1.0, 2.0, 1.4, 1.6], "rows": [
        ["YB", "Z1", "Pending Back Office", "In Process", "Processor action"],
        ["YC", "Z2", "Field Order Created", "In Process", "Processor action"],
        ["YD", "Z3", "Pending Approval", "In Process", "Processor action"],
        ["Z8", "Z8", "Cancelled", "Completed", "Requestor action"],
        ["Z5", "-", "Field Work Completed (reused)", "In Process", "Processor action"],
    ]},
    {"t": "numbered", "items": [
        "System Settings > Case > Statuses: create YB, YC, YD and Z8 with the values above (the tenant went from 33 to 37 codes).",
        "System Settings > Case > Status Schemas: create YF 'New Services - design ZF' with, in order: 01 Open (initial), 02 In Process, 04 Customer Action (names as shown on the case, T68), YD, YB, YC, Z5, Z8, 05 Completed, 06 Closed (not visible).",
        "Save ('Data has been saved'). 05 Completed maps to lifecycle COMPLETED, which VAL-NSV-02 uses."]},
    {"t": "h2", "text": "3.3 Service catalog UC_MF"},
    {"t": "numbered", "items": [
        "System Settings > Service Categories: open catalog UC_MF 'Metering & Field' (draft, built earlier for ZADJ).",
        "Check level 1 MF_NSV 'New service (BPD-10)' and its 8 level 2 categories (table below). MF_NSV_TAP was skipped (OD-NSV-03).",
        "Set **Used With = Case**, save, then Activate ('Catalog activated'). Activation cannot be undone; categories cannot be added later."]},
    {"t": "table", "headers": ["Category ID", "Name"], "widths": [2.2, 4.8], "rows": [
        ["MF_NSV_NSI", "New service installation"], ["MF_NSV_SDF", "System development fee - meter set"],
        ["MF_NSV_ADJ", "Service adjustment"], ["MF_NSV_DEMO", "Demolition"], ["MF_NSV_FLOWTEST", "Flow test (new service)"],
        ["MF_NSV_SPDE", "Sprinkler with detector check"], ["MF_NSV_HYDRANT", "Hydrant meter rental"], ["MF_NSV_OTH", "Other new service"]]},
    {"t": "h2", "text": "3.4 Case type ZNSV (draft)"},
    {"t": "numbered", "items": [
        "System Settings > Case Types: duplicate the active INQY 'Sample Case Type for Invoice Inquiry'.",
        "Enter the header settings below, save and close WITHOUT activating (list showed 'New service - ZNSV DRAFT, v1 - New Services SD v1.0').",
        "The INQY steps stayed in the draft until the Case Flow was rebuilt (section 9)."]},
    {"t": "table", "headers": ["Setting", "Value"], "widths": [2.2, 4.8], "rows": [
        ["Code / description", "ZNSV / New service"], ["Version 1 description", "v1 - New Services SD v1.0"],
        ["Self-Service", "No"], ["Status schema", "YF"], ["Number range", "cxmcase"], ["Party schema", "ZP 'Case parties'"],
        ["Catalog", "UC_MF 'Metering & Field'"], ["Case hierarchy", "On (other features off)"]]},
    {"t": "h2", "text": "3.5 Extension fields (Case)"},
    {"t": "numbered", "items": [
        "Extensibility Administration > Case custom fields (0 of 150 used before the build).",
        "Create the 11 core fields below, then FI-CA fee document as the 12th (usage 12/150). Fields show at once; no publish step.",
        "Check the code values of each code field (11 stage values, 5 purposes, 6 approval reasons)."]},
    {"t": "table", "headers": ["Technical name", "Label", "Type", "Values"], "widths": [1.5, 1.3, 1.1, 3.1], "rows": FIELDS, "size": 7.5},
    {"t": "box", "kind": "warn", "title": "Field notes", "lines": [
        "NSVStage has no default-value setting (F04); field attributes are only Multi Value, Creatable, Updatable, Required.",
        "Not built (deferred): Jurisdiction, Contract account, Premise, Installation, S/4 order number and status, Meter / device number, Meter size, Tap number, Device location, Lot / subdivision, Cityworks work order, Site plan, Easement, Date certification sent, End Customer BP.",
        "The fields reached the case page only through page layout NewServiceCaseLayout (section 10)."]},
]

VALIDATIONS = [
    ["VAL-NSV-01", "NSVValFeeSent", "NSVStage = FSN Fee sent AND Deviation amount > 0.00 AND Approval reason Is Null = True (Forms)", "Error: 'Enter the approval reason and get approval for the deviation before you set the stage to Fee sent.'", "Active"],
    ["VAL-NSV-02", "NSVValCompleteMoveIn", "3 OR groups: lifecycle COMPLETED AND Move-in date Is Null = True AND category level 2 = MF_NSV_NSI / MF_NSV_SDF / MF_NSV_SPDE (Forms, 9 conditions)", "Error: 'Enter the move-in date before you complete this new service case.'", "Active"],
    ["VAL-NSV-03", "NSVValCategory", "If case type = ZNSV AND category level 1 display ID is not equal to MF_NSV (Code Blocks). v1.0 was saved with 'Equals' by mistake (cause of TF-01); corrected 23 Dec 2026 (V10).", "Warning: 'New service cases should use a MF_NSV category. Please check the category.'", "Active"],
]

VALIDATION_STEPS = [
    "System Settings > Extensibility > Extensibility Administration > Case Service > Case > Validations tab (0 validations before; limit 5 per entity). Switch on 'Show Inactive Codelist' to pick draft ZNSV.",
    "VAL-NSV-02: Forms editor, three OR groups as above, message type Error, description 'VAL-NSV-02 New service completed needs move-in date'; save and activate (C05, C06).",
    "VAL-NSV-03: Code Blocks editor; the operator must be 'Is not equal to' (C07 shows it was first saved with 'Equals', corrected in V10); message type Warning, description 'VAL-NSV-03 New service category not under MF_NSV'; save and activate (C07).",
    "VAL-NSV-01: Forms editor, conditions as above, message type Error, description 'VAL-NSV-01 Fee sent with deviation needs approval'; save and activate (C08, C09).",
    "Design deviations: VAL-NSV-02 uses lifecycle COMPLETED and no case-type row; its second part 'Cancelled needs stage CAN' was not built (code fields offer only Equals). VAL-NSV-01 uses an empty approval reason in place of 'not approved' (validations cannot read approval status).",
]

DETERMINATIONS = [
    ["DET-NSV-02 Forms: {extensions/NSVStage} = 'RCV' (Pre Hook, Case Type = ZNSV and stage empty)", "Error \"'RCV' is not a compatible Code Value\" although RCV is active. Discarded (F01)."],
    ["DET-NSV-02 Code Blocks: Set NSVStage = RCV", "Error 'type conflict error in if assignment block'. Discarded (F02)."],
    ["DET-NSV-01: fee valid until +30, payment due +14, reminder +21 days", "No add-days function (only CONCATENATE, COUNT, CURRENT_DATE_TIME, CURRENT_DATE_IN_UTC, SUM, LENGTH, LOGGED_IN_EMPLOYEE_ID). Not built (F03)."],
    ["Default RCV on the field / stage-on-create autoflow", "No default-value setting (F04); event autoflow has no Update Field (F05). Fallback approved: stage and dates set by hand."],
]

AUTOFLOWS = [
    ["AF-NSV-09", "178", "Create Case", "Case Type = ZNSV", "Info Notification 'New service request' to 06 Responsible team", "Inactive"],
    ["AF-NSV-07", "173", "Update Case", "ZNSV AND Status Is Changed AND Status = Z8 Cancelled", "Info Notification 'New service case cancelled' to 06", "Inactive"],
    ["AF-NSV-02", "174", "Update Case", "ZNSV AND stage Is Changed AND stage = PAD Paid", "Info Notification 'Paid - release the order / send the sewer request' to 06", "Inactive"],
    ["AF-NSV-04", "183", "Update Case", "ZNSV AND stage Is Changed AND stage = INS Installed", "Info Notification 'Move-in due' to 06", "Inactive"],
    ["AF-NSV-08", "175", "Scheduled: 1 day after Fee valid until", "ZNSV", "Update Field {extensions/NSVStage} = 'CAN'", "Inactive"],
]

AUTOFLOW_STEPS = [
    "System Settings > Business Flow > Autoflow; note the 4 rules of other users (C10). '+' offers Create rule and Create scheduled rule (C11).",
    "For each event rule: Business Object Case, event Create Case or Update Case (C12), conditions with Equal to / Is Changed (C16), action Send Info Notification to role 06 Responsible team for case (C13).",
    "Save each rule and leave it Inactive: AF-NSV-09 (C14, C15), AF-NSV-07 (C17), AF-NSV-02 (C18), AF-NSV-04 (C19); list check (C24).",
    "Scheduled rule AF-NSV-08: action Update Field (C20); schedule 1 Days After Fee valid until (C21, C31); expression {extensions/NSVStage} = 'CAN' (C22, C23, C32); save, Inactive (C33).",
    "Limits found: event rules have no Update Field (F05); category conditions compare only with another field (F07), so no category filter; no bulk-operations switch (F08). Gaps accepted by decision.",
]

TEMPLATES = [
    ["31 NSV - Acknowledgement", "AF-NSV-01 (not built: no sender)"],
    ["37 NSV - Payment received / next steps", "AF-NSV-03 (not built: no sender)"],
    ["41 NSV - Meter programming", "AF-NSV-04 e-mail part (not built: no sender)"],
    ["42 NSV - Service active", "AF-NSV-05 (not built: no sender)"],
    ["43 NSV - Flow test fee paid (ID to confirm)", "AF-NSV-06 (not built: no category filter)"],
    ["44 NSV - Cancellation", "AF-NSV-07 / 08 e-mail part (not built: no sender)"],
]

TEMPLATE_STEPS = [
    "System Settings > Emails > Templates: create type 'Autoflow Response Template' (C25), business entity Case, channel Email. Before this, the autoflow Send Email template list showed only standard templates (F06).",
    "Upload the HTML body and set the document language to English, else save fails with 'Language is mandatory' (F09). Placeholders include {{displayId}}, {{account.name}} and the {{extensions.NSV...}} fields (C26).",
    "Save the six templates (C27, C29); the autoflow Send Email picker lists them (C28).",
    "Try Send Email on AF-NSV-07 (recipient 05 Account contact, C30): 'Invalid email sender' and the e-mail step was not kept (F10); sender list shows No Data (F11). E-mail rules recorded as blocked by decision.",
]

APPROVALS = [
    ["AP-NSV-01", "17", "Fee deviation", "Case Type = ZNSV AND Approval reason = FDV", "07 Manager of processor", "Active"],
    ["AP-NSV-02", "13", "Release override", "ZNSV AND Approval reason = ROV", "07 Manager of processor", "Active"],
    ["AP-NSV-03", "22", "Refund or fee reversal", "ZNSV AND RFD AND Deviation amount > 0.00", "07 Manager of processor", "Active"],
    ["AP-NSV-04", "18", "Fee validity exception", "ZNSV AND VEX", "07 Manager of processor", "Active"],
    ["AP-NSV-05", "14", "Demo disconnect exception", "ZNSV AND DEX AND category level 2 = MF_NSV_DEMO", "07 Manager of processor", "Active"],
]

APPROVAL_STEPS = [
    "System Settings > Business Flow > Approval; note other users' APPR-0002 and APPR-0011 (C34).",
    "Create AP-NSV-01: Business Entity Case, task subject and description, e-mail notifications off (no sender) (C35); step 1 'Supervisor approval' with the conditions above, responsible 07 Manager of processor, All Approvals Required off, Automatic Approval off (C36, C37).",
    "Save: the process goes straight to Active (F12). Decision: keep it active and build the rest.",
    "Create AP-NSV-02 to 05 the same way (C38-C41); AP-NSV-05 accepts a fixed category value. List shows all five Active (C42).",
    "Not built: AP-NSV-01 step 2 (Accounting above threshold) and second approvers on AP-NSV-02/03/05.",
]

MASHUPS = [
    ["MSH-NSV-01", "CM5011", "Create contract account", "GUI tcode CAA1", "BusinessPartner = Account default external BP ID"],
    ["MSH-NSV-03", "CM5012", "Display or release NSI order", "GUI tcode IW33", "OrderNumber"],
    ["MSH-NSV-04", "CM5013", "Display premise", "GUI tcode ES62", "Premise"],
    ["MSH-NSV-05", "CM5014", "BP financial overview (F2429)", "#BusinessPartner-displayFinancialOverview (to confirm)", "BusinessPartner"],
]

MASHUP_STEPS = [
    "Extensibility > Mashup Authoring: 10 existing mashups CM5001-CM5010 left as they are (C43); types HTML, URL, Analytics (C44).",
    "Create HTML mashup MSH-NSV-01 with URL https://<placeholder host>/ui?sap-ushell-config=headerless#Shell-startGUI?sap-ui2-tcode=CAA1&BusinessPartner={BusinessPartner}; Extract Parameters: tcode Constant, BusinessPartner Field binding (C45); save, Active (C46).",
    "Reopen and delete the duplicate binding row the save created; save again ('Entries saved').",
    "Repeat for MSH-NSV-03 (C47) and MSH-NSV-04 (C48), removing the duplicate row each time, and for MSH-NSV-05 (C49), where the save created no duplicate.",
    "Open: replace the placeholder host with the NNWW S/4HANA launchpad host; confirm the F2429 intent and the GUI parameter names.",
]

FLOW = [
    ["1", "Intake", "Capture request details", "To-Do", "Yes", "-"],
    ["2", "Intake", "Link applicant and premise", "To-Do", "No", "-"],
    ["3", "Intake", "Assign research", "Assignment (Status = In Process)", "-", "Request purpose Not equal to Information only"],
    ["4", "Intake", "Research done and site data recorded", "To-Do", "Yes", "-"],
    ["5", "Fee", "Request fee deviation approval", "Approval AP-NSV-01", "No", "Approval reason Equal Fee deviation"],
    ["6", "Fee", "Send fee sheet", "To-Do", "Yes", "-"],
    ["7", "Fee", "Signed fee sheet received", "To-Do", "No", "-"],
    ["8", "Fee", "Create miscellaneous contract account", "Mashup MSH-NSV-01", "No", "Stage Equal Fee accepted"],
    ["9", "Payment", "Post fee and record numbers", "To-Do", "No", "Contract Account External ID Not equal to (empty)"],
    ["10", "Payment", "Send payment link", "To-Do", "No", "FI-CA fee document Not equal to (empty)"],
    ["11", "Payment", "Confirm payment", "To-Do", "Yes", "-"],
    ["12", "Payment", "Request release override", "Approval AP-NSV-02", "No", "Approval reason Equal Release override"],
    ["13", "Construction", "Release NSI order (payment gate)", "To-Do", "No", "Match Any: stage Equal Paid OR Approval reason Equal Release override"],
    ["14", "Construction", "Tap data complete", "To-Do", "No", "-"],
    ["15", "Construction", "Forward coordination meeting request", "To-Do", "No", "-"],
    ["16", "Construction", "Cityworks work order number on the case", "To-Do", "No", "-"],
    ["17", "Move-in", "Meter programmed", "To-Do", "No", "Stage Equal Installed - ready for move-in"],
    ["18", "Move-in", "Move-in for the End Customer", "To-Do", "No", "Stage Equal Installed - ready for move-in"],
    ["19", "Move-in", "First-bill check", "To-Do", "No", "Move-in date Greater than 12/01/2002 (= is filled)"],
    ["20", "Move-in", "Add Resolution Details, Classify and Complete", "To-Do", "Yes", "-"],
    ["21", "Move-in", "Case complete notification", "Autoflow - NOT BUILT", "-", "Needs AF-NSV-05 active"],
]

FLOW_BLOCKS = [
    {"t": "p", "text": "System Settings > Case Types > ZNSV version 1 (draft) > Case Flow. Steps are numbered per phase on the case ('Step 1 of 4'); global numbers are used here."},
    {"t": "h2", "text": "9.1 Steps performed"},
    {"t": "numbered", "items": [
        "Open the draft: it holds the 3 INQY phases and 7 steps (C50). Create Step offers To-Do, Autoflow, Approval, Mashup, Assignment, Input, Feedback, Action (C51).",
        "Rename phases 1-3 to Intake, Fee, Payment; create Construction and Move-in (new phases can only be added at the end) (C52).",
        "Delete the INQY steps (supplier data, severity, invoice status, survey, case complete notification, old resolution step); the autoflow warning clears (C53).",
        "Build steps 1-4: rename 'Capture Issue Details' to step 1; step 3 as Assignment step setting Status In Process (stage cannot be set by an assignment action) (C54, C55).",
        "Build steps 5-8: step 5 Approval with rule AP-NSV-01 (C56); step 8 Mashup MSH-NSV-01 with BusinessPartner bound to Account Default External BP ID (C57, C58, C59).",
        "Build steps 9-12: Action types have no posting or move-in (C60), so steps 9 and 18 are To-Do; preconditions use 'Not equal to (empty)' (C61); step 12 Approval AP-NSV-02 (C62).",
        "Build steps 13-16: step 13 precondition Match Any (C63, C64).",
        "Build steps 17-20: date fields offer no 'Is not null', so step 19 uses 'Greater than 12/01/2002' set with the date picker (C65, C66, C67).",
        "Close without Activate; ZNSV stays Draft (C68). Mandatory steps: 1, 4, 6, 11, 20."]},
    {"t": "h2", "text": "9.2 Case Flow as built"},
    {"t": "table", "headers": ["#", "Phase", "Step", "Type", "Mandatory", "Precondition"], "widths": [0.3, 0.9, 1.9, 1.3, 0.7, 1.9], "rows": FLOW, "size": 7.5},
]

LAYOUT_STEPS = [
    "System Settings > Case Types > ZNSV > Activate (approved): version 1 ACTIVE, Case Flow read-only (T01).",
    "Create test case 277 and check the General tab: the 12 fields are not on the case (T03).",
    "Start Adaptation on the master case layout and add a section with the fields: lost after End Session, twice (T10-T14). No change projects and no page layouts exist (T15, T16).",
    "System Settings > Extensibility > Page Layouts > '+': create NewServiceCaseLayout (no spaces allowed) (T17).",
    "System Settings > Assignment Rules > create NewServiceLayoutTest, condition User Name Equal SERVICE_MAN_0006 (type the value, press Enter, click an empty area, then Save; else the value is stored empty) (T18).",
    "Page Layouts > assignment icon: tick NewServiceLayoutTest and save (T19).",
    "Start Adaptation and pick NewServiceCaseLayout (T20). '+' > Create Section 'New Service', show header, Apply EMPTY (T21).",
    "Select the section > edit > Add Fields > Case > Extensions: add 6 fields, Apply; repeat for the other 6 (T22-T24).",
    "End Session and reload: the section with 12 fields is kept (T25).",
]

LAYOUT_OBJECTS = [
    ["Page layout", "NewServiceCaseLayout (id 01a2a609-efd4-7eed-a264-1b49a0a7aea3)"],
    ["Assignment rule", "NewServiceLayoutTest: ( {userName} == 'SERVICE_MAN_0006' ); description 'NNWW New Service test: case layout for the training user only'"],
    ["Section", "New Service (General tab), header shown"],
    ["Fields (12)", "New service stage, Request purpose, Approval reason, Deviation amount, Fee amount, Fee sheet date, Fee valid until, Payment due, Fee reminder date, Move-in date, Installation date, FI-CA fee document"],
    ["Missing", "Contract Account (needed for step 9) - see TF-03"],
]

CONFIG_FINDINGS = [
    ["F01/F02", "Determinations cannot set a custom code field to a fixed value (Forms: incompatible code value; Code Blocks: type conflict).", "Stage RCV set by hand; raise with SAP or test on the project tenant.", "F01, F02"],
    ["F03", "No add-days function in determinations.", "Fee dates entered by hand, or a scheduled rule / BTP extension.", "F03"],
    ["F04", "No default value on extension code fields.", "As F01.", "F04"],
    ["F05", "Event autoflows have no Update Field action; only scheduled rules do.", "Use scheduled rules (AF-NSV-08) for field updates.", "F05, C20"],
    ["F06/F09", "Templates must be type 'Autoflow Response Template' and need a document language.", "Build guide updated.", "F06, F09"],
    ["F07", "Autoflow category conditions compare only with another field.", "No category filter: AF-NSV-02 also fires for flow tests; AF-NSV-06 not built.", "F07"],
    ["F08", "No bulk-operations switch.", "Accepted.", "F08"],
    ["F10/F11", "No outbound e-mail sender in the tenant.", "Configure a sender on the project tenant, then build AF-NSV-01/03/05 and e-mail parts.", "F10, F11"],
    ["F12", "Approval processes save straight to Active.", "Build approvals last, with final conditions.", "F12"],
    ["C60", "Action steps cannot post or create a move-in.", "Steps 9 and 18 are To-Do with S/4HANA mashups.", "C60"],
    ["C61/C65", "No 'is not empty' operator; dates have no 'Is not null'.", "'Not equal to (empty)' works as 'is filled' (proven by step 10); dates use 'Greater than' an early date.", "C61, C65, T51"],
    ["Codes", "Design status codes Y1-Y3 taken in the shared tenant.", "Update the design code map: YB, YC, YD.", "-"],
]

OPEN_ITEMS = [
    ["1", "Activate ZNSV version 2 (fixes for TF-02, TF-05, TF-06, section 13) and retest on a new case, including a blank deviation amount, TF-04 'Confirm payment' and the TF-01 validation fix (already live) (TF-07: see item 7).", "Configuration"],
    ["2", "Decide on TF-03: create extension field NSVContractAccount (13th of 150) and add it with the deferred S/4 fields to NewServiceCaseLayout; retest Payment step 1.", "NNWW decision / Configuration"],
    ["3", "Approve autoflow activation (173, 174, 175, 178, 183) and test notifications.", "NNWW decision"],
    ["4", "Configure an outbound e-mail sender; build AF-NSV-01, 03, 05 and the e-mail parts of 04/07; add step 21.", "Tenant admin"],
    ["5", "Create approver users (supervisor, Accounting); set thresholds; build second approvers and test approve/reject.", "NNWW / Finance"],
    ["6", "Replace the mashup placeholder host with the NNWW S/4HANA launchpad; confirm F2429 intent and GUI parameters.", "S/4 team"],
    ["7", "Assign NewServiceCaseLayout by role for real users, not one user name.", "Configuration"],
    ["8", "Design document updated to v1.1 with the tenant screenshots and findings; BPD 10 to follow.", "Solution design"],
    ["9", "E-mail channel: replace the test mailbox with the NNWW New Services mailbox (and a second channel for the demolition mailbox); agree the default account for unknown senders (a 'New Services - unknown sender' account instead of the demo account Alpha Center); deactivate the test channel after the demo.", "NNWW / Tenant admin"],
    ["10", "E-mail cases arrive without a category and assigned by the tenant default (processor and team of the demo data). Set category MF_NSV_* at step 1 (as designed, OD-NSV-04) or add a channel determination rule; route to the New Services team.", "Configuration"],
]


# Version 2 of ZNSV (23 Dec 2026): fixes for the testing findings. V-screenshots in the evidence folder.
V2_STEPS = [
    "Case Types > ZNSV > version 1 > Action (...) > Create New Version. A draft copy of v1 opens (V01). The version description is copied from v1 and cannot be edited there.",
    "Case Flow > Construction > 'Release NSI order (payment gate)' > edit > Mandatory Step on > Save. The Construction phase now shows * (V03, V04). Fixes TF-05.",
    "Case Flow > Fee > 'Send fee sheet' > Create Pre-conditions. Step preconditions can read Approval Status (V02). Built: Match Any of NSVDeviationAmount content <= 0, or Approval Status = Approved. A third row 'NSVDeviationAmount Is Null' was rejected ('Operator || expects 2 operands', V05) and removed. Help text extended (V06). Fixes TF-02.",
    "Case Flow > Move-in > 'Add Resolution Details, Classify and Complete' > Create Pre-conditions: New service stage = 'Moved in / Certified / Completed'; help text rewritten (V07, V08). The last mandatory step, and so the case, cannot be finished before the stage is set. Fixes TF-06.",
    "Close the draft without activating. ZNSV v1 stays active until v2 is approved and activated.",
    "Extensibility Administration > Case Service > Case > Validations > NSVValCategory > edit. The rule used 'Equals' MF_NSV, so it warned on correct New service cases (V09). Operator changed to 'Is not equal to' > Save and Activate: 'Validation edited' (V10). Fixes TF-01; the rule was already active, so the fix is live. The rule description ('VAL-NSV-03 New service category not under MF_NSV') was not kept after the save; the Description field is empty (V10). This does not affect the rule.",
]
V2_STATUS = [
    ["TF-01", "Category warning on correct cases", "VAL-NSV-03 operator corrected (Equals -> Is not equal to)", "Fixed, live", "V09, V10"],
    ["TF-02", "Fee phase finished without approved deviation", "'Send fee sheet' precondition: deviation <= 0 OR Approval Status = Approved", "Fixed in v2 draft", "V02, V05, V06"],
    ["TF-03", "No Contract Account field on the case", "Needs a new extension field NSVContractAccount and layout change", "Open - decision (item 2)", "-"],
    ["TF-04", "'Confirm payment' showed Done", "Step setup checked: mandatory, no precondition, nothing to change", "Retest in v2 (item 1)", "-"],
    ["TF-05", "Construction had no mandatory step", "'Release NSI order (payment gate)' set mandatory", "Fixed in v2 draft", "V03, V04"],
    ["TF-06", "Case completed before stage Moved in", "Last Move-in step precondition: stage = Moved in / Certified / Completed", "Fixed in v2 draft", "V07, V08"],
    ["TF-07", "Master layout changes not saved", "Documentation only; page layout + rule kept (item 7)", "No change", "-"],
]


# Inbound e-mail channel (24 Dec 2026): builder e-mail creates the ZNSV case. E-screenshots in the evidence folder.
EMAIL_SETTINGS = [
    ["Channel name", "New Services"],
    ["Channel e-mail", "Test mailbox alias owned by the consultant (masked in the screenshots). In production: the NNWW New Services mailbox."],
    ["Tenant e-mail for automatic forwarding", "inbound_my1003362@mail.de.crm.cloud.sap (shown by the tenant; one address for all channels)"],
    ["Direction", "Inbound"],
    ["Object", "Case"],
    ["Case Type", "New service (ZNSV)"],
    ["Default Party", "Alpha Center (1000000), a standard demo account, used when the sender is not a known account"],
    ["Auto-create an Individual Customer", "Off"],
    ["Determination rules", "All Off (case type from business rules, AI, custom code; party from custom code)"],
    ["Organizational units", "None"],
    ["Status", "Active (after one-time password verification)"],
]
EMAIL_STEPS = [
    "System Settings > All Settings > Emails > Channels. The tenant already had 15 channels of other users; none was changed.",
    "Select + (new channel). Enter Channel Name 'New Services', Channel Email (the test mailbox alias), Direction Inbound, Object Case. Save. The channel is saved as Inactive.",
    "Edit the channel. The fields Case Type and Default Party appear after the first save. Case Type = New service; Default Party = Alpha Center. Save ('Channel updated') (E01).",
    "Select Activate. The tenant sends a one-time password to the channel address and shows 'Enter Verification Code (Step 1 of 2)'; status Pending (E02). The mailbox owner entered the code and selected Verify; status Active (E03). Determination rules stay Off (E04).",
    "Test: a fictitious builder e-mail was sent To the channel address with a blind copy to the tenant forwarding address (this stands in for mailbox forwarding). Subject 'New water service request - Lot 12 TEST Subdivision, 200 Sample Road'.",
    "Result: case 278 was created within a minute (E05): Case Type New service, phase Intake step 1 'Capture request details', Account Alpha Center, status Open (E06). The timeline shows 'Case created' and 'Email received' with the full e-mail (E07, E08).",
]
EMAIL_TESTS = [
    ["TC-14.1", "Channel cannot receive before verification", "A first e-mail sent while the channel was Pending did not create a case.", "PASS"],
    ["TC-14.2", "Builder e-mail creates a ZNSV case", "Case 278, Case Type New service, created from the e-mail.", "PASS"],
    ["TC-14.3", "Case opens on the New Service flow", "Intake step 1 of 4 'Capture request details' with the help text.", "PASS"],
    ["TC-14.4", "E-mail kept on the case", "Timeline 'Email received' with sender, recipient, subject and body.", "PASS"],
    ["TC-14.5", "Unknown sender gets the default account", "Account = Alpha Center (Default Party).", "PASS"],
    ["TC-14.6", "Category set by the channel", "Category empty: the channel has no category setting. The technician sets MF_NSV_* at step 1 (as designed, OD-NSV-04).", "INFO"],
    ["TC-14.7", "Assignment", "Processor and team were set by the tenant's existing demo assignment (not the New Services team).", "FINDING"],
]
