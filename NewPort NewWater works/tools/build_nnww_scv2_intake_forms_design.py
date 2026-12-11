# -*- coding: utf-8 -*-
"""NNWW - SCv2 Case Intake Forms Design v1.0 (ZWQL, ZADJ, ZBKF, ZINC).

SAP facts: Solution Guide for SAP Service Cloud Version 2 ch.27 Forms (pp.538-551: controls, limits, variants,
button API calls, dynamic data sources, auto-fill, categories, form integration, export) and ch.56.5.13
Change Project - Forms (pp.1074-1075). NNWW facts: Functional Scope by Model (Forms and Documents),
Case Management and Extensibility Design (case types, statuses, service levels).

Usage: python build_nnww_scv2_intake_forms_design.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"),
                   "Service Cloud", "Functional Specifications", "NNWW_SCv2_Case_Intake_Forms_Design_v1.2.docx")
VER, DATE = "v1.2", "11 December 2026"
COLS = ["#", "Label", "Control", "Values / source", "Required / rule", "Notes"]
W = [0.3, 1.45, 0.8, 1.9, 1.2, 1.35]

# --------------------------------------------------------------- forms
FORMS = [
dict(
    id="ZNN_FRM_WQ", name="Water Quality Complaint Intake", ct="ZWQL – Water quality complaint", cat="Regulatory › Water Quality",
    owner="Water Quality section", why="Water-quality complaints carry regulatory service levels and may lead to a field visit and lab sample. Today the details are typed as free text, so the Water Quality team calls customers back for the same facts. The form captures them once, in a fixed structure, and drives the service-order decision.",
    variants=[("Agent (default)", "All CSR roles – full form"), ("Water Quality review", "Business role Water Quality – all fields editable, section 4 visible")],
    sections=[
        ("1. Problem", [
            ("Complaint type", "Dropdown", "Code list ZNN_WQ_TYPE: Taste, Odour, Discoloured – brown / yellow, Discoloured – white / cloudy (air), Particles / sediment, Low pressure with quality issue, Illness concern, Lead / LCRR question, Other", "Required", "Drives sections 2 and 3"),
            ("Odour / taste description", "Radio Buttons", "Chlorine / bleach, Earthy / musty, Rotten egg (sulphur), Metallic, Chemical / fuel, Other", "Required if type = Taste or Odour", "Hidden otherwise"),
            ("Colour", "Radio Buttons", "Brown / red, Yellow, Black, Blue / green, White / milky", "Required if type = Discoloured", "Hidden otherwise"),
            ("First noticed", "Date", "Only past dates", "Required", ""),
            ("Ongoing or intermittent", "Radio Buttons", "Constant, Intermittent, Only first draw in the morning, Stopped", "Required", ""),
            ("Taps affected", "Radio Buttons", "One tap, Hot water only, Cold water only, All taps", "Required", "Hot only → advise water heater check (script)"),
            ("Neighbours affected", "Radio Buttons", "Yes, No, Don't know", "Optional", "Yes → consider ZINC parent case"),
            ("Ran cold water 5 minutes", "Checkbox", "—", "Optional", "Standard first advice given"),
        ]),
        ("2. Health and safety", [
            ("Illness reported in household", "Radio Buttons", "Yes, No", "Required if type = Illness concern", "Yes → message strip: escalate to Water Quality supervisor now; case priority Immediate (determination)"),
            ("Symptoms (general)", "Checkbox Group", "Stomach upset, Skin irritation, Other", "Required if illness = Yes", "No names, ages or medical details – personal data not allowed in forms"),
            ("Vulnerable occupant flag on premise", "Checkbox", "Pre-filled from premise (critical-need Z-field)", "Read only", "Pre-fill action, iFlow ZNN_FRM_PREMISE"),
        ]),
        ("3. Premise and plumbing", [
            ("Premise", "Text", "Pre-filled from case premise", "Read only", ""),
            ("Service-line material (LCRR)", "Text", "Pre-filled from S/4 LCRR inventory: Lead, Galvanised requiring replacement, Non-lead, Unknown", "Read only", "Lead / Unknown → section 'Lead / LCRR' guidance paragraph"),
            ("Recent plumbing work", "Radio Buttons", "Yes – last 30 days, Yes – older, No, Don't know", "Optional", ""),
            ("Home treatment device", "Checkbox Group", "Softener, Filter, Reverse osmosis, None", "Optional", ""),
            ("Recent main break / flushing nearby", "Text", "Auto-fill from open ZINC parent cases in the pressure zone (dynamic)", "Read only", "Auto-fill action, iFlow ZNN_FRM_INCIDENTS"),
        ]),
        ("4. Water Quality review (variant 2)", [
            ("Sample required", "Radio Buttons", "Yes, No", "Required before status Z6", ""),
            ("Sample tests", "Checkbox Group", "Chlorine residual, Turbidity, Bacteriological, Lead / copper, Iron / manganese, pH", "Required if sample = Yes", ""),
            ("Field results", "Table", "Columns: Test (dropdown), Result (number, 3 decimals), Unit (dropdown), Within limit (checkbox), Date (date)", "Optional", "Up to 10 rows; lab report attached as ZWQR on the case"),
            ("Root cause", "Dropdown", "Customer plumbing, Main / distribution, Water heater, Treatment plant, No issue found, Other", "Required before closure", "Feeds regulatory reporting"),
        ]),
    ],
    buttons=[("Request field visit", "Calls iFlow ZNN_FRM_WQ_VISIT → creates the S/4 notification / service order (case-to-service-order integration); Is Post Action off; writes the order number back to a read-only form field", "Only when type ≠ Lead / LCRR question and no order exists")],
    rules=["Form read-only when case status = Completed or Closed.", "Validation (Form Service): illness = Yes requires case priority Immediate.", "Determination: complaint type → case category level 3 (Water Quality › <type>)."],
    tests=[("WQ-01", "Discoloured, brown, all taps, neighbours yes", "Colour required; ZINC hint shown; field-visit button active"),
           ("WQ-02", "Illness = Yes", "Message strip; priority Immediate enforced on save"),
           ("WQ-03", "Lead / LCRR question on a lead service line", "LCRR guidance shown; field-visit button hidden"),
           ("WQ-04", "Water Quality variant", "Section 4 visible; root cause required before closure")]),
dict(
    id="ZNN_FRM_ADJ", name="Leak Adjustment Request Intake", ct="ZADJ – Bill adjustment and credit request (leak adjustment)", cat="Billing › Adjustments",
    owner="Billing supervisor (approver)", why="Leak adjustments follow NNWW policy (one adjustment per period, repair proof, consumption above normal). The form collects the policy facts so the Billing supervisor can approve in the case approval step (D9 optional) without returning the case, and pre-fills the consumption history from S/4.",
    variants=[("Agent (default)", "CSR – sections 1–3"), ("Billing review", "Billing roles – section 4 visible and editable")],
    sections=[
        ("1. Leak details", [
            ("Adjustment reason", "Dropdown", "Code list ZNN_ADJ_REASON: Leak – customer side repaired, Frozen / burst pipe, Toilet / fixture leak, Irrigation leak, Cross-meter, No basis, Courtesy credit", "Required", "Initial value from case category"),
            ("Leak location", "Radio Buttons", "Inside home, Under slab, Yard / service line (customer side), Irrigation, Pool, Other", "Required if reason starts with Leak / Frozen / Toilet / Irrigation", ""),
            ("Leak discovered", "Date", "Only past dates", "Required", ""),
            ("Leak repaired", "Date", "Only past dates", "Required", "Validation: repaired ≥ discovered"),
            ("Repaired by", "Radio Buttons", "Licensed plumber, Customer / self, Other contractor", "Required", ""),
            ("Repair proof received", "Checkbox", "—", "Required for approval (rule)", "Receipt / invoice attached to the case (not in the form – it carries personal data)"),
        ]),
        ("2. Consumption (pre-filled from S/4)", [
            ("Contract account", "Text", "From case", "Read only", ""),
            ("Billing history", "Table", "Columns: Bill date, Period from, Period to, Consumption (number), Average for period (number)", "Read only", "Pre-fill action, iFlow ZNN_FRM_CONSUMPTION – last 12 billed periods"),
            ("Periods to adjust", "Checkbox Group", "Dynamic: billed periods from the history (key = print document number)", "Required", "Dynamic data source, iFlow ZNN_FRM_PERIODS"),
            ("Normal usage basis", "Radio Buttons", "Same period last year, 12-month average, Average of 3 bills before leak", "Required", "Policy default: 3 bills before leak"),
        ]),
        ("3. Eligibility", [
            ("Previous leak adjustment", "Text", "Auto-filled: date of the last leak adjustment on the contract account", "Read only", "Auto-fill, iFlow ZNN_FRM_ADJ_HISTORY"),
            ("Within policy window", "Checkbox", "Determination: repair within [30] days of discovery and no adjustment in last [12] months", "Read only", "Message strip if not eligible – CSR explains policy"),
            ("Sewer charge included", "Checkbox", "—", "Optional", "HRSD / JCSA jurisdiction note"),
        ]),
        ("4. Billing review (variant 2)", [
            ("Adjusted consumption per period", "Table", "Columns: Period (text), Billed (number), Normal (number), Excess (number), Adjust (checkbox)", "Required for approval", ""),
            ("Credit amount", "Number", "2 decimals (Amount type needs feature request CEC-CRM-FORM – decision IF-D03)", "Required for approval", "Goes to the approval threshold (D9 optional)"),
            ("Decision", "Radio Buttons", "Approve, Partially approve, Reject", "Required", ""),
            ("Reject reason", "Dropdown", "Repair proof missing, Outside window, Previous adjustment in 12 months, Not customer-side leak, Other", "Required if Reject", "Drives the S/4 letter (D3 / D7)"),
        ]),
    ],
    buttons=[("Submit for approval", "Sets the case to status Z3 Pending Approval → case approval step (D9 optional); no external call", "Agent variant; disabled until sections 1–3 are valid"),
             ("Post adjustment to S/4", "Calls iFlow ZNN_FRM_ADJ_POST (FI-CA credit / adjustment request); Is Post Action on → form read-only after success", "Billing variant; Decision = Approve or Partially approve")],
    rules=["Form read-only after a successful post action or when the case is Completed.", "Validation: repaired date ≥ discovered date; at least one period selected.", "Self-service edit rule: none (agent-only form)."],
    tests=[("ADJ-01", "Toilet leak, plumber, proof yes, 2 periods", "History pre-filled; eligible; submit enabled"),
           ("ADJ-02", "Previous adjustment 6 months ago", "Not eligible strip; submit still possible with reason (supervisor decides)"),
           ("ADJ-03", "Billing variant, approve, post", "S/4 credit created; form read-only"),
           ("ADJ-04", "Reject – repair proof missing", "Reject reason required; letter type triggered")]),
dict(
    id="ZNN_FRM_BKF", name="Backflow Test Dispute and Device Intake", ct="ZBKF – Backflow and cross-connection", cat="Regulatory › Cross-Connection Control",
    owner="Cross-Connection Control", why="Backflow cases (35,031 letters a year) mostly concern overdue tests, disputed results and device changes. The form records the device and test facts against the S/4 EAM device so Cross-Connection Control can update the record without re-keying from e-mails.",
    variants=[("Agent (default)", "CSR – sections 1–3"), ("Cross-Connection Control", "CCC specialist role – section 4 visible")],
    sections=[
        ("1. Request", [
            ("Request type", "Dropdown", "Code list ZNN_BKF_TYPE: Test due / overdue letter, Test result dispute, Submit test result, New / replaced device, Device removed, Exemption request, Letter inquiry", "Required", "Drives sections 2–3"),
            ("Letter reference", "Text", "Letter / notice number on the customer's letter", "Required if type = Test due / Letter inquiry", "Max 20 characters"),
        ]),
        ("2. Device", [
            ("Device", "Dropdown", "Dynamic: backflow devices at the case premise from S/4 EAM (key = equipment number, text = type / serial / location)", "Required unless type = New device", "Dynamic data source, iFlow ZNN_FRM_BKF_DEVICES"),
            ("Device type", "Dropdown", "RPZ, Double check (DCVA), PVB, SVB, Air gap, Other", "Required if type = New / replaced device", "Pre-filled for existing devices"),
            ("Manufacturer / model", "Text", "—", "Required if new device", ""),
            ("Serial number", "Text", "—", "Required if new device", ""),
            ("Size (inches)", "Dropdown", "¾, 1, 1½, 2, 3, 4, 6, 8, 10", "Required if new device", ""),
            ("Location", "Text Area", "e.g. 'meter box, right side of driveway'", "Optional", "Location only – no occupant details"),
            ("Last test date", "Text", "Auto-filled from S/4 EAM", "Read only", ""),
            ("Next test due", "Text", "Auto-filled from S/4 EAM", "Read only", ""),
        ]),
        ("3. Test result", [
            ("Test date", "Date", "Only past dates", "Required if type = Submit test result / Dispute", ""),
            ("Tester certification number", "Text", "Certified tester number (not the tester's name)", "Required with test date", "Validation against tester list (phase 2)"),
            ("Result", "Radio Buttons", "Pass, Fail, Repaired and passed", "Required with test date", ""),
            ("Readings", "Table", "Columns: Check (dropdown: Check 1, Check 2, Relief valve, Air inlet), Reading psid (number, 1 decimal), Pass (checkbox)", "Optional", ""),
            ("Test report", "Attachment", "PDF, JPG, PNG", "Required with test date", "Tester's report contains no customer personal data; if it does, attach to the case instead"),
            ("Dispute reason", "Text Area", "—", "Required if type = Test result dispute", "Max 1,000 characters"),
        ]),
        ("4. Cross-Connection Control (variant 2)", [
            ("Decision", "Radio Buttons", "Accept result, Reject result, Exemption granted, Exemption denied, Device record updated", "Required before closure", ""),
            ("New next-test date", "Date", "Only future dates", "Required if Accept result", ""),
        ]),
    ],
    buttons=[("Update S/4 device", "Calls iFlow ZNN_FRM_BKF_POST: test result or new device to S/4 EAM; Is Post Action on", "CCC variant; Decision = Accept result or Device record updated")],
    rules=["Form read-only after the post action or when the case is Completed.", "Determination: request type → case category level 3 and service level (SL-REG for test disputes).", "Validation: test date not older than [12] months for 'Submit test result'."],
    tests=[("BKF-01", "Overdue letter, existing RPZ", "Device list loads; last / next test shown"),
           ("BKF-02", "Submit test result Pass with report", "Report required; readings optional"),
           ("BKF-03", "New device", "Device fields required; dropdown 'Device' not required"),
           ("BKF-04", "CCC accepts result and posts", "S/4 EAM updated; next-test date set; form read-only")]),
dict(
    id="ZNN_FRM_INC", name="Main Break and Service Interruption Report", ct="ZINC – Main break / service interruption", cat="Field Operations › Incidents",
    owner="Field Services dispatch", why="Main-break and no-water calls need the location and severity fast and in the same shape every time, so dispatch can decide on a Cityworks work order and the parent-child incident (R7). The form keeps the location facts structured; the caller stays on the case.",
    variants=[("Agent (default)", "CSR – sections 1–3"), ("Dispatch", "Field Services role – section 4 visible")],
    sections=[
        ("1. Report", [
            ("Report type", "Dropdown", "Code list ZNN_INC_TYPE: Water in street / main break, No water, Low pressure, Hydrant damaged / leaking, Meter box leaking, Planned outage inquiry", "Required", ""),
            ("Customer's own service affected", "Radio Buttons", "Yes – no water, Yes – low pressure, No (reporting for area)", "Required", "No → case may have no premise"),
            ("Location type", "Radio Buttons", "At the case premise, Street address, Intersection, Landmark / description", "Required", ""),
            ("Street address or intersection", "Text", "e.g. 'Jefferson Ave & 35th St'", "Required unless at premise", "Location of the problem, not the caller"),
            ("Location details", "Text Area", "e.g. 'water bubbling from asphalt, westbound lane'", "Optional", "Max 500 characters"),
            ("Started", "Date", "Only past dates", "Optional", ""),
        ]),
        ("2. Severity", [
            ("Water flow", "Radio Buttons", "Gushing / flooding, Steady stream, Trickle / seeping, Not visible", "Required for main break / hydrant", ""),
            ("Hazards", "Checkbox Group", "Road flooding, Sinkhole / pavement collapse, Property flooding, Traffic hazard, Ice (freezing), None", "Required for main break", "Any hazard except None → priority Immediate (determination) and message strip 'Transfer to dispatch now'"),
            ("Critical facility nearby", "Checkbox Group", "Hospital, School, Nursing home, Dialysis / medical-need customer, None known", "Optional", ""),
        ]),
        ("3. Known incidents", [
            ("Open incidents nearby", "Dropdown", "Dynamic: open ZINC parent cases and planned outages in the pressure zone (key = case ID)", "Optional", "Dynamic data source, iFlow ZNN_FRM_INCIDENTS; selecting one links this case as a child (R7)"),
            ("Planned outage message", "Paragraph", "Shown when the selected incident is a planned outage", "—", "Script: restoration time from the outage record"),
        ]),
        ("4. Dispatch (variant 2)", [
            ("Crew dispatched", "Checkbox", "—", "Optional", ""),
            ("Cityworks work order", "Text", "Written back by the button", "Read only", ""),
            ("Valves closed / customers affected (count)", "Number", "0 decimals", "Optional", "Count only – affected customers get child cases"),
            ("Estimated restoration", "Date", "Only future dates", "Optional", "Used in the customer notification text"),
        ]),
    ],
    buttons=[("Create Cityworks work order", "Calls iFlow ZNN_FRM_INC_WO (case → Cityworks work order integration); writes the work-order number back", "Dispatch variant; no work order yet; type ≠ Planned outage inquiry")],
    rules=["Form read-only when the parent incident is Completed (child cases close with the parent – relationship setting).", "Determination: hazards → priority Immediate; report type → service level SL-URG.", "Validation: street / intersection required when location type ≠ At the case premise."],
    tests=[("INC-01", "Main break at intersection, gushing, road flooding", "Priority Immediate; transfer message; no premise needed"),
           ("INC-02", "No water, open incident in zone selected", "Case linked as child; restoration message shown"),
           ("INC-03", "Planned outage inquiry", "Outage message; work-order button hidden"),
           ("INC-04", "Dispatch variant creates work order", "Cityworks number written back")]),
dict(
    id="ZNN_FRM_MOV", name="Move-In Exception Capture", ct="ZMOV – Move request exception", cat="Customer Service › Moves",
    owner="Customer Service Center", why="Routine moves run in the standard Utilities move-in / move-out wizards. ZMOV cases are the exceptions – a failed SEW portal move, bankruptcy move-in, hydrant account, landlord / owner allocation, deceased customer or backdated move. The form records the exception facts once so the back office can complete the move in S/4 without calling the customer back.",
    variants=[("Agent (default)", "CSR – sections 1–3"), ("Back office", "Customer Service back-office role – section 4 visible")],
    sections=[
        ("1. Exception", [
            ("Exception category", "Dropdown", "Code list ZNN_MOV_EXC: Portal move failed, Backdated move, Landlord / owner allocation, Hydrant account, Bankruptcy move-in, Deceased customer, Other", "Required", "Drives sections 2–3; initial value from case category"),
            ("Move direction", "Radio Buttons", "Move-in, Move-out, Transfer", "Required", ""),
            ("Requested move date", "Date", "All dates", "Required", ""),
            ("Portal error reference", "Text", "SEW request ID / error code from the portal event", "Required if category = Portal move failed", "Pre-filled from the SEW event payload where present"),
        ]),
        ("2. Backdated move", [
            ("Backdate reason", "Dropdown", "Customer moved before calling, Portal failure, Landlord notice late, Agency referral, Other", "Required if category = Backdated move", "Hidden otherwise"),
            ("Days backdated", "Number", "0 decimals; determination = today − requested date", "Read only", "> [30] days → supervisor approval (Z3)"),
            ("Meter read at move date", "Radio Buttons", "Customer read supplied, AMI interval read available, Estimate, Field read needed", "Required if category = Backdated move", "AMI read checked with isu_c4c_v2_meter_read"),
        ]),
        ("3. Landlord, hydrant and special accounts", [
            ("Owner allocation agreement on premise", "Text", "Auto-filled from S/4 owner allocation (yes / no, agreement number)", "Read only", "Shown for Landlord / owner allocation"),
            ("Landlord action", "Radio Buttons", "Bill to owner between tenants, Remove owner allocation, New agreement needed", "Required if category = Landlord / owner allocation", "S/4 Fiori deep link to owner allocation (configuration)"),
            ("Hydrant meter / permit number", "Text", "—", "Required if category = Hydrant account", ""),
            ("Hydrant use period", "Date", "Only future dates", "Required if category = Hydrant account", "End date of the permit"),
            ("Bankruptcy case reference", "Text", "Court case number only", "Required if category = Bankruptcy move-in", "Bankruptcy Z-field set in S/4 by back office"),
            ("Forwarding address", "Paragraph", "Guidance: capture the forwarding / mailing address in the standard move-out wizard (business partner address), not in this form", "—", "Address is personal data – kept out of the form (deviation from the source note)"),
        ]),
        ("4. Back office (variant 2)", [
            ("Open balance / active contract check", "Text", "Result of the validation button", "Read only", ""),
            ("Move completed in S/4", "Checkbox", "—", "Required before closure", ""),
            ("S/4 move document", "Text", "Written back by the button", "Read only", ""),
        ]),
    ],
    buttons=[("Validate move", "Calls iFlow ZNN_FRM_MOV_CHECK: open balance, active contracts and locks at the premise via the standard move services (isu_c4c_v2_move, isu_c4c_v2_contracts_get, isu_c4c_v2_locks); result written to section 4", "Both variants; requested date and direction filled"),
             ("Execute move in S/4", "Calls iFlow ZNN_FRM_MOV_POST (isu_c4c_v2_move) with the corrected date; Is Post Action on → form read-only", "Back-office variant; validation passed; Z3 approval done if backdated > [30] days")],
    rules=["Form read-only after a successful move post or when the case is Completed.", "Determination: days backdated > [30] → case status Z3 Pending Approval.", "Validation: hydrant use period end ≥ requested move date."],
    tests=[("MOV-01", "Portal move failed, move-in next week", "Portal reference pre-filled; validate shows no open balance"),
           ("MOV-02", "Backdated 45 days", "Backdate reason required; Z3 Pending Approval set"),
           ("MOV-03", "Landlord / owner allocation", "Owner agreement auto-filled; deep link available"),
           ("MOV-04", "Back office executes move", "S/4 move document written back; form read-only")]),
dict(
    id="ZNN_FRM_PAY", name="Payment Arrangement Intake", ct="ZPAY – Payment and arrangement", cat="Credit & Collections › Arrangements",
    owner="Credit & Collections", why="Standard instalment plans and promises to pay are created with the Utilities add-on screens. ZPAY cases cover the exceptions – plans outside the standard rules, hardship, or a broken promise being renegotiated. The form collects the proposal, lets S/4 list the eligible options and submits the proposal, so Collections approves a complete request.",
    variants=[("Agent (default)", "CSR – sections 1–3"), ("Collections review", "Credit & Collections role – section 4 visible")],
    sections=[
        ("1. Request", [
            ("Arrangement type", "Radio Buttons", "Promise to pay, Instalment plan, Extension of existing plan", "Required", ""),
            ("Reason", "Dropdown", "Code list ZNN_PAY_REASON: Temporary hardship, High bill (leak / estimate), Medical expense, Job loss, Weather / disaster, Disputed amount, Other", "Required", "Reason code only – details stay in the case note (personal / financial data)"),
            ("Amount due", "Text", "Auto-filled from S/4 (open items on the contract account)", "Read only", "isu_c4c_v2_financial_amount"),
            ("Broken arrangements in last 12 months", "Text", "Auto-filled from S/4", "Read only", "Eligibility input"),
        ]),
        ("2. Proposal", [
            ("Eligible plan options", "Dropdown", "Dynamic: plans S/4 allows for this account (key = plan option, text = instalments / max term)", "Required if type = Instalment plan", "Dynamic data source, iFlow ZNN_FRM_PAY_OPTIONS"),
            ("Down payment", "Number", "2 decimals", "Required if type = Instalment plan", "Policy minimum [x] % of amount due (determination)"),
            ("Number of instalments", "Number", "0 decimals, min 2, max from selected option", "Required if type = Instalment plan", ""),
            ("Preferred due day", "Dropdown", "1st, 5th, 10th, 15th, 20th, 25th, With next bill", "Optional", ""),
            ("Promise date(s)", "Table", "Columns: Date (date, future), Amount (number, 2 decimals)", "Required if type = Promise to pay", "Max [3] rows; sum must equal amount promised"),
            ("Disconnection pending", "Checkbox", "Auto-filled from S/4 dunning / disconnection document", "Read only", "Yes → priority Urgent; message strip"),
        ]),
        ("3. Agreement", [
            ("Terms read to customer", "Checkbox", "—", "Required", "Script paragraph above the checkbox"),
            ("Confirmation channel", "Radio Buttons", "Letter (S/4), E-mail from case", "Required", "Letter via D3 / D7"),
        ]),
        ("4. Collections review (variant 2)", [
            ("Decision", "Radio Buttons", "Approve, Approve with changes, Reject", "Required", ""),
            ("Reject reason", "Dropdown", "Broken arrangements limit, Down payment too low, Term too long, Other", "Required if Reject", ""),
            ("S/4 plan / promise number", "Text", "Written back by the post button", "Read only", ""),
        ]),
    ],
    buttons=[("Submit proposal to S/4", "Calls iFlow ZNN_FRM_PAY_POST → isu_c4c_v2_installment_plan or isu_c4c_v2_promise_to_pay; Is Post Action on → form read-only when S/4 accepts", "Collections variant, Decision = Approve / Approve with changes; or agent variant for in-policy proposals (decision IF-D11)")],
    rules=["Form Read-Only Condition: locked once S/4 returns the plan / promise number.", "Validation: promise-date amounts sum to the promised amount; instalments within the option's maximum.", "Determination: out-of-policy proposal → case status Z3 Pending Approval."],
    tests=[("PAY-01", "Instalment plan, hardship, 6 instalments", "Options list loads; down payment checked; submit possible"),
           ("PAY-02", "Promise to pay, 2 dates", "Table sum validated"),
           ("PAY-03", "Disconnection pending", "Priority Urgent; message strip"),
           ("PAY-04", "Collections approves and posts", "S/4 number written back; form read-only")]),
dict(
    id="ZNN_FRM_COL", name="Critical-Need / Medical Hold Request", ct="ZCOL – Collections and disconnection (critical-need / medical hold)", cat="Credit & Collections › Holds",
    owner="Credit & Collections (supervisor)", why="A critical-need or medical hold stops disconnection for a period. The facts must be complete and checked by a supervisor before the hold is set in S/4. Because this touches health information, the form holds only certificate status and dates – never the condition, equipment detail or physician identity – and needs a privacy review before go-live (decision IF-D10).",
    variants=[("Agent (default)", "CSR – sections 1–2"), ("Supervisor review", "Supervisor role – section 3 visible")],
    sections=[
        ("1. Request", [
            ("Hold type", "Radio Buttons", "Critical-need (life-support equipment), Medical certificate hold, Weather hold", "Required", ""),
            ("Disconnection status", "Text", "Auto-filled from S/4: pending disconnection document / date, or already disconnected", "Read only", "Already disconnected → reconnection case (ZCOL) priority Immediate"),
            ("Existing critical-need flag on premise", "Checkbox", "Pre-filled from S/4 premise Z-field", "Read only", ""),
        ]),
        ("2. Certification", [
            ("Certificate received", "Radio Buttons", "Yes – on file, Requested – customer to send, Not required (weather hold)", "Required", "Certificate document goes to the case attachments / archive, not the form"),
            ("Certificate date", "Date", "Only past dates", "Required if certificate = Yes", ""),
            ("Certificate valid until", "Date", "Only future dates", "Required if certificate = Yes", "Policy maximum [90] days (validation)"),
            ("Requested hold until", "Date", "Only future dates", "Required", "≤ certificate valid-until date"),
            ("Health details", "Paragraph", "Guidance: do not record the condition, equipment, physician or occupant names – the form only records that a valid certificate exists", "—", "Forms are not for personal data (SAP)"),
        ]),
        ("3. Supervisor review (variant 2)", [
            ("Supervisor checked certificate", "Checkbox", "—", "Required before submit", ""),
            ("Decision", "Radio Buttons", "Approve hold, Approve shorter hold, Reject", "Required", ""),
            ("Approved hold until", "Date", "Only future dates", "Required if approved", ""),
            ("S/4 lock reference", "Text", "Written back by the button", "Read only", ""),
        ]),
    ],
    buttons=[("Set disconnection hold in S/4", "Calls iFlow ZNN_FRM_COL_POST → dunning / disconnection lock on the contract account (isu_c4c_v2_locks) and critical-need Z-field; Is Post Action on", "Supervisor variant only; certificate checked; Decision = Approve")],
    rules=["Submit blocked until certificate dates and the supervisor check are filled (Rule Configuration + Form Service validation).", "Form read-only after the lock is set or when the case is Completed.", "Determination: already disconnected → priority Immediate and reconnection category."],
    tests=[("COL-01", "Critical-need, certificate on file", "Dates required; hold ≤ certificate validity"),
           ("COL-02", "Certificate requested, not yet received", "Agent can save; submit not possible"),
           ("COL-03", "Already disconnected", "Priority Immediate; reconnection category"),
           ("COL-04", "Supervisor approves", "S/4 lock set; reference written back; form read-only")])
]

IFLOWS = [
    ("ZNN_FRM_PREMISE", "Pre-fill", "Premise Z-fields (critical-need flag), LCRR service-line material", "S/4 IS-U (OData / RFC via Cloud Connector)", "WQ"),
    ("ZNN_FRM_INCIDENTS", "Auto-fill / dynamic list", "Open ZINC parent cases and planned outages in the pressure zone of the premise or address", "SCv2 case API + S/4 / GIS pressure zone", "WQ, INC"),
    ("ZNN_FRM_WQ_VISIT", "Button", "Create water-quality notification / service order", "S/4 (existing case-to-service-order integration)", "WQ"),
    ("ZNN_FRM_CONSUMPTION", "Pre-fill", "Last 12 billed periods with consumption and average", "S/4 IS-U", "ADJ"),
    ("ZNN_FRM_PERIODS", "Dynamic list", "Billed periods (print documents) for the contract account", "S/4 IS-U", "ADJ"),
    ("ZNN_FRM_ADJ_HISTORY", "Auto-fill", "Date of last leak adjustment on the contract account", "S/4 FI-CA", "ADJ"),
    ("ZNN_FRM_ADJ_POST", "Button (post)", "Create the adjustment / credit request", "S/4 FI-CA", "ADJ"),
    ("ZNN_FRM_BKF_DEVICES", "Dynamic list + auto-fill", "Backflow devices at the premise with last / next test", "S/4 EAM", "BKF"),
    ("ZNN_FRM_BKF_POST", "Button (post)", "Post test result / create or change device", "S/4 EAM", "BKF"),
    ("ZNN_FRM_INC_WO", "Button", "Create Cityworks work order", "Cityworks API", "INC"),
    ("ZNN_FRM_MOV_CHECK", "Button (validate)", "Open balance, active contracts, locks at the premise", "S/4 IS-U (isu_c4c_v2_move, _contracts_get, _locks)", "MOV"),
    ("ZNN_FRM_MOV_POST", "Button (post)", "Execute the corrected move-in / move-out", "S/4 IS-U (isu_c4c_v2_move)", "MOV"),
    ("ZNN_FRM_PAY_OPTIONS", "Dynamic list + auto-fill", "Eligible plan options, amount due, broken arrangements, disconnection status", "S/4 FI-CA (isu_c4c_v2_financial_amount, _installment_plan)", "PAY"),
    ("ZNN_FRM_PAY_POST", "Button (post)", "Create instalment plan or promise to pay", "S/4 FI-CA (isu_c4c_v2_installment_plan / _promise_to_pay)", "PAY"),
    ("ZNN_FRM_COL_POST", "Button (post)", "Set dunning / disconnection lock and critical-need flag", "S/4 FI-CA / IS-U (isu_c4c_v2_locks)", "COL"),
]

COMMON = [
    ("Services and settings", "Business services sap.crm.service.formService (runtime) and sap.crm.service.formAdminService (administration); System Settings configuration reference S194 Forms, S195 Form Categories, S196 Form Integration"),
    ("Restricted features", "Currency Amount fields need a support case on component CEC-CRM-FORM (SAP Solution Guide). The Forms reference note also lists Auto-Fill Actions as restricted – not stated in the Solution Guide copy used here; confirm with SAP before relying on pre-fill / auto-fill (IF-D08)"),
    ("Naming", "Form IDs ZNN_FRM_<area>; code lists ZNN_<area>_<field>; iFlows ZNN_FRM_<purpose>"),
    ("Where", "User Menu › System Settings › Forms (create, designer, versions, variants); Forms › Form Categories; All Settings › Forms › Form Integration (outbound configurations); Extensibility Administration › Form Service (validations, determinations)"),
    ("Case type link", "Each form is linked to its case type in the form determination table; the Forms tab then shows on the case"),
    ("Categories", "Regulatory › Water Quality; Regulatory › Cross-Connection Control; Billing › Adjustments; Field Operations › Incidents; Customer Service › Moves; Credit & Collections › Arrangements; Credit & Collections › Holds (max 4 levels, 100 categories)"),
    ("Personal data", "SAP states Forms don't support collecting personal data. No names, phone numbers, e-mails, medical details or account holder data in form fields or form attachments; the customer, contact and documents with personal data stay on the case"),
    ("Variants", "Two per form (agent + specialist), selected by business-role rule; variants can only change control configuration (required, read-only, hidden), not add controls"),
    ("Limits", "100 controls per form, 40 controls with conditions, 20 table columns, 10 initial table rows, 5 variants, 20 auto-fill actions per version, 300 forms per system – largest NNWW form ≈26 controls including sections and buttons"),
    ("Versions", "One draft at a time; one active version per validity period; changes go in a new version, so open cases keep their data"),
    ("Transport", "Change Project service 'Forms' (active and inactive forms, categories; not drafts). Needs its own initial load; business units and code-list entries used in conditions must exist in the target first; after import assign the communication system to each Form Integration configuration"),
    ("Integration", "Every button, dynamic list and auto-fill uses a Form Integration outbound configuration → SAP Cloud Integration iFlow; download the response JSON schema from the designer for the message mapping"),
    ("Language", "English at go-live; Spanish labels via Language Adaptation if decision AI design 4 (Spanish support) requires it"),
]

DECISIONS = [
    ("IF-D08", "Auto-fill / pre-fill availability: confirm with SAP (CEC-CRM-FORM) whether Auto-Fill Actions need activation in the NNWW tenants; fallback is a 'Load from S/4' button using the same iFlow", "Integrator – raise the case in the build sprint"),
    ("IF-D09", "Scope grows from four to seven forms (ZMOV, ZPAY, ZCOL added) – update the Functional Scope by Model (Forms and Documents) and the build plan", "NNWW Customer Service + integrator"),
    ("IF-D10", "Privacy review of the critical-need / medical hold form (ZNN_FRM_COL) before go-live; if rejected, keep the hold request as case fields and attachments only", "NNWW Privacy / City Attorney"),
    ("IF-D11", "Payment arrangements: may agents submit in-policy proposals directly, or does every ZPAY proposal go through Collections review?", "Credit & Collections"),
    ("IF-D01", "Confirm the four forms and their fields with each owning team (workshop)", "Water Quality, Billing, CCC, Field Services"),
    ("IF-D02", "Integration in wave 1 or later: go-live with manual entry and read-only pre-fills only, buttons (post / work order) in phase 2?", "NNWW IT + integrator – proposal: pre-fills and lists at go-live, post buttons phase 2"),
    ("IF-D03", "Currency Amount field for credit amount: request feature via CEC-CRM-FORM or use Number with 2 decimals", "Integrator – proposal: Number"),
    ("IF-D04", "Leak-adjustment policy values: repair window [30] days, one adjustment per [12] months, normal-usage basis", "NNWW Billing"),
    ("IF-D05", "Backflow test report as form attachment or case attachment (personal data on tester reports)", "CCC + Privacy – proposal: case attachment if reports show owner names"),
    ("IF-D06", "Pressure-zone source for incident lookup (S/4 premise attribute or GIS)", "NNWW GIS + integrator"),
    ("IF-D07", "Self-service (SEW portal) variants for leak-adjustment and backflow-result submission", "NNWW Customer Service – phase 2"),
]

# --------------------------------------------------------------- document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Case Intake Forms Design", f"{VER}  |  {DATE}")
D.title("Case Intake Forms Design", "SAP Service Cloud V2 forms for water quality, leak adjustments, backflow, main breaks, move exceptions, payment arrangements and critical-need holds",
        "Newport News Waterworks – CRM 7.0 replacement")
D.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 Case Intake Forms Design {VER} ({DATE}) – draft for the forms workshop"],
    ["Scope", "Seven SCv2 Forms on case types ZWQL, ZADJ, ZBKF, ZINC (Functional Scope by Model – Forms and Documents) and ZMOV, ZPAY, ZCOL (added in v1.1, decision IF-D09). Customer letters stay S/4 Adobe forms (D3); SCv2 Output Management form templates not used"],
    ["Version history", "v1.2 (11 Dec 2026): ZPAY disconnection-pending rule sets priority Urgent (SCv2 has no High code – Immediate, Urgent, Normal, Low). v1.0 (9 Dec 2026): four forms ZWQL, ZADJ, ZBKF, ZINC. v1.1 (9 Dec 2026): aligned with the reference note 'Forms in SAP Service Cloud Version 2 – Capabilities, Setup, and Utilities Use Cases' – three forms added (move-in exception ZMOV, payment arrangement ZPAY, critical-need / medical hold ZCOL); business services and settings S194–S196; restricted features (Currency Amount, Auto-Fill Actions to confirm); Forms vs. Output Management form templates; when to use a form instead of a standard Utilities wizard; decisions IF-D08 to IF-D11. Where the note proposes personal data in a form (forwarding address, hardship notes, physician details) this design keeps it out of the form"],
    ["Basis", "Functional Scope by Model v1.1; Case Management and Extensibility Design v1.1 (case types, statuses, service levels, R7 parent-child); SAP Solution Guide for SCv2 ch.27 Forms and ch.56.5.13 Change Project – Forms; reference note 'Forms in SAP Service Cloud Version 2 – Capabilities, Setup, and Utilities Use Cases' (Forms.pdf)"],
    ["Values in [brackets]", "NNWW policy values to confirm (decision IF-D04)"],
], [1.5, 5.5], size=8.5)

D.h("1. Summary", 1)
D.table(["Form", "Case type", "Owner", "Sections", "Controls", "S/4 or partner calls"], [
    [f["id"] + " – " + f["name"], f["ct"].split(" – ")[0], f["owner"], str(len(f["sections"])), str(sum(len(s[1]) for s in f["sections"])),
     ", ".join(i[0] for i in IFLOWS if f["id"].split("_")[-1] in i[4].split(", "))]
    for f in FORMS], [1.7, 0.6, 1.2, 0.6, 0.6, 2.3], size=7.2)
D.body("Each form has an agent variant and a specialist variant, structured sections with conditional fields, pre-filled S/4 facts so CSRs don't re-key them, and at most two buttons. No form field holds personal data.")

D.h("2. Common Design", 1)
D.table(["Topic", "Design"], [list(c) for c in COMMON], [1.2, 5.8], size=7.6)
D.h("Forms or a standard Utilities wizard?", 2)
D.body("Routine end-to-end processes stay in the standard Utilities add-on screens: move-in, move-out and transfer wizards, instalment plan and promise to pay, budget billing. A form is used only when the agent needs structured case-level intake, multi-step exception capture or a custom validation button on the case. That is why ZMOV and ZPAY forms cover exceptions only, and why the form buttons call the same standard isu_c4c_v2_* services as the wizards.")
D.h("Forms versus Output Management form templates", 2)
D.table(["Dimension", "Forms (case intake – this document)", "Form templates (Output Management – not used at NNWW)"], [
    ["Purpose", "Interactive, rule-driven data capture on cases with optional API validation and submission", "Read-only PDF print forms generated from stored data for printing, e-mail attachment or fax"],
    ["Path", "User Menu › System Settings › Forms; All Settings › Forms › Form Integration", "User Menu › System Settings › All Settings › Output Management › Maintain Form Template"],
    ["Tooling", "Browser drag-and-drop Form Designer; up to 5 variants per version", "Adobe LiveCycle Designer (.xdp upload); language and country / region variants"],
    ["NNWW use", "Seven intake forms (sections 3–9)", "None – customer letters, bills and dunning stay S/4 Adobe forms printed by Datamatx (D3, decision CS-17)"],
], [1.1, 2.9, 3.0], size=7.4)

for n, f in enumerate(FORMS, 3):
    D.h(f"{n}. {f['id']} – {f['name']}", 1)
    D.table(["Item", "Detail"], [["Case type", f["ct"]], ["Form category", f["cat"]], ["Business owner", f["owner"]], ["Why", f["why"]],
                                 ["Variants", "; ".join(f"{a} – {b}" for a, b in f["variants"])]], [1.3, 5.7], size=7.8)
    k = 0
    for title, fields in f["sections"]:
        D.h(title, 2)
        rows = []
        for fld in fields:
            k += 1
            rows.append([str(k)] + list(fld))
        D.table(COLS, rows, W, size=6.9)
    D.h("Buttons", 2)
    D.table(["Button", "Action", "Shown / enabled when"], [list(b) for b in f["buttons"]], [1.4, 3.8, 1.8], size=7.2)
    D.h("Rules", 2)
    for r in f["rules"]:
        D.bullet(r)
    D.h("Test cases", 2)
    D.table(["ID", "Scenario", "Expected"], [list(t) for t in f["tests"]], [0.7, 2.8, 3.5], size=7.4)

n = 3 + len(FORMS)
D.h(f"{n}. Integration (iFlows)", 1)
D.body("Each iFlow is reached through a Form Integration outbound configuration on a communication system (S/4 through Cloud Connector, Cityworks API). Test both success and error responses with S/4 test data before transporting a form. Pre-fill runs when a new form opens; auto-fill runs when its input field changes; dynamic lists load once their required inputs are filled.")
D.table(["iFlow", "Used as", "Returns / does", "Target", "Forms"], [list(i) for i in IFLOWS], [1.5, 1.0, 2.4, 1.4, 0.7], size=7.2)

D.h(f"{n + 1}. Build Steps", 1)
for t in ["Create code lists ZNN_WQ_TYPE, ZNN_ADJ_REASON, ZNN_BKF_TYPE, ZNN_INC_TYPE, ZNN_MOV_EXC, ZNN_PAY_REASON and the smaller value lists (Settings › custom code lists).",
          "Create form categories (Forms › Form Categories).",
          "Create the communication systems and Form Integration outbound configurations; deploy the iFlows in Cloud Integration.",
          "Create each form (Forms › Create New Form), build sections and controls in the Form Designer, set conditions, pre-fill and auto-fill actions, buttons; Validate.",
          "Create the second variant with its business-role assignment rule.",
          "Build validations and determinations in Extensibility Administration › Form Service.",
          "Link each form to its case type in the form determination table; activate the version.",
          "Test with the cases in each form section; then transport with Change Project (Forms service initial load first) and assign communication systems in the target tenant."]:
    D.bullet(t)

D.h(f"{n + 2}. Open Decisions", 1)
D.table(["ID", "Decision", "Owner / proposal"], [list(d) for d in sorted(DECISIONS)], [0.7, 4.0, 2.3], size=7.6)

D.save(OUT)
print(OUT)
