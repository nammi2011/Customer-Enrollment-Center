TARGET DESIGN – BPD-07 process 8.3 Water-quality complaints (ZWQL): the CSR works a case, and the back office creates the S/4 notification and order
(Draft for BPD-07 v0.5. Decision date 18 Dec 2026. Any SAP-standard claim names the SAP file and page. NNWW values not yet confirmed are marked [confirm].)

1. Principle and what changes
- The CSR creates and works a ZWQL case in SCv2 only. The CSR does not open S/4, choose a device or notification code, or set dates.
- The S/4 classification (class type 015, classes WATER_QUAL_TASTE / _DISCOLO / _FLOW / _ILLNESS) is not rebuilt in SCv2. Its questions become the standard SCv2 form ZNN_FRM_WQ plus a few case extension fields.
- The back office creates the S/4 service notification (type WQ, catalog WAT, codes ZW1–ZW4, planning plant 1001, work centre CUST22 / CUST24) and the PM order. This is the Water Quality back-office specialist, using an S/4 role.
- The ZWQL case has no SCv2 service order. STD-11 / STD-12 are not used for 8.3 (same pattern as ZBKF and ZNSV / BPD-10).
- Status comes back to the case through the back office, which updates it (go-live). An S/4 event through D4 is an optional later step.
- There is no SCv2 core change and no new development. The list stays at D1–D9, G10–G12 plus G15. Everything in this design is configuration: case type, catalog, form, extension fields, phases and steps, autoflow, routing, service levels, note templates and the D3 letter that is already planned.
- Side benefit: Clevest still receives WQ work as S/4 notifications or orders, as today (custom objects #36 / #38 / #345 'Re-platform', S/4 side). The open question 'Will Clevest accept PM orders instead of notifications?' (Client Process Validation CP-36) goes away for WQ.

SAP basis:
- Case types have phases and steps: To-Do, Autoflow, Approval, Mashup, Feedback, Input, Assignment. Mandatory steps and preconditions block completing a phase. The catalog can only be assigned while the case type is a draft. (Solution Guide for SAP Service Cloud Version 2 Latest.pdf p365–367)
- Forms: enabled per case type, shown on a Forms tab. Conditions make fields required, read-only or hidden. Validation and determination rules are available. Auto-fill needs the CEC-CRM-FORM request. (same file p428–429)
- Extension fields are added in adaptation mode. (same file p79, §9.5)
- Autoflow rules trigger actions and e-mails, with a maximum of 50 rules per entity. (same file p557)
- Mashup parameters. (same file p136)

2. Case intake by category (catalog Regulatory › RG_WQL; maps 1:1 to today's notification codes)
| SCv2 category | Today's code | Fee | Priority / service level |
| RG_WQL_TASTE Taste / odour / sample | ZW1 | none | Normal, SL-REG; sewage or petroleum / chemical odour → Immediate, SL-URG |
| RG_WQL_COLOR Discoloured water | ZW2 | none | Normal, SL-REG; whole house → same day |
| RG_WQL_FLOW Flow (pressure) test – NEW level-2 category | ZW3 | $25 if result is 12 GPM or more on a 5/8" meter | Normal, SL-STD (1 business day / 5 business days) [confirm] |
| RG_WQL_ILLNESS Illness / sample | ZW4 | none | Immediate, SL-URG, Water Quality on-call 24x7 |
| RG_WQL_FLUSH Discoloured after flushing (existing) | ZW2 | none | as RG_WQL_COLOR |
- An extension field 'WQ code' (code list ZW1–ZW4) is set from the category by autoflow. The back office uses it to choose the notification code.
- Boundary [confirm]: low pressure caused by a main or system problem stays ZFLD / MF_FLD_PRESSURE / order ZPF (BPD-06). A customer-requested flow test is ZWQL / RG_WQL_FLOW.
- MiPortal: the water-quality form creates the ZWQL case through G15, with the category taken from the portal choice. Questions the portal does not ask are completed by Water Quality on call-back. The portal shows the fee text for flow tests [confirm with Avertra].

3. Question sets: form ZNN_FRM_WQ, one section per category shown by condition, plus a common section
Common section (all categories), from the 'throughout the home or isolated' rule:
- Whole house or isolated (one tap / fixture) – required
- Hot, cold or both taps
- When did it start
- Neighbours affected
- Any recent plumbing work
- Any work in the area (main break, flushing, construction)
- Field-visit instructions as a code list plus free text, e.g. 'call before going', 'leave tag on porch' (today these go in the notification long text)
- Contact name and phone are NOT form fields (form rule 5.0.0IA). They are the case contact / party, as in today's item text.

ZW1 Taste / odour:
- Type: chlorine, earthy / musty, sewage, petroleum / chemical, metallic, other
- Glass test: 'Fill a glass, take it to another room, let it sit – smell still there?' Yes = water; No = pipes or plumbing
- Water filter or softener present
- Sample requested
- Other WATER_QUAL_TASTE characteristics [confirm – export the class from ECC with CL03 / CT04]

ZW2 Discoloured:
- Colour: brown / red, yellow, black, white / milky, blue-green
- Clears after running cold water (minutes)
- Milky water that clears from the bottom up (air)
- Hot water only (water heater)
- Other WATER_QUAL_DISCOLO characteristics [confirm]

ZW3 Flow – today's WATER_QUAL_FLOW characteristics, word for word:
- What amount of flow do you have
- All through the building or isolated
- When did this start
- What time does this occur
- Occurs during multiple use of water
- Is there any work in the area
- Any recent plumbing work
Plus:
- Meter size (read from the premise device in Customer Hub; 5/8" by default) [confirm other sizes]
- 'Customer told of $25 fee rule and agrees' – required. If No, no test is ordered.

ZW4 Illness:
- Symptoms (general, no medical detail)
- Number of people affected
- Start time
- Health department or doctor contacted (Y/N)
- Other WATER_QUAL_ILLNESS characteristics [confirm]
- A determination sets priority Immediate (existing FM02)

Water Quality variant (back office):
- Field readings (chlorine residual, turbidity, pH, temperature)
- Flow result in GPM
- Sample IDs
- Lab result
- Threshold exceeded
- Root cause

Fields copied to case extension fields for routing, reporting and autoflow (5.0.0IA review point 1; Solution Guide p79): WQ code; Whole house / isolated; Glass test result; Fee accepted; Flow result GPM; Fee due (Y/N); Fee waiver reason; S/4 notification no.; S/4 order no.; Scheduled date; Lab result; Threshold exceeded; Root cause.

4. Triage rules (step 40)
- Isolated to one tap or fixture → customer plumbing, not NNWW responsibility. Give advice from the knowledge article. Close with resolution 'Customer plumbing – advice given'. No notification.
- Glass test: no smell in the other room → the cause is in the pipes or plumbing, not the water. Give advice and close the same way. If the smell stays → whole-house path.
- Cloudy or milky water that clears from the bottom up = air → advice, close 'Advice given – resolved'.
- Illness, sewage or petroleum / chemical odour, or suspected cross-connection → priority Immediate, SL-URG, routed to Water Quality on-call at once (phone hand-off as well).
- Discoloured throughout the house → same-day target. Check for known causes first (ZINC parent, flushing alert, planned-work alert) and link to the parent case if one exists.
- Whole house and not resolved by advice → hand-off to the back office (section 6).
- The CSR does not set the date and no longer checks it with a supervisor or senior rep. The back office sets it on the notification (ZW2 whole house: same day; ZW3: next business day, worked within 2–5 business days; ZW1 / ZW4: decided by Water Quality).

5. SCv2 configuration objects (all standard)
- Case type ZWQL: schema ZR, catalog Regulatory, form ZNN_FRM_WQ, party role Z03, team Water Quality. Change 'service order' to 'no SCv2 service order; S/4 notification by back office'.

Case flow (Solution Guide p365–367):

Phase Intake (CSR):
- Input step: premise, contact, category
- To-Do (mandatory): 'Complete ZNN_FRM_WQ'
- To-Do (mandatory): 'Whole house / isolated check; glass test (ZW1)'
- To-Do (mandatory, precondition category = RG_WQL_FLOW): 'Explain $25 fee rule'
- Assignment step: priority / WQ code

Phase Investigate (CSR):
- To-Do: 'Check known causes'
- To-Do: 'First-line advice (knowledge article)'
- If resolved → Close phase

Phase Back office (Water Quality):
- Assignment step: status Z1 Pending Back Office, team Water Quality
- Mashup step (optional): opens S/4 Find / Change Maintenance Notification with the notification number parameter (p136)
- To-Do (mandatory, precondition 'S/4 notification no.' filled): 'Create WQ notification + order in S/4, enter numbers and scheduled date'
- Autoflow: status Z2 Field Order Created + customer e-mail with the visit date
- To-Do (mandatory): 'Record field result' → Z5 Field Work Completed

Phase Resolve (Water Quality):
- To-Do (precondition ZW3): 'Fee decision and posting'
- To-Do (precondition 'sample taken'): 'Lab result / threshold' with Z6 Regulatory Review
- To-Do (ZW3): 'Request D3 Flow Test letter'

Phase Close:
- Input step: root cause, resolution
- To-Do (mandatory): 'Customer informed'
- Status 05; 05 → 06 after 10 days (existing rule)

Other objects:
- Catalog: add RG_WQL_FLOW. Code-list resolutions: 'Customer plumbing – advice given', 'Advice given – resolved', 'Field visit – NNWW issue', 'Field visit – customer side', 'Cancelled'.
- Extension fields (section 3) on the case. Code lists for WQ code, Whole house / isolated, Glass test, Fee waiver reason.
- Autoflow rules:
  - category → WQ code
  - Z1 on hand-off
  - Z2 when 'S/4 order no.' is filled
  - Z5 when 'Flow result' / 'Field result' is filled
  - customer e-mails (acknowledgement, visit date, result)
  - 'Fee due' = Yes when WQ code = ZW3 and GPM ≥ 12 and meter = 5/8"
  - supervisor alert 2 days before the completion due date (existing)
- Routing: ZWQL → Water Quality (existing). RG_WQL_ILLNESS → SL-URG, on-call (existing SC02).
- Service levels: SL-URG ZW4; SL-REG ZW1 / ZW2 with a same-day variant for ZW2 whole house; SL-STD ZW3 [all to confirm with Water Quality / Compliance – the Configuration Guide holds no numbers until they confirm].
- Note template 'ZWQL – Water-quality complaint (ZREG)': the summary the back office copies into the notification long text. Attachments ZLAB, ZPHO.
- G15 status mapping: Z1 / Z2 → 'In progress / Scheduled', Z5 / Z6 → 'In progress', 05 → 'Completed'.

6. Back-office step in S/4 (Water Quality back-office specialist, S/4 role; Field Services Dispatch as the alternative for ZW3 [confirm])
Trigger: the case reaches Z1 in the Water Quality queue (agent workspace list 'ZWQL in Z1').

1) Open the premise in S/4 (IS-U technical master data → water meter equipment / functional location). The reference object is chosen here, not by the CSR.
2) Create the service notification, type WQ 'Water Quality', with:
   - reference functional location / equipment (meter)
   - planning plant 1001
   - main work centre CUST22 or CUST24 (rule as today [confirm which code serves which work])
   - coding / cause group WAT with code ZW1–ZW4 taken from the case WQ code
   - priority and required start date set by the date rules in section 4
   - short text starting with the SCv2 case ID (e.g. 'ZWQL 1234567 – Flow test')
   - long text pasted from the case ZREG summary and field-visit instructions
   - 'reported by' / contact name and phone from the case contact
   Transaction IW21 or the Fiori app Create Maintenance Notification (Web Dynpro; all category-01 notification types). Find Maintenance Notification is used to search. (S43900.26.EN-US.pdf p73)
   Classification items are no longer filled for new notifications. The WATER_QUAL_* classes stay for history only.
3) Create the PM order from the notification (Assign Order → Create Order for Notification). Order type [confirm today's WQ order type], planning plant 1001, work centre CUST22 / CUST24. (S43900.26.EN-US.pdf p81; transactions IW34 / IW31)
   Put the notification 'in process', which replaces today's green flag. Release the order. Clevest receives it through the re-platformed #36 / #38 / #345 as today.
   Notification-type settings (catalog profile, screen layout, priorities) are S/4 customizing (S43300_EN_Col26_v1.pdf p46–47). WQ and WAT are re-used, not redesigned.
4) Return to the case:
   - enter S/4 notification no., S/4 order no. and scheduled date (autoflow → Z2 and the customer e-mail)
   - complete the To-Do
5) After Clevest completion:
   - record readings, GPM and sample IDs in the case Water Quality form variant (autoflow → Z5)
   - complete the notification and technically complete the order in S/4
- Case ID reference: carried in the notification short text and long text, and in the FI-CA document text for the fee. If D4 is added later, a dedicated notification field (S/4 in-app extension field) would be needed [confirm with the S/4 PM team].

7. How status and results return to the case
- STD-12 only updates SCv2 service orders. There is none here, so the standard service-order status chain does not apply (Configuration Guide 5.0.0AH: order status flows back to the SCv2 service order).
- Go-live (chosen): the back office updates the case (numbers, date, result fields). Autoflow then sets Z2 / Z5 and sends the e-mails. The Water Quality team owns both the case and the S/4 notification, so this is one team updating its own record.
- Controls:
  - daily SCv2 work list 'ZWQL in Z1 > 1 business day without S/4 notification no.'
  - daily S/4 notification list (type WQ, open, short text without a case ID)
  - weekly 'Z2 > 5 business days'
- Option later (not at go-live): add event EV-09 'WQ notification / order status changed' to D4 (S/4 → Integration Suite → case timeline and fields). This is a Track 3 change request with a small mapping on D4. It needs the case ID in a structured notification field.
- D5 does not apply: it covers Cityworks numbers only. WQ field work is Clevest per BPD-07 [confirm WQ crews stay on Clevest, not Cityworks].

8. Closure steps and checklist (mandatory steps and preconditions)
1) Category and WQ code set; whole house / isolated recorded; glass test recorded (ZW1).
2) Resolved at intake → resolution code + advice article, no S/4 objects.
3) Field path:
   - S/4 notification no. and order no. present
   - field result recorded
   - ZW3: GPM, fee decision, and the FI-CA document no. or waiver reason
   - sample taken: lab result and threshold-exceeded flag entered, Z6 review done by the Water Quality specialist
4) Customer informed: e-mail / phone date; D3 Flow Test letter for ZW3.
5) Root cause: main break / hydrant, dead end, customer plumbing, water heater, air, treatment, unknown.
6) S/4 notification completed and order technically complete (confirmed by the back office in the To-Do).
7) ZREG note saved → status 05 → 06 after 10 days. Retention as for regulatory cases.

9. $25 flow-test fee in S/4
- Who: the Water Quality back-office specialist, using an S/4 role limited to the flow-test main / sub transaction. This follows the BPD-10 precedent of Manual Posting restricted to New Services transactions. Billing back office is the alternative [confirm]. SCv2 role Z_WATER_QUALITY keeps no Financials service, because the posting is done in S/4.
- How: Post Document (FPE1) on the customer's contract account, $25, main / sub transaction 'Flow test fee' [new FI-CA transaction to confirm with Billing]. Document text = case ID + notification no. (FPE1 'Post Document' app: BR240_EN_Col2511.pdf p67)
- When: after the field result is recorded and before the case closes. Charge only when the result is 12 GPM or more for a 5/8" meter (adequate flow) and the customer accepted the fee at intake.
- No charge:
  - result below 12 GPM (NNWW issue) – set Fee due = No, reason 'Below 12 GPM'
  - test cancelled by NNWW or not completed through NNWW's fault (BPD-06 rule)
- The result and fee are explained in the D3 Flow Test letter.
- Control: Billing reviews the weekly list of flow-test fee postings against ZWQL cases with Fee due = Yes.

10. Service levels per category (proposals [confirm with Water Quality / Compliance])
- ZW4 illness: SL-URG – contact within 1 hour, site within 4 hours, 24x7.
- ZW2 discoloured, whole house: same business day (SL-REG same-day variant).
- ZW1 taste / odour: SL-REG – response 1 business day, visit date set by Water Quality.
- ZW3 flow: SL-STD – scheduled next business day, completed within 5 business days (client rule 2–5 days).
- All categories: completion-due alert 2 days before (existing). Z1 time-in-status view > 1 business day.

11. Reporting
- SCv2 complaint log: cases by category / WQ code, pressure zone / ZIP, whole house vs isolated, root cause, response and resolution time, resolution at intake vs field. For the regulatory log, monthly.
- Cluster view: 3 or more cases in a pressure zone within 24 h [confirm].
- Flow tests: number, GPM ≥ / < 12, fees posted vs waived (case fields plus the FI-CA posting list).
- S/4: WQ notifications / orders by code ZW1–ZW4, work centre CUST22 / CUST24, planning plant 1001 (IW29 / Find Maintenance Notification).
- Reconciliation between the two lists using the case ID in the short text.

12. Rejected alternatives
a) Replicating the S/4 classes and characteristics (class type 015) to SCv2: SCv2 cases have no class / characteristic model. This would need custom fields per characteristic plus a custom integration to write classification on the notification item. It goes against 'standard first' and 'no core change'. Forms and extension fields cover the questions with configuration.
b) CSR creates the S/4 notification from SCv2 (mashup to IW21 / Create Maintenance Notification, or a form button calling an S/4 API): rejected because:
   - the user explicitly asked for the back office to do it
   - CSRs would need S/4 roles and training on reference objects, codes, work centres and dates
   - a form-button API is a new iFlow build
   - dates would still need the supervisor check
c) SCv2 service order (order type ZWQ) via STD-11 → S/4 MSO → PM order → Clevest, with status via STD-12 (the BPD-07 v0.4 / CPV design): rejected for WQ because:
   - it contradicts the requirement
   - the WQ structure (type WQ, catalog WAT, ZW1–ZW4, CUST22 / CUST24) is notification-based
   - Clevest #36 / #38 would have to be re-pointed to orders
   - the conditional $25 fee would need an item rejection on a fixed-price MSO item
   STD-11 stays unchanged for the other BPD-06 field work.
d) D4 event at go-live: deferred. D4 is Track 3 and out of scope unless agreed. The manual update is enough for the volumes.

13. Open questions
1) Which work centre is CUST22 and which CUST24, and is the rule by code or by crew?
2) Order type for WQ orders, and does Clevest need the order or only the notification (#36 / #38 / #345)?
3) Do WQ crews stay on Clevest (not Cityworks)?
4) Characteristics of WATER_QUAL_TASTE / _DISCOLO / _ILLNESS (export from ECC).
5) Who posts the $25 fee (Water Quality vs Billing)? Is it still $25? New FI-CA main / sub transaction. Thresholds for other meter sizes.
6) Who creates the notification after hours for ZW4 (on-call vs next morning)?
7) Service-level numbers per category.
8) ZW3 vs ZFLD MF_FLD_PRESSURE / ZPF boundary.
9) Is a structured case-ID field on the notification wanted (needed only for D4 EV-09)?
10) Should historic WQ classification data be migrated, or kept in S/4 only (recommend S/4 only)?
11) MiPortal form fields and fee text (Avertra).

# Document guidance
Version note: no new development is needed, so the master list D1–D9, G10–G12 (+G15) does not change in any document. Use 'Decision 18 Dec 2026 – ZWQL: CSR case, back-office S/4 notification' in each change log.

BPD-07 Water Quality, Backflow and Regulatory Cases v0.4 → v0.5 (owner of 8.3)
- P19: replace 'water-quality investigations and flushing are S/4 EAM (PM) orders dispatched to Clevest' with: 'water-quality investigations are S/4 service notifications (type WQ) and PM orders that the Water Quality back office creates in S/4 and Clevest executes; SCv2 holds the case only'.
- P21 (legacy): add 'CSR created WQ notifications in CRM IC / 'Change in ERP' and answered classification questions'.
- P45: change to 'Water-quality case type (ZWQL, form ZNN_FRM_WQ) → back-office hand-off (R4) → S/4 WQ notification + PM order created by Water Quality → Clevest; no SCv2 service order'. Fit: configuration. Replaces #36 / #38 dependency on CSR-created notifications.
- P56 user story: change 'with intake form and visit order' to 'with intake form and a back-office hand-off'.
- Business rules: add after P74:
  - the isolated / whole-house rule
  - the glass test
  - 'the CSR does not set dates; the back office sets them (ZW2 whole house same day; ZW3 next business day, worked in 2–5 business days)'
  Rewrite P84 to state the fee rule and who posts it (FPE1, after the result, no charge below 12 GPM or if cancelled by NNWW).
- P103: add category RG_WQL_FLOW and the ZW1–ZW4 mapping table. P109: remove 'water-quality visit' from 'Service order types from SCv2' (keep the 8.4 items).
- T6R1 (ZWQL row): resolution R2, R4, R6 (not R5). Description: add 'flow test'.
- T7 (8.3 steps): keep 10–60, but reword 30 (form sections by category, question sets in section 3) and 40 (triage incl. isolated / glass / air). Replace 70–100 with:
  - 70 CSR: hand-off, status Z1
  - 80 Water Quality back office: create the WQ notification (IW21 / Create Maintenance Notification) with planning plant 1001, CUST22 / CUST24, WAT / ZW1–ZW4, case ID in the short text; create the PM order from the notification; enter the numbers on the case → Z2
  - 90 field visit in Clevest (unchanged)
  - 100 back office records the result on the case → Z5; completes the notification and order (TECO)
  - new 105 flow-test fee posting
  - 110–140 as is, plus the closure checklist
  Transaction column for 80: 'S/4 IW21 / IW34 (Fiori Create Maintenance Notification, Create Order for Notification)'. Role column: 'Water Quality back office'.
- T9 controls: add C-07-0x 'Z1 without notification > 1 business day' and 'Flow-test fee postings reviewed by Billing'.
- T10 reports: add the flow-test report and the case / notification reconciliation.
- T11 FRICE: still none of its own. Mention D3 Flow Test letter, G15, and the optional D4 EV-09 (not at go-live).
- T12 exceptions: add 'after-hours illness – on-call creates the notification' [confirm].
- T13 decisions: add the decision row and the rejected alternatives (a–d).
- T15R1 acceptance criteria: change to 'Given a ZWQL case handed off, when Water Quality enters the S/4 notification and order numbers, then the case moves to Z2 and the customer receives the visit e-mail'. Add a criterion for the ZW3 fee.
- T16 open questions: add questions 1–11 from the design. Close the CP-36 'Clevest accepts PM orders' question for WQ.
- Status line: replace 'Aligned with Configuration Guide v1.4' with v2.0 and Solution Design v2.3.

BPD-03 Case Management and Complaints v0.5 → v0.6 (framework)
- T6R10 ZWQL: description 'Water quality complaint – taste / odour, discoloured, flow (pressure) test, illness; lead / LCRR inquiry'.
- T9R4 R4: add 'water quality – the Water Quality back office creates the S/4 notification and order'.
- T9R5 R5: add 'Not used for ZWQL (8.3) or ZNSV (BPD-10): there the S/4 order is created in the back office and the case is updated by the back office'.
- T7 statuses: Z2 / Z5 descriptions: 'set by autoflow from the SCv2 service order status, or for ZWQL from the S/4 order number / field result entered by the back office'.
- P132: add 'S/4 notification number' to the extension fields that reference S/4 objects.
- T11R6: add 'flow result GPM, whole house / isolated, glass test'.
- P120: keep; note mandatory To-Do steps and preconditions as the closure checklist (Solution Guide p366–367).
- T22: add an acceptance criterion: 'Given a ZWQL case in Z1, when the S/4 order number is entered, then status becomes Z2'.

Solution Design v2.2 → v2.3
- T0 change log: new row for this decision.
- T13R3 (8.3): replace the flow with 'ZWQL case (form, triage) → R4 hand-off → S/4 WQ notification + PM order by Water Quality back office → Clevest → result and status on the case by the back office'. Keep legacy #36, #38.
- P135: extend the rule: 'Water-quality visits (8.3) do not use an SCv2 service order either: the Water Quality back office creates the S/4 WQ notification and PM order.'
- P142 / integration section: state that STD-11 / STD-12 do not carry ZWQL; D5 is not relevant (Clevest); D4 EV-09 optional and not counted.
- T34 end-to-end flows: add a WQ row (CSR case → Z1 → S/4 notification / order → Clevest → case update → FPE1 fee for ZW3 → D3 letter).
- T40 #345 / #346: note that #345 (notification details to Clevest) keeps the WQ flow notification-based.
- Risks: add 'manual status update – mitigated by Z1 / Z2 work lists'.
- Developments: no change (state explicitly).
- Integration Design v1.3 T1R6 'ZWQL … STD-11 / STD-12': remove ZWQL from the STD-11 list (companion fix).

Configuration Guide v1.9 → v2.0
- 5.0.0G catalog (T234): add RG_WQL_FLOW. Note the mapping RG_WQL_* ↔ ZW1–ZW4 and the ZFLD / MF_FLD_PRESSURE boundary.
- 5.0.0H / 5.0.0Q (T198R10, T244R10, T358R13): ZWQL key flow features → 'form; back-office hand-off; no SCv2 service order'. Add the phase / step table from design section 5: To-Do, Input, Assignment, Mashup, Autoflow steps with preconditions; Solution Guide p365–367.
- 5.0.0I / 5.0.0IA (T250, T251): ZNN_FRM_WQ sections per category with conditions, ZW3 fee consent, the Water Quality variant with GPM; add FM13 'Flow test' and FM14 'Isolated → advice close'. Copy-to-extension-field list (review point 1). Characteristics of the other classes [confirm].
- 6.1 extensibility: add the ZWQL extension fields and code lists (Solution Guide p79).
- 5.0.0E autoflow: add the ZWQL rules (WQ code, Z1, Z2 on order number, Z5 on result, Fee due, e-mails).
- 5.0.0N / NA (T197R3, T320): ZR Z2 / Z5 for ZWQL set by autoflow from back-office fields, not service-order status. G15 customer-status mapping unchanged.
- 5.0.0L / LA: proposed service levels per WQ category, marked [confirm].
- 4.4 note template ZREG summary for the notification long text.
- 5.0.0AH / 8.1 (T481R6, T484R3): order type ZWQ 'Water-quality visit' → 'not used: ZWQL uses S/4 WQ notifications created by the back office (like ZBKF)'. Remove ZWQ from the order-type list or mark it Phase 2. Update T494R2 / T495R2 / T498R2.
- 8.3 S/4: add an S/4 checklist: notification type WQ, catalog WAT, codes ZW1–ZW4, planning plant 1001, work centres CUST22 / CUST24, Fiori apps Create Maintenance Notification / Find Maintenance Notification (S43900.26 p73) and Create Order for Notification (p81); FI-CA main / sub transaction 'Flow test fee' and the restricted FPE1 role (BR240_EN_Col2511 p67).
- Test cases: ZWQL resolved at intake; isolated / glass test; ZW3 ≥12 GPM fee posted; ZW3 <12 GPM no fee; ZW4 illness Immediate; Z1 → Z2 → Z5 → 05.

Also (small, outside the four):
- BPD-06 P169: change 'flow test $25 (BPD-07)' to 'flow test $25 posted in FI-CA by the back office (BPD-07, no SCv2 order)'. T7R5 ZWQ: mark it not used.
- Client Process Validation CP-36 (T45): update the to-be text and tools/client_process_validation.json.