"""NNWW – AMI–SAP Integration Discovery Workshop Questionnaire. Output: NNWW_AMI_SAP_Discovery_Workshop_Questionnaire_v1.0.docx"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x49, 0x7D); BLUE = RGBColor(0x2E, 0x75, 0xB6); ORANGE = RGBColor(0xC5, 0x5A, 0x11); GREEN = RGBColor(0x37, 0x5A, 0x38)
WHITE = RGBColor(0xFF, 0xFF, 0xFF); BLACK = RGBColor(0, 0, 0); GREYTX = RGBColor(0x59, 0x59, 0x59); GREY_R = "EBF3FB"; NAVY_H = "1F497D"; STEP_H = "D6E4F0"

def set_bg(c, hx):
    tcPr = c._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd'); shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hx); tcPr.append(shd)
def cp(c, text, bold=False, color=None, size=8.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = c.paragraphs[0]; p.alignment = align; r = p.add_run(text); r.bold = bold; r.font.size = Pt(size); r.font.color.rgb = color or BLACK
def hdr(doc, text, level=1):
    p = doc.add_heading(text, level=level); col = {1: NAVY, 2: BLUE}.get(level, NAVY); sz = {1: 15, 2: 12.5}.get(level, 11)
    for r in p.runs: r.font.color.rgb = col; r.font.size = Pt(sz)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6); p.paragraph_format.space_after = Pt(3)
def body(doc, text, italic=False, size=10):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = italic; r.font.size = Pt(size); p.paragraph_format.space_after = Pt(4)
def bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet'); p.paragraph_format.space_after = Pt(1.5); r = p.add_run(text); r.font.size = Pt(10)
def note(doc, text, kind="NOTE"):
    colors = {"NOTE": GREEN, "IMPORTANT": ORANGE}
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3); r = p.add_run(f"{kind}: "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = colors[kind]
    r2 = p.add_run(text); r2.italic = True; r2.font.size = Pt(9.5); r2.font.color.rgb = colors[kind]
def table(doc, cols, rows, widths=None, size=8.5, first_bold=True):
    t = doc.add_table(rows=0, cols=len(cols)); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    row = t.add_row()
    for i, c in enumerate(cols): set_bg(row.cells[i], NAVY_H); cp(row.cells[i], c, True, WHITE, size, WD_ALIGN_PARAGRAPH.CENTER)
    for n, vals in enumerate(rows):
        row = t.add_row()
        for i, v in enumerate(vals):
            if n % 2: set_bg(row.cells[i], GREY_R)
            cp(row.cells[i], v, first_bold and i == 0, None, size)
    if widths:
        t.autofit = False
        for i, w in enumerate(widths): t.columns[i].width = Inches(w)
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
def section_box(doc, title, meta):
    t = doc.add_table(rows=1, cols=1); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]; set_bg(c, STEP_H); p = c.paragraphs[0]; r = p.add_run(title); r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = NAVY
    p2 = c.add_paragraph(); r2 = p2.add_run(meta); r2.font.size = Pt(9); r2.italic = True
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
QCOLS = ["#", "Question", "Why it matters / design impact", "Owner", "Answer (workshop)", "Status"]
QW = [0.35, 2.9, 2.6, 0.9, 2.1, 0.65]
def questions(doc, prefix, rows):
    table(doc, QCOLS, [[f"{prefix}{i+1:02d}", q, w, o, "", ""] for i, (q, w, o) in enumerate(rows)], widths=QW, size=8, first_bold=True)

doc = Document()
for s in doc.sections: s.top_margin = s.bottom_margin = Inches(0.9); s.left_margin = s.right_margin = Inches(1.0)
doc.styles['Normal'].font.name = 'Calibri'; doc.styles['Normal'].font.size = Pt(10)

for _ in range(4): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Newport News Waterworks\nAMI – SAP Integration\nDiscovery Workshop Questionnaire"); r.bold = True; r.font.size = Pt(24); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Questions to confirm before the Sentryx – SAP S/4HANA end-to-end integration design is built, with agenda, owners, design impact and a decision log"); r.font.size = Pt(11.5); r.font.color.rgb = BLUE
for _ in range(3): doc.add_paragraph()
table(doc, ["Attribute", "Value"], [
    ["Document", "AMI – SAP Integration Discovery Workshop Questionnaire"], ["Version", "1.0"], ["Date", "14 September 2026"],
    ["Basis", "Sentryx AMI – SAP End-to-End Integration Design v1.1; Sentryx – SAP AMI Data Model v1.0; Solution Architecture To-Be diagram"],
    ["Purpose", "Turn the assumptions in the design into confirmed facts or recorded decisions before build. Every question states the design impact so that the workshop can prioritise."],
    ["How to use", "Send sections A–E to Newport News two weeks before the workshop for written answers; section F goes to Mueller through the account team. Use the workshop to resolve open and conflicting answers and to fill the decision log in section 8."],
], widths=[1.4, 5.1])
doc.add_page_break()

hdr(doc, "1. Workshop Objectives and Outputs", 1)
for t_ in ["Confirm the current interface inventory between Sentryx, SAP ECC IS-U, Clevest and the SEW portal, with owners and schedules.",
           "Confirm the business policies that govern remote disconnect, reconnect, on-demand reads and customer alerts.",
           "Confirm the daily data timing (midnight reads, hourly intervals, event processing) that the morning job schedule depends on.",
           "Confirm master data ownership and the quality of the SAP-to-Sentryx identifier crosswalk.",
           "Agree the systems marked 'to be confirmed' on the to-be architecture: IVR and payments, bill print, GIS, ADMS/OMS/SCADA, reporting.",
           "Produce a signed decision log (section 8) and an action list for the items only Mueller can answer (section 6)."]:
    bullet(doc, t_)
hdr(doc, "1.1 Participants", 2)
table(doc, ["Role", "Organisation", "Sections"], [
    ["Waterworks program lead / General Services Administrator", "Newport News Waterworks", "All; decision authority"],
    ["Customer service and billing manager", "Waterworks", "B, C, D"],
    ["Collections / credit manager", "Waterworks", "B"],
    ["Meter operations and field services manager", "Waterworks", "B, C, E"],
    ["AMI operations / Sentryx administrator", "Waterworks IT", "A, C, D, E, F"],
    ["SAP application lead (IS-U, CRM) and basis", "City IT", "A, C, E"],
    ["Integration / middleware lead", "City IT", "A, F"],
    ["Clevest and portal (SEW) owners", "City IT", "E"],
    ["Regulatory / legal", "City", "B"],
    ["Mueller account and technical team", "Mueller", "F (separate session)"],
    ["Solution architect, integration architect, SAP functional leads", "Implementation partner", "Facilitation"],
], widths=[2.6, 1.6, 2.3])
hdr(doc, "1.2 Agenda (two half-day sessions plus one Mueller session)", 2)
table(doc, ["Session", "Time", "Topic", "Sections"], [
    ["Day 1 – morning", "09:00–10:00", "Programme context, to-be architecture walkthrough, system-of-record model", "Intro"],
    ["", "10:00–12:00", "Current state and scope: interface inventory, ECC versus S/4 sequencing, CRM future", "A"],
    ["Day 1 – afternoon", "13:00–15:00", "Remote valve policy: disconnect, reconnect, protected customers, windows, approvals", "B"],
    ["", "15:00–16:30", "Reads and billing: daily timing, bill-cycle read, units, estimation", "C"],
    ["Day 2 – morning", "09:00–10:30", "Events, leaks and customer contact", "D"],
    ["", "10:30–12:00", "Master data, field work, portal and enterprise systems", "E"],
    ["Day 2 – afternoon", "13:00–14:30", "Decision log review and sign-off; open actions", "8"],
    ["Mueller session", "90 minutes, separate", "API, security, sandbox, event catalogue, capacity", "F"],
], widths=[1.3, 1.1, 3.0, 1.1])
note(doc, "Two answers shape everything else: the daily read timing (C01) and the remote-disconnect policy (B01–B06). Take them first on each day.", "IMPORTANT")

doc.add_section(WD_SECTION.NEW_PAGE); s = doc.sections[-1]; s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = s.page_height, s.page_width; s.left_margin = s.right_margin = Inches(0.7)

hdr(doc, "2. Section A – Current State and Scope", 1)
section_box(doc, "A. Current state and scope", "Owners: City IT SAP lead, integration lead, AMI operations · Pre-read: current interface inventory, job schedules, S/4HANA roadmap")
questions(doc, "A", [
    ("Which interfaces run between Sentryx and SAP ECC today? For each: Mueller built-in, custom ABAP, file (SFTP), API; direction; schedule; volume; owner; failure handling.", "Every existing interface maps to an AMI-nn interface in the design or is retired. Missing ones become scope gaps at cutover.", "IT integration"),
    ("Which of today's interfaces are contractually delivered and supported by Mueller, and which were built by the City or a partner?", "Determines who changes what, and whether the Mueller built-in integration can be switched off without a contract change.", "IT / procurement"),
    ("Is the BTP integration layer to be built against ECC first and switched to S/4HANA later, or only against S/4HANA?", "Decides whether the BTP layer goes live before migration and whether ECC AMI business functions must be verified now.", "Program lead"),
    ("Which S/4HANA Utilities release is targeted, and which AMI business functions (ISU_AMI_1 to 4) are or will be active in ECC and S/4?", "The AMI enterprise services, disconnection transactions and BAdIs the design uses exist only with these functions.", "SAP lead"),
    ("Is SAP CRM staying, moving to S/4 customer service, or being retired? Where will the customer notification work item for disconnections and the on-demand read button live?", "Front-end for P3 and P4; CRM IC WebClient object IUICDISC versus S/4 interaction / Fiori.", "SAP lead"),
    ("What custom SAP objects (Z programs, IDocs, RFCs, tables, enhancements) exist around AMI today, and which are candidates for retirement?", "Avoids rebuilding legacy logic in S/4; some current logic (for example throttling of disconnect jobs) may be needed in BTP instead.", "SAP lead"),
    ("Which monitoring, alerting and support processes exist for the Sentryx–SAP interfaces today (who is paged, ticketing, SLAs)?", "Target monitoring in BTP Alert Notification and Cloud ALM must fit the existing support model.", "IT operations"),
    ("What are the disaster-recovery objectives (RPO/RTO) for Sentryx, SAP and the integration, and what is the manual fallback during an outage?", "Drives store-and-forward, replay and the field-service fallback design.", "IT operations"),
    ("What is the timeline: S/4HANA go-live, freeze periods, bill-cycle blackout dates, and the window in which the AMI integration can be cut over?", "Cutover rehearsal and single-command-authority switch must fit these dates.", "Program lead"),
    ("Is any MDMS other than Sentryx in use or planned (for example for multi-vendor meters or enterprise VEE)?", "The design assumes direct Sentryx-to-SAP; an MDMS changes the read and event paths.", "AMI operations"),
])

hdr(doc, "3. Section B – Remote Valve Policy (Disconnect and Reconnect)", 1)
section_box(doc, "B. Remote valve policy", "Owners: collections, customer service, meter operations, legal · Pre-read: dunning procedure, disconnection policy, Virginia notice rules, current CS032 test cases")
questions(doc, "B", [
    ("What notice period, number of contact attempts and notice channels are required before a non-payment disconnect, and is that per Virginia regulation, City ordinance or Waterworks policy?", "Sets the dunning levels, the 'notification required' flag on the disconnection document and the work item process.", "Collections / legal"),
    ("Must a person confirm each disconnect before it is sent, or may the daily batch (EAMIDISCSEND01) send all released orders automatically?", "Decides whether the notification work item is a release gate or informational only.", "Collections"),
    ("Which customers are protected from remote disconnect (medical, life support, critical care, opt-out, key accounts, special-handling premises)? Where are those flags kept today (SAP fact, CRM, spreadsheet)?", "Eligibility checks in the dunning activity and the BAdI; data migration of the flags.", "Customer service"),
    ("Under which conditions may a reconnect run unattended? Is customer confirmation that taps are closed required, and how is it recorded?", "Safety check in P5; whether reconnects can be batch or must be triggered per customer contact.", "Customer service / legal"),
    ("Business windows and moratoria: which weekdays and hours, holiday rules, extreme-weather or emergency moratoria? Who can declare one?", "Rescheduling rules (EAMIDISCRESCH01), calendar table, emergency stop authority.", "Waterworks ops"),
    ("How many automatic retries are acceptable for a failed or timed-out valve command before a truck is rolled, and how long may a customer who has paid wait for reconnection?", "Retry policy, timeout thresholds and the priority of reconnect over disconnect in the command queue.", "Meter operations"),
    ("Is dual approval required for any command type (emergency shutoff, commercial accounts, large meters)? Who are the approver roles?", "Workflow on the disconnection document; role design.", "Collections / ops"),
    ("What reconnection fees and deposits apply, and when are they posted (on request, on confirmation)?", "Charge tab configuration on the reconnection entry; account posting timing.", "Billing"),
    ("What happens today when a valve command fails: who is notified, how is the Clevest order created, what does the technician record?", "Baseline for the fallback design P9 and the service order types.", "Meter operations"),
    ("What audit and reporting on remote disconnects is required (regulatory reports, customer dispute evidence, retention period)?", "Audit store retention (design assumes 7 years) and reporting views.", "Legal / regulatory"),
    ("Move-out: should a vacated premise be disconnected remotely, after how many days, and are there exceptions (landlord agreements, seasonal)?", "P6 vacancy disconnect rule.", "Customer service"),
    ("Do customers use pre-arranged turn-off/turn-on from the portal (vacation shutoff)? Should that be automated end to end?", "Additional command reason and portal-to-SAP request path.", "Customer service / portal"),
])

hdr(doc, "4. Section C – Reads and Billing", 1)
section_box(doc, "C. Reads and billing", "Owners: billing, meter operations, AMI operations · Pre-read: bill-cycle calendar, MR validation configuration, estimation rules")
questions(doc, "C", [
    ("Is the daily midnight register read for all 133,500 meters available in Sentryx by 06:00 every day? What is the actual completeness by 06:00 and by 08:00, and what happens on days it is late?", "The entire morning schedule (06:00 events, 06:15 reads, 06:35 cross-source run, 06:50 cases) and the billing deadline depend on this.", "AMI operations"),
    ("Which reading does billing use: the midnight read on the scheduled read date, or a read at another time? Are bill cycles daily, and how many contracts per cycle?", "Bill-cycle read design P2b and meter reading order volumes.", "Billing"),
    ("What are the register units and dial counts by meter class (gallons, hundred cubic feet), and are they identical between SAP registers and Sentryx channels today?", "Unit mismatch is rejected, not converted; a conversion step would change the read interface.", "Meter operations"),
    ("How are missing or implausible reads handled today: estimation rules, how many consecutive estimates are allowed, who corrects, and is there a regulatory limit?", "Estimation method selection and rule R10 threshold.", "Billing"),
    ("Does billing use any interval data (demand, tiered or time-of-use rates, large-customer profiles)? If yes, for which customers?", "The design keeps hourly data out of SAP; any interval-based rate changes that decision.", "Billing"),
    ("How are on-demand reads used today: by whom, how many per day, what response time is expected by the CSR, and are they charged?", "P3 timeouts, quotas and user roles.", "Customer service"),
    ("Which validation rules run in Sentryx today and which in SAP? Are there rules the business wants that neither system has?", "Alignment matrix between Sentryx flags, SAP layer-1 validation and the BRFplus rule layer.", "Billing / AMI ops"),
    ("What are the final-read and move-in read requirements (timing, tolerance, who resolves disputes)?", "P6 orchestration and dispute handling.", "Customer service"),
    ("Are there manually read or non-AMI meters remaining (large meters, private fire lines, remote sites), and how are they read?", "Scope of the non-AMI path and Clevest read orders.", "Meter operations"),
    ("What is the billing calendar's blackout for interface changes and the acceptable risk window for parallel validation between ECC and S/4?", "Cutover parallel-run design.", "Billing"),
])

hdr(doc, "5. Section D – Events, Leaks and Customer Contact", 1)
section_box(doc, "D. Events, leaks and customer contact", "Owners: customer service, distribution operations, AMI operations, portal owner · Pre-read: current alert configuration in Sentryx and SEW")
questions(doc, "D", [
    ("Which Sentryx alerts are enabled today (continuous flow, high usage, no communication, tamper, reverse flow, battery) and where do they go: portal only, Sentryx queue, e-mail, SAP?", "Event mapping table and channel configuration per category.", "AMI operations"),
    ("Who owns a leak alert: customer service, distribution operations, or nobody until the customer calls? Should a leak create a case in SAP, a portal notification, or both?", "P7 classification rules and BPEM categories.", "Customer service"),
    ("Is same-day action required on tamper, reverse-flow and outage events, or is the daily 06:00 batch acceptable?", "Batch versus continuous event ingestion; storm detection frequency.", "Waterworks ops"),
    ("What is the policy during mass communication loss or storms: when does the utility stop treating individual outage events as work, and who declares it?", "Storm-mode thresholds and manual override.", "AMI operations"),
    ("How are suspected theft or tamper cases handled today (revenue protection team, inspection orders, legal)?", "ZEDME_TAMPER routing, device hold rules, evidence retention.", "Revenue protection"),
    ("What customer notification preferences exist (portal, e-mail, SMS, phone) and where are they stored?", "Alert dispatch channels and PII handling.", "Customer service / portal"),
    ("Are there known alert-volume problems today (false leaks on irrigation accounts, seasonal high-usage floods)?", "Suppression rules and thresholds.", "Customer service"),
    ("Should the utility notify customers before a remote disconnect through the portal or SMS in addition to the regulatory notice?", "Additional channel in P4.", "Customer service"),
])

hdr(doc, "6. Section E – Master Data, Field Work and Enterprise Systems", 1)
section_box(doc, "E. Master data, field work and enterprise systems", "Owners: meter operations, Clevest owner, GIS owner, SAP lead, portal owner · Pre-read: device master extract, Sentryx meter export, Clevest order types")
questions(doc, "E", [
    ("How do meters arrive: pre-paired with the Mi.Net node and serial known before installation, or paired in the field? Who records the endpoint id and where?", "Whether the endpoint id is known at device creation (P1) and how the crosswalk is populated.", "Meter operations"),
    ("How good is today's crosswalk between SAP devices/registers and Sentryx meters/endpoints? Can a reconciliation extract be run before the workshop?", "Data cleanup effort; migration of AMI attributes.", "AMI ops / SAP lead"),
    ("Is the point-of-delivery external id populated for every installation, and is it used by any interface today?", "The design uses it as the SAP-owned key shared with Sentryx.", "SAP lead"),
    ("Which Clevest order types exist, and does the completion interface return valve state, endpoint id and reading? Which S/4HANA service order APIs will Clevest use after migration?", "P9 fallback and the altered Clevest integration.", "Clevest owner"),
    ("Are cellular nodes in use for hard-to-reach meters, and how many?", "Capability group WATER_CELL and any different command behaviour.", "AMI operations"),
    ("Which GIS is in use (ESRI?), what premise and asset data does it exchange with SAP, and at what frequency? Does it hold feeder or district information usable for storm mode?", "GIS marked to-be-confirmed on the architecture; storm-region source.", "GIS owner"),
    ("Is there an ADMS, OMS or SCADA that should receive outage or pressure alerts from Sentryx, and does an interface exist today?", "Interface I-VEE-03 / ADMS channel: new or reuse.", "Distribution ops"),
    ("What IVR, payment and bill print or e-bill systems are in place, and do any depend on AMI data (for example reads on the IVR)?", "Systems marked to-be-confirmed; scope boundary.", "Customer service / IT"),
    ("What reporting exists on AMI performance today (Power BI, Sentryx reports), and which analytics platform is preferred for the future (Datasphere, Business Data Cloud, other)?", "Analytics feed design and retention of interval history.", "IT / Waterworks ops"),
    ("How does the SEW portal receive usage and alerts today (from Sentryx, SAP or both), and how are portal accounts linked to SAP contract accounts?", "P11 and the account-reference crosswalk.", "Portal owner"),
    ("Which user roles exist for AMI functions today (who may request reads, who may disconnect), and is there an identity provider for single sign-on across SAP, Sentryx and BTP?", "Role design and principal propagation.", "IT security"),
    ("What data-retention and privacy rules apply to interval data, command history and customer identifiers (City records policy, Virginia law)?", "Retention parameters; PII exclusion on the AMI path.", "Legal / records"),
])

hdr(doc, "7. Section F – Questions for Mueller", 1)
section_box(doc, "F. Mueller Sentryx", "Owner: Mueller account and technical team, through Newport News · Requested as written answers plus a 90-minute technical session")
questions(doc, "F", [
    ("Provide the Sentryx API guide, OpenAPI definitions, base URLs per environment and versioning policy for the Consumption, Billing, Device Control, Installation, Networking, Groups/DMA and Pressure domains.", "All BTP mappings depend on the schemas; without them only the canonical model can be built.", "Mueller"),
    ("Which authentication is supported (OAuth 2.0 client credentials, certificates, API keys), what scopes separate read from device control, what are token lifetimes and rotation rules, and is IP allow-listing required?", "API Management policy and Credential Store design.", "Mueller"),
    ("Are command results and events pushed by webhook, or must they be polled? What are the retry and ordering guarantees, and how are duplicates identified?", "Asynchronous legs of P3, P4, P5, P7, P8.", "Mueller"),
    ("What is the exact command state model and the failure code list for remote disconnect and reconnect, including behaviour when a command is cancelled after dispatch?", "Mapping to SAP order status 26/27 and retry rules.", "Mueller"),
    ("Can the Billing or Consumption API deliver 133,500 midnight reads within 30 minutes, or is a scheduled file the supported path? What are rate limits and bulk sizes?", "P2a design: API versus SFTP.", "Mueller"),
    ("What is the vendor event catalogue for the installed meter and node models (codes, severities, clear pairing), and which events can be filtered before they reach SAP?", "Event mapping table seed; MDUS filter.", "Mueller"),
    ("Is a sandbox tenant with test meters and safe command simulation available for QA, and at what cost?", "Test strategy; without it valve commands cannot be tested end to end before production.", "Mueller"),
    ("What are the retention periods for interval data, events and command history in the Newport News tenant, and can history be exported to the City's analytics platform?", "Analytics feed and dispute evidence.", "Mueller"),
    ("Which endpoint models are installed and how many days of hourly data each stores locally during communication loss?", "Backfill expectations and the no-communication rules.", "Mueller"),
    ("What does the current 'built-in' Sentryx–SAP integration consist of, and what is required to switch it off when BTP takes over?", "Cutover and contract impact.", "Mueller"),
    ("What monitoring, status API or NOC feed is available for collector and repeater health, and can the City subscribe to it?", "Storm detection and network-health KPIs.", "Mueller"),
    ("Data residency: where is the tenant hosted, is a US-only region guaranteed, and what security attestations (SOC 2, ISO 27001) are available?", "City security review of the AWS-hosted platform.", "Mueller"),
])

doc.add_section(WD_SECTION.NEW_PAGE); s = doc.sections[-1]; s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = s.page_height, s.page_width; s.left_margin = s.right_margin = Inches(1.0)
hdr(doc, "8. Decision Log (to be completed in the workshop)", 1)
body(doc, "Each decision below is a design assumption today. The workshop confirms, changes or defers it; a deferred decision needs an owner and a date.")
table(doc, ["#", "Decision", "Design assumption", "Decision", "Owner", "Date"], [
    ["D1", "Build BTP layer against ECC first or S/4HANA only", "ECC first, endpoint switch at migration", "", "", ""],
    ["D2", "Daily read timing", "Midnight reads complete by 06:00; morning schedule 05:45–07:00", "", "", ""],
    ["D3", "Hourly interval data in SAP", "Not loaded; SAP receives midnight, billing, on-demand and final reads only", "", "", ""],
    ["D4", "Non-payment disconnect release", "Dunning creates document and order; notification work item is the release gate; batch send daily", "", "", ""],
    ["D5", "Unattended reconnect", "Allowed after payment when premise safe-flag and customer acknowledgement exist", "", "", ""],
    ["D6", "Retry and field fallback", "One automatic retry after 15 minutes; then Clevest order; reconnect failures priority 1", "", "", ""],
    ["D7", "Protected customers", "Installation facts and contract account flags in SAP; migrated from current source", "", "", ""],
    ["D8", "Event processing cadence", "Daily 06:00 batch; continuous for tamper and outage if same-day action required", "", "", ""],
    ["D9", "Leak alert ownership", "Portal notification always; SAP case for severity high or duration over 72 hours", "", "", ""],
    ["D10", "Analytics platform", "SAP Datasphere or Business Data Cloud with CDS extraction and Sentryx nightly export", "", "", ""],
    ["D11", "Clevest integration after S/4", "Re-pointed to S/4HANA service order APIs; order types extended for AMI fallback", "", "", ""],
    ["D12", "Systems to be confirmed", "IVR/payments, bill print, GIS, ADMS/OMS/SCADA, reporting: in or out of integration scope", "", "", ""],
    ["D13", "Command authority at cutover", "Only one SAP system may send valve commands; BTP emergency-stop flag per source", "", "", ""],
    ["D14", "Audit retention", "7 years for valve commands and audit; 25 months operational", "", "", ""],
], widths=[0.35, 1.7, 2.4, 0.9, 0.6, 0.55], size=8)
hdr(doc, "9. Pre-workshop Data Requests", 1)
table(doc, ["#", "Item", "From", "Needed by"], [
    ["1", "Interface inventory: name, type, direction, schedule, volume, owner, last incident", "City IT", "2 weeks before"],
    ["2", "Device master extract (device, serial, category, AMI attributes) and Sentryx meter/endpoint export for crosswalk comparison", "SAP lead / AMI ops", "2 weeks before"],
    ["3", "Dunning procedure and disconnection policy documents; notice templates", "Collections", "2 weeks before"],
    ["4", "Bill-cycle calendar; MR validation and estimation configuration", "Billing", "2 weeks before"],
    ["5", "Sentryx alert configuration and last 3 months of alert and command statistics (success, failure, timeout counts)", "AMI ops", "2 weeks before"],
    ["6", "Clevest order types and completion fields; SEW portal integration description", "Clevest / portal owners", "2 weeks before"],
    ["7", "Section F written answers", "Mueller", "1 week before the Mueller session"],
], widths=[0.3, 3.6, 1.4, 1.2])
hdr(doc, "10. Workshop Outputs", 1)
for t_ in ["Completed questionnaire with answers, owners and status per question.",
           "Signed decision log (section 8) with deferred items dated.",
           "Updated to-be architecture diagram with confirmed systems replacing the green 'to be confirmed' boxes.",
           "Action list for Mueller deliverables and for data cleanup.",
           "Design change list for the integration design v1.1 and the data model v1.0."]:
    bullet(doc, t_)

out = r"C:\Users\jnamm\Downloads\NewPort NewWater works\NNWW_AMI_SAP_Discovery_Workshop_Questionnaire_v1.0.docx"
doc.save(out); print("saved", out)
