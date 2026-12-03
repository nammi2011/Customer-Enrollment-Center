"""NNWW – Reduced-scope design delta (SAP Integration Suite only). Output: NNWW_Integration_Design_Delta_ReducedScope_v1.0.docx"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x49, 0x7D); BLUE = RGBColor(0x2E, 0x75, 0xB6); ORANGE = RGBColor(0xC5, 0x5A, 0x11); GREEN = RGBColor(0x37, 0x5A, 0x38)
WHITE = RGBColor(0xFF, 0xFF, 0xFF); BLACK = RGBColor(0, 0, 0); GREYTX = RGBColor(0x59, 0x59, 0x59); GREY_R = "EBF3FB"; NAVY_H = "1F497D"
SCR = r"C:\Users\jnamm\AppData\Local\Temp\claude\C--Users-jnamm-OneDrive-Documents-MDMS-BTP\b7097148-cada-4a15-a30c-b6b2958f4530\scratchpad"

def set_bg(c, hx):
    tcPr = c._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd'); shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hx); tcPr.append(shd)
def cp(c, text, bold=False, color=None, size=8.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = c.paragraphs[0]; p.alignment = align; r = p.add_run(text); r.bold = bold; r.font.size = Pt(size); r.font.color.rgb = color or BLACK
def hdr(doc, text, level=1):
    p = doc.add_heading(text, level=level); col = {1: NAVY, 2: BLUE}.get(level, NAVY); sz = {1: 15, 2: 12.5}.get(level, 11)
    for r in p.runs: r.font.color.rgb = col; r.font.size = Pt(sz)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6); p.paragraph_format.space_after = Pt(3)
def body(doc, text, size=10):
    p = doc.add_paragraph(); r = p.add_run(text); r.font.size = Pt(size); p.paragraph_format.space_after = Pt(4)
def bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet'); p.paragraph_format.space_after = Pt(1.5); r = p.add_run(text); r.font.size = Pt(10)
def note(doc, text, kind="NOTE"):
    colors = {"NOTE": GREEN, "IMPORTANT": ORANGE, "DECISION": BLUE}
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3); r = p.add_run(f"{kind}: "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = colors[kind]
    r2 = p.add_run(text); r2.italic = True; r2.font.size = Pt(9.5); r2.font.color.rgb = colors[kind]
def caption(doc, text):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = True; r.font.size = Pt(8.5); r.font.color.rgb = GREYTX; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
def table(doc, cols, rows, widths=None, size=8.5):
    t = doc.add_table(rows=0, cols=len(cols)); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    row = t.add_row()
    for i, c in enumerate(cols): set_bg(row.cells[i], NAVY_H); cp(row.cells[i], c, True, WHITE, size, WD_ALIGN_PARAGRAPH.CENTER)
    for n, vals in enumerate(rows):
        row = t.add_row()
        for i, v in enumerate(vals):
            if n % 2: set_bg(row.cells[i], GREY_R)
            cp(row.cells[i], v, i == 0, None, size)
    if widths:
        t.autofit = False
        for i, w in enumerate(widths): t.columns[i].width = Inches(w)
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

doc = Document()
for s in doc.sections: s.top_margin = s.bottom_margin = Inches(0.9); s.left_margin = s.right_margin = Inches(1.0)
doc.styles['Normal'].font.name = 'Calibri'; doc.styles['Normal'].font.size = Pt(10)

p = doc.add_paragraph(); r = p.add_run("Newport News Waterworks – Sentryx AMI ↔ SAP\nDesign Delta: Reduced Scope (SAP Integration Suite only)"); r.bold = True; r.font.size = Pt(18); r.font.color.rgb = NAVY
p = doc.add_paragraph(); r = p.add_run("Changes to the End-to-End Integration Design v1.1 when SAP BTP is limited to Integration Suite (Cloud Integration, API Management, Integration Advisor; Event Mesh optional) and no other BTP service is used"); r.font.size = Pt(10.5); r.font.color.rgb = BLUE
table(doc, ["Attribute", "Value"], [
    ["Document", "Design Delta – Reduced Scope v1.0"], ["Date", "14 September 2026"],
    ["Baseline", "Sentryx AMI – SAP End-to-End Integration Design v1.1; Solution Architecture To-Be; AI Agent Configuration Cookbook v1.0"],
    ["Rule", "Only sections listed here change; everything else in v1.1 stands. Where a section is not mentioned it is unaffected."],
], widths=[1.4, 5.1])

hdr(doc, "1. Decision", 1)
note(doc, "D17 – Phase 1 and 2 of the AMI–SAP integration are delivered with SAP Integration Suite as the only SAP BTP service. The AI-assisted case resolution agent (CAP, HANA Cloud, AI Core, Build Process Automation, Task Center) and the consolidated analytics platform (Datasphere / Business Data Cloud) are deferred to a separate decision after production stabilisation. Event Mesh is used only if licensed as an Integration Suite capability; otherwise asynchronous flows use Cloud Integration JMS queues and Sentryx polling or webhooks.", "DECISION")
body(doc, "Rationale: every interface in the design is deliverable on Integration Suite; the deferred components were never integration. This keeps the S/4HANA migration critical path short, reduces subscriptions to Integration Suite and Cloud Connector, and leaves the option to add the agent and analytics later without touching the interfaces.")

hdr(doc, "2. Architecture", 1)
doc.add_picture(SCR + r"\tobe_reduced.png", width=Inches(6.5))
caption(doc, "Reduced-scope to-be architecture. BTP box limited to Integration Suite; analytics platform and AI agent deferred.")
table(doc, ["Component in v1.1", "Reduced scope", "Effect"], [
    ["API Management", "Retained (Integration Suite capability)", "None"],
    ["Cloud Integration", "Retained", "Takes over the asynchronous fan-out that Event Mesh provided: JMS queues per consumer, scheduled polling of Sentryx command status and events where no webhook exists"],
    ["Integration Advisor", "Retained", "None"],
    ["Event Mesh", "Optional", "If not licensed: no publish-subscribe; case events for the agent are not needed; alerts to the portal go through a Cloud Integration flow"],
    ["Cloud Connector, Destination service", "Retained (platform basics)", "None"],
    ["Alert Notification", "Optional", "Cloud Integration alert e-mails or SAP Solution Manager / Cloud ALM monitoring instead"],
    ["CAP agent, HANA Cloud, AI Core, Build Process Automation, Task Center", "Deferred", "BPEM cases handled by clerks only; no AI proposals; no approval tasks"],
    ["Datasphere / Business Data Cloud", "Deferred", "Analytics from Sentryx reports and SAP CDS analytical views; no cross-system water balance until the platform decision"],
], widths=[1.9, 1.6, 3.0])

hdr(doc, "3. Interface Changes", 1)
table(doc, ["ID", "v1.1 pattern", "Reduced-scope pattern", "Change"], [
    ["AMI-09 Command result", "Webhook or poll → confirmation _In; Event Mesh topic", "Webhook or Cloud Integration poll every 60 s for 30 min → confirmation _In", "Topic removed; behaviour identical"],
    ["AMI-12 Leak / high-usage alerts", "Event → Event Mesh → SAP event _In; portal API", "Cloud Integration flow with JMS queue → SAP event _In and portal API in sequence", "Fan-out in the flow instead of the broker"],
    ["AMI-13 Meter and network events", "Events → event bulk create _In", "Unchanged (daily batch or continuous pull)", "None"],
    ["AMI-15 Reconciliation", "BTP job pulling REST + OData", "ABAP report ZAMI_RECON calling a Cloud Integration flow for the Sentryx side; comparison and cases in SAP", "Logic moves to SAP"],
    ["AMI-17 Analytics extraction", "CDS delta → Datasphere; Sentryx export", "Deferred", "Removed from phase 1–2"],
    ["I-VEE-01 Case events", "S/4 → Event Mesh → CAP agent", "Not built", "Agent deferred"],
    ["I-VEE-04 Proposal decision", "Build Process Automation → CAP", "Not built", "Agent deferred"],
    ["I-VEE-05 Case history export", "S/4 → HANA Cloud vectors", "Not built", "Agent deferred"],
    ["I-VEE-08 LLM and embeddings", "CAP → AI Core", "Not built", "Agent deferred"],
    ["All others (AMI-01…08, 10, 11, 14, 16, 18)", "–", "Unchanged", "None"],
], widths=[1.5, 1.8, 2.2, 1.0], size=8)

hdr(doc, "4. Data and Storage Changes", 1)
table(doc, ["Data", "v1.1 location", "Reduced-scope location"], [
    ["Command audit (correlation id, Sentryx command id, requester, reason, states, valve state, failures)", "BTP audit store (HANA Cloud) + SAP disconnection document", "SAP: disconnection document history plus custom table ZAMI_CMD_LOG written by the confirmation BAdI; Cloud Integration message processing log retained 30 days for technical trace"],
    ["Idempotency store for commands", "Cloud Integration Data Store", "Unchanged"],
    ["Reconciliation results", "BTP + BPEM cases", "SAP table ZAMI_RECON_RESULT + BPEM cases"],
    ["AI policy, feedback, similar-case vectors", "HANA Cloud", "Not created"],
    ["Interval history, DMA, pressure", "Sentryx + Datasphere", "Sentryx only"],
], widths=[2.2, 2.0, 2.3])

hdr(doc, "5. Process Changes", 1)
table(doc, ["Process", "Change"], [
    ["P4 / P5 remote disconnect and reconnect", "None to the SAP side. Timeout handling and status polling implemented in the Cloud Integration flow; the BTP emergency-stop flag becomes an API Management policy toggle"],
    ["P7 leak and high-usage alerts", "Classification (customer-notify, case, both, suppress) implemented as a Cloud Integration lookup against an SAP OData service instead of a HANA policy table"],
    ["P8 events", "Unchanged; storm mode in SAP AMI Event Management as designed"],
    ["P10 reconciliation", "ABAP-driven as above; schedule unchanged (04:00)"],
    ["P11 analytics", "Reduced to Sentryx reports and SAP embedded analytics on CDS views; water balance and DMA analysis deferred"],
    ["BPEM case handling", "Clerk-only; AI hold on cases (ZZ_AI_STATUS) not used; solution processes ZV_AI_APPLY and ZV_REVERT_AI not created"],
], widths=[1.8, 4.7])

hdr(doc, "6. Document and Deliverable Impact", 1)
table(doc, ["Deliverable", "Impact"], [
    ["End-to-End Integration Design v1.1", "Sections 13 (AI agent), 16.2 events I-VEE-01/04/05/08, 18 analytics job, and the AI rows of section 22 marked 'deferred'; section 6 BTP table reduced as in this delta"],
    ["Solution Architecture To-Be slide", "Replaced by the reduced-scope slide for phase 1–2 presentations; the full slide kept as the phase-3 target"],
    ["AI Agent Configuration Cookbook v1.0", "Shelved until decision D17 is revisited"],
    ["BPEM Cookbook v1.0", "Steps C11 (ZZ_AI_* fields may still be created, unused), C15 (event publishing) and C16 AI actions marked optional"],
    ["Data Model v1.0", "AI fields on entities marked optional; no other change"],
    ["Assessment Report v1.0", "Roadmap phase 3 becomes 'AI and analytics – decision after stabilisation'; financial model removes the corresponding cost and benefit lines from phases 1–2"],
    ["Discovery Questionnaire v1.0", "Question A? on Event Mesh licensing added to section A; E09 analytics platform question retained but flagged as phase-3"],
], widths=[2.0, 4.5])

hdr(doc, "7. Cost and Effort Effect (indicative)", 1)
table(doc, ["Item", "v1.1", "Reduced scope"], [
    ["BTP subscriptions", "Integration Suite, Event Mesh, Cloud Foundry runtime, HANA Cloud, AI Core, Build Process Automation, Task Center, Datasphere", "Integration Suite (+ Event Mesh capability if chosen); Cloud Connector"],
    ["Build workstreams", "Integration, SAP configuration, agent (CAP), analytics, portal, cutover", "Integration, SAP configuration, portal, cutover"],
    ["Effort removed", "–", "WRICEF items B-VEE-01/02/03 (agent), A-AMI-01 (analytics), I-VEE-01/04/05/08; roughly the two largest non-SAP workstreams"],
    ["Benefit deferred", "–", "Automated exception resolution; cross-system water-balance analytics"],
], widths=[1.4, 2.6, 2.5])

hdr(doc, "8. Re-entry Conditions for the Deferred Scope", 1)
for t_ in ["Daily read, command and event flows stable in production for two bill cycles with KPIs at target.",
           "Case volumes measured: if BPEM cases per day exceed what the clerk teams close within SLA, the AI agent business case is revisited.",
           "Analytics platform decision taken by the City (Datasphere, Business Data Cloud or other); extraction views then added as interface AMI-17.",
           "Event Mesh licensing confirmed; if adopted, AMI-09 and AMI-12 switch from queues to topics without changing SAP."]:
    bullet(doc, t_)

out = r"C:\Users\jnamm\Downloads\NewPort NewWater works\NNWW_Integration_Design_Delta_ReducedScope_v1.0.docx"
doc.save(out); print("saved", out)
