"""Newport News Waterworks – AMI–SAP Integration Assessment Report (Task 1), structured after the E Source AMI Assessment Study.
Output: NNWW_AMI_SAP_Integration_Assessment_Report_v1.0.docx"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x49, 0x7D); BLUE = RGBColor(0x2E, 0x75, 0xB6); GREEN = RGBColor(0x37, 0x5A, 0x38); ORANGE = RGBColor(0xC5, 0x5A, 0x11)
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
def body(doc, text, italic=False, size=10):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = italic; r.font.size = Pt(size); p.paragraph_format.space_after = Pt(4)
def bullet(doc, text, prefix=None):
    p = doc.add_paragraph(style='List Bullet'); p.paragraph_format.space_after = Pt(1.5)
    if prefix: r = p.add_run(prefix); r.bold = True; r.font.size = Pt(10)
    r2 = p.add_run(text); r2.font.size = Pt(10)
_N = [0]
def numbered(doc, text, restart=False):
    if restart: _N[0] = 0
    _N[0] += 1; p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.35); p.paragraph_format.first_line_indent = Inches(-0.25); p.paragraph_format.space_after = Pt(1.5)
    r = p.add_run(f"{_N[0]}.  "); r.bold = True; r.font.size = Pt(10); r2 = p.add_run(text); r2.font.size = Pt(10)
def caption(doc, text):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = True; r.font.size = Pt(8.5); r.font.color.rgb = GREYTX; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
def note(doc, text, kind="NOTE"):
    colors = {"NOTE": GREEN, "IMPORTANT": ORANGE, "EVIDENCE": BLUE}
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3); r = p.add_run(f"{kind}: "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = colors[kind]
    r2 = p.add_run(text); r2.italic = True; r2.font.size = Pt(9.5); r2.font.color.rgb = colors[kind]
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
def landscape(doc):
    s = doc.add_section(WD_SECTION.NEW_PAGE); s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = s.page_height, s.page_width; s.left_margin = s.right_margin = Inches(0.7)
def portrait(doc):
    s = doc.add_section(WD_SECTION.NEW_PAGE); s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = s.page_height, s.page_width; s.left_margin = s.right_margin = Inches(1.0)

doc = Document()
for s in doc.sections: s.top_margin = s.bottom_margin = Inches(0.9); s.left_margin = s.right_margin = Inches(1.0)
doc.styles['Normal'].font.name = 'Calibri'; doc.styles['Normal'].font.size = Pt(10)

# ── cover ──────────────────────────────────────────────────────────────────
for _ in range(5): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Advanced Metering Infrastructure (AMI)\nSAP Integration Assessment Study"); r.bold = True; r.font.size = Pt(24); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Task 1: Assessment Report\nfor\nNewport News Waterworks"); r.font.size = Pt(16); r.font.color.rgb = BLUE
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Integrating AMI features and functions into SAP Utilities with the existing Mueller Sentryx / Mi.Net infrastructure"); r.font.size = Pt(11); r.italic = True; r.font.color.rgb = GREYTX
for _ in range(2): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("September 2026"); r.font.size = Pt(12)
doc.add_page_break()

hdr(doc, "Purpose and Applicability of this Document", 1)
body(doc, "This document records the assessment of how Newport News Waterworks (Waterworks or the City) can integrate the features and functions of "
     "its existing Mueller advanced metering infrastructure (AMI) into SAP Utilities, today SAP ECC IS-U and in the target state SAP S/4HANA Utilities. "
     "It follows the structure of an AMI assessment study: current-state discovery and gap analysis, IT systems analysis, use case prioritisation, "
     "operations program, financial analysis and roadmap. Unlike a replacement study, the AMI system is retained; the investment under assessment is the "
     "integration, the SAP configuration and the business process change that turn AMI capability into SAP-driven business outcomes.")
hdr(doc, "Document History and Distribution", 2)
table(doc, ["Recipient", "Date", "Version", "Author", "Distribution"], [
    ["Implementation partner – internal", "09/2026", "V0.9", "Solution architecture", "N/A"],
    ["Newport News Waterworks", "", "V1.0", "Solution architecture", "Email"],
], widths=[2.0, 0.8, 0.8, 1.6, 1.3])
hdr(doc, "Evidence Classification", 2)
table(doc, ["Classification", "Meaning"], [
    ["Confirmed project fact", "Stated by Newport News, City Council material, the 2026 SAP modernisation procurement, or Mueller for this deployment"],
    ["Supplier platform capability", "Documented by Mueller for Mi.Net, Sentryx and RDM technology; not necessarily enabled identically on every Newport News endpoint"],
    ["Architecture interpretation", "A technically plausible mapping of the confirmed environment to standard SAP Utilities AMI patterns"],
    ["Recommendation", "Proposed future-state guidance, not a statement of current implementation"],
    ["To be confirmed", "Items the discovery workshop (companion questionnaire) must resolve before build"],
], widths=[1.8, 4.7])
note(doc, "Newport News-specific interface implementations, screen configurations, security roles, Mueller API specifications and cost figures are not public. Where this report gives numbers for planning, it states the basis and marks them as estimates to be validated.", "EVIDENCE")
doc.add_page_break()

hdr(doc, "Table of Contents", 1)
for t_ in ["Acronyms and Terminology", "1. Executive Summary", "2. Introduction (purpose, scope, background)", "3. Technology and State of the Industry",
           "4. Program Goals and Objectives", "5. Discovery and Gap Analysis", "6. IT Systems Analysis (current state, future state, integrations)",
           "7. Use Case Review and Prioritisation (meter-to-cash, beyond meter-to-cash)", "8. AMI Operations and Master Data Program", "9. Financial Analysis",
           "10. AMI–SAP Integration Roadmap", "Appendix A. Interface Catalogue", "Appendix B. Discovery Items and Sources"]:
    bullet(doc, t_)
hdr(doc, "Acronyms and Terminology", 1)
table(doc, ["Acronym", "Term", "Definition"], [
    ["AMI", "Advanced metering infrastructure", "Smart meters, two-way communication network and head-end and data management systems"],
    ["AMS", "Advanced metering system", "SAP's name for the head-end / meter data system that SAP integrates with (here: Sentryx)"],
    ["BPEM", "Business process exception management", "SAP Utilities component that turns process failures into managed clarification cases"],
    ["BTP", "SAP Business Technology Platform", "SAP's cloud platform; here used for Integration Suite, API Management and Event Mesh"],
    ["CEP / portal", "Customer engagement portal", "SEW MyServices at Newport News"],
    ["CIS", "Customer information system", "SAP ECC IS-U today; SAP S/4HANA Utilities in the target state"],
    ["CSR", "Customer service representative", "–"],
    ["DMA", "District metered area", "Operational grouping of meters for water-loss analysis"],
    ["HES", "Head-end system", "Receives meter data from the AMI network; Sentryx for Newport News"],
    ["M2C", "Meter-to-cash", "Business processes from reading a meter to collecting revenue"],
    ["MDMS / MDUS", "Meter data management system / meter data unification and synchronisation", "SAP's term for the external meter data system; Sentryx plays this role directly"],
    ["NRW", "Non-revenue water", "Water produced but not billed"],
    ["RDM", "Remote disconnect meter", "Mueller meter with an internal valve operable over the network"],
    ["VEE", "Validation, estimation and editing", "Rules that make meter data fit for billing"],
], widths=[0.9, 2.0, 3.6])

# ── 1 Executive summary ───────────────────────────────────────────────────
doc.add_page_break()
hdr(doc, "1. Executive Summary", 1)
body(doc, "Newport News Waterworks completed a system-wide AMI deployment in May 2024: approximately 133,500 Mueller meters reporting 24 hourly reads a day "
     "over a 900 MHz LoRaWAN network of 34 collectors and about 100 repeaters, with more than 120,000 meters fitted with internal remote-disconnect valves, "
     "the largest such deployment in the United States. The Mueller Sentryx platform is the head end and operational data store. SAP ECC IS-U is the "
     "customer and billing system, integrated with Sentryx through a mix of Mueller built-in integration, scheduled file transfers and API calls, and with "
     "Clevest for field work. The City is now procuring the modernisation of SAP to S/4HANA Utilities.")
body(doc, "The question this assessment answers is not whether to replace the AMI, but how to make SAP the driver of every AMI-enabled business process on "
     "the existing infrastructure, and how to do it once, in a way that survives the S/4HANA transition. The findings are:")
bullet(doc, " The AMI network and Sentryx already deliver the data and the remote-control capability the business needs. The gap is on the SAP and integration side: the current interfaces are a point-to-point mixture without a canonical model, without end-to-end correlation of remote commands, and without governed exception handling.", "Capability is not the gap; integration is.")
bullet(doc, " SAP Utilities ships a complete AMI framework (advanced metering system definition, capability groups, enterprise services for master data, reads, connection status and events, disconnection order statuses and mass activities, BAdIs). Newport News can run every priority use case on that framework rather than on custom code.", "SAP's standard AMI framework covers the use cases.")
bullet(doc, " Building the integration layer on SAP BTP against ECC now, and re-pointing it to S/4HANA at cutover, avoids rebuilding the AMI interfaces twice and removes the current file-based links.", "Build once on BTP, switch once at migration.")
bullet(doc, " Newport News executed about 90,000 service orders in 2018, 65 percent of them truck rolls for non-payment cut-offs, reconnects or reads. With more than 120,000 remote valves, the benefit of SAP-driven remote execution is already largely captured; the remaining value is in reliability, auditability, customer contact and the elimination of manual reconciliation between systems.", "The benefit case is operational integrity, not truck rolls alone.")
body(doc, "Based on these findings, the assessment recommends:")
for t_ in ["Adopt the target architecture in section 6.2: SAP S/4HANA Utilities as commercial system of record, Sentryx as AMI operational system of record, SAP BTP as the only integration path, Clevest for field fallback, SEW for customer engagement.",
           "Implement the eleven end-to-end processes and eighteen interfaces specified in the companion End-to-End Integration Design v1.1, using SAP's AMI enterprise services and disconnection framework.",
           "Run the discovery workshop (companion questionnaire) to confirm the current interface inventory, remote-disconnect policy, daily read timing and the systems marked 'to be confirmed'.",
           "Establish an AMI operations and master data program (section 8) so that the SAP-to-Sentryx identifier crosswalk, valve-state reconciliation and event handling are owned and measured.",
           "Sequence the work with the S/4HANA program (section 10): BTP layer and processes against ECC in phase 1, endpoint switch and Clevest re-pointing in phase 2, analytics and AI-assisted exception handling in phase 3."]:
    numbered(doc, t_, restart=t_.startswith("Adopt"))
table(doc, ["Planning metric", "Indicative value", "Basis"], [
    ["AMI meters in scope", "133,500", "2026 procurement (confirmed)"],
    ["Remote-disconnect meters", ">120,000", "2026 procurement (confirmed)"],
    ["Hourly readings per day", "≈3.2 million", "133,500 × 24 (derived)"],
    ["Interfaces in target state", "18 (7 standard SAP AMI services, 11 custom-defined flows)", "Integration Design v1.1"],
    ["Integration program duration", "12–15 months to S/4HANA-ready state, aligned to the S/4 program", "Roadmap section 10"],
    ["Order of magnitude program cost", "To be populated from the data workbook (section 9); driven by integration build, SAP configuration and change management, not hardware", "Section 9"],
], widths=[2.0, 2.6, 1.9])

# ── 2 Introduction ─────────────────────────────────────────────────────────
hdr(doc, "2. Introduction", 1)
hdr(doc, "2.1 Document Purpose", 2)
body(doc, "Newport News Waterworks operates a modern, fully deployed AMI system and is modernising its SAP platform. The purpose of this report is to assess "
     "how the AMI features (hourly reads, on-demand reads, remote disconnect and reconnect, leak and usage analytics, meter and network events, "
     "network operations) can be integrated into SAP Utilities business processes on the existing infrastructure, to identify the gaps between the "
     "current integration and that target, and to set out goals, priorities, an operations program, financial considerations and a roadmap. It serves "
     "as the foundation for the design and build phases, including the vendor and Mueller engagement, and the S/4HANA integration scope.")
hdr(doc, "2.2 Scope", 2)
body(doc, "The engagement comprises three tasks: assessment, design and build. This report covers the assessment task:")
for t_ in ["Stakeholder analysis across customer service, billing, collections, meter operations, AMI operations, IT and field services",
           "Technology and state-of-the-industry review for AMI-to-CIS integration and SAP's AMI framework",
           "Program goals and objectives",
           "Discovery and gap analysis: business processes, integration, data, operations",
           "IT systems analysis: current and future state architecture, integration catalogue",
           "Use case review and prioritisation",
           "AMI operations and master data program",
           "Financial analysis framework",
           "Integration roadmap aligned to the S/4HANA program"]:
    bullet(doc, t_)
body(doc, "Out of scope: replacement or expansion of the AMI network and meters, Sentryx internal configuration, rate design, and Clevest and portal product changes beyond their integration.")
hdr(doc, "2.3 Background", 2)
body(doc, "Newport News Waterworks is a regional water provider owned and operated by the City of Newport News, Virginia, serving more than 410,000 people in "
     "Newport News, Hampton, Poquoson, York County and part of James City County across a service area of more than 250 square miles with over 133,000 "
     "metered accounts. The area's shipbuilding, military and aerospace employment creates a high-turnover housing market: more than half of premises "
     "are rentals, and move-in and move-out volumes are correspondingly high.")
body(doc, "Before AMI the utility read meters every other month through contracted meter readers and struggled with schedule reliability and estimated "
     "bills. In 2018 the meter operations team performed over 90,000 service orders, 65 percent of them truck rolls for non-payment cut-offs and reconnects "
     "or reads. The AMI program was funded from December 2019 ($5 million Phase I) and October 2020 ($9 million), piloted with 1,234 meters in 2020, "
     "deployed from March 2021 and completed system-wide in May 2024, with a WIFIA loan invitation of $24 million supporting the project. Mueller "
     "remote-disconnect meters were selected specifically to eliminate truck rolls for connect, disconnect and read work, and the customer portal was "
     "upgraded in parallel to give customers hourly, daily and monthly usage and opt-in leak alerts.")
body(doc, "The 2026 SAP modernisation procurement describes the current landscape: SAP ECC IS-U closely integrated with Sentryx through built-in "
     "integrations, scheduled file transfers and API calls for billing reads, on-demand reads, remote disconnect and reconnect, move-in and move-out and "
     "real-time master-meter and meter-status updates; and Clevest field mobile integrated with SAP in two-way real time for service orders, routing, "
     "reprioritisation and completion.")

# ── 3 Technology ───────────────────────────────────────────────────────────
hdr(doc, "3. Technology and State of the Industry", 1)
body(doc, "A technology session for Waterworks staff covers the current landscape of AMI-to-CIS integration and the relevant SAP capabilities. The points that matter for this assessment are summarised here.")
table(doc, ["Topic", "State of the industry", "Relevance to Newport News"], [
    ["AMI-to-CIS integration pattern", "Utilities are moving from file-based nightly exchanges to API and event-driven integration mediated by an integration platform with a canonical data model, so that the CIS is insulated from head-end vendor changes", "The current Sentryx–ECC mix of built-in, file and API links is the pattern being retired industry-wide; SAP BTP Integration Suite is SAP's supported way to do this for S/4HANA"],
    ["MDMS versus direct head-end integration", "Single-vendor water utilities with straightforward billing reads increasingly integrate the head end directly with the CIS; a separate MDMS is justified by multi-vendor networks, complex VEE or settlement", "Sentryx as head end and operational store integrated directly with SAP is appropriate; no MDMS is recommended"],
    ["SAP AMI framework", "SAP Utilities (ECC EhP 5 onward and S/4HANA) provides the advanced metering system model, capability groups, enterprise services for device master data, meter reading, connection status and smart meter events, disconnection orders with remote statuses, and BAdIs for every step", "Every priority use case in section 7 maps to a standard SAP object; custom development is limited to enhancements and the BTP mappings"],
    ["Remote service control governance", "Regulators and auditors expect remote disconnects to be traceable from authorisation to device confirmation, with explicit unknown states and field fallback", "The SAP disconnection document and order statuses (remote requested / executed) plus a BTP audit store provide this without custom tables"],
    ["Interval data placement", "Hourly interval data stays in the head end or an analytics platform; the CIS receives billing-relevant reads and business events", "3.2 million readings a day must not be loaded into SAP; SAP receives daily midnight reads and billing reads"],
    ["Customer engagement", "Portals now deliver hourly usage, leak alerts, and self-service start/stop; integration with the CIS covers account linkage and requests", "SEW MyServices already provides this; the integration assessment keeps the portal fed from Sentryx and linked to SAP accounts"],
    ["Analytics", "Cloud data platforms consolidate AMI, CIS and network data for non-revenue water, DMA analysis and forecasting", "SAP Datasphere or Business Data Cloud fed by CDS extraction and Sentryx exports"],
], widths=[1.4, 2.7, 2.4])

# ── 4 Goals ─────────────────────────────────────────────────────────────────
hdr(doc, "4. Program Goals and Objectives", 1)
body(doc, "Goals were derived from the Waterworks strategic plan, the AMI program's stated objectives, the 2026 procurement and the operational context. They are to be confirmed and ranked in the discovery workshop.")
for t_, pre in [
    (" Every AMI-enabled process (reads, on-demand reads, disconnect, reconnect, move-in/out, events) is initiated, tracked and completed in SAP with a full audit trail, with Sentryx executing and SAP recording confirmed outcomes.", "1. SAP-driven, auditable AMI processes."),
    (" Replace the file and point-to-point integration with governed APIs and events on SAP BTP behind a canonical AMI model, so that the S/4HANA migration is an endpoint switch and future head-end changes do not touch SAP.", "2. One integration layer that survives the S/4HANA migration."),
    (" Daily midnight reads for all meters validated in SAP by 06:30 with first-pass success of at least 97 percent; billing reads always available before cycle cut-off; a single identifier crosswalk between SAP and Sentryx with fewer than 0.1 percent mismatches.", "3. Data accuracy and integrity."),
    (" Remote disconnect and reconnect success of at least 95 percent within 30 minutes; every failure routed to Clevest automatically; no truck rolls for reads or valve operations that the network can perform.", "4. Operational efficiency."),
    (" Leak and high-usage alerts reach the customer through the portal and, where policy requires, customer service through a case; disputes are resolved from interval evidence.", "5. Customer engagement and protection."),
    (" AMI, SAP and network data available in one analytics platform for non-revenue water, DMA analysis, consumption and revenue forecasting.", "6. Water system operations and planning."),
    (" Remote valve operations restricted to authorised roles and approved workflows, with segregation between eligibility and execution and an emergency stop.", "7. Security and control."),
    (" The integration program funded within the S/4HANA modernisation, with benefits measured against the 2018 service order baseline and current manual reconciliation effort.", "8. Financial efficiency."),
]:
    bullet(doc, t_, pre)

# ── 5 Gap analysis ──────────────────────────────────────────────────────────
hdr(doc, "5. Discovery and Gap Analysis", 1)
body(doc, "Discovery to date has used the public program record, the 2026 procurement, Mueller platform documentation and SAP standard material; the companion "
     "discovery workshop questionnaire completes it with Waterworks and Mueller. The current-state picture is of a healthy AMI network and a "
     "functioning but ungoverned integration. Key findings:")
bullet(doc, " The 2024 completion, 24 hourly reads per meter, built-in redundancy for 80 percent of the area and endpoint storage of more than a year of data mean read completeness is a network operations matter, not an integration one.", "AMI performance is not the constraint.")
bullet(doc, " Built-in Mueller integration, scheduled files and API calls coexist without a documented inventory, canonical model or single monitoring point. Any change in ECC, S/4HANA or Sentryx risks silent breakage.", "Integration is a mixture without governance.")
bullet(doc, " Public material confirms remote disconnect and reconnect are automated with SAP, but not whether SAP records device-level confirmation, how timeouts are handled, or how failures reach Clevest. This is the highest-risk gap because valve commands affect physical service.", "Remote command lifecycle is not visible end to end.")
bullet(doc, " Meter serial, SAP device, Mueller endpoint id and point of delivery are maintained in two systems; no reconciliation control is documented.", "Identifier crosswalk ownership is unclear.")
bullet(doc, " Leak alerts reach customers through the portal; whether they reach customer service as work, and who owns them, is not defined.", "Event and alert ownership is informal.")
bullet(doc, " Interval history is in Sentryx and presented in the portal; there is no consolidated analytics platform joining AMI, SAP and network data for non-revenue water or forecasting.", "Analytics are siloed.")
bullet(doc, " The S/4HANA procurement is the natural point to fix the above; doing it as a like-for-like interface migration would carry the gaps forward.", "The S/4HANA program is the window.")
table(doc, ["Category", "Key findings", "Details / observations"], [
    ["Service area and reads", "133,500 meters read hourly; monthly billing; midnight register read available daily", "Read data is abundant; the design question is which reads SAP consumes and when (daily midnight read by 06:00 to be confirmed)"],
    ["Remote service control", ">120,000 remote valves; disconnect/reconnect automated with SAP", "Command lifecycle, confirmation handling, retry and Clevest fallback undocumented; audit trail to be verified"],
    ["Integration", "Built-in integration, files and APIs; no inventory or canonical model", "Migration risk; no single monitoring; duplicate-command protection unknown"],
    ["Master data", "SAP owns device and installation; Sentryx owns endpoint; both hold copies", "No reconciliation control; crosswalk quality unknown"],
    ["Work order management", "Clevest integrated two-way in real time with SAP", "Strength to retain; re-pointing to S/4HANA APIs required; AMI failure context in orders to be added"],
    ["Events and alerts", "Portal delivers leak and usage alerts; Sentryx holds device and network events", "No defined path from event to SAP case; storm handling undefined"],
    ["Customer engagement", "SEW MyServices with hourly usage, alerts, start/stop", "Account linkage and request flow to SAP to be confirmed"],
    ["Analytics", "Sentryx analytics and reports; enterprise reporting to be confirmed", "No consolidated platform; non-revenue water and DMA analysis not systematised"],
    ["Security and roles", "Meters carry no PII; network has multiple security layers", "Role separation for valve commands in SAP and Sentryx to be confirmed"],
    ["S/4HANA transition", "Procurement under way in 2026", "Interface inventory, crosswalk freeze, command authority and parallel validation to be planned"],
], widths=[1.3, 2.4, 2.8])
caption(doc, "Table 5-1 Gap analysis findings")

# ── 6 IT systems ────────────────────────────────────────────────────────────
landscape(doc)
hdr(doc, "6. IT Systems Analysis", 1)
body(doc, "The IT systems analysis maps the current systems and integrations related to meter reading, meter-to-cash and meter asset processes, and proposes the "
     "future-state architecture that will serve as the basis for the design phase scope. Systems shown in green are to be confirmed in discovery.")
hdr(doc, "6.1 Current State Architecture", 2)
for t_ in ["SAP ECC IS-U, with SAP CRM for customer interaction, is the customer information and billing system.",
           "Mueller Sentryx is the AMI head end and operational meter data platform; Mi.Net (900 MHz LoRaWAN) is the field network; the Mueller NOC monitors it.",
           "Clevest is the field mobile work order system, integrated with SAP in two-way real time.",
           "SEW MyServices is the customer portal with hourly usage and leak alerts.",
           "Peripheral systems that may be affected and are to be confirmed: IVR and payment services, bill print or e-bill, GIS, ADMS/OMS/SCADA, water modelling, enterprise reporting."]:
    bullet(doc, t_)
doc.add_picture(SCR + r"\arch_current.png", width=Inches(9.6))
caption(doc, "Figure 6-1 Current state architecture diagram (reconstructed; green systems and 'Frequency ?' notes to be confirmed)")
doc.add_page_break()
hdr(doc, "6.2 Future State Architecture", 2)
body(doc, "The future state keeps every existing platform and adds one: SAP BTP as the governed integration layer. SAP S/4HANA Utilities replaces ECC IS-U as "
     "the commercial system of record and drives the AMI processes through its standard AMI framework; Sentryx remains the AMI operational system of "
     "record; Clevest is re-pointed to S/4HANA service order APIs; SAP Datasphere or Business Data Cloud is added for analytics. No hourly interval data "
     "is replicated into SAP.")
doc.add_picture(SCR + r"\arch_tobe.png", width=Inches(9.6))
caption(doc, "Figure 6-2 Future state architecture diagram")
body(doc, "Table 6-1 summarises the integrations in Figure 6-2. Source and destination follow the direction of the business data; message flows have acknowledgements and asynchronous results as described in the End-to-End Integration Design v1.1.")
table(doc, ["Source", "Destination", "Typical integration method", "Description"], [
    ["SAP", "Sentryx", "SAP AMI enterprise services (SOAP) → BTP → Sentryx Installation API", "Device create/change/retire, installation location, measurement task and point-of-delivery assignment"],
    ["Sentryx", "SAP", "Webhook → BTP → SAP registered-notification service", "Endpoint registered on the network with first read"],
    ["Sentryx", "SAP", "Billing API bulk or file → BTP → SAP result upload (bulk)", "Daily midnight register reads for all meters; bill-cycle reads on order"],
    ["SAP", "Sentryx", "SAP meter reading order service → BTP → Sentryx Billing/Consumption API", "Scheduled and on-demand meter reading orders and cancellations"],
    ["SAP", "Sentryx", "SAP result create/change → BTP → Sentryx", "Corrected and manual reads sent back"],
    ["SAP", "Sentryx", "SAP connection status change request → BTP API Management → Sentryx Device Control API", "Remote disconnect and reconnect commands with correlation id"],
    ["Sentryx", "SAP", "Webhook or poll → BTP → SAP confirmation; Event Mesh topic", "Command result with actual valve state (26 → 27)"],
    ["Sentryx", "SAP / SEW", "Events → BTP Event Mesh → SAP smart meter event service; portal API", "Leak and high-usage alerts, meter and network events"],
    ["SAP", "Clevest", "Existing real-time integration (re-pointed to S/4HANA APIs)", "Service orders for field fallback; completions with valve state and reading"],
    ["SAP", "Sentryx", "Notification → BTP → Sentryx", "Valve state changed manually in the field"],
    ["Sentryx / SAP", "BTP", "REST pulls and OData", "Daily master data and valve state reconciliation"],
    ["SAP / Sentryx", "Datasphere / BDC", "CDS delta extraction; scheduled export", "Reads, events, commands, cases; interval history, DMA and pressure"],
    ["SAP", "ADMS / OMS", "BTP iFlow (new if no interface exists)", "Outage alerts derived from power-fail events, aggregated in storm mode"],
    ["SEW portal", "SAP", "API (existing pattern, to be confirmed)", "Start/stop requests, account linkage"],
], widths=[1.0, 1.1, 3.2, 4.2], size=8)
caption(doc, "Table 6-1 AMI system integrations (functional; vendor-specific methods after Mueller documentation)")
body(doc, "After the S/4HANA cutover the following can be retired: the Sentryx built-in integration to ECC and the scheduled file transfers, the ECC custom interface programs and jobs, and any manual reconciliation spreadsheets between SAP and Sentryx.")

# ── 7 Use cases ──────────────────────────────────────────────────────────────
portrait(doc)
hdr(doc, "7. Use Case Review and Prioritisation", 1)
body(doc, "Use cases are separated into meter-to-cash (M2C) and beyond-M2C categories. For each, the table records how it is served today, the SAP process "
     "in the target design that delivers it, and a proposed priority for confirmation in the workshop (5 = highest). Unlike a replacement study, many "
     "M2C use cases are already live; the value of the target state is that they become SAP-driven, governed and auditable.")
hdr(doc, "7.1 Meter-to-Cash Use Cases", 2)
table(doc, ["Category", "Functional use case", "Description", "Today", "Target SAP process", "Priority"], [
    ["Customer service", "Automated meter reading", "Daily midnight reads and bill-cycle reads collected through AMI and posted in SAP", "Live", "P2", "5"],
    ["Customer service", "On-demand read for move-in / move-out / inquiry", "CSR obtains a near-real-time read from the office", "Live", "P3, P6", "5"],
    ["Collections", "Remote disconnect for non-payment", "Dunning creates document and order; command executed and confirmed; audit", "Live (confirmation handling to confirm)", "P4", "5"],
    ["Collections", "Remote reconnect after payment", "Reconnect within minutes of clearance with safety checks", "Live", "P5", "5"],
    ["Customer service", "Move-in / move-out orchestration", "Final read, vacancy disconnect, move-in reconnect and read", "Partly", "P6", "5"],
    ["Customer service", "Verify service is off at disconnected premises", "Consumption on a disconnected or vacant premise raises a revenue-protection case", "No", "P8, register rule", "4"],
    ["Customer service", "Customer leak detection and management", "Continuous-flow alerts to the customer and, per policy, a case to customer service", "Portal only", "P7", "5"],
    ["Customer service", "Bill adjustment due to leak", "Interval evidence used for adjustment decisions", "Manual", "P7, P11", "4"],
    ["Customer service", "Customer high-bill inquiry", "Usage comparison and on-demand read from the cockpit", "Partly", "P3, P11", "4"],
    ["Customer service", "Vacant premise consumption monitoring", "Zero-consumption expectation on vacant premises", "No", "P8", "4"],
    ["Customer service", "Zero consumption on active account", "Stuck or failed meter detection", "Partly (Sentryx)", "P2, P8", "4"],
    ["Operations", "Meter communications oversight", "Non-communicating endpoints and collector health visible; field work when persistent", "Sentryx / NOC", "P8, P10", "4"],
    ["Operations", "Tamper detection and management", "Tamper events raise revenue-protection cases and hold remote commands", "Sentryx only", "P8", "4"],
    ["Customer service", "Off-cycle billing", "Final billing from daily reads without a field read", "Live", "P2, P6", "4"],
    ["Operations", "Meter installation, replacement and removal", "Device lifecycle synchronised between SAP, Sentryx and Clevest", "Partly", "P1, P9", "5"],
    ["Operations", "Master data reconciliation", "Daily comparison of SAP and Sentryx identifiers and valve state", "No", "P10", "5"],
], widths=[0.9, 1.4, 2.0, 0.7, 0.8, 0.5], size=8)
caption(doc, "Table 7-1 Meter-to-cash use cases")
hdr(doc, "7.2 Beyond Meter-to-Cash Use Cases", 2)
table(doc, ["Category", "Functional use case", "Description", "Target", "Priority"], [
    ["Engineering", "Distribution system loss analysis", "Combine production, DMA inflow and AMI consumption to model non-revenue water", "Sentryx DMA API → Datasphere", "4"],
    ["Engineering", "Enhance AWWA water loss analysis", "Accurate billed and unbilled authorised consumption and apparent loss tracking", "Datasphere with SAP billing data", "4"],
    ["Engineering", "Hydraulic model enhancement", "Actual aggregated usage per model node from AMI data", "Sentryx export → water modelling", "3"],
    ["Engineering", "Pressure monitoring and DMA management", "Pressure sensor data with DMA association for leak localisation", "Sentryx Pressure API → operations analytics", "3"],
    ["Finance", "Consumption forecasting", "Daily data for consumption trends and rate-class analysis", "Datasphere", "3"],
    ["Finance", "Revenue forecasting", "Aggregated consumption by rate class for revenue prediction", "Datasphere with SAP billing", "3"],
    ["Operations", "Outage awareness from meter events", "Power-fail events aggregated by feeder to ADMS/OMS", "P8, storm mode", "3"],
    ["Customer service", "AI-assisted exception resolution", "Agent on BTP diagnoses VEE and AMI cases and proposes or executes resolutions under policy", "Phase 3 (companion AI design)", "3"],
    ["Customer", "Advanced customer programs", "Vacation shutoff, usage budgets, conservation programs through the portal", "SEW with SAP request flow", "2"],
], widths=[1.0, 1.6, 2.3, 1.1, 0.5], size=8)
caption(doc, "Table 7-2 Beyond meter-to-cash use cases")

# ── 8 Operations program ───────────────────────────────────────────────────
hdr(doc, "8. AMI Operations and Master Data Program", 1)
body(doc, "For a utility with a new and functioning AMI, the operations program is less about meter box maintenance and more about keeping the three systems that "
     "describe each meter in agreement, keeping remote operations trustworthy, and keeping endpoints communicating. The program has five components.")
hdr(doc, "8.1 Current Program and Findings", 2)
for t_ in ["Meter operations already performs installations, replacements and remote operations with Clevest; the deployment completed in 2024 so the fleet is young and warranty-covered.",
           "Sentryx and the Mueller NOC provide network monitoring; the City's own visibility of non-communicating endpoints and its response process are to be confirmed.",
           "Device master data lives in SAP, endpoint data in Sentryx; the process for keeping them aligned at installation, replacement and node swap is to be confirmed, and no reconciliation report is documented.",
           "Remote disconnect and reconnect run daily at volume; the exception path (timeouts, valve mismatch, repeated failures) and its ownership are to be confirmed.",
           "Endpoint battery and node lifecycle (15–20 years) and the replacement strategy for meters and nodes together have not been documented publicly."]:
    bullet(doc, t_)
hdr(doc, "8.2 Recommendations", 2)
for t_, pre in [
    (" Assign a data owner per identifier (serial, SAP device, endpoint id, point of delivery); run the daily reconciliation; treat mismatches as cases with SLAs; freeze and clean the crosswalk before S/4HANA migration.", "1. Master data and crosswalk governance."),
    (" Define the command lifecycle states, timeouts, retry rules and the field fallback in policy; monitor orders stuck in 'remote requested'; reconcile valve state daily; review command audit monthly.", "2. Remote operations control."),
    (" Define what counts as an alert versus a warning; assign owners per category (customer service, revenue protection, field metering, AMI operations); adopt storm mode for mass communication loss.", "3. Event and alert operations."),
    (" Track endpoints silent for more than three days, collector and repeater health, and read completeness by 06:30; convert persistent silence to field work automatically.", "4. Network health management."),
    (" Plan meter and node replacement together on a 15–20 year horizon with warranty tracking in SAP; standardise installation completion data from Clevest (endpoint id, valve state, reading, photo).", "5. Endpoint lifecycle and replacement strategy."),
]:
    bullet(doc, t_, pre)
table(doc, ["KPI", "Target", "Source"], [
    ["Daily read completeness by 06:30", "≥ 98.5 %", "Read confirmations"],
    ["Endpoints communicating in last 24 h", "≥ 99 %", "Sentryx networking / reconciliation"],
    ["Billing-read first-pass success", "≥ 97 %", "SAP meter reading validation"],
    ["Remote disconnect / reconnect success within 30 min", "≥ 95 %", "Command results"],
    ["Median / P95 command completion", "< 5 min / < 20 min", "Command results"],
    ["Master data mismatches", "< 0.1 %", "Reconciliation"],
    ["Leak alerts acknowledged within 48 h", "≥ 90 %", "BPEM"],
    ["AMI exceptions converted to field work", "Trend down", "Service orders"],
], widths=[2.8, 1.6, 2.1])

# ── 9 Financial ──────────────────────────────────────────────────────────────
hdr(doc, "9. Financial Analysis", 1)
body(doc, "The financial analysis for an integration program differs from a replacement study: there is no meter or network capital, and the benefits are "
     "operational integrity, avoided rework and the incremental value of processes that the AMI can support but SAP does not yet drive. The objective is "
     "a realistic and conservative result. This section defines the model; the figures are populated from the data collection workbook with Waterworks "
     "before the design phase.")
hdr(doc, "9.1 Program Scope Modelled", 2)
for t_ in ["SAP configuration of the AMI framework and the disconnection process; enhancements (BAdIs, workflow, service order automation); Fiori cockpit",
           "SAP BTP integration layer: API Management, eighteen integration flows, Event Mesh, canonical model, monitoring; subscription costs",
           "Sentryx API enablement and Mueller professional services for the transition from the built-in integration",
           "Clevest re-pointing to S/4HANA APIs; portal integration alignment",
           "Analytics platform (Datasphere or Business Data Cloud) and models for non-revenue water and forecasting",
           "Program management, testing (including a Mueller sandbox), change management and training",
           "Phase 3 option: AI-assisted exception resolution on BTP"]:
    bullet(doc, t_)
hdr(doc, "9.2 Methodology", 2)
body(doc, "The model captures one-time costs (design, build, test, cutover), recurring costs (BTP subscriptions, Mueller API fees, support) and quantified benefits "
     "over a 10-year horizon aligned to the SAP platform lifecycle, producing net present value, payback and cost per meter. All assumptions are reviewed "
     "with Waterworks staff. Benefits are only counted where a measurable baseline exists.")
hdr(doc, "9.3 Financial Model Case Assumptions", 2)
table(doc, ["Area", "Assumption to populate", "Source"], [
    ["Base", "Meter count 133,500; remote valves >120,000; discount rate per City policy; 10-year horizon", "Confirmed / City finance"],
    ["Expenditure", "Effort by object from the WRICEF inventory (Integration Design section 16) × blended rates; BTP subscription per service; Mueller fees", "Partner estimate, SAP and Mueller quotes"],
    ["Benefits – service orders", "2018 baseline: ~90,000 service orders, 65 % truck rolls; current truck roll count after AMI; residual truck rolls avoidable by SAP-driven automation and fallback rules", "Waterworks meter operations"],
    ["Benefits – reconciliation and rework", "Hours spent today on manual reconciliation of SAP and Sentryx, billing exceptions from read or master data mismatches, re-bills", "Billing and AMI operations"],
    ["Benefits – leak and revenue", "Leak adjustment volume and value; consumption on vacant or disconnected premises recovered; non-revenue water reduction attributable to DMA analytics", "Customer service, engineering"],
    ["Benefits – avoided migration cost", "Cost of migrating the current interfaces like-for-like to S/4HANA versus building once on BTP", "S/4HANA program estimate"],
    ["Risk", "Contingency 10–15 % on build; Mueller API readiness as the main schedule risk", "Partner"],
], widths=[1.4, 3.6, 1.5])
hdr(doc, "9.4 Estimated Costs and Benefits", 2)
table(doc, ["Cost component", "Basis", "Indicative range"], [
    ["SAP configuration and enhancements", "WRICEF items C-AMI-01, E-AMI-01/02, D-AMI-01", "To be populated"],
    ["BTP integration build", "18 flows, API proxies, canonical model, monitoring", "To be populated"],
    ["BTP subscriptions (annual)", "Integration Suite, Event Mesh, API Management, Datasphere", "To be populated"],
    ["Mueller services and API fees", "Transition from built-in integration; sandbox", "To be populated"],
    ["Clevest, portal, analytics", "Re-pointing, feeds, models", "To be populated"],
    ["Program, test, change, contingency", "12–15 months; two cutover rehearsals", "To be populated"],
], widths=[2.2, 2.8, 1.5])
table(doc, ["Benefit", "Description", "Estimated annual benefit"], [
    ["Truck-roll avoidance (residual)", "Remote reads and valve operations that still generate field work today due to integration gaps", "To be populated"],
    ["Reconciliation and rework reduction", "Manual SAP–Sentryx reconciliation, billing exceptions and re-bills eliminated by the crosswalk and VEE controls", "To be populated"],
    ["Leak adjustment reduction", "Earlier customer notification and case handling", "To be populated"],
    ["Revenue protection", "Consumption on vacant or disconnected premises detected", "To be populated"],
    ["Non-revenue water reduction", "DMA and pressure analytics", "To be populated"],
    ["Avoided like-for-like interface migration", "One BTP build instead of ECC migration plus S/4 rebuild", "To be populated"],
], widths=[2.0, 3.0, 1.5])
note(doc, "Do not present net present value or payback until the workbook is populated and reviewed with Waterworks finance. The 2018 service order baseline is the only public quantitative benefit anchor; current volumes after the 2024 completion must be measured before any avoided-cost claim.", "IMPORTANT")

# ── 10 Roadmap ───────────────────────────────────────────────────────────────
hdr(doc, "10. AMI–SAP Integration Roadmap", 1)
hdr(doc, "10.1 Stabilising the Existing Integration", 2)
for t_ in ["Inventory every Sentryx–ECC and ECC–Clevest interface with owner, schedule and failure handling; add monitoring where none exists.",
           "Run a one-off reconciliation of SAP devices and registers against Sentryx meters and endpoints; correct mismatches; establish the daily control.",
           "Document the remote command lifecycle as it works today and close the immediate gaps: explicit timeout handling, duplicate-command protection, Clevest fallback for failures.",
           "Agree alert ownership and a storm procedure with customer service, revenue protection and AMI operations."]:
    bullet(doc, t_)
hdr(doc, "10.2 Programmatic Improvements", 2)
for t_ in ["Establish the AMI operations and master data program (section 8) with KPIs reported monthly.",
           "Adopt the remote-disconnect policy decisions from the discovery workshop into SAP dunning and disconnection configuration.",
           "Obtain Mueller API documentation, security specification and a sandbox tenant; agree the event filter and the daily read delivery method."]:
    bullet(doc, t_)
hdr(doc, "10.3 Integration Implementation Roadmap", 2)
table(doc, ["Phase", "Timing", "Scope", "Exit criteria"], [
    ["0 Discovery and design", "Months 1–3", "Workshop, decision log, Mueller API discovery, design sign-off (Integration Design v1.1, Data Model v1.0), financial workbook", "Signed decision log; Mueller specifications received; funding approved"],
    ["1 Build on BTP against ECC", "Months 3–9", "BTP subaccount, API Management, canonical model, flows for master data, reads, on-demand read, disconnect/reconnect, events, reconciliation; SAP AMI configuration and enhancements in ECC; Clevest fallback orders", "All 18 interfaces tested in QA with the Mueller sandbox; shadow run of daily reads and command results for two bill cycles; built-in integration and files retired"],
    ["2 S/4HANA cutover", "Aligned to the S/4 program (indicatively months 9–15)", "Re-point flows to S/4HANA; migrate AMI attributes with device master; Clevest to S/4 APIs; parallel validation; single command authority switch; two rehearsals", "Billing and remote operations running on S/4HANA with ECC interfaces decommissioned"],
    ["3 Analytics and intelligence", "Months 12–18", "Datasphere or Business Data Cloud models; non-revenue water and DMA analysis; AI-assisted exception resolution in proposal mode, then automated for low-risk categories", "KPIs in section 8 reported from the platform; AI precision targets met per category"],
    ["Ongoing", "Annual", "Roadmap refresh; endpoint lifecycle planning; Mueller platform upgrades; policy review", "–"],
], widths=[1.3, 1.1, 2.6, 1.5], size=8)
note(doc, "The critical path is Mueller's API specification and sandbox. Start that request in month 1; every later phase depends on it.", "IMPORTANT")

# ── Appendices ───────────────────────────────────────────────────────────────
landscape(doc)
hdr(doc, "Appendix A. Interface Catalogue", 1)
table(doc, ["ID", "Interface", "Direction", "Pattern", "Frequency / volume", "Timeout · retry"], [
    ["AMI-01", "Device create / change / retire", "SAP → Sentryx", "SOAP _Out → REST Installation API; confirmation _In", "~150/day", "Async; retry 3 × 5 min; BPEM on final failure"],
    ["AMI-02", "Installation location, measurement task, POD external id", "SAP → Sentryx", "SOAP notifications → Installation API", "~150/day", "Retry 3 ×; reconciliation catches misses"],
    ["AMI-03", "Endpoint registered", "Sentryx → SAP", "Webhook → SOAP _In", "~150/day", "Idempotent on endpoint id"],
    ["AMI-04", "Daily midnight reads", "Sentryx → SAP", "Billing API bulk or SFTP → result bulk create", "133,500/day at 06:00", "3 × 10 min; replay with duplicate check"],
    ["AMI-05", "Meter reading orders and cancellations", "SAP → Sentryx", "SOAP bulk _Out → Billing API", "~6,000/day", "Retry 3 ×"],
    ["AMI-06", "Bill-cycle / order results", "Sentryx → SAP", "Result bulk create _In", "~6,000/day", "As AMI-04"],
    ["AMI-07", "On-demand read", "SAP ↔ Sentryx", "Sync request (60 s) + async result", "~500/day", "Device timeout 15 min; idempotent per open order"],
    ["AMI-08", "Connection status change (disconnect / reconnect)", "SAP → Sentryx", "SOAP _Out → Device Control API", "~250/day; peak 1,000", "Acceptance 30 s; completion 30 min; one auto retry"],
    ["AMI-09", "Command result", "Sentryx → SAP", "Webhook or poll → confirmation _In; Event Mesh", "= AMI-08", "Poll every 60 s for 30 min"],
    ["AMI-10", "Command cancellation", "SAP → Sentryx", "SOAP _Out → Device Control", "Rare", "Sync"],
    ["AMI-11", "Corrected reads to Sentryx", "SAP → Sentryx", "Result create/change → Billing API", "~50/day", "Retry 3 ×"],
    ["AMI-12", "Leak / high-usage alerts", "Sentryx → SAP, SEW", "Event → Event Mesh → event create _In; portal API", "~500/day", "At-least-once with dedupe"],
    ["AMI-13", "Meter and network events", "Sentryx → SAP", "Events → event bulk create _In", "~2,000/day; storm 100k", "Storm mode suppression"],
    ["AMI-14", "Status query / operational ping", "SAP → Sentryx", "Sync REST", "~200/day", "10 s"],
    ["AMI-15", "Reconciliation extract", "Sentryx → BTP; SAP → BTP", "REST pulls + OData", "Daily 04:00", "Report"],
    ["AMI-16", "Valve state manual update", "SAP → Sentryx", "Notification → Installation/Device Control", "~20/day", "Retry 3 ×"],
    ["AMI-17", "Analytics extraction", "SAP → Datasphere; Sentryx → Datasphere", "CDS delta; scheduled export", "Hourly / nightly", "Standard"],
    ["AMI-18", "Service order / completion", "SAP ↔ Clevest", "Existing real-time (re-pointed)", "~150/day", "Existing"],
], widths=[0.6, 1.9, 1.1, 2.4, 1.3, 2.0], size=8)
portrait(doc)
hdr(doc, "Appendix B. Discovery Items and Sources", 1)
body(doc, "Open discovery items are maintained in the companion AMI–SAP Integration Discovery Workshop Questionnaire v1.0 (sections A–F, 64 questions, decision log D1–D14). Sources used for this report:")
for t_ in ["City of Newport News – Smart Meters program page and Welcome New Customer 2026",
           "City of Newport News – SAP System Integration RFP 26-2778-1108 (2026): current landscape, meter counts, hourly reads, remote valves, LoRaWAN, collectors and repeaters, Sentryx–SAP and Clevest integration",
           "City Council records: December 2019 Phase I appropriation; October 2020 appropriation and initial deployment; November 2021 work session",
           "EPA WIFIA – City of Newport News Waterworks AMI project ($24 million invitation, FY2019)",
           "Mueller / Ferguson – Newport News remote disconnect deployment case study",
           "Mueller Systems – Sentryx Water Intelligence Platform, Mi.Net, Mi.Node, MNC collector, repeater, 420 RDM and cellular node documentation",
           "SAP – AMI Integration for Utilities: Disconnection and Reconnection Process (AMI 2.0); AMI enterprise services documentation; AMI use cases for S/4HANA; AMI BAdI reference",
           "Companion deliverables: Sentryx AMI – SAP End-to-End Integration Design v1.1; Sentryx – SAP AMI Data Model v1.0; Solution Architecture diagrams (Existing, To-Be); Discovery Workshop Questionnaire v1.0"]:
    bullet(doc, t_)

out = r"C:\Users\jnamm\Downloads\NewPort NewWater works\NNWW_AMI_SAP_Integration_Assessment_Report_v1.0.docx"
doc.save(out); print("saved", out)
