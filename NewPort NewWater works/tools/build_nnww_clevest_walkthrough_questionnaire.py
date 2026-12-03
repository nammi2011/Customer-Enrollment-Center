# -*- coding: utf-8 -*-
"""NNWW – Discovery questionnaire for the Clevest (field mobile workforce) walkthrough.
Usage: python build_nnww_clevest_walkthrough_questionnaire.py [out_dir]
"""
import os, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUTDIR = sys.argv[1] if len(sys.argv) > 1 else "1-solution-design"
os.makedirs(OUTDIR, exist_ok=True)
OUT = os.path.join(OUTDIR, "NNWW_Clevest_Field_Mobile_Walkthrough_Questionnaire_v1.0.docx")
NAVY = RGBColor(0x1B, 0x2A, 0x49); BLUE = RGBColor(0x1F, 0x6F, 0xD0); GREY = RGBColor(0x5D, 0x6D, 0x7E)
doc = Document()
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10.5); st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for lvl, size, color in ((1, 16, NAVY), (2, 13, BLUE), (3, 11.5, NAVY)):
    h = doc.styles[f"Heading {lvl}"]; h.font.name = "Calibri"; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color; h.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
s0 = doc.sections[0]; s0.orientation = WD_ORIENT.LANDSCAPE; s0.page_width, s0.page_height = Cm(29.7), Cm(21.0)
s0.top_margin = s0.bottom_margin = Cm(1.6); s0.left_margin = s0.right_margin = Cm(1.6)


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_); tcPr.append(shd)
def hdr(t, l=1): return doc.add_heading(t, level=l)
def body(t, italic=False, size=None, color=None, align=None, sa=6):
    p = doc.add_paragraph(); r = p.add_run(t); r.italic = italic
    if size: r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    if align: p.alignment = align
    p.paragraph_format.space_after = Pt(sa); return p
def table(headers, rows, widths, fs=8.5, first_fill=None):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; shade(c, "1B2A49"); r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(fs); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            r = cells[i].paragraphs[0].add_run(str(v)); r.font.size = Pt(fs)
        if first_fill: shade(cells[0], first_fill)
    for row in t.rows:
        for i, w in enumerate(widths): row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2); return t

QN = [0]
def qsection(code, title, intro, questions):
    hdr(f"{code}. {title}", 2)
    if intro: body(intro, italic=True, size=9.5, color=GREY)
    rows = []
    for q, why, ev in questions:
        QN[0] += 1
        rows.append([f"{os.environ.get('QPREFIX','')}{code}-{QN[0]:02d}", q, why, ev, ""])
    table(["#", "Question", "What it decides in the target design", "Evidence / document to request", "Answer / owner / date"], rows, [1.6, 9.0, 6.6, 5.2, 4.1], fs=8, first_fill="F4ECF7")

# ---------------------------------------------------------------- cover / intro
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Newport News Waterworks"); r.font.size = Pt(14); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Clevest Field Mobile Walkthrough – Discovery Questionnaire"); r.bold = True; r.font.size = Pt(22); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Service orders, notifications, scheduling and the AMI field fallback – integration with SAP S/4HANA Utilities and SAP Service Cloud Version 2"); r.font.size = Pt(13); r.font.color.rgb = BLUE
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Version 1.0  |  14 September 2026  |  Companion to the Incumbent Integrator, Mueller and SEW walkthrough questionnaires v1.0 and the Solution Document v1.0 (§5.6 move-in/out determination, §6.5 remote disconnection, §8 interface inventory)"); r.font.size = Pt(9.5); r.font.color.rgb = GREY

hdr("How to use this questionnaire")
body("Purpose: establish how the Clevest Field Mobile Work System integrates with SAP today (Attachment A: four RFC interfaces for service orders and water-quality notifications, real-time two-way, automatic removal of cancelled orders, routing and dynamic reprioritisation; supporting custom programs for sending orders and notifications, mass order status sync, legacy reconnection orders and third-party orders), and how Clevest will connect to S/4HANA Utilities through SAP Integration Suite as the retained field-execution system. Clevest also becomes the fallback for every AMI command that fails or is not remote-capable, and the executor of meter exchanges that feed the standard device replacement and SMDS synchronisation. An SAP Field Service Management evaluation is out of scope for this program.")
body("Each question states the design decision it informs and the evidence to request. Where Clevest (IFS) answers ‘roadmap’, record release and date. Attachment A’s 2018 baseline of about 90,000 service orders per year with 65 % truck rolls is the reference for volume questions.")
table(["Session", "Duration", "Clevest / IFS participants", "NNWW / integrator participants", "Sections"], [
    ["1 – Platform, connectivity, order dispatch and completion", "3.5 h", "Clevest account manager, integration engineer, SAP connector specialist", "NNWW field operations and dispatch leads, NNWW IT, integrator PM/CS and Integration Suite leads", "A, B, C, D"],
    ["2 – Notifications, AMI interplay, scheduling, Service Cloud, cutover", "3 h", "Clevest integration engineer, scheduling product lead", "NNWW metering and customer service leads, integrator AMI and SCv2 leads", "E, F, G, H, I, J"],
], [6.0, 1.8, 7.0, 7.0, 2.5], fs=8.5)

qsection("A", "Platform, contract and roadmap",
 "Confirms the Clevest product baseline and its SAP connector options.",
 [("Which Clevest (IFS) products and versions serve NNWW (Field Mobile Work System, scheduling/optimisation, mobile app platform, back-office dispatch console)? Hosting model, release cadence and how integration-affecting changes are announced?", "Version baseline; change management in the operating model", "Product/release sheet; release-note policy"),
  ("Which SAP connector is used today (Clevest SAP adapter over RFC/BAPI, custom RFC function modules, IDoc)? Is there a supported connector for SAP S/4HANA Utilities (PM/CS orders, IS-U service orders) and does it support SOAP/OData or only RFC?", "Integration Suite adapter choice (RFC adapter vs standard APIs); standard content vs custom mapping", "Connector documentation; reference customers on S/4HANA"),
  ("How many technicians, vehicles and work groups use Clevest, and what is the annual order volume by type (meter service, move-in/out, disconnection, test meters, general, water quality, NSI)?", "Volume assumptions; message-block consumption", "12-month order statistics"),
  ("Is a non-production Clevest environment connected to SAP QA today, and can it be re-pointed to the S/4 QA system?", "Test strategy and parallel run", "Environment list"),
  ("What SLAs apply to the Clevest platform and to the SAP interface (latency for order push, completion post-back)?", "Fallback and alerting design", "Service description")])

qsection("B", "Connectivity and security",
 "Decides Cloud Connector, adapter and credential design.",
 [("How does Clevest connect to SAP today (RFC destination, gateway, user, network path)? Which SAP user/role is used and what authorisations does it hold?", "Technical user and authorisations in S/4; Cloud Connector access control list", "SM59/RFC details; role assignment"),
  ("Does the Clevest connector support connecting through SAP Integration Suite (SOAP/REST endpoints, RFC adapter) rather than directly to the SAP application server? Any constraints on message size or session handling?", "Whether direct RFC is retained or all traffic goes via Integration Suite", "Connector architecture guide"),
  ("Which authentication options exist for Clevest endpoints called from SAP or Integration Suite (basic, certificate, OAuth)? Are outbound calls from Clevest to SAP signed or IP-restricted?", "API Management policies; credential transfer", "Security guide"),
  ("Where is Clevest hosted and which network paths (VPN, allow-lists) exist between SAP, Clevest and mobile devices?", "RISE/BTP network design", "Network requirements"),
  ("Which security attestations does Clevest/IFS provide (SOC 2, ISO 27001)? How are mobile devices secured and what customer data is cached on them?", "RFP §7 compliance; data-protection design", "Attestations; mobile security description")])

qsection("C", "Order dispatch: SAP → Clevest",
 "Decides the outbound order interface on standard S/4 order APIs and the retirement of the custom send programs.",
 [("Walk through an order from creation in SAP to the technician’s device: trigger (order release, custom send program, batch job), latency, and the data set transmitted (order type, operations, customer, premise, device, meter reads, notes, priority, appointment, attachments).", "Outbound mapping from standard service order (PM/CS) data; real-time trigger design", "Interface specification; sample payload"),
  ("List every SAP order type dispatched to Clevest today and the Clevest work type it maps to, including meter service, move-in/out turn-on/off, disconnection/reconnection (field), test meters, general, water-quality, NSI/install meter and hydrant orders.", "Order-type catalogue in S/4 and the BRFplus determination outputs", "Order type mapping table"),
  ("Which custom SAP programs feed Clevest (‘Report to send service order details to Clevest’, ‘Batch job to send notification details’, ‘Send legacy meter recon SOs’, ‘Send 3rd party SOs to Sentryx/Clevest’, ‘Tool to update orders in mass’)? What does each add beyond the standard order data?", "Retirement of custom send/sync programs", "Program descriptions; field lists"),
  ("How are order changes handled after dispatch (reschedule, priority change, address correction, cancellation)? Attachment A says cancelled orders are removed from the technician queue automatically – confirm mechanism and latency.", "Change/cancel message design", "Change/cancel handling description"),
  ("How are the dispatch date and appointment window determined (SAP basic start date, Clevest scheduling)? Can Clevest return the scheduled date/technician to SAP?", "Status feed-back and appointment data for Service Cloud", "Scheduling data flow"),
  ("How are third-party (HRSD/JCSA/York) orders and legacy (non-AMI) reconnection orders distinguished on the device?", "Third-party reason handling", "Work type attributes"),
  ("What validation does Clevest apply on receipt (duplicate order, missing geocode, unknown device)? How are rejects returned to SAP?", "Exception handling and FEH-style post-processing", "Reject codes")])

qsection("D", "Order completion: Clevest → SAP",
 "Decides the inbound completion interface and the device/read data posted to S/4.",
 [("Describe the completion post-back: timing (real-time on completion), data returned (status, completion codes, technician, times, remarks, photos), and how SAP closes the order (technical completion, confirmation, notification completion).", "Inbound completion mapping to standard order confirmation/technical completion", "Interface specification; sample payload"),
  ("For meter work, which device data is returned (removed meter serial and final read, installed meter serial, initial read, register data, device location, valve/node numbers) and which SAP transaction or BAPI applies it (device replacement EG30, installation EG31, meter read EL28)?", "Device replacement + SMDS delta design; read posting via standard results", "Field mapping; BAPI/FM list"),
  ("How are partial completions, ‘unable to complete’ outcomes (no access, dog, unsafe) and follow-up orders handled? Which completion codes exist?", "Completion-code catalogue; rescheduling rules; BPEM cases", "Completion code list"),
  ("Are materials, labour time and vehicle data returned to SAP (PM order confirmation, MM goods issue) or kept in Clevest?", "PM/MM confirmation scope", "Data flow description"),
  ("Attachment A lists a ‘Mobility Dashboard’ in SAP for closing meter, move-in/out, disconnection, test and general orders. Why is manual closure needed and how often is it used?", "Whether standard completion removes the dashboard", "Usage statistics"),
  ("What custom tables in SAP hold Clevest order status (‘Tool to update orders in mass … sync service order status in SAP database table’)? What depends on them?", "Retirement of custom status tables; standard order status", "Table list; usage")])

qsection("E", "Notifications: water quality and other maintenance notifications",
 "Decides the notification interface (PM notifications) and its scope.",
 [("Describe the water-quality notification flow both ways (creation in SAP, dispatch, completion with findings). Which notification types are exchanged today and which could be added (leak investigation from AMI events, backflow tests)?", "PM notification interface on standard APIs; AMI event → notification path", "Interface specification; sample"),
  ("What findings/results data is captured on the device for water-quality work and where is it stored (SAP notification items, Clevest forms, Cityworks)?", "Result data mapping", "Form definitions"),
  ("Are notifications and orders linked in Clevest (notification → order)? How is the link kept with SAP?", "Object linkage in S/4", "Data model")])

qsection("F", "AMI interplay: remote vs field and meter exchanges",
 "Decides the Clevest fallback in flow F6, the field branch of the BRFplus determination and meter-exchange handling.",
 [("When a remote disconnect/reconnect fails today, how does the work reach Clevest (manual order, custom program)? What order type and what information does the technician see (last command status, valve state)?", "Automatic fallback order from the AMI failure path; data set for the technician", "Current fallback procedure; order examples"),
  ("Can a technician operate an AMI valve manually in the field and record it on the device? How would that result reach SAP and Sentryx?", "Manual-action notification to SAP (bulk notification service) and Sentryx", "Device workflow"),
  ("For meter exchanges (AMI ‘SWAP’ campaigns and single exchanges), what does the technician capture and how is the Sentryx endpoint registration triggered today (device, CIS file, Mueller installer app)?", "Device replacement → SMDS delta → endpoint registered (F3); campaign tooling decision", "Exchange process; campaign data"),
  ("Does Clevest integrate directly with Mueller Sentryx or the Mueller installer app (endpoint programming, first read)? If yes, which data flows and who owns it?", "Avoid duplicate master-data paths", "Integration description"),
  ("What share of today’s orders would become remote operations with the standard AMI flows (turn-on/off, reads, disconnections)? What volume remains for field work by type?", "Field volume forecast; scheduling capacity", "Order statistics by type and remote-capability"),
  ("How are safety rules for valve work (pressure, backflow, customer presence) enforced in Clevest forms, and should any of them gate remote commands in SAP?", "Guard rules in BAdI ISU_AMI_MANUAL_DISCONNECT", "Safety checklists")])

qsection("G", "Scheduling, appointments and customer communication",
 "Decides whether appointment slots and technician ETA can be offered in Service Cloud and the portal.",
 [("Does Clevest expose an API for appointment-slot search and booking (capacity, skills, territory) that a CSR in Service Cloud or the SEW portal could call in real time?", "Appointment booking from the Service Cloud case (Scenario 1 of the integrated service-order design)", "Scheduling API documentation"),
  ("How is dynamic reprioritisation used today (same-day inserts, emergencies)? Which priorities and SLAs are configured?", "Priority mapping from case types", "Configuration"),
  ("Can Clevest push technician-en-route/ETA and completion events that Service Cloud or SEW could use for customer notification?", "Event feed for customer communication", "Event/webhook options"),
  ("How are technician skills and territories maintained, and do they depend on SAP data (work centres, planner groups)?", "Master-data alignment", "Configuration"),
  ("How does Clevest use GIS today (map, routing, asset location) and does it rely on SAP technical master data (device location coordinates)?", "TMD geocode quality; GIS interface retention", "Data dependencies")])

qsection("H", "Current integration inventory and operations (Clevest view)",
 "Cross-checks Attachment A’s four Clevest interfaces and the supporting SAP programs.",
 [("List every integration configured between Clevest and NNWW’s SAP (name, direction, mechanism, trigger, monitoring), including any not in Attachment A (attachments, master data, users).", "Complete interface inventory for re-platforming", "Integration configuration"),
  ("What are the most frequent integration failures in the last 12 months (orders not received, completions not posted, duplicates) and how are they detected and resolved?", "Alerting and exception design", "Incident statistics"),
  ("How are SAP-side master data changes (new order types, completion codes, device categories) propagated to Clevest configuration today?", "Configuration governance", "Change process"),
  ("Does Clevest provide API documentation (OpenAPI), a sandbox and a simulator for the integrator?", "Build approach on Integration Suite", "Developer documentation"),
  ("What monitoring, alerting and support channels does Clevest offer; what is the escalation path?", "Operating model (RFP §8)", "Support description")])

qsection("I", "Cityworks, AME and other field systems",
 "Confirms boundaries between Clevest and the other field/work systems.",
 [("Which work is executed in Clevest versus Cityworks (distribution/production repairs, NSI) versus AME (fleet)? Are any orders sent to both systems?", "Routing rules for orders from SAP; no double dispatch", "Work-type ownership matrix"),
  ("Do Clevest completions trigger anything in Cityworks or GIS (asset updates, NSI closure)? Via SAP or directly?", "Integration sequencing", "Data flow description")])

qsection("J", "Service Cloud interplay, cutover and roadmap",
 "",
 [("Has Clevest/IFS integrated with SAP Service Cloud Version 2 or exposed order status to a CRM front end at other utilities? Which patterns are proven?", "Case → order status visibility in the Customer Hub", "Reference architecture"),
  ("Can the current RFC interfaces and the new Integration Suite flows run in parallel for the same order types during the dual-run period without duplicate dispatch?", "Cutover plan per interface", "Parallel-run confirmation"),
  ("What lead time and effort does Clevest need to re-point the SAP connector to S/4 QA/PRD, configure new work types (AMI fallback, leak investigation) and test? Is professional-services effort required and how is it priced?", "Program plan and budget", "Statement of work template"),
  ("Which Clevest/IFS roadmap items are relevant within the program window (S/4 connector, REST APIs, scheduling API, event feeds)?", "Design choices that can rely on standard content", "Roadmap")])

hdr("Appendix – Documents to request from Clevest before session 1")
table(["#", "Document / artefact", "Used for"], [
    ["1", "Interface specifications for all Clevest ↔ SAP interfaces in use for NNWW (orders out, completions in, notifications both ways) with sample payloads and RFC/BAPI names", "Re-platforming on Integration Suite"],
    ["2", "SAP S/4HANA connector documentation (supported protocols, APIs, versions) and reference customers", "Adapter choice"],
    ["3", "Order type ↔ work type mapping, completion-code list, reject-code list", "Order catalogue and exception design"],
    ["4", "Mobile form definitions for meter work, valve work, water quality (fields captured)", "Device/read data mapping"],
    ["5", "Scheduling/appointment API documentation and event/webhook options", "Service Cloud appointment booking; customer notifications"],
    ["6", "12-month statistics: orders by type, completion outcomes, integration incidents", "Volume forecast and risk"],
    ["7", "Security attestations, mobile security description, connectivity requirements", "RFP §7 compliance; network design"],
    ["8", "Environment list and sandbox/simulator access for the integrator", "Test strategy"],
    ["9", "Roadmap and release notes for the next 18 months", "Design dependencies"],
], [1.0, 14.5, 8.0], fs=8.5)

f = doc.sections[0].footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = f.add_run("NNWW Clevest Field Mobile Walkthrough Questionnaire v1.0  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)
doc.save(OUT); print("written", OUT, "questions:", QN[0])
