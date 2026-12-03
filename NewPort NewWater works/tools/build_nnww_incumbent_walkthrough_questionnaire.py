# -*- coding: utf-8 -*-
"""NNWW – Discovery questionnaire for the incumbent integrator walkthrough of the Sentryx/AMI integration layer.
Usage: python build_nnww_incumbent_walkthrough_questionnaire.py [out_dir]
"""
import os, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUTDIR = sys.argv[1] if len(sys.argv) > 1 else "1-solution-design"
os.makedirs(OUTDIR, exist_ok=True)
OUT = os.path.join(OUTDIR, "NNWW_Incumbent_Integrator_Walkthrough_Questionnaire_Sentryx_AMI_v1.0.docx")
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
def bullet(t, lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if lead: r = p.add_run(lead); r.bold = True
    p.add_run(t); p.paragraph_format.space_after = Pt(2)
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
    table(["#", "Question", "What it decides in the target design", "Evidence to request", "Answer / owner / date"], rows, [1.6, 9.0, 6.6, 5.2, 4.1], fs=8, first_fill="EAF2FC")

# ---------------------------------------------------------------- cover / intro
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Newport News Waterworks"); r.font.size = Pt(14); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Incumbent Integrator Walkthrough – Discovery Questionnaire"); r.bold = True; r.font.size = Pt(22); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Mueller Sentryx / AMI integration layer, middleware and operations on SAP ECC (PU1)"); r.font.size = Pt(13); r.font.color.rgb = BLUE
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Version 1.0  |  14 September 2026  |  Companion to ‘Sentryx Integration Flows – Current State and Standard Mapping v1.0’ and the RICEFW Disposition Register v1.0"); r.font.size = Pt(9.5); r.font.color.rgb = GREY

hdr("How to use this questionnaire")
body("Purpose: capture, in three working sessions with the incumbent application-support provider, the technical facts about the current Sentryx integration that RFP Attachment A does not contain (program names, jobs, file layouts, endpoints, volumes, failure behaviour). The answers complete the current-state flow cards CF-1 to CF-6, confirm the disposition of the 37 AMI-BR3 programs, and de-risk the transition of application support required by RFP §5.")
body("Each question states what it decides in the target design and which evidence to ask for. Evidence should be collected as exports (not screenshots) into the project SharePoint under 5-rfp/discovery. Where the incumbent cannot answer, record ‘unknown’ and the name of the NNWW person who might know; do not leave blanks.")
table(["Session", "Duration", "Participants", "Sections", "Pre-reads / preparation"], [
    ["1 – Landscape, middleware, operations", "3 h", "Incumbent Basis and PI leads, NNWW IT (SAP admin, network/security), integrator architect", "A, B, H, I", "Attachment A §1.4–1.7; SM37 job export; PI Integration Directory export; STRUST certificate list"],
    ["2 – Sentryx flows: commands and master data", "4 h", "Incumbent IS-U/AMI developer(s), NNWW metering and billing leads, Mueller technical contact (optional), integrator AMI lead", "C, D, E, F", "Program source or technical documentation of the AMI-BR3 layer; sample CIS/sync files; disconnection order type config"],
    ["3 – Sentryx flows: reads, events, front office, RICEFW walk-through", "4 h", "Incumbent IS-U developer, NNWW billing and customer service leads, integrator functional leads", "E (cont.), F, G, J", "Sample billing request/response and event files; SE16 counts of custom tables; RICEFW Disposition Register (review dispositions marked Review)"],
], [4.5, 2.0, 8.0, 2.5, 9.5], fs=8.5)
body("Numbering: questions are numbered continuously (A-01 … J-nn) so answers can be referenced from the flow cards and the disposition register.", italic=True, size=9, color=GREY)

# ---------------------------------------------------------------- sections
qsection("A", "Landscape, environments and transports",
 "Confirms the starting point for conversion and the transition plan.",
 [("Confirm the current system landscape for PU1 (DEV/QA/PRD, sandbox), release and SP levels, database, OS, and the planned server refresh mentioned in Attachment A (Windows 2016 / SQL 2016). Is the refresh complete?", "Conversion prerequisites; whether a sandbox copy exists for ISU_AMI activation tests", "SAP system list (SM51/System → Status), landscape diagram"),
  ("Which clients exist per system and what is the client strategy (config client, unit test client, training client)?", "Transport and test strategy", "Client list SCC4"),
  ("Where are custom developments transported from and how are transports approved (ChaRM in Solution Manager 7.2?)", "Change control during dual-run; ChaRM → Cloud ALM transition", "ChaRM process description, last 12 months transport list"),
  ("Is there any AMI-related configuration or code in the CRM 7.0 system (IC launch points, AMI status views)?", "Scope of CRM retirement for AMI functions", "CRM transaction launcher and UI component list for AMI"),
  ("Which SAP Notes or OSS cases are open for the Sentryx integration or IS-U meter reading?", "Known defects to avoid carrying over", "Case list from SAP for Me")])

qsection("B", "Middleware, connectivity, certificates and security",
 "Everything that sits between SAP and Sentryx today; decides the Integration Suite and API Management set-up.",
 [("Which Sentryx interfaces run through PI 7.5 and which are direct HTTP calls from ABAP (SM59 destinations, CL_HTTP_CLIENT)? List each with its PI interface name or RFC destination.", "Which flows need Cloud Connector vs direct BTP-to-Sentryx connectivity", "PI Integration Directory export; SM59 destination list of type G/H"),
  ("Describe the Sentryx API authentication in use (client certificate, API key, OAuth token, basic). Where are credentials stored (STRUST PSE, secure store, custom table)?", "API Management policy design; keystore migration", "STRUST PSE list; SSF/secure store entries"),
  ("The RFP states the Sentryx certificate now changes daily. Which certificate is this (server TLS chain, client certificate, token signing)? How is it detected and updated today, by whom, and what happens when it is missed?", "Certificate-rotation automation and alerting in Integration Suite", "Runbook or ticket history for certificate updates"),
  ("What are the SFTP servers, paths, file naming conventions, retention and the account used for the daily files (billing request/response, CIS sync, Sentryx sync, events)? Who owns the SFTP server (NNWW or Mueller)?", "SFTP adapter configuration and cutover of file paths", "AL11 directory list; SFTP host details; sample of each file"),
  ("Which network paths exist between the SAP data centre and Sentryx (AWS)? IP allow-lists, proxies, firewall rules, private links?", "RISE / BTP network design; allow-list changes", "Firewall rule list for Sentryx endpoints"),
  ("Are there rate limits or bulk-size limits imposed by Sentryx that the current programs respect (batch sizes, pauses)?", "iFlow batching parameters", "Code comments or Mueller guidance"),
  ("How are integration errors surfaced today (e-mail distribution lists, AMI exception dashboard, PI alerting)? Who receives them and what is the response procedure?", "Alerting design and support model (RFP §8)", "E-mail templates, recipient lists, sample error mails"),
  ("Is there a Sentryx sandbox or test tenant connected to the SAP QA system? How is test data kept in sync?", "Test strategy for the standard flows", "Test tenant URLs and accounts")])

qsection("C", "Flow CF-1 – Remote disconnection and reconnection",
 "Decides the AMI disconnection configuration, the guard rules, and the retirement of 17 programs.",
 [("Walk through the end-to-end path from dunning run to valve close: which dunning activity creates the disconnection document and order, which order type(s) and disconnection reasons are used, and where the custom ‘send to Sentryx’ program picks them up.", "Disconnection activity configuration for EAMIDISCSEND01; order types for AMI processing", "Dunning procedure/activity config (FPVA), order type config, program selection logic"),
  ("What are the exact selection criteria in ‘Send SO to SENTRYX – Disconnections’ (dunning level, amount thresholds, customer class, exclusions such as medical, moratorium dates, weather feed)?", "Guard rules for BAdI ISU_AMI_MANUAL_DISCONNECT and the moratorium calendar", "Selection screen variants; code extract"),
  ("How many remote disconnect and reconnect commands are sent per day/month, and what is the success, failure and ‘no response’ rate?", "Volume sizing, cap for first month of standard execution", "12-month statistics from the exception dashboard or custom tables"),
  ("How does SAP learn the outcome today: polling interval of ‘Get SO status from SENTRYX’, timeout, retry rules, and what status values Sentryx returns (queued, sent, acknowledged, completed, failed)?", "Confirmation mapping to codes 10/20; UNKNOWN handling; status query (F7)", "Program logic; sample API responses"),
  ("What happens on a failed or timed-out command today (manual retry, Clevest order, e-mail)? How often does this occur?", "Rescheduling rules (EAMIDISCRESCH01) and Clevest fallback", "Exception dashboard extracts"),
  ("Why do three ‘repair disconnection document status’ programs exist? Which situations leave documents stuck in status 01 or with wrong statuses?", "Whether the standard lifecycle removes the root cause; residual data-fix needs at cutover", "Run frequency and record counts of the repair programs"),
  ("Describe the custom dunning table (type CUST) – structure, who reads it, and whether any report or interface depends on it.", "Retirement of the table; replacement by standard dunning history/CDS", "Table definition (SE11), usage where-used list"),
  ("How is the reconnection after full payment triggered (payment lot event, FI-CA event, batch)? Is partial payment handled? Who approves manual reconnections?", "Reconnection order creation on payment; approval design", "Event/FM list; ‘Report for partial payment’ logic"),
  ("How are third-party cut-offs (HRSD file, JCSA API, York) received, converted to orders and sent to Sentryx or Clevest? What do the counterparties receive back and when?", "Third-party disconnection reasons and outbound status flows on Integration Suite", "HRSD file layout, JCSA API spec, sample exchanges"),
  ("Is the read at the moment of disconnect/reconnect stored as a meter reading result, and with which reason code?", "Read handling in flow F6/F4", "Sample documents (EL28/EL31)"),
  ("Which users run manual sends (‘Manual Run’) and mass creations, and under which authorisation? Is there a second-approver step anywhere?", "Role design, SoD and Process Automation approvals", "Role assignments for the programs"),
  ("Are there meters excluded from remote disconnection (no valve, large meters, critical customers, hydrants)? How is this flagged in SAP today?", "Capability groups WATER_RDM vs WATER_RD; device-category flags", "Device category/characteristic list")])

qsection("D", "Flow CF-2 – Move-in and move-out valve operations",
 "Decides the BRFplus order-determination rules and the retirement of the CRM-triggered order programs.",
 [("Walk through a move-in from CRM/SEW to valve open: which program creates which order type, what decides remote vs field vs install-meter, and how hydrant meters differ.", "Decision tables DT_MOVE_IN / DT_MOVE_OUT", "Program logic of the six move-in/out order programs; order type config"),
  ("On move-out, when is the valve closed (same day, after final read, deferred N days, never for certain customer classes)?", "Move-out policy in the standard flow", "Business rule documentation"),
  ("How is the move-in/move-out read obtained and posted (‘start reads’ in the API response, custom update of the move document)?", "Read via F5 on-demand or MNRR of the move date", "Code extract; sample move-in with read"),
  ("What are the daily volumes of move-ins, move-outs and transfers, split by channel (CRM, SEW portal, mass tools)?", "Volume assumptions for SCv2 and Integration Suite", "Move-in/out statistics reports (last 12 months)"),
  ("What does ‘Force move-out missing reads’ correct, and how often?", "Whether standard estimation removes the need", "Run history"),
  ("Which move-in/out workflows (validation, deposit posting, reversal, date change) interact with the Sentryx orders?", "Workflow disposition (Review items W-01…W-07)", "Workflow definitions and task list")])

qsection("E", "Flows CF-3 and reads – Billing request/response, midnight reads, VEE",
 "Decides the F4/F5 read design, identification variants and the VEE rule baseline.",
 [("Provide the layouts and a sample of the billing request and billing response files. Which identifier is used (SAP device number, serial, Sentryx meter ID, endpoint ID)?", "Order-driven identification and crosswalk key", "Sample files with field descriptions"),
  ("At what time do the request and response jobs run, and what is the schedule for meter reading order creation per portion?", "06:00 MNRR timing model; job chain", "SM37 job list with variants"),
  ("Does Sentryx already produce a daily midnight register read for all meters? Is it exported today and unused?", "Feasibility of the daily 06:00 register read (flow F4)", "Mueller export configuration"),
  ("How are implausible reads handled (validation classes, tolerance limits, manual correction from CRM)? What share of reads is implausible?", "VEE rules R01–R16 calibration; BPEM categories", "EL29 statistics; validation class config"),
  ("What does ‘Update EABL with actual meter read date for cross-meter scenario’ correct, and why is a direct table update needed?", "Whether the standard result service removes it", "Code extract; record counts"),
  ("How are non-AMI meters (if any remain) read and uploaded? How many are there?", "Residual manual/legacy read path", "Device counts by category"),
  ("Why is the MRU route sequence still maintained and sent to Sentryx (‘Optimize MRU sequence’, CIS file)? Does Sentryx use it?", "Retirement of route-sequence tooling", "Mueller confirmation"),
  ("What are the current estimation rules for missing reads at billing, and how many bills per cycle are estimated?", "Estimation design in VEE; billing KPIs", "Estimated-read statistics"),
  ("Is there an on-demand read capability used today (CSR-triggered)? How is it invoked and how long does it take?", "Flow F5 timeout and user experience in SCv2", "Program/API call details")])

qsection("F", "Flows CF-4 and CF-5 – Master data synchronisation (CIS file and Sentryx sync file)",
 "Decides the SMDS mapping, the crosswalk build and the EN-01 decision.",
 [("Provide the CIS file layout (full and delta) with every field, its SAP source and whether Sentryx actually consumes it. Which customer/PII fields are included?", "SMDS replication mapping; PII minimisation", "Layout document; sample full and delta files"),
  ("How is the delta determined (change pointers, date fields, custom table)? What is the daily delta volume?", "SMDS trigger equivalence; volume", "Program logic; file sizes"),
  ("Provide the Sentryx sync file layout and the list of SAP fields updated by ‘Upload Mueller’s meter master data’ (node number, valve number, install date, endpoint status).", "Which attributes must stay in SAP vs Sentryx; inbound confirmation/registered mapping", "Layout; code extract"),
  ("Where are node/endpoint numbers stored in SAP (equipment characteristic, custom field, custom table)? How many devices have ‘NONE’ or mismatched values today?", "Crosswalk build and data-quality workload (Phase 2)", "SE16 counts; ‘Cross meter check’ and ‘meter node’ tool outputs"),
  ("How does a meter exchange run today (SWAP file, mass order creation, closure)? How many exchanges per year and who supplies the file?", "Device replacement + SMDS delta; retention of a thin campaign tool", "Last campaign files and counts"),
  ("How are new meters created in SAP (vendor file program) and when does Sentryx learn about them – before or after installation?", "Migration Cockpit device object; registered-notification (F3) timing", "Vendor file layout; process description"),
  ("Is the Sentryx Installation API upsert-capable, i.e. can one call create or update a meter/endpoint/service point regardless of prior state?", "EN-01 activity-stamping decision", "Mueller API documentation")])

qsection("G", "Flow CF-6 – Meter alerts and events",
 "Decides the event configuration, BPEM categories and the storm rules.",
 [("Provide the event file layout, the alarm types delivered, and the mapping table from alarm type to service order type used by ‘Tool to create service orders for AMI meter events’.", "ZEDM_VEE_EVTCFG configuration; order types", "Layout; mapping table; sample file"),
  ("How many events arrive per day on a normal day and during a storm or network outage? How are duplicates and repeated alarms handled?", "Storm-mode thresholds; de-duplication rules E01–E14", "Daily counts for 12 months"),
  ("Which alarms create field orders today and what share of those orders are closed without action?", "Persistence thresholds; which categories go to BPEM/case instead of field", "Order statistics by alarm type"),
  ("Are leak alerts communicated to customers today (letter, SEW notification, call)? By whom?", "Proactive leak case in SCv2 and SEW notification", "Process description"),
  ("Does anyone use Sentryx dashboards for events directly (NOC, metering group)? Which events should never reach SAP?", "Filter list in the events iFlow", "User list; Sentryx event categories")])

qsection("H", "Batch jobs, custom tables and monitoring",
 "Decides the target job chains and what data must be migrated or archived.",
 [("Export the full SM37 job list for the AMI/Sentryx programs with variants, schedules, predecessors and average runtimes.", "Job chain design in S/4 (Cloud ALM job monitoring)", "SM37 export; job documentation"),
  ("List all custom tables used by the AMI-BR3 layer (dunning CUST, metrics, order status sync, node mapping) with row counts and whether any hold data needed after cutover.", "Migration/archiving of custom tables; retirement", "SE11 list; SE16 counts"),
  ("Which custom transactions/dashboards do end users run daily (AMI exception dashboard, mobility dashboard, integration performance)? Who uses them and for what decisions?", "Fiori/BPEM replacement coverage; training", "Usage statistics (ST03N)"),
  ("What KPIs are reported on the AMI integration today (read success rate, command success, exceptions), and where (Confluence extract)?", "CDS KPI design", "Metric definitions; sample dashboard"),
  ("What are the top ten recurring incidents on the Sentryx integration in the last 12 months, and their root causes?", "Risk register; test scenarios", "Ticket export")])

qsection("I", "Support model and transition",
 "Supports the RFP §5 transition plan and §8 support model.",
 [("Who supports each Sentryx flow today (L1/L2/L3), with what SLAs, and which activities are manual daily tasks (file moves, restarts, certificate updates)?", "Transition RACI; automation targets", "Support runbooks; shift schedule"),
  ("Which knowledge artefacts exist (technical specs, runbooks, test scripts, interface documents) and where are they stored?", "Knowledge-transfer scope", "Document index"),
  ("Which Mueller contacts and support channels are used for integration issues, and what is Mueller’s change-notification process for API changes?", "Vendor management in the target operating model", "Contact list; notification history"),
  ("What licences, accounts or tools owned by the incumbent (monitoring tools, SFTP accounts, service users) must be transferred before they leave?", "Transition checklist", "Account inventory")])

qsection("J", "RICEFW disposition walkthrough (items marked Review)",
 "Confirms or corrects the dispositions in the RICEFW Disposition Register v1.0 for the AMI, move-in/out, USPS/address and storeroom groups.",
 [("For each AMI-BR3 program in the register: confirm the description, note the technical name, last run date and whether it is still used. Mark any program the business would keep even after the standard AMI framework is live, with the reason.", "Final disposition per program", "Program list with technical names and last-run dates"),
  ("Meter-exchange campaign tooling (SWAP file, mass order creation, scrap tool): can the Migration Cockpit and standard device replacement cover the next campaign, or is a thin report required?", "Retain vs replace decision", "Campaign process description"),
  ("Move-in/out and owner-allocation workflows: which validations are business-critical and must survive in S/4 workflow or SCv2 rules?", "Workflow disposition", "Workflow task list with validation rules"),
  ("USPS/address programs: which of the ~20 programs run monthly today, and would a USPS-certified address validation service through Integration Suite replace them?", "Consolidation to 3 jobs or service", "Job schedule; USPS file subscription details"),
  ("Pick-ticket dashboards (AME, Cityworks): which functions exceed standard reservation/goods-issue apps?", "MM storeroom disposition", "Dashboard functional description")])

hdr("Appendix – Artefacts to request before session 1")
table(["#", "Artefact", "System / tool", "Format"], [
    ["1", "Custom program list in the Z/Y namespace with technical names, descriptions, last change and last run", "SE80/ST03N/SUIM", "Excel"],
    ["2", "Background job list with variants, schedules and runtimes for AMI, meter reading, billing and dunning jobs", "SM37", "Excel"],
    ["3", "PI Integration Directory export for all Sentryx, SEW, Clevest, HRSD, JCSA, Datamatx interfaces", "PI 7.5", "XML/Excel"],
    ["4", "RFC/HTTP destinations to Sentryx, SEW, Clevest and counterparties", "SM59", "Excel"],
    ["5", "Certificate list and PSEs used for Sentryx", "STRUST", "Excel"],
    ["6", "Sample files: billing request, billing response, CIS full and delta, Sentryx sync, meter events, HRSD cut-off, SWAP file, vendor meter file", "SFTP / AL11", "Files + layouts"],
    ["7", "Custom table list with row counts (AMI, dunning CUST, metrics, order sync, node mapping)", "SE11/SE16", "Excel"],
    ["8", "Disconnection order types, disconnection reasons, dunning procedures and activities in use", "SPRO / FPVA", "Config export"],
    ["9", "Device categories, register groups and characteristics for AMI meters; device counts by category", "EG01 / IQ09", "Excel"],
    ["10", "AMI exception dashboard and command statistics for the last 12 months", "Custom transaction", "Excel"],
    ["11", "Incident and change tickets for the Sentryx integration, last 12 months", "ITSM (Solution Manager)", "Excel"],
    ["12", "Support runbooks, interface specifications and test scripts for the AMI layer", "Document repository", "Documents"],
], [1.0, 14.0, 5.0, 3.5], fs=8.5)

f = doc.sections[0].footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = f.add_run("NNWW Incumbent Integrator Walkthrough Questionnaire – Sentryx/AMI v1.0  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)
doc.save(OUT); print("written", OUT, "questions:", QN[0])
