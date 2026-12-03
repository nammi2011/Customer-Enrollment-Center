# -*- coding: utf-8 -*-
"""NNWW – Mueller Sentryx ↔ SAP integration flows: current-state inventory (custom vs standard) and standard mapping.
Usage: python build_nnww_sentryx_flows_inventory.py [out_dir]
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
OUT = os.path.join(OUTDIR, "NNWW_Sentryx_Integration_Flows_Current_State_and_Standard_Mapping_v1.0.docx")
NAVY = RGBColor(0x1B, 0x2A, 0x49); BLUE = RGBColor(0x1F, 0x6F, 0xD0); GREY = RGBColor(0x5D, 0x6D, 0x7E); RED = RGBColor(0xB0, 0x3A, 0x2E)
doc = Document()
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10.5); st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for lvl, size, color in ((1, 16, NAVY), (2, 13, BLUE), (3, 11.5, NAVY)):
    h = doc.styles[f"Heading {lvl}"]; h.font.name = "Calibri"; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color; h.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for s in doc.sections:
    s.top_margin = s.bottom_margin = Cm(2.0); s.left_margin = s.right_margin = Cm(2.2)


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
def note(t, label="Note", fill="EAF2FC", color=BLUE):
    tb = doc.add_table(rows=1, cols=1); tb.alignment = WD_TABLE_ALIGNMENT.CENTER; c = tb.rows[0].cells[0]; shade(c, fill); p = c.paragraphs[0]
    r = p.add_run(label + ": "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = color; r2 = p.add_run(t); r2.font.size = Pt(9.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
def table(headers, rows, widths=None, fs=8.5):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; shade(c, "1B2A49"); r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(fs); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            txt = str(v); p = cells[i].paragraphs[0]
            if txt.startswith("**"):
                r = p.add_run(txt[2:]); r.bold = True; r.font.size = Pt(fs)
            else:
                r = p.add_run(txt); r.font.size = Pt(fs)
            if txt in ("Custom",): shade(cells[i], "FBECEA")
            if txt.startswith("Standard"): shade(cells[i], "EAF6EE")
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2); return t
def kv(rows, w=(4.2, 12.3), fs=9):
    t = doc.add_table(rows=0, cols=2); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for k, v in rows:
        c = t.add_row().cells; shade(c[0], "EAF2FC")
        r = c[0].paragraphs[0].add_run(k); r.bold = True; r.font.size = Pt(fs)
        r = c[1].paragraphs[0].add_run(v); r.font.size = Pt(fs)
        c[0].width = Cm(w[0]); c[1].width = Cm(w[1])
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
def landscape(on=True):
    s = doc.add_section(WD_SECTION.NEW_PAGE)
    if on: s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Cm(29.7), Cm(21.0)
    else: s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(1.8); s.left_margin = s.right_margin = Cm(1.8)

# ---------------------------------------------------------------- cover
for _ in range(5): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Newport News Waterworks"); r.font.size = Pt(15); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Mueller Sentryx ↔ SAP Integration Flows"); r.bold = True; r.font.size = Pt(26); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Current-State Inventory (custom vs. standard) and Mapping to the SAP Standard AMI Framework"); r.font.size = Pt(14); r.font.color.rgb = BLUE
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Sources: RFP #26-2778-1108 Attachment A (Current System Landscape) and Attachment B (SAP Readiness Check PU1),\nMueller Sentryx reference material, NNWW Integration Flows & Data Structures guide v1.0, SAP AMI Services reference"); r.font.size = Pt(10.5); r.font.color.rgb = GREY
for _ in range(7): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Version 1.0  |  14 September 2026  |  Draft for client validation"); r.font.size = Pt(10.5); r.font.color.rgb = GREY
doc.add_page_break()

# ---------------------------------------------------------------- 1 verdict
hdr("1. Answer in Brief")
body("Every Sentryx integration in the current NNWW landscape is custom. Attachment A lists nine Sentryx interface rows (thirteen when the request/response pairs are counted separately) and about thirty supporting ‘AMI-BR3’ programs. None of them uses the SAP AMI framework: the Readiness Check shows that no ISU_AMI_* business function is active on PU1, so no advanced metering system is defined and none of SAP’s AMI enterprise services can be in use. The flows are custom ABAP programs calling Sentryx APIs directly, plus daily SFTP file exchanges, with error handling by e-mail and custom dashboards.")
table(["Evidence", "What it shows"], [
    ["Readiness Check §2.2 – active business functions (23)", "ISU_UTIL_1, ISU_CRM_1/2, ISU_CA_1-3, ISU_INV_*, ISU_LOC_CI_*, ISU_WASTE_*, FIN_FSCM_BD. No ISU_AMI_1…5 → no AMS, no AMI services, no AMI disconnection processing"],
    ["Attachment A §1.5", "“Through built-in integrations, scheduled file transfers, and API calls, the Sentryx System and SAP Billing System are closely integrated” and “an enhancement between SAP and AMI” for automatic stop/restart of service on non-payment/payment"],
    ["Attachment A §1.7 – interfaces", "All Sentryx rows described as ‘via API method’ from SAP programs or ‘SFTP file on daily basis’; all rated High complexity"],
    ["Attachment A §1.9 – enhancements", "About 30 programs prefixed ‘AMI-BR3’, ‘AMI IDA’, ‘AMI:’ that send orders, poll status, repair disconnection documents, sync meter nodes and process event files"],
    ["RFP §8 – post-go-live", "“An API call to Sentryx first verifies a valid security certificate … now changes daily” – the certificate check lives inside the custom ABAP interface programs"],
], widths=[5.5, 11.0])
note("The 2020–2024 AMI rollout predates any AMI enablement in SAP, so the integration was built as a bespoke layer on ECC. Nothing in it is reusable as SAP code; the Sentryx side (APIs, file exports) and the business rules are the reusable parts.", "Why it is all custom")

hdr("1.1 What level of detail is available", 2)
body("Attachment A gives one-line descriptions, direction and a complexity rating for each interface and program. It does not give program names, schedules, file layouts, API endpoints, payloads, volumes or error-handling behaviour. The Mueller material in the project folder describes the Sentryx API domains (Billing, Consumption, Device Control, Installation, Networking, Groups/DMA, Pressure) and states explicitly that production endpoint paths, authentication and schemas are not public. The target-state side is fully specified in the Flows & Data Structures guide (SAP service names, message trees, mappings). This document therefore describes each current flow to the depth the sources allow, marks what is inferred, and lists what must be collected from the NNWW support team and Mueller (§6).")
table(["Detail", "Available today", "Source / how to obtain"], [
    ["Business purpose, direction, mechanism (API vs file)", "Yes", "Attachment A §1.5, §1.7, §1.9"],
    ["Supporting custom programs per flow", "Yes (names as described, not technical names)", "Attachment A §1.9"],
    ["Program/technical names, transports, job schedules", "No", "NNWW support team: SM37 job list, custom program list with Z-namespace"],
    ["Sentryx endpoint paths, authentication, JSON schemas", "No (public material only)", "Mueller: current Sentryx API / Integration Guide, OpenAPI, sandbox tenant"],
    ["File layouts (billing request/response, CIS sync, events)", "No", "NNWW support team: sample files from the SFTP drop; Mueller file specifications"],
    ["Volumes, timings, failure rates", "Partly (133,500 meters, hourly reads, ~90k orders/yr)", "NNWW support team: last 12 months of job logs and exception dashboard"],
    ["SAP objects touched (order types, disconnection reasons, custom tables)", "Inferred", "Walkthrough of the AMI-BR3 programs with the incumbent integrator"],
], widths=[5.5, 4.0, 7.0])
doc.add_page_break()

# ---------------------------------------------------------------- 2 current flows
hdr("2. Current-State Flow Catalogue")
body("The thirteen interface rows group into six flows. For each flow the table shows what Attachment A states, what is inferred from it (marked ‘inferred’), the supporting AMI-BR3 programs, and the known weaknesses.")

FLOWS = [
 ("CF-1", "Remote disconnection and reconnection",
  [("Attachment A rows", "SAP to SENTRYX – NNWW Disconnections (outbound, API); SENTRYX to SAP – NNWW Disconnections (inbound, API); SAP to SENTRYX – NNWW Reconnections (outbound, API); SENTRYX to SAP – NNWW Reconnections (inbound, API)"),
   ("Stated behaviour", "Outbound: “Send Disconnect/Reconnect order details to SENTRYX via API method”. Inbound: “Receive meter disconnection/reconnection status, read details from SENTRYX via API call, and close the disconnection/reconnection order in SAP.” Attachment A §1.5: automatic stoppage of water service for non-payment and automatic turn-on after full payment"),
   ("Trigger (inferred)", "Dunning activity creates a disconnection document and a service order of a custom AMI order type; the program ‘Send SO to SENTRYX – Disconnections’ selects orders “by specific dunning process criteria”; manual runs and third-party (HRSD/JCSA/York) variants exist; reconnection created by ‘Create reconnection order on disconnection document’ after payment"),
   ("Mechanism", "Custom ABAP programs call the Sentryx Device Control API (valve close/open); status is obtained by polling programs (‘Get SO status from SENTRYX – Disconnections’, ‘Interface program to get order status’) that also fetch the read at the time of the command and close the order; disconnection document status set by custom code"),
   ("Supporting programs", "AMI-BR3: Tool for Remote Disconnection & Reconnection; AMI: Service Orders Send to SENTRYX System (all order types, e-mails errors); Send SO to SENTRYX – Disconnections; Send SOs to SENTRYX – Manual Run; Send 3rd Party SOs to SENTRYX / CLEVEST; Get SO status from SENTRYX – Disconnections; Tool to Check and Update Disconnection Document status; Tool to Create Disconnections in Mass; Create reconnection order; Program to repair disconnection documents in status 01; Program to repair incorrect statuses; To update manually created disc docs status; Report to generate mass third-party dunning orders; Dunning work order report; Batch program to update custom dunning table (type CUST); AMI Exception dashboard; Tool to check the Sentryx integration performance (valve status SAP vs Sentryx)"),
   ("Known weaknesses", "Command completion inferred by polling, not by device confirmation; three ‘repair status’ programs exist because the document lifecycle is driven by custom code; custom dunning table duplicates standard dunning history; certificate validation inside ABAP; no standard monitor (EAMIDISCMON01 not available without ISU_AMI)"),
   ("Custom or standard", "Custom")]),
 ("CF-2", "Move-in and move-out valve operations",
  [("Attachment A rows", "SAP to SENTRYX – Move-In requests (outbound, API, open valve); SENTRYX to SAP – Move-In requests (inbound, API, response + start read, close move-in order); SAP to SENTRYX – Move-Out requests (outbound, API, close valve); SENTRYX to SAP – Move-Out requests (inbound, API, close move-out order)"),
   ("Trigger (inferred)", "Move-in/out processed in CRM IC or from the SEW portal creates a service order through the custom ‘Move-In/Move-Out Service Order Create from CRM’ programs; the order is sent to Sentryx by ‘AMI: Service Orders Send to SENTRYX System’ based on order type"),
   ("Mechanism", "Custom API call for valve open/close; polling program ‘Get SO status from SENTRYX – MI & MO’ fetches result and the start/final read, then closes the order and updates the move-in read (‘updates Move-In Meter read’)"),
   ("Supporting programs", "Move-In Service Order Create from CRM; Mass Move-In Service Order Create from CRM; Move-Out Service creation from CRM; Mass Move-Out Service creation from CRM; Create Service Orders for Move-Out/In scenario – install meter; Hydrant Move-In Tool; Get SO status from SENTRYX – MI & MO; Tool to Check and Update Force MO missing reads; Mobility Dashboard (closing of orders); AMI Exception dashboard"),
   ("Known weaknesses", "Order determination (remote vs field vs install) is spread over six programs; the move-in read is written by custom code rather than a meter reading result; hydrant meters handled by a separate tool"),
   ("Custom or standard", "Custom")]),
 ("CF-3", "Billing reads (bill-cycle)",
  [("Attachment A rows", "Billing Request (SAP to SENTRYX) – daily billing request file; Billing Response (SENTRYX to SAP) – daily billing response file, reads uploaded to bill customers"),
   ("Mechanism", "SAP generates a daily request file for the portion/meter reading units due (‘Move Billing request file from Source to Target Path’ moves it to the SFTP drop); Sentryx returns the reads in a response file; a custom upload posts the reads (‘Upload Meter Reading to SAP’, ‘Conversion for legacy meter read file’ for non-AMI); cross-meter and actual-read-date fixes by ‘Update EABL with actual meter read date’"),
   ("Supporting programs", "Move Billing request file; Upload Meter Reading to SAP; Conversion for Legacy Meter Read File; Update EABL with Actual Meter read date; Report for customers not billed due to missing reads / open MROs; List of WON meter reading results; Customer Metrics: Meter Read Analysis Tool; Route Seq. report; Tool to Optimize MRU sequence; Report to fetch account details for MRU"),
   ("Known weaknesses", "Register reads reach SAP only for the bill cycle (daily midnight reads are not used); direct table update of EABL; route/MRU sequencing maintained for an AMI population that does not need routes; no VEE beyond standard implausibility"),
   ("Custom or standard", "Custom")]),
 ("CF-4", "Master data to Sentryx (CIS sync)",
  [("Attachment A rows", "CIS sync Updates (SAP to SENTRYX) – daily customer info details"),
   ("Mechanism", "‘Upload AMI CIS File’ generates full-load and delta files with technical and business master data (device, premise/address, account, portion and MRU route sequence) and sends them to Sentryx"),
   ("Supporting programs", "Upload AMI CIS File; AMI-BR3 Cross Meter Check Tool; Check and Update Meter Node number in EQUI; Remove device node number value NONE; Update measuring points for AMI devices; AMI Full Deployment: device location details; Report for GIS meter table refresh"),
   ("Known weaknesses", "Customer PII is pushed into the AMI platform daily; node/valve numbers stored in equipment master by custom updates; reconciliation by manual check tools"),
   ("Custom or standard", "Custom")]),
 ("CF-5", "Master data from Sentryx (Sentryx sync update)",
  [("Attachment A rows", "SENTRYX Sync Update (SENTRYX to SAP) – daily SFTP file of Sentryx data changes, updated in SAP"),
   ("Mechanism", "‘Tool to Upload Mueller’s Meter Master data into SAP’ reads the daily file and updates device/endpoint attributes (node number, valve number, install data) in SAP"),
   ("Supporting programs", "Tool to Upload Mueller’s Meter Master data into SAP; Check and Update Meter Node number in EQUI; AMI IDA: Mass Meter Exchange Process (SWAP file); Mass Service Order Creation – AMI meter exchange; Tool to scrap removed meters in bulk"),
   ("Known weaknesses", "Two-directional file sync with no confirmation; drift detected only by check tools; meter exchange handled by file-driven mass programs"),
   ("Custom or standard", "Custom")]),
 ("CF-6", "Meter alerts and events",
  [("Attachment A rows", "Meter Alerts/Events (SENTRYX to SAP) – daily meter events/alarms file; creates service orders"),
   ("Mechanism", "‘Tool to create Service orders for AMI Meter Events’ parses the daily file and creates service orders for selected alarm types; no validation, prioritisation or customer notification"),
   ("Supporting programs", "Tool to create Service orders for AMI Meter Events; AMI Exception dashboard"),
   ("Known weaknesses", "Every qualifying event becomes a field order; no de-duplication, persistence thresholds or storm suppression; leak alerts do not reach the customer or a CSR case"),
   ("Custom or standard", "Custom")]),
]
for fid, title, rows in FLOWS:
    hdr(f"{fid} – {title}", 2)
    kv(rows)
doc.add_page_break()

# ---------------------------------------------------------------- 3 supporting tools inventory
hdr("3. Supporting AMI-BR3 Program Inventory")
body("All programs in Attachment A §1.9 that belong to the Sentryx integration, grouped by the flow they support. ‘Complexity’ is Attachment A’s own rating.")
TOOLS = [
 ("AMI-BR3: Tool for Remote Disconnection & Reconnection", "Interface program sending remote disconnect/reconnect orders to Sentryx", "Medium", "CF-1"),
 ("AMI: Service Orders Send to SENTRYX System", "Sends move-in, move-out, disconnection, reconnection orders by order type; e-mails errors", "High", "CF-1 / CF-2"),
 ("AMI-BR3: Send SO to SENTRYX – Disconnections", "Sends disconnection/reconnection orders selected by dunning process criteria", "Medium", "CF-1"),
 ("AMI-BR3: Send SOs to SENTRYX – Manual Run", "Manual send of service orders", "Medium", "CF-1"),
 ("AMI-BR3: Send 3rd Party SOs to SENTRYX / CLEVEST", "Third-party (HRSD/JCSA/York) disconnect/reconnect orders to Sentryx or Clevest", "High", "CF-1"),
 ("AMI-BR3: Get SO status from SENTRYX – Disconnections", "Polls Sentryx for disconnection/reconnection order status", "Medium", "CF-1"),
 ("Interface Program to Get Order status from SENTRYX", "Gets AMI meter status and read details", "Medium", "CF-1 / CF-2"),
 ("AMI-BR3: Tool to Check and Update Disconnection Document status", "Sets disconnection document status from order status", "Medium", "CF-1"),
 ("AMI BR3: Tool to Create Disconnections in Mass", "Mass creation of disconnection documents", "Medium", "CF-1"),
 ("Create reconnection order", "Creates reconnection order on a disconnection document", "Low", "CF-1"),
 ("Program to repair disconnection documents in status 01", "Forces stuck documents to status 99", "Low", "CF-1"),
 ("Program to repair incorrect statuses of disconnection documents", "File-driven status correction to 99", "Low", "CF-1"),
 ("To update the manually created disc docs status", "Sets manually created documents to 99", "Low", "CF-1"),
 ("Report to generate mass third-party dunning orders", "Mass third-party disconnection orders", "High", "CF-1"),
 ("Batch program to update custom table (dunning type CUST)", "Maintains custom dunning table of disconnection documents", "Medium", "CF-1"),
 ("AMI-BR3: Tool to Check the SENTRYX Integration Performance", "Compares valve status SAP vs Sentryx", "Medium", "CF-1"),
 ("AMI Exception dashboard", "Error handling for move-in, move-out, disconnection, reconnection orders", "High", "CF-1 / CF-2"),
 ("AMI-BR3: Get SO status from SENTRYX – MI & MO", "Polls status for move-in/move-out orders", "Medium", "CF-2"),
 ("AMI-BR3: Tool to Check and Update Force MO missing reads", "Fixes missing force move-out reads", "Medium", "CF-2 / CF-3"),
 ("AMI-BR3: Tool to Update Orders in Mass", "Syncs order status between SAP tables and Clevest", "Medium", "CF-2"),
 ("AMI-BR3: Send Legacy Meter Recon SOs to CLEVEST", "Reconnection orders for non-AMI meters to Clevest", "Medium", "CF-1"),
 ("Move Billing request file from Source to Target Path", "Moves the daily billing request file to the SFTP path", "Low", "CF-3"),
 ("Upload Meter Reading to SAP / Conversion for Legacy Meter Read File", "Posts reads from the response file", "Medium", "CF-3"),
 ("AMI-BR3: Update EABL with Actual Meter read date (cross meter)", "Direct update of the meter reading table", "Low", "CF-3"),
 ("AMI-BR3: Tool to Optimize MRU Sequence for the Portions / Route Seq. report / Fetch account details for MRU", "Route sequencing for AMI reads", "High/Medium", "CF-3 / CF-4"),
 ("Customer Metrics: Meter Read Analysis Tool", "Reads AMI/non-AMI files into a custom metrics table", "Medium", "CF-3"),
 ("Upload AMI CIS File", "Full and delta CIS files (TMD, BMD, portion/MRU) to Sentryx", "Medium", "CF-4"),
 ("AMI-BR3: Cross Meter Check Tool", "Verifies device details SAP vs Sentryx", "Medium", "CF-4"),
 ("AMI-BR3: Check and Update Meter Node number in EQUI", "Checks/updates/syncs meter node between SAP and Sentryx", "High", "CF-4 / CF-5"),
 ("Remove Device Node number value NONE", "Corrects node and valve numbers on devices", "Medium", "CF-4"),
 ("Update Measuring points for AMI devices", "Maintains measuring points for AMI devices", "Medium", "CF-4"),
 ("AMI Full Deployment: Device location details", "Meter location extract", "Low", "CF-4"),
 ("AMI-BR3: Tool to Upload Mueller’s Meter Master data into SAP", "Applies the daily Sentryx sync file", "Medium", "CF-5"),
 ("AMI IDA: Mass Meter Exchange Process (SWAP file)", "File-driven meter exchange with order creation and closure", "Medium", "CF-5"),
 ("AMI: Mass Service Order Creation – AMI Meter Exchange", "Orders for meter exchange campaigns", "Medium", "CF-5"),
 ("Tool to scrap removed meters in bulk", "Deletion flag on removed meters", "Medium", "CF-5"),
 ("AMI-BR3: Tool to create Service orders for AMI Meter Events", "Processes the daily event file into orders", "Medium", "CF-6"),
]
landscape(True)
table(["Program (Attachment A wording)", "What it does", "Complexity", "Flow"], [list(t) for t in TOOLS], widths=[9.0, 12.0, 2.5, 2.7], fs=8)
body(f"{len(TOOLS)} programs. All are retired or replaced in the target design; none is a standard SAP object.", italic=True, size=9, color=GREY)

# ---------------------------------------------------------------- 4 mapping
hdr("4. Mapping of Each Current Flow to the SAP Standard AMI Framework")
table(["Current flow", "Custom today", "Standard target flow", "SAP standard services / transactions", "Sentryx API domain", "Integration Suite", "What carries over as design input"], [
 ["CF-1 Remote disconnect / reconnect (4 interface rows + 17 programs)", "Custom", "F6 Remote valve close/open; F7 device status query", "Disconnection document EC85/EC86 with AMI order (status 26 requested / 27 executed); EAMIDISCSEND01 for dunning-created orders; SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out (CategoryCode 1 = disconnect, 2 = reconnect) and …Confirmation_In (ISU_CONNSTSREQSMCRTCO); cancellation pair; UtilitiesDeviceERPSmartMeterOperationalStateByIDQuery; monitors EAMIDISCMON01, EAMIDISCRESCH01", "Device Control; Networking (status)", "Valve iFlow with correlation ID, JMS queue, timeout → UNKNOWN → status query; API Management policy for certificate rotation and emergency stop", "Dunning selection criteria → AMI disconnection activity config; third-party reasons → disconnection reason codes; exception-dashboard rules → BPEM categories; guards (moratorium, medical) → BAdI ISU_AMI_MANUAL_DISCONNECT"],
 ["CF-2 Move-in / move-out valve (4 rows + 10 programs)", "Custom", "F6 via move-in/out disconnection documents; F5 on-demand read", "Standard move-in/out (from SCv2 or SEW API) → BRFplus determination (remote vs field) → reconnect/disconnect document + AMI meter reading order; results through standard confirmations; read posted as meter reading result", "Device Control; Consumption (read)", "Same valve and on-demand iFlows", "Order-type determination logic from the six CRM programs → decision tables DT_MOVE_IN / DT_MOVE_OUT; hydrant rule"],
 ["CF-3 Billing reads (2 file rows + ~10 programs)", "Custom", "F4 scheduled and bill-cycle reads", "SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out for bill-cycle orders; MeterReadingDocumentERPResultBulkCreateRequest_In (ISU_MRDRESULTCRTBLKRQ) for daily 06:00 midnight reads (order-less by device/PoD) and bill-cycle results; FEH MRDOC002; BRFplus VEE; EL29/BPEM monitoring", "Billing; Consumption", "Reads iFlow: MNRR export split 5–10k per message, quality map, duplicate check", "None of the file logic; VEE rules R01–R16 defined in the EDM VEE design; route/MRU sequencing dropped"],
 ["CF-4 CIS sync to Sentryx (1 row + 7 programs)", "Custom", "F1 master data (SMDS)", "ISU_AMI_5: trigger table TEAMI_SMDSTRIGG, REAMI_SIMPLEMDSYNC (EAMISMDS), initial load EAMISYNC, UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out + Confirmation_In (UDEV002); PoD external IDs; ZAMI_RECON", "Installation", "Device-sync iFlow (upsert), crosswalk in Data Store", "Field list of the CIS file → replication mapping (no customer PII beyond service point); node/valve numbers stay in Sentryx"],
 ["CF-5 Sentryx sync update to SAP (1 row + 5 programs)", "Custom", "F1 confirmations + F3 endpoint registered", "Replication confirmation; UtilitiesDeviceERPSmartMeterRegisteredNotification_In (ISU_DEVICESMREGEDNO, FEH UDEV008); device replacement EG30 with SMDS delta", "Installation; Networking", "Inbound confirmation/registered iFlow", "Meter-exchange campaign process → Migration Cockpit staging + standard replacement"],
 ["CF-6 Meter alerts / events (1 row + 2 programs)", "Custom", "F8 meter and network events", "UtilitiesSmartMeterEventERPBulkCreateRequest_In + Confirmation_Out → ZEDM_VEE_EVENT → BRFplus ZEDM_VEE_EVENT (E01–E14) → BPEM ZEDME_* / SCv2 case / service order", "Networking (alarms); Consumption (leak)", "Events iFlow, 06:00 batch, storm filter", "Alarm-type → order-type table from the current program → event configuration ZEDM_VEE_EVTCFG"],
], widths=[3.8, 1.6, 3.2, 7.2, 2.4, 4.0, 4.5], fs=7.5)
landscape(False)

# ---------------------------------------------------------------- 5 side by side
hdr("5. Current vs. Target at a Glance")
table(["Aspect", "Current (custom)", "Target (standard)"], [
    ["SAP AMI configuration", "None (no ISU_AMI business function, no AMS)", "ISU_AMI_1/2/5 active; AMS SENTRYX; capability groups WATER_RDM / WATER_RD / WATER_CELL"],
    ["Interfaces to Sentryx", "13 rows: 8 API pairs, 5 daily files", "6 flows on 11 iFlows and about 12 SAP enterprise services; no files after cutover"],
    ["Custom ABAP", "≈37 AMI-BR3 programs, custom tables (dunning CUST, metrics), direct EABL updates", "0 modifications; 2 BAdIs (EN-01 optional, EN-07), BRFplus rules, ZAMI_RECON report, ZEDM_VEE_EVENT table"],
    ["Command completion", "Inferred by polling; repaired by status-fix programs", "Device confirmation drives order status 27 and document status; timeout = UNKNOWN then status query"],
    ["Reads into SAP", "Bill-cycle file only", "Daily 06:00 midnight register reads plus bill-cycle and on-demand; VEE on every read"],
    ["Events", "Daily file → service orders", "Validated events → BPEM, CSR case, proactive leak notice, field order only when needed"],
    ["Monitoring", "E-mails, AMI exception dashboard, check tools", "EAMIMON01, EAMIDISCMON01, FEH post-processing, BPEM, Integration Suite monitoring"],
    ["Certificates", "Checked inside ABAP; changes daily", "Held and rotated in Integration Suite keystore / API Management with expiry alerts"],
    ["Middleware", "PI 7.5 and SFTP", "SAP Integration Suite (3 tenants)"],
], widths=[3.5, 6.0, 7.0], fs=8.5)

# ---------------------------------------------------------------- 6 discovery
hdr("6. Details Still to Collect")
hdr("6.1 From the NNWW support team / incumbent integrator (per flow)", 2)
table(["Flow", "Questions"], [
    ["CF-1", "Custom order type(s) and disconnection reasons used; dunning activity that creates the order; selection criteria in ‘Send SO – Disconnections’; daily volume of commands; polling frequency and timeout; how partial payment/reconnection is detected; the custom dunning table structure; third-party (HRSD/JCSA/York) file and API formats"],
    ["CF-2", "Order types for move-in/out/install; the decision logic in the six CRM programs (hydrant, no meter, non-AMI); when the valve closes on move-out (immediately or deferred); how the move-in read is captured"],
    ["CF-3", "Billing request and response file layouts and naming; schedule (time of day); which reads are requested (bill-cycle only?); how non-AMI reads arrive; implausible-read handling; whether midnight reads are available but unused"],
    ["CF-4", "CIS file layout (full and delta), fields sent, schedule; what Sentryx does with portion/MRU sequence; PII content"],
    ["CF-5", "Sentryx sync file layout; which SAP fields are updated (node number, valve number, install date); meter exchange (SWAP) file layout and volume per campaign"],
    ["CF-6", "Event file layout; alarm types and the mapping to service order types; daily event volume; storm behaviour"],
    ["All", "Technical program names, job names and schedules (SM37), PI interface list for Sentryx, certificate handling code, error e-mail recipients, known incidents in the last 12 months"],
], widths=[1.6, 14.9], fs=8.5)
hdr("6.2 From Mueller (Sentryx API contract)", 2)
for t in ["Current Sentryx API / Integration Guide and OpenAPI definition for Billing, Consumption, Device Control, Installation and Networking domains",
          "Authentication and certificate/token setup; certificate lifecycle (the daily change) and whether an OAuth client-credential model is available",
          "Command lifecycle status codes, webhook/callback contract for command results and endpoint registration, failure-code catalogue",
          "Billing/MNRR export specification (file or API), consumption/on-demand read endpoints, rate limits and bulk limits",
          "Installation API upsert capability (decides EN-01), event/webhook subscription documentation, sandbox tenant and endpoint URLs"]:
    bullet(t)
note("With these answers, the flow catalogue in §2 can be completed to program level and the Integration Suite mappings in the Flows & Data Structures guide can be finalised. The target design itself does not change.", "Outcome")

hdr("Appendix – Sentryx integration domains (Mueller reference material)")
table(["Domain", "Typical purpose", "Used by target flow"], [
    ["Billing", "Billing-cycle reads, CIS exchange", "F4"],
    ["Consumption", "Current and interval consumption, on-demand read", "F4 (MNRR), F5"],
    ["Device Control", "Remote valve close/open, command status", "F6"],
    ["Installation", "Meter/endpoint installation and lifecycle", "F1, F3"],
    ["Networking", "Endpoint communication status, network alarms", "F7, F8"],
    ["Groups / DMA", "Logical grouping, district metered areas", "Analytics only (deferred)"],
    ["Water Pressure", "Pressure sensor data", "Not in scope"],
], widths=[3.5, 8.0, 5.0], fs=8.5)

for s in doc.sections[1:]: s.footer.is_linked_to_previous = True
f = doc.sections[0].footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = f.add_run("NNWW Sentryx Integration Flows – Current State and Standard Mapping v1.0  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)
doc.save(OUT); print("written", OUT)
