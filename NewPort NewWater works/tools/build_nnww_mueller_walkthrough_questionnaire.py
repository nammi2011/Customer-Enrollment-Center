# -*- coding: utf-8 -*-
"""NNWW – Discovery questionnaire for the Mueller (Sentryx / Mi.Net) walkthrough.
Usage: python build_nnww_mueller_walkthrough_questionnaire.py [out_dir]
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
OUT = os.path.join(OUTDIR, "NNWW_Mueller_Sentryx_Walkthrough_Questionnaire_v1.1.docx")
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
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    t.autofit = False
    for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths): g.set(qn("w:w"), str(int(w * 567)))
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); t.rows[0]._tr.get_or_add_trPr().append(th)
    for c in t.rows[0].cells: c.paragraphs[0].paragraph_format.keep_with_next = True
    doc.add_paragraph().paragraph_format.space_after = Pt(2); return t

QN = [0]
def qsection(code, title, intro, questions):
    hdr(f"{code}. {title}", 2)
    if intro: body(intro, italic=True, size=9.5, color=GREY).paragraph_format.keep_with_next = True
    rows = []
    for q, why, ev in questions:
        QN[0] += 1
        rows.append([f"{os.environ.get('QPREFIX','')}{code}-{QN[0]:02d}", q, why, ev, ""])
    table(["#", "Question", "What it decides in the target design", "Evidence / document to request", "Answer / owner / date"], rows, [1.6, 9.0, 6.6, 5.2, 4.1], fs=8, first_fill="EAF6EE")

# ---------------------------------------------------------------- cover / intro
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Newport News Waterworks"); r.font.size = Pt(14); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Mueller Sentryx / Mi.Net Walkthrough – Discovery Questionnaire"); r.bold = True; r.font.size = Pt(22); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("API contract, data exports, device control, events and operations for the SAP S/4HANA standard AMI integration"); r.font.size = Pt(13); r.font.color.rgb = BLUE
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Version 1.1  |  17 December 2026  |  Companion to the Sentryx API Research v1.0, the Incumbent Integrator Walkthrough Questionnaire v1.0, the Sentryx Integration Flows inventory v1.0 and the Flows & Data Structures guide v1.0"); r.font.size = Pt(9.5); r.font.color.rgb = GREY

hdr("How to use this questionnaire")
body("Purpose: obtain from Mueller the production facts about Sentryx and Mi.Net that the public material does not contain (endpoint paths, schemas, authentication, command lifecycle, export options, limits, events) so that the six standard flows F1, F4, F5, F6, F7 and F8 can be built on SAP Integration Suite against the real API contract. The SAP side and the canonical model do not depend on the answers; only the Sentryx-facing adapter mappings do. The Mueller API contract is the longest lead-time item in the program (Enablement Guide decision D-4), so this walkthrough should be scheduled in month 1.")
body("Each question states what it decides and which Mueller document or artefact to request. Answers referring to a document should name the document version. Where a capability is not available today, ask for the roadmap date and the workaround Mueller recommends. NDA and API terms of use may need to be in place before session 2.")
body("New in version 1.1: Mueller announced on 4 November 2026 that its metering business moves to ZENNER USA. Section K asks Mueller and ZENNER about this move and should be answered first, because the answers decide which interface we build. Section L has further questions on the API. Questions 1 to 64 keep their numbers. The list at the end shows which of them changed.")
table(["Session", "Duration", "Mueller participants", "NNWW / integrator participants", "Sections"], [
    ["0 – Move to ZENNER (hold this session first)", "1.5 h", "Mueller account manager and Sentryx customer success manager; ZENNER customer contact and product manager", "NNWW metering manager, NNWW IT, contract owner, integrator architect", "K"],
    ["1 – Platform, tenant, security and support", "2 h", "Sentryx customer success manager, solutions architect, security contact", "NNWW IT (SAP admin, security), metering manager, integrator architect", "A, B, H, I"],
    ["2 – API contract: installation, reads, device control", "4 h", "Sentryx integration/API engineer, product manager for remote disconnection", "Integrator AMI lead and Integration Suite developer, NNWW metering lead", "C, D, E, L"],
    ["3 – Events, network, analytics and cutover", "3 h", "Sentryx integration engineer, NOC lead, analytics product contact", "Integrator AMI lead, NNWW metering and customer service leads", "F, G, J"],
], [5.5, 1.8, 7.0, 7.5, 2.5], fs=8.5)

qsection("A", "Platform, tenant and contract",
 "Confirms what NNWW is entitled to and what the tenant looks like.",
 [("Which Sentryx edition, release and hosting region serve NNWW (AWS region, single or multi-tenant)? What is the release cadence and how are customers notified of API-affecting changes?", "Change-management clause in the target operating model; regression test cadence", "Release notes policy; customer notification process"),
  ("Which API functions are enabled on the NNWW tenant today (site readings, consumption, billing files, tasks for on-demand read, disconnect, reconnect and valve status, alerts, installation, network devices, DMA, pressure)? Which require an additional licence or module?", "Scope of flows F1–F8 without commercial change", "Tenant entitlement / order form"),
  ("Is a non-production Sentryx tenant (sandbox) available for NNWW, with realistic meter data and simulated device responses? What does it cost and how long does provisioning take?", "Test strategy; SIT against Mueller sandbox instead of stubs", "Sandbox provisioning guide"),
  ("What are the contractual SLAs for platform availability, API availability, command execution and support response? What data-retention period applies to interval and event history?", "Two-tier model assumptions (interval history stays in Sentryx ≥ 5 years); DR design", "Service description / contract schedule"),
  ("Who are the named technical contacts and what is the escalation path for integration incidents (24×7 for command failures)?", "Support model (RFP §8)", "Contact matrix")])

qsection("B", "Authentication, security and connectivity",
 "Decides the API Management and keystore design and answers the daily-certificate concern in RFP §8.",
 [("Your public API pages described an API key that is created in the user profile, with one active key for each user and the roles of that user. Is this still the method in production? How is the key sent? Are OAuth 2.0 or mutual TLS available? Can one key be limited to reading and another to valve commands?", "API Management policy; SoD between read and control credentials", "API security guide; client registration procedure"),
  ("The current SAP integration reports that a certificate now changes daily. Which certificate is this (TLS server chain, signing certificate, short-lived token)? Is there a stable trust anchor or a discovery endpoint the client can use instead of pinning?", "Certificate-rotation automation in Integration Suite; removal of certificate logic from SAP", "TLS/certificate policy; CA chain"),
  ("Does an API key expire? Can an old and a new key overlap, so that a key change does not interrupt the interface? Are there limits on concurrent sessions or clients?", "Credential caching in iFlows", "Token endpoint documentation"),
  ("Do you require IP allow-listing, private connectivity (AWS PrivateLink/VPN) or a specific TLS version/cipher suite? Which egress IPs must be registered for SAP Integration Suite?", "Network design for BTP and RISE", "Network requirements sheet"),
  ("What are the API rate limits, burst limits, bulk-request size limits and daily quotas per domain? What HTTP status and headers signal throttling?", "iFlow batching and retry parameters", "Rate-limit documentation"),
  ("Is every API call audit-logged on the Sentryx side with client identity? Can NNWW retrieve an audit extract for remote valve commands?", "Command audit trail (who requested, what Sentryx executed)", "Audit log export description"),
  ("Which security attestations does Mueller provide for Sentryx (SOC 2 Type II, ISO 27001, NIST alignment)?", "RFP §7 compliance file", "Latest attestation reports")])

qsection("C", "Installation functions and master-data synchronisation (flow F1 / F3)",
 "Decides the SMDS mapping, the crosswalk and the EN-01 activity-stamp decision.",
 [("Describe the functions 'Install Generic Water Meters', 'Update Billing Meter Information' and 'Decommission Device': endpoints, request/response schemas, and the objects they manage (meter, endpoint/MIU, service point, account reference).", "Replication mapping from the SAP bulk replication message", "OpenAPI / schema for Installation"),
  ("Are the installation functions upsert-capable, i.e. can a single call create or update a meter, endpoint and service point regardless of current state, or must the caller choose separate install, remove, replace and retire operations?", "EN-01 activity-stamping BAdI: needed only if endpoint-per-activity", "API operation list"),
  ("Which identifiers are mandatory and which are keys: meter serial, Sentryx meter ID, endpoint/MIU ID, service point ID, external account/PoD reference? Can SAP’s PoD external ID and device number be stored on the Sentryx objects?", "Crosswalk design; order-less read identification by PoD", "Data dictionary"),
  ("How does Sentryx model the register/channel of a meter (units gallons vs cubic feet, dial count, multiplier)? Can these be set or read through the API?", "Register group alignment (DecimalValuePrecision, unit)", "Meter configuration reference"),
  ("Is there a bulk or file-based initial-load option for master data, and what throughput is supported (records per hour)? What validation errors are returned per record?", "EAMISYNC initial load in 5–10k waves; confirmation mapping", "Bulk load guide"),
  ("How is a physical meter exchange represented (new meter ID on the same endpoint, new endpoint, both)? Is history preserved on the service point?", "Device replacement (EG30) + SMDS delta mapping", "Exchange process documentation"),
  ("When an endpoint is commissioned and communicates for the first time, does Sentryx emit an event or webhook (‘endpoint registered’)? If not, which API returns the registration/communication state?", "Flow F3 registered notification source", "Event/webhook catalogue"),
  ("Can NNWW export the full meter/endpoint/service-point inventory on demand for reconciliation (daily)? In which format and with which fields?", "ZAMI_RECON nightly reconciliation", "Export specification"),
  ("What customer or account data does Sentryx need for its own screens (name, address, account number)? Can this be limited to a service-point address and an opaque account reference?", "PII minimisation in the replication mapping", "Field requirements for Sentryx UI")])

qsection("D", "Reads: billing, midnight register reads and on-demand (flows F4 / F5)",
 "Decides the daily 06:00 register read design and the on-demand read behaviour.",
 [("Does Sentryx produce a daily midnight register read (MNRR) for every meter? At what time is it complete for 133,500 meters, and what is the typical completeness at 05:00 local time?", "Feasibility and timing of the 06:00 upload; second pull at 09:00", "Read-collection schedule; completeness statistics"),
  ("How can SAP load the midnight reads of all 133,500 meters each day: the function 'Get Site Meters Consumption and Reading Data', the Billing Response file, or another way? What are the format, paging and size limits?", "Reads iFlow design (API vs SFTP adapter)", "Billing/Consumption API or export specification"),
  ("What read attributes are delivered (register value, timestamp with timezone, read quality/status, estimation flag, unit, meter ID, endpoint ID, service point)? What do the quality codes mean?", "Quality → MeterReadingTypeCode mapping; BTP rejection rules", "Read status code list"),
  ("Does Sentryx apply its own validation or estimation to register reads before export? Can raw and validated values both be obtained?", "Division of VEE between Sentryx (intervals) and SAP (register rules)", "VEE description"),
  ("Can SAP request reads for a specific list of meters/service points on a date (bill-cycle or move-in/out date), and receive results asynchronously with a correlation ID?", "Order-driven bill-cycle reads and move reads", "Read request API"),
  ("Describe 'Schedules an On Demand Read Task for a Meter(s)': endpoint, immediate answer, how the result is returned, expected latency for our network, timeout behaviour, retry policy and the response when the endpoint does not answer.", "Flow F5 timeout (15 min budget) and CSR experience in Service Cloud", "On-demand read API documentation; latency statistics"),
  ("How are late-arriving or backfilled reads (after a communication outage) delivered? Is there a ‘last modified’ filter to pull deltas?", "Late-read handling; idempotency on meter/register/timestamp", "Backfill behaviour description"),
  ("How are reads for meters with reverse-flow or rollover events flagged?", "VEE rules R01–R16 inputs", "Flag definitions")])

qsection("E", "Device control: remote disconnect / reconnect and status (flows F6 / F7)",
 "The business-critical write flow. Decides the command lifecycle mapping, timeouts and guards.",
 [("Describe the disconnect task, the reconnect task and the check if a meter is remote disconnectable: endpoints, request schema, protection against a duplicate command, scheduling (execute now vs at a planned time), and the immediate response (accepted/rejected with reasons).", "Request mapping from the SAP connection-status change request; PlannedProcessingDateTime handling", "Documentation of the task functions"),
  ("What is the full command lifecycle and status model (queued, sent, acknowledged by endpoint, executed, verified valve state, failed, expired)? Which states are terminal?", "Confirmation mapping to processing result codes; UNKNOWN discipline", "Command status code list"),
  ("How does SAP learn the outcome of a task: task ID with a status query, 'Get Meter Status', 'Schedule a Get Disconnected Status Task', or a webhook/callback? We found no webhook in the public pages. If one exists, what are its payload, retry policy and signing?", "Valve iFlow design (callback receiver vs polling)", "Webhook specification"),
  ("What are typical and maximum execution times for a valve command on Mi.Net Class B endpoints? After what time does Sentryx itself declare a command failed or expired?", "Timeout budget (30 min) and status-query trigger", "Command performance statistics"),
  ("Does the command result include the verified actual valve state and a read at execution time? Can the valve state be queried independently at any time?", "Read at disconnect/reconnect; flow F7 status query", "Result schema; status API"),
  ("Which failure codes exist (endpoint unreachable, valve stuck, low battery, tamper, safety lockout, already in state) and which are retryable?", "Failure-code catalogue → EAMIDISCRESCH01 rescheduling and Clevest fallback", "Error code catalogue"),
  ("What safety rules does Sentryx enforce (maximum commands per day, minimum interval between open and close, storm/emergency lockout, valve exercise cycles)? Can NNWW configure them?", "Guards in BAdI ISU_AMI_MANUAL_DISCONNECT and API Management caps", "Configuration guide"),
  ("Is there a bulk command endpoint for mass disconnections (dunning run), and what batch sizes and throughput are supported?", "EAMIDISCSEND01 batching; first-month cap", "Bulk API limits"),
  ("Can a scheduled task be cancelled before execution? We found no function for this. What is the response?", "Cancellation request/confirmation pair (EC86 reverse)", "Cancel API"),
  ("Which meters in the NNWW population have remote valves (model list), and how is valve capability exposed per endpoint through the API?", "Capability groups WATER_RDM vs WATER_RD in SAP; crosswalk attribute", "Meter/endpoint capability attribute"),
  ("How does Sentryx report a valve operated manually in the field (technician or Sentryx UI) so that SAP can be told?", "Manual-action notification mapping", "Event catalogue")])

qsection("F", "Events, alarms and network status (flow F8)",
 "Decides the event configuration, the storm rules and what stays in Sentryx.",
 [("Provide the complete list of meter and network alert types with codes, severity, set/clear pairing and the attributes delivered. The public pages named, among others, SmallLeak, LargeLeak, HighFlowRate, NoFlow, ReverseFlow, Tamper, BatteryHealthAlert and UnableToReadDevice. Which alerts report flow after a disconnection, high flow after a reconnection, and a valve state change?", "ZEDM_VEE_EVTCFG configuration; BRFplus event rules E01–E14", "Event/alarm reference"),
  ("How can SAP receive events: query of 'Get All Meter Device Alerts', webhook push, or scheduled bulk export? Can a query return only new, changed and cleared alerts since a given time? Can it be filtered by category and severity?", "Events iFlow (06:00 batch) and optional near-real-time leak alerts", "Subscription/webhook documentation"),
  ("What are the daily event volumes for NNWW on a normal day and during a storm or collector outage? Does Sentryx de-duplicate repeated alarms or emit one per interval?", "Storm-mode thresholds; de-duplication rules", "12-month event statistics"),
  ("How does Sentryx define and detect leaks (continuous-flow hours, thresholds)? Are thresholds configurable per customer class? Is a leak-cleared event emitted?", "Leak case creation and closure in Service Cloud; customer notification", "Leak analytics description"),
  ("Which network events (collector down, repeater down) are NOC-handled by Mueller and should never be forwarded to SAP?", "Filter list in the events iFlow", "NOC responsibility matrix"),
  ("Does the Networking API expose per-endpoint communication health (last communication time, availability, signal quality)? Can it be queried for a list of endpoints?", "Flow F7 communication state; read-completeness diagnostics", "Networking API documentation")])

qsection("G", "Analytics, interval data and portal use",
 "Confirms what stays in Sentryx and what the deferred analytics phase would need.",
 [("Which interval-data exports are available (hourly intervals per meter, DMA aggregates, non-revenue-water inputs), in what formats and at what cost? Is there an S3 or bulk-export option for a future SAP Datasphere feed?", "Deferred analytics platform design (D17); nothing needed in phase 1–2", "Export/data-share options"),
  ("Can Sentryx screens (hourly profile, alarm history) be embedded or deep-linked with single sign-on for CSR use inside Service Cloud and Fiori?", "Mashup design in the Customer Hub", "Embedding/SSO guide"),
  ("Does Sentryx offer a customer-facing consumption view or API that SEW MyServices could use, and is it used today?", "SEW integration scope", "Customer portal integration options"),
  ("Which Sentryx reports does NNWW rely on today for read success, network health and command KPIs? Can they be scheduled and exported?", "KPI design; avoid rebuilding in SAP", "Report catalogue")])

qsection("H", "Current NNWW integration as seen from Mueller",
 "Cross-checks the incumbent’s description of the custom flows with Mueller’s view.",
 [("Which integration mechanisms are configured for NNWW today on the Sentryx side (API clients, scheduled file exports, SFTP drops, webhooks)? List each with owner, schedule and format.", "Complete current-state catalogue; cutover plan per interface", "Tenant integration configuration"),
  ("What API clients/credentials exist for NNWW and who holds them (incumbent integrator, NNWW IT)?", "Credential transfer at transition", "Client list"),
  ("What is the current daily volume of API calls by domain and the error rate? Which errors recur?", "Baseline for the target flows", "API usage statistics"),
  ("What data does NNWW’s CIS file deliver to Sentryx today and which fields are actually used? Which could be dropped?", "SMDS mapping and PII minimisation", "CIS import mapping"),
  ("Are there known limitations or workarounds in the current NNWW integration that Mueller is aware of (e.g., status polling, duplicate commands, file timing)?", "Lessons learned; test scenarios", "Support ticket summary")])

qsection("I", "Support, monitoring and operations",
 "",
 [("What monitoring and alerting can Mueller provide to NNWW for API health, export completeness and command backlog (dashboards, e-mail, webhook)?", "Operations design; 24×7 alerting (RFP §8)", "Monitoring options"),
  ("How are planned maintenance windows communicated, and how are queued commands and exports handled during them?", "Queue/buffer design in Integration Suite", "Maintenance policy"),
  ("What is Mueller’s process for API deprecation (notice period, parallel versions)?", "Adapter versioning strategy", "API lifecycle policy"),
  ("Can Mueller provide a test harness or simulator for device responses (success, failure, timeout) for SIT?", "Test automation for flow F6", "Simulator documentation")])

qsection("J", "Cutover, sequencing and joint responsibilities",
 "",
 [("Can the new API-based flows run in parallel with the existing file/API integration for the same meters during the dual-run period without side effects (duplicate commands, double exports)?", "Wave plan: reads parallel run for two billing cycles; commands last", "Confirmation of parallel-run support"),
  ("What lead time does Mueller need to provision new API clients, enable webhooks, configure exports and set up the sandbox?", "Program plan (D-4 critical path)", "Provisioning lead times"),
  ("Which activities does Mueller expect NNWW or the integrator to perform, and which does Mueller perform (configuration, testing support, cutover support)? Is professional-services effort required and how is it priced?", "RACI and budget", "Statement of work template"),
  ("Are there NNWW-specific configurations in Sentryx (routes/MRU sequences, custom fields, groups) that depend on the current SAP feeds and would break when those feeds stop?", "Decommissioning sequence for CIS file and route sequence", "Tenant configuration review"),
  ("Who signs off the API contract baseline (versioned OpenAPI, schemas, code lists) that the program will build against, and how are changes to it controlled until go-live?", "Design freeze for the adapter mappings", "Baseline agreement")])

qsection("K", "Move from Mueller to ZENNER",
 "For Mueller and ZENNER together. Decides which platform interface the project builds, and when. Please answer in writing.",
 [("When does Newport News Waterworks move to the ZENNER platform, and until which date does Sentryx run for us?", "Build the Sentryx adapter, the ZENNER adapter, or both", "Transition plan for NNWW, confirmed by both companies"),
  ("Which ZENNER platform replaces Sentryx? Does it support remote disconnection, reconnection, valve status and on-demand read for the Mueller 420 meter over the radio network installed today? Is any change to meters, nodes or collectors needed?", "Flows F5, F6 and F7; field work and cost", "Function list of the platform; compatibility statement for the 420 meter and the nodes"),
  ("Does the ZENNER platform offer the same API and file formats as Sentryx, or new ones? When are the API guide and a test system available?", "Size and start of the adapter work", "ZENNER API guide, file specifications, test system access"),
  ("What happens to our current interface between SAP ECC and Sentryx, and to the usage data that the SEW portal reads from Sentryx, on the day of the move? Who changes and tests them?", "Protection of billing, collections and the portal before SAP S/4HANA is live", "Impact statement and test plan"),
  ("Our SAP go-live is planned for around October or November 2027. Can you guarantee a period without platform change, from our last test cycle until two bill cycles after go-live?", "Project plan and cutover", "Agreed calendar"),
  ("Can meters move group by group? Can both platforms read the same meter during a comparison period? Is there a way back, and until when?", "Parallel run and fallback", "Migration method"),
  ("How can we export the complete hourly, alert and valve command history before the move? In which format, how long does it take, and how long do you keep the data afterwards?", "Retention of records and later analytics", "Export specification and retention statement"),
  ("Do site name, device ID, socket ID, node ID and billing settings stay the same after the move?", "Identifier crosswalk between SAP and the platform", "Mapping list"),
  ("Who runs the radio network, the operations centre and support during and after the move? Which service levels apply, and who is our contact for a failed valve command?", "Support model (RFP §8)", "Responsibility matrix, contact list"),
  ("Which contract, price, data rights and security attestations apply to the ZENNER platform? Where is it hosted?", "Contract and RFP §7 compliance", "Draft agreement; SOC 2 / ISO 27001 reports"),
  ("What are the last order dates for meters, remote valves, nodes and collectors? What replaces them, and how long are spare parts available?", "Stock for the meter exchange program", "Last-order notice, product roadmap")])

qsection("L", "Further questions on the Sentryx API",
 "Points that came up when we reviewed the public information.",
 [("Can NNWW have separate API users for the new integration, so that it runs side by side with the current interface and no key of the current interface is replaced?", "Parallel run without interruption", "User and role list"),
  ("What does 'soft disconnect' mean? Is it switched on for any NNWW meter?", "Safety of valve commands", "Description of the setting; list of meters"),
  ("Does 'Get Meter Status' return the valve position? Is the value stored or read from the meter at that moment? When was it last confirmed?", "Confirmation of disconnection and reconnection", "Field description"),
  ("How can SAP tell Sentryx that a technician changed the valve by hand, and send a corrected read to Sentryx? We found no function for either.", "Interfaces AMI-11 and AMI-16", "API or file specification")])

hdr("Appendix – Documents to request from Mueller before session 2")
table(["#", "Document / artefact", "Used for"], [
    ["1", "Current Sentryx API / Integration Guide with versioned OpenAPI (Swagger) definitions for readings, billing, tasks, alerts, installation and network devices. The public site docs.sentryx.io is offline", "Adapter mappings for flows F1, F4, F5, F6, F7"],
    ["2", "Authentication and client-registration guide; certificate/TLS policy; token lifetimes", "API Management and keystore design"],
    ["3", "Command lifecycle and status-code definitions; failure-code catalogue; webhook/callback specification", "Flow F6 confirmation mapping, rescheduling rules"],
    ["4", "Read status/quality code list; MNRR export or bulk-read specification; on-demand read documentation with latency statistics", "Flow F4/F5"],
    ["5", "Event and alarm catalogue with set/clear semantics; subscription/webhook documentation", "Flow F8 configuration"],
    ["6", "Installation/master-data schema and bulk-load guide; exchange process description", "Flow F1 and initial load"],
    ["7", "Rate limits, bulk limits, quotas; maintenance and API-deprecation policies", "iFlow parameters; operating model"],
    ["8", "Sandbox tenant details, simulator/test harness documentation, production and non-production endpoint URLs", "Test strategy"],
    ["9", "NNWW tenant integration configuration (clients, exports, schedules) and 12-month API/event/command statistics", "Current-state validation and sizing"],
    ["10", "Security attestations (SOC 2 Type II / ISO 27001) and data-retention statement", "RFP §7 compliance"],
    ["11", "Transition plan for NNWW from Sentryx to the ZENNER platform, with dates", "Project plan; choice of adapter"],
    ["12", "ZENNER API guide, file specifications and compatibility statement for the Mueller 420 meter", "ZENNER adapter"],
], [1.0, 14.5, 8.0], fs=8.5)

hdr("Changes since version 1.0")
table(["Question", "Change"], [
    ["A-02, C-13, C-14, D-23, D-27, E-30", "Use the function names from the public Sentryx API pages"],
    ["B-06, B-08", "Ask to confirm the API key method, and about key changes"],
    ["E-32, F-42", "State that no webhook was found, and name the query functions"],
    ["E-38", "States that no cancel function was found"],
    ["F-41", "Names the alert types found, and asks for the alerts after valve commands"],
    ["K-65 to K-75", "New: move to ZENNER"],
    ["L-76 to L-79", "New: further questions on the API"],
    ["Documents 1, 11, 12", "Document 1 changed; 11 and 12 new"],
], [6.5, 17.0], fs=8.5)

f = doc.sections[0].footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = f.add_run("NNWW Mueller Sentryx Walkthrough Questionnaire v1.1  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)
doc.save(OUT); print("written", OUT, "questions:", QN[0])
