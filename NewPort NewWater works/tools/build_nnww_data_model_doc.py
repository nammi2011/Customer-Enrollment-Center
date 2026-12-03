"""Generate: NNWW – Sentryx–SAP AMI Data Model (Word). Output: NNWW_Sentryx_SAP_AMI_Data_Model_v1.0.docx"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x49, 0x7D); BLUE = RGBColor(0x2E, 0x75, 0xB6); GREEN = RGBColor(0x37, 0x5A, 0x38)
ORANGE = RGBColor(0xC5, 0x5A, 0x11); WHITE = RGBColor(0xFF, 0xFF, 0xFF); BLACK = RGBColor(0, 0, 0)
GREYTX = RGBColor(0x59, 0x59, 0x59); GREY_R = "EBF3FB"; NAVY_H = "1F497D"
SCR = r"C:\Users\jnamm\AppData\Local\Temp\claude\C--Users-jnamm-OneDrive-Documents-MDMS-BTP\b7097148-cada-4a15-a30c-b6b2958f4530\scratchpad"

def set_bg(cell, hx):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hx); tcPr.append(shd)
def cp(cell, text, bold=False, color=None, size=8.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = cell.paragraphs[0]; p.alignment = align; r = p.add_run(text); r.bold = bold; r.font.size = Pt(size); r.font.color.rgb = color or BLACK
def hdr(doc, text, level=1):
    p = doc.add_heading(text, level=level); col = {1: NAVY, 2: BLUE}.get(level, NAVY); sz = {1: 15, 2: 12.5}.get(level, 11)
    for r in p.runs: r.font.color.rgb = col; r.font.size = Pt(sz)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6); p.paragraph_format.space_after = Pt(3)
def body(doc, text, italic=False, size=10):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = italic; r.font.size = Pt(size); p.paragraph_format.space_after = Pt(4)
def caption(doc, text):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = True; r.font.size = Pt(8.5); r.font.color.rgb = GREYTX; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
def note(doc, text, kind="NOTE"):
    colors = {"NOTE": GREEN, "IMPORTANT": ORANGE, "VERIFY": ORANGE}
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3)
    r = p.add_run(f"{kind}: "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = colors[kind]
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
    s = doc.add_section(WD_SECTION.NEW_PAGE); s.orientation = WD_ORIENT.LANDSCAPE
    s.page_width, s.page_height = s.page_height, s.page_width; s.left_margin = s.right_margin = Inches(0.7); return s
def portrait(doc):
    s = doc.add_section(WD_SECTION.NEW_PAGE); s.orientation = WD_ORIENT.PORTRAIT
    s.page_width, s.page_height = s.page_height, s.page_width; s.left_margin = s.right_margin = Inches(1.0); return s

doc = Document()
for s in doc.sections: s.top_margin = s.bottom_margin = Inches(0.9); s.left_margin = s.right_margin = Inches(1.0)
doc.styles['Normal'].font.name = 'Calibri'; doc.styles['Normal'].font.size = Pt(10)

for _ in range(4): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Newport News Waterworks\nSentryx – SAP AMI Data Model"); r.bold = True; r.font.size = Pt(24); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Entity models of SAP S/4HANA Utilities and Mueller Sentryx, the identifier crosswalk between them, and the field-level mapping enforced by the SAP BTP integration layer"); r.font.size = Pt(11.5); r.font.color.rgb = BLUE
for _ in range(3): doc.add_paragraph()
table(doc, ["Attribute", "Value"], [
    ["Document", "Sentryx – SAP AMI Data Model"], ["Version", "1.0"], ["Date", "13 September 2026"],
    ["Companion to", "Sentryx AMI – SAP End-to-End Integration Design v1.1"],
    ["Convention", "SAP table names are classic IS-U as carried into S/4HANA Utilities. AMI attribute and event tables, and all Mueller field names, are marked VERIFY until confirmed from the release and Mueller's developer guide."],
], widths=[1.4, 5.1])
doc.add_page_break()

hdr(doc, "1. Purpose and Principle", 1)
body(doc, "This document defines the entities each side of the integration owns, the identifiers that tie them together and the mapping the SAP BTP "
     "integration layer enforces on every message. It is the reference for master data conversion, interface mapping, reconciliation and support.")
note(doc, "Every attribute has exactly one owner. In reconciliation the owner's value wins and the other side's copy is corrected. Where the design cannot tell which side is right, for example valve state against order status, it raises a case rather than choosing.", "IMPORTANT")
table(doc, ["Data domain", "System of record", "Synchronised copy", "Key"], [
    ["Business partner, contract account, contract, premise, installation", "SAP", "None in Sentryx (service-location reference only)", "SAP ids"],
    ["Device (meter), register, device location, installation assignment", "SAP", "Sentryx meter record with SAP device number and register", "Serial, EQUNR, ZWNUMMER"],
    ["AMI endpoint, communication state, network path", "Sentryx", "SAP device AMI attribute: endpoint id", "Endpoint id"],
    ["Hourly interval readings", "Sentryx", "Analytics platform; never SAP", "Endpoint + timestamp"],
    ["Daily midnight and billing reads", "SAP result (EABL) after validation", "Sentryx keeps the source reading", "MR document + register"],
    ["Valve state and command history", "Sentryx", "SAP disconnection order holds the business result and last confirmed state", "Command id ↔ SAP correlation id"],
    ["Events and alarms", "Sentryx", "SAP AMI event for the forwarded subset; BPEM case for actionable ones", "Sentryx event id"],
    ["Field work", "SAP service order → Clevest", "–", "Service order number"],
], widths=[2.0, 1.2, 2.2, 1.1])

landscape(doc)
hdr(doc, "2. SAP Utilities Entity Model (AMI-relevant subset)", 1)
body(doc, "Two hierarchies meet at the installation: the commercial hierarchy from business partner to contract, and the technical hierarchy from connection object to register. "
     "AMI attributes hang on the device; AMI transactions produce meter reading documents, disconnection documents and AMI events. The point of delivery is the object SAP shares with the outside world.")
doc.add_picture(SCR + r"\fig1.png", width=Inches(9.3))
caption(doc, "Figure 1 – SAP side. Solid arrows are composition; dashed arrows are transaction references. The POD external id, device serial and AMI endpoint id are the identifiers that leave SAP.")
doc.add_page_break()
hdr(doc, "3. Mueller Sentryx Entity Model", 1)
body(doc, "Sentryx is organised around the endpoint that talks to the network and the meter it is attached to. Service location is a reference, not a customer record. "
     "Interval and register reads, commands, events, groups and district metered areas hang off the meter or endpoint. Field names are the canonical names of the integration design; Mueller's API names are to be confirmed.")
doc.add_picture(SCR + r"\fig2.png", width=Inches(9.3))
caption(doc, "Figure 2 – Sentryx side. Everything in the amber box crosses to SAP; interval reads, groups, DMA, pressure and network path stay in Sentryx and the analytics platform.")
doc.add_page_break()
hdr(doc, "4. Identifier Crosswalk", 1)
body(doc, "Three identifiers bind the models. SAP owns two, Mueller owns one. Every message crossing BTP carries at least two, and the integration layer rejects any message whose identifiers do not agree with the crosswalk cached from the last reconciliation.")
doc.add_picture(SCR + r"\fig3.png", width=Inches(9.3))
caption(doc, "Figure 3 – Endpoint id is the only Mueller-owned key SAP stores; POD external id is the only SAP-owned key Sentryx stores; serial number is shared by construction.")
table(doc, ["Identifier", "Owner", "Where stored in SAP", "Where stored in Sentryx", "Used on"], [
    ["Meter serial number", "Manufacturer", "Device (serial number)", "Meter id", "All messages"],
    ["SAP device number", "SAP", "EQUNR", "External reference", "Master data, reads, commands"],
    ["AMI endpoint id (node)", "Mueller", "Device AMI attributes (endpoint id, AMS = SENTRYX, capability group)", "Endpoint id", "Reads, commands, events"],
    ["Point of delivery external id", "SAP", "EUITRANS.EXT_UI", "Service point reference", "Master data, events"],
    ["Register / channel", "SAP", "ZWNUMMER, unit, dials", "Channel id", "Reads"],
    ["Correlation id", "SAP business transaction", "Disconnection document / order, MR order", "Command correlation reference", "Commands, on-demand reads"],
    ["Contract account", "SAP", "VKONT", "Account reference (portal only, read-only)", "Portal usage and alerts"],
], widths=[1.6, 1.1, 2.6, 2.0, 1.9])

portrait(doc)
hdr(doc, "5. SAP Entity Catalogue", 1)
table(doc, ["Entity", "Table · key", "AMI-relevant attributes", "Created / changed by", "Shared with Sentryx"], [
    ["Business partner", "BUT000 · PARTNER", "Name, contact preferences (portal, alerts)", "Customer service, move-in", "No (no PII on the AMI path)"],
    ["Contract account", "FKKVKP · VKONT", "Dunning procedure, disconnection eligibility, protected-customer flag, opt-out flag", "Customer service, dunning", "Account reference to portal only"],
    ["Contract", "EVER · VERTRAG", "Move-in/out dates, installation", "Move-in/out", "No"],
    ["Connection object / premise", "EHAUISU · HAUS / EVBS · VSTELLE", "Address, premise type (special handling), GPS", "Master data", "Address via service location"],
    ["Installation", "EANL · ANLAGE", "Division, rate category, facts: vacancy, irrigation, medical/critical, disconnect lock", "Master data, move-in/out", "No (facts drive eligibility in SAP)"],
    ["Point of delivery", "EUITRANS · INT_UI / EXT_UI; EUIINSTLN link", "External id, installation and register links (measurement task)", "Installation; POD external id notification", "Yes – EXT_UI"],
    ["Device location", "EGPL · DEVLOC", "Location in premise, access notes", "Device management", "Location notification"],
    ["Device (meter)", "EQUI · EQUNR; EGERH / EGERS history", "Serial, device category, size, install date, device status, disconnection status", "EG01 create, EG31 install, EG32 remove, EG34 replace", "Yes – serial, status"],
    ["Device AMI attributes", "AMI attribute table (VERIFY per release)", "AMS = SENTRYX, capability group WATER_RDM / WATER_RD / WATER_CELL, endpoint id, AMI status, valve capable", "BAdI ISU_AMI_DM defaults; registered notification", "Yes – endpoint id"],
    ["Register", "ETDZ · ZWNUMMER (+ EZWG group)", "Register type, unit GAL/CCF, dials, decimals, billing relevance, factor", "Device category / register group", "Yes – as channel"],
    ["Meter reading order", "EABLG · ABLBELNR", "Scheduled read date, reason (periodic, on-demand, final, install), AMI order flag", "Portion scheduling, on-demand, move-out", "Order sent"],
    ["Meter reading result", "EABL · ABLBELNR + ZWNUMMER + append ZAEABL_VEE", "Reading, timestamp, type, plausibility, MDUS status and flags, VEE status Z0–Z7, case", "Result upload; validation; EL27", "Corrected reads sent back"],
    ["Disconnection document", "EDISCDOC · DISCNO", "Reference object, reason (DUNN, MOVEOUT, CUSTREQ, EMERG, MAINT), status 1/20/21/22/99, notification required", "Dunning run, workflow, move-out", "Document number as correlation id"],
    ["Disconnection / reconnection order and entry", "EDISCACT, EDISCOBJ", "Order type, planned date, status 26 requested / 27 executed, confirmation 10/20, entry date, reading, charge", "Order creation, EAMIDISCSEND01, confirmation", "Order id in command"],
    ["AMI event", "AMI event tables (VERIFY), number range ISU_AMIEVT", "Category, severity, device, timestamp, action; normalised copy in ZEDM_VEE_EVENT", "Event bulk create", "Event source"],
    ["BPEM case", "EMMA_CASE + ZAEMMA_CASE_VEE", "Category, device, rule, AI status", "Case creation from logs", "No"],
    ["Service order / notification", "AUFK / QMEL", "Order type (remote failed, meter silent, tamper, replacement), device, AMI context", "Fallback rules; Clevest completion", "Valve state after manual work"],
], widths=[1.1, 1.4, 2.0, 1.2, 0.8], size=8)

hdr(doc, "6. Sentryx Entity Catalogue", 1)
table(doc, ["Entity", "Key", "Attributes (canonical names)", "API domain", "Retention / volume"], [
    ["Service location", "servicePointRef (= SAP EXT_UI)", "Address, GPS, accountRef, status", "Installation", "Master"],
    ["Meter", "meterId (= serial)", "Model, size, type, installDate, operationalStatus, valveCapable, valveState (OPEN/CLOSED/UNKNOWN/TRANSITION), currentRegister, lastReadTs, sapDeviceRef", "Installation, Device Control", "133,500"],
    ["Endpoint / node", "endpointId", "Node type (Mi.Net, cellular), firmware, batteryStatus, lastCommTs, commStatus, networkPath, storedDays", "Networking", "1:1 with meter"],
    ["Channel", "meterId + channelId", "Unit, dials, channel type (consumption, reverse, demand), intervalMinutes 60", "Consumption", "Master"],
    ["Interval read", "channel + ts", "Value, quality (VALID/ESTIMATED/BACKFILLED/MISSING), flags", "Consumption", "3.2 M/day; ≥ 13 months (VERIFY)"],
    ["Register read", "channel + ts", "Reading at 00:00 local or on demand, quality, readType, sourceCommand", "Billing, Consumption", "133,500/day"],
    ["Command", "commandId", "Type (DISCONNECT/RECONNECT/READ/PING), state (QUEUED/SENT/ACK/COMPLETED/FAILED/TIMEOUT), requestedState, actualState, correlationRef, requestedBy, timestamps, failureCode", "Device Control", "7 years for valve commands (VERIFY)"],
    ["Event / alarm", "eventId", "Vendor code, category, severity, ts, clearedTs, attributes (flow rate, duration)", "Networking, analytics", "~2,000/day; storm 100k"],
    ["Communication status", "endpointId", "Status, lastHeard, successRate, rssi", "Networking", "Current + history"],
    ["Group", "groupId", "Name, purpose, member meters", "Groups", "Master"],
    ["District metered area", "dmaId", "Inflow meters, member meters, aggregated consumption", "DMA", "Analytics"],
    ["Collector / repeater", "deviceId", "Status, location, backhaul, served endpoints", "Networking", "34 + ~100"],
    ["Pressure sensor", "sensorId", "ts, pressure, thresholds, DMA association", "Water Pressure", "Analytics"],
], widths=[1.1, 1.2, 2.5, 0.9, 0.8], size=8)

landscape(doc)
hdr(doc, "7. Field-level Mapping", 1)
table(doc, ["Canonical message field", "SAP source / target", "Sentryx source / target", "Direction", "Rule"], [
    ["MeterMasterData.meterSerial", "Device serial (EQUI / EGERH)", "Meter.meterId", "SAP → Sentryx", "Immutable; equality is the join"],
    ["MeterMasterData.sapDeviceNo", "EQUNR", "Meter.sapDeviceRef", "SAP → Sentryx", "Stored for reconciliation only"],
    ["MeterMasterData.endpointId", "Device AMI attribute endpoint id", "Endpoint.endpointId", "Sentryx → SAP on registration; SAP → Sentryx on create if pre-paired", "1:1 with meter at any time; replacement retires the old pair"],
    ["MeterMasterData.podExternalId", "EUITRANS.EXT_UI", "ServiceLocation.servicePointRef", "SAP → Sentryx", "Set at installation; changes on device move only"],
    ["MeterMasterData.capabilities[]", "AMI capability group", "Meter.valveCapable, node type", "Both", "Mismatch → master data case"],
    ["MeterMasterData.status", "Device status, AMI status, disconnection status", "Meter.operationalStatus, valveState", "Both", "Reconciled nightly; valve disagreement priority 1"],
    ["MeterReadResult.channel", "ZWNUMMER", "Channel.channelId", "Sentryx → SAP", "Register ↔ channel table built at installation"],
    ["MeterReadResult.readTs / readingValue / unit", "EABL ADAT, ATIM, V_ZWSTAND; unit from ETDZ", "RegisterRead.ts, reading, unit", "Sentryx → SAP", "UTC → local; unit mismatch rejected, never converted"],
    ["MeterReadResult.readType / quality", "Reading type; MDUS status and flags (append)", "RegisterRead.readType, quality", "Sentryx → SAP", "ESTIMATED/BACKFILLED posted as estimated; CORRUPT rejected"],
    ["ServiceCommand.correlationId", "EDISCDOC.DISCNO + order id; or MR order id", "Command.correlationRef", "SAP → Sentryx", "Idempotency key in BTP"],
    ["ServiceCommand.commandType / reasonCode", "Category code 1 disconnect, 2 reconnect; disconnection reason", "Command.type, requestedState", "SAP → Sentryx", "Reason carried for audit"],
    ["ServiceCommandResult.state / actualValveState", "Order status 26 → 27; confirmation result code; device disconnection status", "Command.state, actualState", "Sentryx → SAP", "COMPLETED only maps to 27; TIMEOUT stays 26 with UNKNOWN"],
    ["MeterEvent.category / severity", "AMI event type and category; ZEDM_VEE_EVENT", "Event.code, severity", "Sentryx → SAP", "Vendor code → category via mapping table; unmapped → case"],
    ["MeterEvent.attributes (flowRate, duration)", "BPEM case text, portal notification", "Leak event attributes", "Sentryx → SAP, SEW", "Not stored as SAP fields"],
    ["Communication status", "Device state table (hold, last comm)", "Endpoint.commStatus, lastCommTs", "Sentryx → SAP daily", "Drives no-communication events and command holds"],
], widths=[2.0, 2.2, 1.8, 1.4, 2.1], size=8)

portrait(doc)
hdr(doc, "8. Lifecycle and Consistency Rules", 1)
table(doc, ["Area", "Rule"], [
    ["Meter and endpoint", "A meter has exactly one active endpoint. Replacement creates a new SAP device and a new Sentryx meter; the old endpoint is retired when SAP sends the change request with status retired. A node swap without meter change is a Sentryx-side change that must produce a master data changed event so SAP updates the endpoint id."],
    ["Register and channel", "Unit, dials and decimals in SAP must equal the channel definition in Sentryx; BTP compares them at installation and rejects reads whose unit does not match rather than converting. Reverse-flow and demand channels exist in Sentryx only unless SAP bills them."],
    ["Reads", "Sentryx keeps the source reading; SAP keeps the validated business reading with its VEE status on the result row. A correction in SAP is sent back to Sentryx so portal history and SAP agree. Hourly intervals never leave Sentryx except to the analytics platform."],
    ["Commands and valve state", "Sentryx owns valve state. SAP stores the last confirmed state on the device and the order. A state change reported without a matching SAP order creates a reconciliation case; a change made in the field through Clevest is notified to Sentryx by SAP."],
    ["Events", "Sentryx owns the raw event; SAP stores the normalised subset that drives a business action. Clear events close SAP cases where configured. Storm suppression keeps events in Sentryx and produces one summary per collector in SAP."],
    ["Service location and customer", "Sentryx holds only the POD external id and an account reference; no names or addresses beyond what the portal needs. Move-in and move-out change the SAP contract and, if needed, the valve state; they never change the Sentryx meter record."],
], widths=[1.5, 5.0])
hdr(doc, "9. Objects to Verify", 1)
table(doc, ["#", "Item", "Owner"], [
    ["1", "Table holding device AMI attributes (AMS, capability group, endpoint id) in the target release", "SAP basis / ABAP"],
    ["2", "AMI event tables and payload persistence", "SAP basis / ABAP"],
    ["3", "Mueller field names and identifiers for meter, endpoint, channel, service location, command and event", "Mueller"],
    ["4", "Interval and command history retention in the Sentryx tenant", "Mueller / Newport News"],
    ["5", "Register unit convention (GAL vs CCF) per meter class and its representation in Sentryx channels", "Newport News"],
], widths=[0.3, 5.0, 1.2])

out = r"C:\Users\jnamm\Downloads\NewPort NewWater works\NNWW_Sentryx_SAP_AMI_Data_Model_v1.0.docx"
doc.save(out); print("saved", out)
