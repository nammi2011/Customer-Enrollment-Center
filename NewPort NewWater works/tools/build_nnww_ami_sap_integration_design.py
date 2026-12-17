"""
Generate: Newport News Waterworks – Mueller Sentryx AMI to SAP End-to-End Integration Design
Output: NNWW_Sentryx_SAP_E2E_Integration_Design_v1.5.docx
Usage: python tools/build_nnww_ami_sap_integration_design.py [out_dir]
"""
import os, sys
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x49, 0x7D); BLUE = RGBColor(0x2E, 0x75, 0xB6); GREEN = RGBColor(0x37, 0x5A, 0x38)
ORANGE = RGBColor(0xC5, 0x5A, 0x11); WHITE = RGBColor(0xFF, 0xFF, 0xFF); BLACK = RGBColor(0, 0, 0)
GREYTX = RGBColor(0x59, 0x59, 0x59); GREY_R = "EBF3FB"; NAVY_H = "1F497D"; STEP_H = "D6E4F0"

def set_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hex_color); tcPr.append(shd)

def cp(cell, text, bold=False, color=None, size=8.5, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = cell.paragraphs[0]; p.alignment = align
    r = p.add_run(text); r.bold = bold; r.font.size = Pt(size); r.font.color.rgb = color or BLACK; return p

def hdr(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    col = {1: NAVY, 2: BLUE, 3: NAVY}.get(level, NAVY); sz = {1: 15, 2: 12.5, 3: 11}.get(level, 11)
    for r in p.runs: r.font.color.rgb = col; r.font.size = Pt(sz)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6); p.paragraph_format.space_after = Pt(3); return p

def body(doc, text, bold=False, italic=False, size=10):
    p = doc.add_paragraph(); r = p.add_run(text); r.bold = bold; r.italic = italic; r.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(4); return p

def bullet(doc, text, prefix=None, level=0):
    p = doc.add_paragraph(style='List Bullet'); p.paragraph_format.left_indent = Inches(0.3 + level * 0.25)
    p.paragraph_format.space_after = Pt(1.5)
    if prefix: r = p.add_run(prefix); r.bold = True; r.font.size = Pt(10)
    r2 = p.add_run(text); r2.font.size = Pt(10); return p

_NUM = [0]
def numbered(doc, text, restart=False):
    if restart: _NUM[0] = 0
    _NUM[0] += 1
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.35); p.paragraph_format.first_line_indent = Inches(-0.25)
    p.paragraph_format.space_after = Pt(1.5)
    r = p.add_run(f"{_NUM[0]}.  "); r.bold = True; r.font.size = Pt(10)
    r2 = p.add_run(text); r2.font.size = Pt(10); return p

def note(doc, text, kind="NOTE"):
    colors = {"NOTE": GREEN, "IMPORTANT": ORANGE, "DESIGN DECISION": BLUE, "VERIFY": ORANGE, "MUELLER": ORANGE}
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3); p.paragraph_format.space_after = Pt(4)
    r = p.add_run(f"{kind}: "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = colors.get(kind, GREEN)
    r2 = p.add_run(text); r2.italic = True; r2.font.size = Pt(9.5); r2.font.color.rgb = colors.get(kind, GREEN)

def code(doc, text):
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3)
    p.paragraph_format.space_after = Pt(4); p.paragraph_format.space_before = Pt(2)
    r = p.add_run(text); r.font.name = "Consolas"; r.font.size = Pt(8)
    rpr = r._element.get_or_add_rPr(); rf = OxmlElement('w:rFonts'); rf.set(qn('w:ascii'), 'Consolas'); rf.set(qn('w:hAnsi'), 'Consolas'); rpr.append(rf)

def table(doc, cols, rows, widths=None, size=8.5):
    t = doc.add_table(rows=0, cols=len(cols)); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    row = t.add_row()
    for i, c in enumerate(cols):
        set_bg(row.cells[i], NAVY_H); cp(row.cells[i], c, bold=True, color=WHITE, size=size, align=WD_ALIGN_PARAGRAPH.CENTER)
    for n, vals in enumerate(rows):
        row = t.add_row()
        for i, v in enumerate(vals):
            if n % 2 == 1: set_bg(row.cells[i], GREY_R)
            cp(row.cells[i], v, bold=(i == 0), size=size)
    if widths:
        t.autofit = False
        for i, w in enumerate(widths): t.columns[i].width = Inches(w)
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2); return t

def caption(doc, text):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = True; r.font.size = Pt(8.5); r.font.color.rgb = GREYTX
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(6)

def flow(doc, pid, title, trigger, steps, outcomes):
    t = doc.add_table(rows=1, cols=1); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]; set_bg(c, STEP_H)
    p = c.paragraphs[0]; r = p.add_run(f"{pid}   {title}"); r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = NAVY
    p2 = c.add_paragraph(); r2 = p2.add_run("Trigger: "); r2.bold = True; r2.font.size = Pt(9); r3 = p2.add_run(trigger); r3.font.size = Pt(9); r3.italic = True
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    table(doc, ["#", "System", "Step", "Interface / object"], [[str(i + 1), s[0], s[1], s[2]] for i, s in enumerate(steps)], widths=[0.3, 1.1, 3.4, 1.7], size=8)
    table(doc, ["Outcome", "Handling"], outcomes, widths=[1.6, 4.9], size=8)

def landscape():
    """Draw Figure 1 and return the path of the picture."""
    import tempfile
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    plt.rcParams["font.family"] = "Calibri"
    fig, ax = plt.subplots(figsize=(10, 5.6), dpi=200); ax.set_xlim(-2.5, 100); ax.set_ylim(0, 56); ax.axis("off")

    def box(x, y, w, h, head, text, fill, ink="white", ls="-"):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1", fc=fill, ec="#1F497D", lw=1.2, ls=ls))
        ax.text(x + w / 2, y + h - 2.6, head, ha="center", va="center", fontsize=12, fontweight="bold", color=ink)
        ax.text(x + w / 2, y + (h - 4) / 2, text, ha="center", va="center", fontsize=10, color=ink, linespacing=1.35)

    def arrow(a, b, style="<|-|>", ls="-"):
        ax.annotate("", xy=b, xytext=a, arrowprops=dict(arrowstyle=style, color="#1F497D", lw=1.5, mutation_scale=13, ls=ls))

    box(-2, 25, 19.5, 25, "Field", "133,500 meters\n>120,000 remote valves\n\n34 collectors\n~100 repeaters\nCellular nodes", "#EBF3FB", "black")
    box(24, 38, 18, 13, "Sentryx (today)", "Hourly data, alerts,\nvalve commands", "#2E75B6")
    box(24, 20, 18, 13, "ZENNER platform", "After the move.\nAPI not known yet", "#EBF3FB", "black", "--")
    box(49, 16, 23, 37, "SAP BTP", "", "#D6E4F0", "black")
    box(50.5, 39, 20, 8, "Sentryx adapter", "API and files", "#2E75B6")
    box(50.5, 29, 20, 8, "ZENNER adapter", "Later", "#EBF3FB", "black", "--")
    ax.text(60.5, 22.5, "Canonical AMI model\nCorrelation ids, checks, retry\nAPI Management, Event Mesh", ha="center", va="center", fontsize=10, linespacing=1.35)
    box(79, 16, 20.5, 37, "SAP S/4HANA Utilities", "AMI framework\nDevices\nMeter reading\nDisconnection\nEvents\nBilling", "#1F497D")
    box(24, 1, 18, 10, "SEW portal", "Usage, alerts, requests", "#EBF3FB", "black")
    box(49, 1, 23, 10, "Datasphere / BDC", "Analytics", "#EBF3FB", "black")
    box(79, 1, 20.5, 10, "Clevest", "Field work, existing link", "#EBF3FB", "black")
    arrow((17.8, 44), (23.7, 44)); arrow((17.8, 28), (23.7, 28), ls="--")
    arrow((42.3, 43.5), (50.2, 43)); arrow((42.3, 29), (50.2, 32.5), ls="--")
    arrow((72.3, 34), (78.7, 34)); arrow((89, 15.7), (89, 11.3)); arrow((60.5, 15.7), (60.5, 11.3), "-|>"); arrow((48.7, 17.5), (40, 11.3), "-|>")
    path = os.path.join(tempfile.gettempdir(), "ami_landscape.png"); fig.savefig(path, bbox_inches="tight", pad_inches=0.05); plt.close(fig); return path


# ═══════════════════════════════════════════════════════════════════════════
doc = Document()
for s in doc.sections:
    s.top_margin = Inches(0.9); s.bottom_margin = Inches(0.9); s.left_margin = Inches(1.0); s.right_margin = Inches(1.0)
doc.styles['Normal'].font.name = 'Calibri'; doc.styles['Normal'].font.size = Pt(10)

for _ in range(2): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Newport News Waterworks\nMueller Sentryx AMI – SAP Utilities\nEnd-to-End Integration Design"); r.bold = True; r.font.size = Pt(24); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Meter creation and installation · scheduled and on-demand reads · remote disconnect and reconnect · move-in and move-out · "
              "leak detection and meter events · analytics · field-work fallback · master data reconciliation")
r.font.size = Pt(11.5); r.font.color.rgb = BLUE
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("SAP S/4HANA Utilities AMI framework  |  SAP BTP Integration Suite, API Management, Event Mesh  |  Mueller Sentryx APIs  |  Clevest  |  SEW")
r.font.size = Pt(10); r.italic = True; r.font.color.rgb = GREYTX
doc.add_paragraph()
table(doc, ["Attribute", "Value"], [
    ["Document", "Sentryx AMI – SAP End-to-End Integration Design (build level)"],
    ["Version", "1.5 – move of the Mueller metering business to ZENNER added (sections 3.1 and 14.1, open items 11 to 17); Sentryx functions named and webhooks replaced by queries (sections 6.1, 6.2, 7 and 8); API key instead of OAuth. 1.4 – master-data decision tree added to section 16.1 (SMDS settled; activity stamp EN-01 gated on Mueller upsert-capability). 1.3 – section 16.1 added: complete enhancement inventory with per-BAdI details (zero standard-code modifications). 1.2 – master data synchronization moved to SAP Simplified Master Data Synchronization (SMDS): trigger table TEAMI_SMDSTRIGG + scheduled REAMI_SIMPLEMDSYNC emitting UtilitiesDeviceERPSmartMeterReplicationBulkRequest; interfaces AMI-01/02 consolidated; see the SMDS Design Addendum v1.0. v1.1 – standard SAP AMI disconnection objects verified and applied to P4/P5"], ["Date", "17 December 2026"],
    ["Client", "Newport News Waterworks, Virginia – 133,500 AMI meters, 24 hourly reads per meter per day, >120,000 remote disconnect valves, 900 MHz LoRaWAN, 34 collectors, ~100 repeaters"],
    ["Landscape", "Mueller Sentryx Water Intelligence Platform (AWS-hosted) and Mi.Net; SAP ECC IS-U today → SAP S/4HANA Utilities; SAP BTP; Clevest field mobile; SEW MyServices customer portal"],
    ["Inputs used", "NNWW Sentryx API Research for the CIS Integration v1.0 (16 December 2026); Sentryx Integration API Details; Sentryx Application Details (two versions); Newport News AMI Technical Architecture; Mueller network diagram and brochures; SAP standard material: AMI Integration for Utilities – Disconnection and Reconnection Process (AMI 2.0 ramp-up), AMI Use Cases S/4HANA, AMI enterprise service and BAdI inventories, Disconnect Documents and Workflow deep dive; connection-status confirmation XML samples and FDDs INT_MDM_2.6_009/010/012/015/021"],
    ["Status", "Design assumes SAP's standard AMI enterprise services; Mueller endpoint paths, schemas and security are marked MUELLER. The public API pages are offline, so Mueller must supply its guide before build. The platform after the move to ZENNER is open (section 3.1)"],
], widths=[1.4, 5.1])
doc.add_page_break()

hdr(doc, "Contents", 1)
for t_ in ["1. Executive Summary", "2. Scope, Objectives and Principles", "3. Target Architecture", "  3.1 Move from Mueller Sentryx to ZENNER", "4. System of Record and Identifier Model",
           "5. SAP AMI Framework Configuration", "6. BTP Integration Layer Design", "  6.1 Sentryx connectivity", "  6.2 Sentryx functions used", "7. End-to-End Process Designs",
           "  P1 Meter creation, installation, replacement and removal", "  P2 Scheduled meter reads (daily MNRR and bill-cycle)", "  P3 On-demand read",
           "  P4 Remote disconnect (non-payment)", "  P5 Remote reconnect (payment and clearance)", "  P6 Move-in and move-out", "  P7 Leak detection and high-usage alerts",
           "  P8 Meter and network events", "  P9 Field-work fallback to Clevest", "  P10 Master data reconciliation", "  P11 Analytics and customer usage",
           "8. Interface Catalogue", "9. Canonical AMI Model and Event Topics", "10. Error Handling, Retry and Idempotency", "11. Security and Audit",
           "12. Volumes, Performance and Retention", "13. Monitoring and KPIs", "14. ECC IS-U Today and S/4HANA Transition", "  14.1 Change of the AMI platform", "15. Testing", "16. Object Inventory",
           "17. Open Items for Mueller and Newport News", "Appendix A – Connection Status Message Samples", "Appendix B – BAdI Implementations", "Appendix C – Glossary"]:
    bullet(doc, t_)
doc.add_page_break()

# ── 1 ──────────────────────────────────────────────────────────────────────
hdr(doc, "1. Executive Summary", 1)
body(doc, "Newport News Waterworks already operates one of the largest remote-disconnect water AMI deployments in the United States. Sentryx collects "
     "about 3.2 million hourly readings a day and executes valve commands on more than 120,000 meters. SAP ECC IS-U is integrated today through a mix "
     "of built-in Mueller integrations, scheduled files and API calls; the S/4HANA modernisation is the moment to replace that mix with one governed "
     "design. This document specifies that design at build level: which SAP AMI enterprise service carries each message, which Sentryx function it "
     "maps to, how SAP BTP mediates it, what happens on every failure, and which SAP configuration and enhancements are needed.")
body(doc, "Design in one paragraph: SAP stays the commercial system of record and drives every business process through its standard AMI framework; "
     "Sentryx stays the operational system of record for endpoints, interval history, analytics and command execution; SAP BTP Integration Suite maps the "
     "SAP enterprise services to the Sentryx functions behind API Management, Event Mesh carries asynchronous results and events, and Clevest receives "
     "field work whenever a remote action cannot complete. No hourly interval data is loaded into SAP; SAP receives daily midnight reads, billing reads, "
     "on-demand reads, command results and business-relevant events.")
note(doc, "Mueller announced on 4 November 2026 that its metering business, including Sentryx customers, moves to ZENNER USA. SAP and the canonical model "
     "stay as designed. Only the adapter towards the AMI platform changes. Do not start the Sentryx adapter before the move date is known (sections 3.1 and 14.1).", "IMPORTANT")
table(doc, ["Process", "SAP driver", "Sentryx domain", "Pattern"], [
    ["P1 Meter creation and installation", "Device management (EG01, EG31/EG30) and AMI master data exchange", "Install Generic Water Meters, Decommission Device", "Async request / confirmation"],
    ["P2 Scheduled reads", "Meter reading orders and result upload", "Site reading query, billing files", "Daily batch (06:00 MNRR) + bill-cycle API"],
    ["P3 On-demand read", "Customer service / meter reading order with priority", "On Demand Read Task", "Sync request, async result"],
    ["P4/P5 Disconnect and reconnect", "Disconnection document and connection status change", "Disconnect Task, Reconnect Task", "Command + async result + reconciliation"],
    ["P6 Move-in / move-out", "Move-in/out processing orchestrating P3 and P4/P5", "On Demand Read Task, Disconnect Task, Reconnect Task", "Orchestrated"],
    ["P7 Leak and high usage", "BPEM case, customer notification", "Consumption analytics events", "Event"],
    ["P8 Meter and network events", "AMI Event Management, BPEM", "Alert functions, queried", "Event, daily batch"],
    ["P9 Field-work fallback", "Service order to Clevest", "–", "Existing real-time Clevest integration"],
    ["P10 Reconciliation", "Device / installation master", "Meter and status functions", "Daily control report"],
    ["P11 Analytics", "Datasphere / BDC, SEW portal", "Consumption, DMA and pressure functions", "Extraction, portal feed"],
], widths=[1.9, 2.0, 1.4, 1.2])

# ── 2 ──────────────────────────────────────────────────────────────────────
hdr(doc, "2. Scope, Objectives and Principles", 1)
hdr(doc, "2.1 Objectives", 2)
for t_ in ["Deliver every AMI-enabled business process end to end on SAP's standard AMI framework so that upgrades, monitoring and support stay standard.",
           "Replace point-to-point files and custom calls with governed APIs and events on SAP BTP, insulated from Mueller payload changes by a canonical AMI model.",
           "Make every remote valve command a controlled, idempotent, auditable transaction that completes only on confirmed device state.",
           "Keep the 1.2 billion interval readings a year in Sentryx and the analytics platform; load only business-relevant data into SAP.",
           "Give customer service, billing, collections and field operations one consistent view of meter state across SAP, Sentryx, Clevest and the portal."]:
    bullet(doc, t_)
hdr(doc, "2.2 In and Out of Scope", 2)
table(doc, ["In scope", "Out of scope"], [
    ["Meter and endpoint lifecycle: create, install, replace, remove, retire", "Meter procurement, inventory and warehouse processes"],
    ["Daily midnight reads, bill-cycle reads, final reads, on-demand reads, validation hand-off", "Rate design and billing configuration"],
    ["Remote disconnect and reconnect for non-payment, move-out, move-in, customer request, emergency", "Physical valve maintenance"],
    ["Leak, high-usage, communication, tamper and device-health events into SAP and the portal", "Sentryx internal analytics algorithms"],
    ["Field-work fallback through the existing SAP–Clevest integration", "Clevest configuration itself"],
    ["Master data reconciliation, monitoring, security, cutover", "Network (LoRaWAN, collectors, repeaters) engineering"],
    ["Analytics feed for interval history, DMA and pressure", "Building the analytics reports"],
], widths=[3.3, 3.2])
hdr(doc, "2.3 Design Principles", 2)
for t_ in ["One system of record per data domain (section 4); the other systems hold synchronised copies with the owner's identifier.",
           "SAP initiates every business process; Sentryx initiates only telemetry and events.",
           "Command acceptance is not completion: every disconnect, reconnect and on-demand read has an explicit device-level outcome or an explicit unknown state.",
           "Every message carries an enterprise correlation id from the SAP business transaction to the Sentryx command id and, when needed, the Clevest order.",
           "Idempotency at the boundary: duplicate files, redelivered events or repeated user clicks never produce a second physical action.",
           "One adapter per AMI platform: names, codes, ids and sign-in of Sentryx exist only in the Sentryx adapter in BTP, so that another platform can replace it without a change in SAP.",
           "Standard before custom: SAP AMI enterprise services and BAdIs first, BTP mapping second, ABAP enhancement last."]:
    bullet(doc, t_)

# ── 3 ──────────────────────────────────────────────────────────────────────
hdr(doc, "3. Target Architecture", 1)
doc.add_picture(landscape(), width=Inches(6.5)); doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
caption(doc, "Figure 1 – Target landscape. Sentryx is the head end and operational store until the move to ZENNER; SAP BTP is the only path between Sentryx and SAP; SAP drives the business processes.")
table(doc, ["Layer", "Component", "Role in this design"], [
    ["Field", "Mueller smart meters and remote disconnect meters, Mi.Net nodes, cellular nodes", "Measure hourly, store locally on outage, execute valve and read commands"],
    ["Network", "900 MHz LoRaWAN, 34 collectors, ~100 repeaters, Mueller NOC", "Two-way transport; NOC monitors network health"],
    ["AMI platform", "Sentryx today; the ZENNER platform after the move (section 3.1)", "Head end, interval store, analytics, command execution, event source"],
    ["Integration", "SAP BTP: API Management, Cloud Integration, Event Mesh, Cloud Connector, Alert Notification, Integration Advisor for the canonical model", "Mapping, orchestration, security, retry, correlation, monitoring"],
    ["Core", "SAP S/4HANA Utilities with AMI business functions; today ECC IS-U EhP with the same services", "Customer, contract, device, meter reading, disconnection, billing, BPEM, event management"],
    ["Field work", "Clevest, integrated with SAP in real time (existing)", "Service orders for anything a remote action cannot complete"],
    ["Customer", "SEW MyServices", "Usage views, leak and high-usage notifications, start/stop requests"],
    ["Analytics", "SAP Datasphere or Business Data Cloud; Sentryx exports", "Interval history, DMA and pressure analytics, KPI reporting"],
], widths=[0.9, 2.9, 2.7])
hdr(doc, "3.1 Move from Mueller Sentryx to ZENNER", 2)
table(doc, ["Topic", "What Mueller has published", "Effect on this design"], [
    ["Timing", "Mostly complete in Mueller's fiscal year 2027, read here as October 2026 to September 2027. Some work can take longer", "SAP goes live around October or November 2027. The platform can change shortly before or after that date"],
    ["Sentryx", "Supported until customers are moved. No end date. The login is not disabled for now", "Ask for the end date in writing (open item 11)"],
    ["Billing interface", "Mueller makes every effort not to affect the billing / CIS file. It says nothing about the API", "The daily read file is the safer option during the move. Valve commands depend on the API"],
    ["Data", "Customer data can be downloaded and is to be moved to ZENNER", "Export the hourly, alert and command history before the move"],
    ["Hardware", "Mueller keeps the hardware contracts and warranties. Both companies develop equipment that reads Mueller's radios", "Confirm that the remote valve works on the new platform (open item 12)"],
], widths=[1.0, 2.9, 2.6], size=8)
body(doc, "Not published: the ZENNER API, its CIS interface, and its support for the valve of the Mueller 420 meter.")
table(doc, ["If the move takes place", "Then build", "Remark"], [
    ["Before SAP go-live", "The ZENNER adapter only", "The current interface of SAP ECC to Sentryx must change too. Agree this with the current integrator"],
    ["After SAP go-live", "The Sentryx adapter first, the ZENNER adapter later", "Two adapters and one platform change in operation (section 14.1)"],
    ["At the same time as SAP go-live", "Avoid", "Ask for a period without platform change: from the last SAP test cycle until two bill cycles after go-live"],
], widths=[1.6, 2.0, 2.9], size=8)
note(doc, "The City should decide which case applies before the AMI build starts. Until then, build SAP, the canonical model and the checks in BTP, and test them with simulated responses.", "DESIGN DECISION")

# ── 4 ──────────────────────────────────────────────────────────────────────
hdr(doc, "4. System of Record and Identifier Model", 1)
table(doc, ["Data domain", "System of record", "Synchronised copy", "Key"], [
    ["Business partner, contract account, contract, premise, installation", "SAP", "None in Sentryx (Sentryx holds a service-location reference only)", "SAP ids"],
    ["Device (meter), register, device location, installation assignment", "SAP", "Sentryx meter record with SAP device number and register", "SAP device number (EQUNR / serial), register number"],
    ["AMI endpoint (Mi.Net node id, cellular node), communication state, network path", "Sentryx", "SAP device attribute AMI endpoint id (device category AMI, AMS Sentryx)", "Endpoint id (e.g. MN987654)"],
    ["Hourly interval readings", "Sentryx", "Analytics platform; never SAP", "Endpoint id + timestamp"],
    ["Daily midnight and billing reads", "SAP meter reading document (EABL) after validation", "Sentryx keeps the source reading", "MR document + register"],
    ["Valve state and command history", "Sentryx", "SAP disconnection document holds the business result and the last confirmed state", "Command id ↔ SAP correlation id"],
    ["Events and alarms", "Sentryx", "SAP AMI event record for the subset forwarded; BPEM case for actionable ones", "Sentryx event id"],
    ["Field work", "SAP service order → Clevest work order", "–", "Service order number"],
    ["Customer usage presentation", "Portal fed from Sentryx", "–", "Account ↔ SAP contract account"],
], widths=[2.0, 1.2, 2.2, 1.1])
hdr(doc, "4.1 Identifier crosswalk", 2)
body(doc, "The crosswalk is the single most important data object in the integration. It is maintained in SAP on the device (AMI attributes on the device "
     "and the point-of-delivery external id) and mirrored to Sentryx through P1. Every message carries at least two of the three identifiers so that BTP "
     "can validate the mapping on each hop and quarantine anything that does not match.")
table(doc, ["Identifier", "Owner", "Where stored in SAP", "Where stored in Sentryx", "Used on"], [
    ["Meter serial number", "Manufacturer", "Device (serial number)", "Meter id", "All messages"],
    ["SAP device number", "SAP", "EQUNR / device", "External reference", "Master data, reads, commands"],
    ["AMI endpoint id (node)", "Mueller", "Device: AMI attributes (endpoint id, AMS = SENTRYX, AMI capability group)", "Endpoint id", "Reads, commands, events"],
    ["Point of delivery (POD) external id", "SAP", "POD with external id sent to Sentryx", "Service location reference", "Master data, events"],
    ["Register / channel", "SAP", "Register number, unit GAL or CCF, dials", "Channel id", "Reads"],
    ["Correlation id", "SAP business transaction", "Disconnection document, MR order, custom log", "Command reference field", "Commands, on-demand reads"],
], widths=[1.4, 0.8, 1.7, 1.3, 1.3])

# ── 5 ──────────────────────────────────────────────────────────────────────
hdr(doc, "5. SAP AMI Framework Configuration", 1)
body(doc, "SAP Utilities ships a complete AMI framework once business functions ISU_AMI_1 to ISU_AMI_4 are active: advanced metering system (AMS) definition, "
     "device category attributes, AMI capability groups, Simplified Master Data Synchronization (business function ISU_AMI_5, transaction EAMISMDS), enterprise services for meter reading, connection status, events and profiles, and "
     "BAdIs for every outbound and inbound step. The design uses that framework; the table lists what to configure.")
table(doc, ["IMG area (SAP Utilities → Advanced Metering Infrastructure)", "Setting", "Value for Newport News"], [
    ["Basic settings → Define advanced metering systems", "AMS id, description, communication channel", "SENTRYX – Mueller Sentryx via BTP; logical port to Integration Suite. A second entry for the ZENNER platform follows when its interface is known. BTP selects the adapter from the AMS id"],
    ["Define AMI capability groups", "Capabilities per group", "AMICAG WATER_RDM: remote read, remote disconnect/reconnect, on-demand read, interval (hourly) profile, events. AMICAG WATER_RD: same without valve. AMICAG WATER_CELL: cellular node"],
    ["Device category / device attributes", "AMI-capable flag, AMS default, capability group default", "Mueller RDM meter categories → WATER_RDM; encoded meters with node → WATER_RD; cellular → WATER_CELL (BAdI ISU_AMI_DM CHG_DEFAULT_AMICAG_* sets defaults on creation and replacement)"],
    ["Meter reading → AMI meter reading", "MR order sending, result upload settings, on-demand read reasons, timeout", "Send MR orders for AMI devices; result upload through the bulk create/change services; on-demand reason 'CSR request' and 'move-out final read'; timeout 5 minutes then asynchronous"],
    ["Disconnection → AMI (section 5.2)", "Disconnection reasons that allow remote execution; work item categories with 'notification required'; dunning activity creating orders for advanced meters; mass activity variants for EAMIDISCSEND01; connection status change processing", "Reasons DUNN (non-payment), MOVEOUT, CUSTREQ, EMERG, MAINT; notification required for DUNN; automatic remote execution when the device has valve capability; fallback rule to service order after one retry"],
    ["Event management", "Event types, categories, BRFplus rules, processing chunk", "Categories LEAK, HIGHUSE, COMM, TAMPER, HEALTH, VALVE, DATAQ mapped from Sentryx event codes (section P8)"],
    ["Profiles (EDM)", "Not used for hourly data", "Interval profiles stay in Sentryx; no UtilitiesTimeSeries import configured (decision D3)"],
    ["Service communication → logical ports and monitor", "Outbound ports per service; AMI message monitor", "All ports point at Integration Suite; monitor role for AMI operations"],
    ["Number ranges", "AMI events ISU_AMIEVT; AMI messages", "Standard"],
], widths=[2.0, 1.8, 2.7])
hdr(doc, "5.1 Enterprise services used", 2)
table(doc, ["Service (SAP naming)", "Direction", "Process"], [
    ["UtilitiesDeviceERPSmartMeterCreateRequest_Out / BulkCreateRequest_Out and CreateConfirmation_In", "SAP → Sentryx", "P1 device creation"],
    ["UtilitiesDeviceERPSmartMeterChangeRequest_Out / Confirmation_In", "SAP → Sentryx", "P1 change, retirement"],
    ["UtilitiesDeviceERPSmartMeterLocationNotification_Out", "SAP → Sentryx", "P1 installation location"],
    ["SmartMeterUtilitiesMeasurementTaskERPPointOfDeliveryAssignedNotification_Out", "SAP → Sentryx", "P1 register/measurement task and POD assignment"],
    ["UtilitiesDeviceERPSmartMeterRegisteredNotification_In", "Sentryx → SAP", "P1 endpoint registered on the network"],
    ["SmartMeterUtilitiesPointOfDeliveryERPExternalIDNotification_Out", "SAP → Sentryx", "P1 service location reference"],
    ["SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out / BulkCreateConfirmation_In", "SAP → Sentryx", "P2/P3 meter reading orders (scheduled and on-demand)"],
    ["SmartMeterMeterReadingDocumentERPBulkCancellationRequest_Out / Confirmation_In", "SAP → Sentryx", "P2 order cancellation"],
    ["MeterReadingDocumentERPResultBulkCreateRequest_In / BulkChangeRequest_In and Confirmations_Out", "Sentryx → SAP", "P2/P3 results"],
    ["MeterReadingDocumentERPResultCreateRequest / ChangeRequest (SAP → MDUS)", "SAP → Sentryx", "P2 corrected reads back to Sentryx"],
    ["SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out / CreateConfirmation_In", "SAP ↔ Sentryx", "P4/P5/P6 disconnect and reconnect"],
    ["SmartMeterUtilitiesConnectionStatusChangeRequestERPBulkNotification / cancellation", "SAP ↔ Sentryx", "P4 cancellation"],
    ["UtilitiesSmartMeterEventERPBulkCreateRequest_In / Confirmation_Out", "Sentryx → SAP", "P7/P8 events"],
    ["Operational ping / connection status query (per FDD INT_MDM_2.6_021)", "SAP ↔ Sentryx", "P8, P9 diagnostics"],
], widths=[3.6, 1.0, 1.9], size=8)
note(doc, "All services exist in ECC 6.0 EhP 7/8 with the AMI business functions and in S/4HANA Utilities. The same iFlows serve both, which is what makes the ECC-to-S/4 transition an endpoint switch rather than a rebuild (section 14).", "DESIGN DECISION")
hdr(doc, "5.2 Standard disconnection and reconnection objects used by P4–P6", 2)
body(doc, "SAP AMI Integration for Utilities (AMI 2.0, delivered with ERP 6.0 EhP 5 and carried into S/4HANA) already models the remote disconnection "
     "process end to end. The design uses these objects unchanged; only eligibility rules, fallback and audit enrichment are added in BAdIs.")
table(doc, ["Object", "Standard behaviour", "Use in this design"], [
    ["Disconnection document (EC85 create, EC86 change)", "Reference object business partner, contract account, contract, connection object, premise, installation or device; statuses 1 new → 20 disconnection started → 21 disconnection carried out → 22 reconnection started → 99 completed; disconnection reason; 'Notification required' flag", "One document per SAP business event (dunning, move-out, customer request, emergency); document number is the enterprise correlation id"],
    ["Disconnection / reconnection order", "Created on the document; for advanced meters the order can be triggered remotely ('Trigger Remote Disconnection'); order status 26 – Remote Disconnection Requested when the enterprise service is sent, 27 – Remote Disconnection Executed on successful confirmation; device AMI status set to DISC; order confirmation codes 10 (disconnection completed) and 20 (reconnection completed)", "Status 26/27 drive the SAP side of the command lifecycle; BTP maps Sentryx states onto the confirmation that moves 26 → 27 or leaves 26 with an error entry"],
    ["Dunning activity for advanced meters", "Dunning activity run creates the disconnection document and, for advanced meters, the disconnection order immediately (1:1 per meter), plus notification work item and worklist when the work item category requires it", "Non-payment path P4: the dunning run produces document, order and notification item in one step; no custom batch is needed to create disconnection documents"],
    ["Customer notification work item and worklist", "Processed by a notification specialist (CRM IC WebClient target object IUICDISC, or ERP worklist); agreement with the customer recorded; order released after notification", "Regulatory notice before non-payment disconnection; work item completion is the release gate before EAMIDISCSEND01 sends the order"],
    ["EAMIDISCSEND01 – mass activity send disconnection orders", "Selects released orders by region, planned date and status and sends the connection status change requests in mass", "Daily disconnect cycle after the notice period; also used for scheduled reconnect batches; throttled to Mueller command quota by package size and parallel jobs"],
    ["EAMIDISCMON01 – monitoring of disconnection orders", "Lists disconnection and reconnection orders for advanced and classical meters by status with navigation to the document and to AMI monitoring", "Operations view of orders stuck in 26 (requested but not confirmed); feeds the hourly command reconciliation"],
    ["EAMIDISCRESCH01 – reschedule disconnection orders", "Reschedules one or many orders (planned date/time), with simulation mode and log", "Weather, holiday and moratorium handling; cancellation race after payment"],
    ["Disconnection entry with meter read and charge tabs", "Disconnection or reconnection entry records date/time, meter reading (MR type) and reconnection charge", "The on-demand read (P3) and the Sentryx confirmation timestamp populate the entry automatically through the BAdI; reconnection fee posted from the charge tab configuration"],
], widths=[1.7, 2.5, 2.3], size=8)
note(doc, "Newport News runs SAP CRM today alongside ECC IS-U; the notification work item can be processed in the CRM Interaction Center. On S/4HANA the same worklist is processed in the S/4 customer service interaction or in Fiori; confirm the target UI during the S/4 design.", "NOTE")

# ── 6 ──────────────────────────────────────────────────────────────────────
hdr(doc, "6. BTP Integration Layer Design", 1)
table(doc, ["Component", "Design"], [
    ["API Management", "API proxies for the Sentryx-facing APIs (on-demand read, device control, installation, status query) and for SAP-facing inbound APIs; policies: the Sentryx API key is added here and never passed to SAP, quota per client, spike arrest, JSON threat protection, correlation id injection, audit logging to Cloud Logging"],
    ["Cloud Integration", "One integration package NNWW-AMI with iFlows per process (section 8); XSLT/Groovy mappings SAP service ↔ canonical ↔ AMI platform, with the platform part in separate adapter iFlows; JMS queues for asynchronous legs; dead-letter handling; message-level idempotency store (Data Store keyed by correlation id)"],
    ["Event Mesh", "Topics for command results, reads available, leak and usage alerts, communication and device events, master data changes (section 9); queues per consumer (SAP inbound iFlow, BPEM publisher, portal notifier, analytics)"],
    ["Cloud Connector", "Exposes SAP inbound SOAP endpoints and OData services to Cloud Integration; no direct internet exposure of SAP"],
    ["Alert Notification", "Integration failures, dead-letter growth, command timeout clusters, mass communication loss → AMI operations and SAP support"],
    ["Integration Advisor", "Maintains the canonical AMI message types (MeterMasterData, MeterReadResult, ServiceCommand, ServiceCommandResult, MeterEvent) and the mapping guidelines to SAP services and Sentryx schemas"],
    ["Environments", "DEV/QA/PRD subaccounts; Sentryx sandbox tenant for QA (MUELLER: confirm availability of test meters and command simulation)"],
], widths=[1.4, 5.1])
hdr(doc, "6.1 Sentryx connectivity", 2)
table(doc, ["Item", "Design", "Status"], [
    ["Protocol", "HTTPS REST to https://api.sentryx.io. Water meter functions use /v1-wm/sites/{siteName}/…. BTP queries results and events, because no webhook was found", "MUELLER: confirm whether webhooks exist"],
    ["Authentication", "API key, created in the profile of a Sentryx user. The key has the roles of that user. Two technical users: one for reading, one for valve commands. Never use the user of today's interface, because a new key switches the old one off", "Seen in the public API pages. MUELLER: confirm, and confirm how the key is sent"],
    ["Key change", "One user has only one active key, so every change interrupts the interface for a short time. Stop the queue, create the key, store it, test, start the queue", "MUELLER: confirm if two keys can overlap"],
    ["Network", "Allow-listed egress IPs of the BTP subaccount; Mueller allow-list on their gateway", "MUELLER: confirm"],
    ["Rate limits", "Design assumes 20 commands/s and 200 reads/s sustained; bulk batches of 500", "MUELLER: confirm quotas"],
    ["File fallback", "SFTP for daily MNRR extract if the API cannot deliver 133,500 reads in the 06:00 window; control totals and acknowledgement file", "Decision at API discovery"],
], widths=[1.1, 3.6, 1.8])
hdr(doc, "6.2 Sentryx functions used", 2)
body(doc, "The names come from the public API reference, as a search engine still holds it. The pages themselves are offline. Request fields, response fields and status codes are not known. "
     "This table belongs to the Sentryx adapter only.")
table(doc, ["Interface", "Sentryx function", "Open"], [
    ["AMI-01, AMI-02", "Install Generic Water Meters (POST); Update Billing Meter Information (PUT); Decommission Device (DELETE)", "Create and update in one call?"],
    ["AMI-03, AMI-15", "Get Meters; Get Meter Details by Device ID; Get Meter CIS Details (GET)", "Field for the first communication"],
    ["AMI-04, AMI-06", "Get Site Meters Consumption and Reading Data (GET), or the Billing Response file", "Capacity for 133,500 reads, midnight value"],
    ["AMI-05", "Billing Request file; Get Meter Billing Information (GET)", "API function for a read order"],
    ["AMI-07", "Schedules an On Demand Read Task for a Meter(s) (POST)", "How the result is returned"],
    ["AMI-08", "Check by serial number whether the meter has a remote valve (GET); Schedules a Disconnect Task; Schedule a Reconnect Task (POST)", "Task id, immediate answer"],
    ["AMI-09, AMI-14", "Schedule a Get Disconnected Status Task (POST); Get Meter Status (GET)", "Is the valve position live or stored? End states"],
    ["AMI-10", "No function found that cancels a task", "Is there one?"],
    ["AMI-12, AMI-13", "Get All Meter Device Alerts; Get Meter's Alerts; Get All Meter Alert Types (GET)", "Query by time, cleared alerts"],
    ["AMI-17", "Get Site Devices Consumption Data; Get DMA Consumption (GET)", "Export of the full history"],
], widths=[1.1, 3.6, 1.8], size=8)
table(doc, ["Alert type seen in Sentryx", "Canonical category"], [
    ["SmallLeak, LargeLeak", "LEAK"],
    ["HighFlowRate, ProvisionedConsumptionThreshold", "HIGHUSE"],
    ["Tamper", "TAMPER"],
    ["UnableToReadDevice, DeviceReadFailure", "COMM"],
    ["BatteryHealthAlert, WheelLocationError, NoFlow", "HEALTH"],
    ["ReverseFlow", "HEALTH, with high severity: possible backflow"],
    ["Flow after disconnect; high flow after a reconnect (named in a 2019 Mueller paper)", "VALVE. Confirm the names in Sentryx"],
], widths=[3.9, 2.6], size=8)
note(doc, "Sentryx also has a 'soft disconnect' setting. Its meaning is not described. Do not use it before Mueller explains it.", "MUELLER")

# ── 7 PROCESSES ────────────────────────────────────────────────────────────
doc.add_page_break()
hdr(doc, "7. End-to-End Process Designs", 1)
body(doc, "Each process lists the trigger, the numbered steps across systems with the interface or object used, and the outcomes with their handling. "
     "Step tables read top to bottom; where a step is asynchronous the wait is stated.")

hdr(doc, "P1 Meter creation, installation, replacement and removal", 2)
flow(doc, "P1a", "New meter creation and installation (new service or planned replacement)",
     "Meter received into stock, or Clevest completes an installation work order with meter serial, endpoint id, install reading and GPS",
     [["SAP", "Device created (EG01 or mass upload from Mueller shipment file) with device category AMI-capable; BAdI ISU_AMI_DM sets AMS SENTRYX and capability group WATER_RDM / WATER_RD by category", "Device master, AMI attributes"],
      ["SAP → BTP → Sentryx", "Device creation sent; iFlow maps to the Sentryx installation function (meter id, serial, size, type, endpoint id if already paired at the factory)", "UtilitiesDeviceERPSmartMeterCreateRequest_Out → Install Generic Water Meters"],
      ["Sentryx → BTP → SAP", "Creation confirmed with Sentryx meter reference", "…CreateConfirmation_In"],
      ["SAP", "Service order for installation (new connection) or replacement to Clevest through the existing integration; technician installs meter and node, records install reading, endpoint id, valve state and photos", "Service order → Clevest work order"],
      ["Clevest → SAP", "Completion posts device installation EG31 (or replacement EG30) with installation reading and endpoint id; AMI attributes updated", "Existing Clevest–SAP completion interface"],
      ["SAP → BTP → Sentryx", "Location, measurement task (register, unit, dials, billing relevance) and POD external id notified so Sentryx links the endpoint to the service location", "…LocationNotification_Out, …MeasurementTaskERPPointOfDeliveryAssignedNotification_Out, …PointOfDeliveryERPExternalIDNotification_Out"],
      ["Sentryx → BTP → SAP", "Endpoint joins the LoRaWAN network and reports; BTP finds it in its query of new meters and creates the registered notification with network id and first read; BAdI ISU_AMI_DEVICE_MDE processes it and sets device status 'AMI active'", "UtilitiesDeviceERPSmartMeterRegisteredNotification_In"],
      ["SAP", "Installation reading validated as the opening read (P2 layer); meter reading orders now go to Sentryx for this device", "MR result, device status"]],
     [["Success", "Device AMI-active in SAP; Sentryx meter record linked to endpoint and service location; first hourly reads flowing"],
      ["Sentryx rejects creation (unknown model, duplicate serial)", "Confirmation error → BPEM case MD_AMI_CREATE to master data team; device stays 'AMI pending'; MR orders default to manual until resolved"],
      ["No registered notification within 48 h of installation", "P10 reconciliation raises case AMI_NOT_REGISTERED; AMI operations checks node and coverage; Clevest revisit if needed"],
      ["Replacement", "EG30 full replacement removes the old device (final read from Sentryx via P3 before removal, or technician reading) and installs new; Sentryx receives change request retiring the old endpoint and creation for the new; command capability re-evaluated"],
      ["Removal / retirement", "EG32 removal → UtilitiesDeviceERPSmartMeterChangeRequest_Out with status retired; Sentryx endpoint deactivated; device scrapped in SAP"]])
note(doc, "Mueller and Ferguson deliver meters with the node pre-paired; the endpoint id is therefore known at creation for new stock, and only confirmed at installation for field-paired nodes. The iFlow accepts both: endpoint id optional on create, mandatory on the installation notification.", "NOTE")

hdr(doc, "P2 Scheduled meter reads – daily midnight reads and bill-cycle reads", 2)
body(doc, "Two schedules coexist. The daily midnight register read (MNRR) for every meter arrives at 06:00 and gives SAP a validated daily read for "
     "customer service, final bills and the interval-versus-register check. The bill-cycle read is the subset of those reads that falls on a contract's "
     "scheduled read date; SAP selects it through meter reading orders so that standard billing, estimation and monitoring behave as they always have.")
flow(doc, "P2a", "Daily midnight register reads (MNRR)",
     "Sentryx daily export at 05:30 for all 133,500 meters (midnight register value per channel); BTP job 06:00",
     [["Sentryx → BTP", "Site reading query or Billing Response file (SFTP): meter id, endpoint id, channel, register value at 00:00 local, unit, quality flags (estimated, backfilled, corrupt), last-communication time", "Get Site Meters Consumption and Reading Data / file"],
      ["BTP", "Validate crosswalk (endpoint ↔ SAP device/register) against the mapping cache; quarantine unmatched rows; split into batches of 500", "iFlow AMI_MNRR_IN"],
      ["BTP → SAP", "Bulk result upload; reason code 'periodic AMI read'; MDUS status and flags in extension fields", "MeterReadingDocumentERPResultBulkCreateRequest_In"],
      ["SAP", "Standard meter reading validation plus the VEE hook (register rules R01–R16 from the EDM VEE design); plausible results posted, implausible to monitoring and BPEM", "MR document, validation, BPEM"],
      ["SAP → BTP → Sentryx", "Item-level confirmation (created / implausible / rejected)", "…BulkCreateConfirmation_Out"],
      ["SAP", "06:35 cross-source run: register consumption versus Sentryx daily interval total (requested through Get Meter Consumption Data for flagged meters only), estimation streaks, conflicts", "ZEDM_VEE_MR_DAILY"]],
     [["Success", "133,500 daily reads posted by 06:30; billing reads available for the day's bill cycles"],
      ["Missing meters in the export", "Reconciliation lists meters without a read; if the endpoint has not communicated for 3 days → event COMM_LOST (P8); billing uses standard estimation only after policy days"],
      ["Sentryx quality flag estimated / backfilled", "Posted as estimated result; rule R10 counts the streak; on-demand read requested on the third consecutive estimate"],
      ["File / API failure", "Retry 3 × 10 min; alert to integration team; billing runs with previous reads and standard estimation if the 08:00 deadline passes; replay when data arrives, with duplicate detection by meter, register and timestamp"]])
flow(doc, "P2b", "Bill-cycle and final reads through meter reading orders",
     "Meter reading order creation for the portion (EL06 / EL09) or move-out",
     [["SAP", "MR orders created for AMI devices with the scheduled read date; BAdI ISU_AMI_MR MRD_CREATE_REQUEST_OUT collects them", "MR orders"],
      ["SAP → BTP → Sentryx", "Bulk order sent with due date; Sentryx registers the request (or BTP resolves it from the MNRR already received for that date)", "SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out → Billing Request file or API"],
      ["Sentryx → BTP → SAP", "Result on the due date from the midnight read for that date (no new field read needed); if the midnight read is missing Sentryx performs an on-demand read", "MeterReadingDocumentERPResultBulkCreateRequest_In"],
      ["SAP", "Result posted against the order; billing proceeds", "MR document → billing"]],
     [["Success", "Order fulfilled with the midnight read of the due date; no truck roll"],
      ["No read by due date + 2 days", "Standard MR monitoring; on-demand read (P3); estimation per policy; BPEM case for repeated failures"],
      ["Order cancelled in SAP", "Cancellation service sent; Sentryx drops the request"]])
note(doc, "Decision D3: hourly interval values are not imported into SAP EDM profiles. SAP has no billing need for hourly water data; the register read is the billing determinant. The interval VEE rules from the EDM VEE design that need intervals (sum check, outage correlation) run against Sentryx daily totals fetched on demand for flagged meters only.", "DESIGN DECISION")

hdr(doc, "P3 On-demand read", 2)
flow(doc, "P3", "On-demand read from customer service, billing or a process",
     "CSR action in the customer interaction centre or Fiori, move-out final read, disconnect pre-read, exception resolution",
     [["SAP", "User or process creates an MR order with reason 'on-demand' and priority; BAdI ISU_AMI_ATTR_MR controls the on-demand button and authorisation", "MR order, ISU_AMI_ATTR_MR"],
      ["SAP → BTP → Sentryx", "Single-item order sent synchronously; BTP schedules one On Demand Read Task, stores its id with the correlation id, and queries the result for up to 60 s", "…MeterReadingDocumentERPCreateRequest_Out → On Demand Read Task"],
      ["Sentryx", "Sends the read command over LoRaWAN; endpoint responds with the current register value", "Mi.Net"],
      ["Sentryx → BTP → SAP", "Result returned; BTP maps to the result create; SAP posts the reading with reason on-demand and shows it to the user", "MeterReadingDocumentERPResultCreateRequest_In"],
      ["SAP", "If no result within 60 s the order stays open and the user is told 'requested, result will follow'; result arrives asynchronously within the device timeout (up to 15 min)", "MR order status"]],
     [["Success", "Current read visible to the CSR within a minute"],
      ["Device not communicating", "Sentryx returns last-known read with timestamp and status STALE; SAP posts nothing automatically; user sees last read and age; COMM event if older than 3 days"],
      ["Timeout", "Order remains open 24 h; second request blocked by idempotency (same device, same reason, open order); then closed as failed with BPEM case"],
      ["Volume guard", "API Management quota 10 on-demand reads per user per hour; mass on-demand only through the batch job"]])

hdr(doc, "P4 Remote disconnect (non-payment)", 2)
flow(doc, "P4", "Remote disconnect for non-payment",
     "Dunning activity run reaches the disconnection level; for advanced meters the run creates the disconnection document, the disconnection order and, where the work item category requires it, the customer notification work item",
     [["SAP", "Dunning run creates document (reason DUNN), order per meter and notification work item; eligibility checks in the dunning activity and BAdI ISU_AMI_MANUAL_DISCONNECT: no medical/critical or protected flag, notice period, no open payment arrangement, valve-capable device (AMICAG WATER_RDM), no open tamper hold, moratorium calendar; dual approval where policy requires", "Dunning activity, disconnection document status 1 → 20, order created"],
      ["SAP (CRM IC / worklist)", "Notification specialist processes the work item: customer informed of date and time, agreement recorded; order released. Orders needing a date change go through EAMIDISCRESCH01", "Notification work item, worklist"],
      ["SAP", "Pre-read requested (P3) to record the disconnect read on the disconnection entry", "MR order on-demand"],
      ["SAP", "EAMIDISCSEND01 sends released orders for the day in packages sized to the Mueller command quota; order status → 26 Remote Disconnection Requested", "EAMIDISCSEND01, order status 26"],
      ["SAP → BTP → Sentryx", "Connection status change request DISCONNECT with correlation id = disconnection document and order; BTP stores it in the idempotency store, checks that the meter has a remote valve, and schedules one Disconnect Task", "SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out → Disconnect Task"],
      ["Sentryx", "Command queued, sent, acknowledged by the meter, valve closed; canonical states REQUESTED → QUEUED → SENT → DEVICE ACK → COMPLETED / FAILED / TIMEOUT. The adapter maps the Sentryx states to them when Mueller supplies its list", "Sentryx task"],
      ["Sentryx → BTP", "BTP queries the result every 60 s for up to 30 min. If it is not clear, BTP schedules one Get Disconnected Status Task and reads the valve position", "Get Meter Status, Get Disconnected Status Task"],
      ["BTP → SAP", "Confirmation with actual valve state; order status 26 → 27 Remote Disconnection Executed; disconnection entry created with confirmation timestamp and the pre-read; document status 21; device AMI status DISC; customer notification through SEW", "…CreateConfirmation_In (samples in Appendix A)"],
      ["SAP", "Collections process continues; document stays open for the reconnection order", "Contract account, disconnection document"]],
     [["Completed, valve closed", "Order 27, document 21; audit record with user, reason, command id, timestamps, valve state"],
      ["Failed (device rejected, valve blocked)", "Confirmation unsuccessful (Appendix A sample 'Disc UnSuc'); order stays 26 with error entry visible in EAMIDISCMON01; one automatic retry after 15 min through EAMIDISCSEND01 reselection; then service order to Clevest (P9) with reason 'remote disconnect failed'"],
      ["Timeout, state unknown", "Never assumed closed; order stays 26; BTP queries device status; if still unknown after 30 min → BPEM case, hourly reconciliation for 24 h before Clevest"],
      ["Valve state mismatch (Sentryx reports open after completed)", "Reconciliation (P10) flags it; document reopened; case to AMI operations"],
      ["Cancellation (payment received before execution)", "If BTP has not sent the task yet, it stops it. If the task was sent, BTP waits for the result, because no cancel function was found in Sentryx. If the valve closed, an immediate reconnect (P5) is issued under the same correlation id family"]])
note(doc, "Newport News performed about 58,000 truck-rolled cut-offs and reconnects in 2018. Every one of these that is now remote must leave the same audit trail a field visit would: who authorised, why, when, what the meter reported. The disconnection document plus the BTP audit log plus Sentryx command history is that trail.", "IMPORTANT")

hdr(doc, "P5 Remote reconnect (payment and clearance)", 2)
flow(doc, "P5", "Remote reconnect",
     "Payment or payment arrangement clears the disconnection, or move-in requires service",
     [["SAP", "Reconnection order created on the same disconnection document (document status 22); safety checks in the BAdI: premise flagged safe for unattended restoration (customer acknowledgement recorded), no open work order at the premise, business hours policy; payment clearance verified", "Disconnection document, reconnection order"],
      ["SAP", "Individual reconnect sent immediately ('Trigger Remote Reconnection'); batch reconnects (payment file runs) sent by EAMIDISCSEND01 with priority over disconnects", "Order status 26 (requested)"],
      ["SAP → BTP → Sentryx", "Connection status change request RECONNECT with correlation id", "…ChangeRequestERPCreateRequest_Out → Reconnect Task"],
      ["Sentryx → BTP → SAP", "Result, queried as in P4; order 27, reconnection entry with confirmation timestamp and reconnect read (P3), reconnection charge from the charge tab configuration, document status 99; customer notified", "…CreateConfirmation_In (sample 'Rec Succ')"],
      ["SAP", "Account status updated; device AMI status connected", "Contract account, device"]],
     [["Completed, valve open", "Service restored; document completed; median completion time tracked as KPI"],
      ["Failed / timeout", "Same handling as P4 but with priority 1 service order to Clevest, because a customer who has paid is without water"],
      ["Reconnect while premise unsafe flag set", "Blocked in SAP; service order for attended reconnect"]])

hdr(doc, "P6 Move-in and move-out", 2)
flow(doc, "P6", "Move-out and move-in orchestration (over 50 % of premises are rentals)",
     "Move-out or move-in processed in SAP (customer request via SEW portal, CSR or CRM)",
     [["SAP", "Move-out: final read requested (P3) on the move-out date; contract ended with the on-demand read as final read", "Move-out processing, MR order on-demand"],
      ["SAP", "If the premise will be vacant and policy allows, disconnect (P4) with reason MOVEOUT after a vacancy period; otherwise leave connected", "Disconnection document"],
      ["SAP", "Move-in: contract created; if the meter is disconnected, reconnect (P5) with reason MOVEIN on the move-in date; move-in read requested (P3)", "Move-in processing"],
      ["SAP → SEW", "Customer sees start and stop confirmations and first usage within a day", "Portal integration"]],
     [["Same-day move-out and move-in", "One read serves both contracts; no valve action"],
      ["Vacant premise shows consumption", "Register rule R11 (unauthorised usage) raises a revenue-protection case"],
      ["Portal request outside business hours", "Scheduled for next business window; customer informed"]])

hdr(doc, "P7 Leak detection and high-usage alerts", 2)
body(doc, "Sentryx runs the continuous-flow and high-usage analytics on the hourly data. SAP does not recompute them. The integration decides, per alert, "
     "whether it is a customer notification only, a customer-service case, or both.")
flow(doc, "P7", "Leak and high-usage alert handling",
     "Sentryx analytics raises a continuous-flow (leak) or high-usage alert for a meter",
     [["Sentryx → BTP", "Alert event (meter id, endpoint id, type LEAK_CONTINUOUS / HIGH_USAGE, start time, flow rate, duration, severity) by hourly query", "Get All Meter Device Alerts"],
      ["BTP", "Enrich with SAP contract account and customer contact preferences (OData lookup); classify: customer-notify, case, both, suppress (vacant premise, known irrigation account, storm)", "iFlow AMI_ALERT_IN, Event Mesh topic ami.alert.usage"],
      ["BTP → SEW", "Customer notification (opt-in) with usage chart link", "Portal notification API"],
      ["BTP → SAP", "Event created in AMI Event Management; for severity high or duration > 72 h a BPEM case LEAK_FOLLOWUP to customer service; interaction record for the CSR", "UtilitiesSmartMeterEventERPBulkCreateRequest_In; BPEM"],
      ["SAP", "CSR contacts customer; outcome recorded; case closed when Sentryx clears the alert (clear event) or after customer confirmation", "BPEM, CRM interaction"]],
     [["Customer fixes leak", "Clear event closes the case automatically"],
      ["Continuous flow > 7 days with no customer response", "Case escalates; optional field inspection order"],
      ["Utility-side leak (service line)", "Case category changes to SERVICE_LEAK and routes to distribution operations with Clevest order"],
      ["Bill dispute later", "Alert history and interval chart available to the CSR from the cockpit through Get Meter Consumption Data"]])

hdr(doc, "P8 Meter and network events", 2)
flow(doc, "P8", "Meter, endpoint and network events into SAP",
     "Sentryx raises device or network events; daily batch 06:00 with continuous option for tamper and valve events",
     [["Sentryx → BTP", "Events: no communication, communication restored, tamper / magnet / removal, reverse flow, battery low, valve state change unsolicited, clock, firmware, collector outage", "Alert functions, queried"],
      ["BTP", "Normalise to SAP event categories; suppress operational-only noise (collector telemetry stays in Sentryx / NOC); storm-mode suppression for mass communication loss", "iFlow AMI_EVENT_IN, ZEDM_VEE_EVTCFG mapping"],
      ["BTP → SAP", "Bulk event create; AMI Event Management rules decide action: BPEM case, on-demand read, hold on remote commands, service order", "UtilitiesSmartMeterEventERPBulkCreateRequest_In"],
      ["SAP", "Tamper: revenue protection case and command hold on the device; no-comm > 3 days: AMI operations case, Clevest after 7 days; valve state change without SAP command: reconciliation case", "BPEM categories per the Meter Events cookbook"]],
     [["Event cleared", "Clear event closes the SAP case where configured"],
      ["Mass communication loss (collector)", "Storm mode: one summary case per collector; individual cases suppressed; NOC notified"],
      ["Unmapped event code", "Case to integration team; mapping table updated"]])

hdr(doc, "P9 Field-work fallback to Clevest", 2)
flow(doc, "P9", "Remote action fails → field work",
     "P3, P4, P5 or P8 exhausts its remote options",
     [["SAP", "Service order created automatically with order type per cause (remote disconnect failed, reconnect failed, meter silent, tamper inspection, meter replacement) carrying the AMI context (command id, last state, last communication)", "Service order, BAdI in disconnection processing"],
      ["SAP → Clevest", "Existing real-time integration transmits the order; Clevest schedules, routes and dispatches", "Existing"],
      ["Clevest → SAP", "Completion with action taken, valve state set manually, reading, replacement details; SAP updates the disconnection document or device", "Existing"],
      ["SAP → BTP → Sentryx", "If the technician changed the valve manually, SAP notifies Sentryx of the new state so its record matches (status change notification)", "Connection status notification"]],
     [["Completed in field", "Business process closed; KPI 'AMI exceptions converted to field work' incremented"],
      ["Cancelled in SAP", "Order removed from Clevest automatically (existing behaviour)"]])

hdr(doc, "P10 Master data reconciliation", 2)
flow(doc, "P10", "Daily reconciliation SAP ↔ Sentryx",
     "Job 04:00 daily",
     [["BTP", "Pull Sentryx inventory (Meter and status functions): meter, endpoint, service location, status, valve state, last communication", "Sentryx APIs"],
      ["BTP", "Pull SAP inventory: devices with AMI attributes, installations, POD external ids, disconnection status (OData ZAMI_RECON_SRV)", "SAP OData"],
      ["BTP", "Compare: unmatched endpoints, devices without endpoint, status disagreement (SAP disconnected / Sentryx valve open and vice versa), location mismatch, retired-but-active", "iFlow AMI_RECON"],
      ["BTP → SAP", "Discrepancy list posted as events → BPEM cases by category; summary report to AMI operations", "Event create, BPEM"]],
     [["Zero discrepancies", "Report only"],
      ["Valve state disagreement", "Priority 1 case; command hold on device until resolved"],
      ["Endpoint in Sentryx without SAP device", "Master data case; usually an installation completion not yet posted from Clevest"]])

hdr(doc, "P11 Analytics and customer usage", 2)
table(doc, ["Consumer", "Data", "Source and path", "Notes"], [
    ["SEW MyServices portal", "Hourly, daily, monthly usage; leak and high-usage alerts; account link", "Sentryx consumption functions → portal (existing pattern) with account crosswalk from SAP", "SAP is not in the hourly path"],
    ["SAP Datasphere / Business Data Cloud", "Daily reads with VEE status, events, alerts, command results, service orders (from SAP CDS extraction); hourly interval history and DMA/pressure data (from Sentryx export)", "CDS delta extraction; Sentryx scheduled export to object store", "One analytics model for water balance, non-revenue water, service KPIs"],
    ["Non-revenue water / DMA", "DMA aggregated consumption versus district meters", "Get DMA Consumption → Datasphere", "Operations analytics, not SAP"],
    ["Pressure and water quality", "Sensor time series", "Sentryx pressure function → Datasphere / SCADA", "Not SAP"],
    ["SAP embedded analytics", "Read success, command success, exceptions, field work generated", "CDS views over MR documents, disconnection documents, AMI events, BPEM", "KPIs in section 13"],
], widths=[1.4, 1.9, 2.0, 1.2])

# ── 8 ──────────────────────────────────────────────────────────────────────
doc.add_page_break()
hdr(doc, "8. Interface Catalogue", 1)
table(doc, ["ID", "Interface", "Direction", "Pattern", "Frequency / volume", "Timeout · retry"], [
    ["AMI-01", "Device master data replication (SMDS): device + allocations + measurement tasks + installation points + POD external ids in ONE message", "SAP → Sentryx", "UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out (EAMISMDS delta / EAMISYNC initial load) → REST installation function; ReplicationBulkConfirmation_In", "delta job every 15 min; bulk on rollout", "Async; FEH UDEV002; EAMIMON01; BPEM on final failure"],
    ["AMI-02", "— folded into AMI-01 by SMDS (v1.2). Retire/cancellation stays separate: CancellationBulkRequest_Out (apply Note 2470694)", "SAP → Sentryx", "see AMI-01", "—", "—"],
    ["AMI-03", "Endpoint registered", "Sentryx → SAP", "Daily and after each installation: query of new meters → SOAP _In", "~150/day", "Idempotent on endpoint id"],
    ["AMI-04", "Daily midnight reads", "Sentryx → SAP", "Site reading query or SFTP file → result bulk create", "133,500/day at 06:00", "3 × 10 min; replay with duplicate check"],
    ["AMI-05", "Meter reading orders and cancellations", "SAP → Sentryx", "SOAP bulk _Out → Billing Request file or API", "~6,000/day (bill cycles)", "Retry 3 ×"],
    ["AMI-06", "Bill-cycle / order results", "Sentryx → SAP", "Result bulk create _In", "~6,000/day", "As AMI-04"],
    ["AMI-07", "On-demand read", "SAP ↔ Sentryx", "Sync request (60 s) + async result", "~500/day; peak 50/h", "Device timeout 15 min; idempotent per open order"],
    ["AMI-08", "Connection status change (disconnect / reconnect)", "SAP → Sentryx", "SOAP _Out → Disconnect / Reconnect Task", "~250/day; peak 1,000 on cycle days", "Acceptance 30 s; completion 30 min; one auto retry"],
    ["AMI-09", "Command result", "Sentryx → SAP", "Query → confirmation _In; Event Mesh ami.command.result", "= AMI-08", "Poll every 60 s for 30 min"],
    ["AMI-10", "Command cancellation", "SAP → Sentryx", "Stops the command in BTP if it was not sent. No cancel function found in Sentryx", "Rare", "Sync"],
    ["AMI-11", "Corrected reads to Sentryx", "SAP → Sentryx", "Result create/change (SAP → MDUS) → Sentryx; no function found, MUELLER to confirm", "~50/day", "Retry 3 ×"],
    ["AMI-12", "Leak / high-usage alerts", "Sentryx → BTP → SAP, SEW", "Hourly query → Event Mesh ami.alert.usage → event create _In; portal API", "~500/day", "At-least-once with dedupe"],
    ["AMI-13", "Meter and network events", "Sentryx → SAP", "Query → event bulk create _In", "~2,000/day; storm 100k", "Storm mode suppression"],
    ["AMI-14", "Status query / operational ping", "SAP → Sentryx", "Sync REST", "~200/day", "10 s"],
    ["AMI-15", "Reconciliation extract", "Sentryx → BTP; SAP → BTP", "REST pulls + OData", "Daily 04:00", "Report"],
    ["AMI-16", "Valve state manual update", "SAP → Sentryx", "Notification → no function found in Sentryx; MUELLER to confirm", "~20/day", "Retry 3 ×"],
    ["AMI-17", "Analytics extraction", "SAP → Datasphere; Sentryx → Datasphere", "CDS delta; scheduled export", "Hourly / nightly", "Standard"],
    ["AMI-18", "Service order / completion", "SAP ↔ Clevest", "Existing real-time", "~150/day", "Existing"],
], widths=[0.55, 1.6, 0.95, 1.6, 0.95, 0.85], size=7.5)

# ── 9 ──────────────────────────────────────────────────────────────────────
hdr(doc, "9. Canonical AMI Model and Event Topics", 1)
body(doc, "Five canonical message types insulate SAP from the AMI platform and its changes. Each message also carries the field amsId (SENTRYX today), which selects the adapter. Mappings on both sides are maintained in Integration Advisor.")
table(doc, ["Message type", "Key fields", "Maps from / to"], [
    ["MeterMasterData", "meterSerial, sapDeviceNo, endpointId, podExternalId, servicePointRef, meterModel, size, unit, dials, capabilities[], status, effectiveFrom, valveCapable", "SAP device services ↔ meter functions"],
    ["MeterReadResult", "meterSerial, endpointId, channel, readTs, readingValue, unit, readType (MIDNIGHT/BILLING/ONDEMAND/FINAL/INSTALL), quality (VALID/ESTIMATED/BACKFILLED/STALE/CORRUPT), sourceFlags[], lastCommTs, correlationId", "Site reading query, billing files → MR result services"],
    ["ServiceCommand", "correlationId (SAP document), commandType (DISCONNECT/RECONNECT/READ/PING), meterSerial, endpointId, reasonCode, requestedBy, requestedAt, expiresAt, priority", "Connection status change / MR order → task functions"],
    ["ServiceCommandResult", "correlationId, platformCommandId, state (QUEUED/SENT/ACK/COMPLETED/FAILED/TIMEOUT/UNKNOWN), actualValveState, reading, deviceTs, failureCode, failureText", "Task result and meter status → confirmation _In"],
    ["MeterEvent", "eventId, meterSerial, endpointId, category (LEAK/HIGHUSE/COMM/TAMPER/HEALTH/VALVE/NETWORK/DATAQ), vendorCode, severity, eventTs, clearedTs, attributes{}", "Sentryx events → event bulk create _In"],
], widths=[1.3, 3.6, 1.6])
table(doc, ["Event Mesh topic", "Producer", "Consumers"], [
    ["nnww/ami/command/result/v1", "BTP (from Sentryx status)", "SAP confirmation iFlow, audit store, monitoring"],
    ["nnww/ami/read/available/v1", "BTP", "SAP result iFlow (on-demand), portal"],
    ["nnww/ami/alert/usage/v1", "BTP", "SAP event iFlow, SEW notifier, analytics"],
    ["nnww/ami/event/device/v1", "BTP", "SAP event iFlow, NOC dashboard"],
    ["nnww/ami/masterdata/changed/v1", "SAP (BAdI after save)", "Sentryx sync iFlow, reconciliation"],
    ["nnww/ami/recon/discrepancy/v1", "BTP reconciliation", "SAP BPEM publisher, operations report"],
], widths=[2.2, 1.6, 2.7])

# ── 10 ─────────────────────────────────────────────────────────────────────
hdr(doc, "10. Error Handling, Retry and Idempotency", 1)
table(doc, ["Control", "Design"], [
    ["Correlation id", "SAP document number (disconnection document, MR order, device change) is the enterprise correlation id; BTP stores id ↔ Sentryx command id in the Data Store for 90 days; every log line and event carries it"],
    ["Idempotency", "Commands: Data Store key = correlation id; a second request with the same key returns the stored result and does not call Sentryx. Reads: duplicate detection on meter, register, timestamp in the SAP upload (standard) and on file hash in BTP. Events: Sentryx event id deduplicated in BTP for 7 days"],
    ["Timeouts", "Three distinct timeouts: API acceptance (30 s), device completion (30 min for valves, 15 min for reads), business (24 h before field work). A timeout never maps to success or failure; it maps to UNKNOWN and triggers a status query"],
    ["Retry", "Technical errors (5xx, network): exponential backoff 3 × for reads and master data. Valve commands: no automatic technical retry of the command itself; status query instead, one business retry after 15 min if Sentryx reports FAILED with a retryable code"],
    ["Dead-letter", "JMS dead-letter queue per iFlow; Alert Notification when depth > 0 for 15 min; replay tool with correlation id"],
    ["Business rejection queue", "Unmapped meter, invalid state (reconnect on connected meter), duplicate order, master data mismatch → quarantine table in BTP + BPEM case in SAP; never silently dropped"],
    ["Reconciliation", "Daily P10 plus hourly command reconciliation for documents in 'pending confirmation'"],
    ["Command hold", "Device-level hold (tamper, mismatch, open field order) blocks new commands at the BTP policy layer and in the SAP disconnection BAdI"],
], widths=[1.4, 5.1])

# ── 11 ─────────────────────────────────────────────────────────────────────
hdr(doc, "11. Security and Audit", 1)
table(doc, ["Area", "Design"], [
    ["Identity", "SAP users: roles separating read (CSR), on-demand read (CSR, billing), remote disconnect (collections, within workflow), remote reconnect (collections, customer service on payment), emergency (supervisor), AMI operations. Technical users: BTP ↔ SAP per iFlow, least privilege"],
    ["Segregation of duties", "Collections eligibility (dunning) is separate from command release; dual approval configurable per reason code through SAP workflow on the disconnection document"],
    ["Sentryx credentials", "Two technical Sentryx users with their own API key: one for reading, one for valve commands, each with the smallest role. Keys in the BTP Credential Store. Quarterly key change in a planned window, because the old key stops at once"],
    ["Transport", "TLS 1.2+ everywhere; mutual TLS to Sentryx if offered; Cloud Connector to SAP; no PII on the AMI path (identifiers only), consistent with Newport News' public statement that meters carry no names or addresses"],
    ["Audit", "Disconnection document history + BTP audit store (correlation id, command id, requester, reason, timestamps, states, valve state, failures) + Sentryx command history; retained 7 years; exported to SIEM for command events"],
    ["Monitoring for abuse", "Alerts on unusual command volume per user or per hour, commands outside business windows, repeated failures on one device"],
    ["Emergency stop", "BTP policy flag halts all valve commands (returns 503 to SAP with a clear message) for incident response"],
], widths=[1.4, 5.1])

# ── 12 ─────────────────────────────────────────────────────────────────────
hdr(doc, "12. Volumes, Performance and Retention", 1)
table(doc, ["Item", "Value", "Design response"], [
    ["Hourly readings", "3.2 M/day, 1.17 B/year", "Stay in the AMI platform; analytics export; never SAP. Export the history before the platform change (section 14.1)"],
    ["Daily midnight reads into SAP", "133,500/day", "Bulk upload in 500-item batches, 8 parallel iFlow instances; SAP upload in parallel jobs; target complete by 06:30"],
    ["Commands", "~250/day average; up to 1,000 on collection cycle days", "Rate-limited to Mueller quota; queued by priority (reconnect > move-in > disconnect)"],
    ["Events", "~2,000/day; storm up to 100,000", "Storm mode in BTP and SAP; NOC keeps network telemetry"],
    ["SAP retention", "MR documents standard; disconnection documents standard; AMI events 25 months; audit 7 years", "Standard archiving objects; custom archiving for AMI event and audit tables"],
    ["BTP retention", "Message processing log 30 days; Data Store 90 days; audit store 7 years (HANA Cloud)", "–"],
], widths=[1.6, 1.8, 3.1])

# ── 13 ─────────────────────────────────────────────────────────────────────
hdr(doc, "13. Monitoring and KPIs", 1)
table(doc, ["KPI", "Source", "Target"], [
    ["Daily read completeness by 06:30", "AMI-04 confirmations", "≥ 98.5 %"],
    ["Endpoints communicating in last 24 h", "Sentryx meter status / P10", "≥ 99 %"],
    ["Billing-read first-pass success", "MR validation", "≥ 97 %"],
    ["Remote disconnect / reconnect success", "Command results", "≥ 95 % within 30 min"],
    ["Median / P95 command completion", "Command results", "< 5 min / < 20 min"],
    ["On-demand read success within 60 s", "AMI-07", "≥ 90 %"],
    ["Truck rolls avoided", "Commands completed vs service orders", "Trend"],
    ["Master data mismatches", "P10", "< 0.1 %"],
    ["Leak alerts acknowledged within 48 h", "BPEM", "≥ 90 %"],
    ["Integration backlog / dead-letter", "BTP", "0 at 07:00 daily"],
], widths=[2.4, 2.3, 1.8])

# ── 14 ─────────────────────────────────────────────────────────────────────
hdr(doc, "14. ECC IS-U Today and S/4HANA Transition", 1)
for t_ in ["Inventory the current interfaces: which are Mueller built-in, which are SAP custom programs, files or RFCs, with schedules and owners. Map each to the AMI-nn interface above.",
           "Build the BTP layer against ECC first where the AMI enterprise services are already active; the iFlows then point at S/4HANA at cutover with no change to Sentryx.",
           "Freeze and reconcile the identifier crosswalk before migration; migrate device AMI attributes with the device master.",
           "Single command authority: during parallel runs only one SAP system may send valve commands; enforce with the BTP emergency-stop flag per source system.",
           "Parallel validation: compare daily reads and command results between ECC and S/4HANA for two bill cycles before switching billing.",
           "Clevest: confirm which S/4HANA service order APIs replace the ECC integration; keep cancellation propagation.",
           "Historical data: billing history migrates with SAP; interval and command history stays in Sentryx; analytics platform receives both."]:
    numbered(doc, t_, restart=(t_.startswith("Inventory")))

hdr(doc, "14.1 Change of the AMI platform", 2)
body(doc, "This plan applies when the meters move from Sentryx to the ZENNER platform. It can be used for all meters at once or group by group.")
for t_ in ["Agree the date, the meter groups and the period without platform change around SAP go-live with Mueller and ZENNER. Include SEW, because the portal reads usage directly from Sentryx.",
           "Build and test the ZENNER adapter against the canonical model. SAP and its interfaces do not change.",
           "Export the hourly, alert and command history from Sentryx. Check the number of meters and the totals. Keep the files under the City's control.",
           "Load the meters into the new platform through AMI-01 and compare all meters, node ids and valve positions (P10).",
           "Compare the daily reads of both platforms for two bill cycles. Billing uses Sentryx during this time.",
           "Before a group moves, finish its open commands. Set a command hold for the group.",
           "Change the AMS id of the group in SAP. From then on, only the new platform may send valve commands to these meters. Release the hold after one successful status check.",
           "After the last group, switch off the Sentryx API keys and remove the Sentryx adapter."]:
    numbered(doc, t_, restart=t_.startswith("Agree the date"))
note(doc, "Way back: until step 7 the group stays on Sentryx and nothing is lost. After step 7, set the hold again and change the AMS id back. This works only while Sentryx can still reach the meters. "
     "Ask Mueller and ZENNER if one meter can be reached by both platforms at the same time. If not, step 5 needs another method.", "IMPORTANT")
note(doc, "A mass change of the AMS id for installed devices must be tested in the project system. It is not confirmed from SAP documentation.", "VERIFY")

# ── 15 ─────────────────────────────────────────────────────────────────────
hdr(doc, "15. Testing", 1)
table(doc, ["Level", "Scope", "Method"], [
    ["Interface unit", "Each iFlow mapping against canonical model", "Integration Advisor test cases; Sentryx sandbox"],
    ["Process", "P1–P11 end to end on test meters", "Mueller test bench meters in the QA tenant (MUELLER: confirm); SAP QA; Clevest QA"],
    ["Command safety", "Duplicate command, timeout, cancellation race, valve mismatch, emergency stop", "Fault injection in BTP; simulated Sentryx responses"],
    ["Volume", "133,500 reads in the 06:00 window; 1,000 commands in an hour; 100,000 events storm", "Generated data in QA"],
    ["Security", "Role matrix, API policies, credential rotation, PII scan of payloads", "Penetration test of API Management proxies"],
    ["Platform change", "The same test cases through a second, simulated platform adapter. No change in SAP allowed", "Simulated adapter now; ZENNER test system later"],
    ["Cutover rehearsal", "ECC → S/4HANA endpoint switch with command authority hand-over", "Two rehearsals"],
], widths=[1.2, 2.7, 2.6])

# ── 16 ─────────────────────────────────────────────────────────────────────
hdr(doc, "16. Object Inventory", 1)
table(doc, ["ID", "Type", "Object", "Effort"], [
    ["C-AMI-01", "SAP config", "AMS SENTRYX, capability groups, device category attributes, SMDS (ISU_AMI_5 + IMG switch + E_AMI_SMDS + REAMI_SIMPLEMDSYNC schedule + Notes 2347977/2470694/2431672/2455319), MR and disconnection AMI settings, event types, logical ports", "M"],
    ["E-AMI-01", "SAP enhancement", "BAdI ISU_AMI_DM (defaults on create/replace), ISU_AMI_ATTR_MR (on-demand authorisation), ISU_AMI_MR / ISU_AMI_MR_2 (order and result hooks), ISU_AMI_DEVICE_MDE (registered notification, master data), ISU_AMI_MANUAL_DISCONNECT (eligibility and fallback), ISU_AMI_EM_CORE (events)", "L"],
    ["E-AMI-02", "SAP enhancement", "Disconnection document workflow for dual approval; service order auto-creation on remote failure; command hold check", "M"],
    ["D-AMI-01", "SAP development", "OData ZAMI_RECON_SRV; audit and command-status CDS views; Fiori AMI cockpit tile set (reads, commands, events per device)", "M"],
    ["I-AMI-01…18", "BTP", "Interface catalogue per section 8 — master-data mappings reduced from five to two by SMDS (v1.2); Event Mesh topics; Data Store; audit store", "XL"],
    ["I-AMI-ADP", "BTP", "Adapter for the AMI platform, separate from the process iFlows. The Sentryx adapter is part of I-AMI-01…18. The ZENNER adapter is additional work, not estimated and not in the current scope", "Open"],
    ["I-AMI-CAN", "BTP", "Canonical model and mappings in Integration Advisor", "M"],
    ["A-AMI-01", "Analytics", "Datasphere model for reads, events, commands, DMA and pressure", "M"],
    ["P-AMI-01", "Portal", "SEW notification and usage feed alignment with the account crosswalk", "S"],
    ["T-AMI-01", "Cutover", "Interface inventory, crosswalk freeze, parallel validation, command authority switch", "M"],
], widths=[0.9, 1.1, 4.1, 0.5])


# ── 16.1 Enhancement inventory, complete details ──────────────────────────
hdr(doc, "16.1 Enhancement Inventory - Complete Details", 2)
note(doc, "DECISION STATE (master data): Decision 1 - SMDS as the transport - is SETTLED and unconditional. "
           "Decision 2 - the activity stamp (EN-01) - is DESIGNED with final scope gated on one Mueller fact: "
           "if the Sentryx installation function is upsert-capable, activity details are not needed and EN-01 shrinks "
           "to plumbing or is dropped; if it is endpoint-per-activity, EN-01 stamps at source and BTP verifies and "
           "routes; while unknown, build the skeleton and hold final scope (SMDS Addendum section 4d). In every "
           "branch BTP independently verifies the activity from the state diff - the stamp is never the only "
           "safeguard, and Mueller stays off the critical path.")
body(doc, "Every S/4HANA-side enhancement in the solution, in one place. Headline: ZERO modifications to "
          "SAP standard code - each item below is a released BAdI (enhancement spot) implementation, a workflow, "
          "or a customer Z-object. No repairs, no implicit enhancements, no user exits, no access keys; all "
          "upgrade-safe under the released extension contract.")
ENH = [
    ("EN-01", "ISU_SE_DEVICESMREPLBLKRCO_ASYN", "ISU_SPOT_SE_DEVICE", "MANDATORY",
     "SMDS activity stamping (SMDS Addendum 4b). Called by REAMI_SIMPLEMDSYNC / EAMISYNC when the replication "
     "bulk message is assembled, before send.",
     "Read change documents (CDHDR/CDPOS on equipment and installation objects, install/removal date records) per "
     "device since the last successful send (watermark table ZAMI_SMDS_SENT); classify CREATION / INSTALL / MODIFY / "
     "REMOVE / REPLACE / RETIRE with the agreed precedence; write the result to MessageHeader/BusinessScope "
     "(TypeCode ZAMI_ACTIVITY). Unit-test matrix: every evidence type x every precedence combination.",
     "3-5 d incl. tests + ZAMI_SMDS_SENT table"),
    ("EN-02", "ISU_SE_FEH_EXCEPTION", "FEH framework BAdI", "Recommended",
     "Activates Forward Error Handling for the high-volume inbound operations: replication confirmation (PPO "
     "process UDEV002), registered notification (UDEV008), meter reading result bulk upload (MRDOC002).",
     "Set XY_IS_FEH_PROCESSING = X in CHECK_FEH_USAGE for the filter combinations (BO DEVICE / MRDOC with the "
     "respective operations). Failed items then land in PPO for guided reprocessing instead of dropping the bulk.",
     "0.5-1 d"),
    ("EN-03", "ISU_AMI_DEVICE_MDE", "AMI device management", "Optional",
     "Field-level control of the device master data exchange - called during EAMISYNC initial load and when the "
     "registered notification updates the device.",
     "Implement only if the initial load needs field filtering or defaulting beyond standard; otherwise rely on "
     "standard behaviour.",
     "0-1 d"),
    ("EN-04", "ISU_AMI_DM", "AMI device management", "Optional",
     "Defaults AMI attributes (AMS assignment, capability group) when a device is created or replaced, so the "
     "master data is SMDS-ready without manual entry per device.",
     "Default AMS = SENTRYX and the capability group from the device category / material mapping agreed in C-AMI-01.",
     "1-2 d"),
    ("EN-05", "ISU_AMI_ATTR_MR", "AMI meter reading", "Recommended",
     "Authorization/eligibility check when an on-demand meter reading is requested (P3): who may request, for "
     "which devices, at what frequency.",
     "Enforce the agreed on-demand policy (role check + per-device request throttling); reject with a clear message "
     "that surfaces in the CSR transaction.",
     "1 d"),
    ("EN-06", "ISU_AMI_MR / ISU_AMI_MR_2", "AMI meter reading", "Recommended",
     "Hooks on meter reading order creation and result processing - the P2/P3 read path.",
     "Order hook: tag on-demand orders with the requester context. Result hook: NNWW-specific plausibility "
     "annotations before standard validation; never override standard validation outcomes.",
     "2-3 d"),
    ("EN-07", "ISU_AMI_SEND_MR", "enhancement spot ISU_AMI_SEND_MR", "MANDATORY if corrected reads flow to Sentryx",
     "SAP does NOT send corrected meter readings outbound automatically - without this implementation the "
     "corrected-read service (flow AMI-11) never fires.",
     "Select which corrections qualify (billing-relevant corrections on AMI devices) and trigger "
     "SmartMeterMeterReadingDocumentERPResultCreateRequest_Out for them.",
     "1-2 d"),
    ("EN-08", "ISU_AMI_MANUAL_DISCONNECT", "AMI disconnection", "Recommended",
     "Eligibility and fallback decision for manual vs remote disconnection (P4/P9): which orders may go remote, "
     "when to fall back to a Clevest field order.",
     "Encode the valve-capability check (RDM present, commissioned) and the fallback routing; keeps the decision "
     "in S/4 where the order is created.",
     "1-2 d"),
    ("EN-09", "ISU_AMI_EM_CORE", "AMI event management", "Recommended",
     "Processing hook for inbound smart meter events (P7/P8): maps event categories to IS-U event types, BPEM "
     "case creation rules, customer-notification triggers for leak alerts.",
     "Implement the event-type mapping agreed with operations; storm-mode volumes are already filtered in BTP - "
     "this hook handles only business-relevant events.",
     "2-3 d"),
    ("EN-10", "Dual-approval workflow + command hold + auto service order", "Workflow / small enhancements", "Recommended",
     "The E-AMI-02 package: disconnection document dual-approval workflow above the volume threshold; command "
     "hold check before dispatch; automatic Clevest service order on final remote failure.",
     "Standard workflow template on the disconnection document + two small checks in the order release path; "
     "specified in the shutoff-governance workshop (deck decision 4).",
     "5-8 d"),
]
for eid, name, spot, mand, purpose, impl, eff in ENH:
    body(doc, f"{eid}  ·  {name}", bold=True)
    table(doc, ["Aspect", "Detail"], [
        ["Enhancement spot / kind", spot],
        ["Mandatory?", mand],
        ["Purpose / when called", purpose],
        ["Implementation", impl],
        ["Effort", eff],
    ], widths=[1.3, 5.3])
body(doc, "Totals: 2 mandatory (EN-01; EN-07 where corrected reads are in scope), 8 recommended/optional. "
          "S/4 enhancement effort 12-20 days across the full solution; the master-data share is EN-01 alone. "
          "If Mueller confirms an upsert-capable installation function, EN-01 shrinks to the watermark + stamp "
          "plumbing or is dropped (SMDS Addendum 4b.7).", italic=True)

# ── 17 ─────────────────────────────────────────────────────────────────────
hdr(doc, "17. Open Items for Mueller and Newport News", 1)
table(doc, ["#", "Item", "Owner"], [
    ["1", "Sentryx API guide, OpenAPI specs, base URLs, authentication, scopes, rate limits, webhook support and retry semantics for the functions in section 6.2. The public pages are offline", "Mueller"],
    ["2", "Exact command state model and failure codes for RDM valve operations; retry rules Mueller recommends; behaviour on cancellation after dispatch", "Mueller"],
    ["3", "Daily midnight read export: API capacity for 133,500 reads in 30 minutes, or file layout, schedule and acknowledgement", "Mueller"],
    ["4", "Event catalogue for Mueller water meters and nodes (codes, severities, clear pairing) to seed the mapping table", "Mueller"],
    ["5", "Sandbox tenant with test meters and safe command simulation", "Mueller"],
    ["6", "Current ECC interface inventory: built-in integrations, files, RFCs, custom objects, schedules, owners", "Newport News"],
    ["7", "Business policy: disconnection notice periods, protected customers, unattended reconnect conditions, business windows, dual approval", "Newport News"],
    ["8", "Which S/4HANA service order APIs Clevest will use after migration", "Newport News / Clevest"],
    ["9", "Analytics platform decision (Datasphere or Business Data Cloud) and retention of interval history", "Newport News"],
    ["10", "Portal (SEW) notification and usage APIs for the leak alert path", "Newport News / SEW"],
    ["11", "Move to ZENNER: date for Newport News, and end date of Sentryx for Newport News, in writing", "Mueller / ZENNER"],
    ["12", "Support of the Mueller 420 remote valve on the ZENNER platform: disconnect, reconnect, status, on-demand read", "ZENNER"],
    ["13", "ZENNER API guide, file formats and test system, with dates", "ZENNER"],
    ["14", "Decision on the case in section 3.1, and on budget for the ZENNER adapter", "Newport News"],
    ["15", "Export of the hourly, alert and command history before the move: format, effort, date", "Mueller"],
    ["16", "How the result of a task is returned, which end states exist, and if a task can be cancelled", "Mueller"],
    ["17", "Effect of the move on the current interface between SAP ECC and Sentryx, and on the portal, which reads usage from Sentryx", "Newport News / current integrator / SEW"],
], widths=[0.3, 5.2, 1.0])

# ── APPENDIX A ─────────────────────────────────────────────────────────────
doc.add_page_break()
hdr(doc, "Appendix A – Connection Status Message Samples", 1)
body(doc, "Samples of the SAP confirmation service from the reference set, showing the two outcomes the disconnect and reconnect iFlows must produce. "
     "The result code and log items are what SAP evaluates; BTP fills them from the Sentryx command result.")
hdr(doc, "A.1 Reconnect successful", 2)
code(doc,
"""<SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateConfirmation>
  <MessageHeader><ID>…</ID><ReferenceID>SAP-RECON-000471108</ReferenceID><CreationDateTime>2026-09-13T10:45:21Z</CreationDateTime></MessageHeader>
  <SmartMeterUtilitiesConnectionStatusChangeRequest>
    <ID>SAP-RECON-000471108</ID>                       <!-- SAP disconnection document = correlation id -->
    <UtilitiesDevice><ID>0001234567</ID></UtilitiesDevice>
    <UtilitiesAdvancedMeteringSystemID>SENTRYX</UtilitiesAdvancedMeteringSystemID>
    <UtilitiesConnectionStatusChangeRequestCategoryCode>2</UtilitiesConnectionStatusChangeRequestCategoryCode>  <!-- 2 = reconnection request (SAP code list) -->
    <ProcessingDateTime>2026-09-13T10:45:18Z</ProcessingDateTime>
    <UtilitiesConnectionStatusCode>1</UtilitiesConnectionStatusCode>                   <!-- actual valve state: connected -->
  </SmartMeterUtilitiesConnectionStatusChangeRequest>
  <Log><BusinessDocumentProcessingResultCode>3</BusinessDocumentProcessingResultCode>   <!-- 3 = successful -->
       <Item><SeverityCode>1</SeverityCode><Note>Command CMD987634 completed, valve OPEN</Note></Item></Log>
</SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateConfirmation>""")
hdr(doc, "A.2 Disconnect unsuccessful", 2)
code(doc,
"""  …
    <UtilitiesConnectionStatusChangeRequestCategoryCode>1</UtilitiesConnectionStatusChangeRequestCategoryCode>  <!-- 1 = disconnection request (SAP code list) -->
    <UtilitiesConnectionStatusCode>1</UtilitiesConnectionStatusCode>                   <!-- still connected -->
  </SmartMeterUtilitiesConnectionStatusChangeRequest>
  <Log><BusinessDocumentProcessingResultCode>5</BusinessDocumentProcessingResultCode>   <!-- 5 = failed -->
       <Item><SeverityCode>3</SeverityCode><Note>Command CMD987640 FAILED: valve obstructed (Sentryx code VLV-07)</Note></Item></Log>
  …""")
note(doc, "Category codes 1 (disconnection) and 2 (reconnection) and the mandatory fields UtilitiesConnectionStatusChangeRequestID, UtilitiesDeviceID and UtilitiesAdvancedMeteringSystemID are confirmed from the SAP AMI enterprise service documentation. The connection status code values and the processing result codes must still be confirmed against the WSDL of the installed release. The Sentryx failure code is carried in the note so that the disconnection document, BPEM case and Clevest order all show it.", "VERIFY")

# ── APPENDIX B ─────────────────────────────────────────────────────────────
hdr(doc, "Appendix B – BAdI Implementations", 1)
table(doc, ["BAdI", "Method", "Implementation"], [
    ["ISU_AMI_DM", "CHG_DEFAULT_AMICAG_CREATE_DEV, CHG_DEFAULT_AMICAG_INST_REPL, CHECK_METER_TYPE, DEVICE_AMS_AMCG_CHECK", "Derive AMS SENTRYX and capability group from Mueller device category; reject AMI attributes on non-AMI categories"],
    ["ISU_AMI_DEVICE_MDE", "DEVICE_SM_CRT_RQ_OUT, DEVICE_SM_CHG_RQ_OUT, DEVICE_SM_LOC_NO_OUT, MEASTASK_SM_POD_AS_NO_OUT, DEVICE_SM_REGED_NO_IN, *_CO_IN", "Populate canonical fields (serial, endpoint, POD external id); on registered notification set device AMI status and trigger opening read validation; on confirmations map errors to BPEM"],
    ["ISU_AMI_ATTR_MR", "MODIFY_MR_ON_DEMAND_BUTTON, SET_ATTR_MR_CHANGING", "On-demand button only for authorised roles and AMI-active devices; block if open on-demand order exists"],
    ["ISU_AMI_MR / ISU_AMI_MR_2", "MRD_CREATE_REQUEST_OUT, MRD_CREATE_CONFIRMATION_IN, MRDR_LOG_*", "Route AMI orders to Sentryx; log confirmations; set reason codes"],
    ["ISU_AMI_SEND_MR", "TRIGGER_SEND_MR", "Send corrected and manual reads to Sentryx; never rejected ones"],
    ["ISU_AMI_MANUAL_DISCONNECT / ISU_AMI_MANUAL_DISC_AMISTAT", "Disconnect/reconnect request out, notification in", "Eligibility checks, correlation id, command hold, dual approval trigger, automatic service order on final failure"],
    ["ISU_AMI_EM_CORE", "GET_CHUNK_SIZE, GET_EXTRA_SELECTION_CRITERIA", "Chunk size with storm mode; category filters for the monitor"],
    ["ISU_AMI_LOG_MONITORING", "Message monitor filters", "Add correlation id and Sentryx command id columns"],
], widths=[1.6, 2.2, 2.7], size=8)

hdr(doc, "Appendix C – Glossary", 1)
table(doc, ["Term", "Meaning"], [
    ["AMI / AMS", "Advanced Metering Infrastructure; Advanced Metering System (SAP's name for the head end)"],
    ["AMICAG", "AMI capability group in SAP device management"],
    ["BPEM", "Business Process Exception Management (SAP)"],
    ["MDUS", "Meter Data Unification and Synchronisation system – SAP's generic name for the AMI head end / MDMS; Sentryx plays this role"],
    ["MNRR", "Midnight register read – daily cumulative register value at 00:00"],
    ["POD", "Point of delivery"],
    ["RDM", "Mueller Remote Disconnect Meter"],
    ["SEW", "Smart Energy Water, provider of the MyServices customer portal"],
    ["ZENNER", "ZENNER USA, the company that takes over the metering business of Mueller Systems"],
], widths=[1.3, 5.2])

D = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design", "AMi Solution", "AMI Delivery")
out = os.path.join(sys.argv[1] if len(sys.argv) > 1 else D, "NNWW_Sentryx_SAP_E2E_Integration_Design_v1.5.docx")
doc.save(out); print("saved", out)
