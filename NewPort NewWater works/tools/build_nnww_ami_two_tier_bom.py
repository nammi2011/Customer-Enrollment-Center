# -*- coding: utf-8 -*-
"""NNWW – AMI Two-Tier Solution reworked on the existing and proposed SAP Bill of Materials.
Usage: python build_nnww_ami_two_tier_bom.py <figures_dir> [out_dir]
"""
import os, sys
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FIG = sys.argv[1] if len(sys.argv) > 1 else "."
OUTDIR = sys.argv[2] if len(sys.argv) > 2 else "1-solution-design"
os.makedirs(FIG, exist_ok=True); os.makedirs(OUTDIR, exist_ok=True)
OUT = os.path.join(OUTDIR, "NNWW_AMI_Two_Tier_Solution_BoM_Rework_v1.0.docx")

# ---------------------------------------------------------------- figure: two-tier architecture
C_TXT = "#1B2631"
FILL = {"t1": "#EAF6EE", "t2": "#EAF2FC", "btp": "#FEF5E7", "ext": "#F2F3F4", "no": "#FBECEA"}
EDGE = {"t1": "#2E8B57", "t2": "#1F6FD0", "btp": "#F39C12", "ext": "#7F8C8D", "no": "#B03A2E"}


def box(ax, x, y, w, h, title, body="", kind="t2", fs=8.2, tfs=9.5, dashed=False):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.12", fc=FILL[kind], ec=EDGE[kind], lw=1.6, ls="--" if dashed else "-"))
    ax.text(x + w / 2, y + h - 0.15, title, ha="center", va="top", fontsize=tfs, fontweight="bold", color=C_TXT)
    if body:
        ax.text(x + 0.12, y + h - 0.47, body, ha="left", va="top", fontsize=fs, color=C_TXT, linespacing=1.25)


def arrow(ax, x1, y1, x2, y2, color="#34495E", both=True, label=None, lx=None, ly=None):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="<->" if both else "->", mutation_scale=11, color=color, lw=1.3, shrinkA=2, shrinkB=2))
    if label:
        ax.text(lx if lx is not None else (x1 + x2) / 2, ly if ly is not None else (y1 + y2) / 2 + 0.07, label, ha="center", va="bottom", fontsize=7, color=color, bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.9))


fig, ax = plt.subplots(figsize=(13.2, 7.6), dpi=180)
ax.set_xlim(0, 13.2); ax.set_ylim(0, 7.6); ax.axis("off")
ax.text(0.15, 7.42, "Figure 1 – NNWW AMI two-tier solution mapped to the proposed SAP Bill of Materials (30 Dec 2025)", fontsize=11, fontweight="bold", color=C_TXT, va="top")
ax.text(0.15, 7.12, "Tier 1 = Mueller Sentryx (AMI operational tier, existing contract)   ·   Tier 2 = SAP S/4HANA Cloud Private Edition Utilities (commercial tier, BoM)   ·   SAP Integration Suite = connective layer, not a data tier",
        fontsize=8.2, color="#5D6D7E", va="top")

# Tier 2 (top)
box(ax, 0.2, 4.35, 8.6, 2.45, "TIER 2 – SAP S/4HANA Cloud Private Edition, utilities\n[BoM: 130 × 1,000 PoD · SAP Cloud ERP Private 136 FUE · memory ext. 3 × 256 GB]",
    "\nAMI framework: AMS SENTRYX · ISU_AMI_1 / _2 / _5 (SMDS) · AMI enterprise services\n   (replication, reads, connection status, events)\n"
    "Commercial data: devices / registers / PoD · daily register reads on EABL (+ VEE status\n   append) · billing & invoicing · FI-CA & dunning · disconnection documents\n"
    "Rules & exceptions: BRFplus ZEDM_VEE (R01–R16, E01–E14) · BPEM ZEDMR_* / ZEDME_* ·\n   ZEDM_VEE_EVENT · ZAMI_RECON · EAMIMON01 / EAMIDISCMON01\n"
    "Analytics (phase 1–2): CDS views + embedded analytics · optional cockpit as Fiori/RAP on S/4", "t2", fs=7.6, tfs=8.8)
box(ax, 9.0, 5.55, 4.0, 1.25, "SAP Service Cloud V2 + utilities add-on\n[BoM: 50 + 50 users]", "\nAMI actions: meter status (ami_ping), on-demand\nread, disconnect / reconnect via S/4 disconnection\ndocument; leak-event cases; Sentryx mashup", "t2", fs=7.2, tfs=8.3)
box(ax, 9.0, 4.35, 4.0, 1.1, "Work Zone (300) · Process Automation (10) ·\nWalkMe · AI Units (75)", "\nLaunchpad; approvals (valve-command second\napprover, leak adjustment); AI Units → Joule", "btp", fs=7.2, tfs=8)

# Integration layer (middle)
box(ax, 0.2, 2.55, 12.8, 1.5, "SAP INTEGRATION SUITE  [BoM: 3 tenants DEV / QA / PRD · 51 blocks × 10,000 messages / month = 510,000 messages]",
    "Cloud Integration: 11 AMI iFlows (F1 SMDS replication, F4 reads, F5 on-demand, F6 valve commands, F7 status, F8 events) + SCv2 prepackaged\n"
    "content + counterparties · JMS queues replace Event Mesh · API Management (included): Sentryx proxies, OAuth / certificate rotation alerts,\n"
    "throttling, emergency stop · Integration Advisor: canonical AMI types · Cloud Connector to S/4 · Data Store: identifier crosswalk (no business data of record)",
    "btp", fs=7.6, tfs=9)

# Tier 1 (bottom)
box(ax, 0.2, 0.3, 8.6, 1.95, "TIER 1 – Mueller Sentryx head-end + MDM (AWS), Mi.Net 900 MHz LoRaWAN\n[existing Mueller contract – not in the SAP BoM]",
    "\nInterval store: 133,500 meters × 24 hourly reads/day (≈1.17 billion rows/yr) · raw-interval\n   validation · midnight register read (MNRR) export\n"
    "Command execution: >120,000 remote valves (open / close / status) · alarms & events (leak,\n   reverse flow, no-flow, tamper, battery, comms) · NOC, network health\n"
    "Analytics: Sentryx reports for interval & network analytics (hourly-profile mashup into SCv2)", "t1", fs=7.6, tfs=8.8)
box(ax, 9.0, 0.3, 4.0, 1.95, "NOT IN THE PROPOSED BoM\n(deferred / optional)", "\n• Event Mesh → JMS queues + polling instead\n• Datasphere / BDC → analytics stay in Sentryx\n   + S/4 CDS (D17)\n• HANA Cloud, AI Core, CAP → BPEM AI agent\n   deferred; AI Units usable for Joule / SCv2 AI\n• Field Service Management → Clevest retained\n• Third-tier MDM product → not required:\n   Sentryx is the MDUS", "no", fs=7.0, tfs=8.3, dashed=True)

arrow(ax, 4.5, 4.35, 4.5, 4.05, EDGE["btp"], label="AMI enterprise services (SOAP / WS-RM) via Cloud Connector", lx=4.5, ly=4.1)
arrow(ax, 10.5, 4.35, 10.5, 4.05, EDGE["btp"], label="SCv2 packages", lx=10.5, ly=4.1)
arrow(ax, 4.5, 2.55, 4.5, 2.25, EDGE["btp"], label="Sentryx REST APIs · MNRR export (no SFTP after cutover)", lx=4.5, ly=2.3)
arrow(ax, 8.8, 6.15, 9.0, 6.15, EDGE["t2"])
ax.text(8.9, 5.5, "isu_c4c_v2_*", ha="center", fontsize=6.5, color=EDGE["t2"])
fig.savefig(os.path.join(FIG, "fig_two_tier.png"), bbox_inches="tight", facecolor="white"); plt.close(fig)

# ---------------------------------------------------------------- figure: message volume
fig, ax = plt.subplots(figsize=(9, 3.6), dpi=180)
cats = ["AMI reads\n(F4/F5)", "AMI master\ndata (F1)", "Valve cmds\n+ confirms (F6/F7)", "Events\n(F8)", "SCv2 ↔ S/4\nsync + repl.", "SEW / IVR /\npayments", "Other counter-\nparties", "Headroom"]
vals = [4, 3, 12, 6, 120, 45, 20, 300]
cols = ["#2E8B57"] * 4 + ["#1F6FD0", "#7F8C8D", "#7F8C8D", "#F39C12"]
ax.bar(cats, vals, color=cols)
for i, v in enumerate(vals):
    ax.text(i, v + 4, f"{v}k", ha="center", fontsize=8, color=C_TXT)
ax.axhline(510, color="#B03A2E", ls="--", lw=1.2); ax.text(7.4, 520, "licensed: 510k / month", ha="right", fontsize=8, color="#B03A2E")
ax.set_ylabel("messages / month (thousand)", fontsize=8); ax.tick_params(labelsize=7.5); ax.set_ylim(0, 580)
ax.set_title("Figure 2 – Planning estimate of Integration Suite message consumption vs the 51 licensed blocks", fontsize=9.5, fontweight="bold", color=C_TXT)
for s in ("top", "right"):
    ax.spines[s].set_visible(False)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig_msg_volume.png"), bbox_inches="tight", facecolor="white"); plt.close(fig)

# ---------------------------------------------------------------- document
NAVY = RGBColor(0x1B, 0x2A, 0x49); BLUE = RGBColor(0x1F, 0x6F, 0xD0); GREY = RGBColor(0x5D, 0x6D, 0x7E)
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
    if lead:
        r = p.add_run(lead); r.bold = True
    p.add_run(t); p.paragraph_format.space_after = Pt(2)


def note(t, label="Note"):
    tb = doc.add_table(rows=1, cols=1); tb.alignment = WD_TABLE_ALIGNMENT.CENTER; c = tb.rows[0].cells[0]; shade(c, "EAF2FC"); p = c.paragraphs[0]
    r = p.add_run(label + ": "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = BLUE; r2 = p.add_run(t); r2.font.size = Pt(9.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def table(headers, rows, widths=None, fs=8.5):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; shade(c, "1B2A49"); r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(fs); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            r = cells[i].paragraphs[0].add_run(str(v)); r.font.size = Pt(fs)
            if i == 0 and str(v).startswith("!"):
                cells[i].paragraphs[0].runs[0].text = str(v)[1:]; shade(cells[i], "FBECEA")
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2); return t


def figure(path, cap, w=16.5):
    doc.add_picture(path, width=Cm(w)); doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    body(cap, italic=True, size=9, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, sa=10)


def landscape(on=True):
    s = doc.add_section(WD_SECTION.NEW_PAGE)
    if on:
        s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Cm(29.7), Cm(21.0)
    else:
        s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(1.8); s.left_margin = s.right_margin = Cm(1.8)


# cover
for _ in range(5): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Newport News Waterworks"); r.font.size = Pt(15); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("AMI Two-Tier Solution"); r.bold = True; r.font.size = Pt(28); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Rework of the Sentryx–SAP AMI design on the existing and proposed SAP Bill of Materials"); r.font.size = Pt(15); r.font.color.rgb = BLUE
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Companion to the Solution Document v1.0 (SCv2 CRM replacement and SAP standard AMI) and the E2E Integration Design v1.4"); r.font.size = Pt(11); r.font.color.rgb = GREY
for _ in range(7): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Version 1.0  |  14 September 2026  |  Draft for client review"); r.font.size = Pt(10.5); r.font.color.rgb = GREY
doc.add_page_break()

# 1
hdr("1. Purpose and the Two-Tier Definition")
body("The AMI design produced so far (E2E Integration Design v1.4, Enablement Guide v1.2, Flows guide v1.0, reduced-scope delta v1.0) was written against a generic SAP BTP landscape. SAP has since issued the Bill of Materials for NNWW (30 December 2025), and the RFP’s Attachment A documents what NNWW licenses today. This document reworks the AMI solution so that every component, data store and runtime is one that NNWW either already owns (existing BoM) or will license (proposed BoM). The result is a deliberately two-tier solution:")
table(["Tier", "System", "Owns", "Funded by"], [
    ["Tier 1 – AMI operational tier", "Mueller Sentryx head-end and meter data management on AWS, Mi.Net LoRaWAN network, Mueller NOC", "Interval data (24 hourly reads/day), raw-interval validation, alarms and events, valve command execution and status, network health, interval analytics", "Existing Mueller contract (outside the SAP BoM)"],
    ["Tier 2 – commercial tier", "SAP S/4HANA Cloud Private Edition, utilities (RISE), with the standard AMI framework switched on; SAP Service Cloud Version 2 as the agent front end", "Devices, registers, PoDs, daily register reads and their VEE status, billing, FI-CA, dunning and disconnection documents, meter-event exceptions (BPEM), cases", "Proposed SAP BoM: 130 × 1,000 PoD utilities edition, 136 FUE, SCv2 50 + 50 users"],
    ["Connective layer (not a tier)", "SAP Integration Suite: Cloud Integration, API Management, Integration Advisor, Cloud Connector", "Message transport, canonical mappings, identifier crosswalk (Data Store), retries, audit of messages; holds no business data of record", "Proposed SAP BoM: 3 tenants, 51 message blocks"],
], widths=[3.2, 4.6, 5.3, 3.4], fs=8.5)
body("What the two-tier model rules out: a third tier in the form of a separate SAP meter-data platform (SAP MDUS-style product, SAP Datasphere or Business Data Cloud as an interval store, HANA Cloud as an event/AI store). None of these is in the proposed BoM, and none is needed for billing accuracy, remote disconnection or event handling: Sentryx already performs the MDUS role, and SAP’s AMI framework is built for exactly that division of labour.")
figure(os.path.join(FIG, "fig_two_tier.png"), "Figure 1 – Two-tier AMI solution mapped to the proposed SAP Bill of Materials.", 17.0)
doc.add_page_break()

# 2 BoM comparison
hdr("2. Existing versus Proposed Bill of Materials")
hdr("2.1 Existing SAP licenses and components (Attachment A §1.3 and §1.6)", 2)
table(["Existing component", "Used for AMI / customer service today", "Position in the two-tier solution"], [
    ["SAP ERP 6.0 EHP7 SP10 – IS-U/CCS (contract billing, AR, credit & collections, non-energy billing, customer interaction, service order initiation)", "Billing on Sentryx register reads received by file; custom AMI-BR3 layer for disconnections, move-in/out, CIS sync", "Converted to S/4HANA Cloud Private Edition utilities (Tier 2); custom AMI layer replaced by the standard AMI framework"],
    ["IS-U Energy Data Management (device management, meter reading management, energy data repository, RTP, settlement)", "Device and meter reading management only; no EDM profiles used for AMI intervals", "Retained for devices, registers and register reads; EDM profile storage stays unused (intervals remain in Tier 1)"],
    ["mySAP CRM 7.0 EHP7 (Marketing, Sales, Service – Interaction Center)", "CSR desktop; AMI status visible through custom launch points", "Retired; replaced by Service Cloud Version 2 + utilities add-on (proposed BoM)"],
    ["SAP PI 7.5", "All Sentryx API calls and SFTP file flows, Clevest RFC bridging, SEW and counterparties", "Retired; replaced by SAP Integration Suite (proposed BoM)"],
    ["SAP BW 7.4 (Business Intelligence for Utilities)", "Reporting; customer metrics extract to Confluence", "Not in the proposed BoM – phase 1–2 analytics on S/4 embedded analytics/CDS and Sentryx; BW decommission or carry-over to be decided (O-3)"],
    ["Solution Manager 7.2 (ChaRM, ITSM, monitoring)", "Change and incident management", "Replaced by SAP Cloud ALM (included with RISE) – not an AMI component"],
    ["Enterprise Portal / HSS services for utilities", "Legacy self-service (superseded by SEW)", "Retired; SEW remains the customer portal"],
    ["Named users: 181 limited professional, 23 professional, 13 developer (217)", "—", "Proposed BoM: 136 Full Use Equivalents – SAP’s FUE conversion covers the same population at the usage tiers; 300 Work Zone and 100 + 100 WalkMe active users cover launchpad and guidance"],
], widths=[5.3, 5.0, 6.2], fs=8)
hdr("2.2 Proposed SAP Bill of Materials (30 Dec 2025) and its relevance to AMI", 2)
table(["BoM line", "Quantity", "AMI relevance (two-tier solution)"], [
    ["SAP Cloud ERP Private", "136 FUE", "User licensing for S/4HANA (billing, metering, dunning, BPEM users); no AMI-specific sizing"],
    ["SAP S/4HANA Cloud Private Edition, utilities", "130 × 1,000 PoD", "Tier 2 core including the AMI framework (ISU_AMI_*), disconnection processing, EDM register reads, BRFplus, BPEM – all part of the utilities edition, no separate AMI license"],
    ["!SAP AI Unit", "75 × 100 capacity units", "Funds SAP-delivered AI (Joule in S/4 and Service Cloud, generative AI hub consumption). Can later fund the BPEM AI-resolution agent’s model calls, but the agent’s runtime (CAP, HANA Cloud vector store, AI Core deployment) is not in the BoM – agent deferred"],
    ["SAP Service Cloud Version 2 + utilities add-on", "50 + 50 users", "Agent AMI actions (ami_ping, device, disconn_doc, alerts, bpem); leak-event cases"],
    ["WalkMe Premium (S/4HANA, CX)", "100 + 100 active users", "In-app guidance for new AMI transactions (EC85/86 AMI path, EAMIDISCMON01, BPEM) and Service Cloud"],
    ["!Integration Suite tenants / messages", "3 tenants; 51 blocks × 10,000 messages per month", "Connective layer for all AMI flows plus Service Cloud content and counterparties; 510,000 messages per month is the capacity envelope (§4.2). API Management, Integration Advisor and Cloud Connector are included in the tenant"],
    ["SAP Build Work Zone, advanced edition", "300 active users; 1 block of 100 connections", "Launchpad for S/4 Fiori AMI apps, Service Cloud, cockpit tiles"],
    ["SAP Build Process Automation", "10 active users", "Approval flows: valve-command second approver above threshold, leak-adjustment approval, mass-disconnection release"],
    ["Additional non-production tier (M); memory extension 3 × 256 GB production and non-production; additional file storage 12 × 128 GB; disaster recovery", "as listed", "Sizing of the private edition; register reads and events add modest volume (§4.1); DR covers the commercial tier only – Sentryx has its own AWS resilience"],
    ["Preferred Success for Sales/Service", "1 % of fee", "Service Cloud adoption support"],
], widths=[4.6, 3.0, 8.9], fs=8)
note("Highlighted rows are the two BoM lines that the AMI design consumes in a measurable way and therefore need the sizing checks in §4.")
doc.add_page_break()

# 3 capability mapping
hdr("3. AMI Capability to BoM Mapping (the reworked design)")
body("Every AMI capability from the E2E Design is assigned to a tier and to the BoM line that funds it. Where the earlier design assumed a component that is not in the BoM, the replacement is stated.")
landscape(True)
table(["Capability / flow", "Tier 1 – Sentryx", "Tier 2 – S/4HANA utilities (BoM)", "Integration Suite (BoM)", "Earlier design assumption → rework"], [
    ["F1 Master data (device, registers, PoD, installation)", "Installation API upsert; endpoint registration", "ISU_AMI_5 SMDS: EAMISMDS delta job, EAMISYNC initial load, replication bulk service + confirmation; EN-01 BAdI only if Mueller API is not upsert-capable", "1 iFlow pair (replication out, confirmation/registered in); crosswalk in Data Store", "Unchanged (SMDS addendum v1.5)"],
    ["F4 Daily reads 06:00 and bill-cycle", "MNRR export/API; raw-interval VEE stays here", "MeterReadingDocumentERPResultBulkCreateRequest_In → EABL; BRFplus ZEDM_VEE register rules; status on ZAEABL_VEE append; BPEM ZEDMR_*", "Reads iFlow with split (5–10k per message), FEH", "Unchanged; no Z read table, no EDM profiles (D15)"],
    ["F5 On-demand read", "Read command", "Single AMI meter reading order; result via F4 service; triggered from Service Cloud or move document", "On-demand iFlow with correlation and timeout", "Unchanged"],
    ["F6 Remote disconnect / reconnect", "Valve command execution and result", "Disconnection document + AMI order (status 26/27); EAMIDISCSEND01/MON01/RESCH01; guards in BAdI ISU_AMI_MANUAL_DISCONNECT; audit in standard document history + ZAMI_CMD_LOG", "Valve iFlow with JMS queue, status query, emergency stop policy in API Management", "Event Mesh command-result topics → JMS queues in Cloud Integration; command audit table in S/4 instead of HANA Cloud (D17)"],
    ["F7 Device status query", "Status API", "Standard request/confirmation; used before any retry after UNKNOWN", "Status iFlow", "Unchanged"],
    ["F8 Meter events and alerts", "Alarm generation and history", "UtilitiesSmartMeterEventERPBulkCreateRequest_In → ZEDM_VEE_EVENT; BRFplus ZEDM_VEE_EVENT (E01–E14); BPEM ZEDME_*; Service Cloud case; Clevest order", "Events iFlow (06:00 batch, storm filter)", "Event history for analytics stays in Sentryx and ZEDM_VEE_EVENT CDS; Datasphere feed deferred"],
    ["Reconciliation (AMI-15)", "Meter/endpoint export", "ABAP report ZAMI_RECON (nightly) with BPEM on mismatch", "Optional extract iFlow", "Moved from BTP Data Store job to S/4 report (D17)"],
    ["AMI message cockpit / command monitor", "Sentryx command log", "Option A: EAMIDISCMON01 + EAMIMON01 + CDS analytics tiles in Work Zone; Option B: cockpit as Fiori/RAP app on S/4 (Cockpit Adoption Guide) – no CAP runtime required", "Integration Suite monitoring dashboards", "Cockpit re-platformed from CAP/HANA Cloud to S/4 RAP (no BTP runtime in BoM)"],
    ["Approvals and governance", "—", "Workflow in S/4 or Build Process Automation (10 users): second approver for valve commands above daily cap, mass release, leak adjustments", "—", "New: uses Build Process Automation from the BoM"],
    ["Agent view of AMI", "Hourly profile mashup", "S/4 services ami_ping, device, disconn_doc, alerts, bpem exposed to Service Cloud", "SCv2 prepackaged content", "New: Service Cloud instead of CRM IC launch points"],
    ["Analytics", "Interval, DMA, network analytics in Sentryx reports", "CDS views and embedded analytics for reads, events, commands, BPEM; KPI extract to Confluence", "Extract iFlows if needed", "Datasphere / BDC deferred (D17); BW 7.4 not carried forward for AMI"],
    ["AI-assisted BPEM resolution", "—", "Joule in S/4 (AI Units) for guided navigation; agent deferred", "—", "CAP/HANA Cloud/AI Core agent deferred until a BTP runtime entitlement is added"],
], widths=[3.6, 3.6, 7.4, 4.6, 6.0], fs=7.5)
landscape(False)

# 4 sizing
hdr("4. Sizing Checks Against the Proposed BoM")
hdr("4.1 Points of delivery and data volume (Tier 2)", 2)
table(["Check", "Value", "Assessment"], [
    ["!Licensed PoDs vs metered services", "130 × 1,000 = 130,000 PoD licensed; 130,330 metered water services (FY2025) and ≈133,500 AMI meters; plus ≈100,000 solid-waste/sewer accounts billed for Newport News and Hampton", "The utilities-edition metric counts points of delivery; with hydrant/temporary meters, wholesale points and unmetered solid-waste installations modelled as PoDs the count may exceed 130,000. Confirm with SAP how NNWW’s metric was derived (metered water only vs all installations) before contract signature – a shortfall is a true-up, not a design change"],
    ["Register reads on EABL", "133,500 reads/day ≈ 48.7 M rows/year (+ VEE status append)", "Small for S/4HANA on HANA (≈10–15 GB/yr uncompressed incl. indexes); archiving of EABL after 5 years keeps growth flat; inside the 3 × 256 GB memory extension"],
    ["Meter events in ZEDM_VEE_EVENT", "Planning value 20–40 k events/day incl. informational; 7–15 M rows/year", "Keep 24 months online then archive; the raw history stays in Sentryx"],
    ["Disconnection documents / AMI orders", "≈90,000 service orders/year today (2018 figure) of which a large share becomes remote commands", "Standard tables; no sizing concern"],
    ["Interval data", "1.17 billion rows/year", "Not loaded into Tier 2 by design; would need Datasphere or a HANA extension – neither in the BoM"],
], widths=[3.6, 5.5, 7.4], fs=8)
hdr("4.2 Integration Suite message consumption (connective layer)", 2)
figure(os.path.join(FIG, "fig_msg_volume.png"), "Figure 2 – Planning estimate of monthly Integration Suite messages against the 510,000 licensed.", 15.0)
table(["Flow group", "Basis of estimate", "Messages / month"], [
    ["AMI reads (F4/F5)", "MNRR batched 5,000 reads per message: 27 messages/day + bill-cycle orders + ≈100 on-demand reads/day", "≈4,000"],
    ["AMI master data (F1)", "SMDS delta every 15 min (summarised) + confirmations", "≈3,000"],
    ["Valve commands and status (F6/F7)", "≈5,000 commands/month × (request + confirmation) + status queries", "≈12,000"],
    ["Events (F8)", "06:00 batch split 1,000 events per message + case/order triggers", "≈6,000"],
    ["Service Cloud ↔ S/4 (synchronous services and replication through Cloud Integration)", "≈9,600 calls/month (114,852/yr) × ≈10 backend calls per interaction + replication deltas; largest consumer", "≈120,000"],
    ["SEW portal, IVR, payments", "Payments, move requests, bill notifications, customer sync", "≈45,000"],
    ["HRSD, JCSA, Datamatx, PromisePay, BoA, MUNIS, Cityworks, GIS", "Daily/weekly batches, low volume", "≈20,000"],
    ["Total planning value", "", "≈210,000 of 510,000 (≈41 %)"],
], widths=[5.0, 8.0, 3.5], fs=8.5)
note("Messages are counted per Cloud Integration processed message; batching keeps the AMI share below 6 % of the licence. The Service Cloud share depends on whether NNWW routes the synchronous utilities services through Cloud Integration (as SAP’s guide describes) – confirm the metering treatment with SAP (open item O-10 in the Solution Document). No Event Mesh entitlement is needed: JMS queues are part of the Cloud Integration tenant.", "Reading the estimate")
hdr("4.3 Users, guidance and automation", 2)
for t in [
    "Service Cloud 50 + 50: covers the contact center, billing/collections CSRs and the metering desk that requests on-demand reads and remote commands; field and back-office users who only need S/4 Fiori are FUE users, not Service Cloud users.",
    "Build Work Zone 300 active users: all S/4 business users plus supervisors; the AMI tiles (EAMIDISCMON01 monitor, BPEM worklists, CDS KPI cards) are launched from here.",
    "Build Process Automation 10 users: approvers only (metering supervisor, collections manager, compliance, finance) – sufficient for the valve-command and adjustment approvals; requesters do not need a licence.",
    "AI Units 75 × 100: reserved for Joule and Service Cloud AI; the BPEM AI agent from the EDM VEE design would consume AI Units for model calls but needs a BTP runtime entitlement (CAP on Cloud Foundry, HANA Cloud, AI Core) that is not in the BoM – kept as a phase-3 option (§6).",
]:
    bullet(t)
doc.add_page_break()

# 5 reworked design deltas
hdr("5. Design Deltas Versus the E2E Integration Design v1.4")
table(["#", "E2E v1.4 / earlier assumption", "Two-tier BoM rework", "Effect"], [
    ["T-1", "SAP Event Mesh for command results, alerts and case events (topics nnww/ami/*)", "JMS queues inside Cloud Integration for asynchronous confirmations; Service Cloud notified through the standard synchronous services; polling of Sentryx where webhooks are unavailable", "No Event Mesh entitlement; iFlow patterns change, message semantics unchanged"],
    ["T-2", "AI agent for BPEM resolution on CAP + HANA Cloud + AI Core (Gen AI Hub)", "Deferred; Joule (AI Units) for guided resolution; BPEM auto-completion rules in BRFplus", "Interfaces I-VEE-01/04/05/08 not built in phase 1–2"],
    ["T-3", "SAP Datasphere / BDC for interval history, DMA and KPIs; hourly CDS delta extraction", "Analytics stay in Sentryx and S/4 embedded analytics; Confluence KPI extract rebuilt on CDS", "AMI-17 (analytics feed) not built; BW 7.4 disposition decided separately"],
    ["T-4", "AMI message cockpit as a CAP application on BTP", "Cockpit as Fiori/RAP application on S/4HANA (if adopted) using EAMIDISCMON01/EAMIMON01 CDS views and ZAMI_CMD_LOG", "No BTP runtime; adoption guide effort (+6–11 days) remains valid"],
    ["T-5", "Reconciliation job in BTP Data Store", "ZAMI_RECON ABAP report in S/4 with BPEM output; crosswalk still cached in Data Store for mappings", "Simpler operations, S/4 owns the truth"],
    ["T-6", "API Management as a separately licensed capability", "Included in the Integration Suite tenant (standard plan) – Sentryx proxies, certificate rotation alerts, throttling, emergency stop", "No BoM change"],
    ["T-7", "Command approvals as S/4 workflow only", "Build Process Automation (10 users) for approvals that involve non-SAP-GUI approvers; S/4 workflow for in-core steps", "Uses a BoM item that was previously unassigned"],
    ["T-8", "CRM IC launch points for AMI status", "Service Cloud utilities add-on services (ami_ping, device, disconn_doc, alerts, bpem)", "Agent-facing AMI functions delivered by BoM components"],
    ["T-9", "Enhancement inventory EN-01…EN-10 (2 mandatory, 8 optional)", "Unchanged; EN-07 (command guards) now also calls Build Process Automation where an approver is required", "Effort 12–20 days unchanged"],
], widths=[1.0, 5.0, 6.5, 4.0], fs=8)
hdr("5.1 Operating model per tier", 2)
table(["Concern", "Tier 1 – Sentryx (Mueller)", "Tier 2 – S/4HANA (NNWW / integrator)", "Connective layer"], [
    ["Availability", "Mueller AWS SLA and NOC", "RISE SLA with DR (BoM)", "Integration Suite SLA; queues buffer outages on either side"],
    ["Data retention", "Interval and event history per Mueller contract (confirm ≥ 5 years)", "Reads ≥ 5 years then archive; events 24 months; disconnection documents per records policy", "Message logs 90 days"],
    ["Monitoring", "Network health, read success rate", "EAMIMON01, EAMIDISCMON01, FEH, BPEM worklists, Cloud ALM", "Message monitoring, alerting on failed/expired certificates"],
    ["Change", "Mueller API versioning (notice period in contract)", "S/4 release cycle; BRFplus rule changes via transport", "iFlow versioning; canonical model isolates Mueller changes"],
    ["Support", "Mueller L2/L3", "Integrator L1–L3 per RFP §8 (24×7 for critical)", "Integrator; certificate rotation runbook"],
], widths=[2.8, 4.4, 5.2, 4.1], fs=8)

# 6 not funded
hdr("6. Options Not Funded by the Proposed BoM")
table(["Option", "What it would add", "Prerequisite BoM add-on", "Recommendation"], [
    ["SAP Event Mesh", "Publish/subscribe for command results and Service Cloud events", "Event Mesh (or Advanced Event Mesh) subscription", "Not needed; JMS queues suffice at NNWW volumes"],
    ["SAP Datasphere / Business Data Cloud", "Interval history, DMA/non-revenue-water analytics, cross-system KPIs", "Datasphere capacity units (or BDC package) plus Sentryx export", "Phase 3 candidate once billing on the standard reads is stable; until then Sentryx analytics"],
    ["BPEM AI-resolution agent", "Automated resolution of VEE/BPEM cases (EDM VEE AI cookbook)", "BTP runtime: Cloud Foundry/CAP, HANA Cloud, AI Core entitlement; model calls funded by existing AI Units", "Phase 3; start with Joule and BRFplus auto-completion"],
    ["SAP Field Service Management", "Scheduling and mobile execution replacing Clevest", "FSM licences", "Out of scope; Clevest retained and re-platformed on Integration Suite"],
    ["Third-tier SAP meter data platform", "Storing hourly intervals in SAP for billing on interval data", "Datasphere or HANA data-tiering and EDM profile design", "Not recommended – water bills on register reads; Sentryx is the MDUS"],
], widths=[3.4, 4.6, 4.5, 4.0], fs=8)

# 7 decisions & next steps
hdr("7. Decisions and Next Steps")
table(["#", "Decision", "Status"], [
    ["B-1", "Two-tier model: Sentryx as MDUS/operational tier, S/4HANA utilities as commercial tier, Integration Suite as connective layer; no third SAP data tier in phase 1–2", "Proposed – confirm in Phase 0"],
    ["B-2", "PoD licence metric (130,000) validated against the modelled installation count before contract signature", "Open – SAP account team"],
    ["B-3", "Integration Suite message metering of Service Cloud synchronous calls confirmed; planning value 210k of 510k per month", "Open – SAP account team"],
    ["B-4", "Event Mesh not licensed; JMS queue patterns in all asynchronous AMI iFlows", "Proposed"],
    ["B-5", "Cockpit (if adopted) built as S/4 Fiori/RAP, not CAP", "Proposed"],
    ["B-6", "Build Process Automation used for valve-command and adjustment approvals", "Proposed"],
    ["B-7", "BW 7.4 disposition (retire vs. carry over) decided with the analytics roadmap; AMI analytics do not depend on BW", "Open – NNWW IT"],
    ["B-8", "Sentryx data-retention and API-versioning terms confirmed in the Mueller contract for the two-tier model", "Open – Mueller"],
], widths=[1.2, 11.8, 3.5], fs=8.5)
body("Next steps: (1) send B-2 and B-3 to the SAP account team with the counts in §4; (2) update the E2E Design to v1.5 with deltas T-1…T-9; (3) re-issue the reduced-scope architecture slide with the two-tier labelling; (4) include the BoM mapping table (§3) in the RFP response as the ‘licensed component per capability’ evidence.")

hdr("Appendix – Sources")
table(["Source", "Used for"], [
    ["SAP Bill of Materials, Newport News Waterworks, 30 December 2025 (INTERNAL – SAP and partners)", "Proposed components and quantities"],
    ["RFP #26-2778-1108 Attachment A – Current System Landscape & Projected Future System Landscape", "Existing components, licence counts, interfaces, custom AMI tools"],
    ["SAP Readiness Check PU1 (25 July 2025)", "Data volumes and integration counts"],
    ["NNWW E2E Integration Design v1.4, Enablement Guide v1.2, SMDS Design v1.5, Flows guide v1.0, Cockpit Adoption Guide v1.0, Reduced-Scope Delta v1.0", "Baseline AMI design and decision D17"],
    ["EDM VEE Detailed Design v1.1 and cookbooks", "VEE rules, BPEM, AI agent scope"],
    ["SAP AMI Services; Business Functions for S/4HANA Utilities; AMI Use Cases S/4HANA", "Standard framework facts"],
], widths=[9.5, 7.0], fs=8.5)

for s in doc.sections[1:]:
    s.footer.is_linked_to_previous = True
f = doc.sections[0].footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = f.add_run("NNWW AMI Two-Tier Solution – BoM Rework v1.0  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)
doc.save(OUT); print("written", OUT)
