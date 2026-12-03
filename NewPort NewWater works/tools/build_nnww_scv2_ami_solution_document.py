# -*- coding: utf-8 -*-
"""Newport News Waterworks – Solution Document: CRM replacement with SAP Service Cloud Version 2
and implementation of the SAP standard AMI solution (python-docx generator).

Usage: python build_nnww_scv2_ami_solution_document.py <figures_dir> [out_dir]
"""
import os, sys, datetime
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FIG = sys.argv[1] if len(sys.argv) > 1 else "."
OUTDIR = sys.argv[2] if len(sys.argv) > 2 else "1-solution-design"
os.makedirs(OUTDIR, exist_ok=True)
OUT = os.path.join(OUTDIR, "NNWW_Solution_Document_SCv2_CRM_Replacement_and_Standard_AMI_v1.0.docx")
ARCH_PNG = os.path.join("1-solution-design", "NNWW_Target_Architecture.png")

NAVY = RGBColor(0x1B, 0x2A, 0x49); BLUE = RGBColor(0x1F, 0x6F, 0xD0); GREY = RGBColor(0x5D, 0x6D, 0x7E)
doc = Document()

# ---------------------------------------------------------------- styles
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10.5)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for lvl, size, color in ((1, 16, NAVY), (2, 13, BLUE), (3, 11.5, NAVY)):
    h = doc.styles[f"Heading {lvl}"]; h.font.name = "Calibri"; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color
    h.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for s in doc.sections:
    s.top_margin = s.bottom_margin = Cm(2.0); s.left_margin = s.right_margin = Cm(2.2)


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_); tcPr.append(shd)


def hdr(text, lvl=1):
    return doc.add_heading(text, level=lvl)


def body(text, italic=False, size=None, color=None, align=None, space_after=6):
    p = doc.add_paragraph(); r = p.add_run(text); r.italic = italic
    if size: r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    if align: p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    return p


def rich(parts, space_after=6):
    """parts: list of (text, bold) tuples."""
    p = doc.add_paragraph()
    for t, b in parts:
        r = p.add_run(t); r.bold = b
    p.paragraph_format.space_after = Pt(space_after); return p


def bullet(text, lvl=0, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet" if lvl == 0 else "List Bullet 2")
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True
    p.add_run(text); p.paragraph_format.space_after = Pt(2); return p


def numbered(text, bold_lead=None):
    p = doc.add_paragraph(style="List Number")
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True
    p.add_run(text); p.paragraph_format.space_after = Pt(2); return p


def note(text, label="Note"):
    t = doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]; shade(c, "EAF2FC"); p = c.paragraphs[0]
    r = p.add_run(label + ": "); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = BLUE
    r2 = p.add_run(text); r2.font.size = Pt(9.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def table(headers, rows, widths=None, fs=8.5, header_fill="1B2A49"):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; shade(c, header_fill); p = c.paragraphs[0]
        r = p.add_run(h); r.bold = True; r.font.size = Pt(fs); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            p = cells[i].paragraphs[0]
            txt = str(v)
            if txt.startswith("**") and "**" in txt[2:]:
                k = txt.index("**", 2); r = p.add_run(txt[2:k]); r.bold = True; r.font.size = Pt(fs)
                r = p.add_run(txt[k + 2:]); r.font.size = Pt(fs)
            else:
                r = p.add_run(txt); r.font.size = Pt(fs)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def figure(path, caption, width_cm=16.5):
    if os.path.exists(path):
        doc.add_picture(path, width=Cm(width_cm)); doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        body(f"[figure missing: {path}]", italic=True, color=GREY)
    body(caption, italic=True, size=9, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)


def landscape(on=True):
    s = doc.add_section(WD_SECTION.NEW_PAGE)
    if on:
        s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Cm(29.7), Cm(21.0)
    else:
        s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(1.8); s.left_margin = s.right_margin = Cm(1.8)
    return s


# ================================================================ COVER
for _ in range(5):
    doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Newport News Waterworks"); r.font.size = Pt(15); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Solution Document"); r.bold = True; r.font.size = Pt(28); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("CRM Replacement with SAP Service Cloud Version 2\nand Implementation of the SAP Standard AMI Solution\nfor the Mueller Sentryx Advanced Metering Infrastructure"); r.font.size = Pt(15); r.font.color.rgb = BLUE
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("In support of RFP #26-2778-1108 – Consulting Services, SAP System Integration\nSAP ECC IS-U → SAP S/4HANA Cloud Private Edition (Utilities)"); r.font.size = Pt(11); r.font.color.rgb = GREY
for _ in range(6):
    doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Version 1.0  |  14 September 2026  |  Draft for client review"); r.font.size = Pt(10.5); r.font.color.rgb = GREY
doc.add_page_break()

# ================================================================ DOC CONTROL
hdr("Document Control")
table(["Item", "Detail"], [
    ["Document", "NNWW Solution Document – SCv2 CRM Replacement and SAP Standard AMI Solution"],
    ["Version / date", "v1.0 – 14 September 2026 (draft for client review)"],
    ["Audience", "NNWW Waterworks IT and business leadership, SAP program leadership, IS-U functional team, integration architects, Mueller and SEW partner contacts"],
    ["Purpose", "Defines the target solution, scope, design principles, integration, migration approach and roadmap for (A) replacing SAP CRM 7.0 Interaction Center with SAP Service Cloud Version 2 for Utilities and (B) enabling the SAP standard AMI framework in S/4HANA Utilities for the live Mueller Sentryx AMI, within the S/4HANA transformation described in RFP #26-2778-1108"],
    ["Status of facts", "Client facts are taken from the RFP, Attachment A (Current System Landscape & Projected Future System Landscape), the SAP Readiness Check (PU1, 25 July 2025), the SAP Bill of Materials (30 December 2025) and public NNWW material. Items marked TBC are to be confirmed in discovery workshops."],
], widths=[3.5, 13.0])
hdr("Companion documents (NNWW solution-design folder)", 2)
table(["Document", "Relationship to this solution document"], [
    ["NNWW Sentryx–SAP E2E Integration Design v1.4", "Process-level design of the AMI integration (P1–P11, interfaces AMI-01…18); this document summarises and positions it inside the S/4HANA + SCv2 program"],
    ["NNWW SAP AMI Enablement Guide v1.2", "Ordered path from ‘no AMI features enabled’ to remote valve commands from dunning; phases 0–4 reused in §7 and §12"],
    ["NNWW Simplified Master Data Sync Design v1.5 (SMDS)", "Master-data mechanism selected for flow F1 (business function ISU_AMI_5)"],
    ["NNWW Integration Flows & Data Structures v1.0", "Service-level message trees and mappings for flows F1–F8"],
    ["NNWW AMI Cockpit Adoption Guide v1.0", "Optional operations layer for AMI command monitoring (wave 2+)"],
    ["NNWW Sentryx–SAP AMI Data Model v1.0", "Entity and identifier crosswalk (serial ↔ meter ID ↔ endpoint ↔ PoD)"],
    ["NNWW Integration Design Delta – Reduced Scope v1.0", "Decision D17: Integration Suite only; AI agent and Datasphere deferred"],
    ["EDM VEE Design v1.1 and cookbooks (MDMS-BTP folder)", "Validation/estimation/editing of register reads and meter events with BRFplus ZEDM_VEE and BPEM – reused for the AMI reads and events flows"],
], widths=[6.0, 10.5])
doc.add_page_break()

# ================================================================ 1 EXEC SUMMARY
hdr("1. Executive Summary")
body("Newport News Waterworks (NNWW) runs SAP ERP 6.0 EHP7 with IS-U/CCS, SAP CRM 7.0 EHP7 as the customer Interaction Center, SAP PI 7.5 as middleware and a fully deployed Mueller Sentryx AMI (133,500 meters, 24 hourly reads per day, more than 120,000 remote disconnect valves). The AMI is integrated with SAP today through more than thirty custom ‘AMI-BR3’ programs, API calls and scheduled SFTP files. The RFP asks the integrator to migrate to SAP S/4HANA Cloud Private Edition under Clean Core principles, to retire or re-platform custom RICEFW, to implement SAP meter data management for the AMI program, and to modernise customer interaction. The SAP Bill of Materials already licenses SAP Service Cloud Version 2 with the Utilities add-on (50 users), SAP Integration Suite (three tenants), SAP Build Work Zone, SAP Build Process Automation and SAP AI Units.")
body("This document proposes two linked solution tracks inside the S/4HANA program:")
bullet(" Retire SAP CRM 7.0 (Interaction Center WebClient, CRM middleware, CRM dashboards and the ECC↔CRM replication tooling) and deliver the customer front office on SAP Service Cloud Version 2 for Utilities, integrated with S/4HANA Utilities through SAP’s prepackaged Cloud Integration content. Business partner, contract account, premise and point of delivery are replicated; contracts, devices, reads, bills, payments, dunning, locks, disconnection documents, BPEM cases and AMI status are federated in real time from S/4HANA. Interactions and cases live in Service Cloud only.", bold_lead="Track A – CRM replacement.")
bullet(" Switch on the SAP standard AMI framework in S/4HANA Utilities (business functions ISU_AMI_1, ISU_AMI_2 and ISU_AMI_5, advanced metering system SENTRYX, standard enterprise services for master-data replication, meter reading, connection-status change and meter events) and connect it to Sentryx through SAP Integration Suite. The AMI-BR3 custom tools and the daily file exchanges are replaced by six standard flows (F1, F4–F8). Hourly interval data stays in Sentryx; SAP receives daily register reads at 06:00, on-demand reads, command confirmations and meter events, validated by the BRFplus VEE rules and routed to BPEM and Service Cloud cases.", bold_lead="Track B – SAP standard AMI solution.")
body("Both tracks follow the same rules: one system of record per object, standard SAP content first, extensions only on SAP BTP or through released extension points, and no modification of SAP standard code. The plan fits the RFP’s 12–15 month window with a single production go-live, a blue-green parallel run for the front office, staged AMI cutover waves with two clean billing cycles before the legacy read path is retired, and up to six months of hypercare.")
hdr("Headline outcomes", 2)
table(["Outcome", "Measure proposed for the program"], [
    ["Clean core", "CRM-related custom objects (≈35 reports, tools and enhancements listed in Attachment A) retired with CRM 7.0; ≈30 AMI-BR3 custom tools and 9 Sentryx file/API interfaces replaced by standard AMI services; PI 7.5 retired. Target: zero standard-code modifications in the new landscape and ≥60 % reduction of the RICEFW inventory in the customer-service and AMI areas"],
    ["Customer service", "One agent desktop (Service Cloud) with utilities Customer Hub, guided cases, CTI with the new phone system/IVR, knowledge base and SLA management; SEW portal continues as the customer self-service channel"],
    ["AMI value", "Daily 06:00 register reads through the standard bulk service; CSR-triggered on-demand reads and remote disconnect/reconnect from the agent desktop through the S/4 disconnection document; meter events (leak, tamper, no-flow, reverse flow) converted to cases and field orders with storm-mode filtering"],
    ["Operations", "Standard monitors (EAMIMON01, EAMIDISCMON01, Forward Error Handling, Integration Suite monitoring) replace e-mail-based error handling; certificate rotation for Sentryx handled in API Management (RFP §8 concern)"],
], widths=[3.5, 13.0])
doc.add_page_break()

# ================================================================ 2 CLIENT CONTEXT
hdr("2. Client Context and Drivers")
hdr("2.1 Business profile (from RFP and Attachment A)", 2)
table(["Fact", "Value"], [
    ["Service territory", "City of Newport News plus wholesale/retail service to Hampton, Poquoson, York County and James City County; approximately 130,330 metered water services (FY2025) and about 100,000 solid-waste/sewer accounts billed on behalf of Newport News and Hampton"],
    ["Contact volume", "114,852 customer calls, 1,171,550 billing documents and 156,987 correspondence items printed via Datamatx (FY2025); 35,031 backflow devices; 24,230 Lead and Copper Rule Revisions (LCRR) documents"],
    ["AMI", "Mueller Sentryx completed May 2024: ≈133,500 meters transmitting 24 hourly reads per day; >120,000 internal disconnect valves; 900 MHz LoRaWAN with 34 collectors and ≈100 repeaters; Mueller NOC"],
    ["SAP landscape", "SAP ERP 6.0 EHP7 SP10 (IS-U/CCS, EDM, PM/CS, MM, FI/CO, HR), SAP CRM 7.0 EHP7 SP10 (Marketing, Sales, Service – Interaction Center), BW 7.4, PI 7.5, Solution Manager 7.2; MS SQL Server; on-premise; 181 limited professional, 23 professional and 13 developer licenses"],
    ["Third-party systems", "Clevest field mobile (real-time RFC), SEW MyServices portal (≈111,000 registered users) and SEW payments/IVR, Cityworks CMMS (Trimble), AME fleet system, GIS, Datamatx print, PromisePay payment plans, Bank of America Paymode, City Finance MUNIS (refunds, debt set-off), USPS address tool, US Weather Service feed for dunning"],
    ["Readiness Check (PU1, 25 Jul 2025)", "Run against S/4HANA 2023 (the SOW now sets S/4HANA 2025 on RISE – re-run against 2025); 88 simplification items, 274 activities; 3,782 custom code objects and 491 modifications; 23 active business functions all compatible (incl. ISU_CRM_1/2, ISU_UTIL_1, ISU_WASTE_*); 788 web-service interfaces (104 with unavailable functionality), 493 RFC/BAPI, 22 IDoc, 280 OData; 357,078 customers not yet converted to Business Partner (CVI required); database 941 GiB on disk"],
    ["SAP Bill of Materials (30 Dec 2025)", "SAP Cloud ERP Private (136 FUE) and S/4HANA Cloud Private Edition for Utilities (130 × 1,000 PoD), SAP Service Cloud Version 2 (50 users) + Utilities add-on (50 users), SAP Integration Suite (3 tenants, 51 blocks of 10k messages), SAP Build Work Zone advanced (300 users), SAP Build Process Automation (10 users), SAP AI Units (75), WalkMe, HANA memory extension, disaster recovery"],
    ["Program timing", "RFP issued 13 Jan 2026, proposals due 27 Feb 2026; expected delivery 12–15 months; hypercare up to 6 months; 24×7 help desk for critical issues"],
], widths=[4.0, 12.5])
hdr("2.2 What the RFP asks for that this document answers", 2)
table(["RFP requirement (Scope of Work)", "Where this document responds"], [
    ["§2 Clean core and custom code rationalisation: disposition of every custom object, fit-gap with stakeholders, post-migration compliance", "§5.4 CRM object disposition; §6.2 AMI-BR3 tool disposition; §10 clean-core metric"],
    ["§3 End-to-end migration of IS-U; review of all API calls, custom integrations and scheduled file transfers; gap analysis", "§8 integration inventory (current → target); §6 AMI flows replacing files"],
    ["§3 Implement SAP Meter Data Management to support the AMI program (validation, estimation, editing; billing efficiency; analytics)", "§6 standard AMI framework + §6.6 VEE on BRFplus; §6.9 analytics position"],
    ["§3 Smart Energy Water: effective customer portal and API-based portal integration", "§5.9 channels; §8 SEW interfaces on Integration Suite"],
    ["§3 Backflow prevention / cross-connection tracking", "§5.7 case type ‘Backflow’; S/4 device/PM objects (design detail in fit-to-standard)"],
    ["Attachment A §2: specialised functionality for granular AMI data and IVR integration", "§6 (AMI), §5.9 (CTI/IVR)"],
    ["§7 Security: roles modernisation, least privilege, SoD, data protection", "§9"],
    ["§8 Post-go-live: certificate monitoring for Sentryx API, 24×7 integration monitoring", "§6.10 and §8.4 operations design"],
], widths=[8.5, 8.0])
doc.add_page_break()

# ================================================================ 3 CURRENT STATE
hdr("3. Current State Assessment")
hdr("3.1 Customer interaction today – SAP CRM 7.0 Interaction Center", 2)
body("Attachment A lists mySAP CRM (Marketing, Sales, Service) and ‘Customer Interaction (Agent Interaction Center and Self Service)’ under IS-U/CCS. In practice the CRM system is used as the CSR desktop: the Interaction Center WebClient identifies the customer, shows account and premise data replicated from ECC through the CRM middleware, records interaction records, and launches ECC transactions via the transaction launcher. The custom inventory in Attachment A shows how much of the front office has been built around CRM:")
table(["Custom object (Attachment A)", "What it does today", "Implication for replacement"], [
    ["Move-In / Mass Move-In Service Order Create from CRM; Move-Out / Mass Move-Out Service creation from CRM; Create Service Orders for Move-Out/In – install meter", "Creates IS-U service orders and interaction records during CRM move processing, including hydrant meters", "Move-in/out moves to Service Cloud standard move process calling S/4; order determination becomes a BRFplus decision service in S/4 (§5.6)"],
    ["Create Contact for Move-In/Out date change; Create Contacts for Bankruptcy Move-In; Report to create interaction records in mass; mass IR creation for contract accounts", "Generates CRM interaction records (contacts) from batch processes", "Interactions are Service Cloud objects; mass contact creation becomes an S/4 → Service Cloud API call or is dropped if contact history suffices"],
    ["Billing dashboard report from CRM; FI Dashboard; Customer Letter Dashboard; data environment program; billed consumption history from transaction launcher", "CRM Web UI launch points into ECC billing, finance, letters and technical master data", "Replaced by federated Customer Hub views (bills, open items, consumption, correspondence) and Fiori apps in Build Work Zone; no transaction launcher"],
    ["Correct Implausible read from CRM; Create Hydrant Meter Full Install from CRM", "Business users correct implausible reads and install hydrant meters from CRM", "Implausible reads: S/4 Fiori/BPEM + Service Cloud case; hydrant install: S/4 device management app or Service Cloud service request (TBC)"],
    ["Report to sync customer address usage ECC↔CRM; tool to restart replication error entries; replicate ECC BP to CRM; Queue Monitoring tool; mapping ECC contact ↔ CRM IR", "Keeps the CRM middleware and BDoc queues consistent", "Retired: replication is SAP standard Cloud Integration content with monitoring; no BDoc queues"],
    ["Priority field for IC alerts; contracts changeable from CRM Web UI; correct address on CRM UI; count of MI/MO from SEW portal and CRM", "IC WebClient enhancements", "Business alerts and address maintenance are standard in Service Cloud; MI/MO counts become a report on S/4 (CDS) or Service Cloud analytics"],
    ["Cityworks ‘Repair Work Order’ interaction record", "Cityworks work creates a CRM contact", "Cityworks → S/4 interface remains; interaction record creation to Service Cloud through Integration Suite (optional)"],
    ["Workflows: Move-In/Out creation, reversal, date change; Owner Move-In; Post Credit / Post Refund approvals", "ECC business workflows triggered from CRM processes", "Stay in S/4 (SAP Business Workflow / flexible workflow); approvals can surface in Build Process Automation or My Inbox"],
], widths=[5.2, 5.5, 5.8], fs=8)
hdr("3.2 AMI integration today – custom AMI-BR3 layer and files", 2)
body("The Sentryx integration was built during the AMI rollout (2020–2024) as an ECC custom layer. Attachment A lists the following interfaces and tools; all are ‘High’ complexity and none uses the SAP AMI enterprise services:")
table(["Current interface / tool (Attachment A)", "Mechanism", "Standard replacement (this document)"], [
    ["SAP→Sentryx / Sentryx→SAP Disconnections and Reconnections", "API calls from custom programs; custom close of the disconnection order", "F6 – standard disconnection document + connection-status change service (§6.5)"],
    ["SAP→Sentryx / Sentryx→SAP Move-In and Move-Out requests (open/close valve, start reads)", "API calls from custom move-in/out enhancements", "F6 via move-in/out disconnection documents; move-in/out reads via F5/F4 (§6.7)"],
    ["Billing Request / Billing Response (daily file)", "SFTP file exchange for periodic reads", "F4 – meter reading document bulk create + result bulk create (§6.4)"],
    ["CIS sync Updates (SAP→Sentryx daily) and SENTRYX Sync Update (SFTP daily) and ‘Upload AMI CIS File’, ‘Update Mueller AMI meter data into SAP’, ‘Check/Update/Sync meter node’, ‘Meter Check Tool’", "Daily CIS file + custom reconciliation tools", "F1 – Simplified Master Data Synchronization (SMDS) + reconciliation report (§6.3)"],
    ["Meter Alerts/Events (daily file) and ‘Tool to process AMI meter events and create orders’", "SFTP file; custom parser creates service orders", "F8 – meter event bulk service → ZEDM_VEE_EVENT → BRFplus → BPEM/Service Cloud case/Clevest (§6.6)"],
    ["‘Get AMI meter status and read details from Sentryx’, ‘Check the Sentryx valve status’, ‘Get SO status from Sentryx (disconnections, MI/MO)’", "Custom polling programs", "F7 – device status query; command confirmations arrive asynchronously (§6.5)"],
    ["‘Send SOs to Sentryx (disconnections)’, ‘Send 3rd-party disconnection/reconnection SO to Sentryx and Clevest’, ‘AMI Exception handling tool for MI/MO/disc/reconn’, ‘Tool to create disconnections in mass’, ‘Create reconnection order on disconnection document’, ‘update disconnection document to 99’", "Custom order shipping and status tools", "Standard EAMIDISCSEND01 / EAMIDISCMON01 / EAMIDISCRESCH01; mass processing via standard disconnection mass activities (§6.5)"],
    ["‘AMI: Mass service order creation – meter exchanges’, ‘Maintenance of measuring points for AMI’, ‘Portion and MRU route sequence to Sentryx’", "Custom mass tools", "Retained as thin S/4 reports where no standard exists (meter exchange campaigns), re-implemented clean-core (§6.2)"],
], widths=[5.6, 4.4, 6.5], fs=8)
hdr("3.3 Pain points the target design must remove", 2)
for t in [
    "Two customer masters in motion (ECC and CRM) with custom reconciliation and queue-restart tools; a Readiness Check that already requires Customer/Vendor Integration for 357,078 customers.",
    "Interaction Center customisations (transaction launcher, dashboards) that will not survive an S/4HANA conversion without rework, and a CRM 7.0 release whose mainstream maintenance ends with Business Suite 7.",
    "AMI logic spread across ≈30 custom programs, e-mail-based error handling, daily SFTP files, and a Sentryx API certificate that now changes daily and is verified inside custom code (RFP §8).",
    "Disconnection orders closed by custom API polling rather than by the standard disconnection document lifecycle, which limits dunning integration, audit and rescheduling.",
    "Meter events processed from a daily file into service orders without validation, prioritisation or storm-mode suppression.",
]:
    bullet(t)
doc.add_page_break()

# ================================================================ 4 TARGET SOLUTION
hdr("4. Target Solution Overview")
figure(os.path.join(FIG, "fig_target_architecture.png"), "Figure 1 – Target solution architecture (colour key: new / existing / retired / BTP / external).", 17.0)
hdr("4.1 Solution components and their roles", 2)
table(["Component (BoM)", "Role in the target solution", "System of record for"], [
    ["SAP S/4HANA Cloud Private Edition – Utilities (RISE)", "Core CIS: IS-U master data, billing/invoicing, FI-CA, dunning and disconnection, move-in/out, device management, EDM register reads, standard AMI framework, VEE (BRFplus), BPEM, service orders, MM/storeroom, FI/CO, Fiori launchpad", "Business partner, contract account, contract, premise, installation, device, reads, bills, payments, dunning, disconnection documents, service orders, BPEM cases"],
    ["SAP Service Cloud Version 2 + Utilities add-on", "Agent desktop and Customer Hub for the contact center and back-office CSRs; cases, interactions, routing, SLA, knowledge, CTI, e-mail/chat; utilities move processes and financial/collection actions calling S/4 in real time", "Interactions, cases, activities, agent notes, knowledge articles, service categories"],
    ["SAP Integration Suite (Cloud Integration, API Management, Integration Advisor; Cloud Connector)", "All application-to-application integration: SAP prepackaged Service Cloud ↔ S/4 Utilities content; Sentryx AMI flows; Clevest, SEW, HRSD, JCSA, Datamatx, PromisePay, Bank of America, MUNIS, Cityworks, GIS flows (replaces PI 7.5 and SFTP drops); certificate and key lifecycle for Sentryx", "Integration configuration, message audit, canonical mappings, identifier crosswalk (Data Store)"],
    ["SAP Build Work Zone, advanced edition", "Single launchpad for CSRs and back office: Service Cloud, S/4 Fiori apps, Build Process Automation inbox, knowledge links; WalkMe in-app guidance", "—"],
    ["SAP Build Process Automation", "Approval workflows outside the core (credit/refund approvals, leak-adjustment approvals, exception routing) and RPA-free automations", "Workflow instances"],
    ["SAP AI Units", "Reserved for Service Cloud AI features (case summarisation, agent assist) and, in a later phase, the BPEM AI-resolution agent from the EDM VEE design (deferred per D17)", "—"],
    ["Mueller Sentryx + Mi.Net (existing)", "AMI head-end and meter data management: interval data, network health, alarms, valve command execution; source of all AMI operational data", "Interval reads, endpoint/network state, command execution log"],
    ["Clevest (existing)", "Field mobile execution of S/4 service orders and water-quality notifications", "Field schedule and execution status"],
    ["SEW MyServices (existing)", "Customer self-service portal, mobile app, IVR payments; creates move/transfer/budget-bill requests and posts payments into S/4", "Portal accounts and preferences"],
], widths=[4.2, 7.3, 5.0], fs=8)
hdr("4.2 Design principles", 2)
for lead, t in [
    ("One system of record per object. ", "S/4HANA Utilities owns all utilities master and transactional data; Service Cloud owns the interaction and the case; Sentryx owns AMI operational data. No object is mastered in two places (this removes the ECC↔CRM reconciliation tooling)."),
    ("Standard first, then released extension points, then BTP. ", "Every requirement is first mapped to standard S/4HANA Utilities, standard Service Cloud or SAP prepackaged integration content. Gaps use in-app extensibility (extension fields, validations, determinations, custom logic), released BAdIs and BRFplus, or side-by-side extensions on BTP. Zero modifications of SAP standard code."),
    ("Federate, do not replicate, the transactional picture. ", "Service Cloud persists only identifying objects (business partner, contract account, premise, PoD); everything else is read live through the isu_c4c_v2_* services so agents always see S/4 truth."),
    ("AMI first for every field decision. ", "Every disconnect, reconnect, move-in, move-out and investigation rule has a remote-command branch through the standard AMI framework; field orders through Clevest are the fallback (non-AMI meters, command failure, safety rules)."),
    ("Interval data stays in Sentryx. ", "SAP receives register reads, events and command results; 1.17 billion interval rows per year are not loaded into S/4HANA (E2E Design decision D3 / Enablement Guide D-1)."),
    ("Prove before you cut over. ", "Blue-green parallel run for the front office; AMI flows cut over in waves, valve commands last, with two clean billing cycles before the legacy read path is retired."),
]:
    bullet(t, bold_lead=lead)
hdr("4.3 Key solution decisions", 2)
table(["#", "Decision", "Recommendation", "Rationale / source"], [
    ["S-1", "Front-office platform", "SAP Service Cloud Version 2 with Utilities add-on (as licensed), not S/4HANA Utilities for Customer Management (S4CRM add-on) and not a CRM 7.0 upgrade", "BoM already licenses SCv2; S4CRM would keep a CRM data model inside S/4 and require re-implementing IC customisations; SCv2 is SAP’s strategic utilities front office with prepackaged S/4 Utilities integration"],
    ["S-2", "CRM Marketing and Sales scope", "Not re-implemented in Service Cloud phase 1; segmentation/campaign needs (if any) evaluated against SAP Emarsys or S/4 reporting in fit-to-standard", "Attachment A lists Marketing/Sales but the custom inventory shows Interaction Center use only – TBC in workshop"],
    ["S-3", "Interaction history migration", "Migrate the last 24 months of interaction records as Service Cloud interactions/notes via Integration Suite; older history archived read-only (CRM archive extract to S/4 attachment/DMS or data lake)", "Keeps agent context; avoids loading 13+ years of contacts into a cloud tenant"],
    ["S-4", "Deployment style for the S/4 core", "Brownfield conversion (system conversion) of PU1 to S/4HANA Cloud Private Edition with pre-projects (CVI, custom code clean-up, archiving), or selective data transition if data-volume reduction is mandated – decided in Phase 0", "Readiness Check shows all business functions compatible and no incompatible add-ons; conversion preserves IS-U history required by regulation"],
    ["S-5", "AMI integration pattern", "SAP standard AMI framework (AMS SENTRYX, ISU_AMI_1/2/5) through SAP Integration Suite; Sentryx acts as the MDUS", "SAP Standard Material: AMI Services, AMI Use Cases S/4HANA, MDUS Implementation Guide; Enablement Guide v1.2"],
    ["S-6", "Interval-data storage", "Option 3 – intervals stay in Sentryx; SAP receives register reads only (daily 06:00 MNRR plus bill-cycle and on-demand)", "E2E Design D3; EDM VEE storage justification (EABL with CI_EABL append, D15)"],
    ["S-7", "VEE and events", "BRFplus application ZEDM_VEE (register rules R01–R16, event rules E01–E14), statuses on EABL append, events in table ZEDM_VEE_EVENT, BPEM categories ZEDMR_*/ZEDME_*", "EDM VEE design v1.1 and cookbooks; RFP asks for VEE improvement"],
    ["S-8", "BTP scope for phase 1–2", "Integration Suite only (D17); Event Mesh optional; AI agent, Datasphere and CAP apps deferred", "Reduced-scope delta v1.0; keeps the 12–15 month plan credible"],
    ["S-9", "Middleware retirement", "PI 7.5 retired interface-by-interface as each Integration Suite flow is proven; SFTP drops replaced by API or managed file transfer through Cloud Integration SFTP adapter where the counterparty cannot change", "RFP §3 asks for a gap analysis of all API calls and file transfers"],
    ["S-10", "Front-office fallback", "Small set of S/4 Fiori apps (customer overview, payment posting, meter read entry, move-in/out) in Build Work Zone for CSR use if Service Cloud is unavailable", "Migration playbook lesson (PSE): design for the platform availability ceiling"],
], widths=[1.0, 3.2, 6.3, 6.0], fs=8)
doc.add_page_break()

# ================================================================ 5 TRACK A – SCv2
hdr("5. Track A – CRM Replacement with SAP Service Cloud Version 2")
hdr("5.1 Scope of the replacement", 2)
body("Service Cloud Version 2 replaces SAP CRM 7.0 as the agent desktop for the Customer Service Center, the billing and collections back office, the metering group and the walk-in counter. The replacement covers the following capability areas, which correspond to the utilities front-office process hierarchy used on comparable Service Cloud programs (levels 1–2):")
table(["Capability area (L1)", "Process groups (L2) in scope for NNWW", "Service Cloud capability"], [
    ["Contact center and interaction management", "Inbound voice (new phone system/IVR), digital contact (e-mail, chat, web), outbound contact, interaction record and contact history, customer 360 and identification, identity verification, business alerts, case management, knowledge and agent assist, outbound correspondence trigger", "Agent Desktop, CTI widget, e-mail/chat channels, Customer Hub, timeline, business alerts, cases, case designer/autoflow, knowledge base, SLA and routing"],
    ["Customer and account master data", "Business partner create/change, address and contact channel maintenance, contract account (business agreement) create/change, custom due date, consent and preferences, premise and connection object identification/creation", "Replicated BP/CA/premise with edit-through-S/4 via isu_c4c_v2_* services (bp_data, ca_details, util_mdt_ca_crt, premise_service, object_search, object_address_get)"],
    ["Contract management", "Move-in, move-out, transfer, owner allocation (landlord), contract correction, rate change request", "Utilities move process (move_in, move_in_mdt, move_out, move, transfer_sec, rate_category, contracts_get)"],
    ["Service order and field work", "Service request intake, order-type determination (remote vs field), appointment, meter and device work, connect/disconnect orders, order status", "Case → S/4 service order (Clevest executes); disconnection document actions; order status federated"],
    ["Metering and usage services", "Customer meter read entry, unread-meter investigation, usage inquiry, on-demand AMI read, meter/valve status", "meter_read, consumption, device, ami_ping"],
    ["Billing and invoicing support", "Bill explanation, high-bill/leak investigation, cancel/rebill request, budget billing, collective billing, paperless enrolment (with SEW)", "invoices, bill_document, bill_amount, budget_bill_plan, consumption"],
    ["Payments, credit and collections", "Payment inquiry and posting, payment arrangements (incl. PromisePay hand-off), security deposits, dunning inquiry, disconnect for non-payment and reconnect, adjustments, write-off, returns", "payments, manual_posting, promise_to_pay, installment_plan, payment_plan, bp_security_dep, dunning, disconn_doc, collections, write_off, returns, locks, open_items, financial_doc"],
    ["Customer programs and regulatory", "Backflow prevention tracking, LCRR notifications, leak adjustment requests, unauthorised-use letters, solid waste/sewer inquiries billed for Newport News and Hampton, HRSD/JCSA/York cut-off coordination", "NNWW case types with extension fields; correspondence history (corresp_hist_get); S/4 letters via Datamatx"],
    ["Exception handling", "BPEM cases raised by billing, VEE and AMI events that need customer contact", "bpem service surfaces BPEM cases in the Customer Hub; case created from BPEM where customer contact is needed"],
], widths=[3.6, 7.0, 5.9], fs=8)
note("Marketing, Sales and Territory processes in CRM 7.0 are treated as out of scope for the front-office replacement until the fit-to-standard workshop confirms actual usage (decision S-2).")

hdr("5.2 Deployment and integration architecture", 2)
figure(os.path.join(FIG, "fig_scv2_integration.png"), "Figure 2 – Service Cloud Version 2 ↔ S/4HANA Utilities integration pattern (SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA, 2026-04-09).", 17.0)
body("The integration uses only SAP-delivered content, configured as described in SAP’s ‘SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA’ guide:")
numbered(" Communication system for S/4HANA (business system ID), inbound and outbound communication users/certificates; copy and assign the communication configurations ‘Integrate Service Cloud Utilities with SAP S/4HANA – Premise, Move, Common, Financials, Collections, Contract Account’ and ‘Integrate Service Cloud Utilities Master Data with SAP S/4HANA’.", bold_lead="Service Cloud tenant.")
numbered(" S/4HANA 2025 (SOW target; above the IS-UT 808 FPS1 minimum) with SAP Note 3502558 re-validated; trust with the Cloud Integration certificate (Maintain Certificate Trust List); SOAMANAGER logical ports for the outbound replication services (premise/connection object, contract account bulk, point of delivery, premise–PoD relationship) and activation of the inbound isu_c4c_v2_* service definitions (Simplified Web Service Configuration); SAP Note 3253818 provides the service ↔ iFlow ↔ communication-configuration crosswalk.", bold_lead="S/4HANA Utilities.")
numbered(" Copy (never edit) the packages ‘SAP Service Cloud V2 for Utilities Master Data Integration with SAP S/4HANA’, ‘… Contract Account Integration …’ and ‘… Premise Integration …’; deploy credentials; configure and deploy each iFlow individually (SAP recommendation); NNWW-specific mappings only through the custom-exit parameters.", bold_lead="Cloud Integration.")
numbered(" Cloud Connector in the RISE private edition network with principal propagation so that the CSR identity is carried to S/4HANA for authorisation and audit.", bold_lead="Connectivity.")
numbered(" Contract accounts (with SAP’s FI-CA replication set-up), technical master data (connection object, premise, PoD via the non-deprecated technical master data replication), then business partners and relationships; sequenced after the S/4 conversion and the CVI so that the Service Cloud never holds pre-conversion identities.", bold_lead="Initial load.")

hdr("5.3 Customer Hub and agent desktop design", 2)
body("The Customer Hub is configured with the utilities objects federated from S/4HANA. For NNWW the identification and 360 view are designed as follows:")
table(["Hub element", "NNWW configuration"], [
    ["Identification", "Search by business partner, contract account, premise/service address, meter serial (AMI meter), phone number (CTI ANI), SEW portal user; identity verification prompts (last payment, PIN) as business rule"],
    ["Header and alerts", "Balance and due date, dunning level and disconnection status (from disconn_doc and locks), active payment plan / PromisePay flag, AMI valve state and last read (device, ami_ping), storm/moratorium flag, backflow-test-due and LCRR status as extension-field alerts"],
    ["Objects", "Contract accounts and contracts (water, sewer, solid waste for Newport News/Hampton), premises and connection objects, installations and devices, meter reads and consumption graph (24-month), invoices with PDF (Datamatx/SEW copy), open items and payments, installment and budget-billing plans, dunning history, correspondence history, BPEM cases, service orders and field status (Clevest), interactions timeline"],
    ["Actions", "Move-in / move-out / transfer, create service request/case, request on-demand read, request remote disconnect/reconnect (creates the S/4 disconnection document – §6.5), post payment (counter), promise to pay / installment plan, budget-billing enrolment, due-date change, security deposit, dunning lock with reason, write-off request (approval), print/resend letter"],
    ["Fallback", "If Service Cloud is unreachable the same actions are available as S/4 Fiori apps in Build Work Zone (decision S-10)"],
], widths=[3.2, 13.3], fs=8.5)

hdr("5.4 Disposition of CRM 7.0 custom objects", 2)
table(["Legacy object group (Attachment A)", "Count (approx.)", "Disposition"], [
    ["CRM middleware and replication tooling (sync address usage, restart replication errors, replicate BP, queue monitoring, contact ↔ IR mapping, archived-account contacts)", "7", "Retire – no CRM middleware in the target; Cloud Integration monitoring replaces the tools"],
    ["Move-in/out service-order creation and contact creation from CRM (online and mass, hydrant variants)", "9", "Replace with standard Service Cloud move process + BRFplus order determination in S/4 (Z_CS_MOVE_SO_DET pattern, §5.6); contact creation retired (timeline)"],
    ["CRM Web UI dashboards and launch points (billing, FI, letters, data environment, consumption history, implausible read correction, hydrant install)", "8", "Replace with Customer Hub views and S/4 Fiori apps in Work Zone; implausible read correction stays in S/4 (BPEM/Fiori)"],
    ["Interaction Center enhancements (alert priority, contract change from Web UI, address correction, MI/MO counts)", "4", "Replace with Service Cloud business alerts and standard maintenance; counts via CDS report"],
    ["Cityworks repair work order interaction record", "1", "Optional: Integration Suite flow creating a Service Cloud interaction; otherwise retire"],
    ["Bankruptcy and date-change contact creation, mass IR creation", "3", "Retire or replace by case sub-types created through the Service Cloud API from S/4 events"],
    ["Business workflows (move-in/out, reversals, date change, owner move-in, post credit/refund)", "9", "Retain in S/4 (S/4 workflow), re-tested after conversion; approvals optionally surfaced in Build Process Automation"],
], widths=[8.0, 2.2, 6.3], fs=8)

hdr("5.5 Case management design", 2)
body("Cases are the unit of work in Service Cloud. Each NNWW case type has a case flow (phases and steps in the case designer), a status schema, an SLA and a routing rule. The initial catalogue:")
table(["Case type (Z_)", "Trigger / channel", "Fulfilment pattern", "Backend objects"], [
    ["Z_BILL_INQ – Bill inquiry / explanation", "Phone, e-mail, portal", "Resolved in Hub (bill, consumption); escalate to Z_HIGH_BILL", "invoices, consumption"],
    ["Z_HIGH_BILL – High bill / leak investigation", "Phone, AMI leak event (F8), portal", "Hourly profile reviewed in Sentryx (mashup link); on-demand read; leak-adjustment request → S/4 adjustment workflow; adjustment letter", "ami_ping, meter_read, BPEM, correspondence"],
    ["Z_MOVE_IN / Z_MOVE_OUT / Z_TRANSFER", "Phone, counter, SEW portal (API)", "Standard move process; BRFplus decides remote valve open/close vs Clevest order; deposit decision", "move_in, move_out, move, disconn_doc"],
    ["Z_SVC_REQ – Field service request", "Phone, e-mail, Cityworks", "Creates S/4 service order (type by category); Clevest executes; status federated", "S/4 service order"],
    ["Z_DISC_RECON – Disconnect / reconnect request", "Collections, customer, HRSD/JCSA/York cut-off lists", "Creates/updates S/4 disconnection document; AMI command via F6; field fallback", "disconn_doc, dunning, locks"],
    ["Z_PAY_ARR – Payment arrangement / PromisePay", "Phone, portal", "Installment plan or promise to pay in S/4; PromisePay enrolment via Integration Suite; dunning lock", "installment_plan, promise_to_pay, locks"],
    ["Z_AMI_EVENT – Meter event follow-up", "F8 events after BRFplus (tamper, reverse flow, no-flow, low battery, comms loss)", "Auto-created from BPEM when customer contact or field visit required; storm mode suppresses", "bpem, device, service order"],
    ["Z_BACKFLOW – Backflow prevention", "Test-due schedule, customer submission", "Tracks device test/certification; letters; non-compliance escalation", "S/4 device/PM objects (TBC)"],
    ["Z_LCRR – Lead and copper notification", "Regulatory schedule", "Correspondence tracking per service line material", "correspondence history"],
    ["Z_COMPLAINT – Complaint / claim", "Any channel", "Routing to supervisor queue; SLA; survey", "—"],
    ["Z_REFUND – Refund / credit request", "Phone, finance", "S/4 posting with approval workflow (post credit/refund) → MUNIS file", "manual_posting, financial_doc"],
], widths=[4.0, 3.4, 5.6, 3.5], fs=8)
body("Status schema: Open → In Process → Pending Backend (SLA paused) → Field Dispatched (SLA paused) → Customer Action → Completed → Closed. Routing uses service and support teams by domain (Customer Service, Billing, Collections, Metering/AMI, Backflow) with skill and workload rules; SLA tiers by case type and channel; escalation to supervisors through Build Process Automation where an approval is needed.")

hdr("5.6 Move-in, move-out and transfer with AMI determination", 2)
body("The move processes run in Service Cloud on the standard utilities move flow and post to S/4HANA through the move services. The custom ECC logic that decides whether a service order is needed is re-implemented once, as a BRFplus decision service in S/4HANA, invoked from the move-in/move-out enhancement spot and by the daily batch:")
table(["Situation", "Decision", "Result"], [
    ["AMI meter with valve, no safety flag, premise vacant", "Remote", "Move-in creates a connection-status change (reconnect) via F6; move-in read via F5 on-demand or the 06:00 MNRR of the move date"],
    ["AMI meter with valve, move-out", "Remote", "Move-out read via F5/F4; valve close via F6 after final read (configurable: immediate or deferred per policy)"],
    ["Non-AMI or valve-less meter, hydrant meter, safety message from Sentryx", "Field", "S/4 service order (turn-on / turn-off / install meter) to Clevest; interaction noted on case"],
    ["No meter at premise", "Field", "Install-meter order; SMDS replication registers the new device in Sentryx after installation (F1)"],
    ["Owner allocation active", "Automatic", "Owner move-in created by the existing S/4 workflow"],
], widths=[6.0, 2.0, 8.5], fs=8.5)

hdr("5.7 Extensibility and NNWW-specific fields", 2)
for t in [
    "Extension fields on Account/Individual Customer, Contract Account and Premise (all technical names prefixed Z_): service jurisdiction (Newport News, Hampton, York, JCSA, Poquoson), solid-waste and sewer billing flags, HRSD account reference, hydrant meter flag, backflow device count and next test date, LCRR service-line material, PromisePay enrolment, storm/moratorium exemption (medical).",
    "Extension fields are created in Service Cloud, mapped in the custom-exit iFlow parameters and, where they originate in S/4, added to the outbound replication through the S/4 extension include (per SAP guide §4.2).",
    "Validations and determinations (in-app rules) enforce identification before financial actions, prevent remote disconnect requests when a medical/moratorium flag is set, and default case routing by jurisdiction.",
    "Mashups: Sentryx meter detail (hourly profile, alarms) opened in context from the device card; SEW portal account view; Datamatx bill image.",
    "SAP Build Apps / Work Zone cards for supervisors (queue health, AMI command backlog from EAMIDISCMON01 CDS view).",
]:
    bullet(t)

hdr("5.8 Security, roles and identity", 2)
for t in [
    "Identity: SAP Cloud Identity Services (IAS) federated to the City’s Microsoft Entra ID; single sign-on for Service Cloud, Work Zone, Fiori and Integration Suite; principal propagation to S/4HANA.",
    "Business roles in Service Cloud mirrored to S/4 PFCG roles: CSR Tier 1, CSR Tier 2/Billing, Collections, Metering/AMI, Backflow/Regulatory, Supervisor, Admin. Access restrictions by team and jurisdiction; financial postings and remote disconnects restricted by role (least privilege, RFP §7).",
    "Segregation of duties: posting vs approving credits/refunds (workflow), requesting vs releasing mass disconnections (EAMIDISCSEND01 authorisation), configuration vs operations in Integration Suite.",
    "Data protection: Service Cloud holds no payment card data (SEW gateway) and no SSN; personal data replicated is limited to the identifying set; retention rules for interactions; security policy (password/MFA via IAS).",
]:
    bullet(t)

hdr("5.9 Channels: telephony, IVR, e-mail, chat and the SEW portal", 2)
body("Attachment A states that the phone system and IVR are being replaced and a new SAP interface will be needed. Service Cloud’s widget-based CTI model lets the new contact-center platform (to be selected by the City) embed its softphone in the Agent Desktop; on call arrival the widget passes ANI, DNIS, queue and the IVR-authenticated account so the Customer Hub opens on the right customer and the interaction is logged automatically. IVR self-service (balance, last payment, payment arrangement) that reads and writes SAP today is re-pointed to Integration Suite APIs on S/4HANA (open items, promise to pay), so no CRM or ECC-specific interface is rebuilt. E-mail (shared mailboxes) and chat are native channels. The SEW MyServices portal remains the customer self-service front end; its move-in/out/transfer, budget-bill and payment flows are re-implemented as Integration Suite APIs on S/4 (RFP §3 ‘API-based integration to external web portals’), and a portal request can optionally create a Service Cloud case for CSR follow-up.")

hdr("5.10 Migration from CRM 7.0 and cutover approach", 2)
body("The migration follows the blue-green pattern proven at other utilities that moved from CRM Interaction Center to Service Cloud: run the new system live in production alongside CRM for a validation period, then converge in a short cutover.")
table(["Step", "Content", "Timing (see §12)"], [
    ["1 Data-quality pre-project", "Customer/Vendor Integration (357,078 customers → BP), duplicate and address clean-up (USPS tool), contract account attributes, premise/connection object consistency – done once for S/4 conversion and Service Cloud", "M2–M6"],
    ["2 Process mapping", "Each Interaction Center process mapped to a Service Cloud case type or Hub action using the CIM-CS front-office business process designs as templates (manage business partner, move-in/out, trouble calls, field work requests, bill inquiries, complaints, inbound/outbound requests, self-service, interactions, owner allocation, IVR)", "M3–M6"],
    ["3 Security rebuild", "Roles rebuilt department by department and tested per role holder before parallel run", "M6–M9"],
    ["4 Data migration", "Initial load of BP, contract accounts, premises, PoDs from the converted S/4 system; last 24 months of interaction records transformed to interactions/notes; open activities re-created as cases; older history archived read-only", "M9–M12, delta at cutover"],
    ["5 Parallel run (blue-green)", "Service Cloud live in production for a validator group (10–15 CSRs) for 8–12 weeks while all others stay on CRM; both read the same S/4 backend; real cases handled end to end", "M12–M14"],
    ["6 Training", "Click-by-click self-serve library (WalkMe in-app guidance), 10 weeks before go-live, familiar terminology retained", "M11–M14"],
    ["7 Cutover and decommission", "All agents switched at go-live (M15); CRM 7.0 read-only for 60 days, then decommissioned with archive extract; CRM middleware and BDoc queues stopped at S/4 conversion", "M15–M17"],
], widths=[3.5, 10.0, 3.0], fs=8.5)
doc.add_page_break()

# ================================================================ 6 TRACK B – AMI
hdr("6. Track B – Implementation of the SAP Standard AMI Solution")
hdr("6.1 Position of the standard solution", 2)
body("SAP S/4HANA Utilities integrates advanced metering through the AMI framework: an advanced metering system (AMS) definition, AMI-capable device categories and register groups, and a fixed set of enterprise services for master-data replication, meter reading documents and results, connection-status changes and meter events, exchanged with a meter data unification and synchronisation system (MDUS). At NNWW, Mueller Sentryx is the MDUS: it already collects, validates and stores the hourly interval data and executes valve commands. The RFP’s ‘Implement SAP Meter Data Management’ is therefore delivered as the standard AMI integration of S/4HANA Utilities with Sentryx, plus SAP-side validation, estimation and editing on the daily register reads and events (BRFplus VEE design), rather than as a separate meter-data warehouse in SAP.")
figure(os.path.join(FIG, "fig_ami_flows.png"), "Figure 3 – The standard AMI flows implemented at NNWW (numbering as in the E2E Design and Flows guide; F2/F3 are folded into SMDS).", 17.0)
figure(ARCH_PNG, "Figure 3a – NNWW target AMI architecture from the Enablement Guide (green = live today, amber = enabled by this program, grey = optional).", 16.0)

hdr("6.2 Disposition of the AMI-BR3 custom layer", 2)
table(["Custom capability today", "Standard replacement", "Residual custom (clean-core compliant)"], [
    ["Upload AMI CIS file; CIS sync; Sentryx sync update; meter check; sync meter node", "F1 – SMDS: ISU_AMI_5 trigger table, REAMI_SIMPLEMDSYNC job, UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out + confirmation; EAMISYNC for the initial load", "EN-01 activity stamping BAdI (SMDS Addendum §4b) if Mueller’s Installation API is not upsert-capable; ZAMI_RECON reconciliation report"],
    ["Billing request/response files; ‘AMI file reads’ program", "F4 – SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out for bill-cycle orders; MeterReadingDocumentERPResultBulkCreateRequest_In for daily 06:00 MNRR and bill-cycle results; FEH process MRDOC002", "BAdI ISU_AMI_MR/_2 for identification variants; BRFplus VEE call (EN-05)"],
    ["Get AMI meter status and read details; move-in/out start reads", "F5 – on-demand read request/confirmation; F7 – device status query", "None (order-driven standard)"],
    ["Send SOs/3rd-party SOs to Sentryx; get SO status; update disconnection document to 99; create reconnection order; mass disconnection tool; exception handling tool", "F6 – disconnection document (EC85/EC86) with AMI processing: order status 26 ‘Remote disconnection requested’ / 27 ‘Executed’, SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out (category 1 = disconnection, 2 = reconnection) and Confirmation_In; EAMIDISCSEND01, EAMIDISCMON01, EAMIDISCRESCH01; dunning activity creates document + order", "BAdI ISU_AMI_MANUAL_DISCONNECT for policy guards (moratorium calendar, medical flag, second approver above threshold – EN-07); HRSD/JCSA/York third-party cut-off file intake remains a thin inbound flow creating disconnection documents with third-party reason"],
    ["Meter alerts/events file; process AMI meter events and create orders", "F8 – UtilitiesSmartMeterEventERPBulkCreateRequest_In → table ZEDM_VEE_EVENT → BRFplus ZEDM_VEE_EVENT (E01–E14) → BPEM ZEDME_* → Service Cloud case / Clevest order", "Z table and BRFplus rules per EDM VEE design (custom by design, released extension points only)"],
    ["Mass service order creation for AMI meter exchanges; AMI measuring points; portion/MRU route sequence to Sentryx", "Partly standard: meter exchange via device replacement + SMDS; route sequence not needed once reads are order-less by device/PoD", "Thin S/4 report for exchange campaigns (ABAP Cloud rules), if still required after fit-to-standard"],
], widths=[4.6, 7.2, 4.7], fs=8)

hdr("6.3 SAP configuration baseline (verified against SAP Standard Material and Enablement Guide)", 2)
table(["Area", "Configuration"], [
    ["Business functions (SFW5)", "ISU_UTIL_1 (active today), ISU_AMI_1 (meter reading document services), ISU_AMI_2 (meter reading result services), ISU_AMI_5 with switch ISU_AMI_5_SMDS (simplified master data synchronisation); further ISU_AMI_* functions activated only if a required service depends on them – activation is irreversible: sandbox first, billing regression, then DEV → QA → PRD"],
    ["Advanced metering system", "IMG → Advanced Metering Infrastructure: define AMS SENTRYX; assign to division water; communication profile and default processing variants; AMI capability groups WATER_RDM (read + remote disconnect), WATER_RD (read only), WATER_CELL (cellular) assigned to device categories"],
    ["Master data readiness", "Flag RDM device categories as AMS-capable; align register groups to Sentryx channels (GAL unit, dial count = DecimalValuePrecision); generate PoD external IDs for all service points; identifier crosswalk (SAP device number, serial, installation, PoD × Sentryx meter ID, endpoint ID, service point) built from a joint extract – every non-match is a Phase-2 finding"],
    ["Enterprise services", "SOAMANAGER/SPROXY: activate inbound proxies (meter reading results, connection-status confirmation, device replication confirmation, endpoint registered notification, meter events); logical ports for outbound services toward Integration Suite; Forward Error Handling (ISU_SE_FEH_EXCEPTION) for reads and device confirmations (EN-02)"],
    ["Disconnection", "Disconnection reasons and activity types for dunning, customer request, third-party (HRSD/JCSA/York) and move-out; AMI processing enabled on the disconnection order types; order status 26/27 in EAMIDISCMON01; rescheduling rules (EAMIDISCRESCH01); confirmation codes 10/20 mapped from Sentryx results"],
    ["VEE and events", "BRFplus application ZEDM_VEE with functions ZEDM_VEE_VALIDATE_MR (R01–R16) and ZEDM_VEE_EVENT (E01–E14); read statuses Z0–Z7 on EABL append (CI_EABL / ZAEABL_VEE); tables ZEDM_VEE_EVENT, EVTCFG, DEVSTATE, DEVFLAG, STORMLOG; BPEM categories ZEDMR_*, ZEDME_* with SLA and role assignment"],
    ["Authorisations", "E_MR_DOC* for read flows; E_AMI_SMDS for SMDS; device install/removal for sync; disconnection release restricted (mass release by supervisor role)"],
    ["Jobs", "REAMI_SIMPLEMDSYNC every 15 minutes; 06:00 MNRR upload and VEE; bill-cycle order creation per portion; 06:00 event batch; EAMIDISCSEND01 by dunning run; ZAMI_RECON nightly"],
], widths=[3.4, 13.1], fs=8.5)

hdr("6.4 Meter reading design (flow F4/F5) and the 06:00 timing model", 2)
for t in [
    "Daily: Sentryx exports the midnight register read (MNRR) for all meters; the reads iFlow splits the export into bulk result messages (5–10k per message), maps to MeterReadingDocumentERPResultBulkCreateRequest_In with order-less identification by device/PoD, and posts by 06:00. S/4 creates the meter reading results on EABL; the VEE decision service sets the status (plausible, estimated, hold) and raises BPEM cases ZEDMR_* for exceptions.",
    "Bill-cycle: S/4 creates meter reading orders per portion (order-driven identification) and sends SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out; the results arrive with the next MNRR. Billing runs on plausible reads only; estimation follows the VEE rules rather than Sentryx estimates.",
    "On-demand: from Service Cloud (ami_ping / meter read request) or from a move document, S/4 creates a single meter reading order with the AMI flag; the on-demand iFlow calls Sentryx, correlates the reply and returns the result within the configured timeout; timeouts map to ‘no result’ and the order stays open for the next MNRR or a field read.",
    "Hourly interval data is not loaded into S/4HANA EDM profiles (no EDM profile allocation, no EAMIPROFSYNC). Analysis of hourly data stays in Sentryx (mashup) and, when the analytics platform is adopted, in SAP Datasphere via a nightly Sentryx export (deferred, D17).",
]:
    bullet(t)

hdr("6.5 Remote disconnection and reconnection design (flow F6)", 2)
body("All valve commands originate from an S/4 disconnection document; there is no direct Service Cloud-to-Sentryx or Clevest-to-Sentryx command path. Sources of disconnection documents: dunning activity (non-payment), customer request from Service Cloud (Z_DISC_RECON), move-out/move-in, and third-party cut-off lists from HRSD, JCSA and York County. The lifecycle:")
numbered(" Disconnection document created (status 1) with disconnection order; if the device category is AMS-capable with WATER_RDM capability, the order is flagged for remote execution.", bold_lead="Create.")
numbered(" EAMIDISCSEND01 (dunning-created) or immediate release (CSR request) sends SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out with category code 1 (disconnection) or 2 (reconnection); order status 26 ‘Remote disconnection requested’. Guards (BAdI ISU_AMI_MANUAL_DISCONNECT): moratorium calendar, medical/critical-customer flag, weather feed (existing regulatory rule), daily volume cap, second approver above threshold.", bold_lead="Send.")
numbered(" The valve iFlow calls the Sentryx command API, waits for the asynchronous result, and posts the Confirmation_In with confirmation code 10 (success) or 20 (failure) plus the read; S/4 sets order status 27 ‘Executed’ and document status 20/21/22/99 accordingly. A timeout produces UNKNOWN – the status iFlow (F7) queries the device before any retry; no outcome is invented.", bold_lead="Confirm.")
numbered(" Failure or safety rejection: EAMIDISCRESCH01 reschedules or converts to a field order for Clevest; the case in Service Cloud shows the outcome from disconn_doc; HRSD/JCSA/York receive status through their outbound flows.", bold_lead="Handle exceptions.")
numbered(" Reconnection on full payment: the existing business rule (automatic reconnection after payment) is preserved by the dunning/payment integration creating the reconnection order on the disconnection document; sent with category 2.", bold_lead="Reconnect.")

hdr("6.6 Meter events, leak detection and alerts (flow F8)", 2)
body("Sentryx alarms and events (leak/continuous flow, reverse flow, no flow, tamper, low battery, communication loss, valve state changes) are received once per day at 06:00 in bulk through UtilitiesSmartMeterEventERPBulkCreateRequest_In. They are persisted in ZEDM_VEE_EVENT with alert columns, evaluated by the BRFplus event rules (E01–E14: severity, de-duplication, persistence thresholds, storm-mode suppression via STORMLOG, customer-contact required, field-visit required) and produce: a BPEM case ZEDME_* for the metering team, a Service Cloud case Z_HIGH_BILL or Z_AMI_EVENT when customer contact is needed (proactive leak notification, possibly via SEW/e-mail), or an S/4 service order to Clevest when a field visit is needed. History for analytics remains in Sentryx; a CDS view on ZEDM_VEE_EVENT feeds the Confluence KPI extracts today and Datasphere later.")

hdr("6.7 Move-in and move-out with AMI", 2)
body("A Service Cloud move-in posts the S/4 move-in; the BRFplus determination (§5.6) decides remote vs field. Remote: S/4 creates a reconnection-type disconnection document for the move-in date and a move-in meter reading order; F6 opens the valve and F5/F4 returns the read; the custom ‘Move-In requests’ API pair is retired. Remote move-out: final read via F5 on the move-out date and valve close via F6 per policy (immediately or after a grace period); the custom ‘Move-Out requests’ API pair is retired. Field variants and hydrant meters continue through Clevest orders.")

hdr("6.8 Third-party jurisdictions (HRSD, James City County, York County)", 2)
body("The existing outbound data feeds (business partner, demographics, sub-meter, consumption adjustments to HRSD; usage and meter details to JCSA) move to Integration Suite unchanged in content. Inbound cut-off requests (HRSD file, JCSA API) create third-party disconnection documents in S/4 and are executed remotely through F6 where the meter has a valve; the outbound status updates are driven by the disconnection-document status change rather than by custom polling. This replaces four HRSD-specific custom tools.")

hdr("6.9 Analytics position", 2)
body("Phase 1–2 uses Sentryx reports for network and interval analytics, S/4HANA CDS views and embedded analytics for reads, events, commands and BPEM (replacing the ‘SAP to Confluence customer metrics’ extract with a CDS-based extract), and Service Cloud analytics for cases and interactions. SAP Datasphere or SAP Business Data Cloud as the consolidated analytics platform (interval history, DMA balances, non-revenue water) is deferred to a later phase (decision D17) and is not required for billing accuracy.")

hdr("6.10 Operations and monitoring", 2)
table(["Concern", "Design"], [
    ["Master-data drift", "SMDS confirmations reconciled per run; nightly ZAMI_RECON compares S/4 devices/PoDs with Sentryx (crosswalk) and raises BPEM for mismatches"],
    ["Read completeness", "Reads iFlow reports received vs expected per day (133,500); missing reads after 06:00 create BPEM ZEDMR_MISSING and trigger a second pull at 09:00; two clean billing cycles before retiring the file path"],
    ["Command monitoring", "EAMIDISCMON01 for order status 26/27; Integration Suite message monitoring for the valve iFlow; optional AMI Message Cockpit (adoption guide) from wave 2; emergency stop in API Management"],
    ["Certificates and keys (RFP §8)", "Sentryx client certificate and API keys held in Integration Suite keystore/security material; API Management policy checks certificate validity and rotates from the Mueller-provided source with alerting 7 days before expiry; no certificate logic in ABAP"],
    ["Error handling", "Forward Error Handling in S/4 for inbound bulk messages (post-processing instead of rejection); Cloud Integration retry with exponential back-off and dead-letter queue; alerts to the support desk (24×7 for critical integrations)"],
    ["Storm / mass events", "Storm-mode flag (STORMLOG) suppresses event-driven cases and defers non-urgent commands; Service Cloud mass-event messaging on the Hub header"],
], widths=[3.6, 12.9], fs=8.5)
doc.add_page_break()

# ================================================================ 7 DATA MODEL
hdr("7. Data Model and Ownership")
table(["Object", "System of record", "Service Cloud", "Sentryx", "Integration key"], [
    ["Business partner / contact", "S/4HANA (BUT000)", "Replicated (Account/Individual Customer)", "Account reference (name only)", "BP number; SCv2 external ID"],
    ["Contract account", "S/4HANA (FKKVKP)", "Replicated (Contract Account)", "accountRef (billing account)", "VKONT"],
    ["Contract / installation", "S/4HANA (EVER/EANL)", "Federated", "—", "Contract, installation number"],
    ["Connection object / premise", "S/4HANA (EHAUISU/EVBS)", "Replicated (Premise)", "Service point address", "Premise, connection object"],
    ["Point of delivery", "S/4HANA (EUITRANS)", "Replicated (PoD)", "servicePointRef ↔ PoD external ID", "EXT_UI"],
    ["Device (meter) and registers", "S/4HANA (EQUI/EGERH/ETDZ)", "Federated (device card)", "Meter ID, endpoint ID (Mi.Net node)", "Serial number (join key); crosswalk in Integration Suite Data Store"],
    ["Register reads (daily MNRR, bill-cycle, on-demand)", "S/4HANA (EABL + ZAEABL_VEE status)", "Federated", "Interval and register history", "Meter reading document ID; Sentryx read ID"],
    ["Hourly interval data", "Sentryx", "Mashup link", "Stored", "—"],
    ["Disconnection document / order", "S/4HANA (EDISCDOC/EDISCACT)", "Federated (disconn_doc)", "Command ID, execution log", "Document + activity; command correlation ID"],
    ["Meter events / alerts", "S/4HANA ZEDM_VEE_EVENT (validated) / Sentryx (raw)", "Case (when customer-relevant)", "Raw alarms", "Event ID; meter ID"],
    ["BPEM case", "S/4HANA", "Federated (bpem); case created when contact needed", "—", "Case number"],
    ["Interaction, case, activity", "Service Cloud", "Owned", "—", "Case ID (stored on S/4 documents as reference where needed)"],
    ["Service order / notification", "S/4HANA (PM/CS)", "Federated status", "—", "Order number; Clevest work order"],
], widths=[3.4, 3.3, 3.2, 3.0, 3.6], fs=8)
doc.add_page_break()

# ================================================================ 8 INTEGRATION INVENTORY (landscape)
landscape(True)
hdr("8. Integration Architecture and Interface Inventory")
hdr("8.1 Integration Suite set-up", 2)
for t in [
    "Three Integration Suite tenants (DEV, QA, PRD) per the BoM, each with Cloud Integration, API Management and Integration Advisor; Cloud Connector pairs in the RISE landscape; transport via Cloud Transport Management.",
    "SAP prepackaged content for Service Cloud ↔ S/4 Utilities is copied and configured only; custom iFlows follow the canonical AMI model (MeterMasterData, MeterReadResult, ServiceCommand, ServiceCommandResult, MeterEvent) from the E2E Design so that Sentryx API changes touch adapter mappings only.",
    "Message volume estimate: 51 blocks × 10k messages/month licensed; daily reads batched 5–10k per message keep AMI volume at roughly 1–2k messages/day; Service Cloud synchronous calls are not metered as integration messages when routed directly – confirmed in licensing review (TBC).",
    "Security: OAuth2/client certificates for Sentryx and SEW; principal propagation for Service Cloud → S/4; keystore-managed certificates with expiry alerts; IP allow-listing for counterparties; audit log retention 90 days in Cloud Integration plus S/4 application logs.",
]:
    bullet(t)
hdr("8.2 Interface inventory – current (Attachment A) → target", 2)
table(["Counterparty", "Current interfaces (Attachment A)", "Current mechanism", "Target on Integration Suite", "Disposition"], [
    ["Service Cloud V2", "— (CRM middleware BDocs today)", "CRM middleware", "SAP prepackaged Utilities integration packages (master data, contract account, premise) + isu_c4c_v2_* synchronous services", "New; CRM middleware retired"],
    ["Mueller Sentryx", "Disconnections, reconnections, move-in, move-out (4 API pairs); billing request/response files; CIS sync; Sentryx sync update; meter alerts/events file (9)", "Custom API programs + SFTP", "F1 SMDS replication, F4 reads, F5 on-demand, F6 valve commands, F7 status, F8 events (6 flows, 11 iFlows)", "Replaced by standard AMI services"],
    ["Clevest", "Service orders out/in; water-quality notifications out/in (4)", "RFC", "Same content; RFC adapter → Cloud Integration (or retained direct RFC until Clevest roadmap decision)", "Retained, re-platformed"],
    ["SEW", "CC payments, ACH payments, refunds, IVR payments, POS payments, portal move-in/out/transfer, budget bill, PDF bills/dunning, customer sync, bill notification, payment activity (12)", "Custom APIs/files via PI", "REST/OData APIs on Integration Suite calling S/4 (FI-CA payments, move services, budget billing); PDF push via SFTP adapter or API", "Retained, re-platformed (RFP §3)"],
    ["HRSD", "BP, demographics, sub-meter, consumption adjustment; disconnections/reconnections in/out (8)", "Files + API", "Outbound CDS-based extracts; inbound cut-offs create third-party disconnection documents; status from document lifecycle", "Retained, simplified"],
    ["JCSA (James City County)", "Usage details, meter details (2)", "Files", "Scheduled extracts via SFTP adapter", "Retained"],
    ["Datamatx", "Bill file, dunning letters, correspondence letters (3)", "Spool merge + SFTP", "S/4 print output (Adobe forms) → Cloud Integration SFTP adapter; spool-merge report retired if Datamatx accepts per-document XML", "Retained"],
    ["PromisePay", "Customer details, past-due balances, payments, plan details (4)", "Files", "APIs/files on Integration Suite; plan details set dunning locks in S/4; balance sharing improved (Attachment A wish)", "Retained, improved"],
    ["Bank of America", "ACH/direct debit out; returns in (2)", "Manual upload", "Automated SFTP adapter flows", "Retained, automated"],
    ["City Finance (MUNIS)", "Refunds file; debt set-off (2)", "Files via City IT", "SFTP adapter flows", "Retained"],
    ["Cityworks / Public Works / CDFC", "Customer info, billing info, NSI work orders, repair closures, work-order validation, BOM assets, solid waste info (7+4)", "RFC/files", "Same content on Integration Suite; solid-waste billing feed retained", "Retained"],
    ["GIS", "Nightly sync, TMD update, NSI updates (3)", "Files", "Retained on Integration Suite", "Retained"],
    ["AME (fleet)", "Work-order validation, material details (2)", "RFC", "Retained (direct RFC or Integration Suite)", "Retained"],
    ["USPS, US Weather Service", "Address updates; weather feed for dunning (2)", "Files/API", "Retained; weather feed also read by the F6 guard", "Retained"],
    ["New phone system / IVR", "IVR account info, payment arrangements (new)", "TBD", "CTI widget in Service Cloud; IVR self-service APIs on Integration Suite", "New"],
    ["Confluence KPIs", "Customer metrics extract (1)", "Custom report", "CDS-based extract; later Datasphere", "Retained, simplified"],
], widths=[3.2, 6.5, 2.8, 8.0, 3.5], fs=7.5)
hdr("8.3 Interface build sequence", 2)
body("Build order follows dependency and risk: Service Cloud prepackaged content (needed for the parallel run) → SEW and payments (customer-facing continuity) → Sentryx F1 master data → F4 reads (parallel run) → HRSD/JCSA/Datamatx/PromisePay/BoA/MUNIS re-platforming → F8 events → F5 on-demand → F6 valve commands last. Each PI interface is dual-run for one cycle before the PI route is switched off.")
hdr("8.4 Support model for integrations", 2)
body("Level 1 monitors Integration Suite dashboards and S/4 FEH/EAMIMON01 queues; Level 2 (functional/integration) owns reprocessing and BPEM; Level 3 (development) owns iFlow and BRFplus changes. Critical flows (payments, valve commands, daily reads) carry 24×7 alerting with defined notification protocols to NNWW IT (RFP §8 ‘System Monitoring’). Certificate expiry, API contract changes from Mueller and SEW release changes are tracked as standing change items.")
landscape(False)

# ================================================================ 9 SECURITY
hdr("9. Security and Compliance")
for lead, t in [
    ("Roles and authorisations. ", "S/4HANA roles rebuilt from business roles (not copied from ECC), with SoD rules for postings, approvals, mass disconnection release and configuration; Service Cloud business roles aligned one-to-one; Integration Suite roles separate design from operations."),
    ("Identity. ", "SAP Cloud Identity Services with Entra ID federation, MFA enforced through the City IdP; principal propagation for Service Cloud and Work Zone to S/4; technical users for Sentryx, SEW and counterparties with certificate authentication."),
    ("Data protection. ", "Encryption in transit (TLS 1.2+) and at rest (RISE, Service Cloud, Integration Suite); payment card data never enters SAP (SEW gateway, tokenised references); PII in Service Cloud limited to identifying data; retention and purge for interactions, cases and integration logs; ILM in S/4 for archived move-ins and FI-CA documents (existing archiving objects continue)."),
    ("Security reviews. ", "Custom iFlows, BRFplus rules and the few ABAP extensions reviewed against SAP secure-development guidance; penetration test of the external APIs (SEW, IVR, Sentryx endpoints exposed through API Management) before go-live; SOC 2 reports from SAP (RISE, Service Cloud, BTP) provided for the City’s compliance file."),
    ("Regulatory. ", "Water-sector requirements retained: weather-based dunning rule, moratorium handling, LCRR and backflow record keeping, public-records retention; NIST CSF alignment for the integration platform; audit trail of every remote valve command (who requested, which rule allowed, what Sentryx returned)."),
]:
    bullet(t, bold_lead=lead)

# ================================================================ 10 CLEAN CORE
hdr("10. Clean Core Metric and RICEFW Rationalisation")
body("Attachment A §2 asks for a clean-core metric and a disposition of every RICEFW element. For the two tracks in this document the proposal is:")
table(["Area", "Objects today (approx.)", "Retire", "Replace by standard", "Re-platform (BTP / released extension)", "Retain thin"], [
    ["CRM-related reports, tools and IC enhancements", "35", "20", "12", "2 (Integration Suite flows)", "1"],
    ["CRM middleware and replication tooling", "7", "7", "—", "—", "—"],
    ["AMI-BR3 tools and Sentryx interfaces", "30 tools + 9 interfaces", "18", "14 (standard AMI services and transactions)", "11 iFlows + 2 BAdIs + BRFplus", "3 (meter exchange campaign, route sequence if kept, recon report)"],
    ["PI 7.5 interfaces (all counterparties)", "≈60", "≈8 (obsolete)", "—", "≈52 iFlows on Integration Suite", "—"],
], widths=[4.4, 2.8, 1.6, 2.6, 3.2, 1.9], fs=8)
body("Proposed program-level metric: (a) zero modifications to SAP standard objects in the target S/4 system (Readiness Check baseline: 491), (b) at least 60 % reduction of the custom object count in the customer-service and AMI functional areas, (c) 100 % of new extensions on released APIs/BAdIs, BRFplus or BTP, tracked in the Custom Code Rationalisation Plan and measured with ATC clean-core checks and the SAP Readiness Check for upgrades after go-live.")

# ================================================================ 11 MIGRATION & CUTOVER
hdr("11. Data Migration and Cutover")
table(["Workstream", "Approach"], [
    ["S/4 core", "System conversion of PU1 (or selective data transition per S-4) with CVI, custom code adaptation (53 tasks identified), archiving to reduce the 941 GiB footprint, three mock conversions, and IS-U billing regression on converted data"],
    ["Service Cloud", "Initial load after conversion: contract accounts (FI-CA replication set-up), technical master data (connection object, premise, PoD relationship), business partners and relationships; interaction history (24 months) via Integration Suite; validation reports comparing counts and samples; delta load at cutover"],
    ["AMI master data", "Identifier crosswalk from joint SAP × Sentryx extract, mismatch remediation, PoD external ID generation, EAMISYNC initial load in 5–10k-device waves with confirmation reconciliation (Enablement Guide Phase 2)"],
    ["Reads and events history", "No migration: register reads already in EABL move with the conversion; interval history stays in Sentryx; event history starts fresh in ZEDM_VEE_EVENT (Sentryx retains the past)"],
    ["Cutover", "Single production go-live for S/4 + Service Cloud + Integration Suite at M15 preceded by two mock cutovers; AMI flows already live in waves (reads in parallel from M9, events M11, on-demand M12, valve commands M13–M14 on pilot meters, full release after go-live governance sign-off); PI switched off per interface; CRM read-only 60 days"],
    ["Business continuity", "Dual-run of reads (file path vs standard service) for two billing cycles; dunning-driven mass disconnections capped during the first month of remote execution; Clevest fallback for any failed command; Fiori fallback apps for the front office"],
], widths=[3.2, 13.3], fs=8.5)

# ================================================================ 12 ROADMAP
hdr("12. Roadmap and Effort Frame")
figure(os.path.join(FIG, "fig_roadmap.png"), "Figure 4 – Program roadmap aligned to the RFP’s 12–15 month delivery window.", 17.0)
table(["Phase", "Months", "Track A – Service Cloud", "Track B – AMI", "Exit criteria"], [
    ["Mobilise and transition", "M1–M2", "Team, governance, transition from incumbent, tenant provisioning", "Mueller API contract request (D-4), joint extract for crosswalk", "Charter, RACI, environments"],
    ["Phase 0 – fit-to-standard", "M1–M3", "Process mapping workshops (CIM-CS templates), case catalogue, S-1…S-3 confirmed, RICEFW disposition", "Decisions D-1…D-6, VEE rule sign-off, AMI-BR3 disposition", "Approved design and rationalisation plan"],
    ["Foundation", "M3–M7", "Tenant, IdP, roles, Customer Hub, prepackaged integration in DEV/QA, extension fields", "SFW5 activation in sandbox, AMS SENTRYX, service activation, FEH; crosswalk build", "Test device round-trips; Hub shows converted data"],
    ["Build and integrate", "M6–M11", "Case types and flows, CTI widget, SEW/IVR APIs, migration jobs, Work Zone", "SMDS initial load waves, reads iFlow, events, on-demand, valve iFlows against stub then Mueller sandbox", "SIT cycles 1–2 passed"],
    ["Parallel runs", "M9–M14", "Blue-green validator group live in production", "Reads dual-run two billing cycles; events; on-demand; pilot valve commands", "Billing results identical; command KPIs met"],
    ["Cutover and go-live", "M15", "All agents on Service Cloud; CRM read-only", "Legacy read path retired; dunning-driven remote execution capped, then released", "Go-live report"],
    ["Hypercare", "M16–M21", "Stabilisation, adoption metrics, CRM/PI decommission", "Command governance review, cockpit adoption", "Transition to steady-state support"],
], widths=[2.8, 1.6, 4.6, 4.6, 2.9], fs=8)
body("Effort frame (consultant/developer days, excluding the S/4 conversion itself): Service Cloud configuration and integration 180–240; migration and training 60–90; AMI enablement, master-data readiness and BTP flows 120–170 (Enablement Guide §8) plus VEE/BPEM 40–60; Integration Suite re-platforming of the remaining counterparties 120–160; testing and cutover support 90–120. Elapsed time is dominated by the parallel runs, not by build.")

# ================================================================ 13 RISKS
hdr("13. Risks, Assumptions and Open Items")
hdr("13.1 Key risks", 2)
table(["Risk", "Impact", "Mitigation"], [
    ["CVI and data quality delay the conversion and therefore the Service Cloud initial load", "Schedule", "Data-quality pre-project from M2; Service Cloud loads only from converted data; mock loads"],
    ["Mueller API contract (endpoints, auth, schemas) arrives late", "AMI schedule", "Formal request at M1; canonical model isolates mappings; stub Sentryx for build and SIT"],
    ["Business-function activation is irreversible", "Core stability", "Sandbox activation and billing regression before transport"],
    ["Front-office adoption resistance", "Service levels", "Change leaders per department, 10-week training with in-app guidance, familiar terminology, blue-green run"],
    ["Valve command governance immature at go-live", "Customer harm / compliance", "Commands last; moratorium calendar, second approver and caps agreed with compliance before wave 5; audit trail"],
    ["Service Cloud availability ceiling", "Contact-center continuity", "Fiori fallback apps; keep payments and emergency processes executable in S/4"],
    ["Integration message volume exceeds licensed blocks", "Cost", "Batching of reads/events; volume review in Phase 0; Event Mesh not required"],
], widths=[5.5, 3.0, 8.0], fs=8.5)
hdr("13.2 Assumptions", 2)
for t in [
    "S/4HANA Cloud Private Edition 2025 on RISE (SOW target; above the IS-UT 808 FPS1 minimum) so that the current Service Cloud utilities services and SMDS are available.",
    "The Utilities add-on for Service Cloud Version 2 is licensed for all 50 named users and covers the move, financial, collections and AMI services listed.",
    "Mueller provides Installation, reads, command, status and events APIs (or exports) under the existing Sentryx contract; API certificates can be sourced programmatically.",
    "Clevest remains the field mobile solution for the program duration (an SAP Field Service Management evaluation is out of scope here).",
    "SEW remains the customer portal and payments gateway; SEW supports API-based integration to S/4 through Integration Suite.",
]:
    bullet(t)
hdr("13.3 Open items for the discovery workshops", 2)
table(["#", "Question", "Owner", "Needed by"], [
    ["O-1", "Actual use of CRM Marketing and Sales (campaigns, leads) – confirm out of scope or map to Emarsys/S/4", "NNWW Customer Service", "Phase 0"],
    ["O-2", "Interaction-record retention: 24 months in Service Cloud plus archive, or longer?", "NNWW Records / Legal", "Phase 0"],
    ["O-3", "New phone system / IVR vendor and CTI widget availability", "NNWW IT", "M3"],
    ["O-4", "Sentryx Installation API upsert capability (decides EN-01 activity stamp)", "Mueller", "M3"],
    ["O-5", "Move-out valve-close policy (immediate vs deferred) and moratorium calendar rules", "NNWW Operations / Compliance", "Phase 0"],
    ["O-6", "HRSD, JCSA and York cut-off file/API formats and SLAs", "Counterparties", "M4"],
    ["O-7", "Backflow and LCRR tracking: S/4 device/PM design vs Service Cloud case-only", "NNWW Engineering", "Phase 0"],
    ["O-8", "Datamatx acceptance of per-document output (retire spool-merge report)", "Datamatx", "M5"],
    ["O-9", "Conversion vs selective data transition decision after archiving analysis", "Program", "Phase 0"],
    ["O-10", "Integration message volume and licensing treatment of synchronous Service Cloud calls", "SAP account team", "Phase 0"],
], widths=[1.2, 9.3, 3.6, 2.4], fs=8.5)
doc.add_page_break()

# ================================================================ APPENDICES
hdr("Appendix A – Service Cloud Version 2 utilities services used (S/4HANA inbound, SAP guide §3.2.2.2)")
table(["Process area", "isu_c4c_v2_* service definitions"], [
    ["Master data and search", "premise_service, premise_bp, bp_data, object_search, object_address_get, util_mdt_ca_crt, mdt_ca_crt, ca_details, ca_overview, bank_master, bank_data, rate_category, contracts_get, device"],
    ["Move processes", "move_in, move_in_mdt, move_out, move, transfer_sec"],
    ["Metering and AMI", "meter_read, consumption, ami_ping, alerts"],
    ["Billing", "invoices, bill_document, bill_amount, budget_bill_plan, financial_amount, financial_doc"],
    ["Payments and plans", "payments, manual_posting, open_items, open_item_graph, promise_to_pay, installment_plan, payment_plan, ca_payment_data, otp_create, bp_security_dep, returns, write_off"],
    ["Collections", "dunning, collections, locks, disconn_doc"],
    ["Exceptions and history", "bpem, corresp_hist_get"],
], widths=[4.0, 12.5], fs=8.5)
body("Outbound from S/4HANA: UtilitiesPremiseConnectionObjectReplicateRequest_Out, ContractAccountBulkReplicateRequest_Out, UtilitiesPointOfDeliveryReplicateRequest_Out, UtilitiesPremisePointOfDeliveryRelationshipReplicateRequest_Out; business partner replication through the master data integration content.", size=9.5)

hdr("Appendix B – SAP AMI enterprise services used (AMI Services reference)")
table(["Flow", "Service (direction from S/4HANA)", "S/4 proxy / FEH"], [
    ["F1 Master data", "UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out / …ReplicationBulkConfirmation_In; UtilitiesDeviceERPSmartMeterCancellationBulkRequest_Out (retire); UtilitiesDeviceERPSmartMeterRegisteredNotification_In", "ISU_DEVICESMREPLBLKCO (UDEV002), ISU_DEVICESMREGEDNO"],
    ["F4 Reads", "SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out; MeterReadingDocumentERPResultBulkCreateRequest_In / …ChangeRequest_In", "ISU_MRDRESULTCRTBLKRQ (MRDOC002)"],
    ["F5 On-demand", "SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out (single, AMI flag) with result via F4 service", "as F4"],
    ["F6 Valve", "SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out (category 1 disconnection / 2 reconnection); SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateConfirmation_In", "ISU_CONNSTSREQSMCRTCO"],
    ["F7 Status", "Device status query (standard request/confirmation pair)", "—"],
    ["F8 Events", "UtilitiesSmartMeterEventERPBulkCreateRequest_In", "event inbound proxy → ZEDM_VEE_EVENT"],
], widths=[2.6, 9.5, 4.4], fs=8.5)

hdr("Appendix C – Source references")
table(["Source", "Used for"], [
    ["RFP #26-2778-1108 Consulting Services, SAP System Integration (Addendum #3 revision)", "Scope of work, timeline, evaluation, post-go-live expectations"],
    ["Attachment A – Current System Landscape & Projected Future System Landscape (61 pages)", "Landscape, interfaces, workflows, enhancements, reports, forms; future-state requirements"],
    ["Attachment B – SAP Readiness Check for SAP S/4HANA (PU1, 25 July 2025)", "Business functions, custom code, integration counts, CVI, sizing"],
    ["NNWW SAP Bill of Materials (30 December 2025)", "Licensed components"],
    ["SAP: SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA (2026-04-09); Solution Guide for SAP Service Cloud Version 2; Service Cloud onboarding guide; SAP Notes 3253818, 3502558, 3531297", "Track A integration and configuration"],
    ["SAP: AMI Services; AMI Use Cases S/4HANA; MDUS Implementation Guide; Business Functions for S/4HANA Utilities; AMI disconnection/reconnection (dunning) documentation; Disconnect documents deep dive", "Track B standard framework"],
    ["NNWW solution-design folder: E2E Integration Design v1.4, Enablement Guide v1.2, SMDS Design v1.5, Flows & Data Structures v1.0, Cockpit Adoption Guide, Data Model v1.0, Reduced-Scope Delta v1.0", "AMI flows, decisions, enhancement inventory EN-01…EN-10"],
    ["EDM VEE Detailed Design v1.1, BRFplus / BPEM / register-read / meter-event cookbooks", "VEE rules, statuses, tables, BPEM categories"],
    ["Service Cloud reference material: SCv2 Enterprise Blueprint, CRM-to-Service-Cloud Migration Playbook, Integrated Service Order Management design (SCv2–S/4HU–FSM), CIM-CS front-office business process designs, front-office process hierarchy L1–L4 (SCv2)", "Case design, migration pattern, move/order determination, process mapping templates"],
    ["ZAMI_SMART S/4HANA design document", "Pattern for replacing custom AMI device tools with standard migration cockpit and AMI services"],
], widths=[8.5, 8.0], fs=8.5)

hdr("Appendix D – Glossary")
table(["Term", "Meaning"], [
    ["AMI / AMS / MDUS", "Advanced metering infrastructure; advanced metering system (SAP definition of the head-end, here SENTRYX); meter data unification and synchronisation system (SAP term for the external MDM, here Sentryx)"],
    ["BPEM", "Business Process Exception Management – S/4HANA Utilities case handling for exceptions"],
    ["BRFplus", "Business Rule Framework plus – decision services used for VEE, events and order determination"],
    ["CVI", "Customer/Vendor Integration – conversion of customers/vendors to business partners, mandatory for S/4HANA"],
    ["FEH", "Forward Error Handling for inbound enterprise services"],
    ["IC WebClient", "SAP CRM 7.0 Interaction Center web user interface"],
    ["MNRR", "Midnight register read – the daily register value delivered to SAP at 06:00"],
    ["PoD", "Point of delivery – the SAP object identifying a metered service point; external ID shared with Sentryx"],
    ["SMDS", "Simplified Master Data Synchronization (business function ISU_AMI_5)"],
    ["SCv2", "SAP Service Cloud Version 2 (with Utilities add-on)"],
    ["VEE", "Validation, estimation and editing of meter data"],
], widths=[3.5, 13.0], fs=8.5)

# footer with page numbers
for s in doc.sections[1:]:
    s.footer.is_linked_to_previous = True
for s in doc.sections[:1]:
    f = s.footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = f.add_run("NNWW Solution Document – SCv2 CRM Replacement and SAP Standard AMI Solution v1.0  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
    fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)

doc.save(OUT)
print("written", OUT)
