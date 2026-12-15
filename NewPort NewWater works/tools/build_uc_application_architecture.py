# -*- coding: utf-8 -*-
"""Utility Client – Application Architecture, AS-IS and TO-BE (whole landscape, all integrations).

Template structure (section layout only) from the application-architecture template the user supplied.
Sources, read at run time:
  RFP/Current_System_Landscape_and_Projected_Future_Landscape.pdf + RFP/attA_items.json  -> AS-IS landscape, modules, 69 interfaces, RICEFW counts
  Solution Design (SCv2) v1.1 -> TO-BE components, principles, interface dispositions and targets, integration patterns, risks
  AMI Solution Design v1.0 + Sentryx current-state / standard-mapping document -> AMI AS-IS vs TO-BE, architecture decisions
Client name -> "Utility Client" (name only).

Usage: python build_uc_application_architecture.py
"""
import os, re, sys, json, datetime, collections
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docx
from nnww_docx_style import BrandedDoc
import nnww_client_alias as CA
import nnww_enrich as EN
import nnww_zoom_questions as ZQ
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.shared import Inches

ROOT = os.path.dirname(HERE)
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
AMI = os.path.join(ROOT, "Solution Design", "AMi Solution", "AMI Delivery")
RFP = os.path.join(ROOT, "RFP")
OUTDIR = os.path.join(ROOT, "Solution Design", "Application Architecture")
FIG = os.path.join(OUTDIR, "figures")
OUT = os.path.join(OUTDIR, "Utility_Client_Application_Architecture_AS-IS_TO-BE_v1.3.docx")
VER, DATE = "v1.3", datetime.date.today().strftime("%d %B %Y")
os.makedirs(FIG, exist_ok=True)


def neutral(t):
    """Client name out of source text (the alias step catches NNWW; RFP prose also says 'Waterworks')."""
    return re.sub(r"\bNewport News Waterworks\b|\bWaterworks\b", "Utility Client", str(t))


# ---------------------------------------------------------------- read Word sources (tables + paragraphs by heading)
def read_doc(path):
    d = docx.Document(path)
    tables, text, cur = collections.defaultdict(list), collections.defaultdict(list), ""
    for el in d.element.body.iterchildren():
        tag = el.tag.split("}")[1]
        if tag == "p":
            p = docx.text.paragraph.Paragraph(el, d)
            if p.style.name.startswith("Heading"):
                cur = p.text.strip()
            elif p.text.strip():
                text[cur].append(p.text.strip())
        elif tag == "tbl":
            t = docx.table.Table(el, d)
            tables[cur].append([[neutral(c.text.strip()) for c in r.cells] for r in t.rows])
    return tables, text


SD_T, SD_X = read_doc(os.path.join(SC, "NNWW_SCv2_Solution_Design_Processes_Developments_Integration_v1.1.docx"))
AM_T, AM_X = read_doc(os.path.join(AMI, "NNWW_AMI_Solution_Design_v1.0.docx"))
SX_T, SX_X = read_doc(os.path.join(AMI, "NNWW_Sentryx_Integration_Flows_Current_State_and_Standard_Mapping_v1.0.docx"))


def tab(T, key, i=0):
    for h, ts in T.items():
        if h.startswith(key) and len(ts) > i:
            return ts[i][0], ts[i][1:]
    raise KeyError(key)


def txt(X, key):
    for h, ps in X.items():
        if h.startswith(key):
            return [neutral(p) for p in ps]
    return []


# ---------------------------------------------------------------- RFP: interfaces and RICEFW
ITEMS = json.loads(open(os.path.join(RFP, "attA_items.json"), encoding="cp1252", errors="replace").read())
IFACE = [i for i in ITEMS if i["section"] == "Interface"]
RICEFW = collections.Counter(i["section"] for i in ITEMS)
_, APPB = tab(SD_T, "Appendix B")  # '#', Interface, Dir., Domain, Disposition, Target
norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
TOBE = {norm(r[1]): r for r in APPB}


def system_of(name):
    n = name.lower()
    for key, sysname in (("sentryx", "AMI head-end (Mueller Sentryx)"), ("hrsd", "Third-party jurisdictions"), ("james city", "Third-party jurisdictions"),
                         ("jcsa", "Third-party jurisdictions"), ("york", "Third-party jurisdictions"), ("cityworks", "Cityworks (CMMS)"), ("cdfc", "Cityworks (CMMS)"),
                         ("public works", "Cityworks (CMMS)"), ("clevest", "Clevest field mobility"), ("sew", "SEW portal, IVR and payments"), ("ivr", "SEW portal, IVR and payments"),
                         ("promise", "PromisePay"), ("datamatx", "Datamatx (print)"), ("gis", "GIS (Esri)"), ("munis", "City finance (MUNIS)"), ("finance", "City finance (MUNIS)"),
                         ("bank", "Bank of America"), ("boa", "Bank of America"), ("ame", "AME (fleet)"), ("confluence", "Confluence (KPIs)"), ("usps", "USPS address service")):
        if key in n:
            return sysname
    return "Other"


DOMAIN_SYS = {"AMI": "AMI head-end (Mueller Sentryx)", "SEW / payments": "SEW portal, IVR and payments", "SEW portal": "SEW portal, IVR and payments",
              "Cityworks / Public Works": "Cityworks / Public Works", "Third-party jurisdictions": "Third-party jurisdictions", "Collections – PromisePay": "PromisePay",
              "Field work": "Clevest field mobility", "Print": "Datamatx (print)", "City Finance / MUNIS": "City finance (MUNIS)", "GIS": "GIS (Esri)",
              "Payments – bank": "Bank of America", "Analytics": "Confluence (KPI reports)", "Fleet / MM": "AME (fleet)"}
MATCHED = sum(1 for i in IFACE if norm(i["name"]) in TOBE)
ROWS69 = []
for k, i in enumerate(IFACE, start=1):
    t = TOBE.get(norm(i["name"])) or (APPB[k - 1] if k - 1 < len(APPB) else None)
    ROWS69.append((k, neutral(i["name"]), i["direction"], DOMAIN_SYS.get(t[3], t[3]) if t else system_of(i["name"] + " " + i["desc"]), i.get("complexity") or "–", neutral(i["desc"]),
                   t[4] if t else "–", t[5] if t else "–"))


# ---------------------------------------------------------------- figures (RFP based, see uc_application_architecture_figures.py)
# The diagrams are PowerPoint slides made by build_uc_application_architecture_pptx.py (run it first). The document shows the
# pictures exported from PowerPoint; the editable slides are in the deck.
PPT = os.path.join(FIG, "ppt")
for n in ("asis", "environments", "tobe"):
    if not os.path.exists(os.path.join(PPT, n + ".png")):
        sys.exit("Run build_uc_application_architecture_pptx.py first: missing " + os.path.join(PPT, n + ".png"))


def slide_figure(name, caption, width):
    """Picture of a deck slide. (Slide objects embedded in Word were tried: Word printed them blank.)"""
    D.figure(os.path.join(PPT, name + ".png"), caption, width)


def turn(landscape):
    """Start a new page in the given orientation."""
    sec = D.doc.add_section(WD_SECTION.NEW_PAGE)
    sec.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = (Inches(11), Inches(8.5)) if landscape else (Inches(8.5), Inches(11))


# ---------------------------------------------------------------- document
D = BrandedDoc("Utility Client  |  Application Architecture – AS-IS and TO-BE", f"Nammiai  |  Application Architecture {VER}")
D.title("Application Architecture – AS-IS and TO-BE", "Utility Client application landscape and integrations: from SAP ECC 6.0 and CRM 7.0 on-premise to SAP S/4HANA Utilities, SAP Service Cloud V2 and SAP Integration Suite",
        f"Utility Client  |  {VER}  |  {DATE}")
D.h("Document control", 2)
D.table(["Version", "Date", "Change", "Author"], [("v1.0", "08 December 2026", "First issue for Utility Client review", "Nammiai Solution Team"),
        ("v1.1", "14 December 2026", "AS-IS and TO-BE application architecture diagrams redrawn from the RFP (Attachment A); SAP environments figure and RFP requirement trace added; "
         "application lifecycle management set to SAP Cloud ALM and open decision L5 (meter data management) added, both from the statement of work", "Nammiai Solution Team"),
        ("v1.2", "14 December 2026", "Not issued (diagrams embedded as objects could print blank)", "Nammiai Solution Team"),
        (VER, DATE, "Diagrams replaced by the PowerPoint versions; same content as v1.1, S/4HANA modules regrouped; "
         "the editable slides are in the deck 'Application Architecture Diagrams AS-IS TO-BE v1.0'", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])

# 1 Introduction
D.h("1. Introduction")
D.h("1.1 Purpose", 2)
D.body("This document describes the Utility Client's application architecture for the whole landscape – customer service, billing and revenue, metering and AMI, "
       "work and asset management, finance, analytics and every external system – in two states: AS-IS (today) and TO-BE (after the SAP S/4HANA programme). "
       "It lists every application and its role, every integration and how it changes, the frameworks that run across the landscape, and the transition from one state to the other.")
D.h("1.2 Scope", 2)
D.table(["In scope", "Out of scope"], [
    ("All SAP applications: ERP / S/4HANA Utilities, CRM / Service Cloud V2, BW, PI / Integration Suite, Solution Manager, BTP services", "Infrastructure sizing and network design"),
    ("All non-SAP applications that exchange data with SAP (69 interfaces)", "Applications with no SAP integration"),
    ("Integration patterns, middleware, security and identity, exception handling", "Detailed interface specifications (see the functional and technical specifications)"),
], [3.5, 3.5], size=8)
D.h("1.3 References", 2)
D.table(["Document", "Use in this architecture"], [
    ("RFP – Current System Landscape and Projected Future Landscape (Attachment A)", "AS-IS landscape, SAP modules, interfaces, RICEFW inventory"),
    ("RFP – Consulting Services, SAP System Integration (Addendum 3); Statement of Work; latest Bill of Materials", "TO-BE components, scope and licences"),
    ("Application Architecture Diagrams – AS-IS and TO-BE v1.0 (PowerPoint)", "Editable versions of Figures 1 to 3, with the main changes and open decisions"),
    ("RFP – SAP Readiness Check for S/4HANA Conversion (Attachment B)", "Custom code and simplification items"),
    ("Solution Design – Processes, Developments and Integration v1.1", "TO-BE customer service architecture, interface dispositions and targets"),
    ("AMI Solution Design v1.0; Sentryx Integration Flows – Current State and Standard Mapping v1.0", "AMI AS-IS vs TO-BE, architecture decisions"),
    ("Configuration Design Documents (SCv2 and AMI); Security and Roles Designs; Data Migration Designs; Cutover Plans", "Detailed design and transition"),
], [3.6, 3.4], size=8)
D.h("1.4 Key architectural and design principles", 2)
for lead, t in [
        ("Clean Core.", "Maximise standard S/4HANA and SAP cloud functionality; retire, replace with standard or re-platform every ECC RICEFW object; extend only through released APIs and SAP BTP."),
        ("Standard first.", "Use SAP-delivered applications, integration content and services (Service Cloud V2 Utilities packages, S/4HANA AMI enterprise services) as delivered."),
        ("One system of record per object.", "S/4HANA Utilities owns customer, contract, device, billing and financial data; Service Cloud V2 owns interactions and cases; the AMI head-end owns interval data."),
        ("One integration hub.", "Every integration runs through SAP Integration Suite; no new point-to-point links; SAP packages are copied and configured, never edited."),
        ("Business logic in the core.", "Rules run in S/4HANA (BRFplus, flexible workflow) so every channel – agent, portal, IVR – gets the same result."),
        ("Secure by design.", "Single sign-on federated to the client directory; certificates and OAuth on every interface; no card data in SAP.")]:
    D.bullet(t, lead)
D.h("1.5 Key architecture decisions", 2)
h, rows = tab(AM_T, "2. Target architecture")
D.table(["Id", "Decision (AMI)"], rows, [0.6, 6.4], size=7.6)
h, rows = tab(SD_T, "3.1 Component roles")
D.body("System-of-record decisions for the customer service domain:")
D.table(h, rows, [1.8, 2.8, 2.4], size=7.4)
D.h("1.6 Glossary", 2)
D.table(["Term", "Meaning"], [
    ("AS-IS / TO-BE", "Current state / target state after the S/4HANA programme"), ("ECC", "SAP ERP 6.0 (current core)"), ("IS-U / CCS", "SAP Industry Solution Utilities – customer care and service"),
    ("FI-CA", "Contract accounts receivable and payable"), ("EDM", "Energy data management (meter reading, profiles)"), ("PI", "SAP Process Integration 7.5 (current middleware)"),
    ("Integration Suite", "SAP BTP integration platform: Cloud Integration, API Management"), ("AMI / MDUS", "Advanced metering infrastructure / meter data unification system (head-end)"),
    ("SCv2", "SAP Service Cloud Version 2 with the Add-On for Utilities"), ("BTP", "SAP Business Technology Platform"), ("RICEFW", "Reports, interfaces, conversions, enhancements, forms, workflows"),
    ("BPEM / FEH", "Business process exception management / forward error handling"),
], [1.6, 5.4], size=8)

# 2 RAID
D.h("2. Key Risks, Issues, Assumptions, Dependencies and Constraints")
D.h("2.1 Risks and open decisions", 2)
h, rows = tab(SD_T, "11. Risks")
D.table(h, rows, [0.3, 1.6, 1.6, 2.5, 1.0], size=7.2)
D.table(["#", "Open landscape decision", "Options"], [
    ("L1", "Enterprise reporting after BW 7.4", "Retain BW, move to BW/4HANA, or adopt SAP Datasphere / Analytics Cloud (25 Analytics Cloud users and HANA Cloud are on the latest Bill of Materials) – deferred in the current scope"),
    ("L2", "Application lifecycle management after Solution Manager 7.2", "The statement of work includes the implementation of SAP Cloud ALM. Still to confirm: the date Solution Manager is switched off and who monitors ECC until then"),
    ("L3", "Event-driven integration", "The Event Mesh capability comes with Integration Suite (entitlement to confirm under the BTP Enterprise Agreement); Advanced Event Mesh is not licensed. Asynchronous flows use Cloud Integration JMS queues and can move to Event Mesh later"),
    ("L4", "Zoom Contact Center / IVR", "Named in the SOW. Zoom-delivered adapter (none found), Synqed connector from the Zoom Marketplace (A′) or the D8 build (Smart Embed + Integration Suite) – decided by ZQ01, ZQ17 and ZQ18; all open questions in section 4.4"),
    ("L5", "SAP Meter Data Management (MDM / MDUS)", "The RFP asks for SAP Meter Data Management and the statement of work includes its enablement, but keeps validation of reads (VEE) in Sentryx. "
     "Decision B-1 in section 1.5 makes Sentryx the operational MDUS tier. To confirm: which functions run in SAP (for example hourly data for the portal, monitoring of silent meters) and which licence covers them"),
], [0.4, 2.6, 4.0], size=7.6)
D.h("2.2 Assumptions", 2)
for t in ["S/4HANA Utilities is reached by conversion from the current ECC system and runs in SAP's private cloud.",
          "SAP Integration Suite (three tenants: development, test, production), paid from the SAP BTP Enterprise Agreement cloud credits, is the only integration platform after go-live; SAP PI 7.5 is retired.",
          "External partners provide test and production endpoints in time for integration testing.",
          "Interval (hourly) AMI data stays in the AMI head-end; SAP holds register reads, events and commands."]:
    D.bullet(t)
D.h("2.3 Dependencies", 2)
D.table(["Dependency", "Needed for"], [
    ("S/4HANA conversion (CVI, custom code adaptation, simplification items)", "Every TO-BE SAP application"),
    ("SAP BTP Enterprise Agreement credits sized for Integration Suite; BTP subaccounts: Integration Suite, Cloud Identity Services, SAP Build", "Integration, single sign-on and approvals"),
    ("Cloud Connector and certificates to S/4HANA and partners", "All TO-BE interfaces"),
    ("Partner API contracts (AMI head-end, portal, payment plans, CMMS)", "Re-platformed and replaced interfaces"),
    ("Zoom Contact Center connector for Service Cloud V2 (or D8), IVR call-flow design and Zoom test tenant (ZQ01, ZQ05, ZQ14)", "Service Cloud V2 telephony integration and IVR self-service"),
], [3.6, 3.4], size=8)
D.h("2.4 Constraints", 2)
for t in ["Clean Core: no modifications to SAP code or SAP-delivered integration content.",
          "Licensed volumes (latest Bill of Materials, term 31 March 2026 – 31 March 2027): Service Cloud V2 and the utilities add-on for 50 users each; "
          "a second 'SAP Service Cloud' line of 50 users is to be clarified (possible duplicate).",
          "Integration Suite has no named subscription on the latest Bill of Materials: tenants and messages are consumed from the SAP BTP Enterprise Agreement cloud credits. "
          "Unused credits expire at the end of each credit period and overage is billed at list price, so the credit value must cover three tenants and the message volume. "
          "Messages of unmodified SAP-delivered SAP-to-SAP flows are not counted; edited, extension and custom flows are.",
          "SAP Build replaces the separate Build Work Zone and Build Process Automation subscriptions: 458 base, 136 premium and 11 developer users, runtime 6,650 (unit to confirm). "
          "Approvers of any approval workflow must hold an SAP Build user.",
          "AI Units: 50 on the latest Bill of Materials (5,000 units a year if blocks of 100, down from 7,500) – premium AI features (Joule, case summaries) draw from this pool.",
          "S/4HANA Cloud Private Edition: 136 full use equivalents; utilities: 130,000 points of delivery. WalkMe: 100 active users each for SAP CX and S/4HANA.",
          "Service Cloud V2 Add-On for Utilities limits stated by SAP (for example, the move wizard shows division categories 01, 02, 03 and 91 only).",
          "No principal propagation in the Service Cloud V2 utilities integration: S/4 changes post under a technical user and are audited."]:
    D.bullet(t)

# 3 AS-IS
D.h("3. AS-IS Application Architecture")
D.h("3.1 Landscape overview", 2)
D.body("Figure 1 shows the applications and data flows that run today. It is redrawn from the interface diagram in the RFP (Attachment A, page 2), in the same layout, "
       "so that it can be compared with the TO-BE diagram in Figure 3. Figure 2 shows the SAP environments from pages 1 and 2 of the same attachment.")
D.bullet("SAP ERP 6.0 holds customer, device, billing and contract accounting data. CRM, BW and Solution Manager connect to it directly.", "Centre.")
D.bullet("All external systems connect through SAP PI 7.5, file transfer or direct RFC.", "Middleware.")
D.bullet("16 external systems exchange data through the 69 interfaces listed in the RFP: the 15 on the RFP diagram and Confluence. "
         "The RFP text names three more without listing an interface: the phone system and IVR, the USPS address tool and the US Weather Service.", "Outside.")
D.body("The figure counts each interface under the system named in the RFP. Section 3.4 groups them by work area, so one GIS and one AME interface appear there under Cityworks / Public Works.")
turn(True)
slide_figure("asis", "Figure 1 – AS-IS application architecture (source: RFP Attachment A, page 2 and sections 1.1 to 1.7). Editable in the PowerPoint deck", 9.3)
turn(False)
slide_figure("environments", "Figure 2 – AS-IS SAP environments (source: RFP Attachment A, pages 1 and 2). Editable in the PowerPoint deck", 7.0)
D.table(["Item", "AS-IS"], [
    ("SAP releases", "SAP ERP 6.0 EHP7 SP10; CRM 7.0 EHP7 SP10; BW (NetWeaver 7.4 SP14); PI (NetWeaver 7.5 SP18); Solution Manager 7.2 SP19"),
    ("Hosting", "On-premise; Windows Server 2012 R2 (moving to 2016); Microsoft SQL Server 2012 Enterprise SP4 (moving to 2016)"),
    ("SAP licences", "181 Limited Professional, 23 Professional, 13 Developer users"),
    ("Custom code", "3,782 custom objects and 491 modifications (Readiness Check); 88 simplification items, 274 activities"),
    ("RICEFW inventory", f"{RICEFW['Report/Enhancement']} reports and enhancements, {RICEFW['Interface']} interfaces, {RICEFW['Form']} forms, {RICEFW['Workflow']} workflows"),
    ("Middleware", "SAP PI 7.5, SFTP file transfers, direct RFC and built-in vendor integrations"),
], [1.6, 5.4], size=8)
D.h("3.2 SAP applications and modules", 2)
D.table(["Application", "Modules and functions"], [
    ("SAP ERP 6.0 – IS-U / CCS", "Contract billing, accounts receivable (FI-CA), credit and collections, financing, non-energy billing, service / work order initiation"),
    ("SAP ERP 6.0 – IS-U EDM", "Device management, meter reading management, energy data repository, real-time pricing, reconciliation and settlement"),
    ("SAP ERP 6.0 – logistics and finance", "Project and order management, plant maintenance and customer service (PM / CS), materials management (MM), quality management (QM), financial and management accounting (FI / CO)"),
    ("SAP CRM 7.0", "Interaction Center (agent desktop), marketing, sales, service; ECC ↔ CRM replication"),
    ("SAP BW 7.4", "Reporting and analytics"),
    ("SAP PI 7.5", "Integration middleware"),
    ("SAP Solution Manager 7.2", "Application lifecycle management, monitoring"),
], [2.2, 4.8], size=8)
D.h("3.3 Non-SAP applications", 2)
D.table(["Application", "Role", "Integration with SAP today"], [
    ("IVR (being replaced)", "Account information and payment arrangements by phone", "Reads and updates SAP; payments routed to the SEW IVR"),
    ("SEW portal, app and IVR payments", "Customer self-service (≈ 111,000 registered customers), card validation and payments", "Interfaces to SAP; daily payment reconciliation tool in SAP"),
    ("Mueller Sentryx (AMI)", "≈ 133,500 meters, 24 hourly reads a day, > 120,000 remote disconnect valves", "Built-in integrations, scheduled files and API calls; custom AMI programs"),
    ("Clevest field mobility", "Electronic work orders, scheduling, routing for meter technicians", "Direct two-way integration with SAP service orders"),
    ("Cityworks (CMMS)", "Computerised maintenance management", "Interfaces with SAP, mainly materials and inventory"),
    ("AME (fleet)", "Fleet work orders and parts", "Interfaces with SAP MM for requisitions and inventory"),
    ("GIS (Esri)", "Network model", "Technical master data synchronisation"),
    ("Datamatx", "Bill and correspondence print and mail", "Files from SAP"),
    ("USPS address tool", "Address validation", "Updates validated addresses in SAP"),
    ("PromisePay", "Customer payment plans", "Interfaces with SAP balances"),
    ("City finance (MUNIS)", "Debt set-off and refunds", "Files via City IT"),
    ("Bank of America Paymode", "ACH bill payments", "Manual file upload"),
    ("US weather service", "Weather data for dunning rules", "Data used by automatic dunning"),
    ("Third-party jurisdictions", "Sewer, meter-read and cut-off services for neighbouring authorities", "Files and requests"),
], [1.7, 2.6, 2.7], size=7.4)
D.h("3.4 AS-IS integration", 2)
cnt = collections.Counter(r[3] for r in ROWS69)
D.body(f"The current landscape has {len(ROWS69)} interfaces between SAP and external systems (full list in Appendix 1), carried by SAP PI 7.5, SFTP files, direct RFC and built-in vendor links.")
D.table(["External system", "Interfaces", "Inbound", "Outbound"], [(s, n, sum(1 for r in ROWS69 if r[3] == s and r[2].lower().startswith("in")), sum(1 for r in ROWS69 if r[3] == s and r[2].lower().startswith("out")))
                                                                   for s, n in cnt.most_common()], [3.4, 1.2, 1.2, 1.2], size=8)
D.h("AMI integration today", 3)
h, rows = tab(SX_T, "5. Current vs. Target")
D.table(["Aspect", "AS-IS (custom)"], [(r[0], r[1]) for r in rows], [1.8, 5.2], size=7.6)
D.h("3.5 AS-IS issues driving the change", 2)
for t in ["CRM 7.0 and ECC replicate customer data in both directions, which needs reconciliation programs and causes queue errors.",
          "Many interfaces are point-to-point or file based, with little central monitoring.",
          "AMI command status is inferred by polling and repaired by status-fix programs; events arrive as a daily file.",
          "High custom code volume (3,782 objects, 491 modifications) blocks a clean move to S/4HANA.",
          "The IVR and phone system are being replaced and need a new SAP interface."]:
    D.bullet(t)

# 4 TO-BE
D.h("4. TO-BE Application Architecture")
D.h("4.1 Landscape overview", 2)
D.body("The RFP describes the future system in words only (Attachment A, section 2) and contains no TO-BE diagram. Figure 3 is therefore our proposal. It uses the layout of the AS-IS figure and marks the source of every box: "
       "RFP, statement of work, Bill of Materials or design proposal. The table shows how the RFP requirements lead to the architecture.")
D.table(["RFP requirement", "RFP source", "TO-BE architecture"], [
    ("Modern, standardised S/4HANA based on Clean Core", "Attachment A, section 2", "SAP S/4HANA 2025 Utilities in the private cloud (RISE), converted from ECC; no modifications"),
    ("Retire, replace with standard or re-platform every RICEFW object", "Attachment A, section 2, item 1", "Each of the 69 interfaces has a disposition in Appendix 1; custom AMI programs are replaced by the standard AMI framework"),
    ("SAP BTP for necessary extensions", "Attachment A, section 2, item 2", "SAP Integration Suite, Identity Services and SAP Build; extensions outside the core"),
    ("Use of the granular AMI data", "Attachment A, section 2", "Standard AMI services with Sentryx; meter data management split to confirm (L5)"),
    ("Implement SAP Meter Data Management", "RFP, Migration Services", "SAP MDM / MDUS, marked as open decision (L5)"),
    ("Integration of IVR technology", "Attachment A, sections 1.5 and 2", "Zoom Contact Center and IVR on S/4HANA APIs"),
    ("Customer portal with SEW; API-based integration to portals", "RFP, Migration Services", "SEW connected through API Management"),
    ("Integration with GIS, payment, meter data and financial systems", "RFP, Migration Services", "All external systems connected through one hub, SAP Integration Suite"),
    ("Materials management, storeroom, procurement, backflow prevention", "RFP, Migration Services", "S/4HANA materials, quality and finance functions with the Fiori user interface"),
], [2.5, 1.6, 2.9], size=7.6)
D.body("The RFP does not name a successor for CRM 7.0 or PI 7.5. SAP Service Cloud V2, SAP Integration Suite, SAP Cloud ALM and Zoom come from the statement of work.")
turn(True)
slide_figure("tobe", "Figure 3 – TO-BE application architecture (proposal; R = RFP, S = statement of work, B = Bill of Materials, D = design proposal). Editable in the PowerPoint deck", 9.3)
turn(False)
D.h("4.2 SAP applications and components", 2)
D.table(["Application", "TO-BE role", "Replaces"], [
    ("SAP S/4HANA Utilities (private cloud)", "Utilities core: customer, contract, device, meter reading, billing, FI-CA, collections, AMI integration framework, BRFplus rules, BPEM", "SAP ERP 6.0 IS-U / CCS, EDM"),
    ("SAP S/4HANA – logistics and finance", "S/4HANA Service (maintenance service orders), PM, MM, QM, finance", "ECC PM / CS, MM, QM, FI / CO"),
    ("SAP Service Cloud V2 + Add-On for Utilities", "Agent desktop, interactions, cases, routing, knowledge, e-mail and chat, guided moves, financials", "SAP CRM 7.0 Interaction Center"),
    ("SAP Integration Suite", "Single integration hub: Cloud Integration, API Management, Cloud Connector, JMS queues, monitoring – consumed from the BTP Enterprise Agreement credits", "SAP PI 7.5, point-to-point links, SFTP scripts"),
    ("SAP Cloud Identity Services, SAP Build Work Zone", "Single sign-on federated to the client directory; launchpad for SCv2 and S/4 apps (SAP Build users)", "Local SAP logons"),
    ("SAP Build (process automation)", "Approval workflows where S/4 flexible workflow does not cover the need (SAP Build users and runtime)", "Custom workflows"),
    ("SAP AI Units (Joule, generative AI)", "Case summaries, e-mail drafts, consumption summaries (50 AI Units on the latest Bill of Materials)", "–"),
    ("Analytics", "S/4 embedded analytics (CDS) and SCv2 analytics; enterprise reporting platform is an open decision (L1)", "SAP BW 7.4 (to be decided)"),
    ("SAP Cloud ALM", "Application lifecycle management: technical monitoring (statement of work); switch-off date of Solution Manager open (L2)", "Solution Manager 7.2"),
], [2.0, 3.4, 1.6], size=7.4)
D.h("4.3 Retained and retired applications", 2)
D.table(["Application", "TO-BE status"], [
    ("Mueller Sentryx", "Retained as the AMI operational tier (head-end / MDUS); integrated through SAP standard AMI services"),
    ("Clevest, Cityworks, GIS, AME", "Retained; re-platformed onto Integration Suite"),
    ("SEW portal, IVR payments", "Retained; REST APIs through API Management on S/4 standard services"),
    ("PromisePay, Datamatx, MUNIS, Bank of America, third-party jurisdictions", "Retained; re-platformed onto Integration Suite (API or managed SFTP)"),
    ("IVR / phone system", "Replaced by Zoom Contact Center (voice, IVR, routing, recording); softphone embedded in the Service Cloud V2 agent desktop; IVR self-service through S/4HANA APIs"),
    ("SAP CRM 7.0", "Retired; read-only for 60 days after go-live as fallback reference"),
    ("SAP PI 7.5", "Retired; all interfaces moved to Integration Suite"),
    ("Custom AMI programs (≈ 37)", "Retired; replaced by S/4HANA standard AMI framework and services"),
], [2.4, 4.6], size=7.6)
D.h("4.4 TO-BE integration", 2)
BOM_FIX = [  # licence statements in the Solution Design v1.1 text, restated for the latest Bill of Materials
    ("51 × 10,000 messages a month licensed.", "tenants and messages consumed from the SAP BTP Enterprise Agreement cloud credits (latest Bill of Materials)."),
    ("SAP Event Mesh is not in the Bill of Materials, so", "Advanced Event Mesh is not licensed and the Event Mesh capability of Integration Suite is still to be confirmed, so"),
]
for t in txt(SD_X, "8.1 Integration principles"):
    for a_, b_ in BOM_FIX:
        t = t.replace(a_, b_)
    D.bullet(t)
h, rows = tab(SD_T, "8.5 S/4HANA")
D.body("Every external system and its TO-BE integration pattern:")
D.table(h, rows, [1.8, 0.4, 1.3, 2.5, 1.0], size=7.2)
D.h("Customer service integration (Service Cloud V2 ↔ S/4HANA)", 3)
h, rows = tab(SD_T, "Replication (S/4")
D.table(h, rows, [1.5, 2.0, 1.7, 1.8], size=7.2)
h, rows = tab(SD_T, "Synchronous services")
D.table(h, rows, [2.0, 2.6, 2.4], size=7.2)
h, rows = tab(SD_T, "8.4 SCv2")
D.table(h, rows, [1.9, 1.9, 2.4, 0.8], size=7.2)
D.h("Contact-centre integration (Zoom Contact Center ↔ Service Cloud V2 ↔ S/4HANA)", 3)
D.body("Zoom Contact Center replaces the current phone system and IVR (named in the SOW). Zoom owns telephony; Service Cloud V2 owns the customer, "
       "the interaction and the case; S/4HANA stays the system of record for account data the IVR reads or updates.")
D.table(["Capability", "Runs in", "TO-BE design"], [
    ("Voice, IVR menus, queues, skills, business hours, callbacks", "Zoom", "Configured and administered in Zoom (SOPs 1–3); Service Cloud V2 routes e-mail and cases only"),
    ("IVR self-service (balance, last payment, payment arrangement)", "Zoom → S/4HANA", "Zoom IVR calls S/4HANA standard APIs exposed through Integration Suite / API Management; same rules as the agent desktop"),
    ("Phone card payments", "Zoom → SEW IVR", "Transfer to the SEW payment IVR as today; recording paused during card entry; no card data in Service Cloud V2"),
    ("Softphone and screen-pop", "Zoom widget in Service Cloud V2", "Embedded through the Service Cloud V2 third-party telephony integration; customer found by IVR account number, then caller number, then manual search"),
    ("Interaction logging and wrap-up", "Service Cloud V2", "Phone interaction created on the timeline; Zoom wrap-up code mapped to the Service Cloud V2 interaction reason"),
    ("Recording link, transcript, AI summary", "Zoom → Integration Suite → Service Cloud V2", "Secure link (Zoom login) and transcript written to the interaction after the call – only if licensed (ZQ02, ZQ08)"),
    ("Agent sign-on", "City directory → Cloud Identity Services / Zoom", "Single sign-on to both; one identity per agent"),
    ("Telephony KPIs", "Zoom", "Zoom reports; case and interaction KPIs in Service Cloud V2 analytics (SOP 5)"),
], [1.9, 1.5, 3.6], size=7.2)
D.table(["Option", "When", "Effort and SOW position"], [
    ("A – Zoom-delivered Service Cloud V2 adapter", "Zoom ships or announces a connector before build (ZQ01) – none found in December 2026", "Configuration only; no WRICEF item"),
    ("A′ – Synqed connector for SAP Customer Experience (Zoom Marketplace)", "City accepts a third-party connector and Synqed proves it on Service Cloud V2 (ZQ17, ZQ18)",
     "Licence cost, configuration only; client-side, no server component; screen-pop, notes and wrap-up sync, click-to-call. Recording link / transcript to confirm"),
    ("B – D8 build: Zoom widget + Integration Suite flow", "No delivered adapter", "8–15 person-days; WRICEF item needing agreement through change control"),
    ("Fallback – Zoom client side by side", "None of A, A′ or B agreed", "No integration; agent searches and logs manually"),
], [2.2, 2.2, 2.6], size=7.4)
D.body("All embedded options need the Zoom Contact Center Smart Embed module (ZQ17). Service Cloud V2 has no native telephony: the softphone is connected to the Agent Desktop "
       "through the CTI widget adapter and a phone channel, and SAP requires a valid licence with the telephony provider (KBA 3720982). "
       "If A′ is chosen, run a Synqed proof of concept against the Service Cloud V2 test tenant before the build sprint; if B, the build uses Zoom Smart Embed events "
       "for screen-pop and logging and the Zoom Contact Center APIs / webhooks for the recording link and transcript through Integration Suite.")
D.body("Agents who work directly in S/4HANA screens (back office) can use the Synqed connector for SAP S/4HANA (Zoom Marketplace; Zoom Contact Center licence and Smart Embed). "
       "Zoom IVR self-service reaches S/4HANA through standard APIs in Integration Suite / API Management whichever option is chosen.")
D.body(f"Open questions for the City and Zoom ({ZQ.QUESTIONS[0][0]}–{ZQ.QUESTIONS[-1][0]}; also on the 'Zoom Contact Center' sheet of the information request):")
D.table(["#", "Topic", "Question", "Decides"], [list(q) for q in ZQ.QUESTIONS], [0.5, 0.9, 3.5, 2.1], size=6.8)
D.h("AMI integration (S/4HANA ↔ AMI head-end)", 3)
h, rows = tab(SX_T, "4. Mapping of Each Current Flow")
D.table([h[0], h[2], h[3], h[5]], [(r[0], r[2], r[3], r[5]) for r in rows], [1.6, 1.8, 2.2, 1.4], size=7.0)
h, rows = tab(AM_T, "5. Integration")
D.table(h, rows, [0.9, 2.4, 0.9, 2.0, 0.8], size=7.0)
D.h("End-to-end scenarios", 3)
h, rows = tab(SD_T, "8.6 End-to-end")
D.table(h, rows, [1.8, 5.2], size=7.4)

# 5 AS-IS vs TO-BE comparison
D.h("5. AS-IS to TO-BE Comparison")
D.table(["Area", "AS-IS", "TO-BE"], [
    ("Core platform", "SAP ERP 6.0 EHP7 on-premise, SQL Server", "SAP S/4HANA Utilities, private cloud, SAP HANA"),
    ("Customer service", "SAP CRM 7.0 Interaction Center", "SAP Service Cloud V2 + Add-On for Utilities"),
    ("Integration", "SAP PI 7.5, SFTP, direct RFC, built-in vendor links", "SAP Integration Suite only (Cloud Integration, API Management)"),
    ("Customer data", "Mastered in ECC, replicated to CRM in both directions", "Mastered in S/4; identity replicated one way to SCv2; everything else read live"),
    ("AMI", "Custom programs, polling, daily files", "S/4HANA standard AMI framework and enterprise services; device confirmations"),
    ("Field work", "Direct ECC ↔ Clevest integration", "S/4HANA Service orders → Integration Suite → Clevest"),
    ("Identity", "Local SAP users", "SAP Identity Authentication federated to the client directory; single sign-on"),
    ("Custom code", "3,782 objects, 491 modifications", "Clean Core: retire / standard / re-platform; extensions on released APIs and BTP"),
    ("Monitoring", "E-mails, check tools, separate logs", "Integration Suite monitoring and alerts, FEH / PPO, BPEM, AMI monitors"),
    ("Reporting", "SAP BW 7.4", "Embedded analytics; enterprise reporting platform to be decided"),
], [1.5, 2.7, 2.8], size=7.6)
D.h("Interface disposition", 2)
disp = collections.Counter(r[6] for r in ROWS69)
D.table(["Disposition", "Interfaces", "Meaning"], [(k, v, {"S/4 standard": "Replaced by an SAP standard service or function", "Re-platform": "Moved to Integration Suite with the same business content",
                                                            "Retire": "No longer needed", "Replace": "Replaced by a new standard flow", "CDS / Fiori": "Replaced by S/4 CDS analytics or a Fiori app"}.get(k, "")) for k, v in disp.most_common()], [1.8, 1.0, 4.2], size=8)

# 6 Frameworks
D.h("6. Solution Frameworks")
D.h("6.1 Integration framework", 2)
D.table(["Pattern", "Used for", "Technology"], [
    ("Replicate identity", "Business partner, contract account, premise, point of delivery to SCv2", "S/4 outbound → Cloud Integration → SCv2 (asynchronous, initial load + delta)"),
    ("Federate", "Financials, contracts, meter reads, moves, deposits, payment plans", "SCv2 → Cloud Integration → S/4 SOAP services (synchronous)"),
    ("SAP standard AMI services", "Reads, commands, events, master data sync with the AMI head-end", "S/4 AMI enterprise services ↔ Cloud Integration ↔ head-end APIs; JMS queues"),
    ("Partner APIs", "Portal, IVR, payments, payment plans", "API Management (REST, OAuth 2.0) on S/4 standard APIs"),
    ("Managed files", "Print, bank, city finance, jurisdictions", "Cloud Integration SFTP adapter"),
    ("Extend SAP flows", "Client-specific rules on standard flows", "Custom exits → local iFlows (ProcessDirect)"),
], [1.4, 2.6, 3.0], size=7.6)
D.h("6.2 Exception management framework", 2)
D.table(["Layer", "Where exceptions are caught", "How they are handled"], [
    ("Applications", "Validation in SCv2 guided processes; S/4 business checks", "Errors block the transaction; warnings need acknowledgement"),
    ("Integration Suite", "Failed messages; certificate expiry", "Monitoring with alerts to the 24/7 support team; restart after the fix"),
    ("S/4HANA interfaces", "FEH / PPO for asynchronous services; SOA Manager logs", "Correct and reprocess in the post-processing office"),
    ("S/4HANA business", "BPEM clarification cases (payments, billing, reads, AMI)", "Worked in S/4 Fiori; visible to agents in SCv2"),
    ("AMI", "Command and event monitors; daily reconciliation with the head-end", "Mismatch categories with defined actions; BPEM cases"),
    ("Audit", "SCv2-initiated S/4 changes; AMI commands", "Audit tables and command history retained for compliance"),
], [1.4, 2.8, 2.8], size=7.6)
D.h("6.3 Security and identity framework", 2)
for t in txt(SD_X, "9. Security"):
    D.bullet(t)
D.h("6.4 Extension framework", 2)
D.body("Standard first; configuration second; extensions only for a documented gap – Service Cloud V2 extensibility, released S/4 extension points (BAdIs, BRFplus, RAP / CDS) or SAP BTP. "
       "No modification of SAP code or SAP integration content.")

# 7 Transition
D.h("7. Interim and Transition Architecture")
h, rows = tab(SD_T, "10. Data Migration", 1)
D.table(h, rows, [1.4, 3.8, 1.8], size=7.6)
for t in ["ECC is converted to S/4HANA Utilities; CRM 7.0 runs until the Service Cloud V2 cutover and then stays read-only for 60 days.",
          "Interfaces move from PI 7.5 to Integration Suite in waves; PI is switched off after the last interface is live.",
          "During the parallel run, AMI command authority stays in one system at a time – S/4 after go-live, with a rollback path to ECC before the go decision.",
          "Partner switch-over to production endpoints is planned in the cutover runbook."]:
    D.bullet(t)

# Appendices
D.h("Appendices")
D.h("Appendix 1 – Interface inventory: AS-IS and TO-BE", 2)
D.table(["#", "Interface", "Dir.", "System", "Cmplx", "Disposition", "TO-BE target"], [(r[0], r[1], r[2], r[3], r[4], r[6], r[7]) for r in ROWS69],
        [0.3, 2.0, 0.6, 1.2, 0.5, 0.8, 1.6], size=6.4)
D.h("Appendix 2 – AS-IS interface descriptions", 2)
D.table(["#", "Interface", "Description"], [(r[0], r[1], r[5]) for r in ROWS69], [0.3, 2.4, 4.3], size=6.6)
D.h("Appendix 3 – SAP usage overview (TO-BE)", 2)
D.table(["SAP product", "Used for"], [
    ("SAP S/4HANA Utilities", "Customer, contract, device and meter data; billing, FI-CA, collections, deposits, moves; AMI framework; BRFplus; BPEM"),
    ("SAP S/4HANA Service, PM, MM, QM, FI / CO", "Service orders, maintenance, materials, quality, finance"),
    ("SAP Service Cloud V2 + Add-On for Utilities", "Front office for customer service and the contact centre"),
    ("SAP Integration Suite", "All integrations"),
    ("SAP BTP (Enterprise Agreement): Cloud Identity Services, SAP Build (Work Zone, process automation), AI Units", "Identity, launchpad, approvals, AI"),
], [2.6, 4.4], size=8)

D.h("Document Control")
D.table(["Item", "Detail"], [("Document", "Utility Client – Application Architecture, AS-IS and TO-BE"), ("Version", VER), ("Date", DATE), ("Status", "For Utility Client review"),
                             ("Prepared by", "Nammiai Solution Team"), ("Approver", "[Utility Client enterprise architect]")], [1.5, 5.5], size=8)
try:
    D.save(OUT)
except PermissionError:
    sys.exit("SKIPPED (open in Word): " + OUT)
print(OUT, "| client name left:", CA.alias_docx(OUT), "| interfaces matched by name:", MATCHED, "of", len(IFACE))
