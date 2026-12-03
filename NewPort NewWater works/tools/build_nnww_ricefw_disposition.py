# -*- coding: utf-8 -*-
"""NNWW RICEFW disposition register: every custom development in RFP Attachment A (interfaces, workflows,
enhancements/reports, forms) classified with a disposition and the S/4HANA standard feature that replaces it.
Input : 5-rfp/attA_items.json (extracted from Attachment A with build step in this session)
Output: 1-solution-design/NNWW_RICEFW_Disposition_Register_v1.0.xlsx
"""
import json, re, difflib, collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

items = json.load(open("5-rfp/attA_items.json", encoding="cp1252"))

# ------------------------------------------------------------------ de-duplicate section 1.10 against 1.9
rep = [i for i in items if i["section"] == "Report/Enhancement"]
base = [i for i in rep if i["page"] < 36]
second = [i for i in rep if i["page"] >= 36]
def norm(s): return re.sub(r"\s+", "", s.lower())
keep_second = []
GENUINELY_NEW = ["Call EL27", "Create Products in CRM", "3rd tier estimation", "DST System Changes", "CRMMLSGUID", "CRMPRLS",
                 "Deleting slashes", "Download Meter reading file from App server", "Meter Reading Upload program from Presentation",
                 "Budget Billing Plans Migration", "ISU_EEIN", "FI_MKKPAYH", "Frozen Pi", "Change Out Meter"]
for j in second:
    if any(k.lower() in (j["name"] + j["desc"]).lower() for k in GENUINELY_NEW):
        keep_second.append(j); continue
    best = max(difflib.SequenceMatcher(None, norm(j["desc"])[:120], norm(i["desc"])[:120]).ratio() for i in base)
    bestn = max(difflib.SequenceMatcher(None, norm(j["name"]), norm(i["name"])).ratio() for i in base)
    if best < 0.72 and bestn < 0.72:
        keep_second.append(j)
seen = set(); dedup2 = []
for j in keep_second:
    k = norm(j["desc"])[:80]
    if k in seen: continue
    seen.add(k); dedup2.append(j)
reports = base + dedup2
objects = [i for i in items if i["section"] != "Report/Enhancement"] + reports
# de-dup identical rows inside base as well (Attachment A repeats a few, e.g. Delete Credit Card Details)
seen = set(); final = []
for o in objects:
    k = (o["section"], norm(o["name"])[:60], norm(o["desc"])[:80])
    if k in seen: continue
    seen.add(k); final.append(o)
objects = final

# ------------------------------------------------------------------ classification rules
# (regex on "name || desc", domain, disposition, S/4 standard feature / target, rationale)
R = "Retire"; S = "Replace – S/4 standard"; C = "Replace – CDS / Fiori analytics"; P = "Re-platform – Integration Suite / SCv2"; T = "Retain – clean-core rebuild"; V = "Review in fit-to-standard"
RULES = [
 # ---------------- interfaces
 (r"SENTRYX.*(Disconnection|Reconnection)|Disconnection.*SENTRYX|Reconnection.*SENTRYX", "AMI", S, "Standard AMI disconnection: disconnection document + order status 26/27, SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out / Confirmation_In via Integration Suite (flow F6)", "Custom API pair replaced by the AMI framework; no custom close logic"),
 (r"SENTRYX.*Move-? ?(In|Out)|Move-? ?(In|Out).*SENTRYX", "AMI", S, "Move-in/out creates connection-status change (valve open/close) and AMI meter reading order; results via standard confirmation services (flows F5/F6)", "Custom move API pair retired"),
 (r"Billing (Request|Response)", "AMI", S, "SmartMeterMeterReadingDocumentERPBulkCreateRequest_Out + MeterReadingDocumentERPResultBulkCreateRequest_In (flow F4, daily 06:00 MNRR)", "Daily SFTP file pair replaced by standard services"),
 (r"CIS sync|SENTRYX Sync Update", "AMI", S, "Simplified Master Data Synchronization (ISU_AMI_5, EAMISMDS/EAMISYNC, replication bulk service) (flow F1)", "Daily CIS/sync files replaced by SMDS"),
 (r"Meter Alerts/Events", "AMI", S, "UtilitiesSmartMeterEventERPBulkCreateRequest_In → ZEDM_VEE_EVENT → BRFplus → BPEM / SCv2 case / service order (flow F8)", "File replaced by standard event service with validation"),
 (r"HRSD.*(Disconnection|Reconnection)", "Third-party jurisdictions", P, "Inbound: Integration Suite flow creates third-party disconnection documents; outbound status driven by disconnection-document status change", "Content retained, custom polling removed"),
 (r"^HRSD-|to HRSD|HRSD system", "Third-party jurisdictions", P, "Integration Suite scheduled extract (CDS view → file/API)", "Re-platform from PI/custom"),
 (r"JCSA", "Third-party jurisdictions", P, "Integration Suite scheduled extract (CDS view → SFTP adapter)", "Re-platform"),
 (r"CLEVEST", "Field work", P, "Integration Suite RFC/SOAP adapter; standard service-order and notification interfaces (PM/CS APIs)", "Retained, re-platformed"),
 (r"Cityworks|CityWorks|PWC \(|CDFC|New Service|Install Service|Meter Inventory Update|Service Update|Work Order", "Cityworks / Public Works", P, "Integration Suite flows on standard S/4 APIs (service order, notification, connection object, device); solid-waste feed retained", "Retained, re-platformed"),
 (r"GIS", "GIS", P, "Integration Suite flows on standard technical master data APIs / CDS extracts", "Retained, re-platformed"),
 (r"AME", "Fleet / MM", P, "Integration Suite (or direct RFC) on standard PM order and material APIs", "Retained"),
 (r"DATAMATX|Datamatx", "Print", P, "S/4 output management (BRF+ output control) → Integration Suite SFTP adapter; per-document output if Datamatx accepts", "Retained, simplified"),
 (r"SEW.*(Move-?In|Move-?Out|Transfer|Budget)", "SEW portal", P, "Integration Suite REST APIs on standard S/4 utilities move-in/out/transfer and budget-billing APIs (same services SCv2 uses)", "Re-platform; custom parsing removed"),
 (r"SEW|IVR|POS Payments", "SEW / payments", P, "Integration Suite APIs on FI-CA payment lot / returns lot and correspondence APIs", "Re-platform"),
 (r"PromisePay|Promise ?Pay|Promise to Pay", "Collections – PromisePay", P, "Integration Suite file/API flows; plan details set standard dunning/interest locks via FI-CA APIs", "Re-platform; improve balance sharing"),
 (r"BOA|Bank of America|ACH", "Payments – bank", P, "Integration Suite SFTP flows into standard FI-CA payment lot (FP05) / returns lot (FP09)", "Automated instead of manual upload"),
 (r"Debt Set-?off|DSO|CFA|CFAS|City Finance|MUNIS|Refund", "City Finance / MUNIS", P, "Integration Suite file flows; refunds from standard FI-CA payment run (FPY1) output", "Re-platform"),
 (r"Confluence|Customer Metrics", "Analytics", C, "CDS views / embedded analytics (billing, reads, BPEM, dunning KPIs); extract via Integration Suite", "Custom metrics extract replaced by CDS-based analytics"),
 (r"Pick Ticket|pick ticket|Return Ticket|return tickets|Storeroom", "MM / storeroom", V, "Standard reservation/goods issue to maintenance order (Fiori Manage Reservations, Post Goods Movement); AME/Cityworks validation via Integration Suite; dashboards only if standard apps insufficient", "Review"),
 (r"Bulk Test and Repair", "Service orders", S, "Standard maintenance/service order mass creation (IW31/IW38 list editing, Fiori Manage Maintenance Orders) or Migration Cockpit staging", "Standard"),
 (r"NG system", "Meter reading", S, "Legacy read-request file replaced by AMI standard reads (F4) and on-demand reads (F5)", "Retired with the AMI standard flows"),
 (r"archive and delete the old Files|Display Adobe forms|display forms", "Print / output", S, "Standard print document display (EA40/EA60) and archived PDFs via ArchiveLink/DMS with retention rules", "Spool/file tooling retired"),
 (r"TVARVC", "Technical", R, "Standard job variants with dynamic date selection (SAP Cloud ALM / SM36 date variables)", "Retired"),
 (r"Accounts on Direct debit", "Collections reporting", C, "CDS analytical query on contract accounts (payment method, budget billing, e-bill flags)", "Report → CDS"),
 (r"reverse the interest", "FI-CA", S, "Standard interest document reversal (FP08) / interest run correction", "Standard"),
 (r"[Jj]urisdiction [Cc]ode", "Business partner / address", S, "Standard tax jurisdiction determination from the regional structure / external tax service; mass correction via standard BP mass maintenance", "Standard"),
 (r"Language and Nationali|language in Address|language in ADRC", "Business partner / address", S, "Standard BP mass maintenance (Fiori Manage Business Partner Master Data / mass change) or Migration Cockpit", "Standard"),
 (r"(Update|update|Delete|Remove|Removing) .*(Premise Type|Regional Structure|Manufacturer|size value|TAP Status|Base period|Technical Master data|Deletion Flag|Node number)", "Technical master data", S, "Fiori Manage Connection Objects / Premises / Installations / Devices and standard mass maintenance (Migration Cockpit staging, released APIs)", "Update tools → standard maintenance apps"),
 (r"Meter Reading Updates", "Cityworks / Public Works", P, "Integration Suite flow on the standard meter reading upload API", "Re-platform"),
 (r"Clevest", "Field work", P, "Integration Suite flow on standard service-order/notification APIs; job scheduling in the iFlow", "Custom send programs retired"),
 (r"Debt Set Off|DSO", "City Finance / MUNIS", P, "Integration Suite file flows; payment posting via standard payment lot (FP05); balances via FPO4/CDS", "Re-platform; custom tables retired"),
 (r"HRSD Business Partner|HRSD Meter Location", "Third-party jurisdictions", P, "Integration Suite flow (CDS extract → HRSD API/file); IDoc creation program retired", "Re-platform"),
 (r"Update EABL|Cross Meter Scena", "AMI / meter reading", S, "Standard meter reading result with actual read date from the AMI service (F4); BRFplus VEE cross-meter rule", "Direct table update retired"),
 (r"WON Meter Reading", "Meter reading", S, "Standard implausible read monitoring (EL29 / Fiori Monitor Meter Reading Results) + BPEM", "Standard"),
 (r"ZFI_MC_POSTING|delete records from custom table", "Technical", R, "Custom tables retired with their processes; standard document history", "Retired"),
 (r"service address data has issues", "Business partner / address", C, "CDS consistency query on BP/premise addresses; Fiori Manage Business Partner", "Report → CDS"),
 # ---------------- workflows
 (r"Workflow to perform (move-in|move-out|Owner)", "Move-in/out", V, "Retain as S/4 workflow (re-test after conversion) or fold validations into the SCv2 move flow + BRFplus determination", "Business validations still needed; delivery mechanism to be decided"),
 (r"Post (Credit|Refund)", "FI-CA approvals", P, "SAP Build Process Automation approval (BoM) or S/4 flexible workflow; posting via standard FPE1 / SCv2 manual posting", "Approval moves to Process Automation"),
 # ---------------- CRM middleware / replication / IC (retire with CRM 7.0)
 (r"replicat|Queue Monitoring|BDoc|Bdoc|Business document Processing|request loads|request objects|ECC & CRM|ECC and CRM|ECRMREPLM|CRMMLSGUID|CRMPRLS|comparing with ECC|To be distributed|I1054|Products in CRM|CRM Products", "CRM middleware", R, "None needed – SAP prepackaged Service Cloud V2 ↔ S/4 Utilities integration on Cloud Integration with standard monitoring; no BDoc middleware", "Retired with CRM 7.0"),
 (r"Interaction [Rr]ecord|Create Contacts? for|IR |IRs|Contact for Move|Bankruptcy Move-In|Set archived contracts|Status change for Interaction|Priority for Alert|Customer Alert Count", "CRM Interaction Center", R, "Service Cloud V2 interactions/timeline and business alerts (standard); mass contact creation replaced by case/activity API where still needed", "Retired with CRM 7.0; SCv2 owns interactions"),
 (r"from CRM|CRM Web UI|CRM UI|CRM screen|Transaction Launcher|transaction launcher|Dashboard.*CRM|FI Dashboard|Customer Letter Dashboard|Billing Dashboard|Call EL27|Data Environment|data Environment", "CRM Interaction Center", R, "Service Cloud V2 Customer Hub (federated isu_c4c_v2_* services: bills, consumption, open items, letters, devices) + S/4 Fiori apps in Build Work Zone", "CRM launch points retired; standard Hub views"),
 (r"Move-In Service Order Create|Move-Out Service creation|Create Service Orders for Move|mass create Move-Out Service Order|Hydrant Move-In", "Move-in/out", S, "Standard move-in/out (SCv2 move flow → S/4) with BRFplus service-order determination (Z_CS_MOVE_SO_DET pattern) and AMI remote branch; hydrant variant as rule", "One decision service replaces nine programs"),
 (r"count of MI and MO|Move-(In|Out) Statistics", "Move-in/out", C, "CDS analytical query on move-in/out documents (source SEW/SCv2 as attribute)", "Report → CDS"),
 (r"mass move-in and move-out|Mass MoveIn|mass Move", "Move-in/out", V, "Standard mass move-in/out via S/4 move APIs driven from a Migration Cockpit staging file or Integration Suite; owner allocation standard (EC70)", "Volume tooling to be confirmed"),
 (r"Owner allocation|Owner Allocation|owner allocation", "Move-in/out", S, "Standard owner allocation (EC70/EC71) + Fiori; CDS report for vacant premises", "Dashboards → standard transactions/CDS"),
 (r"Update Contract Account Details for the Move-Out", "Move-in/out", S, "Standard move-out processing sets payment method/dunning procedure via contract account determination; BRFplus if rules needed", "Enhancement absorbed"),
 # ---------------- AMI-BR3 tools
 (r"Upload AMI CIS|Mueller's Meter Master|Meter Node|Cross Meter Check|Node number|Check the SENTRYX|Integration Performance", "AMI", S, "SMDS replication (flow F1) + ZAMI_RECON reconciliation report + device status query (F7)", "Custom sync/check tools replaced"),
 (r"Get (SO|Order) status from SENTRYX|Get Order status", "AMI", S, "Asynchronous confirmations (F6) and device status query (F7); EAMIDISCMON01 monitor", "Polling tools retired"),
 (r"Send (SO|SOs|Legacy|3rd|Service Orders).*SENTRYX|Remote Disconnection & Reconnection|Service Orders Send to SENTRYX|Send SOs to SENTRYX", "AMI", S, "EAMIDISCSEND01 sends AMI disconnection orders; dunning creates document + order; third-party via disconnection reason; Clevest fallback via service order", "Custom send tools retired"),
 (r"Disconnection Document status|Create Disconnections in Mass|Create reconnection order|Disc docs status|Disconnection Documents that are|Incorrect Statuses of the Disconnection|third party dunning orders|Dunning work order|AMI Exception dashboard|Force MO missing", "AMI / disconnection", S, "Standard disconnection document lifecycle (EC85/EC86, statuses 1/20/21/22/99), mass creation via dunning activity, EAMIDISCRESCH01, FEH, BPEM; monitor EAMIDISCMON01", "Repair/mass tools not needed when lifecycle is standard"),
 (r"AMI Meter Events", "AMI", S, "Standard event service + BRFplus event rules + BPEM/service order (flow F8)", "Replaced"),
 (r"Meter Exchange|SWAP File|scrap removed meters|Update Orders in Mass|Mass Service Order Creation", "AMI / device", T, "Standard device replacement (EG30/EG31) + Migration Cockpit staging for campaigns; thin ABAP Cloud report only if volume tooling proves necessary", "Candidate for retention as clean-core report"),
 (r"Measuring points for AMI|Route Seq|MRU Sequence|Meter reading unit|MRU", "AMI / meter reading", R, "Not required with order-less AMI read identification by device/PoD (flow F4); route sequence irrelevant for AMI meters", "Retired"),
 (r"Legacy Meter Read File|Upload Meter Reading|Meter Reading Upload|Download Meter reading file|Move Billing request file|Missing Reads|open Meter reads|open MROs", "Meter reading", S, "Standard AMI reads (F4) + standard meter reading monitoring (EL29, Fiori Monitor Meter Reading Orders) and BPEM ZEDMR_*", "File tooling retired"),
 (r"Device location details|Device True-Up|Meters for all Device Locations|meter size value|Update Manufacturer Model|tap information|TAP Status|Technical Master data Dashboard|TMD Dashboard|Delete SAP Technical Master|Regional Structure Group|Premise Type|Premise with Deletion|Base period category|Multiple active Meters|Duplicate premise|5yrs inactive premise|active conn by jurisdiction|old premise code|installation and its move-out|multiple installation type|Domestic and irrigation|Meter Read Statistics|Meter and Service Amount", "Technical master data", C, "Fiori apps Manage Connection Objects / Premises / Installations / Devices + CDS analytical queries; mass changes via Migration Cockpit or standard mass maintenance", "Custom TMD reports/dashboards → standard apps and CDS"),
 (r"Create Devices using Vendor file|Physical Inventory file", "Device management", S, "S/4 Migration Cockpit device object (Migrate Your Data) with serial-number profile and classification; e-mail of inventory via CDS/Fiori export", "ZAMI_SMART pattern"),
 (r"Bulk Test and Repair|General Service Order|Meter Service Order|Test Service Order|Service Order Dashboard|Mobility Dashboard|Update Service Order|Schedule Records|connection object in Service Order", "Service orders", S, "Standard IS-U service order creation (EC50 service order types, Fiori Manage Service Orders / Maintenance Orders), SCv2 service request, Clevest closes via Integration Suite", "Dashboards retired"),
 # ---------------- backflow
 (r"Backflow|backflow|Inspection|Re-Certification|Plumber", "Backflow (EAM)", S, "S/4 EAM standard: functional locations (IL01), equipment (IE01), maintenance plans (IP41/IP10), notifications (IW21) and Fiori Manage Maintenance Notifications/Plans; SCv2 case Z_BACKFLOW for customer-facing tracking", "Custom cockpit replaced by standard EAM apps; residual: letters"),
 # ---------------- billing
 (r"Collective (bill|Bill)|collective billing|shipyard|Regular invoice bill|Regular Bill Invoice|High bill account billing|AB Account Billing|schedule background jobs", "Billing", S, "Standard billing/invoicing mass activities (EA38/EA29) with parallel processing and job scheduling (SM36/Cloud ALM job monitoring); collective billing standard (EA26 hierarchy)", "Custom billing automation tools retired"),
 (r"Collective Invoice Reversal|bill reversal tool|Reversal Tool|Mass Reset Clearing", "Billing", S, "Standard mass reversal (EA13 / EAMAREV, EABICO invoicing reversal) and FP07 reset clearing mass", "Standard mass reversal"),
 (r"Consumption [Aa]djustm|ZADJUST|Adjustment history", "Billing – adjustments", T, "Leak/consumption adjustment as BRFplus rule + standard adjustment reversal/manual billing (EA26/EA24); Fiori app on released APIs; approval in Process Automation", "Genuine gap – clean-core rebuild"),
 (r"relief factor|Relief Factor|Solid Waste|solid waste|carts management|Bin ", "Solid waste billing", T, "Non-energy billing standard (installation facts/operands, BRFplus for relief factor); Hampton/Public Works transfers as clean-core report on FI-CA APIs", "Jurisdiction-specific – rebuild clean core"),
 (r"rate category|Rate Category|installation facts|Installation Facts|installati|Update Operand|operand|PWCI", "Billing master data", S, "Standard mass maintenance of installation facts/rate categories (EMMA-free: ES31 mass change, Migration Cockpit staging, or standard BAPI-based mass activity)", "Mass tools → standard mass change"),
 (r"unbilled|uninvoiced|bill block|HCF billed|days in billing cycle|more than one bill|zero consumption|0 consumption|water sales|Sewer charges|Sewer Charges|billed customers|Billed Customers|Total Consumption by Premise|Rate study|Rate Study|monthly billing report|Monthly Billing Report|out of sync documents|documents out of sync|inconsistent final bill|3rd tier estimation", "Billing reporting", C, "Standard monitoring (EA05 outsorting, Fiori Monitor Billing/Invoicing, BPEM) + CDS analytical queries on billing documents", "Reports → CDS/embedded analytics"),
 (r"Billing exceptions monitoring|monitor BPEM|BPEM/EMMA", "Exceptions", S, "Standard BPEM (EMMA, Fiori Manage/Monitor BPEM Cases)", "Standard"),
 (r"Budget bill|Budget Billing|budget bill", "Billing", S, "Standard budget billing plans (EA61/EA62) and Fiori; migration report one-time", "Standard"),
 (r"No read fee", "Billing", S, "Standard FI-CA charge posting via BRFplus-driven event or manual posting; hydrant rule in billing schema", "Absorbed"),
 (r"data source|Data source|BW |BW Info|Excel to Flat File", "BW / analytics", R, "Embedded analytics / CDS; BW 7.4 not carried forward; Datasphere later", "Retired with BW"),
 # ---------------- letters / forms
 (r"Letter|letter|Thank you|Deceased|Notification Completion|Cash Desk Open Drawer", "Correspondence", S, "Standard IS-U correspondence (EA60 correspondence types, print workbench/Adobe forms) triggered from SCv2 case or S/4 Fiori; consolidate letter programs into correspondence types", "Custom letter programs → standard correspondence"),
 (r"Adobe form|Adobe Form", "Forms", T, "Retain as S/4 Adobe forms (re-implemented for S/4 print workbench); consolidate invoice forms into one form with conditional layout and LCRR letters into one form with pipe-type variants", "Forms are required; reduce count"),
 (r"merge spool|Merge spool|Display Adobe forms|display forms|archive adobe forms|PDF forms for bill|dunning PDFs|ZFI_DAILY_DUNFRM|archive and delete the old Files", "Print / output", S, "Standard output management: print document display (EA40/EA60), correspondence container, archived PDFs via ArchiveLink/DMS; Datamatx per-document output via Integration Suite", "Spool tooling retired"),
 # ---------------- master data / address
 ( r"USPS|United States Postal|Street|street|City|postcode|Postal Code|PO Box|Jurisdiction|jurisdiction|Language and Nationali|language in|address data inconsistenc|Address data|address has issues|inconsistency in Business Partner address|inconsistency in BP address|BUT020|ADRC|Mailing address validation|floor value|leading space", "Business partner / address", V, "Standard regional structure (city/street/postal code) with SAP address validation service via Integration Suite (or retained USPS load as one clean-core job); BP consistency via standard CVI/BP consistency reports and Fiori Manage Business Partner", "Consolidate 20+ USPS/address programs into 3 jobs; confirm validation service"),
 (r"account class|Account Determination|Business Area|Business Class|Master data Group|Master Data Group|Interest Keys|Dunning Procedure|dunning procedure|Posting Locks|lock flag|Correspondence Options|Delete Credit Card|slashes", "Contract account", S, "Standard contract account mass change (FPP4) and Fiori Manage Contract Accounts; BRFplus/CDS validation for derived attributes; card data never stored (SEW tokens)", "Mass tools → standard"),
 (r"archiv|Archiv", "Archiving / ILM", S, "Standard SARA/ILM with Fiori Manage Data Archiving; archive information system for lookups", "Job wrappers and list tools retired"),
 # ---------------- FI-CA / collections
 (r"Write off|write off", "FI-CA", S, "Standard write-off simulation/run (FP04M) and SCv2 write_off service", "Standard"),
 (r"Check Lot|check lot|Check Endorsement|Cash Desk|cash desk|Cashier", "FI-CA cash desk", S, "Standard cash desk (FPCD/FPCJ) with receipt printing and cash journal reports", "Standard"),
 (r"Payment Lot|payment files|Post CC Payments|CC Payments Posting|Post ACH Return|duplicate IVR|Reconciliation Report for SEW", "FI-CA payments", S, "Standard payment lot (FP05/FPB7 file transfer), returns lot (FP09), payment lot reconciliation reports; duplicate check via CDS", "Standard"),
 (r"Bank Clearing|GL Summary|G/L documents|Itemization|TRCS|Daily Cash Deposits|fiscal year and period", "FI-CA / GL", C, "Standard FI-CA reconciliation (FPT4 reconciliation key, FPG1 GL transfer, FPO4 open items) and CDS/embedded analytics; TVARVC job automated in standard job", "Reports → standard/CDS"),
 (r"Past Due|past due|Credit Balance|credit balance|Water Balance|Debit/Credit balance|final billed|Final bill|Interest|interest|Locks Report|LPC|partial payment|Telephone List|telephone|Misc\. Contract Account|Mass Metered|Direct debit|not made payments|onboarding|Account Fee|creditworthiness|Creditworthiness|Lift-Up|lift up|enrolled", "Collections reporting", C, "Standard FI-CA reports (FPO4 open item list, FPL9 account balance, dunning history) and CDS analytical queries; Lift-Up eligibility as BRFplus rule", "Reports → standard/CDS"),
 (r"Mass Release and Mass Transfer|posting to multiple accounts|Post Charge/Credit|Get Amount to Post|Screen for posting", "FI-CA postings", S, "Standard document posting (FPE1, transfer FP40) and mass posting via Fiori/upload; SCv2 manual_posting service; approvals in Process Automation", "Standard"),
 (r"Dunning|dunning|Shut-Off|Water Shut", "Collections", S, "Standard dunning procedure/activities incl. AMI disconnection activity; custom dunning table replaced by standard dunning history", "Standard"),
 # ---------------- MM
 (r"Pick Ticket|pick ticket|Return Ticket|return tickets|Storeroom", "MM / storeroom", V, "Standard reservation/goods issue to maintenance order (Fiori Manage Reservations, Post Goods Movement); AME/Cityworks validation via Integration Suite; dashboards only if standard apps insufficient", "Review"),
 (r"Purchasing Document|purchase orders|Material Updates|Update Material|Material Master|Physical Inventory|open quantity|Open Contract Quantities|Parts|parts", "MM", S, "Standard Fiori (Manage Purchase Orders mass create, Mass Maintenance MM17, Manage Stock, Physical Inventory apps)", "Standard"),
 # ---------------- technical / basis
 (r"inconsistent enhancement classes|DST System|background jobs|TVARVC|Presentation Server|Application server|application server", "Technical", R, "Not required in S/4 (SAP Cloud ALM job scheduling, standard file interfaces via Integration Suite)", "Retired"),
 (r"Workflow Errors", "Technical", S, "Standard workflow monitoring (SWI1, Fiori Monitor Workflows)", "Standard"),
]

def classify(o):
    txt = o["name"] + " || " + o["desc"]
    if o["section"] == "Form":
        if re.search(r"Invoice Form|invoice", txt):
            return "Forms", T, "Consolidate all invoice forms into one S/4 Adobe form with conditional layout (services, first-invoice, multi-meter variants)", "≈9 invoice forms → 1"
        if re.search(r"LCRR|Lead and GRR", txt):
            return "Forms", T, "One LCRR letter form with pipe-type variants (data-driven text blocks)", "5 forms → 1"
        if re.search(r"Adjustment Letter", txt):
            return "Forms", T, "One adjustment letter form with reason-driven text blocks (standard correspondence type)", "5 forms → 1"
        return "Forms", T, "Retain as S/4 Adobe form under standard correspondence / output management; merge with similar letters where the layout is shared", "Required output; reduce count"
    for pat, dom, disp, repl, why in RULES:
        if re.search(pat, txt):
            return dom, disp, repl, why
    return "Unclassified", V, "To be mapped in fit-to-standard workshop", ""

for o in objects:
    o["domain"], o["disposition"], o["replacement"], o["rationale"] = classify(o)
    o["rice"] = {"Interface": "I – Interface", "Workflow": "W – Workflow", "Form": "F – Form", "Report/Enhancement": "R/E – Report, tool or enhancement"}[o["section"]]

unc = [o for o in objects if o["domain"] == "Unclassified"]
print("objects", len(objects), "unclassified", len(unc))
for o in unc: print("  ?", o["section"], "|", o["name"][:70], "|", o["desc"][:90])
print(collections.Counter(o["disposition"] for o in objects))
print(collections.Counter(o["section"] for o in objects))

# ------------------------------------------------------------------ Excel
wb = Workbook()
HFILL = PatternFill("solid", fgColor="1B2A49"); HFONT = Font(bold=True, color="FFFFFF", size=10)
thin = Side(style="thin", color="BFC5CC"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
DFILL = {R: "FBECEA", S: "EAF6EE", C: "EAF2FC", P: "FEF5E7", T: "F4ECF7", V: "F2F3F4"}

def sheet(ws, headers, rows, widths):
    ws.append(headers)
    for c in ws[1]: c.fill = HFILL; c.font = HFONT; c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = BORDER
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top"); c.border = BORDER; c.font = Font(size=9)
        d = row[headers.index("Disposition")].value if "Disposition" in headers else None
        if d in DFILL:
            row[headers.index("Disposition")].fill = PatternFill("solid", fgColor=DFILL[d])
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions

# Summary
ws = wb.active; ws.title = "Summary"
ws["A1"] = "NNWW RICEFW Disposition Register – custom developments from RFP Attachment A and their S/4HANA standard replacement"; ws["A1"].font = Font(bold=True, size=13, color="1B2A49")
ws["A2"] = "Source: Attachment A §1.7 Interfaces, §1.8 Workflows, §1.9 Enhancements, §1.10 Reports (duplicate of §1.9, de-duplicated), §1.11 Forms. Dispositions are proposals for the fit-to-standard workshops; ‘Review’ items need a workshop decision."; ws["A2"].alignment = Alignment(wrap_text=True)
ws.merge_cells("A2:H2"); ws.row_dimensions[2].height = 32
ws.append([])
ws.append(["Disposition", "Meaning", "Objects", "Share"])
for c in ws[4]: c.fill = HFILL; c.font = HFONT
MEAN = {R: "Object becomes obsolete (CRM 7.0 / PI 7.5 / BW retired, one-time tool, or need disappears with the standard process)",
        S: "Standard S/4HANA Utilities / FI-CA / EAM / AMI framework functionality covers the requirement",
        C: "Custom report or dashboard replaced by CDS views, embedded analytics or a standard Fiori app",
        P: "Interface or integration logic rebuilt on SAP Integration Suite or delivered through Service Cloud V2 standard services",
        T: "Genuine gap – kept, but rebuilt clean-core (released APIs, BRFplus, ABAP Cloud, BTP) with reduced scope",
        V: "Needs a fit-to-standard workshop decision (volume tooling, jurisdiction-specific rules)"}
cnt = collections.Counter(o["disposition"] for o in objects); total = len(objects)
for d in (R, S, C, P, T, V):
    ws.append([d, MEAN[d], cnt[d], f"{cnt[d]/total:.0%}"]); ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=DFILL[d])
ws.append(["Total", "", total, "100%"]); ws.cell(ws.max_row, 1).font = Font(bold=True)
ws.append([])
ws.append(["By object type", "Retire", "Replace – S/4 standard", "Replace – CDS / Fiori", "Re-platform", "Retain clean-core", "Review", "Total"])
for c in ws[ws.max_row]: c.fill = HFILL; c.font = HFONT
for sec in ("Interface", "Workflow", "Report/Enhancement", "Form"):
    sub = [o for o in objects if o["section"] == sec]; cc = collections.Counter(o["disposition"] for o in sub)
    ws.append([sec, cc[R], cc[S], cc[C], cc[P], cc[T], cc[V], len(sub)])
ws.append([])
ws.append(["By domain", "Retire", "Replace – S/4 standard", "Replace – CDS / Fiori", "Re-platform", "Retain clean-core", "Review", "Total"])
for c in ws[ws.max_row]: c.fill = HFILL; c.font = HFONT
for dom, n in collections.Counter(o["domain"] for o in objects).most_common():
    sub = [o for o in objects if o["domain"] == dom]; cc = collections.Counter(o["disposition"] for o in sub)
    ws.append([dom, cc[R], cc[S], cc[C], cc[P], cc[T], cc[V], n])
for col, w in zip("ABCDEFGH", (34, 60, 14, 14, 14, 14, 10, 10)):
    ws.column_dimensions[col].width = w
for row in ws.iter_rows(min_row=4):
    for c in row: c.alignment = Alignment(wrap_text=True, vertical="top"); c.font = Font(size=9, bold=c.font.bold)
ws.row_dimensions[1].height = 22

# Register (all)
ws2 = wb.create_sheet("Register")
headers = ["#", "Type", "Section / page", "Custom object (Attachment A name)", "Description", "Direction / form type", "Complexity", "Domain", "Disposition", "S/4HANA standard feature / target", "Rationale", "Track", "Workshop decision"]
rows = []
for n, o in enumerate(sorted(objects, key=lambda x: (x["section"] != "Interface", x["section"] != "Workflow", x["section"] != "Report/Enhancement", x["domain"], x["name"])), 1):
    track = "A – SCv2" if o["domain"].startswith("CRM") or o["domain"] in ("Move-in/out", "Correspondence") else ("B – AMI" if o["domain"].startswith("AMI") or o["domain"] in ("Meter reading",) else "Core S/4 conversion")
    rows.append([n, o["rice"], f"{o['section']} p.{o['page']}", o["name"], o["desc"], o["direction"], o["complexity"], o["domain"], o["disposition"], o["replacement"], o["rationale"], track, ""])
sheet(ws2, headers, rows, [5, 14, 16, 38, 60, 12, 10, 22, 22, 60, 36, 14, 18])

# Consolidation moves
ws3 = wb.create_sheet("Consolidation moves")
moves = [
 ["1", "Retire the CRM 7.0 middleware and Interaction Center layer", "≈45 programs (replication, BDoc/queue tools, IR creation, Web UI dashboards, launch points)", "SAP Service Cloud V2 + prepackaged Cloud Integration content; Customer Hub federated views", "Zero custom objects remain for the front office except SCv2 extension fields/rules"],
 ["2", "Replace the AMI-BR3 layer and Sentryx files with the standard AMI framework", "≈30 tools + 9 file/API interfaces", "ISU_AMI_1/2/5, AMS SENTRYX, SMDS, meter reading and connection-status services, event service; 11 iFlows", "2 BAdIs (EN-01 optional, EN-07 guards), BRFplus VEE rules, ZAMI_RECON, ZEDM_VEE_EVENT"],
 ["3", "One BRFplus decision service for move-in/out service-order determination", "9 move-in/out order-creation programs + hydrant tool", "BRFplus Z_CS_MOVE_SO_DET invoked from move processing; remote (AMI) vs field (Clevest) branch", "1 decision table set instead of 10 programs"],
 ["4", "Standard mass activities instead of billing automation tools", "≈12 (collective/regular/high-bill billing, reversal tools, job schedulers)", "EA38/EA29 mass activities, EA13/EAMAREV/EABICO reversal, standard job scheduling", "0 residual"],
 ["5", "CDS analytical queries instead of custom list reports", "≈95 list/monitoring reports across billing, collections, TMD, GIS/HRSD extracts", "Standard CDS views + embedded analytics (Fiori analytical list pages); extracts via Integration Suite", "Report catalogue of ~25 CDS queries"],
 ["6", "Standard correspondence types instead of letter programs", "≈14 letter programs + 57 forms", "EA60 correspondence, Adobe forms consolidated (invoice forms → 1 with conditional layout; LCRR letters → 1 with variants; adjustment letters → 1)", "≈15 forms instead of 57; letters triggered from SCv2 cases"],
 ["7", "Standard EAM for backflow prevention", "≈14 backflow programs/cockpits", "Functional locations, equipment, maintenance plans, notifications, Fiori EAM apps; SCv2 case for customer tracking", "Residual: 1–2 letters, CDS report"],
 ["8", "Integration Suite for all remaining counterparties", "≈55 PI/file/RFC interfaces (HRSD, JCSA, SEW, Clevest, Cityworks, GIS, Datamatx, PromisePay, BoA, MUNIS, AME)", "Cloud Integration iFlows on standard S/4 APIs and CDS extracts; SFTP adapter where counterparties keep files", "Same business content, no custom ABAP interface programs"],
 ["9", "Consolidate USPS/address maintenance", "≈20 initial-load and monthly programs", "3 scheduled jobs (city/postal code/street delta) or SAP address validation service; initial-load variants retired", "3 objects"],
 ["10", "Standard FI-CA functions for payments, cash desk, write-off, refunds", "≈25 FI-CA tools/reports", "FP05/FPB7/FP09 lots, FPCD cash desk, FP04M write-off, FPY1 refunds, FPP4 mass change, FPO4/FPL9 reports", "Residual: solid-waste transfer, PromisePay, DSO flows on Integration Suite"],
]
sheet(ws3, ["#", "Consolidation move", "Custom objects affected (approx.)", "S/4HANA standard / target", "Residual after move"], moves, [5, 48, 40, 70, 44])

# Interfaces view
ws4 = wb.create_sheet("Interfaces")
irows = [[o["name"], o["desc"], o["direction"], o["complexity"], o["domain"], o["disposition"], o["replacement"]] for o in objects if o["section"] == "Interface"]
sheet(ws4, ["Interface", "Description", "Direction", "Complexity", "Domain", "Disposition", "Target on S/4HANA + Integration Suite"], irows, [38, 60, 12, 10, 22, 22, 70])

# Forms view
ws5 = wb.create_sheet("Forms")
frows = [[o["name"], o["direction"], o["desc"], o["complexity"], o["disposition"], o["replacement"]] for o in objects if o["section"] == "Form"]
sheet(ws5, ["Form", "Type", "Description", "Complexity", "Disposition", "Consolidation proposal"], frows, [42, 12, 60, 10, 22, 70])

out = "1-solution-design/NNWW_RICEFW_Disposition_Register_v1.0.xlsx"
wb.save(out); print("written", out)
