# -*- coding: utf-8 -*-
"""NNWW SCv2 BPD Catalogue v2.0 (final for approval).

v2.0 is built on Catalogue v1.6. What is new:
- per BPD: what it covers, use cases, SCv2 scope items, S/4HANA and integration items, CTI touchpoints;
- new BPD-09 Agent Desktop, Channels and Contact Center (with the CTI integration chapter);
  BPD-03 keeps the case framework and complaints;
- one SCv2 scope matrix (feature area -> BPD, in scope / option / not used);
- process coverage for the 59 processes plus the two proposals 1.8 (SC-I07) and 1.9 (SC-I08).
Epics, features and stories stay in the BPD Workshop Pack v1.1 and the SAFe backlog workbook.
Usage: python tools/build_nnww_scv2_bpd_catalogue_v20.py
"""
import os
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "NNWW_SCv2_BPD_Catalogue_v2.0.docx")
DATE = "17 December 2026"

# id, title, chapters, approver, co-approver, wave, processes, case types, developments, epic
BPDS = [
    ("BPD-01", "Customer and Account Master Data", "CS-01, CS-02", "Customer Service", "Billing", 1,
     "3.1–3.7, 9.4", "ZACC", "G10", "EP-01 Unified customer and account master in SCv2"),
    ("BPD-02", "Move-In, Move-Out and Transfer", "CS-03, CS-04, CS-05", "Customer Service", "Metering & AMI", 1,
     "4.1–4.8", "ZMOV", "D1, D2", "EP-02 Guided move-in, move-out and transfer with automatic field orders"),
    ("BPD-03", "Case Management and Complaints", "CS-07, CS-13", "Customer Service", "—", 1,
     "2.1, 2.2, 2.4, 2.5", "Case framework for all 16 types; ZCMP, ZBPM", "D4, D3 + D7 (thank-you letter)",
     "EP-03 Case management with service levels, routing and approvals"),
    ("BPD-04", "Billing Inquiries, Corrections and Exceptions", "CS-08, CS-20", "Billing", "—", 1,
     "2.3, 6.1–6.5", "ZBIL, ZHBL, ZADJ", "D9, D3, D7, D4", "EP-04 Billing inquiry resolution and bill corrections"),
    ("BPD-05", "Payments, Collections and Third-Party Jurisdictions", "CS-09, CS-16", "Credit & Collections", "—", 1,
     "7.1–7.7, 10.1", "ZPAY, ZCOL, ZTPJ", "G11, D6, G12 (alerts A01–A05)", "EP-05 Payments, arrangements and collections"),
    ("BPD-06", "Metering, AMI and Field Service Orders", "CS-10, CS-11, CS-14, CS-15", "Field Services / Metering", "Engineering", 2,
     "5.1–5.6, 8.1, 8.2, 8.5, 10.2, 10.3", "ZMTR, ZFLD, ZNSV, ZINC", "D5, D4 (leak events)", "EP-06 Metering inquiries and field service orders"),
    ("BPD-07", "Water Quality, Backflow and Regulatory Cases", "CS-12", "Water Quality / Cross-Connection", "—", 2,
     "8.3, 8.4", "ZWQL, ZBKF", "—", "EP-07 Regulatory water-quality and backflow cases"),
    ("BPD-08", "Customer Communications and Self-Service", "CS-17, CS-18", "Customer Service", "IT (SEW portal / IVR)", 2,
     "9.1–9.3", "— (uses ZMOV, ZPAY for exceptions)", "D3, D7", "EP-08 Consistent customer communications and self-service"),
    ("BPD-09", "Agent Desktop, Channels and Contact Center (incl. CTI)", "CS-06, CS-19, CS-21 + new CTI chapter", "Customer Service",
     "IT (telephony / Zoom)", 1, "1.1–1.7, 11.1, 11.2; proposals 1.8, 1.9", "— (creates interactions; cases through BPD-03 types)",
     "D8, G12, SC-I07, SC-I08", "EP-09 Omnichannel agent desktop and contact center"),
]

# per BPD: covers, use cases (id, use case, who / trigger, result), SCv2 scope items, S/4 and integration, CTI touchpoint, decisions
DETAIL = {
"BPD-01": dict(
    covers="Who the customer is and how the account is set up: residential customers, businesses, contacts, landlords and "
           "authorised parties, addresses, billing preferences, bank data, locks and consent. Everything is mastered with S/4HANA and "
           "replicated both ways.",
    uc=[("UC-01.1", "Create a new customer for an unknown caller", "CSR, during a call", "Business partner created in SCv2 and in S/4; duplicate warning if a match exists"),
        ("UC-01.2", "Change the mailing address", "CSR, customer request", "Address checked against USPS (G10) and posted to S/4"),
        ("UC-01.3", "Add a landlord, property manager or authorised party", "CSR, signed form received", "Relationship Z01 / Z02 on the account; evidence attached"),
        ("UC-01.4", "Switch to paperless billing", "CSR or customer", "Invoice delivery changed in S/4; confirmation e-mail"),
        ("UC-01.5", "Add bank details for ACH direct debit", "CSR", "Bank data created in S/4; only last 4 digits shown"),
        ("UC-01.6", "Set or remove a dunning or billing lock", "Collections specialist", "Lock with reason and dates in S/4; CSR role cannot change locks"),
        ("UC-01.7", "Record consent or opt-out for SMS and e-mail", "CSR", "Consent stored with date and channel; opted-out customers excluded"),
        ("UC-01.8", "Report a deceased customer or name change", "CSR, family or customer", "ZACC case with evidence (ZDTH); back office completes in S/4")],
    scv2=["Individual customer, account (organisation) and contact", "Relationships and party roles Z01 landlord / property manager, Z02 authorised party",
          "Utilities Customer Hub – contract account panel: invoice delivery, bank data, locks", "Premise and point of delivery views (replicated from S/4)",
          "Duplicate check", "Communication preferences and consent", "Personal data masking and data protection settings", "Number ranges aligned with S/4",
          "Address entry: type-ahead only with SAP Data Quality Management (G10 option B)"],
    s4="Business partner and contract account replication (SAP-delivered iFlows); S/4 regional structure with USPS data (G10 option A); "
       "audit through ISU_C4C_V2_AUDIT.",
    cti="Screen-pop opens the customer found by phone number (BPD-09); an unknown caller starts UC-01.1.",
    dec="Person vs organisation model; authorised-party rules; identification rule; duplicate policy; stand-alone contract-account creation; "
        "who may set locks; G10 option (IN-09)."),
"BPD-02": dict(
    covers="Starting, stopping and moving water, sewer and solid-waste service in one contact, with the right field order created "
           "automatically and the final account set up correctly.",
    uc=[("UC-02.1", "Move-in at a premise with a meter", "CSR, new tenant", "Move-in document, contract, deposit and account in S/4; turn-on order (D1)"),
        ("UC-02.2", "Move-in at a premise without a meter", "CSR", "Install-meter order instead of turn-on (D1)"),
        ("UC-02.3", "Move-out with forwarding address and final bill", "CSR, leaving customer", "Final read, final account payment method and dunning defaults (D1)"),
        ("UC-02.4", "Transfer service to a new NNWW address", "CSR", "Move-out and move-in together; deposit transferred"),
        ("UC-02.5", "Change a move date or reverse a wrong move", "CSR / back office", "Orders rescheduled or cancelled; reason recorded"),
        ("UC-02.6", "Tenant leaves a landlord premise", "S/4 owner allocation", "Premise reverts to the owner; S/4 app opened from the case"),
        ("UC-02.7", "Portal move fails validation", "SEW portal", "ZMOV case created for follow-up"),
        ("UC-02.8", "Mass, hydrant or bankruptcy move", "Back office in S/4", "Same rules as agent moves (D2); outcome on the case")],
    scv2=["Utilities guided move-in, move-out and transfer (dry-run)", "Move settings: date threshold, address type, default services, deposit",
          "Terms and conditions text in the move", "Move wizard alerts (A01 critical need, A07 lead service line)", "Case type ZMOV for exceptions only",
          "Deep link to S/4 owner allocation"],
    s4="isu_c4c_v2_move service; BRFplus order-type and final-account rule (D1); mass, portal and hydrant programs without the CRM leg (D2).",
    cti="Caller is identified before the move starts; the move is logged on the phone-call interaction.",
    dec="Deposit rules; order determination; sewer / solid-waste in the wizard (SAP confirmation); backdating limits; final-read method; reversal rights."),
"BPD-03": dict(
    covers="The case model used by every BPD: case types, categories, statuses, service levels, routing, escalation, approvals, "
           "notes, attachments, forms and the library. Also complaints, claims and compliments, and cases created by S/4 events.",
    uc=[("UC-03.1", "Create a case with type and category", "Any agent", "Service level assigned; case routed to the team queue"),
        ("UC-03.2", "Case passes its due time", "System", "Supervisor notified; case marked escalated"),
        ("UC-03.3", "Hand a case to another team", "Agent", "Case re-routed; history and notes kept"),
        ("UC-03.4", "Formal complaint needs an approved response", "Agent / supervisor", "ZCMP waits in approval; cannot close until approved"),
        ("UC-03.5", "Customer gives a compliment", "Agent", "Compliment recorded; thank-you letter requested (D3 / D7)"),
        ("UC-03.6", "S/4 back-office exception needs a customer contact", "S/4 event (D4)", "ZBPM case created and routed to Billing; no duplicates"),
        ("UC-03.7", "Agent attaches evidence and adds notes", "Agent", "Attachment type and note type rules applied; retention per City policy"),
        ("UC-03.8", "Close a case", "Agent", "Resolution category mandatory; customer informed (BPD-08)")],
    scv2=["16 case types and their page layouts", "Case catalogs and categories (up to 4 levels)", "Status schemas ZA / ZF / ZR",
          "Service levels and determination; escalation", "Routing rules, queues and nine service units", "Case approval step",
          "Related and parent–child cases", "Notes, attachment and link types", "Forms framework and Library", "Autoflow and workflow rules",
          "Mandatory fields and validations"],
    s4="System-generated cases from S/4 events (D4); letters through S/4 correspondence (D3, optional request from case D7).",
    cti="A case created during a call is linked to the phone-call interaction automatically.",
    dec="Case vs interaction rule; SLA values; team structure; approval thresholds; complaint categories and timelines."),
"BPD-04": dict(
    covers="Explaining bills and correcting them from the front office: invoices, consumption, high-bill investigations, reversal and "
           "rebill, budget billing, adjustments with approval, and back-office exceptions (BPEM).",
    uc=[("UC-04.1", "Customer asks why the bill is higher", "CSR", "Invoice, consumption history and Sentryx usage by link explained in one call"),
        ("UC-04.2", "High-bill investigation", "Billing specialist", "ZHBL case with steps; meter test order if needed (BPD-06)"),
        ("UC-04.3", "Wrong read on the bill", "Billing specialist", "Invoice reversed and rebilled with corrected read; reason mandatory"),
        ("UC-04.4", "Leak adjustment request", "CSR → Billing", "ZADJ with form FRM_ADJ; approval by amount band before posting"),
        ("UC-04.5", "Set up budget billing", "CSR", "Plan simulated and created in S/4"),
        ("UC-04.6", "Send an invoice copy", "CSR", "PDF e-mailed from the case; logged on the timeline"),
        ("UC-04.7", "Look at back-office exceptions", "Billing specialist", "BPEM cases listed with notes; processed in S/4 by deep link")],
    scv2=["Customer Hub billing: recent invoices with PDF, billed consumption", "Feature 'Utilities - Invoice Reversal'", "Create invoice action",
          "Budget billing plan", "BPEM exceptions tab", "Case types ZBIL, ZHBL, ZADJ with approval by amount band"],
    s4="Reversal and rebill, adjustments and budget billing posted in S/4; letters by S/4 correspondence (D3, D7); BPA approval flow only if still wanted (D9).",
    cti="Bill questions are the largest contact reason; agents pick contact reason CR_BILL or CR_HBL at wrap-up (BPD-09).",
    dec="Adjustment types and approval limits; high-bill steps; leak-adjustment policy; BPEM categories that need customer contact."),
"BPD-05": dict(
    covers="Payments, payment arrangements, deposits, dunning and disconnection, reconnection after payment, refunds, and the "
           "third-party jurisdictions (HRSD, James City County, York County).",
    uc=[("UC-05.1", "Balance and last payment question", "CSR", "Open items, payments and aging shown at once"),
        ("UC-05.2", "Take a card payment", "CSR", "PCI payment page by link (embedded page G11 optional); no card data in SAP"),
        ("UC-05.3", "Promise to pay to avoid disconnection", "CSR", "Dunning suspended until the due date"),
        ("UC-05.4", "Instalment plan", "CSR / collections", "Plan created in S/4 within the rules"),
        ("UC-05.5", "Medical or critical-need hold", "CSR → supervisor", "ZCOL case with approval; account locked while waiting"),
        ("UC-05.6", "Customer paid after disconnection", "CSR", "Reconnection order and status from S/4 told to the customer"),
        ("UC-05.7", "Release or refund a deposit", "CSR / billing", "Release or refund posted in S/4"),
        ("UC-05.8", "Question about an HRSD cut-off", "CSR", "Third-party disconnection document shown; ZTPJ case for disputes")],
    scv2=["Financials: open items, payments, aging", "Payment arrangements: promise to pay, instalment plans", "Collections: dunning history, disconnection documents, locks",
          "Deposits", "Business alerts A01–A05", "Case types ZPAY, ZCOL, ZTPJ; ZCOL approval", "collections@ mailbox restricted by channel organisation"],
    s4="FI-CA payments, arrangements, dunning and disconnection in S/4; alert logic (G12); PromisePay status (D6, optional); payment gateway to S/4 (G11).",
    cti="IVR may authenticate the caller and pass the contract account and intent (BPD-09); IVR self-service payments stay in BPD-08.",
    dec="Arrangement eligibility; hold and waiver approvals; card-payment channel (PCI); agent vs third-party responsibilities."),
"BPD-06": dict(
    covers="Meter and usage questions, customer reads, leak alerts, and all field work: service orders from SCv2 to S/4HANA Service and "
           "PM, executed in Clevest, plus new service requests and main breaks.",
    uc=[("UC-06.1", "Customer reads the meter", "CSR", "Read saved in S/4 after the plausibility check"),
        ("UC-06.2", "Hourly usage question", "CSR", "Sentryx opened by link; no interval data stored in SCv2"),
        ("UC-06.3", "Leak alert from AMI", "S/4 event (D4)", "Case created and customer contacted before the bill"),
        ("UC-06.4", "Meter test or leak investigation visit", "CSR", "Service order → S/4 maintenance order → PM → Clevest; status back to the case"),
        ("UC-06.5", "Customer cancels the visit", "CSR", "Order cancelled; Clevest job withdrawn"),
        ("UC-06.6", "New connection or meter upsize", "Engineering", "ZNSV case with intake and chargeable order billed to FI-CA"),
        ("UC-06.7", "Main break with many callers", "Dispatcher", "Parent ZINC case, child cases, mass update to customers"),
        ("UC-06.8", "Cityworks work order linked", "Cityworks (D5)", "Work-order number shown on the case")],
    scv2=["Meter reading entry (reasons 02, 09, 10)", "Services and consumption views; devices", "Service orders: order types, products, replication to S/4",
          "Status 'Field Work Completed' and notification", "Parent–child cases; form FRM_INC", "Sentryx URL mashup", "Case types ZMTR, ZFLD, ZNSV, ZINC"],
    s4="SAP-delivered service-order integration to S/4HANA Service and PM; Clevest from PM; Cityworks number (D5); AMI events in S/4 (outside SvC).",
    cti="During a main break the IVR can play a message; callers are linked to the parent case (BPD-09 decision).",
    dec="AMI alerts that create cases; customer-read rules; meter-test fee; order types started in SCv2; S/4HANA Service licence; parent-case trigger."),
"BPD-07": dict(
    covers="Water-quality complaints, lead service line (LCRR) inquiries and backflow / cross-connection cases with regulatory time "
           "limits, evidence and review before closure.",
    uc=[("UC-07.1", "Discoloured water complaint", "CSR", "ZWQL case with intake form; visit order; regulatory service level"),
        ("UC-07.2", "Possible health risk", "CSR", "SL-URG; routed to Water Quality at once"),
        ("UC-07.3", "Lead service line question", "CSR", "Alert A07 shown; ZWQL inquiry with standard answer or follow-up"),
        ("UC-07.4", "Backflow test overdue or disputed", "Cross-connection team", "ZBKF case with form FRM_BKF; S/4 device record by link"),
        ("UC-07.5", "Regulatory review before closure", "Water Quality lead", "Case closes only after review; evidence retained")],
    scv2=["Case types ZWQL and ZBKF; schema ZR", "Service levels SL-URG and SL-REG", "Forms FRM_WQ and FRM_BKF", "Attachment types ZPHO, ZWQR; restricted note type ZREG",
          "waterquality@ and backflow@ mailboxes", "Alerts A07–A09"],
    s4="Backflow devices in S/4; visit orders through the BPD-06 service-order model.",
    cti="Water-quality calls may need a priority queue in Zoom (BPD-09 decision).",
    dec="Regulatory milestones; evidence and retention; escalation to Water Quality."),
"BPD-08": dict(
    covers="Letters, e-mail notifications and templates, correspondence history, surveys, and the self-service channels (SEW portal and "
           "IVR) that work on S/4 APIs and raise exceptions as cases.",
    uc=[("UC-08.1", "Agent requests a standard letter", "CSR", "Letter produced by S/4 (D3), request from the case (D7 optional); logged"),
        ("UC-08.2", "Case resolved – customer informed", "System", "Branded e-mail template sent; logged on the timeline"),
        ("UC-08.3", "Field order completed – customer informed", "System", "Notification e-mail from the case status"),
        ("UC-08.4", "Survey after case closure", "System", "Survey sent, except critical-need customers"),
        ("UC-08.5", "Portal request fails", "SEW portal", "Exception case (ZMOV / ZPAY) for follow-up"),
        ("UC-08.6", "IVR self-service payment arrangement", "Customer in IVR", "Created in S/4 by API; visible to agents")],
    scv2=["E-mail templates and branding", "Notification autoflows", "Correspondence history (S/4 via the Customer Hub)", "Surveys",
          "SCv2 Output Management – not used (letters from S/4)"],
    s4="S/4 correspondence with Datamatx (D3); SEW portal and Zoom IVR integrate with S/4 through API Management (outside SvC).",
    cti="IVR self-service is here; the hand-off from IVR to an agent is in BPD-09.",
    dec="Letter catalogue; e-mail vs print; template ownership; self-service scope; exception routing."),
"BPD-09": dict(
    covers="Everything the agent uses to talk to the customer: the agent desktop and Customer Hub, identification and verification, "
           "phone with CTI (Zoom Contact Center), e-mail, chat, SMS and walk-in, interaction recording and contact reasons, alerts, "
           "knowledge and AI assist, and supervision and contact reporting.",
    uc=[("UC-09.1", "Known caller", "Inbound call (CTI)", "Customer Hub opens on accept; phone-call interaction created automatically"),
        ("UC-09.2", "Caller already verified in the IVR", "IVR hand-off", "Contract account and intent shown from call data; verification shortened"),
        ("UC-09.3", "Unknown number or several matches", "Inbound call", "Agent searches and links the interaction to the right customer"),
        ("UC-09.4", "Warm transfer to Billing", "CSR", "Call and context move; second agent sees the same interaction"),
        ("UC-09.5", "Callback to the customer", "CSR, task due", "Outbound call from the widget; outbound interaction logged"),
        ("UC-09.6", "Walk-in customer at the lobby", "Lobby agent", "In-person interaction (ZWLK) from the Interaction Log"),
        ("UC-09.7", "E-mail to billing@", "Customer", "Case in the Billing queue; acknowledgement sent"),
        ("UC-09.8", "Website chat", "Customer", "Chat interaction with transcript; case if follow-up is needed"),
        ("UC-09.9", "Customer texts about a leak", "SMS", "Option A: agent session; option SC-I07: case created and number sent by SMS"),
        ("UC-09.10", "Agent opens a customer with alerts", "CSR", "Critical-need, disconnection-pending and other alerts shown first (G12)"),
        ("UC-09.11", "Supervisor manages the queue", "Supervisor", "Backlog and SLA visible; work reassigned"),
        ("UC-09.12", "Count contacts by reason and channel", "Manager", "Reports R1–R6; contact reasons CR_*"),
        ("UC-09.13", "CTI widget is down", "CSR", "Call logged in the Interaction Log; gap measured (SC-I08 only if needed)")],
    scv2=["Agent desktop, home page and Customer Hub", "Live Activity Center and Live Interaction Widget Settings (up to 5 providers)",
          "CTI integration: client-side events, call payloads, Content Security Policy", "Phone call, chat and messaging interactions; Interaction Log",
          "General setting 'Create Activity from Interaction'", "E-mail channel and mailboxes", "Chat and SMS through a provider",
          "Timeline configuration", "Business alerts (S/4) and internal alerts", "Knowledge base; Joule and AI summaries",
          "Queues and agent worklists", "Analytics stories, Query Designer, contact reports", "Business roles CSR, lobby agent, supervisor"],
    s4="Zoom Contact Center adapter only if no delivered SvC V2 adapter (D8); alert logic in S/4 (G12); SMS to case (SC-I07, proposal); "
       "automatic interaction from case (SC-I08, conditional).",
    cti="This BPD owns the CTI business design – see the CTI chapter below.",
    dec="Verification policy; first-contact-only requests; contact reasons; recording link; transfer types; channel hours; SMS go-live or "
        "Phase 2 (IN-16); consent (IN-17); SC-I08 (IN-18); KPI set and targets."),
}

# CTI chapter in BPD-09: business items the BPD decides; technical design stays in D8 / CTI guide
CTI = [
    ("Identification", "Search by caller number (ANI) on accept; one match opens the Customer Hub; several matches show a list; no match opens search"),
    ("IVR hand-off", "Which call data the IVR passes (contract account, intent, verified flag) and how many fields are used"),
    ("Verification", "Which steps the agent may skip when the IVR verified the caller"),
    ("Interaction", "Phone-call interaction created automatically for inbound and outbound calls; outbound needs the accept message from the adapter"),
    ("Transfer", "Warm and cold transfer rules; what the second agent sees"),
    ("Outbound", "Click-to-dial from the customer; caller ID shown to customers; callbacks from tasks"),
    ("Wrap-up", "Contact reason at the end of each call; after-call work time"),
    ("Recording", "Link to the Zoom recording on the interaction; consent message in the IVR; retention"),
    ("Failure", "What agents do when the widget is down: log the call in the Interaction Log"),
    ("Volumes and service", "About 9,600 calls a month; screen-pop target under 2 seconds; service-level targets per queue"),
]

# SCv2 scope matrix: feature area, status, BPD
SCOPE = [
    ("Individual customer, account, contact, relationships", "In scope", "BPD-01"),
    ("Utilities Customer Hub (contract account, financials, services)", "In scope", "BPD-01, 04, 05, 06"),
    ("Utilities move-in, move-out, transfer", "In scope", "BPD-02"),
    ("Case management: types, catalogs, statuses, SLA, routing, approvals", "In scope", "BPD-03"),
    ("Forms, notes, attachments, library", "In scope", "BPD-03"),
    ("Autoflow and workflow rules", "In scope", "BPD-03"),
    ("Billing views, invoice reversal, budget billing, BPEM tab", "In scope", "BPD-04"),
    ("Payment arrangements, collections, deposits", "In scope", "BPD-05"),
    ("Meter reading entry, consumption", "In scope", "BPD-06"),
    ("Service orders with S/4HANA Service", "In scope (licence to confirm)", "BPD-06"),
    ("E-mail templates, notifications, surveys", "In scope", "BPD-08"),
    ("Agent desktop, Live Activity Center, CTI", "In scope", "BPD-09"),
    ("E-mail channel", "In scope", "BPD-09"),
    ("Chat", "In scope (provider to select)", "BPD-09"),
    ("SMS / messaging", "Option (IN-16)", "BPD-09"),
    ("Interactions, Interaction Log, timeline", "In scope", "BPD-09"),
    ("Business alerts", "In scope", "BPD-09 (with BPD-05)"),
    ("Knowledge base, Joule and AI summaries", "In scope", "BPD-09"),
    ("Analytics stories and contact reports", "In scope", "BPD-09"),
    ("Address type-ahead with SAP Data Quality Management", "Option (G10 option B)", "BPD-01"),
    ("SCv2 Output Management (PDF letters)", "Not used – letters from S/4", "BPD-08"),
    ("Social media channels", "Not used", "—"),
    ("SCv2 customer self-service portal", "Not used – SEW portal", "BPD-08"),
    ("Registered products / installed base", "Not used – premise and devices from S/4", "—"),
    ("Service contracts and entitlements", "Not used", "—"),
    ("Marketing campaigns", "Not in scope", "—"),
]

# process -> BPD (v2.0); 1.x and 11.x move from BPD-03 to BPD-09
PROC = {}
for p in ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8*", "1.9*", "11.1", "11.2"]:
    PROC[p] = "BPD-09"
for p in ["2.1", "2.2", "2.4", "2.5"]:
    PROC[p] = "BPD-03"
for p in ["2.3", "6.1", "6.2", "6.3", "6.4", "6.5"]:
    PROC[p] = "BPD-04"
for p in ["3.1", "3.2", "3.3", "3.4", "3.5", "3.6", "3.7", "9.4"]:
    PROC[p] = "BPD-01"
for p in [f"4.{i}" for i in range(1, 9)]:
    PROC[p] = "BPD-02"
for p in [f"7.{i}" for i in range(1, 8)] + ["10.1"]:
    PROC[p] = "BPD-05"
for p in [f"5.{i}" for i in range(1, 7)] + ["8.1", "8.2", "8.5", "10.2", "10.3"]:
    PROC[p] = "BPD-06"
for p in ["8.3", "8.4"]:
    PROC[p] = "BPD-07"
for p in ["9.1", "9.2", "9.3"]:
    PROC[p] = "BPD-08"
assert len([p for p in PROC if not p.endswith("*")]) == 59, len(PROC)


def keep_rows(t):
    for row in t.rows:
        pr = row._tr.get_or_add_trPr()
        el = OxmlElement("w:cantSplit"); el.set(qn("w:val"), "true"); pr.append(el)
    return t


d = BrandedDoc("Newport News Waterworks  |  SCv2 BPD Catalogue", f"v2.0  |  {DATE}")


def table(*a, **k):
    return keep_rows(d.table(*a, **k))


d.title("Business Process Design (BPD) Catalogue",
        "Final BPD set for the SAP Service Cloud V2 front office at Newport News Waterworks",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 BPD Catalogue v2.0 – final for approval"],
    ["Change in v2.0", "For each BPD: what it covers, use cases, SCv2 scope items, S/4HANA and integration items and the CTI touchpoint. "
                       "New BPD-09 Agent Desktop, Channels and Contact Center with the CTI chapter; BPD-03 keeps the case framework and complaints. "
                       "SCv2 scope matrix added. Proposals SC-I07 and SC-I08 placed in BPD-09."],
    ["Earlier versions", "v1.0 21 process BPDs; v1.1 8 consolidated BPDs; v1.2 forms; v1.3 SAFe backlog; v1.4 companion documents; "
                         "v1.5 master development list D1–D9, G10–G12; v1.6 G10 options"],
    ["Basis", "Solution Design v2.0 (59 processes, developments, integration); Configuration Guide v1.5; Development Register v1.2; "
              "Integration Register v1.2"],
    ["Backlog", "Epics, features and stories per BPD stay in the BPD Workshop Pack v1.1 and the SAFe backlog workbook; "
                "BPD-09 takes features FE-03.1, FE-03.4 and FE-03.5 from EP-03"],
], [1.4, 5.6])

d.h("1. Summary", 1)
d.body("NNWW approves 9 BPDs and 2 companion documents – 11 sign-offs. Every one of the 59 processes belongs to one BPD, and the two "
       "proposals (1.8 SMS to case, 1.9 automatic interaction) are placed in BPD-09 until NNWW decides on them.")
d.body("Recommended. Add a ninth BPD for the agent desktop and contact center. In v1.6 BPD-03 held five chapters and 13 processes, "
       "and it mixed two different designs: how agents talk to customers (channels, CTI, identification, contact reporting) and how "
       "follow-up work is managed (cases). The contact-center design also needs the telephony team and the Zoom vendor, and it has the "
       "longest lead time. A separate BPD-09 keeps both documents under 40 pages and lets the CTI work start first.", "Agent desktop BPD.")
d.body("Yes. The BPD covers the business side of CTI: how callers are identified, what the IVR passes, verification, transfers, "
       "callbacks, wrap-up, recording and what to do when the widget is down. The technical design (adapter, payloads, security, "
       "Content Security Policy) stays in the D8 design and the CTI configuration guide, which the BPD references.", "CTI in the BPD.")
table(["", "v1.6", "v2.0"], [
    ["BPDs", "8", "9"], ["Companion documents for approval", "2", "2"], ["Total sign-offs", "10", "11"],
    ["Processes covered", "59", "59 + 2 proposals"], ["Use cases listed", "—", str(sum(len(v["uc"]) for v in DETAIL.values()))],
], [3.0, 2.0, 2.0])

d.h("2. Final BPD Set", 1).paragraph_format.page_break_before = True
table(["BPD", "Title", "Chapters (former BPDs)", "Approver", "Co-approver", "Wave"],
      [[b[0], b[1], b[2], b[3], b[4], str(b[5])] for b in BPDS], [0.6, 2.1, 1.5, 1.25, 1.1, 0.45])
table(["BPD", "Processes", "Case types", "Developments", "Epic"],
      [[b[0], b[6], b[7], b[8], b[9]] for b in BPDS], [0.6, 1.4, 1.5, 1.3, 2.2], size=7.5)
d.body("Rules: one BPD per approving owner; processes on the same SAP objects stay together; regulatory content keeps its own BPD; "
       "each BPD stays under about 40 pages. Minimum option (if NNWW wants the fewest documents): BPD-09 joins BPD-03 and BPD-08 in one "
       "'Customer Service Operations' document – not recommended, because it would pass 70 pages and depend on the CTI vendor.")

d.h("3. What Each BPD Covers", 1)
for b in BPDS:
    x = DETAIL[b[0]]
    h = d.h(f"{b[0]} {b[1]}", 2)
    if b[0] != "BPD-01":
        h.paragraph_format.page_break_before = True
    d.body(x["covers"], "Covers.")
    d.body(f"{b[3]}" + (f" with {b[4]}" if b[4] != "—" else "") + f"; wave {b[5]}; chapters {b[2]}; processes {b[6]}.", "Approval.")
    d.h("Use cases", 3)
    table(["ID", "Use case", "Who / trigger", "Result"], [list(u) for u in x["uc"]], [0.7, 2.0, 1.5, 2.8], size=7.8)
    d.h("SCv2 scope items", 3)
    for s in x["scv2"]:
        d.bullet(s)
    table(["Area", "Content"], [
        ["S/4HANA and integration", x["s4"]],
        ["Developments", b[8]],
        ["CTI touchpoint", x["cti"]],
        ["Key decisions", x["dec"]],
    ], [1.6, 5.4], size=7.8)
    if b[0] == "BPD-09":
        d.h("CTI chapter – what the BPD decides", 3)
        d.body("The contact-center platform is Zoom Contact Center. If Zoom has a delivered SvC V2 adapter it is configured; otherwise D8 "
               "builds it. Tests with the dummy adapter showed that ringing and accepting a phone call work in SCv2; the chat and SMS tests are still open.")
        table(["Topic", "Business rule to agree in the workshop"], [list(c) for c in CTI], [1.5, 5.5], size=7.8)
        d.h("Chapters", 3)
        table(["Ch.", "Chapter", "Content"], [
            ["1", "Agent desktop and customer identification (CS-06)", "Home page, Customer Hub, search, verification, knowledge, AI assist"],
            ["2", "Phone and CTI (new)", "Zoom Contact Center, IVR hand-off, screen-pop, transfers, callbacks, wrap-up, recording"],
            ["3", "Digital and walk-in channels (CS-06)", "E-mail mailboxes, chat, SMS option, lobby walk-ins"],
            ["4", "Alerts and customer insights (CS-19)", "S/4 alerts with priority, internal alerts"],
            ["5", "Supervision and contact reporting (CS-21)", "Queues, SLA dashboards, contact reasons, reports R1–R6, agent activity"],
        ], [0.4, 2.6, 4.0], size=7.8)

d.h("4. SCv2 Scope Matrix", 1)
d.body("Each SCv2 feature area has one BPD that designs it. 'Option' needs an NNWW decision; 'Not used' is a design decision that the "
       "BPD records.")
table(["SCv2 feature area", "Scope", "Designed in"], [list(s) for s in SCOPE], [3.6, 2.0, 1.4], size=7.8)

d.h("5. Process Coverage", 1)
d.body("Every level-3 process belongs to exactly one BPD. * marks the two proposals; they are not counted in the 59.")
items = sorted(PROC.items(), key=lambda kv: [int(n) for n in kv[0].rstrip("*").split(".")])
half = (len(items) + 1) // 2
rows = []
for i in range(half):
    l = items[i]; r = items[half + i] if half + i < len(items) else ("", "")
    rows.append([l[0], l[1], r[0], r[1]])
table(["Process", "BPD", "Process", "BPD"], rows, [1.2, 2.3, 1.2, 2.3], size=7.8)
d.h("5.1 Changes from v1.6", 2)
table(["Item", "v1.6", "v2.0"], [
    ["Processes 1.1–1.7 (contact handling, alerts)", "BPD-03", "BPD-09"],
    ["Processes 11.1, 11.2 (supervision, statistics)", "BPD-03", "BPD-09"],
    ["Proposals 1.8 (SC-I07), 1.9 (SC-I08)", "—", "BPD-09"],
    ["Developments D8 and G12", "BPD-03", "BPD-09 (G12 also BPD-05)"],
    ["Surveys", "BPD-03 / BPD-08", "BPD-08"],
    ["BPD-03 title", "Customer Interaction and Case Management", "Case Management and Complaints"],
], [3.2, 1.9, 1.9], size=7.8)

d.h("6. Companion Documents and Approval Plan", 1)
table(["ID", "Document", "Approval"], [
    ["SDD-01", "SCv2 Solution Design – Processes, Developments, Integration v2.0 (with annexes: functional scope, case and extensibility, "
               "Development Register v1.2 and FDD-TDD pack, security, data migration, AI)", "NNWW IT + Customer Service – one package sign-off"],
    ["SDD-03", "SCv2 Test Strategy v1.0 and test cases", "NNWW test lead"],
    ["SDD-02", "SCv2 Configuration Guide v1.5", "None (integrator-owned)"],
    ["Working", "BPD Workshop Pack v1.1, questionnaires, SAFe backlog", "None"],
], [0.8, 4.4, 1.8], size=7.8)
table(["Wave", "BPDs", "Sign-off"], [
    ["1", "BPD-09 first (CTI lead time), then BPD-01, BPD-02, BPD-03, BPD-04, BPD-05", "One sign-off per BPD after its last chapter workshop"],
    ["2", "BPD-06, BPD-07, BPD-08", "One sign-off per BPD"],
], [0.6, 4.4, 2.0], size=7.8)
d.body("Each BPD follows the Nammiai BPD Template v1.0: overview, design areas per chapter, process flows, controls and impacts "
       "(FRICE-W with D / G / SC IDs, exceptions, decisions).")

d.save(OUT)
print(OUT)
