# -*- coding: utf-8 -*-
"""NNWW - SAP Service Cloud V2 functional scope by model (16 SCv2 areas), based on the SAP
Service Cloud V2 Solution Guide (Jan 2026), the Utilities add-on guide and the NNWW RFP material.

Usage: python build_nnww_scv2_model_scope.py
"""
import os, sys, collections
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as _AL; _AL.hook_saves()  # SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Functional_Scope_by_Model_v1.2.docx")

IN, LIM, P2, OUT_ = "In scope", "In scope – limited", "Phase 2 option", "Out of scope"

MODELS = [
    dict(n="Functional Locations", d=OUT_,
         sap="Physical location of an object that needs service or maintenance; linked to an account or individual customer; notes, attachments, parties, location and sales data; cases can reference it. Configuration is limited to custom party types. Data Import supported. No S/4 replication iFlow is named in the SAP guide (SG pp.459–461).",
         nnww="NNWW's customer service locations are IS-U premises, connection objects and points of delivery, which the Utilities add-on replicates and shows in the Premise workspace. Network assets (mains, valves, hydrants, pump stations) are maintained in S/4 EAM and Cityworks.",
         why="Premise already covers the customer location; replicating network functional locations would duplicate S/4 / Cityworks data without an SAP-delivered interface.",
         scope=["Not used in phase 1", "Network-related cases (main break, hydrant, valve) carry the Cityworks work order and location as case extension fields"],
         cfg=[], ext=["Case extension fields for Cityworks work-order ID and asset / location reference (SC-X03)"],
         lim=["No named S/4 replication; custom replication would be a new development"],
         open=["Confirm no requirement for asset-level cases beyond Cityworks"]),
    dict(n="Registered Products", d=OUT_,
         sap="Customer-specific instance of a product, usually serialised, with location, parties, warranty and item hierarchy; cases and service orders can reference it; GenAI Registered Product Summary; equipment can be replicated from SAP ERP as registered products (SG pp.17, 623–626).",
         nnww="The 133,500 Sentryx meters and >120,000 valves are IS-U devices. The Utilities add-on shows device, meter reads, AMI ping and remote reconnect live from S/4 in the Premise workspace. Customer-owned backflow devices are held in S/4 EAM.",
         why="Replicating meters as registered products would create a second device master and break the 'federate, don't replicate' principle; the add-on already gives the agent the device view.",
         scope=["Not used in phase 1; meters and valves are viewed through the Premise device view (isu_c4c_v2_device, ami_ping)"],
         cfg=[], ext=["Deep link to S/4 backflow device records from ZBKF cases (SC-X02)"],
         lim=["Not needed for service orders: the NNWW service order carries premise, installation and device as reference fields instead"],
         open=["Revisit only if NNWW adopts S/4 Service Management with warranties"]),
    dict(n="Installed Base (incl. Product Installation Points, Warranties)", d=OUT_,
         sap="Hierarchical arrangement of items installed at a customer location; product installation points (product, quantity, unit) created from installed base, functional location or registered product; warranties assigned to registered products and determined in service orders by webhook (SG pp.453–462).",
         nnww="NNWW's installation structure is the IS-U installation, device location and device, federated from S/4. There is no warranty or product-entitlement process in the RFP.",
         why="No business requirement; the IS-U installation model replaces it.",
         scope=["Not used"], cfg=[], ext=[], lim=["No S/4 replication iFlow named for these objects"], open=[]),
    dict(n="Sales", d=OUT_,
         sap="SCv2 contains no lead, opportunity, sales quote or sales order processing – these are SAP Sales Cloud V2 objects in a shared tenant. Service Quotes (enabled by incident CEC-CRM-SRVQ) replicate with S/4 2025 FPS0+; Customer Returns requires Sales Cloud V2 sales orders (SG pp.392–427).",
         nnww="Attachment A lists CRM Marketing, Sales and Service, but the custom-object inventory shows Interaction Center use only. The Bill of Materials licenses Service Cloud V2 only, not Sales Cloud V2. New-service and construction charges are billed in S/4.",
         why="No licensed product and no evidenced use (decision S-2 in the SCv2 solution document).",
         scope=["No leads, opportunities, campaigns, sales quotes or returns", "Chargeable field work is priced on the SCv2 service order (see 2.15)", "Phase 2 option: SCv2 service quotes for new connections, mapped to the S/4 maintenance service quotation (MSQ1, resource-related quotation) – needs S/4HANA 2025 FPS0+ for quote replication"],
         cfg=[], ext=[], lim=["Sales Cloud V2 would be a new licence"],
         open=["Confirm with NNWW that CRM 7.0 Marketing / Sales is not used today (open item O-1)"]),
    dict(n="Case Management", d=IN,
         sap="Case types copied from SAP's Sample type (Z-code ≤4 characters) with phases and steps (To-Do, Input, Assignment, Approval, Mashup, Autoflow, Feedback), status dictionary and schemas, party schema, service levels and determination, routing to team / employee, e-mail-to-case, parent–child cases, auto-creation monitor (SG pp.364–387).",
         nnww="114,852 account-inquiry calls a year; 156,987 correspondence documents; 35,031 backflow letters; 24,230 LCRR communications (RFP §1.2). CRM 7.0 interaction records and alerts are replaced (42 CRM objects retire).",
         why="Core of the CRM replacement.",
         scope=["16 case types (ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZMOV, ZACC, ZMTR, ZFLD, ZWQL, ZBKF, ZNSV, ZTPJ, ZCMP, ZINC, ZBPM)", "8 resolution techniques R1–R8; 3 status schemas with 7 custom statuses; 5 service levels"],
         cfg=["Case types, flows, number ranges, catalogs, relationship settings", "Status dictionary Z1–Z7 and schemas ZA / ZF / ZR", "Service levels, determination rules, routing rules, party schema"],
         ext=["≈15 case extension fields, validations, determinations, one external hook (SC-X03, SC-X04)", "Case → S/4 order (SC-I03), S/4 events → case (SC-I04), letter request (SC-X01)"],
         lim=["Attribute-specific service levels not supported – one definition per priority", "Closed cases cannot be reopened"],
         open=["See NNWW SCv2 Case Management and Extensibility Design v1.1 for detail"]),
    dict(n="AI Configurations", d=LIM,
         sap="Intelligent Services are embedded without extra licence: case categorisation (≥1,000 categorised cases + 500 per category), case-type determination for e-mail, similar-case recommendation, sentiment (e-mail cases), machine translation, case summarisation, topic analyser, profanity check. Generative AI needs SAP AI Units: case summary, e-mail drafter, account synopsis, registered-product summary, AI duplicate check, business-information extraction, Utilities Insights (premise billed-consumption summary). Joule needs BTP onboarding and an early-adopter sign-up; CX AI Toolkit is a separate licence (SG pp.517–555).",
         nnww="The Bill of Materials includes 75 × 100 SAP AI Units. Several Intelligent Services need training data that NNWW will not have at go-live.",
         why="Use GenAI features covered by AI Units at go-live; switch on trained ML models once SCv2 has enough case history.",
         scope=["Go-live: case summary, e-mail drafter, account synopsis, AI duplicate check (account / individual customer / contact), Utilities Insights consumption summary, business-information extraction for e-mail cases",
                "About 6 months after go-live: case categorisation, case-type determination, similar-case recommendation, sentiment",
                "Not in scope: Joule (early-adopter programme), CX AI Toolkit (not licensed)"],
         cfg=["Activate GenAI (incident CEC-CRM-ML) and assign the GenAI scenario service to roles", "Feature Activation Hub: 'Activate Utilities Insights'", "PII-removal exit for prompts; custom prompts for e-mail drafter (≤500 characters, ≤3 roles)"],
         ext=["None beyond configuration"],
         lim=["Each generation or regeneration consumes one AI transaction – monitor AI Unit usage", "Several features are English-only"],
         open=["Confirm AI Unit budget split between SCv2 and S/4 use cases"]),
    dict(n="Business Flow (Autoflow, Approval, Feedback)", d=IN,
         sap="Autoflow rules on create / update / explicit trigger (≤50 rules per entity; ≤15 AND and 15 OR conditions; e-mail, event-notification and info-notification actions); scheduled autoflow relative to a date (1 hour–180 days; update-field action); rule logs. Approvals for Cases only (≤10 steps, ≤10 approvers, parallel only, no sequential); external approval through SAP Build Process Automation (Cases only). Feedback flow with Qualtrics surveys for Cases (SG pp.557–578).",
         nnww="CRM 7.0 workflows #70–#78 (move validations, post credit, post refund) and several batch follow-up reports. SAP Build Process Automation is licensed for 10 users; Qualtrics is not in the Bill of Materials.",
         why="Autoflow and case approvals replace CRM follow-up logic without code; approvals for S/4 postings outside a case stay in S/4.",
         scope=["Autoflow: SLA escalation to supervisors, acknowledgement / resolution e-mails, timeline events; service-order status changes update the originating case and notify the customer",
                "Scheduled autoflow: reminders for 'Customer Action' after 10 days, callback due, regulatory milestones",
                "Approvals on ZADJ, ZCOL, ZCMP cases (adjustments, holds, waivers)",
                "Feedback: SCv2 e-mail survey link only if a survey tool is available; Qualtrics out of scope"],
         cfg=["Autoflow rules per case type (consolidated – on-create / on-update rules run synchronously)", "Approval conditions and approver determination; approval e-mail templates", "Communication system for event notifications to Integration Suite"],
         ext=["S/4 flexible workflow for manual postings started outside a case (SC-W01)"],
         lim=["Approvals exist only for Cases and cannot be sequential – multi-level adjustment approvals need parallel design or SAP Build Process Automation"],
         open=["Approval thresholds for adjustments, write-offs and waivers"]),
    dict(n="Business Alerts", d=IN,
         sap="Alerts on the Agent Desktop grouped by priority. External alerts for Account, Contract Account, Premise, Contact and Individual Customer (Agent Desktop only), fetched live on every UI load; the Utilities add-on provides a reference S/4 function module (ISU_C4C_V2_ALERTS_GET, Note 3618340) and sample iFlow 'Get Alerts'. Internal alerts are rule-based on Account, Individual Customer or Contact (SG pp.579–585; add-on §1.6).",
         nnww="CRM 7.0 alert objects #214 (alert count) and #221 (priority field, a modification) retire; NNWW needs collections, safety, critical-need, bankruptcy, PromisePay and returned-payment alerts.",
         why="External alerts carry S/4 facts; internal alerts cover SCv2-only facts.",
         scope=["External alerts from S/4 on contract account and premise with priority (red / yellow / green)", "Internal alerts: repeat contacts / open complaint, VIP or key account"],
         cfg=["Copy communication configuration 'Integrate Customer Insights with Alerts'; show the hidden Alerts section by adaptation", "Alert groups and internal alert types with role assignment"],
         ext=["S/4 alert function module and iFlow (SC-E03)"],
         lim=["External alerts are called on every Customer Hub load – keep the S/4 logic fast", "Internal alert rule changes take effect after the weekend run in production"],
         open=["Final alert list and priorities"]),
    dict(n="Products (and Product Groups)", d=LIM,
         sap="Product master with units of measure, sales status, sales organisations, plants and stock; replicated from S/4 ('Replicate Product from SAP S/4HANA'); product groups replicated likewise; manually created products cannot flow to S/4 (SG pp.606–615).",
         nnww="Moves use IS-U rate categories and divisions (isu_c4c_v2_rate_category), not products. SCv2 service orders need service products as order items; in S/4 maintenance service these are SERV materials (maintenance-service products such as a new connection, plus resource-related products for hours and parts).",
         why="Needed only as items on service orders; no sales catalogue.",
         scope=["Replicate the S/4 maintenance-service products used on NNWW service orders: leak investigation, meter test, turn-on / turn-off on request, pressure / flow check, water-quality visit, new connection, meter size change, hydrant meter", "Product groups only if needed for reporting"],
         cfg=["Communication configuration 'Replicate Product from SAP S/4HANA' and iFlow", "Units of measure and sales status schema aligned with S/4"],
         ext=[], lim=["Products are read-only copies of S/4 – maintain prices and texts in S/4"],
         open=["Final list of service products and whether each is chargeable"]),
    dict(n="E-mail and Phone Call Configuration", d=IN,
         sap="Inbound e-mail by server-side auto-forward from NNWW mailboxes to the tenant; channels (≤20 inbound-and-outbound on SAP's default mail transfer agent, 30 MB), e-mail-to-case with case type and default account; default MTA limited to 8,000 outbound e-mails per 24 hours – own SMTP removes channel limits; templates (response, signature, branding, approval); monitoring and reprocess. Live-interaction widget for a third-party telephony provider (≤5 providers; phone, chat, SMS; NOTIFY / ACCEPT / END / TRANSFER events; CAD fields incl. ANI and Custom_1–4; recording link; click-to-call); phone-call activities and call results (SG pp.310–317, 333–345, 586–605, 795–798).",
         nnww="The phone system and IVR are being replaced and need a new SAP interface (Attachment A §1.5); the SOW names Zoom IVR as the contact-centre platform (City voice standard Mitel per IT Standards). 9,571 calls a month. Bills and letters are printed and mailed by Datamatx (1.17 million bills, 156,987 correspondence documents a year).",
         why="E-mail and phone are primary channels; printed correspondence stays in S/4 and Datamatx.",
         scope=["E-mail channels for customer service, billing, collections, water quality and backflow mailboxes (City Microsoft 365 auto-forward)", "Templates: NNWW branding, signatures, acknowledgement, status update, resolution, approval", "CTI widget for the new contact-centre platform: screen-pop on ANI, IVR account and intent in Custom_1–4, recording link, click-to-call; chat through the same provider", "Phone-call activities with NNWW call results"],
         cfg=["Mail transfer agent decision (default vs. City SMTP relay)", "Channel verification, trusted domains, MIME allow-list", "CTI provider URL and CSP source; live-interaction widget settings; phone-call results"],
         ext=["CTI adapter with the selected vendor (SC-I01)"],
         lim=["8,000 outbound e-mails per day on the default MTA – use City SMTP if bulk notifications are planned", "Letter interactions via OpenText are not licensed – letters use S/4 (SC-X01)"],
         open=["Contact-centre vendor selection and SCv2 adapter availability"]),
    dict(n="Extensibility", d=IN,
         sap="Adaptation (fields, sections, tabs, buttons), extension fields (≤150 per root, ≤30 per child entity), custom logic (validations ≤20, determinations ≤10 per entity, external pre / post hooks – restricted availability), dynamic property rules, page layouts, custom code lists, mashups, custom services (≤30), custom timeline events (≤30), integration exits on SAP iFlows (SG pp.75–160, 293–295).",
         nnww="RFP §1.1 and §2.2.2 require clean core and minimal customisation; BTP is limited to Integration Suite in the NNWW design.",
         why="Needed for NNWW-specific data and rules, kept to no-code layers where possible.",
         scope=["Seven-layer model L1–L7 applied to Case, Move-in, Move-out, Premise, Contract Account, Business Partner", "Developments on the master list D1–D9, G10–G12 (see Development Register v1.0 and Case / Extensibility Design v1.2)"],
         cfg=["Page layouts per role; dynamic property rules; custom code lists"],
         ext=["Extension fields and mappings (SC-X03), custom logic (SC-X04), mashups (SC-X02), letter service (SC-X01)"],
         lim=["Custom logic needs SAP enablement by support ticket", "SAP Build Apps not included under 100 SCv2 users"],
         open=["Request custom-logic enablement in sprint 1"]),
    dict(n="Contacts (and customer model)", d=IN,
         sap="Contacts represent a person's relationship to a corporate account (only for accounts), can belong to several accounts, with departments, functions and VIP flags; B2C persons are Individual Customers; all are business partners; in-person interactions work only with individual customers (SG pp.287–290, 312).",
         nnww="Residential customers are persons; commercial, government and landlord customers are organisations with property managers and authorised parties. BP replication with S/4 is bidirectional.",
         why="Needed for the customer model and for BP replication.",
         scope=["Individual Customers for residential persons; Accounts for organisations (commercial, government, landlords, HOAs)", "Contacts for property managers, authorised parties and billing contacts of organisations", "Relationships: landlord–tenant, authorised party, critical-need contact (extension)"],
         cfg=["Contact departments, functions, VIP", "BP role and relationship mapping in the master-data integration", "AI duplicate check for accounts, individual customers, contacts"],
         ext=["Relationship and preference extension fields (SC-X03); duplicate / SSN validations (SC-X04)"],
         lim=["Contacts cannot be kept for individual customers – authorised parties of residential customers are modelled as relationships", "Walk-in (in-person) interactions only for individual customers"],
         open=["Confirm how commercial walk-in visits are logged"]),
    dict(n="Notes (and Attachments)", d=IN,
         sap="Note types (Z-codes, 2–4 characters) assigned per business service with internal flag, update and delete rules and maximum count; note templates for cases (HTML with placeholders); attachment and link types per business service; MIME allow-list; files up to 200 MB. Case notes can be imported; attachments cannot (SG pp.657, 713–724).",
         nnww="CRM interaction-record notes are migrated for 24 months (SC-C01). City imaging standard is Laserfiche (IT Standards). Moves and account changes need proof documents (lease, death certificate, bankruptcy order).",
         why="Structured notes and document evidence are needed for audits and regulatory cases.",
         scope=["Note types: customer statement, internal note, resolution, field note, regulatory note", "Note templates: identity verification, adjustment justification, disconnection-hold decision", "Attachment types: ownership / lease proof, death certificate, bankruptcy order, photo, water-quality result; Laserfiche link type for documents held in the City repository"],
         cfg=["Note types and assignment per service (Case, Account, Individual Customer)", "Note templates (Feature Activation Hub)", "Attachment / link types and MIME allow-list"],
         ext=["Migration of CRM notes as case notes / interactions (SC-C01)"],
         lim=["Imported records take the importing user and date; attachments must be migrated separately or linked", "Timeline events are kept 2 years in production"],
         open=["Retention policy for attachments vs. Laserfiche"]),
    dict(n="Service Categories", d=IN,
         sap="Service catalogs with up to 4 category levels, linked to case, e-mail, chat and phone call; used for data capture, reporting, SLA determination and ML categorisation; category IDs cannot be changed; a deactivated catalog or category cannot be reactivated; translation and Data Import available (SG pp.388–391).",
         nnww="Replaces CRM 7.0 interaction-record class / action codes; drives routing, service levels and reporting for the 16 case types.",
         why="Required for consistent categorisation and SLA determination.",
         scope=["One catalog per case type family (billing & payments, customer & account, metering & field, regulatory), 3–4 levels", "Categories also on e-mail, chat and phone-call activities"],
         cfg=["Catalog definition and assignment to case types while in draft", "Import category hierarchy from the workshop workbook"],
         ext=[], lim=["IDs are permanent and deactivation is irreversible – finalise the design before import", "A catalog can only be added to a case type while the type is in draft"],
         open=["Map CRM class / action codes to the new categories for history migration"]),
    dict(n="Service Orders", d=IN,
         sap="SCv2 service orders (enabled by incident CEC-CRM-SRVO) are created from the worklist or the agent desktop and replicate bidirectionally with S/4HANA Service (S/4 2022+): outbound 'Replicate Service Order to External System', iFlow 'Replicate service order from SAP Service Cloud Version 2 to SAP S/4HANA' (API_SERVICE_ORDER_SRV); inbound ServiceOrderNotification_Out and iFlow 'Replicate Service Order from SAP S/4HANA to SAP Service Cloud Version 2', which has a 'Support for Utilities' application-extension (ProcessDirect) hook. Cancelling in SCv2 rejects the S/4 order. In S/4HANA, SAP's 'Maintenance Service for Utilities' replaces the IS-U customer-service / work-management integration: a maintenance service order (MSO1, item MSI1) automatically creates the PM order through an order-type mapping (MSO1 + MSI1 → PM01), and bills through FI-CA (supported from S/4HANA 2023 FPS00 with restrictions, so available in the S/4HANA 2025 target) (SG pp.402–419; SCv2 S/4 integration guide pp.9–12; SAP Maintenance Service for Utilities cookbook, S/4HANA 2023).",
         nnww="Customer-requested field work (leaks, meter tests, turn-on / off on request, pressure, water quality, new service) is dispatched to Clevest, which today receives PM / IS-U orders by RFC and returns completions (interfaces #35–#38). The RFP requires that a cancellation in SAP removes the job from the technician's queue (§1.2). The Readiness Check (July 2025) was run against S/4HANA 2023; the SOW now sets S/4HANA 2025 on RISE as the target.",
         why="Creating the order in SCv2 and replicating it with SAP-delivered integration to an S/4 maintenance service order – which creates the PM order Clevest executes – gives the agent one order object with live status, uses SAP's strategic utilities work-management model, and replaces a custom case-to-order interface.",
         scope=["Front-office field work is created as an SCv2 service order from the customer / case context and replicated to S/4 as a maintenance service order that generates the PM order",
                "System-generated orders stay in S/4 and are not created in SCv2: move-in / move-out determination (SC-E01), AMI disconnection / reconnection, dunning, periodic meter replacement, AMI alerts",
                "Chargeable work (new connection, meter test fee, hydrant meter) billed from the maintenance service order to the FI-CA contract account",
                "Agent sees order status, planned dates and user status in SCv2; S/4-only orders remain visible through the premise service-order count and a deep link"],
         flow=[
             ("1 Create", "SCv2", "Agent creates the service order (NNWW order type, priority, service product item) from the customer / case context; premise, installation and device in extension fields; validations check premise and duplicate open orders"),
             ("2 Replicate", "Integration Suite", "Outbound 'Replicate Service Order to External System' → SAP iFlow to S/4 (API_SERVICE_ORDER_SRV); NNWW extensibility iFlow maps the utilities reference objects"),
             ("3 Order in S/4", "S/4HANA Service", "Maintenance service order MSO1 with item MSI1 (item category per process); order-type and priority mapping create the PM order (NNWW PM order types)"),
             ("4 Dispatch", "Integration Suite → Clevest", "PM order sent to Clevest on standard PM order APIs (re-platformed interfaces #35–#38)"),
             ("5 Complete", "Clevest → S/4", "Confirmation and completion on the PM order; status flows to the maintenance service order item"),
             ("6 Status back", "S/4 → SCv2", "ServiceOrderNotification_Out → SAP iFlow with utilities application extension → SCv2 order status, user status, planned dates; autoflow updates the case and notifies the customer"),
             ("7 Bill", "S/4 FI-CA", "Chargeable items released for billing (billing on completion or resource-related) → billing document → FI-CA contract account"),
             ("8 Cancel", "SCv2 → S/4 → Clevest", "Cancel in SCv2 rejects the S/4 order; the PM order is set to 'do not execute' and the job is withdrawn from Clevest"),
         ],
         cfg=["SCv2: enable service orders (incident CEC-CRM-SRVO); order types, priorities, user statuses, item categories, rejection reasons, party schema; value mappings; communication configuration 'Integrate Service Order with External System'",
              "S/4HANA Service: organisational model, partner processing (IS-U device sold-to access sequence IUEQ), item-based accounting, FI-CA as open-item accounting, SERV service products, transaction type MSO1 / item MSI1, order-type and priority mapping to PM, billing (BSVO / SVOB)",
              "SAP Notes 3246547 (IS-U integration with S/4HANA Service) and 3330419 (service restrictions documented for S/4HANA 2023; re-check for 2025)"],
         ext=["Utilities application-extension and extensibility iFlows for premise, installation, device and connection object (replaces the custom case-to-order interface; SC-I03 re-scoped, Medium)",
              "Service-order header extension fields and validations (SC-X03, SC-X04); autoflow from order status to case",
              "Clevest interface re-platformed on standard PM APIs (unchanged scope)"],
         lim=["Extension fields only on the service-order header; items cannot be changed after replication (delete and re-add)",
              "Pricing and warranty webhook values are not replicated – S/4 recalculates",
              "FI-CA integration of the maintenance service order has restrictions documented for S/4HANA 2023 (Note 3330419), to be re-checked for the 2025 target",
              "Two order objects to monitor (maintenance service order and PM order); S/4HANA Service must be configured and its licence coverage confirmed"],
         open=["Confirm S/4HANA Service is covered by the Cloud ERP Private licence",
               "Confirm Clevest works unchanged on PM orders generated from maintenance service orders",
               "Agree which order types start in SCv2 and which stay S/4-generated",
               "Verify case → service order linkage (document flow) in the tenant release"]),
    dict(n="Forms and Documents", d=LIM,
         sap="Forms: drag-and-drop data-entry forms on a case (per case type, up to 5 variants, controls incl. tables and buttons; button and data-source calls through Cloud Integration; export / import across tenants). Business Documents: semantic back-end records on a case with Post / Lookup actions through Cloud Integration; document extraction is beta. Output Management: PDF form templates (Adobe .xdp) and main templates for printing SCv2 entities. Library: shared files and folders. Neither Forms nor Business Documents supports collecting personal data (SG pp.428–452, 616–622, 766–775).",
         nnww="NNWW's 57 bill, dunning and letter forms (Attachment A §1.11) are S/4 Adobe forms printed by Datamatx and stay in S/4. Structured intake is needed for water-quality complaints, leak-adjustment requests, backflow disputes and main-break reports.",
         why="Forms give structured intake without code; customer correspondence remains S/4 output.",
         scope=["Forms on ZWQL, ZADJ, ZBKF and ZINC cases (non-personal technical data only)", "Library for CSR reference material (rate schedules, policies, scripts)", "Business Documents: phase 2 option for an adjustment request posted to S/4", "SCv2 Output Management not used – letters via S/4 (SC-X01)"],
         cfg=["Form designer, categories and assignment to case types", "Form Integration outbound configuration if a form button calls S/4", "Library folders and access"],
         ext=["Optional form lookup iFlow (premise / meter details) through Integration Suite"],
         lim=["No personal data in forms or business documents", "Document extraction is beta"],
         open=["Final list of intake forms per case type"]),
]

# ================================================================= figure: service order flow
FIG = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2")
os.makedirs(FIG, exist_ok=True)
FIG_SO = os.path.join(FIG, "fig_service_order_flow.png")
fig, ax = plt.subplots(figsize=(15, 6.2), dpi=170)
ax.set_xlim(0, 15); ax.set_ylim(-0.3, 6.2); ax.axis("off")
ax.text(0.1, 6.1, "Figure 1 – NNWW service order: created in SCv2, executed through S/4HANA Service, PM and Clevest",
        fontsize=11.5, fontweight="bold", color="#1C1F1D", va="top")
lanes = [("Agent · SCv2", "#E8F4EC", "#1B8A4C"), ("Integration Suite", "#FDF3E3", "#C07A12"),
         ("S/4HANA Service + PM + FI-CA", "#E6EEF7", "#2F5F8F"), ("Clevest field mobile", "#F1F2F1", "#6B716D")]
lh = 1.3
for i, (nm, fc, ec) in enumerate(lanes):
    y = 5.4 - (i + 1) * lh
    ax.add_patch(FancyBboxPatch((0.1, y), 14.8, lh - 0.08, boxstyle="round,pad=0,rounding_size=0.05", fc=fc, ec=ec, lw=1, alpha=0.55))
    ax.text(0.25, y + lh / 2 - 0.04, nm, fontsize=8.6, fontweight="bold", color="#1C1F1D", va="center")


def st(n, lane, x, txt, w=1.85):
    y = 5.4 - (lane + 1) * lh + 0.14
    ax.add_patch(FancyBboxPatch((x, y), w, lh - 0.36, boxstyle="round,pad=0.02,rounding_size=0.08", fc="white", ec="#3D4A42", lw=1.1))
    ax.text(x + 0.08, y + lh - 0.44, str(n), fontsize=8, fontweight="bold", color="#1B8A4C", va="top")
    ax.text(x + 0.3, y + lh - 0.44, txt, fontsize=6.9, color="#1C1F1D", va="top", linespacing=1.25)
    return (x, y, w)


def link(a, b, lab=None, lx=None, ly=None):
    (x1, y1, w1), (x2, y2, w2) = a, b
    h = lh - 0.36
    if abs(y1 - y2) < 0.01:
        p1, p2 = (x1 + w1, y1 + h / 2), (x2, y2 + h / 2)
    elif y2 < y1:
        p1, p2 = (x1 + w1 / 2, y1), (x2 + w2 / 2, y2 + h)
    else:
        p1, p2 = (x1 + w1 / 2, y1 + h), (x2 + w2 / 2, y2)
    ax.add_patch(FancyArrowPatch(p1, p2, arrowstyle="->", mutation_scale=11, color="#3D4A42", lw=1.2, shrinkA=2, shrinkB=2))
    if lab:
        ax.text(lx, ly, lab, fontsize=6.6, color="#3D4A42", ha="center", bbox=dict(boxstyle="round,pad=0.1", fc="white", ec="none"))


s1 = st(1, 0, 1.9, "Create service order\nfrom case / customer;\nproduct item, premise")
s2 = st(2, 1, 2.3, "Replicate to S/4\n(API_SERVICE_ORDER_SRV)\n+ NNWW extension iFlow", w=2.1)
s3 = st(3, 2, 4.4, "Maintenance service\norder MSO1 / MSI1 →\nPM order (type mapping)")
s4 = st(4, 3, 6.5, "Dispatch, schedule,\nexecute, complete\n(PM order)")
s5 = st(5, 2, 8.6, "PM confirmation →\nMSO item status;\nbilling → FI-CA")
s6 = st(6, 1, 10.7, "ServiceOrderNotif._Out\n→ SAP iFlow + utilities\napplication extension")
s7 = st(7, 0, 12.8, "Order status in SCv2;\nautoflow updates case\nand notifies customer", w=1.95)
link(s1, s2); link(s2, s3); link(s3, s4, "PM order via\nIntegration Suite", 5.85, 1.35); link(s4, s5, "completion", 8.45, 1.35)
link(s5, s6); link(s6, s7)
ax.text(7.5, -0.2, "Cancel in SCv2 → S/4 order rejected → PM order 'do not execute' → job withdrawn from Clevest.  System-generated orders "
        "(move determination, AMI disconnect / reconnect, dunning, meter replacement) are created in S/4, not in SCv2.",
        ha="center", fontsize=7.3, color="#1C1F1D", style="italic")
fig.savefig(FIG_SO, bbox_inches="tight", facecolor="white")
plt.close(fig)

# ================================================================= document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Functional Scope by Model", "v1.2  |  11 December 2026")
D.title("Service Cloud V2 – Functional Scope by Model", "Scope of 16 SAP Service Cloud Version 2 areas for Newport News Waterworks, based on SAP standard capability and the RFP",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Functional Scope by Model v1.1 – draft for fit-to-standard workshops"],
    ["SAP sources", "Solution Guide for SAP Service Cloud Version 2 (Jan 2026) – cited as SG with page; SAP Service Cloud Version 2, Add-On for Utilities (Jan 2026); SAP Service Cloud Version 2 Integration Guide for SAP S/4HANA (Sep 2026); SAP S/4HANA Maintenance Service for Utilities cookbook (S/4HANA 2023 reference edition, applied to the S/4HANA 2025 target)"],
    ["NNWW sources", "RFP (§1.1, §1.2, §2.2), Attachment A (§1.5 channels, §1.7 interfaces, §1.9 custom objects, §1.11 forms), Bill of Materials, City IT Standards, RICEFW Register v1.0"],
    ["Companion documents", "NNWW SCv2 Solution Design v1.1; NNWW SCv2 Case Management and Extensibility Design v1.1 (aligned on the service-order position)"],
], [1.5, 5.5], size=8.5)
D.table(["Version", "Change"], [
    ["v1.0", "Initial scope of 16 areas"],
    ["v1.2", "Development references restated on the master list D1–D9, G10–G12 (Development Register v1.0, Configuration Guide v1.4); earlier SC IDs replaced by the build or by what the item now is (configuration, standard integration, outside SvC, data migration)"],
    ["v1.1", "Service Orders moved to In scope: front-office field work is created in SCv2 and replicated to an S/4HANA maintenance service order that generates the PM order executed in Clevest (§2.15, Figure 1). Products moved to In scope – limited (service products for order items). Sales, Registered Products, Business Flow and licensing checklist updated accordingly."],
], [0.8, 6.2], size=8)

D.h("1. Scope Summary", 1)
cnt = collections.Counter(m["d"] for m in MODELS)
D.body(f"Of the 16 areas, {cnt[IN]} are in scope, {cnt[LIM]} are in scope with a limited feature set and {cnt[OUT_]} are out of scope for NNWW. The out-of-scope areas are functional locations, registered products, installed base and Sales: for a water utility the Utilities add-on's premise, contract account and device views replace the product-centric asset model, and no Sales Cloud licence exists. Service orders are in scope – customer-requested field work is created in SCv2 and executed through S/4HANA Service, PM orders and Clevest.")
D.table(["#", "Model", "Scope", "Why", "Key configuration / extension"],
        [[i, m["n"], m["d"], m["why"], "; ".join((m["cfg"][:1] + m["ext"][:1])) or "—"] for i, m in enumerate(MODELS, 1)],
        [0.3, 1.35, 0.85, 2.45, 2.05], size=7.4, bold_col=2, bold_vals=("In scope",))

D.h("2. Scope by Model", 1)
for i, m in enumerate(MODELS, 1):
    D.h(f"2.{i} {m['n']}", 2)
    D.table(["Scope decision", "Reason"], [[m["d"], m["why"]]], [1.4, 5.6], size=8, bold_col=0, bold_vals=("In scope", "Out", "Phase"))
    D.body(m["sap"], bold_lead="SAP standard:")
    D.body(m["nnww"], bold_lead="NNWW context:")
    if m.get("flow"):
        D.figure(FIG_SO, "Figure 1 – NNWW service order flow across SCv2, Integration Suite, S/4HANA and Clevest", 7.0)
        D.table(["Step", "System", "What happens"], [list(f) for f in m["flow"]], [0.9, 1.4, 4.7], size=7.8)
    for lead, key in (("In scope for NNWW:", "scope"), ("Configuration:", "cfg"), ("Extensions / integration:", "ext"), ("Limits to plan for:", "lim"), ("Open points:", "open")):
        if m[key]:
            D.body("", bold_lead=lead).paragraph_format.space_after = 0
            for x in m[key]:
                D.bullet(x)

D.h("3. Licensing and Enablement Checklist", 1)
D.table(["Item", "Needed for", "Status"], [
    ["SAP Service Cloud V2 + Utilities add-on (50 users)", "All in-scope areas", "In Bill of Materials – confirm named-user count"],
    ["SAP AI Units (75 × 100)", "Generative AI features", "In Bill of Materials; activate via incident CEC-CRM-ML"],
    ["SAP Build Process Automation (10 users)", "External case approvals (optional)", "In Bill of Materials"],
    ["Custom logic enablement", "Validations, determinations, external hooks", "Support ticket to SAP"],
    ["SCv2 service orders enablement", "Service Orders", "Incident CEC-CRM-SRVO"],
    ["S/4HANA Service (maintenance service order)", "Service Orders, chargeable field work", "Confirm coverage under SAP Cloud ERP Private licence"],
    ["Joule", "AI assistant", "Not planned – early-adopter programme"],
    ["SAP CX AI Toolkit, Qualtrics, SAP Sales Cloud V2, OpenText letters", "Not in NNWW scope", "Not licensed"],
    ["Third-party contact-centre platform", "CTI, chat, SMS", "Vendor selection pending"],
], [2.6, 2.3, 2.1], size=8)

D.save(OUT)
print(OUT, dict(cnt))
