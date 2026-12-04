# -*- coding: utf-8 -*-
"""CRM processes on Service Cloud V2 – no-development fit and required developments, v1.1.

Takes the four-lever analysis of the 3 Dec 2026 note "NNWW – CRM Processes on Service Cloud V2: No-Development
Fit and Required Developments" (builds D1–D9) and reconciles it with:
  * the SOW (custom integrations beyond SAP-delivered content need explicit agreement; Zoom IVR named),
  * the Service Cloud V2-only scope (AMI / MDM integration with S/4HANA removed),
  * the development register IDs (SC-xxx) used in the Build Plan and the v1.0 fit.
Adds development details per build: trigger, design, objects, SOW classification, indicative effort, test, fallback.

Usage: python build_uc_scv2_crm_process_fit_v11.py
"""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
OUT = os.path.join(SC, "Utility_Client_SCv2_CRM_Process_Fit_No_Development_v1.1.docx")
OUT_X = os.path.join(SC, "Utility_Client_SCv2_CRM_Process_Fit_No_Development_v1.1.xlsx")
DATE = datetime.date.today().strftime("%d %B %Y")

# ---------------------------------------------------------------- levers
LEVERS = [
    ("1. Retire", "Anything that exists only because CRM kept its own copy of ECC data: replication, queues, BDocs, CRM products, interaction-record status repair", "None"),
    ("2. Standard Utilities add-on", "Contract account (financials, payments, locks, bank data, security deposits, invoice reversal); payment arrangements (instalment plan, promise to pay, budget billing, payment plan); premise (customers, services, billed consumption, meter reading, service orders, exceptions, disconnection documents); guided move-in, move-out and transfer with dry run; utilities search; external alerts", "Scoping, code lists, communication arrangements, SAP-delivered integration flows, S/4HANA notes"),
    ("3. SvC configuration", "Case types and categories, routing and workflow rules, service levels, Agent Inbox, timeline, extension fields, screen adaptation, e-mail templates, standard analytics", "Administrator settings, transported by change project"),
    ("4. Link or mashup to S/4HANA", "Occasional back-office tasks: FI-CA document posting, correspondence, owner allocation, backflow notifications, meter-read monitoring, non-premise service orders", "Link definition with contract account or premise as parameter; Fiori launchpad role; SSO through Cloud Identity Services"),
]

# ---------------------------------------------------------------- process fit (area, process, no-dev answer, lever, gap)
FIT = [
    # A. Agent dashboards and tools
    ("A", "Billing Dashboard: enter, correct and reverse readings", "Premise > Meter Reading: create, edit, validate, estimate, override, multiple readings (reading reasons 02, 09, 10; other reasons in S/4HANA by link)", "2 (+4)", ""),
    ("A", "Billing Dashboard: reverse invoice", "Contract Account: full or partial invoice reversal; hidden by adaptation for roles that must not reverse", "2", ""),
    ("A", "Billing Dashboard: meter-read monitoring, create invoice", "S/4HANA meter-reading and billing apps opened by link", "4", ""),
    ("A", "FI Dashboard", "Contract Account: balances, financials, payments, locks, bank data, security deposits, all four payment arrangements", "2", ""),
    ("A", "Post charge or credit at contract account / contract", "S/4HANA FI-CA document posting by link; reason logged on the case (replaces the BP contact)", "4", "D9 if approval on the case is wanted"),
    ("A", "Customer Letter Dashboard and the seven letter reports", "S/4HANA correspondence by link with the contract account; letters and forms stay in S/4HANA", "4", "D3 required; D7 optional"),
    ("A", "Service Order Dashboard", "Premise > Service Orders: create and edit by premise, meter or device location; test and operation orders by link", "2 + 4", ""),
    ("A", "Mobility Dashboard (order closing)", "Not a front-office task – stays with Clevest and S/4HANA", "1 (for agents)", ""),
    ("A", "Owner Allocation Dashboard", "S/4HANA owner allocation by link with the premise; standard IS-U owner allocation moves the owner in at tenant move-out", "4", ""),
    ("A", "Backflow Notifications Cockpit", "S/4HANA notification app by link, only if customer service handles backflow calls", "4", ""),
    ("A", "Correct implausible read; call EL27", "Meter Reading tab; utilities search by meter serial number replaces the EL27 jump", "2", ""),
    ("A", "Billed consumption history", "Premise > Billed Consumption and consumption graph", "2", ""),
    ("A", "Data Environment program", "Premise view: customers, services, devices, contracts", "2", ""),
    ("A", "Hydrant full install; hydrant move-in tool", "Device installation in S/4HANA by link, then the standard guided move-in on the hydrant premise; Hydrant case type with permit-number extension field", "4 then 2", "D2 keeps the one-step tool"),
    ("A", "IC alert priority; customer alert count", "Add-on external alerts, case priority and workflow-rule notifications", "2 + 3", ""),
    # B. Move-in and move-out
    ("B", "Move-in, move-out, transfer by an agent", "Guided move processes with dry run, meter reading, security deposit, mailing address and the Work Orders card", "2", ""),
    ("B", "Automatic turn-on versus install-meter order", "The move raises the service order; choosing the order type by whether a meter exists is City logic", "2", "D1"),
    ("B", "Outgoing payment method on the final account", "Agent sets it in the Contract Account step of the move-out", "2", "D1 to default it"),
    ("B", "Workflows: create, reverse, date change for move-in / move-out", "Create and change are standard; validations from the dry run and standard S/4HANA checks; deposit standard; reversal to verify (else in S/4HANA by link)", "2", "D1 for dunning and payment-method defaults"),
    ("B", "Owner move-in workflow", "Standard IS-U owner allocation in S/4HANA", "4", ""),
    ("B", "Post credit and post refund approval workflows", "Standard FI-CA check-and-approval (dual control) in S/4HANA; approver in My Inbox", "S/4 config (verify)", "D9 if it does not fit"),
    ("B", "Mass move-in / move-out; owner-allocation mass tool", "No mass function in the front office; stays a back-office job", "—", "D2"),
    ("B", "Portal move-outs and move-in requests from SEW", "Stays an S/4HANA integration; agent sees the resulting contract and service order on the premise", "—", "D2"),
    # C. Interaction records and contacts
    ("C", "Contact for move date change; bankruptcy contacts", "Agent adds a case or note; the move document shows on the premise", "3", "D4 to automate"),
    ("C", "Interaction record on instalment-plan deactivation", "Logged on the case when the agent deactivates in the add-on; batch deactivation in S/4HANA is not", "2 + 3", "D4"),
    ("C", "Mass creation of interaction records", "Case import with the standard data import tool", "3", ""),
    ("C", "Cityworks work-order number on the record", "Agent types it into an extension field on the case", "3", "D5 to automate"),
    ("C", "Set records completed; archived-contract mapping; record file upload", "Retire – case status is native", "1", ""),
    # D–G. Plumbing, addresses, channels
    ("D–G", "All 20 middleware and replication tools", "Retire", "1", ""),
    ("D–G", "USPS city / ZIP loads; address fix reports", "Postal reference data in the standard S/4HANA regional structure, or SAP Data Quality Management if licensed (not on the Bill of Materials)", "3 (verify)", ""),
    ("D–G", "Mailing-address validation on the CRM screen", "Standard account address maintenance; S/4HANA is system of record", "2", ""),
    ("D–G", "Zoom Contact Center screen-pop and call logging (Zoom named in the SOW)", "Standard SvC third-party CTI integration if Zoom ships an SvC V2 adapter", "3", "D8 if it does not"),
    ("D–G", "SEW IVR payments", "Unchanged; payments post to S/4HANA and show in Contract Account payments", "2", ""),
    ("D–G", "Agent-taken card payments", "Agent uses the City's PCI-compliant payment page (SEW) by link; no card data in SvC", "4", "SC-F01 only if an embedded page is wanted"),
    ("D–G", "PromisePay", "Interfaces stay with S/4HANA; agents see payments and locks in the Contract Account", "2", "D6 to show plan status"),
    ("D–G", "22 customer KPIs to Confluence", "Case KPIs from SvC standard analytics; billing and collection KPIs stay in S/4HANA reporting", "3", ""),
]
AREA = {"A": "A. Agent dashboards and tools", "B": "B. Move-in and move-out", "C": "C. Interaction records and contacts", "D–G": "D–G. Plumbing, addresses, channels"}

# ---------------------------------------------------------------- required developments with details
# id, build, register ID, where, needed, SOW class, effort (indicative person-days), replaces, trigger, design, objects / APIs, test, if not built, check first
SOW_S4 = "S/4HANA workstream (Track 1 / 2) – needed with any front office; not SvC scope"
SOW_T3 = "Track 3 custom integration – out of scope unless explicitly agreed (WRICEF inventory, change control §4.5.1)"
DEVS = [
    ("D1", "Move-in / move-out defaults and order-type rule", "SC-E01, SC-E02", "S/4HANA (BRFplus, released enhancement spots)", "Required", SOW_S4, "8–15",
     "Install-meter scenario report; contract-account update at move-out; validation parts of the six move workflows",
     "Move-in, move-out or transfer submitted from the SvC guided move, from SEW or from a mass run",
     "BRFplus decision table with three rules: order type (turn-on if a meter is installed, install-meter if not); outgoing payment method on the final account; dunning procedure on the new account. Called from the standard IS-U move-in / move-out enhancement points used by the add-on, so agent, portal and batch share one rule",
     "BRFplus application Z_CS_MOVE_SO_DET; IS-U move-in / move-out BAdIs; add-on move services isu_c4c_v2_move*",
     "Decision-table unit tests; move-in with and without meter; move-out with refund method; portal and mass move regression",
     "Agent picks the order type and sets payment method and dunning procedure by hand", "Whether the Work Orders card already selects the order type – if so D1 shrinks to the two defaults"),
    ("D2", "Mass, portal and hydrant move programs without the CRM leg", "— (custom-code remediation)", "S/4HANA", "Required", SOW_S4, "15–25 (about 7 programs)",
     "Mass move-in / move-out order creation; mass creation for SEW move-outs; MCF move-in request processing; mass move utility; hydrant full install and move-in tool; owner-allocation mass tool",
     "Existing batch and portal runs",
     "Keep the programs in S/4HANA; remove every call into CRM (interaction-record creation, CRM order status); use the standard move-in / move-out BAPIs plus the D1 rule; raise the D4 event where agents need to see the result. Hydrant full install stays an S/4HANA report opened from the Hydrant case",
     "Existing Z programs (custom-code worklist); standard IS-U move BAPIs; D1 BRFplus",
     "Regression of each program on converted data; volumes from production",
     "No mass processing; hydrant handled in two steps", "Custom-code assessment result for each program (retire / remediate)"),
    ("D3", "Letter programs and 11 forms in S/4HANA correspondence", "SC-X01 (forms part)", "S/4HANA (print workbench, Adobe forms)", "Required", SOW_S4 + "; forms are WRICEF objects", "20–30",
     "Adjustment No Basis, Cross Meter, Unauthorized Use, High Bill follow-up, Deceased, Flow Test, Payment on Closed Account and their 11 Smart Forms / Adobe forms",
     "Agent or back office requests a letter for a contract account",
     "One correspondence type per letter in the print workbench; forms rebuilt as Adobe forms; output to Datamatx unchanged; selection screen takes the contract account so the link from the agent desktop pre-fills it",
     "Correspondence types, application forms, Adobe form templates, output management to Datamatx",
     "Form layout sign-off per letter; print-file test with Datamatx",
     "No customer letters", "Letter catalogue confirmed in the BPD-08 workshop"),
    ("D4", "S/4HANA events to the SvC timeline (and case where mapped)", "SC-I04", "Integration Suite (custom flow)", "Required to keep today's automation", SOW_T3, "8–12",
     "Interaction record on instalment-plan deactivation; contacts for move date changes; bankruptcy contacts; BP contact on charge or credit posting",
     "Instalment plan deactivated by batch or dunning; move date changed outside SvC; bankruptcy processed; FI-CA document posted by D2 or D9; BPEM escalation needing customer contact",
     "S/4HANA raises a business event per case; one separate Integration Suite flow maps the event type to a custom timeline event on account and contract account; a mapping table decides which events also open a case. Never copy or edit SAP's delivered flows",
     "S/4HANA business events (Event Mesh or SOAP outbound); SvC timeline and case APIs; value-mapping table",
     "One test per event type; volume test for dunning runs; idempotency on re-sent events",
     "Agents add notes; batch events stay invisible to agents", "That custom timeline events on standard entities are available in the SvC release in use"),
    ("D5", "Cityworks work-order number to the case", "— (new; previously part of SC-I04 scope)", "Integration Suite (custom flow)", "Required to keep today's automation", SOW_T3 + "; Cityworks interface is named in the SOW", "3–5",
     "Cityworks interaction-record update",
     "Cityworks creates or closes a work order raised from a case",
     "Extension field 'Cityworks work order' on the case (configuration). Cityworks calls an Integration Suite endpoint at create and close; the flow updates the field and adds a timeline entry through the case API",
     "SvC case API (extension field), Integration Suite endpoint, Cityworks outbound call",
     "Create / close round trip; unknown case reference handling",
     "Agent types the number", "How the case reference reaches Cityworks when the request is raised"),
    ("D6", "PromisePay plan status on the contract account", "— (new)", "Integration Suite (post-exit script)", "Optional", SOW_T3, "5–8",
     "—", "Agent opens the contract account",
     "Three extension fields on the contract account (plan ID, status, next due date) filled by a post-exit script that reads the values from S/4HANA after the standard contract-account read; the four PromisePay interfaces stay as they are",
     "Add-on contract-account read flow (extension exit, not a copy); extension fields",
     "Read with and without an active plan; response-time check",
     "Agent opens the PromisePay portal by link", "How often agents are asked about PromisePay plans"),
    ("D7", "One-click letter from a case", "SC-X01 (request part)", "SvC external hook + Integration Suite", "Optional", SOW_T3, "8–12",
     "—", "Agent chooses a letter action on the case",
     "A case action per letter type; an SvC external hook calls an Integration Suite flow that creates the correspondence request in S/4HANA for the case's contract account; D4 returns 'letter sent' to the timeline",
     "SvC case action and external hook; S/4HANA correspondence request service (or small wrapper in D3)",
     "Each letter type end to end; duplicate-request protection",
     "Agent opens S/4HANA correspondence by link", "A released S/4HANA service to create a correspondence request; agent-triggered letter volume"),
    ("D8", "Zoom Contact Center adapter for SvC", "SC-I01", "Vendor widget + Integration Suite", "Required only if Zoom has no delivered SvC V2 adapter", "Zoom IVR is named in the SOW; the SvC-side connector is a WRICEF item needing agreement", "8–15",
     "ICWeb CTI screen-pop and call logging",
     "Inbound or outbound call",
     "Zoom widget embedded in the agent desktop following SAP's third-party CTI integration guide; screen-pop by caller number or by account number keyed into the IVR; call transcript passed to the case through the transcript API so AI summaries can use it",
     "SvC live-activity / CTI integration, transcript API, Zoom Contact Center APIs",
     "Screen-pop accuracy; call logging; transfer with context; transcript on case",
     "Agents search manually; calls logged by hand", "Whether Zoom delivers an SvC V2 adapter and supports the transcript API"),
    ("D9", "Credit and refund approval started from a case", "SC-W01", "SAP Build Process Automation", "Optional", SOW_T3, "10–15",
     "Post Credit and Post Refund workflows (rated High in the inventory)",
     "Agent requests a credit or refund on a case",
     "Case action captures amount, contract account and reason; a Build Process Automation flow routes to the approver by an amount threshold in a decision table; on approval it posts the FI-CA document through an S/4HANA API; D4 writes the outcome to the timeline",
     "SvC case action; Build Process Automation workflow and decision table; FI-CA posting API",
     "Below / above threshold; rejection; audit trail",
     "Standard FI-CA dual control in S/4HANA", "Whether FI-CA check-and-approval covers credits and refunds at the City's thresholds; approvers fit the 10 Build Process Automation users on the Bill of Materials"),
]

# ---------------------------------------------------------------- register reconciliation (v1.0 SC IDs → v1.1)
RECON = [
    ("SC-E01 / SC-E02", "D1", "Kept as D1; AMI connection-status logic removed (AMI / MDM outside SvC scope)"),
    ("SC-I04", "D4 (+ D5)", "Kept; AMI leak alert removed from the event list; Cityworks split out as D5"),
    ("SC-X01", "D3 + D7", "Forms are S/4HANA scope (D3); the request from the case is optional (D7)"),
    ("SC-W01", "D9", "Optional – standard FI-CA dual control first"),
    ("SC-I01", "D8", "Required only if Zoom has no delivered SvC adapter"),
    ("SC-E03", "No development", "Add-on external alerts + case priority and workflow rules"),
    ("SC-X02", "No development", "URL mashups and deep links (configuration); Sentryx usage mashup dropped"),
    ("SC-X03", "No development", "Extension fields are configuration"),
    ("SC-X04", "No development", "Avoid custom logic; use workflow rules and dynamic properties"),
    ("SC-I03", "No development", "SAP-delivered service-order content; City mapping by configuration where possible"),
    ("SC-I05", "No development (verify)", "Postal reference data in the S/4HANA regional structure, or DQM if licensed"),
    ("SC-I02 / SC-I06", "Outside SvC", "Zoom IVR and SEW portal integrate with S/4HANA, not with SvC"),
    ("SC-F01", "No development", "PCI payment page by link; embedded page optional"),
    ("SC-E05", "No development", "Other reading reasons entered in S/4HANA by link"),
    ("SC-E04 / SC-E07", "SAP confirmation / decision", "Contingent – build only if confirmed needed"),
    ("SC-R01", "No development", "SvC standard analytics; SAP Analytics Cloud is not on the Bill of Materials"),
    ("SC-C01 / SC-C02", "Migration, not front-office development", "Standard initial load; interaction history archived or migrated by the data workstream"),
    ("SC-E06 (Sentryx AMI determination)", "Removed", "AMI / MDM integration with S/4HANA is outside the Service Cloud V2 scope"),
]

VERIFY = [
    ("Exceptions tab content", "Confirm the Premise and Contract Account Exceptions tabs show the S/4HANA BPEM cases agents need (billing outsorts, implausible reads, move exceptions). AMI exception handling is outside SvC scope."),
    ("Move reversal", "Create and change of move documents are confirmed; reversal from the agent desktop is not. If absent, reversal is done in S/4HANA by link."),
    ("Work Orders card", "Confirm whether it creates the service order during the move and how the order type is chosen – sets the size of D1."),
    ("FI-CA check-and-approval", "Confirm the standard dual control covers credits and refunds at the City's thresholds – decides D9."),
    ("Owner allocation and FI-CA posting apps", "Confirm which Fiori apps or GUI transactions exist in S/4HANA 2025 and accept a premise or contract account in the link."),
    ("Address reference data", "Confirm whether SAP Data Quality Management is in scope (not on the Bill of Materials); else confirm the regional-structure load takes the USPS files."),
    ("Licences", "Confirm the 50 SvC users cover the customer-service head count and AI scope fits the 75 AI Units; SAP Analytics Cloud and Data Quality Management are not on the Bill of Materials."),
    ("Zoom adapter", "Confirm whether Zoom Contact Center delivers an SvC V2 adapter and transcript support – decides D8."),
]

# ---------------------------------------------------------------- document
D = BrandedDoc("Utility Client  |  CRM Processes on Service Cloud V2", f"v1.1  |  {DATE}")
D.title("CRM Processes on Service Cloud V2 – No-Development Fit and Required Developments",
        "How each existing CRM process runs on SAP Service Cloud V2 without development, and what to build where no standard feature exists",
        "Utility Client – S/4HANA Migration Project, Track 2 customer service (Service Cloud V2 scope only)")
D.table(["Version", "Description", "Date"], [
    ["1.0", "Process and SOP fit against the 19 SCv2 developments (register IDs SC-xxx)", "November 2026"],
    ["1.1", "Four-lever approach and builds D1–D9 from the 3 Dec note, reconciled with the SOW, the Service Cloud V2-only scope (AMI / MDM removed) and the development register; development details and indicative effort added", DATE],
], [0.7, 4.9, 1.4], size=8)

D.h("1. Bottom Line", 1)
D.body("Every agent-facing CRM process can run on Service Cloud V2 without development if the City accepts two things: agents open an S/4HANA Fiori app for occasional "
       "back-office tasks, and they write a case note where CRM created an automatic contact. Development is needed only to keep today's automation.")
n_req = sum(1 for d in DEVS if d[4].startswith("Required"))
D.table(["Outcome", "CRM objects (of about 75)", "What it takes"], [
    ["Retire, nothing to build", "about 28", "Nothing – SvC holds no replicated utilities data, so middleware tools and interaction-record repair reports have no purpose"],
    ["Standard Utilities add-on", "about 22", "Scoping, code lists, adaptation of the delivered screens"],
    ["S/4HANA app opened from the agent desktop", "about 10", "Link or URL mashup with contract account or premise as parameter – configuration only"],
    ["Development required or optional", "about 15, in 9 builds", "D1–D3 are S/4HANA work needed with any front office; D4, D5 keep today's automation; D6–D9 optional, each with a no-development fallback"],
], [2.0, 1.4, 3.6], size=7.8)
for lead, t in [
    ("SvC itself needs no custom code:", "none of the nine builds is code inside Service Cloud V2 – three are S/4HANA, five are Integration Suite or vendor widgets, one is Build Process Automation."),
    ("SOW boundary:", "the SvC-side builds (D4–D9) are custom integrations beyond SAP-delivered content, so each needs explicit agreement in the WRICEF inventory before build (change control §4.5.1). D1–D3 belong to the S/4HANA workstream."),
    ("Scope:", "this version is restricted to Service Cloud V2. The AMI Exception Dashboard and every AMI / MDM item (SAP MDUS, S/4HANA AMI framework, Sentryx) are outside it."),
    ("Counts:", "object counts are estimates from the 9 Nov grouping, not a recount of Attachment A."),
]:
    D.bullet(t, lead)

D.h("2. The Four Ways to Avoid Development", 1)
D.body("Try each lever in order and stop at the first that covers the process. Levers 2–4 are configuration and count in full toward the clean-core metric. The add-on "
       "integrates with S/4HANA only, so none of this is available before the S/4HANA 2025 conversion.")
D.table(["Lever", "What it covers", "Work involved"], [list(x) for x in LEVERS], [1.4, 3.9, 1.7], size=7.4)

D.h("3. Process by Process – the No-Development Answer", 1)
D.body("The Gap column points to a build in chapter 4; a blank Gap means the process is fully covered without development.")
for a, title in AREA.items():
    D.h(f"3.{list(AREA).index(a) + 1} {title}", 2)
    D.table(["CRM process", "How it runs without development", "Lever", "Gap"],
            [[p, h, l, g] for ar, p, h, l, g in FIT if ar == a], [1.9, 3.3, 0.7, 1.1], size=7.2)

D.h("4. Required Developments – Details", 1)
D.body("Effort is indicative (person-days, ±30 %, build and unit test; excludes FS / TDD and SIT). Scale used across SCv2 documents: Low 3–5, Medium 8–15, High 20–30.")
D.table(["ID", "Build", "Register", "Where", "Needed?", "Effort (d)", "If not built"],
        [[d[0], d[1], d[2], d[3], d[4], d[6], d[12]] for d in DEVS], [0.4, 1.6, 0.9, 1.1, 1.0, 0.7, 1.3], size=6.8)
for d in DEVS:
    D.h(f"{d[0]}. {d[1]}", 2)
    D.table(["Item", "Detail"], [
        ["Register ID", d[2]], ["Where / needed", f"{d[3]} – {d[4]}"], ["SOW classification", d[5]], ["Indicative effort", f"{d[6]} person-days"],
        ["Replaces", d[7]], ["Trigger", d[8]], ["Design", d[9]], ["Objects / APIs", d[10]], ["Test", d[11]], ["If not built", d[12]], ["Check first", d[13]],
    ], [1.4, 5.6], size=7.2)

D.h("5. Reconciliation with the Development Register (v1.0)", 1)
D.body("How the 19 SCv2 developments of the register and Build Plan map to the nine builds.")
D.table(["Register ID", "v1.1 outcome", "Note"], [list(r) for r in RECON], [1.6, 1.6, 3.8], size=7.2)

D.h("6. What Changed Since the 9 November Disposition", 1)
D.body("The 9 Nov inventory (about 75 CRM-dependent objects in groups A–G) sent about 12 objects to BTP. The 3 Dec note and this version move them to standard first:")
D.table(["Object (9 Nov disposition)", "9 Nov target", "v1.1 target", "Why"], [
    ["MI / MO creation, reversal and date-change workflows (6)", "BTP (Build Process Automation) + S/4 rules", "Standard guided move + D1 rules in S/4HANA", "Dry run and standard S/4 checks cover the validations; one rule serves agent, portal and batch"],
    ["Post Credit / Post Refund approvals", "BTP approval flow", "Standard FI-CA dual control; D9 optional", "Standard first; BPA only if the audit trail must sit on the case"],
    ["Hydrant full install / move-in tool", "BTP flow with a Hydrant case", "S/4 report by link + standard move-in (D2 keeps the one-step tool)", "Low volume; no new BTP object needed"],
    ["AMI Exception Dashboard; AMI-BR3 tools", "S/4 back office, read-only mashup", "Removed from SvC scope", "AMI / MDM integration with S/4HANA is outside the Service Cloud V2 scope"],
    ["New phone system", "CTI adapter, vendor unknown", "Zoom Contact Center (named in the SOW); D8 only if no delivered adapter", "SOW names Zoom IVR"],
    ["Letters triggered from a case", "External hook → Integration Suite (required)", "Link to S/4 correspondence; D7 optional; D3 forms required", "Forms are needed with any front office; the trigger is a convenience"],
    ["Interaction-record history", "24–36 months as closed cases or kept in S/4 read-only", "Unchanged – decided with the City's records-retention rules (data migration design)", "—"],
], [1.8, 1.5, 1.9, 1.8], size=7.0)

D.h("7. Verify Before Committing", 1)
D.body("These points decide whether an item stays in the no-development column. The add-on feature list comes from the project's reading of SAP's guide and release "
       "notes; confirm each on the SvC test tenant in the Discover phase.")
for lead, t in VERIFY:
    D.bullet(t, lead + ":")

D.h("8. Sources", 1)
for t in ["NNWW – CRM Processes on Service Cloud V2: No-Development Fit and Required Developments, note of 3 Dec 2026 (basis of chapters 2–4)",
          "NNWW – CRM Developments Inventory and Service Cloud V2 Disposition, 9 Nov 2026 (inventory of about 75 CRM-dependent objects, groups A–G)",
          "SCv2 CRM Process Fit – No Development v1.0 and the SCv2 Development Build Plan v1.1 (register IDs)",
          "Statement of Work, contract 26-2778-1108 (Track 3 boundary, Zoom IVR, Cityworks, PromisePay interfaces)",
          "SAP Service Cloud Version 2, Add-On for Utilities documentation and release notes, as read by the project"]:
    D.bullet(t)
D.save(OUT)

xlsx(OUT_X, [
    ("Process fit", ["Area", "CRM process", "How it runs without development", "Lever", "Gap"], [[AREA[a], p, h, l, g] for a, p, h, l, g in FIT]),
    ("Developments", ["ID", "Build", "Register", "Where", "Needed?", "SOW classification", "Effort (d)", "Replaces", "Trigger", "Design", "Objects / APIs", "Test", "If not built", "Check first"],
     [list(d) for d in DEVS]),
    ("Register reconciliation", ["Register ID", "v1.1 outcome", "Note"], [list(r) for r in RECON]),
    ("Verify", ["Point", "What to confirm", "Status"], [[a, b, "Open"] for a, b in VERIFY]),
])
if __name__ == "__main__":
    import nnww_client_alias as CA
    print(OUT, "client name left:", CA.alias_docx(OUT))
    print(OUT_X, len(FIT), "processes;", n_req, "required builds")
