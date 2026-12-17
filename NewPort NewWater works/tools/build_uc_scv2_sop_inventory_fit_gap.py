# -*- coding: utf-8 -*-
"""Fit-gap of the 55 existing SOPs and the CRM developments inventory on SAP Service Cloud V2, with a detailed
functional and technical solution for each gap.

Basis:
  * CRM Developments Inventory and SCv2 Disposition (9 Nov 2026) – about 75 CRM-dependent objects, groups A–G
  * CRM Process Fit – No Development v1.1 (four levers, builds D1–D9) – build_uc_scv2_crm_process_fit_v11.py
  * SOP register (nnww_sop_register.py) – 55 SOPs
Scope: Service Cloud V2 only (AMI / MDM integration with S/4HANA excluded). SOW: custom integrations beyond
SAP-delivered content need explicit agreement.

Usage: python build_uc_scv2_sop_inventory_fit_gap.py
"""
import os, sys, datetime
from collections import Counter, OrderedDict
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_sop_register as R

ROOT = os.path.dirname(HERE)
BASE = os.path.join(ROOT, "Solution Design", "Service Cloud", "Utility_Client_SCv2_SOP_and_CRM_Inventory_Fit_Gap_v1.1")
DATE = datetime.date.today().strftime("%d %B %Y")

# builds D1–D9 (summary data) from the v1.1 process fit, so both documents stay consistent
src = open(os.path.join(HERE, "build_uc_scv2_crm_process_fit_v11.py"), encoding="utf-8").read()
F = {"__file__": os.path.join(HERE, "build_uc_scv2_crm_process_fit_v11.py")}
exec(compile(src[:src.index("# ---------------------------------------------------------------- document")], "fit_v11", "exec"), F)
BUILDS = {d[0]: d for d in F["DEVS"]}
SOW_T3 = F["SOW_T3"]

STD, CFG, LNK, S4, CC, CONF = ("Standard (add-on)", "Configuration", "S/4HANA by link", "S/4HANA back office", "Zoom platform", "To confirm")
FIT_ORDER = [STD, CFG, LNK, S4, CC, CONF]

# ---------------------------------------------------------------- SOP fit: no -> (fit, how it runs on SvC, gap(s))
SOP = {
    1: (CC, "Recording stays in Zoom Contact Center; with a CTI integration the phone-call activity on the SvC timeline carries the recording link", "D8"),
    2: (CC, "Queue, skill and agent administration stay in Zoom; the agent receives the call in the SvC agent desktop", "D8"),
    3: (CC, "Zoom platform SOP; add SvC steps for availability and wrap-up codes mapped to SvC interaction reasons", "D8"),
    4: (CFG, "Recording retention stays in Zoom; SvC retention and personal-data purge rules for interactions and cases configured to the same policy", ""),
    5: (CFG, "Telephony KPIs in Zoom reports; case, SLA and interaction KPIs in SvC standard analytics; supervisors use both", ""),
    6: (STD, "Agent edits phone, e-mail and contact person on the Utilities customer; the add-on writes the change to the S/4HANA business partner", ""),
    7: (STD, "Communication permissions and channel preferences maintained on the SvC account; correspondence options on the contract account", ""),
    8: (STD, "Returned-mail case (configured case type) → agent researches and updates the address; contract-account correspondence lock set by link if needed", "G10"),
    9: (STD, "Agent checks the e-mail address, the correspondence history and e-bill settings on the contract account and re-sends the bill PDF", ""),
    10: (LNK, "Alternative mailing address (address usage) maintained in S/4HANA by link with the contract account; SvC shows the result", ""),
    11: (LNK, "Remove the alternative address usage in S/4HANA by link so standard address determination applies again", ""),
    12: (CFG, "Account passphrase as an extension field on the account, masked and restricted to authorised roles; used in the identification step", ""),
    13: (CFG, "Tax-exemption case type with certificate attachment; back office sets the tax indicator in S/4HANA", ""),
    14: (S4, "FI-CA collection-agency release in S/4HANA; collection status visible on the contract account in SvC", ""),
    15: (S4, "FI-CA write-off run and approval in S/4HANA; written-off items visible in SvC financials", ""),
    16: (CFG, "Bankruptcy case type and an S/4HANA lock / external alert on the customer; back office adds the account to the bankruptcy selection in FI-CA", "D4"),
    17: (S4, "Mass write-off / collection-agency update in S/4HANA; no SvC step", ""),
    18: (CONF, "CIS ↔ OIS synchronisation; confirm what OIS is and whether the FI-CA collection-agency interface replaces it", ""),
    19: (S4, "Write-off reversal / agency recall in FI-CA; customer dispute captured as a case and routed to Credit & Collections", ""),
    20: (STD, "Dunning or collection-agency lock requested on the contract account Locks tab (to verify create rights); else set in S/4HANA by link", ""),
    21: (STD, "Move-in date change from the guided move process; reversal by link to S/4HANA if not offered in the agent desktop", "D1"),
    22: (STD, "Combined move-in / move-out correction through move change; back office handles invoiced periods in S/4HANA", "D1"),
    23: (STD, "High-bill case type with billed consumption, meter reads and invoice comparison; re-read or meter test as a service order", "D3, D7"),
    24: (STD, "Invoice list and bill PDF on the contract account; PDF e-mailed from the case; e-bill offer", ""),
    25: (STD, "Promise to pay or instalment plan created from the contract account; payment-assistance case for referrals", "D6"),
    26: (LNK, "Due-date shift / payment conditions changed in S/4HANA FI-CA by link; request logged on a case", ""),
    27: (CFG, "Billing-request case types (correction, manual charge, credit) routed to the billing team; posting in S/4HANA by link", "D3, D7, D9"),
    28: (LNK, "Owner allocation (default customer) maintained in S/4HANA by link with the premise; landlord request as a case", ""),
    29: (LNK, "Owner-allocation change in S/4HANA by link; request captured as a case", ""),
    30: (CONF, "One-time override of the revert to the default customer at move-out – confirm in the BPD-02 workshop; S/4HANA owner allocation", ""),
    31: (LNK, "Owner change for all premises in S/4HANA by link; landlord case", ""),
    32: (LNK, "Owner change for one premise in S/4HANA by link; landlord case", ""),
    33: (LNK, "End owner allocation in S/4HANA by link; landlord case", ""),
    34: (S4, "Cash-desk favourites in S/4HANA; no SvC step", ""),
    35: (S4, "Payment lots in S/4HANA FI-CA; no SvC step", ""),
    36: (S4, "Cash-desk posting in S/4HANA; payment visible in SvC payment history", ""),
    37: (S4, "Cash-desk reversal / correction in S/4HANA", ""),
    38: (S4, "Payment-lot mass posting in S/4HANA", ""),
    39: (S4, "Payment-lot and cash-desk closing in S/4HANA", ""),
    40: (S4, "Cash-desk closing approval in S/4HANA", ""),
    41: (S4, "Payment-lot release approval in S/4HANA", ""),
    42: (S4, "Manual payment-lot posting in S/4HANA", ""),
    43: (CONF, "Confirm the meaning of memo payment (pending payment note or promise to pay)", ""),
    44: (S4, "Lockbox correction / clarification in S/4HANA FI-CA", ""),
    45: (CONF, "Loan programme – confirm whether it is an FI-CA instalment plan or another object", ""),
    46: (CONF, "Early loan payoff – as SOP 45", ""),
    47: (S4, "Third-party bill-payment file imported as a payment lot in S/4HANA", ""),
    48: (S4, "Lockbox file import in S/4HANA; clarification of unmatched items", ""),
    49: (S4, "ACH direct-debit run in S/4HANA; bank data and mandates maintained from SvC (contract account)", ""),
    50: (S4, "SEW / IVR payments posted to S/4HANA by the payment interface; visible in SvC payment history", ""),
    51: (STD, "Bank accounts on the business partner from SvC; card tokens stay with the payment gateway – agent uses the City's PCI payment page by link", "G11"),
    52: (S4, "Payment reversal in S/4HANA; customer reason logged on a case", ""),
    53: (S4, "Partial reversal / reassignment in S/4HANA FI-CA", ""),
    54: (S4, "Mass reversal / returns lot in S/4HANA", ""),
    55: (STD, "Payment clarification cases in S/4HANA (BPEM); customer-facing ones visible on the Exceptions tab (to verify)", ""),
}
assert set(SOP) == {s[0] for s in R.S}

# ---------------------------------------------------------------- CRM inventory fit (group, objects, count, standard answer, fit, gap)
INV = [
    ("D", "Middleware and replication plumbing: BP replication, ECRMREPLM restart, queue monitoring, BDoc tools, replication logs, lock-flag / TMD / address-usage sync, status fixes, CRMMLSGUID / CRMPRLS deletion, ZCS_ECC_CRM_BP, business-agreement archiving, CRM products and MDT mapping", 20, "Retire – the add-on reads S/4HANA live; no replication layer", "Retire", ""),
    ("C", "Set archived contracts completed; IR status change; IR file upload", 3, "Retire – case status is native", "Retire", ""),
    ("A", "Billing Dashboard (enter, correct, reverse reads; monitoring; create invoice)", 1, "Meter Reading tab (standard); monitoring and invoicing in S/4HANA by link", STD + " + link", ""),
    ("A", "FI Dashboard", 1, "Contract Account financials, payments, locks, deposits, payment arrangements (standard)", STD, ""),
    ("A/F", "Customer Letter Dashboard and seven letter reports + 11 forms", 9, "S/4HANA correspondence by link with the contract account", LNK, "D3, D7"),
    ("A", "Service Order Dashboard; general / meter / test order programs", 4, "Premise > Service Orders (standard); test and operation orders by link", STD + " + link", ""),
    ("A", "Mobility Dashboard (order closing)", 1, "Back office / Clevest – not an agent task", "Retire (front office)", ""),
    ("A/B", "Owner Allocation Dashboard; owner move-in workflow; mass tool", 3, "S/4HANA owner allocation by link; mass tool stays in S/4HANA", LNK, "D2 (mass tool)"),
    ("A", "AMI Exception Dashboard; AMI-BR3 tools", 3, "Outside Service Cloud V2 scope (AMI / MDM integration with S/4HANA)", "Out of SvC scope", ""),
    ("A", "Backflow Notifications Cockpit", 1, "S/4HANA notification app by link if customer service handles backflow calls", LNK, ""),
    ("A", "Correct implausible read; call EL27; billed consumption; data environment", 4, "Meter Reading, Billed Consumption and premise views (standard); utilities search by meter number", STD, ""),
    ("A/B", "Hydrant full install; hydrant move-in tool", 2, "Device installation in S/4HANA by link, then standard move-in; Hydrant case type", LNK + " + standard", "D2"),
    ("A", "Post charge / credit at contract account or contract (+ BP contact)", 2, "FI-CA posting in S/4HANA by link; reason on the case", LNK, "D9 (optional)"),
    ("A", "Set priority for IC alerts; customer alert count", 2, "Add-on external alerts, case priority, workflow-rule notifications", CFG, ""),
    ("B", "Move-in / move-out order creation from CRM; install-meter scenario; CA update at move-out", 4, "Guided move-in / move-out with Work Orders card (standard)", STD, "D1"),
    ("B", "Mass MI / MO; SEW move-outs; MCF move-in requests; mass move utility", 4, "Back-office jobs in S/4HANA without the CRM leg", S4, "D2"),
    ("B", "MI / MO creation, reversal and date-change workflows (6)", 6, "Standard move create / change, dry-run validations, standard S/4HANA checks", STD, "D1"),
    ("B", "Post Credit / Post Refund approval workflows", 2, "Standard FI-CA dual control in S/4HANA (verify)", S4, "D9 (optional)"),
    ("C", "IR on instalment-plan deactivation; contacts for move date change and bankruptcy", 3, "Agent adds a case or note", CFG, "D4"),
    ("C", "Mass creation of interaction records", 1, "Case import with the standard data import tool", CFG, ""),
    ("C", "Cityworks IR update with work-order number", 1, "Extension field on the case, typed by the agent", CFG, "D5"),
    ("E", "USPS city / ZIP / ZIP+4 loads into CRM tables; address fix reports", 9, "CRM tables retired; postal reference data in S/4HANA", S4, "G10"),
    ("E", "BP mailing-address validation on the CRM UI", 1, "Standard account address maintenance; S/4HANA is system of record", STD, "G10"),
    ("G", "SEW portal interfaces; SEW IVR payments", 8, "Stay S/4HANA integrations; results visible in SvC", S4, ""),
    ("G", "PromisePay interfaces and programs; instalment-plan letter", 5, "Stay S/4HANA integrations; payments and locks visible in SvC", S4, "D6 (optional)"),
    ("G", "Customer metrics to Confluence (22 KPIs)", 1, "SvC standard analytics for case KPIs; billing / collection KPIs in S/4HANA reporting", CFG, ""),
    ("G", "New phone system / screen-pop (Zoom)", 1, "Standard third-party CTI integration if Zoom ships an SvC V2 adapter", CFG, "D8"),
    ("G", "Agent-taken card payments", 1, "City PCI payment page by link; no card data in SvC", LNK, "G11 (optional)"),
]

# ---------------------------------------------------------------- gaps: two SOP-driven gaps added to D1–D9
EXTRA = {
    "G10": ("G10", "USPS address validation and postal reference data", "SC-I05", "S/4HANA regional structure (A), SAP Data Quality Management on BTP (B) or HERE Maps (C)", "Required (option A) / optional (options B, C)",
            "Option A is an S/4HANA data task; option B (DQM) is an SAP standard integration; its licence is not on the Bill of Materials and it needs agreement (Track 3); option C (HERE Maps) is configuration", "3–5 (A) / 5–7 (B) / 1–2 (C)"),
    "G11": ("G11", "Embedded secure card-payment page for agents", "SC-F01", "Payment-gateway hosted page as SvC mashup + gateway → S/4HANA payment interface", "Optional",
            SOW_T3, "8–12"),
}

# ---------------------------------------------------------------- detailed functional and technical solution per gap
# id -> dict(fun=[(aspect, text)], tec=[(aspect, text)])
DETAIL = {
 "D1": dict(
  fun=[("Business need", "Every move-in creates the right field order (turn-on when a meter is installed, install-meter when not) and the final and new accounts get the City's payment-method and dunning defaults – today done by CRM reports and workflows."),
       ("Future process", "1. Agent runs the guided move-in / move-out in SvC (dry run shows the result). 2. On submit the add-on calls the S/4HANA move service. 3. S/4HANA applies the D1 rules: order type, outgoing payment method on the final account, dunning procedure on the new account. 4. The service order appears on the premise and the case; Clevest receives it as today."),
       ("Business rules", "R1 meter installed at the device location → turn-on order, else install-meter order; R2 move-out with credit balance → outgoing payment method per City rule (cheque / ACH refund); R3 new account → dunning procedure by customer class and division; rule values maintained by the business in a decision table"),
       ("Roles / UI", "CSR uses the standard guided move; no new screen. Billing super-user maintains the decision table (BRFplus Fiori app)."),
       ("SOPs / CRM objects", "SOP 21, 22; install-meter scenario report; CA update at move-out; validation parts of the six MI / MO workflows"),
       ("No-development fallback", "Agent selects the order type and sets payment method and dunning procedure manually, guided by a checklist in the SOP")],
  tec=[("Components", "S/4HANA 2025 Utilities: BRFplus application (e.g. Z_CS_MOVE_SO_DET) with three decision tables; implementation of the released IS-U move-in / move-out enhancement spots that the add-on's move services pass through (to confirm in Discover)"),
       ("Interfaces", "None new – the add-on's SAP-delivered move iFlows and isu_c4c_v2_move* services are unchanged; SEW and mass runs reach the same S/4HANA logic"),
       ("Data", "Inputs: premise, device location, installed devices, division, customer class, balance; outputs: service-order type, payment method on final CA, dunning procedure on new CA"),
       ("Error handling", "Rule not found → default order type and a BPEM clarification case for the billing team; never block the move"),
       ("Security", "Decision-table maintenance restricted to a billing super-user role; changes transported or audit-logged"),
       ("Clean core", "Released enhancement spots and BRFplus only; no modification of SAP objects"),
       ("Test", "Unit tests per rule; E2E move-in with and without meter, move-out with credit balance; SEW and mass-move regression"),
       ("Effort / open points", "8–15 person-days. Open: whether the Work Orders card already selects the order type (D1 then shrinks to R2 and R3)")]),
 "D2": dict(
  fun=[("Business need", "Mass, portal and hydrant move programs keep running after CRM is gone."),
       ("Future process", "Back office runs the same jobs in S/4HANA; portal (SEW) move requests post to S/4HANA through the existing interface; results appear on the premise in SvC."),
       ("Business rules", "Same as today, plus the D1 rules for order type and defaults"),
       ("Roles / UI", "Back-office roles in S/4HANA; no SvC change. Hydrant: CSR opens the hydrant install report by link from the Hydrant case."),
       ("SOPs / CRM objects", "Mass MI / MO, SEW move-outs, MCF move-in requests, mass move utility, hydrant tools, owner-allocation mass tool"),
       ("No-development fallback", "No mass processing; hydrant handled in two manual steps")],
  tec=[("Components", "About seven existing custom programs in the S/4HANA custom-code worklist"),
       ("Change", "Remove all calls into CRM (interaction-record creation, CRM order status, RFC destinations); call the standard IS-U move-in / move-out BAPIs and the D1 rules; optionally raise the D4 business event"),
       ("Data", "Unchanged selection screens and input files"),
       ("Error handling", "Application log per run; failed items to a BPEM clarification case"),
       ("Clean core", "Remediated to ATC clean-core checks during the conversion (Track 1)"),
       ("Test", "Regression per program on converted data with production-like volumes"),
       ("Effort / open points", "15–25 person-days. Open: custom-code assessment result (retire or remediate) per program")]),
 "D3": dict(
  fun=[("Business need", "Agents and the back office can still send the seven customer letters (Adjustment No Basis, Cross Meter, Unauthorized Use, High Bill follow-up, Deceased, Flow Test, Payment on Closed Account)."),
       ("Future process", "Agent handles the case in SvC → opens S/4HANA correspondence by link with the contract account pre-filled → selects the letter → output goes to Datamatx (print) or e-mail; the letter appears in correspondence history."),
       ("Business rules", "Letter texts and conditions approved by the BPD-04 / BPD-08 owners; one correspondence type per letter"),
       ("Roles / UI", "CSR and billing roles with the correspondence app in their launchpad role"),
       ("SOPs / CRM objects", "SOP 23, 27; Customer Letter Dashboard, seven letter reports, 11 forms"),
       ("No-development fallback", "None – without D3 no customer letters can be produced")],
  tec=[("Components", "S/4HANA print workbench application forms and correspondence types; Adobe forms (rebuilt from Smart Forms); output to Datamatx unchanged"),
       ("Interfaces", "Existing Datamatx print file; e-mail via S/4HANA output management"),
       ("Data", "Contract account, business partner, premise, invoice and amount fields per letter"),
       ("Error handling", "Output-management error monitor; reprint function"),
       ("Clean core", "Standard form technology; layouts as customer objects"),
       ("Test", "Layout sign-off per letter; print-file test with Datamatx; e-mail rendering"),
       ("Effort / open points", "20–30 person-days. Open: final letter catalogue (BPD-08 workshop)")]),
 "D4": dict(
  fun=[("Business need", "Agents see on the customer timeline what happened in the back office (instalment plan deactivated by dunning, move date changed, bankruptcy processed, charge or credit posted) without someone typing a note."),
       ("Future process", "1. Back-office event in S/4HANA. 2. Timeline entry on the account and contract account in SvC. 3. For mapped events (for example bankruptcy) a case is opened and routed to the right team."),
       ("Business rules", "Event-to-action mapping table: event type → timeline only / timeline + case (case type, priority, team); duplicates suppressed per event ID"),
       ("Roles / UI", "No new screen – standard timeline and case list; supervisors maintain the mapping (value mapping in Integration Suite)"),
       ("SOPs / CRM objects", "SOP 16 (and 25 when a plan is cancelled); IR on instalment-plan deactivation; contacts for move date change and bankruptcy; BP contact on postings"),
       ("No-development fallback", "Agents add notes manually; batch events stay invisible to agents")],
  tec=[("Components", "S/4HANA business events (enterprise event enablement) → SAP Event Mesh / Integration Suite → one custom iFlow → SvC case and timeline APIs; separate from SAP-delivered iFlows (never copied or edited)"),
       ("Events", "Instalment plan deactivated; move-in / move-out date changed; bankruptcy processed; FI-CA document posted (from D2 / D9); BPEM escalation needing customer contact"),
       ("Mapping", "Value-mapping table event type → action; payload: business partner, contract account, event ID, timestamp, short text"),
       ("Error handling", "Retry with dead-letter queue; idempotency key = event ID; alert to the integration support team"),
       ("Security", "OAuth client for the SvC API with case / timeline scope only; no personal data beyond IDs in logs"),
       ("Test", "One test per event type; volume test for dunning runs; re-sent event does not duplicate"),
       ("Effort / open points", "8–12 person-days. Open: custom timeline events on standard entities in the SvC release used")]),
 "D5": dict(
  fun=[("Business need", "The Cityworks work-order number and its closure are visible on the case that requested the work."),
       ("Future process", "Agent raises the request on a case → Cityworks work order created → number written to the case → on closure a timeline entry and optional case status change."),
       ("Business rules", "Case reference passed to Cityworks when the request is raised; closure sets the case to 'work completed' if no other open activity"),
       ("Roles / UI", "Extension field 'Cityworks work order' on the case (read-only for agents)"),
       ("SOPs / CRM objects", "Cityworks IR update"),
       ("No-development fallback", "Agent types the work-order number into the field")],
  tec=[("Components", "SvC case extension field (configuration); Integration Suite endpoint called by Cityworks at create and close; SvC case API"),
       ("Data", "Case ID, work-order number, status, closure date"),
       ("Error handling", "Unknown case ID → error log and alert; retries on SvC API errors"),
       ("Security", "Cityworks authenticates to Integration Suite with client certificate or OAuth"),
       ("Test", "Create / close round trip; unknown case reference"),
       ("Effort / open points", "3–5 person-days. Open: how the case reference reaches Cityworks today")]),
 "D6": dict(
  fun=[("Business need", "Agent sees whether the customer has a PromisePay plan, its status and next due date without leaving the account."),
       ("Future process", "Agent opens the contract account → three fields show plan ID, status and next due date."),
       ("Business rules", "Read-only; values from S/4HANA where the PromisePay interfaces post them"),
       ("Roles / UI", "Extension fields on the contract account panel"),
       ("SOPs / CRM objects", "SOP 25; PromisePay visibility"),
       ("No-development fallback", "Agent opens the PromisePay portal by link")],
  tec=[("Components", "Extension fields on the contract account; post-exit script in the add-on's contract-account read flow (extension exit, not a copy)"),
       ("Data", "Plan ID, status, next due date read from the S/4HANA object filled by the PromisePay interfaces"),
       ("Error handling", "Fields left empty on read failure; no blocking of the standard read"),
       ("Test", "With and without an active plan; response time"),
       ("Effort / open points", "5–8 person-days. Open: how often agents need it")]),
 "D7": dict(
  fun=[("Business need", "Agent sends a standard letter from the case in one click."),
       ("Future process", "Agent chooses 'Send letter' on the case → picks the letter type → request created in S/4HANA → 'letter sent' appears on the timeline (D4)."),
       ("Business rules", "Letter types allowed per case type; one request per letter and case"),
       ("Roles / UI", "Case action with a letter-type picklist"),
       ("SOPs / CRM objects", "SOP 23, 27; letter trigger"),
       ("No-development fallback", "Agent opens S/4HANA correspondence by link (D3)")],
  tec=[("Components", "SvC case action and external hook → Integration Suite iFlow → S/4HANA correspondence-request service (released API, else small wrapper in D3)"),
       ("Data", "Case ID, contract account, letter type, requester"),
       ("Error handling", "Synchronous error shown to the agent; duplicate protection by case ID + letter type"),
       ("Test", "Each letter type end to end"),
       ("Effort / open points", "8–12 person-days. Depends on D3. Open: released service for correspondence requests; agent letter volume")]),
 "D8": dict(
  fun=[("Business need", "Calls from Zoom Contact Center pop the right customer in SvC, are logged automatically and keep the IVR context and recording link."),
       ("Future process", "Call arrives → screen-pop by caller number or account keyed in the IVR → agent works the call in SvC → wrap-up code becomes the interaction reason → recording link and transcript on the timeline."),
       ("Business rules", "Identification order: account number from IVR, then caller number, then manual search; wrap-up codes mapped to SvC interaction reasons"),
       ("Roles / UI", "Zoom softphone widget in the SvC agent desktop"),
       ("SOPs / CRM objects", "SOP 1, 2, 3; ICWeb CTI"),
       ("No-development fallback", "Zoom client side by side; agent searches and logs manually")],
  tec=[("Components", "Zoom widget embedded via SvC third-party CTI integration (live activity); Integration Suite for transcript and recording link; SvC transcript API"),
       ("Data", "ANI, IVR account number, call ID, recording URL, transcript, wrap-up code"),
       ("Error handling", "Screen-pop fallback to search; missing transcript does not block the interaction"),
       ("Security", "SSO for agents; recording links require Zoom authentication; no card data spoken into transcripts (pause / resume)"),
       ("Test", "Inbound, outbound, transfer with context, transcript on case"),
       ("Effort / open points", "8–15 person-days. Open: whether Zoom delivers an SvC V2 adapter (then configuration only)")]),
 "D9": dict(
  fun=[("Business need", "Credits and refunds above a threshold are approved before posting, with the request and approval on the case."),
       ("Future process", "Agent records amount, contract account and reason on the case → approver gets a task → approved: FI-CA document posted and outcome on the timeline; rejected: case returns to the agent."),
       ("Business rules", "Thresholds and approvers by amount and type in a decision table; segregation of duties – requester cannot approve"),
       ("Roles / UI", "Case action 'Request credit / refund'; approver inbox in Build Work Zone"),
       ("SOPs / CRM objects", "SOP 27; Post Credit / Post Refund workflows"),
       ("No-development fallback", "Standard FI-CA dual control (check and approval) in S/4HANA")],
  tec=[("Components", "SvC case action → SAP Build Process Automation workflow with decision table → FI-CA posting API in S/4HANA → D4 timeline entry"),
       ("Data", "Case ID, contract account, amount, reason code, requester, approver, FI-CA document number"),
       ("Error handling", "Posting failure returns the task to the back office; audit trail kept in the workflow"),
       ("Security", "Approvers fit the 10 Build Process Automation users on the Bill of Materials; manual SoD check"),
       ("Test", "Below / above threshold, rejection, posting failure"),
       ("Effort / open points", "10–15 person-days. Open: whether standard FI-CA dual control meets the City's thresholds")]),
 "G10": dict(
  fun=[("Business need", "Addresses entered by agents (returned mail, mailing-address changes) are valid USPS addresses."),
       ("Future process", "Agent updates the address in SvC → S/4HANA checks it against postal reference data → invalid city / ZIP rejected with a message; returned-mail flag cleared when corrected."),
       ("Business rules", "City / ZIP / ZIP+4 must exist; PO-box and floor / extension rules as today"),
       ("Roles / UI", "Standard address maintenance on the SvC account; message from S/4HANA on error"),
       ("SOPs / CRM objects", "SOP 8; USPS loads into CRM tables; address fix reports; mailing-address validation on the CRM UI"),
       ("No-development fallback", "Option A is itself low effort; without it, addresses are checked only by the agent")],
  tec=[("Option A – S/4HANA regional structure", "Load USPS city / ZIP reference data into the standard S/4HANA regional structure (initial load and monthly delta) and activate the postal check; CRM tables zcrm_city_state and zcrm_zip_plus_4 retired. S/4HANA data task, no SvC change"),
       ("Option B – SAP Data Quality Management", "DQM address-cleansing service on BTP called from S/4HANA address checks or from Integration Suite; full USPS validation with suggestions. Needs a licence (not on the Bill of Materials) and agreement as a Track 3 integration"),
       ("Error handling", "Rejected address returns an error to the agent; nightly report of addresses failing the check"),
       ("Test", "Valid, invalid and PO-box addresses; monthly delta load"),
       ("Effort / open points", "Option A 3–5, option B 5–7, option C 1–2 person-days. Open: choice of the option (IN-09), DQM licence")]),
 "G11": dict(
  fun=[("Business need", "Agents take a card payment on the phone without card data entering SvC or S/4HANA (PCI DSS)."),
       ("Future process", "Agent opens the secure payment page from the contract account → customer details pre-filled (no card data) → card entered in the gateway page (or by IVR DTMF) → gateway posts the payment to S/4HANA → payment visible in SvC."),
       ("Business rules", "Amount defaulted to the balance due; receipt e-mailed by the gateway; no storage of card numbers"),
       ("Roles / UI", "URL mashup / button on the contract account"),
       ("SOPs / CRM objects", "SOP 51; agent-taken card payments"),
       ("No-development fallback", "Agent opens the City's PCI payment page (SEW provider) in a separate tab, or transfers the caller to the Zoom IVR payment flow")],
  tec=[("Components", "Payment-gateway hosted page embedded as an SvC mashup with contract account and amount as parameters; existing gateway → S/4HANA payment interface"),
       ("Data", "Contract account, amount, gateway token / reference; no PAN in SvC, Integration Suite or logs"),
       ("Error handling", "Declined payments shown in the gateway page; unposted payments go to S/4HANA clarification"),
       ("Security", "PCI scope stays with the gateway; call recording paused during card entry"),
       ("Test", "Approved, declined, partial payments; posting in S/4HANA"),
       ("Effort / open points", "8–12 person-days. Open: gateway support for hosted pages with pre-filled parameters")]),
}
assert set(DETAIL) == set(BUILDS) | set(EXTRA)

# ---------------------------------------------------------------- derived
rows = []
use = OrderedDict((g, []) for g in list(BUILDS) + list(EXTRA))
for s in R.S:
    fit, how, gap = SOP[s[0]]
    for g in [x.strip() for x in gap.split(",") if x.strip()]:
        use[g].append(f"SOP {s[0]}")
    rows.append([s[0], s[1], s[2], s[3], fit, how, gap or "—"])
for grp, obj, n, ans, fit, gap in INV:
    for g in [x.split()[0] for x in gap.split(",") if x.strip()]:
        use[g].append(f"CRM {grp}: {obj.split(';')[0][:50]}")
cnt = Counter(r[4] for r in rows)
inv_total = sum(i[2] for i in INV)
inv_cnt = Counter()
for i in INV:
    inv_cnt["Gap (development)" if i[5] and not i[5].endswith("(optional)") else i[4].split(" +")[0]] += i[2]


def gap_row(g):
    if g in BUILDS:
        d = BUILDS[g]
        return [g, d[1], d[2], d[3], d[4], d[6]]
    e = EXTRA[g]
    return [g, e[1], e[2], e[3], e[4], e[6]]


def gap_sow(g):
    return BUILDS[g][5] if g in BUILDS else EXTRA[g][5]


# ---------------------------------------------------------------- document
D = BrandedDoc("Utility Client  |  SOP and CRM Inventory Fit-Gap on Service Cloud V2", f"v1.1  |  {DATE}")
D.title("SOPs and CRM Inventory on Service Cloud V2 – Fit, Gaps and Gap Solutions",
        "What is standard, what is a gap, and how each gap is closed – functional and technical solution per gap",
        "Utility Client – S/4HANA Migration Project, Track 2 customer service (Service Cloud V2 scope only)")
D.table(["Item", "Detail"], [
    ["Scope", f"{len(rows)} current SOPs and about 75 unique CRM-dependent objects (groups A–G of the CRM developments inventory)"],
    ["Basis", "CRM Developments Inventory and SCv2 Disposition (9 Nov 2026); CRM Process Fit – No Development v1.1 (levers, builds D1–D9); SOP register; SOW contract 26-2778-1108"],
    ["Scope boundary", "Service Cloud V2 only – AMI / MDM integration with S/4HANA excluded. Custom integrations beyond SAP-delivered content need explicit agreement (WRICEF inventory, change control §4.5.1)"],
    ["Status", "Proposal for validation with the SOP and BPD owners; effort is indicative (person-days, ±30 %)"],
], [1.3, 5.7], size=8)

D.h("1. Summary", 1)
std_like = cnt[STD] + cnt[CFG] + cnt[LNK] + cnt[S4] + cnt[CC]
sop_gap = sum(1 for r in rows if r[6] != "—")
D.body(f"All {len(rows)} SOPs have a home without new screens in Service Cloud V2: {cnt[STD]} run on the standard Utilities add-on, {cnt[CFG]} on configuration, "
       f"{cnt[LNK]} start in SvC and finish in S/4HANA by link, {cnt[S4]} stay back-office S/4HANA procedures, {cnt[CC]} stay with Zoom, and {cnt[CONF]} need the "
       f"object confirmed in the workshop. {sop_gap} SOPs touch a gap; in every case the SOP can still run with the no-development fallback.")
D.table(["SOP fit", "SOPs"], [[k, str(cnt[k])] for k in FIT_ORDER] + [["Total", str(len(rows))]], [4.0, 1.2], size=8)
D.body("Of the about 75 CRM inventory objects, about 28 retire, about 32 are covered by the standard add-on, configuration or S/4HANA by link, and about 15 "
       "collapse into the gaps below (inventory estimate, not a recount of Attachment A). No gap is custom code inside Service Cloud V2.")
D.table(["Gap", "Solution", "Register", "Where", "Needed?", "Effort (d)"], [gap_row(g) for g in use], [0.45, 1.9, 0.9, 1.6, 1.25, 0.7], size=6.9)

D.h("2. Approach – Standard First", 1)
D.table(["Lever", "What it covers", "Work involved"], [list(x) for x in F["LEVERS"]], [1.4, 3.9, 1.7], size=7.2)
D.body("A gap exists only where none of the four levers covers the need and the no-development fallback is not acceptable to the process owner.")

D.h("3. SOP Fit (55 SOPs)", 1)
areas = list(OrderedDict.fromkeys(r[1] for r in rows))
for i, a in enumerate(areas, start=1):
    grp = [r for r in rows if r[1] == a]
    D.h(f"3.{i} {a} ({len(grp)} SOPs)", 2)
    D.table(["#", "SOP", "BPD", "Fit", "How it runs on Service Cloud V2", "Gap"],
            [[str(r[0]), r[2], r[3], r[4], r[5], r[6]] for r in grp], [0.3, 1.45, 0.55, 0.95, 3.2, 0.55], size=6.6)

D.h("4. CRM Inventory Fit (groups A–G)", 1)
D.body("Groups: A agent dashboards and tools; B move-in / move-out orchestration; C interaction records and contacts; D middleware and replication; E address and USPS data; "
       "F correspondence; G channels feeding the front office.")
D.table(["Group", "CRM objects", "Standard answer on SvC / S/4HANA", "Fit", "Gap"],
        [[g, o, a, f, gp or "—"] for g, o, n, a, f, gp in INV], [0.45, 2.5, 2.4, 0.95, 0.7], size=6.5)

D.h("5. Gap Solutions – Functional and Technical Design", 1)
D.body("Each gap: what the business needs, the future process and rules (functional), and the components, data, error handling, security and tests (technical). "
       "Gaps D1–D3 are S/4HANA work needed with any front office; the SvC-side gaps need agreement under the SOW before build.")
for k, g in enumerate(use, start=1):
    r = gap_row(g)
    D.h(f"5.{k} {g} – {r[1]}", 2)
    D.table(["Item", "Detail"], [["Register ID", r[2]], ["Where", r[3]], ["Needed?", r[4]], ["SOW classification", gap_sow(g)],
                                 ["Indicative effort", f"{r[5]} person-days"], ["Used by", "; ".join(use[g]) or "—"]], [1.5, 5.5], size=7.0)
    D.body("Functional solution", bold_lead="")
    D.table(["Aspect", "Functional detail"], [list(x) for x in DETAIL[g]["fun"]], [1.5, 5.5], size=7.0)
    D.body("Technical solution", bold_lead="")
    D.table(["Aspect", "Technical detail"], [list(x) for x in DETAIL[g]["tec"]], [1.5, 5.5], size=7.0)

D.h("6. Decisions and Next Steps", 1)
for lead, t in [
    ("SOP owners:", "walk each SOP owner through chapter 3; accept the fit or the fallback. A rejected fallback turns the optional gap into a WRICEF item for agreement."),
    ("Confirm:", "the five SOPs to confirm (18, 30, 43, 45, 46) – none is expected to need development."),
    ("Verify on the test tenant:", "move reversal, Exceptions tab content, Locks create rights, Work Orders card, FI-CA dual control, Zoom adapter, DQM licence."),
    ("WRICEF inventory:", "record D4–D9, G11 and option B of G10 with their justification for agreement at the Design gate; D1–D3 and G10 option A go to the S/4HANA workstream."),
    ("SOP rewrite:", "use the 'How it runs' column as the outline of each future-state work instruction, with screens from the configured tenant."),
]:
    D.bullet(t, lead)
D.save(BASE + ".docx")

xlsx(BASE + ".xlsx", [
    ("SOP fit", ["SOP #", "Functional area", "SOP", "BPD", "Fit", "How it runs on Service Cloud V2", "Gap"], rows),
    ("CRM inventory fit", ["Group", "CRM objects", "Standard answer", "Fit", "Gap"], [[i[0], i[1], i[3], i[4], i[5]] for i in INV]),
    ("Gaps", ["Gap", "Solution", "Register", "Where", "Needed?", "Effort (d)", "SOW classification", "Used by"], [gap_row(g) + [gap_sow(g), "; ".join(use[g])] for g in use]),
    ("Gap design", ["Gap", "Layer", "Aspect", "Detail"], [[g, lay, a, t] for g in use for lay, key in (("Functional", "fun"), ("Technical", "tec")) for a, t in DETAIL[g][key]]),
])
if __name__ == "__main__":
    import nnww_client_alias as CA
    print(BASE + ".docx", "client name left:", CA.alias_docx(BASE + ".docx"))
    print(dict(cnt), {g: len(v) for g, v in use.items()})
