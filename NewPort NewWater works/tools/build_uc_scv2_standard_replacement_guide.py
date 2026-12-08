# -*- coding: utf-8 -*-
"""Standard Feature Replacement Guide – existing CRM developments replaced by standard SAP Service Cloud V2,
Utilities add-on, SvC configuration or standard S/4HANA, object by object, with configuration steps, roles and
the residual gap (closed by the developments designed in the FDD / TDD pack).

Basis: CRM Developments Inventory and SCv2 Disposition (9 Nov 2026, groups A–G); CRM Process Fit v1.1;
SOP and CRM Inventory Fit-Gap v1.1. Scope: Service Cloud V2 only (AMI / MDM excluded).

Usage: python build_uc_scv2_standard_replacement_guide.py
"""
import os, sys, datetime
from collections import Counter, OrderedDict
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx

ROOT = os.path.dirname(HERE)
BASE = os.path.join(ROOT, "Solution Design", "Service Cloud", "Utility_Client_SCv2_Standard_Feature_Replacement_Guide_v1.0")
DATE = datetime.date.today().strftime("%d %B %Y")

RET, ADD, CFG, LNK, S4 = "Retire", "SvC Utilities add-on (standard)", "SvC configuration", "S/4HANA app by link", "S/4HANA back office (standard)"
GROUPS = OrderedDict([
    ("A", "Agent dashboards and tools launched from the CRM Web UI"),
    ("B", "Move-in / move-out orchestration"),
    ("C", "Interaction records and contacts"),
    ("D", "CRM middleware and replication"),
    ("E", "Address and USPS reference data"),
    ("F", "Customer correspondence"),
    ("G", "Channels feeding the front office"),
])

# (group, CRM development, what it does today, replacement type, standard feature that replaces it, how to set it up, role(s), residual gap)
OBJ = [
    # A
    ("A", "Billing Dashboard – enter / correct / reverse meter reading", "ECC meter-reading entry and correction from the CRM UI", ADD,
     "Premise > Meter Reading tab: create, edit, validate, estimate, override, multiple readings (reading reasons 02, 09, 10)",
     "Activate the add-on meter-reading services and communication arrangement; scope reading reasons; hide override for roles that must not use it (screen adaptation)", "CSR, billing", "Other reading reasons in S/4HANA by link"),
    ("A", "Billing Dashboard – meter-read monitoring, create invoice", "Monitoring of reading results and invoice creation", LNK,
     "S/4HANA meter-reading results and billing / invoicing apps", "Define URL mashups with contract account / premise parameters; add apps to the billing launchpad role; SSO through Cloud Identity Services", "Billing", "—"),
    ("A", "Billing Dashboard – reverse invoice", "Invoice reversal from the CRM UI", ADD,
     "Contract Account > Invoices: full or partial invoice reversal", "Activate; restrict by role through screen adaptation", "Billing super-user", "—"),
    ("A", "FI Dashboard", "Balances, postings, locks from the CRM UI", ADD,
     "Contract Account: balances, financials, payments, locks, bank data, security deposits; payment arrangements (instalment plan, promise to pay, budget billing, payment plan)",
     "Activate the contract-account and collections communication configurations; scope lock reasons and payment-arrangement types in S/4HANA", "CSR, collections", "Postings by link (see below)"),
    ("A", "Post charge / credit at contract account or contract (+ BP contact)", "Posts an FI-CA document and writes a BP contact", LNK,
     "S/4HANA FI-CA document posting app by link; reason logged on the SvC case (replaces the BP contact)", "URL mashup with contract account; posting authorisation in S/4HANA role; case type 'Billing request – manual charge / credit'", "Billing", "D9 if approval on the case is required"),
    ("A", "Customer Letter Dashboard", "CIC0-style letter selection, print, export", LNK,
     "S/4HANA correspondence (print workbench) by link with the contract account pre-filled; correspondence history on the contract account", "URL mashup; correspondence app in launchpad role", "CSR, billing", "D3 (letters / forms) required; D7 optional"),
    ("A", "Service Order Dashboard; general / meter / test order programs", "Create meter, general, operation, test orders", ADD,
     "Premise > Service Orders: create and edit for premise, meter or device location (SAP-delivered service-order integration with S/4HANA Service)",
     "Activate service-order integration; map service-order types and priorities; test and operation orders by link", "CSR, field coordinator", "—"),
    ("A", "Mobility Dashboard (order closing)", "Close meter, MI / MO, disconnection, test orders", RET,
     "Not a front-office task – closure stays with Clevest and S/4HANA; status visible on the premise", "None for SvC", "—", "—"),
    ("A", "Owner Allocation Dashboard", "Create / change / cancel owner allocation", LNK,
     "S/4HANA owner allocation by link with the premise; standard IS-U owner allocation moves the owner in at tenant move-out", "URL mashup with premise; landlord case type", "CSR (landlord desk)", "—"),
    ("A", "AMI Exception Dashboard; AMI-BR3 tools", "AMI order error handling", RET,
     "Outside Service Cloud V2 scope (AMI / MDM integration with S/4HANA)", "None for SvC", "—", "—"),
    ("A", "Backflow Notifications Cockpit", "Display / complete backflow test notifications", LNK,
     "S/4HANA notification app by link – only if customer service handles backflow calls; backflow case type", "URL mashup with premise; case type 'Backflow / cross-connection'", "Cross-connection control", "—"),
    ("A", "Correct implausible read; call EL27", "Correct reads; open EL27 with device number", ADD,
     "Meter Reading tab (correct / validate); utilities search by meter serial number", "As meter reading above; enable utilities search", "CSR, billing", "—"),
    ("A", "Billed consumption history (ZCSMCONS_*)", "Consumption history by contract", ADD,
     "Premise > Billed Consumption (12 cycles, downloadable) and consumption graph", "Activate consumption service", "CSR", "—"),
    ("A", "Data Environment program", "Premise / device-location data environment", ADD,
     "Premise workspace: customers, services per division, devices, contracts, owner", "Activate premise integration (replication + on-demand reads)", "CSR", "—"),
    ("A", "Hydrant full install; hydrant move-in tool", "Hydrant installation and move-on", LNK,
     "Device installation in S/4HANA by link, then standard guided move-in on the hydrant premise; Hydrant case type with permit-number extension field", "Case type, extension field, URL mashup", "CSR (hydrant desk)", "D2 keeps the one-step tool"),
    ("A", "Set priority for IC alerts; customer alert count", "Alert prioritisation in the IC", CFG,
     "Add-on external alerts on the account; case priority; workflow-rule notifications", "Alert types and texts in S/4HANA; priority values; workflow rules", "Administrator", "—"),
    # B
    ("B", "Move-in service-order create from CRM", "MI order, interaction record, MI read", ADD,
     "Guided move-in with dry run, meter reading, security deposit, mailing address and Work Orders card", "Activate move services; scope divisions, deposit rules, move reasons", "CSR", "D1 for order-type rule"),
    ("B", "Move-out service creation from CRM", "MO order; hydrant meters removed", ADD,
     "Guided move-out with final reading and final-account details", "As move-in", "CSR", "D1 for payment-method default"),
    ("B", "Install-meter scenario (turn-on vs install-meter)", "Order type depends on meter presence", ADD,
     "Move raises the service order; the City rule for order type is not standard", "—", "—", "D1"),
    ("B", "Update contract account at move-out", "Outgoing payment method on final account", ADD,
     "Contract Account step of the guided move-out", "—", "CSR", "D1 to default it"),
    ("B", "MI / MO creation, reversal, date-change workflows (6)", "Validations, deposit, dunning, payment method, dates", ADD,
     "Standard move create / change with dry-run validations and standard S/4HANA checks; security deposit standard; reversal to verify (else by link)", "Scope move change; deposit rules", "CSR", "D1 for defaults"),
    ("B", "Owner move-in workflow", "Owner moved in at tenant move-out", S4,
     "Standard IS-U owner allocation", "Owner allocation customising in S/4HANA", "Back office", "—"),
    ("B", "Post Credit / Post Refund approval workflows", "Approval in the business lead's SAP inbox", S4,
     "Standard FI-CA approval options in S/4HANA (to verify against the City thresholds); approver in My Inbox", "S/4HANA workflow / approval customising", "Billing lead", "D9 (optional)"),
    ("B", "Mass MI / MO; SEW move-outs; MCF move-in requests; mass move utility; owner-allocation mass tool", "Batch and portal move processing", S4,
     "Back-office programs in S/4HANA without the CRM leg", "—", "Back office", "D2"),
    # C
    ("C", "IR on instalment-plan deactivation", "Interaction record when a plan is deactivated", CFG,
     "Logged on the case when the agent deactivates in the add-on; batch deactivation not visible", "Timeline settings", "—", "D4"),
    ("C", "Contacts for MI / MO date change; bankruptcy contacts", "Automatic BP contacts", CFG,
     "Agent adds a case or note; move document visible on the premise", "Case types 'Move correction', 'Bankruptcy'", "CSR", "D4"),
    ("C", "Mass creation of interaction records", "Bulk IR creation", CFG,
     "Case import with the standard SvC data import tool", "Import template", "Administrator", "—"),
    ("C", "Cityworks IR update with work-order number", "Work-order number on the IR", CFG,
     "Extension field 'Cityworks work order' on the case, maintained by the agent", "Extension field (key-user)", "CSR", "D5"),
    ("C", "IR status change; archived-contract IR mapping; IR file upload", "IR lifecycle maintenance", RET,
     "Case status is native; no IR lifecycle", "—", "—", "—"),
    # D
    ("D", "BP replication ECC → CRM; ECRMREPLM restart; queue monitoring; BDoc tools; request loads", "Keep CRM in sync with ECC", RET,
     "SvC holds no utilities master data copy beyond SAP-delivered replication of BP, contract account, premise and PoD; monitoring in Integration Suite", "Integration Suite monitoring and alerting", "Integration support", "—"),
    ("D", "Replication log for contracts; lock-flag, TMD and address-usage sync; status fixes; CRMMLSGUID / CRMPRLS deletion; ZCS_ECC_CRM_BP delete; business-agreement archiving; CRM products and MDT mapping", "Middleware housekeeping", RET,
     "Not needed – no CRM middleware", "—", "—", "—"),
    # E
    ("E", "USPS city / ZIP / ZIP+4 loads into CRM tables (initial and monthly)", "Postal reference data in zcrm_* tables", S4,
     "Postal reference data in the standard S/4HANA regional structure", "Regional-structure load and postal check activation", "Master-data team", "G10"),
    ("E", "Address inconsistency and fix reports (ADRC / BUT020 / BUT021, floor, language, PO box)", "Address clean-up", S4,
     "S/4HANA address data quality reports on the single address master", "—", "Master-data team", "G10 option B for cleansing"),
    ("E", "BP mailing-address validation on the CRM UI", "Validation at entry", ADD,
     "Standard account address maintenance in SvC; S/4HANA is system of record and checks the address", "—", "CSR", "G10"),
    # F
    ("F", "Letter reports (Adjustment No Basis, Cross Meter, Unauthorized Use, High Bill, Deceased, Flow Test, Payment on Closed Account)", "Agent-launched letters", LNK,
     "S/4HANA correspondence by link", "Correspondence types per letter", "CSR, billing", "D3 required; D7 optional"),
    ("F", "11 Smart Forms / Adobe forms", "Letter layouts", S4,
     "Adobe forms in S/4HANA output management", "Form templates", "Forms developer", "D3"),
    # G
    ("G", "SEW portal interfaces (MI / MO / transfer, budget bill, customer sync, bill notification, payments, PDF bills)", "Portal ↔ ECC", S4,
     "Stay S/4HANA integrations on Integration Suite; results visible in SvC", "—", "Integration", "—"),
    ("G", "SEW IVR payments", "IVR payments to ECC", S4,
     "Unchanged; payments visible in Contract Account payments", "—", "—", "—"),
    ("G", "PromisePay interfaces and programs; instalment-plan letter", "Third-party payment plans", S4,
     "Interfaces stay with S/4HANA; payments and locks visible in SvC", "—", "Collections", "D6 (optional)"),
    ("G", "Customer metrics to Confluence (22 KPIs)", "KPI extract", CFG,
     "SvC standard analytics (cases, SLA, channels); billing and collection KPIs in S/4HANA reporting", "Standard reports and dashboards", "Supervisor", "—"),
    ("G", "New phone system / screen-pop", "CTI for the replacement phone system", CFG,
     "SvC third-party CTI integration with Zoom Contact Center (if Zoom ships an SvC V2 adapter)", "Live-activity / CTI settings; Zoom widget", "Administrator", "D8 if no adapter"),
    ("G", "Agent-taken card payments", "Card payments on the phone", LNK,
     "City PCI payment page (gateway) by link; no card data in SvC", "URL mashup", "CSR", "G11 (optional)"),
]

# standard SvC configuration building blocks used by the replacements
CONFIG = [
    ("Utilities add-on activation", "Communication system and arrangements to S/4HANA; SAP-delivered iFlows deployed (Master Data, Premise, Contract Account); S/4HANA notes and IS-UT prerequisites; communication configurations (Financials, Premise, Move, Common, Contract Account, Collections, Alerts)", "Integration / SvC administrator"),
    ("Case types and categories", "Billing inquiry, high bill, payment arrangement, move request / correction, returned mail, tax exemption, bankruptcy, landlord request, hydrant, backflow, billing request (correction, manual charge / credit), complaint", "SvC administrator"),
    ("Workflow rules and service levels", "Routing to teams (Customer Service, Billing, Credit & Collections, Field Services, Water Quality, Cross-Connection Control); escalation and notifications; SLA per case type", "SvC administrator"),
    ("Extension fields", "Account passphrase (masked, restricted), Cityworks work order, hydrant permit number, tax-exemption certificate reference", "Key user"),
    ("URL mashups / links", "S/4HANA apps for FI-CA posting, correspondence, owner allocation, meter-reading results, billing, backflow notifications, device installation; parameters contract account / premise / device", "SvC administrator + S/4HANA launchpad roles"),
    ("Screen adaptation", "Hide or reorder add-on actions per role (invoice reversal, reading override, lock changes)", "SvC administrator"),
    ("Analytics", "Standard case, SLA and channel reports and dashboards for supervisors", "Supervisor / administrator"),
    ("Identity", "SSO through SAP Cloud Identity Services to SvC and S/4HANA Fiori; business roles", "Security"),
]

D = BrandedDoc("Utility Client  |  SCv2 Standard Feature Replacement Guide", f"v1.0  |  {DATE}")
D.title("Standard Feature Replacement Guide – CRM Developments on Service Cloud V2",
        "Which standard Service Cloud V2, Utilities add-on or S/4HANA feature replaces each existing CRM development, how to set it up, and what remains a gap",
        "Utility Client – S/4HANA Migration Project, Track 2 customer service (Service Cloud V2 scope only)")
c = Counter(o[3] for o in OBJ)
import re
gaps = sorted(set(re.findall(r"[DG][0-9]+", " ".join(o[7] for o in OBJ))), key=lambda x: (x[0], int(x[1:])))
D.table(["Item", "Detail"], [
    ["Scope", f"{len(OBJ)} inventory lines covering the about 75 CRM-dependent developments (groups A–G)"],
    ["Basis", "CRM Developments Inventory and SCv2 Disposition (9 Nov 2026); CRM Process Fit v1.1; SOP and CRM Inventory Fit-Gap v1.1"],
    ["Rule", "Standard first: retire, then the Utilities add-on, then SvC configuration, then an S/4HANA app by link. A development is designed only where none of these is acceptable (FDD / TDD pack)"],
    ["Scope boundary", "Service Cloud V2 only – AMI / MDM integration excluded"],
], [1.3, 5.7], size=8)

D.h("1. Summary", 1)
D.table(["Replacement type", "Inventory lines"], [[k, str(c[k])] for k in (RET, ADD, CFG, LNK, S4)] + [["Total", str(len(OBJ))]], [4.0, 1.2], size=8)
D.body("Residual gaps referenced in this guide: " + ", ".join(gaps) + ". Each has a functional and technical design in the FDD / TDD pack.")

D.h("2. Standard Building Blocks", 1)
D.body("The replacements use these standard configuration blocks; each is set up once and reused across many CRM objects.")
D.table(["Building block", "Content", "Owner"], [list(x) for x in CONFIG], [1.6, 4.2, 1.2], size=7.2)

D.h("3. Object-by-Object Replacement", 1)
for i, (g, name) in enumerate(GROUPS.items(), start=1):
    grp = [o for o in OBJ if o[0] == g]
    D.h(f"3.{i} Group {g} – {name}", 2)
    for o in grp:
        D.table(["Aspect", f"{o[1]}"], [
            ["Today (CRM)", o[2]], ["Replacement type", o[3]], ["Standard feature", o[4]], ["Set-up", o[5]], ["Role(s)", o[6]], ["Residual gap", o[7]],
        ], [1.4, 5.6], size=7.0)

D.h("4. Verification on the Test Tenant", 1)
for lead, t in [
    ("Move reversal:", "confirm reversal of move-in / move-out from the agent desktop; else link to S/4HANA."),
    ("Exceptions tab:", "confirm which BPEM cases show on Premise and Contract Account."),
    ("Locks:", "confirm agents can create and change dunning / collection locks from the add-on."),
    ("Work Orders card:", "confirm how the service order and its type are created during the move (sizes D1)."),
    ("FI-CA approvals:", "confirm the standard approval covers credits and refunds at the City thresholds (decides D9)."),
    ("Apps for links:", "confirm the S/4HANA 2025 Fiori apps / transactions and their URL parameters for each link."),
    ("Zoom:", "confirm a delivered SvC V2 adapter (decides D8)."),
]:
    D.bullet(t, lead)
D.save(BASE + ".docx")

xlsx(BASE + ".xlsx", [("Replacement", ["Group", "CRM development", "Today", "Replacement type", "Standard feature", "Set-up", "Role(s)", "Residual gap"], [list(o) for o in OBJ]),
                      ("Building blocks", ["Building block", "Content", "Owner"], [list(x) for x in CONFIG])])
if __name__ == "__main__":
    import nnww_client_alias as CA
    print(BASE + ".docx", "client name left:", CA.alias_docx(BASE + ".docx"), dict(c), gaps)
