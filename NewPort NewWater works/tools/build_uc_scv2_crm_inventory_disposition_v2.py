# -*- coding: utf-8 -*-
"""CRM Developments Inventory and Service Cloud V2 Disposition - v2.2 (rebuild of 9 Nov 2026; corrected against the RFP).

Rebuilds the 9 Nov 2026 inventory / disposition on the current basis:
  * object-level recount of the CRM-dependent RICEFW objects in the RFP attachment
    'Current System Landscape and Projected Future Landscape' (sections 1.7 interfaces, 1.8 workflows,
    1.9 enhancements, 1.10 reports, 1.11 forms) instead of the Nov 9 estimates
  * the four no-development levers and builds D1-D9 (CRM Process Fit v1.1), G10 / G11 and the 55-SOP fit
    (SOP and CRM Inventory Fit-Gap v1.1) - loaded from build_uc_scv2_sop_inventory_fit_gap.py
  * SOW scope: Service Cloud V2 only; AMI / MDM integration with S/4HANA excluded; custom (Track 3)
    integrations need explicit agreement
  * v2.2: five lines added, one duplicate removed, one complexity corrected, checked against
    nnww_crm_developments_rfp_data.py (51 CRM developments). Line numbers of v2.1 are kept.
  * the latest SAP Bill of Materials (term 31 Mar 2026 - 31 Mar 2027)

Usage: python build_uc_scv2_crm_inventory_disposition_v2.py
"""
import os, sys, datetime
from collections import Counter, OrderedDict
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_client_alias as CA

ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "Utility_Client_SCv2_CRM_Developments_Inventory_and_Disposition_v2.2.docx")
DATE = datetime.date.today().strftime("%d %B %Y")

# builds, gaps and SOP fit from the fit-gap builder, so every document tells the same story
_p = os.path.join(HERE, "build_uc_scv2_sop_inventory_fit_gap.py")
_src = open(_p, encoding="utf-8").read()
FG = {"__file__": _p, "__name__": "fitgap"}
exec(compile(_src[:_src.index("# ---------------------------------------------------------------- derived")], "fitgap", "exec"), FG)
BUILDS, EXTRA, SOP, R = FG["BUILDS"], FG["EXTRA"], FG["SOP"], FG["R"]
import nnww_scv2_alignment as AL
_g = AL.DEVS["G12"]
EXTRA = OrderedDict(list(EXTRA.items()) + [("G12", ("G12", _g[0], "SC-E03", _g[1], _g[2], _g[4], _g[3]))])  # v2.1
GAPS = OrderedDict(list(BUILDS.items()) + list(EXTRA.items()))

RET, STD, CFG, LNK, S4, OUT_ = ("Retire", "Standard add-on", "SvC configuration", "S/4HANA by link", "S/4HANA back office", "Out of SvC scope")
DISP_ORDER = [RET, STD, CFG, LNK, S4, OUT_]
DISP_TXT = {
    RET: "Exists only because CRM is a separate system or runs in the CRM Web UI. Nothing to build; removed with CRM.",
    STD: "Covered by the SAP Service Cloud V2 utilities add-on (contract account, payment arrangements, premise, meter reading, service orders, guided move-in / move-out / transfer, utilities search, external alerts).",
    CFG: "Covered by Service Cloud V2 settings: case types, routing and workflow rules, service levels, extension fields, screen adaptation, data import, analytics.",
    LNK: "S/4HANA Fiori app or GUI transaction opened from the agent desktop by external link / URL mashup with the contract account, premise or device passed as a parameter. Successor of the Transaction Launcher.",
    S4: "Back-office program or interface that stays in S/4HANA (remediated during the conversion, CRM calls removed). Results are visible in Service Cloud V2 through the add-on.",
    OUT_: "Outside the Service Cloud V2 scope in the SOW (AMI / MDM integration with S/4HANA).",
}

# ------------------------------------------------------------------ object-level inventory
# group, object (as named in the attachment), section, page, complexity, disposition, target in the new landscape, gap
INV = [  # 97 lines of v2.1 in their v2.1 order; corrected below
    # A - agent dashboards and tools launched from the CRM Web UI / Transaction Launcher
    ("A", "Billing dashboard report from CRM", "1.9", 19, "Medium", STD, "Premise > Meter Reading (enter, correct, reverse); contract-account invoice reversal; meter-read monitoring and invoice creation in S/4HANA by link", ""),
    ("A", "FI Dashboard", "1.9", 19, "High", STD, "Contract Account: balances, financials, payments, locks, bank data, security deposits, all payment arrangements", ""),
    ("A", "Customer Letter Dashboard", "1.9", 19, "Low", LNK, "S/4HANA correspondence opened by link with the contract account; one-click request from the case is optional", "D3, D7"),
    ("A", "Service Order Dashboard", "1.9", 20, "High", STD, "Premise > Service Orders (create for a premise / device location); operation and test orders by link", ""),
    ("A", "General Service Order", "1.9", 21, "Medium", STD, "Premise > Service Orders", ""),
    ("A", "Meter Service Order", "1.9", 21, "Medium", STD, "Premise > Service Orders with the device location", ""),
    ("A", "Test Service Order", "1.9", 21, "Medium", LNK, "S/4HANA service-order app by link (meter test is not a premise order in the add-on)", ""),
    ("A", "Mobility Dashboard (order closing)", "1.9", 21, "High", RET, "Not an agent task – closing stays with Clevest and the S/4HANA back office", ""),
    ("A", "Owner Allocation Dashboard", "1.9", 20, "Medium", LNK, "S/4HANA owner allocation by link with the premise; landlord request logged as a case", ""),
    ("A", "AMI Exception dashboard", "1.9", 22, "High", OUT_, "AMI exception handling stays in S/4HANA; AMI / MDM integration is outside the SvC scope", ""),
    ("A", "Backflow Notifications Cockpit", "1.9", 24, "High", LNK, "S/4HANA notification app by link if customer service handles backflow calls", ""),
    ("A", "Correct Implausible read from CRM", "1.9", 19, "Medium", STD, "Premise > Meter Reading: edit / validate / override readings", ""),
    ("A", "Call EL27 from CRM", "1.10", 43, "Medium", STD, "Premise > Meter Reading; utilities search by meter number", ""),
    ("A", "Billed consumption history from Transaction Launcher (ZCSMCONS_*; two programs)", "1.9 / 1.10", 18, "Low", STD, "Premise > Billed Consumption", ""),
    ("A", "Data Environment program (premise / device location)", "1.9", 21, "Low", STD, "Premise view: customers, services, installed devices", ""),
    ("A", "Create Hydrant Meter Full Install from CRM", "1.9", 17, "Low", LNK, "Device installation in S/4HANA by link from the Hydrant case, then standard move-in", "D2"),
    ("A", "Hydrant Move-In Tool", "1.9", 21, "Low", STD, "Standard guided move-in after the hydrant installation; mass use via the remediated program", "D2"),
    ("A", "Post Charge/Credit at Contract Account (with BP contact)", "1.9", 17, "Low", LNK, "FI-CA posting in S/4HANA by link; reason on the case (contact replaced by the case)", "D9 (optional)"),
    ("A", "Post Charge/Credit at Contract (with BP contact)", "1.9", 17, "Medium", LNK, "As above, at contract level", "D9 (optional)"),
    ("A", "Customer Alert Count", "1.9", 31, "Low", CFG, "Add-on external alerts (S/4 logic G12, catalogue A01–A08) and SvC analytics on alerts", "G12"),
    ("A", "Set Priority for IC Alerts (SAP Note 2388153)", "1.9", 34, "Medium", CFG, "External-alert groups HIGH / MEDIUM / INFO from the S/4 alert logic (G12); case priority rules – Immediate / Urgent / Normal / Low", "G12"),
    # B - move-in / move-out orchestration triggered from CRM
    ("B", "Move-In Service Order Create from CRM", "1.9", 20, "Medium", STD, "Guided move-in with the Work Orders card; order type and defaults by rule", "D1"),
    ("B", "Move-Out Service creation from CRM", "1.9", 20, "Low", STD, "Guided move-out; hydrant device removal in S/4HANA", "D1"),
    ("B", "Create Service Orders for Move-Out/In scenario – install meter", "1.9", 20, "Medium", STD, "Turn-on vs install-meter order chosen by rule in S/4HANA", "D1"),
    ("B", "Update Contract Account Details for the Move-Out (payment method)", "1.10", 44, "Medium", S4, "Outgoing payment method on the final account set by rule in S/4HANA", "D1"),
    ("B", "Mass Move-In Service Order Create from CRM", "1.9", 20, "Medium", S4, "Remediated mass program in S/4HANA without the CRM leg", "D2"),
    ("B", "Mass Move-Out Service creation from CRM", "1.9", 20, "Medium", S4, "Remediated mass program in S/4HANA without the CRM leg", "D2"),
    ("B", "Report to create mass Move-In and Move-Out", "1.10", 40, "Medium", S4, "Remediated mass program in S/4HANA", "D2"),
    ("B", "Report to create mass move-in and move-out – owner allocation", "1.9", 17, "Low", S4, "Remediated mass program in S/4HANA", "D2"),
    ("B", "Report to mass create Move-Out Service Order for Online (SEW) Move-Out requests", "1.9", 20, "Medium", S4, "Back-office job in S/4HANA", "D2"),
    ("B", "Process MCF Move-In requests (SEW portal)", "1.9", 29, "Medium", S4, "Back-office job in S/4HANA", "D2"),
    ("B", "Report to display count of MI and MO from SEW portal and SAP CRM", "1.9", 31, "Low", S4, "Keep the SEW / S/4HANA counts; drop the CRM source", ""),
    ("B", "Workflow: Move-In Creation (validations, security deposit)", "1.8", 12, "Medium", STD, "Standard move create with dry run and S/4HANA checks; deposit by rule", "D1"),
    ("B", "Workflow: Move-In Reversal", "1.8", 12, "Medium", STD, "Standard move change / cancel; reversal by link where not offered", "D1"),
    ("B", "Workflow: Move-Out Creation (dunning procedure, payment method)", "1.8", 12, "Medium", STD, "Standard move-out; defaults by rule", "D1"),
    ("B", "Workflow: Move-Out Reversal", "1.8", 12, "Medium", STD, "Standard move change / cancel; reversal by link where not offered", "D1"),
    ("B", "Workflow: Move-In Date change", "1.8", 12, "Medium", STD, "Standard move change (date)", "D1"),
    ("B", "Workflow: Move-Out Date change", "1.8", 12, "Medium", STD, "Standard move change (date)", "D1"),
    ("B", "Workflow: Owner Move-In", "1.8", 12, "Medium", LNK, "S/4HANA owner allocation by link", ""),
    ("B", "Workflow: Post Credit (approval to business lead's SAP inbox)", "1.8", 12, "High", S4, "Standard FI-CA dual control in S/4HANA; approval from a case is optional", "D9 (optional)"),
    ("B", "Workflow: Post Refund (approval to business lead's SAP inbox)", "1.8", 12, "High", S4, "Standard FI-CA dual control in S/4HANA; approval from a case is optional", "D9 (optional)"),
    # C - interaction records and BP contacts
    ("C", "Report to create Interaction Record on Instalment Plan deactivation", "1.9", 17, "Low", CFG, "Timeline entry / case from the S/4HANA event (no-development fallback: agent note)", "D4"),
    ("C", "Create Contact for Move-In/Out date change from CRM", "1.9", 20, "Low", CFG, "Timeline entry from the S/4HANA event", "D4"),
    ("C", "Create Contacts for Bankruptcy Move-In / Move-Out", "1.9", 19, "Low", CFG, "Bankruptcy case type; timeline entry from the S/4HANA event", "D4"),
    ("C", "Report to create interaction records in mass (ECC)", "1.9", 18, "Low", CFG, "Case import with the SvC data import tool", ""),
    ("C", "Report to create interaction records in mass in CRM", "1.9", 34, "Low", CFG, "Case import with the SvC data import tool", ""),
    ("C", "Cityworks: Interaction Record Update (work-order number)", "1.9", 21, "Low", CFG, "Extension field on the case; automatic update optional", "D5"),
    ("C", "Set archived contracts in ECC to Completed status in CRM", "1.9", 34, "Medium", RET, "Case status is native", ""),
    ("C", "Status change for Interaction Records", "1.9", 34, "Low", RET, "Case status is native", ""),
    ("C", "Upload IR / Contract Account files from presentation to application server", "1.9", 34, "Medium", RET, "Not needed without CRM interaction records", ""),
    # D - middleware and replication plumbing
    ("D", "Replication of Business Partner from ECC to CRM", "1.9", 34, "Medium", RET, "The add-on reads S/4HANA live; no replication", ""),
    ("D", "Tool to restart ECRMREPLM replication error entries", "1.9", 18, "Medium", RET, "No replication layer", ""),
    ("D", "Queue Monitoring tool – alert on stuck queues in ECC and CRM", "1.9 / 1.10", 18, "Low", RET, "No CRM middleware queues", ""),
    ("D", "BDoc Processing Tool – request load for stuck BDocs", "1.10", 54, "Medium", RET, "No BDocs", ""),
    ("D", "BDoc Processing Tool – continuous middleware monitor", "1.10", 55, "Medium", RET, "No BDocs", ""),
    ("D", "Report for Monitoring Replication Log for Contracts", "1.9", 32, "Low", RET, "No replication", ""),
    ("D", "Update CA lock flag comparing with ECC data (DFKKLOCKS vs CRMM_BUAG_H)", "1.9", 32, "Low", RET, "Locks read live from S/4HANA", ""),
    ("D", "Report to sync Technical Master Data between ECC and CRM", "1.9", 32, "Medium", RET, "No technical master data in SvC", ""),
    ("D", "Report to sync customer / BP address usage between ECC and CRM", "1.9 / 1.10", 17, "Low", RET, "S/4HANA is system of record for addresses", ""),
    ("D", "Report to remove the 'To be distributed' status (I1054)", "1.9 / 1.10", 35, "Low", RET, "No CRM contract distribution", ""),
    ("D", "Report to remove I1054 status", "1.10", 56, "Low", RET, "No CRM contract distribution", ""),
    ("D", "Remove the error status for replicated contracts (CRMD_ORDER / JEST)", "1.10", 54, "Low", RET, "No CRM orders", ""),
    ("D", "Deletion of CRMMLSGUID after client copy", "1.10", 56, "Medium", RET, "No CRM middleware", ""),
    ("D", "ZZ_DELETE_CRMPRLS report for replication setup issues", "1.10", 56, "Medium", RET, "No CRM middleware", ""),
    ("D", "Program to delete records from ZCS_ECC_CRM_BP", "1.10", 55, "Low", RET, "Custom mapping table retired", ""),
    ("D", "Archiving Business Agreement Object (delete CA in CRM)", "1.9", 34, "Medium", RET, "No business agreements in SvC", ""),
    ("D", "Create Products in CRM Mass (from rate categories)", "1.10", 55, "Medium", RET, "No CRM products", ""),
    ("D", "Assign multiple CRM Products to the given Master Data Template", "1.9", 20, "Medium", RET, "No CRM products", ""),
    # E - address and USPS data held in CRM tables
    ("E", "Business Partner Mailing address validation check (CRM UI)", "1.9 / 1.10", 32, "Low", STD, "Standard account address maintenance; S/4HANA checks the address", "G10"),
    ("E", "USPS Address Files load into zcrm_city_state / zcrm_zip_plus_4 – initial load", "1.9", 33, "Medium", S4, "CRM tables retired; USPS data in the S/4HANA regional structure", "G10"),
    ("E", "USPS Address Files load into zcrm tables – monthly delta", "1.9", 33, "Low", S4, "As above (monthly delta)", "G10"),
    ("E", "Remove leading space from Street Name (ZCRM_ZIP_PLUS_4)", "1.10", 54, "Low", RET, "CRM table retired", "G10"),
    ("E", "Report to check if BP or TMD address has issues", "1.10", 40, "Low", S4, "Keep as an S/4HANA data-quality report", "G10"),
    # F - customer correspondence launched by agents
    ("F", "Customer Follow Up Letters – Cross Meter", "1.9", 18, "Low", LNK, "S/4HANA correspondence by link", "D3"),
    ("F", "Customer Follow Up Letters – Unauthorized Use Letter", "1.9", 18, "Low", LNK, "S/4HANA correspondence by link", "D3"),
    ("F", "Report for high bill complaint follow-up", "1.9", 21, "Low", LNK, "S/4HANA correspondence by link from the High-bill case", "D3"),
    ("F", "Deceased Letter", "1.9", 31, "Low", LNK, "S/4HANA correspondence by link", "D3"),
    ("F", "Payment Received on Closed Account Letter", "1.9", 31, "Medium", LNK, "S/4HANA correspondence by link", "D3"),
    ("F", "Flow Test Letter", "1.9", 31, "Medium", LNK, "S/4HANA correspondence by link", "D3"),
    # G - channels that feed the front office
    ("G", "SEW to SAP (Portal Move-In Requests)", "1.7", 9, "High", S4, "Stays an S/4HANA integration; resulting move visible in SvC", ""),
    ("G", "SEW to SAP (Portal Move-Out Requests)", "1.7", 9, "High", S4, "As above", ""),
    ("G", "SEW to SAP (Portal Transfer Requests)", "1.7", 9, "High", S4, "As above", ""),
    ("G", "SEW to SAP (Budget Bill Requests)", "1.7", 9, "High", S4, "As above; budget billing plan visible on the contract account", ""),
    ("G", "SAP to SEW (Customer PDF Bill and Dunning files)", "1.7", 9, "High", S4, "Stays; the same bill PDF is shown in SvC", ""),
    ("G", "SAP to SEW (Customer Details Sync)", "1.7", 9, "High", S4, "Stays an S/4HANA integration", ""),
    ("G", "SAP to SEW (Bill Notification Details)", "1.7", 9, "High", S4, "Stays an S/4HANA integration", ""),
    ("G", "SAP to SEW (Payment Activity Details)", "1.7", 9, "High", S4, "Stays; payments visible in SvC payment history", ""),
    ("G", "SEW IVR to SAP (IVR phone payments)", "1.7", 9, "High", S4, "Stays; the new Zoom IVR routes payments to SEW as today", ""),
    ("G", "SAP to PromisePay (Customer Details)", "1.7", 10, "Medium", S4, "Stays an S/4HANA integration", "D6 (optional)"),
    ("G", "SAP to PromisePay (Past-due Balance Details)", "1.7", 10, "High", S4, "Stays an S/4HANA integration", "D6 (optional)"),
    ("G", "PromisePay to SAP (Customer Payments)", "1.7", 10, "High", S4, "Stays an S/4HANA integration", "D6 (optional)"),
    ("G", "PromisePay to SAP (Payment Plan details, dunning locks)", "1.7", 10, "High", S4, "Stays; locks visible on the contract account", "D6 (optional)"),
    ("G", "Promise to Pay – Create Customer Balance file", "1.9", 27, "High", S4, "Stays in S/4HANA", "D6 (optional)"),
    ("G", "Promise to Pay – Customer Account Info Report", "1.9", 27, "High", S4, "Stays in S/4HANA", "D6 (optional)"),
    ("G", "PromisePay – Program for Payment plan creation / update", "1.9", 27, "High", S4, "Stays in S/4HANA", "D6 (optional)"),
    ("G", "PromisePay – Program to process payment file", "1.9", 27, "High", S4, "Stays in S/4HANA", "D6 (optional)"),
    ("G", "SAP to Confluence (Customer Metrics Reports, 22 KPIs)", "1.7 / 1.10", 10, "High", S4, "Billing / collection KPIs from S/4HANA reporting; case and interaction KPIs from SvC analytics", ""),
]
# v2.2: line numbers of v2.1 stay valid (the use-case catalogue refers to them); number 61 is not used again
DROPPED = 61
assert INV[DROPPED - 1][1] == "Report to remove I1054 status" and len(INV) == 97
ADDED = [  # number, line, reason
    (98, ("B", "Move-In Service Order Create from CRM (third program: BP contacts, vacant premises)", "1.10", 44, "Medium", STD, "Guided move-in with the Work Orders card, as for number 22; work orders for vacant premises to be checked in the BPD-02 workshop", "D1")),
    (99, ("B", "Move-Out Service creation from CRM (third program: all contracts of a contract account / BP)", "1.10", 44, "Medium", STD, "Guided move-out, as for number 23", "D1")),
    (100, ("D", "Queue Monitoring tool – reprocessing of stuck middleware queues", "1.9 / 1.10", 34, "Medium", RET, "No CRM middleware queues", "")),
    (101, ("D", "Report for generating request loads", "1.9 / 1.10", 34, "Medium", RET, "No CRM middleware", "")),
    (102, ("D", "Report to create request objects for data download", "1.9 / 1.10", 34, "Low", RET, "Retired with the middleware; purpose to be confirmed", "")),
]
CHANGE = {60: "Number 61 merged into this line", 69: "Complexity Medium → Low", 53: "Split: second tool is number 100"}
CHANGE.update({n: "New" for n, _ in ADDED})
# cross-reference to 'CRM 7.0 Developments in Detail from the RFP' v1.0
XREF = {1: "A01", 2: "A02", 3: "A03", 12: "A04", 13: "A05", 14: "A06", 15: "A07", 16: "A08", 69: "A09", 21: "A10", 20: "A11",
        22: "B01", 98: "B02", 26: "B03", 23: "B04", 99: "B05", 27: "B06", 24: "B07", 43: "B08", 32: "B09",
        42: "C01", 45: "C02", 46: "C03", 47: "C04", 49: "C05", 48: "C06", 50: "C07", 44: "C08",
        51: "D01", 58: "D02", 59: "D03", 57: "D04", 56: "D05", 52: "D06", 62: "D07", 60: "D08", 53: "D09", 100: "D10",
        54: "D11", 55: "D12", 101: "D13", 102: "D14", 63: "D15", 64: "D16", 65: "D17", 66: "D18", 67: "D19", 68: "D20",
        70: "E01", 71: "E02", 72: "E03"}
_num = [(n, i) for n, i in enumerate(INV, 1) if n != DROPPED] + ADDED
INV = [i + (n, XREF.get(n, ""), CHANGE.get(n, "")) for n, i in sorted(_num, key=lambda x: (x[1][0], x[0]))]
from nnww_crm_developments_rfp_data import DEV as _DEV
_dev = {d["id"]: d for d in _DEV}
assert sorted(XREF.values()) == sorted(_dev), "every CRM development of the RFP must be in the inventory exactly once"
for _i in INV:  # complexity and page must equal the RFP extract
    if _i[9]:
        _d = _dev[_i[9]]
        assert _i[4] == _d["cx"] and _i[3] in (_d["p9"], _d["p10"]), (_i, _d["cx"], _d["p9"], _d["p10"])

# agent-launched letter forms (section 1.11) - part of D3
FORMS = [
    ("Adjustment Letter – Exam results 5-year investigation", "Adobe form", 57), ("Adjustment Letter – Exam results leak found", "Adobe form", 57),
    ("Adjustment Letter – Exam results no adjustment", "Adobe form", 57), ("Adjustment Letter No Basis", "Adobe form", 57),
    ("Cross Meter letter", "Adobe form", 59), ("High Bill Customer Response Letter", "Adobe form", 59), ("Over Read Adjust Letter", "Adobe form", 59),
    ("Re-Read Exam Letter", "Adobe form", 59), ("Unauthorized use letter", "Adobe form", 60), ("Water Flow Test Letter", "Adobe form", 60),
    ("Meter access Letter", "Adobe form", 60), ("Deceased Letter", "Smart form", 60), ("Payment received on closed account letter", "Smart form", 60),
    ("Flow test letter", "Smart form", 60),
]

# related back-office objects the inventory deliberately excludes (they never touched CRM)
RELATED = [
    ("13 USPS programs that load city, postal-code and street data into the ECC address tables (sections 1.9, p. 32–33)",
     "Not CRM-dependent. They are the basis of G10 option A: remediate and keep them in S/4HANA."),
    ("AMI-BR3 tools, Sentryx interfaces and AMI exception tools (about 30 objects, sections 1.7 and 1.9)",
     "Not CRM-dependent and outside the Service Cloud V2 scope (AMI / MDM integration)."),
    ("Backflow master-data, inspection and notification programs (about 10 objects)", "S/4HANA plant-maintenance back office; only the cockpit was launched by agents."),
    ("Archived BP / contract / contract-account contact reports (section 1.9, p. 13)", "ECC contact archive; relevant to the interaction-history decision (section 7), not to CRM."),
    ("Six more customer-letter programs: Adjustment Letter – No Basis (p. 18), Customer Credit Reference Letter (p. 19), Thank you letter (p. 21), "
     "Adjustment Letter – Manually Triggered, six variations, High (p. 26), Adjustment Letter – Frozen Pipes and Change Out Meter (both p. 41)",
     "To decide. They are the same kind of program as group F, but v2.0 and v2.1 did not count them. If agents start them today, they join group F as S/4HANA by link and D3 grows. See section 10."),
    ("Dunning, billing, invoice and statement forms (section 1.11)", "Mass print output, not agent-launched; S/4HANA conversion scope."),
]

GROUP_NAME = OrderedDict([
    ("A", "Agent dashboards and tools launched from the CRM Web UI / Transaction Launcher"),
    ("B", "Move-in / move-out orchestration triggered from CRM (reports and workflows)"),
    ("C", "Interaction records and BP contacts"),
    ("D", "CRM middleware and replication plumbing"),
    ("E", "Address and USPS reference data held in CRM tables"),
    ("F", "Customer correspondence launched by agents"),
    ("G", "Channels that feed the front office (SEW, IVR, PromisePay, metrics)"),
])

# ------------------------------------------------------------------ derived figures
N = len(INV)
by_disp = Counter(i[5] for i in INV)
by_grp = OrderedDict((g, Counter(i[5] for i in INV if i[0] == g)) for g in GROUP_NAME)
no_code = sum(by_disp[d] for d in (RET, STD, CFG, LNK))
gap_objs = Counter()
for i in INV:
    for g in [x.split()[0] for x in i[7].split(",") if x.strip()]:
        gap_objs[g] += 1
sop_fit = Counter(v[0] for v in SOP.values())
sop_gaps = Counter()
for v in SOP.values():
    for g in [x.strip() for x in v[2].split(",") if x.strip()]:
        sop_gaps[g] += 1
req = [g for g, d in GAPS.items() if d[4].startswith("Required") and "only if" not in d[4]]
opt = [g for g in GAPS if g not in req]
pct = lambda a, b: f"{round(100 * a / b)} %"

# ------------------------------------------------------------------ document
D = BrandedDoc("Utility Client  |  CRM Developments Inventory and Service Cloud V2 Disposition", f"v2.2  |  {DATE}")
D.title("CRM Developments Inventory & Service Cloud V2 Disposition",
        "Every CRM-dependent development, where it goes on Service Cloud V2, and what is left to build",
        "Utility Client – S/4HANA Migration Project · Rebuild of the 9 November 2026 disposition on the SOW, SOP and latest Bill of Materials basis")

D.body(f"v2.2 ({DATE}): the list was checked line by line against the CRM developments in the RFP. Five lines were added, one duplicate was removed and one complexity rating was corrected: "
       f"97 lines become {N}. The number and scope of the builds (D1–D9, G10–G12) do not change. Section 1 shows every change.")
D.body("v2.1 (" + AL.ALIGN_DATE + "): G12 added – S/4HANA logic for the external alert catalogue A01–A08 (Configuration Guide v1.4).")
D.h("1. Summary", 1)
D.body(f"A recount of the RFP attachment 'Current System Landscape and Projected Future Landscape' finds {N} CRM-dependent objects plus {len(FORMS)} agent-launched letter forms. "
       f"{no_code} of the {N} objects ({pct(no_code, N)}) need no code on either side: {by_disp[RET]} are retired with CRM, {by_disp[STD]} are covered by the standard utilities add-on, "
       f"{by_disp[CFG]} by Service Cloud V2 configuration and {by_disp[LNK]} by an S/4HANA app opened from the agent desktop. "
       f"{by_disp[S4]} stay as S/4HANA back-office programs or interfaces (remediated in the conversion, CRM calls removed) and {by_disp[OUT_]} is outside the Service Cloud V2 scope.")
D.body(f"What is left to build collapses into {len(GAPS)} items: {len(req)} required ({', '.join(req)}) and {len(opt)} optional or conditional ({', '.join(opt)}), "
       "each optional item with a no-development fallback. Four required items (D1, D2, D3, G10) sit in S/4HANA and are needed whichever front office the City runs.", bold_lead="Builds.")
D.table(["Disposition", "Objects", "Share", "What it means"],
        [[d, str(by_disp[d]), pct(by_disp[d], N), DISP_TXT[d]] for d in DISP_ORDER], [1.35, 0.6, 0.55, 4.5], size=7.6)
D.h("What changed from v2.1", 2)
D.table(["No.", "Change", "RFP reference", "Effect"], [
    ["98", "Added: Move-In Service Order Create from CRM, third program", "1.10 p44", "Standard add-on, build D1. The RFP lists three programs with this name; v2.1 had two."],
    ["99", "Added: Move-Out Service creation from CRM, third program", "1.10 p44", "Standard add-on, build D1. The RFP lists three programs with this name; v2.1 had two."],
    ["100", "Added: Queue Monitoring tool, reprocessing", "1.9 p34, 1.10 p55", "Retire. v2.1 had both queue tools on line 53. They are two programs: number 53 sends an alert (Low), number 100 processes stuck entries again (Medium)."],
    ["101", "Added: Report for generating request loads", "1.9 p34, 1.10 p56", "Retire."],
    ["102", "Added: Report to create request objects for data download", "1.9 p34, 1.10 p56", "Retire. The description in the RFP does not match the name (section 10)."],
    ["61", "Removed: Report to remove I1054 status", "1.10 p56", "Same program as number 60: I1054 is the status 'To be distributed'. Number 61 is not used again."],
    ["69", "Complexity corrected: mailing address validation check", "1.9 p32, 1.10 p54", "Low, not Medium."],
], [0.4, 2.4, 1.2, 3.0], size=7.6)
D.table(["Figure", "v2.1", "v2.2"], [
    ["CRM-dependent objects", "97", str(N)],
    ["Retire", "23", str(by_disp[RET])],
    ["Standard add-on", "20", str(by_disp[STD])],
    ["SvC configuration / S/4HANA by link / S/4HANA back office / out of scope", "8 / 14 / 31 / 1", " / ".join(str(by_disp[d]) for d in (CFG, LNK, S4, OUT_))],
    ["Objects that need no new code", "65 of 97 (67 %)", f"{no_code} of {N} ({pct(no_code, N)})"],
    ["Objects linked to build D1", "10", str(gap_objs["D1"])],
    ["Builds / of which required", "12 / 7", f"{len(GAPS)} / {len(req)}"],
], [4.0, 1.5, 1.5], size=7.6)
D.body("Numbers of v2.1 stay valid, so documents that refer to them do not need new numbers. The effort estimates of the builds were not changed.", bold_lead="Numbering. ")
D.h("What changed from the 9 November version", 2)
D.table(["Topic", "9 November 2026", "This version"], [
    ["Inventory", "About 75 objects, estimated from groupings", f"{N} objects and {len(FORMS)} letter forms, listed one by one with section and page of the attachment (appendix A)"],
    ["Scope", "Front office incl. AMI views and remote connect / disconnect", "Service Cloud V2 only, per the SOW; AMI / MDM integration with S/4HANA excluded"],
    ["Disposition", "Five dispositions; about 12 objects re-platformed on BTP", "Four no-development levers first; move workflows, credit / refund approval and hydrant tools moved from 're-platform' to 'standard first, build only the residue'"],
    ["Builds", "Not itemised", f"{len(GAPS)} items (D1–D9, G10–G12) with platform, effort and SOW position (section 6)"],
    ["Telephony", "New phone system, vendor unknown", "Zoom Contact Center (named in the SOW); D8 only if Zoom has no delivered Service Cloud V2 adapter"],
    ["SOPs", "Not covered", "All 55 SOPs mapped to Service Cloud V2 (section 8)"],
    ["Licences", "BOM of 30 December 2025 (Integration Suite 3 tenants, Build Process Automation 10, Work Zone 300, 75 AI Units)",
     "Latest BOM: Integration Suite funded from the BTP Enterprise Agreement credits; SAP Build users replace Work Zone / Build Process Automation; AI Units 50 (section 2)"],
], [1.1, 2.6, 3.3], size=7.6)

D.h("2. Current landscape and target", 1)
D.body("The City runs SAP CRM 7.0 EHP7 SP10 as the agent front office (Interaction Center Web UI) on top of SAP ERP 6.0 EHP7 SP10 with IS-U, linked by CRM middleware. "
       "The target replaces CRM with SAP Service Cloud V2 and the utilities add-on on S/4HANA Cloud Private Edition (utilities).")
D.table(["Fact", "Value", "Why it matters for Service Cloud V2"], [
    ["Current SAP release", "ERP 6.0 EHP7 SP10, CRM 7.0 EHP7 SP10, BW 7.4, PI 7.5, Solution Manager 7.2 (attachment 1.1)", "CRM and its middleware disappear; PI 7.5 is not supported for the Service Cloud V2 content"],
    ["Current SAP users", "181 Limited Professional, 23 Professional, 13 Developer (attachment 1.3)", "Only a subset become Service Cloud agents; the rest stay in S/4HANA"],
    ["Phone and IVR", "IVR being replaced; new interface to SAP expected (attachment 1.5); Zoom Contact Center per the SOW", "Screen-pop and call logging through the Zoom adapter (D8 if not delivered)"],
    ["Customer portal", "SEW, about 111,000 registered; SEW IVR and card payments (attachment 1.5)", "SEW stays and integrates with S/4HANA; agents see the results in Service Cloud"],
    ["Field and work management", "Clevest (service orders); Cityworks", "Service orders visible on the premise; Cityworks number on the case (D5)"],
    ["Correspondence", "Datamatx print and mail of SAP letters (attachment 1.11)", "Letters stay S/4HANA output (D3); agents trigger them by link or one click (D7)"],
    ["AMI", "Sentryx, about 133,500 meters", "Outside the Service Cloud V2 scope; AMI exception tooling stays in S/4HANA"],
    ["Clean-core mandate", "Readiness Check: 3,782 custom objects, 491 modifications; justify RICEFW reduction (attachment 2)", "Every CRM object gets a disposition and the metric in section 9"],
], [1.3, 2.9, 2.8], size=7.6)
D.h("Licences on the latest Bill of Materials (relevant lines)", 2)
D.table(["Line", "Quantity", "Use in this disposition"], [
    ["SAP Service Cloud Version 2", "50", "Agent desktop users"],
    ["SAP Service Cloud V2, utilities add-on", "50", "Standard add-on dispositions"],
    ["SAP Service Cloud (8019832)", "50", "To confirm – possible duplicate of Version 2"],
    ["SAP S/4HANA Cloud Private Edition / utilities", "136 / 130", "System of record; S/4HANA-by-link and back-office dispositions; D1–D3"],
    ["SAP BTP Enterprise Agreement", "1", "Funds Integration Suite (no named Integration Suite line any more) – D4–D8 and the SAP-delivered add-on flows"],
    ["SAP Build base / premium / developer / runtime", "458 / 136 / 11 / 6,650", "D9 approval workflow and approver inbox (replaces Build Process Automation and Work Zone)"],
    ["AI Units", "50", "Premium AI on Service Cloud V2 (case summary, Joule) – not needed for any disposition"],
], [2.5, 1.2, 3.3], size=7.6)
D.body("See the SAP Bill of Materials Analysis v1.1 for the full line-by-line review.")

D.h("3. Inventory method", 1)
D.bullet("Read every row of sections 1.7 (interfaces), 1.8 (workflows), 1.9 (enhancements), 1.10 (reports) and 1.11 (forms and letters) of the attachment.", "Source. ")
D.bullet("An object is CRM-dependent if it runs in or is launched from the CRM Web UI or Transaction Launcher, creates or maintains CRM interaction records, "
         "exists only to keep CRM and ECC in sync, holds data in CRM tables, or is a channel whose result the agent must see.", "Rule. ")
D.bullet("Sections 1.9 and 1.10 list many programs twice under different names; each object is counted once and both references are shown.", "Duplicates. ")
D.bullet("All CRM developments of the document 'CRM 7.0 Developments in Detail from the RFP' v1.0 (A01 to E03) are in this list exactly once. Appendix A shows the reference. "
         f"The other {N - len(XREF)} lines are in the list because this inventory has a wider rule: they are close to the agent or bring data to the agent, but they do not run in CRM.", "Cross-check. ")
D.bullet("Related back-office objects that never touched CRM (USPS address programs, AMI tools, backflow master data) are listed in section 5.8, not counted.", "Exclusions. ")
D.table(["Group", "Objects"] + DISP_ORDER, [[g + " – " + GROUP_NAME[g], str(sum(c.values()))] + [str(c[d] or "–") for d in DISP_ORDER] for g, c in by_grp.items()]
        + [["Total", str(N)] + [str(by_disp[d]) for d in DISP_ORDER]], [1.95, 0.6, 0.55, 0.7, 0.95, 0.75, 0.8, 0.7], size=7)

D.h("4. Disposition framework", 1)
D.body("Try each lever in order and stop at the first that covers the requirement. Levers 1–4 add no custom code and count in full toward the clean-core metric.")
D.table(["#", "Lever / disposition", "Use when", "Where it lands"], [
    ["1", RET, "The object exists only because CRM kept its own copy of ECC data or ran its own UI", "Nowhere"],
    ["2", STD, "Contract account, payment arrangements, premise, meter reading, service orders, guided moves, utilities search, alerts", "Add-on scoping, code lists, SAP-delivered integration flows"],
    ["3", CFG, "Case types, routing, service levels, extension fields, screen adaptation, data import, analytics", "Administrator settings, transported by change project"],
    ["4", LNK, "Back-office transactions an agent needs now and then", "External link / URL mashup with parameters, Fiori launchpad role, SSO"],
    ["5", S4, "Mass jobs, interfaces and data-quality programs", "S/4HANA custom code remediated in the conversion (clean-core ATC checks); CRM calls removed"],
    ["6", "Build (D1–D9, G10–G12)", "Automation the standard does not give and the City wants to keep", "S/4HANA rules / programs, Integration Suite flows, SAP Build"],
], [0.3, 1.5, 3.0, 2.2], size=7.6)
D.body("Two rules keep it honest. No CRM 'dashboard' is rebuilt inside Service Cloud V2: the S/4HANA app exists, so the link is the answer unless agents need it on most calls. "
       "Interaction records are not recreated one for one: cases are opened for work that needs tracking; a routine inquiry is a timeline entry.")

D.h("5. Disposition by group", 1)
sec = 1
for g, name in GROUP_NAME.items():
    rows = [i for i in INV if i[0] == g]
    D.h(f"5.{sec} {g}. {name} – {len(rows)} objects", 2); sec += 1
    D.table(["No.", "CRM development", "Ref.", "Cplx", "Disposition", "Target in Service Cloud V2 / S/4HANA", "Gap"],
            [[str(i[8]), i[1], f"{i[2]} p{i[3]}", i[4][0], i[5], i[6], i[7] or "—"] for i in rows], [0.38, 1.87, 0.6, 0.4, 0.95, 2.2, 0.6], size=6.8)
    if g == "F":
        D.body(f"Agent-launched letter forms in section 1.11 ({len(FORMS)}) – rebuilt as S/4HANA Adobe forms under D3:", bold_lead="Forms.")
        D.table(["Form", "Type", "Page"], [[f[0], f[1], str(f[2])] for f in FORMS], [4.4, 1.4, 0.6], size=7)
        D.body("The 9 November version and the D3 estimate counted 11 forms; the recount finds 14 agent-launched forms (four adjustment variants). Re-check the D3 effort in the BPD-08 workshop.")
D.h(f"5.{sec} Related objects not counted", 2)
D.table(["Objects", "Position"], [list(x) for x in RELATED], [3.2, 3.8], size=7.6)

D.h("6. What is left to build", 1)
D.body("Each item has a no-development fallback except D1–D3 and G10, which keep today's behaviour and are needed whichever front office the City runs. "
       "Detailed functional and technical designs are in the Gap Designs FDD-TDD pack.")
D.table(["ID", "Build", "Platform", "Needed?", "Objects / SOPs", "Effort (person-days)"],
        [[gid, d[1], d[3], d[4], f"{gap_objs[gid]} objects; {sop_gaps[gid]} SOPs", d[6]] for gid, d in GAPS.items()], [0.4, 2.2, 1.6, 1.2, 0.9, 0.7], size=7)
D.table(["ID", "SOW position"], [[gid, d[5]] for gid, d in GAPS.items()], [0.5, 6.5], size=7.2)

D.h("7. Data: interaction history and open CRM objects", 1)
D.bullet("Interaction records are not migrated one for one. Recommended: the last 24–36 months loaded as closed cases or kept read-only in S/4HANA (BCONT contacts), "
         "older history covered by the existing archived-contact reports. Decide with the City's records-retention rules.", "Interaction history. ")
D.bullet("Open interaction records and service tickets at cutover are closed in CRM or re-created as open cases with the data import tool.", "Open items. ")
D.bullet("No customer, contract-account or premise data is migrated into Service Cloud V2 – the add-on reads S/4HANA live. Accounts and contacts are created on first use or by the delivered replication.", "Master data. ")
D.bullet("The attachment lists mySAP CRM Marketing / Sales but no marketing or sales developments – confirm they are unused before excluding campaign and lead data.", "Marketing / sales. ")

D.h("8. SOP coverage on Service Cloud V2", 1)
D.body(f"All {len(SOP)} SOPs were mapped (SOP and CRM Inventory Fit-Gap v1.1):")
D.table(["Fit", "SOPs"], [[k, str(v)] for k, v in sorted(sop_fit.items(), key=lambda x: -x[1])], [3.0, 1.0], size=8)
D.body("SOPs that depend on a build: " + "; ".join(f"{g} – {sop_gaps[g]}" for g in GAPS if sop_gaps[g]) + ".")

D.h("9. Clean-core metric", 1)
D.bullet("No ABAP survives in the front office – Service Cloud V2 has no ABAP stack; every CRM Web UI component, BSP enhancement, middleware report and IC workflow is removed.", "100 % of CRM-side custom code retired. ")
D.bullet(f"{no_code} of {N} CRM-dependent objects ({pct(no_code, N)}) are covered by retirement, standard, configuration or an S/4HANA link with no new code.", "No-code share. ")
D.bullet(f"{by_disp[S4]} objects remain S/4HANA back-office code or interfaces, remediated to clean-core rules and serving agent, portal and batch alike.", "Remaining S/4HANA code. ")
D.bullet(f"{len(GAPS)} builds ({len(req)} required) replace the automation of about {sum(1 for i in INV if i[7])} objects; "
         "Integration Suite and SAP Build items run side by side on BTP and leave S/4HANA standard.", "New extensions. ")
D.bullet(f"The {by_disp[RET]} retired objects include all {sum(by_grp['D'].values())} middleware tools, which also removes daily queue and BDoc monitoring.", "Zero replication layer. ")

D.h("10. Open items", 1)
for x in [
    "Confirm the 50 Service Cloud V2 users cover agents, supervisors and back-office case workers; clarify BOM line 8019832 'SAP Service Cloud'.",
    "Confirm the BTP Enterprise Agreement credits fund Integration Suite (3 tenants and message volume) – D4–D8 and the delivered add-on flows depend on it.",
    "Confirm whether Zoom Contact Center ships a Service Cloud V2 adapter (decides D8).",
    "Confirm whether the Work Orders card selects the order type (D1 then shrinks to the payment-method and dunning rules).",
    "Agree the Track 3 items (D4–D9, G11) through change control, or accept the no-development fallbacks.",
    "Re-check the D3 letter catalogue against the 14 forms found in the recount.",
    "Decide the interaction-history approach and confirm marketing / sales data is unused.",
    "Number 98 and 99: confirm that the third move-in and move-out programs are still used, and are not earlier versions of number 22 and 23. Check the work orders for vacant premises in the BPD-02 workshop.",
    "Number 102: the RFP says only that the report makes fields longer, which does not match its name. Confirm what it does before it is retired.",
    "Decide whether the six customer-letter programs in section 5.8 are started by agents. If yes, add them to group F and to the D3 estimate.",
    "Confirm customer service handles backflow and test-order calls (decides the two links).",
]:
    D.bullet(x)

D.h("11. Sources", 1)
for x in [
    "RFP attachment – Current System Landscape and Projected Future Landscape (61 pages; sections 1.1–1.11 and 2)",
    "Statement of Work (Service Cloud V2 scope, tracks and change control)",
    "SOP register (55 SOPs) – NNWW SOP document",
    "CRM 7.0 Developments in Detail from the RFP v1.0 (51 developments, 15 December 2026)",
    "CRM Developments Inventory and Service Cloud V2 Disposition, 9 November 2026, and v2.1 of 11 December 2026 (both superseded by this version)",
    "CRM Processes on Service Cloud V2 – No-Development Fit and Required Developments, 3 December 2026 (v1.1)",
    "Service Cloud V2 Development Register v1.0 and Build Tracker v1.2; SOP and CRM Inventory Fit-Gap v1.1; Gap Designs FDD-TDD pack (Index v1.1)",
    "SAP Bill of Materials – latest extract (term 31 March 2026 – 31 March 2027) and the Bill of Materials Analysis v1.1",
]:
    D.bullet(x)

D.h("Appendix A. Object list", 1)
D.body("Full list with group, section and page of the attachment, complexity, disposition, target and gap – also in the companion workbook. Detail ref. is the number in 'CRM 7.0 Developments in Detail from the RFP' v1.0.")
D.table(["No.", "Grp", "CRM development", "Ref.", "Cplx", "Disposition", "Gap", "Detail ref."],
        [[str(i[8]), i[0], i[1], f"{i[2]} p{i[3]}", i[4][0], i[5], i[7] or "—", i[9] or "—"] for i in INV], [0.4, 0.35, 2.8, 0.8, 0.4, 1.05, 0.7, 0.5], size=6.6)

# rows stay on one page, and a header row stays with the row below it
from docx.oxml import OxmlElement
for _t in D.doc.tables:
    for _r in _t.rows:
        _r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for _c in _t.rows[0].cells:
        for _p2 in _c.paragraphs:
            _p2.paragraph_format.keep_with_next = True

D.save(OUT); CA.alias_docx(OUT)

xlsx(OUT.replace(".docx", ".xlsx"), [
    ("Inventory", ["No.", "Group", "CRM development", "Section", "Page", "Complexity", "Disposition", "Target", "Gap", "Detail ref.", "Change in v2.2"],
     [[i[8]] + list(i[:8]) + [i[9], i[10]] for i in INV]),
    ("Changes from v2.1", ["No.", "Change"], [[i[8], i[10] + ": " + i[1]] for i in INV if i[10]] + [[61, "Removed: Report to remove I1054 status is the same program as number 60"]]),
    ("Summary", ["Group", "Objects"] + DISP_ORDER, [[g, sum(c.values())] + [c[d] for d in DISP_ORDER] for g, c in by_grp.items()] + [["Total", N] + [by_disp[d] for d in DISP_ORDER]]),
    ("Letter forms", ["Form", "Type", "Page"], [list(f) for f in FORMS]),
    ("Builds", ["ID", "Build", "Platform", "Needed?", "SOW position", "Effort (person-days)", "Objects", "SOPs"],
     [[gid, d[1], d[3], d[4], d[5], d[6], gap_objs[gid], sop_gaps[gid]] for gid, d in GAPS.items()]),
    ("Not counted", ["Objects", "Position"], [list(x) for x in RELATED]),
])
print(OUT, N, dict(by_disp))
