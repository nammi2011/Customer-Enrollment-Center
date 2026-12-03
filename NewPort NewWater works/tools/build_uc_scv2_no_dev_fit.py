# -*- coding: utf-8 -*-
"""Existing NNWW CRM processes on SAP Service Cloud V2 without development.

For each of the 59 CRM processes of the SCv2 Solution Design (process catalogue) and each of the 19 planned
developments: how the process is covered with standard SvC / Utilities add-on capability, configuration,
S/4HANA standard or a no-development workaround; and, only where no standard option is acceptable, the
development details (type, objects, technology, steps, indicative effort, SOW position).

Output: Utility_Client_SCv2_CRM_Process_Fit_No_Development_v1.0.docx and .xlsx in Solution Design/Service Cloud.
Usage: python build_uc_scv2_no_dev_fit.py
"""
import os, sys, datetime
from collections import Counter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
BASE = os.path.join(SC, "Utility_Client_SCv2_CRM_Process_Fit_No_Development_v1.0")
DATE = datetime.date.today().strftime("%d %B %Y")


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
PROCESSES, DEVS = SD["PROCESSES"], {d[0]: d for d in SD["DEVS"]}

# Recommendation classes, from least to most effort
CFG, WA, SAP, DEV = "Configuration", "Workaround", "SAP confirmation", "Development"
RANK = {CFG: 0, WA: 1, SAP: 2, DEV: 3}
EFFORT = {"Low": "3–5 person-days", "Medium": "8–15 person-days", "High": "20–30 person-days"}

# dev id -> (class, why standard does not cover it, no-development option, limitation of that option, development steps if built)
NODEV = {
    "SC-X02": (CFG, "Owner allocation, BPEM processing, implausible reads, backflow and hourly AMI usage are not screens of the Utilities add-on",
               "SvC URL mashups and deep links are maintained by the administrator (Mashup Authoring) – configuration, no code. Link to the S/4HANA Fiori apps (owner allocation, Manage BPEM Cases, meter-reading results, device, backflow) and to the Sentryx usage page with the premise / device ID as URL parameter",
               "Agent leaves the SvC screen for the S/4HANA or Sentryx app; requires SSO for a seamless jump",
               ["Define the URL mashups with parameters (premise, contract account, device)", "Place them on the Customer Hub / premise workspace by adaptation", "Assign to business roles; test SSO hand-off"]),
    "SC-R01": (CFG, "City-specific contact-centre KPIs and move / portal statistics",
               "SvC standard reports and dashboards (case, interaction, SLA, agent KPIs) by configuration; S/4HANA standard analytical Fiori apps for moves and payments",
               "KPIs limited to standard data sources; cross-system KPIs need SAP Analytics Cloud stories (content, not code)",
               ["Build SvC dashboards from standard data sources", "Use S/4HANA standard analytics apps; CDS view only if a KPI is missing"]),
    "SC-C02": (CFG, "–", "Standard initial-load reports (ISU_C4C_V2_TECH_OBJECTS_REPL, DRF replication) – no development; cleansing done in S/4HANA",
               "Data quality depends on the cleansing done before the load", ["Run standard replication reports in each mock", "Reconcile counts"]),
    "SC-C01": (WA, "ICWeb interaction history has no standard migration path into SvC",
               "Load open cases and a limited history (for example 24 months) with the SvC Data Workbench import templates (standard tool, CSV); keep older ICWeb history in a read-only archive or report",
               "History is loaded as simple records (no original attachments / full structure); a data extract from CRM is still needed",
               ["Extract interactions and notes from CRM", "Map CRM categories to SvC interaction reasons", "Import with Data Workbench; reconcile"]),
    "SC-E05": (WA, "The add-on offers reading reasons 02, 09 and 10 only",
               "Agents use the standard reasons; other reasons (for example special read for meter change or control read) are entered by the back office in S/4HANA via deep link, or requested through a case",
               "Extra hand-off for the less frequent reasons",
               ["S/4HANA enhancement to accept extra reasons", "Code-list mapping in the SvC read service", "Regression test of estimation / validation"]),
    "SC-I05": (WA, "No USPS validation service in SvC",
               "S/4HANA standard address checks (regional structure: city, street, postal code) validate addresses when SvC replicates the change; errors come back to the agent. Keep the USPS reference-data load into the regional structure if it is used today",
               "No real-time USPS standardisation (ZIP+4, delivery point) in the agent screen",
               ["Integration Suite flow to an address-validation service", "Call from address maintenance (BP / CA / premise)", "Response mapping and error handling"]),
    "SC-W01": (WA, "Manual charges, credits and refunds need an approval that SvC does not post to FI-CA",
               "Agent raises a case of type 'Charge / credit request'; SvC standard case approval (autoflow approval step) routes it to the supervisor; after approval the back office posts in S/4HANA. Posting limits stay in S/4HANA authorisations",
               "Posting is a second, manual step in S/4HANA",
               ["S/4HANA flexible workflow (or SAP Build Process Automation) for postings initiated from SvC", "Status back to the case"]),
    "SC-F01": (WA, "Card data must not enter SvC (PCI); SvC has no payment-card capture",
               "Agent transfers the caller to the Zoom IVR payment flow or guides the customer to the SEW portal; the posted payment shows in SvC payment history",
               "Agent cannot take a card payment inside SvC; slightly longer call",
               ["SvC mashup that opens the SEW hosted payment page with account and amount", "Payment confirmation back to the interaction"]),
    "SC-E03": (WA, "City alerts with priority (bankruptcy, critical need, safety, collections) are not delivered as standard",
               "Use S/4HANA lock reasons (dunning, disconnection, billing locks) for bankruptcy, critical-need and collection holds – shown in the standard Locks tab; use the standard customer alerts of the add-on where they apply; safety notes as SvC account notes",
               "No single prioritised alert banner; agents read the Locks tab and notes",
               ["S/4HANA alert function module from SAP's ISU_C4C_V2_ALERTS_GET sample", "Integration Suite flow from SAP's 'Get Alerts' sample", "Alert priority mapping and display test"]),
    "SC-X01": (WA, "Requesting a letter from SvC is not standard (correspondence history is)",
               "Case type 'Letter request' with a letter-type picklist (SvC extension field – key-user configuration); routed to the back office, which issues the letter in S/4HANA; e-mail letters can use SvC e-mail templates",
               "Back-office step for printed letters; turnaround depends on the queue",
               ["SvC custom service 'Request letter' (entity-based)", "Integration Suite flow to S/4HANA output / correspondence for 13 letter types", "Timeline entry and error handling"]),
    "SC-X03": (WA, "City fields (bankruptcy status, sewer provider / jurisdiction, hydrant, backflow, LCRR, critical need, language) are not in the standard replication",
               "Create the fields as SvC extension fields (key-user configuration) where only SvC needs them; keep S/4HANA-owned values in S/4HANA and show them through locks, notes or a deep link",
               "Fields maintained in SvC are not replicated to S/4HANA",
               ["SvC extension fields", "Custom exits on the SAP-delivered replication iFlows", "S/4HANA proxy / BAdI extension to read and write the fields"]),
    "SC-I04": (WA, "S/4HANA events (BPEM escalation, AMI leak alert, instalment plan deactivated, portal move exception, Cityworks repair) do not create SvC cases as standard",
               "BPEM cases are visible in the standard Exceptions tab; S/4HANA sends an e-mail (workflow / SAPconnect configuration) to an SvC shared mailbox, and the standard e-mail channel creates and routes the case by subject rules",
               "Account linking by ID in the subject; unstructured content; no automatic update of an existing case",
               ["S/4HANA outbound message per event", "Integration Suite flow to the SvC case / interaction APIs", "Duplicate check and case update logic"]),
    "SC-I03": (WA, "City-specific mapping (connection object, extra fields) on service orders",
               "Use the SAP-delivered service-order integration with the SAP 'Support for Utilities' application extension (premise, installation, device); other details in the order description; planner completes in S/4HANA",
               "Connection object and City fields not mapped automatically",
               ["Extensibility iFlow on the SAP service-order package", "Field mapping to the maintenance service order / PM order", "Status-back test"]),
    "SC-I06": (CFG, "Portal integration is between SEW and S/4HANA, not SvC",
               "Outside SvC: SEW uses S/4HANA standard APIs exposed through API Management (proxy configuration); exceptions arrive in SvC by e-mail-to-case",
               "None for SvC", ["Handled in the S/4HANA / integration track"]),
    "SC-E04": (SAP, "The move wizard shows division categories 01, 02, 03 and 91 only",
               "Confirm with SAP whether sewer and solid-waste divisions can be shown by configuration; until then the back office adds the sewer / solid-waste contracts in S/4HANA after the move (deep link)",
               "Second step for every affected move until SAP confirms",
               ["SvC request / response exit or S/4HANA determination to include the extra divisions", "Move dry-run regression"]),
    "SC-E01": (DEV, "Field-order determination at move (turn-on, turn-off, install meter, hydrant, owner rules, AMI connection status) is City logic",
               "Configure standard IS-U move-in / move-out controls and deposit / final-bill determination; agent creates the field order manually from the case using a decision checklist",
               "High error risk and handle time on the highest-volume process – not recommended",
               ["BRFplus application for order determination in S/4HANA", "Call from the released enhancement point of move processing", "Rule tables maintained by the business", "Regression across move scenarios"]),
    "SC-E02": (DEV, "City validations (open orders, bankruptcy, deposit, final-account payment method and dunning) must stop wrong moves in the dry-run",
               "Standard S/4HANA move validations only; agent checklist and back-office review of exceptions",
               "Wrong moves reach S/4HANA and are corrected afterwards",
               ["BRFplus validations in S/4HANA", "Messages returned to the SvC dry-run (request exit)", "Negative-test catalogue"]),
    "SC-I01": (DEV, "Telephony integration always needs a connector between Zoom and SvC",
               "First check for a vendor-delivered Zoom Contact Center connector for SAP Service Cloud V2; without a connector, agents use the Zoom client side by side and search the caller manually",
               "No screen-pop, no automatic call logging, no recording link – not recommended for a contact centre",
               ["Zoom softphone in the SvC live-activity widget (ctiService)", "Screen-pop on ANI / IVR account", "Interaction logging with disposition and recording link"]),
    "SC-I02": (DEV, "IVR self-service needs S/4HANA account data exposed to Zoom",
               "Zoom IVR calls S/4HANA standard released APIs through API Management (configuration of proxies and policies); IVR flows built by the Zoom team",
               "Depends on standard APIs covering balance, last payment, arrangement and payment posting",
               ["API proxies and policies in API Management", "Integration Suite orchestration where a standard API is missing", "IVR flow build on the Zoom side"]),
}
assert set(NODEV) == set(DEVS), set(NODEV) ^ set(DEVS)

FIT_LABEL = {None: "Standard / configuration", CFG: "Standard / configuration", WA: "Covered by workaround", SAP: "Pending SAP confirmation", DEV: "Development recommended"}
FUL = {"STD": "Utilities add-on standard", "CFG": "SvC configuration", "S4": "S/4HANA standard (deep link)", "EXT": "Needs extension", "3P": "Partner system"}


def devs_of(p):
    return [d.strip() for d in p[4].replace("—", "").split(",") if d.strip()]


rows = []
for gid, gname, items in PROCESSES:
    for p in items:
        ds = devs_of(p)
        worst = max((NODEV[d][0] for d in ds), key=lambda c: RANK[c], default=None)
        if p[2] == "EXT" and worst in (None, CFG):
            worst = WA
        nodev = p[3] if worst in (None, CFG) else "; ".join(dict.fromkeys(NODEV[d][2] for d in ds if NODEV[d][0] != CFG))
        devtxt = "–" if worst in (None, CFG) else ", ".join(f"{d} {DEVS[d][2]}" for d in ds if NODEV[d][0] != CFG)
        rows.append([p[0], gname, p[1], FUL[p[2]], FIT_LABEL[worst], nodev, devtxt])
fit = Counter(r[4] for r in rows)
cls = Counter(v[0] for v in NODEV.values())

# ---------------------------------------------------------------- workbook
xlsx(BASE + ".xlsx", [
    ("Process fit", ["ID", "Area", "CRM process", "Today's SvC fulfilment", "No-development fit", "How it is covered without development", "Development only if the option is not accepted"], rows),
    ("Developments", ["ID", "Type", "Title", "Recommendation", "Why standard does not cover it", "No-development option", "Limitation", "Development scope", "Technology", "Complexity", "Indicative effort", "Development steps"],
     [[d, DEVS[d][1], DEVS[d][2], NODEV[d][0], NODEV[d][1], NODEV[d][2], NODEV[d][3], DEVS[d][3], DEVS[d][4], DEVS[d][5], EFFORT.get(DEVS[d][5], ""), " | ".join(NODEV[d][4])] for d in DEVS]),
])

# ---------------------------------------------------------------- document
D = BrandedDoc("Utility Client  |  SCv2 CRM Process Fit without Development", f"v1.0  |  {DATE}")
D.title("Existing CRM Processes on Service Cloud V2 without Development",
        "How each current CRM process is covered by standard capability, configuration or a workaround – and the development details where no standard option is acceptable",
        "Utility Client – CRM ICWeb to SAP Service Cloud V2 with the Add-On for Utilities")
D.table(["Item", "Detail"], [
    ["Scope", f"{len(rows)} CRM processes in 11 areas (SCv2 Solution Design v1.1 process catalogue) and the {len(DEVS)} planned developments SC-xxx"],
    ["Principle", "Standard first, then configuration, then S/4HANA standard via deep link, then a documented workaround; development only where the workaround is not acceptable to the business"],
    ["SOW position", "Custom integrations or extensions beyond the SAP-delivered standard content are out of scope unless explicitly identified and agreed; every development below needs that agreement (WRICEF inventory, change control)"],
    ["Status", "Proposal for the fit-to-standard and BPD workshops; effort figures are indicative"],
], [1.3, 5.7], size=8.2)

D.h("1. Summary", 1)
D.body(f"{fit[FIT_LABEL[None]]} of the {len(rows)} processes run on standard SvC, the Utilities add-on, configuration or S/4HANA standard with no development. "
       f"{fit[FIT_LABEL[WA]]} are covered by a workaround without development, {fit[FIT_LABEL[SAP]]} waits for SAP confirmation, and {fit[FIT_LABEL[DEV]]} "
       f"are recommended for development because the workaround would hurt the highest-volume calls.")
D.body(f"Of the {len(DEVS)} planned developments, {cls[CFG]} turn out to be configuration or standard tools, {cls[WA]} can be replaced by a workaround, "
       f"{cls[SAP]} depends on SAP and {cls[DEV]} are recommended to build: move order determination (SC-E01), move validations (SC-E02), Zoom CTI (SC-I01) and IVR "
       f"self-service APIs (SC-I02).")
D.table(["No-development fit", "Processes"], [[k, str(fit[k])] for k in [FIT_LABEL[None], FIT_LABEL[WA], FIT_LABEL[SAP], FIT_LABEL[DEV]]] + [["Total", str(len(rows))]], [4.0, 1.2], size=8)

D.h("2. How to Cover a Process without Development", 1)
for lead, t in [
    ("1. Utilities add-on standard:", "Customer Hub, guided moves, bills and payments, budget billing, instalment plans, deposits, locks, meter reads, AMI ping and reconnect – switched on and adapted, not built."),
    ("2. SvC configuration:", "case types, categories, statuses, queues, service levels, autoflow rules and approvals, e-mail channel, templates, extension fields, page layouts by adaptation, URL mashups and deep links, dashboards."),
    ("3. S/4HANA standard via deep link:", "back-office tasks that the add-on does not cover (owner allocation, BPEM processing, implausible reads, third-party disconnections) are opened in the S/4HANA Fiori app from SvC."),
    ("4. Process workaround:", "a case routed to the back office, an e-mail-to-case rule, a lock reason or a note replaces the custom function; the limitation is documented and accepted in the BPD."),
    ("5. Development:", "only when the workaround is not acceptable; logged in the WRICEF inventory and agreed through change control before build."),
]:
    D.bullet(t, lead)

D.h("3. Process-by-Process Fit", 1)
area = None
for r in rows:
    if r[1] != area:
        area = r[1]
        grp = [x for x in rows if x[1] == area]
        D.h(f"3.{grp[0][0].split('.')[0]} {area}", 2)
        D.table(["ID", "CRM process", "Fit", "How it is covered without development", "Development (only if not accepted)"],
                [[x[0], x[2], x[4], x[5], x[6]] for x in grp], [0.4, 1.5, 0.95, 2.85, 1.3], size=6.6)

D.h("4. Development Details – Where No Standard Option Is Acceptable", 1)
D.body("Each planned development with the reason standard does not cover it, the no-development option and its limitation, and – if built – the development scope, technology, "
       "steps and indicative effort. Recommendation: Configuration = no development needed; Workaround = adopt the no-development option unless the business rejects the limitation; "
       "SAP confirmation = decide after SAP's answer; Development = build (agreement needed under the SOW).")
order = sorted(DEVS, key=lambda d: (-RANK[NODEV[d][0]], d))
for d in order:
    c, why, opt, lim, steps = NODEV[d]
    t = DEVS[d]
    D.h(f"{d} {t[2]} – recommendation: {c}", 2)
    tbl = [["Why standard does not cover it", why], ["No-development option", opt], ["Limitation", lim]]
    if c != CFG:
        tbl += [["Development scope (if built)", t[3]], ["Type / technology", f"{t[1]} – {t[4]}"],
                ["Complexity / indicative effort", f"{t[5]} – {EFFORT.get(t[5], '')}"], ["Development steps", "; ".join(steps)],
                ["Legacy logic reused", t[6]], ["SOW position", "Custom extension / integration – needs explicit agreement (WRICEF inventory, change control)"]]
    D.table(["Aspect", "Detail"], tbl, [1.8, 5.2], size=7.2)

D.h("5. Decisions for the Workshops", 1)
for t in [
    "Accept or reject each workaround in section 4 with the BPD owner; a rejected workaround becomes a WRICEF item for agreement.",
    "Confirm with SAP the sewer and solid-waste divisions in the move wizard (SC-E04).",
    "Confirm with Zoom whether a delivered SAP Service Cloud V2 connector exists before building SC-I01.",
    "Agree the four recommended developments (SC-E01, SC-E02, SC-I01, SC-I02) as agreed scope under the SOW.",
]:
    D.bullet(t)
D.save(BASE + ".docx")
if __name__ == "__main__":
    import nnww_client_alias as CA
    print(BASE + ".docx", "client name left:", CA.alias_docx(BASE + ".docx"), dict(fit), dict(cls))
