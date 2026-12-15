# -*- coding: utf-8 -*-
"""Use-case catalogue CRM 7.0 -> Service Cloud V2 for the consolidated migration document.

Each use case: id, title, BPD, case types, development numbers (CRM Developments Inventory v2.2), builds,
steps in CRM, steps in SvC, what moves, what to test, remark. Every one of the 101 developments (1-102 without 61) and all 16 case types
must be covered (asserted below). Steps prefixed with '*' run in S/4HANA, with '~' in another system.
"""
import nnww_scv2_alignment as AL

R = lambda a, b: list(range(a, b + 1))
GROUPS = ["Customer contact and cases", "Billing, payments and collections", "Moves and customer accounts", "Field work and water service",
          "Communication and information for the agent", "Sales and user interface", "Interfaces, data and reporting"]
UC = [
 # ---------------------------------------------------------------- 0
 ("UC-01", 0, "Identify the customer and record a contact", "BPD-03", "None: a routine contact is a timeline entry", [48, 49], "D8 (only if Zoom has no delivered adapter)",
  ["Call arrives at the agent", "Search and confirm the customer", "Choose the account", "Create interaction record", "Select class and action", "Press END"],
  ["Zoom screen-pop with the customer", "Confirm identity", "See alerts, accounts and open cases", "Answer the question", "Call is logged on the timeline"],
  "24 months of interaction records (M09) with notes. The CRM status is not needed: history is loaded as completed.",
  "Customer with three contacts: right order, original agent and original date.", ""),
 ("UC-02", 0, "Service request from intake to resolution", "BPD-03, BPD-04", "ZBIL; others by subject", [], "–",
  ["Record contact", "Create service request: reporter, subject category, impact, urgency", "Assign service employee group", "Investigate", "Record solution and close"],
  ["Check open cases first", "Create case with type and category", "Routing to the team queue", "Work, sub-case or approval", "Add resolution, inform customer, complete"],
  "Open requests as cases (M10). CRM urgency → SvC priority; impact goes into a note, because SvC has one priority only. Closed requests: section 7.",
  "Request SR-4102 of section 12.1.", ""),
 ("UC-03", 0, "Notes, files and links", "BPD-03", "All", [], "–",
  ["Open the transaction", "Notes › New", "Attach file or web address", "Link related records", "Notes history shows who wrote what"],
  ["Open the case", "Add an internal note", "Attach a new file to the case", "~Open an old file from Laserfiche", "Change history of the case"],
  "Notes as type ZMIG (M11). Files stay in the archive (M12). Entries of a notes history are merged into one note in time order, with author and date per entry.",
  "Note with several entries, a file with two versions, a user without archive rights.", "Web links and CRM links on the home page are personal shortcuts and are not migrated."),
 ("UC-04", 0, "Tasks, follow-ups and resubmission", "BPD-03", "Parent case", [], "–",
  ["My Open Tasks on the home page", "Create follow-up work item", "Set to resubmission: date, time, reason", "Item returns on the date", "Complete"],
  ["Team queue and own cases", "Add open work to the case", "Set the due date and note the reason", "Case shows as due", "Complete the case"],
  "Open follow-ups as cases, grouped by parent request (6.3). The resubmission date becomes the due date; the reason goes into the note.",
  "Follow-up due before, on and after the cutover weekend.", "Count resubmissions by team before mapping sign-off."),
 ("UC-05", 0, "Complaint or compliment", "BPD-03", "ZCMP", [], "–",
  ["Record contact", "Service request with complaint category", "Supervisor takes over", "Answer by phone or letter", "Close"],
  ["Create ZCMP case", "Supervisor queue", "Write the response", "Approval of the response", "Send and complete"],
  "Open complaints as ZCMP. A response waiting for approval starts in Z3.",
  "Open complaint with a response awaiting approval.", "ZCMP uses the regulatory catalog first."),
 # ---------------------------------------------------------------- 1
 ("UC-06", 1, "High bill and meter readings", "BPD-04, BPD-06", "ZBIL, ZHBL", [1, 12, 13, 14, 76], "D3",
  ["Interaction record", "Billing dashboard by launcher", "*Consumption history, EL27 for readings", "*Correct an implausible reading", "Follow-up report and letter"],
  ["Case ZHBL", "*Readings and consumption shown live", "*Correct or validate the reading", "Sub-case ZADJ if a credit is due", "*Letter from S/4HANA"],
  "Open high-bill investigations as ZHBL with premise and billing period. Readings are not migrated.",
  "Implausible reading corrected from SvC; consumption equals S/4HANA.", "Sentryx is opened by link."),
 ("UC-07", 1, "Charge, credit and refund", "BPD-04", "ZADJ", [18, 19, 40, 41], "D9 (optional)",
  ["Agent enters charge or credit", "Workflow Post Credit / Post Refund", "Business lead approves in the SAP inbox", "*Post in FI-CA", "Contact is written"],
  ["Case ZADJ with form", "Approval by amount band, case locked (Z3)", "*Posting in S/4HANA after approval", "Document number on the case", "Inform the customer"],
  "Workflow items that are still open at the freeze: compare with FI-CA postings first, then ZADJ in Z3 or close.",
  "Approved but not posted; posted but not closed; rejected. No double posting.", "Refunds are paid in S/4HANA; the standard dual control there stays."),
 ("UC-08", 1, "Balance, payment and arrangement", "BPD-05", "ZPAY", [2, 88], "G11 (optional)",
  ["Interaction record", "FI dashboard by launcher", "*Open items, payments, locks", "*Promise to pay or instalment plan", "Save contact"],
  ["Contract account in SvC", "*Live balance, payments and locks", "*Create promise or plan", "~Card payment on the SEW page", "Timeline entry"],
  "Nothing financial is migrated. Only arrangement requests without a decision become ZPAY cases.",
  "Balance equals FPL9; an existing plan is visible on the first day.", "Phone payments through the SEW IVR stay an S/4HANA interface."),
 ("UC-09", 1, "Collections, disconnection and PromisePay", "BPD-05", "ZCOL", [89, 90, 91, 92, 93, 94, 95, 96], "D6 (optional)",
  ["Customer calls about a disconnection", "*Dunning history in ECC", "~Payment plan in PromisePay", "*Lock or promise", "Follow-up work item"],
  ["Alert A02 disconnection pending", "*Dunning, locks and documents live", "Case ZCOL; medical hold needs approval", "*Lock set after approval", "~PromisePay stays connected to S/4HANA"],
  "Open collection follow-ups as ZCOL; disconnection pending is always Urgent. Medical certificates by archive link.",
  "Medical hold in approval at cutover: no disconnection may happen in between.", "The eight PromisePay programs are S/4HANA conversion work."),
 ("UC-10", 1, "Third-party request (HRSD and others)", "BPD-05", "ZTPJ", [], "–",
  ["Request from HRSD or a city", "*Third-party disconnection document", "Interaction record", "Wait for the answer", "Close"],
  ["Case ZTPJ", "*Document visible on the contract account", "Status Z7 Awaiting third party", "Contact details of the agency given", "Complete"],
  "Open requests as ZTPJ in Z7.", "Open HRSD request with a later answer.", "Team to be confirmed (section 6.2)."),
 # ---------------------------------------------------------------- 2
 ("UC-11", 2, "Move-in, move-out and transfer", "BPD-02", "ZMOV for exceptions only", R(22, 25) + R(33, 38) + [98, 99], "D1",
  ["Guided procedure in CRM", "Choose product and dates", "CRM workflow starts", "*Move document in IS-U", "Separate program creates the service order"],
  ["Move wizard with simulation", "*S/4HANA checks and creates the move", "*Rule sets order type and defaults (D1)", "Order visible on the premise", "Exception only: case ZMOV"],
  "Moves are not migrated. Finish or cancel future-dated and incomplete CRM moves before the freeze.",
  "Create, change date, reverse, transfer with deposit; move-in without a meter.", "Sewer and solid waste in the wizard are not confirmed (section 7)."),
 ("UC-12", 2, "Portal and mass moves", "BPD-02, BPD-08", "ZMOV", R(26, 32) + [80, 81, 82], "D2, D4",
  ["~Request from the SEW portal", "*Batch program", "CRM creates move and contact", "Agent works the error list", "Count report compares SEW and CRM"],
  ["~Request from the SEW portal", "*S/4HANA job creates the move", "Move visible in SvC", "Failed request: case ZMOV (D4)", "*Count report compares SEW and S/4HANA"],
  "Portal requests still in work on the cutover weekend: finish them in S/4HANA. Known failures become ZMOV.",
  "One good and one failed portal request; mass run with an error.", "Portal and IVR stay outside SvC."),
 ("UC-13", 2, "Landlord and owner allocation", "BPD-01, BPD-02", "ZMOV or ZACC for the request", [9, 39], "–",
  ["Owner allocation dashboard in CRM", "Workflow Owner Move-In", "*Contract moves to the owner", "Contact is written", "Letter to the owner"],
  ["Open premise in SvC", "Relationship Z01 shows the landlord", "*Owner allocation in S/4HANA by link", "Request logged on the case", "*Letter from S/4HANA"],
  "Landlord relationships become Z01, by replication from S/4HANA only.",
  "Tenant moves out: the owner is billed; Z01 and Z02 are not mixed up.", ""),
 ("UC-14", 2, "Account maintenance: address, deceased, bankruptcy", "BPD-01", "ZACC", [44] + R(69, 73), "G10, D4",
  ["Change address in CRM", "Check against USPS tables in CRM", "Replicate to ECC", "Bankruptcy and deceased steps by hand", "Contact is written"],
  ["Change address in SvC", "*S/4HANA checks the address (G10)", "Case ZACC for deceased or bankruptcy", "Evidence ZDTH / ZBNK by link", "*Locks and posting by the back office"],
  "USPS tables in CRM are retired; the data is loaded into S/4HANA. The bankruptcy flag must be in S/4HANA before the load.",
  "Wrong address: who is told and who corrects it? Bankruptcy alert A03 after the load.", "With the chosen option the agent gets no immediate rejection of a wrong address."),
 # ---------------------------------------------------------------- 3
 ("UC-15", 3, "Field service order and service notification", "BPD-06", "ZFLD, ZMTR", R(4, 8), "–",
  ["Interaction record", "Service order or notification from CRM", "*Order in ECC", "~Clevest does the work", "Agent looks up the order dashboard"],
  ["Case ZFLD or ZMTR", "Service order from the case", "*S/4HANA order, ~Clevest", "Status returns: Z2, then Z5", "Agent checks and completes the case"],
  "Orders and notifications stay in S/4HANA. Open customer requests become cases with the order number in the note.",
  "Order created before the cutover and finished after it. Meter test by link.", "List the service notifications still open and who owns them."),
 ("UC-16", 3, "Hydrant meter and new service", "BPD-06, BPD-02", "ZNSV", [16, 17], "D2",
  ["Request by phone or form", "Install the hydrant meter from CRM", "Hydrant move-in tool", "*Contract and deposit", "Contact is written"],
  ["Case ZNSV with the request", "~Engineering and Cityworks if needed", "*Meter installed in S/4HANA by link", "Standard move-in", "Complete the case"],
  "Open requests as ZNSV with the Cityworks number, if there is one.",
  "Hydrant request from intake to first bill.", "Deposit and fee rules: BPD-02."),
 ("UC-17", 3, "Main break and incident", "BPD-06", "ZINC", [47], "D5",
  ["Calls from one area", "One interaction record per call", "~Work order in Cityworks", "Program writes the number to the record", "Agent informs callers"],
  ["Parent case ZINC, Immediate", "Further calls linked to it", "~Work order in Cityworks", "Number and closure on the case (D5)", "Inform callers, complete"],
  "Open incidents as ZINC, always Immediate, with the parent-child link and the Cityworks number.",
  "Parent with three callers; closure in Cityworks after go-live.", ""),
 ("UC-18", 3, "Water quality and backflow", "BPD-07", "ZWQL, ZBKF", [11], "–",
  ["Call about taste, colour or illness", "Interaction record", "*Notification; backflow cockpit", "~Field visit and sample", "Result by phone or letter"],
  ["Case ZWQL or ZBKF with form", "Own team queue and service level", "Service order for the visit", "*Backflow device in S/4HANA by link", "Result and root cause, complete"],
  "Open items as ZWQL or ZBKF. Health-risk items are Urgent.",
  "Health-risk case; overdue backflow alert A08.", "Regulatory records must remain searchable in the archive."),
 # ---------------------------------------------------------------- 4
 ("UC-19", 4, "Letters", "BPD-08", "Any", [3, 74, 75, 77, 78, 79], "D3, D7 (optional)",
  ["Letter dashboard in CRM", "Choose form and account", "Enter values", "*Print in ECC, ~Datamatx", "Contact is written"],
  ["Open case or account", "*S/4HANA correspondence by link, or request from the case (D7)", "*Form with customer data (D3)", "~Print or e-mail", "Letter in the correspondence history"],
  "Letters already sent are not copied. They stay in S/4HANA or in the archive.",
  "Each letter type once, also for a closed account.", "13 or 16 letter types: open in BPD-08."),
 ("UC-20", 4, "System events shown to the agent", "BPD-03", "ZBPM", [42, 43], "D4",
  ["*Plan is deactivated or a date changes", "Batch report in CRM", "Interaction record is created", "Agent sees it at the next call"],
  ["*Event in S/4HANA", "Integration Suite (D4)", "Timeline entry, or case ZBPM if work is needed", "Routing to the team"],
  "Records written by the old reports are history (M09). Nothing is migrated as ZBPM.",
  "Plan deactivated on the first day: exactly one entry.", "D4 needs agreement under the SOW. Without it, agents check S/4HANA."),
 ("UC-21", 4, "Customer alerts", "BPD-03", "None", [20, 21], "G12",
  ["Customer confirmed", "Alert profile in CRM", "Alert count and own priority logic", "Agent reads the alert"],
  ["Customer confirmed", "*Alert logic in S/4HANA (G12)", "Alerts A01–A08 by severity", "Alerts A09–A12 from SvC"],
  "Alerts are not migrated. The S/4HANA values behind them must be complete before the load.",
  "20 sample customers, one or more per alert.", ""),
 # ---------------------------------------------------------------- 5
 ("UC-22", 5, "Products, quotes and contracts", "BPD-02", "ZNSV if a request is open", [67, 68], "–",
  ["CRM product and master data template", "Product proposal or quote, if used", "CRM contract", "*IS-U contract", "Products maintained by mass program"],
  ["Choose services in the move wizard", "*S/4HANA creates the supply contract", "Contract read live", "*Products maintained in S/4HANA"],
  "CRM products and templates are retired with CRM. Quotes and sales contracts: prove by a count that none is active.",
  "Move-in with water, sewer and solid waste on one account.", "Project documents show only Interaction Center use in CRM; Marketing and Sales are outside phase 1 (S-2)."),
 ("UC-23", 5, "Agent screens and launcher links", "BPD-03", "None", [10, 15], "–",
  ["Business role opens the WebClient", "Navigation bar and links", "Launcher passes the customer", "*ECC transaction or web page", "Back to CRM, session still open"],
  ["Business role in SvC", "Customer, account and premise views", "*Live S/4HANA data in the view", "*Link with account or premise if needed"],
  "Nothing is migrated. Each launcher entry gets a decision: view, link, guided step or retire (3.4).",
  "Change the account and start the link again.", "The AMI exception dashboard is outside SvC."),
 ("UC-24", 5, "Z fields, actions and workflows", "All", "ZADJ, ZCOL, ZCMP for approvals", [], "–",
  ["Z field on the transaction", "Action planned (schedule condition)", "Action runs (start condition)", "Message, form or workflow", "Approval in the SAP inbox"],
  ["S/4HANA field or extension field", "Rule on the case (autoflow)", "E-mail template or letter", "Approval step on the case"],
  "Field values: section 7.1. Open workflow items are finished before the freeze or follow UC-07.",
  "Imported cases must not start rules, e-mails or approvals by accident.", "The CRM custom code has not been scanned yet (section 7.2)."),
 # ---------------------------------------------------------------- 6
 ("UC-25", 6, "Portal and bill interfaces", "BPD-08", "None", R(83, 87), "–",
  ["~SEW portal", "*Interfaces with ECC", "Some results copied to CRM", "Agent sees them in CRM"],
  ["~SEW portal", "*Interfaces with S/4HANA", "Agent sees plans, bills and payments live"],
  "Nothing in SvC. The interfaces are converted with S/4HANA.",
  "Budget billing request in the portal is visible in SvC.", ""),
 ("UC-26", 6, "Replication and middleware", "BPD-01", "None", R(51, 60) + R(62, 66) + [100, 101, 102], "–",
  ["*Change in ECC", "CRM middleware (BDoc queues)", "Repair reports for stuck data", "CRM copy of the customer"],
  ["*Change in S/4HANA", "Integration Suite (SAP content)", "SvC customer, account, premise", "Message monitoring"],
  "18 repair and monitoring programs are retired. The errors they repair (address usage, locks, technical data) must be corrected in S/4HANA before the load.",
  "Change an address and a lock; compare S/4HANA and SvC.", ""),
 ("UC-27", 6, "Mass records and file uploads", "BPD-03", "Depends on the list", [45, 46, 50], "–",
  ["List of customers", "Upload the file to the server", "Report creates interaction records", "Check errors"],
  ["List of customers", "SvC Data Import file", "Simulate, then import", "Task log and error file"],
  "The same import tool loads the history (section 8).",
  "Import of 100 records with five errors.", "Agree who may run mass imports after go-live."),
 ("UC-28", 6, "Reports and key figures", "All", "None", [97], "–",
  ["CRM reports and BW", "Extracts to files", "~Metrics in Confluence (22 key figures)"],
  ["SvC analytics for cases and contacts", "*S/4HANA reports for billing and collections", "~Metrics in Confluence from S/4HANA"],
  "Keep the last CRM figures as a baseline. Migrated records carry the import date, so reports must use Original Date.",
  "Cases per month before and after the cutover.", ""),
]
KEYS = ("id", "group", "title", "bpd", "types", "devs", "builds", "crm", "svc", "moves", "test", "note")
UC = [dict(zip(KEYS, u)) for u in UC]
_all = [n for u in UC for n in u["devs"]]
DEVS = R(1, 60) + R(62, 102)  # inventory v2.2: number 61 was a duplicate of 60 and is not used
assert sorted(_all) == DEVS, (sorted(set(DEVS) - set(_all)), [n for n in set(_all) if _all.count(n) > 1])
_t = " ".join(u["types"] for u in UC)
assert not [c for c in AL.CASE_TYPES if c not in _t], [c for c in AL.CASE_TYPES if c not in _t]


def devs(u):
    """1, 12–14, 76"""
    out, n = [], sorted(u["devs"])
    while n:
        a = b = n.pop(0)
        while n and n[0] == b + 1:
            b = n.pop(0)
        out.append(str(a) if a == b else (f"{a}, {b}" if b == a + 1 else f"{a}–{b}"))
    return ", ".join(out) or "None"
