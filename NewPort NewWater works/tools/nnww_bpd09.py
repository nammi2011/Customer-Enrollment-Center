# -*- coding: utf-8 -*-
"""NNWW – BPD-09 split (BPD Catalogue v2.0), shared by the BPD drafts and the Signavio architecture.

BPD-03 'Customer Interaction and Case Management' (5 chapters) becomes:
  BPD-03 Case Management and Complaints                        CS-07, CS-13
  BPD-09 Agent Desktop, Channels and Contact Center (incl. CTI) CS-06, CS-19, CS-21 + CTI chapter; proposals 1.8, 1.9
Usage: import nnww_bpd09 as B9; cons = B9.cons9(cons)
"""
import os, json, copy

HERE = os.path.dirname(os.path.abspath(__file__))
TITLE3 = "Case Management and Complaints"
TITLE9 = "Agent Desktop, Channels and Contact Center (incl. CTI)"
CH3 = ["CS-07", "CS-13"]
CH9 = ["CS-06", "CS-19", "CS-21"]
WHY3 = "The case model is used by every BPD; complaints use the same framework with approvals"
WHY9 = "Everything the agent uses to talk to the customer – desktop, channels, CTI, alerts, knowledge and supervision – has one owner and one design"


def cons9(cons):
    """Consolidated BPD tuples (id, title, chapters, owner, co-owner, wave, rationale) with BPD-03 split into BPD-03 and BPD-09."""
    out = []
    for x in cons:
        if x[0] == "BPD-03":
            assert sorted(x[2]) == sorted(CH3 + CH9), x[2]
            out.append(("BPD-03", TITLE3, list(CH3), "Customer Service", "—", 1, WHY3))
        elif x[0] != "BPD-09":
            out.append(tuple(x))
    out.append(("BPD-09", TITLE9, list(CH9), "Customer Service", "IT (telephony / Zoom)", 1, WHY9))
    return out


def proc_bpd(pid):
    """BPD-03 or BPD-09 for a process of the old BPD-03."""
    return "BPD-03" if pid.startswith("2.") else "BPD-09"


# ------------------------------------------------------------------ enrichment split of enrich/BPD-03.json (index -> 03 / 09 / both)
SPLIT = {
    "overview_additions": ["09", "both", "both"],
    "business_rules": ["09", "09", "both", "09", "both", "09", "03", "03", "03", "03", "03", "09", "09", "09"],
    "exceptions": ["09", "09", "09", "03", "09", "03", "03", "09", "03"],
    "controls": ["both", "both", "09", "03", "03", "03", "both", "both", "both", "03"],
    "reports": ["09", "both", "both", "09", "03", "03", "09", "09", "09"],
    "data_notes": ["09", "09", "09", "09", "03", "09", "03"],
    "open_questions": ["09", "09", "09", "09", "03", "03", "03", "03", "09", "03", "09"],
}
OVERVIEW3 = ("Case Management and Complaints covers the follow-up of every customer request that cannot be completed at first contact: "
             "case types, categories, statuses, service levels, routing to the nine service-unit queues, escalation and approvals, notes, "
             "attachments, forms and the library. The same case model is used by every other BPD. Complaints, claims and compliments use "
             "the complaint case type ZCMP with an approved formal response, and S/4 events create back-office exception cases (ZBPM, D4).")
OVERVIEW9 = ("Agent Desktop, Channels and Contact Center covers every contact between NNWW and its water customers, whatever the channel: "
             "telephone through the Zoom Contact Center and IVR with CTI into the SCv2 Live Activity Center, e-mail to the customer service "
             "mailboxes, web chat, SMS (option), walk-in visits to the customer service lobby and outbound callbacks. It also covers customer "
             "identification and verification, interaction recording with a contact reason, business alerts, knowledge and AI assistance, "
             "and supervision and contact reporting. Follow-up work is recorded as a case of BPD-03.")
EXTRA9 = {
    "business_rules": [
        "Inbound calls are matched by caller number (ANI) on accept; one match opens the Customer Hub, several matches show a list, no match opens the search.",
        "Every agent contact ends with a contact reason (CR_*) at wrap-up.",
        "Call recordings stay in Zoom Contact Center; SCv2 stores only the recording link on the phone-call interaction.",
        "When the CTI widget is down, agents log the call in the Interaction Log so that every contact is still counted.",
    ],
    "exceptions": [
        {"exception": "Inbound SMS not processed (SC-I07, if built)", "trigger": "Provider webhook or iFlow error",
         "handling": "Message kept in the Integration Suite retry queue; alert to IT; agent replies from the provider console", "owner": "IT support"},
        {"exception": "Contact without interaction", "trigger": "Walk-in or widget-down call not logged",
         "handling": "Weekly gap report; team lead follows up; SC-I08 only if the gap is 5 % or more", "owner": "Team lead"},
    ],
    "reports": [
        {"report": "Contacts by reason and channel (R1–R6)", "purpose": "Contact Reporting and Agent Activity Setup Guide: contacts per reason, channel, agent and hour",
         "frequency": "Daily / weekly", "audience": "Customer Service management, team leads"},
    ],
    "open_questions": [
        "Does Zoom Contact Center have a delivered SAP Service Cloud V2 adapter, or is D8 needed?",
        "Which call data does the IVR pass to the agent (contract account, intent, verified flag)?",
    ],
}


def _load(bid):
    with open(os.path.join(HERE, "enrich", f"{bid}.json"), encoding="utf-8") as f:
        return json.load(f)


def enrich(bid):
    """Enrichment for the new BPD-03 or BPD-09, built from enrich/BPD-03.json and the split above."""
    src = _load("BPD-03")
    want = "03" if bid == "BPD-03" else "09"
    out = {"id": bid}
    for k, marks in SPLIT.items():
        items = src.get(k, [])
        assert len(items) == len(marks), (k, len(items), len(marks))
        out[k] = [copy.deepcopy(v) for v, m in zip(items, marks) if m in (want, "both")]
    if bid == "BPD-03":
        out["overview_additions"] = [OVERVIEW3] + out["overview_additions"]
    else:
        out["overview_additions"] = [OVERVIEW9] + out["overview_additions"][1:]
        for k, v in EXTRA9.items():
            out[k] += copy.deepcopy(v)
    out["process_steps"] = [copy.deepcopy(p) for p in src["process_steps"] if proc_bpd(str(p["process"])) == bid]
    if bid == "BPD-09":
        out["process_steps"] += copy.deepcopy(STEPS_PROPOSALS)
    out["sources_used"] = src.get("sources_used", []) + ["BPD Catalogue v2.0 (BPD-09 split)"]
    return out


def write_enrich09():
    """Write enrich/BPD-09.json so that nnww_enrich.steps('BPD-09', pid) works for the Signavio models."""
    path = os.path.join(HERE, "enrich", "BPD-09.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(enrich("BPD-09"), f, ensure_ascii=False, indent=1)
    return path


# ------------------------------------------------------------------ proposals 1.8 and 1.9 (not counted in the 59 processes)
PROC_PROPOSALS = {
    "1.8": ("1.8", "SMS intake – customer reports by text message (proposal)", "EXT",
            "Option A: SMS to an agent through the provider widget. Option SC-I07: an SMS creates the interaction and the case without an agent "
            "and the case number is sent back by SMS", "SC-I07", "New (no SMS today)"),
    "1.9": ("1.9", "Contact count completeness – every agent contact has an interaction (conditional)", "EXT",
            "Standard: CTI, e-mail and chat create interactions; Interaction Log for manual entry. SC-I08 adds an interaction to agent cases "
            "without one, only if the measured gap is 5 % or more", "SC-I08", "New"),
}
SAP_OBJ_PROPOSALS = {"1.8": "Messaging interaction, case (chat-service and case-service APIs)", "1.9": "Interactions, case (scheduled flow)"}
STEPS_PROPOSALS = [
    {"process": "1.8", "steps": [
        {"no": "10", "step": "Customer sends a text message to the NNWW SMS number (for example to report a leak).", "role": "Customer", "system": "SMS provider", "object": "SMS number", "notes": "Consent and opt-out rules per IN-17."},
        {"no": "20", "step": "The SMS provider calls the Integration Suite webhook with the sender number and the text.", "role": "System", "system": "Integration Suite", "object": "iFlow SC-I07 inbound SMS", "notes": "Option A instead routes the SMS to an agent in the provider widget."},
        {"no": "30", "step": "The iFlow finds the customer by mobile number and creates a messaging interaction.", "role": "System", "system": "SCv2", "object": "chat-service API (messaging interaction)", "notes": "Unknown number: interaction without customer, case in the unassigned queue."},
        {"no": "40", "step": "The iFlow creates the case with the category from the keywords and links it to the interaction.", "role": "System", "system": "SCv2", "object": "case-service API (ZINC / ZBIL …)", "notes": "Case types and routing from BPD-03."},
        {"no": "50", "step": "The case number is sent back to the customer by SMS.", "role": "System", "system": "SMS provider", "object": "Outbound SMS", "notes": ""},
        {"no": "60", "step": "The case is worked in the team queue like any other case.", "role": "Back office", "system": "SCv2", "object": "Case", "notes": "Proposal SC-I07 – only if NNWW agrees (IN-16)."},
    ]},
    {"process": "1.9", "steps": [
        {"no": "10", "step": "An agent saves a Phone or Walk-in case without creating an interaction.", "role": "CSR", "system": "SCv2", "object": "Case", "notes": "Standard: CTI, e-mail and chat already create interactions."},
        {"no": "20", "step": "A scheduled flow finds agent cases older than 30 minutes without a linked interaction.", "role": "System", "system": "Integration Suite", "object": "iFlow SC-I08", "notes": "Built only if the measured gap is 5 % or more (IN-18)."},
        {"no": "30", "step": "The flow creates one phone-call or in-person interaction with the case data and links it to the case.", "role": "System", "system": "SCv2", "object": "Interaction, case relation", "notes": "A second run creates nothing (idempotent)."},
        {"no": "40", "step": "Contact reports count the contact with its reason and channel.", "role": "Supervisor", "system": "SCv2", "object": "Analytics stories R1–R6", "notes": ""},
    ]},
]

# ------------------------------------------------------------------ Interaction Log and automatic interaction creation (agent desktop)
INTERACTION_CREATION = [
    ("Inbound phone call (CTI)", "Automatic: when the agent accepts the call in the Live Activity Center, SCv2 creates a phone-call interaction and links the customer found by caller number"),
    ("Outbound call / callback", "Automatic: click-to-dial from the customer or a task creates an outbound phone-call interaction once the adapter sends the accept message"),
    ("E-mail", "Automatic: an e-mail to a channel mailbox creates an e-mail interaction and the case; replies are added to the same case"),
    ("Web chat", "Automatic: the chat provider session creates a chat interaction with the transcript"),
    ("SMS", "Option A: messaging interaction from the provider widget. Proposal SC-I07: an iFlow creates the interaction and the case without an agent"),
    ("Case created during a contact", "Automatic: the case is linked to the open interaction, so the timeline shows contact and follow-up together"),
    ("Walk-in at the lobby", "Manual: the agent records an in-person interaction in the Interaction Log"),
    ("Call while the CTI widget is down", "Manual: the agent records a phone-call interaction in the Interaction Log"),
    ("Agent case without any interaction", "Conditional SC-I08: a scheduled flow creates one interaction and links it to the case – built only if the measured gap is 5 % or more (IN-18)"),
    ("S/4 contacts (BP contacts, events)", "Automatic: replicated to the customer timeline (read-only); not counted as agent contacts"),
]
INTERACTION_LOG_STEPS = [
    "Search the customer (search bar or caller identification) and choose Accept; the Customer Hub opens and the interaction is linked to this customer.",
    "Open the Interaction Log tab on the right. 'No Interaction' means no interaction is open (no call or chat was accepted).",
    "Choose the channel: Call or Chat (In-Person appears only when the in-person service is in the role and the form is adapted, Configuration Guide 4.2.4; Letter only with the letter service).",
    "Enter Subject, Phone Number (calls), Direction (Inbound / Outbound) and End Date and Time; Start Date and Time defaults to now.",
    "Select the contact reason (CR_*) and write a short note [mandatory reason to be tested, K05].",
    "Save: the interaction is on the customer timeline and in the contact reports. Create a case from Create > Case; it is linked to the interaction.",
]

# ------------------------------------------------------------------ Agent Desktop front office (screens checked in the test tenant 17 Dec 2026; Solution Guide 7, 11.4-11.7, 13.2, 19, 34.7, 34.9)
AD_INTRO = ("The Agent Desktop is the CSR's single screen. On the left the agent searches and confirms the customer (Search tab) and then works in the "
            "Customer Hub (overview, timeline, entities, utilities cards for contract account and premise). The Create button opens new records. "
            "On the right are the Interaction Log, the knowledge base and the Live Activity Center (CTI widget). What an agent can search and create "
            "is not set on the Agent Desktop itself; it follows the agent's business role and the page layout assigned to that role.")
AD_ACTIVITIES = [
    ("Identify the customer", "Automatic by caller number (CTI) or e-mail address; manual search otherwise; Accept opens the Customer Hub"),
    ("Verify the caller", "Verification questions from the NNWW procedure; alerts (critical-need customer, open complaint) in the overview"),
    ("View the account", "Customer Hub: contract accounts with amount due, premises and services, cases, timeline of calls, e-mails, chats and S/4 contacts"),
    ("Record the contact", "Interaction (automatic or Interaction Log) with contact reason and note"),
    ("Create or change master data", "Individual customer, account, contact; address validated by SAP DQM; replicated to S/4 (BPD-01)"),
    ("Start a utilities process", "Move-in, move-out, transfer (BPD-02); payment, payment plan, promise to pay (BPD-05); meter read, budget billing (BPD-04 / BPD-06)"),
    ("Create a case", "Create > Case for follow-up work (BPD-03); linked to the open interaction"),
    ("Order field work", "Service order to S/4 Service for field visits (BPD-06)"),
    ("Find an answer", "Knowledge base panel on the right; send the article by e-mail"),
]
AD_SEARCH = [
    ("Agent Desktop search bar (Search tab)", "Entities offered in the tenant: Accounts, Contacts, Individual Customers, Registered Products, Cases, Contract Accounts, Employees, Suppliers, Supplier Contacts (and more in the list). Search by name, ID, phone, e-mail or address; Accept opens the Customer Hub",
     "Adaptation: Agent Desktop > User Menu > Start Adaptation > hover the search bar > Edit > Section Items (Show Hidden Items). This changes the main layout, so it applies to all users (Solution Guide 9.1). NNWW: hide Registered Products, Employees, Suppliers, Supplier Contacts, Installed Bases for everyone. A different list per role is [to test] – see 'How to restrict the search items' below"),
    ("Contract account and premise (Utilities add-on)", "Enter the contract account ID or premise ID; the agent confirms the customer of that account or premise (Solution Guide 34.9)",
     "Standard with the Utilities add-on; no setting. Main search for NNWW, because customers quote the account number"),
    ("Automatic caller identification", "On accepting a call: one match opens the Customer Hub, several matches show a list, no match opens the search",
     "Agent Desktop > Caller Identification Configuration: switch record types on or off. NNWW: Individual Customer, Account, Contact on; Employee, Supplier, Supplier Contact, Lead off"),
    ("Utilities objects (meter, installation, device)", "Find the premise or contract account from a meter serial number or installation through the S/4 finder; one object per search (Solution Guide 34.7)",
     "Communication configuration 'Get Utilities Object IDs' active, iFlow deployed, SOAP binding isu_c4c_v2_object_search in S/4; custom work center with a mashup. NNWW: decide if meter search is needed (question)"),
    ("Global Search (top bar 'Search All')", "All entities the user may read, with basic, syntax, fuzzy and advanced search and saved searches (Solution Guide 7)",
     "All Settings > Search Admin Settings (display on hover), Filter Configuration (advanced-search filters); result card fields by adaptation. NNWW: remove Installed Bases (Configuration Guide)"),
    ("Custom services", "Records of an entity-based custom service shown as an Agent Desktop search card (up to 10 cards)",
     "Extensibility > Custom Services > UI View > Embedded Component > Agent Desktop, then add by adaptation. NNWW: none planned"),
    ("Which records are found", "Search shows only entities and records the user is allowed to read",
     "Business role: business service present, Read Access 'Restricted' with a restriction rule (Myself, My Organizational Unit, Specific Organizational Unit, territory, sales data). NNWW: Z_CSR reads all customers"),
]
AD_CREATE = [
    ("Account", "Business (non-residential) customer; replicated to S/4 as business partner (BPD-01)", "Z_CSR, Z_SUPERVISOR"),
    ("Contact", "Contact person of an account (BPD-01)", "Z_CSR, Z_SUPERVISOR"),
    ("Individual Customer", "Residential customer; duplicate check and SAP DQM address check; replicated to S/4 (BPD-01)", "Z_CSR, Z_SUPERVISOR, Z_NEW_SERVICE"),
    ("Case", "Follow-up work; linked to the open interaction; case type by role (BPD-03)", "All business roles"),
    ("Service Order", "One-off field service order, replicated to S/4 Service (BPD-06)", "Z_FIELD_DISPATCH, Z_METERING [confirm Z_CSR]"),
    ("Registered Product", "Not used at NNWW: meters and devices stay in S/4", "Hide for all roles"),
    ("Functional Locations", "Not used at NNWW", "Hide for all roles"),
    ("Installed Base", "Not used at NNWW (also removed from Global Search)", "Hide for all roles"),
    ("Move-in / move-out / transfer", "Guided wizard from Create or from the customer, contract account or premise; customer filled in, premise entered (BPD-02, Solution Guide 34.9)", "Z_CSR, Z_SUPERVISOR; not in the menu of the tested role – add the utilities move service to the role"),
    ("Payment", "One-time payment from Create or the contract account (BPD-05)", "Z_CSR, Z_COLLECTIONS; same check as move-in"),
    ("Utilities Sales Contract", "Wizard for product plans sold through S/4 (Solution Guide 34.10)", "Not planned for NNWW (regulated water tariffs) [confirm]"),
]
AD_ROLE_CONTROL = [
    ("Business services in the business role", "Whether the user has the entity at all: without the service the entity is not in search, not in Create and not in the navigation",
     "Users and Control > Roles > business role > Details > Business Services (add or delete)"),
    ("Read Access / Write Access", "Restricted read limits which records are found; restricted or no write gives view only (no Create, no Edit). If two roles differ, the more permissive one wins",
     "Same screen: Read Access / Write Access column, then Restriction Rule"),
    ("Apps list", "UI access: the apps of a service give the left navigation and work centers; switch an app off to remove the screen while keeping the service",
     "Same role > App List (switch per app)"),
    ("Page layouts and assignment rules", "A different screen for a group: hidden fields, sections, tabs and buttons, filters, mashups. Where a page layout and the main layout change the same control, the page layout wins. Search entities and Create entries per layout are [to test]",
     "All Settings > Extensibility > Page Layouts; Extensibility > Assignment Rules (business role); see 'Page layouts by role' below"),
    ("Role-based field attributes", "Fields hidden, read-only or mandatory per role (for example the contact reason mandatory for Z_CSR)",
     "Extensibility > dynamic property rules > Role-Based Attributes"),
    ("Role-based code list restrictions", "Which values a role may choose (for example case types or contact reasons per team)",
     "Extensibility > Code List Restrictions > Role-Based"),
    ("Mandatory services", "Search, Recent Items and Language cannot be removed, so the search bar is always there; limit its entities instead",
     "—"),
]
AD_ROLE_MATRIX = [
    ("Z_CSR", "Individual customers, accounts, contacts, contract accounts, premises, cases", "Individual Customer, Account, Contact, Case, move-in/out, payment", "Automatic for calls and chats; manual for walk-ins and widget-down"),
    ("Z_SUPERVISOR", "As Z_CSR plus team cases", "As Z_CSR", "As Z_CSR; reports R1–R4"),
    ("Z_BILLING / Z_COLLECTIONS", "Customers, contract accounts, cases", "Case; payment (Z_COLLECTIONS)", "Outbound calls automatic; manual for call-backs from a desk phone"),
    ("Z_METERING / Z_FIELD_DISPATCH", "Customers, premises, cases, service orders", "Case, Service Order", "Outbound calls automatic"),
    ("Z_WATER_QUALITY / Z_CROSS_CONNECTION / Z_NEW_SERVICE", "Customers, premises, cases", "Case (own case types); Individual Customer for Z_NEW_SERVICE", "Manual when a contact is not through the CTI widget"),
]
AD_AUTO_PREREQ = [
    "System Settings > Agent Desktop > General Settings: Create Activity from Interaction – Inbound and – Outbound, and Open Agent Desktop.",
    "Agent Desktop > Live Interaction Widget Settings: provider (Zoom) and channels (phone, chat, SMS) with unique IDs, Active on.",
    "Business role: phone, chat (apps chatInteraction and messageInteraction) and e-mail services with write access; in-person and letter services if used.",
    "The widget sends the accept event; SCv2 creates the interaction at accept, links the identified customer and closes it when the call or chat ends.",
    "Not automatic: opening a customer and working on it without a call, chat or e-mail creates no interaction. These contacts are logged in the Interaction Log, or covered by proposal SC-I08.",
]
AD_QUESTIONS = [
    "Agent Desktop search: which entities do CSRs need besides customers, contract accounts, premises and cases? May Employees, Suppliers and Registered Products be hidden?",
    "Is a meter-number search (S/4 utilities object finder) needed on the Agent Desktop?",
    "Which roles may create service orders from the Agent Desktop – CSRs or only dispatch and metering?",
    "Should the Agent Desktop differ by team (page layouts per business role) or be the same for all roles?",
    "Page layouts: four team layouts (front office, billing and collections, field and metering, specialists) or one front-office and one back-office layout?",
    "Do supervisors need Employees in the search to reassign work, or is the owner field enough?",
    "Do billing, field and specialist teams need Contacts or Contract Accounts in the search (not in the current role proposal)?",
]

# ------------------------------------------------------------------ restricting search items and page layouts by role (verified against Solution Guide, 17 Dec 2026)
AD_RESTRICT_INTRO = ("Search items can be limited at four levels. Start with the role (what the user may use at all), then the main layout (what nobody "
                     "needs), and only then page layouts (what one team does not need). A page layout hides or shows screen elements only; it never "
                     "grants or removes access.")
AD_RESTRICT = [
    ("1. Business services and apps of the role", "Without the service the user has no access to the entity; apps give the screens and the left navigation (SG 13.2.1). If a user has two roles, the more permissive one wins",
     "Users and Control > Roles > business role > Business Services / App List. Whether a missing service also removes the entity from the Agent Desktop search and Create list is [to test] (AD-6, AD-7)"),
    ("2. Read and write access, restriction rules", "Which records are found (Myself, My Org Unit, Specific Org Unit, territory, sales data) and whether the user may create or change them. Does not change which entities are listed",
     "Same role > Business Services > Read Access / Write Access > Restriction Rule (SG 13.2.1)"),
    ("3. Main layout adaptation", "Hides an entity in the search bar for ALL users. Start Adaptation changes only the main layout (SG 9.1)",
     "Agent Desktop > User Menu > Start Adaptation > hover the search bar > Edit > Section Items > Show Hidden Items > untick > Apply > End Session (SG 11.13.2.4.1). SAP documents this dialog for adding custom services; hiding standard entities is [to test]"),
    ("4. Page layout for a team", "A different search list or Create list for one team. Documented per layout: fields, sections, tabs, buttons (layout conditions), filters, mashups, pins (SG 11.3–11.5)",
     "Extensibility > Page Layouts + Assignment Rules. How a specific layout is opened for adaptation, and whether search entities and Create entries can differ per layout, are not documented – [to test] before building team layouts"),
]
AD_RESTRICT_STEPS = [
    "Remove what a role must not use: delete the business service or switch off its app in the business role (level 1). Sign out and in, then check the search list with a test user.",
    "Hide what nobody uses: open Agent Desktop > User Menu > Start Adaptation. Hover over the search bar and select Edit. In Section Items select Show Hidden Items, untick Registered Products, Employees, Suppliers, Supplier Contacts and Installed Bases, change the order if needed (Contract Accounts and Individual Customers first), select Apply, then End Session.",
    "Check the result with Sign In as Another User: the administrator sees the same layout and role behaviour as that user (SG 13.1.6.1).",
    "Only if a team needs a different list: create the page layout, assign it by business role, and test whether the search list can be changed for that layout (see 'Page layouts by role').",
    "Also align the other searches: Caller Identification Configuration (which entities the phone number is matched against) and Global Search (Search Admin Settings, Filter Configuration).",
]
AD_LAYOUTS = [
    ("PL_FRONT_OFFICE", "Z_CSR, Z_CSR_SENIOR, Z_SUPERVISOR", "Individual Customers, Accounts, Contacts, Contract Accounts*, Premises*, Cases",
     "Individual Customer, Account, Contact, Case, move-in / move-out / transfer, payment", "Customer Hub: contract accounts with amount due, premises, open cases, timeline. Side panel: Interaction Log, Knowledge, Live Activity Center"),
    ("PL_BILLING_COLLECTIONS", "Z_BILLING, Z_COLLECTIONS", "Individual Customers, Accounts, Contract Accounts*, Cases",
     "Case; payment (Z_COLLECTIONS, from its role)", "Customer Hub: balance, payments, payment plans, billing and collections cases; premise and sales sections hidden. Customer data read-only (write access)"),
    ("PL_FIELD_METERING", "Z_METERING, Z_FIELD_DISPATCH", "Individual Customers, Accounts, Premises*, Cases, Service Orders",
     "Case, Service Order", "Customer Hub: premise, meter and installation from S/4, service orders and field cases; financial and sales sections hidden"),
    ("PL_SPECIALIST", "Z_WATER_QUALITY, Z_CROSS_CONNECTION, Z_NEW_SERVICE", "Individual Customers, Accounts, Premises*, Cases",
     "Case; Individual Customer (Z_NEW_SERVICE, from its write access)", "Customer Hub: premise and the team's own cases (ZWQL, ZBKF, ZNSV); financial and sales sections hidden"),
    ("Main layout (no page layout)", "Z_ADMIN, Z_INTEGRATION_ADMIN, any user without a rule", "Everything the role allows, minus the global hides",
     "Everything the role allows, minus the global hides", "Standard. Holds the global hides for all users: Registered Products, Employees, Suppliers, Supplier Contacts, Installed Bases; Create without Registered Product, Functional Locations, Installed Base, Utilities Sales Contract"),
]
AD_LAYOUT_FIELDS = [
    ("PL_FRONT_OFFICE", "Sales fields and tabs on accounts hidden; owner and reassignment fields shown (editing by write access)",
     "Contact reason mandatory for Z_CSR, Z_CSR_SENIOR, Z_SUPERVISOR (role-based attributes; AD-12, KBA 3573613). Case types: all except ZBPM for Z_CSR / Z_CSR_SENIOR, all for Z_SUPERVISOR"),
    ("PL_BILLING_COLLECTIONS", "Case form with adjustment (amount, reason) and disconnection-hold fields; premise and field-work fields hidden",
     "Case types: Z_BILLING ZHBL, ZADJ, ZBIL; Z_COLLECTIONS ZPAY, ZCOL, ZTPJ. ZADJ amount and reason required (field attribute rule on case type)"),
    ("PL_FIELD_METERING", "Case form with premise and field fields; service order form simplified",
     "Case types: Z_METERING ZMTR, ZFLD; Z_FIELD_DISPATCH ZFLD, ZINC. Premise required for ZFLD, ZMTR, ZINC (field attribute rule on case type)"),
    ("PL_SPECIALIST", "Case form with premise, regulatory flag and sample or test fields",
     "Case types: Z_WATER_QUALITY ZWQL, Z_CROSS_CONNECTION ZBKF, Z_NEW_SERVICE ZNSV. Premise required for ZWQL, ZNSV"),
]
AD_LAYOUT_RULES = [
    "One assignment rule per layout: condition business role = each role of the layout, one condition group per role (groups are OR, conditions in a group are AND). Assign with Assign Rules on the Page Layouts screen (SG 11.5).",
    "A user gets exactly one page layout: the matching layout that is highest in the Page Layouts list (drag and drop to change the order). Layouts are never merged. Order: PL_FRONT_OFFICE, PL_BILLING_COLLECTIONS, PL_FIELD_METERING, PL_SPECIALIST (SG 11.5).",
    "Access is different: with two roles the user gets the more permissive access of both (SG 13.2.1), but the screen of one layout only. Avoid two back-office roles for one user, or add a user-specific rule on a layout at the top of the list.",
    "Field rules are not part of a layout: field attributes (required, read-only, hidden) apply to the entity in every layout; role-based attributes apply per role; case types per role come from one role-based code list restriction that lists all roles together (at most two restrictions per field; SG 11.3, 11.7.1).",
    "Transport: page layouts and adaptations go with the Extensibility service, assignment rules with the Assignment Rules service. Business roles can be transported, but not their user assignments and not Specific Employee / Org Unit restriction rules. Roles must exist in the target with the same ID, name and description before the rules are imported. New page layouts cannot be created in the target after the initial load (SG 56).",
    "Fallback if team-specific search or Create lists cannot be set per layout: global hides in the main layout plus access per role, and one PL_BACK_OFFICE for all back-office roles (Configuration Guide 2.4.2, decision AD-D3).",
]
AD_LAYOUT_TOTEST = [
    "Can a specific page layout be opened in adaptation, and can its Agent Desktop search list and Create list differ from the main layout?",
    "Can the Section Items dialog hide standard entities, not only add custom services?",
    "Do business services, apps and write access remove entities from the Agent Desktop search and the Create list (AD-6, AD-7)?",
    "Are Contract Accounts and Premises (Utilities add-on) offered as search entities, and does Accept open the Customer Hub from them? (* in the table)",
    "Can Customer Hub sections, the 'What would you like to do?' buttons and the side-panel order differ per layout?",
    "When do users see a changed layout or rule (sign out and in)? Which user gets which layout with two roles (AD-8)?",
]

# ------------------------------------------------------------------ CTI chapter (business rules to agree; technical design in D8 / CTI guide)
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
