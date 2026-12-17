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
    "Open the customer in the Customer Hub, then open the Interaction Log.",
    "Choose the channel (phone, in person) and direction (inbound, outbound).",
    "Select the contact reason (CR_*) and write a short note; the save is blocked without a reason [confirm mandatory].",
    "Save: the interaction appears on the customer timeline and in the contact reports; create or link a case if follow-up is needed.",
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
