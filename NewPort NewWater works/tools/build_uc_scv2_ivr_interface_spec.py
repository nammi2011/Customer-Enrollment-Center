# -*- coding: utf-8 -*-
"""Zoom IVR <-> S/4HANA interface specification TEMPLATE (v0.1).

Structure follows the multi-channel mapping-sheet pattern (one S/4HANA service per function shared by IVR,
portal and agent, with a source indicator; source -> target field mapping with M/O/C and transformation rules).
No content from other engagements is used. Values marked TBC are to be confirmed in the Design phase with the
City and Zoom (questions ZQ05-ZQ07 in nnww_zoom_questions.py).

Usage: python build_uc_scv2_ivr_interface_spec.py
"""
import os, sys, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_client_alias as CA

ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Interface Specifications", "Utility_Client_Zoom_IVR_to_S4HANA_Interface_Specification_Template_v0.1.docx")
os.makedirs(os.path.dirname(OUT), exist_ok=True)
DATE = datetime.date.today().strftime("%d %B %Y")
TBC = "TBC"

# ------------------------------------------------------------------ service catalogue
# id, service, IVR use, pattern, S/4HANA object, candidate S/4HANA service (to confirm), priority
SERVICES = [
    ("IVR-01", "Identify caller", "Find the customer from the account number keyed in, else from the caller's phone number; optional PIN / passphrase check",
     "Sync request / response", "Business partner, contract account", "Released Business Partner API (API_BUSINESS_PARTNER) and the contract-account read used by the Service Cloud V2 add-on", "Must"),
    ("IVR-02", "Account summary", "Read out balance, amount due, due date and last payment",
     "Sync request / response", "Contract account (FI-CA)", "FI-CA financials operations of the add-on's S/4HANA communication arrangement (balances, open items, payments)", "Must"),
    ("IVR-03", "Payment arrangement – check and create", "Offer a promise to pay or instalment plan if the account is eligible; create it on confirmation",
     "Sync request / response (two calls: check, create)", "Promise to pay / instalment plan (FI-CA)", "FI-CA payment-arrangement operations of the add-on's communication arrangement (promise to pay, instalment plan)", "Must"),
    ("IVR-04", "Transfer to SEW payment IVR", "Hand the caller to the SEW payment IVR with the account number; no SAP call",
     "Telephony transfer with call-attached data", "—", "None – payment posts to S/4HANA through the existing SEW payment interface", "Must"),
    ("IVR-05", "No-water / trouble report", "Check whether the premise is disconnected or inside a known outage; otherwise create a trouble notification and give a reference",
     "Sync request / response", "Premise, disconnection document, PM / service notification", "Premise and disconnection reads of the add-on; released Maintenance Notification API (API_MAINTNOTIFICATION) – to confirm against the trouble-call BPD", "Should"),
    ("IVR-06", "Agent hand-off context", "Pass identification result, menu path and failed self-service step to the agent so Service Cloud V2 pops the right account",
     "Zoom call-attached data → Zoom widget in Service Cloud V2", "—", "None in S/4HANA – Zoom variables read by the Service Cloud V2 telephony integration (D8 / Synqed connector)", "Must"),
    ("IVR-07", "Planned-outage message", "Play a message if the caller's area has a planned shut-off",
     "Sync request / response or daily file to Zoom", "Planned work / outage area", TBC + " – depends on where planned shut-offs are held (S/4HANA, GIS or Cityworks)", "Could"),
]

# ------------------------------------------------------------------ field mapping per service
# service, direction, IVR field, description, type, length, M/O/C, transformation / rule, S/4HANA field / object, remarks
MAP = [
    # common header on every request
    ("All", "Request", "SourceSystem", "Calling channel", "CHAR", "4", "M", "IVR: default 'IVR'; SEW: 'SEW'; agent: 'SVC'", "Source indicator passed to S/4HANA (application log, contact / interaction)", "Same S/4HANA service serves IVR, portal and agent"),
    ("All", "Request", "CallId", "Zoom engagement ID", "CHAR", "64", "M", "From Zoom flow variable", "Correlation ID in Integration Suite message log", "Used to link IVR steps to the agent interaction"),
    ("All", "Request", "RequestTimestamp", "Time of request", "TIMESTAMP", "", "M", "UTC ISO 8601", "—", ""),
    ("All", "Response", "ReturnCode", "Result code", "CHAR", "20", "M", "See error and response codes", "Mapped from S/4HANA return messages", "Drives the next IVR step"),
    ("All", "Response", "ReturnText", "Short result text", "CHAR", "120", "O", "Not read to the caller", "S/4HANA message text", "For logging and agent hand-off"),
    # IVR-01
    ("IVR-01", "Request", "AccountNumber", "Contract account keyed by caller", "NUMC", "12", "C", "Either AccountNumber or CallerPhone; strip spaces, left-pad with zeros", "Contract account (FKKVK-VKONT)", "Length " + TBC),
    ("IVR-01", "Request", "CallerPhone", "Caller number (ANI)", "CHAR", "15", "C", "E.164; used only when no account number is keyed", "Business partner phone (ADR2-TEL_NUMBER)", "Several matches → MULTIPLE_MATCH, transfer to agent"),
    ("IVR-01", "Request", "Passphrase / PIN", "Verification value", "CHAR", "20", "O", "Hashed or compared in S/4HANA; never logged", "Account passphrase extension field (SOP 12)", "Whether the IVR verifies at all " + TBC),
    ("IVR-01", "Response", "AccountNumber", "Contract account found", "NUMC", "12", "M", "", "FKKVK-VKONT", ""),
    ("IVR-01", "Response", "BusinessPartner", "Customer", "CHAR", "10", "M", "", "BUT000-PARTNER", "Passed to the agent hand-off (IVR-06)"),
    ("IVR-01", "Response", "AccountStatus", "Active / final / closed", "CHAR", "10", "M", "Derived from move-out and contract status", "Contract account / contract", "Closed accounts → agent"),
    ("IVR-01", "Response", "Division", "Water / sewer / solid waste", "CHAR", "20", "O", "List of active services", "Contract (EVER-SPARTE)", ""),
    # IVR-02
    ("IVR-02", "Request", "AccountNumber", "Contract account", "NUMC", "12", "M", "From IVR-01", "FKKVK-VKONT", ""),
    ("IVR-02", "Response", "BalanceTotal", "Total balance", "DEC", "13,2", "M", "Signed; credit balances read as credit", "FI-CA open items (sum)", ""),
    ("IVR-02", "Response", "AmountDue", "Amount due now", "DEC", "13,2", "M", "Due items up to today", "FI-CA open items (due)", ""),
    ("IVR-02", "Response", "DueDate", "Next due date", "DATS", "8", "M", "YYYY-MM-DD", "FI-CA open item due date", ""),
    ("IVR-02", "Response", "LastPaymentAmount", "Last payment amount", "DEC", "13,2", "O", "", "FI-CA payment document", ""),
    ("IVR-02", "Response", "LastPaymentDate", "Last payment date", "DATS", "8", "O", "", "FI-CA payment document", ""),
    ("IVR-02", "Response", "DisconnectionPending", "Disconnection notice active", "BOOL", "1", "O", "True if dunning level at disconnection notice", "Dunning history / disconnection document", "IVR offers a payment arrangement or the agent"),
    # IVR-03
    ("IVR-03", "Request", "AccountNumber", "Contract account", "NUMC", "12", "M", "", "FKKVK-VKONT", ""),
    ("IVR-03", "Request", "ArrangementType", "Promise to pay / instalment plan", "CHAR", "3", "M", "PTP or INS", "Promise-to-pay category / instalment-plan type", "Which types the IVR may offer " + TBC),
    ("IVR-03", "Request", "Action", "Check or create", "CHAR", "6", "M", "CHECK first, CREATE after the caller confirms", "—", ""),
    ("IVR-03", "Request", "PromiseDate", "Date the caller will pay", "DATS", "8", "C", "Mandatory for PTP; within the allowed window", "Promise-to-pay item date", "Window " + TBC),
    ("IVR-03", "Request", "Instalments", "Number of instalments", "NUMC", "2", "C", "Mandatory for INS; within the allowed range", "Instalment plan", "Range " + TBC),
    ("IVR-03", "Response", "Eligible", "Eligible for the requested type", "BOOL", "1", "M", "Rules in S/4HANA (same as agent and SEW)", "FI-CA checks", "No eligibility logic in the IVR"),
    ("IVR-03", "Response", "OfferedAmount / Schedule", "Amount(s) and dates to read out", "DEC / DATS", "", "C", "Returned on CHECK", "Promise-to-pay / instalment proposal", ""),
    ("IVR-03", "Response", "ArrangementId", "Created arrangement", "CHAR", "12", "C", "Returned on CREATE", "Promise-to-pay key / instalment-plan number", "Read out as reference; visible to agents on the contract account"),
    # IVR-04
    ("IVR-04", "Call data", "AccountNumber", "Account for the SEW payment IVR", "NUMC", "12", "M", "Passed as transfer data to SEW", "—", "Format agreed with SEW " + TBC),
    ("IVR-04", "Call data", "RecordingPaused", "Recording paused during card entry", "BOOL", "1", "M", "Set by the Zoom flow before transfer", "—", "PCI (ZQ07)"),
    # IVR-05
    ("IVR-05", "Request", "AccountNumber / Premise", "Account or premise of the caller", "CHAR", "12", "M", "From IVR-01", "Premise (EVBS-VSTELLE)", ""),
    ("IVR-05", "Request", "TroubleCode", "Caller's problem", "CHAR", "4", "M", "Menu choice → code: no water, low pressure, leak / main break, discoloured water", "Notification coding (code group / code)", "Code list " + TBC),
    ("IVR-05", "Response", "Step1_Disconnected", "Premise disconnected for a known reason", "BOOL", "1", "M", "If true: play reason, offer agent; no notification", "Disconnection document status", "Three-step check: disconnected → known outage → new"),
    ("IVR-05", "Response", "Step2_KnownOutage", "Premise inside a declared outage / shut-off", "BOOL", "1", "M", "If true: play estimated restoration; no new notification", "Planned work / existing notification for the area", "Source of outage areas " + TBC),
    ("IVR-05", "Response", "NotificationNumber", "Reference for a new report", "CHAR", "12", "C", "Created only in step 3", "PM / service notification number", "Notification type and priority " + TBC),
]

# ------------------------------------------------------------------ error and response codes
CODES = [
    ("OK", "Request completed", "Continue the IVR flow"),
    ("NOT_FOUND", "No account for the number keyed / caller number", "Ask again once, then transfer to agent"),
    ("MULTIPLE_MATCH", "Caller number matches several accounts", "Ask for the account number, else transfer to agent"),
    ("VERIFICATION_FAILED", "Passphrase / PIN does not match", "Transfer to agent; no account data read out"),
    ("ACCOUNT_CLOSED", "Account is final / closed", "Transfer to agent"),
    ("NOT_ELIGIBLE", "Payment arrangement not allowed (rules in S/4HANA)", "Play reason category; offer agent"),
    ("VALIDATION_ERROR", "Request field missing or out of range", "Re-prompt; after two failures transfer to agent"),
    ("BACKEND_UNAVAILABLE", "S/4HANA or Integration Suite not reachable", "Play service message; transfer to agent with context"),
    ("TIMEOUT", "No response within the IVR time limit", "As BACKEND_UNAVAILABLE"),
]

NFR = [
    ("Response time", "≤ 2 s at the 95th percentile per call from Zoom to Integration Suite and back (caller waiting on the line) – " + TBC),
    ("Volume", "Account-inquiry calls: 114,852 in FY2025 (about 9,571 a month, RFP). IVR self-service share and peak hour " + TBC + "; size Integration Suite messages and BTP credits from it"),
    ("Availability", "Same window as the contact centre; IVR plays a service message and transfers to an agent when S/4HANA is down"),
    ("Security", "API Management in front of Integration Suite; OAuth 2.0 client credentials for Zoom; IP allow-list for Zoom egress; TLS 1.2+; technical user in S/4HANA with read rights plus payment-arrangement create only"),
    ("Data protection", "No card data, passphrase or full balance in logs; payload logging off in production; correlation by CallId"),
    ("Monitoring", "Integration Suite message monitoring and alerts; API Management analytics (calls, errors, latency) per service"),
    ("Message counting", "Each IVR call to S/4HANA is a custom-flow message counted against the BTP Enterprise Agreement credits"),
    ("Clean core", "No new ABAP: reuse released APIs and the S/4HANA services already activated for the Service Cloud V2 add-on; wrapper only if no released service exists"),
]

TESTS = [
    ("T01", "IVR-01", "Known account number", "Account found, OK"),
    ("T02", "IVR-01", "Caller number with one account", "Account found from ANI"),
    ("T03", "IVR-01", "Caller number with several accounts", "MULTIPLE_MATCH, prompt for account"),
    ("T04", "IVR-01", "Wrong passphrase", "VERIFICATION_FAILED, transfer with context"),
    ("T05", "IVR-02", "Account with balance and recent payment", "Balance, due date and last payment read out"),
    ("T06", "IVR-02", "Credit balance", "Read out as credit"),
    ("T07", "IVR-03", "Eligible promise to pay", "CHECK eligible, CREATE returns ID; visible in Service Cloud V2"),
    ("T08", "IVR-03", "Not eligible (rules)", "NOT_ELIGIBLE, offer agent"),
    ("T09", "IVR-04", "Pay by card", "Transfer to SEW IVR with account; recording paused"),
    ("T10", "IVR-05", "Disconnected premise", "Step 1 true, no notification"),
    ("T11", "IVR-05", "Premise in known outage", "Step 2 true, restoration message"),
    ("T12", "IVR-05", "New no-water report", "Notification created, reference read out"),
    ("T13", "IVR-06", "Self-service fails, caller asks for agent", "Service Cloud V2 pops the account with menu path"),
    ("T14", "All", "S/4HANA unavailable", "Service message, transfer to agent"),
    ("T15", "All", "Load test at peak hour", "Response time within target"),
]

OPEN = [
    ("O01", "Which self-service functions the new IVR offers at go-live (IVR-02, -03, -05, -07)", "ZQ05"),
    ("O02", "How the caller is identified and whether a passphrase / PIN is checked", "ZQ06"),
    ("O03", "Card payments stay with the SEW IVR; recording pause during card entry", "ZQ07"),
    ("O04", "Who builds the Zoom flow side of the integration (City, Zoom, partner)", "ZQ16"),
    ("O05", "Released S/4HANA services for balances and payment arrangements, or reuse of the add-on's communication-arrangement services", "Design"),
    ("O06", "Trouble codes, notification type and source of outage areas for IVR-05", "BPD trouble call"),
    ("O07", "Account-number format and length keyed by callers", "Design"),
    ("O08", "Payment-arrangement rules the IVR may offer (types, dates, instalments)", "BPD payment arrangement"),
]

# ------------------------------------------------------------------ document
D = BrandedDoc("Utility Client  |  Zoom IVR ↔ S/4HANA Interface Specification (template)", f"v0.1  |  {DATE}")
D.title("Zoom IVR ↔ S/4HANA Interface Specification", "Template – self-service, caller identification and agent hand-off",
        "Utility Client – Service Cloud V2 / S/4HANA programme · Draft for the Design phase; values marked TBC to be confirmed")
D.h("Document control", 2)
D.table(["Item", "Value"], [["Interface ID", "IVR-01 … IVR-07"], ["Systems", "Zoom Contact Center (IVR) → SAP Integration Suite (API Management, Cloud Integration) → SAP S/4HANA Utilities"],
        ["Status", "Template v0.1 – not reviewed"], ["Owner", TBC], ["Related", "Application Architecture AS-IS / TO-BE section 4.4; Zoom questions ZQ05–ZQ07, ZQ16"]], [1.6, 5.4], size=8)

D.h("1. Purpose and scope", 1)
D.body("The current IVR reads account information from SAP and records payment arrangements; it is being replaced by Zoom Contact Center, which needs a new interface to SAP. "
       "This template specifies that interface as a small set of synchronous services. It covers IVR self-service and the hand-off to the agent; "
       "the agent's softphone integration with Service Cloud V2 (D8 or the Synqed connector) and card payments (SEW) are referenced, not specified.")
D.h("2. Design principles", 1)
for lead, t in [
    ("One service per function for every channel.", "The IVR, the SEW portal and the agent desktop call the same S/4HANA logic; a SourceSystem field records the channel. No business rule lives in the IVR."),
    ("Reuse before build.", "Released S/4HANA APIs and the S/4HANA services already activated for the Service Cloud V2 utilities add-on are reused through Integration Suite; a wrapper is built only where no released service exists."),
    ("Synchronous and short.", "The caller is on the line: each call returns within the response-time target or fails fast to an agent transfer with context."),
    ("No card data.", "Card payments transfer to the SEW payment IVR; recording is paused; nothing card-related passes through Integration Suite or S/4HANA."),
    ("Always a way out.", "Every error code maps to an IVR behaviour, ending in a transfer to an agent with the call context."),
]:
    D.bullet(t, lead)

D.h("3. Service catalogue", 1)
D.table(["ID", "Service", "IVR use", "Pattern", "Candidate S/4HANA service (to confirm)", "Priority"],
        [[s[0], s[1], s[2], s[3], s[5], s[6]] for s in SERVICES], [0.55, 1.0, 2.0, 1.0, 1.95, 0.5], size=6.8)

D.h("4. Field mapping", 1)
D.body("Layout: IVR (source) field → transformation rule → S/4HANA (target) field or object. M = mandatory, O = optional, C = conditional. "
       "Technical field names are indicative and confirmed when the S/4HANA service is chosen.")
for sid in ["All"] + [s[0] for s in SERVICES if any(m[0] == s[0] for m in MAP)]:
    rows = [m for m in MAP if m[0] == sid]
    title = "Common header (all services)" if sid == "All" else f"{sid} – " + next(s[1] for s in SERVICES if s[0] == sid)
    D.h(title, 2)
    D.table(["Dir.", "IVR field", "Description", "Type / len", "M/O/C", "Transformation / rule", "S/4HANA field / object", "Remarks"],
            [[m[1], m[2], m[3], f"{m[4]} {m[5]}".strip(), m[6], m[7], m[8], m[9]] for m in rows], [0.55, 0.95, 0.95, 0.6, 0.4, 1.3, 1.2, 1.05], size=6.4)
D.h("IVR-06 – Agent hand-off context", 2)
D.body("Zoom flow variables passed with the call to the agent: CallId, SourceSystem = IVR, AccountNumber, BusinessPartner, identification result, last menu path, "
       "failed self-service step and ReturnCode. The Service Cloud V2 telephony integration uses AccountNumber (else caller number) for the screen-pop and writes the menu path to the interaction.")
D.h("IVR-07 – Planned-outage message", 2)
D.body("Optional. Design depends on where planned shut-offs are held (S/4HANA, GIS or Cityworks) – to be decided in the trouble-call workshop.")

D.h("5. Error and response codes", 1)
D.table(["Code", "Meaning", "IVR behaviour"], [list(c) for c in CODES], [1.6, 2.7, 2.7], size=7.6)
D.h("6. Non-functional requirements", 1)
D.table(["Aspect", "Requirement"], [list(n) for n in NFR], [1.4, 5.6], size=7.6)
D.h("7. Sequence – typical call", 1)
for t in ["Caller enters the IVR; Zoom plays the planned-outage message if IVR-07 applies.",
          "Caller keys the account number → IVR-01 identifies the customer (fallback: caller number).",
          "Caller chooses balance → IVR-02 reads out balance, due date and last payment.",
          "Caller chooses to pay → IVR-04 transfers to the SEW payment IVR with the account (recording paused).",
          "Or caller asks for more time → IVR-03 CHECK, read out the offer, CREATE on confirmation.",
          "Or caller reports no water → IVR-05 three-step check and reference.",
          "At any failure or on request → IVR-06 transfers to an agent; Service Cloud V2 pops the account with the menu path."]:
    D.bullet(t)
D.h("8. Test scenarios", 1)
D.table(["#", "Service", "Scenario", "Expected result"], [list(t) for t in TESTS], [0.45, 0.7, 2.6, 3.25], size=7.4)
D.h("9. Open points", 1)
D.table(["#", "Open point", "Resolve through"], [list(o) for o in OPEN], [0.45, 4.9, 1.65], size=7.6)

D.save(OUT); CA.alias_docx(OUT)
xlsx(OUT.replace(".docx", ".xlsx"), [
    ("Service catalogue", ["ID", "Service", "IVR use", "Pattern", "S/4HANA object", "Candidate S/4HANA service", "Priority"], [list(s) for s in SERVICES]),
    ("Field mapping", ["Service", "Direction", "IVR field", "Description", "Type", "Length", "M/O/C", "Transformation / rule", "S/4HANA field / object", "Remarks", "Confirmed (Y/N)", "Comments"],
     [list(m) + ["", ""] for m in MAP]),
    ("Response codes", ["Code", "Meaning", "IVR behaviour"], [list(c) for c in CODES]),
    ("Non-functional", ["Aspect", "Requirement"], [list(n) for n in NFR]),
    ("Test scenarios", ["#", "Service", "Scenario", "Expected result", "Result", "Tester", "Date"], [list(t) + ["", "", ""] for t in TESTS]),
    ("Open points", ["#", "Open point", "Resolve through", "Owner", "Answer", "Status"], [list(o) + ["", "", "Open"] for o in OPEN]),
])
print(OUT)
