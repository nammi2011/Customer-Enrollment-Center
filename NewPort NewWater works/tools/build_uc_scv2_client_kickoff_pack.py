# -*- coding: utf-8 -*-
"""Client first-meeting pack for the Service Cloud V2 implementation:
- Agenda and discussion questions (Word, client-facing)
- Information request workbook (Excel, sent after the meeting)

Usage: python build_uc_scv2_client_kickoff_pack.py
"""
import os, sys, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_client_alias as CA
import nnww_zoom_questions as ZQ

ROOT = os.path.dirname(HERE)
OUTDIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Client Kickoff")
os.makedirs(OUTDIR, exist_ok=True)
DATE = datetime.date.today().strftime("%d %B %Y")

AGENDA = [
    ("10 min", "Introductions and roles", "Both teams; who decides what"),
    ("15 min", "Your goals for the new customer service platform", "Why now, what success looks like, targets"),
    ("10 min", "Scope we are planning to", "Service Cloud V2 with S/4HANA Utilities; channels; what stays outside"),
    ("10 min", "How we will deliver", "Phases, design workshops, build sprints with business playbacks"),
    ("15 min", "Key questions that shape the design", "Integrations, letters, approvals, addresses, payments"),
    ("10 min", "Information we will need", "Walk through the request list; agree owners and dates"),
    ("5 min", "Next steps", "Workshop calendar, contacts, follow-up date"),
]

SECTIONS = [
    ("1. Goals and success", [
        "What is driving the replacement of the current CRM now?",
        "What must be true on day one of the new platform for you to call it a success?",
        "What frustrates your agents most today (screen-hopping, slow calls, repeat contacts, manual follow-up)?",
        "Are there measures we should design for: handle time, first-contact resolution, self-service share, complaint volume?",
        "Is the go-live date fixed, and what drives it (S/4HANA cutover, contract end, billing calendar)?"]),
    ("2. People and governance", [
        "Who owns and signs off each process area (customer master data, move-in/out, billing enquiries, collections, field work, complaints)?",
        "Who decides on scope changes, and how quickly can decisions be made?",
        "How many agents, supervisors and back-office users are there, and in which teams?",
        "How will the customer service and S/4HANA teams coordinate on shared topics?",
        "Is there a consultation process (for example with staff representatives) for changes to how agents work?"]),
    ("3. Scope", [
        "Please confirm the scope: SAP Service Cloud V2 with S/4HANA Utilities; meter-data (AMI / MDUS) integration is not part of this scope.",
        "Which channels are needed at go-live: phone, e-mail, web self-service portal, chat, SMS?",
        "How much history must move from the current CRM (interactions, open cases, attachments)? Would read-only access to the old system be acceptable?",
        "Are there reports or dashboards agents and supervisors rely on daily?"]),
    ("4. Integrations and specific processes", [
        "Contact centre (Zoom): is a Service Cloud V2 integration available or planned by Zoom? Are call recording and transcription licensed? (Full list: Zoom Contact Center sheet of the information request, ZQ01–ZQ16.)",
        "Cityworks: can it call a web service when a work order is created and closed? Who owns that system?",
        "Customer letters: which of today's letters are still used, and how often? Is the Datamatx print-file format fixed?",
        "Credits and refunds: what approval thresholds and approvers apply today? Must approvals stay with customer service?",
        "Addresses: is SAP Data Quality Management licensed, or should USPS reference data be loaded into S/4HANA?",
        "Card payments: which payment gateway is used, does it offer a hosted payment page, and what is the current PCI scope?",
        "PromisePay: where is payment-plan data held today, and do agents need to see it?",
        "Move-in / move-out: what rules decide turn-on versus install-meter orders, the refund payment method and the dunning procedure by customer class?"]),
]

REQUESTS = [
    ("Volumes", "Calls per month (by reason if available), peak periods", "Contact-centre sizing; routing design", "Report / export"),
    ("Volumes", "Cases or service requests per month by type", "Case types, queues and service levels", "Report / export"),
    ("Volumes", "Move-ins and move-outs per day; seasonal peaks", "Move design and performance", "Report"),
    ("Volumes", "Letters produced per year by letter type", "Letter catalogue and output design", "Report"),
    ("Volumes", "Web portal transactions per month by type", "Self-service scope", "Report"),
    ("Current CRM", "List of custom developments and workflows", "Confirm what is retired, standard or rebuilt", "List / spreadsheet"),
    ("Current CRM", "Interaction reasons and case categories in use", "Reason codes and categorisation", "Spreadsheet"),
    ("Current CRM", "Reports and dashboards used by agents and supervisors", "Analytics scope", "List with screenshots"),
    ("Processes", "Latest versions of all 55 standard operating procedures", "Process design workshops", "Documents"),
    ("Processes", "Known pain points, audit findings or improvement backlog", "Prioritisation", "Documents"),
    ("Processes", "Credit / refund approval thresholds and approvers", "Approval design", "Table"),
    ("Processes", "Move rules: order types, refund payment methods, dunning by customer class", "Move rule tables", "Table"),
    ("Integrations", "Interface list with owners: Clevest, Cityworks, Datamatx, PromisePay, payment gateway, IVR / Zoom", "Integration design", "Spreadsheet"),
    ("Integrations", "Zoom Contact Center licences and integration options", "Contact-centre integration decision", "Vendor information"),
    ("Integrations", "Payment gateway vendor, hosted-page capability, PCI documentation", "Card payment design", "Vendor information"),
    ("Integrations", "Datamatx print-file specification", "Letter output", "Specification"),
    ("Integrations", "Does the City have an Esri (GIS) address locator or geocoding service, and can the utility call it (URL, authentication, address-point coverage vs. S/4HANA premises)?", "Address type-ahead and validation when creating customers in Service Cloud V2", "Service details / contact"),
    ("Organisation", "Team structure, user counts by role", "Roles, queues, licences", "Org chart / list"),
    ("Organisation", "Routing rules, business hours, holiday calendars, service-level targets", "Routing and service-level configuration", "Document"),
    ("Security", "Identity provider and single sign-on approach", "User access set-up", "Document"),
    ("Security", "Current role list and data-retention / privacy rules", "Roles and data protection", "Document"),
    ("Licences and systems", "Service Cloud V2 edition and user counts; Integration Suite; Build Process Automation users", "Confirm what can be used", "Order form / list"),
    ("Licences and systems", "Is SAP Data Quality Management, microservices for location data (address validation on SAP BTP) licensed or covered by BTP credits?", "The 'Validate Address' check in Service Cloud V2", "Order form / confirmation"),
    ("Licences and systems", "Status of test and production tenants and S/4HANA environments", "Project set-up", "List"),
    ("Training", "Existing training material and preferred training approach", "Training plan", "Documents"),
]

D = BrandedDoc("Utility Client  |  Service Cloud V2 – First Meeting", f"Agenda and discussion questions  |  {DATE}")
D.title("Service Cloud V2 Implementation – First Meeting", "Agenda and discussion questions",
        "Utility Client – Customer service platform with SAP Service Cloud V2 and S/4HANA Utilities")
D.h("Purpose", 1)
D.body("Get to know each other, understand your goals and priorities, confirm the scope, and agree the information and people we need for the design workshops.")
D.h("Agenda", 1)
D.table(["Time", "Topic", "What we cover"], [list(a) for a in AGENDA], [0.8, 2.6, 3.6], size=8.5)
D.h("Outcomes we would like from the meeting", 1)
for x in ["A shared view of goals and success measures", "Named owners for each process area and decision",
          "Confirmed scope and go-live drivers", "Owners and dates for the information request", "Date for the design workshop kickoff"]:
    D.bullet(x)
D.page_break()
D.h("Discussion questions", 1)
D.body("We do not expect answers to every question in the meeting; anything open goes into the information request with an owner and a date.")
n = 0
for head, qs in SECTIONS:
    D.h(head, 2)
    rows = []
    for q in qs:
        n += 1
        rows.append([f"Q{n}", q, ""])
    D.table(["#", "Question", "Notes"], rows, [0.45, 4.6, 1.95], size=8)
D.h("Information request", 1)
D.body(f"A workbook with {len(REQUESTS)} items (volumes, current CRM, processes, integrations, organisation, security, licences, training) "
       "will follow the meeting so owners and dates can be agreed.")
p = os.path.join(OUTDIR, "Utility_Client_SCv2_First_Meeting_Agenda_and_Questions_v1.0.docx")
D.save(p); CA.alias_docx(p)

qrows, n = [], 0
for head, qs in SECTIONS:
    for q in qs:
        n += 1
        qrows.append([f"Q{n}", head.split(". ", 1)[1], q, "", "", ""])
xp = os.path.join(OUTDIR, "Utility_Client_SCv2_Information_Request_v1.0.xlsx")
xlsx(xp, [
    ("Information request", ["#", "Area", "Information requested", "Why we need it", "Format", "Client owner", "Due date", "Status", "Comments"],
     [[f"IR{i:02d}", *r, "", "", "Open", ""] for i, r in enumerate(REQUESTS + ZQ.REQUESTS, start=1)]),
    ("Open questions", ["#", "Area", "Question", "Answer", "Answered by", "Date"], qrows),
    ("Zoom Contact Center", ["#", "Topic", "Question", "Why it matters", "Answer", "Answered by", "Date", "Status"],
     [[*q, "", "", "", "Open"] for q in ZQ.QUESTIONS]),
])
print(p); print(xp); print(n, "questions;", len(REQUESTS) + len(ZQ.REQUESTS), "requests;", len(ZQ.QUESTIONS), "Zoom questions")
