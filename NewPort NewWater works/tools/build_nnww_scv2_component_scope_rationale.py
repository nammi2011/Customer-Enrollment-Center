# -*- coding: utf-8 -*-
"""NNWW SCv2 Component Scope and Rationale: per component what is in scope, what is not, why, and how it helps NNWW.

Content is drawn from Functional Scope by Model v1.2, Configuration Guide v1.4, Solution Design v1.2,
Development Register v1.0 and the Bill of Materials Analysis v1.1. No benefit percentages: none has been measured.
Usage: python build_nnww_scv2_component_scope_rationale.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "NNWW_SCv2_Component_Scope_and_Rationale_v1.0.docx")
IN, LIM, DEC = "In scope", "Limited", "Decision needed"
FILL = {IN: "C9E7D3", LIM: "FFF1C2", DEC: "F8D3BF", "Phase 2": "D6E4F5", "Not used": "E3E3E3"}

# group -> [(component, status, one-line reason, included, not included, why, helps, depends, workshop document)]
G = [
("Customer contact", [
 ("Agent Desktop and Customer Hub", IN, "One screen replaces the CRM Interaction Center",
  "One workspace to find the customer by name, contract account or premise; a timeline of calls, e-mails, cases and moves; actions started from the same screen. A limited set of Customer Insights: open cases, activities and own highlights.",
  "Customer Insights figures for sales, such as opportunities and credit limit. CRM screens are not rebuilt one for one.",
  "CRM 7.0 Interaction Center is being retired. Agents need one place to work that also shows S/4HANA utilities data.",
  "The agent sees who is calling, what is open and what was promised before, without changing system. Repeat callers do not have to explain their story again.",
  "Live views depend on S/4HANA and Integration Suite being available.", "BPD-03"),
 ("Phone and contact centre (CTI)", IN, "Phone is the largest channel: about 9,571 calls a month",
  "Caller recognised from the phone number or the account given in the IVR; customer opens on the screen; click to call; call result and recording link on the timeline.",
  "Queues, call recording, agent skills and telephony reports stay in Zoom Contact Center. The IVR connects to S/4HANA, not to Service Cloud.",
  "The phone system and IVR are being replaced and need a new connection to SAP. NNWW handles 114,852 account-inquiry calls a year.",
  "Less searching at the start of each call, and every call is logged on the right customer.",
  "Build D8 is needed if Zoom has no delivered adapter for V2. D8 is a custom integration, so the SOW requires explicit agreement.", "BPD-03"),
 ("E-mail", IN, "Shared mailboxes become tracked work",
  "Mailboxes for customer service, billing, collections, water quality and backflow create cases. Templates for acknowledgement, information needed, field visit and resolution.",
  "Mass mailing and campaigns. Printed letters.",
  "A shared mailbox does not show an owner, a due date or a history for each request.",
  "Each e-mail gets a case number, an owner and a due date. The customer receives an automatic confirmation.",
  "SAP's standard mail service allows 8,000 outgoing e-mails in 24 hours. The alternative is the City mail server (decision).", "BPD-03, BPD-08"),
 ("Chat and SMS", DEC, "Can take simple questions off the phone",
  "Proposed for go-live: web chat on the customer portal and City website, run in Zoom and recorded on the customer timeline.",
  "Two-way SMS is Phase 2. WhatsApp and social messaging are not planned. Service Cloud has no chatbot of its own.",
  "Chat gives customers a choice besides phone and e-mail. It only makes sense if the same agents and the same history are used.",
  "An agent can turn a chat into a case without retyping. Chat contacts appear in the customer history.",
  "Needs a Zoom chat licence, a connector that supports chat, and a decision on staffing and hours.", "BPD-03"),
 ("In-person interactions", IN, "Counter visits become part of the customer history",
  "Walk-in visits are logged by type, such as counter, appointment or video call, and can start a case.",
  "Only for individual customers; how to log commercial visitors is still to be agreed. Taking payments at the cashier is not part of this component.",
  "NNWW serves walk-in customers. Without a record, the contact centre does not know what was said at the counter.",
  "Counter staff and phone agents see the same history. NNWW can count why people visit.",
  "Decide which visit types to count.", "BPD-03"),
]),
("Customer and utility data (Utilities add-on)", [
 ("Customers and contacts", IN, "One customer record, kept in step with S/4HANA",
  "Individual customers, commercial accounts, contacts such as property managers, and relationships such as landlord and tenant. Two-way replication with the S/4HANA business partner.",
  "Prospects and sales data. Contacts cannot be added to individual customers; authorised persons are held as relationships.",
  "Today customer data sits in both ECC and CRM and needs reconciliation jobs. 18 CRM middleware tools retire.",
  "One change reaches both systems. Agents see who is allowed to speak for an account.",
  "S/4HANA business partner conversion must be complete first. Build G10 checks addresses against USPS data.", "BPD-01"),
 ("Duplicate check and global search", IN, "Find the right customer, avoid creating a second one",
  "Search across customers, contract accounts, premises and cases. Warning when a new customer looks like an existing one.",
  "Automatic merging of duplicates. Existing duplicates are cleaned up in S/4HANA before the load.",
  "Duplicate customers can lead to wrong balances, missed notices and returned mail.",
  "Faster identification, and fewer new duplicates during move-in.",
  "Only one type of check can be active: rule-based or AI. The AI check uses AI Units.", "BPD-01"),
 ("Contract account and billing view", IN, "Explain and correct a bill without leaving the desktop",
  "Balance, open items, invoices with PDF, financial documents, locks, bank data, invoice reversal and rebill, manual postings, budget billing.",
  "Billing runs, rates and bill print stay in S/4HANA. Financial documents show the last 365 days.",
  "NNWW sends about 1.17 million bills a year. Billing questions need invoice, payment and consumption together.",
  "The agent opens the same bill the customer holds and can often answer in the first call. Authorised staff correct it from the same place.",
  "S/4HANA records these changes under a technical user. The add-on's audit table shows the agent, so it must be kept and reported.", "BPD-04"),
 ("Payments, arrangements and collections", IN, "Agree a payment plan while the customer is on the line",
  "Payment history, promise to pay, instalment plan, security deposit, dunning history and disconnection documents.",
  "Dunning runs, write-off and collection agency work stay in S/4HANA. PromisePay stays with its vendor. No card numbers in Service Cloud.",
  "Customers in arrears need a clear answer on what is due and what prevents disconnection.",
  "Agents see the arrangement and its status before they promise anything. Plans are stored directly in S/4HANA.",
  "Optional builds: D6 shows the PromisePay plan status, G11 opens a secure card page.", "BPD-05"),
 ("Move-in, move-out and transfer", IN, "A guided process for a request with many rules",
  "Guided steps with a check before saving, deposit, new contract account, date change and reversal.",
  "Landlord allocation, hydrant and mass moves stay in S/4HANA; a case tracks the request.",
  "Moves touch contract, meter, deposit and final bill. Today six CRM workflows hold part of the rules.",
  "Errors show before the move is saved. The right field order and final-account settings follow from the rules.",
  "Builds D1 (move rules) and D2 (mass, portal and hydrant programs) in S/4HANA. SAP must confirm that sewer and solid-waste services appear in the move steps.", "BPD-02"),
 ("Premise, meter and consumption view", IN, "Answer high-bill questions with facts",
  "Services at the premise, owner, device data, meter reading entry, and billed consumption for 12 billing periods.",
  "Hourly interval data stays in Sentryx and opens by link. AMI integration belongs to another project track. Only three reading reasons are supported.",
  "NNWW has 133,500 AMI meters. High-bill calls need consumption and readings, not only the amount.",
  "The agent can see a jump in usage and compare it with earlier periods while the customer is on the line.",
  "The meter status check and remote reconnect buttons are part of the add-on, but work only once the AMI track delivers.", "BPD-06"),
]),
("Case work", [
 ("Case Management", IN, "The core of the CRM replacement",
  "16 case types: billing, high bill, adjustment, payment, collections, moves, account, meter, field, water quality, backflow, new service, third party, complaint, incident and billing exception. Each has its own steps and statuses. Parent and child cases for main breaks.",
  "A call answered in full does not need a case; it stays an interaction. Closed cases cannot be reopened.",
  "CRM records contacts, but follow-up work needs an owner, a status and a due date until it is finished.",
  "Requests do not get lost between contact centre, billing, collections and field. The customer gets one number, and any agent can give the status.",
  "Case types must be agreed in the workshops. Build D4 brings S/4HANA events to the timeline; D5 adds the Cityworks work-order number.", "BPD-03"),
 ("Service categories", IN, "Know why customers contact NNWW",
  "Four catalogues: billing and payments, customer and account, metering and field, regulatory. Three to four levels each.",
  "Copying the CRM class and action codes as they are.",
  "Categories drive the team, the due date and the reports. The AI functions also learn from them.",
  "NNWW can see the true contact reasons and act on the causes.",
  "Category IDs cannot be changed later. Agree the list before it is loaded.", "BPD-03"),
 ("Service levels and calendars", IN, "Due dates that respect City working days",
  "Five service levels: standard, financial, field, urgent and regulatory. City working days and holidays; round the clock for urgent cases.",
  "Contract-based service levels. Different targets inside one priority.",
  "Water quality and collections requests have deadlines that must not depend on memory.",
  "Teams see what is due next. Supervisors are warned before a deadline is missed.",
  "NNWW must supply the target times and the City holiday list.", "BPD-03, BPD-07"),
 ("Routing, automation and approvals", IN, "The right team and the right control, without code",
  "Automatic routing to team or employee; automatic e-mails, reminders and escalations; approval steps for adjustments, holds and complaints.",
  "Approvals exist for cases only and cannot run one after another. A satisfaction survey needs a separate survey tool.",
  "CRM workflows for credits, refunds and moves are retired. The control they give must stay.",
  "Less manual forwarding. Every adjustment has a named approver and a record for the auditor.",
  "NNWW must set approval amounts. Build D9 only if the standard approval is not enough.", "BPD-03, BPD-04"),
 ("Tasks and Agent Inbox", IN, "Promised callbacks are kept",
  "Callback, follow-up and document-check tasks with reminders. A personal list of assigned cases, orders and tasks. Appointments for office meetings only.",
  "Field appointments and crew planning.",
  "A promise made on the phone needs a date and an owner.",
  "Each employee starts the day with one list. Overdue callbacks are visible.",
  "Agree task types, and who uses the Agent Inbox.", "BPD-03"),
 ("Business alerts", IN, "Warn the agent before a mistake happens",
  "Eight alerts from S/4HANA: critical need, disconnection pending, bankruptcy, active arrangement, certified funds only, repeated estimated reads, lead or galvanised line, overdue backflow test. Also alerts from Service Cloud itself, such as an open complaint.",
  "Alerts are not copied from CRM. They are worked out live from current data.",
  "Some customers must not be pressed for payment or disconnected. The agent has to know at once.",
  "Helps protect vulnerable customers and lowers legal and safety risk. Less reading through notes.",
  "Build G12 in S/4HANA. It must be fast, because it runs each time the customer is opened.", "BPD-03"),
 ("Forms", LIM, "Complete information at the first contact",
  "Structured intake for water quality, leak adjustment, backflow and main-break cases.",
  "Personal data in forms. Bills and letters. Online forms on the portal.",
  "Technical cases need the same facts each time: symptom, location, time, sample.",
  "Fewer calls back for missing details. The data can be reported for regulatory work.",
  "Agree the final list of forms and questions.", "BPD-07"),
 ("Notes and attachments", IN, "Evidence stays with the case",
  "Note types for customer statement, internal note, resolution, field note and regulatory note. Note templates. Documents such as a lease, photo or court order.",
  "Service Cloud is not the City archive. Laserfiche keeps that role and can be linked.",
  "Moves, adjustments and regulatory cases need proof that can be found later.",
  "Auditors and colleagues find the reason and the evidence in one place.",
  "Agree retention rules with the City records team.", "BPD-03"),
]),
("Field work", [
 ("Service orders", IN, "Order field work once and see its status",
  "Eight order types on request: leak, pressure, turn-on or off, meter test, meter size change, water-quality visit, new connection, hydrant meter. Sent to S/4HANA, carried out in Clevest, status returned.",
  "Orders created by the system, such as move, dunning and AMI orders, stay in S/4HANA. Crew planning stays in Clevest.",
  "Agents need to request a visit and tell the customer when it will happen. A cancelled order must also leave the technician's queue.",
  "No retyping. The agent can answer “when are you coming?” from the same screen. Chargeable work can be billed from the order.",
  "SAP must switch the function on. S/4HANA Service must be configured and its licence confirmed. Clevest must accept the new orders.", "BPD-06"),
 ("Products", LIM, "Needed only as lines on a service order",
  "Service products from S/4HANA, such as leak investigation or meter test.",
  "A sales catalogue. Prices are maintained in S/4HANA only.",
  "A service order needs an item that says what is to be done.",
  "The same service has the same name and price rule in both systems.",
  "Agree the product list, and which services are chargeable.", "BPD-06"),
]),
("Knowledge, AI and reporting", [
 ("Knowledge base and library", DEC, "The same answer from every agent",
  "Library for rate schedules, policies and forms. A knowledge panel beside the case; its content source is still open.",
  "Customer-facing FAQ on the portal.",
  "Rules on leaks, deposits and disconnection are detailed, and new agents need support.",
  "Easier training for new agents, more consistent answers and fewer questions to supervisors.",
  "Decide where the agent content lives. The library is the fallback for go-live; its search covers file names only.", "BPD-03"),
 ("Artificial intelligence", LIM, "Less reading and writing, with the agent in control",
  "Go-live: case summary, e-mail draft, account summary, duplicate check, consumption summary, reading case data from e-mails. About six months later: suggested category and similar cases.",
  "Joule and the CX AI Toolkit. AI decisions without a person.",
  "Agents spend time reading history and writing answers. The trained functions need NNWW's own cases first: for suggested categories at least 1,000 cases, and 500 per category.",
  "Quicker handover between teams and more consistent replies. Agents check each text before it is sent.",
  "AI Units are consumed with each use. Personal data must be removed before the text goes to the AI. Confirm the number of AI Units.", "BPD-03"),
 ("Analytics", IN, "Supervisors manage with current figures",
  "Reports on case volume, due dates, agent work, escalations and repeat contacts. Figures on the home page.",
  "Billing and financial reports stay in S/4HANA. Phone figures stay in Zoom. Old BW reports are not rebuilt one for one.",
  "BW 7.4 and the CRM reports retire, and the RFP asks for better analytics.",
  "Supervisors see the backlog and late cases and can move work between teams.",
  "Decide between SAP Analytics Cloud and Power BI for combined management dashboards.", "BPD-03"),
 ("Mobile app", LIM, "Approvals do not wait for the office",
  "Optional for supervisors: approvals, escalations and case look-up.",
  "Agents and back office use the desktop. Field crews use Clevest.",
  "Approvals and urgent cases should not stop when a supervisor is away from the desk.",
  "Faster approval of adjustments and quicker reaction to escalations.",
  "Decide on devices, and whether the auditor accepts approval by phone.", "BPD-03"),
]),
("Foundation", [
 ("Integration with S/4HANA", IN, "S/4HANA stays the master; Service Cloud shows it live",
  "SAP-delivered content on Integration Suite for customers, accounts, premises, moves, billing, payments and service orders.",
  "Portal, IVR and payment interfaces connect to S/4HANA. Extra custom flows need explicit agreement under the SOW.",
  "Copying billing data would create a second version of the truth. Standard content is maintained by SAP.",
  "Agents see current balances. NNWW has less interface code of its own to maintain.",
  "Integration Suite is no longer a named line on the Bill of Materials. Confirm that the BTP credits cover it.", "All"),
 ("Extensibility", LIM, "Fit NNWW's needs without changing SAP's core",
  "About 15 own case fields, page layouts per role, checks, and links to other systems.",
  "Rebuilding the CRM custom code. All 42 CRM 7.0 objects retire.",
  "The RFP asks for a clean core and little customisation.",
  "SAP updates cause less rework. Many changes can be made by a trained administrator.",
  "SAP must switch on custom logic. Request it early.", "All"),
 ("Users, roles and data protection", IN, "People see only what their job needs",
  "Roles for agent, supervisor, billing, collections, metering, field and administrator. City single sign-on. Change logs and data privacy functions.",
  "Roles for S/4HANA itself. The separation-of-duties check is manual.",
  "NNWW holds bank, medical and identity data. The RFP requires least privilege.",
  "Sensitive notes and actions are restricted. NNWW can show who changed what.",
  "Confirm that 50 users cover agents, supervisors and back office.", "All"),
 ("Letters and output", LIM, "One source for official letters",
  "E-mail templates in Service Cloud. An optional one-click letter request from a case.",
  "Bills, notices and letters are produced by S/4HANA and printed by Datamatx.",
  "NNWW sends 156,987 correspondence documents a year. Two letter systems would give two versions.",
  "One set of approved texts. Letters produced in S/4HANA show in the correspondence history.",
  "Build D3 (letters and 11 forms) in S/4HANA. D7 (letter request) is optional.", "BPD-08"),
 ("Data import and migration", IN, "Agents do not start with an empty history",
  "Customers, accounts and premises by replication from S/4HANA. 24 months of contact history by import. Open follow-ups are closed or entered again as cases.",
  "Older history goes to a read-only archive. CRM alerts are not migrated.",
  "Customers refer to earlier contacts. Moving everything would also move old errors.",
  "Agents can see recent contacts from the first day.",
  "Data clean-up in S/4HANA and successful cutover rehearsals.", "BPD-01, BPD-03"),
]),
]
NOT_USED = [
 ("Registered products, installed base, functional locations, installation points", "Not used", "Meters, premises and installations are already held in S/4HANA. A second copy would have to be kept in step.", "Only if NNWW adopts S/4HANA Service with warranties"),
 ("Service quotes", "Phase 2", "Quotes for new connections are prepared in S/4HANA and Engineering.", "If NNWW wants to present and accept quotes in Service Cloud"),
 ("Business documents (AI reading of attachments)", "Phase 2", "The extraction is a beta function and SAP does not support personal data in it.", "When SAP releases it; pilot with commercial payment advices"),
 ("Sales: leads, opportunities, quotes, campaigns", "Not used", "Not licensed. No sales process was found in the CRM inventory.", "Confirm that CRM Marketing and Sales are not used today"),
 ("Territories and visits", "Not used", "They support sales teams. NNWW routes work by service team, and field visits run as service orders.", "No trigger expected"),
 ("Service, sales and subscription contracts; warranties; maintenance plans", "Not used", "Water service is governed by utility contracts and City rates in S/4HANA.", "No trigger expected"),
 ("Surveys module", "Not used", "It is made for internal sales questionnaires, not for customer satisfaction.", "Customer feedback uses the case feedback step with a survey tool"),
 ("Customer returns, promotions, financial services", "Not used", "Functions for other industries.", "No trigger expected"),
 ("Microsoft Teams and LinkedIn links", "Not used", "No requirement.", "If agents need to ask experts from a case"),
 ("Joule and SAP CX AI Toolkit", "Not used", "Not licensed and not needed for go-live.", "After hypercare, with a business case"),
]

D = BrandedDoc("Newport News Waterworks  |  SAP Service Cloud V2 Component Scope and Rationale", "v1.0  |  14 December 2026  |  Draft for review")
doc = D.doc
ALL = [(g, c) for g, cs in G for c in cs]
cnt = {s: sum(1 for _, c in ALL if c[1] == s) for s in (IN, LIM, DEC)}


def status_cell(cell, s):
    pr = cell._tc.get_or_add_tcPr()
    for e in pr.findall(qn("w:shd")):
        pr.remove(e)
    D.shade(cell, FILL[s]); cell.paragraphs[0].runs[0].bold = True


D.title("SAP Service Cloud V2: Component Scope and Rationale", "What each component covers, and why it helps Newport News Waterworks", "Replacement of SAP CRM 7.0  |  Draft for review in the workshops")

D.h("1. Summary")
D.body(f"NNWW needs {len(ALL)} components of Service Cloud V2 and its Utilities add-on. {cnt[IN]} are fully in scope, {cnt[LIM]} are used in a limited way, and {cnt[DEC]} wait for an NNWW decision. A further {len(NOT_USED)} groups of functions are left out on purpose or moved to Phase 2.")
D.body("The components were chosen with three rules:")
D.bullet("A component is in scope only if an NNWW process needs it.", "Need first.")
D.bullet("S/4HANA stays the master for customers, meters, bills and payments. Service Cloud shows this data and starts actions; it does not keep a second copy of billing.", "One master.")
D.bullet("SAP standard comes first, then configuration. A custom build is the last choice.", "Standard first.")
D.h("The main gains for NNWW", 2)
D.table(["NNWW need", "Fact", "Components that help most"], [
 ("Answer callers faster", "114,852 account-inquiry calls a year", "Phone, Agent Desktop, contract account view, knowledge base"),
 ("Explain and correct bills", "About 1.17 million bills a year", "Billing view, consumption view, case management, approvals"),
 ("Complete follow-up work", "CRM records contacts, not a full case with owner and due date", "Case management, service levels, routing, tasks"),
 ("Protect customers at risk", "Critical need, bankruptcy, disconnection pending", "Business alerts, collections view, roles"),
 ("Show evidence to regulators", "35,031 backflow letters and 24,230 lead and copper rule (LCRR) communications a year", "Forms, notes and attachments, service levels, analytics"),
 ("Give a field visit status", "Field work runs in Clevest, outside Service Cloud", "Service orders, routing and automation"),
 ("Reduce own code", "42 CRM 7.0 custom objects", "Integration, extensibility"),
], (1.7, 2.5, 2.8), size=8.5)
D.body("The volumes come from the RFP and its Attachment A. This document does not state savings in percent or money, because no baseline has been measured yet. Section 5 lists what to measure.")

D.page_break(); D.h("2. Scope at a glance")
for s, txt in ((IN, "used at go-live."), (LIM, "used at go-live for a defined part only."), (DEC, "recommended, but NNWW must decide first.")):
    D.bullet(txt, s + ":")
rows = [(i, g.replace(" (Utilities add-on)", ""), c[0], c[1], c[2]) for i, (g, c) in enumerate(ALL, 1)]
t = D.table(["No.", "Group", "Component", "Scope", "Main reason"], rows, (0.4, 1.35, 1.85, 0.95, 2.45), size=8)
for r, (g, c) in zip(t.rows[1:], ALL):
    status_cell(r.cells[3], c[1])

D.page_break(); D.h("3. Components in detail")
D.body("BPD stands for Business Process Document, the workshop document in which the point is agreed. D1 to D9 and G10 to G12 are the entries in the NNWW Development Register.")
n = 0
for gi, (g, cs) in enumerate(G, 1):
    D.h(f"3.{gi} {g}", 2)
    for name, s, _, scope, out, why, helps, dep, bpd in cs:
        n += 1
        D.h(f"{n}. {name}", 3)
        t = doc.add_table(rows=0, cols=2); t.style = "Table Grid"; t.autofit = False; t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for k, v in (("Scope", s), ("What is included", scope), ("What is not included", out), ("Why NNWW needs it", why),
                     ("How it helps NNWW", helps), ("Depends on or open", dep), ("Agreed in", bpd)):
            cells = t.add_row().cells
            a = cells[0].paragraphs[0].add_run(k); a.bold = True; a.font.size = Pt(8.5)
            b = cells[1].paragraphs[0].add_run(v); b.font.size = Pt(8.5)
            D.shade(cells[0], "EEF6F0")
            if k == "Scope":
                status_cell(cells[1], s)
            if k == "How it helps NNWW":
                D.shade(cells[1], "F3FAF6"); a.font.color.rgb = RGBColor(0x0F, 0x51, 0x32)
            for cell, w in zip(cells, (1.5, 5.5)):
                cell.width = Inches(w); cell.paragraphs[0].paragraph_format.space_after = Pt(1)
        for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), (1.5, 5.5)):
            gc.set(qn("w:w"), str(int(w * 1440)))
        for r in list(t.rows)[:-1]:  # a component never splits over two pages
            for cell in r.cells:
                cell.paragraphs[0].paragraph_format.keep_with_next = True
        doc.add_paragraph().paragraph_format.space_after = Pt(0)

D.page_break(); D.h("4. Components left out, and why")
t = D.table(["Component", "Scope", "Reason", "When to look again"], NOT_USED, (2.0, 0.8, 2.4, 1.8), size=8.5)
for r, x in zip(t.rows[1:], NOT_USED):
    status_cell(r.cells[1], x[1])

D.h("5. How to prove the benefit")
D.body("Measure each figure in CRM 7.0 and the phone system before go-live, then again three and six months after. NNWW sets the targets.")
D.table(["Measure", "Where the baseline comes from", "Component"], [
 ("Average handling time per call", "Phone system reports", "Agent Desktop, phone"),
 ("Questions solved in the first contact", "Sample of calls; CRM contact records", "Billing view, knowledge base"),
 ("Cases finished by the due date", "No comparable figure expected in CRM; start at go-live", "Service levels, routing"),
 ("Customers who contact NNWW again within 30 days", "CRM contact records", "Case management, analytics"),
 ("New duplicate customers per month", "Business partner check in ECC", "Duplicate check"),
 ("Moves corrected or reversed", "ECC move documents", "Move process"),
 ("Calls asking for a field visit status", "CRM contact reasons or a call sample", "Service orders"),
 ("Adjustments without a recorded approver", "Sample taken by the auditor", "Approvals"),
], (2.7, 2.5, 1.8), size=8.5)

D.h("6. Decisions needed from NNWW")
D.table(["No.", "Decision", "Why it matters", "Proposed owner"], [
 (1, "Confirm service orders in Service Cloud, the S/4HANA Service licence and the Clevest test", "The field work design depends on all three", "Field Services, IT, SAP"),
 (2, "Confirm the number of users against the 50 licences", "Billing and collections staff who work cases also need a user", "Customer Service, SAP"),
 (3, "Confirm BTP credits for Integration Suite", "Without it there is no link to S/4HANA", "IT, SAP"),
 (4, "Agree the custom integrations: D4, D5 and D8, and the optional D6, D7, D9 and G11", "The SOW excludes custom integration unless it is agreed", "Project sponsor"),
 (5, "Confirm how sewer and solid-waste services appear in moves", "The standard move steps show only certain service types", "Billing, SAP"),
 (6, "Choose the source for agent knowledge", "Decides between a knowledge base and the library", "Customer Service"),
 (7, "Decide on web chat at go-live", "Needs licence, connector and staffing", "Customer Service, IT"),
 (8, "Set approval amounts and service level targets", "Needed to configure approvals and due dates", "Billing, Customer Service"),
 (9, "Confirm the number of AI Units", "The latest Bill of Materials shows 50; the earlier one showed 75 blocks of 100", "IT, SAP"),
], (0.4, 2.8, 2.5, 1.3), size=8.5)

D.h("7. Sources")
for x in ("NNWW SCv2 Functional Scope by Model v1.2 and Solution Design v1.2",
          "Service Cloud V2 Configuration Guide v1.4 and Solution Document v1.2",
          "NNWW SCv2 Development Register v1.0 and BPD Catalogue v1.5",
          "SAP Bill of Materials Analysis v1.1 (latest extract, term 31 March 2026 to 31 March 2027)",
          "RFP #26-2778-1108 with Attachment A, and the Statement of Work"):
    D.bullet(x)
D.body("Where these sources differ, this document uses the detailed design. One case matters: the settings overview in the Configuration Guide still lists Service Orders as a decision, while its detailed chapter and the Functional Scope list them as in scope. Decision 1 closes this point.")

for t in doc.tables:
    for r in t.rows:
        r._tr.get_or_add_trPr().insert(0, OxmlElement("w:cantSplit"))
    if len(t.columns) > 2:
        for r in list(t.rows)[:2]:
            for c in r.cells:
                for q in c.paragraphs:
                    q.paragraph_format.keep_with_next = True
D.save(OUT)
print(OUT, len(ALL), cnt, len(NOT_USED))
