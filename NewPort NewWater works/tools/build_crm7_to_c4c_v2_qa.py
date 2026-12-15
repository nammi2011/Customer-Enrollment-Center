# -*- coding: utf-8 -*-
"""CRM 7.0 to SAP Sales / Service Cloud V2 - questions and answers (client-neutral).

Text in [square brackets] is highlighted: facts only the author can supply. Never fill them with invented projects.
Usage: python build_crm7_to_c4c_v2_qa.py
"""
import os, re, sys, copy
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx.enum.text import WD_COLOR_INDEX
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "CRM7_to_C4C_V2_Questions_and_Answers_v1.2.docx")
D = BrandedDoc("SAP CRM 7.0 to SAP Sales and Service Cloud V2  |  Questions and Answers", "v1.2  |  15 December 2026")
D.title("From SAP CRM 7.0 to C4C V2", "Questions and answers", "Why customers move, what makes it hard, and migration experience")

D.h("Terms used")
D.body("V1 is SAP Cloud for Customer (C4C). V2 is SAP Sales Cloud and SAP Service Cloud Version 2. V2 is a separate product with its own data model, APIs and extension approach. CRM 7.0 cannot be upgraded to V1 or to V2 in place: both moves are new implementations with a data migration. SAP states the same for the step from V1 to V2 and requires a separate licence for V2. [3]")

D.h("Part A. The market view")
D.h("A1. Why do customers want to move to V2?", 2)
D.table(["Reason", "What it means for the customer"], [
    ("CRM 7.0 maintenance ends", "Mainstream maintenance ends on 31 December 2027. Optional extended maintenance runs to 31 December 2030 and costs two percentage points more on the maintenance basis. [1][2]"),
    ("S/4HANA programme", "CRM 7.0 is a separate system beside ECC. The move to S/4HANA forces a decision on it, and one programme can share testing, training and cutover."),
    ("SAP invests in V2", "SAP calls V2 its strategic platform with embedded AI, and will not add that AI to V1. [3] Customers leaving CRM 7.0 avoid a second migration by going straight to V2."),
    ("Less custom code", "Years of own ABAP, screens and middleware logic are replaced by standard functions, configuration and extensions outside the core."),
    ("Better agent work", "One workspace for customer, case, timeline, phone and e-mail, instead of many CRM screens and SAP GUI transactions."),
    ("Open integration", "API- and event-based integration with S/4HANA, contact centre, portal and analytics."),
    ("Lower running effort", "SAP runs and updates the software. The customer no longer operates a CRM system landscape and its upgrades."),
], (1.7, 5.3), size=8.5)

D.h("Which path to choose", 3)
D.table(["Path", "When it fits"], [
    ("CRM 7.0 to V2 (recommended)", "The normal case: one project, one training, one cutover, selected records move"),
    ("CRM 7.0 to V1 to V2", "Only if a strong interim reason justifies two projects, two trainings and two cutovers"),
    ("V1 to V2", "Customers already on V1. SAP's readiness and transfer tools help to move data, not own logic"),
    ("S/4HANA for Customer Management", "Compare it where agents mainly work in ERP transactions"),
    ("Phased rollout", "One queue or process at a time, if both systems can show the same customer context"),
], (2.2, 4.8), size=8.5)

D.h("A2. What are the challenges from CRM 7.0 to V2?", 2)
D.h("1. Technology", 3)
D.table(["Challenge", "Why it is hard", "What helps"], [
    ("No upgrade path", "SAP's transition tools take V1 as the source, not CRM 7.0. There is no conversion of CRM configuration or code.", "Plan a new implementation and select what really moves"),
    ("Custom code", "ABAP enhancements, PPF actions, workflows and Z fields do not run in V2.", "Inventory with usage data; decide per item: standard, configure, build or retire"),
    ("Data model", "One CRM business transaction can become a case, an activity, a lead or nothing. Dates, status history and document links can lose detail.", "Mapping rules per transaction type; limit the history; archive the rest"),
    ("Middleware", "CRM Middleware is replaced by Integration Suite and S/4HANA replication.", "Settle the owner of each data object and the ID mapping before any import"),
    ("Customer identity", "CRM, ECC and S/4HANA numbers for the same customer may conflict.", "Reconcile the numbers; set unclear matches aside and stop their loads"),
    ("Documents and access", "Attachments, links and long texts can lose their context or their access rights.", "Test that files open, for the right people only, also after CRM is switched off"),
    ("S/4HANA dependency", "Business partner conversion must be complete and clean before V2 is loaded.", "One joint plan; duplicates and addresses cleansed in the back end first"),
    ("Industry functions", "Utilities objects such as premise and contract account are not in SAP's Data Transfer Tool; they come by replication or file import. [5]", "Prove the industry add-on with real processes early"),
    ("Different checks", "SAP documents a case where a move-out stopped by an error in CRM or S/4HANA goes through in V2 without a message. [6]", "Test the negative cases, not only the successful ones"),
], (1.3, 3.2, 2.5), size=8)
D.h("2. Process", 3)
D.table(["Challenge", "Why it is hard", "What helps"], [
    ("Wish for the old process", "Teams ask to rebuild every CRM step, including workarounds.", "Fit-to-standard workshops; a gap needs a business owner and a reason"),
    ("Interaction or case", "CRM records every contact. In V2 only work that needs follow-up should be a case.", "Clear rules for when an agent opens a case"),
    ("Status, routing, service levels", "CRM status profiles and action profiles have no one-to-one equivalent.", "Redesign per case type with few statuses and measurable targets"),
    ("Old automation", "CRM actions and notifications must be redesigned, and imported records could trigger messages.", "Switch off customer messages during the load and test it"),
    ("Back-office exceptions", "A customer case and a billing exception (BPEM) can describe the same problem.", "Link the two and name one person who closes each"),
    ("Continuity", "The contact centre cannot stop during the cutover.", "A tested fallback, including how contacts are recorded meanwhile"),
    ("Who does what", "Some CRM functions move to S/4HANA, the portal or the contact centre.", "A process map showing the system for each step"),
    ("Reports", "Old key figures do not match the new objects.", "Agree the key figures and keep the last CRM values as a baseline"),
    ("Regular updates by SAP", "Processes and tests are no longer frozen for years.", "A small regression set and an owner for each release"),
], (1.3, 3.2, 2.5), size=8)
D.h("3. People", 3)
D.table(["Challenge", "Why it is hard", "What helps"], [
    ("Agents know CRM by heart", "Speed drops in the first weeks and call times rise.", "Training on real calls, floor support, extra capacity at go-live"),
    ("New skills", "The ABAP and CRM team needs configuration, APIs, Integration Suite and BTP skills.", "Training plan and pairing with the implementation team"),
    ("Scarce V2 experience", "Fewer consultants have finished V2 projects than CRM or V1 projects.", "Check references of the named people, not only of the company"),
    ("Lost knowledge", "Nobody remembers why old enhancements were built.", "Interview key users; use real transactions as evidence"),
    ("Acceptance", "“The old system could do this” is heard in every workshop.", "Key users in the design, regular demos, visible early wins"),
    ("Competing work", "The same experts are needed for S/4HANA and daily business.", "Agree and fund their time before the start"),
], (1.3, 3.2, 2.5), size=8)

D.h("A3. Why are not many customers on the way to V2 yet?", 2)
D.body("No published figures on the number of migrations were found, so these reasons are an assessment, based on product facts and project work.")
for a, b in (
    ("It is a new project, not an upgrade. ", "The business case must carry a full implementation and a separate V2 licence, also for customers who already have V1. [3]"),
    ("Savings are not certain. ", "Subscriptions, extension platform use, the archive and a period with two systems can offset them."),
    ("V1 customers feel no deadline. ", "No announced end of maintenance for V1 was found (status: September 2026, partner source; confirm with SAP). [4]"),
    ("CRM 7.0 customers have until 2027, or 2030 with extended maintenance. ", "Many decide on S/4HANA first and on CRM afterwards."),
    ("Function gaps. ", "V2 started with fewer functions than V1 or CRM 7.0. The list is shrinking, but customers with special industry processes wait until theirs is covered."),
    ("Investment in existing extensions. ", "V1 SDK solutions and CRM enhancements must be rebuilt outside the core."),
    ("There are alternatives. ", "CRM 7.0 customers also compare S/4HANA Service and products of other vendors."),
    ("Few references. ", "Cautious sectors, public utilities among them, want to see a comparable customer live first."),
): D.bullet(b, a)
D.body("Waiting also has a cost: the 2027 date puts many customers on the same consultants at the same time. Inventory, cleansing and the decision on history can start now and stay valid whatever product is chosen.", "Recommendation. ")

D.h("Part B. Migration experience")
D.body("Highlighted text in brackets is still open: only the person who did the project can fill it in. The V2 project described here is at the end of the design phase. Its data has not yet been migrated to production.", "Status. ")
D.h("B1. How did you migrate from CRM 7.0 to V1?", 2)
D.body("[Project, years, start and go-live. If there was no CRM 7.0 to V1 project, say so and lead with the V2 project below.]")
D.body("The usual way to V1, to confirm or correct against the real project:")
for x in ("Scope: decide per CRM transaction type whether it moves, stays in the back end or is archived.  [confirm]",
          "Master data: replicate accounts, contacts and products from ECC or CRM with the standard integration content.  [confirm]",
          "Transactions: load open tickets, leads, opportunities and activities by file template with the old number as external reference.  [confirm]",
          "Extensions: key-user fields and rules first, then SDK or mashups.  [confirm]",
          "Cutover: freeze CRM, load the delta, reconcile, go live; CRM stays read-only for a period.  [confirm]"): D.bullet(x)
D.body("A US municipal water utility moves directly from CRM 7.0 to Service Cloud V2, without V1, together with its S/4HANA conversion:", "Current project, CRM 7.0 to V2. ")
for a, b in (
    ("Replicate: ", "business partners, contract accounts and premises come from S/4HANA, not from CRM."),
    ("Import: ", "24 months of interaction history as completed phone calls, e-mails and tasks; open requests as cases. Original date, agent and CRM number are kept in own fields."),
    ("Read live: ", "bills, payments, meter readings and contracts stay in S/4HANA."),
    ("Archive: ", "older history and attachments go to a searchable archive."),
    ("Rehearse: ", "three mock loads, then one cutover weekend: CRM read-only on Friday evening, loads on Saturday, business check on Sunday, start on Monday."),
): D.bullet(b, a)

D.h("B2. Which challenges did the migration bring?", 2)
D.table(["Challenge", "Decision or lesson (V2 project)"], [
    ("History cannot be linked before customers exist in V2", "Prepare the history early, import it only after the ID mapping is complete"),
    ("The import sets its own creation date and user", "Keep the original date and agent in own fields, and use them in reports"),
    ("Attachments cannot be imported by file", "Archive them and link from the record"),
    ("One issue exists as several CRM tasks", "Merge them into one case with the follow-ups inside"),
    ("Old open tasks nobody works on", "Close them before cutover; move only real work"),
    ("Dependency on the S/4HANA conversion", "One common cutover plan with go / no-go points"),
    ("101 known CRM-dependent developments", "Reviewed one by one; 12 developments remain in the agreed design, some of them optional"),
], (2.9, 4.1), size=8.5)
D.h("If a load fails", 3)
for x in ("Wrong customer numbers: set the affected records aside, correct the mapping and validate again.",
          "Part of the history loaded: compare the record keys, then load only the missing ones.",
          "Open work or required history missing: hold the cutover and use the rehearsed fallback. The business owner approves any limited start."): D.bullet(x)
D.h("Proposed acceptance targets", 3)
D.body("Project targets to agree with operations, with the test population and the peak load. Times are the waiting time of the agent, met in 95 of 100 cases.")
D.table(["Test", "Target"], [
    ("Customer search", "2 seconds or less"),
    ("Screen pop, customer overview, bill display, history search, case creation", "3 seconds or less for each"),
    ("Agreed back-end steps", "5 seconds or less"),
    ("Critical customer mappings and open cases", "100% reconciled"),
    ("Critical end-to-end scenarios", "100% passed before calls are switched"),
], (4.4, 2.6), size=8.5)
D.body("[Challenges from your CRM 7.0 to V1 project: two or three real examples with the solution and the result.]")

D.h("B3. Was it called an upgrade or a reimplementation?", 2)
D.body("A reimplementation with selective data migration. Nothing of the CRM configuration, code or screens is converted. Calling it an upgrade leads to wrong budgets and to the expectation that everything will look and work as before.")
D.body("[How your customer named the V1 project in its contract or business case.]")

D.h("B4. What was your role?", 2)
D.table(["Item", "V2 project", "V1 project"], [
    ("Role", "[your official role]", "[your official role]"),
    ("Period", "[from – to]", "[from – to]"),
    ("Responsible for", "[for example: solution design, data migration design, integration design, workshops]", "[your responsibilities]"),
    ("Team", "[size, onshore / offshore, who you led]", "[size, who you led]"),
    ("Own result", "[one result you can prove]", "[one result you can prove]"),
], (1.3, 2.85, 2.85), size=8.5)

D.h("B5. Customer references", 2)
D.h("Own references", 3)
D.table(["Customer", "Type of reference", "Contact", "Approval"], [
    ("US municipal water utility (name on request)", "CRM 7.0 to Service Cloud V2, design complete, not live", "[name, role]", "[written approval to be named: yes / no]"),
    ("[customer 2]", "[products, live since]", "[name, role]", "[yes / no]"),
    ("[customer 3]", "[products, live since]", "[name, role]", "[yes / no]"),
], (2.1, 2.3, 1.1, 1.5), size=8.5)
D.body("Name a customer only with its written approval.")
D.h("Published examples of other companies", 3)
D.body("These show that comparable customers have replaced SAP CRM. They are not own projects.")
D.table(["Customer", "What was published", "What is not stated"], [
    ("Canadian electric utility (Capgemini)", "SAP CRM to SAP Service Cloud, with data migration, training and shutdown of the old CRM. Reported: faster response and lower maintenance cost. [7]", "Customer name, Service Cloud version, record numbers"),
    ("Tessenderlo Group, Belgium (Flexso, 2022)", "On-premise SAP CRM to SAP Sales Cloud for three business units, close to standard. Reported: easier to use and lower maintenance cost. [8]", "Sales Cloud version, record numbers"),
], (1.8, 3.5, 1.7), size=8.5)

D.h("B6. Industry sector", 2)
D.body("Utilities, public sector: water, sewer and related municipal services, with SAP for Utilities (IS-U) as the billing system. [Other sectors.]")

D.h("B7. Volume and size", 2)
D.table(["Measure", "V2 project (planning figures)", "V1 project"], [
    ("Customers to convert in S/4HANA", "About 357,000, including inactive ones", "[number]"),
    ("Service points", "About 130,000", "[number]"),
    ("Interaction history", "24 months, in the order of 230,000 records", "[number, period]"),
    ("Open requests", "To be measured; kept low by closing old ones first", "[number]"),
    ("Service Cloud users", "Up to 50", "[number]"),
    ("CRM-dependent developments", "101 reviewed, 12 remaining", "[number]"),
    ("Duration and effort", "[months, person-days]", "[months, person-days]"),
], (2.0, 3.0, 2.0), size=8.5)

D.h("Indicative duration", 3)
D.body("For a mid-sized utility with much WebIC customization, an indicative 9 to 15 months. This is a planning assumption, not a measured value; confirm it after discovery, above all if S/4HANA is introduced at the same time. Work packages overlap.")
D.table(["Work package", "Weeks", "Work package", "Weeks"], [
    ("Discovery and assessment", "4–6", "Integration testing", "6–8"),
    ("Fit-to-standard and design", "6–8", "User acceptance testing", "4–6"),
    ("Configuration and extensions", "12–20", "Training and readiness", "4–6"),
    ("Integration development", "12–20", "Cutover preparation", "2–4"),
    ("Migration preparation", "10–16", "Support after go-live", "4–8"),
], (2.6, 0.9, 2.6, 0.9), size=8.5)

D.h("B8. Scope: Sales and Service, and which objects", 2)
D.body("The V2 project covers Service only. Sales is shown for completeness, with the usual target of each object.")
D.table(["Area", "CRM 7.0 object", "V1", "V2", "In the V2 project"], [
    ("Both", "Business partner, contact, relationship", "Account, contact", "Account, individual customer, contact", "Yes, replicated from S/4HANA"),
    ("Both", "Organisation, employee, user", "Org unit, employee, user", "Org unit, employee, user", "Yes, loaded"),
    ("Both", "Activity, task, interaction record", "Phone call, e-mail, task", "Phone call, e-mail, task", "Yes, 24 months"),
    ("Service", "Service request, complaint", "Ticket", "Case", "Yes, open ones"),
    ("Service", "Installed base, product", "Installed base, registered product", "Installed base, registered product", "No; premise and service point instead"),
    ("Service", "Service order", "ERP order from the ticket", "S/4HANA order linked to the case", "Stays in S/4HANA"),
    ("Service", "Contract account, premise (utilities)", "Utilities integration", "Utilities add-on", "Yes, replicated"),
    ("Sales", "Lead", "Lead", "Lead", "Not in scope"),
    ("Sales", "Opportunity", "Opportunity", "Opportunity", "Not in scope"),
    ("Sales", "Quotation, order, contract", "Sales quote; order in ERP", "Sales quote; order in S/4HANA", "Not in scope"),
], (0.65, 1.75, 1.45, 1.75, 1.4), size=8)
D.body("A matching object in V2 does not prove that it can be imported. Check create and update for each object, with its child records and own fields.")
D.body("[Objects in scope of your V1 project, for Sales and for Service.]")

D.h("B9. From the IC WebClient to V1 or V2", 2)
D.body("“WebIC” is read here as the CRM Interaction Center WebClient. Its screens, components and business role settings cannot be converted. What can be translated is the task the agent performs on the screen.")
D.table(["IC WebClient", "V1", "V2", "Recommendation"], [
    ("Account identification", "Phone integration and customer search", "Screen pop and customer search in the agent desktop", "Agree search keys; test similar names and shared phone numbers"),
    ("Phone toolbar", "Phone integration of the vendor", "Phone integration of the vendor", "Ask the vendor for a delivered V2 connector before planning a build"),
    ("Interaction record and wrap-up", "Phone call, ticket", "Phone call activity; case only for follow-up", "Do not turn every contact into a case"),
    ("Agent inbox", "Ticket queues", "Case lists, teams and routing", "Design routing rules before the user interface"),
    ("Fact sheet", "Customer overview, mashups", "Customer view, timeline, live data cards", "Show what agents use in the first minute, nothing else"),
    ("Transaction launcher", "Mashups and links", "Live data, guided step or link", "Decide per link; always test that the right customer opens"),
    ("Alerts", "Mashup or rule", "Alerts supplied by the back end", "Limit the number and give each an action"),
    ("Scripts and knowledge search", "Knowledge base integration", "Knowledge base integration, guided steps", "Write articles anew; do not copy old scripts"),
    ("Business role and screen settings", "Business role, page layout", "Business role, page layout", "Start from standard; three to five roles are usually enough"),
    ("Z fields, component enhancements", "Key-user fields, SDK", "Key-user fields, extension on BTP", "Move a field only if it is filled and used"),
    ("Actions, workflows, rules", "Workflow rules", "Autoflow, external hooks, Integration Suite", "Rebuild the result, not the technique"),
], (1.45, 1.55, 1.85, 2.15), size=8)
D.h("Recommendations", 3)
for a, b in (
    ("Watch before you design. ", "Sit with agents for a day and note which screens, links and fields they really use."),
    ("Count usage. ", "Take the launcher links, Z fields and transaction types from the system, with how often they are used."),
    ("Decide per screen. ", "Use standard, simplify, rebuild, keep in the back end or retire. Name one owner and one test for each."),
    ("Prototype the hardest calls. ", "Use real agents and let them score the result, before the detailed design. See the list below."),
    ("Measure. ", "Record handling time and clicks in CRM now, so that the new desktop can be compared."),
    ("Go straight to V2. ", "For a customer still on CRM 7.0, a stop at V1 means two migrations."),
): D.bullet(b, a)
D.h("Calls to prototype", 3)
D.table(["Group", "Calls"], [
    ("Identification", "Incoming call, search by account number and by service address, including a shared phone number"),
    ("Billing and metering", "High bill from a caller with several premises, payment question, meter reading question, suspected leak"),
    ("Service changes", "Move-in, move-out, a blocked move, service order, disconnection or reconnection question"),
    ("Continuity", "Complaint that goes to the back office, search in old history, back end not available"),
], (1.6, 5.4), size=8.5)
D.body("In the high-bill call the agent must find the right premise, tell estimated from actual readings, open the right bill and see earlier contacts. If the back end is down, the agent still records one follow-up, without duplicates.")
D.body("[Your own IC WebClient experience: which roles and components you configured or replaced, and what you would do differently.]")

D.h("Next steps")
D.body("A CRM 7.0 customer can start these steps now. They stay useful whichever product is chosen. An assessment with a proof of concept takes about six to eight weeks.")
for a, b in (
    ("Inventory. ", "Transaction types, custom code, launcher links, interfaces and reports, each with usage and owner."),
    ("Clean the customer data. ", "Duplicates, addresses and numbers, before S/4HANA and V2 need them."),
    ("Decide on history. ", "How many months move, what is archived and who may see it."),
    ("Prove the hard calls. ", "Prototype the most frequent and the most difficult calls with agents."),
    ("Align with S/4HANA. ", "Which system goes live first, and when customer numbers become stable."),
): D.bullet(b, a)

D.h("Sources")
for x in (
    "[1] SAP Support: SAP Business Suite 7 and SAP S/4HANA maintenance strategy. support.sap.com/en/release-upgrade-maintenance/maintenance-information/maintenance-strategy/s4hana-business-suite7.html",
    "[2] SAP News, 7 October 2026: Beyond 2030, SAP Business Suite 7 and SAP NetWeaver. Confirms that the dates are unchanged.",
    "[3] SAP Knowledge Base Article 3731134: Transitioning to SAP C4C Version 2 with embedded AI capabilities.",
    "[4] Spadoom (SAP partner), What is different in SAP Service Cloud V2, updated 27 September 2026. spadoom.com/en/blog/sap-service-cloud-v2-whats-different",
    "[5] SAP Knowledge Base Article 3670358: Absence of utility-related objects in data transfer.",
    "[6] SAP Knowledge Base Article 3755860: Checks that run during move-out in CRM or S/4HANA do not run in Service Cloud V2.",
    "[7] Capgemini client story: Electric utility company improves customer service experiences with SAP CRM modernization. capgemini.com",
    "[8] Flexso, 31 May 2022: Tessenderlo Group, 5 benefits of moving to a cloud CRM. flexso.com/en/cases/benefits-cloud-crm-sap",
): D.body(x)
D.body("Answers without a source number are professional assessment or come from the V2 project's design documents. Durations, acceptance targets and calls to prototype come from the CRM 7.0 to C4C V2 utilities assessment and are planning assumptions.")

# highlight the open fields; source numbers such as [1] stay plain
def paras():
    yield from D.doc.paragraphs
    for t in D.doc.tables:
        for r in t.rows:
            for c in r.cells: yield from c.paragraphs
n = 0
for p in paras():
    for r in list(p.runs):
        parts = re.split(r"(\[[^\]\d][^\]]*\])", r.text)
        if len(parts) < 3: continue
        for part in parts:
            if not part: continue
            q = copy.deepcopy(r._r); r._r.addprevious(q)
            from docx.text.run import Run
            q = Run(q, p); q.text = part
            if part[0] == "[" and not part[1].isdigit(): q.font.highlight_color = WD_COLOR_INDEX.YELLOW; n += 1
        r._r.getparent().remove(r._r)
from docx.oxml import OxmlElement
for t in D.doc.tables:  # keep each table row on one page
    for r in t.rows: r._tr.get_or_add_trPr().insert(0, OxmlElement("w:cantSplit"))
    for r in list(t.rows)[:2]:  # header never stands alone at the end of a page
        for c in r.cells:
            for q in c.paragraphs: q.paragraph_format.keep_with_next = True
D.save(OUT); print(OUT, "open fields:", n)
