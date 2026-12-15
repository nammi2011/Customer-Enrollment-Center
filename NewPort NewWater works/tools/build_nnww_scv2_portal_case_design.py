# -*- coding: utf-8 -*-
"""NNWW SCv2 - Portal contract requests with Case Management: design document v1.0.

Combines the SEW Portal APIs designs (FS v0.1 / TDD v1.0), D4 FDD/TDD v1.1, Case Management and Extensibility Design v1.2,
Configuration Guide v1.4, BPD 02 v0.2 and Integration Design v1.0. New item proposed here: G15 (not on the master list yet).
Usage: python build_nnww_scv2_portal_case_design.py
"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from docx.oxml import OxmlElement
from docx.shared import Pt
from nnww_docx_style import BrandedDoc
import nnww_scv2_portal_case_figures as F

SC = os.path.join(os.path.dirname(HERE), "Solution Design", "Service Cloud")
OUT = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Portal_Contract_Requests_with_Case_Management_Design_v1.0.docx")
fig = F.build(os.path.join(SC, "figures", "portal_case"))

D = BrandedDoc("NNWW  |  Portal Contract Requests with Case Management  |  v1.0 draft", "Nammiai  |  Draft for review")
T, B, P = D.table, D.bullet, D.body
D.title("Portal Contract Requests with Case Management", "Move-in, move-out, transfer and contract changes started by the customer on the portal",
        "Newport News Waterworks – CRM 7.0 replacement with SAP Service Cloud V2 and SAP S/4HANA 2025 Utilities")
T(["Item", "Detail"], [
    ("Status", "Draft v1.0 for review by Customer Service, IT and SEW"),
    ("Covers", "Functional design, case setup, interface, field mapping, error handling, test cases and decisions"),
    ("Processes", "4.1 move-in, 4.2 move-out, 4.3 transfer, 4.4 change or cancel a move, 4.8 rate category change, 9.2 portal self-service, 10.2 new connection"),
    ("Builds used", "D1 (move rules), D4 (S/4HANA events to cases), G15 (proposed here: portal request to case)"),
    ("Values in [brackets]", "To be confirmed by NNWW or SEW"),
], (1.5, 5.5), size=9)
T(["Version", "Change", "Date", "Author"], [("1.0", "First version. Extends the SEW Portal APIs design (functional v0.1, technical v1.0) to any portal and adds the review path with cases", "15 December 2026", "Nammiai")], (0.7, 4.1, 1.2, 1.0), size=8.5)

D.h("1. Summary")
P("Customers can start, stop, move or change their utility contract on the portal. Most requests should finish without staff. Some need a person to check a document, approve an exception or fix a problem. For those, a case in Service Cloud V2 gives the request an owner, a due date and a history.")
P("S/4HANA stays the owner of the contract. The case tracks the work around it. Closing a case never changes a contract by itself.", "Main principle.")
T(["Path", "When", "What happens", "Position"], [
    ("1. Automatic", "All S/4HANA rules pass", "S/4HANA creates or changes the contract. No case", "Already designed for SEW"),
    ("2. Review first", "A document, an approval or a decision is needed", "A case opens before anything changes in S/4HANA", "New: G15, needs agreement"),
    ("3. Failed", "The check passed, but S/4HANA could not complete the request", "A case opens with the error and an agent corrects it", "Already designed: D4"),
], (1.1, 2.2, 2.4, 1.3), size=8.5)
P("Approve path 2 as a change request, and use the e-mail option in section 9 if it is not approved in time.", "Recommendation.")
P("Five decisions are needed before the build (section 11). The two that matter most: which requests may finish without staff, and whether the custom integration is agreed. The Statement of Work excludes custom integrations unless they are explicitly agreed.", "What we need.")

D.h("2. Scope")
T(["In scope", "Not in scope"], [
    ("Requests from the SEW portal or another portal that uses the same interface", "Portal screens and customer login. These belong to the portal supplier"),
    ("Move-in, move-out, transfer, change or cancel a move date", "Payments and card data"),
    ("Rate category change, name change, new connection, deposit waiver with a move", "Budget billing. It stays in the SEW Portal APIs design and does not need a case"),
    ("Cases ZMOV, ZACC and ZNSV, with status back to the portal", "Commercial contracts negotiated outside the standard rates"),
], (3.5, 3.5), size=8.5)
P("In this document, \"contract\" means the utility service contract in S/4HANA for water, sewer or solid waste at a premise.")

D.h("3. How a Request Is Handled")
D.figure(fig["paths"], "Figure 1 – Three paths for a portal request", 6.85)
P("Every move request first runs as a dry run in S/4HANA. A dry run checks the request and saves nothing. Rate changes, name changes, new connections and requests from unknown persons always need a person, so they go directly to path 2. The rules are the same ones the agents use (D1), so the portal and the contact centre give the same answer. The portal and Integration Suite do not hold their own business rules.")
D.h("3.1 Which request uses which path", 2)
T(["Customer request", "Path", "Case type and category", "Why a person is needed"], [
    ("Move-in, move-out or transfer, normal", "1", "None", "–"),
    ("Change or cancel a future move", "1", "None", "–"),
    ("Change a move that is already billed or has field work under way", "2", "ZMOV / CA_MOV_DATE (new)", "Bills or field orders must be corrected"),
    ("Move date too far in the past", "2", "ZMOV / CA_MOV_IN or _OUT", "Approval by the back-office lead"),
    ("Another customer is still active at the address", "2", "ZMOV / CA_MOV_IN", "Proof of tenancy or ownership"),
    ("Landlord, owner, hydrant or bankruptcy move", "2", "ZMOV / CA_MOV_IN or _OUT", "Handled in S/4HANA from the case"),
    ("Account holder has died", "2", "ZMOV / CA_MOV_OUT", "Legal document, sensitive contact"),
    ("Deposit waiver asked for with a move", "2", "ZMOV, deposit waiver", "Approval by the credit supervisor"),
    ("Rate category change", "2", "ZMOV / CA_MOV_RATE (new)", "Eligibility check"),
    ("Name change", "2", "ZACC / CA_ACC_NAME", "Proof of the new name"),
    ("New connection, meter size change, temporary meter", "2", "ZNSV / MF_NSV", "Engineering review"),
    ("Any move that passed the check but was not completed", "3", "ZMOV", "Error in S/4HANA"),
], (2.5, 0.5, 1.9, 2.1), size=8)
P("Rate category change starts on path 2 for all customers. Simple cases can move to path 1 later, once the eligibility rules are proven.")
D.h("3.2 New customers", 2)
P("A person who has never been a customer has no business partner number. Customer records are created in S/4HANA, not by the portal channel in Service Cloud V2. Until the client decides otherwise (decision 3), a move-in from an unknown person uses path 2. The case holds the name and contact data, the agent checks for an existing record and creates the customer during the guided move-in.")

D.h("4. Review Path Step by Step")
D.figure(fig["flow"], "Figure 2 – Path 2, from the request to the result", 6.85)
T(["#", "Who", "Step", "Result"], [
    ("1", "Customer", "Enters the request on the portal and adds documents", "Request sent with a unique portal request number"),
    ("2", "Integration Suite", "Checks the format and whether the number was already received", "A repeated request gets the first answer again"),
    ("3", "S/4HANA", "Runs the dry run. Only for moves; other requests go directly to step 4", "Result: done, review needed, or not possible, with a reason code"),
    ("4", "Integration Suite", "Creates the case and adds the documents", "One case per portal request number"),
    ("5", "Portal", "Shows the request number and \"In review\"", "Customer knows the request arrived"),
    ("6", "Service Cloud V2", "Sends the case to the right team and starts the service level", "Case in the team queue"),
    ("7", "Agent", "Follows the steps in the case: identity, documents, open balance, active occupant", "Ready, or something is missing"),
    ("8", "Customer", "Adds the missing document or answers the question, only if asked", "Case returns to the agent"),
    ("9", "Supervisor", "Approves or declines, only if the case type needs it", "Decision stored on the case"),
    ("10", "Agent", "Starts the guided move or the rate change from the case", "Second check in S/4HANA, then save"),
    ("11", "S/4HANA", "Creates or changes the contract", "Contract and move document numbers"),
    ("12", "Agent, then Integration Suite", "Agent records the numbers, sets the result and completes the case. The portal reads the status", "Status ready for the portal"),
    ("13", "Customer", "Sees the result on the portal and receives an e-mail", "Request finished"),
], (0.35, 1.25, 3.2, 2.2), size=8)
P("Landlord, hydrant and bankruptcy moves are not done in the guided move. The agent opens the S/4HANA app from the case, and the case waits in status Z1 Pending Back Office.")

D.h("5. Case Setup")
P("No new case type is needed. The design uses three of the 16 existing types and adds two categories. Categories can only be assigned while a case type is in draft, so they must be agreed before ZMOV is activated.")
D.h("5.1 Case types", 2)
T(["Case type", "Steps in the case", "Team (routing rule)", "Service level"], [
    ("ZMOV Move request exception", "1 Review the reason and documents; 2 Approve if needed; 3 Start the move or rate change; 4 Confirm to the customer", "Customer Service Center (rule 11). Proposed new rule: CA_MOV_RATE to Billing", "SL-STD"),
    ("ZACC Account maintenance", "1 Check the proof; 2 Update the customer record; 3 Confirm", "Customer Service Center (rule 11)", "SL-STD"),
    ("ZNSV New service", "1 Check size and plans; 2 Engineering review; 3 Create the service order; 4 Confirm", "Engineering / New Service (rule 6)", "SL-FLD"),
], (1.5, 2.8, 1.8, 0.9), size=8)
P("SL-STD is proposed as first response in 1 business day and solution in 5 business days. A move-in with a near start date needs more speed. Proposal: priority Urgent when the requested date is 2 business days away or less [confirm].")
D.h("5.2 Configuration to add", 2)
T(["Area", "What to add"], [
    ("Case source", "Value \"Portal\", so that portal requests can be counted and routed"),
    ("Categories", "CA_MOV_DATE change or cancel a move; CA_MOV_RATE rate category change"),
    ("Case fields", "The new fields in section 6.3. Contract account, premise and installation are already planned"),
    ("Documents", "ZOWN (ownership or tenancy proof) and ZLEG (legal document), both already planned. Step \"Check documents\" must be done before \"Start the move\""),
    ("Approvals", "Deposit waiver (credit supervisor) and backdated move (back-office lead) are already planned. Rate change approval is new, approver to decide"),
    ("E-mail templates", "Request received; information needed; completed; not approved. Reuse the planned templates where they fit"),
    ("Autoflow", "Set 04 Customer Action: send the e-mail \"information needed\". New document or reply: notify the agent. Service level missed: notify the supervisor"),
    ("Work list", "\"Portal requests\" sorted by requested date, for the Customer Service Center"),
    ("Roles", "One technical user for G15 only: create and update the cases it created, add documents, read status"),
], (1.3, 5.7), size=8.5)
D.h("5.3 Status shown on the portal", 2)
D.figure(fig["status"], "Figure 3 – Request status on the portal and the case status behind it", 6.85)
T(["Portal text", "Case status", "Meaning for the customer"], [
    ("Received", "01 Open", "We have your request"),
    ("In review", "02 In Process, Z1 Pending Back Office, Z2 Field Order Created, Z3 Pending Approval", "We are working on it. No action needed"),
    ("We need something from you", "04 Customer Action", "Please add a document or answer a question"),
    ("Completed", "05 Completed, result Approved", "The contract is created or changed"),
    ("Not approved", "05 Completed, result Declined", "The reason and how to contact us"),
    ("Cancelled", "05 Completed, result Withdrawn (or Z8 if that status is approved)", "The request was withdrawn or was a duplicate"),
], (1.7, 3.0, 2.3), size=8.5)
P("The portal shows only these texts. Internal status names, notes and approval comments are never sent to the portal.")

D.h("6. Interface Design")
P("API Management gives each portal its own login and limits. Integration Suite passes the request to S/4HANA and, for path 2, to Service Cloud V2. A second portal can be added with a new login and without a new design.")
D.h("6.1 Operations", 2)
T(["Operation", "Use", "Backend", "Position"], [
    ("POST /portal/v1/moves/move-in, /move-out, /transfer", "Start, stop or move service", "isu_c4c_v2_move; isu_c4c_v2_move_transfer_sec for the deposit", "Designed for SEW under /sew/v1"),
    ("POST /portal/v1/moves/{moveId}/change", "Change or cancel a move", "S/4HANA move change service [confirm]", "New"),
    ("POST /portal/v1/contracts/{id}/rate-change", "Rate category change", "Case only in phase 1", "New, G15"),
    ("POST /portal/v1/requests", "Name change, new connection, other review requests", "Case only", "New, G15"),
    ("POST /portal/v1/requests/{requestId}/documents", "Add a document or reply", "Service Cloud V2 case", "New, G15"),
    ("GET /portal/v1/requests/{requestId}", "Read the status", "Service Cloud V2 case; path 1 from the stored answer", "New, G15"),
], (2.5, 1.5, 1.9, 1.1), size=8)
P("The portal asks for the status when the customer opens the page. Service Cloud V2 does not need to send events, so the decision on outgoing events (Integration Design, IN-14) does not block this design.")
P("Two points must be confirmed with SAP: that a portal may call the S/4HANA move services delivered for Service Cloud V2, and that the case and document interfaces support this use in the tenant release.", "To confirm.")
D.h("6.2 Answers to the portal", 2)
T(["Answer", "When", "Portal message", "Case"], [
    ("201 Created", "Path 1 finished", "Done, with the confirmation number", "No"),
    ("202 Accepted", "Path 2, review needed", "We received your request and will review it", "Yes, G15"),
    ("400 Bad request", "A field is missing or has the wrong format", "Please correct the marked field", "No"),
    ("401 Unauthorized", "Portal login not valid", "Technical message, alert to support", "No"),
    ("422 Not processed", "Path 3, S/4HANA did not complete the request", "We are looking into your request", "Yes, D4"),
    ("503 Not available", "S/4HANA cannot be reached", "Please try again later. Nothing was saved", "No"),
], (1.3, 2.2, 2.6, 0.9), size=8.5)
P("The earlier SEW design returned 422 and opened a ZMOV case for every rule that did not pass. This design separates the two situations: a rule that needs a person returns 202, and only a real failure returns 422. If Service Cloud V2 is not available, the request waits in the queue and the portal still receives 202.", "Change from the SEW design.")
T(["S/4HANA reason code", "Path", "Case"], [
    ("BACKDATE_LIMIT", "2", "ZMOV with approval"), ("PREMISE_OCCUPIED", "2", "ZMOV, proof of tenancy"), ("DOC_REQUIRED (new)", "2", "Type and category from the request"),
    ("SPECIAL_MOVE (new): landlord, hydrant, bankruptcy, deceased", "2", "ZMOV, back office"), ("BILLED_PERIOD (new)", "2", "ZMOV / CA_MOV_DATE"),
    ("DEPOSIT_REQUIRED", "1, or 2 if a waiver is asked for", "ZMOV, deposit waiver"), ("NOT_ELIGIBLE", "None. The customer sees the reason and can ask for a review", "Only if a review is asked for"),
    ("TECH_ERROR", "3", "ZMOV through D4"),
], (3.2, 2.0, 1.8), size=8.5)
D.h("6.3 Field mapping", 2)
T(["Portal field", "Case field", "Rule", "Field"], [
    ("requestId", "Portal request number", "Unique. Used for the duplicate check and the status", "New"),
    ("portalId", "Source = Portal; portal name", "From the login, not from the message", "New value"),
    ("requestType", "Case type and category", "Value mapping, table in 3.1", "Standard"),
    ("customer.businessPartner", "Customer", "Found by the S/4HANA number. Empty for a new person", "Standard"),
    ("customer.firstName, lastName, email, phone", "First note of the case", "Only for a new person", "Standard"),
    ("contractAccount", "Contract account", "Direct", "Planned"),
    ("premiseId", "Premise", "Direct. Address text is resolved by the S/4HANA object search", "Planned"),
    ("contractId", "Utility contract number", "For change, transfer and move-out", "New"),
    ("requestedDate", "Requested date", "Local date. Used for priority and sorting", "New"),
    ("requestedRate", "Requested rate category", "Only for a rate change", "New"),
    ("forwardingAddress", "First note of the case", "Move-out only. Entered in S/4HANA by the guided move", "Standard"),
    ("comment", "Description", "Maximum length [confirm]", "Standard"),
    ("documents[]", "Attachments ZOWN, ZLEG", "PDF, JPG or PNG, up to 25 MB, virus check before storage", "Planned"),
    ("(S/4HANA) reason code and text", "Review reason", "From the dry run", "New"),
    ("(S/4HANA) move document, contract", "S/4HANA result number", "Entered when the case is completed", "New"),
    ("(Agent) result", "Request result", "Approved, Declined, Withdrawn. Mandatory before status 05", "New"),
], (1.9, 1.7, 2.6, 0.8), size=8)
P("Eight new fields are needed, including the portal name. The portal request number should be searchable, so that an agent finds the case when the customer calls. Service Cloud V2 allows 10 searchable custom fields per object.")
D.h("6.4 Example", 2)
P("Request for a move-in that needs a review (fictitious data), then the answer:")
for j in ('{ "requestId": "PRT-000123", "requestType": "MOVE_IN", "customer": { "businessPartner": "", "firstName": "Alex", "lastName": "Rivera", "email": "customer@example.com" }, "premiseId": "4000012345", "requestedDate": "2027-03-01", "services": ["WATER"], "documents": [ { "type": "LEASE", "name": "lease.pdf" } ] }',
          '202 Accepted   { "requestId": "PRT-000123", "status": "IN_REVIEW", "reason": "PREMISE_OCCUPIED", "message": "We received your request and will review it." }'):
    q = P(j); q.runs[0].font.name = "Consolas"; q.runs[0].font.size = Pt(8)
P("The reason code is for the portal supplier. The customer must not be told that another person is active at the address.")

D.h("7. Rules and Error Handling")
T(["ID", "Rule"], [
    ("R01", "For moves, the S/4HANA dry run decides the path. Other request types have the fixed path in 3.1"),
    ("R02", "Nothing is created or changed in S/4HANA before the case is approved and the agent starts the step"),
    ("R03", "One portal request number gives at most one move and one case. G15 and D4 both check the number before they create a case. D4 checks only the S/4HANA exception number today, so this is a small addition to D4"),
    ("R04", "A second request for the same premise and customer while a case is open is added to the open case as a note"),
    ("R05", "The agent's step runs the S/4HANA check again, because the situation can change while the case is open"),
    ("R06", "A case cannot be completed without a result. Result Approved also needs the S/4HANA number"),
    ("R07", "If the customer does not answer in status 04, one reminder is sent after [5] business days and the request is cancelled after [10] more"),
    ("R08", "The portal may only read requests of the logged-in customer. The portal supplier checks this, and the interface checks the customer number again"),
], (0.6, 6.4), size=8.5)
T(["Situation", "Handling"], [
    ("Same request sent twice", "The first answer is returned. No second case or move"),
    ("Service Cloud V2 not available", "Message waits in the queue and is retried. Alert after the last retry"),
    ("Customer not found in Service Cloud V2", "Case is created without a customer, with the S/4HANA number in the note, and an alert is sent. Usually a replication error"),
    ("Document refused (type, size or virus)", "Case is created without it, status 04, customer asked to send it again"),
    ("Agent's move fails in S/4HANA", "The case stays open. The agent sees the message and corrects the data or hands over to the back office (Z1)"),
    ("Routing does not run for cases created by the interface", "The interface sets the team. Already an open test for D4 (IN-03)"),
], (2.5, 4.5), size=8.5)

D.h("8. Security and Privacy")
for x in ("Each portal has its own login (OAuth 2.0), limits and address list. One portal can be blocked without affecting another.",
          "Connections are encrypted. Message logs hold numbers only, no names, addresses or documents.",
          "No card, bank or social security data is accepted in these requests. If an identity check is needed, the portal supplier confirms that it was done and sends only the result.",
          "Ownership and legal documents are visible to anyone who can open the case. NNWW must confirm that this is acceptable or limit these cases to the back office.",
          "The time documents are kept follows the City's records policy [confirm]."):
    B(x)

D.h("9. Build Work, Effort and Options")
P("G15 is a proposed number. It is not on the master development list (D1 to D9, G10 to G12) and is not approved. D1 and D4 are already on the list. D4 also needs agreement under the Statement of Work.")
T(["Part of G15", "Platform", "Person-days"], [
    ("Request to case: mapping, duplicate check, queue, answers", "Integration Suite, API Management", "5–7"),
    ("Status for the portal", "Integration Suite", "2–3"),
    ("Documents and replies to the case", "Integration Suite", "3–5"),
    ("Case fields, categories, steps, templates, work list", "Service Cloud V2 configuration", "3–4"),
    ("Total, build and unit test", "", "13–19"),
], (4.0, 2.0, 1.0), size=8.5)
P("This is our own indicative estimate (±30 %), made by comparison with D4, D5 and D7. It leaves out the portal supplier's work, the S/4HANA part of the portal interface, the new reason codes in D1, the extra check in D4, and integration and user testing.")
T(["Option", "What the client gets", "What is missing", "Development"], [
    ("A. Full review path (recommended)", "Case with all data and documents, status on the portal, no duplicates", "–", "G15"),
    ("B. E-mail from the portal", "The portal sends a structured e-mail to customerservice@ and the standard channel creates a case with the attachments", "No status on the portal. Agent sets the type, category and fields. Duplicates are possible. Limit of 8,000 outgoing e-mails in 24 hours applies to replies", "None in Service Cloud V2. Small change at the portal"),
    ("C. No review path", "Only paths 1 and 3. The portal tells the customer to call for other requests", "More calls. Request is not recorded", "None"),
], (1.4, 2.3, 2.2, 1.1), size=8)
P("Option B can be used at go-live and replaced by option A later. The case setup in section 5 stays the same.")

D.h("10. Test Cases")
T(["ID", "Scenario", "Expected result"], [
    ("TC-01", "Normal move-in, all rules pass", "201. Contract in S/4HANA. No case"),
    ("TC-02", "Normal move-out and transfer", "201. Documents in S/4HANA, deposit transferred. No case"),
    ("TC-03", "Move-in while another customer is active, lease attached", "202. One ZMOV with the document. Nothing created in S/4HANA. Portal message does not mention the other person"),
    ("TC-04", "Move-in dated past the limit", "202. ZMOV, approval by the back-office lead, then the move"),
    ("TC-05", "Deposit waiver declined", "Result Declined. No waiver in S/4HANA. Portal shows \"Not approved\""),
    ("TC-06", "Rate category change approved", "ZMOV / CA_MOV_RATE. New rate valid from the next unbilled period. Result number on the case"),
    ("TC-07", "Name change without proof", "ZACC, status 04. Portal shows \"We need something from you\" and the customer gets an e-mail"),
    ("TC-08", "Customer adds the missing document", "Document on the case, agent notified, status back to In Process"),
    ("TC-09", "New connection request", "ZNSV in the Engineering / New Service queue"),
    ("TC-10", "Same request number sent twice", "Same answer twice. One case"),
    ("TC-11", "Second request for the same premise while the case is open", "Note on the open case. No second case"),
    ("TC-12", "Check passes, S/4HANA then fails", "422. One ZMOV through D4. None through G15"),
    ("TC-13", "S/4HANA not available", "503. Nothing saved. No case"),
    ("TC-14", "Service Cloud V2 not available", "202. Case created after the system is back. One case only"),
    ("TC-15", "Customer reads the request of another customer", "Refused. No data shown"),
    ("TC-16", "Agent completes a case without a result", "Not possible. Message shown"),
    ("TC-17", "Unknown person asks for a move-in", "202. ZMOV without a customer. Agent creates the customer and the move"),
    ("TC-18", "Customer does not answer", "Reminder, then result Withdrawn and \"Cancelled\" on the portal"),
    ("TC-19", "Second portal with its own login", "Same results. Portal name correct on the case"),
], (0.7, 2.8, 3.5), size=8)

D.h("11. Decisions and Open Points")
T(["#", "Decision", "Recommendation", "Who"], [
    ("1", "Which requests may finish without staff?", "Table in 3.1. Rate changes start with a review", "Customer Service"),
    ("2", "Is the custom integration G15 agreed?", "Yes, as a change request. Option B until then", "Project sponsor"),
    ("3", "Can a new customer complete a move-in online?", "Review first at go-live", "Customer Service, Credit"),
    ("4", "Who approves rate changes, and which team handles them?", "Billing team, billing supervisor for exceptions", "Billing"),
    ("5", "How old may a move date be, and when is a request cancelled if the customer does not answer?", "Set with BPD 02. Reminder after 5 and cancel after 10 more business days", "Customer Service"),
], (0.3, 2.9, 2.5, 1.3), size=8.5)
T(["#", "Open point", "Who"], [
    ("1", "Can the portal upload documents and show a request status?", "SEW, or the other portal supplier"),
    ("2", "Which other portal is meant, and does it support the same interface?", "NNWW IT"),
    ("3", "Is a portal allowed to call the move services delivered for Service Cloud V2?", "SAP"),
    ("4", "Do the case and document interfaces support this use, and does routing run for these cases?", "Integration team, in the D4 prototype"),
    ("5", "How many portal requests are there per month, by type? No figure is available today", "NNWW, from the current portal"),
], (0.3, 4.7, 2.0), size=8.5)

D.h("12. Sources")
for x in ("SEW Portal APIs: functional specification v0.1 and technical design v1.0 (September 2026)",
          "D4 S/4HANA events to the timeline and cases: functional and technical design v1.1",
          "Case Management and Extensibility Design v1.2; Configuration Guide v1.4; Integration Design v1.0",
          "BPD 02 Move-In, Move-Out and Transfer v0.2; Solution Design v1.2; CRM Developments Inventory and Disposition v2.1",
          "Statement of Work; RFP #26-2778-1108, Attachment A (portal move-in, move-out, transfer and budget bill interfaces)"):
    B(x)

D.h("Sign-off")
T(["Role", "Name", "Date"], [("NNWW Customer Service", "[Name]", "[Date]"), ("NNWW IT", "[Name]", "[Date]"), ("Portal supplier", "[Name]", "[Date]"), ("Nammiai solution architect", "[Name]", "[Date]")], (3.0, 2.5, 1.5), size=8.5)

for t in D.doc.tables:
    for i, r in enumerate(t.rows):
        r._tr.get_or_add_trPr().insert(0, OxmlElement("w:cantSplit"))
        if i < 2 or (t._tbl is D.doc.tables[-1]._tbl and i < len(t.rows) - 1):
            for c in r.cells:
                for q in c.paragraphs:
                    q.paragraph_format.keep_with_next = True
for p in D.doc.paragraphs:  # keep a picture with its caption
    if p._p.xpath(".//w:drawing"):
        p.paragraph_format.keep_with_next = True
D.doc.core_properties.title = "Portal Contract Requests with Case Management"; D.doc.core_properties.author = "Nammiai"
D.save(OUT); print(OUT)
