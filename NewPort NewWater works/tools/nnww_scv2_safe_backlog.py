# -*- coding: utf-8 -*-
"""NNWW SCv2 SAFe 6 backlog content: one Epic per consolidated BPD, one business Feature per chapter,
one enabler Feature per BPD, one user Story per process and one enabler Story per development.
Acceptance criteria follow BDD (Given / When / Then). Values in [brackets] are to be baselined with NNWW.
"""

# ---------------------------------------------------------------- epics (one per BPD)
EPICS = {
    "BPD-01": dict(name="Unified customer and account master in SCv2",
        hyp=("NNWW customer service agents and billing staff", "maintain customers, contract accounts and payment methods",
             "SCv2 customer and account master", "single, S/4-synchronised customer record",
             "lets agents create and change customers, relationships, addresses and account settings once, with validation",
             "CRM 7.0 with ECC↔CRM replication and nightly sync tools", "removes duplicate maintenance and reconciliation programs"),
        outcomes=["Zero ECC↔CRM reconciliation jobs after go-live (18 middleware tools retired)", "Customer-master change errors reduced by [x]% vs baseline", "Duplicate customers created per month below [x]"],
        leading=["% of address changes USPS-validated at entry", "Replication errors per 1,000 changes", "Duplicate-check warnings accepted vs overridden"],
        mvp="Individual customers, accounts, contacts and contract-account changes with BP replication and USPS validation for residential customers",
        nfr=["BP change visible in S/4 within [2] minutes", "PII masked (identification, bank account last 4 digits only)", "All changes auditable (SCv2 change log + ISU_C4C_V2_AUDIT)"]),
    "BPD-02": dict(name="Guided move-in, move-out and transfer with automatic field orders (D1)",
        hyp=("NNWW customers moving into or out of a service address", "need service started or stopped on the right date",
             "SCv2 guided move process", "wizard backed by S/4 move rules",
             "completes moves in one contact and triggers the right turn-on, turn-off or install-meter order automatically (D1)",
             "CRM move screens plus 7 custom programs and 7 workflows", "applies the same rules for agent, portal and mass moves with no manual order creation"),
        outcomes=["Average handle time for a move reduced by [x]%", "Manual move-related service orders reduced by [x]%", "Move reversals caused by errors below [x] per month"],
        leading=["% of moves completed without back-office hand-off", "% of moves with the correct service order first time", "Dry-run validation errors per move"],
        mvp="Agent move-in and move-out for water service with deposit and order determination (D1)",
        nfr=["Move wizard step response < [3] s", "Same BRFplus rules for SCv2, SEW portal and mass moves", "Move date rules enforced in S/4"]),
    "BPD-03": dict(name="Omnichannel contact center and case management on SCv2",
        hyp=("NNWW contact-center agents and supervisors", "handle ~9,600 calls a month plus e-mail and walk-ins",
             "SCv2 agent desktop and case management", "omnichannel service workspace",
             "identifies the caller, logs every interaction, and routes every follow-up as a case with a service level",
             "CRM 7.0 Interaction Center with interaction records and dashboards", "gives one timeline, SLA tracking, approvals and AI assistance out of the box"),
        outcomes=["First-contact resolution raised to [x]%", "Cases resolved within SLA ≥ [x]%", "Average handle time reduced by [x]%"],
        leading=["% of calls with screen-pop", "Case backlog age by team", "Knowledge / AI summary usage per agent"],
        mvp="Phone (CTI) and e-mail channels, customer identification, timeline, 8 highest-volume case types with SLA and routing",
        nfr=["Screen-pop < [2] s after call accept", "Customer Hub load < [3] s", "Case data retained per City records policy"]),
    "BPD-04": dict(name="Billing inquiry resolution and bill corrections from the front office",
        hyp=("NNWW billing staff and agents", "explain bills and correct billing errors",
             "SCv2 financial workspace with S/4 billing actions", "front-office billing toolset",
             "shows invoices, consumption and reading history (AMI interval data in Sentryx by link) and lets authorised users reverse, rebill and adjust with approval by amount band",
             "CRM billing and FI dashboards launching ECC transactions", "keeps agents in one screen with controlled approvals"),
        outcomes=["High-bill cases resolved within SLA ≥ [x]%", "Bill-correction turnaround reduced by [x] days", "Adjustments without approval evidence = 0"],
        leading=["% high-bill cases resolved without a field visit", "Rebills per 1,000 invoices", "Approval cycle time"],
        mvp="Bill explanation, high-bill case, invoice reversal / rebill and adjustments with approval",
        nfr=["Invoice PDF preview < [5] s", "Approval thresholds enforced", "Every posting traceable to a case"]),
    "BPD-05": dict(name="Payments, arrangements and collections handled end to end in SCv2",
        hyp=("NNWW customers with payment questions or arrears and the collections team", "need payments, arrangements and reconnections handled quickly",
             "SCv2 payment and collections workspace", "S/4-integrated collections toolset",
             "takes payments safely, sets up arrangements, explains dunning and shows disconnection and reconnection status from S/4",
             "CRM FI dashboard plus manual SEW and ECC steps", "tells the customer the reconnection status in one contact"),
        outcomes=["Time from payment to reconnection reduced to < [x] hours", "Broken promise-to-pay rate reduced by [x]%", "No card data stored in SAP systems"],
        leading=["% reconnection status questions answered at first contact", "Arrangements created per agent per week", "Collections cases older than SLA"],
        mvp="Payment inquiry, promise to pay, instalment plans, dunning / disconnection view with reconnection status from S/4",
        nfr=["PCI: card entry only in the PCI payment page (by link; embedded page G11 optional)", "Lock changes restricted by role", "Reconnection order status visible in SCv2 within [x] minutes"]),
    "BPD-06": dict(name="Metering inquiries and field service orders from SCv2 to S/4HANA Service and Clevest",
        hyp=("NNWW customers needing a field visit and the metering / field teams", "report meter, leak and service problems",
             "SCv2 service orders with S/4HANA Service and PM", "integrated field-service chain",
             "creates the order once in SCv2, executes it in S/4 PM and Clevest, and returns live status to the case",
             "manual order creation in ECC and RFC to Clevest", "gives agents live order status and bills chargeable work automatically"),
        outcomes=["Field orders created without re-keying = 100%", "Customer status calls about open orders reduced by [x]%", "Leak alerts contacted within [x] hours"],
        leading=["Service-order replication failures per week", "% orders with status returned to SCv2", "S/4 leak and read exceptions worked as cases within SLA"],
        mvp="Meter reads, billed consumption, S/4 leak exceptions as cases (D4) and three service-order types (leak investigation, meter test, turn-on / off on request)",
        nfr=["Order number returned to SCv2 < [2] minutes", "Cancellation removes the Clevest job", "S/4HANA Service licence confirmed"]),
    "BPD-07": dict(name="Regulatory water-quality and backflow case handling",
        hyp=("NNWW water-quality and cross-connection teams", "must respond to complaints and inquiries within regulatory timelines",
             "SCv2 regulatory case types", "evidence-based case process",
             "captures structured intake, dispatches visits and records evidence and regulatory review before closure",
             "phone notes and paper forms", "proves compliance with a complete, time-stamped record"),
        outcomes=["Regulatory cases closed within required timelines = 100%", "Complete evidence on audited cases = 100%"],
        leading=["Water-quality cases open beyond milestone", "% cases with completed intake form"],
        mvp="Water-quality complaint case with intake form, visit order and regulatory service level",
        nfr=["Evidence retention per regulation", "Restricted access to regulatory notes"]),
    "BPD-08": dict(name="Consistent customer communications and self-service integration",
        hyp=("NNWW customers using letters, e-mail, the SEW portal and the IVR", "expect timely, consistent communication and self-service",
             "SCv2 communications and S/4 self-service APIs", "API-based communication layer",
             "sends branded letters and e-mails from cases and lets portal and IVR transactions use the same S/4 rules",
             "custom letter programs and point-to-point SEW / IVR interfaces", "keeps one rule set and full correspondence history"),
        outcomes=["Portal / IVR transactions processed without manual rework ≥ [x]%", "Letters requested from cases logged in history = 100%"],
        leading=["Portal exceptions raised as cases per week", "IVR containment rate"],
        mvp="Letter request for top 5 CSR letters, e-mail templates, SEW move and payment APIs",
        nfr=["IVR API response < [2] s", "API Management security (OAuth 2.0)"]),
}

# ---------------------------------------------------------------- business features (one per chapter)
# chapter -> (feature name, benefit hypothesis, [feature acceptance criteria])
FEATURES = {
    "CS-01": ("Customer master maintenance", "Agents maintain customers once in SCv2 with validation, cutting master-data errors and duplicate records.",
              ["Individual customers, accounts, contacts and relationships replicate both ways with S/4", "Addresses USPS-validated at entry", "Duplicate check warns before save"]),
    "CS-02": ("Contract account and payment methods", "Agents change billing preferences, bank data and locks in the hub, removing back-office requests.",
              ["Invoice delivery, bank data and locks maintained from SCv2 and posted to S/4", "Role restrictions applied to locks and bank data"]),
    "CS-03": ("Guided move-in", "A guided move-in completes new service in one contact and triggers the right field order automatically (D1).",
              ["Move-in creates S/4 move-in document, contract, deposit and CA", "Order determination per BRFplus (D1)", "Water, sewer and solid-waste services selectable"]),
    "CS-04": ("Guided move-out and final account", "Move-out with final read and final-account rules removes manual follow-up and billing errors.",
              ["Final read, forwarding address and final-account settings applied", "Turn-off order determined automatically (D1)"]),
    "CS-05": ("Transfers, move changes and exceptions", "Transfers and date changes handled in one flow reduce reversals and duplicate orders.",
              ["Transfer creates both legs and moves the deposit", "Date change and reversal update related orders", "Exceptions handled in S/4 via deep link"]),
    "CS-06": ("Omnichannel interaction handling", "Screen-pop, verification and a single timeline shorten calls and raise first-contact resolution.",
              ["CTI screen-pop with IVR context", "E-mail and chat create interactions or cases", "Timeline shows all channels incl. migrated history"]),
    "CS-07": ("Case framework", "Standard case types, SLAs and routing make every follow-up visible and on time.",
              ["16 case types with flows, catalogs and status schemas", "Service levels and routing rules active", "Escalation to supervisors on SLA breach"]),
    "CS-08": ("Billing inquiries and corrections", "Agents explain and correct bills from the hub with approval control, cutting turnaround.",
              ["Invoices, consumption and reading history in one view", "Reversal / rebill and adjustments with approval"]),
    "CS-09": ("Payments, arrangements and collections", "Agents resolve payment and arrears contacts in one session and see reconnection status from S/4.",
              ["Payments, promise to pay and instalment plans from SCv2", "Card payments via the PCI payment page only", "Reconnection status from S/4 after payment"]),
    "CS-10": ("Meter and usage inquiries", "Agents answer meter and usage questions with S/4 reading data and Sentryx by link, avoiding field visits.",
              ["Meter-read entry, consumption and reading history available", "Leak and read exceptions from S/4 create cases (D4)"]),
    "CS-11": ("Field service requests and service orders", "Creating orders in SCv2 and executing them through S/4HANA Service and Clevest gives live status and no re-keying.",
              ["SCv2 service order replicates to MSO and PM order", "Status returns to SCv2 and the case", "Cancellation withdraws the Clevest job"]),
    "CS-12": ("Water quality and backflow cases", "Structured regulatory cases ensure compliant response and complete evidence.",
              ["ZWQL / ZBKF with forms, regulatory SLA and review step", "Visit orders created from the case"]),
    "CS-13": ("Complaints, claims and compliments", "A controlled complaint process with approval improves response quality and tracking.",
              ["ZCMP case with approval of formal responses", "Compliments trigger thank-you letter"]),
    "CS-14": ("New service and construction intake", "Structured intake with chargeable orders speeds new connections and billing.",
              ["ZNSV intake form and chargeable service order", "Hand-off to Engineering / Cityworks"]),
    "CS-15": ("Main breaks and service interruptions", "Parent–child cases keep all affected customers informed from one incident.",
              ["Parent case with linked subcases", "Closing parent notifies and completes subcases"]),
    "CS-16": ("Third-party jurisdiction requests", "Visibility of third-party cut-offs lets agents answer HRSD / JCSA / York questions without transfers.",
              ["Third-party disconnection documents visible", "Disputes tracked as ZTPJ cases"]),
    "CS-17": ("Correspondence and notifications", "Letters and e-mails from the case keep communication consistent and recorded.",
              ["Letter request for 13 CSR letters", "Branded e-mail templates; correspondence history"]),
    "CS-18": ("Self-service integration", "Portal and IVR use the same S/4 rules as agents, reducing exceptions and calls.",
              ["SEW move, budget-billing and payment APIs", "IVR balance, arrangement and payment APIs", "Exceptions create cases"]),
    "CS-19": ("Business alerts", "Prioritised alerts prevent missed critical-need, safety and collections conditions.",
              ["External alerts from S/4 with priority", "Internal alerts for repeat contacts"]),
    "CS-20": ("Back-office exception follow-up", "Showing BPEM exceptions in SCv2 closes the loop with customers on billing and metering issues.",
              ["BPEM exceptions visible with notes", "ZBPM cases from S/4 escalations"]),
    "CS-21": ("Supervision and analytics", "Dashboards on SLA, backlog and agent performance let supervisors act daily.",
              ["SAC stories for case insights and SLA compliance", "Move and portal statistics from S/4 CDS"]),
}

# ---------------------------------------------------------------- user stories (one per process)
# process -> (role, want, so that, [(given, when, then), ...])
STORIES = {
    "1.1": ("CSR", "the caller's account to open automatically when I accept a call", "I do not have to search while the customer waits",
            [("a call from a number linked to one customer", "I accept the call in the CTI widget", "the Customer Hub opens for that customer and an interaction is logged"),
             ("the IVR authenticated the caller's contract account", "the call is transferred to me", "the contract account and IVR intent from the CAD fields are displayed")]),
    "1.2": ("CSR", "to find and verify a customer by name, address, contract account or premise", "I serve the right customer securely",
            [("a valid contract-account or premise ID", "I search", "the customer, contract account and premise open in the Customer Hub"),
             ("the verification steps of the guided flow", "I complete them", "the verification outcome is recorded on the interaction")]),
    "1.3": ("CSR", "every contact recorded on one timeline", "I see the full customer history",
            [("a completed call, e-mail or chat", "the interaction ends", "it appears on the customer timeline with channel, category and notes"),
             ("migrated CRM history", "I open the timeline", "the last 24 months of CRM contacts are visible")]),
    "1.4": ("CSR", "e-mails to shared mailboxes to become cases in the right queue", "no customer e-mail is lost",
            [("an e-mail sent to billing@", "it is received", "a ZBIL case is created, routed to Billing and an acknowledgement is sent"),
             ("the sender address belongs to a known customer", "the case is created", "it is linked to that customer")]),
    "1.5": ("CSR", "to schedule a callback", "I keep promises made to customers",
            [("a callback agreed with the customer", "I create a task with due time", "it appears in my worklist and I am reminded at the due time")]),
    "1.6": ("CSR", "to see prioritised alerts when I open a customer", "I handle critical conditions correctly",
            [("a contract account flagged critical-need in S/4", "the Customer Hub loads", "a red alert is shown at the top"),
             ("a customer with ≥3 cases in 30 days", "I open the account", "a repeat-contact alert is shown")]),
    "1.7": ("CSR", "suggested knowledge articles and AI summaries", "I answer faster and document consistently",
            [("a case subject", "I open the knowledge panel", "relevant NNWW articles are listed"),
             ("a resolved case", "I generate a summary", "the summary is added to the case after my review")]),
    "2.1": ("CSR", "to create a case with a type, category and guided steps", "follow-up work is standardised",
            [("case type ZFLD", "I save without a premise", "the save is blocked with a message"),
             ("a category is selected", "the case is saved", "the matching service level is assigned")]),
    "2.2": ("Supervisor", "cases routed to the right team and escalated on SLA breach", "no case is forgotten",
            [("a ZWQL case", "it is saved", "it is routed to the Water Quality team"),
             ("a case past its response due time", "the SLA milestone passes", "the supervisor is notified and the case is marked escalated")]),
    "2.3": ("Billing specialist", "to see BPEM exceptions for a contract account and add notes", "I coordinate with the back office",
            [("a contract account with open BPEM cases", "I open the Exceptions tab", "the BPEM cases are listed"),
             ("an open BPEM case", "I add a note", "the note is stored in S/4")]),
    "2.4": ("Supervisor", "formal complaint responses approved before release", "complaints are answered correctly",
            [("a ZCMP formal complaint", "the agent completes the resolution step", "an approval request is sent and the case cannot complete until approved"),
             ("a compliment", "it is recorded", "a thank-you letter request is created")]),
    "2.5": ("Billing specialist", "S/4 events to create cases or interactions automatically", "customer follow-up starts without manual checks",
            [("an instalment plan deactivated in S/4", "the event is processed", "an interaction is added to the customer timeline"),
             ("a BPEM escalation needing customer contact", "the event is processed", "a ZBPM case is created and routed")]),
    "3.1": ("CSR", "to create and change customers that replicate to S/4", "customer data is maintained once",
            [("a new individual customer", "I save", "a business partner is created in S/4 and the IDs are mapped"),
             ("a likely duplicate", "I save", "a duplicate warning lists the candidates")]),
    "3.2": ("CSR", "addresses validated against USPS", "mail and field visits reach the right place",
            [("an address entered", "I save", "the standardised USPS address is proposed"),
             ("an invalid address", "I save", "the save is rejected with a message")]),
    "3.3": ("CSR", "to change invoice delivery and correspondence options", "customers get bills the way they want",
            [("a contract account", "I switch to e-bill with an e-mail address", "the change is posted to S/4"),
             ("no e-mail address", "I switch to e-bill", "a validation error is shown")]),
    "3.4": ("CSR", "to add bank details for ACH", "customers can pay by direct debit",
            [("valid bank data", "I save", "bank details are created in S/4 and assigned as incoming payment method"),
             ("existing bank details", "I view them", "only the last 4 digits are shown")]),
    "3.5": ("Collections specialist", "to set and remove locks with reasons", "dunning and billing holds are controlled",
            [("the collections role", "I add a dunning lock with reason and dates", "the lock is created in S/4"),
             ("a CSR role without lock rights", "I open the account", "the Locks tab is not available")]),
    "3.6": ("CSR", "to see a premise's services, devices and status", "I understand what is installed",
            [("a premise", "I open it", "service status per division, customers, owner and devices are shown")]),
    "3.7": ("CSR", "to record consent and communication preferences", "we contact customers lawfully",
            [("a customer opting in to SMS", "I save", "consent is stored with date and channel"),
             ("a customer opted out", "a notification run executes", "the customer is excluded")]),
    "4.1": ("CSR", "a guided move-in", "new service starts correctly in one call",
            [("a vacant premise and a date within the threshold", "I submit the move-in", "the S/4 move-in document, contract, deposit and contract account are created"),
             ("a premise with an installed meter", "the move-in is saved", "the BRFplus rule (D1) creates a turn-on order; without a meter an install-meter order")]),
    "4.2": ("CSR", "a guided move-out", "service stops and the final bill is right",
            [("an active customer", "I submit a move-out with forwarding address", "the move-out document is created, final read taken and final-account payment method and dunning set"),
             ("an occupied premise", "the move-out date is reached", "the turn-off order or landlord revert follows the NNWW rules (D1)")]),
    "4.3": ("CSR", "to transfer service to a new NNWW address", "the customer is served in one step",
            [("an active customer moving within NNWW", "I submit a transfer", "move-out and move-in are created together and the deposit is transferred")]),
    "4.4": ("CSR", "to change a move date or reverse a move", "mistakes are corrected safely",
            [("a move date change within the rules", "I save", "related orders are rescheduled"),
             ("a move reversal", "I submit it with a reason", "the move is reversed and open orders are cancelled")]),
    "4.5": ("CSR", "sewer and solid-waste services offered in the move wizard", "all NNWW services start together",
            [("a premise with water, sewer and solid-waste installations", "the wizard opens", "all three services are shown and selectable")]),
    "4.6": ("Back-office specialist", "to open S/4 owner allocation from the case", "landlord premises revert correctly",
            [("a landlord premise", "the tenant moves out", "the premise reverts to the owner per S/4 allocation"),
             ("a ZMOV case", "I use the deep link", "the S/4 owner-allocation app opens for that premise")]),
    "4.7": ("Back-office specialist", "hydrant, bankruptcy and mass moves processed in S/4 with case tracking", "special moves follow the same rules",
            [("a mass-move file", "it is processed in S/4", "moves use the same rules and the case shows the outcome")]),
    "4.8": ("CSR", "to change an eligible rate category", "customers are billed correctly",
            [("an eligible installation", "I change the rate category with effective date", "the change is posted in S/4 and audit-logged")]),
    "5.1": ("CSR", "to enter a customer meter read", "bills are based on actual reads",
            [("a plausible read", "I validate and save", "the read is saved in S/4"),
             ("an implausible read", "I save", "a warning is shown and override is limited to authorised roles")]),
    "5.2": ("CSR", "to see billed consumption and reading history", "I explain usage to customers",
            [("a premise", "I open Services", "12 cycles of billed consumption are shown and downloadable"),
             ("an AMI meter", "the customer asks about hourly usage", "Sentryx opens by link from the meter; no interval data is stored in SvC")]),
    "5.3": ("CSR", "to check an AMI meter's status", "I can answer communication questions",
            [("an AMI meter", "I open Sentryx by link from the device", "the meter status is shown in Sentryx; no AMI command is sent from SvC (AMI outside SvC)")]),
    "5.4": ("Collections specialist", "to see the reconnection status after payment", "I can tell the customer when service returns",
            [("a disconnection document in status 'carried out' and payment received", "S/4 creates the reconnection order", "the document and order status are visible in SCv2"),
             ("a reconnection completed in S/4 (AMI operations outside SvC)", "the status is updated", "the reconnection is shown as completed in SCv2")]),
    "5.5": ("Metering specialist", "leak and continuous-flow alerts to create cases", "customers are contacted before bills spike",
            [("a continuous-flow event processed in S/4 (AMI outside SvC)", "the S/4 event reaches SvC (D4)", "a ZBPM case is created and the customer is e-mailed")]),
    "5.6": ("Metering specialist", "to open S/4 correction from the premise", "implausible reads are fixed quickly",
            [("a premise with implausible reads", "I use the deep link", "the S/4 correction app opens for that premise")]),
    "6.1": ("CSR", "to show and send invoice copies", "customers understand their bill",
            [("a contract account", "I open Recent Invoices", "invoices are listed with PDF preview"),
             ("an invoice", "I e-mail it from the case", "the e-mail is logged on the timeline")]),
    "6.2": ("Billing specialist", "a guided high-bill investigation", "high-bill complaints are resolved consistently",
            [("a ZHBL case", "I work the flow", "consumption comparison and reading history are presented; interval data in Sentryx by link"),
             ("an investigation outcome", "I complete the case", "an outcome category is mandatory")]),
    "6.3": ("Billing specialist", "to reverse and rebill an invoice", "billing errors are corrected",
            [("an incorrect invoice", "I run adjustment reversal and rebill with a corrected read", "a new invoice is created in S/4"),
             ("a reversal", "I submit it without a reason code", "the request is rejected")]),
    "6.4": ("CSR", "to set up budget billing", "customers can spread payments",
            [("an eligible contract account", "I simulate and create a budget-billing plan", "the plan is created in S/4 and shown on Payment Arrangements")]),
    "6.5": ("Billing specialist", "credits above a threshold approved before posting", "adjustments are controlled",
            [("a credit above the threshold", "I request it", "approval is required before posting"),
             ("an approved credit", "it is posted", "the S/4 document number is recorded on the case")]),
    "7.1": ("CSR", "to see balance, open items and payments", "I answer payment questions immediately",
            [("a contract account", "I open Financials", "aging of open items and last payments are shown")]),
    "7.2": ("CSR", "to take a card payment without handling card data in SAP", "payments are PCI-compliant",
            [("a customer paying by card", "I open the SEW payment page from SCv2", "card data is entered only in the SEW page"),
             ("a successful SEW payment", "it posts to S/4", "the payment is visible in SCv2 and no card number is stored")]),
    "7.3": ("CSR", "to create a promise to pay or instalment plan", "customers avoid disconnection",
            [("an eligible contract account", "I create a promise to pay", "dunning is suspended until the due date"),
             ("a broken promise", "the due date passes unpaid", "dunning resumes per S/4 rules")]),
    "7.4": ("CSR", "to see PromisePay enrolment", "I give consistent balance answers",
            [("a customer enrolled in PromisePay", "I open the account", "the enrolment alert and related locks are shown")]),
    "7.5": ("CSR", "to calculate, release or refund deposits", "deposits follow policy",
            [("a move-in", "the deposit step runs", "the deposit is calculated or waived with approval"),
             ("an eligible deposit", "I release it", "the release posts in S/4")]),
    "7.6": ("CSR", "to explain dunning and disconnection status", "customers know what happens next",
            [("an account in dunning", "I open Collections", "dunning history, next simulated step and disconnection documents are shown")]),
    "7.7": ("Billing specialist", "to see returns and request refunds", "customer money is handled correctly",
            [("a returned payment", "I open Collections", "the return and reason are shown"),
             ("a credit balance on a closed account", "I request a refund", "it is paid by the S/4 payment run to City Finance")]),
    "8.1": ("CSR", "to create a service order from a case", "field work starts without re-keying",
            [("a ZFLD case", "I create a ZLK service order with premise", "it replicates to an S/4 maintenance service order and PM order"),
             ("a replicated order", "S/4 confirms", "the S/4 order number is shown in SCv2")]),
    "8.2": ("Field dispatcher", "orders sent to Clevest and completions returned", "technicians work from one queue",
            [("a PM order", "it is released", "it is sent to Clevest"),
             ("a cancelled SCv2 service order", "the cancellation replicates", "the PM order is set to do not execute and the Clevest job is withdrawn")]),
    "8.3": ("Water-quality specialist", "a water-quality case with intake form and visit order", "complaints are investigated in time",
            [("a ZWQL case", "the intake form is completed", "a water-quality visit order can be created and the regulatory service level applies")]),
    "8.4": ("Cross-connection specialist", "backflow cases linked to S/4 device data", "disputes are resolved with facts",
            [("a ZBKF case", "I open the backflow link", "the S/4 backflow device record opens"),
             ("a test dispute", "I save the form", "mandatory fields are enforced")]),
    "8.5": ("Customer", "to be told when my field order is completed", "I know the issue is resolved",
            [("an order completed in S/4", "the status reaches SCv2", "the case moves to Field Work Completed and I receive an e-mail")]),
    "9.1": ("CSR", "to request a standard letter from the case", "customers receive consistent letters",
            [("a case", "I request a letter type", "the letter is produced in S/4 and logged in correspondence history and on the timeline")]),
    "9.2": ("Customer", "portal requests processed with the same rules as agents", "my move or payment is handled correctly",
            [("a portal move-in", "it is submitted", "it is processed through the S/4 API with the same rules"),
             ("a portal request that fails validation", "it is processed", "a ZMOV case is created for follow-up")]),
    "9.3": ("Customer", "to hear my balance and arrange payment in the IVR", "I don't need an agent",
            [("an authenticated IVR caller", "balance is requested", "the balance and last payment are returned within [2] seconds"),
             ("an eligible account", "a promise to pay is requested", "it is created in S/4 within the rules")]),
    "9.4": ("CSR", "to enrol a customer in paperless billing", "customers receive e-bills",
            [("a customer with an e-mail address", "I enable paperless", "invoice delivery changes in S/4 and a confirmation e-mail is sent")]),
    "10.1": ("CSR", "to see third-party cut-off documents", "I answer HRSD / JCSA / York questions",
             [("an HRSD cut-off processed in S/4", "I open the premise", "the third-party disconnection document is shown"),
              ("a dispute", "I create a ZTPJ case", "it waits in status Awaiting Third Party")]),
    "10.2": ("Engineering specialist", "structured new-service intake with a chargeable order", "new connections are billed correctly",
             [("a ZNSV case with intake form", "I create a ZNC service order", "the chargeable order replicates to S/4 and is billed to FI-CA on completion")]),
    "10.3": ("Field dispatcher", "a parent main-break case with linked customer cases", "all affected customers are updated",
             [("a parent ZINC case", "I link affected customers", "subcases are created"),
              ("the parent is completed", "status changes", "subcases complete and customers are notified")]),
    "11.1": ("Supervisor", "SLA and backlog dashboards", "I act on overdue work daily",
             [("the SLA Compliance story", "I open it", "cases beyond SLA are shown by team and case type")]),
    "11.2": ("Customer Service manager", "move and portal statistics", "I track channel shift",
             [("month-end", "I run the move statistics report", "moves by channel and type are shown")]),
}

# ---------------------------------------------------------------- enabler stories (one per development)
ENABLERS = {
    "SC-E01": [("a premise with an installed meter at move-in", "the move is processed in S/4", "BRFplus Z_CS_MOVE_SO_DET returns the turn-on order"),
               ("a hydrant premise", "the move is processed", "the hydrant rule returns the install / remove order")],
    "SC-E02": [("a move with an open field order", "the dry-run runs", "the S/4 validation message is shown in the wizard"),
               ("a move-out", "it is saved", "final-account payment method and dunning procedure are set")],
    "SC-E03": [("an S/4 critical-need flag", "the alerts service is called", "an alert with priority red is returned"),
               ("the Customer Hub", "alerts load", "the call completes within [1] second")],
    "SC-E04": [("sewer / solid-waste installations", "the move wizard loads services", "they are shown and selectable")],
    "SC-E05": [("an NNWW reading reason code", "the code list is imported", "it is selectable in meter-reading entry")],
    "SC-E06": [("a Sentryx meter", "the premise device view loads", "AMI features and remote reconnect are enabled")],
    "SC-E07": [("a move-out with forwarding address", "the address logic runs", "the NNWW mailing address is set on the final account")],
    "SC-I01": [("the selected contact-centre platform", "a call is offered", "the widget passes ANI and CAD fields and SCv2 screen-pops"),
               ("a call ends", "the END event is received", "the interaction is completed with recording link")],
    "SC-I02": [("an authenticated IVR request", "the balance API is called", "API Management returns the S/4 balance"),
               ("an invalid token", "any IVR API is called", "the request is rejected (401)")],
    "SC-I03": [("an SCv2 service order with premise", "it replicates", "the extension iFlow fills premise, installation and device in the S/4 MSO"),
               ("an S/4 status change", "the notification is sent", "the utilities application extension updates the SCv2 order")],
    "SC-I04": [("an S/4 BPEM escalation event", "it is sent to CPI", "an SCv2 case is created via API"),
               ("a failed call to SCv2", "CPI processes the message", "it is retried and alerted after [3] attempts")],
    "SC-I05": [("an address change", "validation is called", "the USPS-standardised address is returned")],
    "SC-I06": [("a SEW portal move request", "the API is called", "the S/4 move service is executed and the result returned"),
               ("a business error", "the API responds", "an SCv2 case is created")],
    "SC-X01": [("a case", "the Request Letter action runs", "S/4 output is triggered and the correspondence ID is returned to the case")],
    "SC-X02": [("a premise", "a deep link is clicked", "the S/4 Fiori app opens with the premise context under SSO")],
    "SC-X03": [("an extension field on premise in S/4", "replication runs", "the SCv2 extension field is filled via the custom exit"),
               ("case extension fields", "a case is saved", "values are available in routing and analytics")],
    "SC-X04": [("a ZADJ case without amount", "the agent saves", "the validation blocks the save"),
               ("a service order", "a duplicate open order exists for the premise and type", "a warning is shown")],
    "SC-W01": [("a manual posting above threshold", "it is submitted", "an approval workflow starts and posting waits for approval")],
    "SC-F01": [("the SEW hosted payment page", "it opens from SCv2", "no card data is transmitted to or stored in SCv2")],
    "SC-R01": [("case data", "the SAC stories refresh", "SLA and backlog KPIs are available to supervisors")],
    "SC-C01": [("24 months of CRM interaction records", "the migration load runs", "records appear on SCv2 timelines and counts reconcile")],
    "SC-C02": [("the initial load sequence", "contract accounts, technical objects and BPs are loaded", "External ID mapping is complete and Message Monitoring shows no errors")],
}

DOD_STORY = ["Acceptance criteria met and demonstrated in the iteration review", "Configuration / code peer-reviewed and in the change project or transport",
             "Unit and integration tests passed; BDD scenarios automated where possible", "No open critical defects", "Role authorisations and NFRs checked",
             "Documentation (BPD chapter, configuration workbook) updated", "Accepted by the Product Owner"]
DOD_FEATURE = ["All stories done", "End-to-end test SCv2 ↔ Integration Suite ↔ S/4 ↔ partner passed", "NFRs verified (performance, security, audit)",
               "Training material and knowledge articles updated", "Released to the test tenant and accepted by the NNWW process owner"]

# ---------------------------------------------------------------- enabler stories for the master development list (alignment 11 Dec 2026)
import os as _os, sys as _sys
_sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
import nnww_scv2_alignment as _A
ENABLERS_SC = ENABLERS
ENABLERS = {
    "D1": [("a move-in at a premise with an installed meter", "the S/4 move runs the D1 rule", "a turn-on order is created; without a meter an install-meter order"),
           ("a move-out with a credit balance", "the final account is created", "the outgoing payment method and dunning procedure follow the decision table")],
    "D2": [("a mass move-out file from SEW", "the remediated program runs in S/4", "moves are created without any CRM call and the D1 rule applies")],
    "D3": [("a contract account and the letter type High Bill follow-up", "the correspondence is requested in S/4", "the Adobe form is printed via Datamatx and shown in the correspondence history")],
    "D4": [("an instalment plan deactivated by the dunning run", "the S/4 event reaches Integration Suite", "a timeline entry is created on the account and contract account"),
           ("a mapped BPEM category", "the event is processed", "one ZBPM case is created and routed to Billing; a re-sent event creates no duplicate")],
    "D5": [("a Cityworks work order linked to a case", "Cityworks sends the work-order number", "the number is stored on the case and visible to the agent")],
    "D6": [("a PromisePay plan", "the contract account is opened", "the plan status is shown on the contract account")],
    "D7": [("a ZHBL case", "the agent runs Request Letter", "the S/4 correspondence is triggered and the request is logged on the case timeline")],
    "D8": [("an inbound Zoom call with ANI", "the call is offered", "the agent desktop screen-pops the account and logs the phone-call interaction")],
    "D9": [("a refund above the approval threshold", "it is submitted from the case", "the Build Process Automation flow routes it to the approver and posts only after approval")],
    "G10": [("a new mailing address", "it is saved on the account", "S/4 validates it against the USPS postal reference data and rejects an invalid ZIP+4")],
    "G11": [("an agent taking a card payment", "the hosted payment page opens", "no card data enters SvC and the payment is posted in S/4")],
    "G12": [("a customer with a critical-need indicator in S/4", "the alert service is called", "alert A01 is returned in group HIGH (red) with the agreed message"),
            ("an open disconnection document", "the contract account panel loads", "alert A02 is shown")],
}

# ---------------------------------------------------------------- developments added after Solution Design v1.1 (superseded by the master list)
EXTRA_DEVS_SC = {
    "SC-X04": ("SC-X04", "X", "Case and object custom logic", "Validations, determinations and one external hook (Integration Suite endpoint) on Case, Move Integration Service, Contract Account, Individual Customer / Account, Service Order", "SCv2 custom logic", "Medium", "—"),
    "SC-E06": ("SC-E06", "E", "Sentryx AMI determination", "EHP_ISU_C4C_DEVICE_AMI and EHP_ISU_C4C_AMI_RECONNECT_DER so AMI features and remote reconnect work for Sentryx meters", "S/4 enhancement points", "Low", "—"),
    "SC-E07": ("SC-E07", "E", "Move mailing / forwarding address logic", "EHP_ISU_C4C_ADDRESS_LOGIC_MI / _MO for NNWW address rules (if standard defaults don't fit)", "S/4 enhancement points", "Low", "—"),
}
EXTRA_DEVS = {}
if _A.legacy():  # SC-era planning chain keeps its own work items
    ENABLERS, EXTRA_DEVS = ENABLERS_SC, EXTRA_DEVS_SC


def hyp_text(h):
    return f"For {h[0]} who {h[1]}, the {h[2]} is a {h[3]} that {h[4]}. Unlike {h[5]}, our solution {h[6]}."


def gwt(ac):
    return "\n".join(f"Given {g}, when {w}, then {t}." for g, w, t in ac)


def _devs_for(chapters):
    out = []
    for c in chapters:
        for d in [x.strip() for x in c[7].split(",")]:
            if (_A.is_master(d) or (_A.legacy() and d.startswith("SC-"))) and d not in out:
                out.append(d)
    return out


def build_backlog(cons, bpds, dev, proc):
    """cons: consolidated BPD tuples; bpds: chapter id -> chapter tuple; dev: dev id -> tuple; proc: process id -> tuple."""
    backlog, dev_owner, all_procs = {}, {}, set()
    for x in cons:
        for d in _devs_for([bpds[c] for c in x[2]]):
            dev_owner.setdefault(d, x[0])
    if not _A.legacy():
        dev_owner.update({d: o for d, o in _A.OWNER.items() if d in dev_owner})
    for bi, x in enumerate(cons, start=1):
        feats, stories = [], []
        for fi, c in enumerate(x[2], start=1):
            fname, fhyp, fac = FEATURES[c]
            fid = f"FE-{bi:02d}.{fi}"
            feats.append(dict(id=fid, type="Business", name=fname, chapter=c, hyp=fhyp, ac=fac))
            for p in bpds[c][4]:
                role, want, so, acs = STORIES[p]
                all_procs.add(p)
                art = "an" if role[0].lower() in "aeiou" else "a"
                who = role if role.isupper() else role[0].lower() + role[1:]
                stories.append(dict(id=f"ST-{bi:02d}.{len(stories) + 1:03d}", feature=fid, type="User story", ref=p,
                                    text=f"As {art} {who}, I want {want} so that {so}.", ac=acs))
        own = [d for d, o in dev_owner.items() if o == x[0]]
        if own:
            fid = f"EN-{bi:02d}"
            feats.append(dict(id=fid, type="Enabler", name=f"{x[1]} – extensions and integrations", chapter="—",
                              hyp=f"Building {', '.join(own)} closes the gaps in this BPD with clean-core extensions, so the business features work end to end.",
                              ac=["Each enabler story accepted", "Clean-core rules met (released APIs, no SAP object modification)", "Monitoring and error handling in place"]))
            for d in own:
                scope = _A.PURPOSE.get(d) or dev[d][3]
                stories.append(dict(id=f"ST-{bi:02d}.{len(stories) + 1:03d}", feature=fid, type="Enabler story", ref=d,
                                    text=f"As the solution team, we need {_A.title_lc(dev[d][2])} ({d}) so that {_A.title_lc(scope).rstrip('.')}.", ac=ENABLERS[d]))
        backlog[x[0]] = dict(epic_id=f"EP-{bi:02d}", epic=EPICS[x[0]], features=feats, stories=stories)
    assert all_procs == set(proc), set(proc) - all_procs
    assert set(dev_owner) <= set(ENABLERS), set(dev_owner) - set(ENABLERS)
    return backlog
