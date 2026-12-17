# -*- coding: utf-8 -*-
"""NNWW - SAP standard process flows for the 59 SCv2 / S/4HANA Utilities processes (workshop material).

Each flow is a list of (lane, step). Lanes: C = customer, A = agent in SAP Service Cloud V2, I = SAP Integration
Suite, S = SAP S/4HANA Utilities, P = partner system. Steps describe the SAP standard behaviour (plus NNWW
developments where the process needs them, marked with the development ID).
SAPREF gives the SAP source per process area (document, section / page) – referenced, not reproduced.
"""
LANES = {"C": "Customer", "A": "Agent · SCv2", "I": "Integration Suite", "S": "S/4HANA Utilities", "P": "Partner system"}

FLOWS = {
    "1.1": [("C", "Calls NNWW; IVR authenticates"), ("P", "Contact centre routes call with ANI / CAD"), ("A", "Accepts in live-activity pane; screen-pop Customer Hub"), ("A", "Phone-call interaction logged with IVR intent"), ("A", "Wrap-up; interaction completed with recording link")],
    "1.2": [("C", "Contacts NNWW"), ("A", "Global / ISU object search: name, CA, premise"), ("S", "isu_c4c_v2_object_search returns matches"), ("A", "Verification questions in guided flow"), ("A", "Customer Hub opens with accounts and premises")],
    "1.3": [("C", "Calls, e-mails or chats"), ("A", "Interaction created automatically per channel"), ("A", "Notes, attachments, outcome recorded"), ("A", "Unified timeline shows all interactions and cases")],
    "1.4": [("C", "E-mails shared mailbox / starts chat"), ("A", "E-mail channel converts to case; chat offered to queue"), ("A", "Routing rules assign queue and agent"), ("A", "Agent replies with template; case updated")],
    "1.5": [("A", "Creates task / callback with due date"), ("A", "Task appears in agent worklist"), ("A", "Calls customer (click-to-call)"), ("A", "Completes task; interaction on timeline")],
    "1.6": [("A", "Opens Customer Hub / CA / premise"), ("I", "Get Alerts iFlow calls S/4 (G12 alert logic)"), ("S", "Alert function evaluates NNWW conditions"), ("A", "Prioritised alerts shown (red / yellow / green)")],
    "1.7": [("A", "Case or call context"), ("A", "Knowledge base suggests articles"), ("A", "AI summary of case / interaction"), ("A", "Consumption summary for premise (Utilities Insights)")],
    "2.1": [("C", "Request needs follow-up"), ("A", "Creates case: type, category, guided steps"), ("A", "Case linked to account, CA, premise"), ("A", "Autoflow sets priority, SLA, queue"), ("A", "Case resolved; customer informed")],
    "2.2": [("A", "Case saved with category"), ("A", "Routing rule assigns queue / team"), ("A", "SLA profile starts timers"), ("A", "Breach → escalation and supervisor alert"), ("A", "Approval step where required")],
    "2.3": [("S", "BPEM case created in S/4 back office"), ("A", "Exceptions tab lists BPEM cases for CA"), ("A", "Agent adds note / informs customer"), ("S", "Processing in Fiori 'Manage BPEM cases' (deep link)")],
    "2.4": [("C", "Complains or compliments"), ("A", "Complaint case type with category"), ("A", "Investigation steps; response drafted"), ("A", "Approval of formal response"), ("A", "Letter requested (S/4 correspondence D3; from case D7 optional)")],
    "2.5": [("S", "Event: BPEM, AMI alert, instalment deactivated"), ("I", "Event flow maps to timeline / ZBPM case (D4)"), ("A", "Case created once, routed to queue"), ("A", "Agent follows up with customer")],
    "3.1": [("A", "Creates / changes customer, contacts, relationships"), ("I", "BP replication (DRF 986_3)"), ("S", "Business partner updated (CVI)"), ("S", "Utilities data on account (ISU_C4C_V2_BP_UTIL_DATA)"), ("A", "Customer Hub shows S/4 data")],
    "3.2": [("A", "Enters or changes address"), ("I", "Option B: SAP DQM checks the address"), ("A", "Option B: confirms the proposal"), ("S", "Replicated; option A: S/4 checks USPS data")],
    "3.3": [("A", "Opens contract account"), ("A", "Changes invoice delivery / fixed address"), ("S", "Contract account updated (isu_c4c_v2 CA services)"), ("A", "New CA created inside move / transfer wizard")],
    "3.4": [("C", "Requests ACH / direct debit"), ("A", "Bank Data tab: add bank details (masked)"), ("S", "Bank data and incoming payment method on CA"), ("A", "Confirmation to customer")],
    "3.5": [("A", "Locks tab on contract account"), ("S", "isu_c4c_v2_locks reads CA / contract locks"), ("A", "Authorised role sets / removes lock with reason"), ("S", "Lock active for dunning / billing")],
    "3.6": [("A", "Opens premise workspace"), ("S", "Services per division, devices, customers, owner"), ("A", "AMI quick view and service status"), ("A", "Deep links to S/4 where needed")],
    "3.7": [("C", "States communication preferences"), ("A", "Consent / permissions recorded in SCv2"), ("A", "Paperless flag on contract account"), ("S", "Invoice delivery follows the preference")],
    "4.1": [("C", "Requests new service"), ("A", "Guided move-in wizard: premise, BP, date, CA"), ("S", "Dry-run: deposit, rate category, validations (D1)"), ("S", "Move-in document, contract, CA created"), ("S", "Order type by S/4 rule: turn-on or install-meter (D1)"), ("A", "Confirmation and timeline entry")],
    "4.2": [("C", "Moves out"), ("A", "Move-out wizard: date, forwarding address"), ("S", "Final read: estimate / validate"), ("S", "Final-account payment method and dunning by S/4 rule (D1)"), ("S", "Final bill"), ("A", "Confirmation to customer")],
    "4.3": [("C", "Moves to another NNWW address"), ("A", "Transfer wizard: out and in legs"), ("S", "Move-out + move-in documents"), ("S", "Security deposit transferred (isu_c4c_v2_transfer_sec)"), ("A", "Confirmation")],
    "4.4": [("C", "Asks to change date / cancel move"), ("A", "Moving In & Out card: change date or reverse"), ("S", "Validations (D1); orders updated"), ("A", "Result shown to agent")],
    "4.5": [("A", "Move wizard services step"), ("S", "Installations of premise read by division"), ("A", "Water, sewer, solid waste selected (contingent – SAP confirmation)"), ("S", "Contracts created for selected services")],
    "4.6": [("A", "Landlord case on premise"), ("A", "Link to S/4 owner allocation (configuration)"), ("S", "EC70 / EC71 owner allocation maintained"), ("S", "Vacancy → automatic move-in to owner")],
    "4.7": [("A", "Case tracks the request"), ("S", "Back office runs hydrant / bankruptcy / mass move"), ("S", "Standard move APIs from staging file"), ("A", "Case updated with result")],
    "4.8": [("C", "Eligible for a different rate"), ("A", "Rate category change from premise / contract"), ("S", "ISU_C4C_V2_RATE_CATEGORY_CHG with effective date"), ("A", "Change audit-logged")],
    "5.1": [("C", "Provides meter read"), ("A", "Meter-read entry: estimate, validate"), ("S", "isu_c4c_v2_meter_read plausibility"), ("S", "Read saved with standard reason; other reasons in S/4 by link")],
    "5.2": [("C", "Asks about usage"), ("A", "Premise services: billed consumption 12 cycles"), ("S", "isu_c4c_v2_consumption"), ("P", "Hourly AMI usage from Sentryx (mashup)")],
    "5.3": [("A", "AMI quick view on device"), ("S", "isu_c4c_v2_ami_ping"), ("P", "Sentryx pings the meter"), ("A", "Status and last read shown")],
    "5.4": [("C", "Pays after disconnection"), ("A", "Remote Reconnect when document 'carried out'"), ("S", "Reconnection order (AMI)"), ("P", "Sentryx opens valve"), ("S", "Disconnection document completed")],
    "5.5": [("P", "Sentryx leak / continuous-flow event"), ("S", "AMI event → BPEM case"), ("I", "BPEM case visible on the Exceptions tab"), ("A", "ZMTR case + customer notification")],
    "5.6": [("S", "Implausible read → BPEM"), ("A", "Implausible-read count on premise card"), ("A", "Link to S/4 correction (configuration)"), ("S", "Read corrected; re-bill if needed")],
    "6.1": [("C", "Asks about bill"), ("A", "Recent invoices with PDF preview"), ("S", "Invoice and financial documents"), ("A", "Invoice copy sent")],
    "6.2": [("C", "Complains about high bill"), ("A", "High-bill case: consumption + AMI usage"), ("A", "Investigation steps; field check if needed"), ("A", "Outcome and follow-up letter (D3; D7 optional)")],
    "6.3": [("A", "Identifies billing error"), ("S", "Invoice reversal (feature 'Utilities – Invoice Reversal')"), ("S", "Rebill / Bill Now"), ("A", "Corrected invoice shown")],
    "6.4": [("C", "Wants even payments"), ("A", "Budget billing: simulate"), ("S", "isu_c4c_v2_budget_bill_plan create / edit"), ("A", "Plan confirmed")],
    "6.5": [("A", "Requests charge / credit / refund"), ("S", "Manual posting request (isu_c4c_v2_manual_posting)"), ("S", "SvC approval step by amount band (D9 optional)"), ("S", "Posting executed; status back to SCv2")],
    "7.1": [("C", "Asks balance / payment"), ("A", "Financials: open items, aging, payments"), ("S", "FI-CA account balance and documents"), ("A", "KPI cards and answer")],
    "7.2": [("C", "Pays by card with agent"), ("A", "Card payment by link to the PCI hosted page (G11 optional)"), ("P", "SEW authorises card"), ("S", "Payment posted via SEW interface"), ("A", "Payment visible in Financials")],
    "7.3": [("C", "Cannot pay in full"), ("A", "Payment arrangement: promise to pay / instalment"), ("S", "Eligibility and creation (isu_c4c_v2 services)"), ("S", "Dunning adjusted"), ("A", "Confirmation")],
    "7.4": [("C", "Enrolled in PromisePay"), ("P", "PromisePay plan"), ("I", "Locks / balances via Integration Suite"), ("A", "Enrolment visible as lock / alert")],
    "7.5": [("S", "Deposit calculated at move-in"), ("A", "Security deposit view"), ("S", "Release / partial release / reverse"), ("A", "Customer informed")],
    "7.6": [("C", "Asks about disconnection"), ("A", "Dunning history and simulation"), ("S", "Dunning / disconnection documents"), ("A", "Disconnection Documents tab (view)")],
    "7.7": [("A", "Returns and write-offs view"), ("S", "Returned payment / write-off"), ("S", "Refund via payment run"), ("P", "City Finance (MUNIS) pays refund")],
    "8.1": [("C", "Reports issue / requests service"), ("A", "Service order from case (type, premise, product)"), ("I", "SAP-delivered service-order integration (configuration)"), ("S", "Maintenance service order → PM order"), ("A", "S/4 order number on SCv2 order")],
    "8.2": [("S", "PM order released"), ("I", "PM order to Clevest"), ("P", "Clevest dispatch and completion"), ("S", "Completion on PM / service order"), ("A", "Status back on SCv2 order")],
    "8.3": [("C", "Water-quality complaint"), ("A", "Water-quality case with intake form"), ("A", "Service order: water-quality visit"), ("S", "PM order → Clevest"), ("A", "Result and regulatory review")],
    "8.4": [("C", "Backflow / LCRR inquiry"), ("A", "Backflow case"), ("S", "Device data in S/4 EAM (deep link)"), ("A", "Resolution and letter")],
    "8.5": [("S", "Order status / dates change"), ("I", "ServiceOrderNotification_Out"), ("A", "SCv2 order status updated"), ("A", "Autoflow updates case, e-mails customer")],
    "9.1": [("A", "Request letter in S/4 by link (D3); from case D7 optional"), ("I", "Letter request to S/4"), ("S", "FI-CA correspondence + Adobe form"), ("P", "Datamatx print or e-mail"), ("A", "Correspondence history (isu_c4c_v2_corresp_hist_get)")],
    "9.2": [("C", "Uses SEW portal"), ("P", "SEW calls S/4 APIs (outside SvC)"), ("S", "Same move / billing rules as agents"), ("A", "Exception → ZMOV case")],
    "9.3": [("C", "Calls IVR"), ("P", "Zoom IVR calls S/4 APIs (outside SvC)"), ("S", "Balance, last payment, promise to pay"), ("C", "Self-service or transfer to agent")],
    "9.4": [("C", "Chooses paperless"), ("A", "Invoice delivery method on CA"), ("S", "E-bill instead of print"), ("A", "Confirmation")],
    "10.1": [("P", "HRSD / JCSA / York request"), ("S", "Third-party disconnection document"), ("A", "Visible in Disconnection Documents tab"), ("A", "Dispute as case")],
    "10.2": [("C", "Requests new connection"), ("A", "Intake case → chargeable service order"), ("S", "Maintenance service order / PM order"), ("P", "Cityworks / Engineering"), ("S", "Billing document → FI-CA")],
    "10.3": [("P", "Main break reported (Cityworks)"), ("A", "Parent case; customer cases linked"), ("A", "Mass interaction handling"), ("A", "Completion notifies all customers")],
    "11.1": [("A", "Cases and interactions"), ("A", "SvC standard analytics (configuration)"), ("A", "Supervisor dashboards: SLA, backlog, agents")],
    "11.2": [("S", "Move documents"), ("S", "S/4 CDS analytical query (configuration)"), ("A", "Move / portal statistics tile")],
}

REF_SCV2 = "SAP: Introduction to SAP Service Cloud Version 2 – Onboarding, Set Up and Fundamentals (SAP Learning, Sept 2025)"
REF_INT = "SAP: SAP Service Cloud Version 2 Utilities Integration with SAP S/4HANA (SAP Help, 2025-08-25)"
REF_API = "SAP: API for Utilities / APIs for Providing Utilities Customer Data to Other Systems (SAP Help)"
REF_S4U = "SAP: Exploring Business Processes in SAP S/4HANA Utilities (SAP Learning)"
SAPREF = {
    "1": [f"{REF_SCV2}, p. 5–7 (agent desktop, channels, routing, knowledge); alerts p. 37–38", f"{REF_INT}, §3.1 Configuration in SCv2 (agent desktop, p. 15–16)"],
    "2": [f"{REF_SCV2}, p. 7, 62, 72–74 (cases, service levels, routing, autoflow)", f"{REF_INT}, §3.2 (BPEM, p. 13)"],
    "3": [f"{REF_INT}, §3.2 Configuration in S/4HANA and §3.5 Replication of Master Data (p. 10, 20–27)", REF_S4U + " – business partner and contract account"],
    "4": [f"{REF_INT}, §3.1–3.2 (premise and move services, p. 5–17)", REF_S4U + " – move-in / move-out"],
    "5": [f"{REF_INT}, §3.2 (devices, alerts, p. 13)", REF_S4U + " – device management and AMI"],
    "6": [f"{REF_INT}, §3.2 (invoices, installment plans, BPEM, p. 12–13)", REF_S4U + " – billing and invoicing"],
    "7": [f"{REF_INT}, §3.2 (payments, dunning, p. 13)", REF_S4U + " – contract accounts receivable and payable"],
    "8": [REF_SCV2 + " – service management", "SAP: SAP Service Cloud V2 integration with SAP S/4HANA Service (service-order replication, SAP Help)"],
    "9": [REF_API, f"{REF_INT} – correspondence history"],
    "10": [REF_S4U + " – third-party disconnection", REF_SCV2 + " – cases"],
    "11": [REF_SCV2 + " – analytics", "SAP: CDS Views for SAP S/4HANA Utilities (SAP Help)"],
}


def sapref(ref):
    return SAPREF[ref.split(".")[0]]
