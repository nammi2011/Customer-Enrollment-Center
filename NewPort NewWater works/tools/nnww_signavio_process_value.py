# -*- coding: utf-8 -*-
"""NNWW – business value of every modelled process (used by the Signavio overview deck).

BPD_VALUE[bpd]  = (why it matters to NNWW, what SAP Signavio gives the team, how to measure it)
PROC_VALUE[id]  = (what happens – plain language, why it matters to NNWW, Signavio benefit for the team)
TEAM_BENEFITS   = per NNWW team: what changes with SAP Signavio
"""

BPD_VALUE = {
    "BPD-01": (["Every bill, payment and service order depends on a correct customer, address and contract account",
                "Bad master data is the root cause of returned mail, misdirected bills and duplicate accounts"],
               ["One agreed way to create and change customers, addresses and payment methods",
                "Data-owner roles visible on each step; dictionary of SAP objects shared by business and IT"],
               ["Duplicate business partners created per month", "Returned mail / address validation failures", "Paperless and ACH adoption rate"]),
    "BPD-02": (["Starting and stopping water is the most frequent customer request and the first impression of NNWW",
                "Errors here create wrong final bills, unbilled usage and avoidable truck rolls"],
               ["Guided move steps, deposit and field-order rules (D01, D02) shown as models and decision tables",
                "Journeys J1 / J2 link the customer view to the process; new CSRs train from the hub"],
               ["Move-in cycle time", "Move-ins needing a field visit", "Final bills issued on time"]),
    "BPD-03": (["Every follow-up that cannot be finished at first contact becomes a case; every other BPD uses this case model",
                "Consistent case types, routing and service levels decide whether issues are solved on time"],
               ["Case types, routing (D05) and service levels (D04) documented once and kept in step with configuration",
                "Supervisors see the same flows the agents follow; changes go through approval"],
               ["Case SLA met", "Case backlog age by team", "Complaint responses within policy time"]),
    "BPD-09": (["The contact centre is where customers judge NNWW; every call, e-mail, chat and walk-in starts here",
                "Contacts can only be counted and improved if every contact is recorded with a reason"],
               ["Call handling with CTI, channels, Interaction Log and alerts modelled once for agents, IT and the Zoom vendor",
                "Interaction steps can be compared with process mining on interaction and case data"],
               ["First-contact resolution", "Calls with screen-pop", "Contacts with a recorded reason"]),
    "BPD-04": (["Billing questions and corrections drive the largest share of repeat contacts",
                "Correct, explainable bills protect revenue and customer trust"],
               ["Clear split of what the agent does in SCv2 and what the billing team does in S/4",
                "Approval steps for charges and credits are visible and auditable"],
               ["Bill exception ageing", "Rebills per 1,000 bills", "High-bill contacts within 60 days"]),
    "BPD-05": (["Cash collection and fair, rule-based disconnection are both a revenue and a reputational topic",
                "Third-party jurisdictions (HRSD, JCSA, York County) add rules that must be applied consistently"],
               ["Collections path from dunning to disconnection and reconnection modelled end to end, with the D03 rules",
                "Payment-plan and deposit steps visible to CSRs and auditors alike"],
               ["Dunning-to-disconnection lead time", "Reconnection within 24 h", "Promise-to-pay kept rate"]),
    "BPD-06": (["Meters, usage and field work connect the office with the field; delays here are felt at the customer's door",
                "AMI changes how NNWW answers usage, leak and reconnect questions"],
               ["Service-order determination (D06) and the hand-off to Clevest shown in one flow",
                "Field and office teams share the same model of each order type"],
               ["Service order cycle time", "Orders without a field visit", "Implausible reads per 1,000 reads"]),
    "BPD-07": (["Water quality and backflow are public-health and regulatory obligations (incl. LCRR)",
                "Every complaint must be traceable from first contact to closure"],
               ["Regulatory steps flagged with the 'Regulatory relevance' attribute for audit focus",
                "Case routing and service levels (D04, D05) documented for inspectors and the water quality team"],
               ["Water quality cases closed within SLA", "Repeat complaints per area", "Backflow test compliance"]),
    "BPD-10": (["New connections bring new revenue and need New Services, Engineering, Distribution, Accounting and Customer Service",
                "Fees must be paid before work starts; today the request lives in a shared mailbox and a shared drive"],
               ["One case per request from intake to move-in, with the payment gate and every hand-off in one flow",
                "The as-is NSI flows and the to-be steps T01–T20 can be compared side by side"],
               ["Request-to-install cycle time", "Orders released before payment (target 0)", "Days from Cityworks closure to move-in"]),
    "BPD-08": (["Letters, MiPortal and the IVR handle contacts without an agent – the cheapest and fastest channel",
                "Self-service only works if the back-end process is as reliable as an agent"],
               ["Self-service and agent processes modelled side by side, so the same rules apply in both",
                "Channel adoption can be measured per process"],
               ["Self-service share of moves and payments", "IVR containment rate", "Letters requested per 1,000 accounts"]),
    "AMI-BPD-01": (["133,500 meters and endpoints must be paired correctly before any AMI read or command can be trusted",
                    "Device and endpoint errors flow straight into bills and remote commands"],
                   ["Install, replace and remove (EG31 / EG30 / EG32) and the Sentryx sync modelled in one place",
                    "Meter shop, field and AMI operations see who does each step"],
                   ["Device sync errors per 1,000 devices", "Daily reconciliation discrepancies", "Install-to-AMI-active time"]),
    "AMI-BPD-02": (["Daily AMI reads replace manual routes and are the basis of every bill",
                    "Missing or implausible reads mean estimated bills and customer contacts"],
                   ["Read flow, validation tolerances (D07) and estimation rules shown together",
                    "Exceptions and who fixes them are explicit"],
                   ["AMI read completeness by 06:30", "Estimated reads", "Implausible reads resolved within 2 days"]),
    "AMI-BPD-03": (["Remote disconnection and reconnection is the most sensitive AMI process – wrong commands affect households",
                    "Notice, approval and fallback rules must be applied every time"],
                   ["D03 routing rules, dual approval and the emergency stop modelled and approved by process owners",
                    "Auditable trail of who changed which rule and when"],
                   ["Command success within 30 minutes", "Reconnection within 24 h", "Fallbacks to field visit"]),
    "AMI-BPD-04": (["Leak and high-usage alerts let NNWW warn customers before a high bill arrives",
                    "Storm mode and valve-mismatch handling protect the network and the contact centre"],
                   ["Alert classification and who acts on each alert visible end to end",
                    "Linked to journey J5 'High bill or leak' to show the customer impact"],
                   ["Leak alerts acted on within 72 h", "High-bill contacts after an alert", "Valve mismatches open"]),
    "AMI-BPD-05": (["AMI operations keep reads, commands and events flowing every day",
                    "Monitoring and audit evidence are needed for compliance and for trust in the data"],
                   ["Monitoring routines and the operations cockpit documented as repeatable procedures",
                    "Audit and retention steps explicit for compliance reviews"],
                   ["Messages in error per day", "Command audit completeness", "Mean time to resolve AMI errors"]),
}

PROC_VALUE = {
    # BPD-01 Customer and Account Master Data
    "3.1": ("CSR creates or changes the customer and contacts; the record replicates to S/4", "One clean customer record drives every bill, letter and order", "Duplicate-check and data-owner steps visible; one standard for all CSRs"),
    "3.2": ("Address entered and validated through SAP DQM before saving", "Wrong addresses cause returned mail and missed notices", "Shows where validation happens and who fixes failures"),
    "3.6": ("Agent opens the premise to see services, customers, owner and meter", "Fast answers about a property without switching systems", "Training aid: what the premise view shows and when to use it"),
    "3.7": ("Consent and contact preferences captured and kept current", "Customers are contacted only the way they agreed to", "Consent steps documented for privacy and audit reviews"),
    "3.3": ("Contract account created or changed: bill delivery, address, correspondence", "The contract account controls how a customer is billed and contacted", "Clear rules for when a new account is needed vs. reusing one"),
    "3.4": ("Bank data and ACH direct debit set up or changed", "ACH lowers collection cost and late payments", "Shows control points for bank data changes (fraud risk)"),
    "3.5": ("Locks and billing blocks reviewed, set or released", "Wrong or forgotten locks delay bills or dunning", "Owner and reason for each lock type visible to everyone"),
    "9.4": ("Customer enrolled in paperless / e-bill", "Saves print and postage; faster delivery", "Adoption can be tracked per channel with process mining"),
    # BPD-02 Move-In, Move-Out and Transfer
    "4.1": ("Guided move-in: dry-run, rate, contract account, deposit, fee, field work if needed", "The most common request; sets up correct billing from day one", "Deposit (D02) and field-order (D01) rules visible; cycle time measurable"),
    "4.5": ("Sewer and solid-waste services handled during a move (Newport News, Hampton, HRSD)", "Missing services mean unbilled sewer or solid-waste revenue", "Open design point made visible for SAP confirmation and sign-off"),
    "4.8": ("Rate category changed for an installation", "Wrong rate means wrong bills for the life of the account", "Approval and validation steps shown; changes auditable"),
    "4.2": ("Guided move-out: final read, final bill, final-account handling", "Accurate final bills protect revenue and avoid disputes", "Final-read and dunning hand-off visible; time-to-final-bill measurable"),
    "4.3": ("Customer moves from one NNWW premise to another, incl. deposit transfer", "One transaction instead of two keeps the customer and deposit together", "Shows the deposit transfer and field-order rules in one flow"),
    "4.4": ("Move date changed or a move reversed", "Corrections are frequent and easy to get wrong", "Exception path documented so CSRs handle it the same way"),
    "4.6": ("Owner / landlord allocated to vacant premises", "Vacant usage is billed to the owner instead of being lost", "Back-office steps visible to the front office"),
    "4.7": ("Hydrant, bankruptcy and mass moves handled in the back office", "Rare but high-value cases need a reliable procedure", "Written procedure available when the expert is away"),
    # BPD-09 Agent Desktop, Channels and Contact Center (1.x, 11.x) and BPD-03 Case Management and Complaints (2.x)
    "1.1": ("Call arrives from the IVR; the customer record pops on screen", "Saves time on every call; customer does not repeat details", "Shows the hand-off between IVR, CTI and agent"),
    "1.2": ("Agent finds and verifies the customer", "Protects customer data; prevents work on the wrong account", "Verification rules documented for training and audit"),
    "1.3": ("Every contact logged to one customer timeline", "Anyone can see the full history of the customer", "Basis for process mining of customer contacts"),
    "1.4": ("E-mail and chat received, queued and routed", "Written channels handled with the same standards as calls", "Routing rules visible; queues can be compared with process mining"),
    "1.5": ("Agent calls back or contacts the customer", "Closing the loop prevents repeat calls", "Callback standards documented; follow-up rate measurable"),
    "1.7": ("Knowledge articles and AI assist help the agent answer", "Consistent answers and faster onboarding of new CSRs", "Process models link to work instructions in the hub"),
    "1.8": ("Proposal SC-I07: customer texts NNWW; interaction and case created without an agent", "Customers report leaks without calling; fewer calls at peak times", "Shows the SMS path and the hand-off to the case queue; adopted only if NNWW agrees (IN-16)"),
    "1.9": ("Conditional SC-I08: agent cases without a contact get an interaction automatically", "Contact counts are complete for staffing and reports", "Shows when the flow runs and how the gap is measured (IN-18)"),
    "2.1": ("Case created with the right NNWW case type and category", "Correct category drives routing, SLA and reporting", "Case catalogue and routing rule (D05) owned and approved"),
    "2.2": ("Case routed to a team, SLA tracked, escalated when late", "Customers get answers within committed times", "SLA rules (D04) transparent; breaches found with process mining"),
    "2.5": ("Cases created automatically from system events (leak alert, bankruptcy, plan cancelled)", "No event is lost between systems", "Shows which events create cases and who works them"),
    "2.4": ("Complaints, claims and compliments captured and approved", "Complaints are a regulatory and reputational risk", "Approval step and follow-up letter documented"),
    "1.6": ("Alerts on the account warn the agent (collections, safety, critical need)", "Protects vulnerable customers and field staff", "Alert types and their meaning in one place"),
    "11.1": ("Contact-centre KPIs and case dashboards reviewed", "Managers steer staffing and quality", "KPIs defined once and linked to the process they measure"),
    "11.2": ("Move and portal statistics reported", "Shows channel shift and workload trends", "Links reports to the move and portal processes"),
    # BPD-04 Billing Inquiries, Corrections and Exceptions
    "6.1": ("Agent explains the bill and sends a copy", "The most common billing call", "Standard explanation path; feeds the bill-explanation journey (J3)"),
    "6.2": ("High-bill investigation using consumption and AMI usage", "High bills are the top complaint driver", "Investigation steps and leak checks standardised"),
    "6.3": ("Bill reversed and rebilled after an error", "Fixes errors fast and protects revenue", "Approval and root-cause steps visible; rebill volume measurable"),
    "6.4": ("Budget billing plan simulated, created or changed", "Spreads cost for customers; steadier cash for NNWW", "Eligibility and plan rules documented"),
    "6.5": ("Manual charge or credit posted with approval", "Manual postings are an audit and fraud risk", "Approval limits and approvers visible"),
    "2.3": ("Back-office exceptions (BPEM) seen by the agent and worked in S/4", "Exceptions block bills until someone resolves them", "Ownership and ageing of exceptions measurable"),
    # BPD-05 Payments, Collections and Third-Party Jurisdictions
    "7.1": ("Agent shows balance, open items and payments", "Frequent call; accurate answers reduce disputes", "Standard path; easy to train"),
    "7.2": ("Agent takes a one-time card or ACH payment", "Fast payment avoids dunning and disconnection", "Shows that card data stays out of SCv2 (PCI control)"),
    "7.3": ("Promise to pay or instalment plan agreed", "Keeps customers connected while protecting cash", "Plan rules and approval limits documented"),
    "7.4": ("Customer enrolled in a PromisePay payment plan", "Third-party plans need clean hand-offs", "Vendor hand-off and lock handling visible"),
    "7.5": ("Security deposit calculated, released or refunded", "Protects revenue from high-risk accounts", "Deposit rule D02 transparent to agents and auditors"),
    "7.6": ("Agent explains dunning and disconnection status", "Customers at risk of losing water need clear answers", "Shows the same rules as the remote disconnection process (D03)"),
    "7.7": ("Returned payments, write-offs and refunds handled", "Direct financial impact; City Finance hand-off", "Controls and hand-off to MUNIS documented"),
    "7.8": ("Agency pledge or payment guarantee recorded and followed up", "Protects vulnerable customers from disconnection while aid is pending", "Pledge rules and the hold on dunning visible in one flow"),
    "10.1": ("Cut-off and reconnect requests from HRSD, JCSA and York County", "Agreements with other jurisdictions must be honoured", "Partner-specific rules visible in one model"),
    # BPD-06 Metering, AMI and Field Service Orders
    "5.1": ("Customer-provided meter read entered and validated", "Avoids estimated bills where AMI is not available", "Validation rules and reasons documented"),
    "5.2": ("Agent shows billed and hourly AMI usage", "Answers usage questions on the first call", "Shows which data source answers which question"),
    "5.3": ("Agent pings the AMI meter and checks status", "Confirms a meter problem before sending a truck", "Avoided truck rolls measurable"),
    "5.4": ("Remote reconnect after payment", "Water back on quickly without a field visit", "Same rules as AMI reconnection; time-to-restore measurable"),
    "5.5": ("Leak, continuous-flow or tamper alert followed up", "Prevents water loss and high bills", "Alert-to-action path visible; links to journey J5"),
    "5.6": ("Implausible reads re-read or meter tested", "Wrong reads mean wrong bills", "Tolerance rule D07 visible; re-read volume measurable"),
    "8.1": ("Customer request turned into a field service order", "Right order type first time avoids repeat visits", "Order determination D06 transparent"),
    "8.2": ("Order dispatched to Clevest and completed in the field", "Field productivity and customer appointments", "Office-field hand-off documented; cycle time measurable"),
    "8.5": ("Customer told about order status", "Fewer 'where is my technician' calls", "Notification points documented"),
    # BPD-10 New Services and Development Requests
    "10.2": ("New service or development request taken in as one case and followed to move-in", "New connections bring new revenue and need many teams", "Hand-offs between New Services, Engineering, Distribution and Customer Service visible"),
    "10.2.1": ("Full new service for an undeveloped lot: fee sheet, payment, order, installation", "Largest fee and longest lead time of all requests", "Payment gate before order release shown as a step; cycle time measurable"),
    "10.2.2": ("Meter set on an existing tap with the System Development Fee", "Fee must be posted before the meter is set", "Same case flow as NSI, shorter path; fee posting step documented"),
    "10.2.3": ("Existing service moved less than 5 feet for a fee", "Small job that is easy to lose between office and field", "Request, fee and field order traceable in one model"),
    "10.2.4": ("Water service cut off before a building is demolished", "Safety of the demolition and a clean account closure", "Account closure and field order linked in one flow"),
    "10.2.5": ("Hydrant flow test requested, charged and carried out", "Fire-protection design depends on the result", "Engineering and New Services hand-off documented"),
    "10.2.6": ("Lot numbers replaced by addresses on the taps of a subdivision", "Wrong tap data blocks later move-ins", "Master-data step and its owner visible"),
    "10.2.7": ("Verified tap orders released to the field", "Controls when Distribution starts work", "Release rule documented; released orders measurable"),
    "10.2.8": ("Installed service closed in Cityworks, checked in S/4 and moved in", "Billing starts only after move-in", "Closure-to-move-in time measurable; meter programming notice documented"),
    "10.2.9": ("2-inch fire-sprinkler service with detector check set up", "Special device and rate set-up that is rarely done", "Rare procedure kept as a model so it is done the same way each time"),
    "10.3": ("Main break or interruption reported and communicated", "Public-safety and mass-contact event", "Mass-interaction handling documented for emergencies"),
    # BPD-07 Water Quality, Backflow and Regulatory Cases
    "8.3": ("Water quality complaint captured, visited and resolved", "Public-health obligation and customer trust", "Regulatory steps flagged; SLA (D04) and routing (D05) visible"),
    "8.4": ("Backflow, cross-connection and lead (LCRR) questions handled", "Regulatory compliance for the drinking-water programme", "Evidence for inspectors; clear owner per step"),
    # BPD-08 Customer Communications and Self-Service
    "9.1": ("CSR requests one of 13 standard letters", "Letters are often legal or regulatory notices", "Letter catalogue linked to the processes that use it"),
    "9.2": ("Customer self-serves on MiPortal (account, bills, payments, plans, moves, requests)", "Cheapest channel and available 24/7", "Same rules as the agent process; channel share measurable"),
    "9.3": ("Customer self-serves in the IVR (balance, payment, arrangement)", "Reduces queue times in the contact centre", "Containment and hand-off to an agent visible"),
    # AMI-BPD-01 AMI Device and Endpoint Lifecycle
    "A1.1": ("Meter created with its AMI category and capabilities", "Wrong device data blocks reads and commands", "Master data standard documented for the meter shop"),
    "A1.2": ("Meter installed and paired with its endpoint", "Pairing errors send reads to the wrong account", "Install steps for field and office in one flow"),
    "A1.3": ("Meter replaced (EG30), removed or retired", "Final reads and endpoint retirement must be exact", "Replacement procedure shared by field and AMI operations"),
    "A1.4": ("Endpoint registered on the network and set AMI-active", "Only registered meters can be read and commanded", "Error handling and owners visible"),
    "A1.5": ("Device changes synchronised to Sentryx every 15 minutes", "Keeps SAP and the head-end in step", "Shows the automated sync and its monitoring"),
    "A1.6": ("Daily reconciliation of devices and valve states with Sentryx", "Catches mismatches before they affect bills or commands", "Discrepancy handling and owners documented"),
    # AMI-BPD-02 AMI Meter Reading and Validation
    "A2.1": ("Daily midnight reads loaded for all meters by 06:00", "Basis for every bill and usage view", "Timing and error path visible; completeness measurable"),
    "A2.2": ("Bill-cycle reading orders filled from the midnight read", "Bills go out on time with actual reads", "Shows how AMI replaces route reading"),
    "A2.3": ("Reads validated; exceptions sent to monitoring", "Stops wrong reads before billing", "Validation tolerance D07 transparent"),
    "A2.4": ("On-demand read requested from the meter", "Answers a customer or a move without a truck", "Use cases and limits documented"),
    "A2.5": ("Corrected reads sent back to Sentryx", "Keeps portal usage and billing consistent", "Correction responsibility clear"),
    "A2.6": ("Missing reads estimated; on-demand read after repeated estimates", "Limits estimated bills and complaints", "Estimation policy visible; estimate rate measurable"),
    # AMI-BPD-03 Remote Disconnection and Reconnection
    "A3.1": ("Remote disconnection created from dunning for non-payment", "Revenue protection with strict rules", "D03 routing rules approved and auditable"),
    "A3.2": ("Customer notified before disconnection; release gate", "Required notice protects customers and NNWW", "Notice step cannot be skipped; evidence for audits"),
    "A3.3": ("Remote reconnection after payment", "Water restored the same day", "Reconnection time measurable with process mining"),
    "A3.4": ("Remote reads and valve actions during move-in and move-out", "Moves without field visits", "Links to move processes and rule D01"),
    "A3.5": ("Commands rescheduled or cancelled (weather, holidays, payments)", "Protects customers on restricted days", "Re-dating rules documented and approved"),
    "A3.6": ("Failed remote command falls back to a Clevest field order", "No customer left in the wrong state", "Fallback thresholds and owners visible"),
    "A3.7": ("Dual approval, command hold and emergency stop", "Prevents mass errors and wrongful disconnections", "Control design documented for auditors and the board"),
    # AMI-BPD-04 AMI Events, Leak and High-Usage Alerts
    "A4.1": ("Leak and continuous-flow alerts classified and followed up", "Saves water and prevents high bills", "Alert-to-action path visible; 72-hour target measurable"),
    "A4.2": ("High-usage alert and customer notification", "Customers act before the bill arrives", "Opt-in and suppression rules documented"),
    "A4.3": ("Meter and network events processed", "Events show tampering, faults and outages", "Event types and their actions in one place"),
    "A4.4": ("Storm mode for mass communication loss", "Avoids thousands of cases during an outage", "Mass-event procedure ready before it is needed"),
    "A4.5": ("Unexpected valve state change investigated", "Protects network integrity and billing", "Hold and reconciliation rules documented"),
    # AMI-BPD-05 AMI Operations, Monitoring and Analytics
    "A5.1": ("AMI messages and commands monitored daily", "Errors found before customers notice", "Daily monitoring routine documented"),
    "A5.2": ("Operations cockpit shows reads, commands, events per device", "One view for AMI operations", "Cockpit use linked to each process"),
    "A5.3": ("Customer usage shown in the portal and to agents", "Customers understand their consumption", "Data path from meter to portal visible"),
    "A5.4": ("AMI KPIs and analytics reported", "Management sees AMI value and issues", "KPIs linked to the processes they measure"),
    "A5.5": ("Command audit and 7-year retention", "Compliance evidence for every disconnection", "Audit trail requirements documented"),
    "A5.6": ("Meter status query / operational ping", "Quick health check before action", "When to ping vs. send a truck documented"),
}

TEAM_BENEFITS = [  # team, what changes with SAP Signavio, example
    ("Customer Service (CSRs, supervisors)", "One place to look up how each request is handled; new CSRs learn from the hub", "4.1 Move-in model and journey J1 used in CSR training"),
    ("Billing", "Agreed hand-offs between agent and billing team; approval rules visible", "6.3 Rebill and 6.5 Manual charges with approval steps"),
    ("Credit & Collections", "Collections and disconnection rules transparent and auditable", "D03 Remote disconnection routing, 7.3 Payment plans"),
    ("Field Services", "Order types and office-field hand-offs clear; fewer repeat visits", "D06 Service order determination, 8.2 Clevest dispatch"),
    ("Metering & AMI", "Device, read and command procedures documented end to end", "A1.3 Meter replacement (EG30), A2.3 Read validation"),
    ("Water Quality / Cross-Connection", "Regulatory steps and evidence in one model", "8.3 Water quality complaints, 8.4 Backflow and LCRR"),
    ("NNWW IT", "Configuration and integrations traced to the process they support", "FRICE-W items (SC-E…, AM-E…) linked to each model"),
    ("Leadership", "Measured process performance after go-live; facts for decisions", "Move-in cycle time, reconnection within 24 h, read completeness"),
]


# ------------------------------------------------------------------ PI deck helpers
def _bpds():
    import nnww_signavio_bpmn as B
    return {g["bpd"]: g for g in B.architecture()}


def pi_value_rows(bpds):
    """Build PIs: why the BPDs built in this PI matter."""
    G = _bpds()
    return [(f"{b} {G[b]['title']}", "; ".join(BPD_VALUE[b][0]), "; ".join(BPD_VALUE[b][2])) for b in bpds]


def pi_proc_rows(bpd):
    """Build PIs: every process of one BPD – what happens, why it matters, Signavio benefit."""
    import nnww_signavio_bpmn as B
    g = _bpds()[bpd]
    return [(f"{p['id']} {B.short(p['name'])}", *PV_ROW(p["id"])) for a in g["areas"] for p in a["procs"]]


def PV_ROW(pid):
    return PROC_VALUE[pid]


def test_value_rows(bpds):
    """PI 3: business value each BPD must prove in UAT, and the KPIs to baseline."""
    G = _bpds()
    return [(f"{b} {G[b]['title']}", BPD_VALUE[b][0][0], "; ".join(BPD_VALUE[b][2]), G[b]["owner"]) for b in bpds]


def deploy_value_rows(bpds):
    """Deploy: value to watch in hypercare per BPD."""
    G = _bpds()
    return [(f"{b} {G[b]['title']}", "; ".join(BPD_VALUE[b][2]), G[b]["owner"]) for b in bpds]
