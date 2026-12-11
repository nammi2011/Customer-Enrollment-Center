# -*- coding: utf-8 -*-
"""NNWW - SCv2 BPD Workshop Pack: per consolidated BPD - processes explained, SAP model object,
fit-to-standard rating, FRICE-W details (developments + legacy objects replaced), workshop plan and
pre-workshop questionnaire. Also writes the questionnaire workbook (xlsx) for NNWW to complete.

Data is taken from the Solution Design generator (processes, developments), the BPD catalogue
generator (BPDs, consolidation, forms / documents) and the RICEFW register.

Usage: python build_nnww_scv2_bpd_workshop_pack.py
"""
import os, sys, re, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as A
A.hook_saves()  # any earlier SC ID in saved files → master list D1–D9, G10–G12
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT_DOC = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_SCv2_BPD_Workshop_Pack_v1.3.docx")
OUT_BL = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_SCv2_SAFe_Backlog_v1.1.xlsx")
OUT_XLS = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.2.xlsx")


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
CAT = load("build_nnww_scv2_bpd_catalogue.py", "D = BrandedDoc(")
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
REG = SD["REG"]
BPDS = {b[0]: b for b in CAT["BPDS"]}
CONS = CAT["CONSOLIDATED"]
FD = CAT["FD_BPD"]
def nums(txt):
    out = set()
    for a, b in re.findall(r"#(\d+)(?:\s*–\s*#(\d+))?", txt or ""):
        out.update(range(int(a), int(b) + 1) if b else [int(a)])
    return out

SAP_OBJ = {
    "1.1": "Agent Desktop – live activity (CTI widget)", "1.2": "Customer search, Customer Hub, ISU object search", "1.3": "Interactions and timeline",
    "1.4": "E-mail channels, chat", "1.5": "Activities (tasks, phone calls)", "1.6": "Business alerts (external / internal)", "1.7": "Knowledge base, generative AI",
    "2.1": "Case – case types, service catalog", "2.2": "Case – service levels, routing, autoflow", "2.3": "Contract account – Exceptions (BPEM)",
    "2.4": "Case (complaint) + approval", "2.5": "Case / interaction API from S/4 events", "3.1": "Account, Individual Customer, Contact (BP replication)",
    "3.2": "BP address; S/4 regional structure", "3.3": "Contract account", "3.4": "Contract account – Bank Data", "3.5": "Contract account – Locks",
    "3.6": "Premise", "3.7": "Consent, communication preferences", "4.1": "Move-in (Move Integration Service)", "4.2": "Move-out", "4.3": "Transfer",
    "4.4": "Premise – Moving In & Out (date change, reversal)", "4.5": "Move-in services per division", "4.6": "S/4 owner allocation", "4.7": "S/4 move-in / move-out (back office)",
    "4.8": "Rate category change", "5.1": "Premise – meter reading", "5.2": "Premise – Services / consumption", "5.3": "Premise – AMI ping",
    "5.4": "Premise – AMI remote reconnect", "5.5": "S/4 AMI events → BPEM → case", "5.6": "S/4 BPEM / meter-reading correction", "6.1": "Contract account – Invoices",
    "6.2": "Case (high bill) + consumption", "6.3": "Financials – invoice reversal / rebill", "6.4": "Payment Arrangements – budget billing",
    "6.5": "Financials – manual posting + approval", "7.1": "Financials – open items, payments", "7.2": "Make payment (one-time payment)",
    "7.3": "Payment Arrangements – promise to pay, instalment plan", "7.4": "PromisePay (external) + locks", "7.5": "Security deposit",
    "7.6": "Collections – dunning, disconnection documents", "7.7": "Collections – returns, write-offs; S/4 refunds", "8.1": "Service order → S/4HANA Service MSO → PM order",
    "8.2": "PM order ↔ Clevest", "8.3": "Case (water quality) + service order", "8.4": "Case (backflow) + S/4 EAM", "8.5": "Service-order status + autoflow",
    "9.1": "Correspondence history + letter request service", "9.2": "S/4 APIs (SEW) + case", "9.3": "S/4 APIs (IVR)", "9.4": "Contract account – invoice delivery",
    "10.1": "S/4 third-party disconnection documents", "10.2": "Case + service order (new connection)", "10.3": "Case (parent–child)",
    "11.1": "SCv2 analytics (SAC stories)", "11.2": "S/4 CDS analytics",
}


def fit(p):
    f, dev = p[2], p[4]
    has = dev not in ("—", "", None)
    return {
        "STD": "Fit – standard" + (" + extension" if has else ""),
        "CFG": "Fit – configuration" + (" + extension" if has else ""),
        "S4": "Fit – S/4 standard (from SCv2)" + (" + deep link" if has else ""),
        "EXT": "Gap – NNWW extension",
        "3P": "Fit – partner system via Integration Suite",
    }[f]


# ------------------------------------------------------------------ workshops & questionnaires
# per BPD: list of (workshop title, type, processes, duration, NNWW attendees), questions per workshop index
WS = {
    "BPD-01": [
        ("Customer model and business partner", "Fit-to-standard demo", "3.1, 3.6, 3.7", "3 h", "Customer Service leads, Billing, IT"),
        ("Addresses, identification, relationships, duplicates", "Design", "3.1, 3.2", "2 h", "Customer Service, Billing, IT (USPS tool owner)"),
        ("Contract account, payment methods and locks", "Fit-to-standard + design", "3.3, 3.4, 3.5, 9.4", "3 h", "Billing, Credit & Collections, Customer Service"),
        ("BPD-01 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver"),
    ],
    "BPD-02": [
        ("Move-in end to end", "Fit-to-standard demo", "4.1, 4.5, 4.8", "3 h", "Customer Service, Billing, Metering"),
        ("Move rules: deposit, order determination (D1) and move defaults", "Design (BRFplus)", "4.1, 4.2", "3 h", "Customer Service, Metering, Field Services, Credit"),
        ("Move-out and final account", "Fit-to-standard + design", "4.2", "2 h", "Customer Service, Billing, Collections"),
        ("Transfers, date changes, reversals and exceptions", "Design", "4.3, 4.4, 4.6, 4.7", "3 h", "Customer Service back office, Billing"),
        ("BPD-02 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver"),
    ],
    "BPD-03": [
        ("Contact center channels: phone / CTI, IVR hand-off, e-mail, chat", "Fit-to-standard demo", "1.1, 1.4, 1.5", "3 h", "Customer Service, IT telephony, contact-centre vendor"),
        ("Identification, timeline, knowledge and AI", "Fit-to-standard demo", "1.2, 1.3, 1.7", "2 h", "Customer Service leads, trainers"),
        ("Case framework I: case types, categories, statuses", "Design", "2.1, 2.5", "3 h", "Customer Service, Billing, Collections, Field, Water Quality"),
        ("Case framework II: service levels, routing, escalation, approvals", "Design", "2.2", "3 h", "Customer Service supervisors, Finance (approvals)"),
        ("Complaints, compliments and business alerts", "Design", "2.4, 1.6", "2 h", "Customer Service, Collections"),
        ("Forms, notes, attachments and library", "Design", "Shared design area", "2 h", "Customer Service, Records management, IT"),
        ("Supervision, quality and analytics", "Design", "11.1, 11.2", "2 h", "Customer Service management"),
        ("BPD-03 playback and sign-off", "Playback", "All", "2 h", "Approver + co-approver"),
    ],
    "BPD-04": [
        ("Bill inquiries and high-bill investigation", "Fit-to-standard demo", "6.1, 6.2, 6.4", "3 h", "Billing, Customer Service, Metering"),
        ("Bill corrections, adjustments and approvals", "Design", "6.3, 6.5", "2 h", "Billing, Finance"),
        ("Back-office exceptions (BPEM) follow-up", "Design", "2.3", "2 h", "Billing back office"),
        ("BPD-04 playback and sign-off", "Playback", "All", "1.5 h", "Approver"),
    ],
    "BPD-05": [
        ("Payments and payment arrangements", "Fit-to-standard demo", "7.1, 7.2, 7.3, 7.4", "3 h", "Credit & Collections, Customer Service, Finance, SEW"),
        ("Collections: dunning, disconnection, reconnection, holds", "Design", "7.6, 5.4", "3 h", "Credit & Collections, Field Services"),
        ("Deposits, returns, write-offs, refunds and third parties", "Design", "7.5, 7.7, 10.1", "2 h", "Credit & Collections, Finance, HRSD liaison"),
        ("BPD-05 playback and sign-off", "Playback", "All", "1.5 h", "Approver"),
    ],
    "BPD-06": [
        ("Metering and meter-reading inquiries", "Fit-to-standard demo", "5.1, 5.2, 5.3", "2 h", "Metering, Customer Service"),
        ("Implausible reads, meter tests and S/4 exception cases", "Design", "5.5, 5.6", "2 h", "Metering, Billing"),
        ("Service orders end to end (SCv2 → S/4HANA Service → PM → Clevest)", "Fit-to-standard demo + design", "8.1, 8.2, 8.5", "3 h", "Field Services, Customer Service, Clevest admin, IT"),
        ("Chargeable work, new service and construction", "Design", "10.2", "2 h", "Engineering / New Service, Billing, Finance"),
        ("Main breaks and service interruptions", "Design", "10.3", "1.5 h", "Field Services, Customer Service, Communications"),
        ("BPD-06 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver"),
    ],
    "BPD-07": [
        ("Water quality complaints and LCRR inquiries", "Fit-to-standard + design", "8.3", "2 h", "Water Quality, Customer Service, Compliance"),
        ("Backflow and cross-connection", "Fit-to-standard + design", "8.4", "2 h", "Cross-Connection Control, Customer Service"),
        ("BPD-07 playback and sign-off", "Playback", "All", "1.5 h", "Approver"),
    ],
    "BPD-08": [
        ("Correspondence, letters and e-mail notifications", "Fit-to-standard + design", "9.1", "2 h", "Customer Service, Billing, Communications"),
        ("SEW portal and IVR self-service", "Design", "9.2, 9.3", "3 h", "Customer Service, IT, SEW, IVR vendor"),
        ("BPD-08 playback and sign-off", "Playback", "All", "1.5 h", "Approver + co-approver"),
    ],
}
Q = {
    "BPD-01": [
        (1, "How many active customers do you have by type (residential, commercial, government, landlord / HOA), and how many contract accounts per customer at most?"),
        (1, "Who may create or change customers today (CSR, billing, back office) and does any change need approval?"),
        (1, "Which customer attributes do agents use daily (language, critical-need, bankruptcy, VIP)? Please list current Z-fields on BP / contract account."),
        (1, "How are consent and communication preferences (e-mail, SMS, paperless) captured today?"),
        (2, "How are authorised parties, property managers and landlord–tenant links recorded today? Approximate volumes?"),
        (2, "What identification is collected (driver licence, SSN last 4, PIN)? What is the masking and retention policy?"),
        (2, "How are duplicate customers detected and merged today? Known duplicate volume?"),
        (2, "Describe the USPS address process (frequency, exceptions, manual corrections, tables maintained)."),
        (3, "Which contract-account fields do agents change (invoice delivery, fixed address, payment method)? Any approvals?"),
        (3, "How is ACH / direct debit enrolled and verified? Who may add or remove bank details?"),
        (3, "Which lock types may agents set or remove (dunning, disconnection, invoice), and under which rules?"),
        (3, "When and why are contract accounts created outside a move today? Volume per month?"),
        (3, "Bankruptcy and deceased-customer handling: steps, evidence documents and owners."),
        (1, "Notes: which customer-level notes or remarks do agents keep today (CRM business-partner texts, ECC customer remarks)? Must they be migrated, and may agents edit or delete them?"),
    ],
    "BPD-02": [
        (1, "Monthly volumes of move-in, move-out and transfer by channel (agent, SEW portal, mass / apartment complexes)."),
        (1, "Move-date rules: backdating limit, future-date limit, same-day service, weekend / holiday handling."),
        (1, "Which services are set up per premise (water, sewer, solid waste) and how does this differ for Newport News, Hampton and HRSD customers?"),
        (1, "Welcome letters or confirmations sent at move-in and move-out?"),
        (2, "Security-deposit policy: who pays, amount basis, credit check source, waivers and approvers."),
        (2, "Service-order determination for the move rule (D1): when is it turn-on vs install meter? Hydrant rules? (AMI remote valve operations run in S/4 / Sentryx, outside the SvC scope.)"),
        (2, "Moves without a field visit: which move situations need no order and which need a field order (critical need, vacant premises, landlord revert)?"),
        (3, "Final-read method (AMI read in S/4, estimate or field), final-bill timing, final-account payment method and dunning procedure."),
        (3, "What happens to a premise after move-out – landlord revert, vacancy, turn-off?"),
        (4, "Frequency and authorisation of move-date changes and reversals; impact on issued orders."),
        (4, "Owner / landlord allocation: number of landlord agreements, automatic move-in to owner, maintenance process."),
        (4, "Hydrant accounts, bankruptcy moves, deceased customers, mass moves – steps and volumes."),
        (4, "Which documents are required for a move (lease, deed, ID) and where are they stored?"),
        (4, "Owner allocation: how many owner allocations are created or changed per month (new rental properties, owner changes, ended agreements)?"),
        (4, "Owner allocation: who creates and changes them today – CSRs during the call or the back office – and from which screen (CRM or ECC EC70 / EC71)?"),
        (4, "Owner allocation: how do landlords request a new or changed allocation – phone, e-mail, SEW portal or paper form – and is a document (deed, management agreement) required?"),
    ],
    "BPD-03": [
        (1, "Contact volumes by channel (calls ~9,600 / month, e-mail, chat, walk-in) and service hours."),
        (1, "Status of the contact-centre / IVR replacement: vendor, go-live date, data passed to the agent (ANI, account, intent)."),
        (1, "Shared mailboxes in use and what each is for."),
        (2, "Caller verification policy, including authorised parties and third-party callers."),
        (2, "Where are scripts and knowledge articles kept today and who maintains them?"),
        (2, "Which CRM interaction-record classes / actions are used, and how much history must be migrated?"),
        (3, "Top 20 contact reasons and which are completed at first contact vs handed off."),
        (3, "Which requests need back-office, field or approval follow-up today (candidates for case types)?"),
        (4, "Current teams / queues, skills, supervisor structure and escalation paths."),
        (4, "Response and resolution targets today (formal or informal) and any regulatory time limits."),
        (4, "Approval matrix: who approves what (adjustments, waivers, write-offs, holds)."),
        (5, "Complaint policy: formal complaints, City Council / regulator complaints, compliments handling."),
        (5, "Business alerts: please confirm the proposed catalogue A01–A12 (critical need, disconnection pending, bankruptcy, arrangement, cash only, estimated reads, lead service line, backflow overdue, open regulatory complaint, open high-bill case, invalid e-mail, authorised party) – wording, colour, owner and agent action. Is any alert missing?"),
        (6, "Paper or electronic intake forms used today; documents customers provide; retention rules; use of Laserfiche."),
        (7, "Reports and KPIs used today (AHT, FCR, backlog, SLA); who consumes them."),
        (6, "Notes: which CRM 7.0 text types are used today on interaction records and service requests (e.g. call note, internal note, reply, resolution)? Approximate volume, and which must be migrated? All migrated notes go to one read-only type ZMIG unless you need some kept separate (e.g. resolutions)."),
        (6, "Notes: which note types do agents need going forward (proposal: customer statement, internal, resolution, field note, regulatory)? Which are internal only and which may the customer see (e.g. SEW portal, letters)?"),
        (6, "Notes: edit and delete rules for audit – may an agent edit or delete their own note, only the latest one, or never? Who may correct someone else's note? Should a case allow only one resolution note?"),
        (6, "Notes: which case types need a note template so notes are written the same way (proposal: identity verification, high-bill investigation, leak adjustment, water-quality complaint, payment arrangement, disconnection hold, move details)? What must each template contain, who maintains the templates, and should any be limited to one team?"),
        (7, "Analytics: for each CRM report or dashboard used today, who uses it, how often and for what decision? Please share samples – each will be mapped to an SC V2 story, S/4HANA reporting or the contact-centre platform."),
        (7, "Analytics: which 3–5 dashboards must be ready on day one (proposal: supervisor backlog, SLA / regulatory deadlines, agent productivity, contact reasons, adjustments)? Which can follow after go-live?"),
        (7, "Analytics: which KPIs need data from outside SC V2 (telephony AHT / abandon rate, billing and payment figures)? Is there a City BI or data warehouse that should receive SC V2 data?"),
        (7, "Analytics: who may build stories (analyst, supervisor lead) and who only views them? Any reports that must not show agent-level performance?"),
    ],
    "BPD-04": [
        (1, "Top bill-inquiry reasons and monthly volumes; number of high-bill complaints."),
        (1, "High-bill investigation steps today and which consumption data agents need in SvC (billed consumption, reading history); AMI hourly data stays in Sentryx and is opened by link."),
        (1, "Budget-billing eligibility, enrolment and review rules."),
        (1, "Who answers sewer and solid-waste charge questions (NNWW vs HRSD vs City)?"),
        (2, "Adjustment types (leak, frozen pipes, cross meter, no basis, courtesy) with policy limits and approval matrix."),
        (2, "Rebill / cancel process: who performs it, volumes, controls."),
        (2, "Letters sent after adjustments or investigations."),
        (3, "BPEM case categories that need customer contact, and who works them."),
        (1, "CRM Billing Dashboard (RFP Attachment A, pp. 19 and 42): who uses it today (CSRs, billing team, back office) and how often? Please share screenshots of the selection screen and the result list."),
        (1, "CRM Billing Dashboard: which meter-reading actions are done from CRM today – enter, correct, reverse – and with which reading reasons?"),
        (1, "CRM Billing Dashboard: is it used per customer (from the customer screen) or as a worklist (for example all implausible reads for a route or portion)?"),
        (2, "CRM Billing Dashboard: are invoices created or reversed (full or partial) from CRM today, and which roles may do it?"),
    ],
    "BPD-05": [
        (1, "Payment channels and volumes (SEW portal, IVR, counter, ACH, mobile app, PromisePay)."),
        (1, "How agents take card payments today (SEW page?) and the PCI approach."),
        (1, "Promise-to-pay and instalment rules: eligibility, maximum terms, broken-promise handling, approvals."),
        (1, "PromisePay enrolment steps and data exchanged; how balances appear on the bill."),
        (2, "Dunning and disconnection policy: steps, notices, weather guard, critical-need / medical holds."),
        (2, "Disconnection and reconnection orders: dunning run vs agent request, reconnection fees, after-hours reconnect. (AMI remote operations run in S/4, outside the SvC scope.)"),
        (3, "Deposit interest and refund rules."),
        (3, "Returned-payment (NSF) handling, write-off approvals, refund process via City Finance / MUNIS."),
        (3, "HRSD, JCSA and York County requests: volumes, service levels, what agents do."),
        (1, "Customer timeline (information only, no case): should payments received (PromisePay, SEW portal, IVR) and broken payment arrangements show on the customer's timeline, or is the Contract Account view enough?"),
    ],
    "BPD-06": [
        (1, "Customer meter-read submissions: channels, validation, volumes."),
        (1, "Which meter data agents need in SvC (device, reading history, consumption)? Please confirm that AMI hourly usage, alarms and valve status stay in Sentryx / S/4 and are opened by link."),
        (2, "AMI events handled in S/4 / Sentryx (leak, continuous flow, tamper): should any of them reach SvC as a back-office case through S/4 events (D4), or are they handled fully outside SvC?"),
        (2, "Meter-test requests: fees, process, results letter."),
        (3, "Field order types today and monthly volumes; which start from a CSR and which are system-generated?"),
        (3, "Clevest: order types supported, status codes returned, cancellation behaviour, appointment windows."),
        (3, "Should customers receive appointment windows or order-status notifications?"),
        (4, "Chargeable services and price list (new connection, meter test, hydrant meter); billing method."),
        (4, "New service / construction intake: who, which data, role of Cityworks and Engineering."),
        (5, "Main-break and outage communication process; how affected customers are identified and notified."),
        (2, "Customer timeline (information only, no case): should leak or high-usage notices already sent to the customer by S/4 / Sentryx show on the customer's timeline, so agents see them before the customer calls? Which notice types?"),
        (3, "Customer timeline (information only, no case): should completed field orders (turn-on, meter exchange, repair) show on the customer's timeline with the completion date?"),
        (5, "Customer timeline (information only, no case): should outage or main-break notices show on the timeline of affected customers? Which system is the source (Cityworks, outage tool) and how are the affected premises identified?"),
    ],
    "BPD-07": [
        (1, "Water-quality complaint categories, volumes and regulatory response or reporting obligations."),
        (1, "Sampling process and how results are communicated to customers."),
        (1, "LCRR service-line inventory inquiries: data source, letters, customer requests."),
        (2, "Backflow: number of devices, test cycle, tester submissions, letter volumes, dispute handling."),
        (2, "Evidence and retention requirements for regulatory cases."),
    ],
    "BPD-08": [
        (1, "Which of the 13 CSR letters are still needed; triggers, approvals, print vs e-mail."),
        (1, "Branding and template standards for e-mail and letters; languages."),
        (1, "What correspondence history must agents see?"),
        (2, "SEW portal functions in scope and how exceptions are handled today (≈111,000 registered users)."),
        (2, "IVR self-service functions required in the new IVR (balance, last payment, arrangements, payment)."),
        (2, "Proactive notifications (outage, bill ready, payment due) – channels and owners."),
        (2, "Customer timeline (information only, no case): which SEW portal transactions (move request, budget billing sign-up, payment arrangement, profile change) should show on the customer's timeline?"),
    ],
}

# v1.3: confirm the Configuration Guide v1.4 decisions and the builds owned by each BPD (appended – earlier IDs keep their numbers)
DEC_WS = {"BPD-01": {"Party roles": 2, "Address": 2}, "BPD-02": {"Move defaults": 2, "Owner allocation": 4, "Contingent": 2},
          "BPD-03": {"Interactions vs cases": 3, "Statuses": 3, "Default case type by role": 3, "Routing": 4, "Priorities": 4,
                     "Back-office exceptions": 4, "Complaints": 5, "CTI": 1},
          "BPD-04": {"Approval": 2, "Letters": 2}, "BPD-05": {"Approval": 2, "Priority": 2, "Alerts": 2},
          "BPD-06": {"Service orders": 3, "Cityworks": 3, "Sub-cases": 5}, "BPD-07": {"Alerts": 2}, "BPD-08": {"Self-service": 2}}
BUILD_WS = {"D1": 2, "D2": 4, "D3": 1, "D7": 1, "D4": 4, "D8": 1, "G12": 5, "D5": 3, "D6": 1, "G11": 1, "D9": 2, "G10": 2}
for _b, _decs in A.BPD_DECISIONS.items():
    for _topic, _dec, _sec in _decs:
        Q[_b].append((DEC_WS.get(_b, {}).get(_topic, 1), A.relabel(f"Please confirm the proposed decision – {_topic}: {_dec} (Configuration Guide v1.4 / reference {_sec}). If not, what should change?")))
for _d, _v in A.DEVS.items():
    _b = A.OWNER[_d]
    Q[_b].append((BUILD_WS[_d], f"Development {_d} – {_v[0]} ({_v[2]}, indicative {_v[3]} person-days): please confirm the business need, rules and volumes in the {_d} FDD (Gap Designs pack). "
                               f"If it is not agreed under the SOW, is the no-development fallback acceptable?"))
assert all(1 <= q[0] <= len(WS[b]) for b in Q for q in Q[b])

# ------------------------------------------------------------------ legacy objects per BPD


def legacy_for(procs, devs):
    ids = set()
    for p in procs:
        ids |= nums(PROC[p][5])
    for d in devs:
        if d in DEV:
            ids |= nums(DEV[d][6])
    return sorted(i for i in ids if i in REG)


def devs_for(chs):
    out = []
    for c in chs:
        for d in [x.strip() for x in c[7].split(",")]:
            if d.startswith("SC-") and d not in out:
                out.append(d)
    return out


# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 BPD Workshop Pack", "v1.3  |  11 December 2026")
D.title("BPD Workshop Pack", "Processes, fit-to-standard, FRICE-W, workshops and pre-workshop questionnaires for each consolidated BPD",
        "Newport News Waterworks – SAP Service Cloud V2 front office (RFP #26-2778-1108)")
tot_ws = sum(len(v) for v in WS.values())
tot_q = sum(len(v) for v in Q.values())
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 BPD Workshop Pack v1.3 – for workshop preparation"],
    ["Basis", "BPD Catalogue v1.5 (8 BPDs, 21 chapters); BPD drafts v0.2; Solution Design v1.2 (59 processes, developments D1–D9, G10–G12); Configuration Guide v1.4; Case Management and Extensibility Design v1.2; Development Register v1.0; RICEFW Register v1.0"],
    ["Companion files", "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.2.xlsx (questions with answer columns); NNWW_SCv2_SAFe_Backlog_v1.1.xlsx (epics, features, stories, acceptance criteria – import-ready for Jira / Azure DevOps)"],
    ["Change in v1.3", f"Aligned with the latest scope: AMI / MDM questions reworded (AMI runs in S/4 and Sentryx, outside the SvC scope) – workshops 02.2, 05.2, 06.1, 06.2 retitled; alert question 03 now confirms the catalogue A01–A12; {sum(len(v) for v in A.BPD_DECISIONS.values())} decision-confirmation questions from the Configuration Guide v1.4 decisions per BPD and {len(A.DEVS)} questions on the developments D1–D9, G10–G12 appended to each BPD (earlier question numbers unchanged); SAFe backlog on the master development list"],
    ["Change in v1.2", "BPD-04: four questions on the current CRM Billing Dashboard (users, reading actions and reasons, per-customer vs worklist use, invoice creation / reversal) – questions 04.9 to 04.12. BPD-02: three questions on owner allocation (monthly volume, who maintains it and where, landlord request channel) – questions 02.14 to 02.16; owner allocation stays in S/4HANA unless volumes justify a development. Customer timeline events (Integration Guide v1.13 §4.13 inbound custom events): BPD-05 05.10, BPD-06 06.11–06.13, BPD-08 08.7 – each event type agreed becomes a small development (custom service, iFlow, timeline event). Notes (note types, assignment rules, note templates; Configuration Guide v1.4 §4.4, Data Migration Guide step A4a): BPD-01 01.14, BPD-03 03.16–03.19. Analytics (stories, KPIs, data outside SC V2, roles; Configuration Guide v1.4 §10.12): BPD-03 03.20–03.23"],
    ["Change in v1.1", "SAFe 6 agile backlog added per BPD: epic with hypothesis statement, business and enabler features with benefit hypothesis, user and enabler stories with BDD acceptance criteria (§3 and each BPD section)"],
], [1.5, 5.5], size=8.5)

D.h("1. How to Read This Pack", 1)
D.table(["Fit rating", "Meaning"], [
    ["Fit – standard", "SCv2 Utilities add-on or S/4 delivers it as is; confirm in the demo"],
    ["Fit – configuration", "Delivered by SCv2 configuration (case types, rules, templates) – no code"],
    ["… + extension / deep link", "Standard fits; an NNWW extension adds NNWW data or rules (see FRICE-W)"],
    ["Fit – S/4 standard (from SCv2)", "The process runs in S/4 back office; SCv2 shows status and links to it"],
    ["Fit – partner system", "Fulfilled by SEW, PromisePay, Clevest, HRSD etc. through Integration Suite"],
    ["Gap – NNWW extension", "No standard fit; closed by the listed development"],
], [2.0, 5.0], size=8)
D.body("Workshop types: fit-to-standard demo (show SAP standard in the NNWW sandbox and capture deltas), design (decide NNWW rules and extensions), playback (walk the approver through the finished BPD before sign-off). Questionnaires go to NNWW two weeks before each workshop.")

# ---------------------------------------------------------------- backlog (shared with BPD catalogue)
BACKLOG = BL.build_backlog(CONS, BPDS, DEV, PROC)
hyp_text, gwt = BL.hyp_text, BL.gwt


D.h("2. SAFe 6 Backlog Conventions", 1)
D.body("The backlog follows SAFe 6 practice from the Scaled Agile material: ideas are expressed as hypotheses with measurable outcomes and an MVP; Features carry a benefit hypothesis, acceptance criteria and NFRs and are sized to fit one PI; Stories follow INVEST, fit one iteration and are written in user-voice form; acceptance criteria use behaviour-driven development (Given / When / Then) so they become acceptance tests; Enablers carry the extensions, integrations and conversions; WSJF is scored by Product Management before PI Planning.")
D.table(["Level", "NNWW mapping", "Format"], [
    ["Epic", "One per consolidated BPD (EP-01 … EP-08)", "Epic hypothesis statement; business outcomes; leading indicators; MVP; NFRs"],
    ["Feature", "One business feature per BPD chapter (FE-xx.n) + one enabler feature per BPD (EN-xx)", "Benefit hypothesis; acceptance criteria; fits one PI"],
    ["Story", "One user story per process (59) + one enabler story per development", "As a <role>, I want <activity> so that <value>; BDD acceptance criteria; fits one iteration"],
], [0.8, 3.0, 3.2], size=8)
D.table(["Definition of Done – Story", "Definition of Done – Feature"],
        [[a, b] for a, b in zip(BL.DOD_STORY, BL.DOD_FEATURE + [""] * (len(BL.DOD_STORY) - len(BL.DOD_FEATURE)))], [3.5, 3.5], size=7.8)
n_feat = sum(len(b["features"]) for b in BACKLOG.values())
n_st = sum(len(b["stories"]) for b in BACKLOG.values())
n_en = sum(1 for b in BACKLOG.values() for st in b["stories"] if st["type"] == "Enabler story")
D.body(f"Totals: {len(BACKLOG)} epics, {n_feat} features, {n_st} stories ({n_st - n_en} user stories, {n_en} enabler stories). WSJF values and story points are left for PI Planning.", bold_lead="Backlog size.")

D.h("3. Summary", 1)
rows = []
for x in CONS:
    chs = [BPDS[c] for c in x[2]]
    procs = [p for c in chs for p in c[4]]
    devs = devs_for(chs)
    fits = collections.Counter(fit(PROC[p]).split(" +")[0].split(" (")[0] for p in procs)
    rows.append([x[0], x[1], len(procs), sum(v for k, v in fits.items() if k.startswith("Fit")), fits.get("Gap – NNWW extension", 0), len(devs), len(legacy_for(procs, devs)), len(WS[x[0]]), len(Q[x[0]])])
rows.append(["Total", "", sum(r[2] for r in rows), sum(r[3] for r in rows), sum(r[4] for r in rows), len({d for x in CONS for d in devs_for([BPDS[c] for c in x[2]])}), "", tot_ws, tot_q])
D.table(["BPD", "Title", "Processes", "Fit", "Gap", "Devs", "Legacy objects", "Workshops", "Questions"], [[str(v) for v in r] for r in rows],
        [0.55, 2.3, 0.65, 0.4, 0.4, 0.45, 0.65, 0.7, 0.7], size=7.6)
D.body(f"{tot_ws} workshops in total (about {round(sum(float(w[3].split()[0]) for v in WS.values() for w in v))} hours), run per chapter; each BPD closes with one playback and one sign-off.")

for x in CONS:
    D.page_break()
    chs = [BPDS[c] for c in x[2]]
    procs = [p for c in chs for p in c[4]]
    devs = devs_for(chs)
    D.h(f"{x[0]} {x[1]}", 1)
    D.table(["Approver", "Co-approver", "Chapters", "Wave", "Forms / documents"],
            [[x[3], x[4], ", ".join(x[2]), str(x[5]), ", ".join(FD.get(x[0], [])) or "—"]], [1.3, 1.3, 1.2, 0.5, 2.7], size=7.6)

    D.h("Processes and fit-to-standard", 2)
    for c in chs:
        D.h(f"Chapter {c[0]} – {c[1]}", 3)
        D.body(c[3])
        D.table(["ID", "Process", "What it is (SAP delivery)", "SAP model / object", "Fit rating", "Gap resolution", "Legacy replaced"],
                [[p, PROC[p][1], PROC[p][3], SAP_OBJ[p], fit(PROC[p]), PROC[p][4], PROC[p][5]] for p in c[4]],
                [0.35, 1.05, 2.05, 1.1, 0.9, 0.7, 0.85], size=6.6, bold_col=4, bold_vals=("Gap",))

    D.h("FRICE-W details", 2)
    if devs:
        D.table(["ID", "Type", "Development", "Scope", "Technology", "Cmplx"],
                [[DEV[d][0], DEV[d][1], DEV[d][2], DEV[d][3], DEV[d][4], DEV[d][5]] for d in devs if d in DEV],
                [0.55, 0.4, 1.2, 2.9, 1.3, 0.65], size=6.8, bold_col=5, bold_vals=("High",))
    else:
        D.body("No developments – standard and configuration only.")
    leg = legacy_for(procs, devs)
    if leg:
        D.body(f"{len(leg)} legacy custom objects from RFP Attachment A are replaced or retired by this BPD:", bold_lead="Legacy objects replaced.")
        D.table(["#", "Legacy object", "Type", "Domain", "Disposition"],
                [[k, REG[k][3], str(REG[k][1])[:1], REG[k][7], REG[k][8]] for k in leg], [0.4, 3.0, 0.4, 1.4, 1.8], size=6.6)

    B = BACKLOG[x[0]]
    D.h("Agile backlog (SAFe 6)", 2)
    e = B["epic"]
    D.h(f"Epic {B['epic_id']} – {e['name']}", 3)
    D.table(["Element", "Content"], [
        ["Epic hypothesis statement", hyp_text(e["hyp"])],
        ["Business outcomes", "; ".join(e["outcomes"])],
        ["Leading indicators", "; ".join(e["leading"])],
        ["MVP", e["mvp"]],
        ["Nonfunctional requirements", "; ".join(e["nfr"])],
    ], [1.6, 5.4], size=7.4)
    D.h("Features", 3)
    D.table(["ID", "Type", "Feature", "Benefit hypothesis", "Acceptance criteria"],
            [[f["id"], f["type"], f["name"], f["hyp"], "; ".join(f["ac"])] for f in B["features"]], [0.6, 0.6, 1.3, 2.3, 2.2], size=7)
    D.h("Stories and acceptance criteria", 3)
    D.table(["ID", "Feature", "Ref", "Story", "Acceptance criteria (Given / When / Then)"],
            [[st["id"], st["feature"], st["ref"], st["text"], gwt(st["ac"])] for st in B["stories"]], [0.65, 0.55, 0.45, 2.2, 3.15], size=6.6)

    D.h("Workshops", 2)
    D.table(["#", "Workshop", "Type", "Processes", "Duration", "NNWW attendees"],
            [[i + 1, *w] for i, w in enumerate(WS[x[0]])], [0.3, 2.2, 1.1, 1.0, 0.6, 1.8], size=7.2)

    D.h("Pre-workshop questionnaire", 2)
    D.table(["Q", "Workshop", "Question"], [[f"{x[0][-2:]}.{i + 1}", str(q[0]), q[1]] for i, q in enumerate(Q[x[0]])], [0.55, 0.7, 5.75], size=7.2)
    D.body("Please also send: current procedures / desk guides, sample letters and forms, volume reports, and any open audit findings for this area.", bold_lead="Supporting documents requested.")

D.save(OUT_DOC)

# ================================================================== questionnaire workbook
wb = openpyxl.Workbook()
hdr_fill = PatternFill("solid", fgColor="0F5132")
hdr_font = Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
body_font = Font(name="Segoe UI", size=10)
thin = Side(style="thin", color="B7C9BD")
ws0 = wb.active
ws0.title = "Instructions"
ws0["A1"] = "NNWW SAP Service Cloud V2 – Pre-Workshop Questionnaires v1.2"
ws0["A1"].font = Font(name="Segoe UI", size=14, bold=True, color="0F5132")
lines = [
    "Please complete the 'NNWW answer' column for your BPD at least one week before the workshop.",
    "Attach or reference supporting documents (procedures, sample letters / forms, volume reports) in the 'Supporting documents' column.",
    "Questions refer to workshop numbers in the BPD Workshop Pack.",
    "",
    "BPD | Title | Approver | Workshops | Questions",
] + [f"{x[0]} | {x[1]} | {x[3]} | {len(WS[x[0]])} | {len(Q[x[0]])}" for x in CONS]
for i, l in enumerate(lines, start=3):
    ws0.cell(row=i, column=1, value=l).font = body_font
ws0.column_dimensions["A"].width = 120
for x in CONS:
    ws = wb.create_sheet(x[0])
    headers = ["Q", "Workshop #", "Workshop", "Question", "NNWW answer", "Respondent", "Supporting documents", "Status"]
    widths = [8, 11, 38, 70, 60, 18, 30, 12]
    for j, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=j, value=h)
        c.fill, c.font = hdr_fill, hdr_font
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    for i, q in enumerate(Q[x[0]], start=2):
        vals = [f"{x[0][-2:]}.{i - 1}", q[0], WS[x[0]][q[0] - 1][0], q[1], "", "", "", "Open"]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = body_font
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ws.freeze_panes = "A2"
wb.save(OUT_XLS)
print(OUT_DOC)
print(OUT_XLS, "workshops", tot_ws, "questions", tot_q)

wb2 = openpyxl.Workbook()
wsb = wb2.active
wsb.title = "Backlog"
cols = ["Issue ID", "Issue Type", "Parent ID", "Summary", "Description / Hypothesis", "Acceptance Criteria", "BPD", "Chapter / Ref", "Labels", "WSJF", "Story Points"]
widths = [12, 14, 12, 50, 70, 80, 9, 12, 26, 8, 12]
for j, (h, w) in enumerate(zip(cols, widths), start=1):
    c = wsb.cell(row=1, column=j, value=h)
    c.fill, c.font = hdr_fill, hdr_font
    wsb.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
r = 2


def put(vals):
    global r
    for j, v in enumerate(vals, start=1):
        c = wsb.cell(row=r, column=j, value=v)
        c.font = body_font
        c.alignment = Alignment(wrap_text=True, vertical="top")
    r += 1


for x in CONS:
    B = BACKLOG[x[0]]
    e = B["epic"]
    put([B["epic_id"], "Epic", "", e["name"], hyp_text(e["hyp"]) + "\nMVP: " + e["mvp"],
         "Outcomes: " + "; ".join(e["outcomes"]) + "\nLeading indicators: " + "; ".join(e["leading"]) + "\nNFRs: " + "; ".join(e["nfr"]),
         x[0], ", ".join(x[2]), "NNWW;SCv2;" + x[0], "", ""])
    for f in B["features"]:
        put([f["id"], "Feature" if f["type"] == "Business" else "Enabler Feature", B["epic_id"], f["name"], "Benefit hypothesis: " + f["hyp"],
             "\n".join("- " + a for a in f["ac"]), x[0], f["chapter"], "NNWW;SCv2;" + x[0], "", ""])
    for st in B["stories"]:
        put([st["id"], "Story" if st["type"] == "User story" else "Enabler Story", st["feature"], st["text"][:250], st["text"],
             gwt(st["ac"]), x[0], st["ref"], "NNWW;SCv2;" + x[0], "", ""])
wsb.freeze_panes = "A2"
wsd = wb2.create_sheet("Definition of Done")
wsd.append(["Story DoD", "Feature DoD"])
for a, b in zip(BL.DOD_STORY, BL.DOD_FEATURE + [""] * 5):
    wsd.append([a, b])
wsd.column_dimensions["A"].width = 70
wsd.column_dimensions["B"].width = 70
wb2.save(OUT_BL)
print(OUT_BL, "rows", r - 2)
