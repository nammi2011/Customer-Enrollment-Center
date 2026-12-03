# -*- coding: utf-8 -*-
"""NNWW – Discovery questionnaire for the Smart Energy Water (SEW) walkthrough: MyServices portal, mobile app, payments and IVR.
Usage: python build_nnww_sew_walkthrough_questionnaire.py [out_dir]
"""
import os, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUTDIR = sys.argv[1] if len(sys.argv) > 1 else "1-solution-design"
os.makedirs(OUTDIR, exist_ok=True)
OUT = os.path.join(OUTDIR, "NNWW_SEW_Portal_Payments_Walkthrough_Questionnaire_v1.0.docx")
NAVY = RGBColor(0x1B, 0x2A, 0x49); BLUE = RGBColor(0x1F, 0x6F, 0xD0); GREY = RGBColor(0x5D, 0x6D, 0x7E)
doc = Document()
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10.5); st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for lvl, size, color in ((1, 16, NAVY), (2, 13, BLUE), (3, 11.5, NAVY)):
    h = doc.styles[f"Heading {lvl}"]; h.font.name = "Calibri"; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color; h.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
s0 = doc.sections[0]; s0.orientation = WD_ORIENT.LANDSCAPE; s0.page_width, s0.page_height = Cm(29.7), Cm(21.0)
s0.top_margin = s0.bottom_margin = Cm(1.6); s0.left_margin = s0.right_margin = Cm(1.6)


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_); tcPr.append(shd)
def hdr(t, l=1): return doc.add_heading(t, level=l)
def body(t, italic=False, size=None, color=None, align=None, sa=6):
    p = doc.add_paragraph(); r = p.add_run(t); r.italic = italic
    if size: r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    if align: p.alignment = align
    p.paragraph_format.space_after = Pt(sa); return p
def table(headers, rows, widths, fs=8.5, first_fill=None):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; shade(c, "1B2A49"); r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(fs); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            r = cells[i].paragraphs[0].add_run(str(v)); r.font.size = Pt(fs)
        if first_fill: shade(cells[0], first_fill)
    for row in t.rows:
        for i, w in enumerate(widths): row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2); return t

QN = [0]
def qsection(code, title, intro, questions):
    hdr(f"{code}. {title}", 2)
    if intro: body(intro, italic=True, size=9.5, color=GREY)
    rows = []
    for q, why, ev in questions:
        QN[0] += 1
        rows.append([f"{os.environ.get('QPREFIX','')}{code}-{QN[0]:02d}", q, why, ev, ""])
    table(["#", "Question", "What it decides in the target design", "Evidence / document to request", "Answer / owner / date"], rows, [1.6, 9.0, 6.6, 5.2, 4.1], fs=8, first_fill="FEF5E7")

# ---------------------------------------------------------------- cover / intro
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Newport News Waterworks"); r.font.size = Pt(14); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Smart Energy Water (SEW) Walkthrough – Discovery Questionnaire"); r.bold = True; r.font.size = Pt(22); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("MyServices customer portal, mobile app, payments gateway and IVR – integration with SAP S/4HANA Utilities and SAP Service Cloud Version 2"); r.font.size = Pt(13); r.font.color.rgb = BLUE
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Version 1.0  |  14 September 2026  |  Companion to the Incumbent Integrator and Mueller walkthrough questionnaires v1.0 and the Solution Document v1.0 (§5.9 channels, §8 interface inventory)"); r.font.size = Pt(9.5); r.font.color.rgb = GREY

hdr("How to use this questionnaire")
body("Purpose: establish how the SEW platform integrates with SAP today (Attachment A lists 12 SEW interfaces and about 12 supporting custom programs), what SEW’s current API-based integration offers, and how the portal, payments and IVR will connect to S/4HANA Utilities through SAP Integration Suite and coexist with SAP Service Cloud Version 2. RFP §3 requires the integrator to ‘collaborate with SEW to deploy an effective customer service portal’ and to describe API-based integration to external web portals; Attachment A states that the phone system and IVR are being replaced.")
body("Each question states the design decision it informs and the evidence to request. Payment questions must be answered with the PCI scope in mind: no card data enters SAP today (SEW is the gateway) and the target must keep it that way. Where SEW answers ‘roadmap’, record the release and date.")
table(["Session", "Duration", "SEW participants", "NNWW / integrator participants", "Sections"], [
    ["1 – Platform, security, customer and account data", "2.5 h", "SEW account manager, solution architect, security/PCI contact", "NNWW customer service and IT leads, integrator architect and SCv2 lead", "A, B, C, I"],
    ["2 – Billing documents, payments, IVR", "3.5 h", "SEW integration engineer, payments product lead, IVR lead", "NNWW billing, cashiering/finance leads, integrator FI-CA and Integration Suite leads", "D, E, H"],
    ["3 – Self-service transactions, AMI/consumption, Service Cloud interplay, cutover", "3 h", "SEW integration engineer, product manager (self-service, analytics)", "NNWW customer service and metering leads, integrator SCv2 and AMI leads", "F, G, J"],
], [5.5, 1.8, 7.0, 7.5, 2.5], fs=8.5)

qsection("A", "Platform, contract and roadmap",
 "Confirms the SEW product set NNWW is entitled to and its integration options.",
 [("Which SEW products and versions serve NNWW (Smart Customer Mobile/MyServices web and app, SmartIVR, payments module, notifications)? Hosting model, release cadence and how integration-affecting changes are announced?", "Version baseline; change management in the operating model", "Product/release sheet; release-note policy"),
  ("Which SAP CIS connector or adapter does SEW use for NNWW today (SEW SAP IS-U adapter, custom web services, files)? Is there a current SEW connector for SAP S/4HANA Utilities and/or SAP Service Cloud Version 2?", "Whether SEW standard S/4 content exists or all flows are built as Integration Suite APIs", "Connector documentation; reference customers on S/4HANA"),
  ("What is the registered-user base and activity (≈111,000 registered; monthly active users, logins, transactions by type)?", "Volume assumptions for APIs and Integration Suite message blocks", "12-month usage statistics"),
  ("Is a non-production SEW environment connected to SAP QA today, and can it be pointed at the S/4 QA system and Service Cloud test tenant?", "Test strategy and parallel run", "Environment list"),
  ("What SLAs apply to portal, payments and IVR availability, and to API response times?", "Fallback design; RFP §8 support model", "Service description")])

qsection("B", "Authentication, security and PCI",
 "Decides API Management policies, identity federation and the PCI boundary.",
 [("How do SEW services authenticate to SAP today and how does SAP authenticate to SEW (basic, certificate, OAuth, IP allow-list)? Which credentials exist and who holds them?", "API Management policies; credential transfer at transition", "Interface security description; credential inventory"),
  ("Does SEW support OAuth 2.0 client credentials and mutual TLS for API calls to SAP Integration Suite? Are webhooks signed?", "Inbound/outbound security design", "API security guide"),
  ("Confirm the PCI DSS scope: card data is captured, tokenised and processed entirely in SEW/the gateway; SAP receives only payment references. Which attestation (AoC/SAQ) does SEW hold?", "Keep SAP and Service Cloud out of PCI scope", "PCI Attestation of Compliance"),
  ("Which identity provider does the portal use for customers? Is federation possible so that a CSR in Service Cloud can view the customer’s portal profile (SSO for mashup) and so that the customer’s portal identity maps to the SAP business partner?", "Mashup and identity mapping in the Customer Hub", "IdP / SSO documentation"),
  ("What customer PII does SEW store and for how long? How are deletions and data-subject requests handled between SEW and SAP?", "Data protection design (RFP §7)", "Data retention policy")])

qsection("C", "Customer and account synchronisation",
 "Decides how business partner, contract account and premise data reach the portal after the S/4 conversion and CVI.",
 [("Describe the ‘SAP to SEW customer details sync’ interface: fields, frequency, full vs delta, keys (business partner, contract account, premise, SAP customer number). How is the portal user matched to the SAP account at registration?", "Customer sync API on Integration Suite; key mapping after CVI (customer → business partner)", "Interface specification; sample payload"),
  ("Which SAP objects does SEW display (contract accounts, contracts, premises, meters)? Does it cache them or read live? How stale can the data be?", "Replicate vs federate for the portal; API design", "Data model of the SEW customer record"),
  ("How are multi-account customers, landlords/owner allocation, and solid-waste/sewer-only accounts (Hampton, HRSD) represented in the portal?", "Attribute mapping; jurisdiction flags", "Account hierarchy examples"),
  ("What happens in SEW when SAP merges, archives or ends a contract account? Is there a de-registration or status feed?", "Status synchronisation rules", "Status handling description"),
  ("Which customer-preference data is mastered in SEW (e-bill enrolment, notification preferences, language) and which in SAP (correspondence options)? How is it kept consistent today?", "Single ownership of preferences; correspondence option sync", "Preference sync description")])

qsection("D", "Billing documents and notifications",
 "Decides the bill presentment, paperless and notification flows.",
 [("Describe the ‘SAP to SEW customer PDF bill and dunning files’ interface: how PDFs are generated (custom Datamatx-look-alike program), transferred, indexed and retained in SEW. What volumes per cycle?", "Bill presentment from S/4 output management via Integration Suite; retirement of the custom PDF program", "File/API specification; sample PDFs; retention"),
  ("Describe the ‘bill notification details’ interface (trigger, timing after invoicing, fields) and the channels SEW uses (e-mail, SMS, push).", "Bill-ready event from S/4 invoicing → notification API", "Interface specification"),
  ("How does paperless (e-bill) enrolment flow between SEW and SAP today, and how are bounced e-mails handled?", "Correspondence option update via API; exception handling", "Enrolment process description"),
  ("Does SEW support bill explanation content (usage comparison, charge breakdown) from structured data rather than the PDF? What data would it need from S/4?", "Bill-inquiry deflection; API scope", "Data requirements"),
  ("How are dunning letters and disconnection notices presented and notified in the portal? Any legally required delivery confirmation?", "Collections correspondence flow", "Current behaviour")])

qsection("E", "Payments, IVR payments, refunds and reconciliation",
 "Decides the FI-CA payment lot, returns and reconciliation design on Integration Suite.",
 [("Describe each payment flow into SAP (portal card, portal ACH, IVR card, IVR ACH, POS card validation, refunds, returns): trigger, timing (real-time vs batch), payload, keys (contract account, invoice, payment reference) and how SAP acknowledges posting.", "Payment lot (FP05/FPB7) and returns lot (FP09) design; real-time posting via API", "Interface specifications; sample payloads"),
  ("Which payment gateway/processor does SEW use for NNWW, and what settlement and return files exist? How are returned payments (NSF, chargebacks) communicated to SAP?", "Returns processing and reversal rules", "Gateway integration description"),
  ("How is the daily reconciliation between SEW payments, the gateway settlement and SAP postings performed today (‘manual reconciliation report for SEW payments’)? What breaks most often?", "Automated reconciliation report/CDS; exception handling", "Reconciliation procedure; exception statistics"),
  ("The ‘duplicate IVR payments’ report exists because customers pay twice in a day. How does SEW prevent duplicates, and can an idempotency key be passed to SAP?", "Idempotency in the payment API", "Duplicate-prevention description"),
  ("For POS (counter) payments SAP sends card details to the SEW gateway for validation. Confirm that only tokenised references flow back and that the counter device is SEW/gateway-managed.", "Cash desk (FPCD) integration with the gateway; PCI boundary", "POS integration description"),
  ("How are refunds initiated (SAP request → SEW → card refund) and how is the result returned? What is the cut-off for same-card refunds?", "Refund flow via Integration Suite; FPY1 payment run interplay", "Refund process"),
  ("What payment-related data does the portal show (balance, due date, last payment, payment history)? Is it read live from SAP or from SEW’s copy fed by the ‘payment activity details’ interface?", "Federated balance API vs replicated activity feed", "Current data flow"),
  ("Can SEW create and manage payment arrangements (installment plans, promise to pay) against SAP, and does it integrate with PromisePay, or is PromisePay a separate channel?", "Payment-arrangement API scope; PromisePay hand-off", "Feature description"),
  ("What are daily and peak (due-date) payment volumes and the required posting latency?", "Sizing; message-block consumption", "12-month payment statistics")])

qsection("F", "Self-service transactions",
 "Decides which S/4 APIs are exposed to the portal and how requests reach Service Cloud.",
 [("Describe the portal move-in, move-out and transfer requests: fields captured, validation done in SEW, how the request reaches SAP (‘Process MCF move-in requests’ batch) and how the customer is informed of the outcome.", "Move-in/out/transfer API on the standard S/4 move services; real-time vs batch; case creation in Service Cloud for exceptions", "Request specification; sample requests; volumes by type"),
  ("How are identity verification, deposit decisions and service-order or remote-valve scheduling handled for portal move-ins today?", "Alignment with the BRFplus determination and AMI remote branch", "Business rules"),
  ("Describe the budget-billing enrolment request flow and any other self-service requests (due-date change, address change, start/stop paperless, service issue reports).", "API catalogue for the portal", "Request types and volumes"),
  ("Which requests today are processed in SAP automatically and which require a CSR? Would SEW support creating a Service Cloud case (via API) for requests that need agent handling, and receiving status updates back?", "Portal → Service Cloud case integration", "Feature/roadmap"),
  ("Can portal request statuses be shown to the customer (pending, scheduled, completed) from SAP or Service Cloud status feeds?", "Status API design", "Status handling description")])

qsection("G", "Consumption, AMI data and proactive alerts",
 "Decides how hourly data and leak alerts reach the customer.",
 [("Which consumption data does the portal show today (billed consumption from SAP, hourly/daily interval data from Sentryx)? Where does it come from and how often is it refreshed?", "Source of usage views: Sentryx export to SEW vs SAP billed reads", "Data flow description"),
  ("Does SEW have a native integration with Mueller Sentryx or an interval-data ingestion API? What formats and cadence?", "Whether interval data bypasses SAP entirely (preferred)", "Integration options"),
  ("Can SEW deliver proactive alerts (leak/continuous flow, high usage, valve closed/reopened, payment reminders) through the customer’s preferred channels when triggered by an API or event from Integration Suite?", "Leak-alert fan-out from flow F8; notification API", "Notification API documentation"),
  ("Does the portal support usage thresholds or budget alerts configured by the customer? Where are they evaluated?", "Analytics scope; avoid duplicating in SAP", "Feature description"),
  ("Would SEW display AMI meter status or allow the customer to request an on-demand read? Is that desired by NNWW?", "Whether F5 on-demand read is exposed to customers (recommendation: CSR only)", "Feature/roadmap")])

qsection("H", "IVR and telephony",
 "Attachment A states the phone system and IVR are being replaced and a new SAP interface will be needed.",
 [("Which IVR functions does SEW SmartIVR provide today for NNWW (balance, last payment, payment by card/ACH, payment arrangement, outage/leak info)? Which SAP calls does each make?", "IVR self-service API set on Integration Suite", "IVR call-flow documentation"),
  ("Is the SEW IVR being retained, replaced by the new phone system’s IVR, or integrated with it? Who owns the decision and timeline?", "Scope of IVR integration and CTI in Service Cloud", "Telephony project plan"),
  ("Can the IVR pass the authenticated account and intent to the agent desktop on transfer (screen pop via CTI widget in Service Cloud)?", "CTI screen-pop design", "CTI integration capabilities"),
  ("How are IVR payments authenticated and how is fraud/duplicate prevented?", "Idempotency and controls", "IVR security description")])

qsection("I", "Current integration inventory and operations (SEW view)",
 "Cross-checks Attachment A’s 12 SEW interfaces and the supporting SAP programs.",
 [("List every integration configured between SEW and NNWW’s SAP today (name, direction, mechanism, schedule, owner, monitoring). Include the SEW-side view of the 12 Attachment A interfaces and any not listed there.", "Complete interface inventory for re-platforming", "SEW integration configuration"),
  ("What are the most frequent integration failures in the last 12 months and how are they detected and resolved (SEW monitoring, SAP e-mails, manual reconciliation)?", "Alerting and exception design", "Incident statistics"),
  ("Which SAP-side custom programs does SEW depend on (billing notification report, payment activity report, customer information report, PDF bill generation, MCF move-in processing)? Which fields are actually used?", "Field scope for the replacement APIs; retirement of the custom reports", "Field usage confirmation"),
  ("Does SEW provide API documentation (OpenAPI), a developer portal and a sandbox for the integrator?", "Build approach on Integration Suite", "Developer documentation access"),
  ("What monitoring, alerting and support channels does SEW offer for integration issues; what is the escalation path?", "Operating model", "Support description")])

qsection("J", "Service Cloud interplay, cutover and roadmap",
 "",
 [("Has SEW integrated with SAP Service Cloud Version 2 at other utilities (case creation, interaction history, SSO mashup)? Which patterns are proven?", "Portal ↔ Service Cloud integration approach", "Reference architecture"),
  ("Would SEW consume events or APIs from Integration Suite for account changes (move-in completed, disconnection executed, bill ready, payment posted) instead of the current batch feeds?", "Event/API-driven synchronisation design", "Capability confirmation"),
  ("Can the current SEW ↔ ECC interfaces and the new Integration Suite APIs run in parallel during the dual-run period for the same customers, and how would double-posting be prevented?", "Cutover plan per interface", "Parallel-run confirmation"),
  ("What lead time and effort does SEW need to re-point integrations, configure new APIs/webhooks and test with the S/4 QA system? Is professional-services effort required and how is it priced?", "Program plan and budget", "Statement of work template"),
  ("Which SEW roadmap items are relevant within the program window (S/4HANA connector, Service Cloud connector, event support, new IVR)?", "Design choices that can rely on SEW standard content", "Roadmap")])

hdr("Appendix – Documents to request from SEW before session 2")
table(["#", "Document / artefact", "Used for"], [
    ["1", "Integration specifications (or OpenAPI) for all SEW ↔ SAP interfaces in use for NNWW, with sample payloads", "Re-platforming on Integration Suite"],
    ["2", "SEW SAP S/4HANA Utilities and Service Cloud V2 connector documentation and reference customers", "Standard-content decision"],
    ["3", "PCI Attestation of Compliance, security whitepaper, authentication/SSO guide", "PCI boundary; API Management"],
    ["4", "Payment, refund and returns process documentation with gateway settlement/return file layouts", "FI-CA lot design; reconciliation"],
    ["5", "IVR call-flow documentation and API calls per function", "IVR integration; CTI"],
    ["6", "Notification API documentation (e-mail/SMS/push) and template list", "Bill-ready, leak alerts, reminders"],
    ["7", "12-month statistics: users, logins, requests by type, payments by channel, integration incidents", "Sizing and risk"],
    ["8", "Data retention and privacy policy; data dictionary of the SEW customer record", "Data protection design"],
    ["9", "Environment list (production, non-production) and sandbox access for the integrator", "Test strategy"],
    ["10", "Roadmap and release notes for the next 18 months", "Design dependencies"],
], [1.0, 14.5, 8.0], fs=8.5)

f = doc.sections[0].footer.paragraphs[0]; f.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = f.add_run("NNWW SEW Portal & Payments Walkthrough Questionnaire v1.0  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)
doc.save(OUT); print("written", OUT, "questions:", QN[0])
