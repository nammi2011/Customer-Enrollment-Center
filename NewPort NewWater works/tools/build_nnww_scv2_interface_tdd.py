# -*- coding: utf-8 -*-
"""NNWW - Technical Design Documents (v1.0 draft) for the 6 SCv2 interfaces SC-I01 … SC-I06.

Builds on the interface FS content (operations, mapping, tests) so FS and TDD stay aligned; adds the technical
design: flow steps, adapters / endpoints, payloads, value mappings, error handling, security, NFRs, monitoring,
artifact inventory, deployment and unit tests. Custom artifact names are proposals; values in [brackets] are
confirmed in build or with the partner.

Usage: python build_nnww_scv2_interface_tdd.py
"""
import os, sys
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUTDIR = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Technical Designs")
FIGDIR = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2")
os.makedirs(OUTDIR, exist_ok=True)
DATE = "26 September 2026"


def load(fname, stop, start=None):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


IF = load("build_nnww_scv2_interface_fs.py", "assert sorted(FS)")
FG = load("build_nnww_scv2_solution_design_figures.py", "# ---------------------------------------------------------------- Figure 1")
FS, DEV, SPEC, STORY = IF["FS"], IF["DEV"], IF["SPEC"], IF["STORY"]

# ================================================================== common content
LANDSCAPE = [
    ("SAP Service Cloud V2", "Test tenant (build + SIT / UAT)", "Production tenant", "SCv2 transport between tenants (configuration, extension fields, communication systems)"),
    ("SAP Integration Suite – Cloud Integration", "NNWW DEV / TST tenant", "NNWW PRD tenant", "SAP Cloud Transport Management (TMS); security material created per tenant"),
    ("SAP Integration Suite – API Management", "DEV / TST environment", "PRD environment", "API proxy transport (TMS); keys / secrets per environment"),
    ("S/4HANA Utilities", "DEV → QAS", "PRD", "CTS transports; SOAMANAGER logical ports per system"),
    ("SAP Cloud Connector", "Non-production instance", "Production instance (HA pair)", "Configured per landscape; S/4 resources exposed by path"),
]
NAMING = [
    ("Integration package", "NNWW SCv2 Custom Integration", "One package for all NNWW custom iFlows; SAP standard packages kept unmodified"),
    ("iFlow", "NNWW_<dev>_<Purpose>", "e.g., NNWW_I02_IVR_Balance"),
    ("ProcessDirect address", "/nnww/<dev>/<purpose>", "Used by SAP exit hooks"),
    ("API proxy", "nnww-<consumer>-v<major>", "e.g., nnww-ivr-v1"),
    ("Security material", "NNWW_<SYSTEM>_<TYPE>", "e.g., NNWW_S4_PRD_X509"),
    ("Value-mapping group", "NNWW_<Agency>_<Object>", "e.g., NNWW_SCV2_S4_ORDERTYPE"),
    ("ABAP objects (S/4)", "ZSC_<dev>_*", "Customer namespace"),
]
COMMON_NFR = [
    ("Platform availability", "Aligned with SCv2 / BTP SLA (99.5 %+); no custom single points of failure"),
    ("Logging", "Message-processing log level 'Info' in PRD; payload tracing only on request, time-boxed, never for verification data"),
    ("Data protection", "TLS 1.2+ in transit; no card data, SSN or bank data in payloads or logs (PCI – card payments only in SEW hosted page)"),
    ("Supportability", "Each iFlow sets a correlation ID (SAP_ApplicationID = business key) searchable in message monitoring"),
]


def code(D, text, size=7.2):
    """Monospace block in a light-grey single-cell table."""
    t = D.doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    c = t.rows[0].cells[0]
    D.shade(c, "F3F4F3")
    c.paragraphs[0].text = ""
    for i, line in enumerate(text.strip("\n").split("\n")):
        p = c.paragraphs[0] if i == 0 else c.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(line)
        r.font.name = "Consolas"
        r.font.size = Pt(size)
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
    D.doc.add_paragraph().paragraph_format.space_after = Pt(2)


def flow_figure(dev, title, nodes, links, path):
    """Left-to-right component flow. nodes: [(title, body, kind)], links: [(i, j, label, both)]."""
    box, arrow = FG["box"], FG["arrow"]
    n = len(nodes)
    w, gap = 2.7, 0.95
    width = n * w + (n - 1) * gap + 0.6
    fig, ax = plt.subplots(figsize=(width, 3.6), dpi=170)
    ax.set_xlim(0, width); ax.set_ylim(-0.25, 3.6); ax.axis("off")
    ax.text(0.2, 3.5, f"{dev} {title} – component flow", fontsize=11, fontweight="bold", color=FG["TXT"], va="top")
    xs = [0.3 + i * (w + gap) for i in range(n)]
    for x, (t, b, k) in zip(xs, nodes):
        box(ax, x, 0.25, w, 2.75, t, b, k, fs=7.6, tfs=9)
    for k, (i, j, lab, both) in enumerate(links):
        y = 1.9 if k % 2 == 0 else 1.2
        if abs(j - i) > 1:  # route below the boxes
            xa, xb = xs[i] + w / 2, xs[j] + w / 2
            ax.plot([xa, xa, xb], [0.25, -0.05, -0.05], color="#3D4A42", lw=1.3)
            arrow(ax, xb, -0.05, xb, 0.25, label=lab, lx=(xa + xb) / 2, ly=-0.05, lfs=6.8)
            if both:
                arrow(ax, xa, -0.05, xa, 0.25)
        elif j > i:
            arrow(ax, xs[i] + w, y, xs[j], y, both=both)
            ax.text((xs[i] + w + xs[j]) / 2, y + 0.1, lab, ha="center", va="bottom", fontsize=6.3, color="#3D4A42")
        else:
            arrow(ax, xs[i], y, xs[j] + w, y, both=both)
            ax.text((xs[i] + xs[j] + w) / 2, y + 0.1, lab, ha="center", va="bottom", fontsize=6.3, color="#3D4A42")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


# ================================================================== interface technical content
TD = {
"SC-I01": dict(
    pattern="Client-side integration: the vendor's softphone runs as a partner widget inside the SCv2 agent desktop (live-activity framework). No middleware; events are exchanged in the browser with window.postMessage.",
    nodes=[("Contact-centre platform", "ACD / IVR (vendor TBD)\nRecording service\nVendor adapter", "ext"), ("Vendor widget", "Softphone UI in SCv2\niframe (partner URL)\npostMessage JSON", "ext"),
           ("SCv2 agent desktop", "Live-activity framework\nCustomer identification\nCustomer Hub screen-pop\nPhone-call interaction", "scv2")],
    links=[(0, 1, "vendor protocol", True), (1, 2, "postMessage", True)],
    decisions=[("D1", "Use SCv2 standard live-activity / CTI framework with a partner widget", "No custom desktop code; vendor carries the telephony adapter"),
               ("D2", "Customer identified by CAD Custom_1 (IVR-authenticated contract account) first, then CustomerID, then ANI", "IVR authentication avoids re-verification by the agent"),
               ("D3", "Recording stays with the vendor; SCv2 stores only the RecordingId / link", "No audio in SCv2; retention per vendor contract")],
    steps=[("1", "Vendor widget", "Widget loads in the live-activity pane from the configured provider URL; agent signs in (SSO / vendor token)"),
           ("2", "Contact-centre → widget", "Call offered; widget posts NOTIFY with ANI and CAD fields"),
           ("3", "SCv2", "Identify customer: Custom_1 → contract account → account; else CustomerID; else ANI phone search"),
           ("4", "Widget → SCv2", "ACCEPT: SCv2 opens the Customer Hub and creates the phone-call interaction (channel, ANI, IVR intent, ExternalID)"),
           ("5", "Widget → SCv2", "TRANSFER: context passed with the call; receiving agent's SCv2 receives NOTIFY with the same ExternalID"),
           ("6", "Widget → SCv2", "END: interaction completed with duration, disposition and RecordingId link"),
           ("7", "SCv2 → widget", "Click-to-call: SCv2 posts outbound dial request to the widget")],
    endpoints=[("Provider URL", "SCv2 Settings → Live Activity → Channel provider", "https://[vendor-widget-host]/sapscv2", "Vendor SSO / token"),
               ("Content Security Policy", "SCv2 Settings → trusted sites", "[vendor-widget-host]", "—"),
               ("Channel / queue", "SCv2 live-activity channels", "Phone (voice)", "—")],
    payload=('Sample NOTIFY event (widget → SCv2), field names per SAP live-activity payload specification – verified in build', """{
  "Type": "CALL",
  "EventType": "INBOUND",
  "Action": "NOTIFY",
  "ANI": "+17575550123",
  "DNIS": "+17579260000",
  "ExternalReferenceID": "CC-20261003-000812",
  "CustomerID": "",
  "Custom_1": "210000045678",
  "Custom_2": "BALANCE",
  "Custom_3": "Y",
  "RecordingId": ""
}"""),
    valmaps=[("IVR intent (Custom_2)", "BALANCE, PAYMENT, MOVE, OUTAGE, LEAK, OTHER", "Interaction reason / category (4 values proposed)"),
             ("Disposition (END)", "Vendor wrap-up codes", "Interaction outcome")],
    errors=[("Widget not reachable", "Agent sees widget error; works calls manually; interaction logged manually", "Vendor monitoring"),
            ("Unknown / ambiguous ANI", "Search / selection list", "—"), ("Event out of sequence (END before ACCEPT)", "SCv2 ignores; widget re-sends state", "Vendor adapter"),
            ("Session timeout", "Widget re-authenticates silently via SSO", "—")],
    security=[("Authentication", "Agent SSO via IAS (City Entra ID); vendor token scoped to agent"), ("Browser security", "Vendor host only in CSP / trusted sites; postMessage origin check in widget"),
              ("Data minimisation", "CAD carries account and intent only; no card data, SSN or PIN")],
    nfr=[("Screen-pop time", "< [2] s from ACCEPT to Customer Hub"), ("Concurrent agents", "≈ [40] agents"), ("Browser", "SCv2-supported Chrome / Edge")],
    monitoring=[("Widget availability", "Vendor dashboard; agent reports to service desk"), ("Interaction completeness", "Weekly report: calls in vendor vs. phone-call interactions in SCv2")],
    artifacts=[("Live-activity configuration", "SCv2 configuration", "Provider URL, channels, CAD field mapping"), ("Trusted site / CSP entry", "SCv2 configuration", "Vendor host"),
               ("Interaction extension fields", "SCv2 extension fields", "IVR Intent, IVR Authenticated, Recording link"), ("Vendor widget", "Vendor-delivered", "Adapter to NNWW contact-centre platform")],
    unit=[("UT-I01-01", "Widget loads and agent signs in", "Widget shown; ready state"), ("UT-I01-02", "Post NOTIFY sample payload (browser console / vendor simulator)", "Customer identified by Custom_1"),
          ("UT-I01-03", "ACCEPT / END sequence", "Interaction created and completed with RecordingId"), ("UT-I01-04", "Origin check", "Events from other origins ignored")],
    open=["Contact-centre vendor and adapter availability for SCv2", "Final CAD field list agreed with the IVR design", "Recording retention and playback rights"],
),
"SC-I02": dict(
    pattern="API-led, synchronous request / response: API Management exposes an IVR-specific REST API; each resource calls a Cloud Integration iFlow that orchestrates S/4HANA isu_c4c_v2 SOAP services through the Cloud Connector.",
    nodes=[("New IVR", "Self-service menus\nOAuth client\nREST / JSON", "ext"), ("API Management", "Proxy nnww-ivr-v1\nOAuth, spike arrest,\nquota, JSON threat,\nmasking", "btp"),
           ("Cloud Integration", "NNWW_I02_IVR_* iFlows\nJSON ↔ XML mapping\nerror-code mapping", "btp"), ("S/4HANA Utilities", "isu_c4c_v2 financial,\npayments, promise-to-pay\nservices (SOAP)", "s4")],
    links=[(0, 1, "HTTPS REST", True), (1, 2, "HTTPS", True), (2, 3, "SOAP via Cloud Connector", True)],
    decisions=[("D1", "One IVR-facing API (nnww-ivr-v1) separate from the SEW API", "Independent keys, quotas and versioning per consumer"),
               ("D2", "Reuse the same S/4 services and rules as the SCv2 agent (isu_c4c_v2_*)", "Same answer in IVR and agent desktop; no duplicate logic"),
               ("D3", "Stateless API; IVR passes the verified contract account on each call with a short-lived verification token", "No session state in middleware"),
               ("D4", "No response caching for balance / payment", "Always current after payments")],
    steps=[("1", "IVR → API Management", "POST /ivr/v1/verify with contract account + ZIP / PIN; OAuth token validated; spike arrest and quota applied"),
           ("2", "Cloud Integration", "NNWW_I02_IVR_Verify reads BP / contract account and compares ZIP (or PIN) – returns a verification token (JWT, [10] min) signed by API Management"),
           ("3", "IVR → API Management", "GET balance / last-payment / arrangement-eligibility with the verification token; proxy checks token matches {ca}"),
           ("4", "Cloud Integration", "Calls isu_c4c_v2_financial_amount / open items / payments; maps to IVR JSON; amounts as decimals, dates ISO 8601"),
           ("5", "Cloud Integration", "POST promise-to-pay: simulate (eligibility) then create in S/4 promise-to-pay service; returns promiseId"),
           ("6", "API Management", "Response masking (no names / addresses), analytics logged without PII")],
    endpoints=[("IVR → API Management", "HTTPS", "https://[apim-host]/ivr/v1/...", "OAuth 2.0 client credentials (IVR client)"),
               ("API Management → Cloud Integration", "HTTPS", "https://[cpi-host]/http/nnww/ivr/<operation>", "Client certificate / OAuth (CPI service key)"),
               ("Cloud Integration → S/4", "SOAP (Cloud Connector)", "/sap/bc/srt/xip/sap/isu_c4c_v2_* (via virtual host)", "X.509 technical user ZSC_IVR_TECH"),
               ("Verification token", "JWT", "Issued by API Management (GenerateJWT policy)", "Signing key in APIM key-value map")],
    payload=("Sample GET /ivr/v1/accounts/{ca}/balance response", """{
  "contractAccount": "210000045678",
  "amountDue": 84.37,
  "currency": "USD",
  "dueDate": "2026-10-15",
  "pastDue": 0.00,
  "lastBillDate": "2026-09-24",
  "arrangementActive": false,
  "errorCode": null
}"""),
    valmaps=[("S/4 message → IVR errorCode", "S/4 business messages (collections, promise-to-pay rules)", "NOT_VERIFIED, NOT_ELIGIBLE, ACCOUNT_CLOSED, TECH_ERROR"),
             ("HTTP status", "Business result", "200 / 201 success, 401 not verified / token, 422 business rule, 503 backend unavailable")],
    errors=[("Verification failed", "401 NOT_VERIFIED; [3] failures in [15] min per account → lock for [30] min (APIM key-value map)", "Security analytics"),
            ("Business rule rejection", "422 with errorCode; nothing created", "IVR plays message"),
            ("S/4 / Cloud Connector unavailable", "503 TECH_ERROR within [5] s timeout; IVR transfers caller to agent with context", "CPI alert to support"),
            ("Quota exceeded", "429; IVR plays retry / transfer", "APIM analytics")],
    security=[("Consumer authentication", "OAuth 2.0 client credentials; separate client for IVR; secrets rotated [annually]"),
              ("Customer verification", "Contract account + ZIP / PIN; verification data never logged; brute-force lock"),
              ("Threat protection", "JSON threat protection, spike arrest [x] / s, quota [x] / min, IP allow-list for IVR vendor"),
              ("Backend", "Least-privilege S/4 technical user ZSC_IVR_TECH (only the named isu_c4c_v2 services)")],
    nfr=[("Response time", "p90 < [2] s for GET, < [4] s for promise-to-pay"), ("Throughput", "[x] calls / minute at peak (billing due dates)"), ("Availability", "IVR self-service hours 24 × 7; maintenance windows announced")],
    monitoring=[("API analytics", "Calls, errors, latency per operation (APIM)"), ("iFlow failures", "CPI alert e-mail to support on any failed message"), ("Business KPI", "Self-service containment rate reported monthly")],
    artifacts=[("nnww-ivr-v1", "API proxy", "Resources: verify, balance, last-payment, arrangement-eligibility, promise-to-pay"), ("NNWW IVR product", "API product", "Bundles proxy; IVR application / keys"),
               ("NNWW_I02_IVR_Verify", "iFlow", "Verification and token claims"), ("NNWW_I02_IVR_Balance", "iFlow", "Balance, due date"), ("NNWW_I02_IVR_LastPayment", "iFlow", "Last payment"),
               ("NNWW_I02_IVR_PromiseToPay", "iFlow", "Eligibility simulation and create"), ("NNWW_S4_<SYS>_X509", "Security material", "S/4 technical user certificate"),
               ("ZSC_IVR_TECH", "S/4 technical user / role", "Only required isu_c4c_v2 services")],
    unit=[("UT-I02-01", "Proxy policies with invalid / missing token", "401"), ("UT-I02-02", "Verify with valid / invalid ZIP", "Token issued / 401"),
          ("UT-I02-03", "Balance mapping against S/4 test account", "Amounts and dates equal S/4"), ("UT-I02-04", "Promise-to-pay simulate + create", "Promise in S/4; ID returned"),
          ("UT-I02-05", "Backend down (Cloud Connector stopped)", "503 within timeout"), ("UT-I02-06", "Load test [x] calls / min", "p90 within target")],
    open=["IVR vendor and final function list (payment posting via IVR in or out of scope)", "Verification method: ZIP vs. PIN", "Exact S/4 service technical names verified in the system"],
),
"SC-I03": dict(
    pattern="SAP standard service-order integration (SCv2 ↔ S/4HANA Service) with NNWW extension iFlows plugged into the SAP exit hooks (ProcessDirect) to carry utilities reference objects; S/4HANA Service creates the maintenance service order and PM order (Maintenance Service for Utilities).",
    nodes=[("SCv2", "Service order\n(+ premise, installation,\ndevice, connection object\nextension fields)", "scv2"), ("Cloud Integration", "SAP package: SCv2 ↔ S/4HANA\nPrivate Edition\n+ NNWW_I03_* exit iFlows\nValue mappings", "btp"),
           ("S/4HANA Service", "MSO1 / MSI1 via\nAPI_SERVICE_ORDER_SRV\nReference objects\nStatus notification", "s4"), ("S/4 PM → Clevest", "PM order generated\nExisting Clevest\ninterface", "s4")],
    links=[(0, 1, "REST / events", True), (1, 2, "OData / SOAP", True), (2, 3, "order-type mapping", False)],
    decisions=[("D1", "Use SAP's standard service-order integration package unmodified; NNWW logic only in exit iFlows", "Upgrade-safe; SAP updates the package"),
               ("D2", "Reference objects (premise, installation, device, connection object) mapped in the NNWW extensibility exit", "Standard package does not know utilities objects"),
               ("D3", "S/4 creates PM order through order-type mapping (Maintenance Service for Utilities)", "Clevest keeps its existing PM interface"),
               ("D4", "Inbound status uses SAP's utilities application extension where available, else NNWW inbound exit", "Name of SAP utilities extension iFlow confirmed with SAP")],
    steps=[("1", "SCv2", "Agent saves / releases service order; SC-X04 validation ensures premise and product"),
           ("2", "Cloud Integration (SAP)", "iFlow 'Replicate service order from SCv2 to S/4HANA' maps header / items"),
           ("3", "Cloud Integration (NNWW exit)", "NNWW_I03_SO_Outbound_Ext (ProcessDirect /nnww/i03/so-out) adds reference objects from extension fields and applies value mappings"),
           ("4", "S/4HANA Service", "API_SERVICE_ORDER_SRV creates MSO1 with MSI1 item; reference objects set; order-type mapping creates the PM order"),
           ("5", "Cloud Integration → SCv2", "Confirmation returns S/4 order ID; external ID mapping updated"),
           ("6", "S/4 → Cloud Integration", "ServiceOrderNotification_Out on status / user status / date change"),
           ("7", "Cloud Integration (exit)", "NNWW_I03_SO_Inbound_Ext maps user status (e.g., Clevest completion) to SCv2 lifecycle status; SCv2 order updated")],
    endpoints=[("SCv2 → Cloud Integration", "HTTPS (SCv2 communication system)", "SAP package sender endpoint", "OAuth / client certificate per SAP guide"),
               ("Cloud Integration → S/4", "OData via Cloud Connector", "/sap/opu/odata/sap/API_SERVICE_ORDER_SRV, API_BUSINESS_PARTNER", "X.509 technical user"),
               ("S/4 → Cloud Integration", "SOAP (SOAMANAGER logical port)", "ServiceOrderNotification_Out → CPI endpoint", "Client certificate"),
               ("Cloud Integration → SCv2", "HTTPS", "SCv2 service-order API (serviceOrderService)", "SCv2 communication user"),
               ("Exit hooks", "ProcessDirect", "/nnww/i03/so-out, /nnww/i03/so-in", "Internal")],
    payload=("Extension fields added by the outbound exit (fragment of the S/4 OData payload; reference-object field names confirmed in build)", """{
  "ServiceOrderType": "MSO1",
  "SoldToParty": "1000456789",
  "ServiceOrderDescription": "Leak investigation – curb stop",
  "RequestedServiceStartDateTime": "2026-10-03T13:00:00Z",
  "to_Item": [{ "ServiceOrderItemCategory": "ZLKI", "Product": "SRV_LEAK_INV" }],
  "to_ReferenceObject": [
    { "ServiceReferenceEquipment": "10004567", "ZZ_PREMISE": "4000012345",
      "ZZ_INSTALLATION": "5000023456", "ZZ_CONN_OBJECT": "3000034567" }
  ]
}"""),
    valmaps=[("NNWW_SCV2_S4_ORDERTYPE", "SCv2 service-order type (e.g., ZLK, ZNC, ZTO, ZTN)", "S/4 order type MSO1 + item category"),
             ("NNWW_SCV2_S4_PRIORITY", "SCv2 priority", "S/4 service / PM priority"), ("NNWW_S4_SCV2_STATUS", "S/4 user status (incl. Clevest completion)", "SCv2 lifecycle status")],
    errors=[("Replication error (mapping, master data)", "SCv2 message monitoring shows error; agent / support corrects and retries", "SCv2 + CPI monitoring"),
            ("S/4 unavailable", "Asynchronous retry by the SAP package (JMS) [3] times, then alert", "CPI alert"),
            ("Missing premise", "Prevented by SC-X04 at save", "—"), ("Status notification fails", "Retry; daily reconciliation of open orders SCv2 vs. S/4", "Report")],
    security=[("Technical users", "Per SAP integration guide; S/4 user limited to API_SERVICE_ORDER_SRV / API_BUSINESS_PARTNER"), ("Value mappings", "Changed only by integration administrators via transport"),
              ("Transport", "SAP package updates reviewed before deploy (regression test)")],
    nfr=[("Replication latency", "< [1] min SCv2 → S/4 order"), ("Volume", "[x] orders / month; peak [x] / hour"), ("Status latency", "< [5] min S/4 → SCv2")],
    monitoring=[("SCv2 message monitoring", "Replication errors per order"), ("CPI", "Failed exits / alerts"), ("Reconciliation", "Daily report open orders SCv2 vs. S/4 (status mismatch)")],
    artifacts=[("SAP Service Cloud Integration with SAP S/4HANA Private Edition", "SAP standard package", "Service-order iFlows (configure only)"),
               ("NNWW_I03_SO_Outbound_Ext", "iFlow (exit)", "Reference objects + value mappings outbound"), ("NNWW_I03_SO_Inbound_Ext", "iFlow (exit)", "Status mapping inbound"),
               ("NNWW_SCV2_S4_ORDERTYPE / PRIORITY / STATUS", "Value-mapping groups", "Order type, priority, status"),
               ("Service-order extension fields", "SCv2", "Premise, installation, device, connection object"),
               ("Maintenance Service for Utilities configuration", "S/4 customising", "Order types, item categories, PM order-type mapping (Notes 3246547, 3330419)")],
    unit=[("UT-I03-01", "Outbound exit with sample order", "Reference objects in payload"), ("UT-I03-02", "Value mapping each order type", "Correct MSO / item category"),
          ("UT-I03-03", "S/4 create via API", "MSO + PM order"), ("UT-I03-04", "Status notification mapping", "SCv2 status updated"), ("UT-I03-05", "Cancel flow", "S/4 rejected; PM do not execute")],
    open=["Name of SAP's utilities extension iFlow (raise with SAP)", "Reference-object field names on API_SERVICE_ORDER_SRV for premise / installation", "Clevest completion status codes"],
),
"SC-I04": dict(
    pattern="Asynchronous event-driven integration: S/4 writes events to an outbound queue (bgRFC) and sends them by SOAP to Cloud Integration; the iFlow maps the event and creates / updates the SCv2 case or interaction via REST, idempotent on the event ID.",
    nodes=[("S/4HANA Utilities", "Event capture (BPEM,\nAMI, instalment plan,\nportal, Cityworks)\nZSC_I04_EVT_OUT + bgRFC", "s4"), ("Cloud Integration", "NNWW_I04_Event_To_Case\nJMS queue, mapping,\nde-duplication", "btp"),
           ("SCv2", "Case service\nPhone call / task\n(timeline interaction)", "scv2")],
    links=[(0, 1, "SOAP (async)", False), (1, 2, "REST", False)],
    decisions=[("D1", "Generic event interface (one message type, event-type field) instead of one interface per event", "New events added by configuration"),
               ("D2", "Event ID as SCv2 external reference; lookup before create", "Exactly-once case creation"),
               ("D3", "Guaranteed delivery with JMS in Cloud Integration and bgRFC in S/4", "No lost events when SCv2 is in maintenance")],
    steps=[("1", "S/4", "Event hook per event type (BPEM case BAdI / workflow event, AMI event processing, FI-CA instalment-plan event, portal move result, Cityworks work-order interface) writes to ZSC_I04_EVT_OUT"),
           ("2", "S/4", "bgRFC unit calls consumer proxy ZSC_I04_EVENT_NOTIFY (SOAP) – one message per event"),
           ("3", "Cloud Integration", "Receiver stores message in JMS queue NNWW_I04_EVT; returns HTTP 202"),
           ("4", "Cloud Integration", "Mapping table (value mapping NNWW_S4_SCV2_EVENT) → case type / category / priority or interaction type; text template per event"),
           ("5", "Cloud Integration", "GET SCv2 cases filtered by external reference = event ID; if found → update (note), else create"),
           ("6", "Cloud Integration", "Case created with account (external ID mapping), contract account and premise extension fields; routing by SCv2 rules")],
    endpoints=[("S/4 → Cloud Integration", "SOAP (SOAMANAGER logical port)", "https://[cpi-host]/cxf/nnww/i04/event", "Client certificate"),
               ("Cloud Integration → SCv2", "HTTPS REST", "/sap/c4c/api/v1/case-service/cases; task / phone-call services for timeline (paths verified in SAP Business Accelerator Hub)", "SCv2 communication user (case / interaction create only)"),
               ("JMS", "Cloud Integration", "Queue NNWW_I04_EVT, retry interval exponential, max [24] h", "—")],
    payload=("Sample event message (S/4 → Cloud Integration)", """<ns:NNWWEventNotification xmlns:ns="urn:nnww:scv2:event">
  <EventID>BPEM-000045678912</EventID>
  <EventType>BPEM_CONTACT</EventType>
  <EventDateTime>2026-10-03T14:22:05Z</EventDateTime>
  <BusinessPartner>1000456789</BusinessPartner>
  <ContractAccount>210000045678</ContractAccount>
  <Premise>4000012345</Premise>
  <ReferenceDocument>BPEM case 45678912</ReferenceDocument>
  <Text>Returned payment – customer contact required</Text>
</ns:NNWWEventNotification>"""),
    valmaps=[("NNWW_S4_SCV2_EVENT", "BPEM_CONTACT, AMI_LEAK, AMI_HIGHUSE, IP_DEACT, PORTAL_MOVE_EXC, CW_REPAIR", "ZBPM case, ZMTR case, ZHBL case, task, ZMOV case, task – with category and priority")],
    errors=[("SCv2 unavailable", "JMS retry with back-off (up to [24] h); alert after 3rd failure", "CPI alert"),
            ("BP not in SCv2 (no ID mapping)", "Message to error queue; alert; manual reprocess after replication", "CPI"),
            ("Unknown event type", "Error queue; mapping extended", "CPI"), ("S/4 send failure", "bgRFC retry; SBGRFCMON", "S/4 monitoring")],
    security=[("SCv2 communication user", "Create / update case and interaction only"), ("S/4 → CPI", "Client certificate; outbound only"), ("Payload", "No bank / card data; text templates avoid sensitive detail")],
    nfr=[("Latency", "< [5] min event → case"), ("Volume", "[x] events / day; AMI peaks after read cycles"), ("Ordering", "Not required (each event independent)")],
    monitoring=[("S/4", "SBGRFCMON for queued units; ZSC_I04_EVT_OUT status"), ("CPI", "JMS queue depth and failed messages; alert"), ("Business", "Weekly count events vs. cases")],
    artifacts=[("ZSC_I04_EVT_OUT", "S/4 table", "Event outbox with status"), ("ZSC_I04_EVENT_NOTIFY", "S/4 consumer proxy", "SOAP outbound"),
               ("Event hooks (per event type)", "S/4 BAdI / workflow / FI-CA event implementations", "Write outbox entries"), ("NNWW_I04_Event_To_Case", "iFlow", "Map, de-duplicate, create / update"),
               ("NNWW_S4_SCV2_EVENT", "Value-mapping group", "Event → case type / interaction"), ("Case extension field External Event ID", "SCv2", "De-duplication key")],
    unit=[("UT-I04-01", "Write outbox entry and send", "Message in CPI; 202"), ("UT-I04-02", "Mapping per event type", "Correct case type / category"),
          ("UT-I04-03", "Duplicate event", "No second case"), ("UT-I04-04", "SCv2 endpoint blocked", "JMS retry, alert, delivered later")],
    open=["Final event list and trigger technique per event", "Cityworks event route (direct to CPI vs. through S/4)"],
),
"SC-I05": dict(
    pattern="Synchronous validation service in Cloud Integration wrapping the external address-validation provider; called from SCv2 (external hook on address save) and from S/4 (Business Address Services external address check) so both systems apply the same USPS standardisation.",
    nodes=[("SCv2", "External hook on\naccount / customer\naddress save", "scv2"), ("Cloud Integration", "NNWW_I05_Address_Validate\nCanonical request /\nresponse, timeout", "btp"),
           ("Address provider", "USPS-certified\nvalidation (TBD)\nREST", "ext"), ("S/4HANA", "BAS external address\ncheck (premise,\nBP / CA addresses)", "s4")],
    links=[(0, 1, "HTTPS", True), (1, 2, "HTTPS", True), (3, 1, "RFC / HTTP", True)],
    decisions=[("D1", "One validation iFlow with a canonical format for both SCv2 and S/4", "Same result wherever the address is entered; provider can be switched"),
               ("D2", "Fail-open: on timeout the address is saved with 'unvalidated' flag", "Service outage must not block customer service"),
               ("D3", "Only the address is sent – no names or IDs", "Data minimisation")],
    steps=[("1", "SCv2", "External hook on address create / change calls NNWW_I05 endpoint synchronously"),
           ("2", "Cloud Integration", "Map to provider request; call provider with [3] s timeout"),
           ("3", "Cloud Integration", "Map result: VALID (standardised + ZIP+4), CORRECTED (proposal), INVALID (message), UNAVAILABLE"),
           ("4", "SCv2", "Hook response: accept, propose corrected address, or error message; flag 'Address Validated' set"),
           ("5", "S/4", "BAS external check (premise / BP addresses created in S/4) calls the same iFlow; result applied in the address dialog")],
    endpoints=[("SCv2 → Cloud Integration", "HTTPS (external hook)", "https://[cpi-host]/http/nnww/i05/validate", "OAuth client credentials"),
               ("S/4 → Cloud Integration", "HTTP destination (SM59) / RFC wrapper", "same endpoint", "Client certificate"),
               ("Cloud Integration → provider", "HTTPS REST", "[provider endpoint]", "API key / OAuth per provider (security material)")],
    payload=("Canonical response (Cloud Integration → caller)", """{
  "status": "CORRECTED",
  "address": {
    "street": "2600 WASHINGTON AVE",
    "city": "NEWPORT NEWS",
    "state": "VA",
    "postalCode": "23607-4302"
  },
  "messages": ["Street name corrected"]
}"""),
    valmaps=[("Provider result codes", "Provider-specific", "VALID, CORRECTED, INVALID, UNAVAILABLE")],
    errors=[("Provider timeout / down", "UNAVAILABLE → address saved with 'unvalidated' flag; nightly re-validation job", "CPI alert if > [5] % failures in 15 min"),
            ("Invalid address", "User message; save blocked in SCv2 unless supervisor override", "—"), ("Hook timeout in SCv2", "Treated as UNAVAILABLE", "—")],
    security=[("Data", "Address fields only"), ("Authentication", "OAuth for SCv2 hook; provider credentials in CPI security material"), ("Licence", "Provider terms for USPS data use")],
    nfr=[("Response time", "p95 < [1.5] s (SCv2 hook limit)"), ("Volume", "[x] validations / month")],
    monitoring=[("CPI", "Failure rate alert"), ("Data quality", "Monthly count of unvalidated addresses")],
    artifacts=[("NNWW_I05_Address_Validate", "iFlow", "Canonical validation"), ("External hook configuration", "SCv2", "Account, individual customer address"),
               ("Extension field Address Validated", "SCv2", "Flag"), ("BAS external check set-up + ZSC_I05_ADDR_CHECK", "S/4", "Call to iFlow"),
               ("ZSC_I05_REVALIDATE", "S/4 report", "Nightly re-validation of unvalidated addresses")],
    unit=[("UT-I05-01", "Valid / corrected / invalid samples", "Correct status mapping"), ("UT-I05-02", "Provider timeout", "UNAVAILABLE within [3] s"), ("UT-I05-03", "S/4 BAS call", "Result shown in address dialog")],
    open=["Which address check: S/4HANA postal data (A), SAP DQM with licence (B) or HERE Maps (C)", "Whether monthly USPS table loads (#176–#205) are retired completely", "What the agent does when DQM is not available or does not know the address (option B)"],
),
"SC-I06": dict(
    pattern="API-led synchronous integration for the SEW portal: API Management exposes the SEW API; Cloud Integration calls the same S/4 move and budget-billing services (and NNWW rules SC-E01 / SC-E02) as SCv2; business errors additionally raise an SCv2 case asynchronously using the SC-I04 pattern.",
    nodes=[("SEW portal", "Move-in / out,\ntransfer, budget billing\nOAuth client", "ext"), ("API Management", "Proxy nnww-sew-v1\nOAuth, quota,\nschema validation", "btp"),
           ("Cloud Integration", "NNWW_I06_SEW_* iFlows\nerror → case (JMS)", "btp"), ("S/4HANA Utilities", "isu_c4c_v2_move,\nbudget_bill_plan\n+ NNWW rules", "s4"), ("SCv2", "ZMOV case on\nbusiness error", "scv2")],
    links=[(0, 1, "HTTPS REST", True), (1, 2, "HTTPS", True), (2, 3, "SOAP", True), (3, 4, "", False)],
    decisions=[("D1", "Separate API proxy and OAuth client for SEW (nnww-sew-v1)", "Independent quota, keys and versioning"),
               ("D2", "Same S/4 services and request exits as the SCv2 guided move", "Portal and agent apply identical rules"),
               ("D3", "Business error → synchronous 422 to SEW plus asynchronous ZMOV case", "Customer informed; back office follows up"),
               ("D4", "Idempotency key (SEW request ID) required on POST", "Portal retries do not create duplicate moves")],
    steps=[("1", "SEW → API Management", "POST with OAuth token and Idempotency-Key header; JSON schema validation"),
           ("2", "Cloud Integration", "Idempotency check (data store NNWW_I06_IDEMP, [7] days); duplicate → return stored response"),
           ("3", "Cloud Integration", "Resolve premise (object search) and BP / CA; call isu_c4c_v2_move dry-run then create (move-in / move-out / transfer)"),
           ("4", "S/4", "NNWW request exit and BRFplus rules (SC-E01 / SC-E02) apply deposit, rate category, AMI actions and service orders"),
           ("5", "Cloud Integration", "Success → 201 with S/4 document IDs; business error → 422 + publish event to NNWW_I04 queue for ZMOV case"),
           ("6", "Budget billing", "isu_c4c_v2_budget_bill_plan create / change; eligibility errors → 422")],
    endpoints=[("SEW → API Management", "HTTPS", "https://[apim-host]/sew/v1/...", "OAuth 2.0 client credentials (SEW client); IP allow-list"),
               ("API Management → Cloud Integration", "HTTPS", "https://[cpi-host]/http/nnww/sew/<operation>", "Client certificate / OAuth"),
               ("Cloud Integration → S/4", "SOAP via Cloud Connector", "isu_c4c_v2_move, isu_c4c_v2_move_transfer_sec, isu_c4c_v2_budget_bill_plan", "X.509 technical user ZSC_SEW_TECH"),
               ("Cloud Integration → SCv2 (errors)", "Internal JMS → NNWW_I04_Event_To_Case", "Event type PORTAL_MOVE_EXC", "—")],
    payload=("Sample POST /sew/v1/moves/move-in request", """{
  "requestId": "SEW-7f3c2a91",
  "customer": { "businessPartner": "", "firstName": "Alex", "lastName": "Rivera",
                "email": "customer@example.com", "phone": "+17575550199" },
  "premise": { "premiseId": "4000012345" },
  "moveInDate": "2026-10-15",
  "mailingAddressSameAsPremise": true,
  "services": ["WATER"],
  "consents": { "paperlessBilling": true }
}"""),
    valmaps=[("S/4 move messages → SEW error codes", "Move / rule messages", "BACKDATE_LIMIT, PREMISE_OCCUPIED, DEPOSIT_REQUIRED, NOT_ELIGIBLE, TECH_ERROR"),
             ("services", "WATER (+ future divisions)", "S/4 division")],
    errors=[("Business rule error", "422 with code / message; ZMOV case via SC-I04", "Case queue"),
            ("Duplicate request", "Stored response returned (idempotency)", "—"), ("S/4 unavailable", "503; SEW shows retry message; no partial documents (dry-run first)", "CPI alert"),
            ("Schema validation failed", "400 from API Management", "APIM analytics")],
    security=[("Consumer authentication", "OAuth 2.0 client credentials; SEW-specific client; IP allow-list"), ("Customer authentication", "Portal login is SEW's responsibility; API trusts SEW client, receives customer / account IDs only for the logged-in user"),
              ("Threat protection", "JSON schema and threat protection, spike arrest, quota"), ("Backend", "Least-privilege technical user ZSC_SEW_TECH")],
    nfr=[("Response time", "p90 < [5] s for move create"), ("Volume", "[x] requests / month (≈111,000 registered users)"), ("Availability", "24 × 7 portal; maintenance windows coordinated with SEW")],
    monitoring=[("API analytics", "Per operation errors / latency"), ("CPI", "Failed messages alert"), ("Business", "Portal moves vs. ZMOV exception cases monthly")],
    artifacts=[("nnww-sew-v1", "API proxy", "move-in, move-out, transfer, budget-billing"), ("NNWW SEW product", "API product", "SEW application / keys"),
               ("NNWW_I06_SEW_Move", "iFlow", "Move-in / out / transfer"), ("NNWW_I06_SEW_BudgetBilling", "iFlow", "Budget-billing plan"),
               ("NNWW_I06_IDEMP", "CPI data store", "Idempotency responses"), ("ZSC_SEW_TECH", "S/4 technical user / role", "Move and budget-billing services only")],
    unit=[("UT-I06-01", "Schema validation", "400 on invalid payload"), ("UT-I06-02", "Move-in dry-run + create", "S/4 move document; 201"),
          ("UT-I06-03", "Idempotent retry", "Same response; one move"), ("UT-I06-04", "Business error", "422 + ZMOV case"), ("UT-I06-05", "Budget billing", "Plan created")],
    open=["SEW API contract (payload, error codes) agreed with SEW", "Payment posting from SEW – path through standard SEW–S/4 payment interface confirmed", "Customer-creation rules for new customers from the portal"],
),
}
assert sorted(TD) == sorted(FS)

# ================================================================== documents
for d, f in FS.items():
    t, dv, sp = TD[d], DEV[d], SPEC[d]
    bpd, st = STORY.get(d, ("—", None))
    fig = os.path.join(FIGDIR, f"fig_tdd_{d.lower().replace('-', '_')}.png")
    flow_figure(d, f["title"], t["nodes"], t["links"], fig)
    D = BrandedDoc(f"Newport News Waterworks  |  TDD {d} {f['title']}", f"v1.0 draft  |  {DATE}")
    D.title(f"Technical Design – {d} {f['title']}", "SAP Service Cloud V2 interface – technical design", "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / Interface (I)"], ["Complexity", dv[5]], ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{bpd} / {st['id'] if st else '—'}"],
        ["Functional specification", f"FS {d} {f['title']} v0.1"],
        ["Status", "Draft for technical review; artifact names are proposals; values in [brackets] confirmed in build / with partner"],
    ], [1.8, 5.2], size=8)
    D.table(["Version", "Description", "Date", "Author"], [["1.0 draft", f"Initial technical design from FS {d} v0.1", DATE, "Nammiai"], ["1.0", "[Approved]", "[Date]", "[Author]"]], [1.0, 3.4, 1.3, 1.3], size=8)

    D.h("1. Introduction", 1)
    D.body(f["req"], bold_lead="Business requirement:")
    D.body(t["pattern"], bold_lead="Integration pattern:")
    D.table(["Reference", "Document"], [[f"FS {d} v0.1", "Functional specification incl. test cases and scripts"], ["SRD v1.0", "NNWW SCv2 Security and Roles Design (integration security)"],
                                        ["SD v1.1", "NNWW SCv2 Solution Design – integration architecture"], ["TS v1.0", "NNWW SCv2 Test Strategy"]], [1.6, 5.4], size=8)

    D.h("2. Technical Architecture", 1)
    D.figure(fig, f"Figure 1 – {d} component flow", width=7.0)
    D.table(["Attribute", "Value"], [list(x) for x in f["overview"]], [1.8, 5.2], size=7.8)
    D.h("2.1 Design decisions", 2)
    D.table(["ID", "Decision", "Rationale"], [list(x) for x in t["decisions"]], [0.4, 3.4, 3.2], size=7.6)
    D.h("2.2 Landscape", 2)
    D.table(["Component", "Non-production", "Production", "Transport"], [list(x) for x in LANDSCAPE], [1.8, 1.5, 1.3, 2.4], size=7.2)

    D.h("3. Processing Design", 1)
    D.h("3.1 Operations", 2)
    D.table(["Operation", "Business meaning", "Processing / backend"], [list(x) for x in f["ops"]], [2.2, 2.2, 2.6], size=7.4)
    D.h("3.2 Step-by-step flow", 2)
    D.table(["Step", "Component", "Technical processing"], [list(x) for x in t["steps"]], [0.45, 1.45, 5.1], size=7.4)

    D.h("4. Endpoints and Adapters", 1)
    D.table(["Connection", "Adapter / protocol", "Address", "Authentication"], [list(x) for x in t["endpoints"]], [1.6, 1.4, 2.4, 1.6], size=7.2)

    D.h("5. Message Design", 1)
    D.h("5.1 Field mapping (from FS)", 2)
    D.table(["Source field", "Target field", "Rule"], [list(x) for x in f["mapping"]], [1.8, 2.8, 2.4], size=7.4)
    D.h("5.2 Sample payload", 2)
    D.body(t["payload"][0], bold_lead="Example:")
    code(D, t["payload"][1])
    D.h("5.3 Value mappings and code lists", 2)
    D.table(["Mapping", "Source values", "Target values"], [list(x) for x in t["valmaps"]], [1.9, 2.6, 2.5], size=7.4)

    D.h("6. Error Handling, Retry and Idempotency", 1)
    D.table(["Situation", "Handling", "Monitoring"], [list(x) for x in t["errors"]], [1.7, 3.8, 1.5], size=7.4)
    D.body(sp["errors"], bold_lead="From FS:")

    D.h("7. Security", 1)
    D.table(["Area", "Design"], [list(x) for x in t["security"]], [1.6, 5.4], size=7.6)

    D.h("8. Non-Functional Requirements", 1)
    D.table(["Requirement", "Target"], [list(x) for x in t["nfr"] + COMMON_NFR], [1.6, 5.4], size=7.6)

    D.h("9. Monitoring and Operations", 1)
    D.table(["Area", "Approach"], [list(x) for x in t["monitoring"]], [1.6, 5.4], size=7.6)
    for x in ["Alerts go to the NNWW 24 × 7 support mailbox / ticket queue (RFP §2.2.8)", "Certificate and secret expiry monitored ([30] days' warning)",
              "Runbook entry per error situation in §6 handed over to support before go-live"]:
        D.bullet(x)

    D.h("10. Artifact Inventory", 1)
    D.table(["Artifact", "Type", "Purpose"], [list(x) for x in t["artifacts"]], [2.6, 1.8, 2.6], size=7.4)
    D.h("10.1 Naming conventions", 2)
    D.table(["Object", "Convention", "Note"], [list(x) for x in NAMING], [1.6, 2.2, 3.2], size=7.4)

    D.h("11. Build and Deployment", 1)
    for x in ["Build in DEV tenants; iFlows and API proxies versioned; configuration parameters externalised (no hard-coded hosts or credentials)",
              "Transport: Cloud Integration and API Management via SAP Cloud Transport Management; S/4 via CTS; SCv2 via tenant transport",
              "Security material and OAuth clients created per environment by the integration administrator",
              "Deployment checklist: externalised parameters set, security material present, value mappings transported, smoke test executed"]:
        D.bullet(x)

    D.h("12. Unit Test Plan", 1)
    D.table(["ID", "Test", "Expected result"], [list(x) for x in t["unit"]], [0.9, 3.1, 3.0], size=7.6)
    D.body(f"Functional test cases TC-{d[3:]}-01 … TC-{d[3:]}-{len(f['tests']):02d} and scripts are in FS {d} and NNWW_SCv2_Interface_Test_Scripts_v1.0.xlsx.")

    D.h("13. Open Points", 1)
    for x in dict.fromkeys(t["open"] + (sp["open"] or [])):
        D.bullet(x)

    D.h("14. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW IT lead", "[Name]", "[Date]"], ["Partner technical lead (if applicable)", "[Name]", "[Date]"],
                                        ["Nammiai integration lead", "[Name]", "[Date]"], ["Nammiai solution architect", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"TDD {d} {f['title'].replace('/', '-')} v1.0.docx")
    try:
        D.save(path)
        print(path)
    except PermissionError:
        print("SKIPPED (open in Word):", path)
