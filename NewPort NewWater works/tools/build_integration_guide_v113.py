# -*- coding: utf-8 -*-
"""Integration Guide v1.12 -> v1.13: section 5 gets
  5.2 Shared configuration steps, 5.3 Integrate Customer Insights with Alerts,
  5.4 Service use and configuration per communication configuration (111 services),
taken from the Communication Configuration Service Checklist v1.3 (columns R and S).
The original v1.12 is not changed. Run: python tools/build_integration_guide_v113.py
"""
import os, re
import openpyxl
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
IMP = r"C:\Users\jnamm\OneDrive\Documents\NewPort NewWater works\HCL SV2 System\Important_Docs"
IG_IN = os.path.join(IMP, "SAP Service Cloud V2 for Utilities - Integration Guide v1.12.docx")
IG_OUT = os.path.join(IMP, "SAP Service Cloud V2 for Utilities - Integration Guide v1.13.docx")
CHK = os.path.join(ROOT, "Comunication Configuration", "SC V2 Utilities - Communication Configuration Service Checklist (Meter-to-Cash) v1.3.xlsx")
DATE = "2026-12-10"

# ------------------------------------------------------------------ data from checklist v1.3
ws = openpyxl.load_workbook(CHK)["Service Checklist"]
groups = {}
for r in range(2, ws.max_row + 1):
    n = ws.cell(r, 1).value
    if not isinstance(n, int):
        continue
    cfg, svc, where, s4, prio, use, steps = (ws.cell(r, c).value for c in (2, 3, 4, 5, 11, 18, 19))
    s4 = "isu_c4c_v2_contracts_get" if s4 == "su_c4c_v2_contracts_get" else s4
    m = re.search(r"API path = (\S+)", steps or "")
    spec = re.search(r"Service-specific: (.*)", steps or "")
    setup = []
    if m: setup.append(f"API path {m.group(1)}")
    if s4 and s4 not in ("-",): setup.append(f"S/4: {s4}")
    if spec: setup.append(spec.group(1).strip())
    if n <= 4 or n >= 108 or n == 22:
        setup = [steps.replace("\n", " ")]          # special rows keep their full steps
    groups.setdefault(cfg, []).append((str(n), str(svc).replace("\xa0", " "), prio or "", use or "", " · ".join(setup)))

SHARED = [
 ("SC V2", "Communication system", "System Settings › Integration › Communication Systems: create U03 – Display ID = S/4 business system; Inbound tab: communication user and password or certificate (this is the SC V2 credential deployed in Integration Suite); Outbound tab: HTTPS, host = Integration Suite runtime host without https://, Basic or certificate → save, activate."),
 ("SC V2", "Copy the template", "Communication Configurations → filter 'SAP Delivered Communication Configurations' → open the utilities template → Copy. SAP templates are inactive and cannot be changed; never use Create (+) for a utilities configuration – a blank configuration has none of the SAP entries."),
 ("SC V2", "Fill the copy", "Communication system U03; value mapping group 'Integration with SAP S/4HANA' (or the project group with it as parent). Master Data: Asynchronous Inbound Configurations → Search and Add the replication services. All other utilities configurations: HTTP Data → Search and Add the services in 5.4; each API path must equal the iFlow endpoint path. Save → activate."),
 ("SC V2", "Code lists and features", "Settings › Utilities › General › Import Codelists (lock reasons, billing block / release block reasons, invoice reversal reason); Feature Activation Hub ('Utilities – Invoice Reversal', optional 'Utilities Insights'); Move Process general settings."),
 ("Integration Suite", "Packages and credentials", "Copy the three packages (Master Data, Premise, Contract Account Integration with SAP S/4HANA); deploy user credentials for SC V2 and S/4; extend only through Request/Response Exit scripts."),
 ("Integration Suite", "Deploy", "Master Data iFlows: sender role ESBMessaging.send, SC V2 receiver host:443 with SC V2 credential → Deploy. Premise and Contract Account packages: Automated Integration Flow Deployment Configurator (CloudConnectorLocationID, S4Client, S4Host, S4Port 443) → configure all iFlows → Deploy All."),
 ("Cloud Connector", "Mapping", "Cloud to on-premise ABAP system over HTTPS, virtual host:443, resource /sap/bc/srt/ with sub-paths (section 8)."),
 ("S/4HANA", "Service definitions and bindings", "SE80 package ISU_C4C_PROXY: every isu_c4c_v2_* service definition active with its operations and SAP Notes applied (section 6.4). SOAMANAGER › Simplified Web Service Configuration: binding per service (basic or X.509). Replication consumer proxies and logical ports: section 6.2."),
 ("All", "Test and monitor", "Test each function with a test customer; errors in SC V2 Message Monitoring, Integration Suite message monitor, S/4 SRT_UTIL and SLG1 (section 13)."),
]

ALERTS = [
 "SC V2: Communication Configurations → filter SAP Delivered → open 'Integrate Customer Insights with Alerts' (template present in the tenant, created 01/19/2025) → Copy. Do not use Create (+): the blank configuration seen on 10 Dec 2026 has no HTTP entry and must be discarded.",
 "In the copy: communication system U03, value mapping group 'Integration with SAP S/4HANA' (not used by alerts, no harm). Fill only HTTP Data: Search and Add 'Get Alert messages', API path /v2/alert. Leave asynchronous inbound, synchronous inbound, asynchronous outbound and scheduled outbound empty. Save → activate.",
 "Integration Suite: deploy 'Get Alerts_Reference Integration Flow' with endpoint /v2/alert and the S/4 receiver.",
 "S/4HANA: SOAMANAGER binding for isu_c4c_v2_alerts (/sap/bc/srt/scs/sap/isu_c4c_v2_alerts?sap-client=…); maintain the alert types and texts for contract account and premise.",
 "Test: open a test customer in Agent Desktop – external alerts show only there, for account, individual customer, contact, contract account and premise (Solution Guide 35.2.1–35.2.2).",
 "Use for NNWW: replaces the CRM 'Customer Alert Count' report and 'Set Priority for IC Alerts' (SAP Note 2388153).",
]


# ------------------------------------------------------------------ 4.12A Standard Events for NNWW
EV_ROWS = [
 ("sap.ssc.caseService.caseCreated.v1 / caseUpdated.v1", "Likely yes", "Case status back to the SEW portal for portal-raised cases (SEW portal exceptions, outside SvC); letter trigger to Datamatx at case closure (claims, complaint responses); regulatory log for water-quality cases; near-real-time case feed for reporting. Filter on case type and status in the iFlow – every update fires the event. Confirm in the SEW, letters and reporting workshops."),
 ("accountservice / individual customer / contact events", "No", "Customers created in SC V2 reach S/4 through the standard business partner replication; S/4 stays the master. Only if a third system needs SC V2 customer changes."),
 ("accounthierarchyservice events", "No", "NNWW does not use account hierarchies."),
 ("chat / phone call / e-mail interaction events", "Not in scope", "Only if contact-centre analytics or quality monitoring needs SC V2 interactions pushed."),
 ("Sales objects (opportunity, lead, quote …)", "No", "Not used by NNWW."),
]
EV_TROUBLE = [
 ("'An active communication configuration already exists. Please disable it via the communication configuration UI' when switching on Activate Event Hub",
  "SC V2 dispatches standard events through one channel only: either an active copy of 'Send Events to External Systems' (HTTP POST to host + API path) or Event Hub. A copy is already active, so Event Hub is refused.",
  "NNWW: keep the HTTP channel to Integration Suite and leave Event Hub off – no fix needed. Check which copy is active (Communication Configurations, without the SAP Delivered filter), its communication system and API path. Switch to Event Hub only after an architecture decision (Event Mesh / Event Hub is not licensed – decision B-3) by first deactivating that copy."),
 ("Events enabled but nothing arrives", "No active 'Send Events to External Systems' copy, wrong API path, or the 15-minute configuration cache.", "Check the copy is active and the path matches the iFlow; wait 15 minutes; check Standard Events Monitoring and the Integration Suite message monitor."),
 ("Events ABORTED, later ones PENDING", "Dispatch is ordered per record; one failed event blocks the rest for that record.", "Fix the receiver, then Resend the ABORTED event in Standard Events Monitoring; PENDING events follow automatically."),
 ("Events switched on with no business owner (seen in the tenant on 10 Dec 2026: accountHierarchyCreated, accountCreated, caseCreated, caseUpdated)", "Left on from a test.", "Turn off what NNWW does not use, or point the copy at a test iFlow, so monitoring does not fill with noise."),
]

# ------------------------------------------------------------------ build
doc = Document(IG_IN)
body = doc.element.body
anchor = next(p for p in doc.paragraphs if p.style.name == "Heading 1" and p.text.startswith("6. SAP S/4HANA configuration"))._p
new = []

def para(text, bold_lead=None):
    p = doc.add_paragraph()
    if bold_lead: p.add_run(bold_lead).bold = True
    p.add_run(text); new.append(p._p)

def head(text, lvl):
    new.append(doc.add_heading(text, level=lvl)._p)

def shade(cell, h):
    tcPr = cell._tc.get_or_add_tcPr(); s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), h); tcPr.append(s)

def table(hdr, rows, widths, bold_first=True):
    t = doc.add_table(rows=1, cols=len(hdr)); t.style = "Table Grid"; t.autofit = False
    for i, h in enumerate(hdr):
        c = t.rows[0].cells[i]; c.text = ""; r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); shade(c, "0B3D91")
    for row in rows:
        cells = t.add_row().cells
        for j, v in enumerate(row):
            cells[j].text = ""; r = cells[j].paragraphs[0].add_run(str(v)); r.font.size = Pt(8)
            r.bold = bold_first and j == 1
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
    new.append(t._tbl); para("")

para("SAP-delivered templates checked in the tenant on 10 Dec 2026 (filter 'SAP Delivered Communication Configurations', 62 entries): all utilities templates are present – "
     "Utilities Master Data, – Premise, – Move, – Common, – Financials, – Collections, – Contract Account, – Utilities Sales (name truncated) and Customer Insights with Alerts. "
     "Collections and Contract Account can therefore be copied and activated in the U03 tenant. The screenshots came from tenant my1000733; confirm it is the project tenant.")

head("5.2 Shared configuration steps for every utilities communication configuration", 2)
para("Do these once; the per-service tables in 5.4 then list only what is specific to each service.")
table(["Layer", "Step", "What to do"], SHARED, [2.6, 3.4, 12.0])

head("5.3 Integrate Customer Insights with Alerts", 2)
for k, s in enumerate(ALERTS, 1):
    para(f"{k}. {s}")

head("5.4 Service use and configuration per communication configuration", 2)
para("For each service: what the agent or business uses it for, and the setup specific to it on top of 5.2. "
     "Priority: Core = Meter-to-Cash front office; Recommended = usually needed; Optional = only if in scope; Do not use = deprecated. "
     "The same content, with status columns, is in the Communication Configuration Service Checklist v1.3 (columns R and S).")
order = list(groups)
for k, cfg in enumerate(order, 1):
    title = {"- (CPI only)": "Integration Suite helper (no SC V2 configuration)", "(confirm in SAP Note 3253818 attachment)": "Services to confirm in the SAP Note 3253818 attachment"}.get(cfg, cfg)
    head(f"5.4.{k} {title}", 3)
    table(["#", "Service", "Priority", "What it is used for", "Service-specific setup"], groups[cfg], [0.8, 3.4, 1.6, 6.0, 6.2])

for el in new:
    body.remove(el); anchor.addprevious(el)


# 4.13 Inbound Custom Events – replace the 'verify in tenant' placeholder
h413 = next(p for p in doc.paragraphs if p.style.name == "Heading 2" and p.text.startswith("4.13 "))._p
h414 = next(p for p in doc.paragraphs if p.style.name == "Heading 2" and p.text.startswith("4.14 "))._p
el = h413.getnext()
while el is not None and el is not h414:
    nxt = el.getnext(); body.remove(el); el = nxt
new = []
para("", bold_lead="Purpose")
para("An external system pushes an event into SC V2, mainly to show it on the customer's Timeline (optionally with conditions). It is the inbound counterpart of Standard Events and works only with custom services (Solution Guide 17.2–17.4).")
para("", bold_lead="Steps")
for k, st in enumerate([
    "Extensibility › Custom Services: create the custom service (custom entity) that describes the event data, including the SC V2 ID of the anchor object (account, individual customer, case).",
    "Integration › Inbound Custom Events: enable the custom service's events for inbound use and map them to the communication system of the sender (Integration Suite).",
    "Assign the custom service to the administrator's business role.",
    "Sender posts to {tenant}/sap/c4c/api/v1/inbound-data-connector-service/events, type customer.ssc.<customservice>.event.<eventname>; the data block must contain the SC V2 ID – SC V2 does no ID mapping for these events, so the iFlow looks the ID up (External ID Mapping export or SC V2 API).",
    "System Settings › Timeline › Timeline Configuration › Event View › New Event: custom service, event name, card description, anchor object, title with {field} placeholders (text fields and static code lists only), conditions on the inbound event type → Activate → subscriber objects → Subscriber View › Show on Timeline.",
    "Monitor in Integration › Event Monitoring. Limits: 30 custom timeline events; retention 2 years in production, 3 months in test tenants; delete the timeline event before deleting its custom service.",
], 1):
    para(f"{k}. {st}")
para("", bold_lead="Utilities notes – NNWW")
para("Rule: if someone must act on the event, create a case (D4, S/4 events → SC V2 cases and interactions). If the agent only needs to see it, use an inbound custom event on the timeline. Each event type is a small development (custom service + iFlow + timeline event) and goes through the RICEFW list and SOW change control.")
table(["Candidate event", "Source", "Why on the timeline", "Decide in"], [
    ("AMI leak / high-usage alert sent to the customer", "Sentryx → S/4 → Integration Suite", "Agent sees the alert before the customer calls", "AMI workshop"),
    ("Field order completed (turn-on, meter exchange)", "Clevest → S/4", "'When was my water turned on?' answered at a glance", "Field work workshop"),
    ("Portal transaction (move request, budget billing sign-up)", "SEW", "Shows what the customer did online", "SEW workshop"),
    ("Payment received / payment arrangement broken", "PromisePay / S/4", "Context for collections calls", "Billing and collections workshop"),
    ("Outage or main-break notice for the premise", "Cityworks / outage source", "Explains a burst of calls from one area", "Trouble calls workshop"),
], [4.5, 3.5, 6.0, 4.0], bold_first=False)
para("Source: Solution Guide SC V2 §17.2–17.4 (custom timeline events), §47 Event Monitoring.")
for el in new:
    body.remove(el); h414.addprevious(el)




# 4.8 Value Mapping – NNWW group and candidate mappings (inserted before 4.9)
h49 = next(p for p in doc.paragraphs if p.style.name == "Heading 2" and p.text.startswith("4.9 "))._p
new = []
para("", bold_lead="Value Mapping Group – NNWW setup")
for k, st in enumerate([
    "Create one group for NNWW (e.g. 'NNWW S/4HANA') with SAP's read-only 'Integration with SAP S/4HANA' as Parent Mapping Group – it inherits SAP's standard mappings; add or override only what differs for NNWW.",
    "Assign this group in the Value Mapping Group field of every utilities and core communication configuration copy (all on U03), so every message is translated the same way.",
    "Rule for Missing Mapping: Raise Error for codes that must be right (business partner roles, relationship types, region); Pass-Through for codes identical in both systems. Pass-Through can push an unknown code into S/4 where it fails later; Raise Error stops the message visibly in Message Monitoring.",
    "Per tenant: plan to re-create or import the group in each tenant (test, production) and confirm in the landscape whether it is carried over. Verified in production by cutover freeze task C014 ('value mappings verified in PRD').",
    "Symptom of a gap: a 'value not found' or mapping error on a business partner / customer message in Message Monitoring – add the code pair to the group, then retry the message.",
], 1):
    para(f"{k}. {st}")
table(["Value (code list)", "Why NNWW may need a mapping", "Rule for missing mapping", "Decide in"], [
    ("Region / county", "Virginia region and locality keys if S/4 uses different keys than SC V2", "Raise Error", "BPD-01 customer master data"),
    ("Business partner role", "Custom NNWW roles (e.g. landlord / owner) used for owner allocation", "Raise Error", "BPD-01 / BPD-02"),
    ("Relationship type", "Custom relationship categories (owner–tenant, contact person)", "Raise Error", "BPD-01"),
    ("Title, academic title", "Only if NNWW S/4 customizing uses its own keys", "Pass-Through", "BPD-01"),
    ("Customer classification / communication preference", "Only if S/4 uses NNWW-specific codes", "Pass-Through", "BPD-01"),
    ("Country, language", "Normally identical – no mapping needed", "Pass-Through", "–"),
], [3.6, 7.0, 3.0, 4.4], bold_first=False)
para("Not value mapping: utilities code lists (lock reasons, invoice reversal reasons, meter reading reasons, disconnection codes) are imported via Utilities › General Settings with the code list download utility (SAP Note 3691714) – see section 10.1.")
for el in new:
    body.remove(el); h49.addprevious(el)

# 4.10 External Link – NNWW candidates and checks (inserted before 4.11)
h411 = next(p for p in doc.paragraphs if p.style.name == "Heading 2" and p.text.startswith("4.11 "))._p
new = []
para("", bold_lead="Utilities notes – NNWW")
para("External Link passes one ID ({displayId} = the record's external ID, i.e. the S/4 number from replication or migration). It only works on records that carry that ID – "
     "replicated and migrated records do (see External ID Mapping and reconciliation step R3a); a record created in SC V2 that has not reached S/4 yet has no link target. "
     "The agent still needs network access to S/4 (U03 is on-premise: corporate network or VPN), an S/4 user and ideally single sign-on; otherwise each click ends at the S/4 sign-in page.")
table(["SC V2 object", "Opens in S/4", "Link pattern (example – confirm the S/4 launchpad and WebGUI URLs)", "Status"], [
    ("Account / individual customer", "Business partner (BP or Fiori business partner fact sheet)", "https://<s4 host>/sap/bc/ui2/flp#BusinessPartner-displayFactSheet?BusinessPartner={displayId}", "Candidate"),
    ("Contract account (utilities)", "Contract account display (CAA3) or account balance (FPL9)", "WebGUI: https://<s4 host>/sap/bc/gui/sap/its/webgui?~transaction=*CAA3 FKKVKP-VKONT={displayId}", "Verify object is offered"),
    ("Premise / point of delivery", "Premise display (ES62) / point of delivery", "WebGUI with ~transaction=*ES62 and the premise field", "Verify object is offered"),
    ("Service order", "S/4 service or maintenance order", "Fiori or WebGUI order display with the order number", "Candidate"),
], [3.2, 4.0, 7.6, 3.2], bold_first=False)
para("", bold_lead="Checks")
for k, st in enumerate([
    "Verify in the tenant which objects the Object list offers. If premise, point of delivery or utilities contract account are not offered, links from those screens need a custom button or mashup instead.",
    "Test each link with a real migrated record in the test tenant: correct S/4 object opens, single sign-on works, no second login.",
    "Limits for the 'by link' items in the CRM developments list: owner allocation (EC70/EC71), correct implausible read and calling EL27 need a transaction with parameters, sometimes several. External Link passes one ID only – test each case; where one ID is not enough, use a WebGUI URL with transaction parameters behind a custom action, or the user opens S/4 directly.",
    "Per tenant: the link host is set per landscape – test tenant → test S/4, production tenant → production S/4. Check the hosts in production during cutover (freeze task C017) and in the go-live checklist (section 15).",
    "If the S/4 page is embedded rather than opened in a new tab, add the S/4 host to the Content Security Policy settings.",
], 1):
    para(f"{k}. {st}")
for el in new:
    body.remove(el); h411.addprevious(el)

# 4.14 NNWW note and section 15 go-live checklist items
import copy as _copy
ps = doc.paragraphs
i414 = next(k for k, q in enumerate(ps) if q.style.name == "Heading 2" and q.text.startswith("4.14 "))
last_b = next(q for q in ps[i414 + 1:] if q.style.name == "List Bullet" and q.text.startswith("An active rule without systems"))
nb = _copy.deepcopy(last_b._p)
for r in nb.findall(qn("w:r"))[1:]:
    nb.remove(r)
nb.findall(qn("w:r"))[0].find(qn("w:t")).text = ("NNWW: one S/4HANA system behind communication system U03, so no rule is needed – leave this screen empty (nothing active). "
    "Revisit only if a second back end is added or outbound messages must be split by an attribute. Check before go-live that no rule has been activated: "
    "an active rule with no or wrong systems silently stops outbound messages (e.g. customers created in SC V2 not reaching S/4). See section 15.")
last_b._p.addnext(nb)

i15 = next(k for k, q in enumerate(ps) if q.style.name == "Heading 1" and q.text.startswith("15. Go-live"))
boxes = []
for q in ps[i15 + 1:]:
    if q.style.name.startswith("Heading"):
        break
    if q.text.startswith("☐"):
        boxes.append(q)
prev = boxes[-1]._p
for txt in ("☐ Communication System Determination: no active rules in production (single S/4HANA system U03, section 4.14).",
            "☐ Standard Events: only the event types agreed for NNWW enabled, 'Send Events to External Systems' copy points to the production iFlow, Event Hub off (section 4.12A).",
            "☐ External Links: every link host points to production S/4HANA (not test); links tested with a migrated record and single sign-on (section 4.10)."):
    nbx = _copy.deepcopy(boxes[-1]._p)
    runs = nbx.findall(qn("w:r"))
    for r in runs[1:]:
        nbx.remove(r)
    runs[0].find(qn("w:t")).text = txt
    prev.addnext(nbx); prev = nbx

# 4.12A after 4.12, before 4.13
new = []
anchor2 = next(p for p in doc.paragraphs if p.style.name == "Heading 2" and p.text.startswith("4.13 "))._p
head("4.12A Standard Events for NNWW – decision and troubleshooting", 2)
para("Standard Events push business events raised in SC V2 (e.g. case created) as an HTTP POST to an external endpoint. For NNWW the endpoint is an Integration Suite iFlow, which routes the event to the receiving system. Event Hub stays off: Integration Suite is the only BTP service and Event Mesh is not licensed (decision B-3).")
para("Setup: (1) business service sap.crm.service.eventBridgeService on the admin role; (2) communication system for the Integration Suite host; (3) copy 'Send Events to External Systems', select that system, set the iFlow path in HTTP Data, activate; (4) Integration › Standard Events: enable only the event types below; (5) monitor in Standard Events Monitoring (Solution Guide 47.12).")
table(["Event type", "NNWW", "Use / reason"], EV_ROWS, [5.0, 2.0, 11.0])
head("Troubleshooting", 3)
table(["Symptom", "Cause", "Action"], EV_TROUBLE, [5.0, 5.5, 7.5], bold_first=False)
for el in new:
    body.remove(el); anchor2.addprevious(el)

for p in doc.paragraphs[:12]:
    for r in p.runs:
        if "Version 1.12 · 2026-12-08" in r.text:
            r.text = r.text.replace("Version 1.12 · 2026-12-08", f"Version 1.13 · {DATE}")
        if r.text.startswith("v1.12: 9A"):
            r.text = ("v1.13: 5.2 shared configuration steps, 5.3 Integrate Customer Insights with Alerts, 5.4 use and configuration of every service (111) per communication configuration; "
                      "template check of 10 Dec 2026 in 5.1; 4.12A Standard Events for NNWW (event decision, Event Hub vs communication configuration, troubleshooting incl. the 'active communication configuration already exists' error); 4.13 Inbound Custom Events rewritten (setup, limits, NNWW candidate events); 4.8 Value Mapping Group NNWW setup (own group with SAP parent, missing-mapping rules, per-tenant, candidate mappings); 4.10 External Link NNWW notes (link candidates, utilities object check, limits for the 'by link' developments, per-tenant hosts); 4.14 NNWW decision (no Communication System Determination rules); three go-live checklist items in section 15. ") + r.text
assert any(f"Version 1.13 · {DATE}" in p.text for p in doc.paragraphs[:12]), "version line not updated"
assert any(p.text.startswith("v1.13:") for p in doc.paragraphs[:12]), "history not updated"
for sec in doc.sections:
    for p in sec.footer.paragraphs:
        for r in p.runs:
            r.text = r.text.replace("Integration Guide v1.12", "Integration Guide v1.13")
doc.save(IG_OUT)
print(IG_OUT, {c: len(v) for c, v in groups.items()})
