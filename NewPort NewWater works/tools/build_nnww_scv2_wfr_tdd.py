# -*- coding: utf-8 -*-
"""NNWW - Technical Design Documents (v1.0 draft) for SC-W01 (approval workflow), SC-F01 (agent card-payment page)
and SC-R01 (front-office analytics).

Builds on the workflow / form / report FS content and reuses the helpers / common content of the interface TDD
generator. Object names are proposals; values in [brackets] are confirmed in build or with NNWW / SEW.

Usage: python build_nnww_scv2_wfr_tdd.py
"""
import os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


WF = load("build_nnww_scv2_wfr_fs.py", "assert sorted(FS)")
T = load("build_nnww_scv2_interface_tdd.py", "# ================================================================== interface technical content")
BrandedDoc, code, flow_figure = T["BrandedDoc"], T["code"], T["flow_figure"]
LANDSCAPE, NAMING, COMMON_NFR, OUTDIR, FIGDIR = T["LANDSCAPE"], T["NAMING"], T["COMMON_NFR"], T["OUTDIR"], T["FIGDIR"]
FS, DEV, SPEC, STORY = WF["FS"], WF["DEV"], WF["SPEC"], WF["STORY"]
KIND = {"W": "workflow", "F": "form / page", "R": "report / analytics"}

TD = {
"SC-W01": dict(
    pattern="SCv2 custom service 'Posting Request' captures manual charges, credits and refunds raised from the Customer Hub; Cloud Integration passes the request to S/4, which stores it in a request object and starts a custom S/4 flexible-workflow scenario. Approvers decide in My Inbox; on approval S/4 posts the FI-CA document and returns status and document number to SCv2. Requests inside cases use the SCv2 case approval step instead.",
    nodes=[("SCv2", "Custom service\nPosting Request\n(Customer Hub)", "scv2"), ("Cloud Integration", "NNWW_W01_Posting_Request\nNNWW_W01_Posting_Status", "btp"),
           ("S/4HANA", "ZSC_W01_REQ request object\nFlexible workflow\nscenario ZSC_W01", "s4"), ("My Inbox", "SAP Build Work Zone\nApprove / reject\ne-mail notification", "btp"), ("S/4 FI-CA", "BAPI_CTRACDOCUMENT_CREATE\nRefund via payment run", "s4")],
    links=[(0, 1, "event / REST", True), (1, 2, "SOAP", True), (2, 3, "task", True), (2, 4, "post on approval", False)],
    decisions=[("D1", "S/4 custom flexible-workflow scenario on a request object (recommended) instead of SAP Build Process Automation", "Approval, posting and audit stay in S/4; no extra BTP runtime; BPA remains the fallback (10 users licensed)"),
               ("D2", "Band A1 (≤ threshold) posts directly without workflow", "No approval overhead for small amounts"),
               ("D3", "Approver determination through S/4 Teams and Responsibilities (by band and team); requester always excluded", "Maintained by business; segregation of duties"),
               ("D4", "Second SCv2 custom service (with SC-X01 Letter Request)", "Within the 30-custom-service limit; own list, status and API")],
    build_title="Workflow and request object design",
    build_hdr=["Object", "Type", "Design"],
    build=[("Posting Request (SCv2)", "Custom service", "Fields: contract account, BP, type (charge / credit / refund), amount, reason code, note, requester, status (Requested / Pending approval / Approved / Posted / Rejected / Failed), S/4 request ID, FI-CA document no., rejection reason"),
           ("ZSC_W01_REQ", "S/4 table + class ZCL_SC_W01_REQUEST", "Request header with status, band, approver, decision log; raises event CREATED for the workflow"),
           ("ZSC_W01", "Flexible-workflow scenario (Manage Workflows app)", "Start condition: band ≥ A2 or refund to closed account; step 1 approval by responsibility rule; step 2 for band A4 (Finance manager); deadline [2] days reminder, [4] days escalation"),
           ("ZSC_W01_BAND", "Customising table", "Band, amount from / to, closed-account flag, team, responsibility rule"),
           ("Responsibility rules", "Teams and Responsibilities", "Team types W01_SUP, W01_CSM, W01_FIN with members per band"),
           ("ZCL_SC_W01_POSTING", "Class", "On approval: BAPI_CTRACDOCUMENT_CREATE (main / sub transaction per type); refund: credit + payment method for refund run (City Finance / MUNIS)"),
           ("ZSC_W01_POSTING_REQUEST / _STATUS", "Service provider / consumer proxies", "Inbound request from CPI; outbound status to CPI")],
    steps=[("1", "SCv2", "Agent creates Posting Request; validation (amount > 0, reason mandatory, closed-account refund flag)"),
           ("2", "SCv2 → CPI → S/4", "Event → NNWW_W01_Posting_Request → ZSC_W01_POSTING_REQUEST creates ZSC_W01_REQ; band determined"),
           ("3", "S/4", "Band A1 → posting immediately; other bands → event CREATED starts flexible workflow ZSC_W01"),
           ("4", "My Inbox", "Approver (≠ requester) approves / rejects with comment; reminders and escalation by deadline"),
           ("5", "S/4", "Approved → ZCL_SC_W01_POSTING posts FI-CA document; rejected → status Rejected"),
           ("6", "S/4 → CPI → SCv2", "Status proxy → NNWW_W01_Posting_Status PATCHes the SCv2 record (status, document no., reason); timeline entry")],
    endpoints=[("SCv2 → Cloud Integration", "Event notification (HTTPS)", "https://[cpi-host]/http/nnww/w01/posting-request", "OAuth client credentials"),
               ("Cloud Integration → S/4", "SOAP via Cloud Connector", "/sap/bc/srt/xip/sap/zsc_w01_posting_request", "X.509 technical user ZSC_W01_TECH"),
               ("S/4 → Cloud Integration → SCv2", "SOAP → REST", "https://[cpi-host]/cxf/nnww/w01/status → custom-service API", "Client certificate / SCv2 communication user"),
               ("My Inbox", "Fiori (Work Zone)", "S/4 My Inbox app via Work Zone", "SSO (IAS)")],
    sample=("Posting request (Cloud Integration → S/4)", """<ns:PostingRequest xmlns:ns="urn:nnww:scv2:posting">
  <RequestID>PR-000004512</RequestID>
  <Type>CREDIT</Type>
  <ContractAccount>210000045678</ContractAccount>
  <Amount currency="USD">1250.00</Amount>
  <ReasonCode>LEAK_ADJ</ReasonCode>
  <Requester>JDOE</Requester>
  <Note>Leak adjustment per policy – plumber invoice attached in case</Note>
</ns:PostingRequest>"""),
    errors=[("Posting fails after approval", "Status Failed with BAPI message; back office posts manually; workflow log kept", "S/4 application log + SCv2 list"),
            ("No approver found", "Workflow to administrator queue; alert", "Workflow monitor"), ("S/4 unavailable at request", "CPI JMS retry; status stays Requested", "CPI alert"),
            ("Requester is only team member", "Escalate to next band", "Workflow log")],
    security=[("Segregation of duties", "Requester excluded from approvers; approver cannot change amount"), ("Authorisation", "Posting Request create only for Z_BILLING / Z_COLLECTIONS / Z_SUPERVISOR"),
              ("Posting user", "ZSC_W01_TECH limited to FI-CA document create for NNWW main / sub transactions"), ("Audit", "Workflow log + ZSC_W01_REQ decision log retained per City policy")],
    nfr=[("Posting after approval", "< [1] min"), ("Volume", "[x] requests / month")],
    artifacts=[("Posting Request", "SCv2 custom service", "Entity, UI, API, event"), ("NNWW_W01_Posting_Request / _Status", "iFlows", "Request / status"),
               ("ZSC_W01_REQ, ZSC_W01_BAND", "S/4 tables", "Request object, bands"), ("ZSC_W01", "Flexible-workflow scenario", "Approval steps"),
               ("ZCL_SC_W01_REQUEST / _POSTING", "S/4 classes", "Request, posting"), ("ZSC_W01_POSTING_REQUEST / _STATUS", "S/4 proxies", "Inbound / outbound")],
    unit=[("UT-W01-01", "Band determination for each band", "Correct band / start condition"), ("UT-W01-02", "Responsibility rule", "Approver ≠ requester"),
          ("UT-W01-03", "Approve → posting", "FI-CA document; status Posted"), ("UT-W01-04", "Reject", "No posting; status Rejected with reason"), ("UT-W01-05", "Deadline", "Reminder and escalation")],
    open=["Approval thresholds and approvers (NNWW Finance)", "Main / sub transactions per posting type", "Flexible workflow vs. Build Process Automation final decision"],
),
"SC-F01": dict(
    pattern="HTML mashup in SCv2 requests a single-use payment session from SEW through API Management and opens SEW's hosted payment page in a pop-up. Card data is entered only on the SEW page; SEW authorises and posts the payment to S/4 through the existing SEW payment interface. No card data ever reaches SCv2, Integration Suite or S/4.",
    nodes=[("SCv2 Customer Hub", "HTML mashup\n'Take card payment'", "scv2"), ("API Management", "nnww-sew-pay-v1\ncreate payment session", "btp"),
           ("SEW hosted page", "Card entry (PCI scope)\nauthorisation", "ext"), ("S/4 FI-CA", "Payment via existing\nSEW → S/4 interface", "s4")],
    links=[(0, 1, "session request", True), (1, 2, "REST", True), (2, 3, "payment post", False)],
    decisions=[("D1", "Hosted page (redirect / pop-up) rather than embedded fields", "Keeps SAP systems out of PCI scope"),
               ("D2", "Single-use session token instead of account / amount in the URL", "No personal data in URLs; tamper-proof amount"),
               ("D3", "Payment posted by SEW's existing interface", "No new payment interface; one posting path for portal and agent")],
    build_title="Page and session design",
    build_hdr=["Element", "Type", "Design"],
    build=[("Take card payment", "SCv2 HTML mashup (button on Customer Hub and payment arrangements)", "Reads contract account and open amount from context; agent can change amount"),
           ("Session request", "API Management proxy nnww-sew-pay-v1 → SEW session API", "POST contract account, amount, agent ID; returns hosted-page URL with single-use token ([15] min)"),
           ("Hosted page", "SEW", "Opens in pop-up; card number, expiry, CVV only here; SEW shows confirmation"),
           ("Confirmation", "SEW page → agent", "Confirmation number displayed; agent notes it on the interaction (optional SEW callback → SC-I04 timeline entry)"),
           ("Posting", "Existing SEW → S/4 payment interface", "Payment visible in SCv2 Financials after posting")],
    steps=[("1", "SCv2", "Agent clicks 'Take card payment'; mashup shows account and amount"),
           ("2", "Mashup → API Management", "POST /sew-pay/v1/sessions (OAuth; origin check SCv2 tenant)"),
           ("3", "API Management → SEW", "SEW creates session; returns URL with single-use token"),
           ("4", "Browser", "Pop-up opens SEW hosted page; customer card data keyed by agent into SEW only"),
           ("5", "SEW", "Authorises; shows confirmation; posts payment to S/4 via existing interface"),
           ("6", "SCv2", "Agent records confirmation number on interaction; payment appears in Financials")],
    endpoints=[("Mashup → API Management", "HTTPS", "https://[apim-host]/sew-pay/v1/sessions", "[OAuth via IAS token / origin check – confirmed in build]"),
               ("API Management → SEW", "HTTPS", "[SEW session API]", "SEW client credentials in APIM key-value map"),
               ("Browser → SEW", "HTTPS pop-up", "[SEW hosted page]?token=<single-use>", "SEW session token")],
    sample=("Session request / response (mashup ↔ API Management)", """POST /sew-pay/v1/sessions
{ "contractAccount": "210000045678", "amount": 84.37, "currency": "USD", "agentId": "JDOE" }

201 Created
{ "sessionId": "c1f0…", "hostedPageUrl": "https://[sew-host]/pay?token=<single-use>", "expiresIn": 900 }"""),
    errors=[("Card declined", "SEW message; no SAP posting", "—"), ("Session API unavailable", "Mashup message; agent retries or uses back-up process", "APIM analytics"),
            ("Pop-up blocked", "Mashup instructs to allow pop-ups for SEW host", "—"), ("Posting interface error", "SEW / S/4 interface monitoring (existing)", "Existing")],
    security=[("PCI", "No card data in SCv2, Integration Suite, S/4, logs or screenshots; payload inspection in test E2E-10"),
              ("URL", "Single-use token only; no account, amount or names in URL"), ("Access", "Button only for payment-taking roles (Z_CSR, Z_COLLECTIONS)")],
    nfr=[("Session creation", "< [2] s"), ("Availability", "SEW hosted-page SLA")],
    artifacts=[("Take card payment", "SCv2 HTML mashup", "Button + session call"), ("nnww-sew-pay-v1", "API proxy", "Session creation"), ("SEW session API / hosted page", "SEW", "Partner-delivered")],
    unit=[("UT-F01-01", "Session creation", "URL with token returned"), ("UT-F01-02", "Token reuse", "Rejected by SEW"), ("UT-F01-03", "Payload inspection", "No card data in SAP payloads / logs"),
          ("UT-F01-04", "Role without payment rights", "Button hidden")],
    open=["SEW confirmation of hosted page and session API for agents", "Optional confirmation callback to SCv2 timeline"],
),
"SC-R01": dict(
    pattern="Contact-centre analytics use copies of SAP standard SCv2 stories in SAP Analytics Cloud (SSO), adapted to NNWW case types and teams, plus one custom story for repeat contacts; move and portal statistics come from S/4 CDS analytical queries shown in Fiori.",
    nodes=[("SCv2", "Cases, interactions\nanalytics data", "scv2"), ("SAP Analytics Cloud", "Stories R01–R04, R06\n(copies of SAP stories)", "btp"),
           ("S/4HANA", "CDS ZI_SC_MOVE_STATS\nZC_SC_MOVE_STATS_Q", "s4"), ("Fiori", "Analytical query app\nR05 move statistics", "s4")],
    links=[(0, 1, "live / SSO", True), (2, 3, "OData", True)],
    decisions=[("D1", "Copy SAP standard stories, never edit originals", "SAP updates stay available"), ("D2", "Move statistics in S/4 CDS, not replicated to SCv2", "S/4 holds move documents for all channels"),
               ("D3", "Channel derived from creating user / technical user", "No extra field needed on move documents")],
    build_title="Story and CDS design",
    build_hdr=["Report", "Object", "Measures / dimensions"],
    build=[("R01 Case insights", "Story copy of SAP_Case Insights", "Open / closed / escalated by case type, origin, priority, team"),
           ("R02 SLA compliance", "Story copy of SAP_SLA Compliance", "Cases beyond SLA by team and case type"),
           ("R03 Agent performance", "Story copy of SAP_Agents Performance", "Open / closed per agent by priority"),
           ("R04 Escalations", "Story copy of SAP_Case Escalation", "Escalations by user, account, case type"),
           ("R05 Move statistics", "CDS ZI_SC_MOVE_STATS + query ZC_SC_MOVE_STATS_Q", "Count of move-ins / move-outs by channel, month, division"),
           ("R06 Repeat contacts", "Custom story", "Customers with ≥ 3 cases in 30 days (calculated measure)")],
    steps=[("1", "SCv2 / SAC", "Analytics SSO configured; stories copied into NNWW folder and adapted (filters, case types, teams)"),
           ("2", "SAC", "Stories shared with supervisor / manager roles; data refresh near real time"),
           ("3", "S/4", "CDS views read move-in (EEIN) and move-out (EAUS) documents; channel from creator: SCv2 integration user → Agent, ZSC_SEW_TECH → Portal, else Back office / mass"),
           ("4", "Fiori", "Analytical query exposed as tile for Customer Service manager (daily)")],
    endpoints=[("SCv2 → SAC", "Built-in analytics integration", "SAC tenant (SCv2)", "SSO (IAS)"), ("S/4 query", "OData / analytical query", "Fiori launchpad tile", "S/4 role Z_SC_R01_ANALYTICS")],
    sample=("CDS view sketch (R05 move statistics)", """@AccessControl.authorizationCheck: #CHECK
@Analytics.dataCategory: #CUBE
define view entity ZI_SC_MOVE_STATS as select from eein as mi
{
  key mi.einzbeleg                               as MoveDocument,
      'IN'                                       as MoveType,
      mi.einzdat                                 as MoveDate,
      substring( cast( mi.einzdat as abap.char(8) ), 1, 6 ) as YearMonth,
      case mi.ernam when '[SCV2_INT_USER]' then 'AGENT'
                    when 'ZSC_SEW_TECH'    then 'PORTAL'
                    else 'BACKOFFICE' end                as Channel,
      @Aggregation.default: #SUM
      cast( 1 as abap.int4 )                     as MoveCount
}
// union with EAUS (move-out) in ZI_SC_MOVE_STATS_UNION; query ZC_SC_MOVE_STATS_Q on top"""),
    errors=[("Story data mismatch", "Compare with SCv2 list views in test (TC-R01)", "—"), ("Unknown creator user", "Channel BACKOFFICE", "—")],
    security=[("SAC", "Stories shared only with supervisor / manager roles"), ("S/4", "DCL on ZI_SC_MOVE_STATS (authorisation by company / division); role Z_SC_R01_ANALYTICS"),
              ("Data", "No customer names in S/4 move statistics (counts only)")],
    nfr=[("Refresh", "Near real time (SCv2); daily (S/4)"), ("Query runtime", "< [5] s for 24 months")],
    artifacts=[("R01–R04 story copies, R06 story", "SAC", "NNWW folder"), ("ZI_SC_MOVE_STATS, ZI_SC_MOVE_STATS_UNION, ZC_SC_MOVE_STATS_Q", "S/4 CDS", "Move statistics"),
               ("Z_SC_R01_ANALYTICS", "S/4 role + tile", "Fiori access")],
    unit=[("UT-R01-01", "CDS counts vs. EEIN / EAUS selection", "Equal per month"), ("UT-R01-02", "Channel derivation", "Agent / portal / back office correct"),
          ("UT-R01-03", "Story filters", "Only NNWW case types / teams"), ("UT-R01-04", "Role sharing", "Agents without supervisor role cannot open stories")],
    open=["KPI list and targets", "SCv2 integration user name for channel derivation"],
),
}
assert sorted(TD) == sorted(FS)

for d, f in FS.items():
    t, dv, sp = TD[d], DEV[d], SPEC[d]
    bpd, st = STORY.get(d, ("—", None))
    fig = os.path.join(FIGDIR, f"fig_tdd_{d.lower().replace('-', '_')}.png")
    flow_figure(d, f["title"], t["nodes"], t["links"], fig)
    D = BrandedDoc(f"Newport News Waterworks  |  TDD {d} {f['title']}", f"v1.0 draft  |  {DATE}")
    D.title(f"Technical Design – {d} {f['title']}", f"SAP Service Cloud V2 {KIND[dv[1]]} – technical design", "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [
        ["Development ID / type", f"{d} / {KIND[dv[1]].capitalize()} ({dv[1]})"], ["Complexity", dv[5]], ["Technology", dv[4]],
        ["Owning BPD / enabler story", f"{bpd} / {st['id'] if st else '—'}"], ["Functional specification", f"FS {d} {f['title']} v0.1"],
        ["Status", "Draft for technical review; object names are proposals; values in [brackets] confirmed in build"],
    ], [1.8, 5.2], size=8)
    D.table(["Version", "Description", "Date", "Author"], [["1.0 draft", f"Initial technical design from FS {d} v0.1", DATE, "Nammiai"], ["1.0", "[Approved]", "[Date]", "[Author]"]], [1.0, 3.4, 1.3, 1.3], size=8)

    D.h("1. Introduction", 1)
    D.body(f["req"], bold_lead="Business requirement:")
    D.body(t["pattern"], bold_lead="Technical approach:")
    D.table(["Reference", "Document"], [[f"FS {d} v0.1", "Functional specification incl. test cases and scripts"], ["SRD v1.0", "NNWW SCv2 Security and Roles Design"],
                                        ["SD v1.1", "NNWW SCv2 Solution Design"], ["TS v1.0", "NNWW SCv2 Test Strategy"]], [1.6, 5.4], size=8)

    D.h("2. Technical Architecture", 1)
    D.figure(fig, f"Figure 1 – {d} component flow", width=7.0)
    D.h("2.1 Design decisions", 2)
    D.table(["ID", "Decision", "Rationale"], [list(x) for x in t["decisions"]], [0.4, 3.4, 3.2], size=7.6)
    D.h("2.2 Landscape", 2)
    D.table(["Component", "Non-production", "Production", "Transport"], [list(x) for x in LANDSCAPE], [1.8, 1.5, 1.3, 2.4], size=7.2)

    D.h("3. Functional Design Summary (from FS)", 1)
    D.table(["Aspect", "Design"], [list(x) for x in f["design"]], [1.4, 5.6], size=7.6)
    n = len(f["catalogue_hdr"])
    D.body(f["catalogue_title"] + ":", bold_lead="Catalogue –")
    D.table(f["catalogue_hdr"], f["catalogue"], {3: [2.0, 1.6, 3.4], 4: [1.4, 2.0, 2.4, 1.2]}[n], size=7.2)

    D.h(f"4. {t['build_title']}", 1)
    D.table(t["build_hdr"], [list(x) for x in t["build"]], [1.7, 2.0, 3.3], size=7.2)

    D.h("5. Processing Design", 1)
    D.table(["Step", "Component", "Technical processing"], [list(x) for x in t["steps"]], [0.45, 1.45, 5.1], size=7.4)
    D.h("5.1 Endpoints and adapters", 2)
    D.table(["Connection", "Adapter / protocol", "Address", "Authentication"], [list(x) for x in t["endpoints"]], [1.6, 1.4, 2.4, 1.6], size=7.2)
    D.h("5.2 Sample", 2)
    D.body(t["sample"][0], bold_lead="Example:")
    code(D, t["sample"][1], size=6.8)

    D.h("6. Error Handling", 1)
    D.table(["Situation", "Handling", "Monitoring"], [list(x) for x in t["errors"]], [1.7, 3.8, 1.5], size=7.4)
    D.body(sp["errors"], bold_lead="From FS:")

    D.h("7. Security and Authorisation", 1)
    D.table(["Area", "Design"], [list(x) for x in t["security"]], [1.6, 5.4], size=7.6)

    D.h("8. Non-Functional Requirements", 1)
    D.table(["Requirement", "Target"], [list(x) for x in t["nfr"] + COMMON_NFR], [1.6, 5.4], size=7.6)

    D.h("9. Artifact Inventory", 1)
    D.table(["Artifact", "Type", "Purpose"], [list(x) for x in t["artifacts"]], [2.6, 1.8, 2.6], size=7.4)
    D.h("9.1 Naming conventions", 2)
    D.table(["Object", "Convention", "Note"], [list(x) for x in NAMING], [1.6, 2.2, 3.2], size=7.4)

    D.h("10. Build and Deployment", 1)
    for x in ["SCv2 objects (custom services, mashups, adaptations) via tenant transport; SAC stories via SAC content transport / export",
              "Cloud Integration iFlows and API proxies via SAP Cloud Transport Management",
              "S/4 objects (tables, classes, proxies, workflow scenario, CDS, roles) via CTS DEV → QAS → PRD; flexible-workflow configuration and responsibility teams maintained per system by business key users",
              "Deployment checklist: roles assigned, customising present, smoke test executed"]:
        D.bullet(x)

    D.h("11. Unit Test Plan", 1)
    D.table(["ID", "Test", "Expected result"], [list(x) for x in t["unit"]], [0.9, 3.1, 3.0], size=7.6)
    D.body(f"Functional test cases TC-{d[3:]}-01 … TC-{d[3:]}-{len(f['tests']):02d} and scripts are in FS {d} and NNWW_SCv2_Workflow_Form_Report_Test_Scripts_v1.0.xlsx.")

    D.h("12. Open Points", 1)
    for x in dict.fromkeys(t["open"] + (sp["open"] or [])):
        D.bullet(x)

    D.h("13. Sign-off", 1)
    D.table(["Role", "Name", "Date"], [["NNWW IT lead", "[Name]", "[Date]"], ["NNWW process owner", "[Name]", "[Date]"],
                                        ["Nammiai technical lead", "[Name]", "[Date]"], ["Nammiai solution architect", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
    path = os.path.join(OUTDIR, f"TDD {d} {f['title'].replace('/', '-')} v1.0.docx")
    try:
        D.save(path)
        print(path)
    except PermissionError:
        print("SKIPPED (open in Word):", path)
