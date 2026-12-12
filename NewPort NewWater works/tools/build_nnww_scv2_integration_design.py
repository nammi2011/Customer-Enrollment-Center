# -*- coding: utf-8 -*-
"""NNWW SCv2 integration deliverables on the latest BPD details (11 December 2026).

  Latest Docs/NNWW_SCv2_Integration_Design_v1.0.docx
  Latest Docs/NNWW_SCv2_Integration_Register_v1.0.xlsx
  Gap Designs FDD-TDD/NNWW_SCv2_Interface_Test_Scripts_v1.1.xlsx   (v1.0 kept; it uses the earlier SC IDs)

Content comes from nnww_scv2_integration.py; the delivered services are read from the communication-configuration checklist.
"""
import os, sys, collections
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_scv2_alignment as AL
import nnww_scv2_integration as IN

ROOT = os.path.dirname(HERE)
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
LATEST, GAP = os.path.join(SC, "Latest Docs"), os.path.join(SC, "Gap Designs FDD-TDD")
DATE = "11 December 2026"
CHK = os.path.join(ROOT, "Comunication Configuration", "SC V2 Utilities - Communication Configuration Service Checklist (Meter-to-Cash) v1.3.xlsx")

# ------------------------------------------------------------------ delivered services
SVC = []
for r in openpyxl.load_workbook(CHK, read_only=True)["Service Checklist"].iter_rows(min_row=2, values_only=True):
    if r[0] is None:
        continue
    cfg, svc, s4, step = r[1] or "", r[2] or "", r[4] or "", r[9] or ""
    SVC.append([r[0], cfg, svc, s4, step, *IN.service_scope(cfg, svc, step)])
SVC_HEAD = ["#", "Communication configuration", "Service", "S/4HANA service", "Business area", "BPD", "Scope", "Read / write", "Control"]
short = lambda c: c.split(" - ")[-1] if " - " in c else c
sync = [s for s in SVC if any(k in s[1] for k in ("- Premise", "- Move", "- Common", "- Financials", "- Collections", "- Contract Account", "Alerts"))]
assert len(sync) == 104, len(sync)

TITLE = {b: t for b, t in (("BPD-01", "Customer and account master data"), ("BPD-02", "Move-in, move-out and transfer"), ("BPD-03", "Customer interaction and case management"),
                           ("BPD-04", "Billing inquiries, corrections and exceptions"), ("BPD-05", "Payments, collections and third-party jurisdictions"),
                           ("BPD-06", "Metering, AMI and field service orders"), ("BPD-07", "Water quality, backflow and regulatory cases"), ("BPD-08", "Customer communications and self-service"))}
BY_BPD = {  # BPD -> what the integration does for it
    "BPD-01": "Customers, relationships and contract accounts replicate from S/4HANA; customers also from SvC. S/4HANA owns the numbers. Addresses are checked against postal data in S/4HANA (G10).",
    "BPD-02": "The move wizard calls the S/4HANA move services; order type and final-account defaults come from the S/4HANA rule (D1). Failed portal, mass and hydrant moves arrive as ZMOV (D4).",
    "BPD-03": "S/4HANA events arrive on the timeline or as ZBPM (D4). Alerts A01–A08 are read live (G12). Calls from Zoom through the adapter (D8) if no delivered one exists.",
    "BPD-04": "Bills, budget billing, reversals and postings run live on S/4HANA. Adjustments are posted only after the ZADJ approval.",
    "BPD-05": "Payments, arrangements, locks, dunning and deposits run live on S/4HANA. PromisePay status (D6) and the embedded card page (G11) are optional.",
    "BPD-06": "Service orders go to S/4HANA with SAP-delivered integration and status returns. The Cityworks work-order number comes to the case (D5). AMI stays outside SvC.",
    "BPD-07": "Water-quality visits use the standard service order (ZWQ). Backflow devices are opened in S/4HANA by link. Lead service line and overdue backflow show as alerts A07 and A08 (G12).",
    "BPD-08": "Letters are produced in S/4HANA (D3) and requested there or from the case (D7, optional). Portal and IVR integrate with S/4HANA, outside SvC.",
}

D = BrandedDoc("Newport News Waterworks  |  SCv2 Integration Design", f"v1.0  |  {DATE}")
D.title("Integration Design", "SAP Service Cloud V2 – interfaces, events, mappings, security, monitoring and tests", "Newport News Waterworks – CRM 7.0 Replacement")
D.table(["Item", "Detail"], [
    ["Version / date", f"v1.0 – {DATE} – draft for review"],
    ["Based on", "BPD drafts v0.2, Configuration Guide v1.4, development list D1–D9 and G10–G12, Solution Design v1.2 §8"],
    ["Replaces", "FS SC-I01 … SC-I06 v0.1, their technical designs and the Interface Test Scripts v1.0 (kept as history)"],
    ["Related", "Gap Designs FDD / TDD v1.1, CDD 08 Integration v0.2, Integration Register v1.0, Interface Test Scripts v1.1"],
], [1.4, 5.6], size=8)

nb = len([r for r in IN.REGISTER if r[0].startswith("STD")])
D.h("1. Summary")
D.body(f"Service Cloud V2 (SvC) is connected to S/4HANA through SAP Integration Suite. SAP delivers {nb} of the {len(IN.REGISTER)} interfaces; these are configured, not built. "
       "The rest are the builds D3–D8 and G10–G12.")
for lead, t in (("Agreement needed.", "D4 (S/4HANA events) and D5 (Cityworks number) keep today's automation but are custom integration, which the SOW leaves out unless it is agreed."),
                ("Outside SvC.", "The SEW portal, Zoom IVR self-service, AMI / Sentryx, Clevest, PromisePay, Datamatx, the banks and the partner utilities integrate with S/4HANA."),
                ("Decisions.", f"{len(IN.DECISIONS)} open decisions are listed in section 10. IN-01 to IN-04 hold back the D4 build.")):
    D.bullet(t, lead)

D.h("2. Scope and architecture")
D.body("S/4HANA is the system of record for customers, accounts, bills, payments, meters and orders. SvC holds cases, interactions and knowledge, and reads or changes S/4HANA data live.")
D.table(["Layer", "Decision"], [
    ["Platform", "SAP Integration Suite, Cloud Integration; one tenant each for development, quality and production; Cloud Connector to S/4HANA"],
    ["SAP content", "Copied and configured, never edited (SAP Note 3531297). NNWW logic only in the custom, request and response exits"],
    ["Live calls", f"{len(sync)} operations on the S/4HANA services isu_c4c_v2_*, including one deprecated (Create Move Out) and three AMI operations that depend on the S/4HANA programme"],
    ["Replication", "Business partner, contract account, premise and connection object, point of delivery, service product"],
    ["Events", "S/4HANA outbound messages to Cloud Integration. Event Mesh is not confirmed on the Bill of Materials"],
    ["Standard events sent by SvC", "None at go-live. Case status on the portal would need them (decision IN-14)"],
], [1.6, 5.4], size=8)

D.h("3. Integration by BPD")
D.table(["BPD", "What the integration does", "Interfaces"],
        [[f"{b} {TITLE[b]}", BY_BPD[b], ", ".join(r[0] for r in IN.REGISTER if b in r[5]) + {"BPD-02": ", D4 (shared)", "BPD-07": "G12, STD-11 (shared)", "BPD-04": ", D4 (shared)"}.get(b, "")] for b in TITLE], [1.7, 3.9, 1.4], size=7.8)

D.h("4. Interface register")
D.body("Interfaces in the SvC scope. Details and the full list of delivered services are in the Integration Register workbook.")
D.table(["ID", "Interface", "Direction", "Pattern", "Delivery", "BPD"], [[r[0], r[1], r[2], r[3], r[4], r[5]] for r in IN.REGISTER], [0.6, 1.9, 1.15, 1.0, 1.65, 0.7], size=7)
D.h("4.1 Outside the SvC scope", 2)
D.table(["System", "Integrates with", "What SvC sees"], [[o[0], o[1], o[3]] for o in IN.OUTSIDE], [1.8, 2.3, 2.9], size=7.6)

D.h("5. S/4HANA events to SvC (D4)")
D.table(["ID", "Event", "Result in SvC", "Case type", "Priority", "Team", "BPD"], [[e[0], e[1], e[3], e[4], e[5], e[6], e[7]] for e in IN.EVENTS], [0.5, 2.05, 1.15, 0.6, 0.65, 1.4, 0.65], size=7.2)
for t in ("One open case per S/4HANA exception; a further event adds a note.", "ZBPM starts in status 01 and moves to Z1 Pending Back Office.",
          "The interface never sets Immediate. Critical need is set to Urgent by the agent, because SvC automation cannot read the external alert.",
          "Timeline entries attach to the customer or the case. The contract account number is in the text."):
    D.bullet(t)

D.h("6. Service orders and Cityworks")
D.table(["Step", "Interface", "Case status"], [
    ["Agent creates the service order from the case (ZLK, ZPF, ZTO, ZMT, ZMS, ZWQ, ZNC, ZHY)", "STD-11", "Z2 Field Order Created"],
    ["S/4HANA creates the maintenance service order (MSO1) and the PM order; Clevest executes it", "Outside SvC", "Z2"],
    ["Status and dates return to the service order", "STD-12", "Z5 Field Work Completed"],
    ["Agent cancels: the S/4HANA order is rejected and the Clevest job withdrawn", "STD-11", "02 In Process"],
    ["Cityworks work order created or closed for ZINC, ZNSV or ZFLD", "D5", "Z2 / Z5"],
], [4.3, 1.1, 1.6], size=7.8)
D.body("The agent completes the case after checking the result. No interface completes a case.")

D.h("7. Value mappings")
D.table(["Mapping", "Build", "Content", "Rule", "Owner"], [list(v) for v in IN.VALUE_MAPS], [1.4, 0.8, 2.5, 1.65, 0.65], size=7.2)

D.h("8. Delivered services by BPD")
cnt = collections.Counter((s[5], s[6].split(" – ")[0]) for s in SVC)
scopes = ["In scope", "Conditional", "Do not use", "To verify in the tenant", "Deployment helper"]
assert {k[1] for k in cnt} <= set(scopes) | {"In scope"}, {k[1] for k in cnt}
D.table(["BPD"] + scopes, [[b] + [cnt.get((b, s), 0) or "–" for s in scopes] for b in list(TITLE) + ["–"] if any(cnt.get((b, s)) for s in scopes)]
        + [["Total"] + [sum(v for k, v in cnt.items() if k[1] == s) for s in scopes]], [1.2, 1.0, 1.1, 1.0, 1.5, 1.2], size=7.8)
D.body("BPD-07 has no service of its own: it uses the premise, alert and service-order services of BPD-01, BPD-03 and BPD-06.")
D.body("Services that change financial or lock data are limited by role and approval:")
D.table(["Service", "BPD", "Control"], [[s[2], s[5], s[8]] for s in SVC if s[7] == "Write" and s[8] != "–" and "IN-08" not in s[8] and "deprec" not in s[6]], [2.8, 0.8, 3.4], size=7.6)

D.h("9. Security, errors and monitoring")
D.table(["Connection", "Authentication", "Allowed"], [
    ["SvC ↔ Integration Suite (utilities)", "Certificate or OAuth; no basic authentication in production", "Utilities services of the communication user"],
    ["Integration Suite → S/4HANA", "Certificate through Cloud Connector; /sap/bc/srt/ and /sap/opu/odata/", "isu_c4c_v2_*, service-order and business-partner services"],
    ["S/4HANA → Integration Suite", "Certificate, logical ports", "Outbound only"],
    ["D4 communication user", "Certificate or OAuth", "Create ZBPM and ZMOV; update the cases it created; timeline events"],
    ["D5 communication user", "Certificate or OAuth", "Update work-order number, status and timeline of existing cases"],
    ["Zoom (D8)", "Single sign-on; Zoom app registration", "Phone-call activities"],
], [2.0, 2.6, 2.4], size=7.6)
for lead, t in (("Audit.", "S/4HANA postings run under the integration user; the SvC user is recorded in ISU_C4C_V2_AUDIT."),
                ("Errors.", "Technical errors are retried and then raise an alert. Data errors are not retried: the owner in the register corrects the data and restarts the message."),
                ("Daily check.", "Failed messages, service orders without an S/4HANA number, and ZBPM / ZMOV counts per event type."),
                ("Certificates.", "Expiry alert 30 days ahead for S/4HANA, SvC, Cityworks and Zoom. Portal, IVR and AMI certificates belong to the S/4HANA programme."),
                ("Not transported.", "Custom services and code-list restrictions are rebuilt in each SvC tenant; communication systems are created per tenant.")):
    D.bullet(t, lead)
D.h("9.1 Volumes", 2)
D.body("About 9,600 calls a month with about 15 live S/4HANA calls each give roughly 150,000 messages a month from the front office. D4 adds bursts after dunning runs. Both are checked in the first performance test.")

D.h("10. Open decisions")
D.table(["ID", "Decision", "Owner", "Needed"], [list(x) for x in IN.DECISIONS], [0.55, 4.3, 1.05, 1.1], size=7.6)

D.h("11. Tests")
tc = collections.Counter(t[1] for t in IN.TESTS)
D.body(f"{len(IN.TESTS)} interface tests cover all {len(IN.REGISTER)} interfaces, with normal, error and recovery cases for the main builds. Steps are in the Interface Test Scripts v1.1. Tests of optional builds run only if the build is agreed.")
D.table(["Interface", "Tests", "End-to-end scenarios"], [[f"{r[0]} {r[1]}", tc[r[0]], ", ".join(dict.fromkeys(t[7] for t in IN.TESTS if t[1] == r[0] and t[7] != "–"))] for r in IN.REGISTER], [3.8, 0.6, 2.6], size=7.6)
p = os.path.join(LATEST, "NNWW_SCv2_Integration_Design_v1.0.docx")
D.save(p); print(p)

# ------------------------------------------------------------------ register workbook
p = os.path.join(LATEST, "NNWW_SCv2_Integration_Register_v1.0.xlsx")
xlsx(p, [
    ("Interfaces", IN.REG_HEAD + ["Design document", "Tests"], [[*r, (IN.fdd_name(r[0]) if not r[0].startswith("STD") else "CDD 08 Integration v0.2" + (" / CDD 07" if r[0] in ("STD-04", "STD-11", "STD-12") else "")), tc[r[0]]] for r in IN.REGISTER]),
    ("D4 events", IN.EVENT_HEAD, [list(e) for e in IN.EVENTS]),
    ("Value mappings", ["Mapping", "Build", "Content", "Rule", "BPD"], [list(v) for v in IN.VALUE_MAPS]),
    ("Delivered services", SVC_HEAD, SVC),
    ("Outside SvC", ["System", "Integrates with", "BPD", "What SvC sees"], [list(o) for o in IN.OUTSIDE]),
    ("Open decisions", ["ID", "Decision", "Owner", "Needed", "Outcome"], [[*x, ""] for x in IN.DECISIONS]),
], widths={"Interface": 38, "Service": 38, "Control": 44, "Decision": 70, "Content": 50, "Event": 46})
print(p)

# ------------------------------------------------------------------ test scripts
rows = []
for t in IN.TESTS:
    for n, (a, e) in enumerate(((f"Prepare: {t[4]}", "Test data ready (fictitious)"), (t[5], "Action processed"), ("Check the result in SvC, S/4HANA and message monitoring", t[6])), 1):
        rows.append([t[1], IN.BPD_OF[t[1]], t[0], t[2], t[3], n, a, e, t[7], "", "Not run"])
p = os.path.join(GAP, "NNWW_SCv2_Interface_Test_Scripts_v1.1.xlsx")
xlsx(p, [("Test Scripts", ["Interface", "BPD", "Test case", "Scenario", "Type", "Step", "Action", "Expected result", "E2E scenario", "Actual result", "Status"], rows),
         ("Coverage", ["Interface", "Name", "BPD", "Delivery", "Test cases"], [[r[0], r[1], r[5], r[4], tc[r[0]]] for r in IN.REGISTER]),
         ("Earlier IDs", ["Earlier ID", "Now", "Note"], [[k, v[0], v[1]] for k, v in AL.SC_TO_DG.items() if k.startswith("SC-I")])],
     widths={"Action": 55, "Expected result": 60, "Scenario": 36})
print(p, len(rows), "steps")
