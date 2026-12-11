# -*- coding: utf-8 -*-
"""NNWW - SCv2 Front-Office Test Strategy (companion SDD-03 of the BPD Catalogue) + test-case workbook.

Test cases are derived from the shared SAFe backlog (story acceptance criteria, BDD), the development
test scenarios (Development Specifications) and an end-to-end scenario catalogue defined here.

Usage: python build_nnww_scv2_test_strategy.py
"""
import os, sys, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as _AL; _AL.hook_saves(legacy_data=True)  # planning data per earlier work item; SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Test_Strategy_v1.1.docx")
OUT_X = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Test_Cases_v1.1.xlsx")


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
CAT = load("build_nnww_scv2_bpd_catalogue.py", "# ---------------------------------------------------------------- SAFe backlog")
DS = load("build_nnww_scv2_development_specs.py", "# ================================================================== document")
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
CONS = CAT["CONSOLIDATED"]
BACKLOG = BL.build_backlog(CONS, CAT["BYID"], DEV, PROC)
REG = SD["REG"]
IFACE = [r for r in REG.values() if str(r[1]).startswith("I")]
SPEC = DS["SPEC"]

# ---------------------------------------------------------------- acceptance tests from stories
AT = []   # (id, bpd, story id, story type, ref, given, when, then)
for b, v in BACKLOG.items():
    for st in v["stories"]:
        for i, (g, w, t) in enumerate(st["ac"], start=1):
            AT.append((f"AT-{st['id'][3:]}-{i}", b, st["id"], st["type"], st["ref"], g, w, t))
DT = []   # development tests: enabler AC already in AT; add extra negative scenarios from specs
for d, sp in SPEC.items():
    for i, (g, w, t) in enumerate(sp["extra"], start=1):
        DT.append((f"DT-{d}-{i}", d, g, w, t))

# ---------------------------------------------------------------- end-to-end scenarios
E2E = [
    ("E2E-01", "Move-in with automatic service order", "BPD-02, BPD-01, BPD-03", "SCv2, Integration Suite, S/4, Clevest", "CTI screen-pop → guided move-in (dry-run) → S/4 move-in, deposit, CA → BRFplus order rule (D1) → turn-on / install-meter order to Clevest → case / timeline", "Critical"),
    ("E2E-02", "Move-in, non-AMI meter, turn-on order to Clevest", "BPD-02, BPD-06", "SCv2, S/4, PM, Clevest", "Move-in → BRFplus turn-on / install order → PM order → Clevest completion → status back", "Critical"),
    ("E2E-03", "Move-out with final bill and turn-off", "BPD-02, BPD-04", "SCv2, S/4, Clevest", "Move-out with forwarding address → final read (from S/4) → turn-off order (D1) → final bill → final-account payment method / dunning", "Critical"),
    ("E2E-04", "Transfer with deposit transfer", "BPD-02, BPD-05", "SCv2, S/4", "Transfer wizard → move-out + move-in → deposit transferred", "High"),
    ("E2E-05", "SEW portal move-in with exception case", "BPD-08, BPD-02, BPD-03", "SEW, API Management, S/4, SCv2", "Portal request → S/4 move service (same rules) → success; invalid request → ZMOV case routed", "Critical"),
    ("E2E-06", "IVR-authenticated call with promise to pay at first contact", "BPD-03, BPD-05", "IVR / contact centre, SCv2, S/4", "IVR auth → transfer with CAD → screen-pop → promise to pay → interaction only (no case)", "Critical"),
    ("E2E-07", "E-mail to case with SLA escalation and resolution", "BPD-03", "M365, SCv2", "E-mail to billing@ → ZBIL case → routing → SLA breach → supervisor notified → resolution e-mail → closed", "High"),
    ("E2E-08", "High-bill investigation to rebill, adjustment and letter", "BPD-04, BPD-06, BPD-08", "SCv2, S/4, Sentryx", "ZHBL case → usage mashup → on-demand read → reversal / rebill → ZADJ approval → posting → adjustment letter", "Critical"),
    ("E2E-09", "Non-pay disconnection, payment and reconnection", "BPD-05, BPD-06", "S/4, SCv2, SEW", "Dunning → disconnection document → disconnection order (AMI remote operations run in S/4 / Sentryx, outside the SvC scope) → payment → reconnection order → document completed; agent sees status in SCv2", "Critical"),
    ("E2E-10", "Agent card payment on SEW hosted page", "BPD-05", "SCv2, SEW, S/4", "Hosted page → card entry in SEW only → payment posted to S/4 → visible in Financials; no card data in SAP", "Critical"),
    ("E2E-11", "IVR self-service balance and promise to pay", "BPD-08, BPD-05", "IVR, API Management, S/4", "Balance < 2 s → eligible promise to pay created; ineligible rejected", "High"),
    ("E2E-12", "AMI leak alert to case and field visit", "BPD-06, BPD-03", "Sentryx, S/4, SCv2, Clevest", "Continuous-flow event → S/4 AMI event → BPEM → SCv2 case + customer e-mail → service order if needed", "High"),
    ("E2E-13", "Field service order end to end", "BPD-06", "SCv2, S/4HANA Service, PM, Clevest", "Case → SCv2 service order → MSO → PM order → Clevest → completion → MSO / SCv2 status → autoflow updates case and customer", "Critical"),
    ("E2E-14", "Service-order cancellation withdraws Clevest job", "BPD-06", "SCv2, S/4, Clevest", "Cancel in SCv2 → S/4 rejected → PM do not execute → Clevest job removed", "Critical"),
    ("E2E-15", "Chargeable new connection billed to FI-CA", "BPD-06, BPD-04", "SCv2, S/4HANA Service, FI-CA, Cityworks", "ZNSV intake → ZNC order → completion → billing document → FI-CA posting", "High"),
    ("E2E-16", "Water-quality complaint with visit and regulatory review", "BPD-07", "SCv2, S/4, Clevest", "Intake form → visit order → result → regulatory review → closure within milestone", "High"),
    ("E2E-17", "Backflow test dispute", "BPD-07", "SCv2, S/4 EAM", "ZBKF case → form → S/4 device link → resolution letter", "Medium"),
    ("E2E-18", "Main break with parent–child notification", "BPD-06, BPD-03", "SCv2, Cityworks", "Parent ZINC → subcases for affected customers → completion notifies all", "Medium"),
    ("E2E-19", "HRSD cut-off visible and disputed", "BPD-05", "HRSD, S/4, SCv2", "HRSD request → third-party disconnection document → visible in SCv2 → ZTPJ dispute in Awaiting Third Party", "Medium"),
    ("E2E-20", "Customer creation with USPS validation and duplicate check", "BPD-01", "SCv2, address service, S/4", "New individual customer → address standardised → duplicate warning → BP replicated to S/4", "Critical"),
    ("E2E-21", "ACH enrolment and collections lock", "BPD-01, BPD-05", "SCv2, S/4", "Bank data (masked) → payment method → lock set by collections role; CSR cannot see Locks tab", "High"),
    ("E2E-22", "BPEM escalation to customer-contact case", "BPD-04", "S/4, Integration Suite, SCv2", "BPEM flagged → S/4 event → ZBPM case once (no duplicate)", "Medium"),
    ("E2E-23", "Formal complaint with approval and letter", "BPD-03, BPD-08", "SCv2, S/4 output", "ZCMP → approval → response letter logged in correspondence history", "Medium"),
    ("E2E-24", "Prioritised alerts on Customer Hub", "BPD-03, BPD-05", "SCv2, S/4", "Critical-need and PromisePay alerts shown within 1 s; no alert when none apply", "High"),
    ("E2E-25", "Migrated CRM history on timeline", "BPD-03", "CRM extract, SCv2", "24 months of interactions visible with original date; counts reconciled", "High"),
]
# ---------------------------------------------------------------- phases
PHASES = [
    ("Unit / configuration test", "Each configuration item and development works as specified", "In every iteration", "Integrator build team", "DEV tenants", "Configuration complete; code reviewed", "Unit tests passed; story ready for acceptance"),
    ("Story acceptance test", "Story acceptance criteria (BDD) pass", "In every iteration; iteration review", "Integrator + NNWW Product Owner", "DEV / TEST", "Story meets Definition of Ready", "All Given / When / Then scenarios pass; PO accepts"),
    ("Feature / system demo", "Features work end to end across teams", "End of each iteration and PI (system demo)", "Integrator, NNWW BPD owners", "TEST", "Stories of the feature done", "Feature acceptance criteria met; NNWW feedback captured"),
    ("SIT 1 – SAP internal", "SCv2 ↔ Integration Suite ↔ S/4 flows incl. SAP packages and NNWW iFlows", "After build of each wave", "Integrator test team", "TEST / QAS", "Build complete; interfaces deployed; test data loaded", "All SCv2–S/4 flows pass; no open P1 / P2"),
    ("SIT 2 – partner integration", "Flows with Sentryx, Clevest, SEW, IVR / contact centre, PromisePay, HRSD, Datamatx, MUNIS, Bank of America", "After SIT 1", "Integrator + partner teams", "TEST / QAS + partner test systems", "SIT 1 exit; partner environments ready", "All E2E scenarios pass; no open P1 / P2"),
    ("Data migration test (mock 1–3)", "Initial load and CRM history migration, reconciliation", "Mock 1 during build, mock 2 before UAT, mock 3 = dress rehearsal", "Data migration lead", "QAS / TEST", "Load programs ready; cleansing done", "Counts and samples reconcile; load time fits cutover window"),
    ("Performance and load test", "NFRs under expected and peak volume", "After SIT 2", "Integrator performance team", "QAS (production-sized)", "Stable build; volumes agreed", "NFR targets met (see §7)"),
    ("Security test", "Roles, SoD, PII / PCI controls, penetration test (RFP §2.2.7)", "Before UAT", "Integrator security + NNWW IT", "QAS / TEST", "Roles built", "No high findings open"),
    ("Regression test", "Unchanged behaviour after fixes, SAP releases and transports", "Every iteration (automated) and before each release", "Integrator", "TEST", "Automated suite maintained", "Suite green"),
    ("User acceptance test (UAT)", "NNWW accepts each BPD in business scenarios", "After SIT 2 and mock 2", "NNWW BPD owners and key users", "QAS / TEST", "SIT exit; training of testers; UAT scripts approved", "BPD sign-off (8 sign-offs); no open P1 / P2"),
    ("Parallel run (blue-green)", "Validator group works live on SCv2 while others stay on CRM", "Before cutover", "NNWW Customer Service + integrator", "PRD", "UAT sign-off", "No P1 for [4] weeks; go / no-go approved"),
    ("Cutover rehearsal and go-live verification", "Cutover steps, timings, smoke tests", "Dress rehearsal + go-live", "Cutover manager", "PRD", "Mock 3 passed", "Smoke tests pass; hypercare starts"),
    ("Hypercare verification", "Stabilisation, monitoring, integration alerts (RFP §2.2.8)", "Up to 6 months after go-live", "Integrator support + NNWW", "PRD", "Go-live", "Exit criteria for handover to support met"),
]
SEV = [
    ("P1 – Critical", "Process stopped, data corruption, security / PCI breach, no workaround", "Fix or workaround within 1 business day; blocks exit"),
    ("P2 – High", "Major function impaired; workaround costly", "Fix within 3 business days; blocks exit"),
    ("P3 – Medium", "Function impaired; acceptable workaround", "Fix planned; may exit with approved workaround"),
    ("P4 – Low", "Cosmetic or minor", "Fix when capacity allows"),
]
NFR = [
    ("Customer Hub load", "< [3] s at the 90th percentile", "Performance test with production-sized data"),
    ("Screen-pop after call accept", "< [2] s", "CTI test with vendor"),
    ("Move wizard step response", "< [3] s", "Performance test"),
    ("External alerts call", "≤ [1] s", "Performance test"),
    ("IVR API response", "< [2] s", "API load test"),
    ("Service-order number back in SCv2", "< [2] min", "SIT 2 timing"),
    ("Contact volume", "Peak hour of ~9,600 calls / month plus e-mail and chat", "Load profile from NNWW telephony data"),
    ("Integration message budget", "Within 51 × 10,000 messages / month", "Measure during performance test"),
    ("API limit SCv2", "Below the tenant daily API limit", "Monitor during load test"),
    ("Security", "Role-based access, SoD, PII masking, no card data, audit log", "Security test and penetration test"),
]
RACI = [
    ("Test strategy and plan", "A / R", "C", "I", "I"),
    ("Test environments and data", "R", "A (data approval)", "C", "C"),
    ("Unit, story and SIT execution", "A / R", "C", "C (SAP support)", "R (SIT 2)"),
    ("Performance and security tests", "A / R", "C", "C", "C"),
    ("UAT scripts", "R", "A", "I", "I"),
    ("UAT execution and BPD sign-off", "C (support)", "A / R", "I", "C"),
    ("Defect triage", "R", "A (priorities)", "C", "R (own fixes)"),
    ("Go / no-go", "C", "A", "I", "C"),
]

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Test Strategy", "v1.1  |  11 December 2026")
D.title("Front-Office Test Strategy", "Test strategy and scenarios for the SAP Service Cloud V2 BPDs (companion document SDD-03)",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Test Strategy v1.0 – for approval by the NNWW test lead"],
    ["Basis", "RFP §2.2.4 (test stages), §2.2.7 (security testing), §2.2.8 (hypercare); BPD Catalogue v1.3; BPD Workshop Pack v1.1; Development Specifications v1.0; Solution Design v1.1"],
    ["Companion file", "NNWW_SCv2_Test_Cases_v1.1.xlsx – acceptance tests, development tests and end-to-end scenarios for import into the test-management tool"],
], [1.5, 5.5], size=8.5)

D.h("1. Scope and Objectives", 1)
n_int = sum(1 for r in IFACE)
D.body(f"The strategy covers the SAP Service Cloud V2 front office: {len(CONS)} BPDs, {len(PROC)} processes, {len(DEV)} developments, the SAP-delivered SCv2 ↔ S/4HANA Utilities integration, the service-order chain through S/4HANA Service, PM and Clevest, and the partner interfaces the front office depends on ({n_int} legacy interfaces re-platformed on Integration Suite).")
for lead, txt in [
    ("Prove fit to standard:", "SAP standard and configuration behave as designed in the BPDs."),
    ("Prove the developments:", "each of the 22 developments meets its specification and clean-core rules."),
    ("Prove end-to-end flows:", "customer journeys work across SCv2, Integration Suite, S/4 and partners."),
    ("Prove readiness:", "performance, security, data migration and cutover meet the go-live criteria and RFP requirements."),
    ("Obtain acceptance:", "one UAT sign-off per BPD (8 sign-offs), matching the consolidated approval model."),
]:
    D.bullet(txt, lead)
D.body("Out of scope here: S/4 core billing, FI-CA and AMI back-end testing beyond the front-office touchpoints (covered by the S/4 conversion and AMI test strategies), and the CRM 7.0 system itself.")

D.h("2. Test Approach", 1)
D.body("The approach follows SAFe 6 built-in quality: shift testing left, write acceptance criteria as behaviour-driven Given / When / Then scenarios so they become acceptance tests, test continuously in every iteration, demonstrate features in system demos, and automate regression. Formal SIT, performance, security, UAT and parallel-run stages then give NNWW the controlled evidence the RFP requires.")
cnt_at = collections.Counter(a[3] for a in AT)
D.table(["Test asset", "Source", "Count"], [
    ["Acceptance tests (user stories)", "BDD acceptance criteria of the 59 user stories", str(cnt_at["User story"])],
    ["Acceptance tests (enabler stories)", "BDD acceptance criteria of the enabler stories", str(cnt_at["Enabler story"])],
    ["Additional development tests", "Negative / edge scenarios in the Development Specifications", str(len(DT))],
    ["End-to-end scenarios", "Customer journeys across BPDs and systems (§5)", str(len(E2E))],
    ["Integration tests", "SCv2 ↔ S/4 standard services, service orders, NNWW iFlows, partner interfaces (§6)", "By interface group"],
], [2.2, 3.8, 1.0], size=8)

D.h("3. Test Phases", 1)
D.table(["Phase", "Objective", "Timing", "Owner", "Environment", "Entry criteria", "Exit criteria"], [list(p) for p in PHASES],
        [1.05, 1.35, 0.9, 0.9, 0.75, 1.0, 1.05], size=6.6)

D.h("4. Test Scope by BPD", 1)
rows = []
for x in CONS:
    b = x[0]
    us = [a for a in AT if a[1] == b and a[3] == "User story"]
    en = [a for a in AT if a[1] == b and a[3] == "Enabler story"]
    e2e = [e[0] for e in E2E if b in e[2]]
    rows.append([b, x[1], len({a[4] for a in us}), len(us), len(en), ", ".join(e2e), x[3]])
D.table(["BPD", "Title", "Processes", "User-story tests", "Enabler tests", "E2E scenarios", "UAT sign-off"], rows, [0.55, 1.8, 0.65, 0.7, 0.65, 1.7, 0.95], size=7)
D.body("UAT per BPD: NNWW key users execute the BPD's user-story acceptance tests as UAT scripts in business language, plus the end-to-end scenarios the BPD owns; the approver signs the BPD off when exit criteria are met.")

D.h("5. End-to-End Scenario Catalogue", 1)
D.table(["ID", "Scenario", "BPDs", "Systems", "Flow", "Priority"], [list(e) for e in E2E], [0.55, 1.35, 0.9, 1.05, 2.5, 0.65], size=6.7, bold_col=5, bold_vals=("Critical",))

D.h("6. Integration Test Matrix", 1)
dom = collections.Counter(r[7] for r in IFACE)
D.table(["Integration group", "Tests", "Phase"], [
    ["SCv2 ↔ S/4 replication (BP, contract account, premise / connection object, PoD, premise–PoD)", "Initial load, delta create / change, extension-field mapping", "SIT 1, mock loads"],
    ["SCv2 → S/4 synchronous services (Financials 45, Premise 14, Move 14, Common 14, Contract Account 9, Collections 7, Alerts 1)", "Each service operation in scope via its business process; error and timeout handling", "SIT 1"],
    ["Service orders SCv2 ↔ S/4HANA Service ↔ PM", "Create, change, cancel, status back, utilities extension, value mappings", "SIT 1, SIT 2 (Clevest)"],
    ["Products S/4 → SCv2", "Initial and delta replication of service products", "SIT 1"],
    ["NNWW iFlows (SC-E03, SC-I03, SC-I04, SC-I05, SC-X01, SC-X03 exits)", "Development tests + story acceptance tests", "SIT 1"],
    ["Channels (SC-I01 CTI, e-mail, chat)", "Screen-pop, CAD data, recording link, e-mail to case", "SIT 2 with vendor"],
    ["Self-service APIs (SC-I02 IVR, SC-I06 SEW)", "Functional, security (OAuth), load", "SIT 2, performance"],
] + [[f"Partner interfaces – {k}", f"{v} interface(s) from Attachment A §1.7 re-platformed on Integration Suite", "SIT 2"] for k, v in dom.most_common()],
        [2.9, 2.9, 1.2], size=7)

D.h("7. Non-Functional Testing", 1)
D.table(["Requirement", "Target", "How tested"], [list(n) for n in NFR], [2.0, 2.3, 2.7], size=7.6)
D.body("Targets in [brackets] are proposals to be confirmed with NNWW; they mirror the NFRs in the SAFe epics.")

D.h("8. Test Environments and Data", 1)
D.table(["Layer", "Test landscape"], [
    ["SAP Service Cloud V2", "DEV (build, unit), TEST (story acceptance, SIT, UAT); PRD for parallel run"],
    ["SAP S/4HANA Utilities", "DEV (unit), QAS (SIT, performance, UAT, mocks); production-sized data for performance"],
    ["SAP Integration Suite", "Tenant 1 (DEV), tenant 2 (QA) connected to TEST / QAS"],
    ["Partners", "Sentryx sandbox, Clevest test, SEW test portal / IVR, contact-centre vendor test, PromisePay, HRSD test endpoints, Datamatx test SFTP"],
], [1.8, 5.2], size=8)
for lead, txt in [
    ("Test data:", "anonymised copy of production customers, contract accounts, premises and devices after CVI; representative cases for every case type; AMI meters and non-AMI meters; hydrant, landlord, bankruptcy and third-party examples."),
    ("Data protection:", "PII masked outside production; no real card data – SEW test cards only; test users per role."),
    ("Refresh:", "QAS refreshed before SIT 2 and UAT; SCv2 test tenant re-loaded through the standard initial-load sequence."),
]:
    D.bullet(txt, lead)

D.h("9. Data Migration Testing", 1)
D.table(["Mock", "Scope", "Checks"], [
    ["Mock 1", "Initial load of contract accounts, technical objects, BPs, products into SCv2 test", "Counts, External ID mapping, message monitoring, load time"],
    ["Mock 2", "Full load + 24 months of CRM interaction history", "Reconciliation of counts and samples; category mapping; original dates in extension fields"],
    ["Mock 3 (dress rehearsal)", "Production-like cutover run", "End-to-end timing inside the cutover window; smoke tests"],
], [1.4, 3.0, 2.6], size=8)

D.h("10. Regression and Automation", 1)
for txt in [
    "Automate the story acceptance tests of the critical E2E scenarios first (moves, payments, service orders, alerts) and run them in every iteration and after each transport.",
    "Re-run the regression suite after each SAP quarterly SCv2 release and each S/4 support-package or note implementation affecting the isu_c4c_v2 services.",
    "Test management in SAP Cloud ALM or NNWW's standard tool; the test-case workbook imports directly.",
]:
    D.bullet(txt)

D.h("11. Defect Management", 1)
D.table(["Severity", "Definition", "Resolution target / exit impact"], [list(s) for s in SEV], [1.2, 3.2, 2.6], size=8)
D.body("Daily triage during SIT and UAT with the NNWW test lead, integrator test lead and BPD representatives; defects linked to the story, development or E2E scenario that found them.")

D.h("12. Roles and Responsibilities", 1)
D.table(["Activity", "Integrator", "NNWW", "SAP", "Partners"], [list(r) for r in RACI], [2.4, 1.1, 1.3, 1.1, 1.1], size=8)

D.h("13. Schedule", 1)
D.table(["Period (12–15 month programme)", "Testing"], [
    ["Months 3–8 (build, PIs 1–2)", "Unit and story acceptance every iteration; system demos; mock 1"],
    ["Months 8–9", "SIT 1; security test preparation"],
    ["Months 9–10", "SIT 2 with partners; performance and load; security and penetration test; mock 2"],
    ["Months 10–11", "UAT per BPD (wave 1 BPDs first) and BPD sign-offs"],
    ["Months 11–13", "Parallel run with validators; mock 3 dress rehearsal"],
    ["Months 13–15+", "Go-live verification; hypercare up to 6 months"],
], [2.4, 4.6], size=8)

D.h("14. Risks and Assumptions", 1)
for txt in [
    "Partner test environments (Sentryx, Clevest, SEW, contact-centre vendor) must be available for SIT 2 – book early.",
    "Contact-centre vendor selection by month 3 is needed for CTI testing.",
    "S/4HANA Service configuration and licence must be in place before service-order SIT.",
    "Custom logic is not transported by change project – re-key and re-test per tenant.",
    "NNWW key users must be released for UAT (about [x] days per BPD).",
]:
    D.bullet(txt)

D.h("Appendix A – Acceptance Tests by BPD", 1)
for x in CONS:
    D.h(f"{x[0]} {x[1]}", 2)
    D.table(["Test ID", "Story", "Ref", "Given", "When", "Then"],
            [[a[0], a[2], a[4], a[5], a[6], a[7]] for a in AT if a[1] == x[0]], [0.85, 0.7, 0.5, 1.75, 1.45, 1.75], size=6.5)
D.h("Appendix B – Additional Development Tests", 1)
D.table(["Test ID", "Development", "Given", "When", "Then"], [list(t) for t in DT], [1.0, 0.7, 1.9, 1.5, 1.9], size=6.8)
D.save(OUT)

# ================================================================== workbook
wb = openpyxl.Workbook()
hf, hfo = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
bf = Font(name="Segoe UI", size=10)


def sheet(ws, headers, widths, rows):
    for j, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=j, value=h)
        c.fill, c.font = hf, hfo
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    for i, r in enumerate(rows, start=2):
        for j, v in enumerate(r, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = bf
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"


ws = wb.active
ws.title = "Acceptance Tests"
sheet(ws, ["Test ID", "BPD", "Story ID", "Story type", "Process / dev", "Given", "When", "Then", "Phase", "Tester", "Status", "Defect"],
      [14, 8, 11, 13, 12, 50, 40, 55, 14, 14, 10, 10], [list(a) + ["Story / SIT / UAT", "", "Not run", ""] for a in AT])
sheet(wb.create_sheet("Development Tests"), ["Test ID", "Development", "Given", "When", "Then", "Phase", "Status"],
      [14, 10, 50, 40, 55, 12, 10], [list(t) + ["SIT 1", "Not run"] for t in DT])
sheet(wb.create_sheet("E2E Scenarios"), ["ID", "Scenario", "BPDs", "Systems", "Flow", "Priority", "Phase", "Status"],
      [9, 40, 22, 30, 80, 10, 12, 10], [list(e) + ["SIT 2 / UAT", "Not run"] for e in E2E])
wb.save(OUT_X)
print(OUT, len(AT), len(DT), len(E2E))
print(OUT_X)
