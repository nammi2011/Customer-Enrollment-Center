# -*- coding: utf-8 -*-
"""NNWW - SCv2 Front-Office Test Strategy (companion SDD-03 of the BPD Catalogue) + test-case workbook.

Test cases are derived from the shared SAFe backlog (story acceptance criteria, BDD), the development
test scenarios (Development Specifications) and an end-to-end scenario catalogue defined here.

Usage: python build_nnww_scv2_test_strategy.py
"""
import os, sys, re, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_alignment as _AL; _AL.hook_saves(legacy_data=True)  # planning data per earlier work item; SC IDs → master list D1–D9, G10–G12 in every saved file
from nnww_docx_style import BrandedDoc
import nnww_scv2_safe_backlog as BL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Test_Strategy_v1.2.docx")
OUT_X = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "NNWW_SCv2_Test_Cases_v1.2.xlsx")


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
_OUT = lambda ref: _AL.dg_for(ref).startswith(("Removed", "Outside SvC")) if str(ref).startswith("SC-") else False
AT = [a for a in AT if not _OUT(a[4])]   # v1.2: removed AMI item and outside-SvC self-service APIs are not SvC tests
DT = []   # development tests: enabler AC already in AT; add extra negative scenarios from specs
for d, sp in SPEC.items():
    for i, (g, w, t) in enumerate(sp["extra"], start=1):
        if not _OUT(d):
            DT.append((f"DT-{d}-{i}", d, g, w, t))

# ---------------------------------------------------------------- end-to-end scenarios
E2E = [
    ("E2E-01", "Move-in with automatic service order", "BPD-02, BPD-01, BPD-03", "SCv2, Integration Suite, S/4, Clevest", "CTI screen-pop → standard move wizard with alerts expanded (A01 critical need, A07 lead service line) → guided move-in (dry-run) → S/4 move-in, deposit, CA → BRFplus order rule (D1) → turn-on / install-meter order to Clevest → case / timeline", "Critical"),
    ("E2E-02", "Move-in at a premise without a meter: install-meter order to Clevest", "BPD-02, BPD-06", "SCv2, S/4, PM, Clevest", "Move-in → S/4 order rule (D1) install-meter order → PM order → Clevest completion → status back", "Critical"),
    ("E2E-03", "Move-out with final bill and turn-off", "BPD-02, BPD-04", "SCv2, S/4, Clevest", "Move-out with forwarding address → final read (from S/4) → turn-off order (D1) → final bill → final-account payment method / dunning", "Critical"),
    ("E2E-04", "Transfer with deposit transfer", "BPD-02, BPD-05", "SCv2, S/4", "Transfer wizard → move-out + move-in → deposit transferred", "High"),
    ("E2E-05", "SEW portal move-in with exception case", "BPD-08, BPD-02, BPD-03", "SEW, S/4, SCv2", "Portal request → S/4 move service (same rules; portal integrates with S/4, outside SvC) → success; invalid request → ZMOV move-exception case routed in SvC", "Critical"),
    ("E2E-06", "IVR-authenticated call with promise to pay at first contact", "BPD-03, BPD-05", "IVR / contact centre, SCv2, S/4", "IVR auth → transfer with CAD → Zoom Contact Center screen-pop (adapter D8 only if none is delivered) → promise to pay → routine inquiry logged as a timeline entry only (no case)", "Critical"),
    ("E2E-07", "E-mail to case with SLA escalation and resolution", "BPD-03", "M365, SCv2", "E-mail to billing@ → ZBIL case → routing to the Billing & Payments queue → SLA breach → supervisor notified → resolution e-mail → closed; collections@ mail visible only to Credit & Collections (channel organization)", "High"),
    ("E2E-08", "High-bill investigation to rebill, adjustment and letter", "BPD-04, BPD-06, BPD-08", "SCv2, S/4 (Sentryx by link)", "ZHBL case → usage mashup → on-demand read → reversal / rebill → ZADJ approval → posting → adjustment letter", "Critical"),
    ("E2E-09", "Non-pay disconnection, payment and reconnection", "BPD-05, BPD-06", "S/4, SCv2, SEW", "Dunning → disconnection document → disconnection order (AMI remote operations run in S/4 / Sentryx, outside the SvC scope) → payment → reconnection order → document completed; agent sees status in SCv2", "Critical"),
    ("E2E-10", "Agent card payment on the PCI payment page", "BPD-05", "SCv2, SEW, S/4", "PCI payment page by link (embedded page G11 optional) → card entry in SEW only → payment posted to S/4 → visible in Financials; no card data in SAP", "Critical"),
    ("E2E-11", "IVR self-service balance and promise to pay", "BPD-08, BPD-05", "Zoom IVR, S/4", "IVR integrates with S/4, outside SvC (S/4 interface test): balance < 2 s → eligible promise to pay created; ineligible rejected; SvC shows the result on the timeline", "High"),
    ("E2E-12", "Leak exception from S/4 to case and field visit", "BPD-06, BPD-03", "S/4, SCv2, Clevest", "Continuous-flow event processed in S/4 (AMI / MDM outside SvC) → BPEM → S/4 event to SvC (D4) → ZBPM case + customer e-mail → service order if needed; agent opens Sentryx by link", "High"),
    ("E2E-13", "Field service order end to end", "BPD-06", "SCv2, S/4HANA Service, PM, Clevest", "Case → SCv2 service order → MSO → PM order → Clevest → completion → MSO / SCv2 status → autoflow updates case and customer", "Critical"),
    ("E2E-14", "Service-order cancellation withdraws Clevest job", "BPD-06", "SCv2, S/4, Clevest", "Cancel in SCv2 → S/4 rejected → PM do not execute → Clevest job removed", "Critical"),
    ("E2E-15", "Chargeable new connection billed to FI-CA", "BPD-06, BPD-04", "SCv2, S/4HANA Service, FI-CA, Cityworks", "ZNSV intake → ZNC order → Cityworks work-order number on the case (D5) → completion → billing document → FI-CA posting", "High"),
    ("E2E-16", "Water-quality complaint with visit and regulatory review", "BPD-07", "SCv2, S/4, Clevest", "Intake form → visit order → result → regulatory review → closure within milestone", "High"),
    ("E2E-17", "Backflow test dispute", "BPD-07", "SCv2, S/4 EAM", "ZBKF case → form → S/4 device link → resolution letter", "Medium"),
    ("E2E-18", "Main break with parent–child notification", "BPD-06, BPD-03", "SCv2, Cityworks", "Parent ZINC (Immediate) → copy sub-cases keep the parent link (attachments not copied) → Cityworks work-order number (D5) → completion notifies all", "Medium"),
    ("E2E-19", "HRSD cut-off visible and disputed", "BPD-05", "HRSD, S/4, SCv2", "HRSD request → third-party disconnection document → visible in SCv2 → ZTPJ dispute in status Z7 awaiting third party", "Medium"),
    ("E2E-20", "Customer creation with USPS validation and duplicate check", "BPD-01", "SCv2, address service, S/4", "New individual customer → address standardised by USPS validation (G10 option A) → duplicate warning → BP replicated to S/4 with the S/4 number range", "Critical"),
    ("E2E-21", "ACH enrolment and collections lock", "BPD-01, BPD-05", "SCv2, S/4", "Bank data (masked) → payment method → lock set by collections role; CSR cannot see Locks tab", "High"),
    ("E2E-22", "BPEM escalation to customer-contact case", "BPD-04", "S/4, Integration Suite, SCv2", "BPEM flagged → S/4 event to SvC (D4) → ZBPM case once (no duplicate)", "Medium"),
    ("E2E-23", "Formal complaint with approval and letter", "BPD-03, BPD-08", "SCv2, S/4 output", "ZCMP (primary catalog Regulatory) → response approval → manual submit → response letter via S/4 correspondence (D3) logged in correspondence history", "Medium"),
    ("E2E-24", "Business alerts A01–A12 on Customer Hub by priority", "BPD-03, BPD-05, BPD-04, BPD-07", "SCv2, S/4", "S/4 alert logic (G12) returns A01–A08; SvC alerts A09–A12 → shown by priority within 1 s (e.g. A01 critical need, A06 estimated reads, PromisePay plan status if D6 is agreed); no alert when none apply", "High"),
    ("E2E-25", "Migrated CRM history on timeline", "BPD-03", "CRM extract, SCv2", "24 months of interactions visible with original date; counts reconciled", "High"),
    # v1.2: scenarios for Configuration Guide v1.4 decisions not covered above
    ("E2E-26", "Authorised party, landlord and account maintenance", "BPD-01", "SCv2, S/4", "Add landlord (Z01) and authorised party (Z02) relationships → alert A12 shown → no automatic e-mail to Z02 → ZACC case with deceased evidence attached as ZDTH → invalid e-mail flagged by alert A11", "High"),
    ("E2E-27", "Case routing, default case type, statuses and priorities", "BPD-03", "SCv2", "CSR creates a case → default case type ZBIL for the role → rule table routes by case type / category to the service-unit queue → status Z3 / Z7 / Z8 used → priorities Immediate / Urgent / Normal / Low only (no High) → cross-trained user works the secondary queue", "High"),
    ("E2E-28", "Collections case with medical hold approval", "BPD-05", "SCv2, S/4", "ZCOL case → disconnection pending sets Urgent (FRM_PAY rule) → medical hold requested → approval with the case locked while awaiting approval → hold posted in S/4 → alerts A01 / A02 updated", "High"),
    ("E2E-29", "Mass, portal and hydrant move runs without the CRM leg", "BPD-02", "S/4, SCv2", "Mass / portal / hydrant run in S/4 (D2) → move documents with the D1 defaults → no CRM leg → exceptions raised as ZMOV cases in SvC", "High"),
    ("E2E-30", "Post-case survey with critical-need exclusion", "BPD-08", "SCv2", "ZBIL case closed → survey sent; case of a critical-need customer (A01) closed → no survey", "Medium"),
    ("E2E-31", "Regulatory mailbox and health-risk service level", "BPD-07", "M365, SCv2", "E-mail to waterquality@ → ZWQL case in the Water Quality queue → health risk sets SL-URG → alert A07 lead service line on the premise; backflow@ → ZBKF in its team queue", "High"),
]
# v1.2: Configuration Guide v1.4 decisions per BPD → where they are tested
DEC_TEST = {
    "BPD-01": {"Case type": ["E2E-26"], "Number ranges": ["E2E-20"], "Party roles": ["E2E-26"], "Address": ["E2E-20"], "Alerts": ["E2E-26"]},
    "BPD-02": {"Case type": ["E2E-05", "E2E-29"], "Move defaults": ["E2E-01", "E2E-03", "E2E-29"], "Owner allocation": ["Story acceptance 4.6"], "Alerts": ["E2E-01"],
               "Contingent": ["Not tested until G13 / G14 are decided"]},
    "BPD-03": {"Interactions vs cases": ["E2E-06"], "Routing": ["E2E-27", "E2E-07"], "Statuses": ["E2E-27", "E2E-19"], "Priorities": ["E2E-27", "E2E-28"],
               "Default case type by role": ["E2E-27"], "Back-office exceptions": ["E2E-22", "E2E-12"], "Complaints": ["E2E-23"], "CTI": ["E2E-06"]},
    "BPD-04": {"Case types": ["E2E-08"], "Approval": ["E2E-08"], "Letters": ["E2E-08", "E2E-23"], "Alerts": ["E2E-24"]},
    "BPD-05": {"Case types": ["E2E-28", "E2E-19", "E2E-06"], "Approval": ["E2E-28"], "Priority": ["E2E-28"], "Alerts": ["E2E-24", "E2E-28"], "Mailbox": ["E2E-07"],
               "PromisePay": ["E2E-24"], "Card payment": ["E2E-10"]},
    "BPD-06": {"Case types": ["E2E-13", "E2E-15", "E2E-18"], "Service orders": ["E2E-13", "E2E-14"], "Cityworks": ["E2E-15", "E2E-18"], "Sub-cases": ["E2E-18"],
               "AMI": ["E2E-12", "E2E-09"]},
    "BPD-07": {"Case types": ["E2E-16", "E2E-17"], "Service levels": ["E2E-31", "E2E-16"], "Mailboxes": ["E2E-31"], "Alerts": ["E2E-31", "E2E-24"]},
    "BPD-08": {"Letters": ["E2E-08", "E2E-23"], "E-mail": ["E2E-07", "E2E-31"], "Surveys": ["E2E-30"], "Self-service": ["E2E-05", "E2E-11"]},
}
DEV_TEST = {"D1": ["E2E-01", "E2E-03", "E2E-29"], "D2": ["E2E-29"], "D3": ["E2E-08", "E2E-23"], "D4": ["E2E-12", "E2E-22"], "D5": ["E2E-15", "E2E-18"],
            "D6": ["E2E-24"], "D7": ["E2E-23"], "D8": ["E2E-06"], "D9": ["E2E-08"], "G10": ["E2E-20"], "G11": ["E2E-10"], "G12": ["E2E-24"]}
_E2E_IDS = {e[0] for e in E2E}
assert {b: set(v) for b, v in DEC_TEST.items()} == {b: {t for t, _d, _s in v} for b, v in _AL.BPD_DECISIONS.items()}, "every BPD decision needs a test reference"
assert set(DEV_TEST) == set(_AL.DEVS) and all(x in _E2E_IDS for v in DEV_TEST.values() for x in v)
assert all(x in _E2E_IDS or not x.startswith("E2E") for b in DEC_TEST.values() for v in b.values() for x in v)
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
D = BrandedDoc("Newport News Waterworks  |  SCv2 Test Strategy", "v1.2  |  11 December 2026")
D.title("Front-Office Test Strategy", "Test strategy and scenarios for the SAP Service Cloud V2 BPDs (companion document SDD-03)",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Test Strategy v1.2 – for approval by the NNWW test lead"],
    ["Change in v1.2", "Tests on the latest BPD details: decision coverage (§4.1) and master-list development coverage (§4.2); E2E-26 to E2E-31 added for decisions not yet covered; E2E flows restated (case types, statuses, priorities, alerts A01–A12, D/G builds); AMI and SEW / IVR interfaces outside SvC – AMI acceptance criteria restated (Sentryx by link), removed and outside-SvC tests dropped"],
    ["Basis", "RFP §2.2.4 (test stages), §2.2.7 (security testing), §2.2.8 (hypercare); BPD Catalogue v1.5; Configuration Guide v1.4; Development Register v1.0; BPD Workshop Pack v1.3; Development Specifications v1.0; Solution Design v1.1"],
    ["Companion file", "NNWW_SCv2_Test_Cases_v1.2.xlsx – acceptance tests, development tests and end-to-end scenarios for import into the test-management tool"],
], [1.5, 5.5], size=8.5)

D.h("1. Scope and Objectives", 1)
n_int = sum(1 for r in IFACE)
D.body(f"The strategy covers the SAP Service Cloud V2 front office: {len(CONS)} BPDs, {len(PROC)} processes, the 12 master-list developments (D1–D9, G10–G12), the SAP-delivered SCv2 ↔ S/4HANA Utilities integration, the service-order chain through S/4HANA Service, PM and Clevest, and the partner interfaces the front office depends on ({n_int} legacy interfaces re-platformed on Integration Suite).")
for lead, txt in [
    ("Prove fit to standard:", "SAP standard and configuration behave as designed in the BPDs."),
    ("Prove the developments:", "each of the 12 master-list developments (D1–D9, G10–G12) that is agreed meets its FDD and clean-core rules."),
    ("Prove the decisions:", "every Configuration Guide v1.4 decision of the signed BPDs is tested (§4.1)."),
    ("Prove end-to-end flows:", "customer journeys work across SCv2, Integration Suite, S/4 and partners."),
    ("Prove readiness:", "performance, security, data migration and cutover meet the go-live criteria and RFP requirements."),
    ("Obtain acceptance:", "one UAT sign-off per BPD (8 sign-offs), matching the consolidated approval model."),
]:
    D.bullet(txt, lead)
D.body("Out of scope here: S/4 core billing and FI-CA; AMI / MDM integration (runs in S/4HANA and Sentryx, outside SvC – SvC tests only the Sentryx link and the resulting cases); the SEW portal and Zoom IVR interfaces to S/4 (outside SvC – SvC tests only the resulting cases and timeline); and the CRM 7.0 system itself. Tests for the removed AMI determination item and the outside-SvC self-service APIs are dropped from the catalogue.")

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
D.h("4.1 Decision coverage (Configuration Guide v1.4)", 2)
D.body("Every proposed decision of the signed BPDs is tested; the reference names the end-to-end scenario (§5) or story acceptance test that proves it.")
D.table(["BPD", "Decision", "Proposed decision", "Tested in"], [[b, t, _AL.relabel(d), ", ".join(DEC_TEST[b][t])] for b, v in _AL.BPD_DECISIONS.items() for t, d, _s in v],
        [0.6, 1.3, 3.6, 1.5], size=6.8)
D.h("4.2 Development coverage (master list)", 2)
D.body("Each build on the master development list (Development Register v1.0) is tested by its development and story acceptance tests and by the end-to-end scenarios below; optional and contingent builds are tested only once agreed under the SOW.")
_n = collections.Counter(m for x in [a[4] for a in AT if str(a[4]).startswith("SC-")] + [t[1] for t in DT] for m in re.findall(r"\b[DG]\d{1,2}\b", _AL.dg_for(x)))
D.table(["ID", "Development", "Need", "Development / enabler tests", "E2E scenarios"],
        [[d, v[0], v[2], str(_n.get(d, 0)) or "0", ", ".join(DEV_TEST[d])] for d, v in _AL.DEVS.items()], [0.5, 2.5, 1.9, 0.9, 1.2], size=6.8)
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
    ["Master-list builds with an interface (G12 alerts, D4 S/4 events, D5 Cityworks work-order number, G10 USPS validation, D3 / D7 letters)", "Development tests + story acceptance tests; only builds agreed under the SOW", "SIT 1"],
    ["Channels (Zoom Contact Center – adapter D8 only if none is delivered; mailboxes by channel organization; chat)", "Screen-pop, CAD data, recording link, e-mail to case, mailbox restrictions", "SIT 2 with vendor"],
    ["Self-service (SEW portal, Zoom IVR) – integrate with S/4, outside SvC", "S/4 interface tests by the S/4 workstream; SvC checks the resulting cases (ZMOV) and timeline", "SIT 2"],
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
sheet(wb.create_sheet("Decision Coverage"), ["BPD", "Decision", "Proposed decision", "Reference", "Tested in", "Status"], [8, 22, 70, 22, 30, 10],
      [[b, t, _AL.relabel(d), _s, ", ".join(DEC_TEST[b][t]), "Not run"] for b, v in _AL.BPD_DECISIONS.items() for t, d, _s in v])
sheet(wb.create_sheet("Development Coverage"), ["ID", "Development", "Need", "Person-days", "E2E scenarios"], [6, 50, 40, 12, 30],
      [[d, v[0], v[2], v[3], ", ".join(DEV_TEST[d])] for d, v in _AL.DEVS.items()])
sheet(wb.create_sheet("E2E Scenarios"), ["ID", "Scenario", "BPDs", "Systems", "Flow", "Priority", "Phase", "Status"],
      [9, 40, 22, 30, 80, 10, 12, 10], [list(e) + ["SIT 2 / UAT", "Not run"] for e in E2E])
wb.save(OUT_X)
print(OUT, len(AT), len(DT), len(E2E))
print(OUT_X)
