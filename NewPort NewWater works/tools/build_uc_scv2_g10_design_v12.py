# -*- coding: utf-8 -*-
"""G10 design v1.2: option B on SAP's standard DQM integration, option C HERE Maps, new estimate.
Standalone, so that the other gap designs of build_uc_scv2_gap_fdd_tdd_pack.py stay as issued.
Usage: python tools/build_uc_scv2_g10_design_v12.py
"""
import os
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc
import nnww_client_alias as CA
import dqm_address_content as C

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design", "Service Cloud", "Gap Designs FDD-TDD",
                   "Utility_Client_SCv2_G10_FDD_TDD_v1.2.docx")
DATE = "16 December 2026"
D = BrandedDoc("Utility Client  |  G10 USPS address validation and postal reference data", f"FDD / TDD v1.2  |  {DATE}")


def table(*a, **k):
    t = D.table(*a, **k)
    for r in t.rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    if len(t.rows) <= 10:  # keep short tables on one page
        for r in t.rows[:-1]:
            for c in r.cells:
                c.paragraphs[0].paragraph_format.keep_with_next = True


EST = f"{C.LOW:g}–{C.HIGH:g}"
D.title("G10 – USPS address validation and postal reference data", "Functional Design (Part A) and Technical Design (Part B)",
        "Utility Client – S/4HANA Migration Project, Service Cloud V2 scope")
table(["Item", "Detail"], [
    ("Development ID", "G10"), ("Owning BPD", "BPD-01 (earlier ID: SC-I05)"),
    ("Where", "Option A: S/4HANA regional structure. Option B: SAP Data Quality Management (DQM) on SAP BTP. Option C: HERE Maps in Service Cloud V2"),
    ("Needed?", "Option A required (decision on file). Options B and C optional"),
    ("SOW classification", "Option A is an S/4HANA data task. Option B needs a licence that is not on the Bill of Materials, and agreement as a Track 3 integration. Option C is configuration"),
    ("Indicative effort", f"Option A 3–5, option B {EST} (was 8–12), option C 1–2 person-days (±30 %, build and unit test)"),
    ("Used by", "SOP 8; CRM E: USPS city / ZIP / ZIP+4 loads into CRM tables; CRM E: BP mailing-address validation on the CRM UI"),
    ("Status", "Draft for review in the Design phase"),
], [1.5, 5.5], size=8)
table(["Version", "Description", "Date", "Author"], [
    ("1.0", "Initial FDD / TDD from the SOP and CRM Inventory Fit-Gap v1.1", "December 2026", "Integrator"),
    ("1.1", "Integration content on the latest BPD details: BPD drafts v0.2, Configuration Guide v1.4, development list D1–D9 and G10–G12", "11 December 2026", "Integrator"),
    ("1.2", f"Option B now uses SAP's standard DQM integration; effort {EST} instead of 8–12 person-days. Option C (HERE Maps) added. New sections A4a, B3a and B3b. Open points IN-09 and IN-10 updated", DATE, "Integrator"),
], [0.7, 3.9, 1.3, 1.1], size=8)
D.h("What changed in v1.2", 2)
for a, b in (
        ("Standard integration.", "SAP released an integration between Service Cloud V2 and DQM in September 2026. Option B is no longer a custom build."),
        ("The agent sees the result.", "DQM checks accounts, individual customers and the new mailing address in move-in before the address is saved."),
        ("Not all addresses are covered.", "DQM does not check addresses from the portal, other interfaces or the migration. Option A is the planned check for them."),
        ("Recommendation.", "Keep option A as the base. Try option C in the test tenant, because it needs no DQM licence. Add option B if the City wants suggestions and the check in move-in.")):
    D.bullet(b, a)

D.h("Part A – Functional Design", 1)
D.h("A1. Purpose and scope", 2)
D.body("Addresses entered by agents (returned mail, mailing-address changes) are valid USPS addresses.")
table(["BPD detail", "Value"], [("Owning BPD", "BPD-01"), ("Case types", "ZACC"), ("Status and priority", "–"), ("Alerts", "–"), ("Configuration Guide v1.4", "5.0.0R, and S219 (Address Validation switch)")], [1.8, 5.2], size=8)
D.h("A2. Current process (CRM / ECC)", 2)
D.body("USPS city / ZIP / ZIP+4 loaded monthly into CRM tables zcrm_city_state and zcrm_zip_plus_4; validation on the CRM UI; fix reports.")
D.h("A3. Business requirements", 2)
table(["ID", "Requirement", "Priority", "Covered by"], [
    ("G10-R01", "Addresses changed in SvC are checked against USPS postal data before they are used in S/4HANA", "Must", "A. B and C check on screen; their use of USPS data is not confirmed"),
    ("G10-R02", "CRM USPS tables retired", "Must", "A, B, C"),
    ("G10-R03", "The agent sees a corrected address to accept", "Could", "B. Option C only reports that an address is not accurate"),
    ("G10-R04", "Addresses from the portal, other interfaces and the migration are checked (new, to confirm in BPD-01)", "To confirm", "A only"),
], [0.8, 3.4, 0.8, 2.0], size=8)
D.h("A4. Future process", 2)
D.body("Base process (option A)").paragraph_format.keep_with_next = True
table(["#", "Actor", "Step", "System"], [
    ("1", "CSR", "Changes the address on the customer", "SvC"),
    ("2", "System", "Change replicated to the S/4HANA business partner; postal check against the reference data", "S/4HANA"),
    ("3", "System", "Rejected change: message in error; S/4HANA keeps the old address", "Integration monitoring"),
    ("4", "Agreed owner", "Corrects the address with the customer", "SvC"),
], [0.3, 1.0, 4.4, 1.3], size=8)
D.body("With option B, these steps come first").paragraph_format.keep_with_next = True
table(["#", "Actor", "Step", "System"], [
    ("1", "CSR", "Enters the address and selects Validate Address, or selects a suggestion. In move-in step 3 the check starts with Next", "SvC"),
    ("2", "System", "Sends the address to DQM and returns the checked address", "Integration Suite, DQM"),
    ("3", "CSR", "Accepts the corrected address, or follows the exception rule (BR-05)", "SvC"),
    ("4", "System", "Replicates the address as in the base process", "S/4HANA"),
], [0.3, 1.0, 4.4, 1.3], size=8)
D.h("A4a. Options compared", 2)
table(["Question", "A: S/4HANA postal data", "B: SAP DQM", "C: HERE Maps"], [
    ("When is the address checked?", "After saving, in S/4HANA", "While the agent works", "While the agent works"),
    ("Accounts and individual customers", "Yes", "Yes", "Yes, with Validate Address"),
    ("New mailing address in move-in", "Yes, after replication (test)", "Yes, on Next", "No"),
    ("Portal, interfaces, migration", "Yes, in S/4HANA (test)", "No", "No"),
    ("Corrected address or suggestions", "No", "Yes", "Error message only"),
    ("USPS data", "Yes, monthly file", "US coverage to unit level; USPS certification not stated", "Not stated"),
    ("Licence", "None new", "DQM, paid by use", "SAP names none; confirm"),
    ("Effort (person-days)", "3–5", EST, "1–2"),
], [1.75, 1.75, 1.85, 1.65], size=8)
D.body("Options B and C cannot run together. When DQM is connected, it replaces HERE Maps, even if the Address Validation switch is off. Option A works with either of them.")
D.h("A5. Business rules", 2)
table(["ID", "Rule", "Source / owner"], [
    ("BR-01", "Option A: city, ZIP and ZIP+4 must exist in the reference data", "BPD-01"),
    ("BR-02", "PO-box and floor / unit rules as today", "BPD-01"),
    ("BR-03", "Option A: replication runs after saving, so the agent gets no immediate message (decision IN-10)", "BPD-01"),
    ("BR-04", "Options B and C: a premise address comes from S/4HANA and is not checked again in SvC", "BPD-01"),
    ("BR-05", "Options B and C: exception rule for correct addresses that the service does not know, for example new construction (to agree)", "BPD-01"),
    ("BR-06", "Options B and C: if SvC and S/4HANA disagree, the system that decides is agreed before the build", "BPD-01"),
], [0.6, 4.9, 1.5], size=8)
D.h("A6. User interface and fields", 2)
table(["Element", "Description"], [
    ("Customer address", "Standard SvC maintenance. Option A: no suggestion and no immediate message. Option B: button Validate Address, and suggestions while typing. Option C: button Validate Address"),
    ("Move-in step 3", "Option B: the validation screen opens after Next. There is no button, and none can be added (SAP Note 3748654)"),
    ("Address fields", "Keep the standard fields visible. SAP does not support hiding them (SAP Note 3730680)"),
], [1.8, 5.2], size=8)
D.h("A7. Roles and authorisations", 2)
table(["Role", "Access"], [("Master-data team", "Option A: load reference data"), ("Service Cloud administrator", "Options B and C: business service spatialService and app spatialAdmin"),
                          ("Integration administrator", "Option B: SAP BTP subaccount and Integration Suite")], [1.8, 5.2], size=8)
D.h("A8. Exceptions", 2)
table(["Situation", "Handling"], [
    ("Rejected address in S/4HANA", "Message in error in message monitoring; correction by the agreed owner"),
    ("Load failure (A)", "Job log; previous data kept"),
    ("DQM does not know the address (B)", "Exception rule BR-05. Test first whether the agent can save"),
    ("DQM or the integration is not available (B)", "Test whether the agent can save. Otherwise agree a manual procedure"),
    ("State is empty after the check (B)", "Region is not mapped; add it to the value mapping"),
], [2.4, 4.6], size=8)
D.h("A9. No-development fallback", 2)
D.body("Option C needs configuration only. Without any option, addresses are checked only by the agent.")
D.h("A10. Acceptance criteria", 2)
table(["ID", "Scenario", "Expected result"], [
    ("AT-01", "Valid address", "Accepted; same address in both systems"),
    ("AT-02", "Invalid ZIP (A)", "Rejected in S/4HANA; visible in monitoring; corrected by the agreed owner"),
    ("AT-03", "Monthly update (A)", "New ZIP codes available"),
    ("AT-04", "Wrong ZIP or misspelled street on a customer (B)", "Corrected address offered before saving"),
    ("AT-05", "New mailing address in move-in (B)", "Validation screen opens after Next"),
    ("AT-06", "Address accepted by DQM, then replicated (A and B)", "S/4HANA does not reject it"),
], [0.8, 3.0, 3.2], size=8)
D.h("A11. Assumptions and dependencies", 2)
for x in ("Option A (postal data in S/4HANA) is the decision on file. BPD-01 process 3.2 still describes a live USPS check with suggestions, which is option B (decision IN-09).",
          "Option B needs the DQM licence, which is not on the Bill of Materials. The free plan is enough for a trial: 1,000 transactions or 30 days, no productive use.",
          "Options B and C send customer addresses to an address service. The client must approve this.",
          "SAP's release text names individual customers. SAP Note 3748654 also names accounts and move-in step 3. PO box and forwarding address are not described and must be tested."):
    D.bullet(x)

D.h("Part B – Technical Design", 1)
D.h("B1. Solution architecture", 2)
D.body("USPS files → S/4HANA regional-structure load (initial + monthly delta) → postal check in business-partner address maintenance.", "Option A:")
D.body("Service Cloud V2 → Integration Suite (SAP standard package) → DQM on SAP BTP, and back to the screen. S/4HANA is not part of this call.", "Option B:")
D.body("Service Cloud V2 calls HERE Maps itself. No integration to build.", "Option C:")
D.figure(C.figure(), "Option B: address check with DQM", 5.9)
D.h("B2. Object list", 2)
table(["Object type", "Name", "Purpose"], [
    ("Load program (A, proposed name)", "ZCS_USPS_REGIO_LOAD", "Loads cities and postal codes into the regional structure"),
    ("Job (A, proposed name)", "ZCS_USPS_MONTHLY", "Monthly delta"),
    ("BTP service (B)", "Data Quality Services, professional plan", "Address check"),
    ("Integration package (B, SAP)", C.PKG, "Version 1.0.2; two integration flows"),
    ("Integration flow (B, SAP)", C.FLOW_CLEANSE, "Sends an address to DQM and returns the result"),
    ("Integration flow (B, SAP)", C.FLOW_REGION, "Creates the mapping of the regions"),
    ("Communication configuration (B, SAP)", f"Copy of '{C.TEMPLATE}'", "Connects Service Cloud V2 to Integration Suite"),
    ("Value mapping group (B, SAP)", C.GROUP, "US states between DQM and Service Cloud V2"),
], [1.9, 2.7, 2.4], size=8)
D.h("B3. Processing logic, option A", 2)
for i, x in enumerate(("Read USPS file", "Insert / update cities, postal codes and streets in the regional structure", "Activate postal-code check for the US"), 1):
    D.body(f"{i}. {x}")
D.h("B3a. Processing logic, option B", 2)
for i, x in enumerate(("The agent starts the check: Validate Address, a selected suggestion, or Next in move-in step 3",
                       f"Service Cloud V2 sends the address to the flow '{C.FLOW_CLEANSE}'",
                       "The flow calls DQM and returns the checked address", "The value mapping changes the DQM region into the region of Service Cloud V2. An unmapped region stays empty",
                       "The agent saves the address. The standard replication sends it to S/4HANA"), 1):
    D.body(f"{i}. {x}")
D.h("B3b. Effort, option B", 2)
table(["Work", "Person-days"], [(a, f"{lo:g}" if lo == hi else f"{lo:g}–{hi:g}") for a, lo, hi in C.EFFORT] + [("Total", EST)], [5.4, 1.6], size=8)
D.body("This is our estimate from SAP's published steps. It does not include the licence, or a DQM connection for S/4HANA.")
D.h("B4. Data mapping", 2)
table(["Source", "Target", "Rule"], [("USPS city / state / ZIP (A)", "Regional structure city / region / postal code", "—"),
                                     ("DQM region (B)", "Service Cloud V2 region", "SAP matches by description. Check the list 'unmappedRegion' and add missing states by hand"),
                                     ("Other address fields (B)", "Standard address fields", "Delivered in the SAP flow; check it after the copy")], [2.2, 2.5, 2.3], size=8)
D.h("B5. Configuration steps", 2)
D.bullet("Country-specific checks for US addresses; regional-structure activation.", "Option A:")
D.bullet("Follow the document 'DQM Address Validation Setup Guide v1.0', parts A to D: SAP BTP, Integration Suite, Service Cloud V2, roles. Run the region mapping with Immediate Run; recurring runs are limited to employee replication since 1 October 2026.", "Option B:")
D.bullet("Turn on Address Validation under Spatial Services > General, and assign the business service spatialService.", "Option C:")
D.h("B6. Error handling and monitoring", 2)
table(["Error", "Handling"], [("File format error (A)", "Job stops; mail to master-data team"), ("Call to DQM fails (B)", "Message monitoring in Integration Suite; alert to the integration administrator"),
                              ("Region mapping fails (B)", f"Message Monitoring in Service Cloud V2, inbound message {C.MESSAGE}"), ("SAP support (B)", "Component CEC-CRM-INT")], [2.0, 5.0], size=8)
D.h("B7. Security", 2)
for x in ("Option A: file drop on secured SFTP.", "Option B: OAuth with a service key. One key for each system. Keep the secret only in the security material of Integration Suite.",
          "Option B: client certificates end after 7 days unless a longer time is set. OAuth avoids this."):
    D.bullet(x)
D.h("B8. Performance and volumes", 2)
D.body("Monthly file; load in a background job.", "Option A:")
D.body("One call for each check. Every check counts as a paid transaction, also from test systems. The number of address changes a year is needed for the licence.", "Option B:")
D.h("B9. Unit tests", 2)
D.body("UT-01 and UT-02 are for option A. T01 to T15 are for option B and have the same numbers in the setup guide.")
table(["ID", "Test", "Expected"], [("UT-01", "Load test file", "Records created"), ("UT-02", "Address checks", "Valid / invalid behaviour")] + C.TESTS, [0.7, 3.3, 3.0], size=8)
D.h("B10. Transport and deployment", 2)
D.body("Program via ABAP transport; data loaded per environment.", "Option A:")
D.body("Repeat the setup for each system. Run and check the region mapping in each one.", "Option B:")
D.h("B11. Open points", 2)
D.bullet("Choose the address check. The decision on file is option A; BPD-01 process 3.2 describes option B. Since September 2026 option B is an SAP standard integration and option C is available. "
         "Our recommendation is at the start of this document. Owner: BPD-01. Needed: BPD-01 workshop.", "IN-09")
D.bullet("An address rejected by S/4HANA after replication is not shown to the agent at once. Agree who corrects it and how the agent is told. Options B and C reduce these cases for addresses typed by agents; "
         "option A alone does not. Owner: BPD-01. Needed: BPD-01 workshop.", "IN-10")
D.bullet("Price and contract for DQM. Is the US data certified by USPS? The DQM pages we read do not say it. Owner: SAP account team.", "DQM licence:")
D.bullet("Should addresses from the portal be checked before they reach S/4HANA? Owner: BPD-01.", "G10-R04:")
D.h("B12. Interface tests", 2)
table(["Test case", "Title", "Expected result", "E2E"], [
    ("TC-G10-01", "Monthly postal data (A)", "New ZIP codes available in S/4HANA", "E2E-20"),
    ("TC-G10-02", "Invalid ZIP code (A)", "S/4HANA rejects the change; message visible in monitoring; correction by the agreed owner", "E2E-20"),
    ("TC-G10-03 (new)", "Address corrected by DQM (B)", "Corrected address is saved and reaches S/4HANA unchanged", "E2E-20"),
    ("TC-G10-04 (new)", "DQM not available (B)", "Error is visible in monitoring; the agent follows the agreed procedure", "E2E-20"),
], [1.2, 1.7, 3.3, 0.8], size=8)
D.body("The two new test cases are proposals for option B. They are not in the test case workbook yet.")
D.h("B13. Sources", 2)
D.body("The complete list is in section 11 of the DQM setup guide.")
for a, b in [x for x in C.SOURCES if x[0].startswith(("SAP integration", "SAP, Configure", "SAP Note 37306", "SAP Note 37486"))]:
    D.bullet(b, a + ":")
D.h("Sign-off", 1)
table(["Role", "Name", "Date"], [("BPD owner (City)", "[Name]", "[Date]"), ("City IT lead", "[Name]", "[Date]"), ("Integrator solution architect", "[Name]", "[Date]")], [2.5, 2.5, 2.0], size=8)
D.save(OUT)
CA.alias_docx(OUT)
print(OUT)
