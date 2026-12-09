# -*- coding: utf-8 -*-
"""NNWW SCv2 AI-Assisted Master Data Creation Design v1.0.

Basis: SAP Solution Guide for SAP Service Cloud Version 2 (14.3/14.4 create accounts and individual customers,
15.2 contacts, 28 Business Documents, 35.2.5 Duplicate Check (Generative AI), 35.2.6, 57 Duplicate Check (non-AI))
and the demo-tenant inspection of 8 Dec 2026 (screenshots in Build Screenshots/ZNN_DC_01).
"""
import os
import sys
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "AI Model Designs",
                   "NNWW_SCv2_AI_09_Master_Data_Creation_AI_Design_v1.0.docx")
VER, DATE = "v1.0", "8 December 2026"
VT = "verify in tenant"
# Prototype results are filled in by the caller once the demo-tenant test has run (see section 9).

D = BrandedDoc("Newport News Waterworks  |  SCv2 AI-Assisted Master Data Creation", f"{VER}  |  {DATE}")
D.title("AI-Assisted Master Data Creation – Design",
        "What AI can and can't do when a CSR creates an individual customer, account or contact in SAP Service Cloud V2",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 AI-Assisted Master Data Creation Design {VER}"],
    ["Basis", "SAP Solution Guide for SAP Service Cloud Version 2 – 14.3 Create Accounts, 14.4 Create Individual Customers, 15.2 Create Contacts, 28 Business Documents, 35.2.5 Duplicate Check (Generative AI), 35.2.6 Control Enablement of Generative AI features, 57 Duplicate Check. Demo-tenant inspection 8 Dec 2026 (Build Screenshots/ZNN_DC_01). Points not confirmed in either are marked '" + VT + "'."],
    ["Companion documents", "AI Configuration Design v1.5; Text Prompting and Search Design v1.0 (AI_08); SCv2 Predictive AI Architecture and Build Guide v1.1 (§11 agents); Business Role Matrix v1.13; NNWW Customer Service Agent design v1.1"],
    ["Version history", "v1.0 (8 Dec 2026): first issue."],
], [1.5, 5.5], size=8.2)

D.h("1. Answer in Short", 1)
D.body("SAP Service Cloud V2 has no standard model that creates an individual customer, account, contact or other master record from a typed prompt. Neither Predictive AI (no such scenario in the tenant) nor Generative AI (Solution Guide chapter 35) offers one. The design therefore combines four layers:")
for lead, t in [("A – Duplicate Check (Generative AI), go-live:", "the AI that runs while a CSR creates an individual customer, account or contact. It compares the new record with existing ones, follows NNWW custom instructions and shows likely duplicates with a confidence score before saving."),
                ("B – Search before create, go-live:", "fuzzy Global Search on name, street, city and phone (AI_08 §4) so the CSR finds the existing customer instead of creating a new one."),
                ("C – Extraction from inbound text, phase 2:", "Business Information Extraction fills contract account, premise and case type on move-in and account-change cases; the CSR then creates or updates the master record."),
                ("D – Prompt-to-record, phase 3 (custom):", "a Joule Studio skill on SAP BTP that turns 'create a customer John Smith, 12 Main St, 757-555-0101' into a checked draft, runs the duplicate check and creates the record only after the CSR confirms.")]:
    D.bullet(t, lead)

D.h("2. How Master Data Is Created at NNWW", 1)
D.table(["Record", "Main creation path", "Where the CSR types", "Share of volume"], [
    ["Residential customer (business partner, contract account, contract)", "Move-in process: S/4HANA Utilities creates the business partner and contract; replicated to SCv2 as Individual Customer", "SCv2 move-in guided procedure / case ZMOV", "Most new customers"],
    ["Business customer (organisation)", "Business desk; Account in SCv2 or BP in S/4, replicated", "SCv2 Accounts › Create", "Low"],
    ["Contact (landlord, property manager, authorised person)", "SCv2 Contacts › Create, linked to an account", "SCv2 Contacts › Create", "Medium"],
    ["Prospect / one-off caller (no contract)", "SCv2 Individual Customers › Create with role Prospect", "SCv2 quick create", "Low"],
], [1.7, 2.4, 1.6, 1.3], size=7.4)
D.body("Design consequence: AI help is most valuable at the move-in intake and at quick create, and the duplicate check matters most because S/4 replication can bring in a second business partner for a person who already exists (" + VT + " against the Integration Design for replication direction).")

D.h("3. Options Evaluated", 1)
D.table(["Option", "What it does", "Creates the record from text?", "NNWW decision"], [
    ["Duplicate Check – Generative AI", "Checks configured fields against existing records, guided by custom instructions; result list with confidence before save. Individual Customer, Account, Contact, Lead", "No – checks the record being entered", "Layer A, go-live (after AI Units and Gen AI activation)"],
    ["Duplicate Check – non-AI", "Same entities; field Minimum Match % and Weightage; code-list fields act as filters", "No", "Fallback if Gen AI is not active at go-live. Only one flavour per tenant"],
    ["Fuzzy Global Search", "Typo-tolerant search on up to 5 fields per entity", "No", "Layer B, go-live (AI_08)"],
    ["Business Information Extraction (usage context Case)", "Fills case fields from e-mail or case text", "No – case fields only", "Layer C, phase 2"],
    ["Business Documents + BIE (usage context Business Document)", "Fills a designed form from text or attachment; an action calls an API", "Could, via an action", "Rejected for people: SAP states Business Documents do not support processing personal data (Solution Guide 28)"],
    ["Joule (standard)", "Conversational help; SAP documents case creation from a prompt", "Cases only", "Phase 3 (AI_08 §7)"],
    ["SAP CX AI Toolkit", "Side-panel AI tools for Accounts, Contacts, Cases", "No", "Out of scope – separate licence"],
    ["Custom Joule Studio skill (BTP)", "Custom skill: extract fields from the prompt, check duplicates, call the API", "Yes – custom-built", "Layer D, phase 3, subject to Joule entitlement and BTP runtime"],
], [1.55, 2.45, 1.2, 1.8], size=7.0)

D.h("4. Layer A – Duplicate Check (Generative AI)", 1)
D.h("4.1 Prerequisites", 2)
D.table(["#", "Prerequisite", "How", "Owner"], [
    [1, "AI Units", "SAP AI Units licence (BOM line 8019164)", "NNWW IT"],
    [2, "Generative AI activation", "SAP case on component CEC-CRM-ML stating the AI Units licence, per tenant", "Administrator"],
    [3, "Role", "Business service sap.crm.service.mlScenarioManagementGenAIservice and its UI app on the administrator role (Solution Guide 14.4)", "Administrator"],
    [4, "One flavour only", "Non-AI Duplicate Check (All Settings › Duplicate Check › Check Configuration) stays inactive for the same entity", "Administrator"],
    [5, "Acknowledgement", "First opening of a Generative AI scenario shows an AI Acknowledgement dialog that the administrator accepts (seen in tenant)", "Administrator"],
    [6, "Custom fields", "Any extension field used in the check must be Filterable in Field Query Properties (Solution Guide 35.2.5)", "Integrator"],
], [0.3, 1.5, 4.2, 1.0], size=7.4)
D.h("4.2 Path and steps", 2)
D.body("User Menu › System Settings › All Settings › AI Configuration › Generative AI Settings › Duplicate Check › tab Individual Customer (then Account, Contact) › Activate switch › Configure: include / remove fields, Add Fields › Custom Instructions › Save › Test Console (enter a Customer ID; the result lists duplicates with confidence).")
D.h("4.3 Field configuration", 2)
D.table(["Entity", "Include", "Remove", "Why"], [
    ["Individual Customer", "Name, Email, Normalized Phone, Normalized Mobile, Street, House Number, City, Postal Code, State, Default External Business Partner ID", "Website, Language Code, Role (keep as filter only if prospects are kept apart)", "Residential identity = person + service address + phone; BP ID catches replicated duplicates"],
    ["Account", "Full Name, Email, Normalized Phone, Street, House Number, City, Postal Code, Default External Business Partner ID", "Website, Industry", "Business customers keyed by legal name and address"],
    ["Contact", "Name, Email, Phone, Account", "Department Code, Function Code", "Landlord and property-manager contacts repeat across accounts"],
], [1.2, 2.6, 1.6, 1.6], size=7.2)
D.h("4.4 Custom Instructions (ZNN_DC_01)", 2)
D.body("Custom instructions are plain-language rules the model applies to the configured fields. Proposed text for Individual Customer (Account and Contact use the same core, without the residential rules):")
for t in [
    "Treat records as the same person when the last name matches and either the normalized phone, the e-mail or the full service address (house number, street, postal code) matches.",
    "Ignore case, punctuation, apartment / unit prefixes (Apt, Unit, #) and common street abbreviations (St = Street, Ave = Avenue, Rd = Road, Dr = Drive).",
    "Treat common first-name variants as the same (Bill / William, Bob / Robert, Liz / Elizabeth, Jim / James) when the address or phone also matches.",
    "Do not treat two people at the same address as duplicates when first names differ and phone and e-mail differ – family members and new tenants are separate customers.",
    "A different Default External Business Partner ID means a different customer unless name, phone and address all match – then flag it as a likely replication duplicate.",
    "Rank exact phone or e-mail matches above address-only matches."]:
    D.bullet(t)
D.body("Text owner: Customer Service (data steward). Changes follow the prompt-approval process in the AI Configuration Design.")
D.h("4.5 Test cases", 2)
D.table(["#", "New record entered", "Existing record", "Expected"], [
    ["DC-01", "Jon Smyth, 12 Main St, 757-555-0101", "John Smith, 12 Main Street, (757) 555-0101", "Duplicate, high confidence (name typo, phone match)"],
    ["DC-02", "William Brown, 40 Oak Ave Apt 2", "Bill Brown, 40 Oak Avenue #2", "Duplicate (name variant + address)"],
    ["DC-03", "Maria Lopez, 40 Oak Ave Apt 2, other phone", "Bill Brown, 40 Oak Avenue #2", "Not a duplicate (different person, same address)"],
    ["DC-04", "Ann Lee, ann.lee@example.com", "Ann Lee, ann.lee@example.com, other address", "Duplicate (e-mail match – moved customer)"],
    ["DC-05", "Same name and address, different BP ID", "Replicated BP", "Flagged as likely replication duplicate"],
    ["DC-06", "Completely new person", "—", "No duplicates; save proceeds"],
], [0.6, 2.2, 2.2, 2.0], size=7.2)
D.body("Pass criteria: DC-01, 02, 04, 05 in the top 3 results; DC-03 and DC-06 not flagged as high confidence. Test data uses fictitious names only.")
D.h("4.6 Non-AI fallback", 2)
D.body("If Generative AI is not active at go-live, activate the non-AI Duplicate Check on the same entities with: Name Minimum Match 70 %, Weightage 3; Normalized Phone / Mobile 90 %, 5; Email 100 %, 5; Street and House Number 80 %, 2; Postal Code 100 %, 2; Default External Business Partner ID 100 %, 10. Code-list fields (Role, Country/Region, State) act as filters. Limitation (Solution Guide 57): no match explanations, unbounded confidence scores.")

D.h("5. Layer B – Search Before Create", 1)
D.body("CSR rule: search first, create second. Fuzzy fields for Individual Customer – last name, first name, street, city, phone (AI_08 §4.2, decision TPS-02). The Create button is used only after a search by name and by phone returns no match. Duplicate Check (Layer A) is the safety net, not the first line.")

D.h("6. Layer C – Extraction from Inbound Text (phase 2)", 1)
D.table(["Item", "Design"], [
    ["Scenario", "ZNN_BIE_CASE (AI_08 §5) on case types ZMOV (move-in / move-out) and ZACC (account change)"],
    ["Elements extracted", "Contract Account External ID, premise ID, requested move date (custom string element), case type. Names, phone numbers and e-mail are not extracted into custom fields – they stay in the e-mail and the CSR keys them into the create form"],
    ["Reason", "The PII exit (AI design §12B) masks phone and e-mail before the model sees them, and BIE would duplicate personal data into case extension fields"],
    ["Flow", "E-mail › case ZMOV with contract account / premise filled › CSR opens the move-in procedure › creates or confirms the customer › Duplicate Check runs on save"],
], [1.5, 5.5], size=7.4)

D.h("7. Layer D – Prompt-to-Record with a Custom Joule Skill (phase 3)", 1)
D.h("7.1 Flow", 2)
D.table(["Step", "What happens", "Component"], [
    [1, "CSR types or dictates: 'Create customer Jon Smyth, 12 Main St Newport News 23601, phone 757-555-0101, e-mail …'", "Joule in SCv2"],
    [2, "Skill ZNN_JS_CREATE_CUSTOMER extracts first name, last name, street, house number, city, postal code, phone, e-mail, role into a typed structure; unknown values stay empty, never guessed", "Joule Studio skill (BTP) – LLM via SAP generative AI hub"],
    [3, "Validation: mandatory fields, phone and postal-code format, address validation (Spatial Services)", "Skill action"],
    [4, "Duplicate search: SCv2 Individual Customer API query by phone, e-mail and last name + postal code", "SCv2 OData/REST API through BTP destination"],
    [5, "Joule shows a draft card with the fields and any likely duplicates; CSR edits, chooses an existing customer, or confirms create", "Joule card – human confirmation required"],
    [6, "Create: SCv2 Individual Customer create API (replicates to S/4) – or, if the Integration Design makes S/4 the system of record for residential BPs, start the move-in procedure with the fields prefilled", "SCv2 API / move-in procedure (" + VT + ")"],
    [7, "Log: prompt ID, user, created record ID, duplicate result; no prompt text with personal data kept beyond the session", "BTP application log"],
], [0.4, 4.4, 2.2], size=7.2)
D.h("7.2 Controls", 2)
for lead, t in [("Human in the loop:", "the skill never creates without the CSR's explicit confirmation on the draft card."),
                ("Least privilege:", "the BTP destination uses a technical user that can only read individual customers and create them; no update, delete or block."),
                ("Personal data:", "processed in SAP's LLM via generative AI hub under the SAP AI ethics and data-processing terms; NNWW privacy review before the pilot."),
                ("Prompt injection:", "the skill treats the prompt as data; it does not follow instructions inside it to change other records."),
                ("Cost:", "AI Units per call plus BTP runtime – estimate in the pilot (Architecture Guide §11).")]:
    D.bullet(t, lead)
D.h("7.3 Prerequisites", 2)
for t in ["Joule entitlement for SCv2 and BTP onboarding complete (AI_08 §7).",
          "Joule Studio (SAP Build) subscription on the NNWW BTP subaccount (" + VT + " with SAP for the SCv2 Joule extension scope).",
          "BTP destination to the SCv2 API with OAuth client credentials.",
          "Integration Design decision on the system of record for residential business partners."]:
    D.bullet(t)

D.h("8. Rollout", 1)
D.table(["Phase", "Configure", "Verification"], [
    ["1 – Go-live", "Layer A Duplicate Check (Gen AI, or non-AI fallback) on Individual Customer, Account, Contact; Layer B fuzzy search", "Test cases DC-01 to DC-06 pass; duplicate rate in month 1 below the CRM 7.0 baseline"],
    ["2 – 3 to 6 months", "Layer C BIE on ZMOV and ZACC", "Contract account and premise filled on ≥80 % of move-in e-mails"],
    ["3 – Optional", "Layer D custom Joule skill pilot (10 CSRs, 4 weeks)", "Correct fields on ≥95 % of drafts; no record created without confirmation; time per create reduced"],
], [1.1, 3.3, 2.6], size=7.4)

D.h("9. Demo-Tenant Prototype (my1003358, 8 Dec 2026)", 1)
D.table(["Check", "Finding", "Screenshot"], [
    ["Generative AI scenarios", "Listed: Account Synopsis, Business Information Extraction, Business Interaction Analysis, Case Summary, Duplicate Check, Email Drafter (page 1); Account Synopsis shows Inactive", "01"],
    ["Duplicate Check (Gen AI) – Account and Individual Customer tabs", "Default fields present (Name, Role, Email, Normalized Phone/Mobile, Website, address fields, Language Code, External BP and Customer IDs, Identifications); Activate switch, Configure and Test Console disabled", "02, 03"],
    ["AI Acknowledgement", "Dialog on opening the scenario: AI can make incorrect assumptions; review AI content before use. Not accepted during inspection", "04"],
    ["Duplicate Check (non-AI)", "All Settings › Duplicate Check › Check Configuration: inactive on Accounts and Individual Customers; defaults Minimum Match 30 %, Weightage 1 (BP / Customer ID 100 %); option 'Generative AI-based duplicate check enabled' greyed", "05, 06"],
    ["AI Acknowledgement accepted", "Controls stay disabled; Case Summary switch also disabled – Generative AI is not activated on the demo tenant (CEC-CRM-ML case + AI Units needed). Accepting the acknowledgement alone does not unlock it", "07"],
    ["Fallback configured", "Non-AI Duplicate Check activated for Individual Customers: Name 70 % / 3, Email 100 % / 5, Normalized Phone and Mobile 90 % / 5; address fields left at 30 % / 1. Saved", "08, 09"],
    ["Runtime behaviour", "Check runs on Save. With candidates, quick create switches to a full page with Duplicate Check Results (name, ID, confidence, address) and nothing is created; after any change Save is disabled until Check for Duplicates runs again", "10–16"],
], [1.7, 4.4, 0.9], size=7.2)
D.body("Tests against fictitious base record Jonathan Testwater (12 Main Street, Newport News 23601, jonathan.testwater@example.com, +1 757-555-0101, ID 1001465). Test entries were checked, not saved.")
D.table(["Test", "Entered", "Confidence vs base", "Verdict"], [
    ["DC-01", "Jon Testwatr, same phone", "54", "Pass – typo name and phone caught"],
    ["DC-02", "Maria Quintanilla, same phone and address", "66", "Finding – a different person sharing phone and address scores higher than a real near-duplicate"],
    ["DC-03", "Maria Quintanilla, same address, other phone", "31", "Pass – listed but ranked well below real duplicates"],
    ["DC-04", "DC-03 plus same e-mail", "48", "Pass – e-mail match adds weight"],
    ["DC-06", "New person, 880 Main Street, own phone and e-mail", "17", "Pass – lowest score"],
], [0.6, 2.6, 1.2, 2.6], size=7.2)
D.h("9.1 Conclusions from the prototype", 2)
for t in ["The non-AI check is usable as the go-live fallback (MDC-01). Proposed CSR guidance: open and compare any result with confidence 40 or more; 15–40 means 'same address – confirm with the caller'; below 15 ignore. Confidence is unbounded, so re-calibrate on test-tenant data.",
          "DC-02 shows the gap the Generative AI custom instructions (4.4) close: household members and new tenants who share a phone or address. Until Gen AI is active, the CSR decision step is the control.",
          "Raise address Minimum Match (Street, House Number 80 %, Postal Code 100 %) as in 4.6 – the default 30 % produced noise matches against unrelated demo records.",
          "Generative AI activation (CEC-CRM-ML) is a prerequisite to test ZNN_DC_01 custom instructions; repeat DC-01 to DC-06 in the NNWW test tenant once activated."]:
    D.bullet(t)

D.h("10. Decisions", 1)
D.table(["#", "Decision", "Proposal", "Owner"], [
    ["MDC-01", "Duplicate Check flavour at go-live", "Generative AI if AI Units and activation are in place; otherwise non-AI fallback (4.6)", "Customer Service + IT"],
    ["MDC-02", "Fields and custom instructions (4.3, 4.4)", "As proposed; Customer Service data steward owns the text", "Customer Service"],
    ["MDC-03", "Business Documents for creating people", "No – SAP personal-data statement", "IT / Privacy"],
    ["MDC-04", "BIE extracts identifiers only, not names or contact data (6)", "Yes", "Customer Service + Privacy"],
    ["MDC-05", "Custom Joule skill for prompt-to-record", "Phase 3 pilot, after Joule entitlement and privacy review", "NNWW IT"],
    ["MDC-06", "System of record for residential BPs created from SCv2", "Decide in Integration Design before Layer D build", "Integration lead"],
], [0.7, 2.6, 2.4, 1.3], size=7.4)

D.save(OUT)
print(OUT)
