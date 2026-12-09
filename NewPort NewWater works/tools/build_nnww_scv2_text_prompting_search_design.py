# -*- coding: utf-8 -*-
"""NNWW SCv2 Text Prompting and Search Design v1.0.

Structure from the user's 'Free Text Prompting.pdf' (SCv2 Text Prompting & Search Configuration Guide), checked against
the SAP Solution Guide for SAP Service Cloud Version 2 (Extensibility 11.1.3, Global Search 7, Utilities 34.7, Notes, AI ch.35).
Statements not found in that Solution Guide edition are marked 'verify in tenant'.
"""
import os
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "AI Model Designs", "NNWW_SCv2_AI_08_Text_Prompting_and_Search_Design_v1.0.docx")
VER, DATE = "v1.0", "8 December 2026"
VT = "verify in tenant"

D = BrandedDoc("Newport News Waterworks  |  SCv2 Text Prompting and Search", f"{VER}  |  {DATE}")
D.title("Text Prompting and Search – Design", "Every place a CSR types in SAP Service Cloud V2: master-data search, case creation, e-mails, notes and Joule",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 Text Prompting and Search Design {VER}"],
    ["Basis", "SCv2 Text Prompting & Search Configuration Guide (folder AI Model Designs/AI, 'Free Text Prompting.pdf'); SAP Solution Guide for SAP Service Cloud Version 2 – 7 Global Search, 11.1.3 Field Query Properties, 21.1.10 BIE in Cases, 34.7 Search for Utilities Objects, Rich Text Editor, 35 AI Configuration. Points not found in that Solution Guide edition are marked '" + VT + "'."],
    ["Companion documents", "AI Configuration Design v1.5 (sections 12–13); Business Role Matrix v1.13 (5.12); SCv2 Predictive AI Architecture and Build Guide v1.1; Model designs 01 and 02"],
    ["Version history", "v1.0 (8 Dec 2026): first issue."],
], [1.5, 5.5], size=8.2)

D.h("1. Principle: No Single Text-Prompting Model", 1)
D.body("SCv2 has no generic 'text prompting' model or switch. Each place a CSR types is served by its own engine: generative AI scenarios for conversational prompting, field extraction and writing help, and Global Search with Field Query Properties for deterministic and fuzzy master-data lookup. SAP hosts the large language model; the tenant cannot choose it, tune it or give it a general system prompt. NNWW designs three things:")
for lead, t in [("Which engine", "is active at each typing surface, so that two AI features never compete for the same field."),
                ("The text the AI reads", "– custom prompts, Business Information Extraction descriptions and short samples, duplicate-check instructions – owned and approved like content."),
                ("The search index", "– which fields are searchable, filterable and fuzzy, so utility identifiers (contract account, premise, meter) can be found.")]:
    D.bullet(t, lead)

D.h("2. CSR Typing Surfaces and Engines", 1)
D.table(["CSR types…", "Engine", "Configuration path", "NNWW decision", "Phase"], [
    ["A name, address, phone, contract account or premise in the search bar", "Global Search + Field Query Properties + fuzzy search (not AI)", "Global Search › Filter Configuration / Search Admin Settings; Extensibility › Extensibility Administration › Field Query Properties", "Section 4", "1 – go-live"],
    ["A meter serial number, point of delivery or installation", "Search for Utilities Objects (S/4 IS-U finder via Cloud Integration)", "Communication configuration 'Integrate Service Cloud Utilities with SAP S/4HANA – Move' › Get Utilities Object IDs; mashup work center", "Section 4.6", "1 – go-live"],
    ["A note or e-mail and wants it improved", "Text Editing (New Rich Text Editor)", "AI Configuration › Generative AI › Text Editing", "Section 6.2", "1 – go-live"],
    ["Nothing – reads the case summary", "Case Summary (manual mode)", "AI Configuration › Generative AI › Case Summary", "AI design §12C", "1 – go-live"],
    ["An e-mail reply from a prompt", "E-mail Drafter", "AI Configuration › Generative AI › Email Drafter", "Section 6.1", "2 – 3–6 months"],
    ["A customer inquiry into the case description (or it arrives by e-mail)", "Business Information Extraction (or Predictive AI Case Categorization – one at a time)", "AI Configuration › Generative AI › Business Information Extraction + Case Type › General › Features Settings", "Section 5", "2 – 3–6 months"],
    ["A request in plain words to Joule ('create a high-bill case for…')", "Joule + BIE scenario (usage context Joule)", "AI Configuration › Joule; BIE scenario linked in Joule settings", "Section 7", "3 – after entitlement"],
    ["Side-panel custom prompts, KB drafting", "SAP CX AI Toolkit", "Machine Learning › CX AI Toolkit", "Out of scope (separate licence)", "—"],
], [1.45, 1.35, 1.95, 0.95, 0.8], size=6.9)

D.h("3. Prerequisites and Role Authorizations", 1)
D.table(["#", "Prerequisite", "How", "Owner"], [
    [1, "AI Units", "Valid SAP AI Units licence – line 8019164 on the latest BOM (50 AI Units)", "NNWW IT"],
    [2, "Generative AI activation", "SAP case on component CEC-CRM-ML, per tenant (test, production)", "Administrator"],
    [3, "Generative AI business service", "Machine Learning Management Generative AI Service (sap.crm.service.mlScenarioManagementGenAIService; UI app sap.crm.mlscenariomanagementgenaiservice.uiapp.mlScenarioMngmntGenAIAdmin) to the administrator role and to the case-working roles (CCC, CCS, SUP, DIG, RSO, BCS, FE) – the guide assigns it to CSR roles; SAP Solution Guide says 'your role'; confirm the minimum in the test tenant (role matrix AI-D01)", "Administrator"],
    [4, "Data-protection exits", "Integration › Communication Systems / Configurations: template 'Custom Code Extensions for Generative AI Scenarios' › 'Generative AI: Custom Processing Personally Identifiable Information' (mask SSN, bank, phone, e-mail) and optional 'Generative AI: Custom Processing Decision Maker' (block AI on legal-hold cases) – AI design §12B", "Integrator"],
    [5, "New Rich Text Editor", "Restricted availability: SAP cases on CEC-CRM-NOT (Notes) and CEC-CRM-EML (Emails) – prerequisite for Text Editing", "Administrator"],
], [0.3, 1.5, 4.2, 1.0], size=7.4)

D.h("4. Master-Data Free-Text Search", 1)
D.body("Search for Accounts, Individual Customers, Contacts, Cases, Contract Accounts and Premises is keyword search on an index, governed by Field Query Properties and Global Search administration. It is not AI and uses no AI Units. The design goal: a CSR finds the customer on the first search from whatever the caller gives – name, address, phone, contract account number, premise or meter.")
D.h("4.1 Field Query Properties and limits", 2)
D.body("System Settings › All Settings › Extensibility › Extensibility Administration › Field Query Properties: switches Searchable, Filterable, Sortable per field; Show Limits shows used / allowed (e.g. 5/10); Show Usage shows how often each field is used (low-usage fields are candidates to remove).")
D.table(["Rule", "Default limits", "With Enhanced Search Field Limits"], [
    ["Standard fields", "Max 10 searchable; max 50 sortable or filterable (aggregated) per entity", "Up to 30 searchable and 100 search-relevant fields across all entities in a service, no split standard / custom"],
    ["Extension fields", "Counted row-wise: one property switched on counts the field for all three; max 10 per entity – 10 searchable leaves no room for filterable or sortable", "Shared in the 30 / 100 service pool"],
    ["Data types", "Searchable can't be set for OBJECT, ARRAY, INTEGER, NUMBER, DATETIME; filterable / sortable can't be set for OBJECT, ARRAY, INTEGER, NUMBER", "Same"],
], [1.3, 2.9, 2.8], size=7.4)
D.bullet("Activate Enhanced Search Field Limits in the Feature Activation Hub before go-live – NNWW needs utility identifiers searchable on several entities, and the default 10-field row-wise cap for extension fields is tight (decision TPS-01).", "Design rule 1.")
D.bullet("Every utility identifier that must be found by typing is defined as a STRING extension field (format ALPHANUMERIC or CODE), never NUMBER or INTEGER – data type and format can't be changed later, and numeric fields can't be searchable.", "Design rule 2.")
D.bullet("Review Show Usage after three months and remove search-relevant fields with low usage to free capacity.", "Design rule 3.")

D.h("4.2 Proposed searchable, filterable and fuzzy fields", 2)
D.table(["Entity", "Searchable", "Filterable (advanced search)", "Fuzzy (max 5)", "Note"], [
    ["Individual Customer", "First name, last name, phone, e-mail, main address street, BP ID (S/4)", "City, postal code, customer status, account class", "Last name, first name, street, city, phone", "Main residential customers"],
    ["Account (business)", "Name, phone, e-mail, main address street, BP ID", "City, postal code, account class", "Name, street, city, phone", "Business desk customers"],
    ["Contact", "First name, last name, phone, e-mail", "Account", "Last name, first name, phone", "Landlord / property manager contacts"],
    ["Contract Account", "Contract account number (S/4 ID), BP name", "Account class, collection status", "— (not a fuzzy entity)", "Callers often read the number from the bill"],
    ["Premise", "Premise ID, street, house number, city, postal code", "City, postal code, premise type", "— (not a fuzzy entity)", "Use for address search beyond the main address"],
    ["Case", "Case ID, subject, contract account (BIE / extension), premise ID (extension)", "Case type, status, priority, category level 1", "— (fuzzy for Case in progress at SAP)", "Contract account and premise as STRING header fields"],
], [1.1, 1.85, 1.55, 1.35, 1.15], size=7.0)
D.body("Fuzzy search (Extensibility Administration): 1 typo for 3–5 characters, 2 for 6 or more, none for 1–2; the first two characters must be right. Available for Account, Individual Customer, Contact and Opportunity only.")

D.h("4.3 Global Search configuration", 2)
D.table(["#", "Step", "How", "Who"], [
    [1, "Search bar", "All Settings › Search Admin Settings › Display on Hover (optional) › Save", "Administrator"],
    [2, "Filters", "All Settings › Filter Configuration › select Individual Customers, Accounts, Cases, Contract Accounts, Premises › Add the filterable fields from 4.2 › Save", "Administrator"],
    [3, "Result cards", "Search › Refine By Entity › User Menu › Start Adaptation › Edit › fields 1–4 header (name, contract account, premise address, status), 5–12 details › Save. New fields are indexed once and show empty until indexing finishes", "Administrator"],
    [4, "Fuzzy fields", "Extensibility Administration › mark the fuzzy fields from 4.2", "Administrator"],
    [5, "Test", "Search by misspelt name, by contract account number, by premise street and by phone; check results and response time", "Integrator + Customer Service"],
], [0.3, 1.0, 4.7, 1.0], size=7.4)

D.h("4.4 Limitations and workarounds", 2)
D.table(["Limitation", "Workaround"], [
    ["Wildcards are not supported on free-text fields in Advanced Search filters (guide; " + VT + ")", "Use the search bar (basic / syntax search supports *main*, \"exact phrase\") for partial text"],
    ["Account address search covers only the main address (guide; " + VT + ")", "Search the Premise entity for service addresses; landlords with many premises are found via Premise"],
    ["Fuzzy search not on Case, Contract Account, Premise", "Search the customer fuzzily, then open cases or contract accounts from the customer"],
    ["Meter serial, point of delivery, installation are not indexed in SCv2", "Search for Utilities Objects (4.6)"],
], [3.3, 3.7], size=7.6)

D.h("4.5 Search training for CSRs", 2)
for t in ["sap → sap* (starts with); \"john smith\" → exact; *main* → contains; several words → each word AND.",
          "If no result: drop the house number, search the street on Premise, or search by phone.",
          "A meter number goes in the Utilities Object Search work center, not the search bar."]:
    D.bullet(t)

D.h("4.6 Search for Utilities Objects (meter, point of delivery, installation)", 2)
D.body("Finds S/4 IS-U objects through the IS-U finder and shows them in SCv2 (Solution Guide 34.7). One object ID per call; for example premise by meter serial: utilitiesSearch?$filter=objectType eq PREMISES and serialNo eq <meter>.")
D.table(["#", "System", "Step", "Who"], [
    [1, "SCv2", "Activate outbound HTTP service 'Get Utilities Object IDs' in communication configuration 'Integrate Service Cloud Utilities with SAP S/4HANA – Move'", "Integrator"],
    [2, "Cloud Integration", "Package 'SAP Service Cloud V2 for Utilities Premise Integration with SAP S/4HANA' › iFlow 'Get Utilities Object IDs' › Configure sender authorization and S/4 receiver › Deploy", "Integrator"],
    [3, "S/4HANA", "SOAMANAGER › Service Administration › Simplified Web Service Configuration › service isu_c4c_v2_object_search › Basic or X.509 › Save › check with Display Service", "Basis"],
    [4, "SCv2", "Create a custom work center and a mashup (mashup-based custom service) for the search form; add it to the work center", "Integrator"],
    [5, "SCv2", "Assign the work center to the case-working roles (role matrix 5.12)", "Administrator"],
    [6, "Test", "Search premise by meter serial, by point of delivery and by installation; open the premise in SCv2", "Integrator + Customer Service"],
], [0.3, 1.1, 4.6, 1.0], size=7.4)

D.h("5. Case Creation from Free Text – Business Information Extraction", 1)
D.body("When an e-mail arrives or a CSR pastes an inquiry into the case description, Business Information Extraction (BIE) reads the subject and description and fills case fields. SAP documents it for e-mail-to-case; filling fields on manually typed cases is to be tested (AI design decision 12).")
D.h("5.1 Design", 2)
D.table(["Item", "NNWW design"], [
    ["Elements", "Standard: Contract Account External ID. Custom: premise ID (string case-header extension field, technical name = element name). Each with a clear description and at least one short sample"],
    ["Classes", "Category Level 1 and Level 2 (catalog ZNN_CASE_CAT – tree in AI design §4A) and the standard class case type (ZBIL, ZPAY, ZMOV, ZACC, ZMTR). Category and catalog descriptions up to 500 characters are the main input for prediction"],
    ["Short samples", "Optional, ≤150 characters each, value Catalog ID#Category ID; several per category – take them from real anonymised NNWW contact wording"],
    ["Scenario", "ZNN_BIE_CASE – usage context Case; later ZNN_BIE_JOULE – usage context Joule with the case-type class"],
    ["Case types", "Case Type › General › Features Settings › Business Information Extraction switch for ZBIL, ZPAY, ZMOV, ZACC, ZMTR"],
], [1.3, 5.7], size=7.5)
D.h("5.2 Example descriptions (Customer Service to finalise)", 2)
D.table(["Category", "Description the AI reads (≤500 characters)", "Short sample"], [
    ["Billing – High bill", "Customer says the water bill is higher than usual or than last year, questions the usage, suspects a leak, a meter error or an estimated read. Not a payment request.", "my bill doubled this month and nobody was home#ZBIL"],
    ["Payments – Payment arrangement", "Customer cannot pay the full balance and asks to split it, delay it or set up a plan; mentions hardship, due date or disconnection notice.", "can I pay half now and half next month#ZPAY"],
    ["Start / stop – Move-in", "Customer is moving into an address and wants water service started in their name from a date; may give lease or closing date.", "I'm moving in on the 15th please start service#ZMOV"],
    ["Metering – Leak / reading", "Customer reports a leak alert, a running meter, a meter reading problem or asks about AMI usage data.", "got a leak alert on my phone but no water running#ZMTR"],
], [1.4, 3.9, 1.7], size=7.2)
D.body("Short-sample values use Catalog ID#Category ID in the tenant; the case-type codes above stand in for the final category IDs.")
D.h("5.3 One categorisation engine at a time", 2)
D.body("The guide states that a BIE scenario with Category Level 1 can't be active together with Predictive AI Case Categorization (" + VT + " – SAP states the same rule for generative and classical case summary). NNWW design:")
for lead, t in [("Phase 2:", "BIE classes for category and case type on e-mail-to-case – needs no training data, uses AI Units."),
                ("Review after 6 months:", "compare BIE accuracy (override rate) with the Case Categorization readiness report. Switch to model ZNN_CASE_CAT_01 only if it is green and more accurate – deactivate the BIE Category Level 1 class first."),
                ("Case type:", "BIE case-type class or Case Type Determination model ZNN_CASE_TYPE_01 – test whether both may run; keep one active per channel.")]:
    D.bullet(t, lead)
D.h("5.4 Build steps", 2)
D.table(["#", "Step", "How", "Who"], [
    [1, "Activate", "AI Configuration › Generative AI › Business Information Extraction › Activate › accept Acknowledgment", "Administrator"],
    [2, "Elements", "Elements › activate Contract Account External ID › add custom element premise ID › descriptions and short samples", "Administrator"],
    [3, "Classes", "Classes › activate Category Level 1, Level 2, case type › paste descriptions (5.2) › short samples", "Administrator + Customer Service"],
    [4, "Scenario", "Scenario › create ZNN_BIE_CASE › usage context Case › attach elements and classes › Test with 20 sample e-mails (confidence %) › Save", "Administrator"],
    [5, "Deactivate competitor", "Predictive AI › Case Categorization – no active model while BIE Category Level 1 is active", "Administrator"],
    [6, "Link", "Case types ZBIL, ZPAY, ZMOV, ZACC, ZMTR › General › Features Settings › Business Information Extraction on", "Integrator"],
    [7, "Accept test", "50 real-looking e-mails: contract account found ≥95%, category level 1 correct ≥80%; manual case test for decision 12", "Customer Service"],
], [0.3, 1.1, 4.6, 1.0], size=7.4)

D.h("6. In-Line Prompting: E-mail Drafter and Text Editing", 1)
D.h("6.1 E-mail Drafter (phase 2)", 2)
D.table(["#", "Step", "How"], [
    [1, "Activate", "Generative AI › Email Drafter › Activate › accept Acknowledgment › Test Console"],
    [2, "Entities and standard prompts", "Configure › Cases (only entity) › Case Status Update email, Update the Service Level timelines, Share relevant KB articles"],
    [3, "Custom prompts", "Create Custom Prompts (+) › P01 High bill, P02 Payment arrangement, P03 Move-in, P04 Water quality, P05 Complaint, P06 Leak follow-up – ≤1,500 characters with Dynamic Values; ≤3 business roles or unassigned (AI design §6, role matrix prompt table). Tested languages: English, German, French, Spanish"],
    [4, "User flow", "Case › Email › Email Drafter › prompt › style, tone, length › Generate Draft › Apply › CSR reviews and sends"],
], [0.3, 1.6, 5.1], size=7.4)
D.h("6.2 Text Editing (phase 1)", 2)
D.table(["#", "Step", "How"], [
    [1, "Rich text editor", "SAP cases on CEC-CRM-NOT and CEC-CRM-EML for the New Rich Text Editor"],
    [2, "Activate", "Generative AI › Text Editing › Activate › accept Acknowledgment › Test Console › Save"],
    [3, "User flow", "Notes or Email › select text or whole draft › Draft with a Prompt, Enhance Writing, Adjust Length, Change Tone › Accept"],
], [0.3, 1.6, 5.1], size=7.4)

D.h("7. Conversational Prompting with Joule (phase 3)", 1)
D.table(["#", "Step", "How", "Who"], [
    [1, "Entitlement", "Confirm with SAP that SKU 8019164 (AI Units on the latest BOM) covers Joule for SCv2 (or license 8019544)", "NNWW IT"],
    [2, "Early adopter", "Sign up for SAP's Joule early-adopter programme for SCv2; after acceptance raise a case on CEC-CRM-JOU", "NNWW IT"],
    [3, "BTP onboarding", "Joule onboarding on SAP BTP as guided by SAP; the Joule switch stays disabled until it is complete", "Basis / BTP admin"],
    [4, "Enable and roles", "AI Configuration › Joule › Joule Enablement on › add allowed business roles under Self Service User Configuration – pilot CCC and SUP (guide; " + VT + ")", "Administrator"],
    [5, "Case type from content", "Create BIE scenario ZNN_BIE_JOULE (usage context Joule, class case type) and select it in the Joule settings", "Administrator"],
    [6, "Pilot", "10 CSRs for 4 weeks: case creation and record lookup by prompt; measure correct case type and time saved", "Customer Service"],
], [0.3, 1.2, 4.5, 1.0], size=7.4)

D.h("8. CX AI Toolkit and Predictive AI", 1)
D.bullet("SAP CX AI Toolkit (side-panel contextual prompts, KB article drafting, smart actions, recent-account fuzzy lookup) needs a separate licence, SSO and a supported data centre – out of scope (not on the BOM).", "CX AI Toolkit:")
D.bullet("Case Categorization, Case Type Determination and Similar Case Recommendation follow the model designs 01–03 once 3–6 months of clean case history exist (about 22,000 cases for Similar Case). Case Categorization competes with BIE categories (5.3).", "Predictive AI:")

D.h("9. Rollout and Verification", 1)
D.table(["Phase", "Configure", "Verification"], [
    ["1 – Go-live", "Field Query Properties (Enhanced Search Field Limits), Global Search filters and cards, fuzzy fields, Utilities Object Search; Text Editing; Case Summary (manual) after AI Units approval; embedded Predictive AI features as in the AI design", "CSRs find customers by name, phone, contract account, premise and meter on the first search; notes and e-mails refined in the New Rich Text Editor"],
    ["2 – 3 to 6 months", "BIE for e-mail-to-case (or Case Categorization – one); E-mail Drafter with P01–P06", "Inbound e-mails fill contract account, case type and category; CSRs apply role-scoped drafts"],
    ["3 – Optional", "Joule with BIE scenario ZNN_BIE_JOULE (after entitlement); CX AI Toolkit only if licensed", "Cases created by Joule prompt with the right case type"],
], [1.1, 3.3, 2.6], size=7.4)
D.body("Change against AI Configuration Design v1.4: E-mail Drafter and BIE move from go-live to phase 2, after prompts are approved and real NNWW contact wording is available for BIE samples – see AI design v1.5 decision 13.")

D.h("10. Decisions", 1)
D.table(["#", "Decision", "Proposal", "Owner"], [
    ["TPS-01", "Activate Enhanced Search Field Limits in the Feature Activation Hub", "Yes, before extension fields are created", "Integrator"],
    ["TPS-02", "Searchable, filterable and fuzzy fields per entity (4.2)", "As proposed; fuzzy = AI design decision 11", "Customer Service + integrator"],
    ["TPS-03", "Utilities Object Search at go-live", "Yes – meter-number calls are common for leak and read questions", "Customer Service"],
    ["TPS-04", "Categorisation engine in phase 2: BIE or Predictive AI Case Categorization", "BIE first; review after 6 months (5.3)", "Customer Service"],
    ["TPS-05", "Phase E-mail Drafter and BIE at 3–6 months instead of go-live", "Yes (AI design decision 13)", "NNWW Customer Service + IT"],
    ["TPS-06", "Joule pilot roles", "CCC and SUP, after entitlement", "Customer Service"],
], [0.7, 2.6, 2.4, 1.3], size=7.4)

D.save(OUT)
print(OUT)
