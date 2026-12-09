# -*- coding: utf-8 -*-
"""NNWW - SCv2 AI Configuration Design (Intelligent Services, Generative AI, Joule, CX AI Toolkit).

SAP facts: Solution Guide for SAP Service Cloud Version 2 (Jan 2026) ch.31 Machine Learning (pp.517–552),
ch.32 SAP CX AI Toolkit (pp.553–555), ch.19 Cases (business information extraction), ch.52 duplicate check;
Add-On for Utilities (Utilities Insights). NNWW: Bill of Materials (75 × 100 SAP AI Units), RFP volumes.

Usage: python build_nnww_scv2_ai_configuration_design.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_SCv2_AI_Configuration_Design_v1.6.docx")

GL, W2, NO = "Go-live", "Wave 2 (after data)", "Not in scope"
CF = "Confirm entitlement"
P2 = "Phase 2 (3–6 months)"
FEATURES = [
    # name, family, what, NNWW use, prerequisite / licence, decision, SAP ref
    ("Case Summary", "Generative AI", "Summarises interaction and resolution of a case", "Handover between teams; closure notes for ZHBL, ZADJ, ZCOL, ZCMP", "SAP AI Units; GenAI activation", GL, "SG 538"),
    ("E-mail Drafter", "Generative AI", "Drafts e-mail replies from a prompt with style, tone and length; standard prompts (Case Status Update, Service Level timelines, KB articles); custom prompts ≤1,500 characters with Dynamic Values; ≤3 roles per prompt, unassigned = all roles", "Replies on e-mail cases with NNWW prompts (§6)", "SAP AI Units", P2, "SG 541"),
    ("Text Editing", "Generative AI", "Refines the agent's own text in the e-mail / notes editor: Draft with a Prompt, Enhance Writing, Adjust Length, Change Tone – whole text or selection", "Clear, consistent replies and notes; agent keeps control of every send", "SAP AI Units; New Rich Text Editor enabled", GL, "SG 35.2.10"),
    ("Account Synopsis", "Generative AI", "Summarises an account for the agent; configurable aspects are business-oriented (Overall Information, Business Overview, Typical Customers …)", "Business desk (commercial accounts); limited value for residential customers – enable Overall Information only", "SAP AI Units", GL, "SG 542"),
    ("AI Duplicate Check", "Generative AI", "Duplicate detection for accounts, individual customers, contacts", "Customer creation (BPD-01); custom instructions ZNN_DC_01 (AI_09 §4.4); fallback: non-AI duplicate check with weights (AI_09 §4.6, tested in prototype)"
     , "SAP AI Units; Generative AI activation per tenant (CEC-CRM-ML); only one variant (AI or non-AI) per tenant", GL, "SG 543–545, 815"),
    ("Utilities Insights – premise billed-consumption summary", "Generative AI (utilities)", "GenAI summary of 12 cycles of billed consumption on the premise", "High-bill inquiries (ZHBL, BPD-04)", "SAP AI Units; 'Activate Utilities Insights'", GL, "SG 550; AO 34"),
    ("Business Information Extraction", "Generative AI", "Extracts elements (standard: Contract Account External ID, Product ID / Name, Serial ID; custom string case-header fields) and classes (Category Level 1–4, case type – predicted from catalog / category descriptions) from case subject / description", "E-mail cases: contract account ID and category / case type in phase 2 without training data; premise ID via a custom string field", "SAP AI Units; scenario + case-type switch", P2, "SG 376–377, 549"),
    ("PII-removal exit", "Generative AI (control)", "Removes personal data before prompts are sent", "Mandatory for all GenAI features", "Exit implementation", GL, "SG 548"),
    ("GenAI enablement exit ('Custom Processing Decision Maker')", "Generative AI (control)", "Decides per record whether GenAI may run", "Block GenAI on regulatory / legal-hold cases if required", "Exit implementation", GL, "SG 546"),
    ("Registered Product Summary", "Generative AI", "Summary of a registered product", "Registered products are out of scope", "—", NO, "SG 541"),
    ("Case Categorization", "Intelligent Service (ML)", "Predicts category (≤4 levels) for new cases; readiness report; default confidence 60", "All channels once trained on NNWW SCv2 cases", "≥1,000 categorised cases and ≥500 per category; embedded (no extra licence)", W2, "SG 517–521"),
    ("Case Type Determination", "Intelligent Service (ML)", "Predicts case type during e-mail-to-case", "Shared mailboxes feeding several case types", "Training data from SCv2 e-mail cases", W2, "SG 532"),
    ("Similar Case Recommendation", "Intelligent Service (ML)", "Top 6 similar cases in the side pane; up to 10 in the Solution Center", "Complex billing / metering cases", "1 year of data; ~22,000 cases recommended", W2, "SG 521"),
    ("NLP Classification (sentiment)", "Intelligent Service (ML)", "Sentiment (strong / weak positive, neutral, weak / strong negative) on e-mail-originated cases", "Escalation of negative e-mails to supervisors", "E-mail cases only", W2, "SG 523"),
    ("Case Topic Analyzer", "Intelligent Service (ML)", "Topic clusters across cases (English); topics labelled by the business", "Identify emerging issues (e.g., leak events, billing runs)", "~3,000 cases", W2, "SG 530"),
    ("Machine Translation", "Intelligent Service", "Translates case text", "Spanish-speaking customers (confirm need)", "Embedded", W2, "SG 525"),
    ("Profanity Check", "Intelligent Service", "Flags profanity in the agent's drafted e-mail reply (English)", "Outbound quality: popup before an agent sends a reply with profane words", "Embedded", GL, "SG 536"),
    ("Case Summarization (ML)", "Intelligent Service", "Summarises e-mail interactions (Outlook / Gmail)", "Superseded by GenAI Case Summary", "English only", NO, "SG 528"),
    ("Joule", "Assistant", "Conversational copilot in SCv2 (incl. case creation; case type via a Business Information Extraction scenario)", "Option after go-live if entitlement confirmed", "SKU 8019544 or 8019164 (8019164 = AI Units line on the latest BOM); early-adopter sign-up; SAP case CEC-CRM-JOU; BTP onboarding", CF, "SG 35.3"),
    ("Business Interaction Intelligence", "Generative AI", "Meeting briefs on appointments and visits: Pre-Meeting Brief (capabilities Transaction Object Updates, Past Interaction Insights, Account Insight, Critical Cases, Pending Recommended Actions) and Post-Meeting Brief (outcome summary, follow-ups); its sentiment feeds Account Insights › Overall Sentiment", "Business desk / key-account meetings with large business, developer and municipal customers – only if they schedule appointments in SCv2; no contact-centre use", "SAP AI Units; Generative AI activation; appointment / visit services on the role", "Phase 3 – business desk only", "Tenant: AI Configuration › Business Interaction Intelligence; SG p.367"),
    ("SAP CX AI Toolkit", "Add-on", "Smart actions and agents for accounts, contacts, cases", "Later option", "Separate licence; SSO; limited data centres", NO, "SG 553–555"),
]
CONFIG = [
    ("Request GenAI activation", "SAP incident on component CEC-CRM-ML", "All three tenants", "SG 538"),
    ("Authorise GenAI", "Role › business service mlScenarioManagementGenAIService", "Case-working roles only, per Business Role Matrix v1.14 section 5.12; whether users need this service or only the administrator is to be confirmed (matrix decision AI-D01)", "SG 538"),
    ("Enable features", "Settings › AI Configuration › Generative AI › <feature>", "Case Summary, E-mail Drafter, Text Editing, Account Synopsis, Duplicate Check (Account, Individual Customer), Business Information Extraction, Utilities Insights – step by step in section 12", "SG 35.2"),
    ("PII-removal exit", "Generative AI › exits", "Remove SSN / ID numbers, bank data, phone numbers, e-mail addresses from prompts", "SG 548"),
    ("Enablement exit", "Generative AI › Custom Processing Decision Maker", "Skip GenAI for legal-hold and regulatory-review cases (if required)", "SG 546"),
    ("Utilities Insights", "Settings (Activate Utilities Insights); adaptation 'Generate Summary' on Premise › Services", "Enabled for CSR, billing, metering", "AO 34"),
    ("Custom prompts", "E-mail Drafter › Create Custom Prompts", "Load NNWW prompt catalogue (§6); instructions ≤1,500 characters with Dynamic Values; assign ≤3 roles or leave unassigned for all roles", "SG 35.2.3"),
    ("Text Editing", "Generative AI › Text Editing (New Rich Text Editor on)", "Activate; test Enhance Writing, Adjust Length, Change Tone", "SG 35.2.10"),
    ("Joule (if confirmed)", "Settings › Joule after BTP onboarding", "Entitlement check, early-adopter sign-up, case CEC-CRM-JOU", "SG 35.3"),
    ("Business Information Extraction", "Generative AI › Business Information Extraction › Elements, Classes, Scenario (usage context Case) + case type", "Scenario for e-mail case types ZBIL, ZPAY, ZMOV, ZACC, ZMTR: Contract Account External ID, Category Level 1–2, case type", "SG 35.2.8"),
    ("Duplicate check variant", "Generative AI › Duplicate Check (disables rule-based variant)", "Individual Customer, Account, Contact; ZNN_DC_01 custom instructions; if Gen AI is not active at go-live use the non-AI check (Name 70 %/3, E-mail 100 %/5, Phone and Mobile 90 %/5, Street / House Number 80 %/2, Postal Code 100 %/2, BP ID 100 %/10) – AI_09 §4.6", "SG 544–545, 815"),
    ("Intelligent Services (wave 2)", "Settings › Machine Learning › Intelligent Service › scenario › readiness report › train › activate", "One active model per scenario; confidence threshold tuned per scenario", "SG 517–537"),
    ("Profanity check", "Intelligent Service › Profanity Check", "Agent e-mail replies (English); popup before sending", "SG 536"),
]
PROMPTS = [
    ("P01 High-bill response", "CCC, CCS, RSO", "Write a courteous reply to a customer questioning a high water bill. Explain that usage for the bill period was higher than usual, list the checks NNWW performed, suggest checking for leaks (toilets, irrigation, outside taps) and offer a follow-up. Plain language, under 180 words. Do not promise credits."),
    ("P02 Payment arrangement confirmation", "CCC, CCS, RSO", "Write a short e-mail confirming the customer's payment arrangement: number of installments, due dates and what happens if a payment is missed. Friendly, factual, under 150 words. Do not include account numbers."),
    ("P03 Move-in confirmation", "CCC, DIG", "Write a welcome e-mail confirming water service start at the new address on the agreed date, explain the first bill timing and how to set up paperless billing and online payments. Under 170 words."),
    ("P04 Water-quality acknowledgement", "CCC, SUP, FE", "Write an acknowledgement for a water-quality concern: thank the customer, confirm the case is with the Water Quality team, state the next step and a contact number. Calm, no technical conclusions, under 140 words."),
    ("P05 Complaint acknowledgement", "CCC, SUP, BCS", "Write an empathetic acknowledgement of a service complaint: restate the concern briefly, confirm it is being reviewed, give the expected response date and a contact. Do not admit fault. Under 150 words."),
    ("P06 Leak alert follow-up", "CCC, CCS, FE", "Write a helpful e-mail telling the customer that the smart meter shows continuous water use, list simple leak checks and explain how to request a visit. Under 160 words."),
]
USAGE = [
    ("Account Synopsis", "[30] % of ~9,600 monthly contacts", "≈2,900"),
    ("Case Summary", "One per closed case of selected types ([x] cases / month)", "[x]"),
    ("E-mail Drafter", "[60] % of outbound case e-mails ([x] / month)", "[x]"),
    ("Utilities Insights", "One per ZHBL case + [10] % of billing calls", "[x]"),
    ("Business Information Extraction", "One per inbound e-mail case", "[x]"),
    ("AI Duplicate Check", "One per new customer created in SCv2", "[x]"),
    ("Regenerations", "Each regeneration counts as a new transaction", "+[10–20] %"),
]
MODELS = [
    ("ZNN_PROF_01 Profanity Check", "SAP-delivered model, no NNWW training", "Profanity in the agent's reply draft", "None", "Popup before sending; no automatic action", "Go-live"),
    ("ZNN_CASE_CAT_01 Case Categorization", "Completed cases of types ZBIL, ZHBL, ZPAY, ZCOL, ZMOV, ZMTR, ZACC, ZCMP; all channels; last 6–12 months; subject and description", "Category levels 1–2", ">= 1,000 categorised cases and >= 500 per category; readiness report green", "Confidence 60 (default) as suggestion only; default-apply only if hold-out accuracy >= 85 %", "Wave 2"),
    ("ZNN_CASE_TYPE_01 Case Type Determination", "E-mail-to-case cases from the shared mailboxes", "Case type ZBIL / ZPAY / ZMOV / ZMTR / ZACC", "Readiness report green per case type", "Suggestion; agent corrections feed the next retraining", "Wave 2"),
    ("ZNN_NLP_01 NLP Classification", "Inbound e-mail cases", "Sentiment (and language)", "E-mail cases only", "Negative sentiment raises priority or routes to the supervisor queue (business rule)", "Wave 2"),
    ("ZNN_TOPIC_01 Case Topic Analyzer", "All cases, English, rolling 90 days", "Topic clusters", "About 3,000 cases", "Insight for supervisors and analysts (emerging issues such as main breaks or billing-run errors); no action on the case", "Wave 2"),
    ("ZNN_SIM_CASE_01 Similar Case Recommendation", "Completed cases with resolution notes – billing and metering types", "Top 6 similar cases (side pane)", "About 1 year and ~22,000 cases", "Shown on the case; likely the last model to start", "Wave 2 / later"),
    ("ZNN_MT_01 Machine Translation", "SAP-delivered", "English <-> Spanish case text", "Spanish need confirmed (decision 4)", "On request by the agent", "If confirmed"),
]
CAT_TREE = [
    ("Billing", "High bill; estimated read; bill copy / explanation; rate or charge question", "ZBIL, ZHBL"),
    ("Payments", "Payment arrangement; payment not posted; refund; deposit", "ZPAY, ZCOL"),
    ("Start / Stop / Transfer", "Move-in; move-out; transfer; landlord / owner", "ZMOV"),
    ("Metering", "Leak / continuous use; meter read problem; meter access; meter damage", "ZMTR"),
    ("Account", "Customer data change; paperless / communication preferences; account access", "ZACC"),
    ("Water quality and service", "Taste / odour; discoloured water; pressure; no water", "ZMTR (field), service order"),
    ("Complaint", "Service complaint; billing complaint; staff conduct", "ZCMP"),
]
MODEL_LIFECYCLE = [
    ("Owner.", "Customer Service owns the category tree and the go / no-go per model; the administrator trains and activates (decision 7)."),
    ("Suggest before apply.", "Every model starts as a suggestion; switching to default-apply needs the hold-out accuracy target and Customer Service sign-off."),
    ("Monitor.", "Monthly accuracy and override rate per model; override rate above [25] % triggers a review."),
    ("Retrain.", "Quarterly, and whenever categories or case types change; the new model is trained and checked inactive, then swapped in (one active model per scenario)."),
    ("Test tenant first.", "Models are trained per tenant and are not moved by Change Project; train in test with copied data where allowed, then repeat in production."),
]
GOV = [
    ("Human in the loop", "Agents review every AI-generated text before it is saved or sent; no automatic sending of AI drafts"),
    ("Transparency", "Internal notes mark AI-generated summaries; customer e-mails are agent-approved communications"),
    ("Data protection", "PII-removal exit on all prompts; NNWW data is not used to train SAP models; no card data exists in SCv2"),
    ("Prompt management", "Customer Service owns the prompt catalogue; changes reviewed by Communications and Legal; version-controlled"),
    ("Quality monitoring", "Monthly sample review of summaries and drafts; ML accuracy and override rates tracked per scenario"),
    ("Cost control", "AI Unit consumption monitored monthly against the SCv2 share of the 50 AI Units (latest BOM); features throttled by role if needed"),
    ("Model lifecycle", "ML models retrained quarterly or when categories change; one active model per scenario"),
    ("Regulatory cases", "GenAI can be switched off per record via the enablement exit for legal-hold / regulatory-review cases"),
]
KPI = [
    ("Average handle time on e-mail cases", "−[x] % after E-mail Drafter"),
    ("After-call work time", "−[x] % after Case Summary / Account Synopsis"),
    ("Duplicate customers created", "< [x] per month"),
    ("Categorisation accuracy (wave 2)", "≥ [85] % on hold-out set before auto-apply; below → suggestion only"),
    ("AI draft acceptance rate", "≥ [70] % used with minor edits"),
    ("AI Unit consumption", "Within budget each month"),
]

D = BrandedDoc("Newport News Waterworks  |  SCv2 AI Configuration Design", "v1.6  |  8 December 2026")
D.title("AI Configuration Design", "SAP Service Cloud V2 generative AI and intelligent services for the NNWW front office (companion document SDD-06)",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 AI Configuration Design v1.6"],
    ["Version history", "v1.0 (26 Sep 2026): feature catalogue, rollout, configuration, prompts, usage model, governance. v1.1 (8 Dec 2026): AI Units corrected to the latest Bill of Materials (50; was 75); tenant check of the AI Configuration menu (Predictive AI, Generative AI Settings, CX AI Toolkit, Joule); new section 4A Predictive AI model specifications (seven models, category tree, readiness gates, thresholds, lifecycle); AI services per business role (Business Role Matrix v1.14, section 5.12); decisions 6–9. v1.2 (8 Dec 2026): checked against Solution Guide ch. 35 – Similar Case Recommendation returns the top six (Solution Center up to ten), Profanity Check checks agent reply drafts (not inbound e-mails), sentiment values and topic labelling added; per-model build documents and the Predictive AI Architecture and Build Guide in folder 'AI Model Designs'. v1.3 (8 Dec 2026): Text Editing added (go-live); E-mail Drafter standard prompts, custom prompts up to 1,500 characters with Dynamic Values, unassigned prompts available to all roles; Business Information Extraction classes for category levels 1–4 and case type (go-live alternative to the wave-2 models) and standard field Contract Account External ID; Case Summary manual / automatic and transcript sources; Joule moved from out of scope to 'confirm entitlement' (SAP lists SKU 8019164, the AI Units line on the latest BOM); new section 12 step-by-step tenant configuration guide. v1.4 (8 Dec 2026): new section 13 'Where CSRs Type' – every text-input point (global search, case creation, e-mails and notes, customer creation, Joule) with the AI available, what can be configured and where, and the limits; guide step K Global Search and fuzzy search; decisions 11–12 (fuzzy-search fields, Business Information Extraction on manually created cases). v1.5 (8 Dec 2026): aligned with the Text Prompting and Search Design v1.0 (folder AI Model Designs) – E-mail Drafter and Business Information Extraction moved to phase 2 (3–6 months after go-live, decision 13); BIE Category Level 1 and Predictive AI Case Categorization one at a time; Field Query Properties limits and Enhanced Search Field Limits; Search for Utilities Objects (meter, point of delivery, installation); New Rich Text Editor via CEC-CRM-NOT / CEC-CRM-EML; Joule enablement and allowed roles. v1.6 (8 Dec 2026): AI-Assisted Master Data Creation Design v1.0 (AI_09) and demo-tenant prototype ZNN_DC_01 – no standard model creates master data from a prompt; AI Duplicate Check with NNWW custom instructions at go-live, non-AI duplicate check as fallback with tested weights and CSR confidence bands, BIE on move-in cases extracts identifiers only, custom Joule skill for prompt-to-record in phase 3; Generative AI must be activated per tenant (accepting the AI Acknowledgement is not enough); decisions 14–16. Business Interaction Intelligence (meeting briefs on appointments and visits) added as a phase-3 option for the business desk only – step L, decision 17."],
    ["Basis", "SAP SCv2 Solution Guide ch.31–32 (Machine Learning, CX AI Toolkit), Add-On for Utilities (Utilities Insights); Bill of Materials (SAP AI Units: 50 on the latest BOM, line 8019164; 75 × 100 capacity units on the December 2025 BOM); BPD Catalogue v1.3 (BPD-03 chapter CS-06, process 1.7); Security and Roles Design v1.0"],
], [1.5, 5.5], size=8.5)

D.h("1. Principles", 1)
for lead, txt in [
    ("Assist, don't decide.", "AI suggests, summarises and drafts; agents approve every output."),
    ("Standard first.", "Only SAP-delivered SCv2 AI features; no custom models."),
    ("Protect personal data.", "PII-removal exit on every prompt; NNWW data is not used to train SAP models."),
    ("Earn the data.", "ML features that need training data start once SCv2 has enough NNWW cases – migrated CRM history is imported as interactions, not cases, so it does not train case models."),
    ("Measure value and cost.", "Each feature has a KPI and its AI Unit usage is monitored."),
]:
    D.bullet(txt, lead)

D.h("2. Licensing and Consumption Model", 1)
for txt in [
    "Intelligent Services (classic ML) are embedded in SCv2 and need no additional licence; one active model per scenario (SG 537).",
    "Generative AI needs SAP AI Units. The latest Bill of Materials has 50 AI Units (line 8019164) – about 5,000 capacity units a year if bought in blocks of 100, down from 7,500 (75 × 100) on the December 2025 BOM; units are pooled across SAP products and expire after 12 months – confirm the block size with SAP. One transaction = one account synopsis, one e-mail draft or one case summary; every regeneration is a new transaction; tested languages English, German, French, Spanish (SG 538).",
    "Joule: SAP lists SKUs 8019544 or 8019164 – 8019164 is the AI Units line on NNWW's latest BOM, so Joule may already be covered; it still needs the early-adopter sign-up, an SAP case on CEC-CRM-JOU and BTP onboarding – confirm with the SAP account team. SAP CX AI Toolkit is a separate licence – out of scope. Both menu entries are visible in the tenant (Settings > AI Configuration), which does not mean they are licensed – confirm entitlement with SAP before any configuration.",
    "Tenant status (8 Dec 2026): Predictive AI shows no models (Active 0 / Inactive 0) for any of the eight scenarios – Case Categorization, Case Summarization, Case Topic Analyzer, Case Type Determination, Machine Translation, NLP Classification, Profanity Check, Similar Case Recommendation.",
    "The AI Unit capacity may also be used by S/4 AI scenarios – agree an SCv2 allocation.",
]:
    D.bullet(txt)

D.h("3. Feature Catalogue and Decisions", 1)
D.table(["Feature", "Family", "What it does", "NNWW use", "Prerequisite", "Decision", "Ref"], [list(f) for f in FEATURES],
        [1.2, 0.85, 1.35, 1.45, 1.1, 0.6, 0.45], size=6.5, bold_col=5, bold_vals=("Go-live",))

D.h("4. Rollout Plan", 1)
D.table(["Wave", "Timing", "Features", "Entry condition"], [
    ["Wave 1", "Go-live", ", ".join(f[0].split(" –")[0] for f in FEATURES if f[5] == GL), "GenAI activated; PII exit tested; prompts approved; agents trained"],
    ["Phase 2", "3–6 months after go-live", ", ".join(f[0] for f in FEATURES if f[5] == P2), "Prompts approved by Communications and Legal; real NNWW contact wording for BIE descriptions and samples; AI Unit consumption of wave 1 known (decision 13)"],
    ["Wave 2", "About 6 months after go-live", ", ".join(f[0] for f in FEATURES if f[5] == W2), "Readiness report green: ≥1,000 categorised cases and ≥500 per category; stable catalog"],
    ["Later option", "Post-hypercare", "Joule (if entitlement confirmed); Business Interaction Intelligence for the business desk (decision 17); SAP CX AI Toolkit", "Entitlement, onboarding and business case"],
], [0.8, 1.2, 3.4, 1.6], size=7.4)
D.body("Categories with fewer than 500 cases are merged or excluded from the model; until the readiness report is green, agents categorise manually. Similar Case Recommendation needs about a year of data and around 22,000 cases, so it may start later than the other wave-2 features.")

D.h("4A. Predictive AI Model Specifications", 1)
D.body("Build steps per model are in the separate model design documents and the Predictive AI Architecture and Build Guide (folder AI Model Designs). One model per Predictive AI scenario (Settings > AI Configuration > Predictive AI > scenario > Add model > readiness report > train > activate). Only one model per scenario can be active. Migrated CRM history arrives as interactions, not cases, so no model can be trained at go-live: the readiness gates below are met from NNWW cases created in SCv2. Names follow ZNN_<scenario>_<nn>.")
D.table(["Model", "Training data", "Predicts", "Readiness gate", "Threshold and behaviour", "Wave"], [list(m) for m in MODELS],
        [1.15, 1.75, 0.9, 1.15, 1.45, 0.6], size=6.6)
D.h("Proposed category tree for ZNN_CASE_CAT_01", 2)
D.body("Two levels for the first model; level 3 only after a year of data. At about 9,600 contacts a month only the 8–12 largest categories are expected to pass the 500-case gate in the first six months; the others are merged into '<level 1> – other' or excluded from training. Final tree agreed in the case workshop.")
D.table(["Level 1", "Level 2 (examples)", "Main case types"], [list(c) for c in CAT_TREE], [1.4, 4.0, 1.6], size=7.6)
D.h("Model lifecycle", 2)
for lead, txt in MODEL_LIFECYCLE:
    D.bullet(txt, lead)

D.h("5. Configuration Steps", 1)
D.table(["#", "Activity", "Where", "NNWW setting", "Ref"], [[i + 1, *c] for i, c in enumerate(CONFIG)], [0.3, 1.4, 2.0, 2.7, 0.6], size=7.2)

D.h("6. E-mail Drafter Prompt Catalogue", 1)
D.body("Custom prompt instructions are limited to 1,500 characters and may use Dynamic Values (case fields) as placeholders; a prompt can be assigned to up to 3 business roles, and a prompt with no role assigned is available to all business roles (SG 35.2.3). SAP also delivers three standard prompts: Case Status Update email, Update the Service Level timelines, Share relevant KB articles. Roles are the business role codes of the Business Role Matrix v1.14 (section 5.12: CCC agent, CCS CCC super user, SUP supervisor, RSO, DIG digital support, FE field engineering, BCS business desk super user). Drafts are always reviewed by the agent before sending.")
D.table(["Prompt", "Roles", "Prompt text"], [list(p) for p in PROMPTS], [1.3, 1.2, 4.5], size=7.4)
for p in PROMPTS:
    assert len(p[2]) <= 1500, p[0]

D.h("7. AI Unit Usage Model", 1)
D.body("Monthly GenAI transaction estimate, to be converted to capacity units with SAP's consumption rate for SCv2 GenAI and validated in the first months of production.")
D.table(["Feature", "Driver", "Transactions / month"], [list(u) for u in USAGE], [1.8, 3.6, 1.6], size=7.8)

D.h("8. Governance", 1)
D.table(["Topic", "Rule"], [list(g) for g in GOV], [1.6, 5.4], size=7.8)

D.h("9. Testing", 1)
for txt in [
    "PII exit: prompts with SSN, bank and phone data show the data removed in the request log.",
    "Summaries and drafts: evaluation set of [50] real-looking cases per feature; reviewed by Customer Service for accuracy and tone.",
    "Duplicate check: test cases DC-01 to DC-06 (AI_09 §4.5); demo prototype ZNN_DC_01 on the non-AI check: typo name + same phone 54, other person same phone and address 66 (false positive – CSR decision needed), address only 31, + same e-mail 48, new person same street 17. Repeat with Gen AI custom instructions once activated.",
    "Wave 2 ML: accuracy on a hold-out set before switching from suggestion to default; override rate monitored.",
    "Regenerate limits and AI Unit metering visible in SAP usage reporting.",
]:
    D.bullet(txt)

D.h("10. KPIs", 1)
D.table(["KPI", "Target"], [list(k) for k in KPI], [3.5, 3.5], size=8)

D.h("11. Open Decisions", 1)
D.table(["#", "Decision", "Owner"], [
    ["1", "AI Unit allocation between SCv2 and S/4 AI scenarios", "NNWW IT + SAP account team"],
    ["2", "Approval of the prompt catalogue and AI use in customer e-mails", "NNWW Customer Service, Communications, Legal"],
    ["3", "Business Information Extraction: contract account is a standard field; premise ID needs a custom string case-header field – confirm the field and whether to use BIE classes for category / case type in phase 2 (before or instead of the wave-2 models)", "Integrator + NNWW Customer Service"],
    ["4", "Spanish-language support needs (machine translation, GenAI language coverage)", "NNWW Customer Service"],
    ["5", "Joule: confirm with SAP that SKU 8019164 (AI Units on the latest BOM) covers it; decide early-adopter sign-up after go-live. CX AI Toolkit stays out of scope", "NNWW IT + SAP account team"],
    ["6", "AI Units: block size of the 50 units on the latest BOM and the SCv2 share", "NNWW IT + SAP account team"],
    ["7", "Model owner and category tree sign-off (Customer Service or CCC BI super user)", "NNWW Customer Service"],
    ["8", "Which models may default-apply (category, case type) and which stay suggestions", "NNWW Customer Service"],
    ["9", "E-mail Drafter prompts: restrict to ≤3 roles or leave unassigned (all roles) – Business Role Matrix 5.12, AI-D04", "NNWW Customer Service + integrator"],
    ["10", "Case Summary update mode (manual or automatic) and sources (phone-call transcripts from Zoom, chat, notes)", "NNWW Customer Service"],
    ["11", "Fuzzy search: which up to 5 fields per entity (Account, Individual Customer, Contact) – proposal: last name, first name, street, city, phone (section 13, step K)", "NNWW Customer Service + integrator"],
    ["12", "Business Information Extraction on manually created cases: SAP documents it for e-mail-to-case; test in the test tenant whether it also fills fields when a CSR types a case; if not, manual cases rely on Case Categorization (wave 2) or Joule", "Integrator"],
    ["13", "Phasing: E-mail Drafter and Business Information Extraction 3–6 months after go-live (Text Prompting and Search Design) instead of at go-live – proposal: yes; go-live keeps search, Utilities Object Search, Text Editing, Case Summary (manual), AI Duplicate Check, Account Synopsis, Utilities Insights", "NNWW Customer Service + IT"],
    ["14", "Duplicate check flavour at go-live: Generative AI with ZNN_DC_01 custom instructions if AI Units and Gen AI activation (CEC-CRM-ML) are in place; otherwise the non-AI check with the tested weights (AI_09 MDC-01)", "NNWW Customer Service + IT"],
    ["15", "CSR confidence bands for duplicate results: ≥40 compare and decide, 15–40 same address – confirm with the caller, <15 ignore; re-calibrate in the NNWW test tenant (confidence is unbounded)", "NNWW Customer Service"],
    ["17", "Business Interaction Intelligence (meeting briefs on appointments and visits): out of scope at go-live; phase-3 option for the business desk (BCS, BCA, BCM) only if they schedule appointments in SCv2; no contact-centre roles (step L)", "NNWW Customer Service (business desk) + IT"],
    ["16", "Prompt-to-record creation of customers: no standard SCv2 feature; custom Joule Studio skill ZNN_JS_CREATE_CUSTOMER as a phase-3 pilot after Joule entitlement, privacy review and the system-of-record decision for residential business partners (AI_09 MDC-05, MDC-06). Business Documents are not used for people (SAP personal-data statement)", "NNWW IT + Privacy"],
], [0.3, 4.9, 1.8], size=8)
D.h("12. Tenant Configuration Guide (Step by Step)", 1)
D.body("Exact steps from the SAP Solution Guide ch. 35.2–35.3 with the NNWW settings; search, extraction and prompting in more depth in the Text Prompting and Search Design v1.0 (folder AI Model Designs). Do them in the test tenant first, test each feature in its Test Console, then repeat in production. Every activation asks you to accept an Acknowledgment; an Activation Log button appears once a capability is active.")
GUIDE = [
    ("A. Prerequisites", [
        ("Confirm AI Units", "AI Units on the BOM (line 8019164) – generative AI is available only with a valid AI Units licence", "NNWW IT"),
        ("Request activation", "Raise an SAP case on component CEC-CRM-ML stating the valid AI Units licence – per tenant (test, production)", "Administrator"),
        ("Assign the service", "Add business service sap.crm.service.mlScenarioManagementGenAIService and its app to the administrator role (SAP: 'assign … to your role'); test whether business users need it too (role matrix AI-D01)", "Administrator"),
        ("Rich text editor", "New Rich Text Editor has restricted availability – raise SAP cases on CEC-CRM-NOT (Notes) and CEC-CRM-EML (Emails); prerequisite for Text Editing", "Administrator"),
    ]),
    ("B. Data-protection exits (before any feature goes live)", [
        ("Communication system", "Communication system with outbound authentication to the Integration Suite endpoint that holds the logic (inbound not needed)", "Integrator"),
        ("PII removal", "Communication configuration copied from template 'Custom Code Extensions for Generative AI Scenarios' (category All HTTP Data) › outbound 'Generative AI: Custom Processing Personally Identifiable Information' › arrangement Active. Request {text, scenarioName}; response {text with tags, piiDataValueMappingDictionary [{identifier, value}]} – replace SSN, bank, phone, e-mail with tags", "Integrator"),
        ("Enablement (optional)", "Same template › outbound 'Generative AI: Custom Processing Decision Maker'. Request {scenarioName, id, objectTypeCode 2886 = case}; response {isAllowed: true/false} – false for legal-hold / regulatory cases. If the endpoint is unavailable the scenario is allowed", "Integrator"),
    ]),
    ("C. Case Summary", [
        ("Activate", "System Settings › All Settings › AI Configuration › Generative AI › Case Summary › Activate Case Summary › accept Acknowledgment", "Administrator"),
        ("Deactivate classic", "Case Summarization under Predictive AI must not be active at the same time", "Administrator"),
        ("Test", "Test Console with a case ID", "Administrator"),
        ("Automation", "Case Summary Automation › Update Case Summary on › Manual (users click Generate / Regenerate) or Automatic (every interaction) – NNWW proposal: Manual first (controls AI Units)", "Administrator"),
        ("Interaction sources", "Interaction: Email Interaction and Description by default; add Phone Call Transcript Summary (Zoom), Chat Transcript Summary, External Case Notes if used", "Administrator"),
        ("Resolution sources", "Resolution: add Internal Case Notes for the resolution summary of completed / closed cases", "Administrator"),
        ("Optional enrichments", "Sentiment graph needs NLP Classification (model ZNN_NLP_01); Products / Key Dates need a Business Information Extraction scenario", "Administrator"),
    ]),
    ("D. E-mail Drafter", [
        ("Activate", "Generative AI › Email Drafter › Activate Email Drafter › accept Acknowledgment", "Administrator"),
        ("Entities", "Configure › enable Cases (only entity supported)", "Administrator"),
        ("Standard prompts", "Available Prompts › enable Case Status Update email, Update the Service Level timelines, Share relevant KB articles", "Administrator"),
        ("Custom prompts", "Create Custom Prompts icon › name, business roles (≤3; none = all roles), instructions ≤1,500 characters with Dynamic Values › load P01–P06 (§6)", "Administrator"),
        ("Test and save", "Test Console › Save", "Administrator"),
        ("User flow", "Case › Email › Email Drafter › prompt › style, tone, length › Generate Draft › Apply › agent reviews and sends", "Agents"),
    ]),
    ("E. Text Editing", [
        ("Activate", "Generative AI › Text Editing › Activate Text Editing › accept Acknowledgment", "Administrator"),
        ("Test", "Test Console › enter text › choose a function › Run › check Response Text › Save", "Administrator"),
        ("User flow", "Case › Email › Text Editing › Draft with a Prompt, or Enhance Writing / Adjust Length / Change Tone on the draft or a selection › Accept", "Agents"),
    ]),
    ("F. Utilities Insights", [
        ("Activate", "Generative AI › Utilities Insights › Activate Utilities Insights (Premise Billed Consumption Summary) › accept Acknowledgment › Save", "Administrator"),
        ("Check data", "Premise › Billed Consumption Details shows 12 cycles from S/4 (Utilities add-on integration)", "Integrator"),
    ]),
    ("G. Account Synopsis", [
        ("Activate", "Generative AI › Account Synopsis › Activate Account Synopsis › accept Acknowledgment", "Administrator"),
        ("Aspects", "Configure › enable Overall Information (others are business-oriented – Business Overview, Typical Customers, Current Challenges, Competitive Landscape, Culture and Background, Business Strategies – business desk only if useful) › Save", "Administrator"),
        ("Where seen", "Accounts › account › Account Insights tab › Account Synopsis", "Agents"),
    ]),
    ("H. Business Information Extraction", [
        ("Activate", "Generative AI › Business Information Extraction › Activate › accept Acknowledgment", "Administrator"),
        ("Elements", "Elements › activate standard element Contract Account External ID (also Product / Serial if used) › at least one Short Sample; custom element for premise ID with the technical name of a string case-header extension field", "Administrator"),
        ("Classes", "Classes › activate Category Level 1, Category Level 2 and the standard class case type › maintain detailed catalog and category descriptions (≤500 characters – primary source for the prediction) › optional short samples ≤150 characters, value Catalog ID#Category ID", "Administrator + Customer Service"),
        ("Scenario", "Scenario › create › usage context Case › select elements and classes › Test with sample e-mail text (shows confidence %) › Save", "Administrator"),
        ("Link to case types", "Case type › General › Features Settings › Business Information Extraction switch (ZBIL, ZPAY, ZMOV, ZACC, ZMTR)", "Integrator"),
        ("One engine", "Keep no Predictive AI Case Categorization model active while the BIE Category Level 1 class is active (Text Prompting and Search Design 5.3 – verify in tenant)", "Administrator"),
    ]),
    ("I. AI Duplicate Check", [
        ("Prerequisite", "Generative AI activated for the tenant (SAP case CEC-CRM-ML with the AI Units licence) and the Gen AI service on the administrator role; the info icon next to Activate shows the AI Acknowledgement – accept it. In the demo tenant the switch stayed disabled after accepting because Gen AI was not activated (AI_09 §9)", "Administrator"),
        ("Activate per object", "Generative AI › Duplicate Check › Account / Individual Customer (/ Contact) › Activate (only one variant per tenant – the non-AI duplicate check must be off)", "Administrator"),
        ("Fields", "Configure › fields e.g. Name, Street, Postal Code, E-mail, phone; extension fields must be filterable in Field Query Properties", "Administrator"),
        ("Custom instructions", "ZNN_DC_01 text from AI_09 §4.4: same person when last name plus phone, e-mail or full service address match; ignore case, unit prefixes and street abbreviations; first-name variants; different first name, phone and e-mail at one address = separate customers; different BP ID = different customer unless name, phone and address match", "Administrator"),
        ("Test", "Test Console › enter an Account / Customer ID › duplicates with confidence score; then DC-01 to DC-06 in the create form", "Administrator"),
        ("Fallback (non-AI)", "All Settings › Duplicate Check › Check Configuration › Individual Customers › Activate › Minimum Match % and Weightage per field (AI_09 §4.6) › Save. Runtime: the check runs on Save; with candidates the form shows Duplicate Check Results and nothing is created; after a change, Check for Duplicates must run again before Save", "Administrator"),
    ]),
    ("J. Joule (only after entitlement is confirmed)", [
        ("Entitlement", "Confirm with SAP that SKU 8019164 (AI Units) covers Joule for SCv2", "NNWW IT"),
        ("Early adopter", "Sign up for SAP's Joule early-adopter programme for Service Cloud V2; after acceptance raise a case on CEC-CRM-JOU", "NNWW IT + administrator"),
        ("Onboarding", "BTP configuration as guided by the SAP programme team; Joule is enabled only after BTP onboarding", "Basis / BTP admin"),
        ("Enable and roles", "AI Configuration › Joule › Joule Enablement › allowed business roles under Self Service User Configuration – pilot CCC and SUP (verify in tenant)", "Administrator"),
        ("Case creation", "Select a Business Information Extraction scenario (usage context Joule, class case type) so Joule determines the case type from the content", "Administrator"),
    ]),
    ("L. Business Interaction Intelligence (phase 3, business desk only – decision 17)", [
        ("Prerequisites", "Generative AI activated (CEC-CRM-ML); AI Units; business desk roles have the appointment / visit services (sap.crm.service.appointmentService, sap.crm.service.visitService and their UI apps)", "Administrator"),
        ("Pre-Meeting Brief", "AI Configuration › Business Interaction Intelligence › tab Appointments (then Visits) › Pre-Meeting Brief › Activate › Capabilities: enable Critical Cases, Past Interaction Insights, Account Insight; keep Transaction Object Updates and Pending Recommended Actions off until reviewed › Save", "Administrator"),
        ("Post-Meeting Brief", "Post-Meeting Brief › Activate only after the pilot confirms account managers record meeting notes in SCv2", "Administrator"),
        ("Go-live state", "Pre-Meeting and Post-Meeting Brief inactive at go-live; the demo tenant has Pre-Meeting Brief active with Critical Cases enabled – do not carry this into the NNWW tenants", "Administrator"),
        ("Pilot", "3–5 business desk users for 4 weeks; measure preparation time and AI Unit use per brief", "Customer Service (business desk)"),
    ]),
    ("K. Global Search and fuzzy search (keyword search – no AI, no AI Units)", [
        ("Search bar", "System Settings › All Settings › Search Admin Settings › Display on Hover (optional) › Save", "Administrator"),
        ("Advanced-search filters", "All Settings › Filter Configuration › select the entity › Add field › Save – e.g. contract account, premise address, meter serial (extension fields) on Individual Customer and Case", "Administrator"),
        ("Result cards", "Search › Refine By Entity (one entity) › User Menu › Start Adaptation › Edit icon › fields 1–4 = header, 5–12 = details (e.g. contract account and premise on Individual Customer) › Save › exit adaptation. New fields are indexed once; they show empty until indexing finishes", "Administrator"),
        ("Field Query Properties", "Extensibility › Extensibility Administration › Field Query Properties › Searchable / Filterable / Sortable per field; Show Limits. Default: 10 searchable and 50 sortable / filterable standard fields per entity, 10 search-relevant extension fields per entity (row-wise). Activate Enhanced Search Field Limits in the Feature Activation Hub (30 searchable / 100 search-relevant per service). Identifiers as STRING fields – NUMBER / INTEGER can't be searchable", "Administrator"),
        ("Fuzzy search", "Extensibility Administration › mark up to 5 fields per entity as fuzzy searchable – Account, Individual Customer, Contact (Case not yet supported) – decision 11", "Administrator"),
        ("Utilities objects", "Meter serial, point of delivery, installation: Search for Utilities Objects – service Get Utilities Object IDs, iFlow of the same name, SOAMANAGER binding isu_c4c_v2_object_search, mashup work center (Text Prompting and Search Design 4.6)", "Integrator + Basis"),
        ("Train users", "Wildcards (*main*), exact phrase in \"quotes\", words combined with AND; fuzzy search allows 1 typo for 3–5 characters and 2 for 6+, and the first two characters must be right", "Trainer"),
    ]),
]
for title, rows in GUIDE:
    D.h(title, 2)
    D.table(["#", "Step", "How (exact path / setting)", "Who"], [[i + 1, *r] for i, r in enumerate(rows)], [0.3, 1.3, 4.4, 1.0], size=7.3)
D.body("Phase-2 alternative for categorisation: the Business Information Extraction classes (H) predict category levels and case type from the catalog descriptions without training data and consume AI Units; the wave-2 Predictive AI models (section 4A) need SCv2 case history but no AI Units. Recommended: BIE classes in phase 2 (3–6 months after go-live, decision 13) for e-mail cases; BIE Category Level 1 and Predictive AI Case Categorization can't be active together, so switch to the model only if its readiness report is green and it is more accurate (decision 3; Text Prompting and Search Design 5.3).")
D.h("13. Where CSRs Type: Text Input and AI", 1)
D.body("There is no model to train or tune for typed prompts: SAP hosts the large language model behind SCv2 generative AI, and the tenant cannot choose it, change its parameters or set a general system prompt. What NNWW controls is which feature is active at each place a CSR types, and three kinds of text the AI reads: custom prompts (E-mail Drafter, Text Editing), Business Information Extraction descriptions and short samples, and AI Duplicate Check custom instructions. All AI settings are under System Settings › All Settings › AI Configuration unless another path is given.")
D.table(["Where the CSR types", "AI available", "What NNWW configures (where)", "NNWW setting", "Wave"], [
    ["Global search bar – find a customer, premise, case", "None – keyword, wildcard and fuzzy search. Natural-language search ('open high-bill cases for Smith') only through Joule", "Field Query Properties (Enhanced Search Field Limits); Search Admin Settings; Filter Configuration for Individual Customers, Accounts, Cases, Contract Accounts, Premises; result cards; fuzzy fields (step K)", "Contract account and premise searchable; fuzzy on name, street, city, phone (decision 11)", "Go-live"],
    ["Meter serial, point of delivery, installation", "None – Search for Utilities Objects (S/4 IS-U finder)", "Get Utilities Object IDs service, iFlow, SOAMANAGER isu_c4c_v2_object_search, mashup work center (step K)", "Work center for case-working roles", "Go-live"],
    ["New case – subject and description", "Business Information Extraction fills contract account ID, case type, category levels and custom header fields; Case Categorization suggests a category for all channels", "BIE scenario, usage context Case, with element and class descriptions and samples (step H) + switch on the case type (General › Features Settings); Predictive AI model ZNN_CASE_CAT_01", "Descriptions of each category ≤500 characters written by Customer Service; ZBIL, ZPAY, ZMOV, ZACC, ZMTR; BIE Category Level 1 and Case Categorization never active together", "BIE phase 2 (e-mail cases; manual cases to test – decision 12); model only if it beats BIE"],
    ["Incoming e-mail becoming a case", "Case Type Determination; BIE; sentiment; translation", "Predictive AI models ZNN_CASE_TYPE_01, ZNN_NLP_01; e-mail channel switch 'Case Type Determination From AI'", "Section 4A thresholds", "Go-live / wave 2"],
    ["E-mail reply", "E-mail Drafter (prompts) and Text Editing", "Custom prompts P01–P06 ≤1,500 characters with Dynamic Values, ≤3 roles or unassigned (step D); Text Editing switch (step E)", "Prompt catalogue (section 6)", "Phase 2"],
    ["Case notes", "Text Editing – Enhance Writing, Adjust Length, Change Tone, Draft with a Prompt", "Text Editing switch + New Rich Text Editor (step E)", "Same prompt catalogue", "Go-live"],
    ["New customer or contact", "AI Duplicate Check (non-AI check as fallback). No standard feature creates the record from a typed prompt – custom Joule skill in phase 3 (decision 16)", "Fields and custom instructions ZNN_DC_01 (step I); search before create with fuzzy fields (step K)", "AI_09 Master Data Creation Design; CSR confidence bands (decision 15)", "Go-live / phase 3"],
    ["Anywhere – questions, search, case creation in conversation", "Joule", "Entitlement, early adopter, CEC-CRM-JOU, BTP onboarding; BIE scenario usage context Joule for case type (step J)", "Confirm SKU 8019164 (decision 5)", "After entitlement"],
], [1.25, 1.55, 1.85, 1.45, 0.9], size=7.0)
D.h("What cannot be configured", 2)
for t in ["Choice of large language model, temperature or other model parameters – SAP-managed.",
          "A general system prompt; free-text instructions exist only as custom prompts, BIE descriptions and short samples, and duplicate-check custom instructions.",
          "Natural-language search in Global Search – only Joule interprets questions.",
          "Custom AI skills beyond SAP's standard features – these are built in Joule Studio on BTP (custom-agent layer, Architecture and Build Guide v1.1, section 11)."]:
    D.bullet(t)
D.h("How the text the AI reads is governed", 2)
D.table(["Text", "Owner", "Approval", "Change control"], [
    ["Custom prompts P01–P06", "NNWW Customer Service", "Communications and Legal (decision 2)", "Versioned in the prompt catalogue; administrator loads"],
    ["BIE category and catalog descriptions, short samples", "NNWW Customer Service (model owner, decision 7)", "Customer Service lead", "Re-test in the BIE Test Console after each change"],
    ["Duplicate-check custom instructions", "CCS data steward (role matrix AI-D05)", "Customer Service lead", "Re-test in the Test Console"],
], [1.9, 1.7, 1.6, 1.8], size=7.5)

D.save(OUT)
print(OUT)
