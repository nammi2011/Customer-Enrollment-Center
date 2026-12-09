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
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "NNWW_SCv2_AI_Configuration_Design_v1.2.docx")

GL, W2, NO = "Go-live", "Wave 2 (after data)", "Not in scope"
FEATURES = [
    # name, family, what, NNWW use, prerequisite / licence, decision, SAP ref
    ("Case Summary", "Generative AI", "Summarises interaction and resolution of a case", "Handover between teams; closure notes for ZHBL, ZADJ, ZCOL, ZCMP", "SAP AI Units; GenAI activation", GL, "SG 538"),
    ("E-mail Drafter", "Generative AI", "Drafts e-mail replies; custom prompts ≤500 characters, ≤3 roles per prompt", "Replies on e-mail cases with NNWW prompts (§6)", "SAP AI Units", GL, "SG 541"),
    ("Account Synopsis", "Generative AI", "Summarises an account for the agent", "Call preparation for repeat callers and complaints", "SAP AI Units", GL, "SG 542"),
    ("AI Duplicate Check", "Generative AI", "Duplicate detection for accounts, individual customers, contacts", "Customer creation (BPD-01)", "SAP AI Units; replaces rule-based duplicate check (only one variant per tenant)", GL, "SG 543–545, 815"),
    ("Utilities Insights – premise billed-consumption summary", "Generative AI (utilities)", "GenAI summary of 12 cycles of billed consumption on the premise", "High-bill inquiries (ZHBL, BPD-04)", "SAP AI Units; 'Activate Utilities Insights'", GL, "SG 550; AO 34"),
    ("Business Information Extraction", "Generative AI", "Extracts entity IDs from case subject / description (e-mail to case) into case fields", "E-mail cases: category level 1 and supported IDs; verify support for NNWW extension fields (contract account, premise)", "SAP AI Units; scenario + case-type switch", GL, "SG 376–377, 549"),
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
    ("Joule", "Assistant", "Conversational copilot in SCv2", "Later option", "BTP onboarding, Joule SKU, early-adopter programme (CEC-CRM-JOU)", NO, "SG 551"),
    ("SAP CX AI Toolkit", "Add-on", "Smart actions and agents for accounts, contacts, cases", "Later option", "Separate licence; SSO; limited data centres", NO, "SG 553–555"),
]
CONFIG = [
    ("Request GenAI activation", "SAP incident on component CEC-CRM-ML", "All three tenants", "SG 538"),
    ("Authorise GenAI", "Role › business service mlScenarioManagementGenAIService", "Case-working roles only, per Business Role Matrix v1.10 section 5.12; whether users need this service or only the administrator is to be confirmed (matrix decision AI-D01)", "SG 538"),
    ("Enable features", "Settings › Machine Learning › Generative AI › <feature>", "Case Summary, E-mail Drafter, Account Synopsis, Duplicate Check (Account, Individual Customer), Business Information Extraction", "SG 538–549"),
    ("PII-removal exit", "Generative AI › exits", "Remove SSN / ID numbers, bank data, phone numbers, e-mail addresses from prompts", "SG 548"),
    ("Enablement exit", "Generative AI › Custom Processing Decision Maker", "Skip GenAI for legal-hold and regulatory-review cases (if required)", "SG 546"),
    ("Utilities Insights", "Settings (Activate Utilities Insights); adaptation 'Generate Summary' on Premise › Services", "Enabled for CSR, billing, metering", "AO 34"),
    ("Custom prompts", "E-mail Drafter › prompts", "Load NNWW prompt catalogue (§6); assign to roles (≤3 roles per prompt)", "SG 541"),
    ("Business Information Extraction", "Machine Learning › Generative AI › Business Information Extraction (scenario) + case type › Features Settings", "Scenario for e-mail case types ZBIL, ZPAY, ZMOV, ZACC, ZMTR", "SG 376–377"),
    ("Duplicate check variant", "Generative AI › Duplicate Check (disables rule-based variant)", "Account and Individual Customer; match threshold tuned in test", "SG 544–545, 815"),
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

D = BrandedDoc("Newport News Waterworks  |  SCv2 AI Configuration Design", "v1.2  |  8 December 2026")
D.title("AI Configuration Design", "SAP Service Cloud V2 generative AI and intelligent services for the NNWW front office (companion document SDD-06)",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 AI Configuration Design v1.2"],
    ["Version history", "v1.0 (26 Sep 2026): feature catalogue, rollout, configuration, prompts, usage model, governance. v1.1 (8 Dec 2026): AI Units corrected to the latest Bill of Materials (50; was 75); tenant check of the AI Configuration menu (Predictive AI, Generative AI Settings, CX AI Toolkit, Joule); new section 4A Predictive AI model specifications (seven models, category tree, readiness gates, thresholds, lifecycle); AI services per business role (Business Role Matrix v1.10, section 5.12); decisions 6–9. v1.2 (8 Dec 2026): checked against Solution Guide ch. 35 – Similar Case Recommendation returns the top six (Solution Center up to ten), Profanity Check checks agent reply drafts (not inbound e-mails), sentiment values and topic labelling added; per-model build documents and the Predictive AI Architecture and Build Guide in folder 'AI Model Designs'."],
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
    "Joule requires BTP onboarding, a Joule SKU and SAP's early-adopter programme; SAP CX AI Toolkit is a separate licence – both out of scope. Both menu entries are visible in the tenant (Settings > AI Configuration), which does not mean they are licensed – confirm entitlement with SAP before any configuration.",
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
    ["Wave 2", "About 6 months after go-live", ", ".join(f[0] for f in FEATURES if f[5] == W2), "Readiness report green: ≥1,000 categorised cases and ≥500 per category; stable catalog"],
    ["Later option", "Post-hypercare", "Joule; SAP CX AI Toolkit", "Business case and licences"],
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
D.body("Custom prompts are limited to 500 characters and up to 3 roles each (SG 541). Roles are the business role codes of the Business Role Matrix v1.10 (section 5.12: CCC agent, CCS CCC super user, SUP supervisor, RSO, DIG digital support, FE field engineering, BCS business desk super user). Drafts are always reviewed by the agent before sending.")
D.table(["Prompt", "Roles", "Prompt text"], [list(p) for p in PROMPTS], [1.3, 1.2, 4.5], size=7.4)
for p in PROMPTS:
    assert len(p[2]) <= 500, p[0]

D.h("7. AI Unit Usage Model", 1)
D.body("Monthly GenAI transaction estimate, to be converted to capacity units with SAP's consumption rate for SCv2 GenAI and validated in the first months of production.")
D.table(["Feature", "Driver", "Transactions / month"], [list(u) for u in USAGE], [1.8, 3.6, 1.6], size=7.8)

D.h("8. Governance", 1)
D.table(["Topic", "Rule"], [list(g) for g in GOV], [1.6, 5.4], size=7.8)

D.h("9. Testing", 1)
for txt in [
    "PII exit: prompts with SSN, bank and phone data show the data removed in the request log.",
    "Summaries and drafts: evaluation set of [50] real-looking cases per feature; reviewed by Customer Service for accuracy and tone.",
    "Duplicate check: known duplicate pairs detected; threshold tuned to limit false positives.",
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
    ["3", "Whether Business Information Extraction can fill NNWW extension fields (contract account, premise) or only standard fields", "Integrator with SAP"],
    ["4", "Spanish-language support needs (machine translation, GenAI language coverage)", "NNWW Customer Service"],
    ["5", "Joule / CX AI Toolkit as a post-hypercare option; confirm entitlement (menus visible in the tenant)", "NNWW IT + SAP account team"],
    ["6", "AI Units: block size of the 50 units on the latest BOM and the SCv2 share", "NNWW IT + SAP account team"],
    ["7", "Model owner and category tree sign-off (Customer Service or CCC BI super user)", "NNWW Customer Service"],
    ["8", "Which models may default-apply (category, case type) and which stay suggestions", "NNWW Customer Service"],
    ["9", "E-mail Drafter prompts can be assigned to at most 3 business roles each – which roles get which prompts (Business Role Matrix 5.12)", "NNWW Customer Service + integrator"],
], [0.3, 4.9, 1.8], size=8)
D.save(OUT)
print(OUT)
