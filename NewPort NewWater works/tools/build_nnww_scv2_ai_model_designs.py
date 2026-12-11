# -*- coding: utf-8 -*-
"""NNWW - SCv2 Predictive AI: architecture document + one design document per model.

Sources (facts):
  SG   = Solution Guide for SAP Service Cloud Version 2, chapter 35 'AI Configuration' (pp. 669-691; 35.1 Predictive AI).
  ISLM = SAP S/4HANA 2025 'Intelligent Scenario Lifecycle Management' (help.sap.com extract, Oct 2025).
  NNWW = AI Configuration Design v1.5, Business Role Matrix v1.13 (5.12), Solution Design, latest Bill of Materials.
Everything marked 'proposal' is an NNWW design proposal for the workshops, not an SAP fact.

Usage: python build_nnww_scv2_ai_model_designs.py
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
from docx.shared import Pt, RGBColor
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTDIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "AI Model Designs")
FIG = os.path.join(OUTDIR, "figures")
os.makedirs(FIG, exist_ok=True)
VER, DATE = "v1.1", "8 December 2026"
ARCH_VER = VER
HDR = "Newport News Waterworks  |  SCv2 Predictive AI"

C = {"scv2": "#DCEFE3", "sap": "#E3ECF7", "s4": "#FCEBD7", "btp": "#EFE3F5", "user": "#F2F2F2", "no": "#FFFFFF"}
EDGE = {"scv2": "#1B8A4C", "sap": "#2F5F9E", "s4": "#C26A00", "btp": "#7A3E9D", "user": "#666666", "no": "#999999"}


# ------------------------------------------------------------------ helpers
def code(D, text):
    for line in text.strip("\n").split("\n"):
        p = D.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
        r = p.add_run(line if line else " "); r.font.name = "Consolas"; r.font.size = Pt(7.2)
        r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    D.doc.add_paragraph().paragraph_format.space_after = Pt(2)


def steps(D, rows, size=7.4, widths=(0.35, 1.6, 4.0, 1.05)):
    D.table(["#", "Step", "How (exact path / setting)", "Who / ref."], [[i + 1, *r] for i, r in enumerate(rows)], list(widths), size=size)


def box(ax, x, y, w, h, title, sub, kind, fs=7.6, tfs=8.4, dashed=False):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.08",
                                fc=C[kind], ec=EDGE[kind], lw=1.4, ls="--" if dashed else "-"))
    ax.text(x + w / 2, y + h - 0.12, title, ha="center", va="top", fontsize=tfs, weight="bold", color="#222222")
    if sub:
        ax.text(x + w / 2, y + h - 0.42, sub, ha="center", va="top", fontsize=fs, color="#333333", linespacing=1.25)


def arrow(ax, x1, y1, x2, y2, label="", color="#444444", fs=6.8, dy=0.08, ls="-"):
    ax.annotate("", xy=(x2, y2), xytext=(x1, y1), arrowprops=dict(arrowstyle="-|>", color=color, lw=1.2, ls=ls))
    if label:
        ax.text((x1 + x2) / 2, (y1 + y2) / 2 + dy, label, ha="center", va="bottom", fontsize=fs, color=color)


def fig_architecture(path):
    fig, ax = plt.subplots(figsize=(13, 6.6)); ax.set_xlim(0, 13); ax.set_ylim(0.9, 7.5); ax.axis("off")
    # channels
    box(ax, 0.2, 5.5, 2.3, 1.6, "Channels", "Shared e-mail inboxes\nZoom voice (agent-created cases)\nSEW portal requests\nChat / messaging", "user", fs=7.2)
    # SCv2 tenant
    ax.add_patch(FancyBboxPatch((2.9, 2.55), 6.0, 4.85, boxstyle="round,pad=0.02,rounding_size=0.1", fc="#F7FBF8", ec=EDGE["scv2"], lw=1.6))
    ax.text(5.9, 7.27, "SAP Service Cloud V2 tenant (test / production) – Predictive AI is embedded, no extra licence", ha="center", fontsize=8.3, weight="bold", color=EDGE["scv2"])
    box(ax, 3.1, 5.35, 2.7, 1.65, "Case creation", "E-mail-to-case (determination rules)\nManual / Zoom / portal cases\nSubject, case type, description", "scv2", fs=7.0)
    box(ax, 6.0, 5.35, 2.7, 1.65, "Inference (real time)", "Case Type Determination\nCase Categorization (bottom-up)\nNLP sentiment · Similar cases\nTopic assignment", "scv2", fs=7.0)
    box(ax, 3.1, 2.75, 2.7, 2.35, "AI Configuration (admin)", "Readiness report\nCreate · Train · Test console\nActivate · Settings (Enable,\nconfidence) · Performance tab\nCategory mapping (catalog change)", "scv2", fs=7.0)
    box(ax, 6.0, 2.75, 2.7, 2.35, "Agent / supervisor UI", "Category + case type pre-filled\nSimilar Cases side pane (top 6)\nSentiment on e-mail cases\nTopic Analyzer (trends)\nTranslation popup · profanity popup", "scv2", fs=7.0)
    # SAP ML
    box(ax, 9.3, 5.0, 3.5, 2.3, "SAP machine-learning service", "Training runs outside the tenant\n(SAP-managed; SG 35.1.10)\nOne active model per scenario\nModels learn from that tenant's\ncases of the last 12 months", "sap", fs=7.2)
    # BTP
    box(ax, 9.3, 2.75, 3.5, 1.7, "SAP BTP Integration Suite", "Optional ML exits for categorization:\ntraining-data selection,\ninference eligibility (HTTP endpoints)", "btp", fs=7.0)
    # S4
    box(ax, 2.9, 1.0, 6.0, 1.3, "SAP S/4HANA Cloud Private Edition (utilities)", "Business partner, contract account, premise, billing, FI-CA via the Utilities add-on\nService orders, moves, payment arrangements (follow-up of categorized cases)\nISLM + HANA PAL / APL available for S/4-side models (option, not used for case models)", "s4", fs=7.2)
    box(ax, 9.3, 1.0, 3.5, 1.3, "Not in the BOM", "SAP AI Core / Generative AI Hub\nruntime (needed for side-by-side\nISLM or custom LLM models)", "no", fs=7.0, dashed=True)
    box(ax, 0.2, 3.3, 2.3, 1.8, "Users", "Agents (CCC, DIG, RSO)\nSupervisors (SUP, CCS)\nBusiness desk (BCS…)\nAdministrator (AI config)", "user", fs=7.0)
    arrow(ax, 2.5, 6.4, 3.1, 6.2, "")
    arrow(ax, 5.8, 6.2, 6.0, 6.2)
    arrow(ax, 8.7, 6.6, 9.3, 6.6, "prediction API", fs=6.5)
    arrow(ax, 8.7, 5.6, 9.3, 5.6, "train: 12 months", fs=6.5)
    arrow(ax, 7.35, 5.35, 7.35, 5.1)
    arrow(ax, 9.3, 3.6, 8.7, 3.6, "exits", fs=6.5, dy=0.06)
    arrow(ax, 5.9, 2.55, 5.9, 2.3, "")
    ax.text(6.05, 2.36, "Utilities add-on: S/4 data on the case; follow-up orders", fontsize=6.5, color="#C26A00")
    arrow(ax, 2.5, 4.2, 3.1, 4.2)
    fig.tight_layout(); fig.savefig(path, dpi=170); plt.close(fig)


def fig_lifecycle(path):
    fig, ax = plt.subplots(figsize=(13, 2.4)); ax.set_xlim(0, 13); ax.set_ylim(0, 2.4); ax.axis("off")
    st = [("1 Prepare", "catalog, case types,\ndata-quality rules"), ("2 Readiness", "readiness report\n(monthly)"), ("3 Create", "model + data\nselection"),
          ("4 Train", "status chain until\nTraining Completed"), ("5 Test", "test console,\nautomation off"), ("6 Activate", "one active model\nper scenario"),
          ("7 Enable", "automation switch,\nconfidence level"), ("8 Monitor", "Performance tab,\noverride rate"), ("9 Retrain", "quarterly or on\ncatalog change")]
    w = 1.32
    for i, (t, s) in enumerate(st):
        x = 0.15 + i * 1.43
        box(ax, x, 0.95, w, 1.3, t, s, "scv2" if i < 8 else "sap", fs=6.9, tfs=8.0)
        if i < len(st) - 1:
            arrow(ax, x + w, 1.6, x + 1.43, 1.6)
    ax.annotate("", xy=(0.8, 0.9), xytext=(12.3, 0.9), arrowprops=dict(arrowstyle="-|>", color="#2F5F9E", lw=1.1, connectionstyle="arc3,rad=-0.06"))
    ax.text(6.5, 0.05, "Catalog change → download / edit / upload category mapping → retrain (SG 35.1.1.2 step 8)", ha="center", fontsize=7, color="#2F5F9E")
    fig.tight_layout(); fig.savefig(path, dpi=170); plt.close(fig)


def fig_model(m, path):
    fl = m["flow"]
    n = len(fl)
    fig, ax = plt.subplots(figsize=(13, 2.3)); ax.set_xlim(0, 13); ax.set_ylim(0, 2.3); ax.axis("off")
    w = (12.6 - (n - 1) * 0.35) / n
    for i, (t, s, k) in enumerate(fl):
        x = 0.2 + i * (w + 0.35)
        box(ax, x, 0.75, w, 1.4, t, s, k, fs=6.9, tfs=8.0)
        if i < n - 1:
            arrow(ax, x + w, 1.45, x + w + 0.35, 1.45)
    ax.text(6.5, 0.3, m["flow_note"], ha="center", fontsize=7.2, color="#2F5F9E")
    fig.tight_layout(); fig.savefig(path, dpi=170); plt.close(fig)


def fig_layers(path):
    fig, ax = plt.subplots(figsize=(10, 6.4)); ax.set_xlim(0, 10); ax.set_ylim(0, 6.4); ax.axis("off")
    rows = [("4  Custom agents (Joule Studio / Agent Builder + CAP tool service on BTP)", "Customer Service Agent (SCv2 desktop)\nBPEM Resolution Analyst → Billing, Meter Reading, Finance (FI-CA)", "btp", "BTP EA credits\n– confirm"),
            ("3  Joule (SAP assistant)", "Copilot in SCv2; case creation with BIE case type;\nhosting route for the custom agents", "sap", "SKU 8019164\non BOM – confirm"),
            ("2  SCv2 generative AI (AI Units)", "Case Summary · E-mail Drafter · Text Editing · Account Synopsis\nUtilities Insights · Business Information Extraction · Duplicate Check", "scv2", "Go-live"),
            ("1  SCv2 Predictive AI (embedded, no licence)", "Profanity Check · Case Type · Categorization · Sentiment\nTopic Analyzer · Similar Cases · Translation", "scv2", "Go-live /\nwave 2")]
    for i, (t, sub, k, st) in enumerate(rows):
        y = 4.9 - i * 1.55
        box(ax, 0.1, y, 7.7, 1.35, t, sub, k, fs=9.0, tfs=10.0)
        box(ax, 7.95, y, 1.95, 1.35, "Status", st, "user", fs=9.0, tfs=9.5)
    fig.tight_layout(); fig.savefig(path, dpi=170); plt.close(fig)

# ------------------------------------------------------------------ common SAP facts (SG 35.1)
STATUS_LONG = ("Created → Training in Preparation → Data Extraction is Pending → Data Extraction is in Progress → Data Preprocessing is Pending → "
               "Data Preprocessing is in Progress → Training Triggered → Training is Pending → Training in Progress → Training Completed (or Training Failed) → Active / Inactive. "
               "If extraction fails the status is Data Extraction Failed. Refresh with the refresh icon.")
CASE_TYPES = "ZBIL billing, ZHBL high bill, ZPAY payments, ZCOL collections, ZMOV start/stop/transfer, ZMTR metering, ZACC account, ZCMP complaint"

# ISLM generic build (S/4HANA) – used by every model document as reference
ISLM_PLATFORM = [
    ("HANA libraries", "Install the Application Function Library with PAL (AFL revision = HANA revision) and, for APL scenarios, the HANA Automated Predictive Library (version per SAP Note 2631182). Assign AFL__SYS_AFL_AFLPAL_EXECUTE (or …_WITH_GRANT_OPTION) and sap.pa.apl.base.roles::APL_EXECUTE to the ABAP technical user.", "Basis / SAP ECS"),
    ("OData services", "Distributed gateway only: /IWFND/MAINT_SERVICE – add ISLM_IS_SRV (Intelligent Scenarios), ISLM_REPOSITORY_SRV (Intelligent Scenario Management), APJ_JOB_MANAGEMENT_SRV and APL_LOG_MANAGEMENT_SRV (training schedules). Skip for embedded gateway.", "Basis"),
    ("bgRFC queue", "SBGRFCCONF: supervisor destination BGRFC_SUPERVISOR (user BGRFC_SUPER); inbound destination ISLM_QBGRFC_INBOUND_DEST with queue prefix ISLM_; scheduler for the inbound destination.", "Basis"),
    ("Technical jobs", "SJOBREPO: SAP_ISLM_SCHEDULER, SAP_ISLM_PROCESSOR, SAP_ISLM_SYNC_SCHEDULER, SAP_ISLM_INFERENCE_DOWNLOAD, SAP_ISLM_INFERENCE_RES_CLEANUP (SAP_SYSTEM or DDIC must exist in clients 000 and business client).", "Basis"),
    ("Back-end roles", "PFCG: catalogs SAP_BASIS_BC_ISM_ISC (Intelligent Scenarios) and SAP_BASIS_BC_ISM_ISO (Intelligent Scenario Management); authorization objects S_ISM_PS, S_ISM_MC, S_ISM_MDL, S_ISM_MVER, S_ISM_DEPL, S_ISM_INFE, S_ISM_INFR, S_ISM_OP, S_DEVELOP (CLAS, INTS, INTM, DDLS, VIEW for the scenario objects), S_SERVICE for the OData services, S_BATCH_JOB / S_PROGNAM R_ISLM_SCHEDULE_PLND_TRAINING for scheduled training.", "Security"),
    ("Front-end roles", "PFCG on the front-end server: catalogs SAP_BASIS_BC_ISM_ISC, SAP_BASIS_BC_ISM_ISO and group SAP_BASIS_BCG_ISM_ISO; template SAP_BR_ANALYTICS_SPECIALIST contains both apps. Add tiles Intelligent Scenarios, Intelligent Scenario Management, Monitor Planned Task Jobs.", "Security"),
]
ISLM_BUILD = [
    ("Use case and data", "Confirm the business question, target field and the S/4 tables / released CDS views that hold the data; check volume and label quality with a data scientist.", "Business + data scientist"),
    ("CDS views", "ADT: create a training CDS view (history with known outcome) and an apply CDS view (records to predict) with identical structure and keys; cast decimals to double where PAL needs it; add access control (@AccessControl.authorizationCheck: #CHECK).", "ABAP developer"),
    ("Choose library", "APL (no code: Gradient Boosting classification / Robust Regression, chosen in the app) or PAL (custom AMDP class; full algorithm control).", "Data scientist"),
    ("AMDP class (PAL only)", "Class Z…CL inheriting CL_HEMI_MODEL_MGMT_UCL_BASE, interface IF_HEMI_MODEL_MANAGEMENT; methods get_amdp_class_name, get_meta_data (parameters, defaults, training / apply data set, target field, apply key filter fields), training (PAL missing values → partition → unified classification → scoring, returns model, variable importance, confusion matrix, metrics), predict_with_model_version, if_hemi_procedure~get_procedure_parameters.", "ABAP developer"),
    ("Validate", "Run the SQL logic first, then an ABAP report that calls TRAINING and PREDICT_WITH_MODEL_VERSION before handing the class to ISLM (ISLM copies the class code; later changes are not picked up).", "ABAP developer"),
    ("Create scenario", "Fiori 'Intelligent Scenarios' › Create › Embedded › name, description, type Classification (needed for metrics), package › Add Model (APL: training / apply dataset, target, keys, output Decision / Probability / Score; PAL: class name).", "Scenario owner"),
    ("Publish", "Publish (transport request for non-local packages). ISLM generates the CDS view, CDS table function, AMDP class and the ABAP Apply Views (plain, key parameters, string parameter).", "Scenario owner"),
    ("Train", "Fiori 'Intelligent Scenario Management' › scenario › model › Train (check Dataset Record Count, add training filters) › status Scheduled → Training → Trained / Training Failed.", "Business administrator"),
    ("Evaluate and activate", "Model version report: Predictive Power, Prediction Confidence, confusion matrix, variable importance › Activate the version.", "Business administrator"),
    ("Consume", "Read predictions from the generated ABAP Apply View in a Fiori app, CDS-based report, BRFplus rule or job; batch inference for larger volumes.", "ABAP developer"),
    ("Schedule and transport", "Schedule retraining (planned task); move the published scenario with CTS; train and activate again in each system.", "Basis + administrator"),
]


# ------------------------------------------------------------------ models
MODELS = [
 dict(
  id="ZNN_CASE_CAT_01", ver="v1.2", date="11 December 2026", note12="development reference restated on the master list (move order-type rule = D1, Development Register v1.0)", slug="01_Case_Categorization", title="Case Categorization", sg="SG 35.1.1 (pp. 669–674), 35.1.8 (pp. 687–689)",
  wave="Wave 2 – about 6 months after go-live, when the readiness report is green",
  purpose="Predict the case category (levels 1–2) from subject, case type and description so that cases arrive pre-categorised, are routed to the right team and agents spend less time on wrap-up.",
  outcome=[("Auto-categorised cases", "≥ [60] % of new e-mail cases with level 1 pre-filled"), ("Accuracy level 1 / level 2", "≥ [85] % / ≥ [75] % on the Performance tab before automation is enabled"), ("Override rate", "< [25] % per month"), ("Wrap-up time", "−[x] seconds per case")],
  path="System Settings › All Settings › AI Configuration › Predictive AI › Case Categorization",
  languages="Chinese, English, French, German, Japanese, Portuguese, Russian, Spanish, Dutch, Italian (SG 35.1.1) – covers English and Spanish.",
  prereq=["Data volume: at least 1,000 categorised cases plus 500 instances of each category or subcategory value (SG 35.1.1).",
          "Data quality: subject, case type, description and the correct category on every case.",
          "Readiness report must be run before the first model; it reads approximately the last 12 months of cases.",
          "Up to four category levels; NNWW uses two in the first model (proposal).",
          "Extension fields cannot be used as model input (SG 35.1.10 FAQ)."],
  nnww=["Migrated CRM history arrives as interactions, not cases – the model learns only from cases created in SCv2.",
        "At ~9,600 contacts a month only the 8–12 largest categories are expected to reach 500 cases in six months; the readiness example in SG 35.1.1.1 shows that a model covering 33 % of categories can still automate 80 % of cases.",
        "Category on case close must be mandatory (custom logic / field attribute) from go-live, otherwise the training data never becomes usable.",
        f"Training scope (proposal): case types {CASE_TYPES}.",
        "Go-live alternative (AI Configuration Design v1.5, §12H): Business Information Extraction classes Category Level 1–2 predict the category from catalog / category descriptions without training data (consumes AI Units). Use them for e-mail cases in phase 2 (3–6 months after go-live) and compare with this model when its readiness report is green; BIE Category Level 1 and this model can't be active together (Text Prompting and Search Design 5.3)."],
  build=[
    ("Agree the category tree", "Two levels, 7 level-1 nodes (Billing, Payments, Start/Stop/Transfer, Metering, Account, Water quality and service, Complaint) – AI Configuration Design §4A", "Customer Service"),
    ("Configure the service category catalog", "Service category catalog in SCv2 with the agreed IDs; assign to the case types", "Integrator"),
    ("Make category mandatory on close", "Field attribute / custom logic validation on status Completed", "Integrator"),
    ("Create query lists for data selection", "Cases UI › query list 'NNWW – AI training – categorisation' (case types above, status Completed, last 12 months); the training dataset dropdown lists these queries", "Integrator"),
    ("Run the readiness report", f"{'Case Categorization'} page › Readiness Report (top right) › status Ready / Data improvements required / Requirements not fulfilled; check minimum vs recommended per factor", "Administrator, monthly"),
    ("Create the model", "Create icon › name ZNN_CASE_CAT_01 › category levels 1–2", "Administrator"),
    ("Data selection criteria", "Expand Data Selection Criteria › Training Data Selection = the NNWW query › Inference Eligibility Check = same case types (must be functionally compatible with the training data)", "Administrator"),
    ("Switch on data selection", "Custom Processing Communication Configuration › activate Training Data Selection and Inference Eligibility Check (UI-based). Only one method may be active: UI-based or code-based exit (step 8a)", "Administrator"),
    ("(Optional) code-based exit", "Instead of UI-based selection: communication system to the BTP endpoint; communication configuration copied from 'Custom Code Extensions for ML Scenarios' (Machine Learning: Custom Processing for Setting Training Data Selection Criteria / for Inference Eligibility Check); set arrangement Active – see §6", "Integrator"),
    ("Save and train", f"Save (status Created) › Actions › Train. Status chain: {STATUS_LONG}", "Administrator"),
    ("Test", "Test console: model › Input = subject + case type + description (≤1,000 characters) or upload a file (Case ID, Description) › Test", "Customer Service + administrator"),
    ("Activate with automation off", "Activate icon › Settings tab › Enable = No – the model can be tested but does not categorise productive cases", "Administrator"),
    ("Check performance", "Performance tab › Training: accuracy, F1, confusion matrix per level (models created after 9 Apr 2026)", "Customer Service"),
    ("Enable automation", "Settings › Enable = Yes › confidence slider (default 60; NNWW start 70 – proposal) › deselect categories with poor F1 (new categories cannot be added here)", "Administrator after sign-off"),
    ("Monitor", "Performance › Inference (cases created after 9 Apr 2026) and comparison by case ID; monthly override review", "Customer Service"),
    ("Catalog change", "Download Mapping (or Prepare Mapping) › edit › upload › Save › Train again", "Administrator"),
  ],
  view="Prediction runs at case creation for all channels (manual, e-mail, chat, messaging); predictions appear only for cases created after activation. Multi-level prediction is bottom-up: with threshold 70 and level confidences 90 / 80 / 65, levels 1 and 2 are filled (SG 35.1.1.5).",
  s4=[("Follow-up in S/4", "Categories that lead to field work keep the existing case → S/4 service-order integration (Solution Design §8); the category is passed so S/4 BRFplus can determine the order type (D1 pattern)", "Integrator"),
      ("BTP exit endpoint (optional)", "Integration Suite iFlow with two HTTPS endpoints: training selection returns e.g. [{\"entity\":\"sap.crm.caseservice.entity.case\",\"filter\":\"adminData/createdOn ge <date>\"}]; eligibility returns {\"eligible\":true|false} (exclude ZCMP legal and internal cases)", "Integrator"),
      ("No S/4 build for the model", "Training data is SCv2 case text; S/4 holds no case subject / description", "—")],
  islm=dict(verdict="Not recommended", why="S/4 holds no case text; you would have to replicate SCv2 case subject and description into a custom S/4 table, convert free text into numeric features before PAL can classify it, and write predictions back to SCv2 by API – duplicating a standard SCv2 feature against the clean-core principle (RFP Att. A §2).",
            train="ZI_NN_CASE_CAT_TRAIN on custom table ZNN_CASE_TXT (case ID, case type, channel, text features, CATEGORY_L1)", apply="ZI_NN_CASE_CAT_APPLY (open cases without category)", target="CATEGORY_L1 (multinomial classification)", algo="PAL unified classification (RDT / hybrid gradient boosting) on derived text features, or LLM classification via an ISLM Generative AI scenario (needs Generative AI Hub – not in the BOM)",
            extra="Feeding job: SCv2 case API → Integration Suite → S/4 table; write-back: S/4 apply view → Integration Suite → SCv2 case PATCH (category)."),
  tests=[("CAT-01", "Readiness report green for the selected categories", "Status 'Ready to use machine learning'"), ("CAT-02", "Test console with 50 real-looking descriptions per level-1 node", "≥ 85 % correct at level 1"),
         ("CAT-03", "Activate with Enable = No; create a case", "No category filled"), ("CAT-04", "Enable = Yes, confidence 70; e-mail case 'my bill is twice as high as last month'", "Billing › High bill filled"),
         ("CAT-05", "Case of a type outside the eligibility check", "No prediction"), ("CAT-06", "Add a category, upload mapping, retrain", "Model retrained, new mapping visible")],
  ops=["Readiness report monthly from go-live until the first model; then quarterly.", "Performance tab review monthly with Customer Service; override rate > [25] % triggers a catalog or threshold review.",
       "Retrain quarterly and after every catalog change; create the new model, test it with automation off, then swap the active model (one active model per scenario)."],
  risks=[("Too few cases per category", "Two levels only; merge small categories into '<level 1> – other'; exclude them from the training selection"), ("Agents pick wrong categories (poor labels)", "Mandatory category on close; supervisor sampling; short catalog with clear definitions"),
         ("Wrong auto-category misroutes a case", "Start with suggestion-only threshold, raise automation per level after sign-off")],
  decisions=["Category tree (two levels) and owner.", "Confidence threshold to switch automation on per level.", "UI-based or code-based data selection (exit only if case-type filters are not enough)."],
  flow=[("Case created", "e-mail, manual,\nZoom or portal case", "user"), ("Eligibility check", "UI condition or\nBTP exit (optional)", "btp"), ("Prediction", "SAP ML service\nlevels 1–2 with\nconfidence", "sap"),
        ("Threshold", "bottom-up fill if ≥\nconfidence (70)", "scv2"), ("Case routed", "team / queue from\ncategory; agent can\noverride", "scv2"), ("Follow-up", "S/4 service order\nfor field categories", "s4")],
  flow_note="Training: query list of completed cases (12 months) → readiness report → Train → test console → activate (automation off) → enable",
 ),
 dict(
  id="ZNN_CASE_TYPE_01", slug="02_Case_Type_Determination", title="Case Type Determination", sg="SG 35.1.7 (pp. 685–687)",
  wave="Wave 2 – once each e-mail case type has 500 cases",
  purpose="Determine the case type when an e-mail from a shared inbox is converted into a case, so that the right process, SLA and page layout apply from the start instead of a generic type that agents change by hand.",
  outcome=[("E-mail cases with correct type at creation", "≥ [90] %"), ("Manual case-type changes", "−[x] % against go-live baseline")],
  path="System Settings › All Settings › AI Configuration › Predictive AI › Case Type Determination",
  languages="Chinese, English, French, German, Japanese, Portuguese, Russian, Spanish (SG 35.1.7).",
  prereq=["Data volume: at least 1,000 cases with case types assigned plus 500 instances of each case type.", "Data quality: subject, description and case type.",
          "Works during e-mail-to-case conversion only; requires the switch 'Case Type Determination From AI' in the e-mail channel determination rules."],
  nnww=["Applies to the shared inboxes (billing, payments, start/stop, general customer service – to be confirmed) where today one default case type is used.",
        "Candidate types: ZBIL, ZPAY, ZMOV, ZMTR, ZACC; complaints (ZCMP) stay rule-based (keywords / inbox) – proposal.",
        "Until the model is live, the e-mail channel keeps rule-based determination by inbox address.",
        "Go-live alternative: a Business Information Extraction scenario with the standard class case type (AI Configuration Design v1.5, §12H) – no training data, consumes AI Units."],
  build=[
    ("Confirm inboxes and rules", "E-mail channel configuration: inbox → default case type; keep as fallback", "Customer Service + integrator"),
    ("Ensure correct case types on cases", "Agents correct the type before closing; supervisor sampling", "Supervisors"),
    ("Create the model", "Create icon › Create Model popup › name ZNN_CASE_TYPE_01", "Administrator"),
    ("Confidence level", "Settings › turn on Confidence Level › select value (NNWW start 70 – proposal) › Save", "Administrator"),
    ("Train", "Save and Train (or save and train later) › status Created → Training in Progress → Training Completed / Training Failed › refresh icon", "Administrator"),
    ("Test", "Test console › Input = subject + description › Test", "Customer Service"),
    ("Activate", "Activate icon", "Administrator"),
    ("Switch on in the channel", "E-mail channel › Determination Rules › enable 'Case Type Determination From AI' for each NNWW inbox", "Integrator"),
    ("Monitor", "Weekly sample of AI-typed cases; manual type changes report", "Supervisors"),
  ],
  view="The determined case type is put on the case during e-mail-to-case conversion, before the case is created.",
  s4=[("None for training", "Model uses SCv2 e-mail and case data only", "—"), ("Downstream", "Case type drives the S/4-integrated processes (moves, payment arrangements) – no S/4 change", "—")],
  islm=dict(verdict="Not feasible", why="Case types are an SCv2 concept and e-mail-to-case runs in SCv2 before any S/4 object exists; an S/4 model could not influence case creation.",
            train="—", apply="—", target="—", algo="—", extra="Use the SCv2 model; S/4 is not in the path."),
  tests=[("TYP-01", "Model trained, test console with 20 e-mails per type", "≥ 90 % correct"), ("TYP-02", "Switch off in channel, send e-mail", "Default type from inbox rule"),
         ("TYP-03", "Switch on, send move-out e-mail to the general inbox", "Case type ZMOV"), ("TYP-04", "Low-confidence e-mail", "Fallback type from rule")],
  ops=["Retrain when case types are added or inboxes change.", "Keep the inbox rules as fallback for low confidence."],
  risks=[("Wrong type starts the wrong process", "Confidence threshold; agents can change the type; layouts tolerate change before first action")],
  decisions=["Which inboxes use AI determination.", "Confidence value."],
  flow=[("E-mail received", "shared inbox", "user"), ("E-mail to case", "determination rules;\nAI switch on", "scv2"), ("Prediction", "SAP ML service:\ncase type +\nconfidence", "sap"),
        ("Case created", "with determined type\n(or inbox default)", "scv2"), ("Process", "SLA, layout, routing\nfor the type", "scv2")],
  flow_note="Training: cases with correct case types (1,000 + 500 per type) → Save and Train → test → activate → enable in e-mail channel",
 ),
 dict(
  id="ZNN_SIM_CASE_01", slug="03_Similar_Case_Recommendation", title="Similar Case Recommendation", sg="SG 35.1.2 (pp. 674–676)",
  wave="Wave 2 / later – needs a representative history of resolved cases",
  purpose="Show agents the most similar past cases, with their resolution, while they work a new case – especially complex billing and metering questions.",
  outcome=[("Cases where a similar case was opened", "≥ [30] % of billing / metering cases"), ("Handle time on those cases", "−[x] %")],
  path="System Settings › All Settings › AI Configuration › Predictive AI › Similar Case Recommendation",
  languages="Dutch, English, Finnish, French, German, Greek, Italian, Polish, Slovak, Spanish (SG 35.1.2).",
  prereq=["Categorised cases with meaningful subject and description; the model learns the semantic relationship of words (sentence level, not keywords).",
          "During training only a representative sample of cases per active case type is indexed – older cases may not appear as recommendations."],
  nnww=["Value depends on good resolution notes – make a resolution note mandatory on close for ZBIL, ZHBL, ZMTR (proposal).",
        "Start after about a year of SCv2 cases (AI Configuration Design: ~22,000 cases) – planning assumption, not an SAP minimum.",
        "Case Summary (GenAI) shows on hover over a similar case if it exists – combine with the GenAI rollout."],
  build=[
    ("Resolution notes", "Mandatory resolution note / reason on close for the target case types", "Integrator"),
    ("Create the model", "Create icon › name ZNN_SIM_CASE_01", "Administrator"),
    ("Train", f"Save and Train (or Actions › Train later). Status chain: {STATUS_LONG}", "Administrator"),
    ("Activate", "Actions › Activate (Deactivate to switch off)", "Administrator"),
    ("Test", "Test console › Input = description › Test (works with automation disabled)", "Customer Service"),
    ("Enable", "Switch 'Enable Similar Case Recommendation' on", "Administrator"),
    ("Train agents", "Similar Cases icon in the side pane; Show More opens the Solution Center", "Training lead"),
  ],
  view="At case creation the model returns the top six similar cases in the side pane (Similar Cases icon) with a confidence score 0–100; Show More opens the Solution Center with up to ten. Account, contact and status show whether a match belongs to the same customer and is open or resolved (SG 35.1.2.2).",
  s4=[("None", "Uses SCv2 cases only; S/4 data is visible on the case through the Utilities add-on", "—")],
  islm=dict(verdict="Not recommended", why="Semantic similarity over free text needs embeddings; HANA PAL / APL classification is not built for it, and the side-by-side route (ISLM with SAP AI Core / Generative AI Hub embeddings) is not licensed in the BOM. Case text is not in S/4.",
            train="—", apply="—", target="—", algo="Embeddings + vector search (HANA Cloud vector engine or AI Core) – outside the BOM", extra="Revisit only if a BTP AI runtime is added (AMI BOM T-2 pattern)."),
  tests=[("SIM-01", "Test console with 10 known billing questions", "Top six contain a relevant resolved case"), ("SIM-02", "Create case after activation", "Similar Cases side pane shows up to 6 with scores"),
         ("SIM-03", "Show More", "Solution Center lists up to 10")],
  ops=["Retrain every [6] months so new resolution patterns are indexed.", "Collect agent feedback on usefulness in the first month."],
  risks=[("Poor resolution notes make recommendations useless", "Mandatory resolution note; supervisor sampling"), ("Recommends cases of another customer with personal data", "Agents see only cases their role may read (restrictions); training on agent etiquette")],
  decisions=["Start date (data volume and note quality).", "Case types in scope."],
  flow=[("Case created", "subject +\ndescription", "user"), ("Semantic match", "SAP ML service\n(sentence-level\nrepresentation)", "sap"), ("Top 6", "side pane with\nconfidence 0–100", "scv2"),
        ("Show More", "Solution Center\n(up to 10)", "scv2"), ("Agent reuses", "resolution of a\nsimilar case", "user")],
  flow_note="Training: Save and Train (representative sample per active case type) → activate → test → Enable Similar Case Recommendation",
 ),
 dict(
  id="ZNN_NLP_01", ver="v1.2", date="11 December 2026", slug="04_NLP_Classification_Sentiment", title="NLP Classification (sentiment)", sg="SG 35.1.3 (pp. 676–678)",
  wave="Wave 2",
  purpose="Detect negative sentiment in e-mails that create cases, so that angry or distressed customers (e.g., shut-off notices, high bills) are prioritised and supervisors see them early.",
  outcome=[("Strong-negative e-mail cases answered within SLA", "≥ [95] %"), ("Escalations from e-mail cases", "−[x] %")],
  path="System Settings › All Settings › AI Configuration › Predictive AI › NLP Classification",
  languages="Not listed separately in SG 35.1.3 – confirm Spanish support with SAP before relying on it for Spanish e-mails.",
  prereq=["Sentiment is identified only for cases created from e-mail channels.", "Values: Not Available, Strong Positive, Weak Positive, Neutral, Weak Negative, Strong Negative; magnitude grows with emotional content and text length.",
          "Neutral can mean low emotion or mixed emotions that cancel out; the model does not distinguish angry from sad."],
  nnww=["Business rule (proposal): Strong Negative → priority Urgent (SCv2 has no High code – Immediate, Urgent, Normal, Low) and supervisor queue notification; Weak Negative → no change.",
        "Rule implemented with standard case determination / autoflow on the sentiment field – no extension."],
  build=[
    ("Create the model", "Create icon › name ZNN_NLP_01", "Administrator"),
    ("Sentiment", "Turn on the Sentiment switch", "Administrator"),
    ("Train", f"Save and Train. Status chain: {STATUS_LONG}", "Administrator"),
    ("Activate", "Activate icon after Training Completed", "Administrator"),
    ("Confidence", "Adjust threshold confidence level (default 60)", "Administrator"),
    ("Test", "Test console › Input = e-mail text › Classify", "Customer Service"),
    ("Priority rule", "Case autoflow / determination: if sentiment = Strong Negative then priority Urgent and notify supervisor queue", "Integrator"),
    ("Supervisor view", "List view filter 'Strong negative – open' on the supervisor home page", "Integrator"),
  ],
  view="The Sentiment output field on the case shows the value for e-mail-originated cases.",
  s4=[("None", "SCv2 e-mail text only", "—")],
  islm=dict(verdict="Not feasible in S/4", why="E-mail text is not in S/4; sentiment needs a language model (side-by-side ISLM Generative AI scenario with Generative AI Hub – not in the BOM).",
            train="—", apply="—", target="—", algo="LLM via Generative AI Hub (not licensed)", extra="—"),
  tests=[("NLP-01", "Test console with 10 angry, 10 neutral, 10 positive e-mails", "Expected class in ≥ 80 %"), ("NLP-02", "Strong-negative e-mail to inbox", "Case priority Urgent, supervisor notified"),
         ("NLP-03", "Case created by phone", "Sentiment Not Available")],
  ops=["Review the priority rule after one month (too many escalations?)."],
  risks=[("Over-escalation", "Only Strong Negative triggers the rule; monthly review"), ("Spanish e-mails misclassified", "Confirm language support; exclude if unsupported")],
  decisions=["Rule for Strong / Weak Negative.", "Spanish coverage."],
  flow=[("E-mail case", "customer e-mail\ncreates a case", "user"), ("Sentiment", "SAP ML service:\nstrong / weak\npositive … negative", "sap"), ("Case field", "Sentiment on the\ncase", "scv2"),
        ("Rule", "Strong Negative →\npriority Urgent", "scv2"), ("Supervisor", "queue / list view", "user")],
  flow_note="Training: create model → Sentiment switch on → Save and Train → activate → confidence (default 60) → test console 'Classify'",
 ),
 dict(
  id="ZNN_TOPIC_01", slug="05_Case_Topic_Analyzer", title="Case Topic Analyzer", sg="SG 35.1.6 (pp. 683–685)",
  wave="Wave 2 – after about 3,000 cases with meaningful descriptions",
  purpose="Group cases into trending topics so supervisors and analysts see emerging issues (main breaks, billing-run errors, meter exchange waves) without reading individual cases.",
  outcome=[("Emerging issue detected", "Within [2] days of the first cases"), ("Topics reviewed", "Weekly in the supervisor huddle")],
  path="System Settings › All Settings › AI Configuration › Predictive AI › Case Topic Analyzer",
  languages="English only (SG 35.1.6.1).",
  prereq=["Around 3,000 cases (minimum) with meaningful descriptions (several sentences that convey the issue).", "If most cases describe totally different problems, topic detection does not work well.",
          "After training, topics (keyword lists) must be labelled by the business."],
  nnww=["Agents must write real descriptions (not 'see notes') – include in agent training and the case-quality checklist.",
        "Labels in NNWW terms (proposal): High bill after estimate, Leak / continuous use, Payment arrangement request, Start service, Meter access, Discoloured water…",
        "Results feed the analytics scope (Solution Design 6.5) and role matrix 5.12 (SUP, CCS, BCM, PMS)."],
  build=[
    ("Description quality", "Agent guideline + supervisor sampling from go-live", "Supervisors"),
    ("Create the model", "Create icon (Case Topic Analyzer) › name ZNN_TOPIC_01", "Administrator"),
    ("Train", "Save and Train › Created → Training in Progress → Training Completed / Failed", "Administrator"),
    ("Label topics", "Select the model › Settings › topics with keywords and three sample case IDs each › enter a topic label › Save", "Customer Service lead"),
    ("Activate", "Activate icon", "Administrator"),
    ("Test", "Test console › Input = description › Test", "Customer Service"),
    ("Enable", "Switch 'Enable topic analyzer for case' on", "Administrator"),
    ("Give access", "Topic Analyzer result app via mlNlpTopicAnalyzerService to SUP, CCS, BCM, PMS (role matrix 5.12)", "Administrator"),
  ],
  view="Topic Analyzer shows topics as cards or lists with rank, number of cases and monthly trend; filters This week / This Month / This Year; bar chart, trend graph and keyword clouds; drill-down to the cases. Existing cases up to 12 months are grouped (SG 35.1.6.2).",
  s4=[("Optional correlation", "Compare topic spikes with S/4 billing-run or meter-read exceptions (BPEM) in the weekly review – manual, no interface", "Billing team")],
  islm=dict(verdict="Not recommended", why="Topic clustering of free text needs NLP models outside PAL classification; case text is not in S/4.",
            train="—", apply="—", target="—", algo="—", extra="—"),
  tests=[("TOP-01", "Training on test data with ≥3,000 realistic cases", "Topics with coherent keywords"), ("TOP-02", "Label topics, activate, create 20 leak cases", "Leak topic rises in This week")],
  ops=["Re-label topics after each retraining.", "Retrain [quarterly]."],
  risks=[("Short or empty descriptions", "Description guideline and sampling"), ("Spanish cases ignored", "English-only – accept or translate first")],
  decisions=["Topic labels and owner.", "Retraining cadence."],
  flow=[("Cases", "descriptions\n(English)", "user"), ("Clustering", "SAP ML service:\nkeyword topics", "sap"), ("Labels", "business names\nper topic", "scv2"),
        ("Topic Analyzer", "rank, trend,\nword clouds", "scv2"), ("Action", "supervisor huddle,\ncommunications", "user")],
  flow_note="Training: Save and Train → label topics (keywords + 3 sample cases) → activate → Enable topic analyzer for case",
 ),
 dict(
  id="ZNN_PROF_01", slug="06_Profanity_Check", title="Profanity Check", sg="SG 35.1.9 (pp. 689–690)",
  wave="Go-live",
  purpose="Stop agents from sending replies that contain profane language: when an agent drafts an e-mail reply with profane words, the system shows a popup with the profane text before sending.",
  outcome=[("Outbound e-mails with profanity", "0"), ("Popups per month", "Monitored, trend down")],
  path="System Settings › All Settings › AI Configuration › Intelligent Service › Profanity Check (shown as Predictive AI › Profanity Check in the tenant)",
  languages="English only (SG 35.1.9).",
  prereq=["No NNWW training data needed – Save and Train builds the model.", "Checks the agent's drafted reply in the e-mail worklist (not the customer's incoming e-mail)."],
  nnww=["Correction to the AI Configuration Design v1.1: the check protects outbound quality (agent replies), not agents from abusive customers. For abusive inbound e-mails use NLP sentiment (model 04).",
        "Quoted customer text in a reply can trigger the popup – train agents to trim quotes."],
  build=[
    ("Create the model", "Create icon › name ZNN_PROF_01", "Administrator"),
    ("Train", f"Save and Train. Status chain: {STATUS_LONG}", "Administrator"),
    ("Activate", "Activate icon after Training Completed", "Administrator"),
    ("Test", "Test console › Input = sample text › Check Profanity", "Administrator"),
    ("Train agents", "What the popup means; trimming quoted text", "Training lead"),
  ],
  view="E-mail worklist › reply › draft containing profane language → popup listing the profane text (SG 35.1.9.2).",
  s4=[("None", "—", "—")],
  islm=dict(verdict="Not applicable", why="Agent replies are drafted in SCv2; S/4 is not in the path.", train="—", apply="—", target="—", algo="—", extra="—"),
  tests=[("PRF-01", "Test console with a profane sentence", "Profanity flagged"), ("PRF-02", "Reply with profane word", "Popup shows the word"), ("PRF-03", "Clean reply", "No popup")],
  ops=["No retraining; re-check after SAP releases."], risks=[("False positives on quoted customer text", "Agent guidance")], decisions=["None – go-live standard."],
  flow=[("Agent drafts", "e-mail reply", "user"), ("Check", "SAP profanity\nmodel (English)", "sap"), ("Popup", "profane text\nshown", "scv2"), ("Agent edits", "before sending", "user")],
  flow_note="Build: Save and Train (no NNWW data) → activate → test console 'Check Profanity'",
 ),
 dict(
  id="ZNN_MT_01", slug="07_Machine_Translation", title="Machine Translation", sg="SG 35.1.4 (pp. 678–681)",
  wave="Only if the Spanish-language need is confirmed (AI design decision 4)",
  purpose="Let English-speaking agents read e-mails and case notes written in Spanish (or other supported languages) in their logon language.",
  outcome=[("Spanish e-mails handled without hand-off", "≥ [90] %")],
  path="System Settings › All Settings › AI Configuration › Intelligent Service › Machine Translation (shown under Predictive AI in the tenant)",
  languages="Spanish (Spain) ↔ English among about 40 language pairs to English and German (SG 35.1.4 table).",
  prereq=["No NNWW training data – Save and Train builds the model.", "Statuses: Created → Training in Preparation → Training Completed / Training Failed."],
  nnww=["Translation is on request (agent clicks), so there is no automatic cost; outbound Spanish replies use the E-mail Drafter only if Spanish prompts are approved.",
        "Check against the City's language-access policy whether machine translation is acceptable for customer communication."],
  build=[
    ("Create the model", "Create icon › name ZNN_MT_01", "Administrator"),
    ("Train", "Save and Train › Training Completed", "Administrator"),
    ("Activate", "Actions › Activate", "Administrator"),
    ("Test", "Test console › Input = Spanish text › Translate", "Customer Service"),
    ("Train agents", "Machine Translation icon in Emails worklist and case timeline; removing signatures / disclaimers before translating", "Training lead"),
  ],
  view="Emails worklist (and case timeline) › Machine Translation icon › popup with Original Text and Translated Text; parts of the original (e.g., a long disclaimer in another language) can be removed before Translate (SG 35.1.4.2).",
  s4=[("None", "—", "—")],
  islm=dict(verdict="Not applicable", why="Translation of SCv2 e-mails; S/4 not in the path.", train="—", apply="—", target="—", algo="—", extra="—"),
  tests=[("MT-01", "Spanish e-mail, translate", "Readable English text"), ("MT-02", "E-mail with English disclaimer, remove and translate", "Only content translated")],
  ops=["None beyond release checks."], risks=[("Mistranslation in sensitive cases", "Agent confirms with customer; no legal notices by machine translation")],
  decisions=["Spanish need and policy.", "Spanish e-mail prompts (GenAI)."],
  flow=[("Spanish e-mail", "or case note", "user"), ("Agent clicks", "Machine\nTranslation icon", "scv2"), ("Translate", "SAP translation\nmodel es → en", "sap"), ("Popup", "original +\ntranslated text", "scv2")],
  flow_note="Build: Save and Train (no NNWW data) → activate → test console 'Translate'",
 ),
]


# ------------------------------------------------------------------ model document
def write_model(m):
    fp = os.path.join(FIG, f"flow_{m['slug']}.png"); fig_model(m, fp)
    MV, MD = m.get("ver", VER), m.get("date", DATE)
    D = BrandedDoc(f"{HDR}  |  {m['title']} model design", f"{MV}  |  {MD}")
    D.title(f"{m['title']} – Model Design", f"Model {m['id']} · how to build it in SAP Service Cloud V2, what S/4HANA and BTP provide, and the S/4HANA (ISLM) option",
            "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [["Document", f"NNWW SCv2 AI Model Design – {m['title']} {MV}"], ["Model", m["id"]], ["SAP source", m["sg"]],
                                 ["Wave", m["wave"]], ["Version history", "v1.0 (8 Dec 2026): first issue. v1.1 (8 Dec 2026): aligned with AI Configuration Design v1.5 and the Architecture and Build Guide v1.1 (AI layers and agents, section 11); phase-2 alternative via Business Information Extraction where relevant; Text Prompting and Search Design v1.0 (model 08) added to the folder." + ((" v1.2 (11 Dec 2026): " + m["note12"] + ".") if m.get("note12") else (" v1.2 (11 Dec 2026): priority rule corrected from High to Urgent – SCv2 case priorities are Immediate, Urgent, Normal, Low." if m.get("ver") == "v1.2" else ""))], ["Companion documents", "SCv2 Predictive AI Architecture and Build Guide v1.1 (this folder); AI Configuration Design v1.5; Business Role Matrix v1.13 (5.12)"]], [1.5, 5.5], size=8.3)
    D.h("1. Purpose and Business Outcome", 1); D.body(m["purpose"])
    D.table(["KPI", "Target (proposal)"], [list(k) for k in m["outcome"]], [3.5, 3.5], size=8)
    D.h("2. Where It Is Built and Why", 1)
    D.body(f"Built and run in SAP Service Cloud V2 ({m['path']}). Predictive AI is embedded in SCv2: no additional licence, training runs on SAP's machine-learning infrastructure outside the tenant, one model can be active per scenario (SG 35.1.10). S/4HANA does not train or run this model; its role is described in section 6 and the S/4HANA ISLM option is assessed in section 7.")
    D.h("3. Architecture and Data Flow", 1); D.figure(fp, f"Figure 1 – {m['title']}: runtime flow", 6.9)
    D.h("4. Data, Language and Prerequisites", 1)
    D.body(f"Languages: {m['languages']}", "")
    for t in m["prereq"]:
        D.bullet(t)
    D.h("NNWW specifics", 2)
    for t in m["nnww"]:
        D.bullet(t)
    D.h("5. Step-by-Step Build in SAP Service Cloud V2", 1)
    D.body("Build in the test tenant first; models are created and trained in each tenant from that tenant's own cases, so the same steps are repeated in production once production has the data. Steps marked Integrator are configuration done before the model; Administrator steps are in the AI Configuration screen.")
    steps(D, m["build"])
    D.h("How users see the result", 2); D.body(m["view"])
    D.h("6. S/4HANA and BTP Components", 1)
    D.table(["Component", "What to build / configure", "Owner"], [list(r) for r in m["s4"]], [1.5, 4.4, 1.1], size=7.6)
    D.h("7. Building It in S/4HANA (ISLM) – Option Assessment", 1)
    i = m["islm"]
    D.table(["Aspect", "Assessment"], [["Verdict", i["verdict"]], ["Why", i["why"]], ["Training dataset", i["train"]], ["Apply dataset", i["apply"]],
                                       ["Target", i["target"]], ["Algorithm / library", i["algo"]], ["Integration", i["extra"]]], [1.4, 5.6], size=7.8, bold_col=1, bold_vals=("Not recommended", "Not feasible", "Not feasible in S/4", "Not applicable"))
    if i["verdict"] == "Not recommended" and i["train"] != "—":
        D.body("If NNWW still decides to build it in S/4HANA, follow the platform set-up and build steps in the Architecture and Build Guide v1.1, sections 8.1 and 8.2, with these model-specific settings:")
        steps(D, [("Replicate case text", "Integration Suite iFlow: SCv2 case API (completed cases, 12 months) → custom table ZNN_CASE_TXT in S/4 (no PII beyond the case ID; delete after training)", "Integrator"),
                  ("Derive text features", "Keyword / term-frequency features per category in the training CDS view or a pre-processing AMDP – validate with a data scientist", "Data scientist"),
                  ("CDS views", f"{i['train']}; {i['apply']}; target {i['target']}", "ABAP developer"),
                  ("Scenario", "Intelligent Scenarios › Create › Embedded › Classification › PAL class ZCL_NN_CASE_CAT_ISLM (or APL Gradient Boosting) › Publish", "Scenario owner"),
                  ("Train and activate", "Intelligent Scenario Management › Train › check Predictive Power and confusion matrix › Activate", "Business administrator"),
                  ("Write back", "Job reads the generated ABAP Apply View and updates the SCv2 case category through the case API (Integration Suite)", "Integrator")])
    D.h("8. Test Plan", 1)
    D.table(["ID", "Test", "Expected result"], [list(t) for t in m["tests"]], [0.7, 3.5, 2.8], size=7.8)
    D.h("9. Operations", 1)
    for t in m["ops"]:
        D.bullet(t)
    D.bullet("Access: model administration with the Machine Learning Management service (administrator); results per role as in the Business Role Matrix v1.13, section 5.12.")
    D.h("10. Risks and Decisions", 1)
    D.table(["Risk", "Mitigation"], [list(r) for r in m["risks"]], [3.0, 4.0], size=7.8)
    for t in m["decisions"]:
        D.bullet(t, "Decision.")
    out = os.path.join(OUTDIR, f"NNWW_SCv2_AI_Model_{m['slug']}_{MV}.docx"); D.save(out); return out


# ------------------------------------------------------------------ architecture document
def write_arch():
    fa = os.path.join(FIG, "fig_ai_architecture.png"); fig_architecture(fa)
    fl = os.path.join(FIG, "fig_ai_lifecycle.png"); fig_lifecycle(fl)
    D = BrandedDoc(f"{HDR}  |  Architecture", f"{ARCH_VER}  |  {DATE}")
    D.title("SCv2 Predictive AI – Architecture and Build Guide", "End-to-end architecture, platform responsibilities (Service Cloud V2, SAP machine learning, BTP, S/4HANA) and step-by-step build plan for the seven NNWW models",
            "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
    D.table(["Item", "Detail"], [["Document", f"NNWW SCv2 Predictive AI Architecture and Build Guide {ARCH_VER}"],
        ["Version history", "v1.0 (8 Dec 2026): architecture, model catalogue, lifecycle, master plan, S/4 ISLM path. v1.1 (8 Dec 2026): section 11 AI agents and how they fit (four AI layers, agent designs v1.1); companion AI Configuration Design v1.5; decision 7."],
        ["Sources", "Solution Guide for SAP Service Cloud Version 2, ch. 35 AI Configuration; SAP S/4HANA 2025 Intelligent Scenario Lifecycle Management; AI Configuration Design v1.5; Business Role Matrix v1.13; Bill of Materials (latest)"],
        ["Model documents", "01 Case Categorization · 02 Case Type Determination · 03 Similar Case Recommendation · 04 NLP Classification · 05 Case Topic Analyzer · 06 Profanity Check · 07 Machine Translation (this folder)"]], [1.5, 5.5], size=8.3)

    D.h("1. Key Architecture Decision", 1)
    D.body("The seven models are SAP Service Cloud V2 Predictive AI scenarios. They are configured, trained and activated in the SCv2 tenant, and they learn from SCv2 case and e-mail text. S/4HANA does not hold that text and is therefore not where these models are built. S/4HANA contributes the utilities context on the case (Utilities add-on) and executes the follow-up processes (service orders, moves, payment arrangements).")
    D.table(["Option", "What it means", "Verdict"], [
        ["A. SCv2 Predictive AI (standard)", "Admin configuration in AI Configuration; SAP trains outside the tenant; no extra licence; predictions in the case UI at creation", "Recommended – all seven models"],
        ["B. S/4HANA ISLM embedded (HANA PAL / APL)", "Custom intelligent scenario in S/4: CDS training / apply views, optional AMDP class, Fiori apps Intelligent Scenarios and Intelligent Scenario Management", "Not for case models (no case text in S/4); suitable for S/4 data questions (section 8.3)"],
        ["C. S/4HANA ISLM side-by-side (SAP AI Core / Generative AI Hub)", "S/4 calls models on BTP AI runtime (LLMs, embeddings)", "Not in the BOM; later option only"],
    ], [1.9, 3.5, 1.6], size=7.8)

    D.h("2. Architecture Overview", 1); D.figure(fa, "Figure 1 – NNWW SCv2 Predictive AI architecture", 7.0)
    D.table(["Layer", "Component", "Responsibility"], [
        ["Channels", "Shared inboxes, Zoom voice, SEW portal, chat", "Create cases; e-mail-to-case is the main input for categorisation, case type and sentiment"],
        ["SCv2 tenant", "Case, e-mail channel, service category catalog, AI Configuration", "Data, model administration, real-time inference at case creation, UI for results"],
        ["SAP ML service", "SAP-managed training and prediction (outside the tenant)", "Data extraction, preprocessing, training, prediction API; one active model per scenario"],
        ["SAP BTP", "Integration Suite (BTP credits)", "Optional HTTP exits for categorisation (training selection, inference eligibility); case API flows"],
        ["S/4HANA PCE (utilities)", "Utilities add-on integration, BRFplus, service orders, FI-CA", "Context on the case; follow-up processes; ISLM for S/4-side models if ever approved"],
        ["Not licensed", "SAP AI Core / Generative AI Hub runtime", "Needed only for side-by-side or custom LLM models"],
    ], [1.3, 2.4, 3.3], size=7.8)

    D.h("3. Model Catalogue", 1)
    D.table(["Model", "Scenario", "Input", "Output / where seen", "Training data", "Wave"], [
        ["ZNN_PROF_01", "Profanity Check", "Agent reply draft", "Popup before sending", "None (SAP model)", "Go-live"],
        ["ZNN_CASE_TYPE_01", "Case Type Determination", "E-mail subject + description", "Case type at e-mail-to-case", "1,000 + 500 per case type", "Wave 2"],
        ["ZNN_CASE_CAT_01", "Case Categorization", "Subject, case type, description", "Category levels 1–2 at creation", "1,000 + 500 per category", "Wave 2"],
        ["ZNN_NLP_01", "NLP Classification", "Inbound e-mail", "Sentiment field (e-mail cases)", "Save and Train", "Wave 2"],
        ["ZNN_TOPIC_01", "Case Topic Analyzer", "Case description (English)", "Topic Analyzer trends", "~3,000 cases", "Wave 2"],
        ["ZNN_SIM_CASE_01", "Similar Case Recommendation", "Subject + description", "Side pane top 6 / Solution Center 10", "Representative sample per case type", "Wave 2 / later"],
        ["ZNN_MT_01", "Machine Translation", "E-mail / note text", "Translation popup", "None (SAP model)", "If Spanish confirmed"],
    ], [1.15, 1.2, 1.25, 1.4, 1.2, 0.8], size=7.0)
    D.body("Case Summarization (classic ML) is not used: Generative AI Case Summary replaces it and both cannot be active together (SG 35.1.5.2). Generative AI features are designed in the AI Configuration Design v1.5.")

    D.h("4. Runtime Flows", 1)
    for lead, txt in [
        ("E-mail-to-case.", "E-mail arrives → determination rules (with 'Case Type Determination From AI') → case type → case created → categorisation eligibility check (UI condition or BTP exit) → category prediction (bottom-up against the confidence threshold) → sentiment for e-mail cases → similar cases computed → case routed by type / category."),
        ("Agent-created case (Zoom call).", "Agent creates the case with subject and description → categorisation and similar cases as above (no sentiment, no case type AI)."),
        ("Agent reply.", "Agent drafts a reply → profanity check popup if needed → send."),
        ("Supervisor.", "Topic Analyzer shows trending topics; list views on sentiment and category drive the daily huddle."),
        ("Follow-up in S/4.", "Field-work categories create S/4 service orders through the existing case integration; S/4 BRFplus determines the order type."),
    ]:
        D.bullet(txt, lead)

    D.h("5. Model Lifecycle", 1); D.figure(fl, "Figure 2 – lifecycle of every Predictive AI model", 7.0)
    D.table(["Phase", "What happens", "SAP reference"], [
        ["Prepare", "Category catalog, case types, mandatory category / description / resolution on close, query lists for training", "SG 35.1.1.2"],
        ["Readiness", "Readiness report (categorisation): Ready / Data improvements required / Requirements not fulfilled, minimum vs recommended per factor; last ~12 months", "SG 35.1.1.1"],
        ["Create and train", f"Create icon, name, scenario options; Save and Train. {STATUS_LONG}", "SG 35.1.x"],
        ["Test", "Test console per scenario (Test, Classify, Translate, Summarize, Check Profanity); activate with automation off to test without productive effect", "SG 35.1.1.3"],
        ["Activate and enable", "Activate icon; automation switch (Enable / Enable Similar Case Recommendation / Enable topic analyzer for case / channel switch for case type); confidence level (default 60)", "SG 35.1.x"],
        ["Monitor", "Categorisation Performance tab: accuracy, F1, confusion matrix for training and inference (models / cases after 9 Apr 2026); comparison by case ID", "SG 35.1.1.4"],
        ["Change", "Catalog change: Download / Prepare Mapping → edit → upload → Save → Train", "SG 35.1.1.2"],
    ], [1.1, 4.6, 1.3], size=7.6)

    D.h("6. Tenant Landscape and Data", 1)
    for lead, txt in [
        ("Per tenant.", "Models learn from the cases of the tenant they are trained in. Build and prove the configuration in test; repeat create / train / activate in production once production has enough cases. Use 'activate with automation off' in production to test on real data without effect (SG 35.1.1.3)."),
        ("No history at go-live.", "CRM 7.0 history is migrated as interactions, not cases – every data-driven model waits for SCv2 cases. Start the monthly readiness report in month 1 to track progress."),
        ("Data quality from day one.", "Mandatory category, meaningful description and resolution note on close; supervisor sampling; these decide whether wave 2 can start."),
        ("Data protection.", "Training happens on SAP infrastructure under the SAP cloud agreement; case text may contain personal data – covered by the privacy review (Solution Design §9). No card data exists in SCv2."),
        ("Exits.", "Only categorisation supports the code-based exits; UI-based selection and the exit cannot be active at the same time (SG 35.1.1.2, 35.1.8)."),
    ]:
        D.bullet(txt, lead)

    D.h("7. Master Build Plan (Step by Step)", 1)
    D.table(["Phase", "#", "Step", "Owner", "When"], [
        ["0 Decide", "1", "Confirm scope (this document), category tree, Spanish need, AI Units (GenAI only)", "NNWW Customer Service + IT", "Design"],
        ["0 Decide", "2", "Confirm roles for AI administration and results (role matrix 5.12)", "Security", "Design"],
        ["1 Foundation", "3", "Case types, service category catalog (≤ 4 levels; NNWW 2), assignment to case types", "Integrator", "Build"],
        ["1 Foundation", "4", "E-mail channels per shared inbox with rule-based case type (fallback)", "Integrator", "Build"],
        ["1 Foundation", "5", "Mandatory category / description / resolution on close; query lists for training", "Integrator", "Build"],
        ["1 Foundation", "6", "Optional: BTP Integration Suite exit endpoints and communication configuration (categorisation)", "Integrator", "Build (if decided)"],
        ["2 Go-live", "7", "ZNN_PROF_01 Profanity Check: create, train, activate, test (test and production)", "Administrator", "Before go-live"],
        ["2 Go-live", "8", "Agent training: case quality, profanity popup, (later) AI suggestions", "Training lead", "Before go-live"],
        ["3 Data", "9", "Monthly readiness report and data-quality sampling", "Administrator + supervisors", "Month 1–6"],
        ["4 Wave 2", "10", "ZNN_CASE_TYPE_01 and ZNN_CASE_CAT_01 (automation off → sign-off → on)", "Administrator + Customer Service", "≈ Month 6"],
        ["4 Wave 2", "11", "ZNN_NLP_01 with the priority rule", "Administrator + integrator", "≈ Month 6"],
        ["4 Wave 2", "12", "ZNN_TOPIC_01 (≥ 3,000 cases), label topics", "Administrator + Customer Service lead", "≈ Month 6–9"],
        ["4 Wave 2", "13", "ZNN_SIM_CASE_01 when resolution history is sufficient", "Administrator", "≈ Month 12"],
        ["4 Wave 2", "14", "ZNN_MT_01 if Spanish confirmed", "Administrator", "When decided"],
        ["5 Run", "15", "Monthly performance review; quarterly retraining; catalog change procedure", "Customer Service + administrator", "Ongoing"],
    ], [0.95, 0.3, 3.5, 1.4, 0.85], size=7.2)

    D.h("8. S/4HANA Intelligent Scenario Lifecycle Management (ISLM)", 1)
    D.body("ISLM is the S/4HANA framework to build and run machine-learning use cases inside S/4 (embedded, with HANA PAL / APL) or with a BTP AI runtime (side-by-side). It is part of the S/4HANA stack; embedded scenarios need the HANA libraries, side-by-side scenarios need SAP AI Core / Generative AI Hub (not in the BOM). This section gives the complete build path so that NNWW can use it for S/4 data questions; it is not used for the seven SCv2 case models (see each model document, section 7).")
    D.h("8.1 Platform set-up (one-off)", 2)
    steps(D, ISLM_PLATFORM, widths=(0.35, 1.3, 4.35, 1.0))
    D.h("8.2 Build an embedded intelligent scenario", 2)
    steps(D, ISLM_BUILD, widths=(0.35, 1.3, 4.35, 1.0))
    D.h("Code skeleton (PAL, adapted from the SAP ISLM pattern)", 3)
    D.body("Illustrative only – names are NNWW proposals; the full method bodies follow the SAP sample (PAL missing value handling, partition, unified classification, scoring).")
    code(D, """
@AccessControl.authorizationCheck: #CHECK
@EndUserText.label: 'NNWW - payment arrangement outcome (training)'
define view entity ZI_NN_PA_OUTCOME_TRAIN as select from ZI_NN_PA_HISTORY {
  key ArrangementId,
      cast( OpenAmount   as abap.fltp ) as OpenAmount,      // decimals -> double
      cast( Installments as abap.int4 ) as Installments,
      cast( PriorBreaks  as abap.int4 ) as PriorBreaks,
      RateCategory,
      Outcome                                              // target: KEPT / BROKEN
}
where Completed = 'X'

CLASS zcl_nn_islm_pa_outcome DEFINITION PUBLIC
  INHERITING FROM cl_hemi_model_mgmt_ucl_base FINAL CREATE PUBLIC.
  PUBLIC SECTION.
    INTERFACES if_hemi_model_management.
    TYPES ts_data TYPE zi_nn_pa_outcome_train.
    TYPES tt_training_data TYPE STANDARD TABLE OF ts_data WITH DEFAULT KEY.
    TYPES tt_predict_data  TYPE STANDARD TABLE OF ts_data WITH DEFAULT KEY.
    CLASS-METHODS training ...                 " BY DATABASE PROCEDURE FOR HDB (PAL)
    CLASS-METHODS predict_with_model_version ...
ENDCLASS.

METHOD if_hemi_model_management~get_meta_data.
  es_meta_data-training_data_set = 'ZI_NN_PA_OUTCOME_TRAIN'.
  es_meta_data-apply_data_set    = 'ZI_NN_PA_OUTCOME_APPLY'.
  " target field OUTCOME; PAL parameters FUNCTION = 'RDT', TRAINING_PERCENT = '0.7' ...
ENDMETHOD.
""")
    D.h("8.3 Where ISLM fits NNWW (options, not in scope)", 2)
    D.table(["S/4 use case (proposal)", "Target", "Data", "Library", "Value"], [
        ["Payment arrangement outcome", "Kept / broken", "FI-CA installment plans, payment history", "APL Gradient Boosting", "Collections offers fit the customer; feeds SCv2 via contract account data"],
        ["High-bill likelihood before billing", "Bill exceeds × of average", "Meter reads, AMI usage, billing history", "APL classification", "Proactive outreach; fewer ZHBL cases"],
        ["BPEM clarification case class", "Resolution class", "BPEM cases (EMMA) and their resolution", "PAL classification", "Faster back-office resolution (AMI BOM: BRFplus first)"],
        ["Meter-read implausibility", "Implausible / plausible", "Meter-read results, history", "APL classification", "Fewer estimated bills"],
    ], [1.6, 1.1, 1.6, 1.1, 1.6], size=7.2)
    D.body("Each option needs its own business case, data-science validation and the platform set-up in 8.1; none changes the SCv2 models.")

    D.h("9. Security and Roles", 1)
    D.table(["Area", "Rule"], [
        ["SCv2 model administration", "Machine Learning Management service (admin app) – Administrator only; CCS reviews performance (role matrix AI-D02)"],
        ["Results in the UI", "Per business role (role matrix 5.12): predictions on the case for every case user; Topic Analyzer for SUP, CCS, BCM, PMS"],
        ["BTP exits", "Communication system with outbound authentication (OAuth client credentials) to Integration Suite; no inbound needed"],
        ["S/4 ISLM (if used)", "PFCG roles in 8.1; scenario owner, business administrator and technical administrator separated"],
        ["Data protection", "Privacy review of AI processing; no card data; retention follows the City records policy"],
    ], [1.8, 5.2], size=7.8)

    D.h("10. Open Decisions", 1)
    D.table(["#", "Decision", "Owner"], [
        ["1", "Category tree and owner; thresholds for automation", "NNWW Customer Service"],
        ["2", "UI-based selection or BTP exit for categorisation", "Integrator + NNWW IT"],
        ["3", "Inboxes using AI case-type determination", "NNWW Customer Service"],
        ["4", "Priority rule for negative sentiment", "NNWW Customer Service"],
        ["5", "Spanish need (translation, sentiment, prompts)", "NNWW Customer Service"],
        ["6", "Whether any S/4 ISLM use case (8.3) gets a business case", "NNWW IT + Finance"],
        ["7", "Joule entitlement (SKU 8019164) and BTP runtime for the NNWW agent tool service (section 11)", "NNWW IT + SAP account team"],
    ], [0.3, 4.9, 1.8], size=8)
    D.h("11. AI Agents and How They Fit", 1)
    fly = os.path.join(FIG, "fig_ai_layers.png"); fig_layers(fly)
    D.body("NNWW has four AI layers. The lower two are SAP standard in SCv2 and need configuration only; Joule is SAP's assistant; the top layer is the set of NNWW agent designs (October 2026, folder 'AI Agenets', version 1.1 aligned with this guide). Each layer reuses the one below instead of duplicating it.")
    D.figure(fly, "Figure 3 – NNWW AI layers", 6.0)
    D.table(["Agent (design v1.1)", "Works in", "Uses from SCv2 layers 1–3", "Hands off to", "Status / prerequisites"], [
        ["Customer Service Agent", "SCv2 agent desktop; drafts replies, never sends", "Generative AI settings, PII exit, AI Units, prompts P01–P06, Text Editing; case type / category from BIE (phase 2) or ZNN_CASE_CAT_01 / ZNN_CASE_TYPE_01 (wave 2); similar cases", "BPEM Resolution Analyst findings (read only)", "Joule entitlement + CAP runtime to confirm; until then SCv2 standard generative AI covers drafting"],
        ["BPEM Resolution Analyst", "S/4 BPEM (EMMA) queue; orchestrator", "None directly – BPEM cases are S/4 objects; customer follow-up via the Customer Service Agent", "Billing, Meter Reading, Finance analysts", "CAP runtime + Joule for S/4 / Agent Builder to confirm"],
        ["Billing Analyst", "Outsorted bills, high bills, adjustments", "ZHBL cases categorised in SCv2; Utilities Insights consumption summary for agents", "Customer Service Agent (findings)", "As above; SAP outsorted-document ML licence to confirm"],
        ["Meter Reading Analyst", "Implausible / missing reads (MR01, MR02)", "ZMTR cases; Topic Analyzer trends for read problems; prompt P06", "BPEM Resolution Analyst", "As above"],
        ["Finance Analyst (FI-CA)", "Payments, clarification, collections (SOX perimeter)", "ZPAY / ZCOL cases; prompt P02; role restrictions", "BPEM Resolution Analyst", "As above"],
    ], [1.25, 1.35, 2.0, 1.1, 1.3], size=6.9)
    for lead, txt in [
        ("Sequence.", "Layers 1–2 at go-live; layer 1 wave 2 after six months of cases; Joule only after entitlement and onboarding; custom agents only after the runtime is confirmed and the SCv2 layers are stable."),
        ("Shared controls.", "One AI Unit pool (50), one PII exit, one role model (role matrix 5.12), one prompt catalogue – agent drafts count in the AI design usage model."),
        ("No duplication.", "Where SAP releases its own utilities agents (outsorted billing documents, implausible readings, Case Management Assistant), the NNWW agents orchestrate them rather than rebuild them."),
        ("Other agent designs.", "Meter Scheduler and Rate Designer (same folder) work on S/4 scheduling and tariff master data and do not touch SCv2."),
    ]:
        D.bullet(txt, lead)
    out = os.path.join(OUTDIR, f"NNWW_SCv2_AI_00_Architecture_and_Build_Guide_{ARCH_VER}.docx"); D.save(out); return out


if __name__ == "__main__":
    only = sys.argv[1:]
    if not only:
        print(write_arch())
    for m in MODELS:
        if not only or m["slug"].split("_")[0] in only:
            print(write_model(m))
