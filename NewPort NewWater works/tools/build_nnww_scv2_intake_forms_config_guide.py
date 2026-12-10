# -*- coding: utf-8 -*-
"""NNWW - SCv2 Case Intake Forms Configuration Guide v1.1 (step by step, tenant build).

v1.1: findings from the ZNN_FRM_WQ build in demo tenant my1003358 (9 Dec 2026) - code-list IDs alphanumeric,
category / form-shell / designer / button screens, Cases > Form Determinations as the case-type link.

Reads the form content (FORMS, IFLOWS, DECISIONS) from build_nnww_scv2_intake_forms_design.py so the build
sheets always match the design. SAP facts: Solution Guide for SAP Service Cloud Version 2 ch.27 Forms
(pp.538-551), ch.11.2.1 Validations (p.112), ch.11.6 Custom Code Lists (pp.150-151), ch.21.3.2 Case Types
(pp.488-491), ch.56.5.13 Change Project - Forms (pp.1074-1075); Forms reference note (S194-S196).

Usage: python build_nnww_scv2_intake_forms_config_guide.py
"""
import os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "build_nnww_scv2_intake_forms_design.py")
G = {"__file__": SRC}
exec(open(SRC, encoding="utf-8").read().split("# --------------------------------------------------------------- document")[0], G)
FORMS, IFLOWS = G["FORMS"], G["IFLOWS"]
OUT = G["OUT"].replace("Case_Intake_Forms_Design_v1.1.docx", "Case_Intake_Forms_Configuration_Guide_v1.1.docx")
VER, DATE = "v1.1", "9 December 2026"
FORMS_PATH = "User Menu › System Settings › Forms"

# ---------------------------------------------------------------- derive code lists from the design
LIST_CTRLS = {"Dropdown", "Radio Buttons", "Checkbox Group"}
CODE_LISTS = []          # (id, form, field, values)
FIELD_SOURCE = {}        # (form id, label) -> data-source text for the build sheet
for f in FORMS:
    area = f["id"].split("_")[-1]
    n = 0
    for _, fields in f["sections"]:
        for label, ctrl, values, req, note in fields:
            if ctrl not in LIST_CTRLS:
                continue
            if values.startswith("Dynamic"):
                FIELD_SOURCE[(f["id"], label)] = "Dynamic – see step 7"
                continue
            m = re.match(r"Code list (ZNN_[A-Z_]+):\s*(.*)", values)
            if m:
                cid, vals = m.group(1), m.group(2)
            else:
                n += 1
                cid, vals = f"ZNN_{area}_{n:02d}", values
            vals = [v.strip() for v in re.split(r",\s*(?![^()]*\))", vals) if v.strip()]
            cid = cid.replace("_", "")   # tenant accepts letters and digits only (confirmed in my1003358)
            CODE_LISTS.append((cid, f["id"], label, vals))
            FIELD_SOURCE[(f["id"], label)] = f"Code list {cid}"

def area_of(f):
    return f["id"].split("_")[-1]

def flows_for(f):
    return [i for i in IFLOWS if area_of(f) in i[4].split(", ")]

# ---------------------------------------------------------------- content
PREREQ = [
    ("P1", "Administrator role", "Your business role has the Forms administration service (sap.crm.service.formAdminService), Extensibility Administration, Custom Code Lists (customCodeListService) and Communication Systems. The apps are switched on in the role's App List", "Administrator / security"),
    ("P2", "Agent roles", "Case-working roles get the Forms runtime service sap.crm.service.formService (Business Role Matrix – case services); without it the Forms tab is not shown", "Security"),
    ("P3", "Case types", "ZWQL, ZADJ, ZBKF, ZINC, ZMOV, ZPAY, ZCOL exist and are active (Case Management and Extensibility Design); statuses Z3 and Z6 in the status schema", "SCv2 functional lead"),
    ("P4", "Business units", "Org units used for administrator access restrictions exist – same display IDs in every tenant, or the form transport fails", "SCv2 admin"),
    ("P5", "Restricted features", "Raise an SAP case on component CEC-CRM-FORM for Currency Amount fields if decision IF-D03 chooses them, and to confirm Auto-Fill Actions availability (IF-D08). Until confirmed, build pre-fills as a 'Load from S/4' button", "Integrator"),
    ("P6", "Integration ready", "Cloud Integration tenant, Cloud Connector to S/4, Cityworks API credentials; iFlows ZNN_FRM_* deployed (section 6) – only needed for buttons, dynamic lists and auto-fill", "Integration lead"),
    ("P7", "Decisions", "IF-D01 (field lists confirmed by each owning team) closed before building in the test tenant; build in DEV first", "Forms workshop"),
]

CONTROL_SETTINGS = {
    "Text": "Label; Placeholder; Character Limit (max); Required / Read Only / Hidden as in the sheet",
    "Text Area": "Label; Placeholder; Character Limit (max)",
    "Dropdown": "Label; Data Source = Code List (or Dynamic); Multiple Selection off",
    "Radio Buttons": "Label; Data Source = Code List; Vertical Alignment on for more than 3 values",
    "Checkbox Group": "Label; Data Source = Code List; Vertical Alignment on",
    "Checkbox": "Label; Initial Value off",
    "Number": "Type Number; Decimal Places; Minimum / Maximum",
    "Date": "Range Type as in the sheet (Only Past Dates / Only Future Dates / All Dates)",
    "Table": "Label; add each column with its type; Initial Rows (0–10, default 5)",
    "Attachment": "Allowed File Types; Upload Multiple Files as needed",
    "Paragraph": "Text = the guidance in the sheet",
    "Link": "Link URL and Link Text",
}

TEST_STEPS = [
    "Create a test case of the case type with a test customer (no real customer data in DEV / TEST).",
    "Open the Forms tab – the right variant appears for your role (agent vs. specialist; log on with a second test user to check the other variant).",
    "Run the test cases listed in the design for that form (WQ-01 … COL-04) and note the result.",
    "Check each conditional field: change the driving value and confirm required / hidden / read-only changes.",
    "Buttons and dynamic lists: run once with good S/4 test data and once with an error case (e.g. account with no open items); the message strip must show the error and the form must stay editable.",
    "Save, reopen the case and confirm the values are kept; complete the case and confirm the form becomes read-only.",
]

TRANSPORT = [
    ("T1", "Prepare the target", "Business units with the same display IDs and every custom code-list entry used in form conditions exist in the target tenant (create or transport them first)"),
    ("T2", "Change project", "System Settings › Change Project: include service Forms (active and inactive forms and form categories; drafts are not transported). Services Forms depends on: Extensibility, Custom Code List, Data Connector"),
    ("T3", "First transport = initial load", "The Forms service needs its own initial load. Warning: the initial load deletes every form configuration in the target that is not in the source – run it only before forms are used in the target"),
    ("T4", "After import", "Forms › Form Integration: open each imported configuration, deactivate it, assign the target communication system (S/4 QAS / PRD, Cityworks), activate"),
    ("T5", "Alternative", "One-off copy: Forms › select active version › Actions › Export to File (ZIP) → target tenant › Create New Form › Import from File"),
    ("T6", "Smoke test", "Open one case per case type in the target and run the first test case of each form"),
]

# ---------------------------------------------------------------- document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Case Intake Forms Configuration Guide", f"{VER}  |  {DATE}")
D.title("Case Intake Forms – Configuration Guide", "Step-by-step build of the seven NNWW case intake forms in SAP Service Cloud V2",
        "Newport News Waterworks – CRM 7.0 replacement")
D.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 Case Intake Forms Configuration Guide {VER} ({DATE})"],
    ["Builds", "The forms in the Case Intake Forms Design v1.1: " + "; ".join(f"{f['id']} ({f['ct'].split(' – ')[0]})" for f in FORMS)],
    ["Order", "Prerequisites → code lists → categories → integration → form shell → designer → dynamic data → buttons → variants → read-only → validate → Form Service rules → activate and link to case type → test → transport"],
    ["SAP basis", "Solution Guide for SCv2 ch.27 Forms, 11.2.1 Validations, 11.6 Custom Code Lists, 21.3.2 Case Types, 56.5.13 Change Project – Forms; settings S194 Forms, S195 Form Categories, S196 Form Integration"],
    ["Verify in tenant", "Screens confirmed by a prototype build of ZNN_FRM_WQ in the demo tenant on 9 Dec 2026 (screenshots ZNN_FRM_Config/01–09). Steps still marked (verify) were not reached in that build"],
], [1.4, 5.6], size=8.5)

D.h("1. Prerequisites", 1)
D.table(["#", "What", "Detail", "Who"], [list(r) for r in PREREQ], [0.4, 1.3, 4.0, 1.3], size=7.4)

D.h("2. Step 1 – Create the Custom Code Lists", 1)
D.body("Every dropdown, radio-button group and checkbox group with fixed values reads them from a custom code list. Create the lists before building the forms.")
for t in ["Go to User Menu › System Settings › All Settings › Extensibility › Custom Code Lists.",
          "Choose Create New Code List (or + above the list); enter the Code List ID and Name from the table below; Default Language English; Sorting Options Ascending / Code (keeps the order in the table); Save.",
          "Code List ID: letters and digits only. The tenant rejects underscores ('Code List ID can contain only alphanumeric characters') – so the IDs in this guide are written without them (ZNNWQTYPE, ZNNWQ01 …). Screenshot ZNN_FRM_Config/03.",
          "Add the values: + in the entry table header opens an inline row › Code = 2-digit sequence (01, 02 …) › Description = the value text › ✓. Click into each cell before typing; each row saves on ✓ and shows a Deactivate action (values are deactivated, not deleted). Screenshot ZNN_FRM_Config/04.",
          "Faster for long lists: create the list, then Import › Create with an Excel / CSV file of codes and descriptions (Update replaces the whole list).",
          "Limits: 100 code lists per tenant, 2,000 values per list – this guide needs " + str(len(CODE_LISTS)) + " lists."]:
    D.bullet(t)
D.table(["Code list ID", "Form", "Used by field", "Values (code 01, 02 … in this order)"],
        [[c, fid.replace("ZNN_FRM_", ""), lab, "; ".join(v)] for c, fid, lab, v in CODE_LISTS], [1.3, 0.6, 1.6, 3.5], size=6.8)

D.h("3. Step 2 – Create the Form Categories", 1)
for t in [f"Go to {FORMS_PATH} › Form Categories (setting S195).",
          "+ at the top of All Form Categories adds a root category row (Name only) › ✓. + in the Actions column of a row adds a sub-category under it › Name › ✓. Linked Forms shows how many forms use each category. Screenshot ZNN_FRM_Config/05.",
          "Create: " + "; ".join(sorted({f['cat'] for f in FORMS})) + ".",
          "Maximum 4 levels and 100 categories in total."]:
    D.bullet(t)

D.h("4. Step 3 – Set Up Form Integration", 1)
D.body("Only needed for buttons, dynamic lists and pre-fill / auto-fill. Forms without integration can be built and tested first.")
for t in ["Communication system: User Menu › System Settings › Integration › Communication Systems › create an outbound system for SAP Cloud Integration (host of the NNWW CPI tenant, OAuth 2.0 client credentials; never Basic authentication in production).",
          "Form Integration (setting S196): User Menu › System Settings › All Settings › Forms › Form Integration › Create › name ZNN_FRM_CPI › select the communication system.",
          "In the configuration choose Create for each outbound configuration (one per iFlow path, table below) › Save › Activate.",
          "After binding a configuration to a button or list in the Form Designer, choose Download Response JSON Schema and give it to the integration developer for the CPI message mapping.",
          "HTTP 523 errors at runtime usually mean the communication system's authentication is wrong."]:
    D.bullet(t)
D.table(["Outbound configuration (iFlow)", "Used as", "Does", "Target system", "Forms"], [list(i) for i in IFLOWS], [1.5, 1.0, 2.3, 1.5, 0.7], size=7.0)

D.h("5. Step 4 – Create Each Form Shell", 1)
for t in [f"Go to {FORMS_PATH} (setting S194). The list has filters Active, Inactive, Draft and Template and groups forms by category ('Default' when none) – screenshot ZNN_FRM_Config/02. Choose + (or Create New Form).",
          "New Form panel: Form ID (underscores are allowed here, unlike code lists), Name, Category (value help shows the category tree – expand and pick the sub-category), Default Language, Business Units (optional), Valid From / Valid To › Save. Screenshot ZNN_FRM_Config/06.",
          "The form opens with status DRAFT and version 1 in the Versions table (columns Version, Status, Excel Upload switch, Validity Period, Created By, Action). Only one draft at a time. Screenshot ZNN_FRM_Config/07.",
          "Optional: Business Units tab › add the units whose administrators may change the form (leave empty = all Forms administrators).",
          "Open the Form Designer with the open icon next to the version number."]:
    D.bullet(t)
D.table(["Form ID", "Name", "Category", "Case type", "Business owner"], [[f["id"], f["name"], f["cat"], f["ct"].split(" – ")[0], f["owner"]] for f in FORMS],
        [1.2, 2.0, 1.7, 0.7, 1.4], size=7.4)

D.h("6. Step 5 – Build the Layout in the Form Designer", 1)
for t in ["Controls are added only by drag-and-drop from the Control Palette onto the canvas ('Drop or add form fields here'); clicking or double-clicking a palette item does nothing. Use a normal desktop browser – browser automation tools that cannot do HTML5 drag-and-drop cannot build the layout. Screenshot ZNN_FRM_Config/08.",
          "Properties save automatically when you leave a field. If you change fields very quickly you can get 'The form control you are trying to update was changed in a concurrent session' – close the message, reselect the control and re-enter the value.",
          "For each section in the build sheet: drag a Section control from the Control Palette, set Section Title.",
          "Drag each field's control into the section in the order of the sheet; set the Properties (label, placeholder, limits, decimals, date range) and the Data Source (code list from step 1).",
          "Conditions: in Configuration tick Required / Read Only / Hidden if always true; for 'Required if …' choose Rule Configuration next to the flag and build the condition on the driving field (for example Complaint type = Taste). A hidden field that becomes visible uses the same rule on Hidden with the opposite condition.",
          "Limits: 100 controls per form, 40 controls with conditions, 20 columns per table, 0–10 initial table rows.",
          "Save often; Validate (step 10) checks the conditions."]:
    D.bullet(t)
D.h("Control settings", 2)
D.table(["Control", "Settings to make"], [[k, v] for k, v in CONTROL_SETTINGS.items()], [1.3, 5.7], size=7.4)

for n, f in enumerate(FORMS, 1):
    D.h(f"6.{n} Build sheet – {f['id']} {f['name']}", 2)
    rows, k = [], 0
    for title, fields in f["sections"]:
        rows.append(["", f"SECTION: {title}", "Section", "", "Section Title = " + title.split('. ', 1)[-1]])
        for label, ctrl, values, req, note in fields:
            k += 1
            src = FIELD_SOURCE.get((f["id"], label), values if ctrl not in LIST_CTRLS else "")
            if ctrl in ("Text", "Number", "Date", "Table", "Attachment", "Paragraph", "Text Area", "Checkbox"):
                src = values
            rows.append([str(k), label, ctrl, src, req])
    D.table(["#", "Label", "Control", "Data source / properties", "Required / rule (Rule Configuration)"], rows, [0.3, 1.6, 0.8, 2.6, 1.7], size=6.6)

D.h("7. Step 6 – Dynamic Data Sources and Pre-fill / Auto-fill", 1)
for t in ["Dynamic list: select the dropdown / radio / checkbox-group control › Data Source = Dynamic › Dynamic Data Source › choose the outbound configuration › iFlow Input (case, user or form fields, e.g. case premise) › Save. The list loads only when its required inputs are filled; each item needs a unique key without commas.",
          "Pre-fill (runs when a new form opens, one per version): More › Auto-Fill Actions › Create › Pre-Fill Action › name › outbound configuration › iFlow Input and iFlow Output fields › Save.",
          "Auto-fill (runs when an input field changes, up to 20 per version): same path › Auto-Fill Action. If two actions share an input field only the first in the list runs – order them.",
          "If Auto-Fill Actions are not available in the tenant (IF-D08), add a secondary button 'Load from S/4' bound to the same outbound configuration instead."]:
    D.bullet(t)
def _bind(values, note):
    m = re.search(r"(ZNN_FRM_[A-Z_]+)", note)
    if not m:
        return None
    if values.startswith("Dynamic"):
        return ("Dynamic list", m.group(1))
    if "Pre-fill" in note:
        return ("Pre-fill", m.group(1))
    if "Auto-fill" in note:
        return ("Auto-fill", m.group(1))
    return None
BIND = [[area_of(f), lab] + list(b) for f in FORMS for _, fields in f["sections"] for lab, ctrl, values, req, note in fields if (b := _bind(values, note))]
D.table(["Form", "Field", "Type", "Outbound configuration"], BIND, [0.6, 2.6, 1.2, 2.6], size=7.2)

D.h("8. Step 7 – Buttons", 1)
for t in ["Save, Reset and Cancel are on every form. Choose + at the bottom right of the canvas for each custom button – it adds a button with Display ID BUTTON-1 and text 'Button'; in Button Configuration set Display ID (e.g. BTN_VISIT), Text, Style (Primary for the main action) and Description. Screenshot ZNN_FRM_Config/08.",
          "Select the button › Button Configuration › Add Integration › choose the outbound configuration › tick Is Post Action for buttons that create or change data in S/4 or Cityworks (the form becomes read-only after success) › iFlow Input (case, user, form fields) › iFlow Output (form fields that receive the S/4 number or result) › Save.",
          "Set Hidden / Disabled rules (gear icon next to each flag) so the button shows only when the condition in the table is met.",
          "Download Response JSON Schema for the integration developer."]:
    D.bullet(t)
D.table(["Form", "Button", "Action", "Show / enable when"], [[area_of(f)] + list(b) for f in FORMS for b in f["buttons"]], [0.6, 1.4, 3.2, 1.8], size=7.0)

D.h("9. Step 8 – Variants and Read-Only Condition", 1)
for t in ["Variants: in the Form Designer open the Default Variant dropdown › Create › name › assignment rule (e.g. user's business role = Water Quality) › Save. Order the variants with Move Up / Down – the first variant whose rule is true is used.",
          "In a variant you can change only each control's Configuration (Required, Read Only, Hidden) – not add or remove controls. Build all sections in the default layout, then hide the specialist section in the agent variant and show it in the specialist variant.",
          "Form read-only condition: More › Form Read-Only Condition › condition blocks on case and user fields (e.g. case status = Completed or Closed).",
          "Self-Service Form Edit Rules: leave empty (no self-service variants at go-live; decision IF-D07)."]:
    D.bullet(t)
D.table(["Form", "Variant", "Who / rule"], [[area_of(f), a, b] for f in FORMS for a, b in f["variants"]], [0.6, 1.8, 4.6], size=7.2)

D.h("10. Step 9 – Validate", 1)
D.body("Choose Validate in the Form Designer. Fix every message (missing code list, condition on a deleted control, button without integration) before activating.")

D.h("11. Step 10 – Form Service Validations and Determinations", 1)
for t in ["Go to User Menu › System Settings › All Settings › Extensibility › Extensibility Administration › Form Service › select the form.",
          "Validations tab › Create › Using Forms: header (name, description) › condition blocks (field, operator, value or other field; add OR blocks) › action = Error (blocks save) or Warning › message text (type { to insert field values) › Save and activate.",
          "Determinations tab: build value rules (default, propose or mandate a value) the same way – e.g. case priority or category from a form field.",
          "Rules that set case fields (priority, status Z3, category) may need a case-level determination or Autoflow instead – check during the build (verify)."]:
    D.bullet(t)
D.table(["Form", "Rule to build"], [[area_of(f), r] for f in FORMS for r in f["rules"]], [0.6, 6.4], size=7.2)

D.h("12. Step 11 – Activate and Link to the Case Type", 1)
for t in [f"{FORMS_PATH} › select the form › Versions › Actions on the draft › Activate (set the validity start). Only one active version per validity period; later changes go into a new version.",
          "Switch on the feature on the case type: User Menu › System Settings › All Settings › Cases › Case Types › select the case type › Version Details › Create new version (active versions are read-only) › tab General › Features Settings › switch on Forms (next to Case Hierarchy, Task Management, Business Documents, Business Information Extraction, Complaint Item – screenshot ZNN_FRM_Config/01) › Activate the case-type version.",
          "Link the form to the case type in the form determination rules: User Menu › System Settings › All Settings › Cases › Form Determinations. It is a rule table with columns Sequence, Case Type, Priority Code, Source Code → Form (confirmed in the demo tenant – screenshot ZNN_FRM_Config/09). + adds a rule row; '*' means any value; Import from Excel loads many rows at once. Enter one row per case type (Case Type = e.g. ZWQL, Priority and Source = *, Form = ZNN_FRM_WQ) › ✓ › Activate the rule table (View Versions shows earlier rule versions).",
          "Only active forms can be chosen in the Form column – with only draft forms the value list is empty (confirmed). So activate the form version first, then add the determination row.",
          "Use Priority Code / Source Code only if a case type needs different forms by channel or priority; NNWW uses one form per case type (rows with * for both). Order rows by Sequence – the first match wins.",
          "Repeat for all seven case types (seven rows in one rule table)."]:
    D.bullet(t)

D.h("Demo tenant build (my1003358, 9 December 2026)", 2)
D.body("Prototype build of ZNN_FRM_WQ to confirm the screens. Fictitious values only; nothing activated.")
D.table(["Object", "State in demo tenant", "Next"], [
    ["Code lists ZNNWQTYPE (9 values), ZNNWQ01 (6), ZNNWQ02 (5)", "Created", "Create ZNNWQ03 – ZNNWQ12 (or import)"],
    ["Form categories NNWW Regulatory › Water Quality", "Created", "—"],
    ["Form ZNN_FRM_WQ – NNWW Water Quality Complaint Intake", "Draft, version 1; footer button BTN_VISIT 'Request field visit' (no integration yet)", "Drag sections and controls in a desktop browser; Validate; Activate"],
    ["Cases › Form Determinations", "Opened; no rule saved (form not active)", "Add row ZWQL / * / * → ZNN_FRM_WQ after activation; Activate rules"],
    ["Case type with Forms switched on", "Not changed", "Create new version of the demo case type, switch on Forms, Activate"],
], [2.4, 2.6, 2.0], size=7.2)

D.h("13. Step 12 – Test", 1)
for i, t in enumerate(TEST_STEPS, 1):
    D.bullet(t, f"{i}.")
D.table(["Form", "Test cases (from the design)"], [[area_of(f), "; ".join(f"{a} {b}" for a, b, _ in f["tests"])] for f in FORMS], [0.6, 6.4], size=7.0)

D.h("14. Step 13 – Transport to Test and Production", 1)
D.table(["#", "Step", "How"], [list(r) for r in TRANSPORT], [0.4, 1.4, 5.2], size=7.4)

D.h("15. Build Checklist per Form", 1)
for t in ["Code lists created and values checked", "Category assigned", "Form shell and draft version created", "All sections and controls built; conditions set",
          "Dynamic lists / pre-fill / auto-fill bound (or 'Load from S/4' fallback)", "Buttons with integration and show rules", "Agent and specialist variants with role rules",
          "Read-only condition", "Validate clean", "Form Service validations and determinations active", "Version activated; case type linked; Forms tab visible",
          "Test cases passed (success and error responses)", "Included in the change project"]:
    D.bullet(t, "☐")

D.save(OUT)
print(OUT, len(CODE_LISTS), "code lists")
