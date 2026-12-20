# -*- coding: utf-8 -*-
"""NNWW - SCv2 note templates for the Interaction Log and for cases: setup guide + one HTML template file per contact reason.

SAP source: Solution Guide for SAP Service Cloud Version 2 (2026-11-04), §18.3 Create Note Template, §18.4 Use Note Template,
§18.5 Rich Text Editor, §18.2 Assign Note Types (same text in §46.5-46.8). SAP documents the use of note templates in Case notes.
The Interaction Log is not named, so its support is checked in the test tenant first (step T1).
Contact reasons: NNWW Contact Reporting and Agent Activity Setup Guide v1.0 (CR_BILL ... CR_OTH).

Usage: python tools/build_nnww_scv2_note_templates.py
"""
import os, sys, html
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VER, DATE = "v1.0", "19 December 2026"
LD = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
OUT = os.path.join(LD, f"NNWW_SCv2_Interaction_Log_Note_Templates_Guide_{VER}.docx")
HTML_DIR = os.path.join(LD, "Note Templates")
SET = "User Menu › System Settings › All Settings"

# common lines at the top and the end of every template
TOP = ["Caller", "Identity checked (how)"]
END = ["Told the customer", "Follow-up (case ID, order, callback date)"]

# reason ID, template name, contact reason, lines in the middle
TEMPLATES = [
    ("CR_BILL", "NT-BILL Bill question", "Bill question", ["Bill date / amount asked about", "Question", "What I explained"]),
    ("CR_HBL", "NT-HBL High bill", "High bill", ["Bill period and amount", "Usage compared with last year (from Meter Reading)", "Leak or change at the premise (customer says)",
                                                "Read checked (actual / estimated)", "Next step (re-read, meter test, adjustment case)"]),
    ("CR_PAY", "NT-PAY Payment or payment plan", "Payment or payment plan", ["Request (payment found? / ways to pay / more time)", "Balance and due date",
                                                                             "Plan or promise to pay offered (amount, dates)", "Customer agreed (yes / no)"]),
    ("CR_COL", "NT-COL Disconnection or reconnection", "Disconnection or reconnection", ["Notice or disconnection date", "Amount needed to avoid or restore",
                                                                                        "Payment or arrangement made", "Reconnection order requested (yes / no)", "Medical or hardship mentioned (yes / no)"]),
    ("CR_ADJ", "NT-ADJ Adjustment or refund", "Adjustment or refund", ["Type (leak adjustment, fee, credit, refund)", "Period and amount asked",
                                                                      "Documents needed from the customer", "Policy rule explained"]),
    ("CR_MOV", "NT-MOV Start, stop or transfer service", "Start, stop or transfer service", ["Request (move-in, move-out, transfer)", "Premise address",
                                                                                             "Date requested", "Final / start read arranged", "Deposit or same-party-in check result"]),
    ("CR_ACC", "NT-ACC Change of customer data", "Change of customer data", ["Data changed (name, phone, e-mail, mailing address, authorized person)",
                                                                            "Old value checked, new value entered", "Proof received (if needed)"]),
    ("CR_INC", "NT-INC Leak, main break or no water", "Leak, main break or no water", ["Location (address, nearest cross street)", "What the caller sees",
                                                                                      "Since when", "Danger to people or property (yes / no)", "Passed to dispatch / order number"]),
    ("CR_FLD", "NT-FLD Field visit", "Field visit", ["Request (appointment, pressure, turn on, visit status)", "Order number", "Date and time window agreed",
                                                    "Access notes (dog, gate, meter location)"]),
    ("CR_MTR", "NT-MTR Meter or usage data", "Meter or usage data", ["Request (reading, AMI alert, meter test)", "Read given by the customer (value, date)",
                                                                    "Reading reason used (02 / 09 / 10)", "Result"]),
    ("CR_WQL", "NT-WQL Water quality", "Water quality", ["Problem (color, taste, smell, lead, illness)", "Since when, which taps", "Others in the area affected (yes / no)",
                                                        "Illness reported (yes / no) – if yes, follow the escalation rule", "Sample or visit arranged"]),
    ("CR_NSV", "NT-NSV New service or backflow", "New service or backflow", ["Request (new connection, backflow test)", "Address / parcel", "Applicant type (owner, builder, plumber)",
                                                                            "Documents or fees explained"]),
    ("CR_POR", "NT-POR Customer portal", "Customer portal", ["Problem (login, registration, page error)", "Browser / device", "Steps tried with the customer", "Solved (yes / no)"]),
    ("CR_CMP", "NT-CMP Complaint", "Complaint", ["About (service, staff, policy)", "Customer's words (short)", "What the customer wants", "Complaint case created (ID)"]),
    ("CR_OTH", "NT-OTH Other", "Other", ["Request in the customer's words", "Why no other reason fits"]),
]


def template_html(name, reason, lines):
    rows = "".join(f"<p><strong>{html.escape(l)}:</strong>&nbsp;</p>\n" for l in TOP + lines + END)
    return (f"<!-- NNWW note template {html.escape(name)} - contact reason {html.escape(reason)} -->\n"
            f"<p><strong>{html.escape(reason.upper())}</strong></p>\n{rows}")


os.makedirs(HTML_DIR, exist_ok=True)
for rid, name, reason, lines in TEMPLATES:
    with open(os.path.join(HTML_DIR, name.split(" ")[0] + ".html"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write(template_html(name, reason, lines))

# ================================================================== document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Interaction Log Note Templates", f"{VER}  |  {DATE}")
D.title("Note Templates for the Interaction Log", "One template per contact reason, so every agent writes the same short note",
        "Newport News Waterworks – SAP Service Cloud V2")
D.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 Interaction Log Note Templates Guide {VER} ({DATE})"],
    ["Purpose", "Set up note templates so agents fill a fixed structure instead of typing free text. One template per contact reason (15)."],
    ["SAP source", "Solution Guide for SAP Service Cloud Version 2 (2026-11-04): §18.2 Assign Note Types, §18.3 Create Note Template, §18.4 Use Note Template, "
                   "§18.5 Rich Text Editor (the same text is in §46.5–46.8)."],
    ["NNWW source", "Contact Reporting and Agent Activity Setup Guide v1.0 (contact reasons CR_BILL … CR_OTH); BPD-09 Agent Desktop."],
    ["Files", "The 15 template files are in Latest Docs › Note Templates (NT-BILL.html … NT-OTH.html). Upload them in step S5."],
], [1.4, 5.6], size=8.3)

D.h("1. What SAP Supports – Read This First", 1)
D.body("SAP's Solution Guide describes note templates for notes in Cases: 'You can use the note template while creating notes in Cases.' The Interaction Log "
       "(the right-hand panel of the Agent Desktop) is not named. In the screenshot from the test tenant, the Interaction Log notes editor shows no 'Add Template' "
       "icon. It is also the older editor (font family and size lists); SAP has announced a new e-mail and notes editor with AI functions (Release Watch v1.2).")
D.body("Checked in the test tenant on 19 December 2026: in Note Templates the Object Type list offers only Case and the Channel Type list only Note. "
       "So the Interaction Log cannot use note templates in the current release. Decision: the 15 templates are created for Case notes, and the Interaction Log "
       "uses the fallback in section 5 (no development). Check again when SAP's new notes editor is switched on (Release Watch).", bold_lead="Result.")

D.h("2. Prerequisites", 1)
D.table(["Step", "What", "How"], [
    ["P1", "Feature switch", f"{SET} › Feature Activation Hub: switch on the note template feature (SAP: 'enable the toggle from Feature Activation Hub'). "
                             "Also check whether the new notes editor is offered there and switch it on in the test tenant only."],
    ["P2", "Applications in the roles", "Add to the admin role: sap.crm.templateservice.uiapp.templateAdmin (templates in admin settings). Add to the agent roles: "
                                        "sap.crm.templateservice.uiapp.template (the template selector). Business service: sap.crm.service.templateService."],
    ["P3", "Note type for interaction notes", f"{SET} › Data Administration › Note Types Assignment: check which note type the phone call / interaction service uses. "
                                              "Keep it Internal; Updatable By Self; Deletable By None (agents may correct their own note, nobody deletes it)."],
], [0.5, 1.6, 4.9], size=7.6)

D.h("3. Create the Templates", 1)
D.table(["Step", "What", "How"], [
    ["S1", "Open the settings", f"{SET} › Data Administration › Note Template."],
    ["S2", "Create", "Choose Create at the top of the Templates list."],
    ["S3", "Name", "Template Name = the name in table 4 (for example 'NT-HBL High bill'). The NT code first keeps the list in the same order as the contact reasons."],
    ["S4", "Type fields", "Template Type = Response Template; Object Type = Case; Channel Type = Note. Checked in the test tenant on 19 December 2026: Object Type "
                          "offers only Case and Channel Type only Note. There is no assignment step: a saved template is offered in every Case note to agents "
                          "with the template app (limit it only with Business Restrictions)."],
    ["S5", "Layout file", "Documents tab: upload the HTML file (for example NT-HBL.html). Check it in the Viewer tab."],
    ["S6", "Placeholders (optional)", "Placeholder tab lists the fields of the object, written as {{technicalName}}. The NNWW files have none, so they work on "
                                      "every object. Add a placeholder only after testing it."],
    ["S7", "Restrict (optional)", f"Business Restrictions: {SET} › Emails › Templates › Business Restrictions › add the organizational units. A template without "
                                  "an organizational unit is open to all agents. NNWW: no restriction (all customer service teams use all 15)."],
    ["S8", "Save", "Save. Repeat for the 15 templates. Changes are shown in the Changes tab."],
], [0.5, 1.4, 5.1], size=7.6)

D.h("4. The 15 Templates", 1)
D.body("Every template starts with Caller and Identity checked and ends with Told the customer and Follow-up. The middle lines depend on the reason. "
       "The agent writes after each label and deletes lines that do not apply.")
D.table(["Contact reason", "Template", "Lines in the middle"],
        [[f"{rid} {reason}", name, "; ".join(lines)] for rid, name, reason, lines in TEMPLATES], [1.6, 1.8, 3.6], size=7.0)
D.h("Example – NT-HBL High bill (what the agent sees)", 2)
for l in TOP + TEMPLATES[1][3] + END:
    D.bullet(f"{l}:")
D.h("Writing rules (training)", 2)
for t in ["Facts only, short. No opinions about the customer.",
          "Never write full card or bank numbers, passwords, Social Security numbers or medical details beyond 'illness reported – yes'.",
          "The contact reason is selected in its own field. The template supports the note; it does not replace the reason.",
          "If a case is created, write the case ID in Follow-up. The case gets its own note from the same template."]:
    D.bullet(t)

D.h("5. Interaction Log – Test and Fallback", 1)
D.table(["Step", "Check", "Result and action"], [
    ["T1", "Interaction Log offers templates", "Result 19 December 2026: no – Object Type offers only Case. Repeat the check after each SAP release and when the new "
                                              "notes editor is switched on: Note Templates › Create › Object Type list, and Interaction Log › Notes › 'Add Template' icon."],
    ["T2", "Not offered – fallback (no development)", "a) Knowledge article KB-NT-001 'Note templates for the Interaction Log' (HTML file in Latest Docs › Note Templates; "
                                                     "Word copy NNWW_SCv2_KB_Article_Note_Templates_v1.0) in the Knowledge tab next to the Interaction Log; "
                                                     "the agent copies the block for the reason into the note. "
                                                     "b) Capture the most important lines as fields on the Interaction Log form (adaptation): Identity checked "
                                                     "(yes / no), Outcome (solved / follow-up / transferred), Callback date. Fields can be reported; note text cannot. "
                                                     "c) When a case is created from the call, use the Case note template there. "
                                                     "d) Ask SAP for template support in the Interaction Log (SAP Customer Influence)."],
    ["T3", "Case notes", "Case › Notes › Add › select the note type › Add Template › choose the template › Save (SAP §18.4)."],
    ["T4", "Widget interactions", "Calls from the phone widget: check that the note and template work the same way (SAP says form changes in the Interaction Log "
                                  "may not apply to widget interactions – KBA 3573613, Contact Reporting guide)."],
    ["T5", "Sign-off", "Customer Service lead reads 10 notes per reason after one week of UAT; changes go into the HTML files and are uploaded again."],
], [0.5, 1.6, 4.9], size=7.4)

D.h("6. Owners and Change", 1)
D.table(["Item", "Owner"], [
    ["Template text", "Customer Service lead (business owner)"],
    ["Upload, restrictions, feature switch", "SCv2 administrator"],
    ["New contact reason", "Add a template with the same NT code at the same time (Contact Reporting guide, section 3)"],
    ["Transport", "Templates are settings: create them in the test tenant, check, then create or transport them to production in the same change"],
], [2.4, 4.6], size=8.0)

D.save(OUT)
print(OUT)
print(HTML_DIR, len(TEMPLATES), "html files")
