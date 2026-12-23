# -*- coding: utf-8 -*-
"""Word document: Case Type Build Sheets (NNWW, SAP Service Cloud V2).
One build sheet per NNWW case type. The administrator creates each case type in the tenant by COPYING the SAP
template (INQY "Sample Case Type for Invoice Inquiry" in the test tenant), screen by screen.
NNWW values come from NNWW_SCv2_Case_Management_and_Extensibility_Design_v1.3 (the design document).
Catalog IDs, party schema and service level rows come from NNWW_SCv2_Service_Catalog_Configuration_Workbook_v1.1.
Screen behaviour is checked against the Solution Guide for SAP Service Cloud Version 2, November 2026 edition.
Where the design gives no value, the sheet says "not in the design - propose" or "[confirm]".
Usage: python tools/build_nnww_case_type_build_sheets.py   (PYTHONPATH=tools)
"""
import os
import re
import sys
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph
from nnww_docx_style import BrandedDoc, ALT_FILL, GREEN_DARK

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs",
                   "NNWW_SCv2_Case_Type_Build_Sheets_v1.1.docx")
VERSION = "1.1"
DATE = "23 December 2026"
DATE_10 = "22 December 2026"
DESIGN = "NNWW_SCv2_Case_Management_and_Extensibility_Design_v1.3"
WBOOK = "NNWW_SCv2_Service_Catalog_Configuration_Workbook_v1.1"
SEEN_FILL = "EAF1FB"
WARN_FILL = "FDF2E9"
BOX = "\u2610"
W = 7.0
INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`)")

P_CASETYPES = "User Menu > System Settings > All Settings > Cases > Case Types"
P_STATDICT = "User Menu > System Settings > All Settings > Cases > Status Dictionary"
P_STATSCH = "User Menu > System Settings > All Settings > Cases > Status Schema"
P_PARTYROLES = "User Menu > System Settings > All Settings > Party Processing > Party Roles"
P_PARTYSCH = "User Menu > System Settings > All Settings > Cases > Party Schema"
P_CLR = "User Menu > System Settings > All Settings > Extensibility > Code List Restrictions"
P_CATDEF = "User Menu > System Settings > All Settings > Service Catalogs > Catalog Definition"
P_SL = "User Menu > System Settings > All Settings > Cases > Service Levels"
P_SLD = "User Menu > System Settings > All Settings > Cases > Service Level Determination"
P_RTT = "User Menu > System Settings > All Settings > Cases > Case Routing to Team"
P_APPR = "User Menu > System Settings > All Settings > Business Flow > Approval"
P_AUTO = "User Menu > System Settings > All Settings > Business Flow > Autoflow"
P_FORMS = "User Menu > System Settings > Forms"
P_BIE = "User Menu > System Settings > All Settings > AI Configuration > Generative AI > Business Information Extraction"
P_EXT = "User Menu > System Settings > All Settings > Extensibility > Extensibility Administration"

# ---------------------------------------------------------------- design reference converter
# The design extraction cites table rows as TtRr (table t, row r) and paragraphs as Pn. The reader sees the
# design section instead: "§2.2 r1" = design section 2.2, row 1 of its table.
T_SEC = {0: "doc control", 1: "1", 2: "2.2", 3: "2.3", 4: "2.4", 5: "2.4", 6: "2.5", 7: "2.6", 8: "2.6", 9: "2.6",
         10: "2.6", 11: "2.6", 12: "2.6", 13: "2.7", 14: "2.8", 15: "3.1", 16: "3.2", 17: "3.3", 18: "3.4",
         19: "3.5", 20: "3.6", 21: "3.7", 22: "3.8", 23: "4", 24: "4", 25: "5"}
P_SEC = [(5, "1"), (8, "2.1"), (16, "2.2"), (19, "2.3"), (23, "2.4"), (26, "2.5"), (29, "2.6"), (42, "2.7"),
         (44, "2.8"), (47, "3.1"), (51, "3.2"), (53, "3.3"), (57, "3.4"), (61, "3.5"), (65, "3.6"), (69, "3.7"),
         (73, "3.8"), (77, "4"), (81, "5")]


def _psec(n):
    s = "1"
    for start, sec in P_SEC:
        if n >= start:
            s = sec
    return s


def D(text):
    """Turn design IDs (T2R1C8, T13R5, P10, FIG1) into design section references."""
    text = re.sub(r"\bT(\d+)R(\d+)(?:C\d+)?\b", lambda m: f"§{T_SEC[int(m.group(1))]} r{m.group(2)}", text)
    text = re.sub(r"\bT(\d+)\b", lambda m: f"§{T_SEC[int(m.group(1))]}", text)
    text = re.sub(r"\bP(\d+)\b", lambda m: f"§{_psec(int(m.group(1)))}", text)
    return text.replace("FIG1", "Fig. 1")


def runs(p, text, size=None, bold=False, color=None):
    for part in INLINE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2]); r.bold = True
        elif part.startswith("`") and part.endswith("`"):
            r = p.add_run(part[1:-1]); r.font.name = "Consolas"
        else:
            r = p.add_run(part); r.bold = bold or None
        if size:
            r.font.size = Pt(size)
        if color is not None:
            r.font.color.rgb = color
    return p


class Sheets:
    def __init__(self):
        self.d = BrandedDoc("NNWW  |  SCv2 Case Type Build Sheets", f"v{VERSION}  |  {DATE}")
        self.doc = self.d.doc
        self.width = W

    # -- sections
    def landscape(self):
        s = self.doc.add_section(WD_SECTION.NEW_PAGE)
        s.orientation = WD_ORIENT.LANDSCAPE
        s.page_width, s.page_height = Inches(11), Inches(8.5)
        self.width = 9.5

    def portrait(self):
        s = self.doc.add_section(WD_SECTION.NEW_PAGE)
        s.orientation = WD_ORIENT.PORTRAIT
        s.page_width, s.page_height = Inches(8.5), Inches(11)
        self.width = W

    # -- blocks
    def h1(self, text, new_page=True):
        p = self.d.h(text, 1)
        p.paragraph_format.page_break_before = new_page or None
        return p

    def h2(self, text, new_page=False):
        p = self.d.h(text, 2)
        p.paragraph_format.page_break_before = new_page or None
        p.paragraph_format.keep_with_next = True
        return p

    def h3(self, text):
        p = self.d.h(text, 3)
        p.paragraph_format.keep_with_next = True
        return p

    def para(self, text, size=None, italic=False):
        p = self.doc.add_paragraph()
        runs(p, text, size=size)
        if italic:
            for r in p.runs:
                r.italic = True
        return p

    def bullet(self, text, size=None):
        p = self.doc.add_paragraph(style="List Bullet")
        runs(p, text, size=size); p.paragraph_format.space_after = Pt(2)
        return p

    def ref(self, text):
        body = self.doc.element.body
        last = body[-2] if body[-1].tag == qn("w:sectPr") else body[-1]
        if last.tag == qn("w:p") and not "".join(last.itertext()).strip():
            prev = last.getprevious()
            last.getparent().remove(last)
            if prev is not None and prev.tag == qn("w:tbl"):
                for pp in prev.findall(".//" + qn("w:tr"))[-1].iter(qn("w:p")):
                    Paragraph(pp, None).paragraph_format.keep_with_next = True
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        r = p.add_run("Ref: " + text); r.font.size = Pt(7.5); r.italic = True
        r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
        p.paragraph_format.space_after = Pt(6)
        return p

    def table(self, headers, rows, widths, size=8, keep=None, ref_col=None):
        t = self.d.table(headers, [[""] * len(headers) for _ in rows], widths, size=size)
        for ri, row in enumerate(rows, 1):
            for ci, val in enumerate(row):
                p = t.rows[ri].cells[ci].paragraphs[0]
                for r in list(p.runs):
                    r._r.getparent().remove(r._r)
                txt = str(val)
                if ref_col is not None and ci == ref_col:
                    runs(p, D(txt), size=size - 1, color=RGBColor(0x55, 0x55, 0x55))
                else:
                    runs(p, txt, size=size)
        for r in t.rows:
            r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if keep is None:
            keep = "all" if len(rows) <= 14 else "last"
        keep_rows = t.rows if keep == "all" else t.rows[-3:]
        for r in keep_rows[:-1] if keep == "all" else keep_rows:
            for c in r.cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = True
        return t

    def box(self, title, lines, fill=ALT_FILL):
        t = self.doc.add_table(rows=1, cols=1)
        t.style = "Table Grid"; t.autofit = False
        c = t.rows[0].cells[0]; c.width = Inches(self.width)
        self.d.shade(c, fill)
        p = c.paragraphs[0]
        r = p.add_run(title); r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = GREEN_DARK
        p.paragraph_format.space_after = Pt(3)
        for ln in lines:
            q = c.add_paragraph()
            q.paragraph_format.left_indent = Inches(0.18)
            q.paragraph_format.first_line_indent = Inches(-0.14)
            q.paragraph_format.space_after = Pt(2)
            runs(q, "•  " + ln, size=8.5)
        for gc in t._tbl.tblGrid.findall(qn("w:gridCol")):
            gc.set(qn("w:w"), str(int(self.width * 1440)))
        t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def seen(self, lines):
        return self.box("What you see in the tenant (walkthrough 22 December 2026)", lines, fill=SEEN_FILL)


# ================================================================ NNWW data
SCHEMAS = {
    "ZA": ("ZA Standard", "01, 02, 04, Z1, Z3, (Z8), 05, 06"),
    "ZF": ("ZF Field", "01, 02, 04, Z1, Z2, Z5, (Z8), 05, 06"),
    "ZR": ("ZR Regulatory", "01, 02, 04, Z1, Z2, Z3, Z5, Z6, Z7, (Z8), 05, 06"),
}

# Steps kept from INQY phase 3 "Resolution" (tenant). Tuple: (step, type, mandatory, note, ref)
KEEP_CLOSE = [
    ("Add Resolution Details", "Input [confirm]", "No (as INQY)",
     "Kept from INQY. Agent writes the resolution notes.", "FIG1; Tenant"),
    ("Classify… (full name as in INQY)", "[confirm in tenant]", "Keep *",
     "Kept from INQY. The reason code at close. Values from the resolution catalog if OP-05 is decided (section 6).",
     "FIG1; section 6"),
    ("Case Complete Notification", "Autoflow [confirm]", "Keep *",
     "Kept from INQY. Completion e-mail. Point the autoflow rule to the NNWW **resolution** e-mail template.",
     "T14R5; T13R12; SG p.721"),
    ("Send Survey", "Feedback", "Propose No",
     "Kept from INQY. Pick the NNWW survey. Not in the design – propose: not mandatory, so a case can close "
     "without a survey [confirm].", "T14R5; T13R12; SG p.474"),
]


def close(phase, extra=None, keep=True):
    rows = list(extra or [])
    if keep:
        rows += [(phase,) + k for k in KEEP_CLOSE]
    return rows


# Case types. flow rows: (phase, step, step type, mandatory, precondition / note, design ref)
CT = []


def ct(**kw):
    CT.append(kw)


ct(code="ZBIL", name="Billing inquiry", row="T2R1", schema="ZA", catalog="NNWW_BP", cat_l1="BP_BILL",
   sl="SL-STD", sl_rows="Seq 17 (Urgent → SL-STD-H), Seq 18 (catch-all → SL-STD)", team="Customer Service Center → Billing",
   res="R1, R2", channels="Phone, e-mail, chat, portal",
   cats="Bill explanation, estimated bill, rates and charges, sewer / solid-waste charges, paperless bill",
   s4="Invoices, bill amount, consumption (federated)", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details", "Input", "No",
        "Kept from INQY (renamed fields). Bill period and the customer's question.", "T3R2; Tenant"),
       ("1 Information Gathering", "Verify identity", "To-Do", "Propose No",
        "Not in the design for ZBIL – propose (same as ZHBL).", "T7R1"),
       ("2 Review Request", "Review bill and consumption in Customer Hub", "To-Do", "No",
        "Rename INQY \"Verify Invoice Status\". Invoices and consumption are federated from S/4.", "T2R1C8; T3R2"),
       ("2 Review Request", "Explain the bill (knowledge article, AI summary)", "To-Do", "No",
        "Not in the design as a step – propose. R2 uses knowledge and AI summary.", "T3R2"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "BP_BILL (catalog NNWW_BP)", "WB 3.1"),
            ("Autoflows", "Generic only: SLA breach → supervisor; completion → e-mail + survey; category change → re-route",
             "T14R5"),
            ("Extension fields", "contract account, premise, division, callback date", "T14R1"),
            ("Approvals / forms / mashups", "None in the design", "–")],
   tests=["Create a ZBIL case from a phone call. Category list shows NNWW_BP only. Status list = ZA.",
          "Check the service level: SL-STD (catch-all row).",
          "Run the flow to the end. The completion e-mail and the survey are sent."],
   opens=["Most bill questions stay first-contact with no case (R1). Which ones get a case is open (design §5 #1).",
          "Portal channel: the portal is Avertra MiPortal (SEW decommissioned). Self-Service stays No (OP-04)."])

ct(code="ZHBL", name="High bill / usage investigation", row="T2R2", schema="ZF", catalog="NNWW_BP", cat_l1="BP_HBL",
   sl="SL-STD", sl_rows="Seq 17, Seq 18 (catch-all → SL-STD)", team="Billing; Metering & AMI", res="R2, R4, R5",
   channels="Phone, e-mail, AMI alert", cats="High bill, leak suspected, continuous flow, estimated read dispute",
   s4="Consumption, AMI ping / on-demand read, Sentryx usage mashup", design_flow=True,
   flow=[
       ("1 Information gathering", "Capture bill period and customer statement", "Input", "No",
        "Rename INQY \"Capture Issue Details\".", "T7R1"),
       ("1 Information gathering", "Verify identity", "To-Do", "No", "", "T7R1"),
       ("1 Information gathering", "Sentryx hourly usage", "Mashup", "No",
        "**[confirm]** Sentryx AMI determination was removed (design document control and §3.5). Build only if "
        "the Sentryx mashup is still wanted (OP-CT-06).", "T7R1; T14R6"),
       ("2 Analysis", "Compare billed consumption (12 cycles)", "To-Do", "No", "", "T7R2"),
       ("2 Analysis", "Set category (leak / read / rate)", "Assignment", "No", "", "T7R2"),
       ("2 Analysis", "Request on-demand AMI read", "Autoflow", "No", "", "T7R2"),
       ("3 Resolution", "Create ZADJ subcase (adjustment)", "To-Do", "No",
        "Precondition: adjustment needed (branch). Precondition field not in the design – propose category L2 or "
        "an extension field [confirm]. Subcase via Case Hierarchy.", "T7R3"),
       ("3 Resolution", "Create field service order (field check)", "To-Do", "No",
        "Precondition: field check needed (branch). Design says \"S/4 order\"; R5 uses an SCv2 service order "
        "from the case [confirm]. Status Z2 / Z5 by autoflow.", "T7R3; T3R5"),
       ("3 Resolution", "Explain to the customer", "To-Do", "No", "Precondition: explanation only (branch).", "T7R3"),
       ("4 Communication", "Request high-bill letter", "[confirm] (letter request D3 / D7)", "No",
        "Step type not in the design. Letter request is a development (D3 / D7).", "T7R4; T14R9"),
   ] + close("4 Communication"),
   features={"Case Hierarchy": ("On (propose)", "ZHBL creates a ZADJ subcase", "T7R3")},
   rel="parent_hbl",
   related=[("Categories (L1)", "BP_HBL (catalog NNWW_BP)", "WB 3.1"),
            ("Autoflows", "On-demand AMI read; service order status → Z2 / Z5; generic rules", "T7R2; T20R4; T14R5"),
            ("Extension fields", "contract account, premise, installation, meter/device no., AMI alert type, "
             "S/4 order no. and status, letter type, callback date", "T14R1"),
            ("Mashups / integration", "Sentryx usage [confirm]; AMI alert creates the case (S/4 event, D4)", "T14R6; T14R8"),
            ("Letters", "High-bill follow-up letter (D3 / D7)", "T14R9")],
   tests=["Create a ZHBL case. Status list = ZF (has Z2, Z5).",
          "Branch adjustment: create a ZADJ subcase. It shows under the ZHBL case.",
          "Branch field check: create a service order. Status goes to Z2, then Z5 when the order is confirmed.",
          "Branch explanation only: the subcase and order steps can be skipped; the phase completes."],
   opens=["Design §2.6 says \"S/4 order\" for the field check, but ZHBL is not in the service-order-from-case list "
          "(§2.8 r7). Add ZHBL to that list or use a ZFLD case [confirm].",
          "Sentryx usage mashup kept in the design although Sentryx AMI determination was removed (OP-CT-06).",
          "WB 5.3 sets no features for ZHBL. This sheet proposes Case Hierarchy On (align the workbook).",
          "WB 5.3 note: ZHBL may become a category under ZBIL (SC-D16)."])

ct(code="ZADJ", name="Bill adjustment and credit request", row="T2R3", schema="ZA", catalog="NNWW_BP",
   cat_l1="BP_ADJ", sl="SL-FIN", sl_rows="Seq 10 (ZADJ → SL-FIN)", team="Billing (approver: Billing supervisor)",
   res="R3, R2", channels="Phone, e-mail, from ZHBL",
   cats="Leak adjustment, frozen pipes, cross-meter, no-basis, courtesy credit",
   s4="Invoice reversal / rebill, manual posting (isu_c4c_v2_invoices, _manual_posting)", design_flow=True,
   flow=[
       ("1 Request", "Capture adjustment reason, amount and period", "Input", "Keep * (as INQY)",
        "Rename INQY \"Capture Issue Details\". The design makes the **fields** amount and reason mandatory "
        "(validation in custom logic, needs the SAP ticket), not the step.", "T8R1; T14R2"),
       ("2 Approval", "Request approval (threshold by amount)", "Approval", "Propose Yes",
        "Status Z3 Pending Approval (autoflow from the approval status, SST-12). Thresholds open (design §5 #3). "
        "**Deferred to ZADJ version 2** (OP-CT-16): tenant version 1 has a To-Do \"Supervisor review\", not "
        "mandatory (see H).", "T8R2; T13R11"),
       ("3 Posting", "Post invoice reversal / rebill or manual posting from Customer Hub", "To-Do", "Propose Yes",
        "Precondition: approval approved [confirm how]. S/4 posting. A mandatory step whose precondition is not met "
        "blocks the phase (SG p.475): a rejected request could not complete. Set No if rejected requests must close "
        "[confirm].", "T8R3; SG p.475"),
       ("3 Posting", "Add note with the S/4 document number", "To-Do", "No", "", "T8R3"),
       ("4 Close", "Request adjustment letter", "[confirm] (letter request D3 / D7)", "No", "", "T8R4; T14R9"),
   ] + close("4 Close"),
   features={"Case Hierarchy": ("On (propose)", "ZADJ is created as a subcase of ZHBL [confirm the toggle is "
                                "needed on the child type]", "T2R3C3; T7R3")},
   rel="child_adj",
   related=[("Categories (L1)", "BP_ADJ (catalog NNWW_BP)", "WB 3.1"),
            ("Approval", "Adjustment approval: amount threshold; approver Billing supervisor; D9 credit / refund "
             "approval", "T13R11; T24; design §5 #3"),
            ("Autoflows", "Approval status → Z3; generic rules", "T8R2; T14R5"),
            ("Extension fields", "adjustment amount, adjustment reason, contract account, letter type", "T14R1"),
            ("Validations", "Amount and reason mandatory", "T14R2"),
            ("Letters", "Adjustment letter (D3 / D7)", "T14R9")],
   tests=["Save a ZADJ case without an amount: the validation blocks it (after the custom-logic ticket).",
          "Amount above the threshold: approval request is created; status Z3.",
          "Approve: the posting step can be done; note holds the S/4 document number.",
          "Check the service level: SL-FIN (Seq 10)."],
   opens=["Approval thresholds by amount (NNWW Finance, design §5 #3).",
          "WB 5.3: build ZADJ **first** as the try-out of the catalog field.",
          "Approval step, autoflow and status Z3 deferred to ZADJ version 2 (OP-CT-16, OP-CT-17)."],
   asbuilt=[
       "**Version 1 is ACTIVE** in the test tenant (23 December 2026): status schema YA \"Account and billing cases – "
       "design ZA\", party schema ZP \"Case parties\", catalog UC_BP Billing & Payments. Version description "
       "\"Bill adjustment - version 1\".",
       "Case flow as built: 1 Request – \"Capture adjustment reason, amount and period\" (To-Do, mandatory); "
       "2 Approval – \"Supervisor review\" (To-Do, **not** mandatory); 3 Posting – \"Post reversal / rebill or "
       "manual posting\" (To-Do, mandatory) and \"Add note with the S/4 document number\" (To-Do); 4 Close – "
       "\"Add Resolution Details, Classify and Complete\" (mandatory).",
       "**Approval step not built.** The tenant offers the Approval step type, but no approval process for cases "
       "exists and the amount thresholds are open (design §5 #3). A mandatory step nobody can approve would block "
       "every case. Interim: the supervisor ticks the To-Do.",
       "**Autoflow not built.** An Autoflow step needs an autoflow rule; the tenant has none. The INQY step "
       "\"Case Complete Notification\" (AUTOFLOW) blocked activation (\"autoflowRuleId must be provided\") and "
       "was deleted.",
       "**Send Survey deleted.** The Feedback Rule list is empty; the step blocked activation "
       "(\"feedbackFlowConfigurationId must be provided\") (OP-CT-18).",
       "**Status Z3 conflict.** In this shared tenant Z3 is \"Feedback Collection\" (set by another user), not "
       "\"Pending Approval\" (OP-CT-17).",
       "Deleted INQY steps: Collect Supplier Data, Identify Severity, Verify Invoice Status. Precondition on the "
       "posting step not set (needs the approval step). Adjustment letter step not built (OP-CT-11). Case Hierarchy "
       "Off (OP-CT-10).",
       "**ZADJ version 2 (to do):** 1) agree thresholds; 2) approval process for cases ({P_APPR}); 3) status "
       "Pending Approval (new code, e.g. Z8, or reuse Z3 by agreement) in the status schema; 4) optional autoflow "
       "rule: approval status → Pending Approval ({P_AUTO}); 5) replace \"Supervisor review\" with a mandatory "
       "Approval step and set the posting precondition \"approval approved\"; 6) add Send Survey and the completion "
       "notification when a feedback flow and an autoflow rule exist.".format(P_APPR=P_APPR, P_AUTO=P_AUTO),
   ])

ct(code="ZPAY", name="Payment and arrangement", row="T2R4", schema="ZA", catalog="NNWW_BP", cat_l1="BP_PAY, BP_ARR",
   sl="SL-STD", sl_rows="Seq 17, Seq 18", team="Credit & Collections", res="R1, R2, R4",
   channels="Phone, IVR hand-off, e-mail",
   cats="Missing / misapplied payment, returned payment, promise to pay exception, instalment plan, PromisePay enrolment",
   s4="Payments, promise to pay, instalment plan, returns", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details", "Input", "No",
        "Kept from INQY. Payment date, amount and channel – propose.", "T3R2"),
       ("1 Information Gathering", "Verify identity", "To-Do", "Propose No", "Not in the design – propose.", "–"),
       ("2 Review Request", "Check payments and returns in Customer Hub", "To-Do", "No",
        "Rename INQY \"Verify Invoice Status\".", "T2R4C8"),
       ("2 Review Request", "Set up promise to pay or instalment plan in Customer Hub", "To-Do", "No",
        "Precondition: category = arrangement – propose.", "T2R4C8; T3R1"),
       ("2 Review Request", "Hand off to back office (misapplied / returned payment)", "To-Do", "No",
        "Precondition: category = missing / misapplied / returned – propose. Set status Z1.", "T3R4"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "BP_PAY, BP_ARR (catalog NNWW_BP)", "WB 3.1"),
            ("Approval", "Not in the design for ZPAY. WB has category BP_ARR_APPR \"Arrangement approval\" "
             "(Proposal) [confirm]", "WB 3.1"),
            ("S/4 events", "Instalment-plan deactivation creates / updates a case (D4); target case type not named "
             "[confirm ZPAY]", "T14R8"),
            ("Extension fields", "contract account, callback date", "T14R1")],
   tests=["Create a ZPAY case from an IVR hand-off. Category list = NNWW_BP. Status = ZA.",
          "Back-office branch: status Z1 is offered and set.",
          "Run the flow to the end."],
   opens=["No case flow in the design. The flow above is a proposal for the workshop.",
          "Which case type the instalment-plan deactivation event creates (D4) [confirm]."])

ct(code="ZCOL", name="Collections and disconnection", row="T2R5", schema="ZA", catalog="NNWW_BP", cat_l1="BP_COL",
   sl="SL-URG (reconnect) / SL-STD", sl_rows="Seq 5 (Immediate + BP_COL_RECON → SL-URG), Seq 17, Seq 18",
   team="Credit & Collections", res="R2, R3, R8", channels="Phone, walk-in, S/4 event",
   cats="Disconnection dispute, reconnection request, critical-need / medical hold, weather hold, deposit dispute",
   s4="Dunning, disconnection documents, locks, AMI remote reconnect", design_flow=True,
   flow=[
       ("1 Verify", "Check dunning, disconnection document and payments in Customer Hub", "To-Do", "No", "", "T11R1"),
       ("1 Verify", "Check critical-need alert", "To-Do", "Propose Yes",
        "Priority from critical-need alert (determination).", "T11R1; T14R3"),
       ("2 Decide", "Request approval for hold / waiver", "Approval", "No",
        "Precondition: hold or waiver asked for – propose. Deposit waiver: D9.", "T11R2; T13R11"),
       ("2 Decide", "Promise to pay (if applicable)", "To-Do", "No", "", "T11R2"),
       ("3 Execute", "AMI remote reconnect (standard) or field order", "To-Do", "No",
        "\"Field order\": ZA has no Z2 / Z5 and ZCOL is not in the service-order list [confirm].", "T11R3"),
       ("3 Execute", "Complete on reconnect confirmation", "Autoflow", "No", "R8 automated resolution.", "T11R3; T3R8"),
       ("4 Close", "Send e-mail / letter", "Autoflow [confirm]", "No", "", "T11R4"),
   ] + close("4 Close"),
   features={}, rel="none",
   related=[("Categories (L1)", "BP_COL (catalog NNWW_BP)", "WB 3.1"),
            ("Approval", "Hold / waiver; deposit waiver (D9)", "T11R2; T13R11"),
            ("Determinations", "Priority from category + critical-need alert", "T14R3"),
            ("Autoflows", "Complete on reconnect confirmation (R8); generic rules", "T11R3; T14R5"),
            ("Extension fields", "contract account, premise, division, callback date", "T14R1")],
   tests=["Create a ZCOL case, category BP_COL_RECON, priority Immediate: service level SL-URG (Seq 5).",
          "Hold request: approval is sent; status Z3.",
          "Reconnect confirmation completes the case automatically (R8)."],
   opens=["Field order from ZCOL: schema ZA has no Z2 / Z5. Use ZFLD, or move ZCOL to a schema with Z2 / Z5 [confirm].",
          "Letter from ZCOL is not in the letter list (§2.8 r9) [confirm]."])

ct(code="ZMOV", name="Move request exception", row="T2R6", schema="ZA", catalog="NNWW_CA", cat_l1="CA_MOV",
   sl="SL-STD", sl_rows="Seq 17, Seq 18", team="Customer Service Center", res="R2, R4",
   channels="Portal event (design: \"SEW portal event\"; now MiPortal), phone, e-mail",
   cats="Portal move failed, bankruptcy move-in, hydrant account, landlord / owner, deceased customer, backdated move",
   s4="Move (isu_c4c_v2_move), owner allocation (S/4 deep link)", design_flow=True,
   flow=[
       ("1 Review", "Review the portal or agent move error and the category", "To-Do", "No",
        "Bankruptcy / hydrant / owner / deceased category.", "T12R1"),
       ("2 Correct", "Guided move from Customer Hub", "To-Do", "No", "Precondition: standard move – propose.", "T12R2"),
       ("2 Correct", "Owner allocation / mass move in S/4", "Mashup", "No",
        "S/4 deep link. Precondition: owner / mass move – propose. Status Z1.", "T12R2; T14R6"),
       ("3 Confirm", "Check service order / valve status (D4)", "To-Do", "No", "", "T12R3"),
   ] + close("3 Confirm"),
   features={}, rel="none",
   related=[("Categories (L1)", "CA_MOV (catalog NNWW_CA); Portal design v1.2 adds CA_MOV_DATE and CA_MOV_RATE "
             "(new) [confirm]", "WB 3.2"),
            ("S/4 events", "Portal move exception creates the case (D4)", "T14R8"),
            ("Mashups", "Owner allocation (S/4 deep link)", "T14R6"),
            ("Extension fields", "contract account, premise, installation, division", "T14R1")],
   tests=["A portal move exception (D4) creates a ZMOV case in team Customer Service Center.",
          "Owner allocation mashup opens the S/4 app.",
          "Run the flow to the end; the customer e-mail is sent."],
   opens=["Channel \"SEW portal event\" is outdated: SEW is decommissioned, the portal is Avertra MiPortal. "
          "Update the design (OP-CT-07).",
          "Portal Contract Requests design v1.2 proposes 4 steps for ZMOV (review, approve if needed, start move, "
          "confirm) and new categories. Align with the 3 phases of the case design [confirm].",
          "Deceased and bankruptcy: ZMOV categories in the design, but CA_ACC categories in WB 3.2 [confirm]."])

ct(code="ZACC", name="Account maintenance", row="T2R7", schema="ZA", catalog="NNWW_CA", cat_l1="CA_ACC",
   sl="SL-STD", sl_rows="Seq 17, Seq 18", team="Customer Service Center", res="R1, R2",
   channels="Phone, e-mail, walk-in",
   cats="Name change, ownership proof, identification, mailing address, authorised party, language",
   s4="BP, contract account, bank data", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details", "Input", "No",
        "Kept from INQY. Change requested – propose.", "T3R2"),
       ("1 Information Gathering", "Check proof / identification (masked ID)", "To-Do", "Propose Yes",
        "Not a step in the design – propose. No full SSN on the case.", "T22R3"),
       ("2 Review Request", "Change BP, contract account or mailing address in Customer Hub", "To-Do", "No",
        "Rename INQY \"Verify Invoice Status\". Address check by DQM.", "T2R7C8; T22R1"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "CA_ACC (catalog NNWW_CA)", "WB 3.2"),
            ("Parties", "Z02 Authorised Representative (all case types)", "WB 5.2.1"),
            ("Extension fields", "contract account, callback date", "T14R1")],
   tests=["Create a ZACC case for a name change. Category list = NNWW_CA.",
          "Add party Z02. It is offered.", "Run the flow to the end."],
   opens=["No case flow in the design. The flow above is a proposal."])

ct(code="ZMTR", name="Meter and AMI issue", row="T2R8", schema="ZF", catalog="NNWW_MF", cat_l1="MF_MTR",
   sl="SL-FLD", sl_rows="Seq 12 (Immediate → SL-URG), Seq 15 (→ SL-FLD)", team="Metering & AMI", res="R2, R5, R8",
   channels="Phone, AMI alert (S/4 event)",
   cats="No reads, stopped meter, tamper alert, meter test request, register mismatch, AMI communication",
   s4="Device, meter reads, AMI ping, BPEM, service order", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details (meter / device, AMI alert type)", "Input", "No",
        "Kept from INQY. Premise is mandatory (validation).", "T14R1; T14R2"),
       ("2 Review Request", "Check reads, AMI ping and BPEM in Customer Hub", "To-Do", "No",
        "Rename INQY \"Verify Invoice Status\".", "T2R8C8"),
       ("2 Review Request", "Create service order (meter test / field check)", "To-Do", "No",
        "Precondition: field visit needed – propose. Status Z2, then Z5 by autoflow. Meter test fee is chargeable.",
        "T14R7; T20R4; T20R5"),
       ("2 Review Request", "Complete when AMI alert is cleared", "Autoflow", "No", "R8 automated resolution.", "T3R8"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "MF_MTR (catalog NNWW_MF)", "WB 3.3"),
            ("Validations", "Premise mandatory; block completion while the S/4 order is open", "T14R2"),
            ("S/4 events", "AMI alert creates / updates the case (D4)", "T14R8"),
            ("Service order", "From the case → S/4 MSO → PM; status back Z2 / Z5", "T14R7; T20R4"),
            ("Extension fields", "premise, installation, meter/device no., AMI alert type, S/4 order no. and status",
             "T14R1")],
   tests=["AMI alert (D4) creates a ZMTR case. Service level SL-FLD (Seq 15).",
          "Save without premise: blocked (after the custom-logic ticket).",
          "Create a service order: Z2; order confirmed: Z5."],
   opens=["No case flow in the design. The flow above is a proposal."])

ct(code="ZFLD", name="Field service request", row="T2R9", schema="ZF", catalog="NNWW_MF", cat_l1="MF_FLD",
   sl="SL-FLD / SL-URG", sl_rows="Seq 11 (Immediate → SL-URG), Seq 14 (→ SL-FLD)", team="Field Services dispatch",
   res="R5", channels="Phone, e-mail, chat",
   cats="Leak at meter, turn-on / turn-off request, low pressure, curb stop, meter box, access issue",
   s4="SCv2 service order → S/4 maintenance service order → PM order → Clevest", design_flow=True,
   flow=[
       ("1 Triage", "Capture problem, access notes and safety", "Input", "No",
        "Rename INQY \"Capture Issue Details\". Premise mandatory (validation).", "T9R1; T14R2"),
       ("1 Triage", "Priority and service level", "None (determination)", "–",
        "Done by determination and the SL table, not by a step.", "T9R1"),
       ("2 Dispatch", "Create SCv2 service order from the case", "To-Do", "Propose Yes",
        "Replicated to S/4 → PM → Clevest. Status Z2 Field Order Created.", "T9R2"),
       ("3 Field work", "Service order status from S/4", "Autoflow", "No", "Autoflow sets Z5 Field Work Completed.",
        "T9R3; T20R4"),
       ("4 Close", "Verify outcome with the customer", "To-Do", "Propose Yes", "", "T9R4"),
   ] + close("4 Close"),
   features={}, rel="none",
   related=[("Categories (L1)", "MF_FLD (catalog NNWW_MF)", "WB 3.3"),
            ("Validations", "Premise mandatory; block completion while the S/4 order is open; no duplicate open "
             "order per premise / type", "T14R2; T20R3"),
            ("Service order", "Header ext. fields premise / installation / device / connection object", "T20R1"),
            ("Parties", "Z04 Contractor / Plumber (code list restriction)", "WB 5.2.4"),
            ("Extension fields", "premise, installation, S/4 order no. and status", "T14R1")],
   tests=["Create a ZFLD case, priority Immediate: SL-URG (Seq 11). Normal: SL-FLD (Seq 14).",
          "Create the service order: status Z2. Order confirmed in S/4: status Z5.",
          "Complete while the order is open: blocked (after the custom-logic ticket)."],
   opens=["Order types that start as SCv2 service orders (design §5 #7)."])

ct(code="ZWQL", name="Water quality complaint", row="T2R10", schema="ZR", catalog="NNWW_RG", cat_l1="RG_WQL, RG_LCR",
   sl="SL-URG / SL-REG", sl_rows="Seq 3 (RG_WQL_ILLNESS → SL-URG), Seq 4 (Immediate → SL-URG), "
   "Seq 6 (RG_WQL_FLOW → SL-STD [confirm]), Seq 7 (→ SL-REG)", team="Water Quality", res="R5, R6",
   channels="Phone, e-mail", cats="Taste / odour, discoloured water, pressure-related quality, lead / LCRR inquiry",
   s4="S/4 notification → Clevest; LCRR data (flow: SCv2 service order)", design_flow=True,
   flow=[
       ("1 Intake", "Capture symptom, location and sample request", "Input", "No",
        "Rename INQY \"Capture Issue Details\". Premise mandatory. Regulatory flag by determination.",
        "T10R1; T14R2; T14R3"),
       ("2 Investigate", "Create SCv2 service order (water-quality visit)", "To-Do", "Propose Yes",
        "→ S/4 → Clevest. Status Z2 / Z5 by autoflow (needs the CORRECT ZR with Z2 / Z5).", "T10R2; T20R4"),
       ("2 Investigate", "Regulatory review", "Assignment [confirm]", "No", "Status Z6 Regulatory Review.", "T10R2; T4R8"),
       ("3 Resolve", "Record the result", "Input", "Propose Yes", "", "T10R3"),
       ("3 Resolve", "Request follow-up letter (if required)", "[confirm] (letter request)", "No",
        "Precondition: letter needed – propose.", "T10R3"),
       ("4 Close", "Supervisor review (regulatory cases)", "To-Do", "No",
        "Precondition: regulatory flag = Yes – propose.", "T10R4"),
   ] + close("4 Close"),
   features={"Forms": ("On [confirm]", "WB 5.3: water quality form. Not in the case design.", "WB 5.3")},
   rel="none",
   related=[("Categories (L1)", "RG_WQL, RG_LCR (catalog NNWW_RG)", "WB 3.4"),
            ("Determinations", "Regulatory flag from category", "T14R3"),
            ("Validations", "Premise mandatory; block completion while the S/4 order is open", "T14R2"),
            ("Form", "Water quality form, linked to ZWQL and in the form determination table (SG p.540)", "WB 5.3"),
            ("Parties", "Z03 Third-Party Agency (code list restriction)", "WB 5.2.4"),
            ("Extension fields", "premise, regulatory flag, S/4 order no. and status, letter type", "T14R1")],
   tests=["ZWQL + RG_WQL_ILLNESS: SL-URG (Seq 3). Other category: SL-REG (Seq 7).",
          "Status list has Z1, Z2, Z3, Z5, Z6, Z7 (schema ZR as built, not the design ZR).",
          "Create the service order: Z2; confirmed: Z5; then Z6 regulatory review."],
   opens=["The design §2.2 S/4 link says \"S/4 notification\"; the flow uses an SCv2 service order [confirm].",
          "Design ZR lacks Z1, Z2, Z5 (and Z8). Build ZR as in WB 5.1.3 (CORRECT values).",
          "SL-REG milestones are for NNWW to define (design §2.5 r5).",
          "Forms On comes from WB 5.3, not from the case design [confirm]."])

ct(code="ZBKF", name="Backflow and cross-connection", row="T2R11", schema="ZR", catalog="NNWW_RG", cat_l1="RG_BKF",
   sl="SL-STD / SL-REG", sl_rows="Seq 9 (ZBKF → SL-REG)", team="Cross-Connection Control", res="R2, R4",
   channels="Phone, e-mail, letter response",
   cats="Test due / overdue, test result dispute, device registration, letter inquiry",
   s4="S/4 EAM backflow data (deep link)", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details (device, test date)", "Input", "No",
        "Kept from INQY – propose fields.", "T3R2"),
       ("2 Review Request", "Open backflow data in S/4 EAM", "Mashup", "No",
        "Replace INQY \"Verify Invoice Status\".", "T2R11C8; T14R6"),
       ("2 Review Request", "Hand off to the S/4 back office (backflow data)", "To-Do", "No",
        "R4 back-office hand-off to S/4 (the team is already Cross-Connection Control). Precondition: back-office "
        "work – propose. Status Z1 until done.", "T3R4"),
       ("3 Resolution", "Request backflow letter", "[confirm] (letter request D3 / D7)", "No", "", "T14R9"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "RG_BKF (catalog NNWW_RG)", "WB 3.4"),
            ("Mashups", "Backflow (S/4 EAM deep link)", "T14R6"),
            ("Parties", "Z04 Contractor / Plumber (backflow tester)", "WB 5.2.4"),
            ("Letters", "Backflow letter (D3 / D7); 35,031 letters a year", "T14R9; P18"),
            ("Extension fields", "premise, regulatory flag, letter type", "T14R1")],
   tests=["Create a ZBKF case from a letter response. SL-REG (Seq 9).",
          "Backflow mashup opens S/4 EAM.", "Hand-off: status Z1 (needs the CORRECT ZR)."],
   opens=["Design SL is \"SL-STD / SL-REG\"; WB 5.7 Seq 9 gives SL-REG for every ZBKF case [confirm].",
          "No case flow in the design. The flow above is a proposal."])

ct(code="ZNSV", name="New service and construction", row="T2R12", schema="ZF", catalog="NNWW_MF", cat_l1="MF_NSV",
   sl="SL-STD", sl_rows="Seq 13 (Immediate → SL-URG), Seq 16 (→ SL-FLD)", team="Engineering / New Service",
   res="R4, R5", channels="Phone, e-mail, Cityworks",
   cats="New connection, meter size change, service upgrade, temporary / hydrant meter",
   s4="Connection object; chargeable SCv2 service order (new connection) → S/4 → Cityworks", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details (address, meter size, use)", "Input", "No",
        "Kept from INQY – propose fields.", "T3R2"),
       ("2 Review Request", "Check connection object in Customer Hub / S/4", "To-Do", "No",
        "Replace INQY \"Verify Invoice Status\".", "T2R12C8"),
       ("2 Review Request", "Hand off to the S/4 back office (connection object)", "To-Do", "No",
        "R4 back-office hand-off to S/4 (the team is already Engineering / New Service). Precondition: back-office "
        "work – propose. Status Z1 until done.", "T3R4"),
       ("2 Review Request", "Create chargeable service order (new connection)", "To-Do", "No",
        "R5. → S/4 → Cityworks. Status Z2 / Z5. Chargeable via service products → FI-CA.", "T2R12C8; T20R5"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "MF_NSV (catalog NNWW_MF)", "WB 3.3"),
            ("Parties", "Z04 Contractor / Plumber; Z05 New Service Customer only if confirmed (OP-02). "
             "Not in the case design.", "WB 5.2.4"),
            ("Service order", "Chargeable work via service products → FI-CA", "T20R5"),
            ("Validations", "Block completion while the S/4 order is open", "T14R2"),
            ("Extension fields", "premise, installation, S/4 order no. and status", "T14R1")],
   tests=["Create a ZNSV case. Status list = ZF.",
          "Create a chargeable service order: status Z2.", "Party Z04 is offered; Z05 only if created."],
   opens=["Design SL is SL-STD; WB 5.7 Seq 16 gives SL-FLD [confirm and align].",
          "Party role Z05 New Service Customer: confirm or drop (OP-02).",
          "No case flow in the design. The flow above is a proposal."])

ct(code="ZTPJ", name="Third-party jurisdiction", row="T2R13", schema="ZR", catalog="NNWW_BP", cat_l1="BP_TPJ",
   sl="SL-STD", sl_rows="Seq 17, Seq 18", team="Billing; Credit & Collections", res="R6, R4",
   channels="Phone, third-party request",
   cats="HRSD sewer billing dispute, JCSA usage, York County cut-off, third-party reconnect",
   s4="Third-party disconnection documents (S/4)", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details (jurisdiction)", "Input", "No",
        "Kept from INQY. Extension field jurisdiction.", "T14R1"),
       ("2 Review Request", "Open third-party disconnection documents in S/4", "Mashup", "No",
        "Replace INQY \"Verify Invoice Status\". R4: status Z1.", "T2R13C8; T3R4"),
       ("2 Review Request", "Contact the third party (HRSD / JCSA / York County)", "To-Do", "No",
        "Status Z7 Awaiting Third Party. Attach letters and evidence.", "T3R6; T4R9"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "BP_TPJ (catalog NNWW_BP); only BP_TPJ_OTH so far", "WB 3.1"),
            ("Parties", "Z03 Third-Party Agency (code list restriction)", "WB 5.2.4"),
            ("Extension fields", "jurisdiction, contract account", "T14R1")],
   tests=["Create a ZTPJ case. Status list has Z7 (schema ZR).", "Add party Z03: offered.",
          "Status Z7 → 02 when the third party answers."],
   opens=["WB 5.3: ZTPJ may become a category (SC-D16).", "No case flow in the design. The flow above is a proposal."])

ct(code="ZCMP", name="Complaint and compliment", row="T2R14", schema="ZR", catalog="NNWW_CA", cat_l1="CA_CMP, CA_CPL",
   sl="SL-STD / SL-REG", sl_rows="Seq 8 (ZCMP → SL-REG)", team="Supervisors", res="R2, R3",
   channels="Phone, e-mail, chat, letter",
   cats="Service complaint, employee conduct, escalated / executive complaint, compliment (thank-you letter)",
   s4="Letter request (D3 / D7)", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details (complaint or compliment)", "Input", "No",
        "Kept from INQY – propose fields.", "T3R2"),
       ("2 Review Request", "Supervisor review", "To-Do", "Propose Yes",
        "Replace INQY \"Verify Invoice Status\". Team Supervisors.", "T2R14C7"),
       ("2 Review Request", "Regulatory review (formal complaint)", "Assignment [confirm]", "No",
        "Precondition: regulatory flag = Yes – propose. Status Z6.", "T4R8; T14R3"),
       ("2 Review Request", "Request approval for a remedy", "Approval", "No",
        "R3. Precondition: remedy (for example a courtesy credit) – propose [confirm].", "T2R14C4; T13R11"),
       ("3 Resolution", "Request response / thank-you letter", "[confirm] (letter request D3 / D7)", "No", "",
        "T14R9"),
   ] + close("3 Resolution"),
   features={"Complaint Item": ("Off [confirm]", "Not in the design. Toggle not documented in the SG.", "–")},
   rel="none",
   related=[("Categories (L1)", "CA_CMP, CA_CPL (catalog NNWW_CA)", "WB 3.2; SC-D03"),
            ("Parties", "Z03 Third-Party Agency (code list restriction)", "WB 5.2.4"),
            ("Letters", "Response / thank-you letter (D3 / D7)", "T14R9"),
            ("Extension fields", "regulatory flag, letter type, callback date", "T14R1")],
   tests=["Create a ZCMP case. Category list shows CA_CMP and CA_CPL.", "SL-REG (Seq 8).",
          "Regulatory flag: status Z6 is offered."],
   opens=["Catalog: WB 5.3 wants NNWW_RG main + NNWW_CA additional. The tenant shows one Catalog field. "
          "NNWW_RG has no complaint categories, so pick **NNWW_CA** and record it under SC-D03.",
          "Design SL is \"SL-STD / SL-REG\"; WB 5.7 Seq 8 gives SL-REG for every ZCMP case [confirm].",
          "No case flow in the design. The flow above is a proposal."])

ct(code="ZINC", name="Main break / service interruption", row="T2R15", schema="ZF", catalog="NNWW_MF", cat_l1="MF_INC",
   sl="SL-URG", sl_rows="Seq 1 (MF_INC_PLANNED → SL-STD), Seq 2 (→ SL-URG)", team="Field Services dispatch",
   res="R7, R5", channels="Phone, Cityworks", cats="Main break, no water, planned outage inquiry",
   s4="Cityworks work order; parent–child cases", design_flow=False,
   flow=[
       ("1 Information Gathering", "Capture Issue Details (location, no water since)", "Input", "No",
        "Kept from INQY – propose fields.", "T3R2"),
       ("1 Information Gathering", "Link to the parent main-break case", "To-Do", "Propose No",
        "Precondition: subcase (affected customer) – propose. R7: one parent per main break; a subcase per affected "
        "customer. Not mandatory: a mandatory step whose precondition is not met blocks the phase of the parent "
        "(SG p.475).", "T3R7; SG p.475"),
       ("2 Review Request", "Parent only: field work (Cityworks work order / service order)", "To-Do", "No",
        "Precondition: parent case – propose. Cityworks work order (§2.2) vs service order from case (§2.8 r7) "
        "[confirm].", "T2R15C8; T14R7"),
       ("2 Review Request", "Notify affected customers", "Autoflow [confirm]", "No", "Precondition: parent case.",
        "T3R7"),
   ] + close("3 Resolution"),
   features={"Case Hierarchy": ("On", "Parent–child mass incident (R7); WB 5.3", "T3R7; WB 5.3")},
   rel="parent_inc",
   related=[("Categories (L1)", "MF_INC (catalog NNWW_MF)", "WB 3.3"),
            ("Relationship", "Subcases complete with the parent", "T3R7"),
            ("Validations", "Block completion while the S/4 order is open (parent with a service order)", "T14R2"),
            ("Extension fields", "premise, S/4 order no. and status", "T14R1")],
   tests=["ZINC + MF_INC_PLANNED: SL-STD (Seq 1). ZINC + MF_INC_MAIN: SL-URG (Seq 2).",
          "Create a parent and two subcases. Complete the parent: both subcases complete.",
          "Subcases keep the caller as customer."],
   opens=["Cityworks work order vs service order from case for ZINC [confirm].",
          "No case flow in the design. The flow above is a proposal."])

ct(code="ZBPM", name="Back-office exception follow-up", row="T2R16", schema="ZA", catalog="NNWW_BP",
   cat_l1="none in WB – propose [confirm]", sl="SL-STD", sl_rows="Seq 17, Seq 18", team="Billing; Metering & AMI",
   res="R4, R8", channels="S/4 event (D4)",
   cats="BPEM escalation needing customer contact (billing outsort, implausible read, move-in without meter)",
   s4="BPEM case (isu_c4c_v2_bpem, notes)", design_flow=False,
   flow=[
       ("1 Information Gathering", "Review the BPEM case", "Mashup", "No",
        "Replace INQY \"Capture Issue Details\". Case is created by the S/4 event (D4).", "T14R6; T14R8"),
       ("2 Review Request", "Contact the customer", "To-Do", "Propose Yes", "", "T2R16C2"),
       ("2 Review Request", "Hand back to the back office", "To-Do", "No", "R4. Status Z1.", "T3R4"),
       ("2 Review Request", "Complete when the BPEM case is closed", "Autoflow [confirm]", "No",
        "R8 automated resolution (S/4 event).", "T3R8"),
   ] + close("3 Resolution"),
   features={}, rel="none",
   related=[("Categories (L1)", "No BPEM category in the catalogs of WB 3. Not in the design – propose a "
             "BP_BPM category in NNWW_BP [confirm]", "WB 3.1"),
            ("S/4 events", "D4 S/4 events → ZBPM", "T24; T14R8"),
            ("Mashups", "BPEM deep link", "T14R6"),
            ("Extension fields", "BPEM case no., contract account, meter/device no.", "T14R1")],
   tests=["A BPEM escalation (D4) creates a ZBPM case.", "The BPEM mashup opens the S/4 BPEM case.",
          "Closing the BPEM case completes the ZBPM case (R8) [confirm]."],
   opens=["No category for ZBPM in the catalogs (WB 3) [confirm].",
          "No case flow in the design. The flow above is a proposal."])

# INQY "Capture Issue Details" is mandatory (*) in the tenant. A copied / renamed step keeps the flag.
for _c in CT:
    _c["flow"] = [(r[0], r[1], r[2], "Keep * (as INQY)", r[4], r[5])
                  if (r[1].startswith("Capture Issue Details") or 'Rename INQY "Capture Issue Details"' in r[4]) else r
                  for r in _c["flow"]]

BYCODE = {c["code"]: c for c in CT}


def inqy_note(c):
    """Which INQY steps are deleted or renamed for this case type."""
    notes = " ".join(r[4] for r in c["flow"])
    steps = " ".join(r[1] for r in c["flow"])
    cid_kept = 'Rename INQY "Capture Issue Details"' in notes or steps.startswith("Capture Issue Details")
    vis_kept = 'Rename INQY "Verify Invoice' in notes
    dele = ["Collect Supplier Data", "Identify Severity"]
    ren = []
    (ren if cid_kept else dele).append("Capture Issue Details")
    (ren if vis_kept else dele).append("Verify Invoice Status")
    txt = "Delete from INQY: " + ", ".join(dele) + "."
    if ren:
        txt += " Kept and renamed: " + ", ".join(ren) + "."
    return txt


def features_for(c):
    """All six tenant toggles with a value, reason and ref."""
    base = {
        "Case Hierarchy": ("Off", "No subcases in the design for this type", "–"),
        "Task Management": ("Off (propose)", "Not in the design. The flow uses To-Do steps", "–"),
        "Forms": ("Off", "No form in the design", "–"),
        "Business Documents": ("Off (propose)", "Design names no business document (P10). The service order "
                               "from the case is a follow-up, not a business document [confirm]", "P10; SG p.491"),
        "Business Information Extraction": ("Off until the scenario exists", "E-mail extraction (P15). Needs an "
                                            "active scenario linked to the case type (SG p.484)", "P15; T13R14"),
        "Complaint Item": ("Off", "Not in the design", "–"),
    }
    base.update(c["features"])
    return base


def rel_rows(c):
    if c["rel"] == "parent_inc":
        return [("Completion mechanism (main / subcases)", "Subcases complete with the parent", "T3R7"),
                ("Copy Settings > Sub Case Creation", "Allowed; subcase type ZINC [verify values offered]", "T3R7; WB 5.4"),
                ("Copy Settings > Copy Case", "Not in the design – propose: as copied from INQY", "–")]
    if c["rel"] == "parent_hbl":
        return [("Completion mechanism (main / subcases)", "Not in the design – propose: ZHBL cannot complete "
                 "while the ZADJ subcase is open [confirm]", "T7R3"),
                ("Copy Settings > Sub Case Creation", "Allowed; subcase type ZADJ [verify values offered]", "T7R3"),
                ("Copy Settings > Copy Case", "Not in the design – propose: as copied from INQY", "–")]
    if c["rel"] == "child_adj":
        return [("Completion mechanism (main / subcases)", "Set on the parent ZHBL", "T7R3"),
                ("Copy Settings > Sub Case Creation", "Not in the design – propose: as copied", "–"),
                ("Copy Settings > Copy Case", "Not in the design – propose: as copied", "–")]
    return [("Completion mechanism (main / subcases)", "Not used (no subcases)", "–"),
            ("Copy Settings > Sub Case Creation", "Not in the design – propose: as copied from INQY", "–"),
            ("Copy Settings > Copy Case", "Not in the design – propose: as copied from INQY", "–")]


def feat_on(c):
    on = [k for k, v in features_for(c).items() if v[0].startswith("On")]
    return ", ".join(on) if on else "—"


def subcopy(c):
    return {"parent_inc": "Sub Case: ZINC", "parent_hbl": "Sub Case: ZADJ", "child_adj": "Child of ZHBL"}.get(c["rel"], "—")


# ================================================================ build
def build():
    if os.path.exists(OUT):
        sys.exit(f"Output exists, not overwritten: {OUT}")
    s = Sheets()
    d, doc = s.d, s.doc

    # ------------------------------------------------------------ cover
    d.title("Case Type Build Sheets",
            "Create the 16 NNWW case types in SAP Service Cloud V2 by copying the SAP template, screen by screen",
            f"Newport News Waterworks  |  Version {VERSION}  |  {DATE}")
    s.table(["Version", "Description", "Date", "Author"],
            [["1.0", "First version. Common copy procedure from template INQY, overview of the 16 case types and "
                     "one build sheet per case type, from the case design v1.3 and the tenant walkthrough of "
                     "22 December 2026.", DATE_10, "Nammiai"],
             ["1.1", "ZADJ built and activated in the test tenant as version 1. New sheet 5.3 H \"As built in the "
                     "test tenant\": approval and autoflow deferred to ZADJ version 2. New open points OP-CT-16 to "
                     "OP-CT-19 (approval, Z3 conflict, survey, catalog Used With) and tenant findings T-11 to T-18.",
              DATE, "Nammiai"]], [0.8, 3.6, 1.3, 1.3])
    s.table(["Item", "Value"], [
        ["Client", "Newport News Waterworks (NNWW)"],
        ["System", "SAP Service Cloud Version 2 (SCv2). Back end SAP S/4HANA Utilities. Portal: Avertra MiPortal."],
        ["Tenant", "SCv2 test tenant (build). This document uses the NNWW target catalog IDs NNWW_…; the test tenant "
                   "uses other IDs (see the note in section 1)."],
        ["Source of the values", f"{DESIGN}.docx (\"the design\")"],
        ["Companion", f"{WBOOK}.docx (\"WB\": status schemas, party schema, catalogs, service levels, routing)"],
        ["SAP reference", "Solution Guide for SAP Service Cloud Version 2, November 2026 (\"SG\"). The design cites "
                          "the January 2026 edition; the case type pages are the same."],
    ], [1.8, 5.2])

    s.h2("How to use this document")
    for x in (
        "Build the prerequisites first (section 1). A case type picks its status schema, party schema and catalog "
        "**while it is a draft**. The catalog cannot be added later.",
        "Section 3 is the copy procedure for **every** case type. The build sheet (section 5) gives the values.",
        "Do **ZADJ first** as a try-out (WB 5.3). When it works, do the other 15.",
        "**Ref** columns point to the source. **§2.2 r1** = design section 2.2, row 1 of its table. "
        "**Fig. 1** = design Figure 1. **WB 5.3** = workbook step 5.3. **SG p.475** = Solution Guide page. "
        "**Tenant** = seen in the test tenant on 22 December 2026.",
        "**not in the design – propose** = the design has no value; the value shown is our proposal. "
        "**[confirm]** = must be confirmed in a workshop or in the tenant. Section 8 lists them all.",
        "Case flows: the design has a flow for only **6** case types (ZHBL, ZADJ, ZFLD, ZWQL, ZCOL, ZMOV). "
        "The flows of the other 10 are proposals built from the generic guided flow (R2, design §2.3 r2).",
        "Tick ☐ when a row is done. Write findings in section 8.",
    ):
        s.bullet(x)

    s.h2("Contents")
    s.table(["Section", "What it gives"], [
        ["1", "Before you start: prerequisites in build order"],
        ["2", "Which template to copy and what to keep or delete from INQY"],
        ["3", "Common copy procedure, screen by screen"],
        ["4", "Overview of all 16 case types (landscape)"],
        ["5.1 – 5.16", "One build sheet per case type: ZBIL … ZBPM"],
        ["6", "Resolution codes R1–R8 and the resolution catalog proposal"],
        ["7", "Test checklist"],
        ["8", "Open points and tenant findings, with every [confirm] and proposal"],
        ["A", "Appendix: design references"],
    ], [1.2, 5.8])

    # ------------------------------------------------------------ 1
    s.h1("1. Before you start")
    s.para("Build these items **in this order** before you copy the first case type. The case type refers to them. "
           "If one is missing when you activate, you must make a new case type or a new version.")
    s.table(["#", "Build", "Where", "Step / source", "Done"], [
        ["1", "Status dictionary entries Z1, Z2, Z3, Z5, Z6, Z7 (+ Z8 only if \"Cancelled = Z8\" is decided). "
              "No Z4.", P_STATDICT, "WB 5.1, 5.1.1", BOX],
        ["2", "Status schemas ZA, ZF, ZR with the **CORRECT** statuses (table below)", P_STATSCH, "WB 5.1.2, 5.1.3", BOX],
        ["3", "Party roles Z01–Z04 (+ Z05 only if confirmed, OP-02)", P_PARTYROLES, "WB 5.2.1", BOX],
        ["4", "Case party schema **ZP Case parties** (ID proposed): Account, Contact, 28 Team, 40 Processor, Z01–Z04",
         P_PARTYSCH, "WB 5.2.2, 5.2.3", BOX],
        ["5", "Code list restrictions for Z03, Z04, Z05 (can follow after the case types)", P_CLR, "WB 5.2.4", BOX],
        ["6", "Case catalogs NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG – **Active**, used with Case", P_CATDEF,
         "WB 3, 4", BOX],
        ["7", "Extension fields on Case (15) used by Input steps", P_EXT, "Design §2.8 r1", BOX],
        ["8", "Service levels SL-STD, SL-FIN, SL-FLD, SL-URG, SL-REG (WB also has SL-STD-H) – Active",
         P_SL, "WB 5.5; design §2.5", BOX],
        ["9", "Forms: water quality form for ZWQL (only if Forms On is confirmed)", P_FORMS, "WB 5.3; SG p.538-541", BOX],
        ["10", "Approval processes: adjustment and courtesy credit (ZADJ), hold / deposit waiver (ZCOL), remedy (ZCMP [confirm]). The design also lists **write-off requests**; no case type is named for them [confirm]",
         P_APPR, "Design §2.7 r11; SG p.737-741", BOX],
        ["11", "Autoflow rules: case-level rules and rules with timing **Explicit Trigger** for Autoflow steps",
         P_AUTO, "Design §2.7 r10, §2.8 r5; SG p.719-721", BOX],
        ["12", "E-mail templates (acknowledgement, status, resolution) and the survey", "Settings › E-mail "
               "templates / Surveys [verify path]", "Design §2.7 r12", BOX],
        ["13", "Mashups: S/4 deep links (BPEM, owner allocation, backflow, service orders); Sentryx [confirm]",
         "Settings › Mashups [verify path]", "Design §2.8 r6", BOX],
        ["After", "Service level determination rows and routing to team (need **active** case types in the value "
                  "help)", P_SLD + "; " + P_RTT, "WB 5.6, 5.7, 5.8", BOX],
    ], [0.4, 2.6, 2.3, 1.2, 0.5], keep="last")
    s.ref("SG Nov p.475 (catalog only in draft); p.476-479 (statuses, schemas, party schema); p.1061-1062 (load "
          "Approval, Autoflow, Mashup, Extensibility and Form Administration before the case type).")
    s.h2("1.1 Status schemas to use (CORRECT values)")
    s.table(["Schema", "Statuses", "Case types", "Design (§2.4)"], [
        ["ZA Standard", SCHEMAS["ZA"][1], "ZBIL, ZADJ, ZPAY, ZCOL, ZMOV, ZACC, ZBPM", "Same, without Z8"],
        ["ZF Field", SCHEMAS["ZF"][1], "ZHBL, ZMTR, ZFLD, ZNSV, ZINC", "Same, without Z8"],
        ["ZR Regulatory", SCHEMAS["ZR"][1], "ZWQL, ZBKF, ZCMP, ZTPJ",
         "**Differs:** 01, 02, 04, Z3, Z6, Z7, 05, 06 – no Z1, Z2, Z5, Z8 (OP-CT-01)"],
    ], [1.0, 2.4, 2.0, 1.6])
    s.para("(Z8) only if the \"Cancelled = Z8\" decision is taken. Build ZR as shown: without Z1, Z2 and Z5, ZWQL "
           "cannot show its service order (Z2 / Z5) and ZBKF / ZTPJ cannot hand off to the back office (Z1).", size=8.5)
    s.box("Catalog IDs: NNWW target IDs and the test tenant", [
        "This document uses the **NNWW target IDs**: NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG (and categories BP_…, CA_…, MF_…, RG_…).",
        "The test tenant was built with **UC_** IDs: UC_BP, UC_CA, UC_MF, UC_RG (contact reasons UC_CR). In the test "
        "tenant pick the UC_ catalog with the same letters.",
        "A case type transport needs the **same catalog display IDs** in source and target (SG p.1062). Use NNWW_ IDs "
        "in every tenant that will transport to PRD.",
        "The design itself names no catalog IDs. The IDs come from WB 5.3.",
    ], fill=WARN_FILL)

    # ------------------------------------------------------------ 2
    s.h1("2. Which template to copy")
    s.table(["Source", "What it says"], [
        ["Design §2.1", "Case types are copied from SAP's **Sample** case type; Z code, up to 4 characters."],
        ["SG Nov p.487 (Jan p.379)", "SAP provides one standard case type: **Sample**. Copy it to define your own."],
        ["Tenant", "The active template is **INQY \"Sample Case Type for Invoice Inquiry\"** (ACTIVE). Opening it shows "
                   "\"Case Template INQY\". Status Schema Default, Number Range cxmcase, Party Schema / Catalog / "
                   "Resolution Catalog empty."],
    ], [1.6, 5.4])
    s.box("Decision for the build", [
        "Copy **INQY** for all 16 case types. It is the SAP sample in this tenant [confirm that no other SAP sample "
        "type is in the Case Types list].",
        "Copy only an **Active** version (SG p.474). INQY is active without a catalog, so it cannot get one; the copy can "
        "(finding T-08).",
        "Do not change INQY itself. It is the template for all copies.",
    ])
    s.h2("2.1 What to keep and what to delete from INQY")
    s.table(["INQY phase", "INQY step (* = mandatory)", "Action", "Why"], [
        ["1 Information Gathering", "Collect Supplier Data *", "**Delete**", "Supplier sample; NNWW cases are about "
         "customers"],
        ["1 Information Gathering", "Capture Issue Details *", "Keep, rename and re-point the fields; **delete** for "
         "ZCOL, ZMOV and ZBPM", "Becomes the first Input step of the flow. ZCOL and ZMOV start with a To-Do in the "
         "design (§2.6); ZBPM starts with the BPEM mashup. Kept steps stay mandatory (*) as in INQY"],
        ["1 Information Gathering", "Identify Severity *", "**Delete** (propose)", "Priority comes from determination "
         "(design §2.8 r3) and the service level table"],
        ["2 Review Request", "Verify Invoice Status", "Rename for ZBIL / ZPAY / ZACC / ZMTR; else **delete**",
         "Supplier invoice sample"],
        ["3 Resolution *", "Add Resolution Details", "Keep", "Resolution notes (design Fig. 1)"],
        ["3 Resolution *", "Classify… *", "Keep", "Reason code at close (Fig. 1); resolution catalog (section 6)"],
        ["3 Resolution *", "Case Complete Notification *", "Keep; point to the NNWW e-mail template",
         "Completion e-mail (design §2.8 r5)"],
        ["3 Resolution *", "Send Survey *", "Keep; propose: not mandatory [confirm]", "Survey on completion (§2.8 r5)"],
    ], [1.35, 1.75, 1.9, 2.0])
    s.para("Phase names: rename the phases to the names in the build sheet. Types with a design flow get the design "
           "phase names; the other types keep the INQY phase names.", size=8.5)

    # ------------------------------------------------------------ 3
    s.h1("3. Common copy procedure")
    s.para("Do these steps for each case type. The values are in the build sheet (section 5).")
    steps = [
        ("3.1 Open the template and copy", [
            (P_CASETYPES, "Open the Case Types list. Select **INQY**.", "INQY, Version Status ACTIVE"),
            ("Actions", "Select **Copy to New Case Type** from the Action menu (SG p.474).", "—"),
            ("Copy dialog", "Enter the code (starts with Z, up to 4 characters, no spaces or special characters) "
             "and the description. Choose the business units. Select **Create**.", "Sheet A: Name, Description"),
            ("—", "The new case type opens as **Case Template <code>** in draft.", "—"),
        ]),
        ("3.2 Header", [
            ("Header", "Check **Name** and **Description**. Enter **Version Description**.", "Sheet A"),
            ("Header > Self-Service", "Set the toggle.", "No (OP-04)"),
        ]),
        ("3.3 General tab > General Settings", [
            ("Status Schema", "Change **Default** to the NNWW schema.", "ZA, ZF or ZR (sheet A)"),
            ("Number Range", "Keep the copied value.", "cxmcase (T-09)"),
            ("Party Schema", "Pick the case party schema.", "ZP (ID proposed)"),
            ("Catalog", "Pick the catalog. **Only now**: it cannot be added after activation.", "NNWW_… (see section 1)"),
            ("Resolution Catalog", "Leave empty until OP-05 is decided.", "empty"),
        ]),
        ("3.4 General tab > Features Settings", [
            ("Features Settings", "Set the six toggles as in sheet B. Business Documents On shows the Additional "
             "Features tab (one business document per case type).", "Sheet B"),
        ]),
        ("3.5 Case Flow tab", [
            ("Phases (n)", "Rename the phases. Add phases if the sheet has more. Reorder with the move icon.", "Sheet C"),
            ("Steps", "Delete the INQY steps marked Delete (section 2.1).", "—"),
            ("Steps", "Add each step of sheet C: name, step type, mandatory (*), precondition.", "Sheet C"),
            ("Steps", "A **mandatory** step whose precondition is not met blocks the phase (SG p.475). Branch steps "
             "with a precondition are therefore not mandatory.", "—"),
            ("Steps", "Autoflow steps: pick a rule with timing Explicit Trigger. Approval steps: pick the approval. "
             "Feedback: pick the survey. Mashup: pick the mashup.", "Section 1 items 10–13"),
        ]),
        ("3.6 Relationship Settings tab", [
            ("Relationship Settings", "Set the completion mechanism for main and subcases.", "Sheet D"),
            ("Copy Settings", "Set **Sub Case Creation** and **Copy Case**.", "Sheet D"),
        ]),
        ("3.7 Translation tab", [
            ("Translation", "Add Spanish texts only if SC-D15 decides it.", "—"),
        ]),
        ("3.8 Save and activate", [
            ("Case Template", "Select **Close** to keep a draft, or **Activate**. Check sheet A–D first: the catalog "
             "cannot change after activation.", "Version Status ACTIVE"),
            ("Case Types list", "Check the new type is ACTIVE and INQY is unchanged.", "—"),
        ]),
        ("3.9 Test", [
            ("Cases (agent view)", "Create a case of the new type. Category shows only its catalog. Status list = "
             "its schema. Parties = ZP. Run the tests of sheet F.", "Sheet F"),
        ]),
    ]
    for title, rows in steps:
        s.h2(title)
        s.table(["#", "Where", "What to do", "Value", "Done"],
                [[str(i), w, a, v, BOX] for i, (w, a, v) in enumerate(rows, 1)], [0.3, 1.5, 3.2, 1.5, 0.5])
    s.ref("SG Nov p.474-475 §21.1.1 (copy, code rules, catalog only in draft, Activate / Close); p.491 (business "
          "document); p.721 (Explicit Trigger); p.490-491 (inactive types: copy or new version).")
    s.seen([
        "Opening a case type shows **Case Template <ID>**. Header: **Name**, **Description**, **Version Description**, "
        "**Version Status** and a **Self-Service** toggle.",
        "Tabs **General**, **Case Flow**, **Relationship Settings**, **Translation**.",
        "General > **General Settings**: Status Schema (INQY: Default), Number Range (cxmcase), Party Schema, Catalog, "
        "Resolution Catalog (all empty in INQY).",
        "General > **Features Settings**: Case Hierarchy, Task Management, Forms, Business Documents, Business "
        "Information Extraction, Complaint Item.",
        "Case Flow: **Phases (n)** with steps; * marks a mandatory step.",
        "Relationship Settings > **Copy Settings**: Sub Case Creation, Copy Case.",
    ])
    s.box("Versions and change control (not in the design – propose)", [
        "Version Description: \"v1 – built from case design v1.3, <date>, <initials>\".",
        "Build and test in the test tenant. Move to TEST and PRD by Change Project only (SG p.1061-1062). Load "
        "Approval, Autoflow, Mashup, Extensibility and Form Administration first; case before case type.",
        "A transport sets the target's old versions to inactive with prefix **CHT** (SG p.1062).",
        "Later changes: SG p.490-491 selects an **inactive** case type, then Copy to New Case Type or Create new version "
        "[confirm what the tenant offers on an active type]. A catalog "
        "cannot be added to an active type; then a new case type is needed.",
        "Service levels, determination tables and extraction scenarios are not transported: export and import them.",
    ], fill=WARN_FILL)

    # ------------------------------------------------------------ 4 overview (landscape)
    s.landscape()
    s.h1("4. Overview of all case types", new_page=False)
    rows = []
    for c in CT:
        rows.append([c["code"], c["name"], "INQY", c["schema"], "cxmcase", "ZP", c["catalog"], "empty (OP-05)",
                     feat_on(c), subcopy(c), c["sl"], c["team"]])
    s.table(["Code", "Description", "Template", "Status Schema", "Number Range", "Party Schema", "Catalog",
             "Resolution catalog", "Features ON", "Sub-case / copy", "Service level", "Team"], rows,
            [0.5, 1.1, 0.7, 0.55, 0.65, 0.6, 0.75, 0.7, 0.9, 0.8, 1.15, 1.1], size=7.5, keep="last")
    s.para("Code, description, schema, service level and team: design §2.2. Catalog: WB 5.3. Number range cxmcase: "
           "tenant (not in the design). Party schema ZP: WB 5.2 (ID proposed; the design has only Processor 40 and "
           "Team 28). Features ON and sub-cases: this document's proposal from design §2.3 r7 and §2.6 (ZHBL → ZADJ). "
           "ZCMP: NNWW_CA because the tenant shows one Catalog field (SC-D03).", size=8)

    # ------------------------------------------------------------ 5 sheets (portrait)
    s.portrait()
    s.h1("5. Build sheets", new_page=False)
    s.para("One sheet per case type. A = header and General Settings; B = Features Settings; C = Case Flow; "
           "D = Relationship Settings and Translation; E = related configuration; F = test; G = open points.")
    for i, c in enumerate(CT, 1):
        sch = SCHEMAS[c["schema"]]
        s.h2(f"5.{i} {c['code']} – {c['name']}", new_page=i > 1)
        s.table(["From the design", "Value", "Ref"], [
            ["Categories (L2 examples)", c["cats"], c["row"] + "C2"],
            ["Channels", c["channels"], c["row"] + "C3"],
            ["Resolution", c["res"], c["row"] + "C4"],
            ["S/4 link", c["s4"], c["row"] + "C8"],
            ["Case flow in the design", "Yes (§2.6)" if c["design_flow"] else
             "No – flow in C is a proposal (generic R2 flow)", "P29" if c["design_flow"] else "T3R2"],
        ], [1.6, 4.6, 0.8], size=8, ref_col=2)
        s.h3("A. Header and General Settings")
        s.table(["Screen", "Field", "Value", "Ref", "✓"], [
            ["Copy dialog / Header", "Name (code)", f"**{c['code']}**", c["row"], BOX],
            ["Header", "Description", c["name"], c["row"], BOX],
            ["Header", "Version Description", "Not in the design – propose: v1 – case design v1.3", "–", BOX],
            ["Header", "Self-Service", "No", "OP-04", BOX],
            ["General Settings", "Status Schema", f"**{c['schema']}** ({sch[1]})", "T5; WB 5.1.3", BOX],
            ["General Settings", "Number Range", "cxmcase (not in the design – keep tenant default)", "T13R1; T-09", BOX],
            ["General Settings", "Party Schema", "ZP Case parties (ID proposed)", "T13R5; WB 5.2", BOX],
            ["General Settings", "Catalog", f"**{c['catalog']}**; "
             f"L1: {c['cat_l1']}", "WB 5.3", BOX],
            ["General Settings", "Resolution Catalog", "empty (OP-05)", "FIG1", BOX],
        ], [1.25, 1.2, 3.25, 0.8, 0.5], ref_col=3)
        s.h3("B. Features Settings")
        s.table(["Toggle", "Setting", "Why", "Ref", "✓"],
                [[k, v[0], v[1], v[2], BOX] for k, v in features_for(c).items()],
                [1.5, 1.2, 3.0, 0.8, 0.5], ref_col=3)
        s.h3("C. Case Flow")
        s.table(["Phase", "Step", "Step type", "Mandatory", "Precondition / note", "Ref"],
                [list(r) for r in c["flow"]], [1.0, 1.45, 0.85, 0.7, 2.25, 0.75], size=7.5, ref_col=5, keep="last")
        s.para(inqy_note(c) + " Mandatory: the design flags no step as mandatory. \"Keep *\" = mandatory as in INQY; "
               "\"Propose\" = our proposal [confirm].", size=8)
        s.h3("D. Relationship Settings and Translation")
        s.table(["Setting", "Value", "Ref", "✓"],
                [[a, b, r, BOX] for a, b, r in rel_rows(c)] +
                [["Translation", "None until SC-D15 (Spanish) is decided", "SC-D15", BOX]],
                [2.2, 3.5, 0.8, 0.5], ref_col=2)
        s.h3("E. Related configuration (pointers)")
        s.table(["Item", "Value", "Ref"],
                [["Service level", f"{c['sl']} (design). Determination rows: {c['sl_rows']}", c["row"] + "C6; WB 5.7"],
                 ["Routing team", c["team"], c["row"] + "C7; WB 5.8"]] +
                [[("Extension fields (subset of §2.8 r1 – propose)" if a == "Extension fields" else a), b, r]
                 for a, b, r in c["related"]],
                [1.5, 4.7, 0.8], ref_col=2, keep="last")
        s.h3("F. Test")
        s.table(["#", "Test", "Pass / Fail", "Date / By"],
                [[str(k), t, "", ""] for k, t in enumerate(c["tests"], 1)], [0.3, 4.9, 0.9, 0.9])
        s.h3("G. Open points")
        for o in c["opens"]:
            s.bullet(o, size=8.5)
        if c.get("asbuilt"):
            s.h3("H. As built in the test tenant")
            s.box("ZADJ version 1 in the test tenant (23 December 2026)", c["asbuilt"], fill=WARN_FILL)

    # ------------------------------------------------------------ 6 resolution codes
    s.h1("6. Resolution codes and the resolution catalog")
    s.table(["Code", "Technique", "How it works", "Built with", "Ref"], [
        ["R1", "First-contact resolution", "Customer Hub action; interaction on the timeline; **no case**", "Standard", "T3R1"],
        ["R2", "Guided case flow", "Phases and steps; S/4 changes from Customer Hub; knowledge + AI summary", "Configuration", "T3R2"],
        ["R3", "Approval-controlled", "Approval step; S/4 posting after approval", "Configuration + D9", "T3R3"],
        ["R4", "Back-office hand-off to S/4", "Mashup or S/4 deep link; status Z1 until done", "Configuration", "T3R4"],
        ["R5", "Field dispatch", "SCv2 service order → S/4 MSO → PM → Clevest; autoflow Z2 / Z5", "Standard", "T3R5"],
        ["R6", "Third-party / regulatory", "Waits on HRSD, JCSA, York County or regulator; Z6 / Z7", "Configuration", "T3R6"],
        ["R7", "Parent–child mass incident", "One parent; subcase per customer; complete with parent", "Configuration", "T3R7"],
        ["R8", "Automated resolution", "Autoflow or S/4 event completes the case", "Configuration + D4", "T3R8"],
    ], [0.45, 1.5, 3.1, 1.2, 0.75], ref_col=4)
    s.box("Resolution catalog – proposal (OP-05, not in the design)", [
        "The design has a **reason code at close** (Fig. 1) but no resolution catalog. The tenant has a "
        "**Resolution Catalog** field (T-07). The SG does not describe it.",
        "Propose: catalog **NNWW_RS Resolution** (ID proposed), one level: RS_R2 Guided, RS_R3 Approved, RS_R4 "
        "Back office, RS_R5 Field work, RS_R6 Third party / regulator, RS_R7 Parent incident, RS_R8 Automated, "
        "plus RS_DUP Duplicate and RS_WDR Withdrawn [confirm]. R1 has no case, so it has no code.",
        "[verify in tenant] which catalog entity the Resolution Catalog field offers, and whether it can be set after "
        "activation. If it is draft-only like the catalog, decide OP-05 **before** activating the case types.",
        "Until decided: leave Resolution Catalog empty; the INQY \"Classify…\" step keeps its own values.",
    ], fill=WARN_FILL)

    # ------------------------------------------------------------ 7 tests
    s.h1("7. Test checklist")
    s.table(["Test", "Do this", "Expected", "Pass / Fail", "Date / By"], [
        ["CT-01", "Open Case Types", "16 Z types ACTIVE; INQY unchanged", "", ""],
        ["CT-02", "Create one case per type", "Category list shows only the type's catalog", "", ""],
        ["CT-03", "Open the status list per schema", "ZA / ZF / ZR as in 1.1 (ZR has Z1, Z2, Z5)", "", ""],
        ["CT-04", "Add parties on ZBIL and ZTPJ", "Z03 offered on ZTPJ only (code list restriction)", "", ""],
        ["CT-05", "Service level per type", "As in sheet E (WB 5.7.1 SL-T1 to SL-T4)", "", ""],
        ["CT-06", "Routing per type", "Case lands in the team of sheet E", "", ""],
        ["CT-07", "ZADJ above the threshold (version 2 – OP-CT-16)", "Approval request; status Pending Approval", "", ""],
        ["CT-08", "ZFLD service order", "Z2 on create; Z5 on confirmation", "", ""],
        ["CT-09", "ZINC parent + 2 subcases", "Subcases complete with the parent", "", ""],
        ["CT-10", "ZHBL → ZADJ subcase", "ZADJ shows under ZHBL", "", ""],
        ["CT-11", "Mandatory step not done", "Phase cannot complete (SG p.475)", "", ""],
        ["CT-12", "Complete any case", "Completion e-mail and survey sent", "", ""],
        ["CT-13", "05 → 06 after 10 days; reopen 06", "06 cannot be reopened", "", ""],
        ["CT-14", "Change Project to TEST", "Types arrive with the same catalog IDs", "", ""],
    ], [0.6, 2.2, 2.6, 0.8, 0.8], keep="last")

    # ------------------------------------------------------------ 8 open points
    s.h1("8. Open points and tenant findings")
    s.h2("8.1 Open points from this document")
    s.table(["ID", "Open point", "Affects"], [
        ["OP-CT-01", "Design ZR (§2.4 r3) lacks Z1, Z2, Z5 and Z8. Build ZR as in WB 5.1.3. Update the design.", "ZWQL, ZBKF, ZCMP, ZTPJ"],
        ["OP-CT-02", "Design says \"7 custom statuses\" (§1 r3) and \"Z1–Z7\" (§2.7 r3); only 6 exist (no Z4, no Z8). "
                     "Z8 Cancelled is optional (WB).", "All"],
        ["OP-CT-03", "Party roles Z01–Z05 and party schema ZP are not in the design (only Processor 40, Team 28). "
                     "Add them to the design.", "All"],
        ["OP-CT-04", "Template: design says \"Sample\"; the tenant has INQY \"Sample Case Type for Invoice Inquiry\". "
                     "Confirm INQY and that no other SAP sample exists.", "All"],
        ["OP-CT-05", "Case flows for the 10 types without a design flow are proposals. Confirm in the workshops.",
         "ZBIL, ZPAY, ZACC, ZMTR, ZBKF, ZNSV, ZTPJ, ZCMP, ZINC, ZBPM"],
        ["OP-CT-06", "Sentryx usage mashup is kept in the design (§2.6, §2.8 r6) although Sentryx AMI determination "
                     "was removed.", "ZHBL"],
        ["OP-CT-07", "ZMOV channel \"SEW portal event\" is outdated; the portal is Avertra MiPortal.", "ZMOV"],
        ["OP-CT-08", "Service order list (§2.8 r7) lacks ZHBL and ZCOL; ZINC is on it but links to a Cityworks "
                     "work order; ZWQL link says \"S/4 notification\".", "ZHBL, ZCOL, ZINC, ZWQL"],
        ["OP-CT-09", "Service level differences design vs WB 5.7: ZNSV SL-STD vs SL-FLD (Seq 16) and SL-URG for "
                     "Immediate (Seq 13); ZMTR design SL-FLD only, WB SL-URG for Immediate (Seq 12); ZINC design "
                     "SL-URG only, WB SL-STD for planned outages (Seq 1); ZWQL RG_WQL_FLOW → SL-STD (Seq 6) is "
                     "neither SL-URG nor SL-REG; ZBKF and ZCMP always SL-REG; SL-STD-H (Seq 17, Urgent) is not in "
                     "the design.", "ZNSV, ZMTR, ZINC, ZWQL, ZBKF, ZCMP, all ZA types"],
        ["OP-CT-10", "Features: Case Hierarchy On for ZHBL and ZADJ (proposal) – WB 5.3 has it only for ZINC. Forms "
                     "On for ZWQL comes from WB, not the design.", "ZHBL, ZADJ, ZWQL"],
        ["OP-CT-11", "Step type for letter requests (D3 / D7) and for \"Classify…\" / notification steps.", "ZHBL, ZADJ, ZCMP, ZBKF, ZWQL"],
        ["OP-CT-12", "Precondition field for branches (category L2 or an extension field).", "ZHBL, ZPAY, ZCOL, ZMOV"],
        ["OP-CT-13", "Send Survey: not mandatory (proposal). Identify Severity deleted (proposal).", "All"],
        ["OP-CT-14", "ZBPM has no category in the catalogs; propose BP_BPM in NNWW_BP.", "ZBPM"],
        ["OP-CT-15", "Letters from ZCOL and ZWQL are in the flows but not in the letter list (§2.8 r9).", "ZCOL, ZWQL"],
        ["OP-CT-16", "Approval and autoflow for ZADJ deferred to version 2: no approval process for cases and no "
                     "autoflow rule in the tenant; thresholds open (design §5 #3). Version 1 uses a To-Do "
                     "\"Supervisor review\". Same applies to ZCOL (hold / deposit waiver) and ZCMP (remedy).",
         "ZADJ, ZCOL, ZCMP"],
        ["OP-CT-17", "Status Z3 is \"Feedback Collection\" in the shared test tenant, not \"Pending Approval\". "
                     "Add a new code (e.g. Z8) or agree Z3 with the tenant owner, and update schemas ZA / ZR.",
         "ZADJ, ZCOL, ZR types"],
        ["OP-CT-18", "Send Survey and Case Complete Notification cannot be kept until a feedback flow and an autoflow "
                     "rule exist (they block activation). Delete them in version 1; add in a later version.", "All"],
        ["OP-CT-19", "A catalog appears in the case type only when it is **Active** and **Used With** includes "
                     "**Case**. UC_BP was used with interactions only; Case was added. UC_CA, UC_MF and UC_RG need "
                     "the same before their case types.", "All"],
        ["OP-04", "Self-Service toggle: default No (MiPortal is the portal).", "All"],
        ["OP-05", "Resolution catalog (section 6).", "All"],
        ["SC-D03", "ZCMP catalog: one field only in the tenant → NNWW_CA.", "ZCMP"],
        ["Design §5", "Open decisions 1–8: catalogue, SL values, approval thresholds, teams, custom-logic ticket, "
                      "division categories, service-order types, CA creation.", "All"],
    ], [0.8, 4.7, 1.5], keep="last")
    s.h2("8.2 Tenant findings used in this document")
    s.table(["ID", "Finding", "Action"], [
        ["T-06", "The case type General tab has a **Party Schema** field. SG p.1040 says the party schema is not "
                 "document type dependent.", "One schema ZP on all 16 types."],
        ["T-07", "The case type has a **Resolution Catalog** field (not in the SG).", "Leave empty; OP-05."],
        ["T-08", "INQY is ACTIVE with an empty Catalog; a catalog cannot be added to an active type.",
         "Copy INQY; set the catalog in the draft."],
        ["T-09", "INQY uses Number Range **cxmcase**.", "Keep cxmcase (the design gives no number range)."],
        ["T-10", "Feature toggles Case Hierarchy, Task Management and Complaint Item, Copy Settings, Translation tab "
                 "and Self-Service toggle are not in the SG.", "Write what you see while building ZADJ."],
        ["T-11", "Case type Catalog list shows only catalogs that are Active and **Used With: Case**. \"Used With\" "
                 "is editable on an active catalog (pencil on hover).", "OP-CT-19."],
        ["T-12", "The Catalog list is loaded when the case template opens: after a catalog change, close and reopen "
                 "the case type.", "Reopen before picking the catalog."],
        ["T-13", "Activation blocks on an AUTOFLOW step without a rule and a FEEDBACK step without a feedback rule.",
         "OP-CT-18."],
        ["T-14", "Party schema copied from CASE kept all 13 roles **mandatory**; a test case could not save "
                 "(\"Please enter a party with role Trusted Authorization Unit\"). Account is locked mandatory.",
         "ZP fixed 23 Dec 2026: only Account mandatory; other 12 optional, still active."],
        ["T-15", "In the shared tenant Z1 = Completed, Z2 / Z3 / Z6 / Z7 = Feedback Collection, Z4 = escalation "
                 "(other users). Z8 is free.", "OP-CT-17."],
        ["T-16", "Copying INQY copies its Version Description \"Invoice inquiry\".", "Change it in the draft."],
        ["T-17", "Case flow changes save immediately; phases reorder by dragging the handle on the phase card. "
                 "An active version is read-only.", "Changes after activation need a new version."],
        ["T-18", "Step types offered: To-Do, Autoflow, Approval, Mashup, Assignment, Input, Feedback, Action.",
         "Approval needs an approval process (OP-CT-16)."],
    ], [0.6, 4.0, 2.4])
    s.para("Add new findings here with the date and the screen.", size=8.5)
    for _ in range(2):
        doc.add_paragraph("_" * 95).paragraph_format.space_after = Pt(8)

    # ------------------------------------------------------------ appendix
    s.h1("Appendix A. Design references")
    s.table(["Ref", "Design section", "Used for"], [
        ["§1 r3", "1 Summary", "Count of statuses and schemas"],
        ["§2.1", "2.1 SAP case capability used", "Copy from Sample; step types; statuses; e-mail and AI"],
        ["§2.2 rN", "2.2 NNWW case-type catalogue (row N = case type N)", "Code, categories, channels, resolution, schema, SL, team, S/4 link"],
        ["§2.3 rN", "2.3 Resolution techniques (R1–R8)", "Section 6; generic flow"],
        ["Fig. 1", "Figure 1 Case lifecycle and resolution techniques", "Close: notes, reason code, survey"],
        ["§2.4", "2.4 Status schemas", "Statuses and schemas (design values)"],
        ["§2.5", "2.5 Service levels and routing", "SL names and targets; routing attributes"],
        ["§2.6 rN", "2.6 Case flows (ZHBL, ZADJ, ZFLD, ZWQL, ZCOL, ZMOV; row N = phase N)", "Sheet C"],
        ["§2.7 rN", "2.7 Configuration required", "Settings paths; approvals; autoflow; templates"],
        ["§2.8 rN", "2.8 Extensions required", "Extension fields, validations, mashups, service order, events, letters"],
        ["§3.3 – §3.8", "3 Extensibility by object", "Service order, BP and premise details"],
        ["§4", "4 Development IDs", "D3, D4, D7, D9"],
        ["§5", "5 Open decisions", "Design open decisions 1–8"],
    ], [0.9, 3.4, 2.7])
    s.para(f"Design: {DESIGN}.docx (v1.3, 18 December 2026, draft for fit-to-standard workshops). "
           f"Workbook: {WBOOK}.docx. SG: Solution Guide for SAP Service Cloud Version 2, November 2026.", size=8.5)

    d.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
