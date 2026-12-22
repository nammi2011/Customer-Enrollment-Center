# -*- coding: utf-8 -*-
"""Word document: Service Catalog Configuration Workbook (NNWW, SAP Service Cloud V2).
A screen-by-screen checklist for the administrator in the SCv2 test tenant.
All NNWW values come from NNWW_SCv2_Service_Catalog_Scope_and_Configuration_v1.0 (the design document).
Screen paths are checked against the Solution Guide for SAP Service Cloud Version 2, November 2026 edition.
Usage: python tools/build_nnww_service_catalog_workbook.py
"""
import os
import re
import sys
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph
from nnww_docx_style import BrandedDoc, ALT_FILL, GREEN_DARK

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs",
                   "NNWW_SCv2_Service_Catalog_Configuration_Workbook_v1.0.docx")
VERSION = "1.0"
DATE = "22 December 2026"
DESIGN = "NNWW_SCv2_Service_Catalog_Scope_and_Configuration_v1.0"
BOX = "\u2610"     # unticked box for the Done column
W = 7.0              # usable portrait width in inches
STEP_W = [0.3, 1.6, 2.35, 1.75, 1.0]
STEP_H = ["#", "Where (screen path)", "What to do", "Value to enter", "Done ✓ / Date / By"]
INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`)")

# ---------------------------------------------------------------- screen paths (SG Nov wording)
P_ROLES = "User Menu > System Settings > All Settings > Users and Control > Roles"
P_CATDEF = "User Menu > System Settings > All Settings > Service Catalogs > Catalog Definition"
P_IMPORT = "User Menu > System Settings > All Settings > Data Import and Export > Import and Export Data"
P_CASETYPES = "User Menu > System Settings > All Settings > Cases > Case Types"
P_SL = "User Menu > System Settings > All Settings > Cases > Service Levels"
P_SLD = "User Menu > System Settings > All Settings > Cases > Service Level Determination"
P_RTT = "User Menu > System Settings > All Settings > Cases > Case Routing to Team"
P_LIW = "User profile > System Settings > Agent Desktop > Live Interaction Widget Settings"
P_GEN = "User profile > System Settings > Agent Desktop > General Settings"
P_CALLRES = "User Menu > System Settings > All Settings > Phone Calls > Call Results"
P_CSP = "User Menu > System Settings > All Settings > General > Content Security Policy Settings"
P_EXT = "User Menu > System Settings > All Settings > Extensibility > Extensibility Administration"
P_CTI = "User Menu > System Settings > All Settings > CTI > CTI Configuration"


def runs(p, text, size=None, bold=False, color=None):
    """Add text to paragraph p with **bold** and `code` markup."""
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


class Workbook:
    def __init__(self):
        self.d = BrandedDoc("NNWW  |  SCv2 Service Catalog Configuration Workbook", f"v{VERSION}  |  {DATE}")
        self.doc = self.d.doc

    # -- basic blocks
    def h1(self, text, new_page=True):
        p = self.d.h(text, 1)
        p.paragraph_format.page_break_before = new_page or None
        return p

    def h2(self, text):
        return self.d.h(text, 2)

    def para(self, text, size=None, italic=False):
        p = self.doc.add_paragraph()
        runs(p, text, size=size)
        if italic:
            for r in p.runs:
                r.italic = True
        return p

    def bullet(self, text):
        p = self.doc.add_paragraph(style="List Bullet")
        runs(p, text); p.paragraph_format.space_after = Pt(2)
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

    def table(self, headers, rows, widths, size=8, bold_last=False, keep=None):
        t = self.d.table(headers, [[""] * len(headers) for _ in rows], widths, size=size)
        for ri, row in enumerate(rows, 1):
            for ci, val in enumerate(row):
                p = t.rows[ri].cells[ci].paragraphs[0]
                for r in list(p.runs):
                    r._r.getparent().remove(r._r)
                runs(p, str(val), size=size, bold=(bold_last and ri == len(rows)))
        for r in t.rows:
            r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if keep is None:
            keep = "all" if len(rows) <= 22 else "last"
        keep_rows = t.rows if keep == "all" else t.rows[-3:]
        for r in keep_rows:
            for c in r.cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = True
        if keep == "last":
            self.doc.paragraphs[-1].paragraph_format.keep_with_next = True
        return t

    def steps(self, rows, check=None):
        """rows = [(where, what, value)]; adds #, Done column and an optional final Check row."""
        body = [[str(i), w, a, v, BOX] for i, (w, a, v) in enumerate(rows, 1)]
        if check:
            body.append(["✓", check[0], "**Check:** " + check[1], check[2], BOX])
        return self.table(STEP_H, body, STEP_W, size=8)

    def box(self, title, lines, fill=ALT_FILL):
        t = self.doc.add_table(rows=1, cols=1)
        t.style = "Table Grid"; t.autofit = False
        c = t.rows[0].cells[0]; c.width = Inches(W)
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
            gc.set(qn("w:w"), str(int(W * 1440)))
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def signoff(self, text):
        p = self.doc.add_paragraph()
        runs(p, text + "     Done " + BOX + "     Date ____________     By ________", size=8.5, bold=True)
        p.paragraph_format.space_after = Pt(8)
        return p


# ---------------------------------------------------------------- NNWW values (from the design document)
CR = [  # design 3.4
    ("CR_BILL", "Bill question", "BP_BILL"),
    ("CR_HBL", "High bill", "BP_HBL"),
    ("CR_PAY", "Payment or payment plan", "BP_PAY, BP_ARR"),
    ("CR_COL", "Disconnection or reconnection", "BP_COL"),
    ("CR_ADJ", "Adjustment or refund", "BP_ADJ"),
    ("CR_MOV", "Start, stop or transfer service", "CA_MOV"),
    ("CR_ACC", "Change of customer data", "CA_ACC"),
    ("CR_INC", "Leak, main break or no water", "MF_INC"),
    ("CR_FLD", "Field visit", "MF_FLD"),
    ("CR_MTR", "Meter or usage data", "MF_MTR"),
    ("CR_WQL", "Water quality", "RG_WQL, RG_LCR"),
    ("CR_NSV", "New service or backflow", "MF_NSV, RG_BKF"),
    ("CR_POR", "Customer portal (MiPortal)", "none (new)"),
    ("CR_CMP", "Complaint", "CA_CMP"),
    ("CR_OTH", "Other", "CA_INF"),
]

BP = [  # design 3.3.1
    ("BP_BILL", "Bill inquiry", "BP_BILL_EXPL", "Explain bill / charges", "Proposal"),
    ("", "", "BP_BILL_COPY", "Copy of bill", "Proposal"),
    ("", "", "BP_BILL_OTH", "Other bill inquiry", "Decided (rule)"),
    ("BP_HBL", "High bill", "BP_HBL_INV", "High bill investigation", "Proposal"),
    ("", "", "BP_HBL_OTH", "Other high bill", "Decided (rule)"),
    ("BP_ADJ", "Adjustments", "BP_ADJ_LEAK", "Leak adjustment", "Decided"),
    ("", "", "BP_ADJ_FROZEN", "Frozen / burst pipe", "Decided"),
    ("", "", "BP_ADJ_XMTR", "Cross-meter / wrong premise", "Decided"),
    ("", "", "BP_ADJ_EST", "Estimated read correction", "Decided"),
    ("", "", "BP_ADJ_FEE", "Fee waiver", "Decided"),
    ("", "", "BP_ADJ_COURT", "Courtesy credit", "Decided"),
    ("", "", "BP_ADJ_OTH", "Other adjustment", "Decided (rule)"),
    ("BP_PAY", "Payments", "BP_PAY_MISS", "Payment not posted", "Proposal"),
    ("", "", "BP_PAY_PLEDGE", "Agency pledge", "Proposal"),
    ("", "", "BP_PAY_OTH", "Other payment", "Decided (rule)"),
    ("BP_ARR", "Payment arrangement", "BP_ARR_REQ", "Arrangement request", "Proposal"),
    ("", "", "BP_ARR_APPR", "Arrangement approval", "Proposal"),
    ("", "", "BP_ARR_ASSIST", "Bill assistance (from G15 form)", "Proposal [category to confirm]"),
    ("", "", "BP_ARR_OTH", "Other arrangement", "Decided (rule)"),
    ("BP_COL", "Collections / disconnection", "BP_COL_HOLD_MED", "Medical hold", "Decided"),
    ("", "", "BP_COL_HOLD_DISP", "Dispute hold", "Decided"),
    ("", "", "BP_COL_RECON", "Reconnection", "Decided"),
    ("", "", "BP_COL_OTH", "Other collections", "Decided (rule)"),
    ("BP_TPJ", "Third party", "BP_TPJ_OTH", "Other third party", "Decided (rule); ZTPJ [confirm]"),
]

CA = [  # design 3.3.2
    ("CA_MOV", "Start / stop / transfer", "CA_MOV_IN", "Move in / start", "Decided"),
    ("", "", "CA_MOV_OUT", "Move out / stop", "Decided"),
    ("", "", "CA_MOV_XFER", "Transfer", "Decided"),
    ("", "", "CA_MOV_OTH", "Other move", "Decided (rule)"),
    ("CA_ACC", "Account maintenance", "CA_ACC_NAME", "Name change", "Decided"),
    ("", "", "CA_ACC_DECEASED", "Deceased customer", "Decided"),
    ("", "", "CA_ACC_BANKR", "Bankruptcy", "Decided"),
    ("", "", "CA_ACC_OTH", "Other account", "Decided (rule)"),
    ("CA_CMP", "Complaint", "CA_CMP_STAFF", "Employee / staff conduct", "Decided"),
    ("", "", "CA_CMP_SERVICE", "Service complaint", "Decided"),
    ("", "", "CA_CMP_REGUL", "Regulator-referred", "Decided"),
    ("", "", "CA_CMP_BILL", "Billing complaint", "Proposal"),
    ("", "", "CA_CMP_COL", "Collections / disconnection complaint", "Proposal"),
    ("", "", "CA_CMP_CREW", "Field crew conduct", "Proposal"),
    ("", "", "CA_CMP_RESTORE", "Property restoration", "Proposal"),
    ("", "", "CA_CMP_WQ", "Water quality complaint", "Proposal"),
    ("", "", "CA_CMP_METER", "Meter / AMI complaint", "Proposal"),
    ("", "", "CA_CMP_POLICY", "Policy complaint", "Proposal"),
    ("", "", "CA_CMP_PORTAL", "Portal / IVR complaint", "Proposal"),
    ("", "", "CA_CMP_CLAIM", "Damage claim (to Risk Management)", "Proposal"),
    ("", "", "CA_CMP_OTH", "Other complaint", "Decided (rule)"),
    ("CA_CPL", "Compliment", "CA_CPL_OTH", "Compliment", "Decided (rule)"),
    ("CA_INF", "General information", "CA_INF_SLCOVER", "Service-line cover programme", "Conditional"),
    ("", "", "CA_INF_OTH", "Other information", "Decided (rule)"),
]

MF = [  # design 3.3.3
    ("MF_MTR", "Meter / AMI", "MF_MTR_READ", "Meter read", "Decided"),
    ("", "", "MF_MTR_TEST", "Meter test", "Decided"),
    ("", "", "MF_MTR_AMIALERT", "AMI alert", "Decided"),
    ("", "", "MF_MTR_EXCH", "Meter exchange", "Decided"),
    ("", "", "  L3: MF_MTR_EXCH_W1", "Level 3 under MF_MTR_EXCH: one per AMI wave (_W1, _W2 …)", "Decided"),
    ("", "", "MF_MTR_OTH", "Other meter", "Decided (rule)"),
    ("MF_FLD", "Field service", "MF_FLD_LEAK", "Leak (customer side / meter)", "Decided"),
    ("", "", "MF_FLD_PRESSURE", "Low / high pressure", "Decided; boundary to RG_WQL_FLOW [confirm]"),
    ("", "", "MF_FLD_TURNON", "Turn on", "Decided"),
    ("", "", "MF_FLD_REWORK", "Rework / revisit", "Decided"),
    ("", "", "MF_FLD_OTH", "Other field", "Decided (rule)"),
    ("MF_NSV", "New service (BPD-10)", "MF_NSV_NSI", "New service installation", "Decided"),
    ("", "", "MF_NSV_SDF", "[copy name from BPD-10 §10.2.x]", "Decided"),
    ("", "", "MF_NSV_ADJ", "[copy name from BPD-10 §10.2.x]", "Decided"),
    ("", "", "MF_NSV_DEMO", "Demolition", "Decided"),
    ("", "", "MF_NSV_FLOWTEST", "Flow test (new service)", "Decided"),
    ("", "", "MF_NSV_SPDE", "[copy name from BPD-10 §10.2.x]", "Decided"),
    ("", "", "MF_NSV_HYDRANT", "Hydrant (new service)", "Decided"),
    ("", "", "MF_NSV_OTH", "Other new service", "Decided (rule)"),
    ("MF_INC", "Main break / outage", "MF_INC_MAIN", "Main break", "Decided"),
    ("", "", "MF_INC_NOWATER", "No water", "Decided"),
    ("", "", "MF_INC_PLANNED", "Planned outage", "Decided"),
    ("", "", "MF_INC_HYDRANT", "Hydrant incident", "Decided"),
    ("", "", "MF_INC_OTH", "Other incident", "Decided (rule)"),
]

RG = [  # design 3.3.4 (with S/4 WQ code)
    ("RG_WQL", "Water quality", "RG_WQL_TASTE", "Taste / odour", "ZW1", "Decided"),
    ("", "", "RG_WQL_COLOR", "Colour", "ZW2", "Decided"),
    ("", "", "RG_WQL_FLOW", "Flow / pressure test (customer request)", "ZW3 (new)", "Decided; SL-STD [confirm]"),
    ("", "", "RG_WQL_ILLNESS", "Illness reported", "ZW4", "Decided; restricted visibility"),
    ("", "", "RG_WQL_FLUSH", "Flushing request", "ZW2", "Decided"),
    ("", "", "RG_WQL_CLOUDY", "Cloudy / air in water", "[confirm]", "Proposal"),
    ("", "", "RG_WQL_PARTICLE", "Particles", "[confirm]", "Proposal"),
    ("", "", "RG_WQL_OTH", "Other water quality", "[confirm]", "Decided (rule)"),
    ("RG_BKF", "Backflow / cross-connection", "RG_BKF_TEST", "Backflow test", "—", "Decided"),
    ("", "", "RG_BKF_DISPUTE", "Backflow dispute", "—", "Decided"),
    ("", "", "RG_BKF_OTH", "Other backflow", "—", "Decided (rule)"),
    ("RG_LCR", "Lead service line (LCRR)", "RG_LCR_INQ", "Lead line inquiry", "—", "Decided"),
    ("", "", "RG_LCR_MATERIAL", "Service line material", "—", "Decided"),
    ("", "", "RG_LCR_OTH", "Other lead line", "—", "Decided (rule)"),
]

CASE_CATALOGS = [  # design 3.2 and 3.5
    ("NNWW_BP", "Billing & Payments", "ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZTPJ, ZBPM"),
    ("NNWW_CA", "Customer & Account", "ZMOV, ZACC (ZCMP additional, see step 5)"),
    ("NNWW_MF", "Metering & Field", "ZMTR, ZFLD, ZNSV, ZINC"),
    ("NNWW_RG", "Regulatory", "ZWQL, ZBKF (ZCMP primary, see step 5)"),
]

TREE_W = [1.0, 1.2, 1.5, 1.9, 0.95, 0.45]
TREE_H = ["L1 ID", "L1 name", "L2 ID", "L2 name", "Status", "✓"]
RG_W = [0.95, 1.05, 1.45, 1.6, 0.6, 0.95, 0.4]
RG_H = ["L1 ID", "L1 name", "L2 ID", "L2 name", "WQ code", "Status", "✓"]


def build():
    for path in (OUT,):
        if os.path.exists(path):
            sys.exit(f"Output exists, not overwritten: {path}")
    wb = Workbook()
    d, doc = wb.d, wb.doc

    # ============================================================ cover
    d.title("Service Catalog Configuration Workbook",
            "Step-by-step setup of service catalogs for Chat, Case, Letter interaction, Phone interaction "
            "and Phone call in SAP Service Cloud V2",
            f"Newport News Waterworks  |  Version {VERSION}  |  {DATE}")
    wb.table(["Version", "Description", "Date", "Author"],
             [[VERSION, "First version.", DATE, "Nammiai"]], [0.8, 3.6, 1.3, 1.3])
    wb.table(["Item", "Value"], [
        ["Client", "Newport News Waterworks (NNWW)"],
        ["System", "SAP Service Cloud Version 2 (SCv2), replacing SAP CRM 7.0. Back end: SAP S/4HANA Utilities 2025. "
                   "Portal: Avertra MiPortal. CTI: Zoom Contact Center (dummy adapter for tests)."],
        ["Tenant", "SCv2 test tenant (build and rehearsal). TEST and PRD follow step 11."],
        ["Companion design document", f"{DESIGN}.docx (the source of every NNWW value in this workbook)"],
        ["Review", "BPD-03 (case catalogs) and BPD-09 (contact reasons)"],
    ], [1.8, 5.2])

    wb.h2("How to use this workbook")
    for x in (
        "Do the steps **in order**. Step 0 first. Some settings cannot be undone (see 0.2).",
        "Each step is a table. Do one row at a time. When a row is done, tick **Done ✓** and write the date "
        "and your initials in the last column.",
        "The **Where** column gives the screen path as the SAP Solution Guide writes it. "
        "\"User Menu\" and \"User profile\" are the same menu at the top right.",
        "Values marked **Proposal** are not yet signed off. You can build them in the test tenant. "
        "They must be confirmed in BPD-03 or BPD-09 before PRD.",
        "**[verify in tenant]** means the SAP guide does not say how the screen behaves. Write what you see in the "
        "Done column or in the notes box at the end of the step.",
        "Short page references (for example \"SG Nov p.496\") point to the Solution Guide for SAP Service Cloud "
        "Version 2, November 2026 edition. They are in the small \"Ref\" line under each table.",
        f"The reasons behind each value are in the design document {DESIGN}. This workbook does not repeat them.",
    ):
        wb.bullet(x)

    wb.h2("Steps at a glance")
    wb.table(["Step", "What you build", "Needed for"], [
        ["0", "Before you start: checks, what cannot be undone, open decisions", "All"],
        ["1", "Business roles: catalog apps for admin and agents; then a rehearsal (1.1)", "All"],
        ["2", "Contact Reasons catalog NNWW_CR (manual)", "Phone interaction, Phone call, Chat"],
        ["3", "Four case catalogs NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG (manual)", "Case"],
        ["4", "Alternative to 2 and 3: load the catalogs by Data Import", "TEST and PRD"],
        ["5", "Case types with catalog, service level determination, routing to team", "Case"],
        ["6", "Phone interaction and Phone call: checks and call results", "Phone"],
        ["7", "Chat channel and checks (only if Zoom chat is licensed)", "Chat"],
        ["8", "Letter interaction (no catalog; categorize the case)", "Letter"],
        ["9", "Mandatory category (later, after the SAP support ticket)", "All"],
        ["10", "Test checklist", "All"],
        ["11", "Transport to TEST and PRD", "All"],
        ["12", "Open points after the build", "All"],
        ["A", "Appendix: quick reference of settings paths", "All"],
    ], [0.5, 4.5, 2.0])

    # ============================================================ 0
    wb.h1("0. Before you start")
    wb.h2("0.1 Check your access and the tenant")
    wb.steps([
        ("—", "Log on to the SCv2 **test tenant** with your administrator user.", "Business user with an admin business role (Admin switch on)"),
        (P_CATDEF, "Open the screen. If it does not open, your admin role lacks the Service Catalog apps: "
                   "do step 1 rows 1 to 4 now, then come back.", "—"),
        (P_CATDEF, "Look at the catalog list. Write down any catalog that already exists.", "Existing catalogs: ________"),
        (P_CASETYPES, "Look at the case types. Note which NNWW Z case types already exist and their status "
                      "(Draft or Active). An **active** case type cannot get a catalog any more.", "Active Z case types: ________"),
        ("—", "Have the design document open next to this workbook.", "Design document named on the cover"),
    ])
    wb.ref("SG Nov p.274 (admin role); p.475 (catalog only in draft); p.496.")

    wb.h2("0.2 What cannot be undone")
    wb.box("Read this before you save anything", [
        "A **category ID** cannot be changed after you enter it. Only the name and the description can change (SG Nov p.496).",
        "A catalog or category that is **activated and then deactivated cannot be activated again** (SG Nov p.497). "
        "An ID is never reused.",
        "A catalog can be set on a case type **only while the case type is a draft**. \"You cannot add a catalog later.\" "
        "(SG Nov p.475).",
        "Whether the catalog **entities** (Case, Phone call, Chat, Email) can change after activation is not stated. "
        "Decide them before you activate. **[verify in tenant]**",
        "Catalogs are master data. They are not moved by change project. TEST and PRD must get the same "
        "Catalog Display IDs (step 11).",
    ], fill="FDF2E9")

    wb.h2("0.3 Decisions still open that affect the build")
    wb.box("Before you start: decisions still open (only those that block a step)", [
        "**SC-D01 Catalog model.** Build option A: four case catalogs plus the one-level NNWW_CR. If BPD-03 / BPD-09 "
        "choose a single 2-level catalog or a 2-level NNWW_CR, steps 2 and 3 change. Do not build in PRD before this is decided.",
        "**SC-D02 Mandatory category.** Dynamic property rules on Case, Phone Call and Chat Interaction have restricted "
        "availability. Open the SAP support ticket now. Step 9 waits for it.",
        "**SC-D03 ZCMP catalog.** Build ZCMP with NNWW_RG. Add NNWW_CA as an additional catalog only if the tenant offers it (step 5).",
        "**SC-D07 CR_NOSVC.** Add the reason \"No service contact\" only if approved. Once it is active, it can only "
        "be deactivated, never activated again, and its ID is never reused.",
        "**SC-D09 Inbound letters.** Step 8 uses option A (scan attached to the case). Role steps for option C only if chosen.",
        "**SC-D10 Chat at go-live.** Do step 7 only if Zoom chat is licensed.",
        "**SC-D11 CTI channel ID.** ZOOM_VOICE or PHONE. Use one ID in all documents (step 6).",
        "**SC-D14 Catalog header IDs.** Steps 2 to 4 use NNWW_BP / _CA / _MF / _RG / _CR (Proposal). The same Catalog "
        "Display IDs must be used in every tenant (step 11). Confirm them before you build in TEST or PRD.",
        "**SC-D16 ZHBL and ZTPJ.** Case types or categories. The design document says: decide before the case type "
        "build (step 5).",
    ])

    # ============================================================ 1
    wb.h1("1. Business roles: catalog apps")
    wb.para("The business service \"Service Catalog\" (technical name sap.crm.service.serviceCategoryService) has four apps. "
            "Admins get the two settings apps. Agents get the two apps they use in cases, calls and chats.")
    wb.table(["App (UI app name)", "SAP name", "Who gets it"], [
        ["serviceCatalogAdmin", "Service Category Catalog Settings", "Admin role only"],
        ["serviceCatalogClassification", "Service Category Catalog", "Admin role only"],
        ["serviceCategoryPath", "Service Category Path", "All agent roles (Z_CSR and others)"],
        ["serviceCatalogSelection", "Service Category Catalog Selection", "All agent roles (Z_CSR and others)"],
    ], [2.2, 2.6, 2.2])
    wb.para("Each full UI app name has the prefix sap.crm.servicecategoryservice.uiapp, for example "
            "sap.crm.servicecategoryservice.uiapp.serviceCatalogAdmin. When you add the business service to a role, "
            "its apps are added to the app list. You switch each app on or off.", size=8.5)
    wb.steps([
        (P_ROLES, "Choose **Business Roles** from the drop-down list. Open your admin role in detail view.", "Admin business role: ________"),
        ("Role > Details tab > Business Services", "Check that \"Service Catalog\" is on the role. If not, choose "
         "Search and Add Business Services, search for it and add it.", "Service Catalog (sap.crm.service.serviceCategoryService)"),
        ("Role > Apps List", "Find the Service Catalog apps. Switch the two admin apps **on**.", "serviceCatalogAdmin; serviceCatalogClassification"),
        ("Role", "Save. Activate the role.", "—"),
        (P_ROLES, "Open the agent role in detail view.", "Z_CSR"),
        ("Role > Details tab > Business Services", "Check that \"Service Catalog\" is on the role. Add it if missing.", "Service Catalog"),
        ("Role > Apps List", "Switch the two agent apps **on**. Switch the two admin apps **off**.",
         "On: serviceCategoryPath; serviceCatalogSelection. Off: serviceCatalogAdmin; serviceCatalogClassification"),
        ("Role", "Save. Activate the role.", "—"),
        (P_ROLES, "Repeat rows 5 to 8 for every other agent role that handles cases, calls or chats.", "Roles: ________"),
        ("—", "Log off and log on again (admin user and one test agent), so the new apps load.", "—"),
    ], check=(P_CATDEF, "As admin, the screen opens. Both roles are Active. The test agent role shows only the two "
              "agent apps switched on.", "—"))
    wb.ref("SG Nov p.273-275 §13.2.2 (Business Roles; Service Catalog is a default service; apps switched on or off); "
           "p.301 §13.2.5 (apps); p.406-407 (Search and Add Business Services, Apps List).")

    wb.h2("1.1 Rehearse first with a throw-away catalog and case type").paragraph_format.page_break_before = True
    wb.para("Do one dry run now, after the roles and before you build the NNWW catalogs. Then you know every screen, "
            "and a mistake does not touch an NNWW ID. SAP describes deactivation, not deletion, so plan that the test "
            "objects stay in the tenant. Use clear test names.")
    wb.steps([
        (P_CATDEF, "Create a test catalog. Entity: Case. Add one parent category and one subcategory. Activate.",
         "Catalog ID ZTEST, name \"Test catalog - do not use\"; categories ZTEST_A, ZTEST_A_1"),
        (P_CASETYPES, "Copy an active case type to a new case type. In the draft, select catalog ZTEST. Activate.",
         "Case type ZT01, description \"Test - do not use\""),
        ("Cases (agent view)", "Create a ZT01 case. Open Category. Pick ZTEST_A_1. Save.", "—"),
        (P_CATDEF, "Deactivate ZTEST_A_1 and then the catalog ZTEST. Note what the saved ZT01 case shows. "
                   "(Test SC-CS-06 in step 10 uses this result.)", "Write result: ________"),
    ], check=("—", "You have seen every screen used in steps 2, 3 and 5.", "—"))
    wb.ref("SG Nov p.474-475 (case type), p.496-497 (catalog).")

    # ============================================================ 2
    wb.h1("2. Create the Contact Reasons catalog NNWW_CR")
    wb.para("One level only. Used on phone calls, chats and emails. **Not** used on cases. "
            "All reasons are **Proposal** for BPD-03 / BPD-09.")
    wb.steps([
        (P_CATDEF, "Select the Create icon.", "—"),
        ("Catalog header", "Enter Name, ID and Description. Save.",
         "Name: Contact Reasons; ID: **NNWW_CR** (Proposal); Description: plain text, up to 500 characters"),
        ("Catalog > entities", "Select the entities to use the catalog with.",
         "Tick **Phone call, Chat, Email**. Do **not** tick Case."),
        ("Catalog > Add Parent Category icon", "Add one parent category for each row of table 2.1. "
         "Enter Name, ID and Description. Save after each one.", "Table 2.1 (15 rows)"),
        ("Catalog", "Do **not** add subcategories. NNWW_CR has one level.", "—"),
        ("Catalog", "Check every ID against table 2.1 **before** you save it. The ID cannot change later.", "—"),
        ("Catalog > Add Parent Category icon", "Only if SC-D07 is approved: add CR_NOSVC.",
         "CR_NOSVC: No service contact (wrong number, silent, vendor)"),
        ("Catalog > Translate toggle", "Optional. Only if Spanish is decided (SC-D15). Select the target language. "
         "Enter the translated name and description.", "Spanish texts from BPD-09"),
        ("Catalog header > Activate", "Activate the catalog.", "—"),
    ], check=(P_CATDEF, "NNWW_CR is Active. 15 categories (16 with CR_NOSVC). Entities: Phone call, Chat, Email only.", "—"))
    wb.ref("SG Nov p.496-497 §22.1 (create, activate); p.498-499 §22.3 (translate); p.899 (object types Phone 86, Chat 1976, Email 39).")

    wb.h2("2.1 Contact reasons to enter")
    rows = [[str(i), cid, name, l1, BOX] for i, (cid, name, l1) in enumerate(CR, 1)]
    rows.append(["16", "CR_NOSVC", "No service contact (wrong number, silent, vendor) - **only if SC-D07 approved**", "—", BOX])
    wb.table(["#", "ID", "Name (agent text)", "Maps to case L1 (for information)", "✓"],
             rows, [0.35, 1.2, 3.0, 1.95, 0.5])
    wb.para("Description: write one short plain sentence per reason. Do not put personal data in names or descriptions.", size=8.5)

    # ============================================================ 3
    wb.h1("3. Create the four case catalogs")
    wb.para("Build the case catalogs **before** the case types (step 5). Each catalog is used on **Case only**. "
            "Use the same actions for each catalog, then tick each category in the tree tables 3.1 to 3.4.")
    wb.table(["Catalog ID (Proposal)", "Catalog name", "Entity", "Case types (step 5)"],
             [[c, n, "Case", t] for c, n, t in CASE_CATALOGS], [1.4, 1.6, 0.7, 3.3])
    wb.h2("3.0 Actions for each case catalog")
    wb.steps([
        (P_CATDEF, "Select the Create icon.", "—"),
        ("Catalog header", "Enter Name, ID and Description. Save.", "From the table above"),
        ("Catalog > entities", "Select the entities.", "Tick **Case** only. Do **not** tick Phone call, Chat or Email."),
        ("Catalog > Add Parent Category icon", "Add each level 1 (L1) category. Enter Name, ID, Description. Save.", "L1 rows of the tree table"),
        ("Action column > Add Subcategory icon", "On each L1 row, add its level 2 (L2) categories. Enter Name, ID, Description. Save.",
         "L2 rows of the tree table"),
        ("Action column > Add Subcategory icon", "NNWW_MF only: on MF_MTR_EXCH add the level 3 wave category.", "MF_MTR_EXCH_W1"),
        ("Catalog", "Check every ID against the tree table before you save it.", "—"),
        ("Catalog", "Write a clear description for each category. SAP uses descriptions for AI category prediction later.",
         "Plain text, up to 500 characters, no personal data"),
        ("Catalog > Translate toggle", "Optional. Only if Spanish is decided (SC-D15).", "—"),
        ("Catalog header > Activate", "Activate the catalog.", "—"),
    ], check=(P_CATDEF, "All four catalogs Active. Entity Case only. Category count matches the tree tables.", "—"))
    wb.ref("SG Nov p.496-497 §22.1 (up to 4 levels; ID fixed; activate); p.563, p.704 (descriptions used by AI).")

    def tree(title, cat, data, note=None, wq=False):
        wb.h2(title)
        if wq:
            rows = [[a, b, c, dd, e, f, BOX if c else ""] for a, b, c, dd, e, f in data]
            wb.table(RG_H, rows, RG_W, size=8)
        else:
            rows = [[a, b, c, dd, e, BOX] for a, b, c, dd, e in data]
            wb.table(TREE_H, rows, TREE_W, size=8)
        if note:
            wb.para(note, size=8.5).paragraph_format.keep_with_next = True
        wb.signoff(f"Catalog {cat} built and activated:")

    tree("3.1 Billing & Payments (NNWW_BP)", "NNWW_BP", BP,
         "Note: BP_HBL and BP_TPJ depend on decision SC-D16 (ZHBL and ZTPJ may become categories). "
         "Build them as listed for the test tenant.")
    tree("3.2 Customer & Account (NNWW_CA)", "NNWW_CA", CA,
         "Note: complaint rows marked Proposal follow BPD-03 (SC-D05). CA_INF_SLCOVER only if the service-line cover "
         "programme is endorsed.")
    tree("3.3 Metering & Field (NNWW_MF)", "NNWW_MF", MF,
         "Note: MF_MTR_EXCH_W1 is level 3. Add one wave category per AMI wave (_W2, _W3 …) when the wave starts, and "
         "deactivate it after the wave. The names of MF_NSV_SDF, MF_NSV_ADJ and MF_NSV_SPDE are not in the design "
         "document: copy them from BPD-10 §10.2.x before you save.")
    tree("3.4 Regulatory (NNWW_RG)", "NNWW_RG", RG,
         "Note: the WQ code column is for information. It is not entered in the catalog. It is used later by the case "
         "determination that fills the case field \"WQ code\" (mechanism [verify in tenant]).", wq=True)
    wb.para("Status legend: **Decided** = CG-04 baseline or workshop decision. **Decided (rule)** = the \"Other\" child "
            "that every L1 must have. **Proposal** = to confirm in BPD-03. **Conditional** = only if the named condition is met.",
            size=8.5)

    # ============================================================ 4
    wb.h1("4. Alternative: load the catalogs by Data Import")
    wb.para("Use this for TEST and PRD (step 11), so the IDs are the same in every tenant. You can also use it in the test "
            "tenant instead of steps 2 and 3. Service Catalog and Service Category support Create, Update (complete entity), "
            "Simulation and Export. They do **not** support Initial Load.")
    wb.steps([
        (P_IMPORT, "Select Download Template. Select entity **Service Catalog**. File type CSV. Complete Entity on. "
                   "Select Download Template.", "Zip with root file and translation files"),
        (P_IMPORT, "Repeat for entity **Service Category**.", "Zip with root file and translation files"),
        ("Service Catalog root file", "Enter one row per catalog. Columns in table 4.1.", "5 rows: NNWW_BP, _CA, _MF, _RG, _CR"),
        ("Service Category root file", "Enter one row per category. Columns in table 4.2. L1 rows have a blank parent.",
         "All rows of tables 2.1 and 3.1-3.4"),
        ("Translation files", "Keep the files Catalog Names, Catalog Descriptions, Category Names and Category Descriptions "
         "in the package, **even if they are empty**.", "Empty unless Spanish is decided"),
        ("Each CSV file", "Save as **UTF-8** CSV. Separator comma or semicolon. Do not rename the template files. "
                         "Do not move the external_key and parent_external_key columns.", "Log on in the same language as the template (English)"),
        ("Zip file", "Select the CSV files themselves (not the folder) and create a zipped folder. "
                     "Leave out the code list files.", "—"),
        (P_IMPORT, "Select Import > Create. Select Complete Entity. Initial Load **off**. **Simulation Mode on**. "
                   "File type CSV. Browse for the Service Catalog zip. Select Import Data.", "Service Catalog zip"),
        (P_IMPORT, "Read the errors. Fix the files. Simulate again until there are no errors. "
                   "Simulation does not check parent-child links.", "—"),
        (P_IMPORT, "Import again with Simulation Mode **off**.", "Service Catalog zip"),
        (P_IMPORT, "Repeat rows 8 to 10 for the Service Category zip. Import catalogs **before** categories.", "Service Category zip"),
        (P_CATDEF, "Open each catalog. Compare the tree with tables 3.1-3.4 and 2.1. Then Activate each catalog.", "—"),
    ], check=(P_CATDEF, "5 catalogs Active. Display IDs NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG, NNWW_CR.", "—"))
    wb.ref("SG Nov p.811 §45.1.1 (download template); p.812-814 §45.1.2 (UTF-8, empty subentity files, zip); "
           "p.814-815 §45.1.3 (create, simulation); p.826 §45.7 (supported operations); p.896-899 §45.7.19-45.7.20 (columns).")

    wb.h2("4.1 Service Catalog root file")
    wb.table(["Column", "NNWW value"], [
        ["external_key", "Your own unique key, for example CAT_BP"],
        ["Catalog ID", "Unique technical ID (required) [verify in tenant format]"],
        ["Catalog Display ID", "NNWW_BP / NNWW_CA / NNWW_MF / NNWW_RG / NNWW_CR (same in every tenant)"],
        ["Catalog Name", "Billing & Payments / Customer & Account / Metering & Field / Regulatory / Contact Reasons"],
        ["Catalog Description", "Plain text, up to 500 characters"],
        ["Use Images", "false"],
        ["Catalog Status", "Code from the catalog status file in the template"],
        ["Object Types Supported", "Case catalogs: \"2886\". NNWW_CR: \"86\";\"1976\";\"39\""],
    ], [2.0, 5.0])
    wb.h2("4.2 Service Category root file")
    wb.table(["Column", "Rule"], [
        ["parent_external_key", "external_key of the parent category. Blank for level 1"],
        ["external_key", "Unique for every row"],
        ["Catalog Display ID", "Required, for example NNWW_BP"],
        ["Category Display ID", "Required, for example BP_ADJ_LEAK"],
        ["Image URL", "Blank"],
        ["Category Name", "Required. Stored as English"],
        ["Category Description", "Plain text"],
        ["Category Status", "Code from the category status file in the template"],
        ["Parent Category Display ID", "Blank for level 1"],
    ], [2.0, 5.0])

    # ============================================================ 5
    wb.h1("5. Case types, service levels and routing")
    wb.h2("5.1 Case type to catalog")
    wb.table(["Case type", "Catalog to select", "Note", "✓"], [
        ["ZBIL", "NNWW_BP", "", BOX], ["ZHBL", "NNWW_BP", "May become a category under ZBIL (SC-D16)", BOX],
        ["ZADJ", "NNWW_BP", "", BOX], ["ZPAY", "NNWW_BP", "", BOX], ["ZCOL", "NNWW_BP", "", BOX],
        ["ZTPJ", "NNWW_BP", "May become a category plus status Z7 (SC-D16)", BOX], ["ZBPM", "NNWW_BP", "", BOX],
        ["ZMOV", "NNWW_CA", "", BOX], ["ZACC", "NNWW_CA", "", BOX],
        ["ZMTR", "NNWW_MF", "", BOX], ["ZFLD", "NNWW_MF", "", BOX], ["ZNSV", "NNWW_MF", "", BOX], ["ZINC", "NNWW_MF", "", BOX],
        ["ZWQL", "NNWW_RG", "", BOX], ["ZBKF", "NNWW_RG", "", BOX],
        ["ZCMP", "NNWW_RG (primary)", "Add NNWW_CA as additional catalog only if the tenant offers it (SC-D03) [verify in tenant]", BOX],
    ], [0.9, 1.6, 4.0, 0.5])

    wb.h2("5.2 Set the catalog on each case type")
    wb.steps([
        ("—", "Check: all four case catalogs are **Active** (step 3 or 4). Only catalogs set up for cases are offered.", "—"),
        (P_CASETYPES, "Select an active case type as the starting point. From the Action menu select "
                      "**Copy to New Case Type**.", "Sample Case Type or another active template"),
        ("New case type", "Enter the case type code and description. Choose the business units. Select Create.",
         "Code from table 5.1 (Z, up to 4 characters)"),
        ("Case Template", "Build General Settings, Case Flow and the other tabs as in CG-04. Keep the case type in **draft**.", "Per CG-04"),
        ("Case Template", "**Select a service catalog for the case type** (step 12 in the SAP procedure).",
         "Catalog from table 5.1"),
        ("Case Template", "ZCMP only: if an additional catalog can be added, add NNWW_CA. Write what you see.", "Result: ________"),
        ("Case Template", "Save. Select **Activate**. (Close keeps it as a draft.)", "—"),
        ("—", "Repeat rows 2 to 7 for every case type in table 5.1. Tick table 5.1.", "16 case types"),
    ], check=("Cases (agent view)", "Create one case per catalog (ZADJ, ZMOV, ZFLD, ZWQL). Category shows only that "
              "catalog's categories.", "—"))
    wb.box("Existing active case types", [
        "A case type that is already **Active** without a catalog cannot get one: \"You cannot add a catalog later\". "
        "Create a new case type code, or see whether a new draft version of the case type offers the catalog field. "
        "**[verify in tenant]**",
    ], fill="FDF2E9")
    wb.ref("SG Nov p.474-475 §21.1.1 (copy, step 12, activate); p.489-490 §21.3.2.1.")

    wb.h2("5.3 Service level determination")
    wb.steps([
        (P_SL, "Check that the service levels exist and are active. Create missing ones (CG-04).",
         "SL-STD, SL-URG, SL-REG, SL-FIN, SL-FLD, SL-STD-H"),
        (P_SLD, "Set up the rules table with **Adapt Columns** (up to 15 columns including the result).",
         "Case type, Category, Priority, result Service Level. Category column offered? [verify in tenant]"),
        (P_SLD, "Select the add icon. Click each asterisk and enter the values of one row of table 5.4. "
                "Select the confirm icon.", "Table 5.4"),
        (P_SLD, "Keep the row order of table 5.4. Rows are read top to bottom; the first match wins.", "—"),
        (P_SLD, "Select **Activate**.", "—"),
    ], check=("Cases (agent view)", "Test SC-CS-02, SC-CS-03, SC-CS-04 (step 10).", "—"))
    wb.h2("5.4 Service level rows (in this order)")
    wb.table(["Row", "Case type", "Category / condition", "Result", "✓"], [
        ["1", "ZINC", "MF_INC_PLANNED", "SL-STD", BOX],
        ["2", "ZINC", "*", "SL-URG", BOX],
        ["3", "ZWQL", "RG_WQL_ILLNESS", "SL-URG", BOX],
        ["3a", "ZWQL", "Priority Immediate", "SL-URG", BOX],
        ["4", "ZCOL", "BP_COL_RECON + Priority Immediate", "SL-URG", BOX],
        ["4a", "ZWQL", "RG_WQL_FLOW", "SL-STD [confirm]", BOX],
        ["5", "ZWQL / ZCMP / ZBKF", "*", "SL-REG", BOX],
        ["6", "ZADJ", "*", "SL-FIN", BOX],
        ["7", "ZFLD / ZMTR / ZNSV", "Priority Immediate", "SL-URG", BOX],
        ["8", "ZFLD / ZMTR / ZNSV", "*", "SL-FLD", BOX],
        ["9", "*", "Priority Urgent", "SL-STD-H", BOX],
        ["10", "*", "* (catch-all)", "SL-STD", BOX],
    ], [0.5, 1.6, 2.6, 1.6, 0.7])
    wb.ref("SG Nov p.480 §21.1.6 (service levels); p.481-482 §21.1.7 (determination). Rows: design document 6.3 (CG-04 T5).")

    wb.h2("5.5 Case routing to team")
    wb.steps([
        (P_RTT, "Set up the rules table with **Adapt Columns**.", "Case type, Category, Division, Language, Account class; result Team"),
        (P_RTT, "Add one row per routing rule. Select the confirm icon after each row.", "Rows and teams from CG-04"),
        (P_RTT, "Select **Activate**.", "—"),
    ], check=("Cases (agent view)", "A new case of each catalog lands in the expected team queue.", "—"))
    wb.ref("SG Nov p.483-484 §21.1.9. Team values are in CG-04, not in the design document.")

    # ============================================================ 6
    wb.h1("6. Phone interaction and Phone call")
    wb.para("The live CTI call (phone interaction) and the stored Phone Call activity use the same catalog: NNWW_CR, "
            "object type Phone (86). The CTI provider itself is built with the CTI Phone Integration Setup Guide v1.1.")
    wb.steps([
        (P_ROLES, "Business Roles. Check the agent roles (Z_CSR and others) have business service **phoneService** "
                  "and **ctiService**. Check the admin role has the CTI admin app. Add what is missing (CTI guide).",
         "Agents: app phone (phoneService), app cti (ctiService). Admin: app ctiAdmin"),
        (P_CATDEF, "Open NNWW_CR. Check that **Phone call** is ticked.", "NNWW_CR: Phone call ticked"),
        (P_CATDEF, "Open NNWW_BP, NNWW_CA, NNWW_MF and NNWW_RG. Check that Phone call is **not** ticked. "
                   "If two catalogs have Phone call, the agent must first pick a catalog.", "Only NNWW_CR has Phone call"),
        (P_LIW, "Check that the provider and an **active** Phone channel exist. "
                "(Some connectors use " + P_CTI + " instead: SC-D11.)",
         "Provider Zoom Contact Center, ID ZOOM_CC (Proposal); channel ZOOM_VOICE or PHONE (SC-D11); "
         "Identify Customer By Phone (Proposal) [verify in tenant]"),
        (P_GEN, "Tick the options. Save.", "Create Activity from Interaction - Inbound; - Outbound; Open Agent Desktop"),
        ("Case (agent view) > Call button > Log Call", "**Before** you add call results: open the call result drop-down and "
         "write down the delivered values. Check whether **Callback Required** is delivered.", "Delivered: ________"),
        (P_CALLRES, "Choose Add. Enter Code and Description. Save. Repeat for each row of table 6.1. "
                    "Skip Z03 if Callback Required is already delivered.", "Table 6.1 (Proposal)"),
        ("Agent desktop (dummy adapter)", "Send NOTIFY then ACCEPT. Accept the call. Open **Session Information**.",
         "—"),
        ("Session Information", "Check: Category shows the NNWW_CR reasons and no catalog drop-down. "
         "Pick a reason. Add notes. End the call.", "CR_BILL"),
        ("Phone Call activity", "Open the activity on the timeline. Check category and call result are stored.", "—"),
        ("Case > Call button > Log Call", "Enter the call details. Pick the reason if the window shows Category "
         "[verify in tenant]. Select a call result. If Callback Required, enter the callback date and time. Add notes. Save.",
         "CR_BILL, Z01; then a second call with Callback Required"),
    ], check=("Case timeline", "Both logged calls show with reason, result and (second call) callback date.", "—"))
    wb.box("Caution: note types on Phone Call", [
        "Do not assign note types ZCST, ZINT or ZMIG to Phone Call during this step. A note type assignment cannot be "
        "removed after the first note is created. If reuse across entities is restricted, a note type assigned to one "
        "entity cannot be used for others. Check this with the CG-03 owner first. **[verify in tenant]**",
    ], fill="FDF2E9")
    wb.ref("SG Nov p.390-391 §19.1.1-19.1.3; p.301 (catalog selection); p.431-432 §19.6 (Session Information); "
           "p.1031-1032 §53.1-53.1.2 (phoneService, ctiService); p.1032 §53.1.1 (call results); p.1033 §53.1.3 (CTI Configuration); p.1034 §53.3 (Log Call); p.381-382 (note types).")
    wb.h2("6.1 Call results (Proposal, confirm in BPD-09)")
    wb.table(["Code", "Description", "Note", "✓"], [
        ["Z01", "Resolved", "", BOX], ["Z02", "Case created", "", BOX],
        ["Z03", "Callback required", "Skip if \"Callback Required\" is delivered", BOX],
        ["Z04", "Transferred", "", BOX], ["Z05", "Abandoned / dropped", "", BOX],
        ["Z06", "Wrong number", "", BOX], ["Z07", "Voicemail left (outbound)", "", BOX],
    ], [0.7, 2.2, 3.4, 0.7])
    wb.para("Code format is [verify in tenant]. If the tenant does not accept Z01, write the format used here: ________", size=8.5)

    # ============================================================ 7
    wb.h1("7. Chat")
    wb.box("Do this step only if Zoom chat is licensed (SC-D10)", [
        "If chat is not in scope at go-live, mark this step \"Not applicable\" and go to step 8.",
    ])
    wb.steps([
        (P_ROLES, "Business Roles. Open Z_CSR (and other chat agent roles). Add business service **Chat** and its app. "
                  "Add messageInteraction. Save. Activate.",
         "sap.crm.service.chatService; app chatInteraction; app messageInteraction"),
        (P_LIW, "Select the add icon in the channel table. Add the portal chat channel. Set Active on.",
         "ID ZOOM_CHAT_PORTAL; Type Chat; Identify Customer By Email (Proposal) [verify in tenant]"),
        (P_LIW, "Add the website chat channel. Set Active on.",
         "ID ZOOM_CHAT_WEB; Type Chat; Identify Customer By Email (Proposal)"),
        (P_CSP, "Check that the Zoom domain is a script source (normally done for phone).", "Zoom domain"),
        (P_GEN, "Check the automatic activity options are ticked. Save.", "Create Activity from Interaction - Inbound / Outbound; Open Agent Desktop"),
        (P_CATDEF, "Open NNWW_CR. Check **Chat** is ticked. Check no other catalog has Chat ticked.", "Only NNWW_CR has Chat"),
        ("Agent desktop (dummy adapter)", "Send a chat on ZOOM_CHAT_PORTAL. Accept it.",
         "No error \"Failed to create interaction\""),
        ("Session Information", "Open Category. Pick a reason. End the chat.", "CR_HBL"),
    ], check=("Chat activity", "Chat activity is saved with the reason. Only NNWW_CR reasons were offered.", "—"))
    wb.ref("SG Nov p.285 (chatService); p.390-391 §19.1.1-19.1.3; p.432; p.442-444 §19.7.2; p.1033 (CSP).")

    # ============================================================ 8
    wb.h1("8. Letter interaction")
    wb.para("There is **nothing to configure in the catalogs** for letters. SAP allows a catalog only on Case, Phone, Chat "
            "and Email. NNWW categorizes the **case** that the letter belongs to.")
    wb.steps([
        (P_CATDEF, "Open NNWW_CR and look at the entity list. Write down whether Letter Interaction is offered "
                   "(expected: not offered). Do not tick it.", "Result: ________"),
        ("Case (agent view)", "Option A (default): open or create the case. Attach the scanned letter as attachment type ZCOR. "
                              "Set case type and category.", "ZBIL, BP_BILL_EXPL, attachment ZCOR"),
        ("Case (agent view)", "Outbound letters: request the letter from the case (D3 / D7). S/4HANA sends it.", "L02"),
    ], check=("Case", "The case has the category and the scanned letter.", "—"))
    wb.h2("8.1 Only if option C is chosen (SC-D09)")
    wb.steps([
        ("User profile > Settings > Users and Control > Roles", "Open the agent role in detail view. Details tab > "
         "Business Services > Search and Add Business Services. Add the letter interaction service.", "Z_CSR"),
        ("Role > Apps List", "Search for and add the letter interaction app. Save. Activate.", "—"),
        ("—", "Repeat for other roles that log letters.", "Roles: ________"),
        ("Case detail view", "Create a letter interaction by attaching a scanned image. Screen path [verify in tenant].",
         "ZBIL case"),
    ], check=("Case", "Letter interaction is linked to the case. It has no category field. The case has the category.", "—"))
    wb.para("Do not add the outbound letter mashup. SAP Document Presentment by OpenText is not used at NNWW.", size=8.5)
    wb.ref("SG Nov p.402 §19.1.10; p.406-407 §19.3.7; p.899 (object types).")

    # ============================================================ 9
    wb.h1("9. Mandatory category (later)")
    wb.box("Start only when the SAP support ticket is answered (SC-D02)", [
        "Dynamic property rules on Case, Phone Call and Chat Interaction have restricted availability. "
        "SAP must enable them for the tenant first.",
        "Limits: up to 30 rules per entity. Rules do not apply to the interaction log list or to object work lists (OWL).",
    ])
    wb.steps([
        (P_EXT, "Open the screen. The entities are listed by service.", "—"),
        ("Extensibility Administration", "Select the service. Choose Drill Down. Select the entity.", "Case"),
        ("Entity > Dynamic Properties tab", "Choose Create. Select **Role-Based Attributes**.", "—"),
        ("Header", "Enter the name and description. Select the business role. Leave Default off.",
         "Role Z_CSR"),
        ("Properties", "Select the category field(s). Tick Required. If the Role-Based Attributes check boxes offer no "
         "Required, write it down and ask SAP in the ticket (SC-D02). [verify in tenant]",
         "Category Level 1 and Level 2. Field names [verify in tenant]"),
        ("Editor", "Select Save.", "—"),
        ("—", "Repeat rows 2 to 6 for entity **Phone Call**.", "Category; role Z_CSR"),
        ("—", "Repeat rows 2 to 6 for entity **Chat Interaction** (only if step 7 was done).", "Category; role Z_CSR"),
        ("Agent desktop and case", "Run tests SC-CS-05, SC-PI-03, SC-PC-03, SC-CH-03 (test K05).", "—"),
        ("Reports", "If a save is **not** blocked (for example in the Session Information panel), use the fallback report.",
         "R4 \"Contacts without a reason\"; target below 5 % (Proposal)"),
    ], check=("—", "Z_CSR cannot save a case, call or chat without a category, or the gap is covered by R4.", "—"))
    wb.ref("SG Nov p.144-146 §11.3 (entities, restricted availability, limits); p.146-147 §11.3.1 (Role-Based Attributes); "
           "p.139 §11.2.7 (Validations, the alternative).")

    # ============================================================ 10
    wb.h1("10. Test checklist")
    wb.para("Run in the test tenant after steps 1 to 8 (step 9 tests when step 9 is done). "
            "Write Pass or Fail, the date and your initials. Full test list: design document sections 5.9, 6.9, 7.9, 8.9 and 9.9.")
    tests = [
        ("SC-CS-01", "Create case type ZADJ in draft. Open the catalog field.", "Only case catalogs are offered. NNWW_CR is not offered."),
        ("SC-CS-02", "Create a ZADJ case. Open Category.", "Only Billing & Payments categories show. SL-FIN is set."),
        ("SC-CS-03", "Create a ZINC case with MF_INC_PLANNED.", "SL-STD (row 1 before row 2)."),
        ("SC-CS-04", "Create a ZWQL case with RG_WQL_ILLNESS.", "SL-URG; WQ code = ZW4."),
        ("SC-CS-05", "Save a case with no category as Z_CSR (after step 9).", "Save is blocked."),
        ("SC-CS-06", "Look at ZTEST_A_1 (deactivated in 1.1 row 4). Try to activate it again. Create a new ZT01 case.",
         "Not selectable. Cannot be activated again. Write what the old ZT01 case shows."),
        ("SC-CS-07", "Import the same catalog files in TEST. Transport case type ZADJ by change project.",
         "Case type in TEST finds NNWW_BP by display ID."),
        ("SC-CS-08", "Create a ZCMP case. Check the catalogs offered.", "RG categories; CA categories only if additional catalogs work."),
        ("SC-PI-01", "Dummy adapter sends NOTIFY then ACCEPT.", "Screen pop; phone call activity created."),
        ("SC-PI-02", "Open Category in Session Information.", "Only NNWW_CR reasons; no catalog drop-down."),
        ("SC-PI-03", "End a call with no reason as Z_CSR (after step 9).", "Save blocked, or the call appears in R4."),
        ("SC-PC-01", "Open a case; Log Call; pick reason CR_BILL and result Z01.", "Phone Call on the case timeline with category and result."),
        ("SC-PC-02", "Log Call with \"Callback Required\".", "Date and time are requested; task TK01 created (if built)."),
        ("SC-PC-03", "Save Log Call with no reason as Z_CSR (after step 9).", "Save blocked."),
        ("SC-CH-01", "Send a chat from the dummy adapter (ZOOM_CHAT_PORTAL). Agent accepts.",
         "Inbound chat activity with start time and external reference. No error."),
        ("SC-CH-02", "In Session Information, open Category.", "Only NNWW_CR reasons show. No catalog drop-down."),
        ("SC-CH-03", "End and save the chat with no reason as Z_CSR (after step 9).", "Save is blocked, or the chat appears in R4."),
        ("SC-LT-01", "In Catalog Definition, open the entity list for NNWW_CR.", "Letter Interaction is not offered."),
        ("SC-LT-02", "Option A: create a ZBIL case, attach a scanned letter as ZCOR, set BP_BILL_EXPL.",
         "Case saved with category and attachment."),
    ]
    wb.table(["Test ID", "Steps", "Expected result", "Pass / Fail", "Date / By"],
             [[a, b, c, "", ""] for a, b, c in tests], [0.75, 2.45, 2.3, 0.65, 0.85])
    wb.para("Chat tests (SC-CH) only if step 7 was done. Mark them \"Not applicable\" otherwise.", size=8.5)

    # ============================================================ 11
    wb.h1("11. Transport to TEST and PRD")
    wb.table(["Object", "How it moves", "✓"], [
        ["Catalogs and categories", "**Not** by change project (master data). Import the same files in each tenant (step 4). "
         "The Catalog Display IDs must match **before** case types are transported.", BOX],
        ["Case types", "Change project (initial load and delta load). Needs matching catalog display IDs.", BOX],
        ["Service level determination, case routing to team", "Not transported. Export and import as a TSV file. "
         "Re-create routing tables with the same display ID.", BOX],
        ["Service levels", "Not transported. Re-create in each tenant.", BOX],
        ["Call results, widget settings, dynamic properties, extension fields", "Change project scope [verify in tenant]. "
         "If not, repeat steps 6, 7 and 9 by hand.", BOX],
        ["Organizational units", "Must have the same IDs in source and target before the case type initial load.", BOX],
        ["Stories and reports", "Rebuilt in each tenant.", BOX],
    ], [2.1, 4.4, 0.5])
    wb.steps([
        (P_IMPORT, "Import the catalog files in the target tenant (step 4, simulation first). Activate.", "Same files as the test tenant"),
        (P_CATDEF, "Compare the Catalog Display IDs with the test tenant.", "NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG, NNWW_CR"),
        (P_SL, "Create the service levels.", "SL-STD, SL-URG, SL-REG, SL-FIN, SL-FLD, SL-STD-H"),
        ("Change project", "Run the initial load for the case service first, then for case type. "
                           "Note: drafts of case types in the target are replaced.", "—"),
        (P_SLD + " / Case Routing to Team", "Import the TSV exports from the test tenant. Activate.", "TSV files"),
        ("—", "Repeat steps 6, 7 (if chat) and 9 where they are not in the change project.", "—"),
    ], check=("Target tenant", "Run tests SC-CS-02, SC-CS-07, SC-PI-02, SC-PC-01 in the target tenant.", "—"))
    wb.ref("SG Nov p.1062 §56.5.7 (catalog display IDs, decision tables, service levels, initial load order).")

    # ============================================================ 12
    wb.h1("12. Open points after the build")
    wb.para("These decisions do not block the build in the test tenant. They must be closed before PRD. "
            "SC-D01, D02, D03, D07, D09, D10, D11, D14 and D16 are in 0.3.")
    wb.table(["ID", "Open point", "Affects"], [
        ["SC-D04", "Water quality extras (RG_WQL_CLOUDY, RG_WQL_PARTICLE WQ codes) and the low-pressure boundary", "Step 3.4, 5.4"],
        ["SC-D05", "Complaint categories: 3 or 9 (plus CA_CMP_OTH)", "Step 3.2"],
        ["SC-D06", "Claim, bill correction and budget billing: category or new case type", "Steps 3, 5"],
        ["SC-D08", "Does the interaction category copy into a case created from Linked Items?", "Steps 6, 7"],
        ["SC-D12", "Call Result versus ZIL_OUTCOME and the callback date", "Step 6.1"],
        ["SC-D13", "SC-I08 automatic interaction (measure 4 weeks first)", "—"],
        ["SC-D15", "Spanish translation", "Steps 2, 3, 4"],
        ["SC-D17", "Restricted visibility of sensitive categories (illness, regulator-referred)", "Step 3"],
        ["SC-D18", "Mapping of CRM history to the new IDs", "Migration"],
    ], [0.8, 4.7, 1.5])
    wb.h2("Notes from the build")
    for _ in range(6):
        p = doc.add_paragraph("_" * 95); p.paragraph_format.space_after = Pt(8)

    # ============================================================ appendix
    wb.h1("Appendix A. Quick reference of settings paths")
    wb.table(["Setting", "Path", "Step", "Ref (SG Nov)"], [
        ["Business roles", P_ROLES + " > Business Roles (drop-down)", "1, 6, 7", "p.274"],
        ["Catalog Definition", P_CATDEF, "2, 3, 6, 7, 8", "p.496"],
        ["Data Import and Export", P_IMPORT, "4, 11", "p.811, p.814"],
        ["Case Types", P_CASETYPES, "5", "p.474"],
        ["Service Levels", P_SL, "5, 11", "p.480"],
        ["Service Level Determination", P_SLD, "5, 11", "p.481"],
        ["Case Routing to Team", P_RTT, "5, 11", "p.483"],
        ["Live Interaction Widget Settings", P_LIW, "6, 7", "p.391"],
        ["Agent Desktop General Settings", P_GEN, "6, 7", "p.390"],
        ["CTI Configuration", P_CTI, "6 (SC-D11)", "p.1033"],
        ["Content Security Policy", P_CSP, "7", "p.1033"],
        ["Call Results", P_CALLRES, "6", "p.1032"],
        ["Log Call", "Call button > Log Call (on a case or contact)", "6", "p.1034"],
        ["Dynamic properties", P_EXT + " > entity > Dynamic Properties", "9", "p.144-147"],
        ["Letter interaction roles", "User profile > Settings > Users and Control > Roles", "8", "p.402, p.406"],
    ], [1.45, 3.85, 0.85, 0.85])

    d.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
