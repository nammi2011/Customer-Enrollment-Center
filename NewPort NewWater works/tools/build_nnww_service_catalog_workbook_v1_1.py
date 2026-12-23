# -*- coding: utf-8 -*-
"""Word document: Service Catalog Configuration Workbook (NNWW, SAP Service Cloud V2).
A screen-by-screen checklist for the administrator in the SCv2 test tenant.
All NNWW values come from NNWW_SCv2_Service_Catalog_Scope_and_Configuration_v1.0 (the design document).
Screen paths are checked against the Solution Guide for SAP Service Cloud Version 2, November 2026 edition.
v1.1 (22 December 2026) adds the results of the tenant walkthrough: screen notes, catalog headers, category
descriptions, build tips, tenant finding T-01, case type steps, service levels and the determination table.
Addendum 22 December 2026: status dictionary (Z1-Z8) and status schemas ZA / ZF / ZR as new step 5.1.
Addendum 2 (22 December 2026): party roles Z01-Z05, party schema and code list restrictions as new step 5.2.
Addendum 3 (22 December 2026): service level determination (5.6, 5.7) updated from the tenant screen; finding T-05.
Addendum 4 (22 December 2026): status schemas corrected (ZHBL ZF, ZTPJ ZR, Z7 only in ZR, Z3 also in ZR); case type
screen from the tenant (5.4); party schema is chosen per case type; findings T-06 to T-09.
Copied from build_nnww_service_catalog_workbook.py (v1.0, unchanged).
Usage: python tools/build_nnww_service_catalog_workbook_v1_1.py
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
                   "NNWW_SCv2_Service_Catalog_Configuration_Workbook_v1.1.docx")
VERSION = "1.1"
SEEN_FILL = "EAF1FB"  # light blue for "What you see in the tenant" notes
TZ = "Eastern Time (America/New_York)"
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
P_STATDICT = "User Menu > System Settings > All Settings > Cases > Status Dictionary"
P_STATSCH = "User Menu > System Settings > All Settings > Cases > Status Schema"
P_PARTYROLES = "User Menu > System Settings > All Settings > Party Processing > Party Roles"
P_PARTYSCH = "User Menu > System Settings > All Settings > Cases > Party Schema"
P_CLR = "User Menu > System Settings > All Settings > Extensibility > Code List Restrictions"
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
        t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def seen(self, lines):
        """'What you see in the tenant' note (from the tenant walkthrough of 22 December 2026)."""
        return self.box("What you see in the tenant (walkthrough 22 December 2026)", lines, fill=SEEN_FILL)

    def signoff(self, text):
        p = self.doc.add_paragraph()
        runs(p, text + "     Done " + BOX + "     Date ____________     By ________", size=8.5, bold=True)
        p.paragraph_format.space_after = Pt(8)
        return p


# ---------------------------------------------------------------- NNWW values (from the design document)
# v1.1: every category has a description (tenant walkthrough 22 December 2026, section C).
CR = [  # design 3.4: (ID, NNWW name, description, maps to case L1)
    ("CR_BILL", "Bill question", "Questions about a bill, charges or due date", "BP_BILL"),
    ("CR_HBL", "High bill", "Customer says the bill is higher than expected", "BP_HBL"),
    ("CR_PAY", "Payment or payment plan", "Payments, missing payments or a payment arrangement", "BP_PAY, BP_ARR"),
    ("CR_COL", "Disconnection or reconnection", "Shut-off notices, disconnection or restoring service", "BP_COL"),
    ("CR_ADJ", "Adjustment or refund", "Request for a credit, adjustment or refund", "BP_ADJ"),
    ("CR_MOV", "Start, stop or transfer service", "Move in, move out or transfer of service", "CA_MOV"),
    ("CR_ACC", "Change of customer data", "Name, address, phone, e-mail or account changes", "CA_ACC"),
    ("CR_INC", "Leak, main break or no water", "Leak, no supply or other service fault reported", "MF_INC"),
    ("CR_FLD", "Field visit", "Request or follow-up for a field visit", "MF_FLD"),
    ("CR_MTR", "Meter or usage data", "Meter reading, meter problem or usage question", "MF_MTR"),
    ("CR_WQL", "Water quality", "Water quality or other supply quality or safety concern", "RG_WQL, RG_LCR"),
    ("CR_NSV", "New service or backflow", "New connection, new service or backflow request", "MF_NSV, RG_BKF"),
    ("CR_POR", "Customer portal (MiPortal)", "Help with the customer portal (MiPortal) or online account", "none (new)"),
    ("CR_CMP", "Complaint", "Customer complaint about service or staff", "CA_CMP"),
    ("CR_OTH", "Other", "Contact that fits no other reason", "CA_INF"),
]
CR_NOSVC = ("CR_NOSVC", "No service contact", "Wrong number, silent call or vendor call")

# Case catalog trees: rows (level, parent, ID, name, description, status). Level-1 rows have parent "".
BP = [  # design 3.3.1
    (1, "", "BP_BILL", "Bill inquiry", "Questions about a bill or its charges", "—"),
    (2, "BP_BILL", "BP_BILL_EXPL", "Explain bill / charges", "Customer wants charges explained", "Proposal"),
    (2, "BP_BILL", "BP_BILL_COPY", "Copy of bill", "Customer asks for a bill copy", "Proposal"),
    (2, "BP_BILL", "BP_BILL_OTH", "Other bill inquiry", "Bill question not listed above", "Decided (rule)"),
    (1, "", "BP_HBL", "High bill", "Customer says the bill is too high", "—"),
    (2, "BP_HBL", "BP_HBL_INV", "High bill investigation", "Check reads, usage and leaks behind a high bill", "Proposal"),
    (2, "BP_HBL", "BP_HBL_OTH", "Other high bill", "High bill topic not listed above", "Decided (rule)"),
    (1, "", "BP_ADJ", "Adjustments", "Credit or correction to an account", "—"),
    (2, "BP_ADJ", "BP_ADJ_LEAK", "Leak adjustment", "Credit after a repaired leak", "Decided"),
    (2, "BP_ADJ", "BP_ADJ_FROZEN", "Frozen / burst pipe", "Credit after a frozen or burst pipe", "Decided"),
    (2, "BP_ADJ", "BP_ADJ_XMTR", "Cross-meter / wrong premise", "Usage billed to the wrong premise or meter", "Decided"),
    (2, "BP_ADJ", "BP_ADJ_EST", "Estimated read correction", "Correct a bill based on an estimated read", "Decided"),
    (2, "BP_ADJ", "BP_ADJ_FEE", "Fee waiver", "Waive a late fee or other fee", "Decided"),
    (2, "BP_ADJ", "BP_ADJ_COURT", "Courtesy credit", "One-time goodwill credit", "Decided"),
    (2, "BP_ADJ", "BP_ADJ_OTH", "Other adjustment", "Adjustment not listed above", "Decided (rule)"),
    (1, "", "BP_PAY", "Payments", "Payments received or missing", "—"),
    (2, "BP_PAY", "BP_PAY_MISS", "Payment not posted", "Customer paid but the payment is not on the account", "Proposal"),
    (2, "BP_PAY", "BP_PAY_PLEDGE", "Agency pledge", "Payment pledged by an assistance agency", "Proposal"),
    (2, "BP_PAY", "BP_PAY_OTH", "Other payment", "Payment topic not listed above", "Decided (rule)"),
    (1, "", "BP_ARR", "Payment arrangement", "Plan to pay a balance over time", "—"),
    (2, "BP_ARR", "BP_ARR_REQ", "Arrangement request", "Customer asks for a payment plan", "Proposal"),
    (2, "BP_ARR", "BP_ARR_APPR", "Arrangement approval", "Plan that needs supervisor approval", "Proposal"),
    (2, "BP_ARR", "BP_ARR_ASSIST", "Bill assistance (from G15 form)", "Request for bill assistance", "Proposal [category to confirm]"),
    (2, "BP_ARR", "BP_ARR_OTH", "Other arrangement", "Arrangement topic not listed above", "Decided (rule)"),
    (1, "", "BP_COL", "Collections / disconnection", "Shut-off, holds and reconnection", "—"),
    (2, "BP_COL", "BP_COL_HOLD_MED", "Medical hold", "Hold on disconnection for a medical need", "Decided"),
    (2, "BP_COL", "BP_COL_HOLD_DISP", "Dispute hold", "Hold on disconnection while a dispute is open", "Decided"),
    (2, "BP_COL", "BP_COL_RECON", "Reconnection", "Restore service after disconnection", "Decided"),
    (2, "BP_COL", "BP_COL_OTH", "Other collections", "Collections topic not listed above", "Decided (rule)"),
    (1, "", "BP_TPJ", "Third party", "Third-party notifications or payers", "—"),
    (2, "BP_TPJ", "BP_TPJ_OTH", "Other third party", "Third-party topic not listed above", "Decided (rule); ZTPJ [confirm]"),
]

CA = [  # design 3.3.2
    (1, "", "CA_MOV", "Start / stop / transfer", "Start, stop or move of service", "—"),
    (2, "CA_MOV", "CA_MOV_IN", "Move in / start", "Customer starts service at a premise", "Decided"),
    (2, "CA_MOV", "CA_MOV_OUT", "Move out / stop", "Customer stops service at a premise", "Decided"),
    (2, "CA_MOV", "CA_MOV_XFER", "Transfer", "Customer moves service to another premise", "Decided"),
    (2, "CA_MOV", "CA_MOV_OTH", "Other move", "Move topic not listed above", "Decided (rule)"),
    (1, "", "CA_ACC", "Account maintenance", "Changes to the customer or account", "—"),
    (2, "CA_ACC", "CA_ACC_NAME", "Name change", "Change of name on the account", "Decided"),
    (2, "CA_ACC", "CA_ACC_DECEASED", "Deceased customer", "Account holder has died", "Decided"),
    (2, "CA_ACC", "CA_ACC_BANKR", "Bankruptcy", "Customer has filed for bankruptcy", "Decided"),
    (2, "CA_ACC", "CA_ACC_OTH", "Other account", "Account change not listed above", "Decided (rule)"),
    (1, "", "CA_CMP", "Complaint", "Customer complaint", "—"),
    (2, "CA_CMP", "CA_CMP_STAFF", "Employee / staff conduct", "Complaint about staff behaviour", "Decided"),
    (2, "CA_CMP", "CA_CMP_SERVICE", "Service complaint", "Complaint about the service received", "Decided"),
    (2, "CA_CMP", "CA_CMP_REGUL", "Regulator-referred", "Complaint sent on by a regulator", "Decided"),
    (2, "CA_CMP", "CA_CMP_BILL", "Billing complaint", "Complaint about a bill or billing", "Proposal"),
    (2, "CA_CMP", "CA_CMP_COL", "Collections / disconnection complaint", "Complaint about collections or a disconnection", "Proposal"),
    (2, "CA_CMP", "CA_CMP_CREW", "Field crew conduct", "Complaint about a field crew", "Proposal"),
    (2, "CA_CMP", "CA_CMP_RESTORE", "Property restoration", "Damage to the property not restored after work", "Proposal"),
    (2, "CA_CMP", "CA_CMP_WQ", "Water quality complaint", "Complaint about water quality", "Proposal"),
    (2, "CA_CMP", "CA_CMP_METER", "Meter / AMI complaint", "Complaint about a meter or smart meter", "Proposal"),
    (2, "CA_CMP", "CA_CMP_POLICY", "Policy complaint", "Complaint about a utility policy", "Proposal"),
    (2, "CA_CMP", "CA_CMP_PORTAL", "Portal / IVR complaint", "Complaint about the portal (MiPortal) or phone menu", "Proposal"),
    (2, "CA_CMP", "CA_CMP_CLAIM", "Damage claim (to Risk Management)", "Claim for damage, passed to risk management", "Proposal"),
    (2, "CA_CMP", "CA_CMP_OTH", "Other complaint", "Complaint not listed above", "Decided (rule)"),
    (1, "", "CA_CPL", "Compliment", "Customer praises a person or service", "—"),
    (2, "CA_CPL", "CA_CPL_OTH", "Compliment", "Compliment of any kind", "Decided (rule)"),
    (1, "", "CA_INF", "General information", "General questions with no other category", "—"),
    (2, "CA_INF", "CA_INF_SLCOVER", "Service-line cover programme", "Questions about the service-line cover programme", "Conditional"),
    (2, "CA_INF", "CA_INF_OTH", "Other information", "Information request not listed above", "Decided (rule)"),
]

MF = [  # design 3.3.3; MF_NSV names from BPD-10 v0.3 (see note under table 3.3)
    (1, "", "MF_MTR", "Meter / AMI", "Meter and smart-meter topics", "—"),
    (2, "MF_MTR", "MF_MTR_READ", "Meter read", "Question or problem with a meter reading", "Decided"),
    (2, "MF_MTR", "MF_MTR_TEST", "Meter test", "Customer asks for the meter to be tested", "Decided"),
    (2, "MF_MTR", "MF_MTR_AMIALERT", "AMI alert", "Alert from a smart meter, for example a leak or tamper alert", "Decided"),
    (2, "MF_MTR", "MF_MTR_EXCH", "Meter exchange", "Meter replaced, for example in the AMI rollout", "Decided"),
    (3, "MF_MTR_EXCH", "MF_MTR_EXCH_W1", "Meter exchange – wave 1",
     "Level 3. One per AMI wave (_W2, _W3 …). Deactivate after the wave. Never reuse the ID", "Decided"),
    (2, "MF_MTR", "MF_MTR_OTH", "Other meter", "Meter topic not listed above", "Decided (rule)"),
    (1, "", "MF_FLD", "Field service", "Work done by a field crew", "—"),
    (2, "MF_FLD", "MF_FLD_LEAK", "Leak (customer side / meter)", "Leak at the meter or on the customer's side", "Decided"),
    (2, "MF_FLD", "MF_FLD_PRESSURE", "Low / high pressure", "Customer reports low or high pressure", "Decided; boundary to RG_WQL_FLOW [confirm]"),
    (2, "MF_FLD", "MF_FLD_TURNON", "Turn on", "Turn on service at the premise", "Decided"),
    (2, "MF_FLD", "MF_FLD_REWORK", "Rework / revisit", "Crew must return to redo or finish work", "Decided"),
    (2, "MF_FLD", "MF_FLD_OTH", "Other field", "Field topic not listed above", "Decided (rule)"),
    (1, "", "MF_NSV", "New service (BPD-10)", "New connections and development requests", "—"),
    (2, "MF_NSV", "MF_NSV_NSI", "New service installation", "New tap and meter on an undeveloped lot", "Decided"),
    (2, "MF_NSV", "MF_NSV_SDF", "System development fee – meter set", "Meter set on an existing tap, with the system development fee", "Decided"),
    (2, "MF_NSV", "MF_NSV_ADJ", "Service adjustment", "Service line moved by less than 5 feet", "Decided"),
    (2, "MF_NSV", "MF_NSV_DEMO", "Demolition", "Disconnect the service before a building is demolished", "Decided"),
    (2, "MF_NSV", "MF_NSV_FLOWTEST", "Flow test (new service)", "Hydrant field flow test and its charge", "Decided"),
    (2, "MF_NSV", "MF_NSV_SPDE", "Sprinkler with detector check", "2-inch fire sprinkler service with a detector check", "Decided"),
    (2, "MF_NSV", "MF_NSV_HYDRANT", "Hydrant meter rental", "Rental of a hydrant meter", "Decided (name corrected in v1.1)"),
    (2, "MF_NSV", "MF_NSV_OTH", "Other new service", "New-service topic not listed above", "Decided (rule)"),
    (1, "", "MF_INC", "Main break / outage", "Faults and outages on the network", "—"),
    (2, "MF_INC", "MF_INC_MAIN", "Main break", "Break on a water main", "Decided"),
    (2, "MF_INC", "MF_INC_NOWATER", "No water", "Customer has no supply", "Decided"),
    (2, "MF_INC", "MF_INC_PLANNED", "Planned outage", "Question about a planned outage", "Decided"),
    (2, "MF_INC", "MF_INC_HYDRANT", "Hydrant incident", "Damaged or leaking hydrant", "Decided"),
    (2, "MF_INC", "MF_INC_OTH", "Other incident", "Incident not listed above", "Decided (rule)"),
]

RG = [  # design 3.3.4: (level, parent, ID, name, description, WQ code, status)
    (1, "", "RG_WQL", "Water quality", "Water quality concerns with regulated response times", "", "—"),
    (2, "RG_WQL", "RG_WQL_TASTE", "Taste / odour", "Water tastes or smells wrong", "ZW1", "Decided"),
    (2, "RG_WQL", "RG_WQL_COLOR", "Colour", "Water is discoloured", "ZW2", "Decided"),
    (2, "RG_WQL", "RG_WQL_FLOW", "Flow / pressure test (customer request)", "Customer asks for a flow or pressure test", "ZW3 (new)", "Decided; SL-STD [confirm]"),
    (2, "RG_WQL", "RG_WQL_ILLNESS", "Illness reported", "Customer reports illness linked to the water", "ZW4",
     "Decided; restricted visibility set up later in roles, not in the catalog"),
    (2, "RG_WQL", "RG_WQL_FLUSH", "Flushing request", "Customer asks for the lines to be flushed", "ZW2", "Decided"),
    (2, "RG_WQL", "RG_WQL_CLOUDY", "Cloudy / air in water", "Water looks cloudy or milky", "[confirm]", "Proposal"),
    (2, "RG_WQL", "RG_WQL_PARTICLE", "Particles", "Particles or sediment in the water", "[confirm]", "Proposal"),
    (2, "RG_WQL", "RG_WQL_OTH", "Other water quality", "Water quality topic not listed above", "[confirm]", "Decided (rule)"),
    (1, "", "RG_BKF", "Backflow / cross-connection", "Backflow prevention and cross-connection control", "", "—"),
    (2, "RG_BKF", "RG_BKF_TEST", "Backflow test", "Backflow device test, notice or result", "—", "Decided"),
    (2, "RG_BKF", "RG_BKF_DISPUTE", "Backflow dispute", "Customer disputes a backflow requirement or charge", "—", "Decided"),
    (2, "RG_BKF", "RG_BKF_OTH", "Other backflow", "Backflow topic not listed above", "—", "Decided (rule)"),
    (1, "", "RG_LCR", "Lead service line (LCRR)", "Lead service line inventory and replacement", "", "—"),
    (2, "RG_LCR", "RG_LCR_INQ", "Lead line inquiry", "Customer asks about a lead service line", "—", "Decided"),
    (2, "RG_LCR", "RG_LCR_MATERIAL", "Service line material", "Customer reports or asks about the line material", "—", "Decided"),
    (2, "RG_LCR", "RG_LCR_OTH", "Other lead line", "Lead line topic not listed above", "—", "Decided (rule)"),
]


def counts(data):
    """Return (L1, L2, L3, total) for a tree list."""
    c = {1: 0, 2: 0, 3: 0}
    for row in data:
        c[row[0]] += 1
    return c[1], c[2], c[3], c[1] + c[2] + c[3]


# Catalog headers (tenant walkthrough section B). Order of the build: ZTEST, NNWW_CR, then the four case catalogs.
HEADERS = [
    ("Test Catalog – Rehearsal", "ZTEST",
     "Throw-away catalog for testing catalog setup. Do not use for real cases or interactions.", "Case", "1.1"),
    ("Contact Reasons", "NNWW_CR",
     "Why the customer contacted us. One level. Used on phone calls, chats and e-mails. Agents select one reason "
     "at the end of every contact.", "Phone Call, Chat, E-mail, In-Person Interaction", "2"),
    ("Billing & Payments", "NNWW_BP",
     "Case categories for bills, high bills, adjustments, payments, payment arrangements, collections and "
     "third-party payments.", "Case", "3.1"),
    ("Customer & Account", "NNWW_CA",
     "Case categories for start, stop and transfer of service, customer and account data changes, complaints and "
     "general information.", "Case", "3.2"),
    ("Metering & Field", "NNWW_MF",
     "Case categories for meters and usage, field visits, new service connections and service faults such as leaks "
     "or no supply.", "Case", "3.3"),
    ("Regulatory", "NNWW_RG",
     "Case categories for regulated topics such as water quality, backflow and lead service lines, which have fixed "
     "response rules.", "Case", "3.4"),
]
HDR = {h[1]: h for h in HEADERS}

CASE_CATALOGS = [  # design 3.2 and 3.5
    ("NNWW_BP", "Billing & Payments", "ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZTPJ, ZBPM"),
    ("NNWW_CA", "Customer & Account", "ZMOV, ZACC (ZCMP additional, see step 5)"),
    ("NNWW_MF", "Metering & Field", "ZMTR, ZFLD, ZNSV, ZINC"),
    ("NNWW_RG", "Regulatory", "ZWQL, ZBKF (ZCMP primary, see step 5)"),
]

TREE_W = [0.3, 0.85, 1.4, 1.35, 1.95, 0.8, 0.35]
TREE_H = ["Lvl", "Parent", "ID", "Name", "Description", "Status", "✓"]
RG_W = [0.3, 0.65, 1.2, 1.25, 1.7, 0.7, 0.85, 0.35]
RG_H = ["Lvl", "Parent", "ID", "Name", "Description", "WQ code", "Status", "✓"]

# Service levels (tenant walkthrough G). TEST values: replace when NNWW agrees the targets.
SLS = [
    ("SL-STD Standard", "1 day", "5 days", "10 days", "Mon–Fri business calendar"),
    ("SL-STD-H Standard – urgent", "4 hours", "2 days", "5 days", "Mon–Fri business calendar"),
    ("SL-URG Urgent 24x7", "1 hour", "8 hours", "24 hours", "24×7 calendar"),
    ("SL-REG Regulatory", "1 day", "Regulator's deadline (e.g. 10 days)", "30 days", "Mon–Fri business calendar"),
    ("SL-FIN Financial", "2 days", "10 days", "15 days", "Mon–Fri business calendar"),
    ("SL-FLD Field", "1 day", "5 days", "10 days", "Mon–Fri business calendar"),
]

# Service level determination rows as built in the tenant (addendum 3):
# (seq, case type, priority code, source code, category level 1, category level 2, service level)
SLD = [
    ("1", "ZINC", "*", "*", "*", "MF_INC_PLANNED", "SL-STD"),
    ("2", "ZINC", "*", "*", "*", "*", "SL-URG"),
    ("3", "ZWQL", "*", "*", "*", "RG_WQL_ILLNESS", "SL-URG"),
    ("4", "ZWQL", "Immediate", "*", "*", "*", "SL-URG"),
    ("5", "ZCOL", "Immediate", "*", "*", "BP_COL_RECON", "SL-URG"),
    ("6", "ZWQL", "*", "*", "*", "RG_WQL_FLOW", "SL-STD [confirm]"),
    ("7", "ZWQL", "*", "*", "*", "*", "SL-REG"),
    ("8", "ZCMP", "*", "*", "*", "*", "SL-REG"),
    ("9", "ZBKF", "*", "*", "*", "*", "SL-REG"),
    ("10", "ZADJ", "*", "*", "*", "*", "SL-FIN"),
    ("11", "ZFLD", "Immediate", "*", "*", "*", "SL-URG"),
    ("12", "ZMTR", "Immediate", "*", "*", "*", "SL-URG"),
    ("13", "ZNSV", "Immediate", "*", "*", "*", "SL-URG"),
    ("14", "ZFLD", "*", "*", "*", "*", "SL-FLD"),
    ("15", "ZMTR", "*", "*", "*", "*", "SL-FLD"),
    ("16", "ZNSV", "*", "*", "*", "*", "SL-FLD"),
    ("17", "*", "Urgent", "*", "*", "*", "SL-STD-H"),
    ("18", "*", "*", "*", "*", "*", "SL-STD (existing catch-all row, moved last)"),
]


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
             [["1.0", "First version.", DATE, "Nammiai"],
              [VERSION, "22 December 2026: tenant walkthrough – screen notes (\"What you see in the tenant\"), catalog "
                        "headers with descriptions, a description for every category, build tips, tenant finding T-01 "
                        "(Letter and In-Person Interaction as catalog entities), case type steps, six service levels "
                        "with test values and milestone names, determination table (12 rules) with tests. "
                        "MF_NSV_SDF, MF_NSV_ADJ and MF_NSV_SPDE names filled from BPD-10 v0.3; MF_NSV_HYDRANT "
                        "corrected to hydrant meter rental. Status dictionary Z1–Z8 and status schemas ZA / ZF / ZR (new step 5.1). Party roles Z01–Z05 and party schema (new step 5.2), with code list restrictions per case type; old steps 5.1 to 5.6 are now 5.3 to 5.8. "
                        "Service level determination updated from the tenant screen (Category column confirmed; 18 rows), finding T-05. "
                        "Status schemas corrected (ZHBL → ZF, ZTPJ → ZR, Z7 only in ZR, Z3 also in ZR); case type screen from "
                        "the tenant; party schema is chosen per case type.", DATE, "Nammiai"]],
             [0.8, 3.6, 1.3, 1.3])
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
        "Values marked **TEST** (for example the service level targets in 5.5) are test values for the test tenant "
        "only. Replace them when NNWW agrees the real values.",
        "Blue boxes titled **What you see in the tenant** describe the screens as they were seen in the SCv2 test "
        "tenant on 22 December 2026. Use the same words to find the fields.",
        "Short page references (for example \"SG Nov p.496\") point to the Solution Guide for SAP Service Cloud "
        "Version 2, November 2026 edition. They are in the small \"Ref\" line under each table.",
        f"The reasons behind each value are in the design document {DESIGN}. This workbook does not repeat them.",
    ):
        wb.bullet(x)

    wb.h2("Steps at a glance")
    wb.table(["Step", "What you build", "Needed for"], [
        ["0", "Before you start: checks, what cannot be undone, open decisions", "All"],
        ["1", "Business roles: catalog apps for admin and agents; then a rehearsal (1.1)", "All"],
        ["2", "Catalog headers; Contact Reasons catalog NNWW_CR (manual)", "Phone, Chat, E-mail, In-Person"],
        ["3", "Four case catalogs NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG (manual)", "Case"],
        ["4", "Alternative to 2 and 3: load the catalogs by Data Import", "TEST and PRD"],
        ["5", "Status dictionary and status schemas; party roles and party schema; case types with catalog and status schema, service levels, "
               "service level determination, routing to team", "Case"],
        ["6", "Phone interaction and Phone call: checks and call results", "Phone"],
        ["7", "Chat channel and checks (only if Zoom chat is licensed)", "Chat"],
        ["8", "Letter interaction (no catalog; categorize the case)", "Letter"],
        ["9", "Mandatory category (later, after the SAP support ticket)", "All"],
        ["10", "Test checklist", "All"],
        ["11", "Transport to TEST and PRD", "All"],
        ["12", "Open points and tenant findings", "All"],
        ["A", "Appendix: quick reference of settings paths", "All"],
    ], [0.5, 4.5, 2.0])

    # ============================================================ 0
    wb.h1("0. Before you start")
    wb.h2("0.1 Check your access and the tenant")
    wb.steps([
        ("—", "Log on to the SCv2 **test tenant** with your administrator user.", "Business user with an admin business role (Admin switch on)"),
        (P_CATDEF, "Open the screen. If it does not open, your admin role lacks the Service Catalog apps: "
                   "do step 1 rows 1 to 4 now, then come back.", "—"),
        (P_CATDEF, "Look at the catalog list. Write down any catalog that already exists. Leave other catalogs alone. "
                   "Do not reuse their IDs.", "Existing catalogs: ________"),
        (P_CATDEF, "Open each existing catalog and look at **Used With**. If one is also used with Phone Call or Chat, "
                   "write it down and agree with its owner before step 2. Else agents may see the wrong list.",
         "Catalogs with Phone Call / Chat: ________"),
        (P_CASETYPES, "Look at the case types. Note which NNWW Z case types already exist and their status "
                      "(Draft or Active). An **active** case type cannot get a catalog any more.", "Active Z case types: ________"),
        (P_PARTYROLES, "Look at the party roles. Write down any Z roles that already exist. Do not reuse their codes.",
         "Existing Z party roles: ________"),
        ("—", "Have the design document open next to this workbook.", "Design document named on the cover"),
    ])
    wb.ref("SG Nov p.274 (admin role); p.475 (catalog only in draft); p.496.")
    wb.seen([
        "Catalog Definition list: **Catalogs (n) | Sort By Changed On**. Columns **Name**, **ID**, **Status**.",
        "The test tenant already had three other catalogs, all ACTIVE: \"Customer Support 0009\" (ID 0009), "
        "\"Utilities Catalog\" (ID UC_1) and \"Aspen Service Catalog\" (ID AS_1). "
        "They are not NNWW catalogs. Leave them alone.",
        "Service Levels list: the test tenant already had \"New\", \"Standard SLA\" and \"SLA_STUDENT_0009\", all "
        "INACTIVE. Leave them alone (step 5.5).",
    ])

    wb.h2("0.2 What cannot be undone")
    wb.box("Read this before you save anything", [
        "A **category ID** cannot be changed after you enter it. Only the name and the description can change (SG Nov p.496).",
        "A catalog or category that is **activated and then deactivated cannot be activated again** (SG Nov p.497). "
        "An ID is never reused.",
        "A catalog can be set on a case type **only while the case type is a draft**. \"You cannot add a catalog later.\" "
        "(SG Nov p.475).",
        "Whether the catalog **entities** (Case, Phone Call, Chat, E-mail, In-Person Interaction) can change after activation is not stated. "
        "Decide them before you activate. **[verify in tenant]**",
        "A **status code** cannot be changed after you save it. Delete a status row only if no status schema uses "
        "it yet (step 5.1).",
        "A **party role code** cannot be changed after you save it. Check the full code before you save (step 5.2).",
        "Catalogs are master data. They are not moved by change project. TEST and PRD must get the same "
        "Catalog Display IDs (step 11).",
    ], fill="FDF2E9")

    wb.h2("0.3 Decisions still open that affect the build")
    wb.box("Before you start: decisions still open (only those that block a step)", [
        "**SC-D01 Catalog model.** Build option A: four case catalogs plus the one-level NNWW_CR. If BPD-03 / BPD-09 "
        "choose a single 2-level catalog or a 2-level NNWW_CR, steps 2 and 3 change. Do not build in PRD before this is decided.",
        "**SC-D02 Mandatory category.** Dynamic property rules on Case, Phone Call and Chat Interaction have restricted "
        "availability. Open the SAP support ticket now. Step 9 waits for it.",
        "**SC-D03 ZCMP catalog.** Build ZCMP with NNWW_RG. Add NNWW_CA as an additional catalog only if the tenant offers it. "
        "If the screen allows only one catalog, link ZCMP to NNWW_CA and record it under SC-D03 (step 5).",
        "**SC-D07 CR_NOSVC.** Add the reason \"No service contact\" only if approved. Once it is active, it can only "
        "be deactivated, never activated again, and its ID is never reused.",
        "**SC-D09 Inbound letters.** Step 8 uses option A (scan attached to the case). Role steps for option C only if chosen. "
        "New input: the tenant offers **Letter Interaction** as a catalog entity (tenant finding T-01, step 12.1). "
        "Do not tick it until SC-D09 is decided.",
        "**SC-D10 Chat at go-live.** Do step 7 only if Zoom chat is licensed.",
        "**SC-D11 CTI channel ID.** ZOOM_VOICE or PHONE. Use one ID in all documents (step 6).",
        "**SC-D14 Catalog header IDs.** Steps 2 to 4 use NNWW_BP / _CA / _MF / _RG / _CR (Proposal). The same Catalog "
        "Display IDs must be used in every tenant (step 11). Confirm them before you build in TEST or PRD.",
        "**SC-D16 ZHBL and ZTPJ.** Case types or categories. The design document says: decide before the case type "
        "build (step 5). Until then ZHBL uses status schema ZF and ZTPJ uses ZR (table 5.3).",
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
            "objects stay in the tenant. Use clear test names. (The walkthrough of 22 December 2026 rehearsed the "
            "screens with generic UC_ IDs. They are not used here. The NNWW IDs in this workbook are the target.)")
    wb.steps([
        (P_CATDEF, "Create a test catalog with the header values below. Used With: Case. Add one parent category "
                   "and one subcategory. Activate.",
         f"Name \"{HDR['ZTEST'][0]}\"; ID **ZTEST**; Description \"{HDR['ZTEST'][2]}\"; categories ZTEST_A, ZTEST_A_1"),
        (P_CASETYPES, "Copy an active case type to a new case type. In the draft, select catalog ZTEST. Activate.",
         "Case type ZT01, description \"Test - do not use\""),
        ("Cases (agent view)", "Create a ZT01 case. Open Category. Pick ZTEST_A_1. Save.", "—"),
        (P_CATDEF, "Deactivate ZTEST_A_1 and then the catalog ZTEST. Note what the saved ZT01 case shows. "
                   "(Test SC-CS-06 in step 10 uses this result.)", "Write result: ________"),
    ], check=("—", "You have seen every screen used in steps 2, 3 and 5.", "—"))
    wb.ref("SG Nov p.474-475 (case type), p.496-497 (catalog).")

    # ============================================================ 2
    wb.h1("2. Create the Contact Reasons catalog NNWW_CR")
    wb.h2("2.0 Catalog headers (Name / ID / Description)")
    wb.para("Every catalog needs a Name, an ID and a Description. Use these values in steps 1.1, 2 and 3. "
            "Build in this order: the rehearsal catalog ZTEST first, then NNWW_CR (the simplest, one level), then "
            "the four case catalogs. Catalog IDs are **Proposal** (SC-D14).")
    wb.table(["Order", "Name", "ID", "Description", "Used With", "Step", "✓"],
             [[str(i), n, f"**{c}**", dsc, ent, st, BOX] for i, (n, c, dsc, ent, st) in enumerate(HEADERS, 1)],
             [0.55, 1.15, 0.85, 2.5, 1.0, 0.45, 0.5])
    wb.ref("Tenant walkthrough 22 December 2026 (headers); SG Nov p.496 §22.1.")

    wb.h2("2.1 Build NNWW_CR")
    wb.para("One level only. Used on phone calls, chats, e-mails and walk-in (in-person) interactions. **Not** used on "
            "cases. All reasons are **Proposal** for BPD-03 / BPD-09.")
    cr = HDR["NNWW_CR"]
    wb.steps([
        (P_CATDEF, "Select the Create icon (+). The **New Catalog** side panel opens.", "—"),
        ("New Catalog panel", "Enter Name, ID and Description. All three are required (marked *). Save.",
         f"Name: {cr[0]}; ID: **NNWW_CR** (Proposal); Description: \"{cr[2]}\""),
        ("Catalog detail > Used With", "Select the entities to use the catalog with.",
         "Tick **Phone Call, Chat, E-mail, In-Person Interaction** (walk-ins, BPD-09). Do **not** tick Letter "
         "Interaction (SC-D09, finding T-01). Do **not** tick Case."),
        ("Categories (n) table > + icon", "Add one row for each row of table 2.2. Enter Name, ID and Description. "
         "Click into the ID box and check the **full** ID: the box is narrow and shows only the first characters. "
         "Save the row with ✓.", "Table 2.2 (15 rows)"),
        ("Categories (n) table", "Save each row with ✓ **one at a time**. Close any empty row with ✕.", "—"),
        ("Catalog", "Do **not** add subcategories. NNWW_CR has one level.", "—"),
        ("Catalog", "Check every ID against table 2.2 **before** you save it. The ID cannot change later.", "—"),
        ("Categories (n) table > + icon", "Only if SC-D07 is approved: add CR_NOSVC.",
         f"{CR_NOSVC[0]}: {CR_NOSVC[1]} – {CR_NOSVC[2]}"),
        ("Catalog > Translate toggle", "Optional. Only if Spanish is decided (SC-D15). Select the target language. "
         "Enter the translated name and description.", "Spanish texts from BPD-09"),
        ("Categories (n)", "Check the count **before** you activate. After activation a category can be "
         "deactivated but never activated again.", "Categories (15), or (16) with CR_NOSVC"),
        ("Catalog detail > Activate button", "Activate the catalog. Status changes from DRAFT.", "—"),
    ], check=(P_CATDEF, "NNWW_CR is Active. 15 categories (16 with CR_NOSVC). Used With: Phone Call, Chat, E-mail, "
              "In-Person Interaction only.", "—"))
    wb.ref("SG Nov p.496-497 §22.1 (create, activate); p.498-499 §22.3 (translate); p.899 (object types Phone 86, "
           "Chat 1976, Email 39). In-Person Interaction: tenant finding T-01.")
    wb.seen([
        "**New Catalog** side panel: fields \"Name *\", \"ID *\" and \"Description *\". All three are required.",
        "Catalog detail page: tabs **Catalog Details** and **Changes**. Header \"Catalog | <ID>\". Buttons "
        "**Activate** and a **Translate** toggle. Fields: Name (pencil icon to edit), Description, "
        "**Categories in Catalog**, **Used With**, Status (**DRAFT** until you activate).",
        "Categories table: title **Categories (n)**. Icons: + (add row), refresh, Translate toggle. Columns **Name**, "
        "**ID**, **Status** (DRAFT), **Description**, **Action** (✓ saves the row, ✕ cancels the row).",
        "The ID box is narrow. It shows only the first characters (for example \"CR_BI\"). Click into it and check "
        "the full ID before ✓. The ID cannot be changed.",
        "**Used With** lists the entities. The test tenant offered Chat, Letter Interaction, In-Person Interaction "
        "and more. See finding T-01 in step 12.1.",
    ])

    wb.h2("2.2 Contact reasons to enter")
    rows = [[str(i), cid, name, dsc, l1, BOX] for i, (cid, name, dsc, l1) in enumerate(CR, 1)]
    rows.append(["16", CR_NOSVC[0], f"{CR_NOSVC[1]} – **only if SC-D07 approved**", CR_NOSVC[2], "—", BOX])
    wb.table(["#", "ID", "Name (agent text)", "Description", "Maps to case L1 (information)", "✓"],
             rows, [0.3, 0.9, 1.75, 2.45, 1.2, 0.4])
    wb.para("Names are the NNWW names from the design document. Descriptions are plain text, up to 500 characters. "
            "Do not put personal data in names or descriptions.", size=8.5)

    # ============================================================ 3
    wb.h1("3. Create the four case catalogs")
    wb.para("Build the case catalogs **before** the case types (step 5). Each catalog is used on **Case only**. "
            "Use the same actions for each catalog, then tick each category in the tree tables 3.1 to 3.4.")
    wb.table(["Catalog ID (Proposal)", "Catalog name", "Description (header)", "Case types (step 5)"],
             [[c, n, HDR[c][2], t] for c, n, t in CASE_CATALOGS], [1.1, 1.1, 2.8, 2.0])
    wb.h2("3.0 Actions for each case catalog")
    wb.steps([
        (P_CATDEF, "Select the Create icon (+). The New Catalog side panel opens.", "—"),
        ("New Catalog panel", "Enter Name, ID and Description (all required). Save.", "From the table above (and 2.0)"),
        ("Catalog detail > Used With", "Select the entities.", "Tick **Case** only. Do **not** tick Phone Call, Chat, "
         "E-mail, Letter or In-Person Interaction."),
        ("Categories (n) table > + icon", "Add **all level 1 (L1) rows first**. Enter Name, ID, Description. "
         "Save each row with ✓ before you add the next.", "Rows with Lvl 1 in the tree table"),
        ("Action column > Add Subcategory", "Then, on each L1 row, add its level 2 (L2) categories. Enter Name, ID, "
         "Description. Save each row with ✓. Every L1 has an _OTH child.", "Rows with Lvl 2 (parent column)"),
        ("Action column > Add Subcategory", "NNWW_MF only: on MF_MTR_EXCH add the level 3 wave category.", "MF_MTR_EXCH_W1"),
        ("Categories (n) table", "Click into the narrow ID box and check the full ID before ✓ (for example "
         "\"BP_BI\" may be BP_BILL or BP_BILL_EXPL). Close empty rows with ✕.", "—"),
        ("Catalog", "Use the description from the tree table. SAP uses descriptions for AI category prediction later.",
         "Plain text, up to 500 characters, no personal data"),
        ("Catalog > Translate toggle", "Optional. Only if Spanish is decided (SC-D15).", "—"),
        ("Categories (n)", "Check the count against the tree table **before** you activate. After activation a "
         "category can be deactivated but never activated again.", "Counts in table 3.5"),
        ("Catalog detail > Activate button", "Activate the catalog.", "—"),
    ], check=(P_CATDEF, "All four catalogs Active. Used With: Case only. Category count matches table 3.5.", "—"))
    wb.ref("SG Nov p.496-497 §22.1 (up to 4 levels; ID fixed; activate); p.563, p.704 (descriptions used by AI). "
           "Build tips: tenant walkthrough 22 December 2026.")

    def tree(title, cat, data, note=None, wq=False):
        wb.h2(title)
        if wq:
            rows = [[str(lv), par or "—", f"**{cid}**" if lv == 1 else cid, nm, dsc, w or "", st, BOX]
                    for lv, par, cid, nm, dsc, w, st in data]
            wb.table(RG_H, rows, RG_W, size=7.5)
        else:
            rows = [[str(lv), par or "—", f"**{cid}**" if lv == 1 else cid, nm, dsc, st, BOX]
                    for lv, par, cid, nm, dsc, st in data]
            wb.table(TREE_H, rows, TREE_W, size=7.5)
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
         "deactivate it after the wave. **New in v1.1:** the names of MF_NSV_SDF, MF_NSV_ADJ and MF_NSV_SPDE come from "
         "BPD-10 v0.3 sections 10.2.2, 10.2.3 and 10.2.9. MF_NSV_HYDRANT is **hydrant meter rental** (BPD-10 v0.3 "
         "T5R2). The design document v1.0 says \"Hydrant (new service)\": that name is wrong (open point DOC-01).")
    tree("3.4 Regulatory (NNWW_RG)", "NNWW_RG", RG,
         "Note: the WQ code column is for information. It is **not** entered in the catalog. It is copied to the case "
         "field \"WQ code\" later by a determination or autoflow **[verify in tenant]**. RG_WQL_ILLNESS is sensitive: "
         "restricted visibility is set up later in the roles, not in the catalog (SC-D17).", wq=True)
    wb.para("Status legend: **Decided** = CG-04 baseline or workshop decision. **Decided (rule)** = the \"Other\" child "
            "that every L1 must have. **Proposal** = to confirm in BPD-03. **Conditional** = only if the named condition "
            "is met. \"—\" on a level 1 row: the status follows its children.", size=8.5)

    wb.h2("3.5 Summary of the catalogs")
    summ = [["NNWW_CR", str(len(CR)), "—", "—", str(len(CR)) + " (16 with CR_NOSVC)",
             "Phone Call, Chat, E-mail, In-Person Interaction"]]
    for cid, data in (("NNWW_BP", BP), ("NNWW_CA", CA), ("NNWW_MF", MF), ("NNWW_RG", RG)):
        l1, l2, l3, tot = counts(data)
        extra = " (one less without CA_INF_SLCOVER)" if cid == "NNWW_CA" else ""
        summ.append([cid, str(l1), str(l2), str(l3) if l3 else "—", f"{tot}{extra}", "Case"])
    wb.table(["Catalog", "L1", "L2", "L3", "Categories (n) before Activate", "Used With"], summ,
             [1.0, 0.5, 0.5, 0.5, 2.3, 2.2])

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
         "All rows of tables 2.2 and 3.1-3.4"),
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
        (P_CATDEF, "Open each catalog. Compare the tree with tables 3.1-3.4 and 2.2. Check the counts in 3.5. Then Activate each catalog.", "—"),
    ], check=(P_CATDEF, "5 catalogs Active. Display IDs NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG, NNWW_CR.", "—"))
    wb.ref("SG Nov p.811 §45.1.1 (download template); p.812-814 §45.1.2 (UTF-8, empty subentity files, zip); "
           "p.814-815 §45.1.3 (create, simulation); p.826 §45.7 (supported operations); p.896-899 §45.7.19-45.7.20 (columns).")

    wb.h2("4.1 Service Catalog root file")
    wb.table(["Column", "NNWW value"], [
        ["external_key", "Your own unique key, for example CAT_BP"],
        ["Catalog ID", "Unique technical ID (required) [verify in tenant format]"],
        ["Catalog Display ID", "NNWW_BP / NNWW_CA / NNWW_MF / NNWW_RG / NNWW_CR (same in every tenant)"],
        ["Catalog Name", "Billing & Payments / Customer & Account / Metering & Field / Regulatory / Contact Reasons"],
        ["Catalog Description", "Header descriptions from table 2.0 (plain text, up to 500 characters)"],
        ["Use Images", "false"],
        ["Catalog Status", "Code from the catalog status file in the template"],
        ["Object Types Supported", "Case catalogs: \"2886\". NNWW_CR: \"86\";\"1976\";\"39\" plus the code for In-Person Interaction (not in SG Nov p.899) [verify in tenant: export NNWW_CR after the manual build and copy the code]"],
    ], [2.0, 5.0])
    wb.h2("4.2 Service Category root file")
    wb.table(["Column", "Rule"], [
        ["parent_external_key", "external_key of the parent category. Blank for level 1"],
        ["external_key", "Unique for every row"],
        ["Catalog Display ID", "Required, for example NNWW_BP"],
        ["Category Display ID", "Required, for example BP_ADJ_LEAK"],
        ["Image URL", "Blank"],
        ["Category Name", "Required. Stored as English"],
        ["Category Description", "Description column of tables 2.2 and 3.1-3.4"],
        ["Category Status", "Code from the category status file in the template"],
        ["Parent Category Display ID", "Blank for level 1"],
    ], [2.0, 5.0])

    # ============================================================ 5
    wb.h1("5. Case types, service levels and routing")
    # ---------------------------------------------------- 5.1 status dictionary and status schemas (addendum)
    wb.h2("5.1 Status dictionary and status schemas")
    wb.para("Build the statuses and the status schemas **before** the case types (5.4). A case type picks its status "
            "schema while it is still a **draft**, the same rule as the catalog. Do the status dictionary first, then "
            "the three status schemas.")
    wb.steps([
        (P_STATDICT + " [verify in tenant: path wording]", "Open the screen. Stay on the tab **Status Dictionary "
         "Entries**. Look at the table **All Status Codes (n)**.", "Count before: ________"),
        ("All Status Codes (n)", "Check the standard entries. Leave them **unchanged**.",
         "01, 02, 04, 05, 06, 07 (there is no 03)"),
        ("All Status Codes (n) > + (top right)", "Select **+**. A new row opens.", "—"),
        ("New row", "Enter **Code** and **Description**. Select **Lifecycle Status** and **Assignment Status**.",
         "One row of table 5.1.1"),
        ("New row > Actions", "Check the code **before** you save. The code cannot be changed after saving. "
         "Save the row with ✓. Close an empty row with ✕.", "—"),
        ("—", "Repeat rows 3 to 5 for each row of table 5.1.1. Do **not** use Z4. Add Z8 only if the "
              "\"Cancelled = Z8\" decision is taken.", "Z1, Z2, Z3, Z5, Z6, Z7 (+ Z8)"),
    ], check=(P_STATDICT, "All Status Codes shows the 6 standard codes unchanged and 6 new codes (7 with Z8).", "—"))
    wb.ref("Tenant walkthrough 22 December 2026 (Status Dictionary screen). Status codes: NNWW case design.")
    wb.seen([
        "Tabs **Status Dictionary Entries**, **Changes** and **Deletions**.",
        "Table **All Status Codes (n)** with a + icon at the top right. Columns **Code**, **Description**, "
        "**Lifecycle Status** (Select), **Assignment Status** (Select), all four marked * (required), and **Actions** (✓ save, ✕ cancel, "
        "delete icon per row).",
        "Standard entries already there: 01 Open (Open / Processor action), 02 In Process (In Process / Processor "
        "action), 04 Customer Action (In Process / Requestor action), 05 Completed (Completed / Requestor action), "
        "06 Closed (Closed / Not assigned), 07 Draft (Draft / Not assigned). There is no 03.",
    ])
    wb.box("Rules for status codes", [
        "**Assignment Status** says whose turn it is. **Processor action** keeps the case in the agent or team work "
        "list. **Requestor action** means the case waits for someone else (like 04 Customer Action).",
        "A code **cannot be changed** after saving. Delete a row only if no status schema uses it yet.",
        "**Z4 is not used.** It was dropped in the case design. Do not reuse the code.",
        "**Z7** is only in schema ZR. **Z3** is in ZA and ZR. Table 5.1.3 shows which status is in which schema.",
        "**Z3** may be dropped later. It is kept for work lists and reporting and is set by autoflow from the approval "
        "status (open point SST-12, step 12).",
    ], fill="FDF2E9")
    wb.h2("5.1.1 Status codes to add")
    wb.table(["Code", "Description", "Lifecycle Status", "Assignment Status", "Used for", "✓"], [
        ["Z1", "Pending Back Office", "In Process", "Processor action", "Agent hands the case to the back office or another team", BOX],
        ["Z2", "Field Order Created", "In Process", "Processor action", "A field / S/4 order exists, waiting for the visit", BOX],
        ["Z3", "Pending Approval", "In Process", "Processor action", "Adjustments or arrangements waiting for approval (SST-12)", BOX],
        ["Z5", "Field Work Completed", "In Process", "Processor action", "Field result is back; the agent must close the case", BOX],
        ["Z6", "Regulatory Review", "In Process", "Processor action", "Water quality, backflow or complaint cases under compliance review", BOX],
        ["Z7", "Awaiting Third Party", "In Process", "Requestor action", "Waiting for an agency, landlord or regulator (schema ZR only)", BOX],
        ["Z8", "Cancelled", "Completed", "Requestor action", "**Optional.** Duplicate or withdrawn cases. Only if the "
         "\"Cancelled = Z8\" decision is taken", BOX],
    ], [0.45, 1.35, 0.95, 1.05, 2.7, 0.5])

    wb.h2("5.1.2 Create the status schemas")
    wb.steps([
        (P_STATSCH + " [verify in tenant]", "Select **+**. Enter the schema ID and the description.",
         "ZA Standard (table 5.1.3)"),
        ("Status schema", "Choose **Add Status to Schema** for each status of the schema. Keep the order of table 5.1.3.",
         "Statuses from table 5.1.3"),
        ("Status schema", "Set the **Initial Status**.", "01 Open"),
        ("Status schema", "If a visible flag (or similar) is offered, hide **06 Closed** from agents. Write what you "
         "see. [verify in tenant]", "Flag offered: Yes / No"),
        ("Status schema", "Save.", "—"),
        ("—", "Repeat rows 1 to 5 for the other schemas of table 5.1.3.", "ZF Field; ZR Regulatory"),
    ], check=(P_STATSCH, "Three schemas ZA, ZF, ZR are saved with the statuses of table 5.1.3. Initial status 01.", "—"))
    wb.ref("NNWW case design (schemas and case types). Screen path and fields [verify in tenant].")
    wb.h2("5.1.3 Status schemas to create")
    wb.table(["Schema", "Statuses (in this order)", "Case types (table 5.3)", "✓"], [
        ["ZA Standard", "01, 02, 04, Z1, Z3, (Z8), 05, 06", "ZBIL, ZADJ, ZPAY, ZCOL, ZMOV, ZACC, ZBPM", BOX],
        ["ZF Field", "01, 02, 04, Z1, Z2, Z5, (Z8), 05, 06", "ZHBL, ZMTR, ZFLD, ZNSV, ZINC", BOX],
        ["ZR Regulatory", "01, 02, 04, Z1, Z2, Z3, Z5, Z6, Z7, (Z8), 05, 06", "ZWQL, ZBKF, ZCMP, ZTPJ", BOX],
    ], [1.1, 2.6, 2.8, 0.5])
    wb.para("(Z8): add Z8 to every schema only if the \"Cancelled = Z8\" decision is taken. 06 Closed is in every "
            "schema but hidden from agents. 07 Draft is not added to the schemas. Z7 is only in ZR; Z3 is in ZA and ZR.",
            size=8.5)
    wb.ref("CG-04 status schema table (corrected 22 December 2026: ZHBL is ZF, ZTPJ is ZR).")
    wb.h2("5.1.4 Status flow examples")
    wb.table(["Situation", "Status flow", "Schema"], [
        ["Billing question solved in the call", "01 → 05", "ZA"],
        ["Customer must send a lease", "02 → 04 → 02 → 05", "All"],
        ["Adjustment above the approval threshold", "02 → Z3 → Z1 → 05", "ZA, ZR"],
        ["Leak investigation", "02 → Z2 → Z5 → 05", "ZF, ZR"],
        ["Water quality complaint with a visit", "02 → Z1 → Z2 → Z5 → Z6 (if sampled) → 05", "ZR"],
        ["Third-party issue (sewer authority, HRSD)", "02 → Z7 → 05", "ZR"],
        ["Back-office exception", "01 → Z1 → 05", "All"],
        ["Duplicate case", "→ Z8 (only if Z8 is created)", "All"],
        ["Customer replies after Completed", "05 → 02 (reopen)", "All"],
        ["10 days after Completed", "05 → 06 (autoflow or batch job)", "All"],
        ["Closed case", "06 → 02 In Process is **not** possible", "All"],
    ], [2.6, 3.3, 1.1])

    # ---------------------------------------------------- 5.2 party roles and party schema (addendum 2)
    wb.h2("5.2 Party roles and party schema")
    wb.para("Build the party roles and the party schema **before** the case types (5.4). Party roles are the people "
            "and organizations on a case, for example the landlord or a third-party agency.")
    wb.box("Key rule", [
        "A party schema is picked **on each case type** (Case Template > General > **Party Schema**, step 5.4; finding T-06).",
        "Recommendation: create **one** case party schema, **ZP Case parties** (ID proposed), and pick it on all case types.",
        "**Code List Restrictions** (5.2.4) still limit Z03, Z04 and Z05 per case type. Use separate schemas per group "
        "of case types only if the restrictions are not enough.",
        "The party schema must exist **before** the case type is activated.",
    ])
    wb.steps([
        (P_ROLES, "Business Roles. Check the admin role has the party apps. Add what is missing. Save. Activate.",
         "Business service partyProcessingService; apps partyProcessingApp and partySchemeApp"),
        (P_PARTYROLES, "Open the screen. Stay on the tab **Party Roles**. Look at the table **Party Roles (n)**. "
         "Leave the standard roles **unchanged**.", "Count before: ________ (test tenant: 36)"),
        ("Party Roles (n) > + (top right)", "Select **+**. A new row opens.", "—"),
        ("New row", "Enter **Code** and **Description**. Select **Party Category**. Leave **Relationship Type** and "
         "**Source Party** empty.", "One row of table 5.2.1"),
        ("New row > Actions", "The Code box is narrow. Click in it and check the **full** code (Z01, not \"Z0\") "
         "**before** you save. The code cannot be changed. Save the row with ✓. Close an empty row with ✕.", "—"),
        ("—", "Repeat rows 3 to 5 for each row of table 5.2.1. Add Z05 only if it is confirmed (open point OP-02).",
         "Z01, Z02, Z03, Z04 (+ Z05)"),
    ], check=(P_PARTYROLES, "Party Roles shows the 36 standard roles unchanged and 4 new roles (5 with Z05).", "—"))
    wb.seen([
        "Tabs **Party Roles**, **Changes** and **Deletions**, and an info box.",
        "Table **Party Roles (36)** with search, + and **Translate**. Columns **Code** *, **Description**, "
        "**Party Category**, **Relationship Type**, **Source Party** and **Actions** (✓ save, ✕ cancel, delete icon).",
        "The 36 standard roles are on 2 pages. Examples: 10 Bill-To (Bill-To Party), 1001 Account (Account Party), "
        "1005 Ship-To (Product Recipient Party), 1020 Authorized Party (Contract Release Authorized Party), "
        "1062 Owner of Top Level Account (Employee Responsible Party (Account Hierarchy)).",
        "Party Category values for a custom role: Custom Partner Party, Custom Partner Contact Party, Custom All "
        "Parties, Custom Organizational Unit Party, Custom Account Party (scroll: more may be offered).",
    ])
    wb.h2("5.2.1 Custom party roles to add")
    wb.table(["Code", "Description", "Party Category", "Relationship Type", "Source Party", "Used for", "✓"], [
        ["Z01", "Property Manager / Landlord", "Custom Account Party", "empty", "empty",
         "Landlord or property manager calls about a tenant's account", BOX],
        ["Z02", "Authorised Representative", "Custom All Parties", "empty", "empty",
         "Person allowed to act for the customer (the agent checks privacy)", BOX],
        ["Z03", "Third-Party Agency", "Custom Account Party", "empty", "empty",
         "Agency the case is handed to (status Z7), for example HRSD (sewer) or JCSA / York County (outside the "
         "service area)", BOX],
        ["Z04", "Contractor / Plumber", "Custom All Parties", "empty", "empty", "Backflow tester, plumber", BOX],
        ["Z05", "New Service Customer", "Custom Account Party", "empty", "empty",
         "**Only if confirmed** (OP-02). Future account holder on ZNSV", BOX],
    ], [0.45, 1.3, 1.15, 0.85, 0.7, 2.05, 0.5])
    wb.para("All custom roles are filled **by hand** for now.", size=8.5)
    wb.box("Rules for party roles", [
        "**Custom All Parties** lets the agent search persons, contacts, accounts and suppliers. Do not use Custom "
        "Organizational Unit Party (own teams) or Custom Partner Party (channel partners, not used at NNWW).",
        "**Relationship Type** and **Source Party** go together: fill both or leave both empty. Source Party = Account "
        "with an empty Relationship Type gives the error \"Relationship role is missing\" (finding T-04).",
        "Standard role **1020 Authorized Party** is for release against a sales contract. It is **not** the person "
        "allowed to act for the customer. Use Z02 \"Authorised Representative\" (finding T-03).",
        "A party role code **cannot be changed** after saving.",
    ], fill="FDF2E9")
    wb.box("Later: fill Z01 and Z02 automatically (not now)", [
        "The test tenant has only two relationship types, and none fits (finding T-02). So Z01 and Z02 are filled by hand.",
        "When NNWW wants automatic fill (open point OP-03): create relationship types, for example \"Is Property "
        "Manager of\" and \"Is Authorised Representative for\", under Business Partners > Relationship Types "
        "[verify path in tenant].",
        "Then set Relationship Type and Source Party = Account (1001) on Z01 and Z02, and switch on **From Business "
        "Partner Relationship** in the party schema (5.2.3).",
        "The relationship must also be stored on the customer's account (data migration or agent maintenance).",
    ])

    wb.h2("5.2.2 Set up the party schema for cases")
    wb.steps([
        (P_PARTYSCH + " [verify in tenant]", "Create the case party schema (or open it if it exists). Enter the "
         "schema ID and the description. It is picked on every case type in 5.4.", "ZP Case parties (ID proposed)"),
        ("Party schema", "Add each party role of table 5.2.3. Keep the order of the table.", "Roles from table 5.2.3"),
        ("Party schema row", "Set the switches **Active**, **Mandatory** and **Unique**.", "Switches from table 5.2.3"),
        ("Party schema row", "Set the **Determination**. Team and Processor: From Business Rules, and switch on "
         "**Enforce consistency with source party**.", "Determination from table 5.2.3"),
        ("Party schema", "Deactivate the standard roles NNWW does not use, where the screen allows it. Write them down.",
         "Deactivated: ________"),
        ("Party schema > copy control [verify in tenant: field name]", "Copy only these roles to the service order. "
         "Do **not** copy Z01 to Z04.", "Account, Contact, Bill-To, Payer, Team"),
        ("Party schema", "Save.", "—"),
    ], check=("Cases (agent view)", "Create a case. The parties offered match table 5.2.3. A team change clears the "
              "processor (test SC-CS-15).", "—"))
    wb.h2("5.2.3 Party schema rows")
    wb.table(["Party role", "Active", "Mandatory", "Unique", "Determination", "✓"], [
        ["Account / Individual Customer", "✓", "✓", "✓", "From the case customer (standard)", BOX],
        ["Contact", "✓", "–", "✓", "Main contact of the account", BOX],
        ["28 Service and Support Team", "✓", "✓", "✓", "From Business Rules (Case Routing to Team) + Enforce "
         "consistency with source party", BOX],
        ["40 Processor", "✓", "–", "✓", "From Business Rules (Case Routing to Employee) + Enforce consistency", BOX],
        ["Z01 Property Manager / Landlord", "✓", "–", "✓", "Manual for now (later From Business Partner Relationship)", BOX],
        ["Z02 Authorised Representative", "✓", "–", "–", "Manual for now (later From Business Partner Relationship)", BOX],
        ["Z03 Third-Party Agency", "✓", "–", "✓", "Manual", BOX],
        ["Z04 Contractor / Plumber", "✓", "–", "–", "Manual", BOX],
        ["Reported By (if offered)", "✓", "–", "✓", "Logon user or manual", BOX],
    ], [2.0, 0.55, 0.75, 0.6, 2.6, 0.5])
    wb.box("Notes on the party schema", [
        "**Mandatory does not block saving.** The error shows, but the case still saves. To block, use validations "
        "or step preconditions.",
        "With automatic fill (later), only the **main** relationship is copied. Add a second authorised representative by hand.",
        "Since September 2026 all case parties copy to the service order. Custom roles without an S/4 value mapping "
        "can fail replication. That is why Z01 to Z04 are not copied.",
    ], fill="FDF2E9")

    wb.h2("5.2.4 Limit party roles per case type")
    wb.steps([
        (P_CLR, "Open the screen. Select the entity Case and the party role field. [verify in tenant: field name]",
         "Case > Party Role"),
        ("Code List Restrictions", "Add one restriction per row of table 5.2.4. The role is then offered only on "
         "those case types.", "Table 5.2.4"),
        ("Code List Restrictions", "Save. Activate if the screen asks.", "—"),
    ], check=("Cases (agent view)", "Create a ZBIL case. Z03 and Z04 are not offered (test SC-CS-16).", "—"))
    wb.table(["Party role", "Offered only on case types", "✓"], [
        ["Z03 Third-Party Agency", "ZTPJ, ZCMP, ZWQL", BOX],
        ["Z04 Contractor / Plumber", "ZBKF, ZNSV, ZFLD", BOX],
        ["Z05 New Service Customer", "ZNSV (only if Z05 is created)", BOX],
        ["Z01, Z02", "All case types (no restriction)", "—"],
    ], [2.2, 4.3, 0.5])
    wb.ref("CG-04 5.0.0O / 5.0.0OA (party roles and party schema). Tenant walkthrough 22 December 2026 (Party Roles "
           "screen). Party Schema and Code List Restrictions paths [verify in tenant].")

    wb.h2("5.3 Case type to catalog, status schema and party schema")
    wb.table(["Case type", "Catalog to select", "Status schema", "Party schema", "Features ON", "Note", "✓"], [
        ["ZBIL", "NNWW_BP", "ZA", "ZP", "—", "", BOX],
        ["ZHBL", "NNWW_BP", "ZF", "ZP", "—", "May become a category under ZBIL (SC-D16)", BOX],
        ["ZADJ", "NNWW_BP", "ZA", "ZP", "—", "Build this one **first** (try-out of the catalog field)", BOX],
        ["ZPAY", "NNWW_BP", "ZA", "ZP", "—", "", BOX],
        ["ZCOL", "NNWW_BP", "ZA", "ZP", "—", "", BOX],
        ["ZTPJ", "NNWW_BP", "ZR", "ZP", "—", "ZR because only ZR has Z7. May become a category (SC-D16)", BOX],
        ["ZBPM", "NNWW_BP", "ZA", "ZP", "—", "", BOX],
        ["ZMOV", "NNWW_CA", "ZA", "ZP", "—", "", BOX],
        ["ZACC", "NNWW_CA", "ZA", "ZP", "—", "", BOX],
        ["ZMTR", "NNWW_MF", "ZF", "ZP", "—", "", BOX],
        ["ZFLD", "NNWW_MF", "ZF", "ZP", "—", "", BOX],
        ["ZNSV", "NNWW_MF", "ZF", "ZP", "—", "", BOX],
        ["ZINC", "NNWW_MF", "ZF", "ZP", "Case Hierarchy", "Parent and child cases for a main break", BOX],
        ["ZWQL", "NNWW_RG", "ZR", "ZP", "Forms", "Water quality form", BOX],
        ["ZBKF", "NNWW_RG", "ZR", "ZP", "—", "", BOX],
        ["ZCMP", "NNWW_RG (main) + NNWW_CA (additional)", "ZR", "ZP", "—",
         "Only if the screen allows a second catalog. If it allows only one: link ZCMP to **NNWW_CA** (NNWW_RG has no "
         "complaint categories) and record the result under SC-D03 [verify in tenant]", BOX],
    ], [0.6, 1.3, 0.6, 0.6, 0.85, 2.55, 0.5])
    wb.para("ZP = the case party schema of 5.2.2 (ID proposed). Features ON: Task Management may be switched on where "
            "the case design needs tasks. All other features stay off.", size=8.5)

    wb.h2("5.4 Set the catalog and status schema on each case type")
    wb.para("The rows follow the case type screen of the test tenant. "
            "Screen-by-screen values for every case type: NNWW_SCv2_Case_Type_Build_Sheets_v1.0")
    wb.steps([
        ("—", "Check: all four case catalogs are **Active** (step 3 or 4), the three status schemas are saved "
              "(5.1) and the party schema ZP is saved (5.2). Only catalogs set up for **Case** are offered. NNWW_CR is not offered.", "—"),
        (P_CASETYPES, "Open the list. Select **INQY** (or another active template). Select **Copy to New Case Type** "
                      "[verify in tenant: action name]. The new case type opens as **Case Template <ID>**.",
         "Template INQY \"Sample Case Type for Invoice Inquiry\" (ACTIVE)"),
        ("Case Template > header", "Enter **Name** (the ID), **Description** and **Version Description**. Choose the "
         "business units if asked.", "Z code from table 5.3 (up to 4 characters)"),
        ("Case Template > header > Self-Service", "Set the toggle. Yes only for case types offered on the customer "
         "portal (open point OP-04).", "No"),
        ("General > General Settings", "Pick **Status Schema**, **Party Schema** and **Catalog**. Keep **Number "
         "Range**. Leave **Resolution Catalog** empty until it is decided (OP-05).",
         "Status Schema and Catalog from table 5.3; Number Range cxmcase; Party Schema ZP; Resolution Catalog empty"),
        ("General > General Settings", "ZCMP only: try to add NNWW_CA as a second catalog. Write what you see. If only "
         "one catalog is allowed, use NNWW_CA and record it under SC-D03.", "Result: ________"),
        ("General > Features Settings", "Switch on only the features in table 5.3. Leave the others off.",
         "ZINC: Case Hierarchy ON; ZWQL: Forms ON (water quality form); Task Management as needed"),
        ("Case Flow", "Delete the sample supplier and invoice steps of INQY. Build the phases and steps from the case "
         "design (for example ZWQL: intake, hand-off, resolution). Mark a step mandatory (*) only where needed.",
         "Phases and steps from the case design"),
        ("Relationship Settings > Copy Settings", "ZINC only: set **Sub Case Creation** and **Copy Case**. Child cases "
         "keep the caller as customer. [verify in tenant: values offered]", "ZINC; others: leave as copied"),
        ("Translation", "Add translations only if needed (SC-D15).", "—"),
        ("Case Template", "Save. Select **Activate**. (Close keeps it as a draft.)", "—"),
        ("Cases (agent view)", "Test: create a case of the new type. **Category** shows only its catalog. The status "
                               "list matches its schema. The parties offered match the party schema.", "—"),
        ("—", "Do ZADJ → NNWW_BP first. When it works, repeat rows 2 to 12 for every case type in table 5.3. "
              "Tick table 5.3.", "16 case types"),
    ], check=("Cases (agent view)", "Create one case per catalog (ZADJ, ZMOV, ZFLD, ZWQL). Category shows only that "
              "catalog's categories.", "—"))
    wb.seen([
        "Opening a case type shows **Case Template <ID>**. Header: **Name** (ID), **Description**, **Version "
        "Description**, **Version Status** (ACTIVE / DRAFT) and a **Self-Service** toggle.",
        "Tabs **General**, **Case Flow**, **Relationship Settings** and **Translation**.",
        "General > **General Settings**: Status Schema, Number Range, Party Schema, Catalog, Resolution Catalog. "
        "INQY has Status Schema Default, Number Range cxmcase, and Party Schema, Catalog and Resolution Catalog empty.",
        "General > **Features Settings** toggles: Case Hierarchy, Task Management, Forms, Business Documents, "
        "Business Information Extraction, Complaint Item (more may follow).",
        "Case Flow: **Phases (n)** with steps; * marks a mandatory step. INQY has 3 phases (Information Gathering, "
        "Review Request, Resolution) with supplier and invoice sample steps, a Case Complete Notification and Send Survey.",
        "Relationship Settings > **Copy Settings**: Sub Case Creation and Copy Case (select fields).",
    ])
    wb.box("Existing active case types", [
        "A case type that is already **Active** without a catalog cannot get one: \"You cannot add a catalog later\". "
        "INQY is active with an empty Catalog, so copy it (Copy to New Case Type) and set the catalog in the new draft "
        "(finding T-08). Treat the status schema and the party schema the same way: pick them in the draft.",
        "**Number range cxmcase** is the standard case number range. Keep it unless the number range decision says "
        "otherwise (finding T-09).",
    ], fill="FDF2E9")
    wb.ref("SG Nov p.474-475 §21.1.1 (copy, step 12, activate); p.489-490 §21.3.2.1. Tenant walkthrough 22 December 2026 "
           "(Case Template INQY).")

    # ---------------------------------------------------- 5.5 service levels
    wb.h2("5.5 Service levels")
    wb.para("Create the six NNWW service levels before the determination table (5.6). The targets in table 5.5.1 "
            "are **TEST values**. The design document has no agreed numbers. Replace them when NNWW agrees the targets.")
    wb.steps([
        (P_SL, "Look at the list **Service levels (n)**. Leave the existing inactive service levels alone.",
         "Existing: New, Standard SLA, SLA_STUDENT_0009 (INACTIVE)"),
        (P_SL + " > Operating Hours", "Check that a working day calendar exists. If the list is empty, create one "
         "first (calendar screen path [verify in tenant]).",
         "Business calendar Mon–Fri with NNWW holidays; a 24×7 calendar (all 7 days, 12 AM–12 AM) for SL-URG"),
        (P_SL, "Select **+**. Enter the **Service Level Name**. There is no separate ID field: put the ID in the name.",
         "For example \"SL-STD Standard\" (table 5.5.1)"),
        ("Service level detail", "Set **Object**.", "Case"),
        ("Targets table > +", "Add one row per milestone. Enter Milestone, Based on, Duration and Additional Hours.",
         "Milestones from table 5.5.1 (technical names, table 5.5.2)"),
        ("Targets row > Based on", "Pick the case created / reported date. Use the **same** value in every row and "
         "every service level. If the list shows other names, write them down. [verify in tenant]", "Value seen: ________"),
        ("Targets row > Duration", "Enter the target. Days count working days of the calendar. Hours count only "
         "operating hours.", "TEST value from table 5.5.1"),
        ("Targets row > Additional Hours", "Leave empty or enter 0.", "0"),
        ("Operating Hours", "Select the Working Day Calendar and the Time Zone.", f"Mon–Fri business calendar (SL-URG: 24×7); {TZ}"),
        ("Working Configuration", "Enter one line per weekday. Monday to Friday From – To. Leave Saturday and Sunday "
         "empty. Use + only for a second time range on a day.", "08:00 – 17:00 **TEST** [confirm NNWW office hours]"),
        ("Service level detail", "Save. Then **Activate** (status INACTIVE until activated).", "—"),
        ("—", "Repeat rows 3 to 11 for each row of table 5.5.1.", "6 service levels"),
    ], check=(P_SL, "Six NNWW service levels are active. The tenant's own inactive service levels are unchanged.", "—"))
    wb.ref("SG Nov p.480 §21.1.6 (service levels, milestones); p.480-481 (24×7, days versus hours). Tenant walkthrough "
           "22 December 2026.")
    wb.seen([
        "Left list **Service levels (n)** with a + icon. Detail: **Service Level Name** (no separate ID field), "
        "**Status** (INACTIVE until activated), **Object** (Case).",
        "**Targets** table with + and delete icons. Columns **Milestone**, **Based on**, **Duration**, **Additional Hours**.",
        "**Operating Hours**: Working Day Calendar, Time Zone. **Working Configuration**: one line per weekday "
        "(Monday …) with From – To and + for a second time range. Buttons Save and Cancel.",
        "Milestone values are technical names: completionDueOn, initialReviewDueOn, resolutionDueOn, responseDueOn.",
    ])
    wb.box("SAP rules for service levels", [
        "One service level cannot vary by priority. Create a separate service level instead. That is why SL-STD-H exists.",
        "24×7: use a calendar with all 7 days and 12 AM – 12 AM, or leave the operating hours empty.",
        "Days versus hours. Example: operating hours Mon–Fri 8:00–18:00, case reported Wednesday 15:00. "
        "2 days = Friday 15:00. 48 hours = next Wednesday 13:00.",
        "Use days for business targets. Use hours only for short targets.",
    ])
    wb.h2("5.5.1 NNWW service levels (TEST values)")
    wb.table(["Service Level Name", "responseDueOn", "resolutionDueOn", "completionDueOn", "Operating hours", "✓"],
             [[n, r, s, c, o, BOX] for n, r, s, c, o in SLS], [1.55, 1.05, 1.35, 1.15, 1.4, 0.5])
    wb.para("All durations are **TEST** values. initialReviewDueOn is optional (for example 4 hours for SL-REG if "
            f"supervisors must review). Time zone for all: {TZ}.", size=8.5)
    wb.h2("5.5.2 Milestones (technical name in the tenant)")
    wb.table(["Milestone in the tenant", "Name in SG Nov p.480", "Used in NNWW"], [
        ["responseDueOn", "Due Date for Response", "All six"],
        ["initialReviewDueOn", "Due Date for Initial Review", "Optional (SL-REG)"],
        ["resolutionDueOn", "Due Date for Resolution", "All six"],
        ["completionDueOn", "Due Date for Completion", "All six"],
    ], [2.0, 2.6, 2.4])

    # ---------------------------------------------------- 5.6 determination
    wb.h2("5.6 Service level determination")
    wb.para("The table is already **ACTIVE** in the test tenant. It has one row: Sequence 1 with * in every column "
            "(a catch-all). Other people may use this shared test tenant. So keep a baseline first and tell them "
            "before you activate.")
    wb.steps([
        (P_SLD, "Before any change, keep a baseline. Select **View Versions** or **Save Active Version**, or export "
                "the table with **⋯** (more).", "Baseline version / file: ________"),
        ("—", "Tell the other users of the test tenant that you will change and activate the table.", "Told: ________"),
        (P_SLD + " > Adapt Columns", "Add **Category Level 2**. Keep Case Type, Priority Code and Source Code. "
                "Leave **Category Level 1** as *. The Category column is offered (finding T-05).",
         "Sequence, Case Type, Priority Code, Source Code, Category Level 1, Category Level 2; result Service Level"),
        (P_SLD, "Select **+**. A row with * in every column appears. Click a * to enter a value. Fields in one row "
                "are combined with AND.", "One row of table 5.7"),
        ("Rules table row", "Enter **Category Level 2** only in Seq 1, 3, 5 and 6. Keep **Source Code** (the channel) "
                "as * in every row.", "MF_INC_PLANNED, RG_WQL_ILLNESS, BP_COL_RECON, RG_WQL_FLOW"),
        ("Rules table row", "Scroll right. Set **Service Level**. Select **✓** to save the row. One row at a time.",
         "Service level of table 5.7"),
        (P_SLD, "Order the rows with **⇅** as in table 5.7. Rows are read top to bottom; the **first match wins**. "
                "Move the existing catch-all row to the **last** place and set its result to SL-STD.",
         "Seq 18: * in every column, SL-STD"),
        (P_SLD, "Select **Save**. Then select **Activate**.", "Status ACTIVE"),
    ], check=("Cases (agent view)", "Run the tests in table 5.7.1.", "—"))
    wb.box("Faster option: Import from Excel", [
        "First export the table with **⋯** (more). This gives the exact column layout.",
        "Fill the 18 rows of table 5.7 in the file. Then select **Import from Excel**.",
        "Check the row order and the catch-all row (last) after the import. Then Save and Activate.",
    ])
    wb.seen([
        "Header **Rules : Service Level Determination** with status **ACTIVE**, **Changed On** date and the user "
        "who changed it. Buttons **Activate**, **Save Active Version**, **View Versions**.",
        "Table **Rules (n)** with **+** (add row), refresh, **Show Description** toggle, **Import from Excel**, "
        "**Adapt Columns**, filter and **⋯** (more, for example export).",
        "Default columns: **Sequence**, **Case Type**, **Priority Code**, **Source Code**, **Category Level 1** / "
        "**Category Level 1 Display…**, **Action** (delete, ⇅ sort / move, ⋯). The result column **Service Level** "
        "is to the right: scroll.",
        "The tenant already had one active row: Sequence 1 with * in every column (a catch-all).",
    ])
    wb.box("Checks for the determination table", [
        "Case types and service levels must exist and be **active** to appear in the value help (steps 5.3 to 5.5).",
        "Priorities are only **Immediate**, **Urgent**, **Normal** and **Low**.",
        "Changes apply to cases created or recalculated **after** the change.",
        "The table is not transported by change project. Export it and import it as a file (step 11).",
        "Why the order matters: specific rows come before general rows (Seq 1 before Seq 2; Seq 6 before Seq 7). "
        "The catch-all row is always last.",
    ])
    wb.h2("5.7 Service level rows (in this order)")
    wb.table(["Seq", "Case Type", "Priority Code", "Source Code", "Cat. L1", "Cat. L2", "Service Level", "✓"],
             [[q, c, p, sc, l1, l2, r, BOX] for q, c, p, sc, l1, l2, r in SLD],
             [0.45, 0.75, 0.95, 0.8, 0.6, 1.5, 1.45, 0.45])
    wb.para("18 rows in the tenant for the 12 design rules. Rule 1 = Seq 1; rule 2 = Seq 2; rule 3 = Seq 3; "
            "rule 3a = Seq 4; rule 4 = Seq 5; rule 4a = Seq 6; rule 5 = Seq 7 to 9 (one row per case type); "
            "rule 6 = Seq 10; rule 7 = Seq 11 to 13; rule 8 = Seq 14 to 16; rule 9 = Seq 17; rule 10 = Seq 18 "
            "(the existing catch-all row, last). Cat. L1 = Category Level 1; Cat. L2 = Category Level 2.",
            size=8.5)
    wb.ref("SG Nov p.481-482 §21.1.7 (determination). Rules: design document 6.3 (CG-04 T5); priority column from the "
           "tenant walkthrough 22 December 2026; columns and existing row from the tenant screen (finding T-05).")
    wb.h2("5.7.1 Determination tests")
    wb.table(["Test", "Create a case with", "Expected service level", "Pass / Fail", "Date / By"], [
        ["SL-T1", "ZINC + MF_INC_PLANNED", "SL-STD (Seq 1)", "", ""],
        ["SL-T2", "ZINC + another category (for example MF_INC_MAIN)", "SL-URG (Seq 2)", "", ""],
        ["SL-T3", "ZADJ (any category)", "SL-FIN (Seq 10)", "", ""],
        ["SL-T4", "ZWQL + RG_WQL_ILLNESS", "SL-URG (Seq 3)", "", ""],
    ], [0.6, 2.6, 1.8, 0.9, 1.1])

    wb.h2("5.8 Case routing to team")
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
        (P_CATDEF, "Open NNWW_CR. Check that **Phone Call** is ticked in Used With.", "NNWW_CR: Phone Call ticked"),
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
    wb.para("Until SC-D09 is decided there is **nothing to configure in the catalogs** for letters. NNWW categorizes "
            "the **case** that the letter belongs to. The SAP guide lists catalogs only on Case, Phone, Chat and Email "
            "(SG Nov p.899). But the test tenant offers **Letter Interaction** in Used With (tenant finding T-01). "
            "So letters may be able to carry a contact reason directly. SC-D09 decides this.")
    wb.steps([
        (P_CATDEF, "Open NNWW_CR and look at **Used With**. Write down whether Letter Interaction is offered "
                   "(seen on 22 December 2026: offered). Do **not** tick it until SC-D09 is decided.", "Result: ________"),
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
        (P_CATDEF, "Only if SC-D09 decides that letters carry a contact reason: tick **Letter Interaction** on NNWW_CR. "
                   "Check first whether Used With can still change on an active catalog. [verify in tenant]", "—"),
    ], check=("Case", "Letter interaction is linked to the case. The case has the category (and the letter has the "
              "contact reason, if row 5 was done).", "—"))
    wb.para("Do not add the outbound letter mashup. SAP Document Presentment by OpenText is not used at NNWW.", size=8.5)
    wb.ref("SG Nov p.402 §19.1.10; p.406-407 §19.3.7; p.899 (object types). Tenant finding T-01 (22 December 2026).")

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
        ("SC-CS-03", "Create a ZINC case with MF_INC_PLANNED.", "SL-STD (Seq 1 before Seq 2)."),
        ("SC-CS-04", "Create a ZWQL case with RG_WQL_ILLNESS.", "SL-URG; WQ code = ZW4."),
        ("SC-CS-05", "Save a case with no category as Z_CSR (after step 9).", "Save is blocked."),
        ("SC-CS-06", "Look at ZTEST_A_1 (deactivated in 1.1 row 4). Try to activate it again. Create a new ZT01 case.",
         "Not selectable. Cannot be activated again. Write what the old ZT01 case shows."),
        ("SC-CS-07", "Import the same catalog files in TEST. Transport case type ZADJ by change project.",
         "Case type in TEST finds NNWW_BP by display ID."),
        ("SC-CS-08", "Create a ZCMP case. Check the catalogs offered.", "RG and CA categories if a second catalog works; else CA categories only (SC-D03)."),
        ("SC-CS-09", "Create a ZINC case with MF_INC_MAIN.", "SL-URG (Seq 2). See also table 5.7.1."),
        ("SC-CS-10", "Open a new case of each service level. Check the due dates.", "Dates follow table 5.5.1 (TEST values) and Eastern Time."),
        ("SC-CS-11", "Create a ZWQL case. Open the status list.", "Z6 Regulatory Review is offered (schema ZR)."),
        ("SC-CS-12", "Create a ZBIL case. Open the status list.", "Z6 is **not** offered (schema ZA)."),
        ("SC-CS-13", "Set a ZTPJ case to Z7, then to 04. Watch the service level due dates.",
         "Write whether Z7 and 04 pause the service level clock [verify in tenant]."),
        ("SC-CS-14", "Create a case for a tenant whose account has a property manager. Open the parties. Add Z01.",
         "Z01 can be added. It is filled automatically only after relationship types exist (OP-03)."),
        ("SC-CS-15", "On a case with a processor, change the team.", "The processor is cleared."),
        ("SC-CS-16", "Create a ZBIL case. Open the party role list.", "Z03 and Z04 are **not** offered (5.2.4)."),
        ("SC-CS-17", "Add a second Z01 to a case. Save.", "Unique error is shown. The case still saves (write what you see)."),
        ("SC-CS-18", "Create a ZBIL case. Open the status list.", "Z7 is **not** offered (schema ZA). Z3 is offered."),
        ("SC-CS-19", "Create a ZHBL case and a ZTPJ case. Open the status lists.",
         "ZHBL: Z2 and Z5 are offered (schema ZF). ZTPJ: Z7 is offered (schema ZR)."),
        ("SC-CS-20", "Set a case to 05, then to 06 Closed. Try to set it to 02.", "02 In Process is not possible."),
        ("SC-CS-21", "Open each Z case type. Look at General > Party Schema.", "ZP is set on every Z case type."),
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
        ("SC-LT-01", "In Catalog Definition, open Used With for NNWW_CR.", "Letter Interaction is offered but **not** ticked (finding T-01, until SC-D09)."),
        ("SC-IP-01", "Create an in-person (walk-in) interaction. Open Category.", "Only NNWW_CR reasons show [verify in tenant]."),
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
        ["Service level determination, case routing to team", "Not transported. Export and import as a file (export to Excel / TSV). "
         "Re-create routing tables with the same display ID.", BOX],
        ["Service levels", "Not transported. Re-create in each tenant.", BOX],
        ["Status dictionary and status schemas", "Change project scope [verify in tenant]. If not, repeat step 5.1 "
         "by hand **before** the case types are transported. Use the same codes.", BOX],
        ["Party roles, party schema, code list restrictions", "Party schema by change project needs an SAP ticket. "
         "If there is none, re-enter step 5.2 by hand in each tenant, with tables 5.2.1 to 5.2.4 as the checklist, "
         "**before** the case types are transported. Use the same codes. Code list restrictions: change project "
         "scope [verify in tenant].", BOX],
        ["Call results, widget settings, dynamic properties, extension fields", "Change project scope [verify in tenant]. "
         "If not, repeat steps 6, 7 and 9 by hand.", BOX],
        ["Organizational units", "Must have the same IDs in source and target before the case type initial load.", BOX],
        ["Stories and reports", "Rebuilt in each tenant.", BOX],
    ], [2.1, 4.4, 0.5])
    wb.steps([
        (P_IMPORT, "Import the catalog files in the target tenant (step 4, simulation first). Activate.", "Same files as the test tenant"),
        (P_CATDEF, "Compare the Catalog Display IDs with the test tenant.", "NNWW_BP, NNWW_CA, NNWW_MF, NNWW_RG, NNWW_CR"),
        (P_SL, "Create the service levels as in 5.5 (with the agreed values, not the TEST values).", "SL-STD, SL-URG, SL-REG, SL-FIN, SL-FLD, SL-STD-H"),
        ("Change project", "Run the initial load for the case service first, then for case type. "
                           "Note: drafts of case types in the target are replaced.", "—"),
        (P_SLD + " / Case Routing to Team", "Import the TSV exports from the test tenant. Activate.", "TSV files"),
        ("—", "Repeat steps 6, 7 (if chat) and 9 where they are not in the change project.", "—"),
    ], check=("Target tenant", "Run tests SC-CS-02, SC-CS-07, SC-PI-02, SC-PC-01 in the target tenant.", "—"))
    wb.ref("SG Nov p.1062 §56.5.7 (catalog display IDs, decision tables, service levels, initial load order).")

    # ============================================================ 12
    wb.h1("12. Open points and tenant findings")
    wb.para("These decisions do not block the build in the test tenant. They must be closed before PRD. "
            "SC-D01, D02, D03, D07, D09, D10, D11, D14 and D16 are in 0.3.")
    wb.table(["ID", "Open point", "Affects"], [
        ["SC-D04", "Water quality extras (RG_WQL_CLOUDY, RG_WQL_PARTICLE WQ codes) and the low-pressure boundary", "Step 3.4, 5.7"],
        ["SC-D05", "Complaint categories: 3 or 9 (plus CA_CMP_OTH)", "Step 3.2"],
        ["SC-D06", "Claim, bill correction and budget billing: category or new case type", "Steps 3, 5"],
        ["SC-D08", "Does the interaction category copy into a case created from Linked Items?", "Steps 6, 7"],
        ["SC-D12", "Call Result versus ZIL_OUTCOME and the callback date", "Step 6.1"],
        ["SC-D13", "SC-I08 automatic interaction (measure 4 weeks first)", "—"],
        ["SC-D15", "Spanish translation", "Steps 2, 3, 4"],
        ["SC-D17", "Restricted visibility of sensitive categories (illness, regulator-referred)", "Step 3"],
        ["SC-D18", "Mapping of CRM history to the new IDs", "Migration"],
        ["SST-12", "Status Z3 Pending Approval: keep it (set by autoflow from the approval status, for work lists "
                   "and reporting) or drop it and use the approval status only", "Step 5.1"],
        ["OP-01", "Service level targets: replace the TEST values of table 5.5.1 and the office hours 08:00-17:00 "
                   "with agreed NNWW values", "Step 5.5"],
        ["OP-02", "Party role Z05 New Service Customer (future account holder on ZNSV): confirm or drop", "Step 5.2"],
        ["OP-03", "Automatic fill of Z01 / Z02: create relationship types and store the relationships on the "
                  "accounts (data migration or agent maintenance)", "Step 5.2, migration"],
        ["OP-04", "Self-Service toggle: which case types are offered on the customer portal (Avertra MiPortal). "
                  "Default No", "Step 5.4"],
        ["OP-05", "Resolution Catalog (proposal): put the resolution codes R1–R8 from the case design in a separate "
                  "resolution catalog and pick it on the case types [verify in tenant how to create it: Catalog "
                  "Definition, entity offered for resolution]", "Steps 3, 5.4"],
        ["DOC-01", "Update the design document v1.0: MF_NSV_HYDRANT is hydrant meter rental; add the MF_NSV_SDF, "
                   "MF_NSV_ADJ and MF_NSV_SPDE names from BPD-10 v0.3", "Step 3.3"],
    ], [0.8, 4.7, 1.5])
    wb.h2("12.1 Tenant findings")
    wb.table(["ID", "Date", "Finding", "Action until decided", "Affects"], [
        ["T-01", "22 December 2026", "The catalog entity list (Used With) in the test tenant offers **Letter Interaction** "
         "and **In-Person Interaction**. SG Nov p.899 lists only Case 2886, Phone 86, Chat 1976 and Email 39 as object "
         "types. So letters may be able to carry a contact reason directly.",
         "NNWW_CR Used With = Phone Call, Chat, E-mail and In-Person Interaction (walk-ins, BPD-09). Letter Interaction "
         "**not** ticked. Case **not** ticked. Bring the finding to SC-D09.", "SC-D09; steps 2, 4.1, 8"],
        ["T-02", "22 December 2026", "Only two relationship types exist in the test tenant: \"Belongs to contact team\" and \"Belongs to Marriage Partnership\". None fits property manager or authorised representative.",
         "Fill Z01 and Z02 by hand until new relationship types exist (OP-03).", "Step 5.2"],
        ["T-03", "22 December 2026", "Standard role 1020 \"Authorized Party\" has category \"Contract Release Authorized Party\" (release against a sales contract). It is **not** a person allowed to act for the customer.",
         "Create Z02 named \"Authorised Representative\" so agents do not confuse it with 1020.", "Step 5.2"],
        ["T-04", "22 December 2026", "Error \"Relationship role is missing\" when Source Party is set without a "
         "Relationship Type.", "Fill both fields or leave both empty.", "Step 5.2"],
        ["T-05", "22 December 2026", "Service Level Determination: **Adapt Columns** offers the **Category** column "
         "(Category Level 1 by default; Category Level 2 can be added). The table was already active with one "
         "catch-all row (Sequence 1, * in every column).",
         "**Closed.** Rules 1, 3, 4 and 4a can be built with Category Level 2. Move the catch-all row last "
         "(SL-STD).", "Steps 5.6, 5.7"],
        ["T-06", "22 December 2026", "The case type General tab has a **Party Schema** field. The party schema is "
         "picked per case type, not one for all cases.",
         "Create one case party schema ZP (ID proposed) and pick it on all case types. Code List Restrictions still "
         "limit Z03 / Z04 / Z05.", "Steps 5.2, 5.4"],
        ["T-07", "22 December 2026", "The case type has a **Resolution Catalog** field.",
         "Leave it empty. Proposal: resolution codes R1–R8 as a resolution catalog (OP-05).", "Step 5.4"],
        ["T-08", "22 December 2026", "Template INQY \"Sample Case Type for Invoice Inquiry\" is ACTIVE with an empty "
         "Catalog. A catalog cannot be added to an active case type.",
         "Copy to a new case type and set the catalog in the draft.", "Step 5.4"],
        ["T-09", "22 December 2026", "INQY uses Number Range **cxmcase**, the standard case number range.",
         "Keep cxmcase unless the number range decision says otherwise.", "Step 5.4"],
    ], [0.5, 0.9, 2.5, 2.3, 0.8])
    wb.para("Add new findings here with the date and the screen where you saw them.", size=8.5)
    wb.h2("Notes from the build")
    for _ in range(6):
        p = doc.add_paragraph("_" * 95); p.paragraph_format.space_after = Pt(8)

    # ============================================================ appendix
    wb.h1("Appendix A. Quick reference of settings paths")
    wb.table(["Setting", "Path", "Step", "Ref (SG Nov)"], [
        ["Business roles", P_ROLES + " > Business Roles (drop-down)", "1, 5.2, 6, 7", "p.274"],
        ["Catalog Definition", P_CATDEF, "2, 3, 6, 7, 8", "p.496"],
        ["Data Import and Export", P_IMPORT, "4, 11", "p.811, p.814"],
        ["Status Dictionary", P_STATDICT, "5.1", "[verify in tenant]"],
        ["Status Schema", P_STATSCH, "5.1", "[verify in tenant]"],
        ["Party Roles", P_PARTYROLES, "0.1, 5.2", "[verify in tenant]"],
        ["Party Schema", P_PARTYSCH, "5.2, 5.4", "[verify in tenant]"],
        ["Code List Restrictions", P_CLR, "5.2", "[verify in tenant]"],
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
