# -*- coding: utf-8 -*-
"""Word document: Service Catalog Configuration Workbook (Utility Client template, SAP Service Cloud V2).
A screen-by-screen checklist for the administrator in the SCv2 test tenant.
Client-neutral template for any utility (water, electricity or gas). Values marked Example come from a
reference utility implementation and must be confirmed or replaced with the client.
Companion design document: Utility_Client_SCv2_Service_Catalog_Scope_and_Configuration_v1.0.
Screen paths are checked against the Solution Guide for SAP Service Cloud Version 2, November 2026 edition.
Self-contained: the house style (green headings, black body, Segoe UI) is copied below, so this builder
does not import any client-specific module.
v1.1 (22 December 2026): adds the results of the tenant walkthrough (screens as seen in the test tenant,
catalog header values, category descriptions, build tips, case type and service level screen steps,
six service levels with test values, determination table with tests, tenant finding TF-01).
Status addendum (22 December 2026): new step 5.1 case status dictionary Z1-Z8 and status schemas ZA / ZF / ZR;
later sub-steps of step 5 renumbered (5.1-5.5 became 5.2-5.6).
Party addendum (22 December 2026): new step 5.2 party roles Z01-Z05, party schema for cases and code list
restrictions; later sub-steps of step 5 renumbered again (5.2-5.6 became 5.3-5.7); tests SC-CS-13 to SC-CS-16;
tenant findings TF-02 to TF-04.
Determination addendum (22 December 2026): step 5.6 service level determination updated from the tenant screen
(Category column confirmed, tenant finding TF-05; table 5.6.1 shows the 18 tenant rows).
Case type addendum (22 December 2026): status schemas corrected (ZHBL -> ZF, ZTPJ -> ZR, Z7 only in ZR, Z3 also
in ZR); status-flow examples (5.1.3); case type screen from the tenant (5.4); party schema chosen per case type
(5.2); tests SC-CS-17 to SC-CS-19; tenant findings TF-06 to TF-09.
Usage: python tools/build_utility_client_service_catalog_workbook_v1_1.py
"""
import os
import re
import sys
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs",
                   "Utility_Client_SCv2_Service_Catalog_Configuration_Workbook_v1.1.docx")
VERSION = "1.1"
DATE = "22 December 2026"
DESIGN = "Utility_Client_SCv2_Service_Catalog_Scope_and_Configuration_v1.0"
BOX = "\u2610"     # unticked box for the Done column
W = 7.0              # usable portrait width in inches
STEP_W = [0.3, 1.6, 2.35, 1.75, 1.0]
STEP_H = ["#", "Where (screen path)", "What to do", "Value to enter", "Done ✓ / Date / By"]
INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`)")
WX = "Water example"  # label for water-specific rows

# ---------------------------------------------------------------- house style (copy of the shared BrandedDoc)
GREEN_DARK = RGBColor(0x0F, 0x51, 0x32)
GREEN = RGBColor(0x1B, 0x8A, 0x4C)
BLACK = RGBColor(0, 0, 0)
HDR_FILL, ALT_FILL, FONT = "0F5132", "EEF6F0", "Segoe UI"
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"  # author logo


class BrandedDoc:
    def __init__(self, header_text, footer_text):
        self.doc = doc = Document()
        sec = doc.sections[0]
        sec.page_width, sec.page_height = Inches(8.5), Inches(11)
        for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(sec, m, Inches(0.75))
        st = doc.styles["Normal"]
        st.font.name = FONT; st.font.size = Pt(10); st.font.color.rgb = BLACK
        st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        st.paragraph_format.space_after = Pt(6)
        for lvl, size, color in ((1, 15, GREEN_DARK), (2, 12, GREEN), (3, 10.5, GREEN)):
            h = doc.styles[f"Heading {lvl}"]
            h.font.name = FONT; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color
            rf = h.element.rPr.find(qn("w:rFonts"))
            if rf is None:
                rf = OxmlElement("w:rFonts"); h.element.rPr.append(rf)
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rf.set(qn(a), FONT)
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
                if rf.get(qn(a)) is not None:
                    del rf.attrib[qn(a)]
            h.paragraph_format.space_before = Pt(14 if lvl == 1 else 10)
            h.paragraph_format.space_after = Pt(6)
        self._pb = False
        hp = sec.header.paragraphs[0]
        hp.text = header_text; hp.runs[0].font.size = Pt(8); self.rule(hp, size=6)
        fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.add_run(footer_text + "  |  Page ").font.size = Pt(8)
        for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
            run = fp.add_run(); run.font.size = Pt(8)
            if tag:
                e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tag)
            else:
                e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
            run._r.append(e)

    @staticmethod
    def shade(cell, fill):
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
        cell._tc.get_or_add_tcPr().append(shd)

    @staticmethod
    def rule(p, color="1B8A4C", size=8):
        bdr = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
        b.set(qn("w:val"), "single"); b.set(qn("w:sz"), str(size)); b.set(qn("w:space"), "1"); b.set(qn("w:color"), color)
        bdr.append(b); p._p.get_or_add_pPr().append(bdr)

    def h(self, text, level=1):
        p = self.doc.add_heading(text, level)
        if self._pb:
            p.paragraph_format.page_break_before = True
            self._pb = False
        return p

    def title(self, title, subtitle, line):
        if os.path.exists(LOGO):
            self.doc.add_picture(LOGO, width=Inches(2.2))
        r = self.doc.add_paragraph().add_run(title); r.bold = True; r.font.size = Pt(20); r.font.color.rgb = GREEN_DARK
        r = self.doc.add_paragraph().add_run(subtitle); r.font.size = Pt(12); r.font.color.rgb = GREEN
        s = self.doc.add_paragraph(); s.add_run(line).font.size = Pt(10.5); self.rule(s)

    def table(self, headers, rows, widths, size=8):
        t = self.doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
        for i, hd in enumerate(headers):
            c = t.rows[0].cells[i]; self.shade(c, HDR_FILL)
            r = c.paragraphs[0].add_run(hd); r.bold = True; r.font.size = Pt(size); r.font.color.rgb = RGBColor(255, 255, 255)
        th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); t.rows[0]._tr.get_or_add_trPr().append(th)
        for ri, row in enumerate(rows):
            cells = t.add_row().cells
            for i, v in enumerate(row):
                r = cells[i].paragraphs[0].add_run("" if v is None else str(v)); r.font.size = Pt(size)
                if ri % 2 == 1:
                    self.shade(cells[i], ALT_FILL)
        for i, w in enumerate(widths):
            t.columns[i].width = Inches(w)
        for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 1440)))
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Inches(w)
                row.cells[i].paragraphs[0].paragraph_format.space_after = Pt(0)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    def save(self, path):
        cp = self.doc.core_properties
        cp.author = "Nammiai"; cp.last_modified_by = "Nammiai"
        cp.title = "Utility Client SCv2 Service Catalog Configuration Workbook"
        cp.comments = "Client-neutral template"
        for z in self.doc.settings.element.findall(qn("w:" + "zo" + "om")):  # drop the view-scale setting
            z.getparent().remove(z)
        self.doc.save(path)


# ---------------------------------------------------------------- screen paths (SG Nov wording)
P_ROLES = "User Menu > System Settings > All Settings > Users and Control > Roles"
P_CATDEF = "User Menu > System Settings > All Settings > Service Catalogs > Catalog Definition"
P_IMPORT = "User Menu > System Settings > All Settings > Data Import and Export > Import and Export Data"
P_CASETYPES = "User Menu > System Settings > All Settings > Cases > Case Types"
P_SL = "User Menu > System Settings > All Settings > Cases > Service Levels"
P_SLD = "User Menu > System Settings > All Settings > Cases > Service Level Determination"
P_RTT = "User Menu > System Settings > All Settings > Cases > Case Routing to Team"
P_STATDICT = "User Menu > System Settings > All Settings > Cases > Status Dictionary [verify in tenant]"
P_STATSCHEMA = "User Menu > System Settings > All Settings > Cases > Status Schema [verify in tenant]"
P_PROLES = "User Menu > System Settings > All Settings > Party Processing > Party Roles"
P_PSCHEMA = "User Menu > System Settings > All Settings > Cases > Party Schema"
P_CLR = "User Menu > System Settings > All Settings > Extensibility > Code List Restrictions"
P_RELTYPES = "Business Partners > Relationship Types [verify in tenant]"
P_LIW = "User profile > System Settings > Agent Desktop > Live Interaction Widget Settings"
P_GEN = "User profile > System Settings > Agent Desktop > General Settings"
P_CALLRES = "User Menu > System Settings > All Settings > Phone Calls > Call Results"
P_CSP = "User Menu > System Settings > All Settings > General > Content Security Policy Settings"
P_EXT = "User Menu > System Settings > All Settings > Extensibility > Extensibility Administration"
P_CTI = "User Menu > System Settings > All Settings > CTI > CTI Configuration"

# ---------------------------------------------------------------- placeholders
PORTAL = "<customer portal>"
CTIP = "<CTI / contact centre provider>"
BPD_CASE = "<project BPD: case catalogs>"
BPD_CR = "<project BPD: contact reasons>"
CG_CASE = "<project configuration guide: case management>"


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
        self.d = BrandedDoc("Utility Client  |  SCv2 Service Catalog Configuration Workbook", f"v{VERSION}  |  {DATE}")
        self.doc = self.d.doc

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
        sp = self.doc.add_paragraph()          # small spacer, so a box at the page foot does not push a blank page
        sp.paragraph_format.space_after = Pt(2)
        sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "8")
        rpr = OxmlElement("w:rPr"); rpr.append(sz); sp._p.get_or_add_pPr().append(rpr)
        return t

    def seen(self, lines, title="What you see in the tenant"):
        """Screen description from the tenant walkthrough of 22 December 2026."""
        return self.box(title + " (test tenant walkthrough, 22 December 2026)", lines, fill="EAF1FB")

    def signoff(self, text):
        p = self.doc.add_paragraph()
        runs(p, text + "     Done " + BOX + "     Date ____________     By ________", size=8.5, bold=True)
        p.paragraph_format.space_after = Pt(8)
        return p


# ---------------------------------------------------------------- example values (from the companion design document)
CR = [  # (ID, name, description, maps to case L1)
    ("CR_BILL", "Bill question", "Questions about a bill, charges or due date", "BP_BILL"),
    ("CR_HBL", "High bill", "Customer says the bill is higher than expected", "BP_HBL"),
    ("CR_PAY", "Payment or payment plan", "Payments, missing payments or a payment arrangement", "BP_PAY, BP_ARR"),
    ("CR_COL", "Disconnection or reconnection", "Shut-off notices, disconnection or restoring service", "BP_COL"),
    ("CR_ADJ", "Adjustment or refund", "Request for a credit, adjustment or refund", "BP_ADJ"),
    ("CR_MOV", "Start, stop or transfer service", "Move in, move out or transfer of service", "CA_MOV"),
    ("CR_ACC", "Change of customer data", "Name, address, phone, e-mail or account changes", "CA_ACC"),
    ("CR_INC", "Service fault or outage", "Leak, no supply or other service fault reported", "MF_INC"),
    ("CR_FLD", "Field visit", "Request or follow-up for a field visit", "MF_FLD"),
    ("CR_MTR", "Meter or usage data", "Meter reading, meter problem or usage question", "MF_MTR"),
    ("CR_WQL", "Supply quality or safety", "Water quality or other supply quality or safety concern",
     "RG_WQL, RG_LCR (water example)"),
    ("CR_NSV", "New service or connection", "New connection or new service request", "MF_NSV, RG_BKF (water example)"),
    ("CR_POR", "Customer portal", "Help with the customer portal or online account", "none (new)"),
    ("CR_CMP", "Complaint", "Customer complaint about service or staff", "CA_CMP"),
    ("CR_OTH", "Other", "Contact that fits no other reason", "CA_INF"),
]
CR_NOSVC = ("CR_NOSVC", "No service contact", "Wrong number, silent call or vendor call")

# catalog headers as entered in the New Catalog side panel (Name *, ID *, Description *); build in this order
CATALOG_HEADERS = [
    ("Test Catalog – Rehearsal", "ZTEST", "Throw-away catalog for testing catalog setup. Do not use for real cases "
     "or interactions.", "1.1"),
    ("Contact Reasons", "UC_CR", "Why the customer contacted us. One level. Used on phone calls, chats and e-mails. "
     "Agents select one reason at the end of every contact.", "2"),
    ("Billing & Payments", "UC_BP", "Case categories for bills, high bills, adjustments, payments, payment "
     "arrangements, collections and third-party payments.", "3.1"),
    ("Customer & Account", "UC_CA", "Case categories for start, stop and transfer of service, customer and account "
     "data changes, complaints and general information.", "3.2"),
    ("Metering & Field", "UC_MF", "Case categories for meters and usage, field visits, new service connections and "
     "service faults such as leaks or no supply.", "3.3"),
    ("Regulatory", "UC_RG", "Case categories for regulated topics such as water quality, backflow and lead service "
     "lines, which have fixed response rules.", "3.4"),
]
HDR_DESC = {cid: desc for _, cid, desc, _ in CATALOG_HEADERS}
UC_CR_ENTITIES = "Phone Call, Chat, E-mail and In-Person Interaction"

# category descriptions (plain text; SAP uses them later for AI category prediction)
DESC = {
    # UC_BP
    "BP_BILL": "Questions about a bill or its charges", "BP_BILL_EXPL": "Customer wants charges explained",
    "BP_BILL_COPY": "Customer asks for a bill copy", "BP_BILL_OTH": "Bill question not listed above",
    "BP_HBL": "Customer says the bill is too high", "BP_HBL_INV": "Check reads, usage and leaks behind a high bill",
    "BP_HBL_OTH": "High bill topic not listed above",
    "BP_ADJ": "Credit or correction to an account", "BP_ADJ_LEAK": "Credit after a repaired leak",
    "BP_ADJ_FROZEN": "Credit after a frozen or burst pipe",
    "BP_ADJ_XMTR": "Usage billed to the wrong premise or meter",
    "BP_ADJ_EST": "Correct a bill based on an estimated read", "BP_ADJ_FEE": "Waive a late fee or other fee",
    "BP_ADJ_COURT": "One-time goodwill credit", "BP_ADJ_OTH": "Adjustment not listed above",
    "BP_PAY": "Payments received or missing", "BP_PAY_MISS": "Customer paid but the payment is not on the account",
    "BP_PAY_PLEDGE": "Payment pledged by an assistance agency", "BP_PAY_OTH": "Payment topic not listed above",
    "BP_ARR": "Plan to pay a balance over time", "BP_ARR_REQ": "Customer asks for a payment plan",
    "BP_ARR_APPR": "Plan that needs supervisor approval", "BP_ARR_ASSIST": "Request for bill assistance",
    "BP_ARR_OTH": "Arrangement topic not listed above",
    "BP_COL": "Shut-off, holds and reconnection", "BP_COL_HOLD_MED": "Hold on disconnection for a medical need",
    "BP_COL_HOLD_DISP": "Hold on disconnection while a dispute is open",
    "BP_COL_RECON": "Restore service after disconnection", "BP_COL_OTH": "Collections topic not listed above",
    "BP_TPJ": "Third-party notifications or payers", "BP_TPJ_OTH": "Third-party topic not listed above",
    # UC_CA
    "CA_MOV": "Start, stop or move of service", "CA_MOV_IN": "Customer starts service at a premise",
    "CA_MOV_OUT": "Customer stops service at a premise", "CA_MOV_XFER": "Customer moves service to another premise",
    "CA_MOV_OTH": "Move topic not listed above",
    "CA_ACC": "Changes to the customer or account", "CA_ACC_NAME": "Change of name on the account",
    "CA_ACC_DECEASED": "Account holder has died", "CA_ACC_BANKR": "Customer has filed for bankruptcy",
    "CA_ACC_OTH": "Account change not listed above",
    "CA_CMP": "Customer complaint", "CA_CMP_STAFF": "Complaint about staff behaviour",
    "CA_CMP_SERVICE": "Complaint about the service received", "CA_CMP_REGUL": "Complaint sent on by a regulator",
    "CA_CMP_BILL": "Complaint about a bill or billing", "CA_CMP_COL": "Complaint about collections or a disconnection",
    "CA_CMP_CREW": "Complaint about a field crew", "CA_CMP_RESTORE": "Damage to the property not restored after work",
    "CA_CMP_WQ": "Complaint about water quality", "CA_CMP_METER": "Complaint about a meter or smart meter",
    "CA_CMP_POLICY": "Complaint about a utility policy", "CA_CMP_PORTAL": "Complaint about the portal or phone menu",
    "CA_CMP_CLAIM": "Claim for damage, passed to risk management", "CA_CMP_OTH": "Complaint not listed above",
    "CA_CPL": "Customer praises a person or service", "CA_CPL_OTH": "Compliment of any kind",
    "CA_INF": "General questions with no other category",
    "CA_INF_SLCOVER": "Questions about the service-line cover programme",
    "CA_INF_OTH": "Information request not listed above",
    # UC_MF
    "MF_MTR": "Meter and smart-meter topics", "MF_MTR_READ": "Question or problem with a meter reading",
    "MF_MTR_TEST": "Customer asks for the meter to be tested",
    "MF_MTR_AMIALERT": "Alert from a smart meter, for example a leak or tamper alert",
    "MF_MTR_EXCH": "Meter replaced, for example in a smart-meter rollout",
    "MF_MTR_EXCH_W1": "Meter exchange in wave 1 of the rollout. One per wave; deactivated after the wave; never reused",
    "MF_MTR_OTH": "Meter topic not listed above",
    "MF_FLD": "Work done by a field crew", "MF_FLD_LEAK": "Leak at the meter or on the customer's side",
    "MF_FLD_PRESSURE": "Customer reports low or high pressure", "MF_FLD_TURNON": "Turn on service at the premise",
    "MF_FLD_REWORK": "Crew must return to redo or finish work", "MF_FLD_OTH": "Field topic not listed above",
    "MF_NSV": "New connections and development requests",
    "MF_NSV_NSI": "New tap and meter on an undeveloped lot",
    "MF_NSV_SDF": "Meter set on an existing tap, with the system development fee",
    "MF_NSV_ADJ": "Service line moved by less than 5 feet",
    "MF_NSV_DEMO": "Disconnect the service before a building is demolished",
    "MF_NSV_FLOWTEST": "Hydrant field flow test and its charge",
    "MF_NSV_SPDE": "2-inch fire sprinkler service with a detector check",
    "MF_NSV_HYDRANT": "Rental of a hydrant meter", "MF_NSV_OTH": "New-service topic not listed above",
    "MF_INC": "Faults and outages on the network", "MF_INC_MAIN": "Break on a water main",
    "MF_INC_NOWATER": "Customer has no supply", "MF_INC_PLANNED": "Question about a planned outage",
    "MF_INC_HYDRANT": "Damaged or leaking hydrant", "MF_INC_OTH": "Incident not listed above",
    # UC_RG
    "RG_WQL": "Water quality concerns with regulated response times", "RG_WQL_TASTE": "Water tastes or smells wrong",
    "RG_WQL_COLOR": "Water is discoloured", "RG_WQL_FLOW": "Customer asks for a flow or pressure test",
    "RG_WQL_ILLNESS": "Customer reports illness linked to the water",
    "RG_WQL_FLUSH": "Customer asks for the lines to be flushed", "RG_WQL_CLOUDY": "Water looks cloudy or milky",
    "RG_WQL_PARTICLE": "Particles or sediment in the water", "RG_WQL_OTH": "Water quality topic not listed above",
    "RG_BKF": "Backflow prevention and cross-connection control", "RG_BKF_TEST": "Backflow device test, notice or result",
    "RG_BKF_DISPUTE": "Customer disputes a backflow requirement or charge",
    "RG_BKF_OTH": "Backflow topic not listed above",
    "RG_LCR": "Lead service line inventory and replacement", "RG_LCR_INQ": "Customer asks about a lead service line",
    "RG_LCR_MATERIAL": "Customer reports or asks about the line material",
    "RG_LCR_OTH": "Lead line topic not listed above",
}
L3 = {"MF_MTR_EXCH_W1"}

EX, RULE, PROP = "Example", "Rule", "Proposal"
EXW, PROPW, RULEW = f"Example; {WX}", f"Proposal; {WX}", f"Rule; {WX}"

BP = [
    ("BP_BILL", "Bill inquiry", "BP_BILL_EXPL", "Explain bill / charges", PROP),
    ("", "", "BP_BILL_COPY", "Copy of bill", PROP),
    ("", "", "BP_BILL_OTH", "Other bill inquiry", RULE),
    ("BP_HBL", "High bill", "BP_HBL_INV", "High bill investigation", PROP),
    ("", "", "BP_HBL_OTH", "Other high bill", RULE),
    ("BP_ADJ", "Adjustments", "BP_ADJ_LEAK", "Leak adjustment", EXW),
    ("", "", "BP_ADJ_FROZEN", "Frozen / burst pipe", EXW),
    ("", "", "BP_ADJ_XMTR", "Cross-meter / wrong premise", EX),
    ("", "", "BP_ADJ_EST", "Estimated read correction", EX),
    ("", "", "BP_ADJ_FEE", "Fee waiver", EX),
    ("", "", "BP_ADJ_COURT", "Courtesy credit", EX),
    ("", "", "BP_ADJ_OTH", "Other adjustment", RULE),
    ("BP_PAY", "Payments", "BP_PAY_MISS", "Payment not posted", PROP),
    ("", "", "BP_PAY_PLEDGE", "Agency pledge", PROP),
    ("", "", "BP_PAY_OTH", "Other payment", RULE),
    ("BP_ARR", "Payment arrangement", "BP_ARR_REQ", "Arrangement request", PROP),
    ("", "", "BP_ARR_APPR", "Arrangement approval", PROP),
    ("", "", "BP_ARR_ASSIST", "Bill assistance (from the client's assistance form)", "Proposal [category to confirm]"),
    ("", "", "BP_ARR_OTH", "Other arrangement", RULE),
    ("BP_COL", "Collections / disconnection", "BP_COL_HOLD_MED", "Medical hold", EX),
    ("", "", "BP_COL_HOLD_DISP", "Dispute hold", EX),
    ("", "", "BP_COL_RECON", "Reconnection", EX),
    ("", "", "BP_COL_OTH", "Other collections", RULE),
    ("BP_TPJ", "Third party", "BP_TPJ_OTH", "Other third party", "Rule; ZTPJ [confirm]"),
]

CA = [
    ("CA_MOV", "Start / stop / transfer", "CA_MOV_IN", "Move in / start", EX),
    ("", "", "CA_MOV_OUT", "Move out / stop", EX),
    ("", "", "CA_MOV_XFER", "Transfer", EX),
    ("", "", "CA_MOV_OTH", "Other move", RULE),
    ("CA_ACC", "Account maintenance", "CA_ACC_NAME", "Name change", EX),
    ("", "", "CA_ACC_DECEASED", "Deceased customer", EX),
    ("", "", "CA_ACC_BANKR", "Bankruptcy", EX),
    ("", "", "CA_ACC_OTH", "Other account", RULE),
    ("CA_CMP", "Complaint", "CA_CMP_STAFF", "Employee / staff conduct", EX),
    ("", "", "CA_CMP_SERVICE", "Service complaint", EX),
    ("", "", "CA_CMP_REGUL", "Regulator-referred", EX),
    ("", "", "CA_CMP_BILL", "Billing complaint", PROP),
    ("", "", "CA_CMP_COL", "Collections / disconnection complaint", PROP),
    ("", "", "CA_CMP_CREW", "Field crew conduct", PROP),
    ("", "", "CA_CMP_RESTORE", "Property restoration", PROP),
    ("", "", "CA_CMP_WQ", "Water quality complaint", PROPW),
    ("", "", "CA_CMP_METER", "Meter / AMI complaint", PROP),
    ("", "", "CA_CMP_POLICY", "Policy complaint", PROP),
    ("", "", "CA_CMP_PORTAL", "Portal / IVR complaint", PROP),
    ("", "", "CA_CMP_CLAIM", "Damage claim (to Risk Management)", PROP),
    ("", "", "CA_CMP_OTH", "Other complaint", RULE),
    ("CA_CPL", "Compliment", "CA_CPL_OTH", "Compliment", RULE),
    ("CA_INF", "General information", "CA_INF_SLCOVER", "Service-line cover programme", "Conditional"),
    ("", "", "CA_INF_OTH", "Other information", RULE),
]

MF = [
    ("MF_MTR", "Meter / AMI", "MF_MTR_READ", "Meter read", EX),
    ("", "", "MF_MTR_TEST", "Meter test", EX),
    ("", "", "MF_MTR_AMIALERT", "AMI alert", EX),
    ("", "", "MF_MTR_EXCH", "Meter exchange", EX),
    ("", "", "MF_MTR_EXCH_W1", "Meter exchange – wave 1", f"{EX}; level 3 under MF_MTR_EXCH"),
    ("", "", "MF_MTR_OTH", "Other meter", RULE),
    ("MF_FLD", "Field service", "MF_FLD_LEAK", "Leak (customer side / meter)", EXW),
    ("", "", "MF_FLD_PRESSURE", "Low / high pressure", f"{EXW}; boundary to RG_WQL_FLOW [confirm]"),
    ("", "", "MF_FLD_TURNON", "Turn on", EX),
    ("", "", "MF_FLD_REWORK", "Rework / revisit", EX),
    ("", "", "MF_FLD_OTH", "Other field", RULE),
    ("MF_NSV", "New service", "MF_NSV_NSI", "New service installation", EX),
    ("", "", "MF_NSV_SDF", "System development fee – meter set", EXW),
    ("", "", "MF_NSV_ADJ", "Service adjustment", EXW),
    ("", "", "MF_NSV_DEMO", "Demolition disconnect", EX),
    ("", "", "MF_NSV_FLOWTEST", "Hydrant flow test", EXW),
    ("", "", "MF_NSV_SPDE", "Sprinkler with detector check", EXW),
    ("", "", "MF_NSV_HYDRANT", "Hydrant meter rental", f"{EXW}; name corrected in v1.1"),
    ("", "", "MF_NSV_OTH", "Other new service", RULE),
    ("MF_INC", "Service fault / outage", "MF_INC_MAIN", "Main break", EXW),
    ("", "", "MF_INC_NOWATER", "No water", EXW),
    ("", "", "MF_INC_PLANNED", "Planned outage", EX),
    ("", "", "MF_INC_HYDRANT", "Hydrant incident", EXW),
    ("", "", "MF_INC_OTH", "Other incident", RULE),
]

RG = [  # all rows are water examples (WQ code = S/4HANA water quality code)
    ("RG_WQL", "Water quality", "RG_WQL_TASTE", "Taste / odour", "ZW1", EXW),
    ("", "", "RG_WQL_COLOR", "Colour", "ZW2", EXW),
    ("", "", "RG_WQL_FLOW", "Flow / pressure test (customer request)", "ZW3 (new)", f"{EXW}; SL-STD [confirm]"),
    ("", "", "RG_WQL_ILLNESS", "Illness reported", "ZW4", f"{EXW}; restricted visibility"),
    ("", "", "RG_WQL_FLUSH", "Flushing request", "ZW2", EXW),
    ("", "", "RG_WQL_CLOUDY", "Cloudy / air in water", "[confirm]", PROPW),
    ("", "", "RG_WQL_PARTICLE", "Particles", "[confirm]", PROPW),
    ("", "", "RG_WQL_OTH", "Other water quality", "[confirm]", RULEW),
    ("RG_BKF", "Backflow / cross-connection", "RG_BKF_TEST", "Backflow test", "—", EXW),
    ("", "", "RG_BKF_DISPUTE", "Backflow dispute", "—", EXW),
    ("", "", "RG_BKF_OTH", "Other backflow", "—", RULEW),
    ("RG_LCR", "Lead service line (LCRR)", "RG_LCR_INQ", "Lead line inquiry", "—", EXW),
    ("", "", "RG_LCR_MATERIAL", "Service line material", "—", EXW),
    ("", "", "RG_LCR_OTH", "Other lead line", "—", RULEW),
]

CASE_CATALOGS = [
    ("UC_BP", "Billing & Payments", "ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZTPJ, ZBPM"),
    ("UC_CA", "Customer & Account", "ZMOV, ZACC; ZCMP (see step 5.3)"),
    ("UC_MF", "Metering & Field", "ZMTR, ZFLD, ZNSV, ZINC"),
    ("UC_RG", "Regulatory", "ZWQL, ZBKF (water examples); ZCMP main catalog if a second catalog is allowed (step 5.3)"),
]

# v1.1: one row per category (L1 rows stand alone), with a Description column
TREE_W = [0.35, 1.45, 1.45, 2.35, 1.0, 0.4]
TREE_H = ["Lvl", "ID", "Name", "Description", "Status", "✓"]
RG_W = [0.35, 1.35, 1.3, 1.9, 0.7, 1.0, 0.4]
RG_H = ["Lvl", "ID", "Name", "Description", "WQ code", "Status", "✓"]
L1_STATUS = {"RG_WQL": EXW, "RG_BKF": EXW, "RG_LCR": EXW}


def flat(data, wq=False):
    """Turn the v1.0 tree tuples into one row per category: (level, ID, name, description, [WQ], status)."""
    out = []
    for row in data:
        a, b, c, dd = row[:4]
        if a:
            l1 = ["L1", f"**{a}**", f"**{b}**", DESC[a]] + (["—"] if wq else []) + [L1_STATUS.get(a, EX)]
            out.append(l1)
        lvl = "L3" if c in L3 else "L2"
        out.append([lvl, c, dd, DESC[c]] + list(row[4:]))
    return out


def counts(data):
    l1 = sum(1 for r in data if r[0])
    l3 = sum(1 for r in data if r[2] in L3)
    return l1, len(data) - l3, l3

ELEC_GAS = ("Typical equivalents, as examples only (take the real list from the client's own processes): "
            "**electricity** – power outage, partial supply, power quality (flicker, surges), streetlight out; "
            "**gas** – gas leak or odour (emergency), safety inspection, meter relight.")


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
            f"Utility Client  |  Version {VERSION}  |  {DATE}")
    wb.table(["Version", "Description", "Date", "Author"],
             [["1.0", "First version: client-neutral template derived from a utility implementation.", DATE, "Nammiai"],
              [VERSION, "22 December 2026: tenant walkthrough – screens as seen in the test tenant (\"What you see in "
               "the tenant\" notes), catalog header values, a Description column for every category table, build "
               "tips, case type steps, service level screen steps with six service levels (test values) and milestone "
               "technical names, determination table with 12 rules and tests, tenant finding TF-01 (Letter and "
               "In-Person Interaction as catalog entities). Names of MF_NSV_SDF, MF_NSV_ADJ and MF_NSV_SPDE filled; "
               "MF_NSV_HYDRANT corrected to hydrant meter rental. New step 5.1: status dictionary Z1–Z8 and status schemas ZA / ZF / ZR (later sub-steps of step 5 renumbered). Party roles Z01–Z05 and party schema (new step 5.2; later sub-steps of step 5 renumbered again). Service level determination updated from the tenant screen (Category column confirmed; 18 rows). Status schemas corrected (ZHBL → ZF, ZTPJ → ZR, Z7 only in ZR, Z3 also in ZR); case type screen from the tenant; party schema is chosen per case type.", DATE, "Nammiai"]],
             [0.8, 3.6, 1.3, 1.3])
    wb.table(["Item", "Value"], [
        ["Client", "<client name> (water, electricity or gas utility)"],
        ["System", "SAP Service Cloud Version 2 (SCv2), replacing <current CRM, e.g. SAP CRM 7.0>. Back end: SAP S/4HANA "
                   f"Utilities <release>. Portal: {PORTAL}. CTI: {CTIP} (dummy adapter for tests)."],
        ["Tenant", "SCv2 test tenant (build and rehearsal). TEST and PRD follow step 11."],
        ["Companion design document", f"{DESIGN}.docx (the source of every example value in this workbook)"],
        ["Review", f"{BPD_CASE} and {BPD_CR}"],
    ], [1.8, 5.2])

    wb.h2("How to adapt this template")
    for x in (
        "**Replace every <placeholder>.** Text in angle brackets, for example <client name>, <customer portal>, "
        "<CTI / contact centre provider>, <agent role, e.g. Z_CSR> and <project BPD: …>, must be replaced with the "
        "client's own value before the workbook is used.",
        "**Choose the commodity examples.** Rows marked **Water example** fit a water utility. Keep them for water. "
        "For electricity or gas, replace them with the client's own topics. " + ELEC_GAS,
        "**Example** values come from a reference utility implementation. Confirm or replace each one with the client. "
        "**Proposal** values still need sign-off. The case type Z-codes (ZBIL, ZADJ, ZWQL …) are example case types – "
        "adapt them to the client.",
        "**Confirm all IDs before the first catalog is activated.** This covers the catalog IDs (UC_BP, UC_CA, UC_MF, "
        "UC_RG, UC_CR), the category IDs and the case type codes. A category ID cannot be changed. An activated and "
        "then deactivated catalog or category cannot be activated again, and its ID is never reused. The same "
        "Catalog Display IDs must be used in every tenant. If the client wants its own prefix instead of UC_, change "
        "it in every table and import file at the same time.",
        "**Take the decisions in 0.3 with the client** before the build. Each one has a recommended default. The decision "
        "IDs (SC-Dxx) are the same as in the companion design document.",
        "Do not change the SAP content (screen paths, page references, limits, what cannot be undone, import and "
        "transport rules). Re-check it if the client's tenant runs a later SAP release.",
    ):
        wb.bullet(x)

    wb.h2("How to use this workbook")
    for x in (
        "Do the steps **in order**. Step 0 first. Some settings cannot be undone (see 0.2).",
        "Each step is a table. Do one row at a time. When a row is done, tick **Done ✓** and write the date "
        "and your initials in the last column.",
        "The **Where** column gives the screen path as the SAP Solution Guide writes it. "
        "\"User Menu\" and \"User profile\" are the same menu at the top right.",
        "Values marked **Proposal** are not yet signed off. You can build them in the test tenant. "
        f"They must be confirmed in {BPD_CASE} or {BPD_CR} before PRD.",
        "**[verify in tenant]** means the SAP guide does not say how the screen behaves. Write what you see in the "
        "Done column or in the notes box at the end of the step.",
        "Blue boxes **\"What you see in the tenant\"** describe the screens as they looked in a test tenant on "
        "22 December 2026. Your tenant may show other existing objects or a later layout.",
        "Values marked **TEST value** are only for building and testing. Replace them when the client agrees the "
        "real values.",
        "Short page references (for example \"SG Nov p.496\") point to the Solution Guide for SAP Service Cloud "
        "Version 2, November 2026 edition. They are in the small \"Ref\" line under each table.",
        f"The reasons behind each value are in the design document {DESIGN}. This workbook does not repeat them.",
    ):
        wb.bullet(x)

    wb.h2("Steps at a glance")
    wb.table(["Step", "What you build", "Needed for"], [
        ["0", "Before you start: checks, what cannot be undone, decisions to take with the client", "All"],
        ["1", "Business roles: catalog apps for admin and agents; then a rehearsal (1.1)", "All"],
        ["2", "Catalog headers; Contact Reasons catalog UC_CR (manual)", "Phone interaction, Phone call, Chat, E-mail, In-person"],
        ["3", "Four case catalogs UC_BP, UC_CA, UC_MF, UC_RG (manual)", "Case"],
        ["4", "Alternative to 2 and 3: load the catalogs by Data Import", "TEST and PRD"],
        ["5", "Status dictionary and status schemas; party roles and case party schema; case types with catalog, status schema and party schema, service levels, service level determination, routing to team", "Case"],
        ["6", "Phone interaction and Phone call: checks and call results", "Phone"],
        ["7", "Chat channel and checks (only if chat is licensed)", "Chat"],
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
        (P_CATDEF, "Look at the catalog list. Write down any catalog that already exists. Leave them alone and do not "
                   "reuse their IDs. Note any of them that is flagged for Phone Call or Chat: agents may then see the "
                   "wrong list (steps 6 and 7).", "Existing catalogs: ________"),
        (P_CASETYPES, "Look at the case types. Note which of the client's Z case types already exist and their status "
                      "(Draft or Active). An **active** case type cannot get a catalog any more.", "Active Z case types: ________"),
        (P_PROLES, "Open the screen. If it does not open, your admin role lacks the party apps: add them in "
                   "Users and Control (step 5.2).", "partyProcessingService, partyProcessingApp, partySchemeApp"),
        ("—", "Have the design document open next to this workbook.", "Design document named on the cover"),
    ])
    wb.ref("SG Nov p.274 (admin role); p.475 (catalog only in draft); p.496.")
    wb.seen([
        "Catalog Definition list: **\"Catalogs (n) | Sort By Changed On\"**, with the columns Name, ID and Status.",
        "The test tenant already had three catalogs, all ACTIVE: \"Customer Support 0009\" (ID 0009), "
        "\"Utilities Catalog\" (ID UC_1) and \"Aspen Service Catalog\" (ID AS_1). Your tenant may show others.",
        "Rule: leave existing catalogs alone, do not reuse their IDs, and make sure none of them is also flagged for "
        "Phone Call or Chat. Otherwise agents may see the wrong list.",
    ])

    wb.h2("0.2 What cannot be undone")
    wb.box("Read this before you save anything", [
        "A **category ID** cannot be changed after you enter it. Only the name and the description can change (SG Nov p.496).",
        "A catalog or category that is **activated and then deactivated cannot be activated again** (SG Nov p.497). "
        "An ID is never reused.",
        "A catalog can be set on a case type **only while the case type is a draft**. \"You cannot add a catalog later.\" "
        "(SG Nov p.475).",
        "A category can be deactivated after activation, but **never activated again**. Check the Categories (n) "
        "count before you select Activate.",
        "Whether the catalog **entities** (Case, Phone Call, Chat, E-mail, In-Person Interaction) can change after "
        "activation is not stated. "
        "Decide them before you activate. **[verify in tenant]**",
        "Catalogs are master data. They are not moved by change project. TEST and PRD must get the same "
        "Catalog Display IDs (step 11).",
        "A **party role code** (Z01 …) and a **status code** (Z1 …) cannot be changed after you save them (steps 5.1 "
        "and 5.2).",
    ], fill="FDF2E9")

    wb.h2("0.3 Decisions to take with the client before the build")
    wb.box("Decisions to take with the client before the build (client decision; recommended default in brackets)", [
        "**SC-D01 Catalog model.** Four case catalogs plus a one-level contact reasons catalog, or one single 2-level "
        "catalog? (Recommended: four case catalogs UC_BP, UC_CA, UC_MF, UC_RG plus the one-level UC_CR, as in steps 2 "
        "and 3.) If the client chooses otherwise, steps 2 and 3 change. Do not build in PRD before this is decided.",
        "**SC-D02 Mandatory category.** Must agents always pick a category? Dynamic property rules on Case, Phone Call "
        "and Chat Interaction have restricted availability. (Recommended: yes; open the SAP support ticket at the start. "
        "Step 9 waits for it.)",
        "**SC-D03 Complaint case type catalog.** Which catalog does ZCMP use? (Recommended: UC_RG as main catalog and "
        "UC_CA as additional catalog, only if the screen allows a second catalog. If only one catalog is allowed, link "
        "ZCMP to UC_CA, because UC_RG has no complaint categories, and record it here. Step 5.4.)",
        "**SC-D07 \"No service contact\" reason.** Should CR_NOSVC (wrong number, silent, vendor) be added? "
        "(Recommended: only if the client wants to count these contacts. Once active it can only be deactivated, "
        "never activated again, and its ID is never reused.)",
        "**SC-D09 Inbound letters.** Scan attached to the case (option A) or letter interaction (option C)? "
        "(Recommended: option A, as in step 8. Role steps for option C only if chosen.) Note tenant finding TF-01 "
        "(step 12): the test tenant offers **Letter Interaction** as a catalog entity, so a letter may be able to carry "
        "a contact reason directly. Do not tick Letter Interaction until SC-D09 is decided.",
        "**SC-D10 Chat at go-live.** Is chat licensed and in scope? (Recommended: do step 7 only if it is.)",
        "**SC-D11 CTI channel ID.** CTI_VOICE or PHONE? (Recommended: follow the connector vendor, else CTI_VOICE. One ID in all documents, step 6.)",
        "**SC-D14 Catalog header IDs.** Keep UC_BP / _CA / _MF / _RG / _CR or use the client's own prefix? "
        "(Recommended: confirm before the first catalog is activated. The same Catalog Display IDs must be used in "
        "every tenant, step 11.)",
        "**SC-D16 High bill and third party.** Are ZHBL and ZTPJ case types or categories? (Recommended: decide before "
        "the case type build, step 5. Build them as case types in the test tenant until decided.)",
    ])

    # ============================================================ 1
    wb.h1("1. Business roles: catalog apps")
    wb.para("The business service \"Service Catalog\" (technical name sap.crm.service.serviceCategoryService) has four apps. "
            "Admins get the two settings apps. Agents get the two apps they use in cases, calls and chats.")
    wb.table(["App (UI app name)", "SAP name", "Who gets it"], [
        ["serviceCatalogAdmin", "Service Category Catalog Settings", "Admin role only"],
        ["serviceCatalogClassification", "Service Category Catalog", "Admin role only"],
        ["serviceCategoryPath", "Service Category Path", "All agent roles (<agent role, e.g. Z_CSR> and others)"],
        ["serviceCatalogSelection", "Service Category Catalog Selection", "All agent roles"],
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
        (P_ROLES, "Open the agent role in detail view.", "Agent role: ________"),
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
    wb.para("Do one dry run now, after the roles and before you build the real catalogs. Then you know every screen, "
            "and a mistake does not touch a real catalog ID. SAP describes deactivation, not deletion, so plan that the test "
            "objects stay in the tenant. Use clear test names.")
    wb.steps([
        (P_CATDEF, "Create a test catalog with the header values of table 2.0, row 1. Used With: Case. Add one parent "
                   "category and one subcategory. Activate.",
         "Name \"Test Catalog – Rehearsal\"; ID ZTEST; Description from table 2.0; categories ZTEST_A, ZTEST_A_1"),
        (P_CASETYPES, "Copy an active case type to a new case type. In the draft, select catalog ZTEST. Activate.",
         "Case type ZT01, description \"Test - do not use\""),
        ("Cases (agent view)", "Create a ZT01 case. Open Category. Pick ZTEST_A_1. Save.", "—"),
        (P_CATDEF, "Deactivate ZTEST_A_1 and then the catalog ZTEST. Note what the saved ZT01 case shows. "
                   "(Test SC-CS-06 in step 10 uses this result.)", "Write result: ________"),
    ], check=("—", "You have seen every screen used in steps 2, 3 and 5.", "—"))
    wb.ref("SG Nov p.474-475 (case type), p.496-497 (catalog).")

    # ============================================================ 2
    wb.h1("2. Create the Contact Reasons catalog UC_CR")
    wb.h2("2.0 Catalog headers (Name / ID / Description)")
    wb.para("The New Catalog side panel asks for three values. All three are required. Build the catalogs in the order "
            "of this table: the rehearsal ZTEST first (step 1.1), then UC_CR (the simplest, one level), then the four "
            "case catalogs (step 3). Catalog IDs are **Proposal** until SC-D14 is decided.")
    wb.table(["#", "Name *", "ID *", "Description *", "Step"],
             [[str(i), n, f"**{c}**", desc, s] for i, (n, c, desc, s) in enumerate(CATALOG_HEADERS, 1)],
             [0.3, 1.45, 0.75, 3.95, 0.55])
    wb.para("UC_RG is a **Water example** catalog. For electricity or gas, change its description to the client's "
            "regulated topics.", size=8.5)
    wb.seen([
        "**New Catalog** side panel: Name *, ID * and Description * (all three required).",
        "Catalog detail page: tabs **Catalog Details** and **Changes**. Header \"Catalog | <ID>\" with the buttons "
        "**Activate** and the **Translate** toggle. Fields: Name (pencil icon to edit), Description, "
        "\"Categories in Catalog\", **\"Used With\"** and Status. Status stays **DRAFT** until you activate.",
        "Categories table: **\"Categories (n)\"** with the icons + (add row), refresh and the Translate toggle. "
        "Columns Name, ID, Status (DRAFT), Description and Action (✓ saves the row, ✕ cancels the row).",
        "The ID input box is narrow and shows only the first characters (for example \"CR_BI\" or \"BP_BI\"). Click into "
        "it and check the full ID before you select ✓, because the ID cannot be changed.",
        "\"Used With\" shows the entities. The test tenant offered Chat, **Letter Interaction**, **In-Person "
        "Interaction** and more (tenant finding TF-01, box below and step 12).",
    ])
    wb.para("One level only. Used on phone calls, chats, e-mails and in-person interactions (walk-in contacts). "
            f"**Not** used on cases. All reasons are **Proposal** for {BPD_CASE} / {BPD_CR}.")
    wb.steps([
        (P_CATDEF, "Select **+** (Create). The New Catalog side panel opens.", "—"),
        ("New Catalog side panel", "Enter Name, ID and Description (all three required). Save.",
         "Name: Contact Reasons; ID: **UC_CR** (Proposal); Description: from table 2.0, row 2"),
        ("Catalog detail page", "Check the header shows \"Catalog | UC_CR\" and Status DRAFT.", "—"),
        ("Catalog Details > Used With", "Select the entities to use the catalog with.",
         f"Tick **{UC_CR_ENTITIES}**. Do **not** tick Letter Interaction (TF-01, SC-D09). Do **not** tick Case."),
        ("Categories (n) > +", "Add one row for each reason of table 2.1. Enter Name, ID and Description. "
         "Save each row with ✓, one at a time.", "Table 2.1 (15 rows)"),
        ("Categories > ID box", "Click into the narrow ID box and check the **full** ID against table 2.1 before ✓. "
         "The ID cannot change later.", "—"),
        ("Categories", "Do **not** add subcategories. UC_CR has one level. Close any empty row with ✕.", "—"),
        ("Categories (n) > +", "Only if SC-D07 is approved: add CR_NOSVC.",
         f"{CR_NOSVC[0]}: {CR_NOSVC[1]} – {CR_NOSVC[2]}"),
        ("Header > Translate toggle", "Optional. Only if a second language is decided (SC-D15). Select the target "
         "language. Enter the translated name and description.", f"Translated texts from {BPD_CR}"),
        ("Categories (n)", "Check the count in \"Categories (n)\" before you activate.", "15 (16 with CR_NOSVC)"),
        ("Header > Activate", "Activate the catalog.", "Status changes from DRAFT to ACTIVE"),
    ], check=(P_CATDEF, f"UC_CR is ACTIVE. 15 categories (16 with CR_NOSVC). Used With: {UC_CR_ENTITIES} only. "
              "Letter Interaction and Case are not ticked.", "—"))
    wb.ref("SG Nov p.496-497 §22.1 (create, activate); p.498-499 §22.3 (translate); p.899 (object types Case 2886, "
           "Phone 86, Chat 1976, Email 39). Screens: test tenant walkthrough, 22 December 2026.")
    wb.box("Tenant finding TF-01 (22 December 2026): Letter and In-Person Interaction as catalog entities", [
        "The test tenant's entity list offers **Letter Interaction** and **In-Person Interaction**. SG Nov p.899 lists "
        "only Case 2886, Phone 86, Chat 1976 and Email 39 as object types.",
        "So letters may be able to carry a contact reason directly. This affects decision **SC-D09** (inbound letters).",
        f"Until SC-D09 is decided: UC_CR entities = {UC_CR_ENTITIES} (walk-in contacts). Letter Interaction **not** "
        "ticked. Case **not** ticked.",
    ], fill="FDF2E9")

    wb.h2("2.1 Contact reasons to enter")
    rows = [[str(i), f"**{cid}**", name, desc, l1, BOX] for i, (cid, name, desc, l1) in enumerate(CR, 1)]
    rows.append(["16", f"**{CR_NOSVC[0]}**", CR_NOSVC[1] + " – **only if SC-D07 approved**", CR_NOSVC[2], "—", BOX])
    wb.table(["#", "ID", "Name (agent text)", "Description", "Maps to case L1 (for information)", "✓"],
             rows, [0.3, 0.95, 1.55, 2.4, 1.4, 0.4])
    wb.para("Descriptions are short plain sentences. Do not put personal data in names or descriptions. "
            "CR_INC, CR_WQL and CR_NSV have commodity-neutral names. Their descriptions give a water example "
            "(leak, water quality): adapt the description to the client's commodity (keep the IDs).", size=8.5)

    # ============================================================ 3
    wb.h1("3. Create the four case catalogs")
    wb.para("Build the case catalogs **before** the case types (step 5). Each catalog is used on **Case only**. "
            "Use the same actions for each catalog, then tick each category in the tree tables 3.1 to 3.4.")
    wb.table(["Catalog ID (Proposal)", "Catalog name", "Description (table 2.0)", "Entity",
              "Example case types – adapt to the client (step 5)"],
             [[f"**{c}**", n, HDR_DESC[c], "Case", t] for c, n, t in CASE_CATALOGS], [0.95, 1.05, 2.6, 0.5, 1.9])
    wb.para("Status legend: **Example** = value from a reference utility implementation; confirm or replace with the "
            "client. **Rule** = the \"Other\" child that every L1 must have. **Proposal** = to confirm in "
            f"{BPD_CASE}. **Conditional** = only if the named condition is met. **Water example** = water-specific "
            "row; replace for electricity or gas.", size=8.5)
    wb.h2("3.0 Actions for each case catalog")
    wb.steps([
        (P_CATDEF, "Select **+** (Create). The New Catalog side panel opens.", "—"),
        ("New Catalog side panel", "Enter Name, ID and Description (all three required). Save.", "From the table above"),
        ("Catalog detail page", "Check the header \"Catalog | <ID>\" and Status DRAFT.", "—"),
        ("Catalog Details > Used With", "Select the entities.",
         "Tick **Case** only. Do **not** tick Phone Call, Chat, E-mail, In-Person or Letter Interaction."),
        ("Categories (n) > +", "Add **all level 1 (L1) rows first**. Enter Name, ID and Description from the tree "
         "table. Save each row with ✓, one at a time.", "L1 rows of the tree table"),
        ("Categories > ID box", "The ID box is narrow. Click into it and check the **full** ID against the tree table "
         "before ✓. The ID cannot change later.", "—"),
        ("Action column > Add Subcategory", "On each L1 row, add its level 2 (L2) rows. Enter Name, ID and "
         "Description. ✓ per row. Every L1 has an _OTH child.", "L2 rows of the tree table"),
        ("Action column > Add Subcategory", "UC_MF only: on MF_MTR_EXCH add the level 3 wave category.", "MF_MTR_EXCH_W1"),
        ("Categories", "Close any empty row with ✕. Check that every row has a description. SAP uses descriptions "
         "for AI category prediction later.", "Plain text, up to 500 characters, no personal data"),
        ("Header > Translate toggle", "Optional. Only if a second language is decided (SC-D15).", "—"),
        ("Categories (n)", "Check the count before you activate. After activation a category can be deactivated, "
         "but never activated again.", "Count from table 3.5"),
        ("Header > Activate", "Activate the catalog.", "Status changes from DRAFT to ACTIVE"),
    ], check=(P_CATDEF, "All four catalogs ACTIVE. Used With: Case only. Category count matches table 3.5.", "—"))
    wb.ref("SG Nov p.496-497 §22.1 (up to 4 levels; ID fixed; activate); p.563, p.704 (descriptions used by AI). "
           "Screens: test tenant walkthrough, 22 December 2026.")
    wb.box("Build tips", [
        "Add all level-1 rows first with **+** and save each with ✓. Then use **Add Subcategory** in the Action column "
        "on each level-1 row.",
        "Every level-1 category has an **_OTH** child (\"Other …\").",
        "The ID box shows only the first characters (for example \"BP_BI\"). Always click into it and read the full ID "
        "before ✓.",
        "Save one row at a time. Close empty rows with ✕.",
        "Check the **Categories (n)** count before Activate. Whether (n) counts level 1 only or all levels is "
        "**[verify in tenant]**: compare with both numbers in table 3.5.",
    ])

    def tree(title, cat, data, note=None, wq=False):
        wb.h2(title)
        l1, l2, l3 = counts(data)
        wb.para(f"Header: Name \"{dict((c, n) for n, c, _, _ in CATALOG_HEADERS)[cat]}\", ID **{cat}**, Description "
                f"from table 2.0. {l1} level-1 + {l2} level-2" + (f" + {l3} level-3" if l3 else "")
                + f" = {l1 + l2 + l3} categories.", size=8.5).paragraph_format.keep_with_next = True
        rows = [r + [BOX] for r in flat(data, wq)]
        wb.table(RG_H if wq else TREE_H, rows, RG_W if wq else TREE_W, size=8)
        if note:
            wb.para(note, size=8.5).paragraph_format.keep_with_next = True
        wb.signoff(f"Catalog {cat} built and activated:")

    tree("3.1 Billing & Payments (UC_BP)", "UC_BP", BP,
         "Note: BP_HBL and BP_TPJ depend on decision SC-D16 (ZHBL and ZTPJ may become categories). "
         "Build them as listed for the test tenant. BP_ADJ_LEAK and BP_ADJ_FROZEN are water examples – replace for "
         "electricity or gas.")
    tree("3.2 Customer & Account (UC_CA)", "UC_CA", CA,
         f"Note: complaint rows marked Proposal follow {BPD_CASE} (SC-D05). CA_INF_SLCOVER only if the client runs a "
         "service-line cover programme. CA_CMP_WQ is a water example (for example, power quality complaint for "
         "electricity).")
    tree("3.3 Metering & Field (UC_MF)", "UC_MF", MF,
         "Note: MF_MTR_EXCH_W1 is optional level 3 (\"Meter exchange – wave 1\"). Add one wave category per "
         "smart-meter wave (_W2, _W3 …) when the wave starts, deactivate it after the wave, and never reuse the ID. "
         "v1.1: the names of MF_NSV_SDF, MF_NSV_ADJ and MF_NSV_SPDE are filled from the reference utility's "
         "new-service process, and MF_NSV_HYDRANT is hydrant meter **rental** (the design document's \"Hydrant (new "
         "service)\" was wrong). Confirm these names with the client's own new-service process. Rows marked Water "
         "example (leak, pressure, new-service rows, hydrant, main break, no water) must be replaced for electricity "
         "or gas.")
    tree("3.4 Regulatory (UC_RG) – Water example – replace for electricity or gas", "UC_RG", RG,
         "Note: every row in this table is a **Water example** (water quality, backflow, lead service line). "
         + ELEC_GAS + " The WQ code column (ZW1-ZW4, S/4HANA water quality code) is for information. It is not "
         "entered in the catalog. It is copied to the case field \"WQ code\" by a determination or autoflow "
         "**[verify in tenant]**. RG_WQL_ILLNESS is sensitive: restricted visibility is set up later in roles, not "
         "in the catalog (SC-D17).", wq=True)

    wb.h2("3.5 Summary: catalogs and category counts")
    summ = []
    tot = 0
    for cat, data in (("UC_BP", BP), ("UC_CA", CA), ("UC_MF", MF), ("UC_RG", RG)):
        l1, l2, l3 = counts(data)
        tot += l1 + l2 + l3
        summ.append([cat, str(l1), str(l2) + (f" + {l3} L3" if l3 else ""), str(l1 + l2 + l3), "Case", BOX])
    summ.insert(0, ["UC_CR", str(len(CR)) + " (16 with CR_NOSVC)", "–", str(len(CR)), UC_CR_ENTITIES, BOX])
    wb.table(["Catalog", "Level 1", "Level 2 (+ L3)", "Total = expected Categories (n)", "Used With", "✓"], summ,
             [0.85, 1.25, 1.1, 1.25, 2.15, 0.4])
    wb.para(f"The four case catalogs have {tot} categories in total. CA_INF_SLCOVER is conditional: UC_CA has one "
            "category less without it. MF_MTR_EXCH_W1 is optional: UC_MF has one category less without it.", size=8.5)

    # ============================================================ 4
    wb.h1("4. Alternative: load the catalogs by Data Import")
    wb.para("Use this for TEST and PRD (step 11), so the IDs are the same in every tenant. You can also use it in the test "
            "tenant instead of steps 2 and 3. Service Catalog and Service Category support Create, Update (complete entity), "
            "Simulation and Export. They do **not** support Initial Load.")
    wb.steps([
        (P_IMPORT, "Select Download Template. Select entity **Service Catalog**. File type CSV. Complete Entity on. "
                   "Select Download Template.", "Zip with root file and translation files"),
        (P_IMPORT, "Repeat for entity **Service Category**.", "Zip with root file and translation files"),
        ("Service Catalog root file", "Enter one row per catalog. Columns in table 4.1.", "5 rows: UC_BP, UC_CA, UC_MF, UC_RG, UC_CR"),
        ("Service Category root file", "Enter one row per category. Columns in table 4.2. L1 rows have a blank parent.",
         "All rows of tables 2.1 and 3.1-3.4"),
        ("Translation files", "Keep the files Catalog Names, Catalog Descriptions, Category Names and Category Descriptions "
         "in the package, **even if they are empty**.", "Empty unless a second language is decided"),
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
    ], check=(P_CATDEF, "5 catalogs Active. Display IDs UC_BP, UC_CA, UC_MF, UC_RG, UC_CR.", "—"))
    wb.ref("SG Nov p.811 §45.1.1 (download template); p.812-814 §45.1.2 (UTF-8, empty subentity files, zip); "
           "p.814-815 §45.1.3 (create, simulation); p.826 §45.7 (supported operations); p.896-899 §45.7.19-45.7.20 (columns).")

    wb.h2("4.1 Service Catalog root file")
    wb.table(["Column", "Example value"], [
        ["external_key", "Your own unique key, for example CAT_BP"],
        ["Catalog ID", "Unique technical ID (required) [verify in tenant format]"],
        ["Catalog Display ID", "UC_BP / UC_CA / UC_MF / UC_RG / UC_CR (same in every tenant)"],
        ["Catalog Name", "Billing & Payments / Customer & Account / Metering & Field / Regulatory / Contact Reasons"],
        ["Catalog Description", "Text from table 2.0 (plain text, up to 500 characters)"],
        ["Use Images", "false"],
        ["Catalog Status", "Code from the catalog status file in the template"],
        ["Object Types Supported", "Case catalogs: \"2886\". UC_CR: \"86\";\"1976\";\"39\" plus the code of In-Person "
         "Interaction (TF-01; code not in SG Nov p.899) **[verify in tenant]**"],
    ], [2.0, 5.0])
    wb.h2("4.2 Service Category root file")
    wb.table(["Column", "Rule"], [
        ["parent_external_key", "external_key of the parent category. Blank for level 1"],
        ["external_key", "Unique for every row"],
        ["Catalog Display ID", "Required, for example UC_BP"],
        ["Category Display ID", "Required, for example BP_ADJ_EST"],
        ["Image URL", "Blank"],
        ["Category Name", "Required. Stored as English"],
        ["Category Description", "Plain text"],
        ["Category Status", "Code from the category status file in the template"],
        ["Parent Category Display ID", "Blank for level 1"],
    ], [2.0, 5.0])

    # ============================================================ 5
    wb.h1("5. Case types, service levels and routing")
    # ---------------------------------------------------------------- 5.1 status dictionary and status schemas
    wb.h2("5.1 Case status dictionary and status schemas")
    wb.para("Do this step **before** the case types (5.4). A case type picks its status schema while it is still a "
            "draft, so the statuses and the schemas must exist first. Status codes are **Proposal** until the client "
            "signs off the case statuses.")
    wb.seen([
        "Tabs **Status Dictionary Entries**, **Changes** and **Deletions**. Table **\"All Status Codes (n)\"** with "
        "**+** at the top right.",
        "Columns: Code *, Description *, Lifecycle Status * (Select), Assignment Status * (Select) and Actions "
        "(✓ saves the row, ✕ cancels the row, and a delete icon on each row).",
        "Standard entries already there: 01 Open (Open / Processor action), 02 In Process (In Process / Processor "
        "action), 04 Customer Action (In Process / Requestor action), 05 Completed (Completed / Requestor action), "
        "06 Closed (Closed / Not assigned), 07 Draft (Draft / Not assigned). There is no 03. Leave them unchanged.",
    ])
    wb.steps([
        (P_STATDICT, "Open the screen. Look at \"All Status Codes (n)\". Write down the existing codes. Do not change "
                     "the standard entries.", "Existing: ________"),
        (P_STATDICT, "Select **+**. A new row opens.", "—"),
        ("New row", "Enter Code and Description. Select the Lifecycle Status and the Assignment Status.",
         "One row of table 5.1.1"),
        ("New row > Code", "Check the code before ✓. A code cannot be changed after you save it.", "—"),
        ("New row > Actions", "Select ✓. Repeat rows 2 to 5 for every row of table 5.1.1.",
         "Z1, Z2, Z3, Z5, Z6, Z7 (Z8 only if decided)"),
    ], check=(P_STATDICT, "\"All Status Codes (n)\" shows the six standard entries unchanged plus the new Z codes.",
              "6 + 6 (7 with Z8)"))
    wb.box("Rules for status codes", [
        "A code cannot be changed after you save it. Delete a row only if it is not yet used in a status schema.",
        "**Z4 is not used** (it was dropped in the case design). Do not reuse the code.",
        "**Assignment Status** says whose turn it is. **Processor action** keeps the case in the agent or team work "
        "list. **Requestor action** means the case waits for someone else (like 04 Customer Action).",
        "Z8 Cancelled only if the client decides \"Cancelled = Z8\" (open point in step 12).",
    ], fill="FDF2E9")

    wb.h2("5.1.1 Status codes to add (Proposal)")
    wb.table(["Code", "Description", "Lifecycle Status", "Assignment Status", "Used for", "✓"], [
        ["**Z1**", "Pending Back Office", "In Process", "Processor action",
         "Agent hands the case to the back office or another team", BOX],
        ["**Z2**", "Field Order Created", "In Process", "Processor action",
         "A field order or S/4HANA order exists; waiting for the visit", BOX],
        ["**Z3**", "Pending Approval", "In Process", "Processor action",
         "Adjustments or arrangements waiting for approval. May be dropped later (open point in step 12)", BOX],
        ["**Z5**", "Field Work Completed", "In Process", "Processor action",
         "Field result is back; the agent must close the case", BOX],
        ["**Z6**", "Regulatory Review", "In Process", "Processor action",
         "Cases on regulated topics (for example water quality) under compliance review", BOX],
        ["**Z7**", "Awaiting Third Party", "In Process", "Requestor action",
         "Waiting for a third-party agency, landlord or regulator. Only in schema ZR", BOX],
        ["**Z8**", "Cancelled", "Completed", "Requestor action",
         "Optional. Duplicate or withdrawn cases; only if \"Cancelled = Z8\" is decided", BOX],
    ], [0.5, 1.3, 0.95, 1.1, 2.75, 0.4])
    wb.para("Z3 is kept for work lists and reporting. An autoflow sets it from the approval status **[verify in "
            "tenant]**. Open point: keep Z3 or use the approval status (step 12).", size=8.5)

    wb.h2("5.1.2 Status schemas")
    wb.table(["Schema", "Statuses (in this order)", "Case types (example – table 5.3)", "✓"], [
        ["**ZA** Standard", "01, 02, 04, Z1, Z3, (Z8), 05, 06",
         "ZBIL, ZADJ, ZPAY, ZCOL, ZMOV, ZACC, ZBPM", BOX],
        ["**ZF** Field", "01, 02, 04, Z1, Z2, Z5, (Z8), 05, 06", "ZHBL, ZMTR, ZFLD, ZNSV, ZINC", BOX],
        ["**ZR** Regulatory", "01, 02, 04, Z1, Z2, Z3, Z5, Z6, Z7, (Z8), 05, 06",
         "ZWQL, ZBKF (" + WX + "), ZCMP, ZTPJ", BOX],
    ], [1.2, 2.4, 3.0, 0.4])
    wb.para("(Z8) = only if \"Cancelled = Z8\" is decided. 06 Closed is in every schema but hidden from agents. "
            "**Z7 Awaiting Third Party is only in ZR.** Z3 Pending Approval is in ZA and ZR. ZHBL uses ZF (a high "
            "bill check can need a field visit). ZTPJ uses ZR (hand-off to a third-party agency).", size=8.5)
    wb.steps([
        (P_STATSCHEMA, "Open the screen. Select **+** to create a status schema.", "Schema ZA first"),
        ("Status schema", "Enter the schema ID and the description.", "From table 5.1.2, for example ZA Standard"),
        ("Status schema > Add Status to Schema", "Add each status of the schema, one at a time, in the order of "
         "table 5.1.2.", "Statuses from table 5.1.2"),
        ("Status schema", "Set the **Initial Status**.", "01 Open"),
        ("Status schema", "If a visible flag is offered, hide 06 Closed from agents **[verify in tenant]**.",
         "Result: ________"),
        ("Status schema", "Save.", "—"),
        ("—", "Repeat rows 1 to 6 for ZF and ZR.", "3 status schemas"),
    ], check=(P_STATSCHEMA, "ZA, ZF and ZR exist with the statuses of table 5.1.2. Initial Status 01 in each.", "—"))
    wb.para("Then pick the schema in each case type **while it is still a draft**, like the catalog (step 5.4, "
            "row 5). Status codes, schemas and the case types that use them are **Proposal**.", size=8.5)
    wb.ref("Screen paths for Status Dictionary and Status Schema: [verify in tenant]. "
           "Screens: test tenant walkthrough, 22 December 2026.")

    wb.h2("5.1.3 Status flow examples")
    wb.table(["Example", "Status flow", "Schema"], [
        ["Billing question solved in the first call", "01 → 05", "ZA"],
        ["Customer must send a lease", "02 → 04 → 02 → 05", "ZA"],
        ["Adjustment above the approval threshold", "02 → Z3 → Z1 → 05", "ZA"],
        ["Leak investigation", "02 → Z2 → Z5 → 05", "ZF"],
        ["Water-quality complaint with a visit (" + WX + ")", "02 → Z1 → Z2 → Z5 → Z6 (if sampled) → 05", "ZR"],
        ["Third-party agency issue", "02 → Z7 → 05", "ZR"],
        ["Back-office exception", "01 → Z1 → 05", "All"],
        ["Duplicate case", "→ Z8 (only if Z8 is decided)", "All"],
        ["Customer replies after Completed", "05 → 02 (reopen)", "All"],
        ["10 days after Completed", "05 → 06 (autoflow or batch)", "All"],
        ["Closed case", "06 → 02 is **not** possible", "All"],
    ], [2.9, 3.2, 0.9])
    wb.para("A status that is not in the schema of the case type is not offered in the case.", size=8.5)

    # ---------------------------------------------------------------- 5.2 party roles and party schema
    wb.h2("5.2 Party roles and party schema")
    wb.para("Do this step **before** the case types (5.4). The roles and the schema come from the case design. "
            "Z01 to Z05 and the schema ID ZP are **Proposal**.")
    wb.box("Key rule: the party schema is picked on each case type", [
        "A party schema is picked on **each case type** (General › Party Schema, step 5.4).",
        "Recommendation: create **one case party schema** (proposed ID **ZP** Case parties) and pick it on all case "
        "types.",
        "**Code List Restrictions** (5.2.3) still limit Z03, Z04 and Z05 to some case types.",
        "Alternative: separate party schemas for groups of case types – only if the restrictions are not enough.",
        "The party schema must exist **before** a case type is activated.",
    ], fill="FDF2E9")
    wb.seen([
        "Tabs **Party Roles**, **Changes** and **Deletions**, an info box, and table **\"Party Roles (36)\"** with "
        "search, **+** and Translate.",
        "Columns: Code *, Description, Party Category, Relationship Type, Source Party and Actions (✓ saves the row, "
        "✕ cancels the row, and a delete icon on each row).",
        "36 standard roles on 2 pages, for example 10 Bill-To (Bill-To Party), 1001 Account (Account Party), "
        "1005 Ship-To (Product Recipient Party), 1020 Authorized Party (Contract Release Authorized Party) and "
        "1062 Owner of Top Level Account (Employee Responsible Party (Account Hierarchy)). Leave them unchanged.",
        "Party Category values offered for a custom role: Custom Partner Party, Custom Partner Contact Party, Custom "
        "All Parties, Custom Organizational Unit Party, Custom Account Party (scroll: more may be offered).",
        "The Code box is narrow. Check that the full code shows (Z01, not \"Z0\") before you select ✓.",
    ])
    wb.steps([
        (P_ROLES, "Check that the admin role has the party apps. Add what is missing.",
         "partyProcessingService, partyProcessingApp, partySchemeApp"),
        (P_PROLES, "Open the screen. Look at \"Party Roles (n)\". Do not change the standard roles.", "Existing: ________"),
        (P_PROLES, "Select **+**. A new row opens.", "—"),
        ("New row", "Enter Code and Description. Select the Party Category. Leave Relationship Type and Source Party "
                    "**empty**.", "One row of table 5.2.1"),
        ("New row > Code", "Check the full code before ✓. A code cannot be changed after you save it.", "—"),
        ("New row > Actions", "Select ✓. Repeat rows 3 to 6 for every row of table 5.2.1.",
         "Z01, Z02, Z03, Z04 (Z05 only if confirmed)"),
    ], check=(P_PROLES, "\"Party Roles (n)\" shows the 36 standard roles unchanged plus the new Z roles.",
              "36 + 4 (5 with Z05)"))

    wb.h2("5.2.1 Custom party roles to add (Proposal)")
    wb.table(["Code", "Description", "Party Category", "Relationship Type / Source Party", "Used for", "✓"], [
        ["**Z01**", "Property Manager / Landlord", "Custom Account Party", "Empty / empty",
         "A landlord or property manager calls about a tenant's account", BOX],
        ["**Z02**", "Authorised Representative", "Custom All Parties", "Empty / empty",
         "A person allowed to act for the customer (the agent does the privacy check)", BOX],
        ["**Z03**", "Third-Party Agency", "Custom Account Party", "Empty / empty",
         "An agency the case is handed to (status Z7), e.g. sewer authority, neighbouring utility", BOX],
        ["**Z04**", "Contractor / Plumber", "Custom All Parties", "Empty / empty",
         "Backflow tester or plumber", BOX],
        ["**Z05**", "New Service Customer", "Custom Account Party", "Empty / empty",
         "Optional. Future account holder on ZNSV; only if confirmed", BOX],
    ], [0.5, 1.45, 1.2, 1.15, 2.3, 0.4])
    wb.box("Rules for party roles", [
        "**Why these categories:** Custom All Parties lets the agent search persons, contacts, accounts and "
        "suppliers. Custom Account Party offers accounts. Do not use Custom Organizational Unit Party (own teams) or "
        "Custom Partner Party (channel partners; not used).",
        "**Relationship Type and Source Party go together:** fill both or leave both empty. Source Party = Account "
        "with an empty Relationship Type gives the error \"Relationship role is missing\" (TF-04).",
        "**1020 Authorized Party is not a privacy role.** Its category is Contract Release Authorized Party (release "
        "against a sales contract). Use Z02 \"Authorised Representative\" for a person who may act for the customer "
        "(TF-03).",
        "All Z roles are filled **by hand** for now. The test tenant has no relationship type that fits (TF-02).",
    ], fill="FDF2E9")
    wb.box("Later: fill Z01 and Z02 automatically", [
        f"Create relationship types, for example \"Is Property Manager of\" and \"Is Authorised Representative "
        f"for\" ({P_RELTYPES}).",
        "Then set Relationship Type and Source Party = Account (1001) on Z01 and Z02, and switch on **From Business "
        "Partner Relationship** in the party schema (5.2.2).",
        "The relationship must also be stored on the customer's account (data migration or agent maintenance).",
    ])

    wb.h2("5.2.2 Case party schema ZP (proposed ID)")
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
    ], [2.0, 0.55, 0.75, 0.6, 2.7, 0.4])
    wb.steps([
        (P_PSCHEMA, "Create the case party schema (or open it if it exists). It is picked on every case type in "
                    "step 5.4.", "ZP Case parties (proposed ID)"),
        ("Party schema", "Add each party role of table 5.2.2.", "Rows of table 5.2.2"),
        ("Party schema", "Set the switches Active, Mandatory and Unique and the determination for each role.",
         "As in table 5.2.2"),
        ("Party schema", "Deactivate the standard roles that are not used, where the screen allows it.",
         "Deactivated: ________"),
        ("Party schema > copy control", "Copy to the service order only Account, Contact, Bill-To, Payer and Team. "
         "Do **not** copy Z01 to Z04.", "Account, Contact, Bill-To, Payer, Team"),
        ("Party schema", "Save.", "—"),
    ], check=("Cases (agent view)", "Create a case. The party roles of table 5.2.2 show. Team and processor are "
              "filled by the rules. Z01 to Z04 can be added by hand.", "—"))
    wb.para("Copy control: since September 2026 all case parties are copied to the service order. Custom roles "
            "without an S/4HANA value mapping can make the replication fail, so Z01 to Z04 are not copied.", size=8.5)

    wb.h2("5.2.3 Code List Restrictions")
    wb.table(["Party role", "Offered only on case types", "✓"], [
        ["Z03 Third-Party Agency", "ZTPJ, ZCMP, ZWQL (" + WX + ")", BOX],
        ["Z04 Contractor / Plumber", "ZBKF (" + WX + "), ZNSV, ZFLD", BOX],
        ["Z05 New Service Customer (only if created)", "ZNSV", BOX],
    ], [2.4, 4.2, 0.4])
    wb.steps([
        (P_CLR, "Select the party role field on **Case**.", "Party role (Case)"),
        ("Code list restriction", "For each row of table 5.2.3, allow the role only on the listed case types.",
         "Rows of table 5.2.3"),
        ("Code list restriction", "Save. Activate if the screen asks for it **[verify in tenant]**.", "—"),
    ], check=("Cases (agent view)", "A ZBIL case does not offer Z03 or Z04 (test SC-CS-15).", "—"))
    wb.box("Notes on party processing", [
        "**Mandatory does not block saving.** The error shows, but the case still saves. Use validations or step "
        "preconditions if a role must be filled.",
        "Only the main relationship is copied. A second authorised representative is added by hand.",
        "The admin needs partyProcessingService, partyProcessingApp and partySchemeApp (Users and Control).",
        "Transport of the party schema by change project needs an SAP ticket. Otherwise enter it again in each "
        "tenant with this checklist (step 11).",
    ], fill="FDF2E9")
    wb.ref("Roles and party schema: the case design. Screens: test tenant walkthrough, 22 December 2026.")

    wb.h2("5.3 Case type to catalog, status schema and party schema (example case types – adapt to the client)")
    wb.table(["Case type", "Catalog to select", "Status schema", "Party schema", "Key features", "Note", "✓"], [
        ["ZADJ", "UC_BP", "ZA", "ZP", "—", "**Build this one first** (step 5.4, row 2) to test the screen", BOX],
        ["ZBIL", "UC_BP", "ZA", "ZP", "—", "", BOX],
        ["ZHBL", "UC_BP", "ZF", "ZP", "—", "May become a category under ZBIL (SC-D16); then it has schema ZA "
         "(no Z2 or Z5)", BOX],
        ["ZPAY", "UC_BP", "ZA", "ZP", "—", "", BOX], ["ZCOL", "UC_BP", "ZA", "ZP", "—", "", BOX],
        ["ZTPJ", "UC_BP", "ZR", "ZP", "—", "May become a category plus a status (SC-D16); then check the schema, "
         "as Z7 is only in ZR", BOX],
        ["ZBPM", "UC_BP", "ZA", "ZP", "—", "", BOX],
        ["ZMOV", "UC_CA", "ZA", "ZP", "—", "", BOX], ["ZACC", "UC_CA", "ZA", "ZP", "—", "", BOX],
        ["ZMTR", "UC_MF", "ZF", "ZP", "—", "", BOX], ["ZFLD", "UC_MF", "ZF", "ZP", "—", "", BOX],
        ["ZNSV", "UC_MF", "ZF", "ZP", "—", "", BOX],
        ["ZINC", "UC_MF", "ZF", "ZP", "Case Hierarchy ON", "Parent and child cases (for example a main break); "
         "Copy Settings in Relationship Settings", BOX],
        ["ZWQL", "UC_RG", "ZR", "ZP", "Forms ON", WX + " – replace for electricity or gas. Intake form", BOX],
        ["ZBKF", "UC_RG", "ZR", "ZP", "—", WX + " – replace for electricity or gas", BOX],
        ["ZCMP", "UC_RG (main) + UC_CA (additional)", "ZR", "ZP", "—", "Only if the screen allows a second catalog "
         "[verify in tenant]. If only one catalog is allowed: link ZCMP to **UC_CA** (UC_RG has no complaint "
         "categories) and record it under SC-D03.", BOX],
    ], [0.6, 1.2, 0.6, 0.6, 0.9, 2.7, 0.4])
    wb.para("ZP is the proposed ID of the case party schema (step 5.2). Code List Restrictions (5.2.3) limit the "
            "roles per case type. Forms ON: case types with intake forms (ZWQL is the water example). Task "
            "Management as needed. Other features off.", size=8.5)

    wb.h2("5.4 Set the catalog, status schema and party schema on each case type")
    wb.seen([
        f"Path: {P_CASETYPES}. Opening a case type shows **\"Case Template <ID>\"**.",
        "Header: Name (ID), Description, Version Description, Version Status (ACTIVE / DRAFT) and a **Self-Service** "
        "toggle. Tabs: **General**, **Case Flow**, **Relationship Settings** and **Translation**.",
        "General › General Settings: **Status Schema**, **Number Range**, **Party Schema**, **Catalog** and "
        "**Resolution Catalog**. The sample template INQY \"Sample Case Type for Invoice Inquiry\" (ACTIVE) has "
        "Status Schema Default, Number Range cxmcase, and Party Schema, Catalog and Resolution Catalog empty.",
        "General › Features Settings (toggles): Case Hierarchy, Task Management, Forms, Business Documents, Business "
        "Information Extraction, Complaint Item (more may follow).",
        "Case Flow: Phases (n) with steps; * = mandatory. INQY has supplier and invoice sample steps in 3 phases "
        "(1 Information Gathering, 2 Review Request, 3 Resolution) plus Case Complete Notification and Send Survey. "
        "Replace them with utility steps.",
        "Relationship Settings › Copy Settings: **Sub Case Creation** and **Copy Case** (select) – the copy "
        "settings for sub-cases and copied cases.",
    ])
    wb.steps([
        ("—", "Check: all four case catalogs are **ACTIVE** (step 3 or 4), the status schemas ZA, ZF and ZR "
              "exist (step 5.1) and the case party schema ZP is saved (step 5.2). Only catalogs set up for Case are "
              "offered. UC_CR is not offered.", "—"),
        (P_CASETYPES, "Try ZADJ first. Select INQY (or another active template). Choose **Copy to New Case Type** "
                      "**[verify the action name]**.", "INQY Sample Case Type for Invoice Inquiry"),
        ("Case Template > header", "Enter Name = the Z code, Description and Version Description. Choose the "
                                   "business units if asked. Keep the case type in **draft**.",
         "Z code from table 5.3 (up to 4 characters)"),
        ("Case Template > header", "Self-Service: **No**. Yes only for case types offered on the customer portal "
                                   "(open point, step 12).", "No"),
        ("General > General Settings", "Set **Status Schema**, **Number Range**, **Party Schema** and **Catalog**. "
         "Leave **Resolution Catalog** empty until decided (step 12).",
         "Table 5.3; Number Range cxmcase (unless the number range decision says otherwise); Party Schema ZP"),
        ("General > General Settings", "ZCMP only: pick UC_RG. If the screen allows a second catalog, add UC_CA. If "
                                       "only one is allowed, pick UC_CA instead and record it under SC-D03. Write "
                                       "what you see.", "Result: ________"),
        ("General > Features Settings", "Case Hierarchy ON for ZINC (parent and child cases). Forms ON for case "
                                        "types with intake forms. Task Management as needed. Others off.",
         "Table 5.3, column Key features"),
        ("Case Flow", "Delete the sample supplier and invoice steps. Build the phases and steps from the case design "
                      "(for example ZWQL: intake, hand-off, resolution). Mark a step mandatory (*) only where needed.",
         f"Per {CG_CASE}"),
        ("Relationship Settings > Copy Settings", "ZINC: set **Sub Case Creation** and **Copy Case**, so child cases "
                                                 "keep the caller as the customer.", "ZINC only"),
        ("Translation", "Add translations if needed.", "SC-D15"),
        ("Case Template", "Save. Select **Activate**. (Close keeps it as a draft.)", "—"),
        ("Cases (agent view)", "Test: create a case of the new type. Open **Category**, the **status** list and the "
                               "party roles.", "Category shows only its catalog; statuses as the schema; parties as "
                               "the party schema"),
        ("—", "Repeat rows 2 to 12 for every case type in table 5.3. Tick table 5.3.", "16 case types (example)"),
    ], check=("Cases (agent view)", "Create one case per catalog (ZADJ, ZMOV, ZFLD, ZWQL). Category shows only that "
              "catalog's categories. The status list matches the schema (tests SC-CS-10, SC-CS-11, SC-CS-17 and "
              "SC-CS-18).", "—"))
    wb.box("Existing active case types", [
        "An active case type cannot get a catalog later: \"You cannot add a catalog later\". Copy it to a new case "
        "type (Copy to New Case Type) and set the catalog, the status schema and the party schema in the draft.",
        "INQY is active with an empty Catalog, so it is only a template to copy (TF-08).",
        "The party schema must exist before the case type is activated (TF-06).",
        "Whether a new draft version of an active case type offers the catalog field is **[verify in tenant]**.",
    ], fill="FDF2E9")
    wb.ref("SG Nov p.474-475 §21.1.1 (copy, select a service catalog, activate); p.489-490 §21.3.2.1. "
           "Screens: test tenant walkthrough, 22 December 2026.")

    # ---------------------------------------------------------------- 5.5 service levels
    wb.h2("5.5 Create the service levels")
    wb.para("Create the six service levels of table 5.5.2 **before** the determination (5.6). All durations are "
            "**TEST values**: the design has no agreed numbers. Replace them when the client agrees its targets.")
    wb.seen([
        "Left list **\"Service levels (n)\"** with a **+** icon. The test tenant already had \"New\", \"Standard SLA\" "
        "and \"SLA_STUDENT_0009\", all INACTIVE. Leave them alone.",
        "Detail: **Service Level Name** (there is no separate ID field: put the ID in the name, for example "
        "\"SL-STD Standard\"), **Status** (INACTIVE until activated), **Object** (Case).",
        "**Targets** table with + and delete icons. Columns: Milestone, Based on, Duration, Additional Hours.",
        "**Operating Hours**: Working Day Calendar and Time Zone. **Working Configuration**: one line per weekday "
        "(Monday …) with From – To, and + for a second time range. Buttons Save and Cancel.",
        "Milestone values are technical names: completionDueOn, initialReviewDueOn, resolutionDueOn, responseDueOn "
        "(table 5.5.1).",
    ])
    wb.steps([
        (P_SL, "Look at \"Service levels (n)\". Write down the existing service levels. Do not change them.",
         "Existing: ________"),
        (P_SL, "Select **+**. Enter the Service Level Name. Put the ID at the start of the name.",
         "Name from table 5.5.2, for example \"SL-STD Standard\""),
        ("Service level > Object", "Select the object.", "Case"),
        ("Targets > +", "Add one row per milestone of table 5.5.2. Select the **Milestone**.",
         "responseDueOn, resolutionDueOn, completionDueOn; initialReviewDueOn optional"),
        ("Targets > Based on", "Select the case created / reported date. Use the same value in every row and every "
                               "service level. If the list shows other names, write them down.",
         "Case created / reported date **[verify in tenant]**: ________"),
        ("Targets > Duration", "Enter the duration. **Days** count working days of the calendar. **Hours** count only "
                               "operating hours.", "Table 5.5.2 (TEST values)"),
        ("Targets > Additional Hours", "Leave empty or enter 0.", "Empty or 0"),
        ("Operating Hours > Working Day Calendar", "Select the business calendar (Monday to Friday, with holidays). "
         "If the list is empty, create the calendar first.", "<business calendar>; SL-URG: 24×7 calendar"),
        ("Operating Hours > Time Zone", "Select the time zone.", "The client's local time zone"),
        ("Working Configuration", "Monday to Friday: From 08:00 To 17:00. Leave Saturday and Sunday empty. Use + on a "
                                  "day only for a second time range.", "08:00–17:00 (client office hours) [confirm]"),
        ("Service level", "Select **Save**. Then **Activate**.", "Status changes from INACTIVE to active"),
        ("—", "Repeat rows 2 to 11 for each row of table 5.5.2.", "6 service levels"),
    ], check=(P_SL, "Six new service levels are active. The existing inactive service levels are unchanged.", "—"))
    wb.box("SAP rules for service levels", [
        "One service level cannot vary by priority. Create separate definitions instead. This is why SL-STD-H exists.",
        "24×7: use a calendar with all 7 days and 12 AM – 12 AM, or leave the operating hours empty.",
        "Days versus hours, example: Monday to Friday 8:00–18:00, case reported Wednesday 15:00. **2 days** = Friday "
        "15:00. **48 hours** = next Wednesday 13:00.",
        "Use days for business targets. Use hours only for short targets.",
    ])
    wb.ref("SG Nov p.480 §21.1.6 (service levels, milestones); p.480-481 (priority, 24×7, days versus hours). "
           "Screens: test tenant walkthrough, 22 December 2026.")

    wb.h2("5.5.1 Milestones")
    wb.table(["Milestone (technical name in the tenant)", "Name in SG Nov p.480", "Used in"], [
        ["responseDueOn", "Due Date for Response", "All six service levels"],
        ["initialReviewDueOn", "Due Date for Initial Review", "Optional (for example SL-REG, if supervisors must review)"],
        ["resolutionDueOn", "Due Date for Resolution", "All six service levels"],
        ["completionDueOn", "Due Date for Completion", "All six service levels"],
    ], [2.4, 2.2, 2.4])

    wb.h2("5.5.2 Six service levels (TEST values – replace when the client agrees targets)")
    wb.table(["Service Level Name", "responseDueOn", "resolutionDueOn", "completionDueOn", "Operating hours", "✓"], [
        ["SL-STD Standard", "1 day", "5 days", "10 days", "Mon–Fri business calendar", BOX],
        ["SL-STD-H Standard – urgent", "4 hours", "2 days", "5 days", "Mon–Fri business calendar", BOX],
        ["SL-URG Urgent 24x7", "1 hour", "8 hours", "24 hours", "24×7 calendar", BOX],
        ["SL-REG Regulatory", "1 day", "Regulator's deadline (e.g. 10 days)", "30 days", "Mon–Fri business calendar", BOX],
        ["SL-FIN Financial", "2 days", "10 days", "15 days", "Mon–Fri business calendar", BOX],
        ["SL-FLD Field", "1 day", "5 days", "10 days", "Mon–Fri business calendar", BOX],
    ], [1.7, 0.95, 1.35, 1.0, 1.6, 0.4])
    wb.para("All durations are **TEST values**. initialReviewDueOn is optional, for example 4 hours for SL-REG if "
            "supervisors must review. Based on: the case created / reported date in every row **[verify in tenant]**.",
            size=8.5)

    # ---------------------------------------------------------------- 5.6 determination
    wb.h2("5.6 Service level determination")
    wb.seen([
        "Header **\"Rules : Service Level Determination\"** with status ACTIVE, the \"Changed On\" date and the user "
        "who changed it. Buttons **Activate**, **Save Active Version** and **View Versions**.",
        "Table **\"Rules (n)\"** with **+** (add row), refresh, a **Show Description** toggle, **Import from Excel**, "
        "**Adapt Columns**, filter and **⋯** (more, for example export).",
        "Default columns: Sequence, Case Type, Priority Code, Source Code, Category Level 1 / Category Level 1 "
        "Display…, and Action (delete, ⇅ sort/move, ⋯). The result column (**Service Level**) is to the right: "
        "scroll right to see it.",
        "The test tenant already had **one active row**: Sequence 1 with * in every column (a catch-all).",
        "The **Category** column is offered (Category Level 1 by default; add Category Level 2 with Adapt Columns). "
        "So rows 1, 3, 5 and 6 of table 5.6.1 (design rules 1, 3, 4 and 4a) can be built (TF-05).",
    ])
    wb.steps([
        (P_SLD, "Before any change: the table is already active and other people may use it in a shared test tenant. "
                "Keep a baseline: use **View Versions** / **Save Active Version**, or export with **⋯**. Tell the "
                "other tenant users before you activate.", "Baseline (version or file): ________"),
        (P_SLD, "Select **Adapt Columns**. Add **Category Level 2** (the rules use level-2 IDs: MF_INC_PLANNED, "
                "RG_WQL_ILLNESS, RG_WQL_FLOW, BP_COL_RECON). Keep Case Type and Priority Code. Keep Source Code (the "
                "channel) as *. Leave Category Level 1 as *.", "Columns of table 5.6.1"),
        (P_SLD, "Select **+**. A row of asterisks is added. Click a * to enter a value. Scroll right and set the "
                "**Service Level**. The fields in one row are combined with AND.", "One row of table 5.6.1"),
        (P_SLD, "Select ✓ on the row. Repeat for every row of table 5.6.1.", "18 tenant rows"),
        (P_SLD, "Check the order. Rows are read top to bottom; the **first match wins**. Specific rows go above general "
                "rows (row 1 before row 2; row 6 before row 7). Use **⇅** to move a row. The existing catch-all row "
                "must end up **last** with result SL-STD.", "Order of table 5.6.1; catch-all row 18 last"),
        (P_SLD, "Select **Save**. Then select **Activate**.", "—"),
        ("Cases (agent view)", "Create new cases for the tests in table 5.6.2. Changes apply only to cases created or "
                               "recalculated afterwards.", "Table 5.6.2"),
    ], check=("Cases (agent view)", "All tests of table 5.6.2 pass. Also tests SC-CS-02, SC-CS-03, SC-CS-04 and "
              "SC-CS-09 (step 10).", "—"))
    wb.box("Checks for the determination table", [
        "Priorities are only **Immediate, Urgent, Normal and Low**.",
        "Case types and service levels must exist and be **active** to appear in the value help.",
        "Changes apply only to cases created or recalculated afterwards.",
        "Keep a baseline (version or export) before every change.",
        "Faster option: **Import from Excel**. First export (⋯) to get the exact column layout, fill in the rows, "
        "then import.",
        "The table is **not** transported by change project. Export and import it as a file (step 11).",
    ])
    wb.ref("SG Nov p.481-482 §21.1.7 (Adapt Columns, rows, first match, activate). Rows: companion design document. "
           "Screens: test tenant walkthrough, 22 December 2026.")

    wb.h2("5.6.1 Determination rows (in this order; example values)")
    wb.table(["Seq", "Case Type", "Priority Code", "Source Code", "Cat. L1", "Cat. L2", "Service Level", "✓"], [
        ["1", "ZINC", "*", "*", "*", "MF_INC_PLANNED", "SL-STD", BOX],
        ["2", "ZINC", "*", "*", "*", "*", "SL-URG", BOX],
        ["3", "ZWQL (" + WX + ")", "*", "*", "*", "RG_WQL_ILLNESS", "SL-URG", BOX],
        ["4", "ZWQL (" + WX + ")", "Immediate", "*", "*", "*", "SL-URG", BOX],
        ["5", "ZCOL", "Immediate", "*", "*", "BP_COL_RECON", "SL-URG", BOX],
        ["6", "ZWQL (" + WX + ")", "*", "*", "*", "RG_WQL_FLOW", "SL-STD [confirm]", BOX],
        ["7", "ZWQL (" + WX + ")", "*", "*", "*", "*", "SL-REG", BOX],
        ["8", "ZCMP", "*", "*", "*", "*", "SL-REG", BOX],
        ["9", "ZBKF (" + WX + ")", "*", "*", "*", "*", "SL-REG", BOX],
        ["10", "ZADJ", "*", "*", "*", "*", "SL-FIN", BOX],
        ["11", "ZFLD", "Immediate", "*", "*", "*", "SL-URG", BOX],
        ["12", "ZMTR", "Immediate", "*", "*", "*", "SL-URG", BOX],
        ["13", "ZNSV", "Immediate", "*", "*", "*", "SL-URG", BOX],
        ["14", "ZFLD", "*", "*", "*", "*", "SL-FLD", BOX],
        ["15", "ZMTR", "*", "*", "*", "*", "SL-FLD", BOX],
        ["16", "ZNSV", "*", "*", "*", "*", "SL-FLD", BOX],
        ["17", "*", "Urgent", "*", "*", "*", "SL-STD-H", BOX],
        ["18", "*", "*", "*", "*", "*", "SL-STD (existing catch-all row, moved last)", BOX],
    ], [0.4, 1.15, 0.8, 0.65, 0.5, 1.3, 1.7, 0.4])
    wb.para("Why the order matters: the first matching row wins. Specific rows must be above general rows: row 1 "
            "before row 2, and row 6 before row 7. Row 18 is the catch-all and must be last.", size=8.5)
    wb.para("The design has **12 rules**; the tenant has **18 rows**, because rules 5, 7 and 8 need one row per case "
            "type. Rule 1 = row 1; rule 2 = row 2; rule 3 = row 3; rule 3a = row 4; rule 4 = row 5; rule 4a = row 6; "
            "rule 5 = rows 7–9; rule 6 = row 10; rule 7 = rows 11–13; rule 8 = rows 14–16; rule 9 = row 17; "
            "rule 10 = row 18.", size=8.5)

    wb.h2("5.6.2 Determination tests")
    wb.table(["#", "Create a case with", "Expected service level", "Pass / Fail"], [
        ["1", "ZINC + MF_INC_PLANNED", "SL-STD (row 1)", ""],
        ["2", "ZINC + any other category", "SL-URG (row 2)", ""],
        ["3", "ZADJ", "SL-FIN (row 10)", ""],
        ["4", "ZWQL + RG_WQL_ILLNESS (" + WX + ")", "SL-URG (row 3)", ""],
    ], [0.4, 3.0, 2.4, 1.2])

    wb.h2("5.7 Case routing to team")
    wb.steps([
        (P_RTT, "Set up the rules table with **Adapt Columns**.", "Case type, Category, Division, Language, Account class; result Team"),
        (P_RTT, "Add one row per routing rule. Select the confirm icon after each row.", f"Rows and teams from {CG_CASE}"),
        (P_RTT, "Select **Activate**.", "—"),
    ], check=("Cases (agent view)", "A new case of each catalog lands in the expected team queue.", "—"))
    wb.ref(f"SG Nov p.483-484 §21.1.9. Team values are a client decision ({CG_CASE}), not in the design document.")

    # ============================================================ 6
    wb.h1("6. Phone interaction and Phone call")
    wb.para("The live CTI call (phone interaction) and the stored Phone Call activity use the same catalog: UC_CR, "
            f"object type Phone (86). The CTI provider itself is built with the CTI integration guide of the {CTIP}.")
    wb.steps([
        (P_ROLES, "Business Roles. Check the agent roles have business service **phoneService** "
                  "and **ctiService**. Check the admin role has the CTI admin app. Add what is missing (CTI guide).",
         "Agents: app phone (phoneService), app cti (ctiService). Admin: app ctiAdmin"),
        (P_CATDEF, "Open UC_CR. Check that **Phone call** is ticked.", "UC_CR: Phone call ticked"),
        (P_CATDEF, "Open UC_BP, UC_CA, UC_MF and UC_RG. Check that Phone call is **not** ticked. "
                   "Also check the catalogs that were already in the tenant (step 0.1). "
                   "If two catalogs have Phone call, the agent must first pick a catalog.", "Only UC_CR has Phone call"),
        (P_LIW, "Check that the provider and an **active** Phone channel exist. "
                "(Some connectors use " + P_CTI + " instead: SC-D11.)",
         f"Provider {CTIP}, ID <provider ID, e.g. CTI_CC> (Proposal); channel CTI_VOICE or PHONE (SC-D11); "
         "Identify Customer By Phone (Proposal) [verify in tenant]"),
        (P_GEN, "Tick the options. Save.", "Create Activity from Interaction - Inbound; - Outbound; Open Agent Desktop"),
        ("Case (agent view) > Call button > Log Call", "**Before** you add call results: open the call result drop-down and "
         "write down the delivered values. Check whether **Callback Required** is delivered.", "Delivered: ________"),
        (P_CALLRES, "Choose Add. Enter Code and Description. Save. Repeat for each row of table 6.1. "
                    "Skip Z03 if Callback Required is already delivered.", "Table 6.1 (Proposal)"),
        ("Agent desktop (dummy adapter)", "Send NOTIFY then ACCEPT. Accept the call. Open **Session Information**.",
         "—"),
        ("Session Information", "Check: Category shows the UC_CR reasons and no catalog drop-down. "
         "Pick a reason. Add notes. End the call.", "CR_BILL"),
        ("Phone Call activity", "Open the activity on the timeline. Check category and call result are stored.", "—"),
        ("Case > Call button > Log Call", "Enter the call details. Pick the reason if the window shows Category "
         "[verify in tenant]. Select a call result. If Callback Required, enter the callback date and time. Add notes. Save.",
         "CR_BILL, Z01; then a second call with Callback Required"),
    ], check=("Case timeline", "Both logged calls show with reason, result and (second call) callback date.", "—"))
    wb.box("Caution: note types on Phone Call", [
        "Do not assign the project's own note types (for example customer, internal and migration note types) to "
        "Phone Call during this step. A note type assignment cannot be removed after the first note is created. If "
        "reuse across entities is restricted, a note type assigned to one entity cannot be used for others. Check this "
        "with the owner of the notes configuration first. **[verify in tenant]**",
    ], fill="FDF2E9")
    wb.ref("SG Nov p.390-391 §19.1.1-19.1.3; p.301 (catalog selection); p.431-432 §19.6 (Session Information); "
           "p.1031-1032 §53.1-53.1.2 (phoneService, ctiService); p.1032 §53.1.1 (call results); p.1033 §53.1.3 (CTI Configuration); p.1034 §53.3 (Log Call); p.381-382 (note types).")
    wb.h2(f"6.1 Call results (Proposal, confirm in {BPD_CR})")
    wb.table(["Code", "Description", "Note", "✓"], [
        ["Z01", "Resolved", "", BOX], ["Z02", "Case created", "", BOX],
        ["Z03", "Callback required", "Skip if \"Callback Required\" is delivered", BOX],
        ["Z04", "Transferred", "", BOX], ["Z05", "Abandoned / dropped", "", BOX],
        ["Z06", "Wrong number", "", BOX], ["Z07", "Voicemail left (outbound)", "", BOX],
    ], [0.7, 2.2, 3.4, 0.7])
    wb.para("Code format is [verify in tenant]. If the tenant does not accept Z01, write the format used here: ________", size=8.5)

    # ============================================================ 7
    wb.h1("7. Chat")
    wb.box(f"Do this step only if chat from the {CTIP} is licensed (SC-D10)", [
        "If chat is not in scope at go-live, mark this step \"Not applicable\" and go to step 8.",
    ])
    wb.steps([
        (P_ROLES, "Business Roles. Open the agent role (and other chat agent roles). Add business service **Chat** and its app. "
                  "Add messageInteraction. Save. Activate.",
         "sap.crm.service.chatService; app chatInteraction; app messageInteraction"),
        (P_LIW, "Select the add icon in the channel table. Add the portal chat channel. Set Active on.",
         "ID CHAT_PORTAL; Type Chat; Identify Customer By Email (Proposal) [verify in tenant]"),
        (P_LIW, "Add the website chat channel. Set Active on.",
         "ID CHAT_WEB; Type Chat; Identify Customer By Email (Proposal)"),
        (P_CSP, "Check that the provider domain is a script source (normally done for phone).", f"{CTIP} domain"),
        (P_GEN, "Check the automatic activity options are ticked. Save.", "Create Activity from Interaction - Inbound / Outbound; Open Agent Desktop"),
        (P_CATDEF, "Open UC_CR. Check **Chat** is ticked. Check no other catalog has Chat ticked, including the "
                   "catalogs that were already in the tenant (step 0.1).", "Only UC_CR has Chat"),
        ("Agent desktop (dummy adapter)", "Send a chat on CHAT_PORTAL. Accept it.",
         "No error \"Failed to create interaction\""),
        ("Session Information", "Open Category. Pick a reason. End the chat.", "CR_HBL"),
    ], check=("Chat activity", "Chat activity is saved with the reason. Only UC_CR reasons were offered.", "—"))
    wb.ref("SG Nov p.285 (chatService); p.390-391 §19.1.1-19.1.3; p.432; p.442-444 §19.7.2; p.1033 (CSP).")

    # ============================================================ 8
    wb.h1("8. Letter interaction")
    wb.para("With option A there is **nothing to configure in the catalogs** for letters. SG Nov p.899 lists catalogs "
            "only for Case, Phone, Chat and Email. The utility categorizes the **case** that the letter belongs to. "
            "Tenant finding TF-01: the test tenant also offers **Letter Interaction** as a catalog entity. So letters "
            "may be able to carry a contact reason directly. This is part of decision SC-D09.")
    wb.steps([
        (P_CATDEF, "Open UC_CR and look at \"Used With\". Write down whether Letter Interaction is offered "
                   "(test tenant: offered, TF-01). Do **not** tick it until SC-D09 is decided.", "Result: ________"),
        ("Case (agent view)", "Option A (default): open or create the case. Attach the scanned letter with the "
                              "correspondence attachment type. Set case type and category.",
         "ZBIL, BP_BILL_EXPL, attachment type <e.g. ZCOR>"),
        ("Case (agent view)", "Outbound letters: request the letter from the case. S/4HANA sends it.", "<letter type, e.g. L02>"),
    ], check=("Case", "The case has the category and the scanned letter.", "—"))
    wb.h2("8.1 Only if option C is chosen (SC-D09)")
    wb.steps([
        ("User profile > Settings > Users and Control > Roles", "Open the agent role in detail view. Details tab > "
         "Business Services > Search and Add Business Services. Add the letter interaction service.", "Agent role"),
        ("Role > Apps List", "Search for and add the letter interaction app. Save. Activate.", "—"),
        ("—", "Repeat for other roles that log letters.", "Roles: ________"),
        ("Case detail view", "Create a letter interaction by attaching a scanned image. Screen path [verify in tenant].",
         "ZBIL case"),
    ], check=("Case", "Letter interaction is linked to the case. It has no category field. The case has the category.", "—"))
    wb.para("Do not add the outbound letter mashup unless the client uses SAP Document Presentment by OpenText "
            "(client decision).", size=8.5)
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
         "Agent role"),
        ("Properties", "Select the category field(s). Tick Required. If the Role-Based Attributes check boxes offer no "
         "Required, write it down and ask SAP in the ticket (SC-D02). [verify in tenant]",
         "Category Level 1 and Level 2. Field names [verify in tenant]"),
        ("Editor", "Select Save.", "—"),
        ("—", "Repeat rows 2 to 6 for entity **Phone Call**.", "Category; agent role"),
        ("—", "Repeat rows 2 to 6 for entity **Chat Interaction** (only if step 7 was done).", "Category; agent role"),
        ("Agent desktop and case", "Run tests SC-CS-05, SC-PI-03, SC-PC-03, SC-CH-03.", "—"),
        ("Reports", "If a save is **not** blocked (for example in the Session Information panel), use the fallback report.",
         "Fallback report \"Contacts without a reason\"; target below 5 % (Proposal)"),
    ], check=("—", "The agent role cannot save a case, call or chat without a category, or the gap is covered by the "
              "fallback report.", "—"))
    wb.ref("SG Nov p.144-146 §11.3 (entities, restricted availability, limits); p.146-147 §11.3.1 (Role-Based Attributes); "
           "p.139 §11.2.7 (Validations, the alternative).")

    # ============================================================ 10
    wb.h1("10. Test checklist")
    wb.para("Run in the test tenant after steps 1 to 8 (step 9 tests when step 9 is done). "
            "Write Pass or Fail, the date and your initials. Full test list: test sections of the companion design document. "
            "Replace water-example values (ZWQL, RG_WQL_ILLNESS, ZW4) with the client's own when the commodity is not water.")
    tests = [
        ("SC-CS-01", "Create case type ZADJ in draft. Open the catalog field.", "Only case catalogs are offered. UC_CR is not offered."),
        ("SC-CS-02", "Create a ZADJ case. Open Category.", "Only Billing & Payments categories show. SL-FIN is set."),
        ("SC-CS-03", "Create a ZINC case with MF_INC_PLANNED.", "SL-STD (row 1 before row 2)."),
        ("SC-CS-04", "Create a ZWQL case with RG_WQL_ILLNESS (" + WX + ").", "SL-URG; WQ code = ZW4."),
        ("SC-CS-09", "Create a ZINC case with a category other than MF_INC_PLANNED.", "SL-URG (row 2)."),
        ("SC-CS-10", "Create a ZWQL case (" + WX + "). Open the status list.", "Z6 Regulatory Review is offered (schema ZR)."),
        ("SC-CS-11", "Create a ZBIL case. Open the status list.", "Z6 and Z7 are not offered (schema ZA)."),
        ("SC-CS-12", "Set a ZTPJ case (schema ZR) with a service level to Z7, then to 04. Watch the service level due dates.",
         "Write whether Z7 and 04 pause the service level clock [verify in tenant]."),
        ("SC-CS-13", "Create a case for a tenant's account that has a property manager. Add party role Z01.",
         "Z01 can be added by hand. It is filled automatically only after relationship types exist (5.2.1)."),
        ("SC-CS-14", "On a case with a team and a processor, change the team.", "The processor is cleared."),
        ("SC-CS-15", "Create a ZBIL case. Open the party role list.", "Z03 and Z04 are not offered (5.2.3)."),
        ("SC-CS-16", "Add a second Z01 to a case. Save.", "Unique error shows; the case still saves."),
        ("SC-CS-17", "Create a ZHBL case. Open the status list.", "Z2 and Z5 are offered; Z3 and Z7 are not (schema ZF)."),
        ("SC-CS-18", "Create a ZTPJ case. Open the status list.", "Z3 and Z7 are offered (schema ZR)."),
        ("SC-CS-19", "Create a ZINC case. Create a sub-case from it.",
         "The sub-case is a child of the ZINC case and keeps the caller as the customer (Case Hierarchy, Copy Settings)."),
        ("SC-CS-05", "Save a case with no category as an agent role user (after step 9).", "Save is blocked."),
        ("SC-CS-06", "Look at ZTEST_A_1 (deactivated in 1.1 row 4). Try to activate it again. Create a new ZT01 case.",
         "Not selectable. Cannot be activated again. Write what the old ZT01 case shows."),
        ("SC-CS-07", "Import the same catalog files in TEST. Transport case type ZADJ by change project.",
         "Case type in TEST finds UC_BP by display ID."),
        ("SC-CS-08", "Create a ZCMP case. Check the catalogs offered.", "RG categories plus CA categories if a second catalog works; else CA categories only (SC-D03)."),
        ("SC-PI-01", "Dummy adapter sends NOTIFY then ACCEPT.", "Screen pop; phone call activity created."),
        ("SC-PI-02", "Open Category in Session Information.", "Only UC_CR reasons; no catalog drop-down."),
        ("SC-PI-03", "End a call with no reason as an agent role user (after step 9).", "Save blocked, or the call appears in the fallback report."),
        ("SC-PC-01", "Open a case; Log Call; pick reason CR_BILL and result Z01.", "Phone Call on the case timeline with category and result."),
        ("SC-PC-02", "Log Call with \"Callback Required\".", "Date and time are requested; follow-up task created (if built)."),
        ("SC-PC-03", "Save Log Call with no reason as an agent role user (after step 9).", "Save blocked."),
        ("SC-CH-01", "Send a chat from the dummy adapter (CHAT_PORTAL). Agent accepts.",
         "Inbound chat activity with start time and external reference. No error."),
        ("SC-CH-02", "In Session Information, open Category.", "Only UC_CR reasons show. No catalog drop-down."),
        ("SC-CH-03", "End and save the chat with no reason as an agent role user (after step 9).", "Save is blocked, or the chat appears in the fallback report."),
        ("SC-LT-01", "In Catalog Definition, open \"Used With\" for UC_CR.",
         "Letter Interaction may be offered (TF-01) but is not ticked. Ticked: " + UC_CR_ENTITIES + "."),
        ("SC-LT-02", "Option A: create a ZBIL case, attach a scanned letter with the correspondence attachment type, set BP_BILL_EXPL.",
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
        ["Status dictionary and status schemas", "Change project scope [verify in tenant]. If not, repeat step 5.1 by "
         "hand with the same codes **before** the case types are transported.", BOX],
        ["Party roles, party schema, code list restrictions", "Party schema by change project only with an SAP "
         "ticket. Otherwise enter step 5.2 again by hand in each tenant (same codes), **before** the case types "
         "are transported. Party roles and code list restrictions: change project scope [verify in tenant].", BOX],
        ["Call results, widget settings, dynamic properties, extension fields", "Change project scope [verify in tenant]. "
         "If not, repeat steps 6, 7 and 9 by hand.", BOX],
        ["Organizational units", "Must have the same IDs in source and target before the case type initial load.", BOX],
        ["Stories and reports", "Rebuilt in each tenant.", BOX],
    ], [2.1, 4.4, 0.5])
    wb.steps([
        (P_IMPORT, "Import the catalog files in the target tenant (step 4, simulation first). Activate.", "Same files as the test tenant"),
        (P_CATDEF, "Compare the Catalog Display IDs with the test tenant.", "UC_BP, UC_CA, UC_MF, UC_RG, UC_CR"),
        (P_SL, "Create the service levels as in step 5.5 (same names, agreed values instead of TEST values).",
         "SL-STD, SL-URG, SL-REG, SL-FIN, SL-FLD, SL-STD-H"),
        (P_PSCHEMA, "If the party schema is not in the change project: enter step 5.2 again now, before the case "
                    "type load.", "ZP (proposed ID); Z01–Z04 (Z05 if created); table 5.2.2"),
        ("Change project", "Run the initial load for the case service first, then for case type. "
                           "Note: drafts of case types in the target are replaced.", "—"),
        (P_SLD + " / Case Routing to Team", "Import the TSV exports from the test tenant. Activate.", "TSV files"),
        ("—", "Repeat steps 6, 7 (if chat) and 9 where they are not in the change project.", "—"),
    ], check=("Target tenant", "Run tests SC-CS-02, SC-CS-07, SC-PI-02, SC-PC-01 in the target tenant.", "—"))
    wb.ref("SG Nov p.1062 §56.5.7 (catalog display IDs, decision tables, service levels, initial load order).")

    # ============================================================ 12
    wb.h1("12. Open points and tenant findings")
    wb.para("These client decisions do not block the build in the test tenant. They must be closed before PRD. "
            "SC-D01, SC-D02, SC-D03, SC-D07, SC-D09, SC-D10, SC-D11, SC-D14 and SC-D16 are in 0.3. "
            "The IDs are the same as in the decision table of the companion design document.")
    wb.table(["ID", "Open point (client decision)", "Affects"], [
        ["SC-D04", "Water quality extras (WQ codes for RG_WQL_CLOUDY, RG_WQL_PARTICLE) and the low-pressure boundary "
                  "(" + WX + "; for electricity or gas, the equivalent quality and safety topics)", "Step 3.4, 5.6.1"],
        ["SC-D05", "Complaint categories: 3 or 9 (plus CA_CMP_OTH)", "Step 3.2"],
        ["SC-D06", "Claim, bill correction and budget billing: category or new case type", "Steps 3, 5"],
        ["SC-D08", "Does the interaction category copy into a case created from Linked Items?", "Steps 6, 7"],
        ["SC-D12", "Call Result versus <interaction outcome field> and the callback date", "Step 6.1"],
        ["SC-D13", "Automatic interaction creation (measure 4 weeks first)", "—"],
        ["SC-D15", "Second language translation (for example Spanish)", "Steps 2, 3, 4"],
        ["SC-D17", "Restricted visibility of sensitive categories (illness, regulator-referred)", "Step 3"],
        ["SC-D18", "Mapping of legacy CRM history to the new IDs", "Migration"],
        ["Status Z3", "Keep Z3 Pending Approval (set by autoflow from the approval status) or use the approval status only.", "Steps 5.1, 5.3"],
        ["Status Z8", "Is \"Cancelled = Z8\" decided? Only then add Z8 to the dictionary and the three schemas.", "Step 5.1"],
        ["SLA values", "Service level durations in 5.5.2 are TEST values. The client must agree the real targets "
                       "(response, resolution, completion; regulator's deadline for SL-REG) and office hours.",
         "Steps 5.5, 11"],
        ["Party role Z05", "Is a New Service Customer role on ZNSV confirmed? Only then add Z05 and its code list "
                           "restriction.", "Step 5.2"],
        ["Relationship types", "Create relationship types for property manager and authorised representative, so "
                               "Z01 and Z02 fill automatically. Store the relationships on the accounts (migration "
                               "or agent maintenance).", "Step 5.2.1"],
        ["Party schema transport", "Raise the SAP ticket for transport by change project, or re-enter by hand.",
         "Steps 5.2, 11"],
        ["Resolution catalog", "Proposal: the resolution codes R1–R8 from the case design as a separate resolution "
                               "catalog, picked in Resolution Catalog on the case types. Verify in the tenant how to "
                               "create it (Catalog Definition, entity offered for resolution).", "Step 5.4 (TF-07)"],
        ["Self-Service case types", "Which case types are offered on the customer portal (Self-Service = Yes)? All "
                                    "others No.", "Step 5.4"],
    ], [0.8, 4.7, 1.5])
    wb.h2("12.1 Tenant findings")
    wb.table(["ID", "Date", "Finding", "Action until decided", "Affects"], [
        ["TF-01", "22 December 2026", "The test tenant's catalog entity list offers **Letter Interaction** and "
         "**In-Person Interaction**, although SG Nov p.899 lists only Case 2886, Phone 86, Chat 1976 and Email 39 "
         "as object types. So letters may be able to carry a contact reason directly.",
         "UC_CR entities = " + UC_CR_ENTITIES + " (walk-in contacts). Letter Interaction **not** ticked. Case **not** "
         "ticked. Decide under SC-D09.", "Steps 2, 4.1, 8; SC-D09"],
        ["TF-02", "22 December 2026", "Only two relationship types exist in the test tenant: \"Belongs to contact "
         "team\" and \"Belongs to Marriage Partnership\". None fits property manager or authorised party.",
         "Fill Z01 and Z02 by hand until new relationship types exist.", "Step 5.2"],
        ["TF-03", "22 December 2026", "Standard role **1020 Authorized Party** has category Contract Release "
         "Authorized Party (release against a sales contract). It is not a privacy \"authorised to act for the "
         "customer\" role.", "Create Z02 and name it \"Authorised Representative\", so agents do not confuse it "
         "with 1020.", "Step 5.2"],
        ["TF-04", "22 December 2026", "Error \"Relationship role is missing\" when Source Party is set without a "
         "Relationship Type.", "Fill both or leave both empty.", "Step 5.2"],
        ["TF-05", "22 December 2026", "The service level determination table offers the **Category** column "
         "(Category Level 1 by default; Category Level 2 can be added with Adapt Columns). The table already had one "
         "active catch-all row (* in every column). Closed: the earlier open check on the Category column.",
         "Build all 18 rows of table 5.6.1, including the category rows (design rules 1, 3, 4 and 4a). Move the "
         "catch-all row last.", "Step 5.6"],
        ["TF-06", "22 December 2026", "The case type General tab has a **Party Schema** field: the party schema is "
         "chosen per case type. This corrects the earlier rule \"one party schema for all cases, not per case type\".",
         "Create one case party schema (ZP, proposed ID) and pick it on all case types. Code List Restrictions limit "
         "Z03, Z04 and Z05. Create it before the case types are activated.", "Steps 5.2, 5.4"],
        ["TF-07", "22 December 2026", "The case type has a **Resolution Catalog** field.",
         "Proposal: R1–R8 from the case design as a separate resolution catalog [verify in tenant how to create it: "
         "Catalog Definition, entity offered for resolution]. Leave the field empty until decided.", "Steps 5.4, 12"],
        ["TF-08", "22 December 2026", "Sample case type INQY is ACTIVE with an empty Catalog. A catalog cannot be "
         "added to an active case type.", "Copy INQY to a new case type and set the catalog in the draft.", "Step 5.4"],
        ["TF-09", "22 December 2026", "INQY uses Number Range **cxmcase**, the standard case number range.",
         "Keep cxmcase unless the number range decision says otherwise.", "Step 5.4"],
        ["TF-10", "", "Write further findings here.", "", ""],
    ], [0.55, 0.85, 2.65, 2.0, 0.95])
    wb.h2("Notes from the build")
    for _ in range(6):
        p = doc.add_paragraph("_" * 95); p.paragraph_format.space_after = Pt(8)

    # ============================================================ appendix
    wb.h1("Appendix A. Quick reference of settings paths")
    wb.table(["Setting", "Path", "Step", "Ref (SG Nov)"], [
        ["Business roles", P_ROLES + " > Business Roles (drop-down)", "1, 5.2, 6, 7", "p.274"],
        ["Catalog Definition", P_CATDEF, "2, 3, 6, 7, 8", "p.496"],
        ["Data Import and Export", P_IMPORT, "4, 11", "p.811, p.814"],
        ["Status Dictionary", P_STATDICT, "5.1", "—"],
        ["Status Schema", P_STATSCHEMA, "5.1, 5.4", "—"],
        ["Party Roles", P_PROLES, "0.1, 5.2", "—"],
        ["Party Schema", P_PSCHEMA, "5.2, 5.4, 11", "—"],
        ["Code List Restrictions", P_CLR, "5.2", "—"],
        ["Case Types", P_CASETYPES, "5.4", "p.474"],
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
