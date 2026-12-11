# -*- coding: utf-8 -*-
"""NNWW - generate the 8 consolidated BPD drafts (v0.1) in the Nammiai BPD Template v1.0.

Each draft is a filled copy of the template (cover, header / footer, TOC and pre-formatted tables kept).
Content comes from the BPD catalogue, Solution Design, Workshop Pack, Case Management design, Security
design, Development Specifications and the shared SAFe backlog.

Usage: python build_nnww_scv2_bpd_drafts.py
"""
import nnww_sop_register as SOPR
import os, sys, copy, re
from docx import Document
from docx.shared import Inches
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.table import Table
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import nnww_scv2_safe_backlog as BL
import nnww_scv2_alignment as A
import nnww_enrich as EN

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TEMPLATE = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Nammiai BPD Template v1.0.docx"
OUTDIR = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "BPD Drafts")
FIG = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2")
os.makedirs(OUTDIR, exist_ok=True)
DATE = "11 December 2026"
VER = "v0.2"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SD = load("build_nnww_scv2_solution_design.py", "# ============================================================== helpers")
CAT = load("build_nnww_scv2_bpd_catalogue.py", "# ---------------------------------------------------------------- SAFe backlog")
WP = load("build_nnww_scv2_bpd_workshop_pack.py", "# ------------------------------------------------------------------ legacy objects per BPD")
CM = load("build_nnww_scv2_case_mgmt_extensibility.py", "# ================================================================= document")
SEC = load("build_nnww_scv2_security_roles_design.py", "# ================================================================== document")
# alignment of 11 Dec 2026: service levels from Configuration Guide v1.4; AMI alert channels out of SvC scope; Z8 Cancelled (5.0.0N)
_CH = {"ZHBL": "Phone, e-mail", "ZMTR": "Phone, e-mail", "ZBPM": "S/4 event (D4)"}
CM["CASE_TYPES"] = [tuple(A.realign(v) for v in (c[:3] + (_CH.get(c[0], c[3]),) + c[4:6] + (A.CASE_TYPES[c[0]][2],) + c[7:])) for c in CM["CASE_TYPES"]]
if not any(st[0] == "Z8" for st in CM["STATUS"]):
    CM["STATUS"] = list(CM["STATUS"]) + [("Z8", "Cancelled", "Completed", "Not assigned", "Optional in every schema – created in error or wrong case type (Configuration Guide 5.0.0N, 5.0.0Q)")]
DEV = {d[0]: d for d in SD["DEVS"]}
DEV.update(BL.EXTRA_DEVS)
PROC = {p[0]: p for _, _, pl in SD["PROCESSES"] for p in pl}
CONS, BYID = CAT["CONSOLIDATED"], CAT["BYID"]
BACKLOG = BL.build_backlog(CONS, BYID, DEV, PROC)
SAP_OBJ, fit, WS, Q = WP["SAP_OBJ"], WP["fit"], WP["WS"], WP["Q"]
REG = SD["REG"]

# ---------------------------------------------------------------- BPD-specific draft content
PAIN = {
    "BPD-01": ["Customer data is maintained in ECC and CRM 7.0 and kept aligned by CRM middleware, with 18 custom tools to reprocess BDocs and resynchronise addresses, locks and technical master data (#230–#247)",
               "24 custom programs maintain USPS city / street / postal-code data and correct address inconsistencies (#176–#205)",
               "Duplicate business partners and inconsistent address usage require manual clean-up",
               "357,078 customers are not yet converted to business partners (SAP Readiness Check) – a prerequisite for S/4HANA",
               "Contract-account mass changes rely on custom reports (#293–#303)"],
    "BPD-02": ["Moves need CRM screens plus custom programs to create turn-on / turn-off / install-meter orders (#213, #217–#220) and 7 ECC workflows (#72–#78)",
               "Hydrant, bankruptcy, landlord and mass moves are handled with separate custom tools",
               "SEW portal moves are processed by a custom program (#380) with separate rules from agent moves",
               "AMI valve open / close on moves depends on the custom AMI-BR3 layer and Sentryx API programs"],
    "BPD-03": ["The CRM 7.0 Interaction Center is customised with dashboards that launch ECC transactions (#206, #208, #215, #216, #225, #229)",
               "Interaction records are created in bulk by batch reports and alert priority is a modification (#221)",
               "Follow-up work is not tracked with service levels, routing or approvals [to confirm with NNWW]",
               "The phone system and IVR are being replaced and need a new SAP interface (Attachment A §1.5)"],
    "BPD-04": ["Billing questions require jumping from CRM to ECC billing and finance dashboards (#206, #216 – High complexity)",
               "Adjustment and follow-up letters are produced by custom programs (#304–#315)",
               "Billing exceptions are monitored with a custom report (#323)"],
    "BPD-05": ["Payments arrive through SEW portal, SEW IVR, counter and ACH, with manual reconciliation (#377) and manual card-payment posting (#386, #389)",
               "PromisePay plans are exchanged through custom files (#289–#292) and balances are not shown together on the bill",
               "Reconnection after payment depends on custom AMI-BR3 tools; HRSD cut-offs arrive by SFTP / API custom interfaces"],
    "BPD-06": ["Field orders are created in ECC and sent to Clevest by custom RFC programs (#343–#346); agents have no order status in CRM",
               "Service-order dashboards and mass-update tools are custom (#390–#397)",
               "AMI meter alerts arrive in daily files (#13) and are not linked to customer contact"],
    "BPD-07": ["Water-quality notifications are exchanged with Clevest by custom RFC (#36, #38) without a customer case",
               "35,031 backflow letters and 24,230 LCRR communications a year (RFP §1.2) are managed outside a structured case process",
               "Regulatory evidence is stored separately from the customer record [to confirm]"],
    "BPD-08": ["The 13 CSR letters are produced by custom programs (#304, #306–#315, #318, #319)",
               "SEW portal integration uses custom interfaces and programs (#47–#59, #380–#389)",
               "The new IVR needs a new SAP interface (Attachment A §1.5)"],
}
LEGAL = {
    "BPD-01": ["City records and privacy policy: no full SSN stored; identification masked [confirm applicable Virginia privacy requirements]"],
    "BPD-02": ["NNWW service rules and deposit policy [confirm applicable Virginia utility regulations]"],
    "BPD-03": ["Retention of interactions and cases per City records policy [confirm Virginia Public Records Act schedule]"],
    "BPD-04": ["N/A – to be confirmed in workshop"],
    "BPD-05": ["PCI DSS – no cardholder data in SAP systems (card payments on the SEW hosted page)",
               "NNWW disconnection policy incl. weather guard and critical-need holds [confirm applicable Virginia regulations]"],
    "BPD-06": ["N/A – to be confirmed in workshop"],
    "BPD-07": ["EPA Lead and Copper Rule Revisions (LCRR) – customer notification and service-line inquiries",
               "Safe Drinking Water Act and Virginia Department of Health requirements for water-quality complaints [confirm specific sections]",
               "Cross-connection / backflow program requirements [confirm specific sections]"],
    "BPD-08": ["Customer communication and consent rules for e-mail / SMS [confirm]"],
}
EXC = {
    "BPD-01": [("Replication error between SCv2 and S/4", "Failed integration message", "Auto – monitoring alert"), ("Possible duplicate customer", "Duplicate check on save", "Manual")],
    "BPD-02": [("No move order rule found", "BRFplus returns no action", "Auto – BPEM"), ("AMI connection-status change failed", "Negative Sentryx response", "Auto – BPEM"), ("Move-in without meter", "S/4 move-in check", "Auto – BPEM")],
    "BPD-03": [("E-mail to case failed", "Case auto-creation monitor", "Auto"), ("S/4 event could not create case", "Integration retries exhausted", "Auto – alert")],
    "BPD-04": [("Billing outsort / implausible read needing customer contact", "S/4 billing / meter-reading check", "Auto – BPEM → ZBPM case")],
    "BPD-05": [("Payment clarification / returned payment", "Payment lot processing", "Auto – BPEM"), ("Remote reconnect not confirmed", "No valve-open confirmation", "Auto – BPEM")],
    "BPD-06": [("AMI leak / continuous-flow event", "Sentryx event", "Auto – BPEM → case"), ("Service-order replication failure", "SCv2 ↔ S/4 message error", "Auto – monitoring"), ("Clevest completion error", "Confirmation rejected", "Auto – BPEM")],
    "BPD-07": [("N/A", "Regulatory follow-up handled in cases", "—")],
    "BPD-08": [("Portal / IVR request rejected", "S/4 business-rule error", "Auto – case"), ("Letter request failed", "S/4 output error", "Auto – request status")],
}
RULES = {
    "BPD-01": ["S/4HANA is the system of record for business partners; SCv2 changes replicate to S/4", "Addresses are USPS-validated at entry", "Bank data shown masked; changes logged and reviewed", "Only billing and collections roles maintain locks"],
    "BPD-02": ["Move dates must fall within the configured threshold; backdating per NNWW policy", "Order type or AMI action is determined by BRFplus – agents do not create move orders manually", "Deposit waivers need approval", "Same rules apply to agent, portal and mass moves"],
    "BPD-03": ["A case is created only when the request is not completed at first contact", "Every case has a type, category and service level", "Approvals are parallel only (SAP restriction); requester never approves own request", "Closed cases cannot be reopened – a new linked case is created"],
    "BPD-04": ["Invoice reversal requires a reason code", "Credits above the threshold need approval before posting", "Every posting is traceable to a case"],
    "BPD-05": ["No card data is entered in SCv2 – SEW hosted page only", "Promise-to-pay and instalment rules per NNWW policy", "Remote reconnect only when the disconnection document is carried out and payment conditions are met"],
    "BPD-06": ["Customer-requested field work starts as an SCv2 service order; system-generated orders stay in S/4", "Cancellation in SCv2 withdraws the Clevest job", "Chargeable work is billed from the maintenance service order"],
    "BPD-07": ["Regulatory cases require supervisor review before completion", "Forms capture technical facts only – no personal data (SAP restriction)", "Evidence retained per regulation"],
    "BPD-08": ["Letters are produced by S/4 output management and logged in correspondence history", "AI-drafted e-mails are reviewed by the agent before sending", "Portal and IVR use the same S/4 rules as agents"],
}


def ref_tables(bpd):
    """Reference tables (code / description) for the design section."""
    ct = {c[0]: c for c in CM["CASE_TYPES"]}
    mine = [c for c in CM["CASE_TYPES"] if any(c[0] in BYID[ch][5] for ch in next(x for x in CONS if x[0] == bpd)[2])]
    out = []
    if bpd == "BPD-03":
        out.append(("Case types", [(c[0], f"{c[1]} – {c[2]}") for c in CM["CASE_TYPES"]]))
        out.append(("Case statuses", [(s[0], f"{s[1]} ({s[2]} / {s[3]}) – {s[4]}") for s in CM["STATUS"]]))
        out.append(("Service levels", [(s[0], f"{s[1]}: {s[2]} – {s[3]}") for s in CM["SLAS"]]))
        out.append(("Resolution techniques", [(r[0], f"{r[1]} – {r[2]}") for r in CM["RES"]]))
        out.append(("Forms, notes, attachments and library", [(a[0], a[1]) for a in CAT["DESIGN_AREA"]]))
    elif mine:
        out.append(("Case types used", [(c[0], f"{c[1]} – {c[2]} (resolution {c[4]}; service level {c[6]})") for c in mine]))
    if bpd == "BPD-01":
        out.append(("Relationship and document types (proposed)", [("Z-REL", "Landlord–Tenant, Property Manager of, Authorised Party for, Critical-Need Contact for"),
                                                                   ("ZOWN / ZDTH / ZBNK", "Ownership or lease proof, death certificate, bankruptcy order (attachment types)")]))
    if bpd == "BPD-02":
        out.append(("Move order determination – actions (D1, BRFplus Z_CS_MOVE_SO_DET)", [
                    ("TURN_ON / TURN_OFF", "Field order when a meter is installed at the device location"), ("INSTALL", "Install-meter order when no meter is installed"),
                    ("NONE", "No order needed"), ("Hydrant", "Hydrant install / remove handled by the remediated S/4 hydrant program (D2)"),
                    ("AMI", "AMI connection-status logic removed – AMI / MDM integration is outside the SvC scope (Inventory v2.0)")]))
    if bpd == "BPD-06":
        out.append(("Service order types (proposed)", [("ZLK", "Leak investigation"), ("ZMT", "Meter test"), ("ZTO", "Turn-on / off on request"), ("ZPF", "Pressure / flow check"),
                    ("ZWQ", "Water-quality visit"), ("ZNC", "New connection (chargeable)"), ("ZMS", "Meter size change"), ("ZHY", "Hydrant meter")]))
    if bpd == "BPD-08":
        out.append(("E-mail drafter prompts (AI Configuration Design)", [("P01–P06", "High bill, payment arrangement, move-in, water quality, complaint, leak alert")]))
    return out


# ---------------------------------------------------------------- template helpers
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def set_par_text(p, text, italic=False):
    text = A.realign(text)
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)
    for r in p.runs:
        r.italic = italic


def set_cell(cell, text):
    paras = cell.paragraphs
    for extra in paras[1:]:
        extra._p.getparent().remove(extra._p)
    lines = str(text).split("\n")
    set_par_text(paras[0], lines[0])
    anchor = paras[0]._p
    for line in lines[1:]:
        np_ = copy.deepcopy(anchor)
        anchor.addnext(np_)
        anchor = np_
        set_par_text(Paragraph(np_, cell._parent), line)


def replace_in_par(p, old, new):
    if old in p.text:
        set_par_text(p, p.text.replace(old, new))


class Draft:
    def __init__(self):
        self.doc = Document(TEMPLATE)
        body = self.doc.element.body
        self.els = list(body.iterchildren())
        self.proto = {k: copy.deepcopy(self.els[i]) for k, i in
                      dict(resp=50, ctrl=52, term=55, code=62, flow=70, frice=91, exc=95, dec=99, bullet=40, normal=42).items()}
        # remove instructions (13–29) and everything from the first Heading 1 (34) to before sectPr
        for i in list(range(13, 31)) + list(range(34, len(self.els) - 1)):
            body.remove(self.els[i])
        self.body = body

    def _append(self, el):
        self.body.insert(len(self.body) - 1, el)
        return el

    def h(self, text, level):
        return self.doc.add_paragraph(text, style=f"Heading {level}")

    def p(self, text, italic=False):
        el = self._append(copy.deepcopy(self.proto["normal"]))
        par = Paragraph(el, self.doc._body)
        set_par_text(par, text, italic)
        return par

    def bullet(self, text):
        el = self._append(copy.deepcopy(self.proto["bullet"]))
        set_par_text(Paragraph(el, self.doc._body), text)

    def table(self, key, rows, header=None):
        tbl = copy.deepcopy(self.proto[key])
        t = Table(tbl, self.doc._body)
        trs = tbl.findall(W + "tr")
        tmpl = trs[1]
        for tr in trs[1:]:
            tbl.remove(tr)
        if header:
            for c, v in zip(t.rows[0].cells, header):
                set_cell(c, v)
        for r in rows:
            nr = copy.deepcopy(tmpl)
            tbl.append(nr)
        t = Table(tbl, self.doc._body)
        for ri, r in enumerate(rows, start=1):
            for c, v in zip(t.rows[ri].cells, r):
                set_cell(c, v)
        self._append(tbl)
        self.doc.add_paragraph("")

    def picture(self, path, caption):
        self.doc.add_picture(path, width=Inches(6.3))
        self.p(caption, italic=True)


# ---------------------------------------------------------------- build each BPD
TERMS_EXTRA = [("NNWW", "Newport News Waterworks"), ("SCv2", "SAP Service Cloud Version 2 (with Utilities add-on)"), ("CPI", "SAP Cloud Integration (SAP Integration Suite)"),
               ("MSO", "S/4HANA Service maintenance service order"), ("PM", "SAP Plant Maintenance order"), ("AMI", "Advanced Metering Infrastructure (Mueller Sentryx)"),
               ("SLA", "Service level agreement"), ("SEW", "Smart Energy Water – customer portal and payments"), ("IVR", "Interactive voice response"), ("CVI", "Customer / vendor integration (BP conversion)")]
KEEP_TERMS = {"BP", "BPD", "BPEM", "BRF", "CA", "CRB", "CSR", "FICA", "FRICE-W", "FS", "S/4", "TMD", "TS"}
TYPE_LETTER = {"E": "E", "E/I": "E", "I": "I", "X": "E", "W": "W", "F": "F", "R": "R", "C": "C"}
CMPLX = {"Low": "L", "Medium": "M", "High": "H"}

term_proto_rows = [[c.text for c in r.cells] for r in Table(Draft().proto["term"], None).rows[1:]]
files = []
for x in CONS:
    bid, title = x[0], x[1]
    chs = [BYID[c] for c in x[2]]
    procs = [p for c in chs for p in c[4]]
    B = BACKLOG[bid]
    e = B["epic"]
    devs = [st["ref"] for st in B["stories"] if st["type"] == "Enabler story"]
    used = []
    for c in chs:
        for d in [t.strip() for t in c[7].split(",")]:
            if A.is_master(d) and d not in used:
                used.append(d)
    dr = Draft()
    doc = dr.doc
    # cover and file table
    cover = {"[Insert Client Name]": "Newport News Waterworks", "[Insert Project Description]": "SAP S/4HANA Utilities and SAP Service Cloud V2 Implementation",
             "[Insert Project Code Name (if applicable)]": "CRM 7.0 Replacement – RFP #26-2778-1108",
             "[BPML Process ID]  –  [Business Process Name]": f"{bid}  –  {title}", "[Functional Area, e.g. Billing]": "Customer Service – SAP Service Cloud V2"}
    for par in doc.paragraphs[:12]:
        for k, v in cover.items():
            replace_in_par(par, k, v)
    ft = doc.tables[0]
    fname = f"BPD {bid[-2:]} {title} {VER}"
    for r, v in zip(ft.rows, [fname, DATE, DATE, "Nammiai Solution Team [author name]"]):
        set_cell(r.cells[1], v)
    for par in doc.sections[0].header.paragraphs:
        replace_in_par(par, "[Insert Document Title]", f"{bid} {title}")
    doc.core_properties.title = f"BPD {bid} {title}"
    doc.core_properties.author = "Nammiai"

    # 1 overview
    dr.h("Business Process Overview", 1)
    dr.p(f"This BPD describes how Newport News Waterworks (NNWW) will run its {title} processes in SAP Service Cloud Version 2 (SCv2) with SAP S/4HANA Utilities. "
         f"It covers {len(chs)} process area(s) and {len(procs)} processes: " + "; ".join(f"{c[1]}" for c in chs) + ".")
    dr.p("All of the utility specific functions of S/4HANA (S/4), in concert with the Control Center component of Service Cloud V2, are collectively referred to in this document as the SAP Customer Relationship and Billing solution, or simply CRB.")
    dr.p(BL.hyp_text(e["hyp"]))
    ENR = EN.get(bid)
    for t in ENR.get("overview_additions", []):
        dr.p(t)
    dr.h("Current Pain Points for NNWW", 2)
    for t in PAIN[bid]:
        dr.bullet(t)
    dr.h("Key Process Steps Covered", 2)
    dr.p("The processes covered here will be detailed in the process flow section below.")
    for pid in procs:
        dr.bullet(f"{pid} {PROC[pid][1]}")
    dr.h("Associated SAP Model Processes", 3)
    dr.p("NNWW does not use the SAP Model Company; the SAP standard SCv2 / S/4 objects each process is associated with are listed instead.")
    dr.table("code", [(pid, SAP_OBJ[pid]) for pid in procs], header=["Process", "SAP standard object / process"])
    dr.h(f"Benefits of {title}", 2)
    for o in e["outcomes"]:
        dr.bullet(o)
    for c in chs:
        dr.bullet(BL.FEATURES[c[0]][1])
    dr.h("Responsible Parties", 2)
    dr.table("resp", [("NNWW Business Process Owner", f"[Name] – {x[3]}"), ("NNWW Lead", f"[Name] – co-approver: {x[4]}"), ("Nammiai Functional Lead", "[Name]"),
                      ("Subject Matter Experts", "[NNWW and Nammiai SMEs]"), ("Key User Group", ", ".join(sorted({w[4] for w in WS[bid]})))])
    dr.h("Document Control", 2)
    dr.table("ctrl", [("0.1", "Draft for NNWW review – BPD Catalogue v1.4, design package and reference-adapted process detail", "26 September 2026", "Nammiai"),
                      ("0.2", "Aligned with Configuration Guide v1.4 (16 case types, routing, statuses, priorities, approvals, alerts) and the development master list D1–D9, G10–G12 (BPD Catalogue v1.5, Solution Design v1.2)", DATE, "Nammiai"),
                      ("0.3", "[NNWW review comments incorporated]", "[Date]", "[Author]"), ("1.0", "[Final – approved]", "[Date]", "[Author]")])
    dr.h("Terminology", 2)
    terms = [("NNWW", "Newport News Waterworks")] + [tuple(r) for r in term_proto_rows if r[0] in KEEP_TERMS] + [t for t in TERMS_EXTRA if t[0] != "NNWW"]
    dr.table("term", sorted(set(terms), key=lambda t: t[0]))

    # 2 design
    dr.h("Business Process Design", 1)
    for c in chs:
        dr.h(c[1], 2)
        dr.p(c[3])
        for pid in c[4]:
            pr = PROC[pid]
            dr.h(f"{pid} {pr[1]}", 3)
            dr.p(f"{pr[3]}. Fit to standard: {fit(pr)}" + (f"; development {pr[4]}." if pr[4] not in ("—", "") else ".")
                 + (f" Replaces legacy objects {pr[5]}." if pr[5] not in ("—", "New", "") else ""))
        dr.p(f"Key design decisions to confirm: {c[8]}.", italic=True)
    dr.h("Configuration Decisions (Configuration Guide v1.4)", 2)
    dr.p("Decisions already taken in the Configuration Guide v1.4 that this BPD confirms. Case types follow the Configuration Guide 5.0.0H / 5.0.0Q build sheet.")
    dr.table("code", [(t, f"{d_} ({w})") for t, d_, w in A.BPD_DECISIONS[bid]], header=["Topic", "Decision (Configuration Guide section)"])
    for name, rows in ref_tables(bid):
        dr.h(name, 2)
        dr.table("code", rows)

    # 3 flows
    dr.h("Business Process Flows", 1)
    figs = {"BPD-02": ("fig3_move_in.png", "Move-in with automatic service order and AMI valve open"),
            "BPD-03": ("fig_case_resolution.png", "Case lifecycle and resolution techniques"),
            "BPD-06": ("fig_service_order_flow.png", "Service order from SCv2 through S/4HANA Service, PM and Clevest")}
    stories = {st["ref"]: st for st in B["stories"] if st["type"] == "User story"}
    for i, pid in enumerate(procs):
        pr, st = PROC[pid], stories[pid]
        role = BL.STORIES[pid][0]
        dr.h(f"{pid} {pr[1]}", 2)
        dr.p(st["text"])
        dr.h("Process Flow Diagram", 3)
        if i == 0 and bid in figs:
            dr.picture(os.path.join(FIG, figs[bid][0]), f"Figure – {figs[bid][1]}")
        else:
            dr.p("[Process flow diagram to be inserted after the fit-to-standard workshop.]", italic=True)
        dr.h("Process Flow Steps", 3)
        ac = BL.STORIES[pid][3][0]
        er = EN.flow_rows(bid, pid)
        if er:
            dr.table("flow", er)
            continue
        dr.table("flow", [("10", "Start – " + ac[0][0].upper() + ac[0][1:], "N/A", ""),
                          ("20", f"{role} requests: {BL.STORIES[pid][1]}", SAP_OBJ[pid], role),
                          ("30", pr[3], "SCv2 / S/4 standard" + (f" + {pr[4]}" if pr[4] not in ("—", "") else ""), "System"),
                          ("40", ac[2][0].upper() + ac[2][1:], SAP_OBJ[pid], "System"),
                          ("50", "End", "N/A", "")])

    # 4 controls
    dr.h("Business Process Controls", 1)
    dr.p("As part of the implementation of this BPD at NNWW, certain internal and external business rules must be adhered to, as well as how the data entered or updated by this BPD will be managed.")
    dr.h("Business Rules", 2)
    for t in RULES[bid] + ENR.get("business_rules", []):
        dr.bullet(t)
    dr.h("Legal / Regulatory Requirements", 2)
    for t in LEGAL[bid]:
        dr.bullet(t)
    dr.h("Audit Control Points", 2)
    dr.h("Completeness of the Data", 3)
    dr.bullet("Mandatory fields and validations on save (SCv2 custom logic, SC-X04); guided-flow steps must be completed before the case or move can complete")
    dr.h("Validity of the Data", 3)
    dr.bullet("Code lists and value mappings aligned with S/4; S/4 dry-run / service validations reject invalid data")
    dr.h("Accuracy of the Data", 3)
    dr.bullet("S/4HANA remains the system of record; replicated data reconciled via integration monitoring; changes logged in SCv2 and ISU_C4C_V2_AUDIT")
    dr.h("Restricted Access to the Data", 3)
    roles = [r for r in SEC["ROLES"] if r[0] not in ("Z_ADMIN", "Z_INTEGRATION_ADMIN")]
    dr.bullet("Access by SCv2 business role and organisational unit (Security, Roles and Identity Design): " + ", ".join(r[0] for r in roles))
    if ENR.get("controls"):
        dr.h("Key Process Controls", 2)
        dr.table("code", [(c["control"], f"{c.get('type', '')} – {c.get('description', '')}") for c in ENR["controls"]], header=["Control", "Type and description"])
    if ENR.get("reports"):
        dr.h("Reports and Monitoring", 2)
        dr.table("code", [(r["report"], f"{r.get('purpose', '')}\nFrequency: {r.get('frequency', '')} | Audience: {r.get('audience', '')}") for r in ENR["reports"]], header=["Report / monitor", "Purpose, frequency and audience"])
    if ENR.get("data_notes"):
        dr.h("Master Data Considerations", 2)
        for t in ENR["data_notes"]:
            dr.bullet(t)

    # 5 impacts
    dr.h("Business Process Impacts", 1)
    dr.h("FRICE-W Inventory", 2)
    dr.p("All of the FRICE-W objects identified for this BPD are listed in the table below and represent the totality of all FRICE-W objects documented for NNWW at the time of sign-off of this BPD. Any FRICE-W object identified after final sign-off will be managed within NNWW's backlog tool and not within this document.")
    dr.table("frice", [(TYPE_LETTER[DEV[d][1]], f"{DEV[d][2]} – {DEV[d][3]}", CMPLX[DEV[d][5]], d + (" (owned here)" if d in devs else " (owned by another BPD)")) for d in used] or [("—", "No FRICE-W objects", "—", "—")])
    leg = sorted({k for p in procs for k in SD["nums"](PROC[p][5]) if k in REG} if "nums" in SD else set())
    dr.h("Exception Management Impacts", 2)
    dr.p("As part of normal processing for this BPD at NNWW, there will be occasions when processing cannot be completed as expected. When this occurs, a BPEM case or integration alert directs the activity to the appropriate team.")
    dr.table("exc", EXC[bid] + [(x["exception"], x.get("trigger", ""), x.get("handling", "") + (f" (owner: {x['owner']})" if x.get("owner") else "")) for x in ENR.get("exceptions", [])])
    # existing NNWW SOPs that this BPD replaces or changes (NNWW SOP register, see NNWW_SOP_to_SCv2_BPD_Alignment)
    sops = SOPR.for_bpd(bid)
    dr.h("Existing NNWW SOPs Impacted", 2)
    if sops:
        cnt = {k: sum(1 for x in sops if x[5] == k) for k in SOPR.DISP}
        dr.p(f"{len(sops)} current NNWW Standard Operating Procedures map to this BPD: " + "; ".join(f"{v} {k}" for k, v in cnt.items() if v) +
             ". SCv2 and SCv2+S4 SOPs are rewritten as work instructions for the future-state steps of this BPD; S4 SOPs stay with the S/4HANA back office "
             "(rewritten for S/4HANA 2025); CC SOPs stay with the Zoom contact-centre platform; CONFIRM items are resolved in the workshop.")
        dr.table("exc", [(f"SOP {x[0]} – {x[2]}", f"{x[4]}; {x[5]} – {SOPR.DISP[x[5]]}", x[6]) for x in sops],
                 header=["Current SOP", "SCv2 process / disposition", "Future-state fit"])
    else:
        dr.p("No current NNWW SOP maps to this BPD. The procedures for this process area are written new from the signed BPD.")
    dr.h("Design Decisions / Assumptions", 2)
    dr.p("For the implementation of this BPD at NNWW, certain decisions or assumptions have been made. These take into consideration industry best practices, Nammiai's experience in implementing CRB, and regulatory requirements that NNWW is compelled to adhere to.")
    decs = [("Decision", "SAP standard first: SCv2 Utilities add-on, S/4 standard and configuration; NNWW logic only in released extension points (clean core)"),
            ("Decision", "S/4HANA is the system of record; SCv2 stores only replicated identifying data and owns interactions and cases")]
    decs += [("To confirm", c[8]) for c in chs]
    decs += [("Assumption", f"{x[3]} approves this BPD" + (f"; {x[4]} co-approves" if x[4] != "—" else ""))]
    dr.table("dec", decs)

    # appendices
    dr.h("Appendix A – Agile Backlog (SAFe 6)", 1)
    dr.table("code", [("Epic", f"{B['epic_id']} {e['name']}"), ("Hypothesis", BL.hyp_text(e["hyp"])), ("Business outcomes", "; ".join(e["outcomes"])),
                      ("Leading indicators", "; ".join(e["leading"])), ("MVP", e["mvp"]), ("NFRs", "; ".join(e["nfr"]))], header=["Element", "Content"])
    dr.table("code", [(f"{st['id']}\n({st['ref']})", st["text"] + "\nAcceptance criteria:\n" + BL.gwt(st["ac"])) for st in B["stories"]],
             header=["Story", "User / enabler story and acceptance criteria"])
    dr.h("Appendix B – Open Questions for NNWW", 1)
    dr.p("Answers are captured in the pre-workshop questionnaire and reflected in version 0.2 of this BPD.", italic=True)
    oq = [q[1] for q in Q[bid]] + ENR.get("open_questions", [])
    oq += [f"SOP {x[0]} '{x[2]}': {x[6]}" for x in SOPR.for_bpd(bid) if x[5] == "CONFIRM"]
    dr.table("code", [(f"{bid[-2:]}.{i + 1}", q) for i, q in enumerate(oq)], header=["Q", "Question"])

    # refresh TOC on open
    st_el = doc.settings.element
    if st_el.find(qn("w:updateFields")) is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        st_el.append(uf)
    path = os.path.join(OUTDIR, fname + ".docx")
    try:
        doc.save(path)
        files.append(path)
        print(path)
    except PermissionError:
        print("SKIPPED (file open in Word):", path)
