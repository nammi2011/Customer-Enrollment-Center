import sys, collections
import rm_data as D
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

out_docx, out_xlsx = sys.argv[1], sys.argv[2]
VER, DATE = "1.14", "2026-12-08"
import rm_apps as A
import json as _json
_B = {o["tid"]: o["basis"] for o in _json.load(open("svc_cat.json", encoding="utf-8"))}
BASIS = lambda t: _B.get(t, "SAP (Set-Up Guide)" if t in ("–", "") else "Not in tenant list")
BASIS_TXT = "Basis = where the service description comes from: SAP = SAP's List of Business Services or the Add-On for Utilities guide; Inferred = from the technical name and related documentation – confirm in the tenant; SAP (not in screenshots) = in SAP's list but not seen in the tenant screenshots – confirm the service exists; SAP (Set-Up Guide) = mandatory / default service named in the SAP Set-Up Guide."
BFILL = {"SAP": "E2EFDA", "Inferred": "FFF2CC", "SAP (not in screenshots)": "FCE4D6", "SAP (Set-Up Guide)": "E2EFDA"}
rows = D.load()
RS = D.role_services(rows)
_order = list(collections.OrderedDict((k, None) for d in rows for k in d['svcs'] if k in RS))
APPROWS, NOAPP, XS = A.app_rows(RS, _order)
FITC = collections.Counter(d["fit"] for d in rows)
FILLS = {"STD": "E2EFDA", "CONF": "FFF2CC", "GAP": "F8CBAD", "NU": "D9D9D9"}

# ---------------------------------------------------------------- Word helpers
def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hexcolor); tcPr.append(shd)

def rep_hdr(row):
    trPr = row._tr.get_or_add_trPr(); el = OxmlElement("w:tblHeader"); el.set(qn("w:val"), "true"); trPr.append(el)

def put(cell, text, bold=False, size=8.5, center=False):
    cell.text = ""; p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
    if center:
        p.alignment = 1
    r = p.add_run(str(text)); r.bold = bold; r.font.size = Pt(size)

def table(hdrs, data, widths, fill="0E6E6E", size=8.5, first_bold=True, center_from=None, fitcol=None):
    tb = doc.add_table(rows=1, cols=len(hdrs)); tb.style = "Table Grid"; tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    rep_hdr(tb.rows[0])
    for i, h in enumerate(hdrs):
        c = tb.rows[0].cells[i]; put(c, h, True, size, center_from is not None and i >= center_from)
        c.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("FFFFFF"); shade(c, fill)
    for row in data:
        cells = tb.add_row().cells
        for j, v in enumerate(row):
            put(cells[j], v, first_bold and j == 0, size, center_from is not None and j >= center_from)
        if fitcol is not None and row[fitcol] in FILLS:
            shade(cells[fitcol], FILLS[row[fitcol]])
    for r in tb.rows:
        for i, w in enumerate(widths):
            r.cells[i].width = Cm(w)
    doc.add_paragraph()
    return tb

def bullets(items):
    for it in items:
        doc.add_paragraph(it, style="List Bullet")

doc = Document()
sec = doc.sections[0]
sec.orientation = WD_ORIENT.LANDSCAPE
sec.page_width, sec.page_height = Cm(27.94), Cm(21.59)
sec.left_margin = sec.right_margin = Cm(1.5); sec.top_margin = sec.bottom_margin = Cm(1.5)
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10)
for name, size, col in (("Heading 1", 15, "0B3D91"), ("Heading 2", 12, "0E6E6E")):
    s = doc.styles[name]; s.font.size = Pt(size); s.font.color.rgb = RGBColor.from_string(col); s.font.name = "Calibri"
fp = sec.footer.paragraphs[0]
fp.add_run(f"SC V2 Business Role Matrix v{VER}   |   Page ").font.size = Pt(8)
for kind, text in (("begin", None), (None, "PAGE"), ("end", None)):
    run = fp.add_run(); run.font.size = Pt(8)
    if kind:
        el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), kind); run._r.append(el)
    else:
        el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = text; run._r.append(el)

p = doc.add_paragraph(); r = p.add_run("SAP Service Cloud V2 for Utilities – Business Role Matrix"); r.bold = True; r.font.size = Pt(22); r.font.color.rgb = RGBColor.from_string("0B3D91")
p = doc.add_paragraph(); r = p.add_run("Migrated from the C4C role matrix 'C4C Roles For Businesses 5.22.2018_v2.xlsx'"); r.italic = True; r.font.size = Pt(12)
doc.add_paragraph(f"Version {VER} · {DATE} · Draft for role workshop · Companion workbook: 'SC V2 Business Role Matrix v{VER}.xlsx'")
table(["Item", "Detail"], [
    ("Source", "C4C Roles For Businesses 5.22.2018_v2.xlsx – sheet 'C4C Roles' (90 function/action rows × 16 roles, S/4HANA transaction and notes) and hidden sheet 'C4C' (work center / view inventory, no assignments)."),
    ("Reference", "Business Services – Features and Role Capabilities – SAP Service Cloud V2 for Utilities v1.2 (service catalogue, A/W/R codes, base roles AG, BC, TL, DS, KU, SA); Business Services in SAP Service Cloud V2 for Utilities v1.1 (164 services from the tenant); Contract Account Page Layouts and Assignment Rules Configuration Guide (layouts, default visibility, precedence, transport); SAP Set-Up Guide 'Users and Control' (scv2 roles.pdf, SAP Help Portal, generated 2026-12-08) – business users, business roles, mandatory and default services, restriction rules, copy role, Sign In as Another User, List of Business Services."),
    ("Version history", "v1.0 (2026-12-07): matrix migrated from the 2018 C4C role matrix. v1.1 (2026-12-08): Locks tab rows (invoicing, dunning, payment locks) aligned with the Utilities Configuration Guide; checked against the SAP Set-Up Guide – service IDs verified (Source column in section 5), Change History and Autoflow services mapped, appointments moved to Global Calendar, mandatory vs default services, admin role services, SAP role rules (section 6), restriction design (section 7), build steps with role copy and Sign In as Another User. v1.2 (2026-12-08): Basis column (SAP / Inferred / SAP (not in screenshots)) added to the Excel Role Matrix and Role Services sheets and to sections 5 and 5.1; Basis legend. v1.3 (2026-12-08): apps per role from the Business Services and App List v1.1 – utilities and support services added to the roles (5.3), App List per role with UI app IDs (5.4), apps by role summary (5.5), services without an own app (5.6); new Excel sheet 'Role Apps'. v1.4 (2026-12-08): Contract Account tab visibility per role (5.7) – page layouts, assignment rules, tab × role matrix, Central card actions and decisions; Business Alerts added to the role services (Exceptions tab); new Excel sheet 'CA Tabs'. v1.5 (2026-12-08): 5.8 step-by-step implementation of the page layouts and assignment rules (prerequisite service, layouts, rules by business role ID, assignment, adaptation, precedence, transport with Change Project); Page Layouts and Assignment Rules service in the administrator role (5.2). v1.6 (2026-12-08): aligned with the 'Contract Account Page Layouts and Assignment Rules Configuration Guide' – layout sequence for multi-role users, default visibility of tabs and controls, Premises and Contracts tab, control × layout table (Disconnection Documents, Open Items Reverse / Deferral, Create Invoice / Invoice Reversal, Bank Data actions), Exceptions and Bank Data per the guide, Extensibility service prerequisite, field attributes vs layout conditions, transport limits, verification tests; matrix rows 8 and 9 (Bill Reversal, Create Invoice) moved from gap to confirm. v1.7 (2026-12-08): 5.9 Extensibility functions and their role impact (what each System Settings > Extensibility function does, scope per role or tenant-wide, business service, transport, decisions); extensibility services added to the administrator role; new Excel sheet 'Extensibility'. v1.8 (2026-12-08): 5.10 Extensibility scope (Solution Design 6.3, RFP traceability) and its role impact – each in-scope extension with the business services the roles need and which roles get it; decisions EXT-D05 to D07; new Excel sheet 'Ext Scope'. v1.9 (2026-12-08): 5.11 Analytics stories and widgets per role (Solution Design 6.5) – NNWW stories R01–R06, SAP standard stories, home-page widgets, story design, S/4 R05; decisions ANA-D01 to D05; new Excel sheet 'Analytics'. v1.10 (2026-12-08): 5.12 AI features and services per role (AI Configuration Design v1.1) – generative AI, Predictive AI suggestions, topic analyzer, model administration, E-mail Drafter prompt-to-role assignment (max 3 roles per prompt); decisions AI-D01 to D05; new Excel sheet 'AI'. v1.11 (2026-12-08): 5.12 aligned with AI Configuration Design v1.3 – Text Editing added; E-mail Drafter standard prompts and unassigned prompts for all roles (AI-D04 updated); Joule moved to 'confirm entitlement' (SKU 8019164 = AI Units, AI-D06); AI-D01 updated with SAP's activation note. v1.12 (2026-12-08): 5.12 aligned with AI Configuration Design v1.4 – where CSRs type: Global Search and fuzzy search row (all roles, not AI), Business Information Extraction on manually created cases to test, Joule as the only natural-language search route; decisions AI-D07 (fuzzy fields) and AI-D08 (manual cases); intro updated. v1.13 (2026-12-08): 5.12 aligned with AI Configuration Design v1.5 and the Text Prompting and Search Design v1.0 – Search for Utilities Objects work center (AI-D09); GenAI business service proposed for administrator and case-working roles (AI-D01); E-mail Drafter and Business Information Extraction in phase 2; Joule enablement and allowed roles in phase 3. v1.14 (2026-12-08): 5.12 aligned with AI Configuration Design v1.6 and the AI-Assisted Master Data Creation Design v1.0 – non-AI duplicate check as go-live fallback (administrator service sap.crm.service.duplicateCheckService), CSR confidence bands, custom Joule skill for prompt-to-record customer creation in phase 3; decisions AI-D10 to AI-D12; Business Interaction Intelligence meeting briefs as a phase-3 option for business desk roles (AI-D13)."),
    ("Result", f"{len(rows)} legacy rows mapped: {FITC['STD']} standard, {FITC['CONF']} standard area to confirm in the tenant, {FITC['GAP']} not in SC V2 standard (S/4HANA or extension), {FITC['NU']} retired. 16 SC V2 business roles proposed with {len(RS)} matrix-driven business services, {len(A.EXTRA)} utilities / support services (5.3) and the baseline services; {len(APPROWS)} apps in the App List of which {sum(1 for r in APPROWS if r[4] == 'Business')} business apps (5.4)."),
    ("Status", "Draft. Role assignments (x) are carried over unchanged from the 2018 matrix; the business confirms them in the role workshop. 'Confirm' rows are checked in the tenant before the role build."),
], [4.0, 20.9])
doc.add_paragraph("Contents: 1 C4C to SC V2 concepts · 2 Role mapping · 3 Fit summary · 4 Function matrix by facet · 5 Business services and apps per role · 6 SAP rules for business roles · 7 Restriction design · 8 Gaps and decisions · 9 Build steps in the tenant · Appendix A Work center mapping · Appendix B Legend")

doc.add_heading("1. From C4C roles to SC V2 business roles", level=1)
doc.add_paragraph("In C4C, access was granted by work centers and views, with facets (screen tabs) and actions inside them. In SC V2, access is granted by business services (data and actions) and their apps (screens). The 2018 matrix rows therefore become a business service with an access level in each role.")
table(["C4C (2018 matrix)", "SAP Service Cloud V2", "Where it is set"], [
    ("Business role", "Business role (Active, Admin switch, assigned business users)", "User and Access Management > Business Roles"),
    ("Work center / work center view", "Business service + its apps (App List)", "Role > Business Services, Role > App List"),
    ("Facet (screen tab)", "Tab or section of the object, delivered by the service and enabled in Utilities Admin Settings", "Role > App List; System Settings > Utilities"),
    ("Action: Display", "Service with Write access = No Access (R)", "Role > Business Services > access"),
    ("Action: Create / Edit / Cancel", "Service with Read/Write (W)", "Role > Business Services > access"),
    ("Access restrictions", "Read/write restriction rules (employee, org unit, territory)", "Role > Business Services > restrictions"),
    ("S/4HANA transaction", "S/4HANA service called by the add-on (isu_c4c_v2_*) – user still needs S/4HANA authorizations only for functions kept in S/4HANA", "S/4HANA PFCG role"),
    ("Utilities > Customer Search", "Agent Desktop identification (customer, contract account, premise ID)", "agentDeskService"),
], [5.5, 12.4, 7.0])

doc.add_heading("2. Role mapping – C4C roles to SC V2 business roles", level=1)
doc.add_paragraph("Each column of the 2018 matrix becomes one SC V2 business role. Base template = the role in the Features document whose service set it starts from. Counts are taken from the 2018 assignments.")
rm_rows = []
for i, (code, name, rid, base) in enumerate(D.ROLES):
    n = sum(1 for d in rows if d["marks"][i]); w = sum(1 for d in rows if d["marks"][i] and d["access"] == "W")
    g = sum(1 for d in rows if d["marks"][i] and d["fit"] == "GAP")
    rm_rows.append((code, name, rid, base, n, w, g))
rm_rows[0] = rm_rows[0][:4] + ("all (admin)", "all", "–")
table(["Code", "C4C role", "Proposed SC V2 role ID", "Base template", "Functions", "Of which write", "In S/4HANA (gap)"], rm_rows, [1.3, 7.2, 5.0, 4.7, 2.0, 2.2, 2.5])
doc.add_paragraph("Administrator: the 2018 matrix has no ticks for this column – the administrator role gets all services with the Admin switch on, including Utilities Admin Settings (commonIntegrationService) so that the Utilities card appears in System Settings.")

doc.add_heading("3. Fit summary", level=1)
fs = collections.OrderedDict()
for d in rows:
    fs.setdefault(d["facet"], collections.Counter())[d["fit"]] += 1
table(["C4C facet", "Rows", "Standard", "Confirm", "Gap", "Retire"],
      [(f, sum(c.values()), c["STD"], c["CONF"], c["GAP"], c["NU"]) for f, c in fs.items()] + [("Total", len(rows), FITC["STD"], FITC["CONF"], FITC["GAP"], FITC["NU"])],
      [8.0, 2.5, 3.0, 3.0, 3.0, 3.0], center_from=1)

doc.add_page_break()
doc.add_heading("4. Function matrix by facet", level=1)
doc.add_paragraph("Same rows and role ticks as the 2018 matrix. Acc = access needed in SC V2 (R read, W read/write). Fit: STD standard, CONF confirm in tenant, GAP not in SC V2 standard, NU retire. Role codes: see section 2.")
for facet in fs:
    doc.add_heading(facet, level=2)
    data = []
    for d in rows:
        if d["facet"] != facet:
            continue
        svc = ", ".join(D.S[k][0] for k in d["svcs"]) if d["fit"] not in ("GAP", "NU") else "–"
        data.append([f"{d['func']} – {d['action']}", d["screen"], svc, d["access"], d["fit"]] + [d_m for d_m in d["marks"][1:]])
    table(["Function – action", "SC V2 screen / tab", "Business service", "Acc", "Fit"] + D.CODES[1:], data,
          [4.3, 5.0, 3.6, 0.8, 1.1] + [0.67] * 15, size=7, first_bold=False, center_from=3, fitcol=4)

doc.add_page_break()
doc.add_heading("5. Business services and apps per role", level=1)
doc.add_paragraph("Derived from the matrix: a service gets W in a role if any ticked row needs write, otherwise R. A = admin (Admin switch on). Rows that are GAP or retired add no service. Set Write access = No Access for R.")
order = list(collections.OrderedDict((k, None) for d in rows for k in d["svcs"] if k in RS))
SRC = lambda t: "Guide" if t in D.SVC_SOURCE_GUIDE else "Tenant"
data = [[D.S[k][0].replace(" (confirm ID in tenant)", ""), D.S[k][1], SRC(D.S[k][1]), BASIS(D.S[k][1])] + [RS[k].get(c, "") for c in D.CODES] for k in order]
doc.add_paragraph("Source: Guide = technical name confirmed in the SAP Set-Up Guide's List of Business Services; Tenant = taken from the tenant's Add Business Services list (Business Services document) – the SAP guide list is not complete for the Utilities add-on and service objects. Note: the SAP guide prints Financials as 'ap.crm.servsice.financialsService' (typo) – the correct ID is sap.crm.service.financialsService.")
doc.add_paragraph(BASIS_TXT + " Inferred and 'not in screenshots' services are the first to check when building the roles.")
table(["Service", "Technical ID", "Source", "Basis"] + D.CODES, data, [3.0, 5.4, 1.1, 1.7] + [0.85] * 16, size=7, center_from=2)
doc.add_heading("5.1 Baseline services in every role", level=2)
doc.add_paragraph("Mandatory services are added by SAP and come back if removed. Default services are added when the role is created and can be removed (SAP Set-Up Guide).")
table(["Service", "Technical ID", "Type", "Basis", "Recommendation"], [(n, t, ty, BASIS(t), r) for n, t, ty, r in D.BASE], [4.0, 6.6, 3.0, 2.4, 8.9])
doc.add_heading("5.2 Administrator role additions", level=2)
table(["Service", "Technical ID", "Setting"], D.ADMIN_EXTRA + [("Page Layouts and Assignment Rules", "sap.crm.service.pageLayoutService", "Read/Write – apps pageLayouts and assignmentRules (admin apps) for the contract account layouts in 5.7 / 5.8.")], [4.5, 8.0, 12.4])

doc.add_heading("5.3 Utilities and support services added in v1.3", level=2)
doc.add_paragraph("Services the utilities screens depend on that the 2018 matrix rows do not drive (Business Services and App List v1.1, section 5). Access is taken from the related matrix service as shown.")
table(["Service", "Technical ID", "Rule"] + D.CODES, [(n, t, why) + tuple(XS[k].get(c, "") for c in D.CODES) for k, n, t, _, why in A.EXTRA],
      [2.8, 5.2, 4.6] + [0.77] * 16, size=7, center_from=3)
doc.add_heading("5.4 App List per role", level=2)
doc.add_paragraph("In SC V2 you do not assign apps one by one: each business service brings its apps, and the role's App List shows them with their UI app ID. In the App List you can switch single apps off, and admin apps are shown only under the 'Admin Apps' filter and open only with the role's Admin switch or 'Enable All Admin Apps'. The table shows which apps each role gets (letter = access of the service behind the app). Admin apps are switched on in the Administrator role only.")
doc.add_paragraph("App ID check: SAP guide = full UI app name confirmed in the SAP Set-Up Guide; Naming convention = built from the tenant app name – confirm in the role's App List.")
doc.add_paragraph().add_run("Business apps").bold = True
table(["App", "UI app ID", "Service", "ID check"] + D.CODES,
      [(a, fid, n, chk) + tuple(rl.get(c, "") for c in D.CODES) for n, t, a, fid, typ, chk, rl in APPROWS if typ == "Business"],
      [2.8, 6.6, 2.6, 1.6] + [0.71] * 16, size=6.5, center_from=4)
doc.add_paragraph().add_run("Admin apps – Administrator role only (Admin switch / Enable All Admin Apps); switched off in all other roles").bold = True
table(["App", "UI app ID", "Service", "ID check"],
      [(a, fid, n, chk) for n, t, a, fid, typ, chk, rl in APPROWS if typ == "Admin"], [5.0, 11.0, 6.0, 2.9], size=7.5)
doc.add_heading("5.5 Apps by role (summary)", level=2)
summ = []
for code, name, rid, _ in D.ROLES:
    bus = [a for n, t, a, fid, typ, chk, rl in APPROWS if typ == "Business" and rl.get(code)]
    adm = [a for n, t, a, fid, typ, chk, rl in APPROWS if typ == "Admin" and rl.get(code)]
    util = [a for a in bus if a in ("premise", "contractaccout", "financials", "moveApp")]
    summ.append((code, rid, len(bus), len(adm), ", ".join(util) or "–", ", ".join(a for a in bus if a not in util)))
summ[0] = summ[0][:2] + ("all", f"all ({sum(1 for r in APPROWS if r[4] == 'Admin')})", "premise, contractaccout, financials, moveApp + commonadminui", "all business apps; Admin switch and Enable All Admin Apps on")
table(["Code", "SC V2 role ID", "Business apps", "Admin apps", "Utilities apps", "Other business apps"], summ, [1.3, 4.6, 1.9, 1.9, 5.0, 10.2], size=7.5)
doc.add_heading("5.6 Services without an own app", level=2)
doc.add_paragraph("These services give data access, actions or a tab inside another screen; they appear in the role's Business Services but add nothing to the navigation menu. Keep them in the role – removing them hides the tab or blocks the action.")
NOAPP_TXT = {"Collections": "Collections data on the contract account (dunning, promise to pay, security deposit).", "Service Order": "Service orders as tab / create action from premise and case – no separate app in the tenant list; confirm in the App List.",
             "Note": "Notes on objects.", "Sales Territory": "Territory data for territory restrictions.", "Change History": "Changes tab on objects.", "Point of Delivery": "Points of delivery tab on the premise.",
             "Financial Customer Care": "FI-CA financial overview across contract accounts.", "Case Type": "Case type data used by Case (admin maintenance via caseAdmin).", "Utilities": "Mandatory with the Utilities SKU; enables the utilities entities.", "Master Data": "Foundation for master data apps.", "Business Alerts": "Exceptions tab (BPEM / external alerts from S/4HANA) on contract account and premise."}
table(["Service", "Technical ID", "What it gives"], [(n, t, NOAPP_TXT.get(n, "Data access only.")) for n, t, _ in NOAPP], [4.5, 8.0, 12.4], size=8)

doc.add_heading("5.7 Contract Account tab visibility per role", level=2)
doc.add_paragraph("Three things decide what a user sees on the contract account (tabs Central, Payment Arrangement, Financials, Exceptions, Cases, Locks, Bank Data, Premises and Contracts): (1) the business service behind the tab must be in the role – without it the tab is not shown; Read or Write on that service decides whether actions (+ Create, Make Payments, + on the Central cards) are available; (2) a page layout, assigned to the business role by an assignment rule, hides or reorders tabs, Central cards and left-panel sections; (3) the Utilities settings (System Settings > Utilities > Contract Account) switch functions on or off for the whole tenant. A page layout is not security: hidden data is still reachable through search or API if the role has the service – sensitive data such as bank data is controlled by service access.")
doc.add_paragraph().add_run("Page layouts and assignment rules").bold = True
table(["Order", "Page layout (proposed name)", "Rule name", "Assignment rule – business role", "Roles", "Purpose"],
      [(str(seq), name, ("ZR_" + name[4:]) if lid != "STD" else "–", ", ".join(dict(zip(D.CODES, [r[2] for r in D.ROLES]))[c] for c in codes) if lid != "STD" else "– (no rule)", ", ".join(codes), why) for lid, name, codes, why, seq in A.LAYOUTS],
      [1.1, 3.9, 3.4, 6.4, 3.6, 6.5], size=7.2)
doc.add_paragraph("Order = position on the Page Layouts screen (drag and drop). A user gets only one page layout; if a user has roles in two layouts, the higher one wins. ZUC_CA_BILLING_COLL is first so supervisors and billing staff who also hold the agent role keep their actions; ZUC_CA_READ_ONLY is last so an inquiry role never removes the controls of an operational role.")
doc.add_paragraph().add_run("Tab × role").bold = True
TM = A.tab_matrix(RS)
table(["Tab", "Service", "Content"] + D.CODES, [(t, A.cat.get((D.S.get(k) or [None, next(x[2] for x in A.EXTRA if x[0] == k)])[1], {}).get("name", k), w) + tuple(r[c] for c in D.CODES) for t, k, w, r in TM],
      [2.6, 2.4, 4.6] + [0.95] * 16, size=6.8, center_from=3)
doc.add_paragraph("W = tab shown with actions; R = shown read-only; R* = service has write but the layout shows the tab read-only (remove edit actions in the layout or reduce the service to Read); A = administrator; – = hidden by the page layout; no svc = the layout shows the tab but the role does not have the service, so it does not appear.")
doc.add_paragraph().add_run("Controls × layout (cards, action columns, buttons)").bold = True
LNAME = {l[0]: l[1].replace("ZUC_CA_", "") for l in A.LAYOUTS if l[0] != "STD"}
table(["Control", "Where", "Default state"] + [LNAME[k] for k in ("L1", "L2", "L3", "L4")] + ["Needs"],
      [(c, w, dflt) + tuple("Show" if k in l else "Hide" for k in ("L1", "L2", "L3", "L4")) + (n,) for c, w, l, dflt, n in A.CARDS],
      [4.2, 3.6, 5.2, 1.7, 2.1, 2.1, 1.8, 4.2], size=7.2)
doc.add_paragraph("Hidden by default = not on the SAP standard screen; switch it on in the layouts that need it (Main Layout stays hidden, so the administrator sees it only if enabled there too). Read-only layout: Central cards stay visible but Make Payment and the Create (+) icons are hidden.")
gaps = [(t, (D.S.get(k) or [next(x[1] for x in A.EXTRA if x[0] == k)])[0], c) for t, k, w, r in TM for c in D.CODES if r[c] == "no svc"]
doc.add_paragraph().add_run("Decisions").bold = True
dec = [("TAB-D01", "Confirm the four page layouts and their roles in the role workshop.", "Layouts and rules as above"),
       ("TAB-D02", "Bank Data for contact centre agents: maintain (Add / Delete / IBAN) or read-only?", "Guide: visible with actions for agents; alternative read-only with changes by billing & collections – decide with Finance (sensitive data)"),
       ("TAB-D03", "Exceptions (BPEM) tab: visible for all layouts?", "Guide: visible in every layout (BPEM notes editable); BPEM processing stays with billing & collections"),
       ("TAB-D04", "Layout order for users with more than one role", "BILLING_COLL > AGENT > BUSINESS_DESK > READ_ONLY (see Order column)"),
       ("TAB-D06", "Create Invoice and Invoice Reversal in SC V2 (matrix rows 8 and 9 moved from GAP to CONF)", "Confirm the SC V2 functions cover the S/4HANA scope (EA14 / EA19 / EA20); activate 'Utilities - Invoice Reversal' only if billing agrees")]
for t, svc, c in gaps:
    dec.insert(4, (f"TAB-D05", f"{c}: layout shows '{t}' but the role does not have the {svc} service.", f"Add {svc} to the role (Write if {c} changes data on this tab) or hide the tab in the layout"))
ro = [c for c in next(l for l in A.LAYOUTS if l[0] == "L4")[2] for k in ("CA", "FIN") if RS.get(k, {}).get(c) == "W"]
for c in dict.fromkeys(ro):
    ws_ = [D.S[k][0] for k in ("CA", "FIN") if RS.get(k, {}).get(c) == "W"]
    dec.append((f"TAB-D{len(dec) + 1:02d}", f"{c} is in the read-only layout but the 2018 matrix ticks write rows for it, so it gets Write on {', '.join(ws_)} (e.g., Bill Reversal).", f"Recommended: set {', '.join(ws_)} to Read for {c} and leave reversals to billing & collections; or move {c} to ZUC_CA_BILLING_COLL"))
dec.sort(key=lambda x: x[0])
table(["#", "Decision", "Proposal"], dec, [1.6, 13.0, 10.3], size=8)

doc.add_heading("5.8 Implementing the page layouts and assignment rules", level=2)
doc.add_paragraph("Step-by-step set-up of the layouts in 5.7. Confirm each screen in the tenant before saving.")
IMPL = [
    ("Prerequisite", "Administrator role has the business service Page Layouts and Assignment Rules (sap.crm.service.pageLayoutService – in the tenant service list) with the apps pageLayouts and assignmentRules (sap.crm.pagelayoutservice.uiapp.pageLayouts / .assignmentRules – naming convention, confirm in the App List). Both are admin apps: Admin switch on. For adaptation the role also needs Extensibility and Flexibility (sap.crm.service.extensibilityService, apps flex and extensibilityAdmin – in the tenant service list); for the result check Contract Account and Financials with Write."),
    ("1. Create the layouts", "User Menu > System Settings > All Settings > Extensibility > Page Layouts > + (Add) > enter the name > Save: " + ", ".join(l[1] for l in A.LAYOUTS if l[0] != "STD") + ". The name cannot be changed after saving. Do not create a layout or rule for the Administrator – users without a rule keep the Main Layout (SAP standard)."),
    ("2. Create the rules", "Extensibility > Assignment Rules > + (Add): one rule per layout with condition Business Role = the generated business role ID of each role (section 2 and the Excel 'Roles' sheet, column 'Role ID confirmed') – not the matrix codes CCC, SUP, … Several roles in one rule are combined with OR; several rules on one layout are also evaluated with OR. Save."),
    ("3. Assign the rules", "Extensibility > Page Layouts > Assign Rules next to each layout > select its rule > Save. Then drag the layouts into the order in 5.7 (BILLING_COLL, AGENT, BUSINESS_DESK, READ_ONLY) – one layout per user, the highest matching layout wins. New layouts apply to users after they log off and on."),
    ("4. Adapt each layout", "Open a contract account > Start Adaptation > select the layout in the adaptation bar (e.g., ZUC_CA_AGENT) > show / hide / reorder tabs, Central cards, left-panel sections and actions as in 5.7 (tabs, cards and action columns per the tab × role and controls tables; enable the hidden-by-default elements – Locks, Bank Data, Disconnection Documents, Open Items actions, Create Invoice – only where shown) > publish and end the session > repeat for the other layouts. Test with 'Sign In as Another User' for one user of each layout."),
    ("Precedence", "If a control is changed in both the Main Layout and a page layout, the page layout wins; changes that do not conflict are combined. Keep tenant-wide changes in the Main Layout and only the role differences in the page layouts."),
    ("Field attributes", "Extensibility Administration > Field Attributes (creatable, updatable, required, hidden) apply to the entity in every layout; layout conditions control tabs, sections and buttons per layout. To vary field editability by role use 'Allow Override by Business Role'; where a field attribute does not restrict as configured, add a Validation (custom logic) to block the update on save."),
    ("5. Transport", "Change Project (Registered Services: Page Layouts and Assignment Rules, plus Roles) to test and production. Business role IDs are generated per tenant: transport the business roles in the same change project, or re-point the rules to the role IDs of the target tenant after import – otherwise the rules do not resolve and users fall back to the Main Layout. Custom logic (dynamic properties, validations, determinations) and language adaptations are not transported by the extensibility change project – plan them separately."),
    ("Read-only roles", "ZUC_CA_READ_ONLY hides controls only; PMS, PMA and IQP need Read access (Write = No Access) on Contract Account and Financials so no posting is possible through search or API – see the decision on IQP in 5.7."),
]
table(["Step", "What to do"], IMPL, [3.4, 21.5], size=8)
doc.add_paragraph().add_run("Verification tests").bold = True
table(["#", "Test", "Expected result"], A.LAYOUT_TESTS, [1.8, 8.0, 15.1], size=8)

doc.add_heading("5.9 Extensibility functions and their role impact", level=2)
doc.add_paragraph("What each function under System Settings > Extensibility does, whether it acts per role or for the whole tenant, the business service the administrator needs and whether Change Project transports it. All are admin apps (Admin switch on); the services are in the administrator role (5.3). Service IDs from the tenant service list; 'confirm' = mapping of the function to the service not yet seen in the tenant.")
table(["Function", "What it does", "Utility example", "Scope", "Business service (admin)", "Transport"], A.EXT_FUNCS, [3.2, 6.4, 4.6, 3.2, 4.6, 2.9], size=7)
doc.add_paragraph().add_run("Decisions").bold = True
table(["#", "Decision", "Proposal"], A.EXT_DECISIONS, [1.6, 13.0, 10.3], size=8)

doc.add_heading("5.10 Extensibility scope and role impact", level=2)
doc.add_paragraph("The SCv2 extensibility scope is set in the Solution Design, section 6.3 (RFP traceability): standard and configuration first, key-user extensibility inside SCv2, code side-by-side on SAP BTP, business rules in S/4HANA. The table shows, for each in-scope SCv2 extension, which business services the roles need and which roles get it. BTP integrations (IVR and SEW APIs, S/4 events, PromisePay, Clevest – SC-I02 to I06) and S/4 BRFplus rules (SC-E01, E02, E04, E05) run under technical users and add nothing to the SCv2 business roles; approvals kept in S/4 flexible workflow need S/4 roles instead.")
table(["Extension", "SD ref.", "Services the business roles need"] + D.CODES + ["Note"],
      [(i, r, sv) + tuple(m.get(c, "") for c in D.CODES) + (n,) for i, r, sv, m, n in A.EXT_SCOPE],
      [3.2, 1.3, 3.6] + [0.66] * 16 + [3.9], size=6.4, center_from=3)
doc.add_paragraph("✓ = gets it; ✓r = gets it with restricted values; R = view only; L1–L4 = page layout (5.7); Req / Appr = requests / approves; ? = decision or confirmation needed; – or blank = not assigned; A = administrator. Language adaptation (labels, Spanish) applies to every user and needs no role change.")
doc.add_paragraph().add_run("Decisions").bold = True
table(["#", "Decision", "Proposal"], A.EXT_SCOPE_DECISIONS, [1.6, 13.0, 10.3], size=8)

doc.add_heading("5.11 Analytics stories and widgets per role", level=2)
doc.add_paragraph("Analytics scope from the Solution Design, section 6.5: SCv2 embedded analytics for case and agent KPIs (FS SC-R01), S/4 CDS for move statistics, SAC enterprise or Power BI for management dashboards. Stories are given to users through System Settings > Analytics > Assign / Unassign Roles, by business role; the business role also needs the Analytics service. Classic stories are deprecated – the NNWW stories are built in the new story format (ODE).")
table(["Story / widget", "Ref.", "Service the role needs"] + D.CODES + ["Note"],
      [(i, r, sv) + tuple(m.get(c, "") for c in D.CODES) + (n,) for i, r, sv, m, n in A.ANALYTICS],
      [3.4, 1.2, 3.4] + [0.66] * 16 + [3.9], size=6.4, center_from=3)
doc.add_paragraph("✓ = story / widget assigned; D = designs stories and widgets; ? = decision needed; – or blank = not assigned; A = administrator (all stories for support). Telephony KPIs come from Zoom Contact Center analytics and need no SCv2 role.")
doc.add_paragraph().add_run("Decisions").bold = True
table(["#", "Decision", "Proposal"], A.ANA_DECISIONS, [1.6, 13.0, 10.3], size=8)

doc.add_heading("5.12 AI features and services per role", level=2)
doc.add_paragraph("AI scope from the AI Configuration Design v1.6, the Text Prompting and Search Design v1.0 and the AI-Assisted Master Data Creation Design v1.0: generative AI at go-live (E-mail Drafter and Business Information Extraction 3–6 months after), Predictive AI models in wave 2 once SCv2 has enough NNWW cases, Joule after entitlement is confirmed, CX AI Toolkit out of scope. Global Search is keyword and fuzzy search, not AI; there is no tenant model to train for typed prompts – see AI design section 13 for every place a CSR types. Generative AI (Account Synopsis, Case Summary, E-mail Drafter, Text Editing, Utilities Insights, Business Information Extraction, Duplicate Check) consumes AI Units (50 on the latest BOM), so it goes only to case-working roles; Joule depends on entitlement (AI-D06). Service IDs from the service catalog; 'Inferred' = mapping not yet seen in the tenant.")
table(["AI feature", "AI design", "Service the role needs"] + D.CODES + ["Note"],
      [(i, r, sv) + tuple(m.get(c, "") for c in D.CODES) + (n,) for i, r, sv, m, n in A.AI_ROWS],
      [3.4, 1.0, 3.6] + [0.66] * 16 + [3.9], size=6.4, center_from=3)
doc.add_paragraph("✓ = gets it; W = works on the results; R = sees it read-only; ? = decision needed; – or blank = not assigned; A = administrator.")
doc.add_paragraph().add_run("E-mail Drafter custom prompts by role (at most 3 business roles per prompt; a prompt with no role is available to all roles)").bold = True
table(["Prompt", "Business roles", "Why"], A.PROMPT_ROLES, [6.0, 4.0, 14.9], size=8)
doc.add_paragraph().add_run("Decisions").bold = True
table(["#", "Decision", "Proposal"], A.AI_DECISIONS, [1.6, 13.0, 10.3], size=8)

doc.add_heading("6. SAP rules for business roles (SAP Set-Up Guide)", level=1)
table(["Rule", "What it means for this matrix"], D.RULES, [4.0, 20.9])
doc.add_heading("7. Restriction design (proposal)", level=1)
doc.add_paragraph("Restriction types supported by SAP: Employee (Myself, Employees Reporting to Me, Specific Employees), Organizational Unit (My Service Organization, My Sales Organization, My Organizational Unit, Specific Organizational Unit), Territory (My Territory Hierarchy), Sales Area and Distribution Chain. The 2018 matrix has no restrictions; the proposal below is for the role workshop.")
table(["Roles", "Services", "Read access", "Write access", "Comment"], D.RESTRICTIONS, [2.8, 5.5, 5.0, 4.6, 7.0], size=8)
doc.add_heading("8. Gaps and decisions", level=1)
doc.add_paragraph("Functions in the 2018 matrix that SC V2 does not cover in standard, and functions to confirm in the tenant. Decide per row: keep in S/4HANA (users keep an S/4HANA role), handle by case to the back office, or build an extension.")
for fit, title in (("GAP", "8.1 Not in SC V2 standard"), ("CONF", "8.2 Confirm in the tenant"), ("NU", "8.3 Retire")):
    doc.add_heading(title, level=2)
    table(["Row", "Function – action", "Roles ticked", "S/4HANA / backend", "Recommendation"],
          [(d["row"], f"{d['facet']}: {d['func']} – {d['action']}", ", ".join(c for c, m in zip(D.CODES, d["marks"]) if m) or "–", d["s4"] or d["tcode"], d["note"]) for d in rows if d["fit"] == fit],
          [1.2, 6.5, 5.0, 4.2, 8.0], size=8)

doc.add_heading("9. Build steps in the tenant", level=1)
for k, s in enumerate([
    "Confirm the role list, the ticks and the restrictions in the role workshop; close the 'Confirm' rows (8.2) in the tenant.",
    "System Settings > All Settings > Users and Control > Roles > Business Roles > Add: name and description from section 2 (the role ID is generated – record it in the Excel 'Roles' sheet); status In Preparation.",
    "Manage SKUs first: add the Service Cloud V2 SKU with the Utilities add-on (8014411 on the project tenant). Do not use the Limited User SKU together with other SKUs.",
    "Business Services: add the services of section 5; review the default services (5.1) and remove Data Import and Export from business roles.",
    "Set access per service: R = Read Unrestricted / Write No Access; W = Read and Write Unrestricted; add restriction rules from section 7 (Restriction Rule > Unassigned).",
    "App List: check the apps against section 5.4 (business apps on, admin apps off via the Admin Apps filter) in business roles; admin role: Admin switch On and Enable All Admin Apps on. Save.",
    "Page layouts (5.7, steps in 5.8): create the four layouts, one assignment rule per layout on the generated business role IDs, assign the rules, adapt each layout on a contract account; users log off and on.",
    "Build the base agent role (CCC) first, test it, then use inline Copy for the variants (CCS, SUP, BCD, …) and adjust the differences; copies are Active and have no users.",
    "Assigned Business Users: add the users (the administrator needs User and Role services); set the role to Active; users log off and on.",
    "Test each role with 'Sign In as Another User' against the matrix rows (Excel sheet 'Role Matrix', column 'Test result'); check the role's Changes tab for an audit of the build.",
    "For GAP rows kept in S/4HANA, check the users' S/4HANA PFCG roles cover the transactions in column 'S/4HANA Tcode'.",
], 1):
    doc.add_paragraph(f"{k}. {s}")

doc.add_heading("Appendix A. C4C work center to SC V2 mapping", level=1)
doc.add_paragraph("From the hidden 'C4C' sheet (work center and view inventory). Only the groups relevant to a utilities front office are listed.")
table(["C4C work center > view", "SC V2 equivalent", "Business service"], D.WORKCENTERS, [8.0, 9.4, 7.5])
doc.add_heading("Appendix B. Legend", level=1)
table(["Code", "Meaning"], [("R", "Read – Write access No Access"), ("W", "Read and write"), ("A", "Admin – Admin switch on, admin app enabled")] +
      [(k, v) for k, v in D.FIT.items()] + [("Basis: SAP", "Description from SAP's List of Business Services or the Add-On for Utilities guide"), ("Basis: Inferred", "From the technical name and related documentation – confirm in the tenant"), ("Basis: SAP (not in screenshots)", "In SAP's list but not seen in the tenant screenshots – confirm the service exists"), ("Basis: SAP (Set-Up Guide)", "Mandatory / default service named in the SAP Set-Up Guide")] + [(c, n) for c, n, _, _ in D.ROLES], [4.5, 20.4])
doc.save(out_docx)

# ---------------------------------------------------------------- Excel
wb = openpyxl.Workbook(); F = "Arial"
thin = Side(style="thin", color="BFBFBF"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HF = Font(name=F, bold=True, color="FFFFFF", size=9); HFILL = PatternFill("solid", fgColor="0B3D91")
BODY = Font(name=F, size=9); BOLD = Font(name=F, size=9, bold=True); WRAP = Alignment(wrap_text=True, vertical="top")
CEN = Alignment(horizontal="center", vertical="top"); INP = PatternFill("solid", fgColor="FFFFE0")

def hdr(ws, cols, widths, freeze):
    for i, (c, w) in enumerate(zip(cols, widths), 1):
        x = ws.cell(row=1, column=i, value=c); x.font = HF; x.fill = HFILL; x.border = BORDER
        x.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = freeze; ws.row_dimensions[1].height = 60

def put_row(ws, r, vals, center=(), bold=()):
    for i, v in enumerate(vals, 1):
        x = ws.cell(row=r, column=i, value=v); x.font = BOLD if i in bold else BODY; x.border = BORDER
        x.alignment = CEN if i in center else WRAP

rm = wb.active; rm.title = "Read Me"; rm.column_dimensions["A"].width = 22; rm.column_dimensions["B"].width = 120
for i, (a, b) in enumerate([("SC V2 Business Role Matrix", None), ("Version", f"{VER} · {DATE}"),
        ("Source", "C4C Roles For Businesses 5.22.2018_v2.xlsx – same rows, same role ticks, same S/4HANA Tcode and notes. Checked against the SAP Set-Up Guide 'Users and Control' (scv2 roles.pdf)."),
        ("New columns", "SC V2 screen / tab, Business service, Technical ID, Access (R/W), Fit (STD / CONF / GAP / NU), S/4HANA backend, SC V2 note, plus yellow input columns Decision and Test result."),
        ("Sheets", "Role Matrix (the 2018 layout, extended) · Roles (C4C role → SC V2 role ID) · Role Services (service × role R/W/A, with Basis) · Role Apps (app × role, UI app ID, Business / Admin) · CA Tabs (contract account tab × role, page layouts and assignment rules) · Extensibility (functions, scope, service, transport) · Ext Scope (in-scope extensions × role) · Analytics (story / widget × role) · AI (AI feature × role, prompts) · SAP Rules · Restrictions · Gaps (GAP, CONF, NU rows) · Work Centers (hidden C4C sheet mapped) · Legend"),
        ("Companion", f"SC V2 Business Role Matrix v{VER}.docx")], 1):
    c = rm.cell(row=i, column=1, value=a); c.font = Font(name=F, bold=True, size=14 if b is None else 10, color="0B3D91")
    if b:
        d = rm.cell(row=i, column=2, value=b); d.font = Font(name=F, size=10); d.alignment = WRAP

ws = wb.create_sheet("Role Matrix")
cols = ["Row", "Facet (C4C)", "Function", "Action", "Description", "SC V2 screen / tab", "Business service", "Technical ID", "Basis", "Access", "Fit"] + [n for _, n, _, _ in D.ROLES] + ["S/4HANA Tcode", "S/4HANA backend", "C4C note (2018)", "SC V2 note", "Decision", "Test result"]
hdr(ws, cols, [5, 16, 16, 18, 40, 30, 22, 34, 14, 7, 7] + [6] * 16 + [12, 22, 30, 40, 20, 14], "F2")
for k, d in enumerate(rows, 2):
    svc = ", ".join(D.S[x][0] for x in d["svcs"]); tid = ", ".join(D.S[x][1] for x in d["svcs"])
    bas = ", ".join(dict.fromkeys(BASIS(D.S[x][1]) for x in d["svcs"])) if d["svcs"] else "–"
    put_row(ws, k, [d["row"], d["facet"], d["func"], d["action"], d["desc"], d["screen"], svc, tid, bas, d["access"], d["fit"]] + d["marks"] +
            [d["tcode"], d["s4"], d["legacy_note"], d["note"], None, None], center=tuple(range(10, 28)), bold=(3,))
    ws.cell(row=k, column=11).fill = PatternFill("solid", fgColor=FILLS[d["fit"]])
    if bas in BFILL:
        ws.cell(row=k, column=9).fill = PatternFill("solid", fgColor=BFILL[bas])
    elif "Inferred" in bas or "screenshots" in bas:
        ws.cell(row=k, column=9).fill = PatternFill("solid", fgColor="FFF2CC")
    for c in (32, 33):
        ws.cell(row=k, column=c).fill = INP
last = len(rows) + 1
ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last}"
dv = DataValidation(type="list", formula1='"Keep in SC V2,Keep in S/4HANA,Case to back office,Extension,Retire,Open"', allow_blank=True); ws.add_data_validation(dv); dv.add(f"AF2:AF{last}")
dv2 = DataValidation(type="list", formula1='"Not tested,Passed,Failed"', allow_blank=True); ws.add_data_validation(dv2); dv2.add(f"AG2:AG{last}")

ws = wb.create_sheet("Roles")
hdr(ws, ["Code", "C4C role", "Proposed SC V2 role ID", "Base template", "Functions", "Of which write", "In S/4HANA (gap)", "Role ID confirmed", "Notes"], [7, 48, 26, 28, 10, 10, 12, 20, 40], "C2")
for k, r_ in enumerate(rm_rows, 2):
    put_row(ws, k, list(r_) + [None, None], center=(5, 6, 7), bold=(1,))
    ws.cell(row=k, column=8).fill = INP; ws.cell(row=k, column=9).fill = INP

ws = wb.create_sheet("Role Services")
hdr(ws, ["Service", "Technical ID", "Basis"] + [n for _, n, _, _ in D.ROLES], [26, 46, 14] + [8] * 16, "D2")
def _bf(r_, t):
    b = BASIS(t)
    if b in BFILL: ws.cell(row=r_, column=3).fill = PatternFill("solid", fgColor=BFILL[b])
r = 2
for k in order:
    put_row(ws, r, [D.S[k][0].replace(" (confirm ID in tenant)", ""), D.S[k][1], BASIS(D.S[k][1])] + [RS[k].get(c, "") for c in D.CODES], center=tuple(range(4, 20)), bold=(1,)); _bf(r, D.S[k][1]); r += 1
for k, n, t, _, why in A.EXTRA:
    if t == "sap.crm.service.commonIntegrationService":
        continue
    put_row(ws, r, [f"{n} (v1.3)", t, BASIS(t)] + [XS[k].get(c, "") for c in D.CODES], center=tuple(range(4, 20)), bold=(1,)); _bf(r, t); r += 1
for n, t, typ, why in D.BASE:
    if "dataImpex" in t:
        vals = ["A"] + [""] * 15
    else:
        vals = ["A"] + ["R" if t.endswith(("masterDataService", "organizationalUnitService", "serviceCategoryService")) else "W"] * 15
    put_row(ws, r, [f"{n} ({typ.lower()})", t, BASIS(t)] + vals, center=tuple(range(4, 20)), bold=(1,)); _bf(r, t); r += 1
put_row(ws, r, ["Utilities Admin Settings (admin only)", "sap.crm.service.commonIntegrationService", BASIS("sap.crm.service.commonIntegrationService"), "A"] + [""] * 15, center=tuple(range(4, 20)), bold=(1,)); _bf(r, "sap.crm.service.commonIntegrationService")

ws = wb.create_sheet("Role Apps")
hdr(ws, ["App", "UI app ID", "Type", "Service", "Technical ID", "ID check"] + [n for _, n, _, _ in D.ROLES] + ["Seen in App List", "Notes"], [22, 52, 9, 24, 42, 14] + [8] * 16 + [14, 30], "C2")
for k, (n, t, a, fid, typ, chk, rl) in enumerate(sorted(APPROWS, key=lambda x: x[4] != "Business"), 2):
    put_row(ws, k, [a, fid, typ, n, t, chk] + [rl.get(c, "") for c in D.CODES] + [None, None], center=tuple(range(7, 23)), bold=(1,))
    ws.cell(row=k, column=3).fill = PatternFill("solid", fgColor="E2EFDA" if typ == "Business" else "FCE4D6")
    ws.cell(row=k, column=6).fill = PatternFill("solid", fgColor="E2EFDA" if chk == "SAP guide" else "FFF2CC")
    ws.cell(row=k, column=23).fill = INP; ws.cell(row=k, column=24).fill = INP
ws.auto_filter.ref = f"A1:X{len(APPROWS) + 1}"
dv3 = DataValidation(type="list", formula1='"Yes,No,Different ID"', allow_blank=True); ws.add_data_validation(dv3); dv3.add(f"W2:W{len(APPROWS) + 1}")
ws = wb.create_sheet("CA Tabs")
hdr(ws, ["Tab", "Service key", "Content"] + [n for _, n, _, _ in D.ROLES] + ["Seen in tenant", "Notes"], [20, 12, 46] + [8] * 16 + [14, 30], "D2")
TMX = A.tab_matrix(RS)
for k, (t, key, w, r_) in enumerate(TMX, 2):
    put_row(ws, k, [t, key, w] + [r_[c] for c in D.CODES] + [None, None], center=tuple(range(4, 20)), bold=(1,))
    for j, c in enumerate(D.CODES, 4):
        v = r_[c]; ws.cell(row=k, column=j).fill = PatternFill("solid", fgColor={"W": "E2EFDA", "R": "DDEBF7", "R*": "FFF2CC", "–": "EDEDED", "no svc": "F8CBAD", "A": "E2EFDA"}[v])
    ws.cell(row=k, column=20).fill = INP; ws.cell(row=k, column=21).fill = INP
n0 = len(TMX) + 3
put_row(ws, n0, ["Page layout", "Order", "Roles", "Purpose"], bold=(1, 2, 3, 4))
for k, (lid, name, codes, why, seq) in enumerate(A.LAYOUTS, n0 + 1):
    put_row(ws, k, [name, seq, ", ".join(codes), why], bold=(1,))
n1 = n0 + len(A.LAYOUTS) + 2
put_row(ws, n1, ["Control", "Where", "Default state"] + ["AGENT", "BILLING_COLL", "BUSINESS_DESK", "READ_ONLY"] + ["Needs"], bold=tuple(range(1, 9)))
for k, (c, w, l, dflt, need) in enumerate(A.CARDS, n1 + 1):
    put_row(ws, k, [c, w, dflt] + ["Show" if x in l else "Hide" for x in ("L1", "L2", "L3", "L4")] + [need], bold=(1,))
ws = wb.create_sheet("Extensibility")
hdr(ws, ["Function", "What it does", "Utility example", "Scope", "Business service (admin)", "Transport", "Decision / owner", "Status"], [26, 60, 44, 30, 46, 30, 30, 12], "B2")
for k, t in enumerate(A.EXT_FUNCS, 2):
    put_row(ws, k, list(t) + [None, "Open"], bold=(1,)); ws.cell(row=k, column=7).fill = INP; ws.cell(row=k, column=8).fill = INP
n2 = len(A.EXT_FUNCS) + 3
for k, t in enumerate(A.EXT_DECISIONS, n2):
    put_row(ws, k, [t[0], t[1], t[2], None, None, None, None, "Open"], bold=(1,)); ws.cell(row=k, column=8).fill = INP
ws = wb.create_sheet("Ext Scope")
hdr(ws, ["Extension", "SD ref.", "Services the business roles need"] + [n for _, n, _, _ in D.ROLES] + ["Note", "Decision", "Status"], [36, 14, 46] + [8] * 16 + [44, 24, 12], "D2")
for k, (i, r_, sv, m, n) in enumerate(A.EXT_SCOPE, 2):
    put_row(ws, k, [i, r_, sv] + [m.get(c, "") for c in D.CODES] + [n, None, "Open"], center=tuple(range(4, 20)), bold=(1,))
    ws.cell(row=k, column=21).fill = INP; ws.cell(row=k, column=22).fill = INP
n3 = len(A.EXT_SCOPE) + 3
for k, t in enumerate(A.EXT_SCOPE_DECISIONS, n3):
    put_row(ws, k, [t[0], t[1], t[2]], bold=(1,))
ws = wb.create_sheet("Analytics")
hdr(ws, ["Story / widget", "Ref.", "Service the role needs"] + [n for _, n, _, _ in D.ROLES] + ["Note", "Decision", "Status"], [40, 10, 40] + [8] * 16 + [44, 24, 12], "D2")
for k, (i, r_, sv, m, n) in enumerate(A.ANALYTICS, 2):
    put_row(ws, k, [i, r_, sv] + [m.get(c, "") for c in D.CODES] + [n, None, "Open"], center=tuple(range(4, 20)), bold=(1,))
    ws.cell(row=k, column=21).fill = INP; ws.cell(row=k, column=22).fill = INP
n4 = len(A.ANALYTICS) + 3
for k, t in enumerate(A.ANA_DECISIONS, n4):
    put_row(ws, k, [t[0], t[1], t[2]], bold=(1,))
ws = wb.create_sheet("AI")
hdr(ws, ["AI feature", "AI design", "Service the role needs"] + [n for _, n, _, _ in D.ROLES] + ["Note", "Decision", "Status"], [40, 10, 48] + [8] * 16 + [44, 24, 12], "D2")
for k, (i, r_, sv, m, n) in enumerate(A.AI_ROWS, 2):
    put_row(ws, k, [i, r_, sv] + [m.get(c, "") for c in D.CODES] + [n, None, "Open"], center=tuple(range(4, 20)), bold=(1,))
    ws.cell(row=k, column=21).fill = INP; ws.cell(row=k, column=22).fill = INP
n5 = len(A.AI_ROWS) + 3
put_row(ws, n5, ["Prompt", "Business roles", "Why"], bold=(1, 2, 3))
for k, t in enumerate(A.PROMPT_ROLES, n5 + 1):
    put_row(ws, k, list(t), bold=(1,))
n6 = n5 + len(A.PROMPT_ROLES) + 2
for k, t in enumerate(A.AI_DECISIONS, n6):
    put_row(ws, k, [t[0], t[1], t[2]], bold=(1,))
ws = wb.create_sheet("SAP Rules")
hdr(ws, ["Rule", "What it means for this matrix"], [26, 120], "A2")
for k, t in enumerate(D.RULES, 2):
    put_row(ws, k, t, bold=(1,))
ws = wb.create_sheet("Restrictions")
hdr(ws, ["Roles", "Services", "Read access", "Write access", "Comment", "Decision", "Status"], [18, 40, 36, 32, 60, 24, 12], "B2")
for k, t in enumerate(D.RESTRICTIONS, 2):
    put_row(ws, k, list(t) + [None, "Open"], bold=(1,)); ws.cell(row=k, column=6).fill = INP; ws.cell(row=k, column=7).fill = INP
ws = wb.create_sheet("Gaps")
hdr(ws, ["Row", "Fit", "Facet", "Function – action", "Roles ticked", "S/4HANA / backend", "Recommendation", "Decision", "Owner", "Status"], [6, 7, 18, 40, 30, 26, 60, 20, 16, 12], "D2")
r = 2
for fit in ("GAP", "CONF", "NU"):
    for d in rows:
        if d["fit"] == fit:
            put_row(ws, r, [d["row"], fit, d["facet"], f"{d['func']} – {d['action']}", ", ".join(c for c, m in zip(D.CODES, d["marks"]) if m), d["s4"] or d["tcode"], d["note"], None, None, "Open"], center=(1, 2))
            ws.cell(row=r, column=2).fill = PatternFill("solid", fgColor=FILLS[fit])
            for c in (8, 9, 10):
                ws.cell(row=r, column=c).fill = INP
            r += 1
ws.auto_filter.ref = f"A1:J{r-1}"

ws = wb.create_sheet("Work Centers")
hdr(ws, ["C4C work center > view", "SC V2 equivalent", "Business service"], [55, 60, 50], "A2")
for k, t in enumerate(D.WORKCENTERS, 2):
    put_row(ws, k, t, bold=(1,))

ws = wb.create_sheet("Legend")
hdr(ws, ["Code", "Meaning"], [12, 80], "A2")
BAS_LEG = [("SAP", "Description from SAP's List of Business Services or the Add-On for Utilities guide (reliable)"), ("Inferred", "Derived from the technical name and related documentation – confirm in the tenant"),
           ("SAP (not in screenshots)", "In SAP's list but not seen in the tenant screenshots – confirm the service exists in the tenant"), ("SAP (Set-Up Guide)", "Mandatory / default service named in the SAP Set-Up Guide")]
for k, t in enumerate([("R", "Read – Write access No Access"), ("W", "Read and write"), ("A", "Admin")] + list(D.FIT.items()) + BAS_LEG + [(c, n) for c, n, _, _ in D.ROLES], 2):
    put_row(ws, k, t, bold=(1,))
wb.save(out_xlsx)
print(dict(FITC), "services", len(RS), "apps", len(APPROWS))
