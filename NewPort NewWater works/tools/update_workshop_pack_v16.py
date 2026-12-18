# -*- coding: utf-8 -*-
"""BPD Workshop Pack v1.6, Pre-Workshop Questionnaires v1.5 and SAFe Backlog v1.3: Agent Desktop role settings for BPD-09.

Adds to the BPD-09 section: a chapter 'Agent Desktop role settings' (what controls search and the Create menu, search
entities and Create entries per business role, automatic and manual interactions), workshop 2 extended to 3 h,
questions 09.30-09.33 and stories ST-09.018-ST-09.020. Source: BPD-09 draft v0.3 and Configuration Guide v1.7 section 2.4.2.
Made from v1.5 / v1.4 / v1.2 (the v1.5 helpers are reused).
Usage: python tools/update_workshop_pack_v16.py
"""
import copy
import os
import docx
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
src = open(os.path.join(HERE, "update_workshop_pack_v15.py"), encoding="utf-8").read()
a = src.index("# ---------------------------------------------------------------- Word helpers")
b = src.index("d = docx.Document(PACK[0])")
exec(src[src.index("ROOT ="):src.index("TITLE9 =")])            # ROOT, SC (paths only)
exec(src[a:b])                                                    # text, set_cell, set_para, add_row, new_table, tbl_from

PACK = [os.path.join(SC, f"NNWW_SCv2_BPD_Workshop_Pack_v{v}.docx") for v in ("1.5", "1.6")]
QUES = [os.path.join(SC, f"NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v{v}.xlsx") for v in ("1.4", "1.5")]
BACK = [os.path.join(SC, f"NNWW_SCv2_SAFe_Backlog_v{v}.xlsx") for v in ("1.2", "1.3")]

WS2_NAME = "Identification, Agent Desktop search and Create by role, timeline, knowledge and AI"
INTRO = ("What an agent can search, create and record on the Agent Desktop follows the business role (services, read / write access, apps) "
         "and the page layout assigned to the role; it is not set on the Agent Desktop itself. Settings in Configuration Guide v1.7 section 2.4.2; "
         "business design in BPD-09 draft v0.3. Agreed in workshop 2 and tested per role with tests AD-1 to AD-14.")
CONTROLS = [
    ("Business services", "No service: the entity is not in search, not in Create and not in the navigation (Users and Control > Roles)"),
    ("Read / write access", "Restricted read: fewer records found; no write: view only. With two roles the more permissive one wins"),
    ("Apps", "Switch off the screen of a service the role keeps"),
    ("Page layouts by role", "Hide search entities, Create entries, sections and fields for a group (front office / back office)"),
    ("Role-based fields and values", "Fields mandatory or hidden per role (e.g. contact reason); case types or reasons per team"),
    ("Always there", "Search cannot be removed from a role; limit its entities instead"),
]
ROLES = [
    ("Z_CSR, Z_SUPERVISOR", "Search: individual customers, accounts, contacts, contract accounts, premises, cases\n"
                            "Create: Individual Customer, Account, Contact, Case, move-in / move-out / transfer, payment"),
    ("Z_BILLING, Z_COLLECTIONS", "Search: customers, contract accounts, cases\nCreate: Case; payment (Z_COLLECTIONS)"),
    ("Z_METERING, Z_FIELD_DISPATCH", "Search: customers, premises, cases, service orders\nCreate: Case, Service Order"),
    ("Z_WATER_QUALITY, Z_CROSS_CONNECTION, Z_NEW_SERVICE", "Search: customers, premises, cases\nCreate: Case (own case types); Individual Customer (Z_NEW_SERVICE)"),
    ("All roles – hidden", "Search: Registered Products, Employees, Suppliers, Supplier Contacts, Installed Bases\n"
                           "Create: Registered Product, Functional Locations, Installed Base, Utilities Sales Contract"),
    ("Interactions", "Automatic when a call or chat is accepted (General Settings: Create Activity from Interaction, inbound and outbound). "
                     "Manual in the Interaction Log (Call, Chat, In-Person) for walk-ins and calls while the widget is down. "
                     "Opening a customer without a contact creates no interaction (proposal SC-I08)"),
]
QNEW = [
    "Agent Desktop search: which entities do CSRs and back-office roles need (proposal: customers, contract accounts, premises, cases)? "
    "May Registered Products, Employees, Suppliers and Supplier Contacts be hidden? (Configuration Guide 2.4.2, AD-D1)",
    "Create menu: please confirm the Create entries per role (Configuration Guide 2.4.2). May CSRs create service orders, or only dispatch and metering? (AD-D2)",
    "Should the Agent Desktop be the same for all roles, or differ for front office and back office (page layouts by role)? (AD-D3)",
    "Is a meter-number search needed on the Agent Desktop (S/4 utilities object finder; extra set-up in S/4 and Integration Suite)? (AD-D4)",
]
QIDS = [f"09.{30 + i}" for i in range(len(QNEW))]
ST_NEW = [
    ("ST-09.018", "FE-09.1", "1.2", "As a CSR, I want the Agent Desktop search to offer only the entities I work with so that I find the customer quickly.",
     "Given the Z_CSR role, when I open the search entity list, then Registered Products, Employees, Suppliers and Supplier Contacts are not offered. / "
     "Given a contract account ID or premise ID, when I search, then the customer is found and Accept opens the Customer Hub."),
    ("ST-09.019", "FE-09.1", "1.2", "As a team lead, I want the Create menu to show only the records my team may create so that agents do not create unused or wrong records.",
     "Given the Z_CSR role, when I open Create, then Individual Customer, Account, Contact, Case, move-in / move-out and payment are offered and "
     "Registered Product, Functional Locations and Installed Base are not. / Given the Z_METERING role, when I open Create, then Case and Service Order are offered."),
    ("ST-09.020", "FE-09.1", "1.3", "As a CSR at the walk-in counter, I want to record an in-person contact in the Interaction Log so that walk-ins are counted with a reason.",
     "Given no call or chat is open, when I choose In-Person in the Interaction Log, enter a subject and a contact reason and save, then an in-person "
     "interaction of type ZWLK is on the customer timeline and in the contact reports."),
]
CHANGE = ("BPD-09 Agent Desktop role settings (BPD-09 draft v0.3, Configuration Guide v1.7 section 2.4.2): new chapter with the role controls, "
          "search entities and Create entries per business role and automatic / manual interactions; workshop 2 extended to 3 h for search and "
          "Create by role; questions 09.30–09.33; stories ST-09.018–ST-09.020. Questionnaires v1.5 and SAFe Backlog v1.3 updated the same way.")

# ---------------------------------------------------------------- Word
d = docx.Document(PACK[0])
body = d.element.body
T0 = d.tables[0]
info = {r.cells[0].text: r for r in T0.rows}
set_cell(info["Document"].cells[1], "NNWW SCv2 BPD Workshop Pack v1.6 – for workshop preparation")
set_cell(info["Companion files"].cells[1], "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.5.xlsx (questions with answer columns); "
         "NNWW_SCv2_SAFe_Backlog_v1.3.xlsx (epics, features, stories, acceptance criteria – import-ready for Jira / Azure DevOps)")
tr = copy.deepcopy(info["Change in v1.5"]._tr)
info["Change in v1.5"]._tr.addprevious(tr)
row = next(r for r in T0.rows if r._tr is tr)
set_cell(row.cells[0], "Change in v1.6"); set_cell(row.cells[1], CHANGE)
n_size = 0
for p in d.paragraphs:
    if p.text.startswith("Backlog size."):
        set_para(p._p, "Backlog size. Totals: 9 epics, 30 features, 80 stories (66 user stories – one per process plus 2 CTI stories, "
                       "2 proposal stories and 3 Agent Desktop role stories – and 14 enabler stories). WSJF values and story points are left for PI Planning.")
        n_size += 1
    if p.text.startswith("40 workshops in total"):
        set_para(p._p, "40 workshops in total (about 91 hours), run per chapter; each BPD closes with one playback and one sign-off.")
        n_size += 1
assert n_size == 2, n_size
T4 = d.tables[4]
for r in T4.rows:
    if r.cells[0].text == "BPD-09":
        assert r.cells[-1].text == "29"; set_cell(r.cells[-1], "33")
    if r.cells[0].text == "Total":
        assert r.cells[-1].text == "168"; set_cell(r.cells[-1], "172")

kids = list(body.iterchildren())
i9 = next(i for i, e in enumerate(kids) if text(e).startswith("BPD-09 Agent Desktop") and e.tag == W + "p")
sec9 = kids[i9:]
h_cti = next(e for e in sec9 if e.tag == W + "p" and text(e).startswith("Chapter CTI"))
p_cti = h_cti.getnext()
t_cti = p_cti.getnext()
assert t_cti.tag == W + "tbl"
h_new = copy.deepcopy(h_cti); set_para(h_new, "Agent Desktop role settings – search, Create menu and interactions (new)")
p_new = copy.deepcopy(p_cti); set_para(p_new, INTRO)
t1 = new_table(t_cti, CONTROLS, header=["Control", "What it controls"])
p2 = copy.deepcopy(p_cti); set_para(p2, "Proposal per business role (roles from the Security, Roles and Identity Design; to confirm in workshop 2):")
t2 = new_table(t_cti, ROLES, header=["Business role", "Search entities and Create entries"])
anchor = t_cti
for el in (h_new, p_new, t1, p2, t2):
    anchor.addnext(el); anchor = el

def section_tbl(header_start):
    return next(tbl_from(e) for e in body.iterchildren() if e.tag == W + "tbl" and e in set(list(body.iterchildren())[i9:])
                and text(e).startswith(header_start))

tw = section_tbl("#WorkshopType")
r2 = next(r for r in tw.rows if r.cells[0].text == "2")
set_cell(r2.cells[1], WS2_NAME); set_cell(r2.cells[3], r2.cells[3].text + ", Agent Desktop role settings"); set_cell(r2.cells[4], "3 h")
tq = section_tbl("QWorkshopQuestion")
assert tq.rows[-1].cells[0].text == "09.29"
for qid, q in zip(QIDS, QNEW):
    add_row(tq, [qid, "2", q])
ts = section_tbl("IDFeatureRefStory")
assert ts.rows[-1].cells[0].text == "ST-09.017"
last9 = next(r for r in ts.rows if r.cells[0].text == "ST-09.013")
anchor = next(r for r in ts.rows if r.cells[0].text == "ST-09.013")._tr
for sid, fe, ref, story, ac in ST_NEW:
    rr = add_row(ts, [sid, fe, ref, story, ac], template=last9)
for p in d.sections[0].footer.paragraphs + d.sections[0].header.paragraphs:
    for r in p.runs:
        if "v1.5" in r.text:
            r.text = r.text.replace("v1.5", "v1.6")
d.save(PACK[1])

# ---------------------------------------------------------------- questionnaires v1.5
wb = openpyxl.load_workbook(QUES[0])
ins = wb["Instructions"]
for row in ins.iter_rows():
    c = row[0]
    if isinstance(c.value, str):
        if c.value.endswith("Questionnaires v1.4"):
            c.value = c.value.replace("v1.4", "v1.5")
        elif c.value.startswith("BPD-09 |"):
            c.value = c.value.replace("| 29", "| 33")
ws9 = wb["BPD-09"]
for r in ws9.iter_rows(min_row=2):
    if r[1].value == "2":
        r[2].value = WS2_NAME
last = ws9.max_row
assert ws9.cell(last, 1).value == "09.29"
for k, (qid, q) in enumerate(zip(QIDS, QNEW), start=1):
    for j, v in enumerate([qid, "2", WS2_NAME, q, None, None, None, "Open"], start=1):
        c = ws9.cell(last + k, j); c.value = v; c._style = copy.copy(ws9.cell(last, j)._style)
wb.save(QUES[1])

# ---------------------------------------------------------------- SAFe backlog v1.3
wb = openpyxl.load_workbook(BACK[0])
ws = wb["Backlog"]
H = [c.value for c in ws[1]]
col = {h: i + 1 for i, h in enumerate(H)}
ids = [ws.cell(i, 1).value for i in range(1, ws.max_row + 1)]
i13 = ids.index("ST-09.013") + 1
tmpl = [copy.copy(ws.cell(i13, j)._style) for j in range(1, ws.max_column + 1)]
i17 = ids.index("ST-09.017") + 1
ws.insert_rows(i17 + 1, len(ST_NEW))
for k, (sid, fe, ref, story, ac) in enumerate(ST_NEW, start=1):
    vals = [sid, "Story", fe, story, story, ac, "BPD-09", ref, "NNWW;SCv2;BPD-09", None, None]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(i17 + k, j); c.value = v; c._style = copy.copy(tmpl[j - 1])
if ws.auto_filter.ref:
    ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(ws.max_column)}{ws.max_row}"
types = [ws.cell(i, 2).value for i in range(2, ws.max_row + 1)]
n = {k: types.count(k) for k in ("Epic", "Feature", "Enabler Feature", "Story", "Enabler Story")}
assert n == {"Epic": 9, "Feature": 22, "Enabler Feature": 8, "Story": 66, "Enabler Story": 14}, n
wb.save(BACK[1])
print(PACK[1]); print(QUES[1]); print(BACK[1]); print(n)
