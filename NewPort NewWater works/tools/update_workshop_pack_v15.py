# -*- coding: utf-8 -*-
"""BPD Workshop Pack v1.5, Pre-Workshop Questionnaires v1.4 and SAFe Backlog v1.2 for BPD Catalogue v2.0.

The new BPD-09 Agent Desktop, Channels and Contact Center takes chapters CS-06, CS-19 and CS-21 from BPD-03 and gets a
new CTI chapter. BPD-03 becomes Case Management and Complaints. Moved items get BPD-09 IDs (ST-09.xxx, 09.x);
items that stay in BPD-03 keep their IDs, so references in other documents stay valid. The pack builder is older
than v1.4, so v1.5 is made from v1.4 itself.
Usage: python tools/update_workshop_pack_v15.py
"""
import copy
import os
import docx
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
PACK = [os.path.join(SC, f"NNWW_SCv2_BPD_Workshop_Pack_v{v}.docx") for v in ("1.4", "1.5")]
QUES = [os.path.join(SC, f"NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v{v}.xlsx") for v in ("1.3", "1.4")]
BACK = [os.path.join(SC, f"NNWW_SCv2_SAFe_Backlog_v{v}.xlsx") for v in ("1.1", "1.2")]
TITLE9 = "Agent Desktop, Channels and Contact Center (incl. CTI)"
TITLE3 = "Case Management and Complaints"

# ---------------------------------------------------------------- shared content
EPIC3 = {
    "Epic hypothesis statement": "For NNWW agents, back-office teams and supervisors who must follow up customer requests, the SCv2 case "
    "management is a standard case framework with service levels, routing, escalation and approvals that makes every follow-up visible "
    "and on time. Unlike CRM 7.0 service requests and custom reports, our solution gives one case model for all 16 case types.",
    "Business outcomes": "Cases resolved within SLA ≥ [x]%; Escalated cases reduced by [x]%; Formal complaints answered within the policy time = 100%",
    "Leading indicators": "Case backlog age by team; % cases routed to the right team first time; Approval cycle time",
    "MVP": "8 highest-volume case types with categories, SLA, routing and escalation; complaint approval",
    "Nonfunctional requirements": "Case save < [2] s; Case data retained per City records policy; Approvals auditable",
}
EPIC9 = {
    "Epic hypothesis statement": "For NNWW contact-center agents and supervisors who handle ~9,600 calls a month plus e-mail, chat and "
    "walk-ins, the SCv2 agent desktop with CTI is an omnichannel workspace that identifies the caller, records every contact with a reason "
    "and shows alerts and knowledge in one screen. Unlike CRM 7.0 Interaction Center with manual interaction records, our solution creates "
    "interactions automatically and lets supervisors count every contact.",
    "Business outcomes": "First-contact resolution raised to [x]%; Average handle time reduced by [x]%; Contacts with a recorded reason ≥ [x]%",
    "Leading indicators": "% of calls with screen-pop; % of contacts with an interaction; Knowledge / AI summary usage per agent",
    "MVP": "Phone (CTI) and e-mail channels, identification, timeline, alerts A01–A05, contact reasons and supervisor dashboards",
    "Nonfunctional requirements": "Screen-pop < [2] s after call accept; Customer Hub load < [3] s; Recording link and interaction data retained per City policy",
}
CTI = [
    ("Identification", "Search by caller number (ANI) on accept; one match opens the Customer Hub; several matches show a list; no match opens search"),
    ("IVR hand-off", "Which call data the IVR passes (contract account, intent, verified flag) and how many fields are used"),
    ("Verification", "Which steps the agent may skip when the IVR verified the caller"),
    ("Interaction", "Phone-call interaction created automatically for inbound and outbound calls; outbound needs the accept message from the adapter"),
    ("Transfer", "Warm and cold transfer rules; what the second agent sees"),
    ("Outbound", "Click-to-dial from the customer; caller ID shown to customers; callbacks from tasks"),
    ("Wrap-up", "Contact reason at the end of each call; after-call work time"),
    ("Recording", "Link to the Zoom recording on the interaction; consent message in the IVR; retention"),
    ("Failure", "What agents do when the widget is down: log the call in the Interaction Log"),
    ("Volumes and service", "About 9,600 calls a month; screen-pop target under 2 seconds; service-level targets per queue"),
]
WS3 = [("1", "Case framework I: case types, categories, statuses", "Design", "2.1, 2.5", "3 h", "Customer Service, Billing, Collections, Field, Water Quality"),
       ("2", "Case framework II: service levels, routing, escalation, approvals", "Design", "2.2", "3 h", "Customer Service supervisors, Finance (approvals)"),
       ("3", "Complaints, claims and compliments", "Design", "2.4", "2 h", "Customer Service"),
       ("4", "Forms, notes, attachments and library", "Design", "Shared design area", "2 h", "Customer Service, Records management, IT"),
       ("5", "BPD-03 playback and sign-off", "Playback", "All", "2 h", "Approver")]
WS3_MAP = {"3": "1", "4": "2", "5": "3", "6": "4", "8": "5"}
WS9 = [("1", "Contact center channels: phone, IVR hand-off, e-mail, chat, SMS, walk-in", "Fit-to-standard demo", "1.1, 1.4, 1.5, 1.8", "3 h", "Customer Service, IT telephony, contact-centre vendor"),
       ("2", "Identification, timeline, knowledge and AI", "Fit-to-standard demo", "1.2, 1.3, 1.7, 1.9", "2 h", "Customer Service leads, trainers"),
       ("3", "CTI design with the Zoom vendor", "Design", "1.1", "3 h", "Customer Service, IT telephony, Zoom"),
       ("4", "Business alerts and customer insights", "Design", "1.6", "2 h", "Customer Service, Collections"),
       ("5", "Supervision, contact reasons and analytics", "Design", "11.1, 11.2", "2 h", "Customer Service management"),
       ("6", "BPD-09 playback and sign-off", "Playback", "All", "2 h", "Approver + co-approver")]
WS9_NAME = {w[0]: w[1] for w in WS9}
WS3_NAME = {w[0]: w[1] for w in WS3}
# BPD-09 questions in order: (new id, workshop, old BPD-03 id or None, text for new questions)
Q9 = [("1", "03.1", None), ("1", "03.2", None), ("1", "03.3", None),
      ("1", None, "SMS: go-live, Phase 2 or not at all; SMS to case without an agent (SC-I07, IN-16); consent and opt-out rules (IN-17)."),
      ("1", None, "Chat and SMS: service hours, after-hours handling and Spanish."),
      ("2", "03.4", None), ("2", "03.5", None), ("2", "03.6", None),
      ("2", None, "Walk-ins and calls while the widget is down: may we measure 4 weeks after go-live and build SC-I08 only if 5 % or more of agent cases have no interaction (IN-18)?")]
Q9 += [("3", None, f"CTI – {t}: please confirm or change the proposal: {r}.") for t, r in CTI]
Q9 += [("3", "03.31", None), ("3", "03.33", None), ("4", "03.13", None), ("4", "03.34", None),
       ("5", "03.15", None), ("5", "03.20", None), ("5", "03.21", None), ("5", "03.22", None), ("5", "03.23", None),
       ("5", None, "Contact reasons: please confirm the proposed list CR_BILL … CR_OTH (Contact Reporting and Agent Activity Setup Guide v1.0) and that a reason is mandatory at wrap-up.")]
Q9 = [(f"09.{i}", w, old, txt) for i, (w, old, txt) in enumerate(Q9, start=1)]
MOVED_Q = {old: new for new, w, old, txt in Q9 if old}
assert MOVED_Q["03.20"] == "09.25" and MOVED_Q["03.23"] == "09.28"   # Configuration Guide v1.6 cites these
# stories: old -> (new id, new feature)
ST_MOVE = {"ST-03.001": ("ST-09.001", "FE-09.1"), "ST-03.002": ("ST-09.002", "FE-09.1"), "ST-03.003": ("ST-09.003", "FE-09.1"),
           "ST-03.004": ("ST-09.004", "FE-09.1"), "ST-03.005": ("ST-09.005", "FE-09.1"), "ST-03.006": ("ST-09.006", "FE-09.1"),
           "ST-03.011": ("ST-09.007", "FE-09.2"), "ST-03.012": ("ST-09.008", "FE-09.3"), "ST-03.013": ("ST-09.009", "FE-09.3"),
           "ST-03.014": ("ST-09.014", "EN-09"), "ST-03.016": ("ST-09.015", "EN-09")}
ST_NEW = [
    ("ST-09.010", "FE-09.4", "1.1", "As a CSR, I want to transfer a call to another team with its context so that the customer does not repeat the story.",
     "Given an active call with an open interaction, when I make a warm transfer to Billing, then the second agent sees the same customer and interaction. / Given a cold transfer, when the call is accepted, then the customer is identified again by caller number."),
    ("ST-09.011", "FE-09.4", "1.3", "As a CSR, I want a simple way to record a call when the CTI widget is down so that every contact is still counted.",
     "Given the widget is unavailable, when I log the call in the Interaction Log with a contact reason, then a phone-call interaction is created on the customer timeline."),
    ("ST-09.012", "FE-09.1", "1.8", "As a customer, I want to report a leak by text message so that I get a case number without calling (proposal SC-I07).",
     "Given an SMS from a known number, when it is received, then an interaction and a case are created and the case number is sent back by SMS."),
    ("ST-09.013", "FE-09.3", "1.9", "As a supervisor, I want every agent case to have an interaction so that contact reports are complete (conditional SC-I08).",
     "Given a Phone or Walk-in case saved without an interaction, when the scheduled flow runs, then a matching interaction is created and linked to the case."),
    ("ST-09.016", "EN-09", "SC-I07", "As the solution team, we need inbound SMS to create the interaction and the case (SC-I07) so that customers can report by text.",
     "Given a provider webhook with an SMS, when the iFlow runs, then the chat-service and case-service APIs create the interaction and case and the reply SMS is sent."),
    ("ST-09.017", "EN-09", "SC-I08", "As the solution team, we need an automatic interaction for agent cases without a contact (SC-I08) so that contacts are counted.",
     "Given a Phone case older than 30 minutes without an interaction, when the flow runs, then one phone-call interaction is created and linked; a second run creates nothing."),
]
FE_MOVE = {"FE-03.1": "FE-09.1", "FE-03.4": "FE-09.2", "FE-03.5": "FE-09.3"}
FE_NEW = ("FE-09.4", "Business", "Phone and CTI integration",
          "Screen-pop, IVR call data, transfers and wrap-up from the Zoom widget cut handle time and record every call.",
          "Caller identified by number on accept; IVR call data shown; transfers keep the interaction; contact reason at wrap-up; widget-down procedure in place")
EN9 = ("EN-09", "Enabler", f"{TITLE9} – extensions and integrations",
       "Building D8 (only if Zoom has no delivered adapter) and G12, and SC-I07 / SC-I08 if agreed, closes the gaps in this BPD with clean-core extensions.",
       "Each enabler story accepted; Clean-core rules met (released APIs, no SAP object modification); Monitoring and error handling in place")
LEGACY9 = {"214", "221", "223", "224", "227", "228", "229", "378", "379", "383"}
CHANGE = ("New BPD-09 Agent Desktop, Channels and Contact Center (BPD Catalogue v2.0): chapters CS-06, CS-19 and CS-21 moved from BPD-03, "
          "new CTI chapter with 10 rules, epic EP-09 with features FE-09.1–FE-09.4, 17 stories (9 moved, 2 CTI, 2 proposals, 4 enablers), "
          "6 workshops and 29 questions (15 moved, 14 new). BPD-03 renamed Case Management and Complaints; items that stay keep their IDs. "
          "Questionnaires v1.4 and SAFe Backlog v1.2 updated the same way.")

# ---------------------------------------------------------------- Word helpers
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def text(el):
    return "".join(x.text or "" for x in el.iter(W + "t"))


def set_cell(cell, value):
    p = cell.paragraphs[0]
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    if p.runs:
        p.runs[0].text = value
    else:
        p.add_run(value)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def set_para(el, value):
    rs = el.findall(W + "r")
    for r in rs[1:]:
        el.remove(r)
    ts = rs[0].findall(W + "t")
    for t in ts[1:]:
        rs[0].remove(t)
    ts[0].text = value
    ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def tbl(el):
    return next(t for t in d.tables if t._tbl is el)


def add_row(t, values, template=None):
    src = template if template is not None else t.rows[-1]
    tr = copy.deepcopy(src._tr)
    t._tbl.append(tr)
    row = next(r for r in t.rows if r._tr is tr)
    for c, v in zip(row.cells, values):
        set_cell(c, v)
    return row


def new_table(src_el, rows, header=None):
    """Copy of a table: same header (or a new one), rows built from its first data row."""
    el = copy.deepcopy(src_el)
    t = tbl_from(el)
    tmpl = copy.deepcopy(t.rows[1]._tr)
    for r in list(t.rows)[1:]:
        el.remove(r._tr)
    if header:
        for c, v in zip(t.rows[0].cells, header):
            set_cell(c, v)
    for vals in rows:
        tr = copy.deepcopy(tmpl)
        el.append(tr)
        row = next(r for r in t.rows if r._tr is tr)
        for c, v in zip(row.cells, vals):
            set_cell(c, v)
    return el


def tbl_from(el):
    return docx.table.Table(el, d._body)


d = docx.Document(PACK[0])
body = d.element.body
kids = list(body.iterchildren())
i3 = next(i for i, e in enumerate(kids) if text(e) == "BPD-03 Customer Interaction and Case Management")
i4 = next(i for i, e in enumerate(kids) if text(e).startswith("BPD-04 Billing Inquiries"))
sec3 = kids[i3:i4]


def find3(start, tag="p", n=0):
    hits = [e for e in sec3 if e.tag == W + tag and text(e).startswith(start)]
    return hits[n]


def next_tbl(el):
    e = el.getnext()
    while e.tag != W + "tbl":
        e = e.getnext()
    return e


# document control and conventions
T0 = d.tables[0]
info = {r.cells[0].text: r for r in T0.rows}
set_cell(info["Document"].cells[1], "NNWW SCv2 BPD Workshop Pack v1.5 – for workshop preparation")
b = info["Basis"].cells[1]
set_cell(b, b.text.replace("BPD Catalogue v1.5 (8 BPDs, 21 chapters)", "BPD Catalogue v2.0 (9 BPDs, 22 chapters)"))
set_cell(info["Companion files"].cells[1], "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.4.xlsx (questions with answer columns); "
         "NNWW_SCv2_SAFe_Backlog_v1.2.xlsx (epics, features, stories, acceptance criteria – import-ready for Jira / Azure DevOps)")
tr = copy.deepcopy(info["Change in v1.4"]._tr)
info["Change in v1.4"]._tr.addprevious(tr)
row = next(r for r in T0.rows if r._tr is tr)
set_cell(row.cells[0], "Change in v1.5"); set_cell(row.cells[1], CHANGE)
for t in d.tables[:4]:
    for r in t.rows:
        for c in r.cells:
            if "EP-01 … EP-08" in c.text:
                set_cell(c, c.text.replace("EP-01 … EP-08", "EP-01 … EP-09"))
for p in d.paragraphs:
    if p.text.startswith("Backlog size."):
        set_para(p._p, "Backlog size. Totals: 9 epics, 30 features, 77 stories (63 user stories – one per process plus 2 CTI stories and "
                       "2 proposal stories – and 14 enabler stories). WSJF values and story points are left for PI Planning.")
    if p.text.startswith("37 workshops in total"):
        set_para(p._p, "40 workshops in total (about 90 hours), run per chapter; each BPD closes with one playback and one sign-off.")
T4 = d.tables[4]
for r in T4.rows:
    if r.cells[0].text == "BPD-03":
        for c, v in zip(r.cells[1:], [TITLE3, "4", "3", "1", "0", "4", "5", "19"]):
            set_cell(c, v)
tot = next(r for r in T4.rows if r.cells[0].text == "Total")
r9 = copy.deepcopy(T4.rows[-2]._tr)
tot._tr.addprevious(r9)
r9 = next(r for r in T4.rows if r._tr is r9)
for c, v in zip(r9.cells, ["BPD-09", TITLE9, "9", "7", "2", "0", "10", "6", "29"]):
    set_cell(c, v)
for c, v in zip(tot.cells[2:], ["59", "51", "8", "0", "", "40", "168"]):
    set_cell(c, v)

# ---------------------------------------------------------------- BPD-03 section: pick up elements that move
h1_3 = sec3[0]
set_para(h1_3, f"BPD-03 {TITLE3}")
hdr3 = tbl(next_tbl(h1_3))
set_cell(hdr3.rows[1].cells[1], "—"); set_cell(hdr3.rows[1].cells[2], "CS-07, CS-13")
h2_proc = find3("Processes and fit-to-standard")


def chapter(code):
    h = find3(f"Chapter {code} ")
    p = h.getnext()
    return [h, p, next_tbl(p)]


ch06, ch19, ch21 = chapter("CS-06"), chapter("CS-19"), chapter("CS-21")
h2_frice = find3("FRICE-W details")
p_nodev = find3("No developments")
set_para(p_nodev, "Developments: D4 (system-generated cases) and D3 + D7 (thank-you letter) – see the Development Register v1.3.")
p_leg = find3("Legacy objects replaced.")
t_leg_el = next_tbl(p_leg)
t_leg = tbl(t_leg_el)
leg9 = [r for r in t_leg.rows[1:] if r.cells[0].text in LEGACY9]
set_para(p_leg, "Legacy objects replaced. 4 legacy custom objects from RFP Attachment A are replaced or retired by this BPD:")
h2_back = find3("Agile backlog (SAFe 6)")
h3_epic = find3("Epic EP-03")
set_para(h3_epic, "Epic EP-03 – Case management with service levels, routing and approvals")
t_epic_el = next_tbl(h3_epic)
t_epic = tbl(t_epic_el)
for r in t_epic.rows[1:]:
    set_cell(r.cells[1], EPIC3[r.cells[0].text])
h3_feat = find3("Features")
t_feat_el = next_tbl(h3_feat)
t_feat = tbl(t_feat_el)
feat_rows = {r.cells[0].text: r for r in t_feat.rows[1:]}
h3_st = find3("Stories and acceptance criteria")
t_st_el = next_tbl(h3_st)
t_st = tbl(t_st_el)
st_rows = {r.cells[0].text: r for r in t_st.rows[1:]}
h2_ws = find3("Workshops")
t_ws_el = next_tbl(h2_ws)
h2_q = find3("Pre-workshop questionnaire")
t_q_el = next_tbl(h2_q)
t_q = tbl(t_q_el)
p_docs = find3("Supporting documents requested.")

# BPD-09 tables built from copies before BPD-03 rows are removed
fe9 = []
for old, new in FE_MOVE.items():
    vals = [c.text for c in feat_rows[old].cells]
    vals[0] = new
    fe9.append(vals)
fe9 += [list(FE_NEW), list(EN9)]
t_feat9 = new_table(t_feat_el, fe9)
st9 = []
for old, (new, fe) in ST_MOVE.items():
    vals = [c.text for c in st_rows[old].cells]
    vals[0], vals[1] = new, fe
    st9.append(vals)
st9 += [list(s) for s in ST_NEW]
st9.sort(key=lambda v: v[0])
t_st9 = new_table(t_st_el, st9)
qrows = {r.cells[0].text: [c.text for c in r.cells] for r in t_q.rows[1:]}
q9 = []
for new, w, old, txt in Q9:
    q9.append([new, w, qrows[old][2] if old else txt])
t_q9 = new_table(t_q_el, q9)
t_ws9 = new_table(t_ws_el, [list(w) for w in WS9])
t_epic9 = new_table(t_epic_el, [[k, v] for k, v in EPIC9.items()])
t_cti = new_table(t_epic_el, [list(c) for c in CTI], header=["Topic", "Business rule to agree in workshop 3"])
t_leg9 = new_table(t_leg_el, [[c.text for c in r.cells] for r in leg9])
hdr9 = new_table(hdr3._tbl, [["Customer Service", "IT (telephony / Zoom)", "CS-06, CS-19, CS-21, CTI (new)", "1", "—"]])

# remove moved rows from BPD-03 tables and rebuild its workshops
for old in FE_MOVE:
    t_feat_el.remove(feat_rows[old]._tr)
en3 = feat_rows["EN-03"]
set_cell(en3.cells[2], f"{TITLE3} – extensions and integrations")
set_cell(en3.cells[3], en3.cells[3].text.replace("Building D8, D4, G12", "Building D4 (and D3 + D7 for letters)"))
for old in ST_MOVE:
    t_st_el.remove(st_rows[old]._tr)
for r in leg9:
    t_leg_el.remove(r._tr)
for r in list(t_q.rows)[1:]:
    q = r.cells[0].text
    if q in MOVED_Q:
        t_q_el.remove(r._tr)
    else:
        set_cell(r.cells[1], WS3_MAP[r.cells[1].text])
t_ws = tbl(t_ws_el)
tmpl = copy.deepcopy(t_ws.rows[1]._tr)
for r in list(t_ws.rows)[1:]:
    t_ws_el.remove(r._tr)
for w in WS3:
    tr = copy.deepcopy(tmpl); t_ws_el.append(tr)
    row = next(r for r in t_ws.rows if r._tr is tr)
    for c, v in zip(row.cells, w):
        set_cell(c, v)

# ---------------------------------------------------------------- BPD-09 section at the end
last = [e for e in body.iterchildren() if e.tag == W + "p" and text(e).startswith("Supporting documents requested.")][-1]
cursor = last


def put(el):
    global cursor
    cursor.addnext(el)
    cursor = el
    return el


def clone(el, value=None):
    c = copy.deepcopy(el)
    if value is not None:
        set_para(c, value)
    return c


put(clone(h1_3, f"BPD-09 {TITLE9}"))
put(hdr9)
put(clone(h2_proc))
for e in ch06:
    put(e)
t06 = tbl(ch06[2])
add_row(t06, ["1.8", "SMS intake (proposal SC-I07)", "Option A: SMS to an agent through the provider widget. Option SC-I07: SMS creates the "
              "interaction and the case without an agent", "Messaging interaction, case", "Gap – NNWW extension (proposal)", "SC-I07", "New (no SMS today)"])
add_row(t06, ["1.9", "Contact count completeness (conditional SC-I08)", "Standard: CTI, e-mail and chat create interactions; Interaction Log "
              "for manual entry. SC-I08 adds an interaction to agent cases without one, only if the measured gap is 5 % or more",
              "Interactions, case", "Fit – standard (SC-I08 only if needed)", "SC-I08", "New"])
put(clone(ch06[0], "Chapter CTI – Phone and CTI integration (new)"))
put(clone(ch06[1], "Zoom Contact Center in the SCv2 Live Activity Center: how callers are identified, what the IVR passes, verification, "
                   "transfers, callbacks, wrap-up, recording and the procedure when the widget is down. The adapter and its configuration "
                   "are in the D8 design and the CTI configuration guide."))
put(t_cti)
for e in ch19 + ch21:
    put(e)
put(clone(h2_frice))
put(clone(p_nodev, "Developments: D8 (only if Zoom has no delivered SvC V2 adapter) and G12; proposals SC-I07 and SC-I08 – see the "
                   "Development Register v1.3."))
put(clone(p_leg, "Legacy objects replaced. 10 legacy custom objects from RFP Attachment A are replaced or retired by this BPD:"))
put(t_leg9)
put(clone(h2_back))
put(clone(h3_epic, f"Epic EP-09 – Omnichannel agent desktop and contact center"))
put(t_epic9)
put(clone(h3_feat))
put(t_feat9)
put(clone(h3_st))
put(t_st9)
put(clone(h2_ws))
put(t_ws9)
put(clone(h2_q))
put(t_q9)
put(clone(p_docs))
for s in d.sections:
    for p in s.footer.paragraphs:
        for r in p.runs:
            r.text = r.text.replace("v1.4", "v1.5").replace("16 December 2026", "17 December 2026")
d.save(PACK[1])

# ---------------------------------------------------------------- questionnaires v1.4
wb = openpyxl.load_workbook(QUES[0])
ins = wb["Instructions"]
for row in ins.iter_rows():
    c = row[0]
    if isinstance(c.value, str):
        if c.value.endswith("Questionnaires v1.3"):
            c.value = c.value.replace("v1.3", "v1.4")
        elif c.value.startswith("BPD-03 |"):
            c.value = f"BPD-03 | {TITLE3} | Customer Service | 5 | 19"
        elif c.value.startswith("BPD-08 |"):
            last_ins = c
r = last_ins.row + 1
ins.cell(r, 1).value = f"BPD-09 | {TITLE9} | Customer Service | 6 | 29"
ins.cell(r, 1)._style = copy.copy(last_ins._style)
ws3 = wb["BPD-03"]
old = {ws3.cell(i, 1).value: [ws3.cell(i, j).value for j in range(1, ws3.max_column + 1)] for i in range(2, ws3.max_row + 1)}
ws9 = wb.copy_worksheet(ws3)
ws9.title = "BPD-09"
ws9.freeze_panes = ws3.freeze_panes
rows9 = []
for new, w, o, txt in Q9:
    base = list(old[o]) if o else [None, None, None, txt, "", "", "", "Open"]
    base[0], base[1], base[2] = new, w, WS9_NAME[w]
    rows9.append(base)
for i, vals in enumerate(rows9, start=2):
    for j, v in enumerate(vals, start=1):
        ws9.cell(i, j).value = v
        ws9.cell(i, j)._style = copy.copy(ws3.cell(min(i, ws3.max_row), j)._style)
for i in range(len(rows9) + 2, ws9.max_row + 1):
    for j in range(1, ws9.max_column + 1):
        ws9.cell(i, j).value = None
keep = [v for k, v in old.items() if k not in MOVED_Q]
for v in keep:
    v[1] = WS3_MAP[str(v[1])]
    v[2] = WS3_NAME[v[1]]
for i in range(2, ws3.max_row + 1):
    vals = keep[i - 2] if i - 2 < len(keep) else [None] * ws3.max_column
    for j, v in enumerate(vals, start=1):
        ws3.cell(i, j).value = v
ws3.delete_rows(len(keep) + 2, ws3.max_row)
ws9.delete_rows(len(rows9) + 2, ws9.max_row)
assert len(keep) == 19 and len(rows9) == 29
wb.save(QUES[1])

# ---------------------------------------------------------------- SAFe backlog v1.2
wb = openpyxl.load_workbook(BACK[0])
ws = wb["Backlog"]
H = [c.value for c in ws[1]]
rows = [[c.value for c in r] for r in ws.iter_rows(min_row=2)]
styles = [[copy.copy(c._style) for c in r] for r in ws.iter_rows(min_row=2)]
col = {h: i for i, h in enumerate(H)}
by_id = {r[0]: r for r in rows}
lab9 = "NNWW;SCv2;BPD-09"
ep3 = by_id["EP-03"]
ep3[col["Summary"]] = "Case management with service levels, routing and approvals"
ep3[col["Description / Hypothesis"]] = EPIC3["Epic hypothesis statement"]
ep3[col["Acceptance Criteria"]] = f"Outcomes: {EPIC3['Business outcomes']}\nMVP: {EPIC3['MVP']}"
ep3[col["Chapter / Ref"]] = "CS-07, CS-13"
en3 = by_id["EN-03"]
en3[col["Summary"]] = f"{TITLE3} – extensions and integrations"
en3[col["Description / Hypothesis"]] = en3[col["Description / Hypothesis"]].replace("Building D8, D4, G12", "Building D4 (and D3 + D7 for letters)")
new9 = [["EP-09", "Epic", "", "Omnichannel agent desktop and contact center", EPIC9["Epic hypothesis statement"],
         f"Outcomes: {EPIC9['Business outcomes']}\nMVP: {EPIC9['MVP']}", "BPD-09", "CS-06, CS-19, CS-21, CTI", lab9, None, None]]
for old_id, new_id in FE_MOVE.items():
    r = list(by_id[old_id]); r[0], r[col["Parent ID"]], r[col["BPD"]], r[col["Labels"]] = new_id, "EP-09", "BPD-09", lab9
    new9.append(r)
new9.append([FE_NEW[0], "Feature", "EP-09", FE_NEW[2], "Benefit hypothesis: " + FE_NEW[3], "- " + FE_NEW[4].replace("; ", "\n- "),
             "BPD-09", "CTI", lab9, None, None])
new9.append([EN9[0], "Enabler Feature", "EP-09", EN9[2], "Benefit hypothesis: " + EN9[3], "- " + EN9[4].replace("; ", "\n- "),
             "BPD-09", "—", lab9, None, None])
st_new = []
for old_id, (new_id, fe) in ST_MOVE.items():
    r = list(by_id[old_id]); r[0], r[col["Parent ID"]], r[col["BPD"]], r[col["Labels"]] = new_id, fe, "BPD-09", lab9
    st_new.append(r)
for sid, fe, ref, story, ac in ST_NEW:
    st_new.append([sid, "Enabler Story" if fe == "EN-09" else "Story", fe, story, story, ac, "BPD-09", ref, lab9, None, None])
st_new.sort(key=lambda r: r[0])
new9 += st_new
moved = set(FE_MOVE) | set(ST_MOVE)
out, out_st = [], []
for r, s in zip(rows, styles):
    if r[0] not in moved:
        out.append(r); out_st.append(s)
tmpl_story = next(s for r, s in zip(rows, styles) if r[1] == "Story")
tmpl_feat = next(s for r, s in zip(rows, styles) if r[1] == "Feature")
tmpl_epic = next(s for r, s in zip(rows, styles) if r[1] == "Epic")
for r in new9:
    out.append(r)
    out_st.append(tmpl_epic if r[1] == "Epic" else tmpl_feat if "Feature" in r[1] else tmpl_story)
ws.delete_rows(2, ws.max_row)
for i, (r, s) in enumerate(zip(out, out_st), start=2):
    for j, v in enumerate(r, start=1):
        c = ws.cell(i, j); c.value = v; c._style = copy.copy(s[j - 1])
if ws.auto_filter.ref:
    ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(ws.max_column)}{ws.max_row}"
n = {k: sum(1 for r in out if r[1] == k) for k in ("Epic", "Feature", "Enabler Feature", "Story", "Enabler Story")}
assert n == {"Epic": 9, "Feature": 22, "Enabler Feature": 8, "Story": 63, "Enabler Story": 14}, n
wb.save(BACK[1])
print(PACK[1]); print(QUES[1]); print(BACK[1]); print(n)
