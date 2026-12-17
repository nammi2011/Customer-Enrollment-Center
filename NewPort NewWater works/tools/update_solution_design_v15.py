# -*- coding: utf-8 -*-
"""Solution Design v1.5 = v1.4 + the new proposals SC-I07 (inbound SMS to case) and SC-I08 (automatic
interaction from case). v1.4 was edited after its builder ran, so v1.5 is made from v1.4 itself.
Usage: python tools/update_solution_design_v15.py
"""
import copy
import os
import docx
from docx.oxml.ns import qn
from docx.shared import Inches

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
NAME = "NNWW_SCv2_Solution_Design_Processes_Developments_Integration_v{}.docx"
SRC, OUT = os.path.join(DIR, NAME.format("1.4")), os.path.join(DIR, NAME.format("1.5"))


def set_cell(cell, text):
    p = cell.paragraphs[0]
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    if p.runs:
        p.runs[0].text = text
    else:
        p.add_run(text)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def add_row(table, values, after=None):
    src = after if after is not None else table.rows[-1]
    tr = copy.deepcopy(src._tr)
    src._tr.addnext(tr)
    row = next(r for r in table.rows if r._tr is tr)
    for c, v in zip(row.cells, values):
        set_cell(c, v)
    return row


def table_after(heading):
    """First table that follows the heading paragraph with this text."""
    seen = False
    tabs = {t._tbl: t for t in d.tables}
    for el in d.element.body.iterchildren():
        if el.tag.endswith("}p") and "".join(x.text or "" for x in el.iter() if x.tag.endswith("}t")) == heading:
            seen = True
        elif seen and el in tabs:
            return tabs[el]
    raise KeyError(heading)


def para(start):
    return next(p for p in d.paragraphs if p.text.startswith(start))


def insert_para_after(p, text):
    new = copy.deepcopy(p._p)
    p._p.addnext(new)
    q = next(x for x in d.paragraphs if x._p is new)
    for r in q.runs[1:]:
        r._r.getparent().remove(r._r)
    q.runs[0].text = text
    q.runs[0].bold = None
    return q


d = docx.Document(SRC)
info = {r.cells[0].text: r for r in d.tables[0].rows}
set_cell(info["Version / date"].cells[1], "v1.5 – 17 December 2026 – draft for fit-to-standard workshops")
add_row(d.tables[0], ["Change in v1.5",
                      "Two new proposals added: SC-I07 inbound SMS creates the interaction and the case, and SC-I08 automatic interaction when an agent "
                      "saves a case without a recorded contact. They are not agreed yet and are not counted in the 12 builds (§6.6). "
                      "Process catalogue 5.1, integration 8.3, 8.4 and 8.6, and risks 11 updated. Companions: Integration Register v1.2, "
                      "Configuration Guide v1.5, Development Register v1.2."], after=info["Version / date"])
comp = info["Companion documents"].cells[1]
set_cell(comp, comp.text.rstrip(". ") + "; FS SC-I07 Inbound SMS to Case v0.1; FS SC-I08 Automatic Interaction from Case v0.1; "
         "Integration Register v1.2; Development Register v1.2")

# 1. Executive summary
ex = {r.cells[0].text: r for r in table_after("1. Executive Summary").rows}
c = ex["Required developments"].cells[1]
set_cell(c, c.text.rstrip(". ") + ". Two new proposals (SC-I07 SMS to case, SC-I08 automatic interaction) are outside this count until agreed.")

# 5.1 process catalogue
t = table_after("5.1 Contact and Interaction Management")
add_row(t, ["1.8", "SMS intake – customer reports by text message (proposal)", "EXT",
            "Option A (standard): SMS reaches an agent as a messaging session through the provider's widget. Option SC-I07: the SMS creates the "
            "interaction and the case without an agent; the customer gets the case number by SMS", "SC-I07", "New (no SMS today)"])
add_row(t, ["1.9", "Contact count completeness – every agent contact has an interaction (conditional)", "EXT",
            "Standard: CTI, e-mail and chat create interactions automatically. Option SC-I08: a scheduled flow adds a phone call or in-person "
            "interaction when an agent saves a Phone or Walk-in case without one – only if a 4-week measurement shows a gap of 5 % or more",
            "SC-I08", "New"])

cat = para("The catalogue is built from")
cat.add_run(" Rows 1.8 and 1.9 are proposals (SC-I07, SC-I08) and are not counted in the 59 processes until NNWW agrees to them.")

# 6. developments: intro note, 6.0 table, new 6.6
intro = para("These are the only builds the SCv2 scope needs.")
insert_para_after(intro, "Two new proposals were added in December 2026 after the master list was fixed: SC-I07 and SC-I08. They keep their design "
                         "IDs and are described in §6.6. They are not part of the 12 builds until NNWW agrees to them (change control §4.5.1).")
t = table_after("6.0 Reconciliation of earlier development IDs")
add_row(t, ["SC-I07", "New proposal", "Inbound SMS creates the interaction and the case (§6.6)"])
add_row(t, ["SC-I08", "New proposal", "Automatic interaction from an agent case (§6.6)"])

anchor = d.paragraphs[[p.text for p in d.paragraphs].index("6.5 Analytics scope")]
nxt = next(p for p in d.paragraphs if p.text.startswith("7. Existing Code"))
h = copy.deepcopy(anchor._p)
nxt._p.addprevious(h)
hp = next(x for x in d.paragraphs if x._p is h)
for r in hp.runs[1:]:
    r._r.getparent().remove(r._r)
hp.runs[0].text = "6.6 New proposals after the master list (SC-I07, SC-I08)"
body_src = intro
b1 = copy.deepcopy(body_src._p); nxt._p.addprevious(b1)
bp = next(x for x in d.paragraphs if x._p is b1)
for r in bp.runs[1:]:
    r._r.getparent().remove(r._r)
bp.runs[0].text = ("Both are Track 3 custom integrations on SAP Integration Suite. Each has a functional design v0.1 and its own tests "
                   "(16 for SC-I07, 14 for SC-I08). Effort figures are first estimates.")
tmpl = table_after("6.0 Reconciliation of earlier development IDs")
newt = copy.deepcopy(tmpl._tbl); nxt._p.addprevious(newt)
nt = next(x for x in d.tables if x._tbl is newt)
for r in list(nt.rows)[2:]:
    r._tr.getparent().remove(r._tr)
for cell, v in zip(nt.rows[0].cells, ["Item", "SC-I07 Inbound SMS to case", "SC-I08 Automatic interaction from case"]):
    set_cell(cell, v)
rows = [
    ["What it does", "A customer SMS creates a chat-type interaction and a case (leak, no water, bill question); the reply SMS gives the case "
     "number; a known number is linked to the customer", "When an agent saves a Phone or Walk-in case without an interaction, a phone call or "
     "in-person interaction is created and linked, so the contact is counted"],
    ["Platform", "Integration Suite (custom flows) + SMS provider; SvC chat-service and case-service APIs", "Integration Suite (scheduled flow "
     "every 15 minutes); SvC phone-service, person-interaction-service and case-service APIs"],
    ["Status", "Proposed – go-live or Phase 2 (IN-16); consent and opt-out (IN-17)", "Conditional – build only if the measured gap is 5 % or "
     "more (IN-18)"],
    ["Effort (estimate)", "15–25 person-days", "5–8 person-days"],
    ["Standard first", "Option A: SMS to an agent through the provider widget, interaction created by SvC", "Interaction creation from CTI, "
     "e-mail and chat; Interaction Log for manual entry; mandatory case source"],
    ["Design", "FS SC-I07 Inbound SMS to Case v0.1", "FS SC-I08 Automatic Interaction from Case v0.1"],
]
set_cell(nt.rows[1].cells[0], rows[0][0]); set_cell(nt.rows[1].cells[1], rows[0][1]); set_cell(nt.rows[1].cells[2], rows[0][2])
for r in rows[1:]:
    add_row(nt, r)
W = [Inches(1.3), Inches(2.85), Inches(2.85)]
for g, w in zip(nt._tbl.tblGrid.findall(qn("w:gridCol")), W):
    g.set(qn("w:w"), str(int(w.twips)))
for r in nt.rows:
    for c, w in zip(r.cells, W):
        c.width = w

# 8.3 custom integration, 8.4 other systems, 8.6 scenarios
t = table_after("8.3 SCv2 ↔ S/4HANA – NNWW custom integration")
add_row(t, ["SC-I07 (proposal)", "Inbound SMS → interaction and case; reply SMS with case number", "SMS provider → SCv2",
            "Provider webhook → iFlow → SvC chat-service and case-service APIs → provider send API", "Customer SMS"])
add_row(t, ["SC-I08 (conditional)", "Automatic interaction for an agent case without a contact", "Inside SCv2",
            "Scheduled iFlow → SvC case query → phone-service or person-interaction-service → link to case", "Every 15 minutes"])
t = table_after("8.4 SCv2 ↔ other systems")
add_row(t, ["SMS provider (to be selected; proposal SC-I07)", "Provider widget in live activity center (option A) or webhook to Integration "
            "Suite (SC-I07)", "Customer reports and replies by text message; case number by SMS", "SC-I07"])
p = para("SCv2 does not call SEW, IVR")
p.add_run(" A second exception, only if agreed: an SMS provider sends texts to Integration Suite (SC-I07).")
t = table_after("8.6 End-to-end scenarios")
add_row(t, ["Leak reported by SMS (SC-I07, if agreed)", "Customer SMS → provider → Integration Suite → SvC interaction + case (leak) → "
            "reply SMS with case number → case routed to the field queue → Cityworks / S/4 order as in field service request"])

# 11 risks
t = table_after("11. Risks, Gaps and Open Decisions")
n = len(t.rows)
add_row(t, [str(n), "Customers cannot report by SMS; SMS needs a provider, number registration and consent rules", "Leaks and outages "
            "reported only by phone, web or e-mail", "Decide go-live or Phase 2 for SC-I07 (IN-16); consent and opt-out rules (IN-17)",
            "NNWW Customer Service + IT"])
add_row(t, [str(n + 1), "Contacts handled outside the widget (walk-ins, calls while the widget is down) are not counted", "Contact "
            "reports undercount agent work", "Mandatory case source; measure 4 weeks after go-live; build SC-I08 only if the gap is 5 % or "
            "more (IN-18)", "NNWW Customer Service"])

for s in d.sections:
    for p in s.footer.paragraphs:
        for r in p.runs:
            r.text = r.text.replace("v1.4", "v1.5").replace("16 December 2026", "17 December 2026")
d.save(OUT)
print(OUT)
