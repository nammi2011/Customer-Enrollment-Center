"""Pre-Workshop Questionnaires v1.8 -> v1.9: service catalog model (22 December 2026).

Source: Service Catalog Scope and Configuration v1.0 (decisions SC-D01, SC-D02, SC-D04 to SC-D07)
and BPD-03 v0.8 / BPD-09 v0.8.

- BPD-03: new 03.41 and 03.42 after 03.32 (workshop 1 'Case framework I: case types, categories, statuses').
- BPD-09: 09.29 text names the Contact Reasons catalog NNWW_CR; new 09.46 after 09.35 (workshop 5).
- Instructions: title v1.8 -> v1.9; question counts BPD-03 19 -> 21, BPD-09 35 -> 36.

The workbook has no change-history sheet; the version is in the Instructions title.
The source file is not changed.
"""
import copy
import os

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
LD = os.path.join(HERE, "..", "Solution Design", "Service Cloud", "Latest Docs")
SRC = os.path.join(LD, "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.8.xlsx")
DST = os.path.join(LD, "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.9.xlsx")

Q0333 = ("Service catalog model: please confirm the proposal \u2013 four case catalogs chosen by the case type "
         "(NNWW_BP Billing & Payments, NNWW_CA Customer & Account, NNWW_MF Metering & Field, NNWW_RG Regulatory) "
         "and a separate one-level Contact Reasons catalog (NNWW_CR) for phone, chat and e-mail "
         "(Service Catalog Scope and Configuration v1.0, decision SC-D01; BPD-03 v0.8). If not, what should change?")
Q0334 = ("Case categories: please confirm the category trees of the four case catalogs, including the rows marked "
         "Proposal (Service Catalog Scope and Configuration v1.0, section 3.3), and the categories still missing "
         "\u2013 water quality cloudy / particles, the complaint categories, claim, bill correction and budget billing "
         "(SC-D04 to SC-D06). Category IDs cannot be changed after activation.")
Q0929_OLD = ("Contact reasons: please confirm the proposed list CR_BILL \u2026 CR_OTH (Contact Reporting and Agent "
             "Activity Setup Guide v1.0) and that a reason is mandatory at wrap-up.")
Q0929 = ("Contact reasons: please confirm the proposed one-level Contact Reasons catalog NNWW_CR with CR_BILL \u2026 "
         "CR_OTH (Service Catalog Scope and Configuration v1.0, section 3.4; Contact Reporting and Agent Activity "
         "Setup Guide v1.0) and that a reason is mandatory at wrap-up.")
Q0936 = ("Mandatory contact reason: making the reason mandatory needs an SAP support ticket (Dynamic Properties). "
         "Please confirm that a reason is mandatory for Z_CSR, Z_CSR_SENIOR and Z_SUPERVISOR, and that report "
         "'Contacts without a reason' is used until the rule works (SC-D02). Should wrong-number, silent and vendor "
         "calls get their own reason CR_NOSVC (SC-D07)?")


def find_row(ws, qid):
    rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == qid]
    assert len(rows) == 1, (ws.title, qid, rows)
    return rows[0]


def insert_after(ws, after_qid, items):
    """Insert rows after the row of after_qid, copying that row's style and height."""
    r0 = find_row(ws, after_qid)
    n = len(items)
    ws.insert_rows(r0 + 1, n)
    h = ws.row_dimensions[r0].height
    for k, (qid, wsno, wsname, text) in enumerate(items, start=1):
        r = r0 + k
        for j, v in enumerate([qid, wsno, wsname, text, None, None, None, "Open"], start=1):
            c = ws.cell(r, j)
            c.value = v
            c._style = copy.copy(ws.cell(r0, j)._style)
        if h is not None:
            ws.row_dimensions[r].height = h


wb = openpyxl.load_workbook(SRC)

# ---- BPD-03
ws3 = wb["BPD-03"]
w1 = "Case framework I: case types, categories, statuses"
assert ws3.cell(find_row(ws3, "03.28"), 3).value == w1
insert_after(ws3, "03.32", [("03.41", "1", w1, Q0333), ("03.42", "1", w1, Q0334)])

# ---- BPD-09
ws9 = wb["BPD-09"]
r = find_row(ws9, "09.29")
assert ws9.cell(r, 4).value == Q0929_OLD, ws9.cell(r, 4).value
ws9.cell(r, 4).value = Q0929
w5 = ws9.cell(r, 3).value
assert ws9.cell(r, 2).value == "5" and w5 == "Supervision, contact reasons and analytics"
insert_after(ws9, "09.35", [("09.46", "5", w5, Q0936)])

# ---- Instructions: title and counts
ins = wb["Instructions"]
done = set()
for (c,) in ins.iter_rows(min_col=1, max_col=1):
    v = c.value
    if not isinstance(v, str):
        continue
    if v == "NNWW SAP Service Cloud V2 \u2013 Pre-Workshop Questionnaires v1.8":
        c.value = v.replace("v1.8", "v1.9"); done.add("title")
    elif v == "BPD-03 | Case Management and Complaints | Customer Service | 5 | 19":
        c.value = v[:-2] + "21"; done.add("03")
    elif v == "BPD-09 | Agent Desktop, Channels and Contact Center (incl. CTI) | Customer Service | 6 | 35":
        c.value = v[:-2] + "36"; done.add("09")
assert done == {"title", "03", "09"}, done

# ---- check counts against sheets
for (c,) in ins.iter_rows(min_col=1, max_col=1):
    v = c.value
    if isinstance(v, str) and v.startswith("BPD-") and " | " in v:
        parts = v.split(" | ")
        ws = wb[parts[0]]
        nq = sum(1 for rr in range(2, ws.max_row + 1) if ws.cell(rr, 1).value)
        nw = len({ws.cell(rr, 2).value for rr in range(2, ws.max_row + 1) if ws.cell(rr, 1).value})
        assert int(parts[4]) == nq, (parts[0], parts[4], nq)
        print(parts[0], "questions", nq, "workshops listed", parts[3], "workshops with questions", nw)

wb.save(DST)
print("saved", os.path.normpath(DST))
