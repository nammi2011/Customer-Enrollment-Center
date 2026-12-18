# -*- coding: utf-8 -*-
"""NNWW Integration Register v1.3 -> v1.4: SEW decommissioned, Avertra MiPortal (MiCustomer) is the customer portal.

Source of the changes: tools/miportal_design.json (MiPortal Impact and Integration Design v1.0).
- Interfaces: G15 (portal request to case) and SC-I09 (portal activity to the timeline, optional) added; G11 points to the selected processor.
- D4 events: EV-07 source is the MiPortal move (SC-I06).
- Outside SvC: the SEW row becomes MiPortal; payment processor, MiComm, MiOutage and the SEW migration added; Zoom IVR payments go to the processor.
- Interfaces: SC-I10 (NSI fee cleared to the case) added as a proposal (NSI Process Mapping and FRICE-W v1.0).
- Open decisions: IN-19 ... IN-30 for the open MiPortal decisions MP-D02 ... MP-D13.
Usage: python tools/update_integration_register_v14.py
"""
import os, json, copy
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
LD = os.path.join(os.path.dirname(HERE), "Solution Design", "Service Cloud", "Latest Docs")
SRC, DST = os.path.join(LD, "NNWW_SCv2_Integration_Register_v1.3.xlsx"), os.path.join(LD, "NNWW_SCv2_Integration_Register_v1.4.xlsx")
D = json.load(open(os.path.join(HERE, "miportal_design.json"), encoding="utf-8"))
wb = openpyxl.load_workbook(SRC)


def insert_after(ws, row_idx, values):
    """Insert a row after row_idx with the style of row_idx."""
    ws.insert_rows(row_idx + 1)
    for c, v in enumerate(values, start=1):
        src, dst = ws.cell(row_idx, c), ws.cell(row_idx + 1, c)
        dst.value = v
        if src.has_style:
            dst._style = copy.copy(src._style)
    ws.row_dimensions[row_idx + 1].height = ws.row_dimensions[row_idx].height


def find(ws, col, value):
    return next(r for r in range(1, ws.max_row + 1) if ws.cell(r, col).value == value)


n = 0
ws = wb["Interfaces"]
r = find(ws, 1, "G11")
ws.cell(r, 3).value = "SvC → selected payment processor → S/4HANA"
ws.cell(r, 5).value = "Optional build – hosted page of the payment processor chosen in MP-D05 (InvoiceCloud preferred); SEW no longer the gateway"
n += 1
r = find(ws, 1, "SC-I08")
insert_after(ws, r, ["SC-I10", "NSI fee cleared to the case (proposed, optional)", "S/4HANA → SvC", "Asynchronous event through Cloud Integration",
                     "Proposal – not counted in the builds until agreed; without it the technician checks Contract Account › Financials and sets stage 'Paid'",
                     "BPD-10", "ZNSV", "Fee item cleared in FI-CA", "Integration support", "NSI Process Mapping and FRICE-W v1.0", "2"])
insert_after(ws, r, ["SC-I09", "Portal activity to the customer timeline (optional)", "MiPortal → SvC", "Asynchronous, queued (Cloud Integration)",
                     "Conditional build – SvC external timeline events API; only if NNWW asks for portal activity on the timeline (about 5–8 d)", "BPD-08 / BPD-09", "–",
                     "Portal transaction completed", "Integration support", "MiPortal Impact and Integration Design v1.0", "2"])
insert_after(ws, r, ["G15", "Portal request to case and status: service requests, forms, complaints, review-first moves, owner, contractor and assistance requests",
                     "MiPortal ↔ SvC", "Synchronous REST through API Management + Cloud Integration; status pulled by the portal (GET)",
                     "Build – Integration Suite; the only SvC-side build MiPortal needs (SOW change, MP-D04)", "BPD-08 / BPD-02 / BPD-03 / BPD-10",
                     "ZINC, ZWQL, ZHBL, ZMTR, ZBKF, ZCMP, ZFLD, ZMOV, ZACC, ZCOL, ZNSV", "Portal form submitted", "Integration support",
                     "MiPortal Impact and Integration Design v1.0; Portal Contract Requests design v1.1", "6"])
n += 3

ws = wb["D4 events"]
r = find(ws, 1, "EV-07")
ws.cell(r, 2).value = "MiPortal, mass or hydrant move that S/4HANA could not complete"
ws.cell(r, 3).value = "BPEM clarification case raised by the MiPortal move service (SC-I06) or a mass / hydrant run"
n += 1

ws = wb["Outside SvC"]
r = find(ws, 1, "SEW portal and payments")
ws.cell(r, 1).value = "Avertra MiPortal / MiCustomer (customer portal and app; replaces SEW)"
ws.cell(r, 2).value = "S/4HANA through Integration Suite (SC-I06: account, bills, payments, plans, moves, budget billing); SvC through G15 (requests) and SC-I09 (optional)"
ws.cell(r, 4).value = ("Portal requests that need a person arrive as cases (G15); failed portal moves as ZMOV (EV-07), other exceptions as ZBPM; "
                       "agents open MiAdmin 'View customer portal' from the account (SC-X02 URL mashup)")
rows = [
    ["Payment processor (MP-D05; InvoiceCloud preferred)", "MiPortal (OS-P01), Zoom IVR and counter (OS-P07), SvC G11; S/4HANA FI-CA payment lot (OS-P02)",
     "BPD-05 / BPD-10", "No card or bank data in SvC; payments seen in FI-CA through STD-07"],
    ["MiComm (Avertra notifications)", "S/4HANA triggers (OS-P03); Sentryx AMI alerts (OS-P05)", "BPD-08 / BPD-06",
     "Nothing; SvC sends case e-mails only (MP-D07, MP-D13)"],
    ["MiOutage (if licensed)", "GIS / Cityworks (OS-P06)", "BPD-06", "Customer reports arrive as ZINC cases through G15"],
    ["SEW (decommissioned)", "One-off migration of users, autopay, paperless and tokens (OS-P08); interfaces #47–#59 retired", "BPD-08", "Nothing after cutover"],
]
for v in reversed(rows):
    insert_after(ws, r, v)
n += 1 + len(rows)
r = find(ws, 1, "Zoom IVR self-service")
ws.cell(r, 2).value = "S/4HANA; IVR card payments go to the selected payment processor (OS-P07), not SEW"
n += 1

ws = wb["Open decisions"]
r = ws.max_row
k = 19
for x in D["decisions"][1:]:
    owner = "BPD-08 / Integration"
    if "[" in x:
        owner = x[x.rindex("[") + 1:x.rindex("]")]
        x = x[:x.rindex("[")].strip()
    insert_after(ws, r, [f"IN-{k}", x, owner, "MiPortal design sign-off", None])
    r += 1; k += 1; n += 1

wb.save(DST)
print(DST, "| changes", n)
