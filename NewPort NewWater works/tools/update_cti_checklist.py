"""CTI checklist v1.0 -> v1.1: results of tests T01 and T02 with the dummy phone adapter."""
import datetime, os
from openpyxl import load_workbook

D = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design", "Service Cloud", "Latest Docs")
NAME = "NNWW_SCv2_CTI_Phone_Integration_Checklist_v1.%d.xlsx"
RESULTS = {
    "T01": "Tested with the dummy phone adapter in an SAP demo tenant, not with Zoom. Call from +17575550123. After Answer, Agent Desktop opened with test customer 1001480. Repeat with Zoom.",
    "T02": "Same call. The timeline shows the incoming call at 11:40 AM with number, duration 00:01:15 and a recording entry. End time is seen only as duration. Playback was not checked. Repeat with Zoom.",
}

wb = load_workbook(os.path.join(D, NAME % 0))
for ws in wb:
    assert "Version 1.0  |" in ws["A2"].value
    ws["A2"] = ws["A2"].value.replace("Version 1.0  |", "Version 1.1  |", 1)
ws = wb["Tests"]
done = set()
for r in range(6, ws.max_row + 1):
    tid = ws.cell(r, 1).value
    if tid in RESULTS:
        assert ws.cell(r, 4).value == "Open"
        ws.cell(r, 4).value = "Passed"
        ws.cell(r, 5).value = datetime.date(2026, 12, 17); ws.cell(r, 5).number_format = "dd mmm yyyy"
        ws.cell(r, 7).value = RESULTS[tid]
        done.add(tid)
assert done == set(RESULTS)
wb.active = wb.index(ws)
for s in wb:
    s.sheet_view.tabSelected = s is ws
wb.save(os.path.join(D, NAME % 1)); print(NAME % 1)
