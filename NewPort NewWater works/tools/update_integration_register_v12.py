# -*- coding: utf-8 -*-
"""Integration Register v1.2 = v1.1 + SC-I07 (inbound SMS to case) and SC-I08 (automatic interaction from case).
Usage: python tools/update_integration_register_v12.py
"""
import copy
import os
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC, OUT = (os.path.join(DIR, f"NNWW_SCv2_Integration_Register_v{v}.xlsx") for v in ("1.1", "1.2"))

ADD = {
    "Interfaces": [
        ["SC-I07", "Inbound SMS to case: SMS creates the interaction and the case", "SMS provider ↔ SvC", "Asynchronous (provider webhook, queue)",
         "Build – Integration Suite. New scope: go-live or Phase 2 to decide", "BPD-03", "ZINC, ZWQL, ZHBL, ZPAY, ZBIL, ZMOV, ZMTR, ZACC",
         "Customer sends an SMS", "Integration support", "FS SC-I07 Inbound SMS to Case v0.1.docx", 16],
        ["SC-I08", "Automatic interaction when an agent saves a case without a recorded contact", "SvC → SvC", "Scheduled job every 15 minutes (API)",
         "Build – Integration Suite, only if the measured gap is 5 % or more (proposal)", "BPD-03", "All agent-created types with source Phone or Walk-in",
         "Case saved by an agent", "Integration support", "FS SC-I08 Automatic Interaction from Case v0.1.docx", 14],
    ],
    "Value mappings": [
        ["SMS keywords → case type", "SC-I07", "Words in the SMS → case type, priority (ZWQL, ZINC, ZHBL, ZPAY, ZBIL, ZMOV, ZMTR, ZACC)",
         "First match wins; urgent topics first; no match: ZACC (to be confirmed)", "BPD-03"],
        ["Case category → contact reason", "SC-I08", "Case catalog category (e.g. BP_HBL) → contact reason (CR_HBL)",
         "Contact Reporting Setup Guide, section 3; no match: no reason", "BPD-03"],
    ],
    "Outside SvC": [
        ["SMS provider (Zoom or a separate provider, e.g. Twilio)", "SvC through SC-I07", "BPD-03",
         "Inbound SMS as interaction and case; one reply with the case number"],
    ],
    "Open decisions": [
        ["IN-16", "SMS to case (SC-I07): part of go-live or Phase 2, and which provider. Ask Zoom first if it can send an inbound SMS with its text to a web address.", "City IT / BPD-03", "Before the SC-I07 build", ""],
        ["IN-17", "SMS consent, reply texts (also Spanish) and the night process for urgent SMS cases (ZINC, ZWQL).", "Legal / Operations", "Before the SC-I07 build", ""],
        ["IN-18", "Automatic interaction (SC-I08): build only if 4 weeks of measurement show 5 % or more agent cases (source Phone or Walk-in) without an interaction.", "BPD-03", "4 weeks after the standard is live", ""],
    ],
}

wb = openpyxl.load_workbook(SRC)
for name, rows in ADD.items():
    ws = wb[name]
    last = ws.max_row
    cols = ws.max_column
    for row in rows:
        r = ws.max_row + 1
        for c in range(1, cols + 1):
            src, dst = ws.cell(last, c), ws.cell(r, c)
            dst._style = copy.copy(src._style)
            dst.value = row[c - 1] if c <= len(row) else None
        if ws.row_dimensions[last].height:
            ws.row_dimensions[r].height = ws.row_dimensions[last].height
    if ws.auto_filter.ref:
        ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(cols)}{ws.max_row}"
wb.save(OUT)
print(OUT)
