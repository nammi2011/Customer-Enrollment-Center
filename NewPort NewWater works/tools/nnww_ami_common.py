# -*- coding: utf-8 -*-
"""Shared helpers for the NNWW AMI generators: branded doc factory, xlsx writer, lookups."""
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from nnww_docx_style import BrandedDoc
import nnww_ami_master as M

os.makedirs(M.OUT, exist_ok=True)
HDR = "NNWW – Mueller Sentryx AMI with SAP S/4HANA Utilities"


def new_doc(title, subtitle, version="v1.0"):
    D = BrandedDoc(f"{HDR} | {title}", f"Nammiai | {title} {version}")
    D.title(title, subtitle, f"Newport News Waterworks  |  {version}  |  {M.DATE}  |  Two-tier AMI, parallel track with SCv2")
    return D


def doc_control(D, extra_sources=()):
    D.h("Document control", 2)
    D.table(["Version", "Date", "Change", "Author"], [("1.0", M.DATE, "First issue for NNWW review", "Nammiai Solution Team"),
                                                             ("1.1", M.DATE, "Aligned with the SAP standard AMI reference library (services, BAdIs, customizing) and remote-disconnection design patterns", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])
    D.body("Scope basis: two-tier reduced scope (Sentryx as MDUS / operational tier, S/4HANA Utilities AMI as commercial tier, SAP Integration Suite only – decision D17; "
           "Event Mesh not licensed – JMS queues; AI agent and Datasphere deferred). Timeline: parallel AMI track on the same 26-sprint calendar as SCv2 with one combined cutover.")
    src = ["Sentryx–SAP End-to-End Integration Design v1.4", "Integration Design Delta – Reduced Scope v1.0", "AMI Two-Tier Solution BoM Rework v1.0",
           "AMI SAP Discovery Workshop Questionnaire v1.0", "RICEFW Disposition Register v1.0"] + list(extra_sources)
    D.body("Sources: " + "; ".join(src) + ". SAP documents are cited by title and section / page and are not reproduced.")


def xlsx(path, sheets, widths=None):
    """sheets: list of (name, header, rows). Writes a styled workbook."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hf = PatternFill("solid", fgColor="0F5132")
    for name, header, rows in sheets:
        ws = wb.create_sheet(name[:31])
        ws.append(header)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF", name="Segoe UI", size=9)
            c.fill = hf
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for r in rows:
            ws.append(list(r))
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font = Font(name="Segoe UI", size=9)
                c.alignment = Alignment(wrap_text=True, vertical="top")
        for i, h in enumerate(header, 1):
            w = (widths or {}).get(h) or min(60, max(10, max([len(str(h))] + [len(str(r[i - 1])) for r in rows if len(r) >= i] or [10]) * 0.9))
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions
    try:
        wb.save(path)
    except PermissionError:
        print("SKIPPED (open in Excel):", path)
    return wb


def devs_of(pid):
    return [d.strip() for d in M.PROC[pid][4].split(",") if d.strip().startswith("AM-")]


def procs_of_dev(d):
    return [p for p in M.PROC if d in devs_of(p)] or [p for c in M.CONS if c[0] == M.DEVS[d][7] for ch in c[2] for p in M.CH[ch][4]][:2]


def bpd_procs(bid):
    return [p for ch in M.BYID[bid][2] for p in M.CH[ch][4]]


FIT = {"STD": "Standard", "CFG": "Standard + configuration", "EXT": "Standard + extension", "3P": "Partner system"}
