# -*- coding: utf-8 -*-
"""NNWW – Discovery Walkthrough Questionnaire Pack: front matter + the four vendor/incumbent questionnaires in one document.
Usage: python build_nnww_discovery_questionnaire_pack.py <scratch_dir> [out_dir]
"""
import os, sys, subprocess
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docxcompose.composer import Composer

SCR = sys.argv[1]; OUTDIR = sys.argv[2] if len(sys.argv) > 2 else "1-solution-design"
os.makedirs(SCR, exist_ok=True); os.makedirs(OUTDIR, exist_ok=True)
OUT = os.path.join(OUTDIR, "NNWW_Discovery_Walkthrough_Questionnaire_Pack_v1.1.docx")
PARTS = [
    ("I", "build_nnww_incumbent_walkthrough_questionnaire.py", "NNWW_Incumbent_Integrator_Walkthrough_Questionnaire_Sentryx_AMI_v1.0.docx", "Part 1 – Incumbent integrator walkthrough (SAP ECC / PI / AMI-BR3 layer)"),
    ("M", "build_nnww_mueller_walkthrough_questionnaire.py", "NNWW_Mueller_Sentryx_Walkthrough_Questionnaire_v1.1.docx", "Part 2 – Mueller Sentryx / Mi.Net walkthrough"),
    ("S", "build_nnww_sew_walkthrough_questionnaire.py", "NNWW_SEW_Portal_Payments_Walkthrough_Questionnaire_v1.0.docx", "Part 3 – Smart Energy Water (SEW) walkthrough"),
    ("C", "build_nnww_clevest_walkthrough_questionnaire.py", "NNWW_Clevest_Field_Mobile_Walkthrough_Questionnaire_v1.0.docx", "Part 4 – Clevest field mobile walkthrough"),
]
# 1. regenerate each part with a prefix so question IDs are unique across the pack
for prefix, script, fname, _ in PARTS:
    env = dict(os.environ, QPREFIX=prefix + "-", PYTHONIOENCODING="utf-8")
    subprocess.run([sys.executable, script, SCR], check=True, env=env)

# 2. front matter
NAVY = RGBColor(0x1B, 0x2A, 0x49); BLUE = RGBColor(0x1F, 0x6F, 0xD0); GREY = RGBColor(0x5D, 0x6D, 0x7E)
doc = Document()
st = doc.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(10.5); st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
for lvl, size, color in ((1, 16, NAVY), (2, 13, BLUE), (3, 11.5, NAVY)):
    h = doc.styles[f"Heading {lvl}"]; h.font.name = "Calibri"; h.font.size = Pt(size); h.font.bold = True; h.font.color.rgb = color; h.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
s0 = doc.sections[0]; s0.orientation = WD_ORIENT.LANDSCAPE; s0.page_width, s0.page_height = Cm(29.7), Cm(21.0)
s0.top_margin = s0.bottom_margin = Cm(1.6); s0.left_margin = s0.right_margin = Cm(1.6)


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_); tcPr.append(shd)
def hdr(t, l=1): return doc.add_heading(t, level=l)
def body(t, italic=False, size=None, color=None, align=None, sa=6):
    p = doc.add_paragraph(); r = p.add_run(t); r.italic = italic
    if size: r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    if align: p.alignment = align
    p.paragraph_format.space_after = Pt(sa); return p
def bullet(t, lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if lead: r = p.add_run(lead); r.bold = True
    p.add_run(t); p.paragraph_format.space_after = Pt(2)
def table(headers, rows, widths, fs=8.5):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; shade(c, "1B2A49"); r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(fs); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            r = cells[i].paragraphs[0].add_run(str(v)); r.font.size = Pt(fs)
    for row in t.rows:
        for i, w in enumerate(widths): row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2); return t

for _ in range(4): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Newport News Waterworks"); r.font.size = Pt(15); r.font.color.rgb = GREY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Discovery Walkthrough Questionnaire Pack"); r.bold = True; r.font.size = Pt(28); r.font.color.rgb = NAVY
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Incumbent integrator · Mueller Sentryx / Mi.Net · Smart Energy Water · Clevest\nfor the SAP S/4HANA Utilities, SAP Service Cloud Version 2 and standard AMI program"); r.font.size = Pt(14); r.font.color.rgb = BLUE
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Companion to: Solution Document v1.0 · AMI Two-Tier BoM Rework v1.0 · RICEFW Disposition Register v1.0 · Sentryx Integration Flows Current State v1.0"); r.font.size = Pt(10); r.font.color.rgb = GREY
for _ in range(5): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run("Version 1.1  |  17 December 2026  |  Draft for program use"); r.font.size = Pt(10.5); r.font.color.rgb = GREY
doc.add_page_break()

hdr("Pack overview")
body("This pack combines the four discovery walkthroughs needed before design freeze. Together they turn the one-line descriptions in RFP Attachment A into program-level facts: technical names and schedules from the incumbent, the Sentryx API contract from Mueller, the portal/payments/IVR integration from SEW, and the field-order interfaces from Clevest. Question IDs are unique across the pack (I- incumbent, M- Mueller, S- SEW, C- Clevest) so answers can be referenced from the flow cards, the RICEFW register and the design documents.")
table(["Part", "Walkthrough", "Sessions", "Questions", "Primary decisions informed"], [
    ["1", "Incumbent integrator – SAP ECC, PI, AMI-BR3 layer, operations", "3 (11 h)", "66", "Current-state flow cards CF-1…CF-6 to program level; RICEFW dispositions marked Review; transition plan (RFP §5); certificate handling; job chains"],
    ["2", "Mueller Sentryx / Mi.Net", "4 (10.5 h)", "79", "Move to ZENNER; API contract for flows F1, F4–F8; authentication and daily certificate; MNRR availability; command lifecycle; event catalogue; EN-01 decision; sandbox"],
    ["3", "Smart Energy Water – portal, payments, IVR", "3 (9 h)", "53", "PCI boundary; customer sync after CVI; payment lot and reconciliation design; self-service APIs; leak alerts; IVR replacement; Service Cloud case creation"],
    ["4", "Clevest field mobile", "2 (6.5 h)", "48", "Order dispatch/completion on standard APIs; AMI fallback and manual valve reporting; meter-exchange data; scheduling API for Service Cloud; Cityworks boundaries"],
], [1.2, 7.5, 2.2, 2.0, 13.0], fs=8.5)

hdr("Recommended sequence (program months 1–3)")
table(["Week", "Walkthrough", "Why in this order"], [
    ["1–2", "Part 1, session 1 (landscape, middleware, operations) and artefact collection", "Establishes the technical inventory every later session refers to; starts the transition from the incumbent"],
    ["2", "Part 2, session 1 (Mueller platform, security, support) – request API documents and sandbox", "Mueller API contract is the longest lead-time item (decision D-4); NDA and document requests must start in month 1"],
    ["3–4", "Part 1, sessions 2 and 3 (Sentryx flows, reads, events, RICEFW walkthrough)", "Completes the current-state flow cards before the Mueller API sessions so that questions to Mueller are concrete"],
    ["4–5", "Part 2, sessions 2 and 3 (API contract, events, cutover)", "Fixes the adapter mappings and the EN-01, MNRR and command-lifecycle decisions"],
    ["5–6", "Part 3 (SEW) sessions 1–3", "Depends on the CVI/customer-key decision from Part 1 and the Service Cloud case model from the fit-to-standard workshops"],
    ["6–7", "Part 4 (Clevest) sessions 1–2", "Depends on the AMI remote/field determination rules (Parts 1 and 2) and the order catalogue"],
    ["8", "Consolidation: update flow cards, RICEFW register, Solution Document and E2E Design v1.5; open-items log", "Design freeze input for Phase 0 exit"],
], [1.6, 9.5, 14.8], fs=8.5)

hdr("Questions that gate design decisions (cross-reference)")
table(["Decision", "Gating questions", "Document updated by the answer"], [
    ["Daily-changing Sentryx certificate and API authentication", "I-B-08, M-B-06, M-B-07", "Solution Document §6.10, §8.1; Integration Suite keystore/API Management design"],
    ["Daily 06:00 midnight register read model (flow F4)", "I-E-34, M-D-22, M-D-23, M-D-24", "E2E Design F4; Enablement Guide D-5; EDM VEE register cookbook"],
    ["Activity stamping EN-01 (SMDS)", "I-F-47, M-C-14", "SMDS Design §4d"],
    ["Command lifecycle, timeout and UNKNOWN discipline (flows F6/F7)", "I-C-17, I-C-18, M-E-31, M-E-32, M-E-33, M-E-35", "Flows guide F6 mapping; Cockpit Adoption Guide"],
    ["Guard rules for remote disconnection (moratorium, medical, caps)", "I-C-15, M-E-36, C-F-32", "BAdI ISU_AMI_MANUAL_DISCONNECT design (EN-07); Process Automation approvals"],
    ["Move-in/out order determination (BRFplus DT_MOVE_IN / DT_MOVE_OUT)", "I-D-26, I-D-27, C-C-12, C-F-31", "Solution Document §5.6; Integrated Service Order Management design"],
    ["Event configuration and storm rules (flow F8)", "I-G-48, I-G-49, M-F-42, M-F-44", "EDM VEE events cookbook; ZEDM_VEE_EVTCFG"],
    ["Customer key mapping after CVI and portal sync", "I-A-01, S-C-11, S-C-12", "Solution Document §5.2, §8.2"],
    ["PCI boundary for payments", "S-B-08, S-E-25", "Solution Document §9; FI-CA payment design"],
    ["IVR replacement and CTI screen pop", "S-H-41, S-H-42", "Solution Document §5.9"],
    ["Clevest connector: RFC adapter vs standard APIs", "C-A-02, C-B-07", "Solution Document §8.2 interface inventory"],
    ["Parallel run feasibility per counterparty", "M-J-60, S-J-51, C-J-46", "Roadmap §12; cutover plan"],
], [7.0, 6.5, 12.4], fs=8.5)

hdr("Consolidated artefact checklist")
body("Request these before the first session of each part; tick when received and store under 5-rfp/discovery/<part>.")
table(["Part", "Artefacts"], [
    ["1 – Incumbent", "Custom program list (Z/Y) with last run; SM37 job export; PI Integration Directory export; SM59 destinations; STRUST certificates; sample files (billing request/response, CIS full/delta, Sentryx sync, events, HRSD cut-off, SWAP, vendor meter file); custom table list with counts; disconnection/dunning configuration; device categories and counts; AMI exception statistics; incident/change tickets (12 months); runbooks and specifications"],
    ["2 – Mueller", "Sentryx API/Integration Guide with OpenAPI; authentication and certificate policy; command lifecycle, failure codes and webhook spec; read quality codes and MNRR export spec; event catalogue; installation schema and bulk-load guide; rate limits and deprecation policy; sandbox and simulator; NNWW tenant configuration and 12-month statistics; SOC 2 / ISO attestations and retention statement"],
    ["3 – SEW", "Integration specifications/OpenAPI for all SEW ↔ SAP interfaces; S/4HANA and Service Cloud connector documentation; PCI AoC and security whitepaper; payment/refund/returns process and settlement layouts; IVR call flows; notification API; 12-month usage and incident statistics; retention policy and data dictionary; environments; roadmap"],
    ["4 – Clevest", "Interface specifications with RFC/BAPI names; S/4HANA connector documentation; order type ↔ work type mapping, completion and reject codes; mobile form definitions; scheduling API and event options; 12-month order and incident statistics; security attestations and connectivity requirements; sandbox; roadmap"],
], [2.5, 23.4], fs=8.5)

hdr("Answer tracking")
for t in ["Record every answer in the ‘Answer / owner / date’ column; ‘unknown’ with a named follow-up owner is acceptable, a blank is not.",
          "Log decisions triggered by an answer in the program decision log with the question ID as the reference (for example ‘MNRR confirmed – M-D-22’).",
          "Where an answer contradicts Attachment A or the current design documents, raise a change item against the affected document listed in the cross-reference table.",
          "Re-issue this pack as v1.1 with answers embedded at the end of Phase 0; the four part generators accept the QPREFIX environment variable so IDs stay stable."]:
    bullet(t)
front = os.path.join(SCR, "pack_front.docx"); doc.save(front)

# 3. compose
master = Document(front); comp = Composer(master)
for prefix, script, fname, title in PARTS:
    part = Document(os.path.join(SCR, fname))
    # insert a part title at the top of the part
    first = part.paragraphs[0]
    h = first.insert_paragraph_before(title); h.style = part.styles["Heading 1"]
    h.paragraph_format.page_break_before = True
    comp.append(part)
comp.save(OUT)
m = Document(OUT)
for s in m.sections:
    s.footer.is_linked_to_previous = False
    f = s.footer.paragraphs[0] if s.footer.paragraphs else s.footer.add_paragraph()
    for r in list(f.runs): r._r.getparent().remove(r._r)
    f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = f.add_run("NNWW Discovery Walkthrough Questionnaire Pack v1.1  |  Page "); r.font.size = Pt(8); r.font.color.rgb = GREY
    fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); rr = OxmlElement("w:r"); tt = OxmlElement("w:t"); tt.text = "1"; rr.append(tt); fld.append(rr); f._p.append(fld)
m.save(OUT); print("written", OUT)
