# -*- coding: utf-8 -*-
"""SC V2 Move-Out Configuration Guide - first section: troubleshooting the ISU_REGISTER_ESTIMATION error.

Uses 'SC V2 Move-In Configuration Guide.docx' (user's document) only as the style template: its body is
dropped in memory and the template file is never written. Output: 'SC V2 Move-Out Configuration Guide.docx'.

Usage: python build_nnww_scv2_move_out_config_guide.py
"""
import copy, os
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TEMPLATE = os.path.join(ROOT, "SC V2 Move-In Configuration Guide.docx")
OUT = os.path.join(ROOT, "SC V2 Move-Out Configuration Guide.docx")

d = docx.Document(TEMPLATE)
body = d.element.body
for el in list(body):
    if el.tag != qn("w:sectPr"):
        body.remove(el)

numbering = d.part.numbering_part.element
BULLET_NUM = "1"
DECIMAL_ABS = next(n.find(qn("w:abstractNumId")).get(qn("w:val")) for n in numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == "2")


def new_decimal_list():
    """New num instance on the decimal abstract list so each numbered list restarts at 1."""
    ids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
    nid = str(max(ids) + 1)
    num = OxmlElement("w:num"); num.set(qn("w:numId"), nid)
    a = OxmlElement("w:abstractNumId"); a.set(qn("w:val"), DECIMAL_ABS); num.append(a)
    ov = OxmlElement("w:lvlOverride"); ov.set(qn("w:ilvl"), "0")
    st = OxmlElement("w:startOverride"); st.set(qn("w:val"), "1"); ov.append(st); num.append(ov)
    numbering.append(num)
    return nid


def para(text="", style="Normal", bold_lead=None):
    p = d.add_paragraph(style=style)
    if bold_lead:
        p.add_run(bold_lead).bold = True
    if text:
        p.add_run(text)
    return p


def item(text, num_id, bold_lead=None):
    p = para(text, "List Paragraph", bold_lead)
    pPr = p._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    il = OxmlElement("w:ilvl"); il.set(qn("w:val"), "0"); numPr.append(il)
    ni = OxmlElement("w:numId"); ni.set(qn("w:val"), num_id); numPr.append(ni)
    pPr.append(numPr)
    return p


def bullets(lines):
    for l in lines:
        if isinstance(l, tuple):
            item(l[1], BULLET_NUM, l[0])
        else:
            item(l, BULLET_NUM)


def steps(lines):
    nid = new_decimal_list()
    for l in lines:
        if isinstance(l, tuple):
            item(l[1], nid, l[0])
        else:
            item(l, nid)


def table(headers, rows, widths):
    t = d.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    for r, vals in enumerate([headers] + rows):
        for c, v in enumerate(vals):
            cell = t.rows[r].cells[c]
            tcPr = cell._tc.get_or_add_tcPr()
            w = OxmlElement("w:tcW"); w.set(qn("w:w"), str(int(widths[c] * 1440))); w.set(qn("w:type"), "dxa"); tcPr.append(w)
            if r == 0:
                shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "F2F2F2"); tcPr.append(shd)
            cell.paragraphs[0].add_run(v)
    d.add_paragraph()
    return t


# ---------------------------------------------------------------- content
para("SC V2 Move-Out Configuration Guide", "Heading 1")
para("Dec 10, 2026 · @Nammi Jamparaju")

para("Summary", "Heading 2")
para("This guide covers the guided move-out in SAP Service Cloud V2 (SC V2) with the SAP Add-On for Utilities and S/4HANA. "
     "The first section is troubleshooting for the move-out error raised by function module ISU_REGISTER_ESTIMATION. "
     "The setup sections are listed at the end and will be added as they are designed.")
para("How to read it: transaction codes are S/4HANA. SC V2 paths start from the user menu. 'Verify' means the tenant or sandbox must confirm it first. "
     "Use test customers and the sandbox only – never real customer data when reproducing an error.")

para("Troubleshooting: 'invalid combination of parameters in function module ISU_REGISTER_ESTIMATION'", "Heading 2")

para("Symptom", "Heading 3")
para("Submitting a guided move-out in SC V2 fails with: internal error: invalid combination of parameters in function module ISU_REGISTER_ESTIMATION. "
     "The move-out is not created in S/4HANA.")

para("What the error means", "Heading 3")
para("The error comes from S/4HANA, not from SC V2. When no final reading is supplied, S/4HANA estimates the move-out reading. "
     "ISU_REGISTER_ESTIMATION is the routine that estimates it, and it rejects the combination of data it received – either the meter data on the premise, "
     "or the reading data sent in the move-out request.")

para("Step 1 – Isolate the cause", "Heading 3")
steps([("Enter the final reading. ", "Repeat the move-out in SC V2 with an actual final reading (customer read or last AMI read) instead of leaving it to be estimated."),
       ("Run the same move-out in S/4HANA. ", "EC55 (or EC50E) on the same premise, same move-out date, no reading entered.")])
table(["Result", "Meaning", "Go to"], [
    ["Works with an entered reading", "The estimate is the problem", "Step 2 or 3, by the EC55 result"],
    ["Same error in EC55", "Meter data or configuration in S/4HANA", "Step 2"],
    ["Works in EC55, fails from SC V2", "The move-out request sent by SC V2", "Step 3"],
], [2.2, 2.4, 1.9])

para("Step 2 – If it also fails in EC55: S/4HANA data checks", "Heading 3")
table(["Check", "Where", "What breaks the estimate"], [
    ["Reading history", "EL31 for the device", "No earlier valid reading (installation or periodic) to estimate from, or only implausible or estimated reads"],
    ["Move-out date", "Installation, contract and device dates (ES32)", "Move-out on or before the last billed or actual reading, on the move-in day, or before the device installation or replacement date"],
    ["Register setup", "Device and installation register data", "A register with no periodic consumption or estimation basis, flagged as not needing reads, or not billing-relevant"],
    ["Device changes", "Device history", "Meter replaced or removed close to the move-out date, so registers differ before and after"],
    ["Duplicate readings", "EL31", "A reading already exists on the move-out date with another reading reason"],
    ["Rate determination (known cause)", "EL28; installation (ES32) and the register rate data in the installation structure", "The register's rate type has no rate determination entry for the installation's rate category (valid from the installation date), so S/4 finds no rate or estimation basis. Usually shown together with 'Rate determination for rate type <X> of rate category <Y> does not exist' – the same message appears on Create Meter Reading › Estimate in SC V2. Owner: IS-U billing team"],
], [1.3, 1.9, 3.3])

para("Step 3 – If it fails only from SC V2: move-out request checks", "Heading 3")
para("EC55 fills in the reading details itself before estimating. The SC V2 request passes its own values, and one of them does not fit.")
table(["#", "Likely cause", "Why it breaks", "How to spot it"], [
    ["1", "Date shifted by time zone: SC V2 sends dates and times in UTC, so an evening move-out (US Eastern) can arrive as the next day, or the reading date differs from the move-out date",
     "The estimate gets a reading date that does not match the move-out date", "Compare move-out date and reading date in the request with what the agent entered"],
    ["2", "Estimate flag and value conflict: an 'estimate' indicator together with a value (often 0), or neither a value nor an estimate request",
     "Exactly the 'invalid combination of parameters' the routine reports", "Meter reading part of the request"],
    ["3", "Wrong or missing reading reason: EC55 uses the move-out final reading reason by default", "The estimate rejects the reason or reading type", "Reason code in the request"],
    ["4", "Wrong register list: registers that need no reading or are not billing-relevant are included, or some are missing", "Invalid register combination for the estimate", "Registers in the request vs registers on the device"],
    ["5", "Device or premise identifier mismatch, for a premise with several devices or a recent meter change", "The estimate runs on the wrong device or period", "Device ID in the request"],
], [0.3, 2.5, 1.9, 1.8])

para("Step 4 – Confirm the cause", "Heading 3")
steps([("Capture the request. ", "SC V2: Message Monitoring › failed move-out › request content. Or S/4HANA: inbound web service log (SRT_UTIL) or application log (SLG1) for the integration user. "
        "Note move-out date, reading date and time, reason, registers, value and estimate flag."),
       ("Compare with EC55 (sandbox only). ", "Set an external breakpoint on ISU_REGISTER_ESTIMATION for the technical integration user of the SC V2 communication arrangement. "
        "Run the move-out from SC V2 and note the importing parameters; run EC55 for the same premise and note them again. The parameter that differs is the cause."),
       ("If it is a short dump rather than a message, ", "read it in ST22.")])

para("Step 5 – Fix", "Heading 3")
table(["Finding", "Fix"], [
    ["Date shift", "Align time zones: SC V2 user and tenant time zone, S/4HANA integration user time zone, communication system. Retest with a move-out for today entered in the evening"],
    ["Estimate flag and value conflict", "Adjust the SC V2 move-out reading step: either the agent enters a reading, or estimation is chosen with the reading left empty. "
                                          "If the request itself is built wrongly by the standard integration, it is an SAP defect: search SAP notes and raise an incident on CEC-CRM-UTIL with both parameter sets"],
    ["Reason code", "Map the move-out final reading reason in the SC V2 – S/4HANA code list mapping (report ISU_C4C_V2_CODE_LIST_MAPPING and Integration Suite value mapping), and allow it for estimation in S/4HANA meter reading configuration"],
    ["Register or device", "Correct the register settings or the device record, then re-replicate the premise and device to SC V2"],
    ["Rate determination missing", "S/4: maintain rate determination for rate category + rate type (valid from the installation date), or correct the register rate type in the installation structure. Reproduce the estimate in S/4 (EL28) before retesting the move-out in SC V2"],
], [1.8, 4.7])

para("Workaround", "Heading 3")
para("Until the cause is fixed, agents enter the final reading (from AMI or the customer's read) in the SC V2 move-out instead of leaving it to be estimated. "
     "No estimate runs and the move-out goes through.")

para("SAP support", "Heading 3")
bullets([("Search: ", "SAP for Me – 'ISU_REGISTER_ESTIMATION invalid combination' – for notes matching the S/4HANA release and add-on version."),
         ("Component IS-U-DM-MR ", "(meter reading) if it fails in EC55 as well."),
         ("Component CEC-CRM-UTIL ", "if it fails only from SC V2. Attach the request content and both parameter sets from step 4.")])

para("Information to collect", "Heading 3")
bullets(["Where it fails: SC V2 demo tenant, NNWW sandbox, or S/4HANA directly",
         "Whether a final reading was entered",
         "Move-out date and time entered by the agent, and the last reading date on the device",
         "Message Monitoring or application-log entry (text only, no customer data)",
         "Premise and device IDs of a test customer that reproduces it"])

para("Case log", "Heading 3")
table(["Date", "Observed", "Status", "Next"], [
    ["Dec 10, 2026", "Error on SC V2 move-out; the same move-out works in EC55", "Open – cause in the move-out request (step 3)", "Capture the request and compare parameters with EC55 (step 4)"],
    ["Dec 10, 2026", "Known cause added from Integration Guide v1.13 §13.1: missing rate determination for the register's rate type (step 2)", "To check", "Check the full message text for 'Rate determination for rate type … does not exist'; test the estimate in EL28 for the device. If EC55 really estimated without an entered reading, this cause is less likely and step 3 stays the lead"],
], [1.0, 2.2, 1.6, 1.7])

para("Still to add", "Heading 2")
bullets(["Guided move-out steps and the S/4HANA web services behind them (isu_c4c_v2_move)",
         "Final reading options: entered, AMI, estimated",
         "Final account: outgoing payment method, forwarding address, final bill",
         "Move-out reasons, date rules and validations (D1)",
         "Owner allocation behaviour at tenant move-out (automatic owner move-in in S/4HANA)",
         "Test cases"])

# drop template images and other parts no longer referenced by the body
xml = d.element.xml
for rId, rel in list(d.part.rels.items()):
    if rel.reltype.endswith(("/image", "/hyperlink", "/oleObject", "/package")) and f'"{rId}"' not in xml:
        del d.part.rels[rId]
d.save(OUT)
print(OUT)
