# -*- coding: utf-8 -*-
"""Build tools/bpd_client_corrections.json (input of update_bpds_client_processes.py) from the verified BPD corrections in
tools/client_process_validation.json, plus the BPD-06 changes for the move of process 10.2 to the new BPD-10.

- exact-text corrections become 'replace' ops; corrections on the same unit are merged (MERGED below)
- additions (no current text) are mapped by hand to add_par / add_row / add_section (ADD below)
- corrections on the BPD-06 10.2 content are not applied to BPD-06: that content now lives in BPD-10 (DROP_06)
- 'BPD-06 10.2' references in the texts become 'BPD-10'
Usage: python tools/build_bpd_client_corrections.py
"""
import json, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
V = json.load(open(os.path.join(HERE, "client_process_validation.json"), encoding="utf-8"))

FILES = {
    "BPD 01": ("BPD 01 Customer and Account Master Data v0.4.docx", "0.5"),
    "BPD 02": ("BPD 02 Move-In, Move-Out and Transfer v0.2.docx", "0.3"),
    "BPD 03": ("BPD 03 Case Management and Complaints v0.3.docx", "0.4"),
    "BPD 04": ("BPD 04 Billing Inquiries, Corrections and Exceptions v0.2.docx", "0.3"),
    "BPD 05": ("BPD 05 Payments, Collections and Third-Party Jurisdictions v0.2.docx", "0.3"),
    "BPD 06": ("BPD 06 Metering, AMI and Field Service Orders v0.2.docx", "0.3"),
    "BPD 07": ("BPD 07 Water Quality, Backflow and Regulatory Cases v0.2.docx", "0.3"),
    "BPD 08": ("BPD 08 Customer Communications and Self-Service v0.2.docx", "0.3"),
    "BPD 09": ("BPD 09 Agent Desktop, Channels and Contact Center v0.3.docx", "0.4"),
}
CHANGE = ("Client current-process validation (18 December 2026): corrections from the NNWW client process documents and "
          "SOPs, checked against SAP standard material (Client Process Validation v1.0){extra}.")
EXTRA = {"BPD 06": "; process 10.2 New service and construction intake moved to the new BPD-10 New Services and Development Requests",
         "BPD 01": "; SAP DQM address validation is in scope"}


def fix(t):
    t = t.replace("BPD-06 10.2", "BPD-10").replace("BPD-06 (10.2)", "BPD-10")
    return t


def where_key(c):
    return (c["bpd_file"][:6], c["unit_id"], c["proposed_text"][:40])


# ---- corrections on the same unit, merged by hand (key = bpd, unit) -> list of replace ops replacing all of them
MERGED = {
    ("BPD 01", "P175"): [dict(old="Relationships: has contact person, authorised person, landlord / property manager, third-party notification contact, guarantor, power of attorney, executor / estate, duplicate.",
        new="Relationships: has contact person, authorised person (full rights), account inquiry (limited: discuss the account and make arrangements only; no service start or stop, mailing-address change, portal password reset or chargeable service), landlord / property manager, third-party notification contact, co-applicant / jointly responsible party (for example a spouse; verifies with own identification) [confirm modelling], guarantor, power of attorney, executor / estate, duplicate. Free-text 'Contact / Inq.' names in CRM are migrated as contact person BPs with the account inquiry relationship.")],
    ("BPD 02", "P151"): [dict(old=None,
        new="Every new account is charged an Advance Fee (FI-CA cash security deposit, main transaction 0020 / sub-transaction 0010 'Advance Fee') on the first bill; the amount depends on the size of the meter serving the premise (for example $50 for a residential meter) and is applied to the final bill. The move-in requests it as a standard cash security deposit: the CSR selects the deposit type and reason and enters the amount by meter size, or Calculate Deposit proposes it if NNWW decides to implement the SAP BAdI for the deposit amount. Whether a credit-score or payment-history rule replaces or waives it is a policy decision [confirm fee table].")],
    ("BPD 02", "P153"): [dict(old=None,
        new="An Account Fee (today $50) is assessed on every application for water service – new accounts and transfers of an existing account – to cover turn-on / turn-off and account set-up costs; owner-allocation move-ins are exempt [confirm]. It is posted automatically as a standard move-in charge when the move-in is saved and reversed automatically if the move-in is reversed. It can be waived only as a whole, with a reason [confirm amounts]; the add-on move-in wizard can waive only the security deposit, so a waiver is a reversal in SCv2 Financials > Open Items (Actions > Reverse) or a credit manual posting, with the reason in the note. For a name removal (cut-on / cut-off move-in of a remaining co-holder) the fee is always reversed with the note 'Name removal'. A second-trip fee (today $50) is charged when a turn-on at a vacant premise cannot be completed because fixtures were left open [confirm amounts].")],
    ("BPD 06", "P199"): [dict(old="Order code catalog (about 25-35 codes)",
        new="Order code catalog (start from the current NNWW order codes – about 50 today under ECC order type ZMTR, e.g. ZCKM Check Meter, ZCMK Check Meter (Meter Shop), ZCOB Clean Out Box, ZCMV Crossed Meter Validation, ZMTC Emergency Cut-Off, ZEXR Exchange Register, ZFLS Flush Meter, ZDST Temporary Disconnection, ZFTF Leave Tag / Field Trip Fee – rationalise, but keep the existing codes so CSRs and Clevest mappings do not change; add '5YR-USABLE – check service inactive 5+ years before move-in', replacing CRM ZGEN 'Check for 5 Yr Usable Serv'). In S/4HANA Service each order code is a maintenance service product under one maintenance service transaction type (standard MSO1 or a copy). The PM order type comes from the mapping of transaction type and item category. The priority comes from the service-to-PM priority mapping. Do not reuse ZMTR as both an S/4 order type and the SCv2 case type.")],
}

# ---- BPD-06 10.2 content moves to BPD-10: these corrections are carried by BPD-10, not applied to BPD-06
DROP_06 = {"P81", "P83", "P154", "T17R1C1P0", "T17R3C1P0", "T17R3C2P0", "T17R4C1P0", "T17R4C1P1", "T17R4C2P0", "T17R5C1P0",
           "T17R6C1P0", "T17R7C1P0", "T17R8C1P0", "T25R10C1P2", "T6R4C1P0", "P214"}


def steps(text):
    """'10 a [sys] – role. 20 b ...' -> [[no, description, transaction/system, role]]"""
    parts = re.split(r"(?:(?<=\.)|(?<=^))\s*(?=\d{2} )", text.strip())
    rows = []
    for p in [x.strip() for x in parts if x.strip()]:
        m = re.match(r"(\d{2}) (.*?)(?: \[([^\]]+)\])?(?: – ([^.]+))?\.?$", p, re.S)
        if m:
            rows.append([m.group(1), m.group(2).strip(), m.group(3) or "", m.group(4) or ""])
        else:
            rows.append(["", p, "", ""])
    return rows


AGENCY = ("10 Agency calls to pledge; CSR verifies the agency is an authorised party on the customer (alert A12 / relationship 'Authorised Party for') [SCv2] – CSR. "
          "20 CSR records agency, caller, phone and pledge amount on the interaction and creates a ZPAY case, category 'Agency pledge' [SCv2] – CSR. "
          "30 CSR sets a dunning lock, reason 'Payment guarantee', end date = agency payment date (default 10 calendar days) on the Locks tab [SCv2 / S/4 FI-CA] – CSR. "
          "40 If service is off for non-payment, restore per 7.6 step 75 (AMI Reconnect or ZCOL 'Reconnection' case) [SCv2] – CSR. "
          "50 Agency sends the pledge by e-mail / fax-to-e-mail to wwcs@ or hands it in at the counter; the document is attached to the ZPAY case [SCv2] – Collections. "
          "60 Collections checks the account and adjusts the lock end date to the agency timeframe; the case waits in 'Waiting for payment' [SCv2] – Collections. "
          "70 Payment posts in S/4; Collections completes the case; if no payment arrives by the lock end date the lock expires and collections resume [S/4HANA / SCv2] – Collections.")


def add_ops(i, c):
    """hand mapping of the additions: returns a list of ops (or [] when the addition is dropped)"""
    b, u, t = c["bpd_file"][:6], c["unit_id"], fix(c["proposed_text"])
    w = c["where"]
    if b == "BPD 09" and "T32" in w:
        return [dict(kind="add_row", unit_id="T32R6C0P0", cells=[
            "Training documents – 'CRM Overview – work centers', 'SAP', 'Account Verification & Account inquiry', 'Identification page', 'SAP – Search options', 'CA # verse BP #', 'Alerts and Special Icons', 'Interaction Record', 'Customer Letters', 'Data Environment'",
            "1.1 / 1.2 navigation and identification, 1.3 interaction log, 1.6 alerts; BPD-08 9.1 letters; BPD-01 3.6 data environment; SCv2 – Rewrite as SCv2 work instructions",
            t.split(" – ", 1)[1].split(" Training documents 'Account Verification")[0] if " – " in t else t])]
    if b == "BPD 02" and "P154" in w:
        return [dict(kind="add_par", unit_id="P154", text=t)]
    if b == "BPD 02" and "T19" in w:
        cells = [x.strip() for x in t.split(" | ")]
        return [dict(kind="add_row", unit_id="T19R5C0P0", cells=[cells[0], cells[1], " | ".join(cells[2:])])]
    if b == "BPD 04" and u == "P120":
        return [dict(kind="add_par", unit_id="P120", text=t)]
    if b == "BPD 04" and u == "T11R1C1P1":
        return [dict(kind="add_par", unit_id="T11R1C1P1", text=t.replace("from the ZNSV case", "from the ZNSV case (BPD-10)"))]
    if b == "BPD 02" and u in ("P142", "P143"):
        return [dict(kind="add_par", unit_id=u, text=t)]
    if b == "BPD 05" and u == "P32":
        return [dict(kind="add_par", unit_id="P32", text=t)]
    if b == "BPD 05" and u.startswith("T13R8"):
        rows = steps(AGENCY)
        rows.append(["80", "Customer asks for help: CSR verifies a responsible party, reviews the balance, gives the PromisePay link and the agency list (knowledge article), and records the authorisation for agencies as a business partner relationship with a valid-to date.", "SCv2", "CSR"])
        return [dict(kind="add_section", after_table="T13", heading="7.8 Agency pledges and payment guarantees",
                     heading_style="Heading 2", subheadings=["Process Flow Steps"], rows=rows),
                dict(kind="add_row", unit_id="T1R7C0P0", cells=["7.8", "Collections – dunning lock 'Payment guarantee'; ZPAY case 'Agency pledge'; BP relationship 'Authorised Party for'"])]
    if b == "BPD 05" and u.startswith("T9R8"):
        r = steps(t)[0]
        return [dict(kind="add_row", unit_id="T9R8C0P0", cells=[r[0], r[1].rstrip(), "Payment Arrangements – Edit / Deactivate (isu_c4c_v2_installment_plan)", r[3] or "CSR"])]
    if b == "BPD 05" and u.startswith("T12R7"):
        r = steps(t)[0]
        return [dict(kind="add_row", unit_id="T12R7C0P0", cells=[r[0], r[1], "ZCOL case 'Reconnection'; S/4 disconnection document – reconnection order", r[3] or "CSR / Collections"])]
    if b == "BPD 05" and u.startswith("T13R5"):
        r = steps(t)[0]
        return [dict(kind="add_row", unit_id="T13R5C0P0", cells=[r[0], r[1], "ZADJ case 'Payment refund / void' with approval step (SC-W01); S/4 refund / outgoing payment", r[3] or "CSR / Payments"])]
    if b == "BPD 05" and u == "P144":
        return [dict(kind="add_par", unit_id="P144", text=t)]
    if b == "BPD 07" and u == "P83":
        return [dict(kind="add_par", unit_id="P83", text=t)]
    if b == "BPD 03" and u.startswith("T23R24"):
        return [dict(kind="add_row", unit_id="T23R24C0P0", cells=["03.38", re.sub(r"^03\.38\s*", "", t)])]
    if b == "BPD 06" and u == "P67":
        return [dict(kind="add_par", unit_id="P67", text=t)]
    if b == "BPD 06" and u == "P179" and t.startswith("Exception – up-front"):
        return [dict(kind="add_par", unit_id="P179", text="Exception – New Services fees (NSI, SDF, service adjustment, demo disconnect, hydrant field test) are charged up front on a miscellaneous contract account under BPD-10 New Services and Development Requests; they are not added to a service order and are not billed again on completion.")]
    if b == "BPD 06":
        return []                       # 10.2 step 90 and the demo rule are BPD-10 content
    raise SystemExit(f"addition #{i} not mapped: {b} {u} | {w}")


ops = {k: [] for k in FILES}
seen_merge = set()
n_rep = n_add = n_drop = 0
i = 0
for a in V["areas"]:
    for e in a["entries"]:
        for c in e["bpd_corrections"]:
            b = c["bpd_file"][:6]
            key = (b, c["unit_id"])
            if b == "BPD 06" and c["unit_id"] in DROP_06:
                n_drop += 1
            elif key in MERGED and c["current_text"]:
                if key not in seen_merge:
                    seen_merge.add(key)
                    for m in MERGED[key]:
                        ops[b].append(dict(kind="replace", unit_id=c["unit_id"], old=m["old"] or "", new=m["new"], _whole=m["old"] is None))
                        n_rep += 1
            elif c["current_text"]:
                ops[b].append(dict(kind="replace", unit_id=c["unit_id"], old=c["current_text"], new=fix(c["proposed_text"])))
                n_rep += 1
            else:
                o = add_ops(i, c)
                ops[b] += o
                n_add += len(o)
                n_drop += 0 if o else 1
            i += 1

# BPD-01: SAP DQM is scoped (licence no longer open)
ops["BPD 01"] += [
    dict(kind="replace", unit_id="P58", old="still open: the DQM licence, which is not on the Bill of Materials, and the City's approval",
         new="DQM is in scope; still open: the City's approval"),
    dict(kind="replace", unit_id="T24R20C1P0", old="per month for the DQM licence.", new="per month for DQM capacity sizing."),
]

# BPD-02: the new-construction exception points to BPD-10
ops["BPD 02"].append(dict(kind="replace", unit_id="T19R4C2P0", old="New Service / Engineering", new="New Services (BPD-10)"))

# ---- BPD-06: process 10.2 moves to BPD-10 (bpd06_changes of the BPD-10 design)
B6 = [
    dict(kind="replace", unit_id="P15", old="It covers 4 process area(s) and 11 processes: Handle Meter, Usage and AMI Inquiries; Manage Field Service Requests and Service Orders; Manage New Service and Construction Requests; Handle Main Breaks and Service Interruptions.",
         new="It covers 3 process areas and 10 processes: Handle Meter, Usage and AMI Inquiries; Manage Field Service Requests and Service Orders; Handle Main Breaks and Service Interruptions. New service and development requests (process 10.2) moved to BPD-10 New Services and Development Requests."),
    dict(kind="replace", unit_id="P18", old="Cityworks (main, hydrant, valve and new-construction work).",
         new="Cityworks (main, hydrant and valve work). New-construction work reaches Cityworks from the S/4 NSI order of BPD-10, not from an SCv2 service order."),
    dict(kind="replace", unit_id="P36", old="10.2 New service and construction intake (Cityworks)", new="10.2 New service and development requests – moved to BPD-10"),
    dict(kind="delete_range", unit_id="P47", until_id="P48"),
    dict(kind="add_par", unit_id="P79", text="New service and development requests (process 10.2, New Services SOP sections A–I) are designed in BPD-10 New Services and Development Requests."),
    dict(kind="delete_range", unit_id="P80", until_id="P85"),
    dict(kind="delete_range", unit_id="P153", until_id="P159"),
    dict(kind="delete_row", unit_id="T1R10C0P0"),
    dict(kind="replace", unit_id="T2R2C1P0", old=" – co-approver: Engineering (new service)", new=""),
    dict(kind="replace", unit_id="T2R5C1P0", old="Engineering / New Service, ", new=""),
    dict(kind="replace", unit_id="T5R1C1P0", old="ZNSV new service, ", new=""),
    dict(kind="replace", unit_id="T5R1C1P0", old="(parent / child, Immediate)", new="(parent / child, Immediate); ZNSV new service is designed in BPD-10"),
    dict(kind="replace", unit_id="T6R4C1P0", old="New service and construction – New connection, meter size change, service upgrade, temporary / hydrant meter",
         new="New service and development requests – designed in BPD-10 (NSI, SDF, adjustment / relocation, demo disconnect, flow test, SPDE, hydrant meter)"),
    dict(kind="delete_row", unit_id="T7R6C0P0"),
    dict(kind="replace", unit_id="T7R7C1P0", old="Meter size change", new="Meter size change (meter exchange without a new tap or New Services fee) [to confirm]"),
    dict(kind="replace", unit_id="T20R8C1P0", old="Revenue assurance of service fees", new="Revenue assurance of service fees (New Services fees are reported in BPD-10)"),
    dict(kind="replace", unit_id="T21R1C1P0", old="Replaces D4 + D5 (part).", new="Replaces D4 + D5 (part). BPD-10 does not depend on D5; if D5 is agreed, its mapping should also cover the S/4 NSI orders (ZNSV case ID on the order and in interface #27)."),
    dict(kind="delete_row", unit_id="T23R5C0P0"),
    dict(kind="replace", unit_id="T23R7C1P0", old="; Engineering (new service) co-approves", new=""),
    dict(kind="delete_row", unit_id="T25R10C0P0"),
    dict(kind="delete_row", unit_id="T26R9C0P0"),
    dict(kind="replace", unit_id="T26R14C1P0", old="ZNSV new service, ", new=""),
    dict(kind="replace", unit_id="P214", old="No current NNWW SOP maps to this BPD. The procedures for this process area are written new from the signed BPD.",
         new="No current NNWW SOP maps to this BPD. The procedures for this process area are written new from the signed BPD. The New Services SOP & Workflows (06-2025), the NSI work-order closure procedure and the demolition request flow map to BPD-10."),
]
ops["BPD 06"] += B6

# ---- BPD Catalogue v2.1 -> v2.2: new BPD-10, process 10.2 leaves BPD-06, DQM scoped
CAT = "Solution Design/Service Cloud/Latest Docs/NNWW_SCv2_BPD_Catalogue_v2.1.docx"
A = "P152"                                  # spacer before '4. SCv2 Scope Matrix': the BPD-10 section goes here
CAT_OPS = [
    dict(kind="replace", unit_id="T0R1C1P0", old="BPD Catalogue v2.1", new="BPD Catalogue v2.2"),
    dict(kind="replace", unit_id="S0FP0", old="v2.1  |  17 December 2026", new="v2.2  |  18 December 2026"),
    dict(kind="replace", unit_id="P6", old="NNWW approves 9 BPDs and 2 companion documents – 11 sign-offs.",
         new="NNWW approves 10 BPDs and 2 companion documents – 12 sign-offs."),
    dict(kind="replace", unit_id="P13", old="Rules: one BPD per approving owner;",
         new="Rules: one BPD per approving owner (this rule creates BPD-10 New Services and Development Requests in v2.2: New Services in the Asset Sustainability / Linear Assets branch owns the New Services SOP, its fee sheets, its mailboxes and the S/4 NSI order to Cityworks);"),
    dict(kind="replace", unit_id="P90", old=", plus new service requests and main breaks.", new=", plus main breaks. New service requests are in BPD-10."),
    dict(kind="replace", unit_id="P91", old="Field Services / Metering with Engineering;", new="Field Services / Metering;"),
    dict(kind="replace", unit_id="P91", old="8.5, 10.2, 10.3.", new="8.5, 10.3."),
    dict(kind="replace", unit_id="P101", old="ZMTR, ZFLD, ZNSV, ZINC", new="ZMTR, ZFLD, ZINC (ZNSV moves to BPD-10)"),
    dict(kind="replace", unit_id="T14R6C1P0", old="New connection or meter upsize", new="Meter upsize on an existing service"),
    dict(kind="replace", unit_id="T14R6C2P0", old="Engineering", new="CSR"),
    dict(kind="replace", unit_id="T14R6C3P0", old="ZNSV case with intake and chargeable order billed to FI-CA",
         new="Service order for the meter exchange; a new tap or a New Services fee goes to BPD-10"),
    dict(kind="add_row", unit_id="T2R9C0P0", cells=["BPD-10", "New Services and Development Requests", "New Services SOP sections A–I (moved from CS-14 / BPD-06 10.2)", "New Services (Asset Sustainability / Linear Assets)", "Distribution Services; Accounting consulted", "2"]),
    dict(kind="replace", unit_id="T2R6C4P0", old="Engineering", new="—"),
    dict(kind="replace", unit_id="T3R6C1P0", old="8.5, 10.2, 10.3", new="8.5, 10.3"),
    dict(kind="replace", unit_id="T3R6C2P0", old="ZMTR, ZFLD, ZNSV, ZINC", new="ZMTR, ZFLD, ZINC"),
    dict(kind="add_row", unit_id="T3R9C0P0", cells=["BPD-10", "10.2 (variants 10.2.1–10.2.9)", "ZNSV (sub-case ZMOV)", "D1 (rule entries); D5 only if agreed", "EP-10 New services and development requests"]),
    dict(kind="replace", unit_id="T24R20C1P0", old="DQM licence", new="DQM in scope"),
    dict(kind="replace", unit_id="T5R4C1P0", old="address exception rule and DQM licence (G10 option B confirmed)", new="address exception rule (G10 option B confirmed; DQM in scope)"),
    dict(kind="add_row", unit_id="T24R10C0P0", cells=["New service requests: ZNSV case, mailboxes, restricted Manual Posting, CAA1 contract-account mashup", "In scope", "BPD-10"]),
    dict(kind="replace", unit_id="T25R27C3P0", old="BPD-06", new="BPD-10"),
    dict(kind="add_row", unit_id="T26R6C0P0", cells=["Process 10.2 New service and development requests (v2.2)", "BPD-06", "BPD-10"]),
    dict(kind="replace", unit_id="T28R2C1P0", old="BPD-06, BPD-07, BPD-08", new="BPD-06, BPD-07, BPD-08, BPD-10"),
    # BPD-10 section (same layout as the BPD-09 section)
    dict(kind="add_par", unit_id=A, style_from="P128", text="BPD-10 New Services and Development Requests"),
    dict(kind="add_par", unit_id=A, style_from="P129", runs=["Covers. ", "New water services and development requests from developers, builders and owners, from the first e-mail to move-in or certification: New Service Installation (NSI), System Development Fee (SDF) meter sets, service adjustments and relocations, demolition disconnects, hydrant flow-test charges, tap updates and releases, and the 2-inch sprinkler with detector check. Fees are charged up front on a miscellaneous contract account; the S/4 NSI order goes to Cityworks; there is no chargeable SCv2 service order."]),
    dict(kind="add_par", unit_id=A, style_from="P130", runs=["Approval. ", "New Services (Asset Sustainability / Linear Assets) with Distribution Services; Accounting consulted; wave 2; New Services SOP & Workflows (06-2025) sections A–I; process 10.2 with variants 10.2.1–10.2.9 (moved from BPD-06)."]),
    dict(kind="add_par", unit_id=A, style_from="P131", text="Use cases"),
    dict(kind="add_table", unit_id=A, table="T20", rows=[
        ["UC-10.1", "Developer e-mails a signed Field Installation Request", "WWNewService@ mailbox", "ZNSV case in the Engineering / New Service queue with the form attached"],
        ["UC-10.2", "Fee sheet accepted and paid", "Administrative Technician", "Fees posted up front on the miscellaneous contract account; payment visible in Contract Account > Financials"],
        ["UC-10.3", "New tap installed", "S/4 NSI order → Cityworks", "Technical master data in S/4; case stage 'Installed – ready for move-in'"],
        ["UC-10.4", "First customer moves in at the new premise", "Administrative Technician", "Standard move-in wizard; D1 rule: no turn-on order"],
        ["UC-10.5", "Building to be demolished", "City web form to wwdemosvc@", "ZNSV case; ZMOV move-out sub-case for an open account; sever work order by Distribution Administration"],
        ["UC-10.6", "Hydrant flow test requested", "Strategic Governance engineer", "Fee charged and paid; engineer told on payment"],
    ]),
    dict(kind="add_par", unit_id=A, style_from="P133", text="SCv2 scope items"),
    *[dict(kind="add_par", unit_id=A, style_from="P134", text=x) for x in [
        "Case type ZNSV, categories MF_NSV_NSI, _SDF, _ADJ, _DEMO, _FLOWTEST, _SPDE; stage, purpose and jurisdiction fields",
        "E-mail channels WWNewService@ and wwdemosvc@ to the Engineering / New Service queue; e-mail templates and Library",
        "Customer create with SAP DQM; stand-alone miscellaneous contract account (CAA1 GUI mashup)",
        "Manual Posting restricted to New Services transactions for role Z_NEW_SERVICE; Contract Account Financials view",
        "Move-in and move-out wizards (standard Utilities add-on); ZMOV sub-case",
        "SAP Build Work Zone tiles for the S/4 New Service function, NSI order release and tap update"]],
    dict(kind="add_table", unit_id=A, table="T21", rows=[
        ["S/4HANA and integration", "S/4 New Service function and NSI order (S/4 custom-code remediation); interfaces #27 (SAP → Cityworks NSI work order), #18 (Cityworks → SAP NSI details), #22, #29 re-platformed by the S/4 programme."],
        ["Developments", "No new SCv2 development. D1 rule entries (NSI move-in, demolition move-out); D5 Cityworks closure to the case only if agreed."],
        ["CTI touchpoint", "Calls about new services are transferred to New Services; the CSR can open the ZNSV case from the Customer Hub (BPD-09)."],
        ["Key decisions", "Owner of demolitions (Engineering Services or New Services); End Customer party role; Manual Posting in SCv2 or FPE1 in S/4; D5 scope; fee schedule reference."],
    ]),
]

spec = [dict(path=CAT, bpd_file=os.path.basename(CAT), new_version="2.2",
             change="New BPD-10 New Services and Development Requests (one BPD per approving owner: New Services owns the New Services SOP); "
                    "process 10.2 and case type ZNSV move from BPD-06 to BPD-10; 10 BPDs and 12 sign-offs; SAP DQM address validation is in scope.",
             ops=CAT_OPS)]
for k, (f, nv) in FILES.items():
    if ops[k]:
        spec.append(dict(bpd_file=f, new_version=nv, change=CHANGE.format(extra=EXTRA.get(k, "")), ops=ops[k]))
json.dump(spec, open(os.path.join(HERE, "bpd_client_corrections.json"), "w", encoding="utf-8"), indent=1, ensure_ascii=False)
print(f"{len(spec)} BPDs, replace {n_rep}, additions {n_add}, dropped to BPD-10 {n_drop}, BPD-06 move ops {len(B6)}")
