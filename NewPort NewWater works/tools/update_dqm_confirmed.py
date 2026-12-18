# -*- coding: utf-8 -*-
"""NNWW confirmed address validation through SAP DQM (G10 option B), 17 December 2026.

Removes USPS from the to-be text of the BPD documents and states SAP DQM instead.
Text that describes today's CRM (USPS file loads, legacy object names) and the version history stays as it is.
Each document is copied to its next version; only the listed text, the version labels and the change history change.
Usage: python tools/update_dqm_confirmed.py
"""
import copy, os, sys
import docx, openpyxl

SC = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design", "Service Cloud")
LD, BD = os.path.join(SC, "Latest Docs"), os.path.join(SC, "BPD Drafts")
DAY = "17 December 2026"
CHANGE = ("Address validation confirmed by NNWW: SAP Data Quality Management (DQM) through SAP's standard integration (G10 option B). "
          "The postal-file check in S/4 (G10 option A) and the HERE Maps option are removed from the to-be process, stories, KPIs and questions; "
          "process 3.2 is rated Fit – configuration; the DQM licence and the exception rule stay open.")

FIT_OLD_A = ("S/4HANA checks the address against USPS postal reference data in the regional structure (G10 option A). Optional check while the agent works: "
             "SAP Data Quality Management (option B, needs a licence) or HERE Maps (option C)")
FIT_NEW_A = ("SAP Data Quality Management (DQM) checks and corrects the address while the agent works, through SAP's standard integration "
             "(G10 option B, confirmed by NNWW; still open: the DQM licence, which is not on the Bill of Materials, "
             "and the City's approval to send customer addresses to SAP DQM)")
FIT_OLD_B = (". The live check with suggestions in the steps of process 3.2 needs option B; option B does not check addresses from the SEW portal or the "
             "migration (open point IN-09). Fit to standard: Gap – NNWW extension; development G10.")
FIT_NEW_B = (". DQM checks addresses entered in SCv2; how addresses from the SEW portal, other interfaces and the migration are checked "
             "is to be agreed [rule to agree]. Premise (service) addresses are maintained in S/4HANA. "
             "Fit to standard: Fit – configuration; G10 (option B, SAP standard DQM integration).")

# to-be text shared by BPD 01, the Workshop Pack, the questionnaire and the backlog (longest first)
COMMON = [
    (FIT_OLD_A, FIT_NEW_A), (FIT_OLD_B, FIT_NEW_B),
    ("Please confirm the proposed decision – Address: USPS validation by G10 option A (S/4 regional structure) (Configuration Guide v1.4 / reference G10). If not, what should change?",
     "Decision confirmed – address validation by SAP DQM (G10 option B). Please agree the exception rule for an address DQM does not know (for example new construction) and how addresses from SEW and the migration are checked."),
    ("Development G10 – USPS address validation and postal reference data (Required (option A) / optional (options B, C), indicative 3–5 (A) / 5–7 (B) / 1–2 (C) person-days): please confirm the business need, rules and volumes in the G10 FDD (Gap Designs pack). If it is not agreed under the SOW, is the no-development fallback acceptable?",
     "G10 – address validation with SAP DQM (option B confirmed; SAP standard integration, indicative 5–7 person-days): please confirm the business rules in the G10 FDD (Gap Designs pack) and the expected number of address checks per month for the DQM licence."),
    ("Describe the USPS address process (frequency, exceptions, manual corrections, tables maintained).",
     "Describe today's address process in CRM (postal file loads, exceptions, manual corrections, tables maintained), so that it can be retired when SAP DQM goes live."),
    ("USPS address validation and postal reference data – USPS loads into zcrm_* tables; address check reports; CRM UI address validation. Status: Required (option A) / optional (options B, C). Effort 3–5 (A) / 5–7 (B) / 1–2 (C) days.",
     "Address validation with SAP DQM (G10) – configuration of SAP's standard integration package (no custom code); replaces the CRM postal-file loads into zcrm_* tables, "
     "the address check reports and the CRM UI address validation. Status: Required (option B confirmed). Effort 5–7 days."),
    (" Effort 5–7 days. Replaces G10.", " Effort 5–7 days."),
    ("As the solution team, we need USPS address validation and postal reference data (G10) so that addresses are validated against USPS postal reference data.",
     "As the solution team, we need SAP DQM connected through SAP's standard integration (G10 option B) so that addresses are checked while the agent works."),
    ("Given a new mailing address, when it is saved on the account, then S/4 validates it against the USPS postal reference data and rejects an invalid ZIP+4.",
     "Given a new mailing address on an account or individual customer, when the agent selects Validate Address, then SAP DQM returns a corrected address and the US state is filled through the value mapping."),
    ("Given an address entered, when I save, then the standardised USPS address is proposed.",
     "Given an address entered on an account or individual customer, when I select Validate Address, then the corrected address from SAP DQM is proposed; "
     "when I select a suggestion while typing, it replaces the typed address; in move-in step 3, the validation screen opens when I select Next."),
    ("Given an invalid address, when I save, then the save is rejected with a message.",
     "Given an address DQM cannot confirm, when I save, then I correct it or record a reason [rule to agree]."),
    ("Integration Suite calls the USPS address validation service and returns a standardised address (ZIP+4, delivery point validation, standard abbreviations).",
     "When the CSR selects Validate Address or a suggestion (or Next in move-in step 3), SAP's standard flow 'Cleanse Address in SAP DQM' in Cloud Integration "
     "sends the address to SAP DQM and returns the checked, corrected address. The value mapping fills the US state."),
    ("[Integration Suite; Real-time for SCv2 and SEW; batch re-validation for migrated addresses.]",
     "[Integration Suite; real time for addresses entered in SCv2; SEW and migrated addresses are not checked by DQM – rule to agree.]"),
    ("Mailing addresses entered in SCv2 or SEW are validated by the USPS service; overrides need a reason code.",
     "Mailing addresses entered in SCv2 are validated by SAP DQM. If DQM does not know an address (for example new construction), the CSR follows the agreed "
     "exception rule, for example saving it with a reason [rule to agree; to test]. Addresses from SEW and the migration are not checked by DQM [rule to agree]."),
    ("CSR accepts the suggestion or overrides with a reason (for example new construction not yet in USPS",
     "CSR accepts the corrected address or, if DQM does not know the address, follows the agreed exception rule [to test] (for example new construction not yet known to DQM"),
    ("CSR overrides with reason; weekly back-office review and correction.",
     "CSR follows the agreed exception rule [to test]; weekly back-office review and correction."),
    ("Preventive – All mailing addresses validated in real time so bills reach the right customer; overrides reported weekly.",
     "Preventive – Mailing addresses entered in SCv2 are checked by SAP DQM when the agent selects Validate Address or a suggestion (move-in: on Next), "
     "so bills reach the right customer; whether an unchecked address can be saved is to be tested; exceptions reported weekly. "
     "Addresses from SEW and the migration follow the agreed rule [rule to agree]."),
    ("Building G10 closes the gaps in this BPD with clean-core extensions, so the business features work end to end.",
     "Setting up G10 (SAP's standard integration with SAP DQM) completes the address check in this BPD, so the business features work end to end."),
    ("USPS validation by G10 option A (S/4 regional structure) (G10)", "Address validation by SAP DQM, G10 option B, confirmed (G10)"),
    ("new construction not yet in USPS", "new construction not yet known to DQM"),
    ("24 custom programs maintain USPS city / street / postal-code data and correct address inconsistencies (#176–#205)",
     "24 custom CRM programs load postal city / street / ZIP data and correct address inconsistencies (#176–#205); the postal-file loads are no longer "
     "needed with SAP DQM, and the other programs are replaced by S/4 standard or reviewed in fit-to-standard"),
    ("Address maintenance and USPS validation", "Address maintenance and DQM address validation"),
    ("address research with USPS validation (G10)", "address research with DQM validation (G10)"),
    ("validated by the USPS service (process 3.2)", "validated by SAP DQM (process 3.2)"),
    ("BP replication and USPS validation for residential customers", "BP replication and SAP DQM address validation"),
    ("% of address changes USPS-validated at entry", "% of address changes validated by SAP DQM at entry"),
    ("Addresses are USPS-validated at entry", "Addresses are validated by SAP DQM at entry"),
    ("Addresses USPS-validated at entry", "Addresses validated by SAP DQM at entry"),
    ("USPS-validated addresses", "addresses validated by SAP DQM"),
    ("validated against USPS so that", "validated by SAP DQM so that"),
    ("Addresses saved without USPS match", "Addresses saved without a DQM match"),
    ("Address not found in USPS", "Address not found by DQM"),
    ("USPS returns a bill or letter as undeliverable", "The postal service returns a bill or letter as undeliverable"),
    ("USPS validation iFlow", "SAP DQM integration package (standard)"),
    ("USPS address validation", "SAP DQM address validation"),
    ("IT (USPS tool owner)", "IT (SAP BTP and DQM owner)"),
    ("BP address; S/4 regional structure", "BP address; SAP DQM address validation (G10 option B)"),
]
CATALOGUE = [
    ("Address checked against USPS (G10) and posted to S/4", "Address checked by SAP DQM (G10 option B) and posted to S/4"),
    ("S/4 regional structure with USPS data (G10 option A)", "address validation with SAP DQM through SAP's standard integration (G10 option B, confirmed)"),
    ("Address entry: type-ahead only with SAP Data Quality Management (G10 option B)", "Address entry: type-ahead and Validate Address with SAP Data Quality Management (G10 option B, confirmed)"),
    ("G10 option (IN-09).", "address exception rule and DQM licence (G10 option B confirmed)."),
    ("Address type-ahead with SAP Data Quality Management", "Address type-ahead and Validate Address with SAP Data Quality Management"),
    ("Option (G10 option B)", "In scope (G10 option B, confirmed; DQM licence)"),
]
# text that must stay (history and today's CRM objects)
KEEP = ("G10 (USPS address check) updated to its design v1.2", "United States Postal Service (USPS)", "Create City using USPS file")


def paragraphs(doc):
    def cells(tables):
        for t in tables:
            for r in t.rows:
                for c in r.cells:
                    yield from c.paragraphs
                    yield from cells(c.tables)
    yield from doc.paragraphs
    yield from cells(doc.tables)
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            yield from part.paragraphs
            yield from cells(part.tables)


def set_text(p, text):
    if not p.runs:
        p.add_run(text); return
    p.runs[0].text = text
    for r in p.runs[1:]:
        r.text = ""


def replace_doc(doc, rules, counts):
    for p in paragraphs(doc):
        t = p.text
        if not t:
            continue
        n = t
        for a, b in rules:
            if a in n:
                counts[a] = counts.get(a, 0) + n.count(a); n = n.replace(a, b)
        if n != t:
            set_text(p, n)


def cell_by_first(table, first):
    return next((r for r in table.rows if r.cells[0].text.strip() == first), None)


def leftover(doc):
    return sorted({p.text for p in paragraphs(doc) if "USPS" in p.text and not any(k in p.text for k in KEEP)})


report = []


def save(doc, path, counts, rules):
    unused = [a[:70] for a, _ in rules if a not in counts]
    doc.save(path)
    report.append((os.path.basename(path), sum(counts.values()), leftover(doc), unused))


# ---------------------------------------------------------------- BPD 01 v0.3 -> v0.4
src = os.path.join(BD, "BPD 01 Customer and Account Master Data v0.3.docx")
d = docx.Document(src); c = {}
replace_doc(d, COMMON + [("BPD 01 Customer and Account Master Data v0.3", "BPD 01 Customer and Account Master Data v0.4")], c)
replace_doc(d, [("Version 0.3", "Version 0.4")], c)
for t in d.tables:  # G10 is now an SAP standard interface, not an enhancement
    for rw in t.rows:
        if rw.cells[0].text.strip() == "E" and rw.cells[1].text.startswith("Address validation with SAP DQM (G10)"):
            set_text(rw.cells[0].paragraphs[0], "I"); c["G10 type"] = 1
assert "G10 type" in c
r = cell_by_first(d.tables[0], "Version Saved"); set_text(r.cells[1].paragraphs[0], DAY)
vt = next(t for t in d.tables if [x.text for x in t.rows[0].cells][:2] == ["Version", "Description of Change"])
ph = next(r for r in vt.rows if r.cells[0].text.strip() == "0.4")
nxt = copy.deepcopy(ph._tr); ph._tr.addnext(nxt)
for cell, v in zip(ph.cells, ("0.4", CHANGE, DAY, "Nammiai")):
    set_text(cell.paragraphs[0], v)
new_row = next(r for r in vt.rows if r._tr is nxt); set_text(new_row.cells[0].paragraphs[0], "0.5")
save(d, os.path.join(BD, "BPD 01 Customer and Account Master Data v0.4.docx"), c, COMMON)

# ---------------------------------------------------------------- BPD Catalogue v2.0 -> v2.1
d = docx.Document(os.path.join(LD, "NNWW_SCv2_BPD_Catalogue_v2.0.docx")); c = {}
replace_doc(d, CATALOGUE + [("NNWW SCv2 BPD Catalogue v2.0 – final for approval", "NNWW SCv2 BPD Catalogue v2.1 – final for approval"),
                            ("v2.0  |  17 December 2026", "v2.1  |  17 December 2026")], c)
t0 = d.tables[0]; row = cell_by_first(t0, "Change in v2.0")
nr = copy.deepcopy(row._tr); row._tr.addprevious(nr)
nrow = next(r for r in t0.rows if r._tr is nr)
set_text(nrow.cells[0].paragraphs[0], "Change in v2.1"); set_text(nrow.cells[1].paragraphs[0], CHANGE)
save(d, os.path.join(LD, "NNWW_SCv2_BPD_Catalogue_v2.1.docx"), c, CATALOGUE)

# ---------------------------------------------------------------- Workshop Pack v1.6 -> v1.7 with Questionnaires v1.6 and Backlog v1.4
d = docx.Document(os.path.join(SC, "NNWW_SCv2_BPD_Workshop_Pack_v1.6.docx")); c = {}
replace_doc(d, COMMON + [
    ("NNWW SCv2 BPD Workshop Pack v1.6", "NNWW SCv2 BPD Workshop Pack v1.7"), ("v1.6  |  17 December 2026", "v1.7  |  17 December 2026"),
    ("NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.5.xlsx", "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.6.xlsx"),
    ("NNWW_SCv2_SAFe_Backlog_v1.3.xlsx", "NNWW_SCv2_SAFe_Backlog_v1.4.xlsx"), ("BPD Catalogue v2.0 (9 BPDs", "BPD Catalogue v2.1 (9 BPDs")], c)
# process 3.2 is now Fit – configuration: its fit cell and the BPD-01 / Total counts
for t in d.tables:
    for r in t.rows:
        cs = r.cells
        if cs[0].text.strip() == "3.2" and "DQM" in cs[1].text and cs[4].text == "Gap – NNWW extension":
            set_text(cs[4].paragraphs[0], "Fit – configuration")
            set_text(cs[5].paragraphs[0], "G10 (option B, SAP standard DQM integration)"); c["fit 3.2"] = 1
            for cell in cs[4:6]:  # gap highlight (bold, green tint) removed, as on the other Fit rows
                for run in cell.paragraphs[0].runs:
                    run.bold = None
                for shd in cell._tc.xpath("./w:tcPr/w:shd"):
                    shd.getparent().remove(shd)
        elif cs[0].text.strip() == "BPD-01" and [x.text for x in cs[2:5]] == ["8", "7", "1"]:
            set_text(cs[3].paragraphs[0], "8"); set_text(cs[4].paragraphs[0], "0"); c["count BPD-01"] = 1
        elif cs[0].text.strip() == "Total" and [x.text for x in cs[2:5]] == ["59", "51", "8"]:
            set_text(cs[3].paragraphs[0], "52"); set_text(cs[4].paragraphs[0], "7"); c["count Total"] = 1
assert {"fit 3.2", "count BPD-01", "count Total"} <= set(c), c
t0 = d.tables[0]; row = cell_by_first(t0, "Change in v1.6")
nr = copy.deepcopy(row._tr); row._tr.addprevious(nr)
nrow = next(r for r in t0.rows if r._tr is nr)
set_text(nrow.cells[0].paragraphs[0], "Change in v1.7"); set_text(nrow.cells[1].paragraphs[0], CHANGE + " Companion files: Questionnaires v1.6, SAFe Backlog v1.4.")
save(d, os.path.join(SC, "NNWW_SCv2_BPD_Workshop_Pack_v1.7.docx"), c, COMMON)

for old, new in (("NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.5.xlsx", "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.6.xlsx"),
                 ("NNWW_SCv2_SAFe_Backlog_v1.3.xlsx", "NNWW_SCv2_SAFe_Backlog_v1.4.xlsx")):
    wb = openpyxl.load_workbook(os.path.join(SC, old)); c = {}; left = []
    for ws in wb:
        for rw in ws.iter_rows():
            for cell in rw:
                if isinstance(cell.value, str):
                    v = cell.value
                    for a, b in COMMON + [("Workshop Pack v1.6", "Workshop Pack v1.7"), ("BPD Catalogue v2.0", "BPD Catalogue v2.1")]:
                        if a in v:
                            c[a] = c.get(a, 0) + 1; v = v.replace(a, b)
                    if v != cell.value:
                        cell.value = v
                    if "USPS" in v and not any(k in v for k in KEEP):
                        left.append(f"{ws.title}!{cell.coordinate}")
    wb.save(os.path.join(SC, new)); report.append((new, sum(c.values()), left, []))

for name, n, left, unused in report:
    print(f"{name}: {n} replacements | USPS left: {left or 'none'} | rules not used: {len(unused)}")
bad = [x for x in report if x[2]]
sys.exit(1 if bad else 0)
