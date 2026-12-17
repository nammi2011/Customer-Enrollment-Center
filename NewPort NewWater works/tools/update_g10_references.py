# -*- coding: utf-8 -*-
"""Bring the documents that quote G10 to the facts of the G10 design v1.2 (16 December 2026).

Each document is copied to its next version and only the outdated G10 text, the version labels and the change
history are changed. The decks are changed in place (their folder carries the version).
Usage: python tools/update_g10_references.py [--check]   (--check writes nothing)
"""
import copy, glob, os, re, sys, zipfile
from docx import Document
import nnww_client_alias as CA

ROOT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design")
SC = os.path.join(ROOT, "Service Cloud"); LD = os.path.join(SC, "Latest Docs")
DAY, OLD = "16 December 2026", "11 December 2026"
CHECK = "--check" in sys.argv

IF_B = "option B: SAP standard integration with SAP Data Quality Management; option C: HERE Maps, no integration"
FACTS = [
    ("3–5 (A) / 8–12 (B)", "3–5 (A) / 5–7 (B) / 1–2 (C)"),
    ("Option A 3–5, option B 8–12 person-days. Open: DQM licence decision", "Option A 3–5, option B 5–7, option C 1–2 person-days. Open: choice of the option (IN-09), DQM licence"),
    ("Required (option A) / optional (option B)", "Required (option A) / optional (options B, C)"),
    ("S/4HANA regional structure (A) or SAP Data Quality Management (B)", "S/4HANA regional structure (A), SAP Data Quality Management (B) or HERE Maps (C)"),
    ("S/4HANA regional structure (A) or SAP Data Quality Managemen<", "S/4HANA regional structure (A), SAP DQM (B) or HERE Maps (C)<"),
    ("S/4HANA regional structure or SAP Data Quality Management (BTP)", "S/4HANA regional structure (A), SAP Data Quality Management on BTP (B) or HERE Maps (C)"),
    ("Postal reference data in the S/4HANA regional structure (A) or DQM (B)", "Postal reference data in the S/4HANA regional structure (A); address check with DQM (B) or HERE Maps (C)"),
    ("option B (DQM) is a licence not on the Bill of Materials and a Track 3 integration needing agreement",
     "option B (DQM) is an SAP standard integration; its licence is not on the Bill of Materials and it needs agreement (Track 3); option C (HERE Maps) is configuration"),
    ("Option A: S/4HANA data task; option B: SAP Data Quality Management", "Option A: S/4HANA data task; " + IF_B),
    ("(G10 option A; DQM option B needs a licence)", "(G10 option A). Optional check while the agent works: SAP Data Quality Management (option B, needs a licence) or HERE Maps (option C)"),
    ("Utility_Client_SCv2_G10_FDD_TDD_v1.1", "Utility_Client_SCv2_G10_FDD_TDD_v1.2"),
    ("Address check: BPD-01 process 3.2 describes a live USPS call with suggestions (option B); the decision on file is option A (postal data in S/4HANA, no suggestions).",
     "Address check: choose the option. The decision on file is option A (postal data in S/4HANA, no suggestions); BPD-01 process 3.2 describes a live check with suggestions (option B). "
     "Option B is now an SAP standard integration with DQM, and option C (HERE Maps) is new. See the G10 design v1.2."),
    ("Agree who corrects it and how the agent is told.", "Agree who corrects it and how the agent is told. Options B and C reduce these cases for addresses typed by agents."),
    ("Address entry: SCv2 has no address type-ahead;", "Address entry: SCv2 has address type-ahead only with SAP Data Quality Management (DQM);"),
    ("'Validate Address' needs SAP Data Quality Management (not on the latest BoM)", "'Validate Address' works with HERE Maps, or with DQM (not on the latest BoM)"),
    ("address lines hidden; Validate Address if DQM is licensed. Later release: type-ahead extension on BTP",
     "Address Line 1–4 not used but kept visible (SAP does not support hiding standard address fields, SAP Note 3730680); Validate Address with HERE Maps, or with DQM if licensed (G10). "
     "Later release: type-ahead with DQM, or an extension on BTP"),
    ("SCv2 / S/4 → service", "Option A: USPS → S/4; option B: SCv2 → DQM"),
    ("iFlow to address service", "A: monthly load into S/4; B: SAP standard iFlow"),
    ("Validation provider and licence", "Which address check: S/4HANA postal data (A), SAP DQM with licence (B) or HERE Maps (C)"),
    ("SCv2 external-hook timeout confirmed", "What the agent does when DQM is not available or does not know the address (option B)"),
    ("FS G10 v0.1 / TDD G10 v1.0 draft", "G10 FDD / TDD v1.2; DQM setup guide v1.0"),
    ("USPS validation service in Integration Suite", "USPS check in S/4HANA (G10 option A), optional DQM or HERE Maps"),
]
DECK = [  # design walkthrough of G10 and design review DW1
    ("G10 FDD / TDD v1.1 (Gap Designs pack)", "G10 FDD / TDD v1.2 (Gap Designs pack); DQM setup guide v1.0"),
    ("Cloud Integration + address service", "A: S/4HANA postal data · B: SAP standard integration with DQM · C: HERE Maps"),
    ("Synchronous validation service in Cloud Integration wrapping the external address-validation provider; called from SCv2 (external hook on address save) and from S/4 "
     "(Business Address Services external address check) so both systems apply the same USPS standardisation.",
     "Option A (decision on file): USPS files are loaded into S/4HANA, which checks the address after replication. Option B: SAP’s standard integration checks the address with SAP DQM while the agent works. "
     "Option C: HERE Maps checks it in Service Cloud V2 without an integration."),
    ("One validation iFlow with a canonical format for both SCv2 and S/4", "Proposal: keep option A as the base"),
    ("Same result wherever the address is entered; provider can be switched", "B and C do not check addresses from the portal, interfaces or the migration"),
    ("Fail-open: on timeout the address is saved with 'unvalidated' flag", "To decide: add option C or B for the agent screen"),
    ("Service outage must not block customer service", "C needs no DQM licence; B adds suggestions and the check in move-in"),
    ("Only the address is sent – no names or IDs", "To agree: exception rule for correct addresses that the service does not know"),
    ("Data minimisation", "New construction must not block customer service"),
    ("Standardised address returned and saved", "Accepted; same address in SvC and S/4HANA"),
    ("Corrected address<", "Wrong ZIP code or street (option B)<"),
    ("Rejected with message", "A: rejected in S/4HANA, visible in monitoring. B: message on screen"),
    ("Service down", "DQM not available (option B)"),
    ("Warning; saved as unvalidated", "To test: can the agent still save?"),
    ("Option B: S/4HANA / Integration Suite → SAP Data Quality Management address cleansing on BTP",
     "Option B: Service Cloud V2 → Integration Suite (SAP standard package) → SAP DQM on BTP. Option C: HERE Maps in Service Cloud V2"),
    ("DQM configuration (option B)", "Integration package (option B)"),
    ("Address cleanse profile", "SAP standard package for DQM"),
    ("Could (option B only)", "Could (option B)"),
    # process 3.2: the flow shows option B; option A checks after the replication
    ("2. S/4 checks USPS postal data (G10)", "2. Option B: SAP DQM checks the address"),
    ("2. USPS validation service (G10)", "2. Option B: SAP DQM checks the address"),
    ("3. Standardised address confirmed", "3. Option B: confirms the proposal"),
    ("4. Address replicated to BP / premise", "4. Replicated; option A: S/4 checks USPS data"),
    (">Standardised address confirmed<", ">Option B: confirms the proposal<"), (">Address replicated to BP / premise<", ">Replicated; option A: S/4 checks USPS data<"),
    # DW1 slide 11: keep the intro on two lines
    ("Option A is an S/4HANA data task; option B (DQM) is an SAP standard integration; its licence is not on the Bill of Materials and it needs agreement (Track 3); option C (HERE Maps) is configuration",
     "A: data task; B: SAP standard integration, licence not on the BoM, needs agreement; C: configuration"),
]
CHANGE = ("G10 (USPS address check) updated to its design v1.2: option B uses SAP's standard integration with SAP Data Quality Management (5–7 instead of 8–12 person-days), "
          "option C (HERE Maps) added. The decision on file stays option A until IN-09 is decided.")
CHANGE_13 = CHANGE + " Address-entry risk corrected: standard address fields stay visible."


def v(name, old, new, folder=LD, extra=(), change=CHANGE, date=OLD):
    """One document: file name with {v}, old and new version, extra replacements, change text."""
    return dict(src=os.path.join(folder, name.format(v=old)), dst=os.path.join(folder, name.format(v=new)), old=old, new=new, extra=list(extra), change=change, date=date)


REG = [("Development Register v1.0", "Development Register v1.1")]
DOCS = [
    v("NNWW_SCv2_Development_Register_v{v}.docx", "1.0", "1.1", extra=REG + [
        ("Development Build Tracker v1.2 (xlsx); Gap Designs FDD-TDD pack and Index v1.2; Integration Design v1.0; Solution Design v1.2 §6; BPD Catalogue v1.5 §10.2",
         "Development Build Tracker v1.3 (xlsx); Gap Designs FDD-TDD pack and Index v1.3; Integration Design v1.1; Solution Design v1.4 §6; BPD Catalogue v1.6 §10.2"),
        ("This register and Development Build Tracker v1.2", "This register and Development Build Tracker v1.3"), ("Gap Designs Objects v1.2", "Gap Designs Objects v1.3")]),
    v("NNWW_SCv2_Development_Build_Tracker_v{v}.xlsx", "1.2", "1.3", extra=[("This register and Development Build Tracker v1.2", "This register and Development Build Tracker v1.3"), ("Gap Designs Objects v1.2", "Gap Designs Objects v1.3")]),
    v("NNWW_SCv2_Integration_Design_v{v}.docx", "1.0", "1.1", extra=[("v1.0 – 11 December 2026 – draft for review", f"v1.1 – {DAY} – draft for review"),
        ("Gap Designs FDD / TDD v1.1, CDD 08 Integration v0.2, Integration Register v1.0", "Gap Designs FDD / TDD v1.1 (G10: v1.2), CDD 08 Integration v0.3, Integration Register v1.1")]),
    v("NNWW_SCv2_Integration_Register_v{v}.xlsx", "1.0", "1.1"),
    v("NNWW_SCv2_Solution_Design_Processes_Developments_Integration_v{v}.docx", "1.3", "1.4", date="15 December 2026", change=CHANGE_13,
      extra=[("v1.3 – 15 December 2026 – draft for fit-to-standard workshops", f"v1.4 – {DAY} – draft for fit-to-standard workshops")]),
    v("Utility_Client_SCv2_Solution_Document_v{v}.docx", "1.2", "1.3", change=CHANGE_13, extra=[("SCv2 Solution Document v1.2, 11 December 2026", f"SCv2 Solution Document v1.3, {DAY}"),
        ("SCv2 Solution Design v1.2; Configuration Guide v1.4; Development Register v1.0", "SCv2 Solution Design v1.4; Configuration Guide v1.4; Development Register v1.1")]),
    v("Utility_Client_SCv2_CRM_Developments_Inventory_and_Disposition_v{v}.docx", "2.2", "2.3", date="15 December 2026"),
    v("Utility_Client_SCv2_CRM_Developments_Inventory_and_Disposition_v{v}.xlsx", "2.2", "2.3"),
    v("NNWW_SCv2_BPD_Catalogue_v{v}.docx", "1.5", "1.6", extra=[("NNWW SCv2 BPD Catalogue v1.5 – proposal", "NNWW SCv2 BPD Catalogue v1.6 – proposal"), ("SCv2 Development Register v1.0", "SCv2 Development Register v1.1")]),
    v("NNWW_SCv2_BPD_Workshop_Pack_v{v}.docx", "1.3", "1.4", SC, [("BPD Workshop Pack v1.3 – for", "BPD Workshop Pack v1.4 – for")]),
    v("NNWW_SCv2_Business_Questionnaire_Pack_v{v}.docx", "1.3", "1.4"),
    v("NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v{v}.xlsx", "1.2", "1.3", SC, [("Pre-Workshop Questionnaires v1.2", "Pre-Workshop Questionnaires v1.3")]),
    v("NNWW_SCv2_Workshop_Plan_v{v}.xlsx", "1.3", "1.4"),
    v("NNWW_SCv2_Workshop_Plan_by_Sprint_v{v}.docx", "1.3", "1.4"),
    v("BPD 01 Customer and Account Master Data v{v}.docx", "0.2", "0.3", os.path.join(SC, "BPD Drafts"),
      [(">Version 0.1<", ">Version 0.3<"), ("BPD 01 Customer and Account Master Data v0.2", "BPD 01 Customer and Account Master Data v0.3"), (">0.3<", ">0.4<"), ("reflected in version 0.2 of this BPD", "reflected in the next version of this BPD"),
       ("or HERE Maps (option C). Fit to standard", "or HERE Maps (option C). The live check with suggestions in the steps of process 3.2 needs option B; option B does not check addresses from the SEW portal or the migration "
        "(open point IN-09). Fit to standard")]),
    v("CDD 08 Integration v{v}.docx", "0.2", "0.3", os.path.join(SC, "CDD Drafts"), [("Version 0.1", "Version 0.3"), ("CDD 08 Integration v0.2", "CDD 08 Integration v0.3")]),
    v("NNWW_SCv2_Test_Cases_v{v}.xlsx", "1.2", "1.3"),
    v("Utility_Client_Application_Architecture_AS-IS_TO-BE_v{v}.docx", "1.3", "1.4", os.path.join(ROOT, "Application Architecture"), change=CHANGE_13, date="15 December 2026",
      extra=[("Utility Client  |  v1.3  |  15 December 2026", f"Utility Client  |  v1.4  |  {DAY}"), ("Application Architecture v1.3", "Application Architecture v1.4")]),
    v("Service Cloud V2 System Settings - Configuration Reference v{v}.docx", "1.20", "1.21", SC, [
        ("Version 1.20 · 2026-11-18", "Version 1.21 · 2026-12-16"), ("Configuration Reference v1.20", "Configuration Reference v1.21"),
        ("SAP Service Cloud V2 calls SAP DQM directly, cloud to cloud. The call does not go through SAP S/4HANA or SAP Integration Suite (CPI).",
         "v1.21 correction: SAP Service Cloud V2 calls SAP DQM through SAP Integration Suite (Cloud Integration), with SAP's standard package 'SAP Sales Cloud and SAP Service Cloud Version 2 Integration with SAP DQM'. "
         "The call does not go through SAP S/4HANA. Source: SAP integration guide of 27 October 2026. Detailed steps: NNWW SCv2 DQM Address Validation Setup Guide v1.0."),
        ("In SAP Service Cloud V2 create a communication system for the DQM host with OAuth 2.0 client credentials from the service key.",
         "Copy and deploy the SAP package in Cloud Integration; store the OAuth 2.0 client credentials of the DQM service key there. In SAP Service Cloud V2 create a communication system whose host name is the Cloud Integration runtime URL."),
        ("Verify in SAP integration PDF (KBA 3748654)", "SAP integration guide, 27 October 2026"),
        ("and assign the communication system.", "and assign the communication system. Run the region mapping once and assign the value mapping group 'Integration with SAP DQM'."),
        ("The Spatial Service in the tenant sends the address through the communication system defined for SAP DQM.", "The Spatial Service in the tenant sends the address through the communication system to the integration flow 'Cleanse Address in SAP DQM'."),
    ], change=None),
]
DECKS = [p for pat in ("WS Materials v1.4/*/WS-S02-04*.pptx", "WS Materials v1.4/*/WS-S04-04*.pptx", "WS Materials v1.4/*/WS-S06-03*.pptx", "WS Materials v1.4/*/WS-S06-05*.pptx", "WS Materials v1.4/*/WS-S07-05*.pptx", "Workshop Decks v1.1/*/PB1*.pptx", "Workshop Decks v1.1/*/FD1*.pptx", "Workshop Decks v1.1/*/DW1*.pptx",
                       "Workshop Decks v1.1/*/SO1*.pptx") for p in glob.glob(os.path.join(SC, pat))]


def long(p):
    p = os.path.abspath(p)
    return "\\\\?\\" + p if os.name == "nt" and not p.startswith("\\\\") else p


def enc(s, numeric):
    tail = s.endswith("<"); head = s.startswith(">")
    s = s.strip("<>").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    if numeric:
        s = "".join(c if ord(c) < 128 else f"&#{ord(c)};" for c in s)
    return (">" if head else "") + s + ("<" if tail else "")


def patch(src, dst, rules, required=()):
    count = {a: 0 for a, _ in rules}
    zi = zipfile.ZipFile(long(src)); parts = []
    for it in zi.infolist():
        data = zi.read(it.filename)
        if it.filename.endswith(".xml") and re.match(r"(word|ppt|xl)/", it.filename):
            x = x0 = data.decode("utf-8")
            for a, b in rules:
                for num in (False, True):
                    ea = enc(a, num)
                    if num and ea == enc(a, False):
                        continue
                    n = x.count(ea)
                    if n:
                        count[a] += n; x = x.replace(ea, enc(b, num))
            if x != x0:
                data = x.encode("utf-8")
        parts.append((it, data))
    zi.close()
    miss = [a for a in required if not count[a]]
    if not CHECK:
        tmp = long(dst) + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for it, data in parts:
                zo.writestr(it, data)
        os.replace(tmp, long(dst))
    return count, miss


def put(cell, text):
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.add_run(text)
    for q in cell.paragraphs[1:]:
        q._p.getparent().remove(q._p)


def history(d):
    """Add the new version to the change history. Returns the number of places."""
    doc, n = Document(d["dst"]), 0
    old, new = d["old"], d["new"]
    for t in doc.tables:
        first = [r.cells[0].text.strip() for r in t.rows]
        head = [c.text.strip() for c in t.rows[0].cells]
        if f"Change in v{old}" in first:
            i = first.index(f"Change in v{old}")
            others = [k for k, x in enumerate(first) if x.startswith("Change in v")]
            newest_first = others[0] == i and len(others) > 1 or len(others) == 1
            row = copy.deepcopy(t.rows[i]._tr)
            (t.rows[i]._tr.addprevious if newest_first else t.rows[i]._tr.addnext)(row)
            r = t.rows[i if newest_first else i + 1]
            put(r.cells[0], f"Change in v{new}"); put(r.cells[1], d["change"]); n += 1
        elif head[0] == "Version" and len(head) == 4 and any(x in (old, "v" + old) for x in first):
            i = next(k for k, x in enumerate(first) if x in (old, "v" + old))
            t.rows[i]._tr.addnext(copy.deepcopy(t.rows[i]._tr)); r = t.rows[i + 1]
            put(r.cells[0], ("v" if first[i][0] == "v" else "") + new)
            dc = head.index("Date"); tc = next(k for k, h in enumerate(head) if h in ("Description", "Change", "Description of Change"))
            put(r.cells[dc], DAY); put(r.cells[tc], d["change"]); n += 1
    for t in doc.tables:
        for r in t.rows:
            k = r.cells[0].text.strip()
            if k == "Version Saved":
                put(r.cells[1], DAY)
            elif k == "Change Details" and f"v{old}" in r.cells[1].text:
                put(r.cells[1], f"{r.cells[1].text}; {DAY}: v{new} – {d['change']}"); n += 1
    if not n:  # documents without a history: add a row after 'Basis' or 'Version / date', or a paragraph
        t = doc.tables[0]; first = [r.cells[0].text.strip() for r in t.rows]
        key = next((k for k in ("Version / date", "Basis") if k in first), None)
        if key:
            i = first.index(key)
            t.rows[i]._tr.addnext(copy.deepcopy(t.rows[i]._tr)); r = t.rows[i + 1]
            put(r.cells[0], f"Change in v{new}"); put(r.cells[1], d["change"]); n += 1
        else:
            for p in doc.paragraphs:
                if p.text.startswith(f"v{old} ("):
                    q = p.insert_paragraph_before(f"v{new} ({DAY}): {d['change']}", p.style); n += 1
                    q.paragraph_format.space_after = p.paragraph_format.space_after
                    break
            else:
                h = next(p for p in doc.paragraphs if p.style.name == "Heading 1")
                h.insert_paragraph_before(f"Change in v{new} ({DAY}): {d['change']}", "Normal"); n += 1
    doc.save(d["dst"])
    return n


if __name__ == "__main__":
    for d in DOCS:
        rules = FACTS + d["extra"] + [(f"v{d['old']}  |  {d['date']}", f"v{d['new']}  |  {DAY}")]
        c, miss = patch(d["src"], d["dst"], rules, [a for a, _ in d["extra"]])
        h = "-"
        if not CHECK and d["dst"].endswith(".docx") and d["change"]:
            h = history(d)
        if not CHECK and os.path.basename(d["dst"]).startswith("Utility_Client") and d["dst"].endswith(".docx"):
            h = f"{h}, client name left: {CA.alias_docx(d['dst'])}"
        print(f"{os.path.basename(d['dst'])}: {sum(c[a] for a, _ in FACTS)} facts, history {h}" + (f"  MISSING {miss}" if miss else ""))
        for a, b in FACTS:
            if c[a]:
                print(f"      {c[a]} x {a[:90]}")
    for p in DECKS:
        c, _ = patch(p, p, FACTS + DECK)
        print(f"{os.path.basename(p)} (deck): {sum(c.values())} changes"); [print(f"      {n} x {a[:90]}") for a, n in c.items() if n]
