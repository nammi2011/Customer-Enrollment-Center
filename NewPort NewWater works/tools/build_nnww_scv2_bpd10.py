# -*- coding: utf-8 -*-
"""NNWW – BPD-10 New Services and Development Requests, draft v0.1 (new BPD, BPD Catalogue v2.2).

Why a separate BPD: the client's New Services SOP (Asset Sustainability / Linear Assets branch, June 2025) is a full
lifecycle with its own owner – request, fee sheet and payment, System Development Fee, new service installation order,
Cityworks closure, tap updates and release, demolition disconnects, hydrant field tests, sprinkler services and the
move-in hand-off. The catalogue rule is one BPD per approving owner; process 10.2 therefore moves from BPD-06.

Content: tools/enrich/BPD-10.json (written from the client documents and checked by an independent review).
Same Nammiai BPD template and section order as the other BPD drafts (build_nnww_scv2_bpd_drafts.py helpers).
Output: Solution Design/Service Cloud/BPD Drafts/BPD 10 New Services and Development Requests v0.1.docx
Usage: python tools/build_nnww_scv2_bpd10.py
"""
import os, sys, json

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
_src = open(os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py"), encoding="utf-8").read()
G = {"__file__": os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py"), "__name__": "bpd_drafts_bpd10"}
exec(compile(_src[:_src.index("files = []")], "build_nnww_scv2_bpd_drafts", "exec"), G)
Draft, set_cell, replace_in_par, SEC, OUTDIR = G["Draft"], G["set_cell"], G["replace_in_par"], G["SEC"], G["OUTDIR"]

BID, TITLE, VER, DATE = "BPD-10", "New Services and Development Requests", "v0.1", "18 December 2026"
C = json.load(open(os.path.join(HERE, "enrich", "BPD-10.json"), encoding="utf-8"))
PROCS = C["processes"]


def main():
    dr = Draft()
    doc = dr.doc
    cover = {"[Insert Client Name]": "Newport News Waterworks", "[Insert Project Description]": "SAP S/4HANA Utilities and SAP Service Cloud V2 Implementation",
             "[Insert Project Code Name (if applicable)]": "CRM 7.0 Replacement – RFP #26-2778-1108",
             "[BPML Process ID]  –  [Business Process Name]": f"{BID}  –  {TITLE}", "[Functional Area, e.g. Billing]": "New Services – SAP Service Cloud V2 and S/4HANA Utilities"}
    for par in doc.paragraphs[:12]:
        for k, v in cover.items():
            replace_in_par(par, k, v)
    fname = f"BPD 10 {TITLE} {VER}"
    for r, v in zip(doc.tables[0].rows, [fname, DATE, DATE, "Nammiai Solution Team [author name]"]):
        set_cell(r.cells[1], v)
    for par in doc.sections[0].header.paragraphs:
        replace_in_par(par, "[Insert Document Title]", f"{BID} {TITLE}")
    doc.core_properties.title = f"BPD {BID} {TITLE}"
    doc.core_properties.author = "Nammiai"

    # 1 overview
    dr.h("Business Process Overview", 1)
    for t in C["overview"]:
        dr.p(t)
    dr.p("All of the utility specific functions of S/4HANA (S/4), in concert with the Control Center component of Service Cloud V2, are collectively referred to in this document as the SAP Customer Relationship and Billing solution, or simply CRB.")
    dr.p("New BPD in the BPD Catalogue v2.2: process 10.2 'New service and construction intake' moves here from BPD-06 Metering, AMI and Field "
         "Service Orders; the variants 10.2.1 to 10.2.9 follow the sections of the New Services SOP (June 2025).", italic=True)
    dr.h("Current Pain Points for NNWW", 2)
    for t in C["pain_points"]:
        dr.bullet(t)
    dr.h("Key Process Steps Covered", 2)
    dr.p("The processes covered here will be detailed in the process flow section below.")
    for p in PROCS:
        dr.bullet(f"{p['id']} {p['name']}" + (f" (SOP section {p['sop_section']})" if p["sop_section"] and p["sop_section"] not in ("—", "-") else ""))
    dr.h("Associated SAP Model Processes", 3)
    dr.p("NNWW does not use the SAP Model Company; the SAP standard SCv2 / S/4 objects each process is associated with are listed instead.")
    dr.table("code", [(p["id"], p["sap_object"]) for p in PROCS], header=["Process", "SAP standard object / process"])
    dr.h(f"Benefits of {TITLE}", 2)
    for t in C["benefits"]:
        dr.bullet(t)
    dr.h("Responsible Parties", 2)
    dr.table("resp", [("NNWW Business Process Owner", f"[Name] – {C['owner']}"), ("NNWW Lead", f"[Name] – co-approver: {C['coowner']}"),
                      ("Nammiai Functional Lead", "[Name]"), ("Subject Matter Experts", "[NNWW and Nammiai SMEs]"), ("Key User Group", ", ".join(C["key_users"]))])
    dr.h("Document Control", 2)
    dr.table("ctrl", [("0.1", "Draft for NNWW review – new BPD from the client New Services SOP (June 2025) and the NSI and demolition process flows; "
                              "process 10.2 moved from BPD-06 (BPD Catalogue v2.2, Client Process Validation v1.0)", DATE, "Nammiai"),
                      ("0.2", "[NNWW review comments incorporated]", "[Date]", "[Author]"), ("1.0", "[Final – approved]", "[Date]", "[Author]")])
    dr.h("Terminology", 2)
    terms = [("NNWW", "Newport News Waterworks")] + [tuple(r) for r in G["term_proto_rows"] if r[0] in G["KEEP_TERMS"]] + \
            [t for t in G["TERMS_EXTRA"] if t[0] != "NNWW"] + [tuple(t[:2]) for t in C["terms"] if len(t) >= 2]
    seen, rows = set(), []
    for t in sorted(terms, key=lambda x: x[0]):
        if t[0] not in seen:
            seen.add(t[0]); rows.append(t)
    dr.table("term", rows)

    # 2 design
    dr.h("Business Process Design", 1)
    dr.h("Manage New Service and Development Requests", 2)
    dr.p("New Services receives requests from developers, builders, owners, engineers and the localities, charges the fees before work starts, "
         "creates the service order and closes it after the crew reports the installation. Customer Service starts billing with the move-in.")
    for p in PROCS:
        dr.h(f"{p['id']} {p['name']}", 3)
        dr.p(f"{p['description']} Fit to standard: {p['fit']}" + (f"; development {p['development']}." if p["development"] not in ("—", "", "-") else "."))
    dr.h("Case, order and fee design", 2)
    dr.table("code", [tuple(r[:2]) for r in C["case_and_order_design"]], header=["Item", "Design"])
    dr.h("Fees", 3)
    dr.table("frice", [tuple((r + ["", "", "", ""])[:4]) for r in C["fees"]], header=["Fee", "When charged", "How posted (S/4HANA FI-CA)", "Payment channel"])
    dr.h("Hand-offs to other BPDs", 2)
    dr.table("code", [tuple(r[:2]) for r in C["interfaces_to_other_bpds"]], header=["BPD", "Hand-off"])

    # 3 flows
    dr.h("Business Process Flows", 1)
    for i, p in enumerate(PROCS):
        dr.h(f"{p['id']} {p['name']}", 2)
        for s in C["stories"]:
            if f"({p['id']})" in s[0] or s[0].endswith(p["id"]):
                dr.p(f"{s[0]}: {s[1]}")
        dr.h("Process Flow Diagram", 3)
        dr.p("[Process flow diagram to be inserted after the fit-to-standard workshop; the Signavio model is in the matching BPD folder. "
             "The current-state flows are in the New Services SOP (June 2025).]", italic=True)
        dr.h("Process Flow Steps", 3)
        rows = []
        for s in p["steps"]:
            extra = "; ".join(x for x in (s.get("system", ""), s.get("notes", "")) if x)
            rows.append((str(s.get("no", "")), s.get("step", "") + (f"\n[{extra}]" if extra else ""), s.get("object", "") or "N/A", s.get("role", "")))
        dr.table("flow", rows)

    # 4 controls
    dr.h("Business Process Controls", 1)
    dr.p("As part of the implementation of this BPD at NNWW, certain internal and external business rules must be adhered to, as well as how the data entered or updated by this BPD will be managed.")
    dr.h("Business Rules", 2)
    for t in C["business_rules"]:
        dr.bullet(t)
    dr.h("Legal / Regulatory Requirements", 2)
    for t in C["legal"]:
        dr.bullet(t)
    dr.h("Audit Control Points", 2)
    dr.h("Completeness of the Data", 3)
    dr.bullet("The intake case cannot be completed without the signed fee sheet, the paid fee and the service order number")
    dr.h("Validity of the Data", 3)
    dr.bullet("Code lists and value mappings aligned with S/4; S/4 checks premise, installation and device location before the order is released")
    dr.h("Accuracy of the Data", 3)
    dr.bullet("S/4HANA remains the system of record for fees, technical master data and orders; Cityworks closure is reconciled with the S/4 order")
    dr.h("Restricted Access to the Data", 3)
    roles = [r for r in SEC["ROLES"] if r[0] not in ("Z_ADMIN", "Z_INTEGRATION_ADMIN")]
    dr.bullet("Access by SCv2 business role and organisational unit (Security, Roles and Identity Design): " + ", ".join(r[0] for r in roles))
    dr.h("Key Process Controls", 2)
    dr.table("code", [(c["control"], f"{c['type']} – {c['description']}") for c in C["controls"]], header=["Control", "Type and description"])
    dr.h("Reports and Monitoring", 2)
    dr.table("code", [(r["report"], f"{r['purpose']}\nFrequency: {r['frequency']} | Audience: {r['audience']}") for r in C["reports"]], header=["Report / monitor", "Purpose, frequency and audience"])
    dr.h("Master Data Considerations", 2)
    for t in C["data_notes"]:
        dr.bullet(t)

    # 5 impacts
    dr.h("Business Process Impacts", 1)
    dr.h("FRICE-W Inventory", 2)
    dr.p("All of the FRICE-W objects identified for this BPD are listed in the table below and represent the totality of all FRICE-W objects documented for NNWW at the time of sign-off of this BPD. Any FRICE-W object identified after final sign-off will be managed within NNWW's backlog tool and not within this document.")
    dr.table("frice", [tuple((r + ["", "", "", ""])[:4]) for r in C["frice"]] or [("—", "No FRICE-W objects", "—", "—")])
    dr.h("Exception Management Impacts", 2)
    dr.p("As part of normal processing for this BPD at NNWW, there will be occasions when processing cannot be completed as expected. When this occurs, a BPEM case or integration alert directs the activity to the appropriate team.")
    dr.table("exc", [(x["exception"], x["trigger"], x["handling"] + (f" (owner: {x['owner']})" if x.get("owner") else "")) for x in C["exceptions"]])
    dr.h("Existing NNWW SOPs Impacted", 2)
    dr.p("New Services SOP (Asset Sustainability / Linear Assets, June 2025), sections A to I, and the current-state flows 'NSI New Service Install "
         "Work Orders', 'NSI New Service Install Work Order Closure', 'Closing an NSI Work order' and 'Demolition Request'. The SOP is rewritten "
         "from this BPD after sign-off: the CRM steps become SCv2 case and S/4HANA steps; the Cityworks steps stay.")
    dr.h("Design Decisions / Assumptions", 2)
    dr.p("For the implementation of this BPD at NNWW, certain decisions or assumptions have been made. These take into consideration industry best practices, Nammiai's experience in implementing CRB, and regulatory requirements that NNWW is compelled to adhere to.")
    dr.table("dec", [tuple(r[:2]) for r in C["decisions"]] + [("Assumption", f"{C['owner']} approves this BPD; {C['coowner']} co-approves")])

    # appendices
    dr.h("Appendix A – Agile Backlog (SAFe 6)", 1)
    e = C["epic"]
    dr.table("code", [("Epic", f"EP-10 {TITLE}"), ("Hypothesis", e["hypothesis"]), ("Business outcomes", e["outcomes"]), ("Leading indicators", e["leading"]),
                      ("MVP", e["mvp"]), ("NFRs", e["nfr"])], header=["Element", "Content"])
    dr.table("code", [tuple(r[:2]) for r in C["features"]], header=["Feature", "Name"])
    dr.table("code", [(s[0], f"{s[1]}\nAcceptance criteria:\n{s[2] if len(s) > 2 else ''}") for s in C["stories"]], header=["Story", "User / enabler story and acceptance criteria"])
    dr.p("New IDs for BPD-10; the SAFe Backlog and the Workshop Pack take them over in their next versions.", italic=True)
    dr.h("Appendix B – Open Questions for NNWW", 1)
    dr.table("code", [(f"10.{i:02d}", q) for i, q in enumerate(C["open_questions"], 1)], header=["Q", "Question"])

    n_ver = 0
    parts = [doc.element.body] + [hf._element for s in doc.sections for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer)]
    for part in parts:
        for t in part.iter(G["qn"]("w:t")):
            if t.text and "Version 0.1" in t.text:
                n_ver += 1
    st_el = doc.settings.element
    if st_el.find(G["qn"]("w:updateFields")) is None:
        uf = G["OxmlElement"]("w:updateFields")
        uf.set(G["qn"]("w:val"), "true")
        st_el.append(uf)
    path = os.path.join(OUTDIR, fname + ".docx")
    doc.save(path)
    print(path, "| processes", len(PROCS), "| stories", len(C["stories"]), "| questions", len(C["open_questions"]), "| version labels", n_ver)
    return path


if __name__ == "__main__":
    main()
