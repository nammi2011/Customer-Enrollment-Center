# -*- coding: utf-8 -*-
"""NNWW – BPD drafts after the BPD-09 split (BPD Catalogue v2.0).

Outputs (Solution Design\\Service Cloud\\BPD Drafts):
  BPD 03 Case Management and Complaints v0.3.docx
  BPD 09 Agent Desktop, Channels and Contact Center v0.3.docx
and tools\\enrich\\BPD-09.json (process steps etc. for BPD-09, also used by the Signavio models).

Re-uses build_nnww_scv2_bpd_drafts.py (template, data and helpers; it reproduces BPD 03 v0.2 exactly) and the split in
nnww_bpd09.py. Backlog IDs and questions come from SAFe Backlog v1.2 and Questionnaires v1.4 so that the drafts match the
Workshop Pack v1.5. The other BPD drafts are not changed.
Usage: python build_nnww_scv2_bpd_drafts_v03.py
"""
import os, re, sys, openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_bpd09 as B9

_src = open(os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py"), encoding="utf-8").read()
G = {"__file__": os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py"), "__name__": "bpd_drafts_v03"}
exec(compile(_src[:_src.index("files = []")], "build_nnww_scv2_bpd_drafts", "exec"), G)
_wp = open(os.path.join(HERE, "update_workshop_pack_v15.py"), encoding="utf-8").read()
WPV = {"__file__": os.path.join(HERE, "update_workshop_pack_v15.py"), "__name__": "wp15"}
exec(compile(_wp[:_wp.index("# ---------------------------------------------------------------- Word helpers")], "wp15", "exec"), WPV)

Draft, set_cell, replace_in_par = G["Draft"], G["set_cell"], G["replace_in_par"]
BL, A, EN, SOPR = G["BL"], G["A"], G["EN"], G["SOPR"]
PROC, BYID, SAP_OBJ, fit, DEV = dict(G["PROC"]), G["BYID"], dict(G["SAP_OBJ"]), G["fit"], G["DEV"]
PROC.update(B9.PROC_PROPOSALS)
SAP_OBJ.update(B9.SAP_OBJ_PROPOSALS)
SEC, OUTDIR, FIG = G["SEC"], G["OUTDIR"], G["FIG"]
DATE, VER = "17 December 2026", "v0.3"
SC = os.path.dirname(OUTDIR)
BACKLOG_XLSX = os.path.join(SC, "NNWW_SCv2_SAFe_Backlog_v1.2.xlsx")
QUES_XLSX = os.path.join(SC, "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.4.xlsx")
TMP = os.path.join(os.environ.get("TEMP", HERE), "nnww_bpd_v03")
os.makedirs(TMP, exist_ok=True)

print("enrich:", B9.write_enrich09())

# ---------------------------------------------------------------- backlog and questions (single source: v1.2 / v1.4 workbooks)
wb = openpyxl.load_workbook(BACKLOG_XLSX, read_only=True)
ws = wb["Backlog"]
H = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
ROWS = [dict(zip(H, r)) for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]
QWB = openpyxl.load_workbook(QUES_XLSX, read_only=True)


def backlog(bid):
    rows = [r for r in ROWS if r["BPD"] == bid]
    epic = next(r for r in rows if r["Issue Type"] == "Epic")
    feats = [r for r in rows if "Feature" in r["Issue Type"]]
    stories = [r for r in rows if "Story" in r["Issue Type"]]
    return epic, feats, stories


def questions(bid):
    ws_ = QWB[bid]
    return [(str(r[0]), r[3]) for r in ws_.iter_rows(min_row=2, values_only=True) if r[0] and r[3]]


def ac_text(v):
    return "\n".join(x.strip() for x in str(v or "").replace(" / Given", "\nGiven").split("\n") if x.strip())


# ---------------------------------------------------------------- CTI flow figure (same as the CTI setup guide)
def cti_figure():
    s = open(os.path.join(HERE, "build_nnww_scv2_cti_setup_guide.py"), encoding="utf-8").read()
    body = s[s.index("def figure():"):]
    body = body[:body.index("    return p") + len("    return p")]
    ns = {"os": os, "TMP": TMP}
    exec(body, ns)
    return ns["figure"]()


def contact_reasons():
    s = open(os.path.join(HERE, "build_nnww_contact_reporting_guide.py"), encoding="utf-8").read()
    return re.findall(r'\("(CR_[A-Z]+)", "([^"]+)", "([^"]+)", "[^"]*"\)', s)


# ---------------------------------------------------------------- BPD-specific content
OLD_DEC = dict((t, (d, w)) for t, d, w in A.BPD_DECISIONS["BPD-03"])
SPEC = {
    "BPD-03": dict(
        title=B9.TITLE3, file_title=B9.TITLE3, chapters=B9.CH3, owner="Customer Service", coowner="—", proposals=[],
        epic=WPV["EPIC3"], ws=WPV["WS3"],
        pain=[G["PAIN"]["BPD-03"][2],
              "Complaints, claims and compliments are not tracked with a controlled approval of the formal response; thank-you letters come from a custom program (#318) [to confirm with NNWW]",
              "Back-office exceptions found in ECC (BPEM) reach the front office by e-mail or report, not as tracked cases [to confirm with NNWW]"],
        legal=["Retention of cases, notes and attachments per City records policy [confirm Virginia Public Records Act schedule]"],
        exc=[G["EXC"]["BPD-03"][1]],
        rules=G["RULES"]["BPD-03"],
        decisions=[(t, d, w) for t, d, w in A.BPD_DECISIONS["BPD-03"] if t != "CTI"],
        fig=("fig_case_resolution.png", "Case lifecycle and resolution techniques"),
        doc_ctrl=[("0.1", "Draft for NNWW review – issued as BPD-03 Customer Interaction and Case Management (BPD Catalogue v1.4)", "26 September 2026", "Nammiai"),
                  ("0.2", "Aligned with Configuration Guide v1.4 and the development master list D1–D9, G10–G12 (BPD Catalogue v1.5, Solution Design v1.2)", "11 December 2026", "Nammiai"),
                  ("0.3", "BPD Catalogue v2.0: contact-center chapters CS-06, CS-19 and CS-21 moved to the new BPD-09; renamed Case Management and Complaints; "
                          "backlog IDs, workshops and questions as in Workshop Pack v1.5, SAFe Backlog v1.2 and Questionnaires v1.4; Configuration Guide v1.6", DATE, "Nammiai"),
                  ("0.4", "[NNWW review comments incorporated]", "[Date]", "[Author]"), ("1.0", "[Final – approved]", "[Date]", "[Author]")],
        terms=[]),
    "BPD-09": dict(
        title=B9.TITLE9, file_title="Agent Desktop, Channels and Contact Center", chapters=B9.CH9, owner="Customer Service", coowner="IT (telephony / Zoom)",
        proposals=["1.8", "1.9"], epic=WPV["EPIC9"], ws=WPV["WS9"],
        pain=[G["PAIN"]["BPD-03"][0], G["PAIN"]["BPD-03"][1], G["PAIN"]["BPD-03"][3],
              "Contacts are counted only where agents create interaction records by hand; walk-ins and calls outside CRM are not counted [to confirm with NNWW]",
              "There is no SMS or web-chat channel to the customer service center today [to confirm with NNWW]"],
        legal=["Retention of interactions and call-recording links per City records policy [confirm Virginia Public Records Act schedule]",
               "Call-recording consent message in the IVR; recordings stay in Zoom [confirm applicable Virginia requirements]",
               "Customer consent and opt-out for SMS (IN-17) [confirm]"],
        exc=[G["EXC"]["BPD-03"][0]],
        rules=["A case is created only when the request is not completed at first contact; the case model is designed in BPD-03",
               "Every contact creates an interaction with channel, direction and contact reason",
               "Alerts are shown when the customer is opened, before account details",
               "AI summaries and AI-drafted texts are reviewed by the agent before use"],
        decisions=[("Interactions vs cases",) + OLD_DEC["Interactions vs cases"],
                   ("CTI", "Zoom Contact Center in the Live Activity Center; delivered adapter first, D8 only if none; caller found by number on accept", "4.2.0, D8"),
                   ("Chat and messaging", "Chat through a provider in the Live Interaction Widget Settings (up to 5 providers)", "4.2.1"),
                   ("SMS", "Option A: agent session through the provider; SMS to case without an agent is proposal SC-I07 (IN-16)", "4.2.2, SC-I07"),
                   ("Walk-ins", "Lobby visits recorded as in-person interactions from the Interaction Log", "4.2.4"),
                   ("Automatic interaction", "SC-I08 only if the measured gap is 5 % or more (IN-18)", "4.2.5, SC-I08"),
                   ("Interactions", "Interactions created by the channels; contact reason at wrap-up [confirm mandatory]", "4.9, 4.10"),
                   ("Alerts", "External alerts A01–A08 from S/4 (G12) and internal alerts, with priority groups", "5.0.0J, 5.0.0JA, G12"),
                   ("Knowledge and AI", "Knowledge base with an external-use flag; Joule and AI summaries if licensed", "4.11"),
                   ("Supervision and analytics", "Agent Inbox, Customer Insights, standard analytics stories and contact reports R1–R6", "4.8.3, 4.8.4, 10.12.1")],
        fig=None,
        doc_ctrl=[("0.1", "Draft for NNWW review – content issued inside BPD-03 Customer Interaction and Case Management (BPD Catalogue v1.4)", "26 September 2026", "Nammiai"),
                  ("0.2", "Aligned with Configuration Guide v1.4 and the development master list (inside BPD-03 v0.2)", "11 December 2026", "Nammiai"),
                  ("0.3", "Issued as a separate BPD (BPD Catalogue v2.0): chapters CS-06, CS-19 and CS-21 from BPD-03, new CTI chapter with 10 business rules, "
                          "proposals 1.8 (SC-I07) and 1.9 (SC-I08); backlog, workshops and questions as in Workshop Pack v1.5, SAFe Backlog v1.2 and "
                          "Questionnaires v1.4; Configuration Guide v1.6; Agent Desktop front-office activities, how to restrict the search items and page layouts by role", DATE, "Nammiai"),
                  ("0.4", "[NNWW review comments incorporated]", "[Date]", "[Author]"), ("1.0", "[Final – approved]", "[Date]", "[Author]")],
        terms=[("ACD", "Automatic call distribution (Zoom queues and skills)"), ("ANI", "Automatic number identification – the caller's phone number"),
               ("CTI", "Computer telephony integration (Zoom Contact Center in the SCv2 Live Activity Center)")]),
}
PROPOSAL_DEVS = [("I", "SC-I07 – Inbound SMS to interaction and case (proposal, IN-16)", "M", "SC-I07 (owned here)"),
                 ("I", "SC-I08 – Automatic interaction from case (conditional, IN-18)", "L", "SC-I08 (owned here)")]


def set_widths(dr, fracs):
    """Set column widths of the table appended last (fractions of the table width)."""
    q = G["qn"]
    tbl = [e for e in dr.body if e.tag == q("w:tbl")][-1]
    cols = tbl.find(q("w:tblGrid")).findall(q("w:gridCol"))
    total = sum(int(c.get(q("w:w"))) for c in cols)
    ws = [int(total * f) for f in fracs]
    for c, w in zip(cols, ws):
        c.set(q("w:w"), str(w))
    for tr in tbl.findall(q("w:tr")):
        for tc, w in zip(tr.findall(q("w:tc")), ws):
            pr = tc.find(q("w:tcPr"))
            tw = pr.find(q("w:tcW")) if pr is not None else None
            if tw is not None:
                tw.set(q("w:w"), str(w)); tw.set(q("w:type"), "dxa")


def build(bid):
    sp = SPEC[bid]
    title = sp["title"]
    chs = [BYID[c] for c in sp["chapters"]]
    procs = [p for c in chs for p in c[4]]
    allp = procs + sp["proposals"]
    epic_row, feats, stories = backlog(bid)
    epic = sp["epic"]
    ENR = B9.enrich(bid)
    devs = [s["Chapter / Ref"] for s in stories if s["Issue Type"] == "Enabler Story"]
    used = []
    for c in chs:
        for d in [t.strip() for t in c[7].split(",")]:
            if A.is_master(d) and d not in used:
                used.append(d)
    if bid == "BPD-03":
        for d in ("D3", "D7"):            # thank-you letter for compliments (BPD Catalogue v2.0)
            if d not in used:
                used.append(d)
    dr = Draft()
    doc = dr.doc
    cover = {"[Insert Client Name]": "Newport News Waterworks", "[Insert Project Description]": "SAP S/4HANA Utilities and SAP Service Cloud V2 Implementation",
             "[Insert Project Code Name (if applicable)]": "CRM 7.0 Replacement – RFP #26-2778-1108",
             "[BPML Process ID]  –  [Business Process Name]": f"{bid}  –  {title}", "[Functional Area, e.g. Billing]": "Customer Service – SAP Service Cloud V2"}
    for par in doc.paragraphs[:12]:
        for k, v in cover.items():
            replace_in_par(par, k, v)
    fname = f"BPD {bid[-2:]} {sp['file_title']} {VER}"
    for r, v in zip(doc.tables[0].rows, [fname, DATE, DATE, "Nammiai Solution Team [author name]"]):
        set_cell(r.cells[1], v)
    for par in doc.sections[0].header.paragraphs:
        replace_in_par(par, "[Insert Document Title]", f"{bid} {title}")
    doc.core_properties.title = f"BPD {bid} {title}"
    doc.core_properties.author = "Nammiai"

    # 1 overview
    dr.h("Business Process Overview", 1)
    dr.p(f"This BPD describes how Newport News Waterworks (NNWW) will run its {title} processes in SAP Service Cloud Version 2 (SCv2) with SAP S/4HANA Utilities. "
         f"It covers {len(chs)} process area(s) and {len(procs)} processes: " + "; ".join(c[1] for c in chs) + "."
         + (" It also holds the CTI business design and two proposals (1.8 SMS intake, SC-I07; 1.9 contact count completeness, SC-I08) that are not counted until NNWW agrees to them." if sp["proposals"] else ""))
    dr.p("All of the utility specific functions of S/4HANA (S/4), in concert with the Control Center component of Service Cloud V2, are collectively referred to in this document as the SAP Customer Relationship and Billing solution, or simply CRB.")
    dr.p(epic["Epic hypothesis statement"])
    for t in ENR.get("overview_additions", []):
        dr.p(t)
    dr.p("This BPD was split from BPD-03 Customer Interaction and Case Management in the BPD Catalogue v2.0: "
         + ("the contact-center chapters (agent desktop, channels, CTI, alerts, supervision) are now in BPD-09; this BPD keeps the case model and complaints."
            if bid == "BPD-03" else "it takes the contact-center chapters; the case model, complaints and system-generated cases stay in BPD-03."), italic=True)
    dr.h("Current Pain Points for NNWW", 2)
    for t in sp["pain"]:
        dr.bullet(t)
    dr.h("Key Process Steps Covered", 2)
    dr.p("The processes covered here will be detailed in the process flow section below.")
    for pid in allp:
        dr.bullet(f"{pid} {PROC[pid][1]}")
    dr.h("Associated SAP Model Processes", 3)
    dr.p("NNWW does not use the SAP Model Company; the SAP standard SCv2 / S/4 objects each process is associated with are listed instead.")
    dr.table("code", [(pid, SAP_OBJ[pid]) for pid in allp], header=["Process", "SAP standard object / process"])
    dr.h(f"Benefits of {title}", 2)
    for o in epic["Business outcomes"].split("; "):
        dr.bullet(o)
    for c in chs:
        dr.bullet(BL.FEATURES[c[0]][1])
    if bid == "BPD-09":
        dr.bullet(WPV["FE_NEW"][3])
    dr.h("Responsible Parties", 2)
    dr.table("resp", [("NNWW Business Process Owner", f"[Name] – {sp['owner']}"), ("NNWW Lead", f"[Name] – co-approver: {sp['coowner']}"), ("Nammiai Functional Lead", "[Name]"),
                      ("Subject Matter Experts", "[NNWW and Nammiai SMEs]"), ("Key User Group", ", ".join(sorted({w[5] for w in sp["ws"]})))])
    dr.h("Document Control", 2)
    dr.table("ctrl", sp["doc_ctrl"])
    dr.h("Terminology", 2)
    terms = [("NNWW", "Newport News Waterworks")] + [tuple(r) for r in G["term_proto_rows"] if r[0] in G["KEEP_TERMS"]] + [t for t in G["TERMS_EXTRA"] if t[0] != "NNWW"] + sp["terms"]
    dr.table("term", sorted(set(terms), key=lambda t: t[0]))

    # 2 design
    dr.h("Business Process Design", 1)
    for c in chs:
        dr.h(c[1], 2)
        dr.p(c[3])
        for pid in c[4] + (sp["proposals"] if c[0] == "CS-06" else []):
            pr = PROC[pid]
            dr.h(f"{pid} {pr[1]}", 3)
            dr.p(f"{pr[3]}. Fit to standard: {fit(pr)}" + (f"; development {pr[4]}." if pr[4] not in ("—", "") else ".")
                 + (f" Replaces legacy objects {pr[5]}." if pr[5] not in ("—", "New", "") and not pr[5].startswith("New") else ""))
        dr.p(f"Key design decisions to confirm: {c[8]}.", italic=True)
        if c[0] == "CS-06":
            dr.h("Phone and CTI integration (new chapter)", 2)
            dr.p("Zoom Contact Center in the SCv2 Live Activity Center: how callers are identified, what the IVR passes, verification, transfers, "
                 "callbacks, wrap-up, recording and the procedure when the widget is down. These are business rules for workshop 3 with the Zoom vendor; "
                 "the adapter and its configuration are in the D8 design and the CTI configuration guide. Ringing and accepting a call were tested with "
                 "the dummy adapter; chat and SMS tests are still open.")
            dr.table("code", B9.CTI, header=["Topic", "Business rule to agree in workshop 3"])
            dr.h("Agent Desktop – front-office activities", 2)
            dr.p(B9.AD_INTRO)
            dr.table("code", B9.AD_ACTIVITIES, header=["Activity", "How the agent does it in SCv2"])
            dr.h("Search options and how to limit them", 3)
            dr.table("exc", B9.AD_SEARCH, header=["Search option", "What the agent finds", "Where to configure or limit (NNWW proposal)"])
            set_widths(dr, (0.22, 0.40, 0.38))
            dr.h("Create menu", 3)
            dr.p("The Create button on the Agent Desktop lists the entities the agent may create. The list in the test tenant (17 December 2026) is "
                 "Account, Contact, Individual Customer, Case, Registered Product, Service Order, Functional Locations and Installed Base. The utilities "
                 "processes (move-in, move-out, payment) are also started from Create or from the contract account and premise cards when the role has their services.")
            dr.table("exc", B9.AD_CREATE, header=["Create entry", "What the agent does (BPD)", "Roles (NNWW proposal)"])
            set_widths(dr, (0.22, 0.48, 0.30))
            dr.h("How roles control search and Create", 3)
            dr.p("Search and Create are controlled by the same role settings: no service means no entity, restricted access means fewer records "
                 "or view only, and page layouts hide what a group does not need. Settings are tested per role with a test user before go-live (K-tests).")
            dr.table("exc", B9.AD_ROLE_CONTROL, header=["Control", "What it controls", "Where (User Menu > System Settings)"])
            set_widths(dr, (0.22, 0.40, 0.38))
            dr.p("Proposed role set-up (roles from the Security, Roles and Identity Design; to confirm in workshop 3):", italic=True).paragraph_format.keep_with_next = True
            dr.table("frice", B9.AD_ROLE_MATRIX, header=["Business role", "Search entities", "Create entries", "Interactions"])
            dr.h("How to restrict the search items", 3)
            dr.p(B9.AD_RESTRICT_INTRO)
            dr.table("exc", B9.AD_RESTRICT, header=["Level", "What it does", "Where and how (Solution Guide)"])
            set_widths(dr, (0.22, 0.36, 0.42))
            dr.p("Steps for NNWW:", italic=True).paragraph_format.keep_with_next = True
            for t in B9.AD_RESTRICT_STEPS:
                dr.bullet(t)
            dr.h("Page layouts by role", 3)
            dr.p("A page layout gives a group of users its own screen. It is assigned by business role with an assignment rule; users without a rule "
                 "see the main layout. The proposal below keeps the search and Create entries of Configuration Guide 2.4.2 and splits its "
                 "PL_BACK_OFFICE into three team layouts, because each team needs other customer information first. Entries marked * are [to test].")
            dr.p("Proposed page layouts (to confirm in workshop 2):", italic=True).paragraph_format.keep_with_next = True
            dr.table("frice", [(f"{a} – roles {b}", c, d, e) for a, b, c, d, e in B9.AD_LAYOUTS],
                     header=["Page layout and business roles", "Search entities", "Create entries", "Customer Hub and side panel"])
            set_widths(dr, (0.22, 0.24, 0.24, 0.30))
            dr.p("Fields and values per layout – what the layout hides, and what comes from role rules valid in every layout:", italic=True).paragraph_format.keep_with_next = True
            dr.table("exc", B9.AD_LAYOUT_FIELDS, header=["Page layout", "Hidden or shown by the layout", "From role rules (not the layout)"])
            set_widths(dr, (0.20, 0.36, 0.44))
            dr.p("Assignment rules and precedence:", italic=True).paragraph_format.keep_with_next = True
            for t in B9.AD_LAYOUT_RULES:
                dr.bullet(t)
            dr.p("To test in the tenant before the layouts are built (Solution Guide does not confirm these):", italic=True).paragraph_format.keep_with_next = True
            for t in B9.AD_LAYOUT_TOTEST:
                dr.bullet(t)
            dr.h("Interaction Log and automatic interaction creation", 2)
            dr.p("An interaction is the record of one contact with the customer: channel, direction, customer, contact reason, notes and links to "
                 "cases. Supervisors count contacts from interactions, so every contact must have one. Most interactions are created "
                 "automatically by the channel; the Interaction Log is the agent's screen for the contacts that no channel records.")
            dr.table("code", B9.INTERACTION_CREATION, header=["Contact", "How the interaction is created"])
            dr.h("Automatic creation – what is needed", 3)
            for t in B9.AD_AUTO_PREREQ:
                dr.bullet(t)
            dr.h("Manual creation in the Interaction Log", 3)
            dr.p("The Interaction Log tab is on the right side of the Agent Desktop. It shows the open interaction, or 'No Interaction' with a form "
                 "to create one. Fields on the form: Call / Chat, Subject, Phone Number, Direction, Start Date and Time, End Date and Time, then Save.")
            for t in B9.INTERACTION_LOG_STEPS:
                dr.bullet(t)
            dr.p("Configuration: Configuration Guide v1.6 sections 4.2.0 (phone), 4.2.1 (chat), 4.2.2 (SMS), 4.2.4 (in-person), 4.2.5 (SC-I08) "
                 "and 4.10 (interactions); contact reasons and reports in the Contact Reporting and Agent Activity Setup Guide v1.0.", italic=True)
    dr.h("Configuration Decisions (Configuration Guide v1.6)", 2)
    dr.p("Decisions already taken in the Configuration Guide v1.6 that this BPD confirms."
         + (" Case types follow the Configuration Guide 5.0.0H / 5.0.0Q build sheet." if bid == "BPD-03" else ""))
    dr.table("code", [(t, f"{d_} ({w})") for t, d_, w in sp["decisions"]], header=["Topic", "Decision (Configuration Guide section)"])
    refs = G["ref_tables"]("BPD-03") if bid == "BPD-03" else [
        ("Contact reasons (proposed, Contact Reporting and Agent Activity Setup Guide v1.0)", [(c, f"{n} – {e}") for c, n, e in contact_reasons()])]
    for name, rows in refs:
        dr.h(name, 2)
        dr.table("code", rows)
        if name.startswith("Contact reasons"):
            dr.p("Where to configure (User Menu > System Settings; test tenant first): Agent Desktop > General Settings – select Create Activity "
                 "from Interaction for inbound and outbound; All Settings > Service Catalogs > Catalog Definition – create the catalog 'Contact "
                 "Reasons' with the 15 IDs (one level), assign the entities phone call, chat and e-mail (and in-person if offered) and activate it; "
                 "All Settings > In-Person Interaction > In-Person Interaction Types – ZWLK walk-in; adapt the Interaction Log form. The agent selects "
                 "the reason in the interaction on the right side of the Agent Desktop. A mandatory reason for widget calls must be tested (K05, "
                 "KBA 3573613); otherwise report R4 'Contacts without a reason' is used.", italic=True)

    # 3 flows
    dr.h("Business Process Flows", 1)
    by_ref = {}
    for s in stories:
        if s["Issue Type"] == "Story":
            by_ref.setdefault(str(s["Chapter / Ref"]), []).append(s)
    for i, pid in enumerate(allp):
        pr = PROC[pid]
        dr.h(f"{pid} {pr[1]}", 2)
        for s in by_ref.get(pid, []):
            dr.p(f"{s['Issue ID']}: {s['Summary']}")
        dr.h("Process Flow Diagram", 3)
        if i == 0 and bid == "BPD-03":
            dr.picture(os.path.join(FIG, sp["fig"][0]), f"Figure – {sp['fig'][1]}")
        elif i == 0 and bid == "BPD-09":
            dr.picture(cti_figure(), "Figure – Inbound call with CTI: Zoom, adapter, SCv2 and the agent screen")
        else:
            dr.p("[Process flow diagram to be inserted after the fit-to-standard workshop; the Signavio model is in the matching BPD folder.]", italic=True)
        dr.h("Process Flow Steps", 3)
        steps = next((p["steps"] for p in ENR["process_steps"] if str(p["process"]) == pid), [])
        assert steps, (bid, pid)
        rows = []
        for s in steps:
            extra = "; ".join(x for x in (s.get("system", ""), s.get("notes", "")) if x)
            rows.append((str(s.get("no", "")), s.get("step", "") + (f"\n[{extra}]" if extra else ""), s.get("object", "") or "N/A", s.get("role", "")))
        dr.table("flow", rows)

    # 4 controls
    dr.h("Business Process Controls", 1)
    dr.p("As part of the implementation of this BPD at NNWW, certain internal and external business rules must be adhered to, as well as how the data entered or updated by this BPD will be managed.")
    dr.h("Business Rules", 2)
    for t in sp["rules"] + ENR.get("business_rules", []):
        dr.bullet(t)
    dr.h("Legal / Regulatory Requirements", 2)
    for t in sp["legal"]:
        dr.bullet(t)
    dr.h("Audit Control Points", 2)
    dr.h("Completeness of the Data", 3)
    dr.bullet("Mandatory fields and validations on save (SCv2 custom logic, SC-X04); guided-flow steps must be completed before the case can complete"
              if bid == "BPD-03" else "Channel, direction and contact reason mandatory on every interaction; Interaction Log entry when the CTI widget is down")
    dr.h("Validity of the Data", 3)
    dr.bullet("Code lists and value mappings aligned with S/4; S/4 dry-run / service validations reject invalid data")
    dr.h("Accuracy of the Data", 3)
    dr.bullet("S/4HANA remains the system of record; replicated data reconciled via integration monitoring; changes logged in SCv2 and ISU_C4C_V2_AUDIT")
    dr.h("Restricted Access to the Data", 3)
    roles = [r for r in SEC["ROLES"] if r[0] not in ("Z_ADMIN", "Z_INTEGRATION_ADMIN")]
    dr.bullet("Access by SCv2 business role and organisational unit (Security, Roles and Identity Design): " + ", ".join(r[0] for r in roles))
    if ENR.get("controls"):
        dr.h("Key Process Controls", 2)
        dr.table("code", [(c["control"], f"{c.get('type', '')} – {c.get('description', '')}") for c in ENR["controls"]], header=["Control", "Type and description"])
    if ENR.get("reports"):
        dr.h("Reports and Monitoring", 2)
        dr.table("code", [(r["report"], f"{r.get('purpose', '')}\nFrequency: {r.get('frequency', '')} | Audience: {r.get('audience', '')}") for r in ENR["reports"]], header=["Report / monitor", "Purpose, frequency and audience"])
    if ENR.get("data_notes"):
        dr.h("Master Data Considerations", 2)
        for t in ENR["data_notes"]:
            dr.bullet(t)

    # 5 impacts
    dr.h("Business Process Impacts", 1)
    dr.h("FRICE-W Inventory", 2)
    dr.p("All of the FRICE-W objects identified for this BPD are listed in the table below and represent the totality of all FRICE-W objects documented for NNWW at the time of sign-off of this BPD. Any FRICE-W object identified after final sign-off will be managed within NNWW's backlog tool and not within this document.")
    frice = [(G["TYPE_LETTER"][DEV[d][1]], f"{DEV[d][2]} – {DEV[d][3]}", G["CMPLX"][DEV[d][5]], d + (" (owned here)" if d in devs else " (owned by another BPD)")) for d in used]
    if bid == "BPD-09":
        frice += PROPOSAL_DEVS
    dr.table("frice", frice or [("—", "No FRICE-W objects", "—", "—")])
    dr.h("Exception Management Impacts", 2)
    dr.p("As part of normal processing for this BPD at NNWW, there will be occasions when processing cannot be completed as expected. When this occurs, a BPEM case or integration alert directs the activity to the appropriate team.")
    dr.table("exc", sp["exc"] + [(x["exception"], x.get("trigger", ""), x.get("handling", "") + (f" (owner: {x['owner']})" if x.get("owner") else "")) for x in ENR.get("exceptions", [])])
    sops = [x for x in SOPR.for_bpd("BPD-03") if B9.proc_bpd(x[4].split()[0]) == bid]
    dr.h("Existing NNWW SOPs Impacted", 2)
    if sops:
        cnt = {k: sum(1 for x in sops if x[5] == k) for k in SOPR.DISP}
        dr.p(f"{len(sops)} current NNWW Standard Operating Procedures map to this BPD: " + "; ".join(f"{v} {k}" for k, v in cnt.items() if v) +
             ". SCv2 and SCv2+S4 SOPs are rewritten as work instructions for the future-state steps of this BPD; S4 SOPs stay with the S/4HANA back office "
             "(rewritten for S/4HANA 2025); CC SOPs stay with the Zoom contact-centre platform; CONFIRM items are resolved in the workshop.")
        dr.table("exc", [(f"SOP {x[0]} – {x[2]}", f"{x[4]}; {x[5]} – {SOPR.DISP[x[5]]}", x[6]) for x in sops],
                 header=["Current SOP", "SCv2 process / disposition", "Future-state fit"])
    else:
        dr.p("No current NNWW SOP maps to this BPD. The procedures for this process area are written new from the signed BPD.")
    dr.h("Design Decisions / Assumptions", 2)
    dr.p("For the implementation of this BPD at NNWW, certain decisions or assumptions have been made. These take into consideration industry best practices, Nammiai's experience in implementing CRB, and regulatory requirements that NNWW is compelled to adhere to.")
    decs = [("Decision", "SAP standard first: SCv2 Utilities add-on, S/4 standard and configuration; NNWW logic only in released extension points (clean core)"),
            ("Decision", "S/4HANA is the system of record; SCv2 stores only replicated identifying data and owns interactions and cases")]
    if bid == "BPD-09":
        decs += [("Decision", "Telephony, queues, IVR and recordings stay in Zoom Contact Center; SCv2 receives the call events through the Live Activity Center"),
                 ("Assumption", "Proposals SC-I07 and SC-I08 are built only if NNWW agrees (IN-16, IN-18); they are not counted in the 59 processes")]
    decs += [("To confirm", c[8]) for c in chs]
    decs += [("Assumption", f"{sp['owner']} approves this BPD" + (f"; {sp['coowner']} co-approves" if sp["coowner"] != "—" else ""))]
    dr.table("dec", decs)

    # appendices
    dr.h("Appendix A – Agile Backlog (SAFe 6)", 1)
    dr.table("code", [("Epic", f"{epic_row['Issue ID']} {epic_row['Summary']}"), ("Hypothesis", epic["Epic hypothesis statement"]), ("Business outcomes", epic["Business outcomes"]),
                      ("Leading indicators", epic["Leading indicators"]), ("MVP", epic["MVP"]), ("NFRs", epic["Nonfunctional requirements"])], header=["Element", "Content"])
    dr.table("code", [(f["Issue ID"], f"{f['Summary']} ({f['Issue Type'].lower()}; {f['Chapter / Ref']})") for f in feats], header=["Feature", "Name"])
    dr.table("code", [(f"{s['Issue ID']}\n({s['Chapter / Ref']})", f"{s['Summary']}\nAcceptance criteria:\n{ac_text(s['Acceptance Criteria'])}") for s in stories],
             header=["Story", "User / enabler story and acceptance criteria"])
    dr.p("IDs as in the SAFe Backlog v1.2. Items that stayed in BPD-03 kept their IDs; items moved to BPD-09 got BPD-09 IDs.", italic=True)
    dr.h("Appendix B – Open Questions for NNWW", 1)
    dr.p("Questions with an ID from the Pre-Workshop Questionnaires v1.4 are answered there; the others are raised in the workshops.", italic=True)
    q = questions(bid)
    nxt = max(int(x[0].split(".")[1]) for x in q) + 1
    extra = ENR.get("open_questions", []) + (B9.AD_QUESTIONS if bid == "BPD-09" else []) + [f"SOP {x[0]} '{x[2]}': {x[6]}" for x in sops if x[5] == "CONFIRM"]
    dr.table("code", q + [(f"{bid[-2:]}.{nxt + i}", t) for i, t in enumerate(extra)], header=["Q", "Question"])

    n_ver = 0                                 # template text 'Version 0.1' on the cover and in the footer
    parts = [doc.element.body] + [hf._element for s in doc.sections for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer)]
    for part in parts:
        for t in part.iter(G["qn"]("w:t")):
            if t.text and "Version 0.1" in t.text:
                t.text = t.text.replace("Version 0.1", "Version 0.3")
                n_ver += 1
    assert n_ver >= 2, n_ver
    st_el = doc.settings.element
    if st_el.find(G["qn"]("w:updateFields")) is None:
        uf = G["OxmlElement"]("w:updateFields")
        uf.set(G["qn"]("w:val"), "true")
        st_el.append(uf)
    path = os.path.join(OUTDIR, fname + ".docx")
    doc.save(path)
    print(path, "| processes", len(procs), "+", len(sp["proposals"]), "| stories", len(stories), "| questions", len(q), "+", len(extra))
    return path


for b in ("BPD-03", "BPD-09"):
    build(b)
