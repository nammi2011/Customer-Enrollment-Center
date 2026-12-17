# -*- coding: utf-8 -*-
"""Word document for the release watch. Called by: python tools/sap_release_watch.py --doc"""
import os
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc
from release_watch_content import BUILDS, NOTES, REVIEWED
from sap_release_watch import LATEST, VIEWER, coming, evidence, find, status

DOCX = os.path.join(LATEST, "NNWW_SCv2_Release_Watch_v1.1.docx")
ROADMAP = "https://roadmaps.sap.com/board?PRODUCT=73554900100800003962"
GUIDE = "https://help.sap.com/doc/d9de5d759fb64bd1b4820c800d444233/CSS_SHIP/en-US/1d694609610047e7ab1109f062f4c27a.pdf"
SCOPE = "https://help.sap.com/doc/3e63f0f4a521411a9b926b0ce5abc7b1/CSS_SHIP/en-US/CX_NG_CSS_FSD_SHIP_1.pdf"


def whole_rows(table):
    """Keep each table row on one page."""
    for r in table.rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def document(s):
    if os.path.exists(DOCX) and not os.environ.get("RELEASE_WATCH_OVERWRITE"):
        raise SystemExit("The Word document exists already and was not changed. Raise the version in DOCX first.")
    n, cm = len(s["entries"]), coming(s)
    auto = [c for c in cm if c[1] == "Switched on by SAP"]
    d = BrandedDoc("NNWW – SAP Service Cloud V2 Release Watch", "Version 1.1  |  16 December 2026")
    d.title("SAP Service Cloud V2 Release Watch", "What SAP is changing, and what to check before each development",
            "Newport News Waterworks  |  Version 1.1  |  16 December 2026")
    d.body("Before a development, follow section 2 and read the line of your build in section 3. "
           "The full SAP list is in the workbook NNWW_SCv2_Release_Watch_v1.1.xlsx. "
           "Version 1.1 (16 December 2026) updates the result for G10; the SAP list is the one of 15 December 2026.")

    d.h("1. In short")
    for a, b in (
            ("G10 (address check) needs a new decision.", "SAP now delivers an integration with SAP Data Quality Management, and an address check with HERE Maps. The G10 design v1.2 compares the options. The BPD-01 workshop decides."),
            ("D9 and G14 may not be needed.", "Standard approval and the standard mailing address step now cover much of what we planned. Test them first."),
            ("D6, D7 and G11 can be simpler.", "SAP added mashup buttons on the contract account and custom action buttons."),
            ("Two open points are answered.", "Custom timeline events work on standard entities (D4). Imported e-mails can keep their original date (migration)."),
            ("The other builds stay.", "We found no SAP replacement for D1, D2, D3, D5, G12 or G13. D8 depends on the answer from Zoom."),
            (f"SAP switches on {len(auto)} features by itself between {auto[0][0]} and {auto[-1][0]}.", "For us the e-mail channel rule on 2027-01-15 matters most."),
            ("SAP publishes little about the future.", "The public list has few entries that are not released yet. The SAP roadmap needs an SAP sign-in and was not read for this version.")):
        d.bullet(b, a)

    d.h("2. Check before every development")
    d.table(["Step", "What to do", "Where"], [
        ("1", "Refresh the list. New and changed entries turn yellow.", "Run tools/sap_release_watch.py"),
        ("2", "Read the line of your build.", "Section 3, or workbook sheet 'Builds'"),
        ("3", "Filter 'Possible builds' for your build. Read the entries since the last check.", "Workbook sheet 'All releases'"),
        ("4", "Check what SAP will switch on before your go-live date.", "Section 4. In the tenant: Feature Activation Hub and home page card 'Upcoming Feature Activations'"),
        ("5", "Check the plans that are not in the public list.", "SAP Road Map Explorer (SAP sign-in)"),
        ("6", "Try the standard feature. Restricted features need a request to SAP or a switch in the Feature Activation Hub.", "Test tenant"),
        ("7", "Write the result in the check log: build, use standard, or wait. Then start.", "Section 7"),
    ], [0.5, 3.9, 2.6], size=8.5)
    d.body("Build only when the standard feature does not meet the requirement today, and SAP shows no date that fits the project plan.", "Rule.")
    d.page_break()
    d.h("3. Result for each development")
    d.body(f"Assessed on {REVIEWED} against {n:,} SAP entries. 'No entry found' means that SAP's public list does not name it. SAP may still plan it.")
    d.body("'Available from' is the date on which a feature reaches the test tenant. 'Available' means generally available. "
           "'Restricted' means that not every customer has the feature yet.", "Words used.")
    tb = d.table(["Build", "Result", "What SAP released (available from, status)", "What it means and what to do"],
            [(f"{b}\n{nm}", res, "\n".join("• " + x for x in evidence(s, t)), f"{m}\nTo do: {a}") for b, nm, t, res, m, a in BUILDS],
            [1.1, 0.9, 2.2, 2.85], size=8, bold_col=1, bold_vals=("Design", "Build may", "Simpler", "Open", "Build gets", "Ask", "Rules"))
    whole_rows(tb)

    d.h("4. What is coming")
    d.body("SAP switches these features on by itself, unless an administrator does it earlier. Test them in the test tenant before the date. "
           "Lines marked 'Change starts' or 'Announced' are other future entries.")
    tb = d.table(["Date", "SAP title", "What it means for us"],
            [(c[0] + ("" if c[1] == "Switched on by SAP" else f"\n{c[1]}"), c[2]["title"], c[3]) for c in cm], [1.0, 2.75, 3.3], size=8)
    whole_rows(tb)
    d.h("Plans outside the public list", 2)
    d.body("These points come from SAP news and partner pages. They are not commitments. Check them in the Road Map Explorer before you plan with them.")
    for a, b in (
            ("Case Management Assistant.", "SAP news reports that general availability started in phases in the third quarter of 2026. We found no licence information. No build depends on it."),
            ("Other service assistants.", "A partner (Spadoom) expects more in the first quarter of 2027. We found no confirmation from SAP."),
            ("Joule Studio.", "SAP says that the agent builder is free until December 2026 and a premium feature after that. Check the cost before any agent work starts."),
            ("SAP Jam.", "A partner (Acorel) reports that it ends on 31 December 2026. None of our design documents names it.")):
        d.bullet(b, a)

    d.h("5. Configuration points to check")
    d.body("Configuration Guide v1.4, section 1.0, lists the release changes for the configuration. These points need an action or a test:")

    def st(t):
        return status(find(s, t))
    d.table(["Topic", "Available from, status", "What to do"], [
        ("Dates typed by hand in contract accounts and premises must be dd/mm/yyyy", st("Date Format in Utilities"), "Does not fit US habits. Report it to SAP and tell the trainers."),
        ("The first support address decides the case type of an e-mail", st("Use of the First Channel in Inbound Emails for Case Creation"), "Repeat the e-mail tests with two support addresses in To and Cc."),
        ("Outbound events through SAP BTP Event Hub", st("Event Hub Integration for Outbound Events"), "SAP planned to switch this on by itself on 4 April 2026. Check the setting in the tenant. D4 does not need it."),
        ("Case approval: lock, reasons, automatic submission", st("Lock Cases Awaiting Approval"), "Set it for case type ZADJ as the guide says. See D9."),
        ("Copy settings for cases", st("Copy Settings Configuration for Case"), "Decide which fields a copied case takes over."),
        ("Contract account found in the case text by AI", st("Contract Account Entity Extraction for Case Management"), "Needs a request to SAP. Decide after go-live."),
        ("Old AI settings apps are replaced", st("Updated App Assignments for AI Configuration Settings"), "Required by SAP. Give the new apps to the AI administrator role."),
    ], [2.7, 1.6, 2.75], size=8)

    d.h("6. SAP Notes for S/4HANA")
    d.body("The utilities add-on has SAP Notes for S/4HANA. Implement them from the oldest to the newest, update the utilities integration flows, and repeat the utilities tests.")
    h = (len(NOTES) + 1) // 2
    left, right = NOTES[:h], NOTES[h:] + [("", "")] * (2 * h - len(NOTES))
    d.table(["Release", "SAP Note", "Release", "SAP Note"], [a + b for a, b in zip(left, right)], [1.2, 1.6, 1.2, 1.6], size=8.5)

    d.h("7. Check log")
    d.table(["Date", "Build", "Checked by", "Result: build, use standard, or wait", "Next check"],
            [("2026-12-15", "All", "Integrator", f"First check of {n:,} entries. Results in section 3. The tests in the tenant are still open.", "January 2027")] + [("", "", "", "", "")] * 5,
            [0.9, 0.8, 1.2, 3.1, 1.05], size=8.5)

    d.h("8. Sources and limits")
    for a, b in (
            ("SAP What's New viewer (public):", VIEWER), ("SAP Road Map Explorer (SAP sign-in, not read):", ROADMAP), ("Utilities add-on guide:", GUIDE),
            ("Feature Scope Description:", SCOPE), ("SAP news, AI highlights third quarter 2026:", "https://news.sap.com/2026/10/ai-release-highlights-q3-2026/"),
            ("Acorel release briefing:", "https://blog.acorel.nl/2026/08/sap-sales-service-cloud-release-briefing-august-2026/"),
            ("Spadoom release tracker:", "https://www.spadoom.com/sap-cx-release-tracker/")):
        d.bullet(b, a)
    d.body("The results in section 3 come from SAP's release texts. Nothing was tested in a tenant. SAP can change dates at any time.", "Limits.")
    d.save(DOCX)
