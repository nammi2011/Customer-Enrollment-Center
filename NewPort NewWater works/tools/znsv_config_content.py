# -*- coding: utf-8 -*-
"""Configuration-and-test record for ZNSV (one document): configuration steps performed in the tenant,
then the testing details. Facts for the foundation objects and the Case Flow are in znsv_config_facts.py."""
import znsv_config_facts as F


def shots(img, ids):
    return [img(i) for i in ids]


def spec(caps, notes, img, T):
    c = T["counts"]()
    c_ids = sorted(k.split("_", 1)[0] for k in caps if k[0] in "CF")
    key_tests = ["T02", "T07", "T28", "T35", "T36", "T38", "T42", "T46", "T51", "T52", "T53", "T59", "T60", "T64", "T69", "T72"]
    sections = [
        {"h": "1. Summary", "blocks": [
            {"t": "p", "text": "This document records, in one place, every configuration step performed in the SAP Service Cloud Version 2 (SCv2) training tenant for the New Service case type **ZNSV**, and the testing done on it. It follows the design in the New Services End-to-End Solution Design v1.0 and BPD 10 v0.4."},
            {"t": "p", "text": f"The configuration was built in the order below; each new kind of change was approved before it was saved. ZNSV was then activated and tested end to end on case 277: {sum(c.values())} test cases, {c.get('PASS', 0)} passed, {c.get('FINDING', 0)} findings, {c.get('FAIL', 0)} failed (a different method was used), {c.get('BLOCKED', 0)} blocked and {c.get('INFO', 0)} information check. The full test screenshots are in the companion document NNWW_SCv2_New_Services_ZNSV_Test_Evidence_v1.0."},
            {"t": "table", "headers": ["#", "Area", "What was built", "State", "Section"], "widths": [0.3, 1.4, 3.4, 1.1, 0.8], "rows": F.SEQUENCE},
            {"t": "box", "kind": "warn", "title": "Not built or not active (and why)", "lines": F.NOT_BUILT},
        ]},
        {"h": "2. Tenant, ground rules and method", "blocks": [
            {"t": "table", "headers": ["Item", "Value"], "widths": [1.8, 5.2], "rows": [
                ["Tenant", T["TENANT"]],
                ["User", "John Smith-0006 (SERVICE_MAN_0006), training persona"],
                ["Dates", "Configuration and testing completed 23 December 2026"],
                ["Design source", "New Services End-to-End Solution Design v1.0 (IDs VAL-NSV, AF-NSV, AP-NSV, MSH-NSV, ZNSV steps 1-21)"],
            ]},
            {"t": "h2", "text": "2.1 Ground rules followed"},
            {"t": "bullets", "items": [
                "Each new kind of tenant change was confirmed before saving. Nothing was activated without approval, except AP-NSV-01: approval processes save straight to Active (F12), and it was kept active by decision.",
                "Autoflow rules 173, 174, 175, 178 and 183 were saved but NOT activated.",
                "Objects of other users of the shared tenant were not changed (shown in 'before' screenshots for reference).",
                "Fictitious test data only. No passwords or credentials were entered anywhere, including mashup sign-in pages.",
                "Page scripts were used only for read-only checks (GET), never to change the tenant."]},
            {"t": "h2", "text": "2.2 Lessons for the next build"},
            {"t": "bullets", "items": F.LESSONS},
        ]},
        {"h": "3. Foundation: code lists, fields, schemas, catalog and case type", "blocks": F.FOUNDATION_BLOCKS},
        {"h": "4. Validations and determinations", "blocks": [
            {"t": "p", "text": "Validations are in System Settings > Extensibility > Extensibility Administration > Case Service > Case, Validations tab. Determinations were tried on the Determinations tab to set default values and dates, but the tenant did not allow them (findings F01-F04)."},
            {"t": "table", "headers": ["ID", "Rule name", "Logic", "Type and message", "State"], "widths": [0.8, 1.4, 2.4, 1.7, 0.7], "rows": F.VALIDATIONS},
            {"t": "h2", "text": "4.1 Steps performed"},
            {"t": "numbered", "items": F.VALIDATION_STEPS},
            *shots(img, ["C05", "C06", "C07", "C08", "C09"]),
            {"t": "h2", "text": "4.2 Determinations attempted (not saved)"},
            {"t": "table", "headers": ["Attempt", "Result"], "widths": [3.0, 4.0], "rows": F.DETERMINATIONS},
            *shots(img, ["F01", "F02", "F03", "F04"]),
        ]},
        {"h": "5. Autoflow rules", "blocks": [
            {"t": "p", "text": "System Settings > Business Flow > Autoflow. Event rules offer only Send Email, Send Event Notification and Send Info Notification; Update Field exists only on scheduled rules. All NSV rules are saved and Inactive."},
            {"t": "table", "headers": ["Design ID", "Tenant ID", "Event / schedule", "Conditions", "Action", "State"], "widths": [0.8, 0.6, 1.1, 2.5, 1.7, 0.6], "rows": F.AUTOFLOWS},
            {"t": "h2", "text": "5.1 Steps performed"},
            {"t": "numbered", "items": F.AUTOFLOW_STEPS},
            *shots(img, ["C10", "C11", "C12", "C13", "C14", "C15", "C16", "C17", "C18", "C19", "C20", "C21", "C22", "C23", "C24", "C31", "C32", "C33"]),
            {"t": "h2", "text": "5.2 Findings"},
            *shots(img, ["F05", "F07", "F08"]),
        ]},
        {"h": "6. E-mail templates and sender", "blocks": [
            {"t": "p", "text": "System Settings > Emails > Templates. Six NSV templates were created as type 'Autoflow Response Template' so that autoflow Send Email can pick them. Customer e-mails could not be wired: the tenant has no outbound e-mail sender."},
            {"t": "table", "headers": ["Template", "Use"], "widths": [2.6, 4.4], "rows": F.TEMPLATES},
            {"t": "h2", "text": "6.1 Steps performed"},
            {"t": "numbered", "items": F.TEMPLATE_STEPS},
            *shots(img, ["C25", "C26", "F06", "F09", "C27", "C28", "C29", "C30", "F10", "F11"]),
        ]},
        {"h": "7. Approval processes", "blocks": [
            {"t": "p", "text": "System Settings > Business Flow > Approval, Business Entity Case. Approvals save straight to Active (no draft state); impact is limited to ZNSV cases by the Case Type condition."},
            {"t": "table", "headers": ["Design ID", "Tenant ID", "Name", "Conditions", "Approver", "State"], "widths": [0.8, 0.6, 1.4, 2.4, 1.2, 0.6], "rows": F.APPROVALS},
            {"t": "h2", "text": "7.1 Steps performed"},
            {"t": "numbered", "items": F.APPROVAL_STEPS},
            *shots(img, ["C34", "C35", "C36", "C37", "F12", "C38", "C39", "C40", "C41", "C42"]),
        ]},
        {"h": "8. Mashups (SAP S/4HANA launch points)", "blocks": [
            {"t": "p", "text": "Extensibility > Mashup Authoring, type HTML Mashup. All four use the tenant's demo S/4HANA host as a placeholder; the NNWW S/4HANA launchpad host is to be set when known."},
            {"t": "table", "headers": ["Design ID", "Tenant ID", "Purpose", "Target", "Binding"], "widths": [0.9, 0.7, 1.6, 2.2, 1.6], "rows": F.MASHUPS},
            {"t": "h2", "text": "8.1 Steps performed"},
            {"t": "numbered", "items": F.MASHUP_STEPS},
            *shots(img, ["C43", "C44", "C45", "C46", "C47", "C48", "C49"]),
        ]},
        {"h": "9. Case Flow of ZNSV", "blocks": F.FLOW_BLOCKS + [
            {"t": "h2", "text": "9.3 Screenshots"},
            *shots(img, ["C50", "C51", "C52", "C53", "C54", "C55", "C56", "C57", "C58", "C59", "C60", "C61", "C62", "C63", "C64", "C65", "C66", "C67", "C68"]),
        ]},
        {"h": "10. Activation, page layout and assignment rule", "blocks": [
            {"t": "p", "text": "ZNSV was activated after the Case Flow was complete. The New Service fields did not show on the case, and adaptation of the master case layout was not saved. A named page layout with an assignment rule fixed this."},
            {"t": "numbered", "items": F.LAYOUT_STEPS},
            {"t": "table", "headers": ["Object", "Value"], "widths": [2.0, 5.0], "rows": F.LAYOUT_OBJECTS},
            *shots(img, ["T01", "T14", "T16", "T17", "T18", "T19", "T21", "T24", "T25"]),
        ]},
        {"h": "11. Testing details", "blocks": [
            {"t": "p", "text": "Testing ran on case 277 with the test user and demo account of the tenant. Every test case is listed in 11.2; the companion test document has the full steps and all 72 test screenshots. Key screenshots are repeated in 11.1."},
            T["env_table"](),
            T["summary_table"](),
            {"t": "h2", "text": "11.1 Key test screenshots"},
            *shots(img, key_tests),
            {"t": "h2", "text": "11.2 All test cases"},
            T["results_table"](),
        ]},
        {"h": "12. Findings, gaps and design changes", "blocks": [
            {"t": "h2", "text": "12.1 From testing"},
            T["findings_table"](),
            {"t": "h2", "text": "12.2 From configuration (tenant limits)"},
            {"t": "table", "headers": ["ID", "Finding", "Design change or action", "Evidence"], "widths": [0.6, 3.6, 4.3, 1.0], "rows": F.CONFIG_FINDINGS, "landscape": True, "size": 7.5},
        ]},
        {"h": "13. Open items and next steps", "blocks": [
            {"t": "table", "headers": ["#", "Item", "Owner"], "widths": [0.4, 5.0, 1.6], "rows": F.OPEN_ITEMS},
        ]},
        {"h": "Appendix A. Notes recorded during configuration and testing", "blocks": [
            {"t": "p", "text": "Notes as recorded at the time. Where they differ from the sections above, those sections are current."},
            {"t": "bullets", "items": T["clean_notes"](notes)},
        ]},
        {"h": "Appendix B. Configuration screenshot index", "blocks": [
            {"t": "table", "headers": ["ID", "Caption"], "widths": [0.6, 6.4], "rows": [
                [i, caps[next(k for k in caps if k.startswith(i + "_"))]] for i in c_ids]},
        ]},
    ]
    return {"file": f"NNWW_SCv2_New_Services_ZNSV_Configuration_and_Test_Record_v{T['VERSION']}.docx",
            "title": "New Services - ZNSV Configuration and Test Record",
            "subtitle": "SAP Service Cloud Version 2 - steps performed to configure the New Service case type ZNSV, and testing details",
            "header": T["HEADER_C"], "version": T["VERSION"], "date": T["DATE"], "status": "Build record for review",
            "history": [[T["VERSION"], T["DATE"], "First version: configuration steps (foundation, validations, autoflows, templates, approvals, mashups, Case Flow, page layout) with screenshots C05-C68 and F01-F12; testing details and findings."]],
            "sections": sections}
