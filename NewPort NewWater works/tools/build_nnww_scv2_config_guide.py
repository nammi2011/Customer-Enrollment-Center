# -*- coding: utf-8 -*-
"""NNWW - SAP Service Cloud V2 Configuration Guide (SCv2 + Utilities add-on + S/4HANA Utilities +
S/4HANA Service + SAP Integration Suite), based on the NNWW scope documents v1.1 and SAP guides.

References: SG = Solution Guide for SAP Service Cloud Version 2 (Jan 2026); AO = SAP Service Cloud
Version 2, Add-On for Utilities (Jan 2026); IL = SCv2 Utilities Integration with SAP S/4HANA (Jan 2026);
SI = SCv2 Integration Guide for SAP S/4HANA (Sep 2026); MS = SAP S/4HANA Maintenance Service for
Utilities cookbook (S/4HANA 2023 reference edition). Target S/4HANA release: 2025 on RISE (SOW 26-2778-1108).

Usage: python build_nnww_scv2_config_guide.py
"""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
import nnww_scv2_sysref as SR
import nnww_scv2_shots as SS

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "Latest Docs", "Utility_Client_SCv2_Configuration_Guide_v1.9.docx")
AS = "Settings ›"          # User Menu › System Settings › All Settings ›

VER, DATE = "v1.9", datetime.date.today().strftime("%d %B %Y")
D = BrandedDoc("Newport News Waterworks  |  SCv2 Configuration Guide", f"{VER}  |  {DATE}")
SHOWN = {}  # setting ID -> where its screenshot already appears
W = [0.35, 1.55, 1.85, 2.55, 0.6]


def figure(f, setting, ref):
    D.figure(f, f"Figure – {setting} {SS.CAPTION}", width=7.0)
    if hasattr(D, "doc"):  # keep the caption on the picture's page (not when the CDD generator records this guide)
        D.doc.paragraphs[-2].paragraph_format.keep_with_next = True
    SHOWN[ref] = setting


def steps(rows, widths=W):
    D.table(["#", "Activity", "Where", "NNWW setting", "Ref"], [[i + 1, *r] for i, r in enumerate(rows)], widths, size=7.2)
    for i, r in enumerate(rows):  # the screen of each step, where a verified training-tenant capture exists
        hit = SS.for_path(r[1])
        if hit and hit[2]["ID"] not in SHOWN:
            figure(hit[0], f"{hit[2]['Setting']} (step {i + 1}: {r[0]})", hit[2]["ID"])


def ai_screens(ids, note):
    """AI screens whose step 'Where' text does not name the setting: placed explicitly under the AI steps."""
    for card, its in SR.settings("CDD-09").items():
        for it in its:
            if it["ID"] in ids and it["ID"] not in SHOWN:
                f = SS.shot("CDD-09", it)
                if f:
                    figure(f, f"{it['Setting']} ({it['ID']}; {note})", it["ID"])


def kv(headers, rows, widths, size=7.6):
    D.table(headers, rows, widths, size=size)


D.title("SAP Service Cloud V2 – Configuration Guide", "Step-by-step configuration of SAP Service Cloud Version 2, the Utilities add-on, S/4HANA Utilities / S/4HANA Service and SAP Integration Suite for Newport News Waterworks",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
kv(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 Configuration Guide {VER} – build baseline; NNWW values are proposals until confirmed in the BPD workshops (BPD-01 … BPD-10)"],
    ["Target release", "SAP S/4HANA 2025 on RISE (Private Cloud) per the SOW (Contract 26-2778-1108); SAP guides written for S/4HANA 2023 are used as reference editions and their notes are re-validated for 2025"],
    ["Change in v1.9", "New BPD-10 New Services and Development Requests (BPD Catalogue v2.2): case type ZNSV now owned by BPD-10 with the New Services categories, stage / purpose / jurisdiction fields, new-service and demolition mailboxes, templates, role Z_NEW_SERVICE with the Contract Account Financials section and restricted Manual Posting, up-front fees on a miscellaneous contract account (CAA1 mashup); no chargeable SCv2 order for new services (ZNC removed); SAP DQM in scope (licence no longer open). Customer portal: SEW is decommissioned and replaced by MiPortal – chat widget, notifications, portal request to case (G15), the 'View customer portal' mashup and the payment processor updated. Water quality: the CSR works a ZWQL case with the intake form; the back office creates the S/4 notification and order (no SCv2 service order). New Service Install: ZNSV stages, the 'Release NSI order' step, autoflow rules and e-mail templates follow the NSI Process Mapping v1.0."],
    ["Change in v1.8", "Address validation decided: SAP Data Quality Management (DQM) through SAP's standard integration (G10 option B) – Spatial Service, address checks, AI prerequisites and the integration package no longer offer HERE Maps or USPS as options; setup steps in the DQM Address Validation Setup Guide v1.0. "
     "2.4.1 / 2.4.2 corrected: business roles can be transported (not user assignments or Specific Employee / Org Unit rules, SG 56.5.24); Start Adaptation changes the main layout only, a page layout's search and Create lists are to be tested; "
     "Installed Bases hidden from search; PL_FRONT_OFFICE includes Z_CSR_SENIOR; four page layouts by role (PL_FRONT_OFFICE, PL_BILLING_COLLECTIONS, PL_FIELD_METERING, PL_SPECIALIST) with assignment rules and tests (BPD-09 v0.3)"],
    ["Change in v1.7", "New 2.4.2 Agent Desktop role settings (BPD-09 v0.3): what controls search and the Create menu (business services, read / write access, apps, page layouts by role, role-based attributes and code lists), search entities per role, Create entries per role (Registered Product, Functional Locations and Installed Base hidden), caller identification, interaction services and automatic interaction settings, Interaction Log form, 15 configuration steps, tests AD-1 to AD-14 and decisions; 2.4 Z_CSR row points to 2.4.2."],
    ["Change in v1.6", "Owner BPD updated to BPD Catalogue v2.0: phone and CTI, chat, SMS, social media, walk-in, automatic interaction (SC-I08), interactions, knowledge, search, Agent Inbox, tasks, Customer Insights, business alerts (G12), supervisor mobile app and analytics use cases now name the new BPD-09 Agent Desktop, Channels and Contact Center; surveys name BPD-08. Case types, routing, service levels, statuses, catalogs, notes and library stay with BPD-03."],
    ["Change in v1.5", "§4.2.2 SMS: option SC-I07 – an inbound SMS creates the interaction and the case without an agent (go-live or Phase 2 open, IN-16 / IN-17); new §4.2.5 automatic interaction from case (SC-I08): measure first, build only if needed (IN-18); §9.3 integration package lists SC-I07 and SC-I08; Integration Register v1.2"],
    ["Change in v1.4", "§4.4 notes: note type ZMIG added for migrated CRM history; note type assignment as its own step with the rule per type (internal, update / delete rights, max count); note templates with Feature Activation Hub, apps and a template per case type; 4.4.1 note type assignment per business service (steps, standard types, assignment matrix); 4.4.2 UAT scenarios N01–N14 for notes; 4.4.2A where note templates are 'assigned' (object / channel type, business restrictions, roles, Feature Activation Hub; team restriction, naming convention, case-flow pointer); 4.4.3 end-to-end test (case creation, assignment, notes, templates, troubleshooting); 10.12 analytics: roles, custom stories, per-tenant rebuild, scope and limits, go-live story set, KPIs sourced outside SC V2; 10.12.1 analytics use cases AN01–AN28 (data, measures, users, decision, priority, prerequisites); 5.0.0 worked example service levels and service level determination (setup steps, proposed service levels, rules table, tests SLD-1 to SLD-9); 5.0.0A worked example case routing to team (setup, rules table, front / back-office decision, tests RT-1 to RT-6); 5.0.0B worked example case routing to employee (team vs employee, setup, example rules, risks, tests RE-1 to RE-4); development references restated on the master list D1–D9, G10–G12 (Development Register v1.0; S/4 alert logic = G12, letters = D3 / D7, CTI adapter = D8, S/4 events to ZBPM = D4, divisions in moves = G13 contingent); 5.0.0JA filled-in alert catalogue A01–A12 (messages, colour, entities, S/4 source logic, links, roles, owners, agent action, priority link) and deferred alerts; 5.0.0SA business units 2025–2026 features, unit matrix and team change governance (7 releases, unit matrix, team change and tenant rules, review points, BU09–BU15, steps 9–16, BUT-9 to BUT-15, decisions); 5.0.0RA number ranges utilities objects, ID map and tenant refresh (contract account / premise range July 2026, S/4 ownership, ID map, refresh and import rules, review points, NR09–NR14, steps 9–14, NRT-9 to NRT-13, decisions); 5.0.0R review point 2 corrected; 5.0.0QA case types 2025–2026 features applied (17 releases, default type by role, lock / auto-submit approval, ZCMP additional catalog, auto-complete input steps, change-project transport, sub-case copy, review points, TY16–TY23, steps 7–15, TT-15 to TT-21, decisions); 5.0.0H catalog rule and 5.0.0Q ZCMP item updated; 5.0.0PA priorities signals, channels, critical need and audit (priority vs escalation vs alert vs service level, priority by channel, critical-need gap, audit KPI, AI use, review points, PR11–PR18, steps 11–16, PRT-10 to PRT-15, decisions); 4.2.3 'priority High' corrected to Urgent; 5.0.0OA party roles 2025–2026 features (16 releases, communication with involved parties, service-order copy control, sub-cases, secondary org units, custom determination, transport, review points, PS11–PS20, steps 10–17, PST-11 to PST-19, decisions); 5.0.0NA case status approval status, customer view, S/4 alignment and monitoring (2026 features, Z3 vs approval status, customer status mapping, service-order alignment, Kanban / time-in-status / automation log, closure and retention, review points, SS12–SS20, steps 9–14, SST-12 to SST-18, decisions); 5.0.0MA case routing queue operation, migration and governance (beta per-case-type tables, Assign to Me, Agent Inbox, queue rules, case vs Zoom routing, migration mapping, routing KPIs, org-change governance, review points, CR13–CR20, steps 10–16, CRT-13 to CRT-18, decisions); 5.0.0LA service levels scope frame (three meanings and owners, channel coverage, regulatory deadline register, KPI definitions, customer commitments, governance, review points, SV13–SV20, steps 9–14, ST-13 to ST-18, decisions); 5.0.0KA calendars cross-system alignment, closures and personal calendar (move working-day calendar September 2025, five-system holiday list, unplanned closures, Calendar work centre / Groupware / Teams, employee working hours, review points, CA10–CA17, steps 9–14, CLT-1 to CLT-14 (calendar tests renamed from CT- to avoid the catalog clash), decisions); 5.0.0K review point 3 answered; 5.0.0JA business alerts placement, catalogue and governance (where alerts show, signals map, catalogue fields, rules, cutover timing, review points, BA13–BA20, steps G2–G4 / E6–E8 / I6, BT-11 to BT-17, decisions); 5.0.0IA forms scope and governance (release status, which tool when, catalogue status with HBL / CLM / NSV candidates, rules, review points, FM13–FM20, steps 11–18, FT-11 to FT-17, decisions); 5.0.0I release-status row; 4.8.5 Business Documents (SAP rules and caveats, not at go-live with reasons, Phase 2 candidates BD01–BD04, review points, use cases, go-live and pilot steps, BDT-1 to BDT-6, decisions); 4.8 and case-type rows point to 4.8.5; 4.8.4 Customer Insights detailed design (SAP rules, Customer Hub vs Insights, highlights, timeline configuration, Utilities Insights, review points, CI08–CI14, setup, TI-12 to TI-18, decisions); 4.8.3 Agent Inbox (SAP Help rules, personal list not team queues, user groups and entity types, cutover timing, review points, AG01–AG10, setup, AGT-1 to AGT-9, decisions); settings card Agent Inbox In scope; 1.0, 4.8.1 and 13.0 references aligned; 4.8.2 surveys (native module vs customer feedback, survey-like needs, review points, SY01–SY08, setup, SYT-1 to SYT-5, decisions); 4.8 surveys row points to 4.8.2; 4.8.1 tasks detailed design (SAP rules, when to use a task, categories ZCB / ZDC / ZFU / ZQA / ZRG / ZMG, rules, review points, TK07–TK12, setup, TI-5 to TI-11, decisions); 4.8 step 1 and TK03 aligned; 5.0.0AK appointments office meetings only (SAP rules, scope by need, rules, review points, AM01–AM10, setup, AMT-1 to AMT-7, decisions); TR24 office appointment confirmation added to 4.3.3; 4.8 / 4.9 rows point to 5.0.0AK; 5.0.0AJ visits not used (SAP rules, visit-like needs and where they run, review points, VS01–VS08, setup, VST-1 to VST-4, decisions); 4.9 visits row and settings card point to 5.0.0AJ; settings cards Phone Calls / Chat / In-Person aligned with 4.2.0–4.2.4; 4.2.4 in-person interactions (SAP rules, walk-in scope, types ZWLK / ZPAY / ZAPT / ZVID / ZEVT, commercial walk-in rule, ID and payment rules, WI01–WI12, setup, WIT-1 to WIT-8, decisions); 2.x / 4.9 / 4.10 in-person rows point to 4.2.4; 4.2.0 phone calls end-to-end (SAP rules, Zoom call flow, CAD mapping, wrap-up, review points, PC01–PC14, setup, PCT-1 to PCT-12, decisions); 4.2 call results extended; 4.9 phone row points to 4.2.0; 4.5.2B letters (SAP letter interactions, flows, CSR letter catalogue L01–L13 working list, review points, LR01–LR12, setup, LRT-1 to LRT-9, decisions); 4.5, 4.5.3 and 4.10 letter rows point to 4.5.2B; 4.2.3 social media (SAP rules, no module, manual hand-off from City Communications, future messaging apps, review points, SN01–SN10, setup, SNT-1 to SNT-6, decisions); 4.2.1 messaging-apps row points to 4.2.3; 4.2.2 SMS (SAP rules, where SMS lives, Phase 2 Zoom two-way design, review points, SM01–SM10, setup, SMT-1 to SMT-9, decisions); 4.2.1 / 4.9 SMS rows point to 4.2.2; 4.2.1 chat and messaging (SAP rules, Zoom web chat scope, channel design, review points, WC01–WC12, setup, WCT-1 to WCT-11, decisions); 4.2 names Zoom (connector open); 4.9 chat rows point to 4.2.1; 1.0 release alignment with SAP What's New to December 2026 (required / recommended actions, design impact by area, release routine); e-mail sections updated (restriction and recipient language GA, template visibility, reply-to, Cc / Bcc, Exchange OAuth, multiple-channel behaviour, cross-object reference, hyperlink attachments); AI admin apps, SharePoint knowledge mashup, change-project transport of case types, Agent Inbox and approval e-mail channel aligned; 4.3.2 e-mail channel design and 4.3.3 template catalogue (SAP rules, 5–6 channels, TB01 / TS01 / TA01–TA02 / TR01–TR23, template rules, review points, EM09–EM16, setup, ET-5 to ET-13, decisions); 4.3 and 4.5.2 A2 point to 4.3.3; 5.0.0AI service quotes (go-live not used, Phase 2 option for new-connection quotes via S/4 MSQ1; SAP rules, needs, review points, use cases SQ01–SQ05, go-live and Phase 2 steps, tests SQT-1 to SQT-5, decisions); settings card points to 5.0.0AI; 5.0.0AH service orders (SAP rules, NNWW order types by case type, settings, replication / cancel chain, review points, use cases SO01–SO11, tests SOT-1 to SOT-11, decisions); 8.1 points to 5.0.0AH; 5.0.0AA aligned (products in scope, price determined by S/4); settings card Products In scope; 5.0.0 service level determination row 1 added (ZINC + MF_INC_PLANNED → SL-STD; table now 10 rows, references renumbered, test SLD-1a); 5.0.0G catalog additions from 5.0.0AA–AG (RG_WQL_FLUSH, MF_INC_PLANNED with new SL row above row 1, MF_MTR_EXCH and wave categories, MF_NSV_HYDRANT, MF_FLD_REWORK, CA_INF_SLCOVER, MF_INC_HYDRANT; SC10–SC13, CT-8 / CT-9); 5.0.0AB hydrant meter → ZNSV / MF_NSV_HYDRANT; 5.0.0AG maintenance plans not used (no SC V2 settings, utility PM in S/4 EAM / Cityworks, planned-work awareness via alert / Library, use cases MP01–MP06, tests MPT-1 to MPT-4, decisions); 5.0.0J gains planned-work alert; 5.0.0AF warranties not used (SAP rules, prerequisites out of scope, warranty-like needs and handling, use cases WA01–WA04, tests WAT-1 to WAT-4, decisions); 8.1 webhook row points to 5.0.0AF; 5.0.0AE product installation points not used (SAP rules, name clash with IS-U installation, Global Search, migration mapping, use cases IP01–IP05, tests IPT-1 to IPT-4, decisions); settings card points to 5.0.0AE; 5.0.0AD functional locations not used (SAP rules, network assets in asset system, ZINC location / asset fields, GIS mashup option, use cases FL01–FL06, tests FLT-1 to FLT-6, decisions); settings card points to 5.0.0AD; 5.0.0AC installed bases not used (SAP rules, IS-U technical objects instead, CRM IBase mapping, Global Search, use cases IB01–IB05, tests IBT-1 to IBT-5, decisions); settings card points to 5.0.0AC; 5.0.0AB registered products not used (SAP rules, candidates and where they live, backflow as future option, use cases RP01–RP06, tests RPT-1 to RPT-5, decisions); settings card points to 5.0.0AB; 5.0.0AA products (SAP rules, SERV-only scope, replication, value mapping, read-only roles, review points, use cases PR01–PR08, tests PRT-1 to PRT-7, decisions); 8.2 and settings card Products point to 5.0.0AA; 5.0.0Z plants (SAP rules, minimal scope, SERV products, S/4 planning plant, use cases PL01–PL05, tests PLT-1 to PLT-5, decisions); 2.3 plant step and S002 point to 5.0.0Z; 5.0.0Y territories not used (where they appear, why not, alternatives, use cases TR01–TR05, tests TRT-1 to TRT-4); 13.0 Territories card points to 5.0.0Y; 5.0.0X employees (SAP rules, field proposal, joiner / mover / leaver, review points, use cases EM01–EM10, tests EMT-1 to EMT-9, decisions); 2.3 employees step points to 5.0.0X; 5.0.0W service organization and service units (structure rules, units with managers, approvals by reporting line, review points, use cases SV-O01–SV-O09, tests SOG-1 to SOG-9, decisions); 2.3 row points to 5.0.0W; 5.0.0V sales organization technical (structure rules, scope, restrictions, mapping, use cases SO01–SO06, tests SOT-1 to SOT-6, decisions); 2.3 row points to 5.0.0V; 5.0.0U divisions utilities and sales (move wizard categories, G13 (contingent) options, case Division field, use cases DV01–DV08, tests DVT-1 to DVT-8, decisions); 5.0.0T points to 5.0.0U; 5.0.0T distribution channels, divisions and sales area (technical only, S/4 alignment, org model, utilities divisions, use cases DCH01–DCH06, tests DCT-1 to DCT-6, decisions); 2.3 step points to 5.0.0T; 5.0.0S business units (case type availability, form admin, access restrictions, review points, use cases BU01–BU08, tests BUT-1 to BUT-8, decisions); 5.0.0Q / 5.0.0H point to 5.0.0S; 5.0.0R number ranges (SAP rules, BP / case / service-order proposal, legacy case ID, review points, use cases NR01–NR08, tests NRT-1 to NRT-8, decisions); BP and case-type number-range lines point to 5.0.0R; 5.0.0Q case type build sheet (SAP rules not in 5.0.0H, per-type settings matrix, inconsistencies, use cases TY11–TY15, tests TT-10 to TT-14, decisions); 5.0.0H points to 5.0.0Q; 5.0.0P priorities (4 fixed codes, definitions, review points, use cases PR01–PR10, tests PRT-1 to PRT-9, decisions); 'High' corrected to 'Urgent' in 5.0.0 / 5.0.0L; 5.0.0O party roles and schemas (SAP rules, case roles incl. Z01–Z04, service-order schema, review points, use cases PS01–PS10, tests PST-1 to PST-10, decisions); 5.1 party schema line points to 5.0.0O; 5.0.0N status dictionary and schemas (SAP rules, 11–12 entries, ZA / ZF / ZR with Z2 / Z5 in ZR, optional Z8 Cancelled, review points, use cases SS01–SS11, tests SST-1 to SST-11, decisions); 5.1 schema line updated; 5.0.0M case routing end-to-end (sources, party consistency, rule versions, operations, use cases CR01–CR12, tests CRT-1 to CRT-12, decisions); party schema line points to 5.0.0M; 5.0.0L service levels full design (milestones, SL-STD-H variant, status behaviour, alerts, use cases SV01–SV12, tests ST-1 to ST-12, decisions); 5.0.0 rule table to 9 rows; 5.0.0K worked example calendars (settings and SAP rules, 5 calendars, review points, use cases CA01–CA09, setup, tests CT-1 to CT-8, decisions); 4.14 Global Search (entities and limits, scope, field budget, use cases GS01–GS10, setup, tests GT-1 to GT-10, decisions); 3.1 duplicate check (flavours, SAP rules, scope, field proposal, use cases DC01–DC09, setup, tests DT-1 to DT-9, decisions); 5.0.0J worked example business alerts (external / internal, SAP rules, 15 alerts, review points, use cases BA01–BA12, setup, tests BT-1 to BT-10, decisions); 5.1 internal alerts line points to 5.0.0J; 5.0.0I worked example forms (SAP rules, 7 forms, review points, use cases FM01–FM12, setup, tests FT-1 to FT-10, decisions); 13.0 settings cards applicability (55 cards, reasons for not-relevant cards; detail in Add-On workbook v1.2); 4.13 notifications (types, related channels, scope and notification list, use cases NT01–NT12, setup, tests NF-1 to NF-9, decisions); 4.12 Library (features and limits, scope, access model, use cases LB01–LB10, setup, folder structure, tests LT-1 to LT-9, decisions); 4.11 knowledge base (options, restrictions, scope, use cases KB01–KB10, setup A/B/C, tests KT-1 to KT-7, decisions); 4.4 knowledge provider per 4.11 decision; 4.10 interactions (building blocks, scope per type, use cases IN01–IN12, 13-step setup, tests IT-1 to IT-8, decisions); 4.1 in-person types aligned; 4.9 interaction channels, calendars and service objects (phone calls, chat, in-person, calendars, visits, functional locations, installation points; use cases IC01–IC10; setup; tests CH-1 to CH-6); 5.0.0H worked example case types (rules, when to create, step types, phases, 16-type flow table, review points, use cases TY01–TY10, setup, tests TT-1 to TT-9, decisions); 4.5.2A S/4 correspondence and D3 / D7; 4.6 mobile settings catalog; 4.4 notes touchpoints; 7.2 CPI package deployment; 7.3 value mapping and code lists; 10.12 analytics troubleshooting; ZFLD status note; letter count reconciled; 5.0.0G worked example service catalogs (SAP rules, scope, proposed structure, design rules, use cases SC01–SC09, setup, governance, tests CT-1 to CT-7, decisions); ZINC notification via outage tool / portal; 4.3.1 e-mail limits, deliverability, use cases EM01–EM08, tests ET-1 to ET-4; 4.8 tasks (TK01–TK06), Customer Insights (CI01–CI07), Business Documents (phase 2), Surveys (out of scope), tests TI-1 to TI-4; 5.0.0F Feedback step for per-case-type control; 2.4.1 worked example users, roles and access (areas, transport, case access rule, use cases UC01–UC12, setup, tests UR-1 to UR-10, decisions; Z_CSR case access aligned); 4.7 Data Administration (areas, attachment types ZPHO–ZLNK, settings, MIME allow / block, sensitive documents, use cases DA01–DA09, setup, tests DT-1 to DT-8, decisions); 6.1 worked example extensibility (tools and limits, transport rules, use cases EX01–EX12, configuration order, risks, tests EXT-1 to EXT-8); Feedback line aligned with 5.0.0F; 4.6 mobile app for supervisors only (scope by user group, setup, decisions, tests MO-1 to MO-5); 4.5 output management (scope by output type, use cases OM01–OM13, e-mail templates, S/4 letters via D3 / D7, main / form templates, decisions, tests OT-1 to OT-6); 5.0.0C worked example case auto creation monitoring (steps, typical causes, daily / cutover / hypercare routine, tests AC-1 to AC-4); 5.0.0D worked example approvals (features, setup, approval processes incl. ZADJ amount bands with Run All Steps, risks, tests AP-1 to AP-8); 5.0.0F Business Flow overview and feedback flow (use cases FB01–FB05, rules, setup, tests FF-1 to FF-5, decisions); 5.0.0E worked example autoflow (rule types, actions, limits, rule logs, proposed rules, tests AF-1 to AF-6); corrections: 5.0.0A re-routing is tested instead of an autoflow (no re-route action), 5.0.0D Z3 via Assignment step, 5.1 autoflow line; 5.0.1 worked example case type ZADJ with catalog categories, flow and determination rules"],
    ["Release baseline", "SAP What's New for SAP Service Cloud Version 2 to 10 December 2026 (valid-as-of up to January 2027) – impact and required actions in 1.0"],
    ["Change in v1.3", "New chapter 14 – detailed AI configuration from the AI repository: every Predictive AI entry and Generative AI scenario with a utility model example and its configuration screens, the proposed utility models (Model Build Workbook), the AI configuration worksheet, e-mail drafter prompts, BIE catalogue, AI roles and services, and the proposed AI agents; AI and analytics screens placed under the chapter 10 steps. "
     "Screenshot of every captured configuration screen added below its configuration step (chapters 2–10) or below its settings table (chapter 13); screens come from an SAP training tenant and show where to configure, not the client's values"],
    ["Change in v1.2", f"Aligned with the SAP Service Cloud V2 System Settings Configuration Workbook {SR.WB_VER} and Configuration Reference {SR.REF_VER}: new chapter 13 lists every in-scope system setting and the detailed utilities, case, integration and AI guidance per configuration area, adapted to the NNWW codes"],
    ["Change in v1.1", "Scope basis updated to BPD Catalogue v1.3 (8 consolidated BPDs with SAFe epics and stories) and BPD Workshop Pack v1.1"],
    ["Scope basis", "NNWW SCv2 Functional Scope by Model v1.1 (9 in scope, 3 limited, 4 out); Solution Design v1.1; Case Management and Extensibility Design v1.1; BPD Catalogue v1.3; BPD Workshop Pack v1.1"],
    ["SAP references", "SG = Solution Guide for SAP Service Cloud Version 2 (Jan 2026); AO = Add-On for Utilities (Jan 2026); IL = SCv2 Utilities Integration with SAP S/4HANA (Jan 2026); SI = SCv2 Integration Guide for SAP S/4HANA (Sep 2026); MS = SAP S/4HANA Maintenance Service for Utilities cookbook (S/4HANA 2023 reference edition, applied to the S/4HANA 2025 target). Page numbers follow each reference."],
    ["Path convention", f"'{AS}' means User Menu › System Settings › All Settings ›. S/4 transactions are in capitals (SOAMANAGER, DRFIMG). CPI = SAP Cloud Integration in SAP Integration Suite."],
], [1.4, 5.6], size=8.2)

# ================================================================ 0 overview
D.h("1. Landscape and Configuration Sequence", 1)

D.h("1.0 Release alignment – SAP What's New (June 2025 to January 2027)", 2)
D.body("This version is aligned with the SAP 'What's New in SAP Service Cloud Version 2' list (774 entries, valid-as-of June 2025 to January 2027; 746 info only, 15 required, 10 recommended). The Solution Guide and Add-On guide editions used elsewhere are January 2026; where a later release changes a rule, the newer behaviour applies and the affected section is updated or flagged 'verify'.", "Basis:")
D.table(["Valid as of", "Action", "Item", "NNWW impact", "Section"], [
    ["2025-12 → 2026-10", "Required", "Utilities SAP Notes per release: 3692268, 3714781, 3738238, 3749764, 3761109, 3776979, 3788403, 3807009, 3840770 (earlier 3661530, 3675670); updated utilities integration flows", "Basis team implements in S/4 in the listed order; Integration team re-copies / updates the utilities iFlow packages each release; regression test of the utilities scenarios", "7.x, 11"],
    ["2026-10-23", "Required", "Validations for Utilities Sales Process (S/4-based process validation layer)", "Applies to the move / sales process; decide which S/4 validations run at move-in / move-out / transfer; test with G13 (contingent)", "5.0.0U, 7.x"],
    ["2026-10-01", "Required", "Recurring schedules for asynchronous outbound configurations limited to employee replication", "No scheduled outbound jobs except employee replication – event-based or S/4-pull integrations only", "7.x, 5.0.0X"],
    ["2026-09-22", "Required", "AI configuration apps redesigned; ML Scenario Management, Generative AI Service and ML Generative AI Admin Settings deprecated", "Use the new AI configuration apps in the AI admin role; update role design", "2.4, 3.1, 10, 14"],
    ["2026-07-14", "Required", "REST APIs: maximum page size 999 for collection GET ($top)", "Integration, portal and reporting calls must page", "7.x, 8"],
    ["2027-01-31", "Required", "Scheduled employee replication initial load (S/4HANA Cloud Public Edition only)", "Not relevant – S/4HANA 2025 Private Cloud", "–"],
    ["2025-06-13", "Required", "SharePoint no longer supported as an iframe mashup knowledge base", "Knowledge from SharePoint needs a custom integration flow (widget method)", "4.11"],
    ["2026-05-07", "Recommended", "Business Information Extraction: category level 1 separator '#' instead of '-'", "Set '#' before enabling GenAI categorization", "5.0.0G, 10"],
    ["2026-10-23", "Recommended", "Decimal number input must match browser locale separator", "US locale – train / check browser settings", "Training"],
    ["2026-09 / 2026-08", "Recommended", "Utilities: grouping contracts by premise, multi-actions in sales contract list, 18 new enhancement points", "Use defaults; enhancement points as an alternative to custom iFlow logic", "6.1, 7.x"],
    ["2026-04-09", "Recommended", "Enhanced Change Project (new type, UI)", "Use for all transports", "2.1"],
], [0.8, 0.7, 2.0, 2.6, 0.9], size=5.8)
D.body("Functional changes that alter the design (generally available unless marked RA = restricted availability, request from SAP):", "Design impact:")
D.table(["Area", "What's New (month)", "Effect on this guide", "Section"], [
    ["E-mail", "Access restriction by channel organization GA (2026-02); recipient-language templates for autoflow GA (2026-02); unassigned templates / channels / e-mails hidden from restricted users (2026-04); block senders / domains (2026-02/05); reply-to address per outbound channel (2026-09); Cc / Bcc in autoflow e-mail rules (2026-09); multiple-channel and Bcc independent (2026-07); Exchange Online duplicate handling (2026-06); first-channel case type (RA); SMTP OAuth for Exchange Online (RA); failure notification (RA); reprocess many (2026-09); e-mails in change project (2026-02); hyperlink attachments removed (2026-08)", "Tickets removed for restriction and Spanish; template visibility rule changed; MTA option City Exchange Online with OAuth; multiple-address behaviour to verify", "4.3–4.3.3"],
    ["Templates", "Cross-object reference in Case templates for autoflow (GA 2026-12-10); date / time / number formatting (2026-03); subject placeholders in autoflow (2025-07); branding selection hidden if none exists (2026-03)", "Test service-order date in TR05 via cross-object reference before building the extension-field fallback", "4.3.3"],
    ["Approvals", "Approval / rejection reasons (2026-06); auto approve / reject after 1 h–10 days (RA); own channel for approval e-mails (RA); auto-submit case approval step (2026-08); lock cases awaiting approval (2026-03); approval status in case header and as autoflow trigger (2026-01)", "ZADJ: rejection reasons list, auto-submit, lock while pending; no automatic approval for adjustments", "5.0.0D"],
    ["Cases", "Data retention rules by case type (2026-05) and by category (2026-03); e-mails no longer thread to irrelevant cases (2025-11); multiple catalogs per case type (2026-04); copy settings for copy / sub-case (2026-10); create appointment from action step (2026-03); default case type by role (2025-12); note templates (RA 2025-12); forms integration GA (2025-12); case consistency check (2026-04); routing rule tables (beta 2025-07)", "Retention per case type (ZWQL / ZCMP longer); catalog design may add a second catalog per type; default case type per role (CSR → ZBIL)", "4.7, 5.0.0G, 5.0.0H, 5.0.0Q"],
    ["AI", "Business Information Extraction for case type determination (2026-10), four category levels (RA), contract account entity extraction (RA), custom-field extraction (2026-01)", "Option to fill contract account and category from e-mail text instead of ML training wait", "10, 14"],
    ["Agent Inbox", "Generally available in all tenants (2026-10), admin settings for assignment types, side panel", "Personal worklist for back office and supervisors (cases, tasks, service orders); not team queues", "4.8.3"],
    ["Utilities – premise / account", "Number range for contract accounts and premises (2026-07); external links for premise / contract account (2026-10); HERE maps (2026-10); points of delivery (2025-06 → 2026-09); forced-out status (2025-12); AMI ping, voltage, reconnect, ping history (2025-06 → 2026-04); send invoice documents by e-mail (2026-05); bank data tab (2025-12); invoice reversal (RA), locks, deferrals, security deposit transfer (2026-07); SAC data sources (2026-04); tenant copy (2026-06); utilities code lists in change project (2026-02)", "Number ranges only if SC V2 creates premises (not planned); TR12 can use Send Invoice Documents; AMI functions for the AMI waves; manual date entry in contract account / premise expects dd/mm/yyyy (2026-09) – raise with SAP for US format and train", "5.0.0R, 4.3.3, 8"],
    ["Utilities – move / orders", "Work orders card in move processes (2026-10); create / edit service orders for a premise via meter or device location (2026-07); premise address on replicated service orders (2026-04); consent switch for terms (2026-08); working day calendar in moves (2025-09); case category mapped to CCTXT (2026-09)", "Service orders can start from the premise as well as the case; clarification-case category texts from CCTXT", "5.0.0AH, 5.0.0U"],
    ["Platform", "Automation log for autoflow and case actions (2026-02); autoflow loop detection (2026-04); manual retry (2026-02); bulk-operation control (RA); scheduling option 'On' (RA)", "Add automation log to the monitoring routine", "5.0.0E, 5.0.0C"],
], [0.9, 3.0, 2.2, 0.9], size=5.6)
D.body("Customer returns, sales quotes / orders, leads, opportunities, financial services delivery, IBAN bank data, visits, target plans and Microsoft Teams items – no NNWW impact (out of scope per 13.0).", "No impact:")
D.table(["#", "Release routine", "Owner"], [
    ["1", "Download What's New each release; filter Required / Recommended and the areas Utilities Contact Center, Cases, Communication Channels, Templates, Integration", "SC V2 lead"],
    ["2", "Implement the utilities SAP Note in S/4 in the stated order; update utilities iFlows", "Basis / Integration"],
    ["3", "Request restricted-availability features only after a decision", "SC V2 lead"],
    ["4", "Regression test: e-mail to case, autoflow e-mails, approvals, move-in / out, service order replication", "Test lead"],
    ["5", "Update this guide and the configuration workbook", "SC V2 lead"],
], [0.3, 5.0, 1.7], size=6.4)
kv(["Layer", "DEV", "QA / Test", "PRD"], [
    ["SAP Service Cloud V2 + Utilities add-on", "SCv2 development (source)", "SCv2 test (target)", "SCv2 production (target)"],
    ["SAP Integration Suite", "Tenant 1", "Tenant 2", "Tenant 3"],
    ["SAP S/4HANA Utilities (Cloud Private Edition)", "S/4 DEV", "S/4 QAS", "S/4 PRD"],
    ["SAP Cloud Identity Services (IAS)", "Federated to City directory (AD / Entra ID) – one IAS tenant per tier as licensed", "", ""],
], [2.6, 1.5, 1.5, 1.4], size=8)
D.body("Configure in this order – later phases depend on earlier ones:")
kv(["Phase", "Content", "Section", "Depends on"], [
    ["1 Foundation", "Change project, go-live flag, system preferences, Feature Activation Hub, org structure, roles, users, IAS / SSO", "2–3", "Tenant provisioning"],
    ["2 Customer model", "BP code lists, relationships, identification, duplicate check, contacts, number ranges", "4", "1"],
    ["3 Integration base", "Cloud Connector, certificates, CPI packages, S/4 SOAMANAGER, communication systems / configurations, value mapping", "10", "1; S/4 notes and CVI"],
    ["4 Utilities add-on", "S/4 notes and proxies, code-list import, move settings, adaptation, alerts, object search, audit log", "8", "3"],
    ["5 Initial load", "Contract accounts → technical objects → business partners; products", "10.8", "3, 4"],
    ["6 Channels and desktop", "Agent desktop, timeline, CTI, e-mail, knowledge base, notes, attachments, library", "5", "1, 5"],
    ["7 Case management", "Catalogs, statuses, case types, SLAs, routing, autoflow, approvals, forms, alerts", "6", "5, 6"],
    ["8 Service orders", "SCv2 service order code lists, value mapping, S/4HANA Service (MSO → PM), integration", "9", "3, 5"],
    ["9 Extensions, AI, analytics", "Extension fields, custom logic, page layouts, mashups, GenAI, SAC stories", "7, 11", "7, 8"],
    ["10 Go-live", "Transports, data migration, go-live flag, monitoring", "12", "All"],
], [1.3, 3.5, 0.7, 1.5], size=7.6)

# ================================================================ 2 foundation
D.page_break()
D.h("2. Tenant Foundation", 1)
D.h("2.1 Change project (transport between tenants)", 2)
steps([
    ("Enable change project", "Role: add sap.crm.service.changeProjectService; app changeProjectApp", "Admin role in all three tenants", "SG 806"),
    ("Set system types", f"{AS} Change Project Administration", "DEV = Source; TEST and PRD = Target", "SG 806–807"),
    ("Initial load per service", "Change Project › Trigger Initial Load", "Run once per service in DEV; publish, transport, publish in target", "SG 808–809"),
    ("Change cycle", "Change Project › Create New Project (checkout)", "One project per sprint; transport Extensibility Administrator and Roles first", "SG 809–812"),
    ("Items not transported", "—", "Custom logic, code-list restrictions, custom services, language adaptation, and any entity not listed as supported (e.g., org structure, case types) – re-key from this guide's workbook or load with Data Import", "SG 811–812"),
])
D.h("2.2 System preferences and Feature Activation Hub", 2)
steps([
    ("Appearance and branding", f"{AS} System Preferences › Appearance and Behavior", "NNWW logo and login image; auto sign-out 1 hour (CSR role may use longer)", "SG 49–52"),
    ("Language, region, currency", f"{AS} System Preferences › Language, Region, and Currency", "English (US), USD, time zone America/New_York, country US", "SG 52–54"),
    ("Content Security Policy", f"{AS} System Preferences › Content Security Policy", "CTI provider domain (script / frame source); S/4 Fiori and Sentryx hosts for mashups", "SG 797"),
    ("Feature Activation Hub", f"{AS} System Preferences › Feature Activation Hub", "Activate: Utilities – Invoice Reversal; Utilities – Force Out Visibility; Note Templates. Activation is irreversible – test in DEV", "SG 54–55; AO 23, 32"),
    ("WalkMe", f"{AS} System Preferences › WalkMe", "Enable WalkMe for SAP CX (licensed, 100 users)", "SG 56–57"),
    ("Go-live date", f"{AS} Tenant Configuration › Tenant Go-Live", "Set in PRD only on go-live day (no future dates)", "SG 193"),
])
D.h("2.3 Company and organisational structure", 2)
D.body("Build top-down; every unit needs Valid From, and child validity must sit inside the parent's (SG 63–67). The service units double as routing teams.")
kv(["Org unit", "Functions", "Purpose"], [
    ["Newport News Waterworks", "Company", "Top node; creates the company BP and currency"],
    ["NNWW Service Organization", "Service Organization", "Owner of cases and service orders; maps to the S/4 service organisation for service-order replication; managers on every unit (5.0.0W)"],
    ["NNWW Sales Organization (technical)", "Sales Organization", "Only for the sales area required on service orders (sales org / distribution channel / division as in S/4) – no employees, no sub-units (5.0.0V)"],
    ["Customer Service Center; Billing; Credit & Collections; Metering & AMI; Field Services Dispatch; Water Quality; Cross-Connection Control; Engineering / New Service; Supervisors", "Service (service unit)", "Routing teams (proposal – align with NNWW organisation)"],
], [2.6, 1.5, 2.9], size=7.6)
steps([
    ("Create org units", f"{AS} Company › Organizational Structure", "As above; addresses from NNWW", "SG 63–66"),
    ("Assign employees and managers", "Org unit › Employees tab", "One primary unit per employee; supervisors as managers", "SG 67"),
    ("Employees", f"{AS} Company › Employees", "Working-day calendar NNWW, time zone ET, working hours; Employee ID = HR number, minimal personal data (5.0.0X)", "SG 69–72"),
    ("Distribution channel and division", f"{AS} Company › Distribution Channel / Divisions", "Mirror S/4 values used by service orders – one channel, one division, technical only (5.0.0T)", "SG 73–74"),
    ("Plant", f"{AS} Company › Plant", "Replicated from S/4 only if products need plants (5.0.0Z)", "SG 68–69"),
])
D.h("2.4 Users, roles and security", 2)
kv(["Business role (proposal)", "Main services / apps", "Restriction"], [
    ["Z_CSR – Customer service representative", "Agent Desktop, Customer Hub, Accounts, Individual Customers, Contacts, Cases, Service Orders, Contract Account, Premise, Move Process, Financials, Knowledge Base", "Agent Desktop search and Create per 2.4.2. Read and write all cases (decision BPD-12 – see 2.4.1)"],
    ["Z_CSR_SENIOR / Z_SUPERVISOR", "As CSR + approvals, analytics stories, case reassignment", "Org unit: My Service Org"],
    ["Z_BILLING", "Cases, Contract Account, Financials (invoice reversal, manual posting), Premise", "Org unit: Billing"],
    ["Z_COLLECTIONS", "Cases, Contract Account, Financials, Locks, Payment Arrangements, AMI reconnect", "Org unit: Credit & Collections"],
    ["Z_METERING", "Cases, Premise (meter reads, AMI ping), Service Orders", "Org unit: Metering & AMI"],
    ["Z_FIELD_DISPATCH / Z_WATER_QUALITY / Z_NEW_SERVICE", "Cases, Service Orders, Premise", "Own org unit"],
    ["Z_ADMIN / Z_INTEGRATION_ADMIN", "Settings, Extensibility, Integration apps (communication systems, value mapping, message monitoring)", "Admin switch; unrestricted"],
    ["Technical roles", "API user for service orders (serviceOrderService read); communication users per system", "Unrestricted / no access"],
], [2.1, 3.3, 1.6], size=7.4)
steps([
    ("Business roles", f"{AS} Users and Control › Roles › Business Roles", "Create roles above; SKUs; services; restriction rules; app list; activate", "SG 204–208"),
    ("Utilities business services", "Role › Business Services", "contractAccountService, financialsService, moveIntegrationService, premiseService, commonIntegrationService, valueMappingService", "SG 215–234"),
    ("Security policy", f"{AS} Users and Control › Security Policies", "City password standard (fallback only – SSO is primary)", "SG 235–236"),
    ("IAS trust", f"{AS} Users and Control › IdP Configuration › Download Metadata; IAS › Applications › SAML 2.0", "Subject = e-mail; IAS federated to City AD / Entra ID", "SG 237–238"),
    ("Activate IdP", "Configure IdP › Trusted Identity Provider › Add", "Set Active and Default", "SG 237"),
    ("Business users", f"{AS} Users and Control › Users › Business Users", "One per employee (unique e-mail); assign roles. Decide on SCIM provisioning before any local users are created", "SG 198–199, 239–241"),
    ("CSRF mode", f"{AS} Users and Control › Settings", "Strict (change to None only if Microsoft Teams integration is adopted)", "SG 239, 753"),
])

D.h("2.4.1 Worked example – users, roles and access", 3)
D.body("Settings › Users and Control (Solution Guide §13) decides who can sign in, how, and what each person can see and change.")
D.table(["Area", "What it does", "Key rules"], [
    ["Users", "Business users (people), technical / API users, communication users (one scenario each), initial user (locked after provisioning)", "User validity is separate from employee validity – an employee end date does not end the login; password reset link 60 min"],
    ["Business roles", "Services (data), apps (screens) and work centres, assigned to users", "All services unrestricted by default; apps control screens, restriction rules control records; with two roles the more permissive wins; copying a role does not copy users"],
    ["Restriction rules", "Read / write limited by Myself, Employees reporting to me, Specific employees, My service organization, My organizational unit, Specific organizational unit, Territory, Sales data", "'Specific org unit' for customers needs the Trusted Authorization Unit field; rule types per service vary – verify"],
    ["Technical roles", "Authorisations for API / technical users", "Read unrestricted; write unrestricted or no access"],
    ["Security policies", "Password rules", "Fallback only when single sign-on is used"],
    ["IdP configuration", "SAML single sign-on", "Certificate warning 20 days ahead; 'Renew' stops SSO until the IdP is updated – plan as a change"],
    ["Settings", "CSRF mode; SCIM API for user provisioning", "Strict by default"],
], [1.4, 2.8, 2.8], size=6.4)
D.body("Business roles can be transported by change project, but not their user assignments and not Specific Employee / Org Unit restriction rules (SG 56.5.24). A role must exist in the target with the same ID, name and description before page layouts and assignment rules are imported. Maintain user assignments and PRD-specific restriction rules in each tenant.", "Transport:")
D.table(["Topic", "Approach"], [
    ["Sign-on", "SSO via SAP Cloud Identity federated to the customer directory; password login only for a break-glass admin"],
    ["Provisioning", "Decide SCIM (automatic joiners / leavers) or manual before any local user is created"],
    ["Roles", "As 2.4"],
    ["Data access", "Customers: read for all. Cases: see rule below. Settings, extensibility, integration: admins only"],
    ["Integration users", "One technical / communication user per system (S/4, Integration Suite, portal, IVR); certificate or OAuth in PRD"],
    ["Separation of duties", "No CSR or back-office user holds admin; admins use a separate admin user"],
    ["Audit", "Audit log retention 14 months (4.7); quarterly role review"],
], [1.6, 5.4], size=6.6)
D.body("CSR: read and write all cases (a call-back note on a billing case is a write). Back office: read all; write 'My organizational unit' unless working across teams. Supervisors: 'Employees reporting to me' or 'My service organization'. Confidential cases (bankruptcy, legal, medical): standard rules restrict by person, org unit or territory – not by case category – so keep sensitive documents out of SC V2 and record only a flag (4.7, EX05). Verify the rule types the Case service offers.", "Case access rule:")
D.table(["ID", "Use case", "How"], [
    ["UC01", "New CSR joins", "Directory group → identity service → SCIM (or admin) creates user with Z_CSR; employee in org unit; SSO on day 1"],
    ["UC02", "CSR moves to Billing", "Role Z_BILLING and new org unit; routing team follows the org unit; open cases reassigned"],
    ["UC03", "Employee leaves", "Disabled in the directory → SCIM locks the user; user validity end date; supervisor reassigns open cases"],
    ["UC04", "Temporary supervisor cover", "Add Z_SUPERVISOR with validity end date; remove afterwards"],
    ["UC05", "Contractor / temporary staff", "Z_CSR + user validity end date; no Settings access"],
    ["UC06", "Supervisor sees team workload", "'Employees reporting to me' + analytics viewer role"],
    ["UC07", "Back office edits only own cases", "Case write 'My organizational unit'"],
    ["UC08", "Integration S/4 / Integration Suite", "Communication user per system; certificate / OAuth; no business role"],
    ["UC09", "Identity provider outage", "Break-glass admin with password login and strong policy; credentials held by customer IT"],
    ["UC10", "SSO certificate renewal", "Renew and update the IdP in one change window"],
    ["UC11", "Audit: who can approve adjustments", "Role report of approver roles + approval history"],
    ["UC12", "Quarterly access review", "Export users and roles; managers confirm; remove what is not needed"],
], [0.5, 2.0, 4.5], size=6.4)
D.table(["#", "Step", "Note"], [
    ["1", "Org units, employees, managers (2.3)", "Approvals and 'reporting to me' depend on managers"],
    ["2", "Identity service: SC V2 application, SAML, subject = e-mail, federation", ""],
    ["3", "IdP configuration: download metadata, trusted IdP, Active + Default", "Test with one user before disabling password login"],
    ["4", "Security policy: strong policy for break-glass admin; password login off for others", "Verify per-policy option"],
    ["5", "SCIM setup or manual user procedure", "Decision first"],
    ["6", "Business roles: services, apps, restriction rules, activate", "Recreate in TEST and PRD"],
    ["7", "Technical / communication users per integration", "Integration Guide"],
    ["8", "Business users: roles; validity dates for temporary staff", ""],
    ["9", "CSRF Strict", ""],
    ["10", "Runbook: joiner / mover / leaver, quarterly review, certificate renewal", ""],
], [0.3, 4.2, 2.5], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["UR-1", "CSR signs in with SSO", "Agent screens; no Settings"],
    ["UR-2", "CSR adds a note to a billing case", "Allowed (if write-all approved)"],
    ["UR-3", "Billing user edits a collections case", "Not allowed (restricted write)"],
    ["UR-4", "Supervisor opens team view", "Team cases and approvals visible"],
    ["UR-5", "User with two roles", "More permissive access applies – documented"],
    ["UR-6", "Locked / expired user signs in", "Refused; open cases visible to supervisor"],
    ["UR-7", "SSO off; break-glass admin signs in", "Password login works"],
    ["UR-8", "Integration user calls another scenario", "Refused"],
    ["UR-9", "Compare roles TEST vs PRD", "Identical per checklist"],
    ["UR-10", "Check audit log", "Logins and configuration changes recorded"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["SCIM or manual provisioning", "BPD-12 / customer IT"],
    ["Case write access for CSRs: all cases or team only", "BPD-12"],
    ["Final role list, services and apps", "BPD-12"],
    ["Break-glass admin holder and control", "BPD-12 / customer IT"],
    ["Validity rules for temporary staff; quarterly review owner", "BPD-12"],
], [4.6, 2.4], size=6.6)

D.h("2.4.2 Agent Desktop role settings – search, Create menu and interactions", 3)
D.body("What an agent can search, create and record on the Agent Desktop is not set on the Agent Desktop itself. It follows the business role (services, access, apps) "
       "and the page layout assigned to the role. Business design in BPD-09 v0.3, section 'Agent Desktop – front-office activities'. Solution Guide §7, §11.3–11.7, §13.2, §19, §34.7, §34.9.")
D.table(["Control", "What it controls on the Agent Desktop", "Where"], [
    ["Business services", "Without the service the entity is not in search, not in Create and not in the navigation", f"{AS} Users and Control › Roles › role › Details › Business Services"],
    ["Read / Write Access + restriction rule", "Restricted read: fewer records found. Restricted or no write: view only, no Create entry [test AD-6]. Two roles: the more permissive wins", "Same screen, Read Access / Write Access columns › Restriction Rule"],
    ["App list", "Screens and work centres of a service; switch an app off to remove the screen but keep the service", "Same role › App List"],
    ["Page layout + assignment rule", "Hidden search entities, Create entries, sections and fields for a group of users; the page layout wins over the main layout", f"{AS} Extensibility › Page Layouts; Start Adaptation changes the main layout only (SG 9.1) – whether a page layout's search and Create lists can be changed is to be tested (AD-15)"],
    ["Role-based attributes", "Field hidden, read-only or mandatory per role (e.g. contact reason)", f"{AS} Extensibility › Dynamic Property Rules › Role-Based Attributes"],
    ["Role-based code list restriction", "Values a role may pick (case types, contact reasons)", f"{AS} Extensibility › Code List Restrictions"],
    ["Mandatory services", "Search, Recent Items and Language cannot be removed – the search bar is always shown; limit its entities instead", "—"],
], [1.6, 3.2, 2.2], size=6.6)
D.body("Transport the business roles first (or create them with the same ID, name and description), then page layouts (Extensibility service) and assignment rules (Assignment Rules service). User assignments and Specific Employee / Org Unit rules are set in each tenant (2.4.1).", "Order:")
D.table(["Business role", "Search entities (Agent Desktop)", "Create entries", "Interaction services"], [
    ["Z_CSR", "Individual Customers, Accounts, Contacts, Contract Accounts, Premises, Cases", "Individual Customer, Account, Contact, Case, move-in / move-out / transfer, payment", "Phone, chat (+ messaging), e-mail, in-person"],
    ["Z_CSR_SENIOR / Z_SUPERVISOR", "As Z_CSR", "As Z_CSR", "As Z_CSR"],
    ["Z_BILLING", "Customers, Contract Accounts, Cases", "Case", "Phone (outbound), e-mail"],
    ["Z_COLLECTIONS", "Customers, Contract Accounts, Cases", "Case, payment", "Phone (outbound), e-mail"],
    ["Z_METERING / Z_FIELD_DISPATCH", "Customers, Premises, Cases, Service Orders", "Case, Service Order", "Phone (outbound), e-mail"],
    ["Z_WATER_QUALITY / Z_CROSS_CONNECTION / Z_NEW_SERVICE", "Customers, Premises, Cases", "Case; Individual Customer (Z_NEW_SERVICE)", "Phone (outbound), e-mail"],
    ["All roles – hidden", "Registered Products, Employees, Suppliers, Supplier Contacts, Installed Bases", "Registered Product, Functional Locations, Installed Base, Utilities Sales Contract", "—"],
], [1.6, 2.1, 2.0, 1.3], size=6.4)
D.body("Proposal – confirm in the BPD-09 workshop. Service Order for Z_CSR is open (question in BPD-09). Hidden entries follow the 'not used' decisions in 5.0.0AB (registered products), 5.0.0AC (installed bases) and 5.0.0AD (functional locations).", "Note:")
D.table(["Page layout – roles", "Search entities", "Create entries", "Customer Hub and side panel"], [
    ["PL_FRONT_OFFICE – Z_CSR, Z_CSR_SENIOR, Z_SUPERVISOR", "Individual Customers, Accounts, Contacts, Contract Accounts*, Premises*, Cases", "Individual Customer, Account, Contact, Case, move-in / move-out / transfer, payment", "Contract accounts with amount due, premises, open cases, timeline; side panel: Interaction Log, Knowledge, Live Activity Center"],
    ["PL_BILLING_COLLECTIONS – Z_BILLING, Z_COLLECTIONS", "Individual Customers, Accounts, Contract Accounts*, Cases", "Case; payment (Z_COLLECTIONS, from its role)", "Balance, payments, payment plans, billing and collections cases; premise and sales sections hidden; customer data read-only (write access)"],
    ["PL_FIELD_METERING – Z_METERING, Z_FIELD_DISPATCH", "Individual Customers, Accounts, Premises*, Cases, Service Orders", "Case, Service Order", "Premise, meter and installation from S/4, service orders and field cases; financial and sales sections hidden"],
    ["PL_SPECIALIST – Z_WATER_QUALITY, Z_CROSS_CONNECTION, Z_NEW_SERVICE", "Individual Customers, Accounts, Premises*, Cases", "Case; Individual Customer (Z_NEW_SERVICE, from its write access)", "Premise and the team's own cases (ZWQL, ZBKF, ZNSV); financial and sales sections hidden"],
    ["Main layout – Z_ADMIN, Z_INTEGRATION_ADMIN, any user without a rule", "Everything the role allows, minus the global hides", "Everything the role allows, minus the global hides", "Standard; holds the global hides for all users"],
], [1.7, 1.8, 1.7, 1.8], size=6.2)
D.body("* Utilities add-on entities – confirm in the tenant that they are offered as search entities (AD-15). A user gets exactly one page layout: the matching layout that is highest in the Page Layouts list; layouts are never merged (SG 11.5). "
       "Access is different: with two roles the more permissive access applies (SG 13.2.1). Field attributes apply to the entity in every layout; role-based attributes and code list restrictions (at most two per field) apply per role. "
       "Fallback if search or Create lists cannot differ per layout: global hides in the main layout, access per role, and one PL_BACK_OFFICE (decision AD-D3).", "Page layouts:")
steps([
    ("Business services per role", f"{AS} Users and Control › Roles › Business Roles", "Add services per the table above: account / individual customer / contact, case, contractAccountService, premiseService, moveIntegrationService, financialsService; service order only for Z_METERING / Z_FIELD_DISPATCH", "SG 13.2.2"),
    ("Interaction services", "Role › Business Services", "phoneService, chatService (apps chatInteraction and messageInteraction), emailService, in-person interaction service (Z_CSR); letter interaction service only if letters are logged (4.5.2B)", "SG 19.1.9–19.1.10"),
    ("Write access", "Role › Business Services › Write Access", "Unrestricted only where the role creates the entity; others Restricted or read-only", "SG 13.2.2"),
    ("Apps", "Role › App List", "Switch off apps of unused entities (registered products, installed bases, functional locations)", "SG 13.2.1"),
    ("Activate and assign", "Role › Assigned Business Users", "Activate the role; users sign out and in again", "SG 13.2.2"),
    ("Page layouts", f"{AS} Extensibility › Page Layouts", "PL_FRONT_OFFICE, PL_BILLING_COLLECTIONS, PL_FIELD_METERING, PL_SPECIALIST per the page layout table; fallback one PL_BACK_OFFICE (decision AD-D3)", "SG 11.4"),
    ("Assignment rules", "Page Layouts › Assign Rules", "One rule per layout, one condition group per business role (groups OR, conditions AND); order the list PL_FRONT_OFFICE, PL_BILLING_COLLECTIONS, PL_FIELD_METERING, PL_SPECIALIST", "SG 11.5"),
    ("Search entities", "Agent Desktop › User Menu › Start Adaptation › search bar › Edit › Section Items (Show Hidden Items)", "Hide Registered Products, Employees, Suppliers, Supplier Contacts, Installed Bases in the main layout (all users); per page layout only if AD-15 passes. Check with Sign In as Another User (SG 13.1.6.1)", "SG 11.13.2.4.1"),
    ("Create menu", "Agent Desktop › Start Adaptation › Create", "Hide Registered Product, Functional Locations, Installed Base, Utilities Sales Contract in the main layout (all users) if still shown after steps 1–4 [test AD-7]", "Adaptation"),
    ("Caller identification", "Agent Desktop › Caller Identification Configuration", "Individual Customer, Account, Contact on; Employee, Supplier, Supplier Contact, Lead off", "CTI guide"),
    ("Automatic interactions", "Agent Desktop › General Settings", "Open Agent Desktop; Create Activity from Interaction – Inbound and – Outbound", "SG 19.1.1"),
    ("Channels", "Agent Desktop › Live Interaction Widget Settings", "Zoom provider; phone, chat, SMS channels with unique IDs, Active (4.2.0–4.2.2)", "SG 19.1.3"),
    ("Interaction Log form", "Agent Desktop › Start Adaptation › Interaction Log › create form", "Show In-Person; contact reason (catalog 'Contact Reasons') visible; hide unused fields", "SG 19.1.9"),
    ("Contact reason mandatory", f"{AS} Extensibility › Dynamic Property Rules › Role-Based Attributes", "Contact reason mandatory for Z_CSR; widget interactions may ignore the form (KBA 3573613) – test AD-12, else report R4", "Contact Reporting guide"),
    ("Global Search", f"{AS} Search Admin Settings / Filter Configuration", "As 4.14; Installed Bases removed", "SG 7.1"),
])
D.table(["Test", "Steps (test user per role)", "Expected"], [
    ["AD-1", "Z_CSR: search a customer by name, phone, contract account ID and premise ID", "Found; Accept opens the Customer Hub"],
    ["AD-2", "Z_CSR: open the search entity list", "No Registered Products, Employees, Suppliers, Supplier Contacts, Installed Bases"],
    ["AD-3", "Z_BILLING: search a premise", "Not offered, or read only, as per the role table"],
    ["AD-4", "Z_CSR: open Create", "Individual Customer, Account, Contact, Case, move-in / out, payment; no Registered Product, Functional Locations, Installed Base"],
    ["AD-5", "Z_METERING: open Create", "Case and Service Order"],
    ["AD-6", "Role with read-only access to accounts: open Create", "Account not offered [records whether write access drives the menu]"],
    ["AD-7", "Role without the registered product service: open Create", "Registered Product not offered [records whether services drive the menu]"],
    ["AD-8", "User with Z_CSR and Z_BILLING", "Access: the more permissive of both roles; screen: one layout only – the highest matching layout in the Page Layouts list"],
    ["AD-9", "Inbound test call accepted", "Phone-call interaction created and linked to the identified customer"],
    ["AD-10", "Outbound click-to-dial", "Outbound interaction created"],
    ["AD-11", "No call: Interaction Log › In-Person, subject, reason, Save", "In-person interaction on the timeline with type ZWLK"],
    ["AD-12", "Save a widget interaction without a contact reason", "Blocked (if mandatory works) – else listed in report R4"],
    ["AD-13", "Open a customer, create a case without any interaction", "No interaction created (SC-I08 gap case)"],
    ["AD-14", "Z_BILLING user signs in (Sign In as Another User)", "PL_BILLING_COLLECTIONS shown; PL_FRONT_OFFICE unchanged for Z_CSR"],
    ["AD-15", "Open PL_BILLING_COLLECTIONS in adaptation; change its search list and Create list; check Contract Accounts / Premises as search entities", "Records whether search and Create lists can differ per layout (else fallback AD-D3)"],
], [0.6, 3.2, 3.2], size=6.4)
D.table(["Decision", "Where decided"], [
    ["AD-D1 Search entities per role (table above)", "BPD-09 workshop"],
    ["AD-D2 Create entries per role; Service Order for Z_CSR", "BPD-09 workshop"],
    ["AD-D3 One Agent Desktop for all or page layouts per team", "BPD-09 workshop"],
    ["AD-D4 Meter-number search (S/4 utilities object finder, SG §34.7)", "BPD-09 / BPD-06"],
    ["AD-D5 Contact reason mandatory and how it is enforced", "BPD-09 (K05)"],
], [4.6, 2.4], size=6.6)

# ================================================================ 4 customer model
D.page_break()
D.h("3. Customer Model and Master Data", 1)
steps([
    ("BP code lists", f"{AS} Business Partners › Industries, Titles, Legal Forms, Name Prefixes …", "Align with S/4 BP customising (value mapping for replicated codes)", "SG 243–247"),
    ("Relationship types", f"{AS} Business Partners › Relationships", "Z-types: Landlord–Tenant, Property Manager of, Authorised Party for, Critical-Need Contact for; mirror S/4 relationship categories", "SG 246–247"),
    ("Identification types", f"{AS} Business Partners › Identification Types", "Driver licence (masked), customer PIN; no full SSN stored", "SG 247"),
    ("Customer roles", f"{AS} Customers › Customer Roles", "Customer (default) – prospects not used", "SG 253"),
    ("Contacts", f"{AS} Contacts › Departments, Functions, VIP", "Property management, accounts payable; VIP for key accounts", "SG 287–288"),
    ("Duplicate check", f"{AS} Machine Learning › Generative AI › Duplicate Check (or Duplicate Check › Check Configuration)", "Rule-based check for Individual Customer, Account, Contact unless AI Units are licensed (only one flavour active) – detail in 3.1", "SG 544–545, 815–818"),
    ("Code-list restrictions", f"{AS} Extensibility › Code List Restrictions", "Validation Relevant = off for replicated fields to avoid load errors", "SG 254–256"),
    ("BP number range", f"{AS} Business Partners › Number Range", "Internal range for SCv2-created BPs, aligned with S/4 external range – number ownership decision in 5.0.0R", "SG 244"),
])

D.h("3.1 Duplicate check – scope, configuration and use cases", 2)
D.body("When an agent creates an Account, Individual Customer or Contact, SC V2 compares the entries with existing records and lists possible duplicates with a confidence score before saving; the agent decides (Solution Guide §52, §31.2.5).")
D.table(["", "Rule-based (Duplicate Check › Check Configuration)", "GenAI (Machine Learning › Generative AI › Duplicate Check)"], [
    ["Licence", "Included", "SAP AI Units; ticket CEC-CRM-ML; AI configuration apps per the September 2026 redesign (ML Scenario Management, Generative AI Service and ML Generative AI Admin Settings apps deprecated)"],
    ["Set-up", "Fields per entity; Minimum Match % and Weightage (0.1–10) for text fields; code-list fields (role, industry, country) act as filters", "Fields per entity; activation switch; test console"],
    ["Limits", "Scores not percentages (unbounded); no match explanation; method not disclosed", "Recommended by SAP for better results"],
    ["Admin role", "duplicateCheckService + DuplicateCheckAdmin", "GenAI service and app"],
], [0.9, 3.1, 3.0], size=6.4)
D.body("Only one flavour active per tenant; both have a test console (record ID → duplicates). After changing fields in the create screen the agent must Check for Duplicates again before saving.", "SAP rules:")
D.body("In scope for Individual Customer, Account and Contact. Customers come mostly from S/4 (replicated BPs) and from the move-in wizard; the check compares against SC V2 data, so replicated BPs are included. Legacy CRM duplicates are cleaned in data migration. "
       "Not described whether the check runs in the move-in wizard's new-customer step, on API / data import or replication – verify; if not in the wizard, agents search before a move-in (training rule). Agree whether SC V2 or S/4 BP duplicate check is the gate. "
       "Recommended flavour: rule-based unless AI Units are licensed for other features; GenAI also needs Privacy approval (customer data sent to the AI service).", "Scope:")
D.table(["Entity", "Fields (starting proposal – tune in TEST)", "Notes"], [
    ["Individual Customer (residential)", "Last name 85 % / weight 8; first name 70 % / 4; phone 100 % / 10; e-mail 100 % / 10; street 80 % / 5; house number 100 % / 6; postal code 100 % / 6", "Leave out Role (filter would hide matches); country filter US is fine"],
    ["Account (commercial)", "Name 80 % / 8; phone 100 % / 8; e-mail 100 % / 8; street 80 % / 5; postal code 100 % / 5; tax ID if stored 100 % / 10", "No Role"],
    ["Contact", "Last name 85 % / 8; first name 70 % / 4; e-mail 100 % / 10; phone 100 % / 8", "Property managers, accounts payable"],
], [1.6, 3.8, 1.6], size=6.4)
D.table(["ID", "Use case", "Result"], [
    ["DC01", "New resident starts service; agent creates the customer", "Existing customer with same phone / e-mail shown → reuse"],
    ["DC02", "Same name, different person", "Low score; agent checks address / phone, creates"],
    ["DC03", "Customer moves within the city", "Name + phone match → reuse BP; new address via the move"],
    ["DC04", "Commercial name spelt differently", "Fuzzy name + same phone"],
    ["DC05", "Property manager contact exists", "Contact duplicate → link existing"],
    ["DC06", "E-mail changed after the first check", "New check required before save"],
    ["DC07", "Landlord with several tenants", "Existing landlord found → relationship, not a new BP"],
    ["DC08", "Admin checks a suspicious record", "Test console lists duplicates"],
    ["DC09", "Duplicates found after go-live", "Master-data team merges in S/4 (no merge in SC V2)"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["R1", "Admin role: duplicateCheckService + DuplicateCheckAdmin", f"{AS} Users and Control"],
    ["R2", "Per entity: Activate; Configure fields (remove filtering Role / Industry); Minimum Match % and Weightage; Add Fields (tax ID); Save", f"{AS} Duplicate Check › Check Configuration"],
    ["R3", "Test console with migrated IDs and known duplicate pairs from cleansing; tune", "Check Configuration › Test Console"],
    ["R4", "Ensure the GenAI duplicate check is off", f"{AS} Machine Learning › Generative AI"],
    ["G1", "GenAI only: ticket CEC-CRM-ML; role service / app; activate per entity; test console; rule-based off; Privacy approval", f"{AS} Machine Learning › Generative AI › Duplicate Check"],
    ["P1", "Agent rule: search (contract account, phone, address) before creating a customer or starting a move-in", "Training"],
    ["P2", "Duplicates found later → master-data team → merge in S/4", "Process"],
], [0.4, 4.4, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["DT-1", "Create individual customer with an existing phone", "Duplicate with score"],
    ["DT-2", "Same name, different phone / address", "Low score or none"],
    ["DT-3", "Change e-mail after checking", "Save needs a new check"],
    ["DT-4", "Account name spelt differently, same phone", "Match"],
    ["DT-5", "Contact with existing e-mail", "Match"],
    ["DT-6", "New customer in the move-in wizard", "Check runs – or gap documented and trained"],
    ["DT-7", "Test console with a known pair", "Pair found"],
    ["DT-8", "Enable the other flavour", "Only one active"],
    ["DT-9", "Replicated S/4 BP vs new entry", "Replicated BP found"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Rule-based or GenAI (AI Units, Privacy)", "BPD-01"],
    ["Fields, % and weights per entity after tuning", "BPD-01 / data migration"],
    ["Gate system (SC V2, S/4, both); move-in wizard behaviour", "BPD-01 / BPD-02"],
    ["Merge process and owner", "S/4 master data"],
], [4.6, 2.4], size=6.6)

# ================================================================ 5 channels
D.h("4. Agent Desktop, Channels, Notes and Knowledge", 1)
D.h("4.1 Agent desktop and timeline", 2)
steps([
    ("General settings", f"{AS} Agent Desktop › General Settings", "Create activity from interaction – inbound and outbound; Open Agent Desktop", "SG 297–298"),
    ("Timeline", f"{AS} Timeline › Timeline Configuration", "Show case, service-order, e-mail, phone, move, payment events on account / individual customer / case", "SG 292"),
    ("In-person interactions", f"{AS} In-Person Interaction › Types", "Z-types: ZWLK Walk-in counter, ZPAY Cashier / kiosk, ZVID Video call if used (individual customers only) – see 4.2.4, 4.9 / 4.10", "SG 309–313"),
    ("Utilities agent desktop", "Adaptation of Agent Desktop", "Search by contract account and premise; Create › Move-In / Move-Out / Make Payment", "AO 49"),
])
D.h("4.2 Phone (CTI) and chat", 2)
steps([
    ("Provider", f"{AS} Agent Desktop › Live Interaction Widget Settings", "Zoom Contact Center (SOW; connector option open – ZQ01 / ZQ17 / ZQ18): provider name, ID, URL; channels Phone and Chat active; Identify Customer By ANI / contract account (Custom_1)", "SG 299–300, 310–311"),
    ("CTI configuration", "Phone Calls › CTI Configuration", "Provider URL; add provider domain to CSP script source", "SG 796–797"),
    ("Call results", "Phone Calls › Call Results", "Resolved, Case created, Callback required, Transferred, Abandoned, Wrong number, Voicemail left (4.2.0)", "SG 795–798"),
    ("CAD mapping", "Vendor adapter (D8)", "ANI, CustomerID, Custom_1 = contract account, Custom_2 = IVR intent, Custom_3 = IVR auth flag, RecordingId", "SG 333–345"),
])
D.h("4.2.0 Phone calls – end-to-end design", 3)
D.body("Solution Guide §18.1.3, §18.7.1 and §48 rules plus What's New:")
D.table(["Item", "Rule"], [
    ["Phone call object", "Inbound / outbound activities; list filters (my calls, last 7 / 30 / 365 days, direction, account, employee); quick view with subject, ID, direction, duration, account, contact, employee, start / end; calls can be logged manually or scheduled via tasks / appointments"],
    ["Roles", "phoneService + app …phoneservice.uiapp.phone; CTI: ctiService + apps …ctiservice.uiapp.cti (agents) and …uiapp.ctiAdmin (admins)"],
    ["Call results", f"{AS} Phone Calls › Call Results: code + description"],
    ["CTI", f"{AS} CTI › CTI Configuration (provider name, ID, URL) and provider domain as script source in Content Security Policy settings; live interaction widget channel Phone, unique ID, Active (≤5 providers)"],
    ["Events", "Notify – screen-pop, no activity; Accept – phone call activity with start time; End – end time and RecordingId; Transfer – hands the call over with its data"],
    ["Recording", "Recording and playback provided by the widget; SC V2 stores the link and sends a recordingPlayback payload"],
    ["Transcript", "What's New October 2026: CTI vendors send a phone-call transcript by API; transcripts feed the GenAI case summary"],
    ["Click-to-call", "Call button sends Direction OUT + number to the widget; outbound calls from case involved parties (November 2025 / April 2026), logged on the case timeline (May 2026); Microsoft Teams as alternative tool"],
    ["CAD", "CustomerID (BP), TicketID, Serial, ExternalID, Email, ANI, Custom_1–4 on Notify / Accept / Transfer – shown as-is; logic needs custom extensions"],
    ["Customer Hub", "Opens on Accept, loads the BP on a match; timeline, entities, knowledge pane, create case"],
    ["Other", "Catalog on phone calls (contact reason); note types; Data Import incl. initial load; phone calls in individual customer activity history (restricted availability, October 2026)"],
], [1.3, 5.7], size=6.0)
D.body("Core channel – about 9,571 calls / month on Zoom Contact Center and Zoom IVR (SOW; City voice standard Mitel). SC V2 is the agent desktop and record; Zoom does routing, IVR, recording and telephony KPIs.", "Scope:")
D.table(["Step", "System", "SC V2 result"], [
    ["1 IVR – menu, self-service (balance, payment, outage message), ID (contract account / phone), priority for water-quality / emergency", "Zoom IVR (+ S/4 lookups via Integration Suite)", "–"],
    ["2 Queue and route by intent / skill (Customer Service, Billing, Collections, Water Quality / emergency, Spanish)", "Zoom", "–"],
    ["3 Ring / screen-pop", "Zoom → Notify with CAD", "Live activity center shows ANI, contract account, intent, authentication flag"],
    ["4 Answer", "Accept", "Phone call activity; Customer Hub on the BP (Customer ID / ANI)"],
    ["5 Handle", "Agent", "Case, utilities actions (payment arrangement, move, meter read), notes, knowledge"],
    ["6 Transfer / conference", "Zoom Transfer event", "Data carried to the next agent; same or new activity (verify)"],
    ["7 End and wrap-up", "End + RecordingId; wrap-up code", "End time, recording link; call result and contact reason"],
    ["8 Transcript (if licensed)", "Zoom → transcript API / iFlow", "Transcript on the activity → case summary"],
], [2.8, 2.0, 2.2], size=6.0)
D.table(["CAD field", "Content"], [
    ["ANI", "Caller number"], ["CustomerID", "BP number if the IVR identified the caller"], ["Custom_1", "Contract account"],
    ["Custom_2", "IVR intent (billing, payment, start / stop, leak / emergency, water quality …)"], ["Custom_3", "IVR authentication flag (verified Y / N)"],
    ["Custom_4", "Language / queue (proposal)"], ["RecordingId", "On End"],
], [1.4, 5.6], size=6.4)
D.table(["Item", "Proposal"], [
    ["Call results", "Resolved; Case created; Callback required; Transferred; Abandoned / dropped; Wrong number; Voicemail left (outbound)"],
    ["Contact reason", "Phone catalog with 10–15 reasons (5.0.0G), same list as chat / SMS; Zoom wrap-up → interaction reason by value mapping ZCS_WRAPUP_REASON or chosen in SC V2 – one place, not both"],
    ["Callbacks", "Callback required → task TK01 with due date (4.8); Zoom scheduled callback if the queue offers it"],
    ["Outbound", "Click-to-call from customer, contact, case involved parties; logged on the case timeline; campaign / predictive dialling stays in Zoom"],
], [1.3, 5.7], size=6.2)
D.body("1) Connector (ZQ01 / ZQ17 / ZQ18) must cover Notify / Accept / End / Transfer, CAD, RecordingId, click-to-call and the transcript API. "
       "2) Abandoned and IVR-only calls are only in Zoom analytics – telephony KPIs from Zoom. "
       "3) Use the IVR-verified flag; agents confirm identity when Custom_3 = N; CustomerID / contract account wins over ANI for shared numbers. "
       "4) Wrap-up in one place to avoid double entry and mismatched reports. "
       "5) Recording / transcription licences and PCI – pause recording during card payments or transfer to IVR / payment link; transcripts mask card numbers; recordings stay in Zoom, SC V2 keeps the link. "
       "6) Recordings and transcripts are public records – City retention schedule, aligned with 4.7. "
       "7) Transfer behaviour (one or two activities) verified with the connector. "
       "8) Teams calling not used; CSRF stays Strict (2.4). "
       "9) Emergency calls (main break, no water, water quality) – IVR priority queue and after-hours route to the operations desk; ZINC with SL-URG.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["PC01", "IVR-verified caller asks about a bill", "Customer Hub on the BP via Custom_1; no repeat ID&V"],
    ["PC02", "Unverified caller", "Custom_3 = N; ID&V script"],
    ["PC03", "Unknown number, no IVR ID", "Agent searches by address / account"],
    ["PC04", "Leak / main-break emergency", "Priority queue; ZINC, SL-URG"],
    ["PC05", "Water-quality / illness call", "Priority option; ZWQL"],
    ["PC06", "Transfer CSR → Collections", "Transfer event with CAD; payment arrangement in contract account"],
    ["PC07", "Callback promised", "Call result Callback required; task with due date"],
    ["PC08", "Outbound call to a case contact", "Click-to-call from involved parties; logged on the case"],
    ["PC09", "Supervisor reviews a disputed call", "Recording link → playback in the widget"],
    ["PC10", "Case summary after a long call", "Transcript (if licensed) → GenAI summary"],
    ["PC11", "Card payment during a call", "Recording paused / IVR payment transfer; no card data in notes"],
    ["PC12", "Call made outside the system (field tech)", "Log Call from the case"],
    ["PC13", "Contact-reason report", "Phone catalog / wrap-up mapping → AN19"],
    ["PC14", "Spanish caller", "IVR language → Spanish queue (Custom_4)"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Decisions: connector option, recording / transcription licences, wrap-up owner", "Project / City IT"],
    ["2", "phoneService + phone app; ctiService + cti app (agents) / ctiAdmin (admins)", f"{AS} Users and Control (2.4.1)"],
    ["3", "Zoom name, ID, URL; Zoom domain as CSP script source", f"{AS} CTI › CTI Configuration; General › Content Security Policy Settings"],
    ["4", "Channel Phone (e.g. ZOOM_VOICE), identify by phone, Active", f"{AS} Agent Desktop › Live Interaction Widget Settings"],
    ["5", "7 call results", f"{AS} Phone Calls › Call Results"],
    ["6", "Notify / Accept / End / Transfer with CAD mapping; RecordingId; click-to-call; transcript iFlow ZCS_ZOOM_TRANSCRIPT if licensed; value mapping ZCS_WRAPUP_REASON if wrap-up stays in Zoom", "Adapter D8"],
    ["7", "IVR menus and S/4 lookups, queues / skills, emergency path, after-hours route, recording pause, masking", "Zoom"],
    ["8", "Phone catalog and note types on Phone Call", "5.0.0G, 4.4.1"],
    ["9", "Customer Hub quick actions and knowledge pane", "Agent Desktop (4.11)"],
    ["10", "Case summary sources include phone transcript", "AI (14)"],
    ["11", "Calls → cases by reason; Zoom KPIs on supervisor dashboard", "10.12"],
    ["12", "ID&V by flag, wrap-up, callbacks, PCI rule", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["PCT-1", "Inbound call with IVR data", "Screen-pop with ANI / contract account / intent / flag; no activity yet"],
    ["PCT-2", "Answer", "Phone call activity with start time; Customer Hub on the right BP"],
    ["PCT-3", "End", "End time and recording link; playback works"],
    ["PCT-4", "Transfer", "Second agent receives CAD; activities as designed"],
    ["PCT-5", "Click-to-call from case involved party", "Call placed; logged on case timeline"],
    ["PCT-6", "Call result Callback required", "Task with due date"],
    ["PCT-7", "Shared phone number", "No wrong auto-match; CustomerID wins"],
    ["PCT-8", "Abandoned call", "No SC V2 activity; in Zoom report"],
    ["PCT-9", "Transcript sent", "On the activity; used in case summary"],
    ["PCT-10", "Payment during a call", "Recording paused; no card data stored"],
    ["PCT-11", "Role without ctiService", "No widget / CTI login"],
    ["PCT-12", "Emergency IVR option", "Priority queue; ZINC with SL-URG"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Zoom connector option (ZQ01 / ZQ17 / ZQ18)", "City IT / project"],
    ["Recording and transcription licence; retention", "City IT / records"],
    ["Wrap-up owner (Zoom vs SC V2)", "BPD-03"],
    ["Call result list", "BPD-03"],
    ["Spanish queue", "BPD-03"],
    ["After-hours / emergency route", "BPD-03 / operations"],
    ["Payment handling during calls (PCI)", "Finance / City IT"],
], [4.6, 2.4], size=6.6)
D.h("4.2.1 Chat and messaging", 3)
D.body("Solution Guide §18.1.3, §18.3.3–18.3.4, §18.4 and §18.7.2–18.7.4 rules that shape the design:")
D.table(["Item", "Rule"], [
    ["No native chat", "SC V2 has no web-chat engine or customer chatbot; chat, SMS and messaging apps (WhatsApp, Messenger, Instagram) come from a third-party contact-centre provider in the live interaction widget"],
    ["Widget", f"{AS} Agent Desktop › Live Interaction Widget Settings: provider name, ID, URL (≤5 providers); channels with type (Phone, Chat, SMS, Message), unique channel ID and Active switch; several channels per type allowed"],
    ["Events", "Notify – alerts the agent, no activity; Accept – creates the inbound chat activity with start time; End – uploads transcript and end time (without END only updates the transcript); messaging apps use type MESSAGE with channel IDs whatsapp / messenger / instagram"],
    ["Transcript", "Plain text only – provider converts; stored on the chat activity and timeline"],
    ["Identification", "Payload carries the customer e-mail and external reference ID; Customer Hub opens on Accept and loads the customer on a match, otherwise the agent searches"],
    ["Agent features", "Customer Hub (timeline, entities, knowledge pane, create case or message); own chat work center"],
    ["Roles", "sap.crm.service.chatService + app …chatservice.uiapp.chatInteraction; SMS / messaging app …uiapp.messageInteraction"],
    ["Other", "Service catalog on chat activities (contact reason); note types on Chat (4.4.1); Data Import supports Chat incl. initial load"],
    ["What's New", "Chat and phone transcripts as GenAI case summary input (October 2026); chat log date / time check (restricted availability); chats count as limited-user transactions (December 2025)"],
], [1.3, 5.7], size=6.2)
D.body("In scope if Zoom Contact Center chat is licensed – chat runs in Zoom (SOW platform), SC V2 records and handles it.", "Scope:")
D.table(["Channel", "Proposal", "Reason"], [
    ["Web chat – customer portal (signed-in) and City website (anonymous)", "In scope at go-live (decision)", "Design item 1.4; call deflection"],
    ["Chatbot / virtual agent", "Zoom Virtual Agent optional (FAQ, outage status, payment link, hand-off)", "SC V2 has no bot; bot-only traffic does not reach SC V2"],
    ["Two-way SMS", "Phase 2 (4.2.2)", "Number, opt-in / consent rules; outage texting stays in the notification tool"],
    ["WhatsApp / Messenger / Instagram", "Out of scope at go-live – future option (4.2.3)", "No City social-media service channel"],
    ["Chat history from CRM 7.0", "Not migrated (verify CRM had none)", "–"],
], [2.2, 2.6, 2.2], size=6.4)
D.table(["Item", "Proposal"], [
    ["Channel IDs", "ZOOM_CHAT_PORTAL (signed-in) and ZOOM_CHAT_WEB (anonymous) – separate reporting and identification rules"],
    ["Zoom queues", "Customer Service (billing, account, moves), Credit & Collections, Water Quality hand-off to phone / e-mail; routing in Zoom, not SC V2 routing rules (5.0.0M)"],
    ["Hours", "Contact-centre hours (5.0.0K); after hours bot or 'leave a message' → e-mail to customerservice@ → case (4.3.2)"],
    ["Pre-chat form (Zoom)", "Name, e-mail, contract account (optional), topic; portal chat passes signed-in e-mail and contract account"],
    ["Identification", "E-mail → BP match; contract account if Zoom passes custom fields for chat (verify); anonymous chat ID&V before any account detail (as TR13)"],
    ["Data rules", "No card / bank numbers in chat – payment link; Zoom masks numbers in transcripts; no SSN / ID numbers"],
    ["Case from chat", "Agent creates the case in Customer Hub; chat activity linked; category on the chat = contact reason (5.0.0G)"],
    ["Transcript use", "Timeline, GenAI case summary, case type / category AI (10, 14); retention per interaction policy (4.7)"],
    ["KPIs", "Volume, wait, handle time, abandoned chats from Zoom analytics (Notify creates no SC V2 record); SC V2 reports chats → cases by reason (AN19)"],
], [1.4, 5.6], size=6.2)
D.body("1) Connector: the chosen Zoom option (delivered adapter – none found, Synqed connector, or D8 build with Smart Embed + Integration Suite) must support CHAT accept / end / transcript, not only phone (ZQ01 / ZQ17 / ZQ18). "
       "2) Only accepted chats create activities – missed / abandoned chats are reported from Zoom. "
       "3) Identification by e-mail needs clean BP e-mails from S/4; agents always confirm identity. "
       "4) Plain-text transcripts – images / files stay in Zoom; ask for an e-mail reply when needed. "
       "5) Concurrency per agent set in Zoom (proposal 2); supervisors monitor queues in Zoom. "
       "6) WCAG 2.1 AA for the chat window; Spanish is a Zoom setting – same decision as Spanish e-mail templates. "
       "7) Chats count as limited-user transactions – back-office limited users do not take chats.", "Review points:")
D.table(["ID", "Use case", "Setup"], [
    ["WC01", "Signed-in portal customer asks about a bill", "ZOOM_CHAT_PORTAL; e-mail + contract account passed; Customer Hub opens on the BP"],
    ["WC02", "Anonymous website chat about starting service", "ZOOM_CHAT_WEB; agent searches; move-in guidance / ZNSV case"],
    ["WC03", "Unverified chatter asks for a balance", "ID&V script; no disclosure until verified"],
    ["WC04", "Chat becomes a high-bill investigation", "ZHBL case from Customer Hub; chat linked"],
    ["WC05", "Customer wants to pay in chat", "Payment link; no card data in chat"],
    ["WC06", "Main-break question during an incident", "Bot answer or agent with outage message; link to ZINC parent for a new location"],
    ["WC07", "After-hours chat", "Bot / leave message → e-mail → case with TR01"],
    ["WC08", "Transfer Customer Service → Collections", "Zoom queue transfer; one activity; full transcript"],
    ["WC09", "Supervisor reviews a complaint chat", "Transcript on timeline; ZCMP case"],
    ["WC10", "Case summary includes the chat", "GenAI case summary with chat transcript source"],
    ["WC11", "Contact reason analysis", "Category on chat activity; AN19"],
    ["WC12", "Customer sends a photo in chat", "Agent asks for an e-mail reply; attachment on the case"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Decision: chat in scope, Zoom chat licence, connector option; D8 covers CHAT events", "Project / City IT"],
    ["2", "chatService + app chatInteraction for Customer Service / Collections agent roles; not for limited users", f"{AS} Users and Control (2.4.1)"],
    ["3", "Zoom provider, URL; channels ZOOM_CHAT_PORTAL / ZOOM_CHAT_WEB type Chat, Active; Zoom domain in CSP script sources", f"{AS} Agent Desktop › Live Interaction Widget Settings"],
    ["4", "Chat flows, queues, hours, pre-chat form, masking, concurrency, optional virtual agent; widget on portal and City website", "Zoom"],
    ["5", "Map Zoom events to Notify / Accept / End; pass e-mail, external reference ID, contract account if supported; plain-text transcript", "Adapter D8"],
    ["6", "Chat entity linked to the contact-reason catalog", f"{AS} Service Catalogs (5.0.0G)"],
    ["7", "Note types on Chat", f"{AS} Data Administration (4.4.1)"],
    ["8", "Customer Hub quick actions (case types per role); knowledge pane", "Agent Desktop (4.11)"],
    ["9", "Case summary sources include chat transcript", "AI (14)"],
    ["10", "Chats by channel / reason → cases; Zoom KPIs on supervisor dashboard", "10.12"],
    ["11", "Scripts: ID&V, payment link, hand-off, after hours", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["WCT-1", "Portal chat accepted", "Chat activity with start time; Customer Hub on the right BP"],
    ["WCT-2", "Chat ended", "Plain-text transcript and end time on activity and timeline"],
    ["WCT-3", "Unknown e-mail", "No match; agent search works; no wrong BP"],
    ["WCT-4", "Case from chat", "Case created and linked; chat in case timeline"],
    ["WCT-5", "Queue transfer", "One activity (or as designed), complete transcript, no duplicate"],
    ["WCT-6", "Missed / abandoned chat", "No SC V2 activity; in Zoom report"],
    ["WCT-7", "Card number typed in chat", "Masked in transcript"],
    ["WCT-8", "After-hours message", "E-mail case created; TR01 sent"],
    ["WCT-9", "Role without chatService", "No chat work center / channel"],
    ["WCT-10", "Case summary", "Uses transcript content"],
    ["WCT-11", "Accessibility of the chat window", "WCAG 2.1 AA pass on portal and website"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Chat at go-live (portal only or portal + website)", "BPD-03"],
    ["Zoom chat licence and connector option (ZQ01 / ZQ17 / ZQ18)", "City IT / project"],
    ["Virtual agent and intents", "BPD-03"],
    ["SMS in Phase 2", "BPD-03"],
    ["Chat hours and after-hours handling", "BPD-03"],
    ["Spanish chat", "BPD-03"],
    ["Concurrency per agent; roles that take chats", "CS management"],
    ["Transcript retention", "Records management"],
], [4.6, 2.4], size=6.6)
D.h("4.2.2 SMS", 3)
D.body("Solution Guide §18.3.4 and §18.7.3 rules that shape the design:")
D.table(["Item", "Rule"], [
    ["No native SMS", "SC V2 does not send or receive SMS itself – SMS comes through the third-party provider in the live interaction widget (same as phone and chat)"],
    ["Functions", "Inbound SMS conversation, outbound SMS started by the agent, plain-text transcript"],
    ["Channel", f"{AS} Agent Desktop › Live Interaction Widget Settings: type SMS, unique channel ID (one per number / short code allowed), Active"],
    ["Events", "Payload type MESSAGE; Notify – alert only, no activity; Accept – creates a Message / SMS activity with time; End – plain-text transcript of the whole conversation on one activity"],
    ["Identification", "ANI (mobile number) → BP phone match; CAD fields (customer ID, e-mail, Custom_1–4) on Notify / Accept / Transfer are displayed as-is – logic needs custom extensions"],
    ["Roles", "chatService + app …chatservice.uiapp.messageInteraction (Messaging)"],
    ["No autoflow SMS", "Autoflow has Send Email, not Send SMS – automated or bulk texts must come from another system"],
    ["Other", "Catalog and note types on the message activity; transcripts as GenAI case summary input (October 2026); messages count as limited-user transactions"],
], [1.3, 5.7], size=6.2)
D.table(["SMS need", "System", "SC V2 role"], [
    ["Proactive notifications – bill ready, payment reminder, high-usage / leak, AMI alerts, disconnect warning", "Customer portal notification service (e-mail / SMS / push) from S/4 / MDM events", "None; business alert or case only if the customer replies or calls"],
    ["Outage / main-break / boil-water texts", "City / outage notification tool (mass texting)", "None; agents see the planned-work / ZINC alert (5.0.0J)"],
    ["Two-way agent SMS", "Zoom Contact Center SMS in the widget", "Message activity, transcript, case from the conversation"],
    ["Appointment reminders (field visit, AMI exchange)", "Clevest / field tool or customer portal", "Optional status back on the case (5.0.0AH)"],
    ["Case status texts", "Not at go-live – e-mail templates TR01 / TR02", "–"],
], [2.3, 2.6, 2.1], size=6.2)
D.body("Two-way agent SMS through Zoom is Phase 2; at go-live SC V2 has no SMS channel. Proactive texts stay with the customer portal and the outage tool. Phase 2 starts when the City has a Zoom SMS number / short code, a consent model and a business reason (e.g. replies to portal or AMI alerts reaching agents).", "Proposal:")
D.table(["Item", "Phase 2 proposal"], [
    ["Number", "One 10DLC business number (or short code) with A2P 10DLC brand / campaign registration"],
    ["Channel ID", "ZOOM_SMS, type SMS, Active"],
    ["Routing", "Zoom queue Customer Service; outside hours auto-reply with hours and phone / portal link"],
    ["Identification", "ANI → BP mobile; several BPs or none – agent asks name + service address and runs ID&V; no balance / account details before verification"],
    ["Consent", "Opt-in recorded (TCPA / CTIA); STOP / HELP in Zoom; communication preference master in S/4 / portal (BPD-08); agent-started texts only to opted-in numbers"],
    ["Content rules", "No account numbers beyond last 4, no bank / card data; payment link only; plain text"],
    ["Case", "Case from the message in Customer Hub; category = contact reason"],
    ["Hand-off", "Complex issue → call or e-mail; photo needed → e-mail reply (MMS stays in Zoom)"],
    ["KPIs", "Volume, response time, opt-outs from Zoom; cases from SMS in SC V2"],
], [1.4, 5.6], size=6.2)
D.body("1) No SMS from autoflow – case-status SMS would need a custom Zoom / portal API integration. "
       "2) Consent is the main risk (TCPA penalties per message) – opt-in source and STOP handling agreed before Phase 2. "
       "3) 10DLC / short-code registration takes weeks – plan before the build. "
       "4) Shared mobile numbers cause wrong matches – agents always verify. "
       "5) Portal notifications from a no-reply number lose replies – decide whether they carry the Zoom number. "
       "6) The Zoom connector option must support type MESSAGE (ZQ01 / ZQ17 / ZQ18). "
       "7) Texts are public records – transcript retention per interaction policy (4.7).", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["SM01", "Bill-ready / payment-reminder text", "Portal notification; no SC V2 action"],
    ["SM02", "Leak / high-usage alert text", "Portal / MDM; customer calls → ZHBL or leak case"],
    ["SM03", "Boil-water / main-break text", "Outage tool; agents see the ZINC alert"],
    ["SM04", "Customer replies to a reminder (Phase 2)", "Zoom SMS → message activity; agent answers"],
    ["SM05", "Agent confirms field-visit access by text (Phase 2)", "Outbound SMS from the widget; opted-in number; logged on the case"],
    ["SM06", "Unknown mobile asks for a balance (Phase 2)", "ID&V; no disclosure"],
    ["SM07", "Customer texts STOP", "Zoom opt-out; preference updated in the master system"],
    ["SM08", "After-hours text (Phase 2)", "Auto-reply with hours and portal link"],
    ["SM09", "Text becomes a case (Phase 2)", "Case from Customer Hub; message linked"],
    ["SM10", "Customer sends a photo by MMS (Phase 2)", "Ask for an e-mail reply; attachment on the case"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["Go-live", "No SC V2 SMS settings – record the decision; widget SMS channel inactive; portal / outage-tool texts in their own projects", "–"],
    ["P2-1", "Decision and consent model; 10DLC / short-code registration; Zoom SMS licence", "BPD-08 / City IT"],
    ["P2-2", "messageInteraction app for agent roles that text", f"{AS} Users and Control"],
    ["P2-3", "Channel ZOOM_SMS, type SMS, Active", f"{AS} Agent Desktop › Live Interaction Widget Settings"],
    ["P2-4", "SMS flow, queue, hours auto-reply, STOP / HELP, masking", "Zoom"],
    ["P2-5", "MESSAGE Notify / Accept / End with ANI; Custom_1 = contract account if known", "Adapter D8"],
    ["P2-6", "Catalog and note types on Message", "5.0.0G, 4.4.1"],
    ["P2-7", "Customer Hub quick actions", "Agent Desktop"],
    ["P2-8", "Portal notification sender number if replies should reach agents", "Customer portal"],
    ["P2-9", "Scripts: ID&V, consent check before outbound, content rules", "Training"],
], [0.6, 4.4, 2.0], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SMT-1", "Inbound text accepted", "Message activity; BP matched by mobile"],
    ["SMT-2", "Conversation ended", "Plain-text transcript on the activity"],
    ["SMT-3", "Number on two BPs / none", "No auto-match; agent search and ID&V"],
    ["SMT-4", "Agent text to opted-in number", "Sent; logged"],
    ["SMT-5", "Agent text to number without consent", "Blocked by Zoom / process"],
    ["SMT-6", "STOP / HELP", "Opt-out confirmed; preference updated"],
    ["SMT-7", "After-hours text", "Auto-reply received"],
    ["SMT-8", "Case from text", "Case linked to the message"],
    ["SMT-9", "Role without messageInteraction", "No SMS work center / channel"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["SMS at go-live (none) vs Phase 2", "BPD-03"],
    ["Zoom SMS licence and number type (10DLC / short code)", "City IT"],
    ["Consent source of truth and opt-in capture", "BPD-08"],
    ["Portal notifications from a reply-able number", "BPD-08 / portal"],
    ["Roles allowed to text", "CS management"],
    ["Transcript retention", "Records management"],
    ["SMS to case without an agent (SC-I07): go-live, Phase 2 or not at all; SMS provider (IN-16)", "City IT / BPD-03"],
    ["SMS consent, reply texts, night process for urgent SMS cases (IN-17)", "Legal / Operations"],
], [4.6, 2.4], size=6.6)
D.body("Separate from the agent SMS above: an integration in Cloud Integration receives each inbound SMS from the provider and creates the interaction and the case through the SvC APIs. "
       "No agent and no widget are needed, so it also works at night. Design: FS SC-I07 Inbound SMS to Case v0.1 (Integration Register v1.2).", "Option SC-I07 – SMS creates the case automatically:")
D.table(["Item", "SC-I07 design"], [
    ["Rules", "R1–R9: duplicate, STOP / START / HELP, empty, urgent, add to an open case of the same number (7 days), short answers, new case"],
    ["Customer", "Exactly one customer with the number → set on the case; several or none → case without customer, the agent selects"],
    ["Case type", "Word list → ZWQL, ZINC, ZHBL, ZPAY, ZBIL, ZMOV, ZMTR, ZACC; urgent topics first; routing and service level by the normal rules (5.0.0, 5.0.0A)"],
    ["SvC objects", "Note (text), case (origin SMS), chat interaction (SMS channel) linked to the case – Interaction Chat Service"],
    ["Reply", "One SMS with the case number per new case; never account data"],
    ["Settings in SvC", "Case source 'SMS' (verify code list), two extension fields (SMS number, last SMS time), technical user with case, note, chat and customer rights"],
    ["Provider", "Must send each inbound SMS with its text to a web address – Zoom not confirmed; option: separate provider (e.g. Twilio) with its own number"],
    ["Tests", "A01–A16 in the design; dummy adapter page 'SMS creates a case' for a demo"],
], [1.3, 5.7], size=6.2)
D.h("4.2.3 Social media", 3)
D.body("Solution Guide §18.1.3 and §18.7.4 rules that shape the design:")
D.table(["Item", "Rule"], [
    ["No social-media module", "No social listening, public-post handling or social-media connector; the SC V1 'Social Media Messages' work center is not in V2 (role matrix: use chat / messaging channels)"],
    ["Private messaging only", "Facebook Messenger, WhatsApp, Instagram and X / Twitter direct messages reach agents only through the third-party provider in the live interaction widget"],
    ["Channel", f"{AS} Agent Desktop › Live Interaction Widget Settings: messaging channel type; standard channel IDs messenger, whatsapp, instagram (changeable); Active"],
    ["Events", "Payload type MESSAGE; Notify – no activity; Accept – creates a Message activity; End – plain-text transcript on one activity; CAD fields shown as-is"],
    ["Identification", "Social handles are not BP data – weak automatic matching; agent identifies and runs ID&V"],
    ["Roles", "chatService + app …uiapp.messageInteraction"],
    ["Cases", "Social media as a case source; AI case categorization works for all creation channels incl. social media (§24)"],
    ["What's New", "No social-media items June 2025 – January 2027"],
], [1.4, 5.6], size=6.2)
D.body("No social-media channel in SC V2 at go-live.", "Scope:")
D.table(["Social need", "Owner / system", "SC V2 role"], [
    ["Public posts and comments (Facebook, X, Instagram, Nextdoor)", "City Communications in its social-media tool", "Service requests redirected or logged manually (below)"],
    ["Outage / boil-water / flushing announcements", "City Communications + outage tool", "Same message via ZINC / planned-work alert (5.0.0J) and Library"],
    ["Private messages asking for account help", "City Communications replies with portal / phone / e-mail; no account data in social DMs", "None at go-live"],
    ["Messenger / WhatsApp as a service channel", "Zoom Contact Center messaging (if licensed)", "Future option after SMS (4.2.2) – Message activity, case"],
    ["Social listening / sentiment", "Communications tool", "Out of scope"],
], [2.2, 2.6, 2.2], size=6.2)
D.table(["Situation", "Process", "SC V2"], [
    ["Post reports a main break / leak / water-quality problem", "Communications informs contact centre / operations desk (phone or e-mail to customerservice@) with location and screenshot", "ZINC / ZWQL case; source 'Social media'; screenshot as ZPHO attachment"],
    ["Billing / account complaint", "Public reply 'please DM / call / e-mail us'; customer uses a normal channel", "Normal case; ZCMP if escalated; source = channel used"],
    ["Escalated public complaint (elected official, media)", "Communications forwards to the CS supervisor", "ZCMP case, priority Urgent + Escalation Status Escalated (5.0.0PA); internal note; reporter as involved party"],
    ["Praise / compliment", "Forwarded if staff are named", "Optional feedback note (5.0.0F)"],
], [1.8, 2.8, 2.4], size=6.2)
D.body("1) No automatic capture – agree the Communications forwarding route and response time (safety posts immediately, others next business day). "
       "2) Never confirm account, balance or address in public or DM – move to a verified channel (TR13 rule). "
       "3) Add 'Social media' to the case source code list if not delivered (verify extensibility) for reporting (AN19). "
       "4) Main-break / water-quality posts follow ZINC / ZWQL urgency (SL-URG); after-hours route to the operations desk. "
       "5) Future messaging apps: WhatsApp needs Meta business verification and approved outbound templates; consent as for SMS; Zoom connector must support MESSAGE (ZQ01 / ZQ17 / ZQ18). "
       "6) Screenshots and transcripts are public records – retention per 4.7. "
       "7) No social data in CRM 7.0 to migrate (verify).", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["SN01", "Facebook post: water gushing on a street", "Communications → operations desk / CSR; ZINC, source Social media, screenshot"],
    ["SN02", "Tweet about discoloured water", "Communications → CSR; ZWQL; Water Quality follow-up"],
    ["SN03", "Instagram comment on a high bill", "Public reply to DM / call; customer calls → ZHBL"],
    ["SN04", "DM asking for a balance", "Reply with portal / phone; no data in DM"],
    ["SN05", "Council member posts a complaint", "Communications → supervisor; ZCMP High"],
    ["SN06", "Boil-water questions flood in", "Communications posts FAQ link; agents use the same Library article and ZINC alert"],
    ["SN07", "Post praising a field crew", "Forwarded; feedback note"],
    ["SN08", "Cases from social media per month", "Case source filter; AN19"],
    ["SN09", "Messenger conversation with an agent (future)", "Zoom messaging → Message activity; case from Customer Hub"],
    ["SN10", "WhatsApp appointment confirmation (future)", "Approved template via Zoom; consent required"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Case source code 'Social media' if not delivered", f"{AS} Extensibility / code lists – Case (verify)"],
    ["2", "Attachment type ZPHO for screenshots", "4.7"],
    ["3", "Communications route: e-mail to customerservice@ with subject tag [SOCIAL], phone line to the operations desk for safety issues", "4.3.2 / operations"],
    ["4", "Shared FAQ / outage statements for Communications and agents", "Library (4.12)"],
    ["5", "Cases by source report", "10.12 (AN19)"],
    ["6", "Scripts: privacy rule, redirect wording, safety escalation", "Training"],
    ["7", "Messaging widget channels inactive", f"{AS} Agent Desktop › Live Interaction Widget Settings"],
    ["Future", "Zoom messaging licence; channels messenger / whatsapp Active; messageInteraction app; adapter MESSAGE events (D8); Meta verification / WhatsApp templates; consent and retention", "Phase 2+"],
], [0.5, 4.5, 2.0], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SNT-1", "CSR logs a case from a forwarded post", "Source Social media; screenshot attached"],
    ["SNT-2", "[SOCIAL] e-mail from Communications", "Case in the right case type / team"],
    ["SNT-3", "Safety post after hours", "Operations desk route works; ZINC with SL-URG"],
    ["SNT-4", "Cases-by-source report", "Social media cases counted"],
    ["SNT-5", "Messaging widget channels inactive", "No Messenger / WhatsApp interactions possible"],
    ["SNT-6", "Messenger message accepted (future)", "Message activity and transcript; case from Customer Hub"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Social media in SC V2 at go-live (no – manual hand-off)", "BPD-03"],
    ["Communications forwarding route and response times incl. after hours", "BPD-03 / Communications"],
    ["Case source value 'Social media'", "BPD-03"],
    ["Messaging apps as a future channel (Zoom licence)", "BPD-03 / City IT"],
    ["Who answers social DMs (Communications vs contact centre)", "CS management / Communications"],
], [4.6, 2.4], size=6.6)
D.h("4.2.4 In-person interactions", 3)
D.table(["Item", "Rule (Solution Guide §18.1.9, §18.3.5)"], [
    ["What", "Face-to-face contacts (customer service center, kiosk, video call) as in-person interaction activities with their own work center; timeline; Customer Hub and cases"],
    ["Restriction", "Individual customers only – not accounts or contacts"],
    ["Setup", f"In-person interaction service in business roles; adapt the Interaction Log create form to show the in-person option; {AS} In-Person Interaction › In-Person Interaction Types – custom codes start with Z, agents tag interactions with active types"],
    ["Other", "Catalog and note types on in-person interactions (4.4.1); timeline filter by interaction type; no queue, ticketing or signature function"],
    ["What's New", "No in-person changes June 2025 – January 2027"],
], [1.3, 5.7], size=6.2)
D.body("In scope for the walk-in counter(s) – CSRs log every face-to-face service contact; payments and cashiering stay outside SC V2.", "Scope:")
D.table(["Item", "Proposal"], [
    ["Locations", "Walk-in customer service counter(s) – confirm in BPD-03; several sites → location extension field"],
    ["Who logs", "Walk-in CSRs (Z_CSR with in-person service); supervisors read only"],
    ["Customer", "Individual customers: in-person activity → case if needed. Commercial accounts: case directly on the account with case source 'Walk-in' and a note (no interaction record)"],
    ["Payments", "S/4 FI-CA cash desk or City cashiering system, not SC V2; type ZPAY only if payment contacts are counted"],
    ["Identity and documents", "ID checked in person; note 'ID verified (type)' only – no copies of driver licences / SSN cards; lease / deed / ownership proof as attachments (ZOWN, 4.7) only where policy requires"],
    ["Lobby queue / ticketing", "Out of scope – separate tool if used; wait-time KPIs there"],
    ["Video calls", "ZVID only if video appointments are offered"],
    ["Appointments", "Pre-booked meetings (e.g. developer / new service) as ZAPT if tracked"],
], [1.4, 5.6], size=6.2)
D.table(["Code", "Type", "Use"], [
    ["ZWLK", "Walk-in counter", "Default for counter visits"],
    ["ZPAY", "Cashier / payment contact", "Only if counted (decision)"],
    ["ZAPT", "Scheduled appointment", "Engineering / new service meetings (optional)"],
    ["ZVID", "Video call", "Only if offered"],
    ["ZEVT", "Community / outreach event", "Optional, e.g. leak-awareness stand"],
], [0.6, 2.0, 4.4], size=6.4)
D.body("1) Commercial walk-ins are case-only with source 'Walk-in' – walk-in analysis needs in-person activities and cases by source (AN19). "
       "2) No sensitive ID data – 'ID verified' note only; attachments limited to required documents. "
       "3) Payments outside SC V2 – contract account shows them once posted in S/4. "
       "4) Same contact-reason catalog as phone / chat (5.0.0G) for channel comparison. "
       "5) Several sites – one ZWLK plus a location field rather than a type per site. "
       "6) Hide unused options on the Interaction Log form. "
       "7) CRM walk-in history lands per the migration mapping (ZMIG, 4.4).", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["WI01", "Resident asks about a bill at the counter", "ZWLK on the individual customer; resolved, no case"],
    ["WI02", "Walk-in starts service (move-in)", "ZWLK; move-in from premise / Customer Hub; lease / ownership attachment if required"],
    ["WI03", "Walk-in pays and reports a leak", "Payment at cashier (S/4); ZWLK → leak / ZINC case"],
    ["WI04", "Business owner asks about a commercial bill", "No in-person activity; ZBIL case on the account, source Walk-in, note"],
    ["WI05", "Customer brings a written dispute", "ZWLK; scanned letter as ZCOR on ZCMP / ZBIL (4.5.2B)"],
    ["WI06", "ID check before disclosure", "Note 'ID verified – driver licence'; no copy"],
    ["WI07", "Developer meeting on a new connection", "ZAPT (optional); ZNSV case"],
    ["WI08", "Hydrant meter pickup", "ZWLK; ZNSV / MF_NSV_HYDRANT case update"],
    ["WI09", "Video appointment (if offered)", "ZVID"],
    ["WI10", "Monthly walk-in report", "In-person activities by type + cases with source Walk-in"],
    ["WI11", "CSR without in-person service", "Option not available"],
    ["WI12", "Walk-in asks for a credit reference letter", "ZWLK; Request Letter L03 from the contract account"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Decisions: locations, types, commercial rule, payment contacts counted", "BPD-03"],
    ["2", "In-person interaction service in Z_CSR; read for supervisors", f"{AS} Users and Control (2.4.1)"],
    ["3", "ZWLK (+ ZPAY / ZAPT / ZVID / ZEVT as decided); deactivate unused", f"{AS} In-Person Interaction › In-Person Interaction Types"],
    ["4", "Interaction Log create form shows in-person; unused options hidden", "Adaptation"],
    ["5", "Case source value 'Walk-in' (verify code list, as 'Social media' in 4.2.3)", f"{AS} Extensibility / code lists"],
    ["6", "Catalog (contact reason) and note types on in-person activities", "5.0.0G, 4.4.1"],
    ["7", "ZOWN / ZCOR assignment on in-person interaction and case", "4.7"],
    ["8", "Location extension field only if several sites", "6.1"],
    ["9", "Walk-in activities by type / location + cases by source", "10.12"],
    ["10", "Log every visit, commercial rule, ID rule, payment hand-off", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["WIT-1", "Log a walk-in for an individual customer", "In-person activity ZWLK on the timeline"],
    ["WIT-2", "Case from the walk-in", "Case created and linked"],
    ["WIT-3", "Try in-person for an account", "Not possible; case with source Walk-in instead"],
    ["WIT-4", "Inactive type", "Not offered"],
    ["WIT-5", "Role without in-person service", "No option / work center"],
    ["WIT-6", "Contact reason on the walk-in", "Category saved; in the report"],
    ["WIT-7", "Ownership document attached", "ZOWN on the case / interaction"],
    ["WIT-8", "Walk-in report", "Activities by type + cases by source counted"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Walk-in locations and location field", "BPD-03"],
    ["Type list (ZPAY / ZAPT / ZVID / ZEVT)", "BPD-03"],
    ["Commercial walk-in rule", "BPD-03"],
    ["Case source value 'Walk-in'", "BPD-03"],
    ["ID-document rule", "BPD-01 / Privacy"],
    ["Lobby queue tool", "CS management"],
], [4.6, 2.4], size=6.6)
D.h("4.2.5 Automatic interaction from case (SC-I08)", 3)
D.body("Contacts through the widget create their interaction automatically (General Settings › Create activity from interaction, 4.1). Contacts outside the widget – walk-ins and calls while the widget is down – exist only if the agent uses the Interaction Log. "
       "No standard setting creates an interaction when an agent opens a customer or saves a case; Autoflow has no 'create interaction' action. Design: FS SC-I08 Automatic Interaction from Case v0.1 (Integration Register v1.2).")
D.table(["Item", "Rule"], [
    ["Measure first", "4 weeks with the standard: agent cases with source Phone or Walk-in and no linked interaction. Build SC-I08 only if 5 % or more (proposal, IN-18)"],
    ["Job", "Cloud Integration every 15 minutes; reads agent cases at least 30 minutes old (time for the agent's own Interaction Log entry)"],
    ["Create", "Source Phone → phone call; source Walk-in and individual customer → in-person interaction ZWLK; linked to the case; owner = agent; created by = technical user"],
    ["Do not create", "Other sources, no customer, interaction already linked, same customer and channel already on that day (link it instead), business account walk-in (4.2.4)"],
    ["Not covered", "Opening a customer; changes to existing cases (Change History shows them); contacts without a case"],
    ["Data", "No phone number and no call length – exclude automatic records from call-time reports"],
], [1.3, 5.7], size=6.2)
D.table(["#", "Step", "Where"], [
    ["1", "Create activity from interaction – inbound and outbound (4.1)", f"{AS} Agent Desktop › General Settings"],
    ["2", "Case source mandatory for agents, no default; values Phone and Walk-in", "Field properties / code lists"],
    ["3", "Report: agent cases by source without a linked interaction (weekly)", "10.12"],
    ["4", "Decision after 4 weeks (IN-18)", "BPD-03"],
    ["5", "If built: technical user (read cases, customers, chats, e-mails; create and change phone calls and in-person interactions), job, mapping case category → contact reason", "Cloud Integration (9.3)"],
    ["6", "Tests B01–B14 of the design; pilot with one team", "Test tenant"],
], [0.3, 4.6, 2.1], size=6.2)
D.h("4.3 E-mail", 2)
steps([
    ("Mail transfer agent", f"{AS} Email › MTA", "Decision: City SMTP relay (removes 20-channel limit and 8,000/day outbound cap) vs SAP default", "SG 590–598"),
    ("Mailbox forwarding", "City Microsoft 365", "Server-side auto-forward of each shared mailbox to the tenant address (MIME preserved); allow text/html", "SG 586–587"),
    ("Channels", f"{AS} Email › Channels", "customerservice@, billing@, collections@, waterquality@, backflow@ → Object Case, case type per mailbox, default account; two-step verification", "SG 306–307, 587–588"),
    ("Templates", f"{AS} Email › Templates", "Branding (NNWW HTML), signature per employee, acknowledgement, status update, resolution, approval request / response – full catalogue in 4.3.3", "SG 588–589, 595–598"),
    ("Monitoring", "Email › Monitor", "Inbound / outbound monitor; reprocess failures", "SG 318, 589–605"),
])
D.h("4.3.1 E-mail – limits, deliverability and use cases", 3)
D.table(["Topic", "Rule (Solution Guide §36)", "Approach"], [
    ["Inbound", "Organisation mailboxes auto-forward to the tenant address, preserving sender, message ID and full MIME body", "Server-side forwarding per shared mailbox"],
    ["Default mail transfer agent", "≤20 channels; rolling 8,000 outbound e-mails per 24 h – above the limit nothing is sent and queued e-mails must be processed manually", "Customer mail server removes both limits – decision"],
    ["Size", "30 MB per e-mail in and out", "Fits the 25 MB attachment limit (4.7)"],
    ["Deliverability", "Custom MAIL FROM domain with SPF / DKIM", "Send as the customer domain"],
    ["DKIM / DMARC failures", "Trusted forwarding domains list", "Add the customer's forwarding domain"],
    ["BCC", "Inbound BCC to channel can be enabled; outbound BCC address per channel", "Outbound BCC to an archive mailbox if records require it"],
    ["Access by channel / org unit", "emailService restriction by channel organization – generally available since February 2026 (no ticket)", "Collections mailbox visible to Credit & Collections only"],
    ["Recipient-language templates", "Generally available for autoflow since February 2026 (no ticket)", "Only if Spanish templates are used"],
    ["Template access", "templateService restriction by org unit", "Team-specific templates"],
    ["Monitoring", "Inbound / outbound monitors; reprocess", "Daily check (5.0.0C routine)"],
], [1.5, 3.0, 2.5], size=6.4)
D.table(["ID", "Use case", "Setup"], [
    ["EM01", "Shared mailbox e-mail → case of the mailbox's type", "Channel object Case; case type; auto-forward"],
    ["EM02", "Customer reply joins the same case", "Case ID in subject; test that replies do not create new cases"],
    ["EM03", "Collections mailbox visible to Credit & Collections only", "E-mail access restriction by channel organization"],
    ["EM04", "Agent replies with a template", "Response templates with branding (4.5)"],
    ["EM05", "Automatic acknowledgement", "Autoflow (OM01)"],
    ["EM06", "Main-break notice to thousands", "Not via SC V2 above 8,000 / day – outage tool or portal"],
    ["EM07", "E-mail in spam / bounced", "MAIL FROM domain, SPF / DKIM, outbound monitor"],
    ["EM08", "Records retention of outbound e-mail", "Outbound BCC to archive mailbox (decision)"],
], [0.5, 3.0, 3.5], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["ET-1", "E-mail to each mailbox; reply to the acknowledgement", "Case of the right type; reply joins the same case"],
    ["ET-2", "Collections e-mail opened by a CSR (restriction enabled)", "Not visible"],
    ["ET-3", "Outbound e-mail to an external test mailbox", "From the customer domain, not in spam; BCC copy if chosen"],
    ["ET-4", "Force an outbound failure", "Shown in outbound monitor; reprocess works"],
], [0.6, 3.0, 3.4], size=6.6)
D.h("4.3.2 E-mail channel design", 3)
D.body("Solution Guide §36 and §18.1.8 rules that shape the design:")
D.table(["Item", "Rule"], [
    ["Mailboxes", "SC V2 does not host the customer-facing mailbox – each address lives in the City mail system (Microsoft 365) and is auto-forwarded server-side to the tenant address, keeping sender, message ID and full MIME; MIME type text/html allowed"],
    ["Channels", "Settings › Emails › Channels: name, address, direction (Inbound and Outbound – max 20 with SAP's default mail server; Inbound only – unlimited, never offered for sending), object type Case, org-unit restriction (emailChannelService rule), case determination, auto-create individual customer"],
    ["Outbound options", "BCC for outbound (archive), Sender Name (fixed text or logged-in user), Reply-To (default or user; a fixed reply-to address per outbound channel since September 2026); Cc / Bcc recipients in autoflow e-mail rules (September 2026); inbound-only channels need a default outbound channel"],
    ["Limits", "30 MB per e-mail; SAP default mail server rolling 8,000 outbound / 24 h; City SMTP relay removes both limits"],
    ["Deliverability", "Custom MAIL FROM domain + SPF / DKIM; DKIM / DMARC failures – authorised signing / trusted domains; ignoring DKIM / DMARC is possible but SAP warns of spoofing and man-in-the-middle risk"],
    ["Multiple addresses", "Solution Guide (Jan 2026): one interaction per channel. What's New: multiple-channel and Bcc settings work independently (July 2026); duplicate handling for Microsoft Exchange Online (June 2026); with restricted availability the case gets the case type of the first channel in To / Cc (2026) – verify the tenant behaviour"],
    ["Availability (What's New 2026)", "Generally available: access restriction by channel organization, recipient-language templates in autoflow, block senders / domains, change history for channels and templates, e-mails in change project (MTA, channels, templates), reprocess several e-mails in the monitor. Restricted availability: SMTP OAuth for Exchange Online, failure-notification subscription, new e-mail editor with AI, native e-mail viewer, S/MIME (employees only), first-channel case type. Removed (Aug 2026): hyperlinks as attachments in the composer"],
    ["Agent features", "E-mail in case timeline and Agent Desktop; drafts visible within the org unit; reply / forward; sentiment and translation; Email API"],
    ["Autoflow", "Send Email with template, sender channel and recipients – Cases, leads and tasks only"],
], [1.5, 5.5], size=6.2)
D.table(["Address", "Direction", "Object / default case type", "Org-unit restriction", "Sender name", "Notes"], [
    ["customerservice@", "Inbound and Outbound", "Case / ZBIL", "None", "[Utility] Customer Service", "Sender for all autoflow e-mails so replies return to a channel"],
    ["billing@", "Inbound and Outbound", "Case / ZHBL or ZBIL", "Billing + CSC", "[Utility] Billing", ""],
    ["collections@", "Inbound and Outbound", "Case / ZCOL", "Credit & Collections (channel organization restriction)", "[Utility] Credit & Collections", ""],
    ["waterquality@", "Inbound and Outbound", "Case / ZWQL", "Water Quality + CSC", "[Utility] Water Quality", "Regulatory – BCC archive"],
    ["backflow@", "Inbound and Outbound", "Case / ZBKF", "Cross-Connection", "[Utility] Cross-Connection Control", "Testers send results here"],
    ["newservice@ (optional)", "Inbound and Outbound", "Case / ZNSV", "Engineering / New Service", "[Utility] New Service", "If developers use a separate box today"],
], [1.2, 1.0, 1.1, 1.3, 1.2, 1.2], size=6.0)
D.body("Reply-To default on all channels; outbound BCC to an archive mailbox if City records policy requires it (decision); no noreply address – every outbound e-mail must be answerable into a case; auto-create individual customer off (BPs come from S/4).", "Channel rules:")

D.h("4.3.3 E-mail template catalogue", 3)
D.table(["Item", "Rule"], [
    ["Template types", "Response (service replies), Signature (employee placeholders), Branding (HTML wrapper with ##text##, one per channel), Campaign (not used), Approval Template and Approval Response Template (needed for approval e-mail notifications)"],
    ["Objects", "Account, Contact, Individual Customer, Case – limited by template type"],
    ["Placeholders", "{{technicalName}} from the template's Placeholder tab, e.g. {{givenName}}; approvals use {{uiLink}}; date format via {{templateConfiguration …}} and {{formatTemplateDate field configurationName=…}} (locale, format, time zone)"],
    ["Tabs", "Viewer, Documents (HTML upload), Attachments (standard attachments), Placeholder"],
    ["Access", "templateService restriction + Business Restrictions by org unit; since April 2026 unassigned templates, channels and e-mails are no longer visible to restricted users – assign every shared template to all org units that use it; agents mark favourites; templates sorted alphabetically; agents notified when a template is applied"],
], [1.4, 5.6], size=6.2)
D.body("Placeholders below are illustrative – confirm technical names on each template's Placeholder tab (Case object) before building the HTML.", "Catalogue:")
D.table(["ID", "Template", "Type / object", "Sent by / trigger", "Key content"], [
    ["TB01", "City branding (master)", "Branding / all channels", "Wraps every outbound e-mail", "Logo, ##text##, footer: phone, hours, web, 'reply above this line', privacy line; per-channel variant only for contact line"],
    ["TS01", "Agent signature", "Signature", "Agent e-mails", "Employee name, title, team, phone (5.0.0X)"],
    ["TA01", "Approval request", "Approval Template / Case", "Approval step (5.0.0D)", "Case ID, type, amount / reason, {{uiLink}}"],
    ["TA02", "Approval response", "Approval Response Template / Case", "Approver decision", "Decision, comment, case link"],
    ["TR01", "Acknowledgement", "Response / Case", "Autoflow on create, e-mail / portal (OM01)", "'We received your request'; case ID in subject; expected response time"],
    ["TR02", "Resolution / case closed", "Response / Case", "Autoflow on Completed (OM02)", "Resolution text, case ID"],
    ["TR03", "Information needed", "Response / Case", "Agent – Customer Action", "What is needed, deadline, how to reply"],
    ["TR04", "Reminder – information needed", "Response / Case", "Scheduled autoflow 10 days (OM04)", "As TR03 + 'case closes on …'"],
    ["TR05", "Field visit scheduled", "Response / Case", "Autoflow on Z2 / order scheduled (OM03)", "Date / window from case extension field 'Next appointment'; access instructions"],
    ["TR06", "Field work completed", "Response / Case", "Autoflow on Z5", "Work done, next steps"],
    ["TR07", "Unable to complete – no access", "Response / Case", "Agent (SO09)", "How to rebook"],
    ["TR08", "High-bill review started / outcome", "Response / Case", "Agent – ZHBL", "Steps (meter test, leak check), result"],
    ["TR09", "Leak adjustment – how to apply", "Response / Case", "Agent – ZADJ / BP_ADJ_LEAK", "Policy summary; attachment: application form PDF"],
    ["TR10", "Adjustment decision notice", "Response / Case", "Autoflow 'Inform customer' (ZADJ)", "Decision; letter with amount follows (S/4, OM07)"],
    ["TR11", "Payment arrangement confirmation", "Response / Case", "Agent / autoflow – ZPAY (OM06)", "Instalments, due dates (date format); S/4 letter if required"],
    ["TR12", "Bill copy", "Response / Case", "Agent (OM11)", "Invoice PDF via Send Invoice Documents on the contract account (May 2026) or attached from the case; only to a verified e-mail on file"],
    ["TR13", "Identity verification required", "Response / Case", "Agent – unverified sender", "No account details until verified; how to verify"],
    ["TR14", "Wrong mailbox / redirected", "Response / Case", "Agent", "Forwarded to the right team; case ID"],
    ["TR15", "Water-quality report received", "Response / Case", "Agent / autoflow – ZWQL", "Water Quality-approved safety advice; regulatory wording; ZREG note"],
    ["TR16", "Water-quality sample result", "Response / Case", "Agent – ZWQL milestone (OM08)", "Only if allowed by e-mail, else S/4 letter"],
    ["TR17", "Backflow test due / compliance", "Response / Case", "Agent – ZBKF", "Requirements, tester list link; attachment: test report form"],
    ["TR18", "Complaint acknowledgement", "Response / Case", "Autoflow – ZCMP", "Response deadline, reference"],
    ["TR19", "New service – documents needed", "Response / Case", "Agent – ZNSV", "Checklist, fees reference (5.0.0AI); attachment: application form"],
    ["TR20", "Hydrant meter rental confirmation", "Response / Case", "Agent – ZNSV / ZHY", "Pickup, deposit, return rules"],
    ["TR21", "Third-party authorisation needed", "Response / Case", "Agent – ZTPJ", "Authorisation form attachment"],
    ["TR22", "Planned work / flushing information", "Response / Case", "Agent (5.0.0AG)", "Library link in the body (hyperlinks as attachments removed August 2026), advice"],
    ["TR23", "Main-break update", "Response / Case", "Agent – ZINC parent / children (OM12)", "Status, restoration estimate; no bulk above limits (outage tool)"],
    ["TR24", "Office appointment confirmation", "Response / Case", "Agent – appointment from ZNSV / ZCMP / ZPAY / ZCOL / ZTPJ (5.0.0AK)", "Date, time (US format, Eastern), location, what to bring; reschedule contact"],
], [0.4, 1.4, 1.2, 1.6, 2.4], size=5.8)
D.body("Plain-language accessible HTML (alt text, no image-only content); case ID in subject so replies join the case; no full account / bank numbers – mask to last 4; dates en_US 'MMMM d, yyyy', America/New_York via templateConfiguration; date / time / number formatting kept on upload (March 2026); placeholders allowed in autoflow subjects; English at go-live, Spanish via recipient-language templates for autoflow (generally available since February 2026, communication language from the BP); naming 'TRxx – name'; team templates restricted by org unit (collections → Credit & Collections, WQ → Water Quality + CSC); owner CS process owner, legal / regulatory review for TR10, TR15, TR16, TR18.", "Template rules:")
D.body("1) Mail server: 8,000 / day and 20 channels suffice normally, but autoflow + agents + TR23 updates can spike – City SMTP relay removes limits; decide early (IT). "
       "2) Do not ignore DKIM / DMARC to fix forwarding – use trusted / authorised signing domains. "
       "3) Templates support Account / Contact / Individual Customer / Case; cross-object reference for Case templates in autoflow is generally available since 10 December 2026 – test whether the related service order's planned date can be referenced; fallback: copy date / window to a case extension field (service-order status back / autoflow) or the agent types it in TR05. "
       "4) E-mails to two mailboxes: the Solution Guide gives one interaction each; the 2026 changes (Exchange Online duplicate handling, first-channel case type) reduce duplicates – verify in TEST and keep the agent link / close rule as fallback. "
       "5) E-mail senders are not authenticated – TR13 and the verified-address rule for bill copies protect account data. "
       "6) Regulatory wording needs approval and version control – keep template versions in the build tracker. "
       "7) Records retention: outbound BCC archive vs SC V2 retention. "
       "8) TA01 / TA02 must exist before approval e-mail notifications work (5.0.0D).", "Review points:")
D.table(["ID", "Use case", "Setup"], [
    ["EM09", "Customer replies to autoflow acknowledgement", "Sender customerservice@; reply joins the case"],
    ["EM10", "Leak-adjustment instructions with form", "TR09 with standard attachment"],
    ["EM11", "Visit date confirmed by e-mail", "TR05; date from case extension field"],
    ["EM12", "Same e-mail to two mailboxes", "Behaviour as verified (first channel decides case type); agent links / closes any duplicate"],
    ["EM13", "Unknown sender asks for a balance", "TR13; no data disclosed"],
    ["EM14", "Collections template hidden from CSR", "Org-unit restriction on template"],
    ["EM15", "Approval request to supervisor inbox", "TA01 with {{uiLink}}; e-mail notification on"],
    ["EM16", "Payment-plan dates in US format", "templateConfiguration en_US / America/New_York"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Shared mailboxes, server-side auto-forward, SPF / DKIM, MAIL FROM domain; mail-server decision", "City IT"],
    ["2", "Allow text/html", f"{AS} Data Administration › MIME Types"],
    ["3", "Own SMTP (if chosen – City Exchange Online with OAuth 2.0 certificate, restricted availability since June 2026); authorised signing / trusted domains; blocked senders / domains", f"{AS} Emails › MTA Configuration"],
    ["4", "Channels per 4.3.2: direction, object Case, sender name, Reply-To, BCC, org units + emailChannelService rules, case determination, auto-create customer off", f"{AS} Emails › Channels"],
    ["5", "Restricted-availability requests only if wanted: SMTP OAuth for Exchange Online, failure-notification subscription, first-channel case type, new e-mail editor (access restriction and recipient language are generally available)", "SAP"],
    ["6", "TB01 (per-channel variants), TS01, TA01 / TA02, TR01–TR24 – HTML, attachments, Placeholder tab, Viewer", f"{AS} Email Templates"],
    ["7", "templateService rules; Business Restrictions by org unit", "Roles / Templates"],
    ["8", "Case extension field 'Next appointment' filled from service-order status", "6.1"],
    ["9", "Autoflow triggers for TR01, TR02, TR04, TR05, TR06, TR10, TR18", "5.0.0E"],
    ["10", "Daily inbound / outbound monitor, reprocess", "5.0.0C"],
    ["11", "Template owner, legal review list, version log", "Build tracker"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["ET-5", "Reply to autoflow acknowledgement", "Joins the case; no new case"],
    ["ET-6", "Each template in Viewer with a test case", "Placeholders filled; branding wraps; signature correct"],
    ["ET-7", "TR09 sent", "PDF attachment included"],
    ["ET-8", "TR05 with appointment from the order", "Correct date / window, US format, Eastern time"],
    ["ET-9", "CSR opens template list", "Restricted templates hidden"],
    ["ET-10", "E-mail to two channel addresses", "Behaviour as verified (one case with first-channel case type, or two interactions); handled per run book"],
    ["ET-11", "Approval step with e-mail notifications", "TA01 received; link works"],
    ["ET-12", "Outbound to Gmail / Outlook test boxes", "Delivered, not spam; DKIM pass; BCC copy"],
    ["ET-13", "Spoofed sender (security)", "DKIM / DMARC checks reject or flag"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Mail server (SAP default vs City SMTP relay)", "IT / BPD-02"],
    ["Final mailbox list (newservice@?)", "BPD-02"],
    ["Outbound BCC archive", "Records management"],
    ["E-mail access restriction by channel organization", "BPD-02"],
    ["Spanish templates", "BPD-02"],
    ["Template owner and legal-review set", "CS / legal"],
    ["Appointment date on the case (field and source)", "BPD-05 / integration"],
], [4.6, 2.4], size=6.6)

D.h("4.4 Knowledge base, notes, attachments, library", 2)
steps([
    ("Knowledge provider", f"{AS} Integration › Communication Configuration › copy 'Knowledge Base Provider: SAP Build Work Zone'", "Source per 4.11 decision (SharePoint mashup, Work Zone / NICE native widget, or Library). If Work Zone: SAML trusted IdP + OAuth client in Work Zone; outbound communication system with OAuth 2.0 SAML bearer; API path for KB search", "SG 300–306, 321–327"),
    ("Note types", f"{AS} Data Administration › Note Types", "User-defined codes start with Z, 2–4 characters; in-use types cannot be deleted. ZCST Customer statement, ZINT Internal, ZRES Resolution, ZFLD Field note, ZREG Regulatory, ZMIG Migrated note (CRM history)", "SG 721"),
    ("Note type assignment", f"{AS} Data Administration › Note Types Assignment", "Per business service: Enabled, Internal, Updatable By, Update Latest Only, Deletable By, Delete Latest Only, Max Count – values in the table below. A type cannot be unassigned once a note exists; assign ZMIG before the first migration mock", "SG 721–722"),
    ("Note templates", f"{AS} Feature Activation Hub (Note Templates) › Data Administration › Note Template", "Add apps sap.crm.templateservice.uiapp.template (agents) and …templateAdmin (admins) to the business roles; HTML layout with placeholders such as {{givenName}}; restrict by org unit where needed. Usable in Cases only. Templates in the table below", "SG 722–724"),
    ("Attachment / link types", f"{AS} Data Administration › Attachment and Link Types / Assignment", "ZOWN Ownership / lease, ZDTH Death certificate, ZBNK Bankruptcy order, ZPHO Photo, ZWQR Water-quality result, ZLFC Laserfiche link", "SG 713–714"),
    ("Attachment configuration", f"{AS} Data Administration › Attachment Configuration; MIME Types", "Size limit per City policy (≤200 MB); PDF, JPG, PNG, DOCX, XLSX, MSG", "SG 714–720"),
    ("Library", "Library › folders and access", "CSR reference: rate schedules, forms, policies, scripts – folders, access and governance in 4.12", "SG 766–775"),
])
D.body("Note types and rules (proposal – confirm in the BPD-03 workshop 'Forms, notes, attachments and library'):", "Notes:")
D.table(["Note type", "Use", "Assigned to", "Internal", "Updatable By", "Deletable By", "Max Count"], [
    ["ZCST Customer statement", "What the customer said or asked, in their words", "Case, Account, Individual Customer, Phone Call", "No", "Self (Update Latest Only)", "None", "–"],
    ["ZINT Internal", "Working notes between agents and back office", "Case, Account, Individual Customer, Phone Call, Task", "Yes", "Self", "None", "–"],
    ["ZRES Resolution", "How the case was resolved; feeds the closure summary", "Case", "No", "Self (Update Latest Only)", "None", "1"],
    ["ZFLD Field note", "Findings from field work (Clevest / S/4 order completion)", "Case", "Yes", "None", "None", "–"],
    ["ZREG Regulatory", "Water-quality, LCRR, backflow and formal-complaint evidence", "Case", "Yes", "Self (Update Latest Only)", "None", "–"],
    ["ZMIG Migrated note", "CRM 7.0 history loaded by data migration (step A4a)", "Phone Call, Email, Task, Case (+ Account, Individual Customer if in scope)", "Yes", "None", "None", "–"],
], [1.2, 1.7, 1.6, 0.5, 0.9, 0.6, 0.5], size=6.6)
D.body("Note templates (Cases only; proposal – confirm per case type in the BPD-03 / BPD-04 / BPD-05 / BPD-07 workshops). Upload files NT01–NT07 from the project folder Solution Design / Service Cloud / Note Templates (Template Type Response Template, Object Type Case, Channel Type Note; Documents tab). Templates give a consistent free-text narrative; structured facts stay in the case intake forms, so the agent is not asked twice:", "Templates:")
D.table(["Template", "Case type", "Note type", "Sections / placeholders"], [
    ["Identity verification", "All", "ZINT", "Caller, relationship to account, verification method, result"],
    ["High-bill investigation summary", "Billing inquiry", "ZRES", "Period, usage vs prior year, AMI hourly finding, leak indication, outcome"],
    ["Adjustment justification", "ZADJ", "ZINT", "Adjustment type, policy limit, amount, evidence, approver"],
    ["Water-quality complaint", "ZWQL", "ZREG", "Symptom, location, sample taken, lab reference, customer advice given"],
    ["Payment arrangement agreed", "ZPAY", "ZRES", "Amount, instalments, first due date, broken-promise rule explained"],
    ["Disconnection-hold decision", "ZCOL", "ZINT", "Hold reason (medical, weather, dispute), evidence, end date, approver"],
    ["Move details confirmed", "ZMOV", "ZRES", "Move date, premise, final-read method, deposit, order created"],
], [1.6, 1.0, 0.7, 3.7], size=6.6)

D.table(["Notes touchpoint", "Where", "Behaviour"], [
    ["Live call / chat", "Agent Desktop session information (notes field)", "Saved on the interaction – what was promised"],
    ["Case handling", "Case › Notes (note types and templates)", "Case timeline; rich text"],
    ["Back-office exceptions (BPEM)", "Premise › Exceptions › notes", "Synchronised with the S/4 clarification case (isu_c4c_v2_bpem) – visible to billing in Fiori"],
    ["Approvals", "Approval step / approval notification", "Justification and approver comment kept with the case"],
    ["Service orders (if SC V2 service orders used)", "Service order › Notes (S007 Internal Memo, S008 Customer Memo)", "Replicated with the order"],
], [1.7, 2.4, 2.9], size=6.4)
D.body("The assignment screen may also show an integration direction (inbound / outbound / bidirectional with S/4) – verify in the tenant. An alternative design with one note type per case type (e.g. justification, approval, collections, move notes) was reviewed; the six generic types above are kept because they work across all case types and keep the per-service limit low. Approval thresholds quoted elsewhere ($250 / $2,500) differ from 5.0.0D ($100 / $1,000) – confirm in BPD-04.", "Notes design:")
D.h("4.4.1 Note type assignment per business service", 3)
D.body("A note type is only offered to agents on the objects (business services) it is assigned to. Each business service already carries SAP's standard types – for example Service Order has S007 Internal Memo and S008 Customer Memo – and the client's Z types are added next to them. Seen in the tenant on 10 Dec 2026: Account, Service Order, Individual Customer, Contact, Product, Competitor Product, Phone Call, Chat, In-Person Interaction, Letter Interaction, Competitor, Change Project, Return Order (the list continues when scrolled: Case, Email, Task and others).", "How it works:")
D.table(["#", "Step", "Detail"], [
    ["1", "Open the screen", f"{AS} Data Administration › Note Types Assignment"],
    ["2", "Select the business service", "Left pane, e.g. Case. The right pane shows Assigned Note Types (standard and custom) and the Changes tab"],
    ["3", "Add the custom type", "+ › choose the Z type (it must exist in Note Types first)"],
    ["4", "Set the rules", "Enabled; Internal; Updatable By (All / Self / None); Update Latest Only; Deletable By (All / Self / None); Delete Latest Only; Max Count – scroll the table right to see all columns"],
    ["5", "Accept and repeat", "Accept (✓) per row; repeat for every business service in the matrix below"],
    ["6", "Standard types", "Leave SAP's standard types as they are where integration or reports use them. Where only Z types should be used, switch the standard type's Enabled off before go-live – a type cannot be unassigned once a note exists"],
    ["7", "Check", "Open a record of that object as an agent: only the expected types are offered in the note editor"],
], [0.3, 1.6, 5.1], size=6.8)
D.body("Assignment matrix (proposal – Y = assign; blank = do not assign):", "Matrix:")
D.table(["Business service", "ZCST", "ZINT", "ZRES", "ZFLD", "ZREG", "ZMIG", "Standard types / remarks"], [
    ["Case", "Y", "Y", "Y (max 1)", "Y", "Y", "Y", "Main object for notes; templates are available here only"],
    ["Account", "Y", "Y", "", "", "", "Y*", "Commercial customers; *only if customer-level CRM notes are migrated (Q 01.14)"],
    ["Individual Customer", "Y", "Y", "", "", "", "Y*", "Residential customers; *as for Account"],
    ["Phone Call", "Y", "Y", "", "", "", "Y", "Migrated call history and live calls"],
    ["Email", "", "Y", "", "", "", "Y", "Migrated e-mail history; the e-mail body itself is not a note"],
    ["Task", "", "Y", "", "", "", "Y", "Migrated follow-ups and live tasks"],
    ["In-Person Interaction / Letter Interaction", "Y", "Y", "", "", "", "Y*", "*only if ZMIG_CHANNEL maps walk-ins or letters to these objects"],
    ["Service Order", "", "", "", "", "", "", "Keep standard S007 Internal Memo / S008 Customer Memo; check how the S/4HANA service order integration transfers texts before adding Z types"],
    ["Contact", "", "", "", "", "", "", "Keep standard types; contact persons rarely need notes"],
    ["Product, Competitor, Competitor Product, Change Project, Return Order, Chat", "", "", "", "", "", "", "Not used for notes – leave as delivered"],
], [1.8, 0.45, 0.45, 0.6, 0.45, 0.45, 0.45, 2.35], size=6.4)

D.h("4.4.2 UAT scenarios – notes", 3)
D.body("Run with the business roles of the agent, back-office user, supervisor and auditor. Pass when every expected result holds.")
D.table(["#", "Scenario", "Steps", "Expected result"], [
    ["N01", "High-bill call", "Create billing inquiry case › add ZCST customer statement › add ZINT AMI finding › close with ZRES using the High-bill investigation template", "Template fills the case data; ZINT is marked internal; case closes with one resolution note"],
    ["N02", "Second resolution blocked", "On the same case try to add a second ZRES", "Blocked by Max Count 1"],
    ["N03", "Edit and delete rules", "Agent edits own latest ZRES; tries an older own note; another agent tries to edit it; anyone tries to delete it", "Only the author's latest note is editable; no delete option for anyone"],
    ["N04", "Leak adjustment approval", "ZADJ case › ZINT with Adjustment justification template › send for approval", "Approver sees type, policy limit, amount, evidence and approver in one note"],
    ["N05", "Field finding", "Complete a turn-on order (Clevest / S/4) › open the case", "ZFLD note present (by integration or back office per decision); not editable"],
    ["N06", "Water-quality complaint", "ZWQL case › ZREG with Water-quality complaint template", "Note saved; cannot be deleted; visible to Water Quality team"],
    ["N07", "Disconnection hold", "ZCOL case › ZINT with Disconnection-hold decision template; a second agent opens the account next day", "Second agent sees reason, evidence, end date and approver"],
    ["N08", "Migrated history", "Open a migrated customer › timeline › CRM call note", "ZMIG note with '[CRM <text ID> <description>]' first line; read-only for every role"],
    ["N09", "Identity verification", "Start a call › ZINT with Identity verification template", "Caller, method and result recorded before account details are given"],
    ["N10", "Move confirmed", "ZMOV case › ZRES with Move details confirmed template", "Move date, premise, final-read method, deposit and order recorded"],
    ["N11", "Right types per object", "Open the note editor on Case, Account, Phone Call, Email, Task and Service Order", "Only the types in the matrix (4.4.1) are offered; disabled standard types do not appear"],
    ["N12", "Internal vs customer-facing", "Add ZINT and ZCST on a case; check any customer-facing output (SEW portal, letters, e-mail) that shows notes", "ZINT never appears outside SC V2; ZCST appears only where agreed"],
    ["N13", "Template access", "Agent of another org unit opens the template list", "Restricted templates are not offered; unrestricted ones are"],
    ["N14", "No sensitive data", "Spot-check 20 UAT notes", "No card numbers, full SSNs or medical details in note text – documents attached with the right attachment type instead"],
], [0.4, 1.3, 2.9, 2.4], size=6.4)

D.h("4.4.2A Where note templates are 'assigned'", 3)
D.body("In the standard a note template is not assigned to a note type or to a case type – the agent picks it while writing a case note (Solution Guide §42.7–42.8). Four settings decide who sees it and where:")
D.table(["Control", "Where", "Effect"], [
    ["Object Type / Channel Type", f"{AS} Data Administration › Note Templates › General Information (Case / Note)", "Template is offered in case notes"],
    ["Business Restrictions", "Note Templates › template › Business Restrictions › Organizational Units › search and add", "Only agents of the selected org units see it; with no unit added, everyone sees it – the only real 'assignment'"],
    ["Business role", f"{AS} Users and Control › Business Roles", "sap.crm.templateservice.uiapp.template for agents, …templateAdmin for admins – without it there is no Add Template icon"],
    ["Feature Activation Hub", f"{AS} System Preferences › Feature Activation Hub", "Note Templates switched on"],
], [1.4, 2.8, 2.8], size=6.6)
D.body("Not in the standard: picking a note type (e.g. ZRES) does not filter the template list, and a case type (e.g. ZADJ) does not limit which templates appear. Steer it instead with:", "Limits:")
D.table(["Technique", "How", "Proposal"], [
    ["Restrict by team", "Business Restrictions per template", "NT04 Water quality → Water Quality unit; NT03 Adjustment and NT06 Disconnection hold → Billing / Collections back office; NT02, NT05, NT07 → Customer Service and back office; NT01 Identity verification → no restriction"],
    ["Naming convention", "Template Name = '<case type> – <purpose> (<note type>)'", "e.g. 'ZADJ – Adjustment justification (ZINT)', 'ZWQL – Water-quality complaint (ZREG)', 'ALL – Identity verification (ZINT)'"],
    ["Point to it in the case flow", "To-Do step text in the case type", "ZADJ step 'Check policy and history': 'Add an internal note with template ZADJ – Adjustment justification'"],
], [1.4, 2.0, 3.6], size=6.6)
D.body("If a later release offers a field that links a template to a note type or case type, record it here and use it instead of the naming convention.")

D.h("4.4.3 End-to-end test – case creation, assignment, notes and templates", 3)
D.body("Run in the test tenant with fictitious data (e.g. 'Test Customer Notes 01'). Steps 1–4 are set up once; steps 5–9 are the test itself and cover UAT scenarios N01, N02, N03, N09 and N11.")
D.table(["Step", "Where", "What to do", "Check"], [
    ["1 Note types", f"{AS} Data Administration › Note Types", "+ in User-Defined Note Types: ZCST, ZINT, ZRES, ZREG (ZFLD and ZMIG later); ✓ per row", "Codes start with Z, 2–4 characters; try in the test tenant first – used types cannot be deleted"],
    ["2 Assign to Case", f"{AS} Data Administration › Note Types Assignment › Case", "+ per type with the rules of 4.4 (ZRES Max Count 1; Deletable By None for all); scroll the row right for all columns; ✓", "Leave SAP's standard types until the client decides"],
    ["3 Switch on templates", f"{AS} Feature Activation Hub; Users and Control › Business Roles", "Activate Note Templates (irreversible); add sap.crm.templateservice.uiapp.template (agent role) and …templateAdmin (admin role); sign out and in", "Add Template icon appears in the case note editor"],
    ["4 Upload templates", f"{AS} Data Administration › Note Templates", "+ › name › Response Template / Case / Note › Documents › Upload NT01–NT07 › Viewer › Placeholder › Save", "Placeholder tab lists displayId and subject; otherwise correct the title line in the HTML"],
    ["5 Create a case", "Cases › + (or Create › Case on the customer)", "Case type (e.g. ZBIL, ZADJ, ZWQL), test customer, subject 'Test – high bill November', priority, category, contract account / premise if shown › Save", "Case ID created; status Open"],
    ["6 Assign", "Case › Processor / Assigned To; Service Team", "Assign to Me or to a test agent; or check that routing (Cases › Case Routing to Team) placed it in the expected team", "Case in the assignee's worklist; status Open / In Process"],
    ["7 Notes with templates", "Case › Notes › +", "Pick the note type first (ZINT) › Add Template › Identity verification › overwrite the hints › Save; add ZCST and ZINT free text; add ZRES with High-bill investigation summary", "Template text fills in, with case ID and subject in the title"],
    ["8 Rules", "Same case; second test agent", "Second ZRES; edit latest vs older own note; second agent edits your note; try delete; look at ZINT / ZREG; open notes on Service Order; agent role without the template app", "Refused / allowed / not allowed / no delete / marked internal / Z types not offered / no Add Template icon"],
    ["9 Close and record", "Case › status Completed / Closed", "Close the case; record pass / fail with screenshots against N01–N14 (4.4.2)", "ZRES still present and read-only"],
], [1.1, 1.6, 2.6, 1.7], size=6.4)
D.table(["Problem", "Likely cause", "Fix"], [
    ["Note type not offered", "Not assigned to Case or Enabled off", "Step 2"],
    ["No Add Template icon", "Template app missing from the role or Feature Activation Hub not on", "Step 3, then sign out and in"],
    ["Template not offered", "Business Restrictions limit it to another org unit", "Clear the restriction or add the unit"],
    ["Title shows {{displayId}}", "Placeholder name differs in the tenant", "Use the name from the Placeholder tab and re-upload"],
], [1.6, 2.7, 2.7], size=6.6)

D.h("4.5 Output management – e-mails, letters and print forms", 2)
D.body("Principle (letter catalogue and inbound mail in 4.5.2B): SC V2 sends e-mails; S/4HANA produces letters and bills (it holds the mailing address, correspondence history, print-shop interface and legal texts). SC V2 Output Management (main template, Adobe form templates, form template rules – Solution Guide §39) is used minimally; outbound letters from SC V2 itself need SAP Document Presentment by OpenText (separate licence, not in scope).")
D.table(["Output", "Produced in", "Reaches the customer", "Seen by the agent in SC V2"], [
    ["Bills, final bills, budget-billing plans", "S/4HANA (print workbench / Adobe forms, print shop)", "Paper, e-bill (portal)", "Invoice PDF via 'Get Invoices PDF' (Financials configuration)"],
    ["Dunning, disconnection notices, deposit letters", "S/4HANA FI-CA correspondence", "Paper / e-mail per S/4 settings", "Correspondence history (Collections configuration)"],
    ["CSR letters (move confirmation, payment arrangement, adjustment result, meter test …)", "S/4HANA, triggered by the 'Request Letter' custom service (D3 / D7)", "Print shop / mail, or PDF by e-mail", "Letter request status and optional PDF on the case / timeline"],
    ["Customer e-mails (acknowledgement, resolution, appointment, reminders)", "SC V2 e-mail templates, sent by agent or autoflow", "E-mail", "E-mail interaction on the case"],
    ["Approval e-mails", "SC V2 approval request / response templates", "E-mail to approvers", "Approval history"],
    ["Notes and internal summaries", "SC V2 note templates (4.4)", "Internal", "Case notes"],
    ["SC V2 print forms (case summary PDF)", "SC V2 Output Management", "PDF to print or attach", "Output history on the document"],
    ["Outbound letters from SC V2", "SAP Document Presentment by OpenText", "Mail", "Letter interaction – not in scope"],
], [1.7, 1.9, 1.4, 2.0], size=6.4)
D.h("4.5.1 Output use cases", 3)
D.table(["ID", "Use case", "Trigger", "Output", "Where configured"], [
    ["OM01", "Case acknowledgement", "Case created from e-mail or portal", "E-mail 'We received your request, case {ID}'", "E-mail template + autoflow (case created, channel e-mail)"],
    ["OM02", "Resolution e-mail", "Case completed", "E-mail with resolution text", "E-mail template + autoflow (status Completed)"],
    ["OM03", "Appointment / field visit", "Service order scheduled (Clevest via S/4)", "E-mail with date and window", "E-mail template + autoflow on service-order status"],
    ["OM04", "Customer-action reminder", "Customer Action > 10 days", "Reminder e-mail", "Scheduled autoflow + template"],
    ["OM05", "Move confirmation letter", "ZMOV / move completed", "S/4 letter (paper or PDF)", "Request Letter → Integration Suite → S/4 correspondence"],
    ["OM06", "Payment arrangement confirmation", "ZPAY completed", "S/4 letter and / or e-mail", "Request Letter or e-mail template"],
    ["OM07", "Adjustment decision", "ZADJ approved / rejected", "S/4 letter with credit amount", "Request Letter; amount from the S/4 posting"],
    ["OM08", "Water-quality response / sample result", "ZWQL milestone", "E-mail or letter with regulatory text", "E-mail template (if allowed) or S/4 letter; ZREG note keeps the evidence"],
    ["OM09", "Formal complaint response", "ZCMP approved response", "Signed letter (PDF)", "S/4 letter, or SC V2 form template if drafted in SC V2"],
    ["OM10", "Approval request", "Approval step", "Approval e-mail", "Approval request / response templates"],
    ["OM11", "Bill copy on request", "Customer request", "Invoice PDF by e-mail", "Get Invoices PDF + attach to e-mail from the case"],
    ["OM12", "Main-break notice", "ZINC parent incident", "E-mail to child-case customers", "E-mail template; mass sending to decide (no campaign tool in scope)"],
    ["OM13", "Case file for regulator / council", "On request", "PDF case summary", "SC V2 form template (if a case form exists) or export"],
], [0.5, 1.3, 1.4, 1.6, 2.2], size=6.2)
D.h("4.5.2 Configuration", 3)
D.body("A. SC V2 e-mail templates", "Setup:")
D.table(["#", "Where", "What to do"], [
    ["A1", f"{AS} Data Administration › MIME Types", "Allow text/html (prerequisite for HTML templates)"],
    ["A2", f"{AS} Email Templates", "Branding template (header, footer, colours); response / workflow templates per use case – upload HTML layout, placeholders (case ID, customer name, subject), language variants (English; Spanish if required); catalogue TB01–TR23 in 4.3.3"],
    ["A3", "Email Templates › Business Restrictions", "Restrict team-specific templates by org unit"],
    ["A4", f"{AS} Business Flow › Autoflow / Scheduled Autoflow", "Case: condition (status, case type, channel) → action Send e-mail with template and recipient (case contact) – OM01–OM04"],
    ["A5", f"{AS} Email › Channels", "Outbound sender address per mailbox (e.g. customerservice@), aligned with inbound channels (4.3)"],
], [0.4, 2.0, 4.6], size=6.6)
D.body("B. S/4HANA letters triggered from SC V2 (D3 / D7)", "Setup:")
D.table(["#", "Where", "What to do"], [
    ["B1", f"{AS} Extensibility › Custom Services", "Custom service 'Request Letter': letter type, case ID, contract account, business partner, free text"],
    ["B2", "Case types ZMOV, ZPAY, ZADJ, ZCMP, ZWQL", "Button or case-flow step 'Request letter'"],
    ["B3", "Integration Suite – package 'NNWW SCv2 Extensions'", "iFlow → S/4 correspondence / print workbench with the letter form per type"],
    ["B4", "Return path", "Status and optional PDF link written back to the case (note / attachment) and timeline"],
    ["B5", "Letter catalogue (BPD-08)", "One row per CSR letter: trigger, case type, S/4 form, channel (print / e-mail), approval"],
], [0.4, 2.4, 4.2], size=6.6)
D.body("C. SC V2 Output Management (minimal)", "Setup:")
D.table(["#", "Where", "What to do"], [
    ["C1", f"{AS} Output Management › Maintain Main Template", "Logo (≤40 × 20 mm), sender address, header divider, up to 4 footer blocks (phone, website, hours); Is Default on; org-unit variants only if needed (search runs up the org hierarchy, then default)"],
    ["C2", f"{AS} Output Management › Maintain Form Template", "Only if a case summary PDF is required: copy the SAP template, edit in Adobe LiveCycle Designer (.xdp, SAP Note 2187332), language variant, publish; used templates cannot be deleted"],
    ["C3", f"{AS} Output Management › Select Form Template", "Rule for entity Case (first match wins; blank parameter = any)"],
    ["C4", f"{AS} Users and Control › Business Roles", "Output Management service for administrators only"],
], [0.4, 2.2, 4.4], size=6.6)
D.h("4.5.2A S/4HANA correspondence and the letter request (D3 / D7)", 3)
D.table(["Item", "Detail"], [
    ["Volumes (RFP, per year)", "≈1.17 M bills, ≈157 k correspondence documents, ≈35 k backflow letters, ≈24 k LCRR communications – all stay in S/4 mass print with the print / mail vendor"],
    ["Correspondence history", "Standard read from S/4 (isu_c4c_v2_corresp_hist_get) on the contract account Central and Correspondence tabs – issued letters, date, status"],
    ["Letter Type field", "Code-list extension field on Case (key-user extension) on page layouts of ZADJ, ZHBL, ZCMP, ZBKF (others as decided)"],
    ["Trigger", "Request Letter action / custom service → Integration Suite iFlow with case ID, contract account, business partner, letter type, optional note / address"],
    ["S/4 side", "Correspondence request created (FI-CA correspondence, correspondence types, Print Workbench forms, mass print run); correspondence ID returned and visible in correspondence history and on the case timeline"],
    ["S/4 configuration (functional team)", "FI-CA correspondence customizing (correspondence types, application forms), correspondence events for language / recipient / address / dispatch, Output Control (BRFplus / OPD) where used – per S/4 design"],
    ["Paperless and final-bill address", "Standard: contract account invoice delivery method; Move-Out wizard mailing-address step"],
    ["Optional", "SC V2 PDF output (main / form templates, 4.5.2 C); OpenText Document Presentment mashup only if licensed"],
], [1.7, 5.3], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["OT-7", "Request Letter on ZADJ / ZHBL / ZCMP / ZBKF", "Correspondence request in S/4; ID returned to the case"],
    ["OT-8", "Open correspondence history", "Issued letter listed"],
    ["OT-9", "Move-out with a forwarding address", "Final bill destination updated in S/4"],
], [0.6, 3.0, 3.4], size=6.6)
D.h("4.5.2B Letters – catalogue, requests and inbound mail", 3)
D.table(["Item", "Rule"], [
    ["Letter interactions (SG §18.3.6)", "Inbound and outbound letters as interactions; inbound by API from a scanning solution or by attaching a scanned image in the case; case from an inbound letter; outbound from the case with SAP Document Presentment by OpenText (mashup); scanning set-up outside SAP scope"],
    ["Setup", "Letter interaction service + app in business roles; mashup for outbound letters on the case detail screen"],
    ["Channel type", "What's New October 2025: channel type for letter interactions (contact by post)"],
    ["SC V2 Output Management", "Adobe form templates for SC V2 document PDFs (e.g. case summary) – not a correspondence engine, no print-shop interface"],
    ["Utilities add-on", "Correspondence history from S/4 (isu_c4c_v2_corresp_hist_get) on contract account Central / Correspondence tabs; Send Invoice Documents by e-mail (May 2026); no standard 'create letter' action – hence D3 / D7"],
    ["Attachments", "Scanned letters as ZCOR attachments on case or interaction (4.7)"],
], [1.5, 5.5], size=6.2)
D.table(["Letter flow", "System", "SC V2 role"], [
    ["Mass output – ≈1.17 M bills, ≈157 k correspondence, ≈35 k backflow, ≈24 k LCRR a year; dunning, disconnection, deposits", "S/4 FI-CA / IS-U correspondence; print vendor", "Read-only correspondence history; bill PDF"],
    ["CSR-requested letters (13 types, CRM programs #304, #306–#315, #318, #319)", "S/4 correspondence types Z3xx + Adobe forms, triggered by Request Letter (D3 / D7)", "Request from case or contract account; status / correspondence ID back; timeline entry"],
    ["Inbound paper letters (complaints, disputes, estate / legal, backflow reports)", "Mailroom scan", "Option A (recommended): scanned PDF as ZCOR attachment on a case; option B: letter interaction via scanning API"],
    ["Outbound letters authored in SC V2", "Document Presentment by OpenText", "Not used – no licence, duplicates S/4 correspondence"],
], [2.4, 2.4, 2.2], size=6.2)
D.body("Source: CRM inventory names adjustment, credit reference, high bill, shut-off, deceased and thank-you letters; OM05–OM09 add move, payment arrangement, complaint, water quality and meter test; the remainder is confirmed against #304–#319 in BPD-08.", "CSR letter catalogue (working list):")
D.table(["Code", "Letter", "Requested from", "Approval / restriction", "Source"], [
    ["L01", "Adjustment / credit notice", "ZADJ after approval", "Approval (5.0.0D)", "CRM inventory, OM07"],
    ["L02", "High-bill investigation result", "ZHBL", "–", "CRM inventory"],
    ["L03", "Customer credit reference letter", "Contract account", "–", "CRM inventory, D3 / D7"],
    ["L04", "Shut-off / service-interruption letter (CSR-triggered, not dunning)", "ZCOL / contract account", "Collections roles", "CRM inventory"],
    ["L05", "Deceased customer / estate letter", "Contract account / ZTPJ", "Senior CSR / Billing only", "CRM inventory, TDD"],
    ["L06", "Thank-you / compliment reply", "ZCMP", "–", "CRM inventory"],
    ["L07", "Move-in / move-out confirmation", "ZMOV / move", "–", "OM05"],
    ["L08", "Payment arrangement confirmation", "ZPAY", "–", "OM06"],
    ["L09", "Formal complaint response", "ZCMP", "Manager approval (+ Legal)", "OM09"],
    ["L10", "Water-quality response / sample result", "ZWQL", "Water Quality approval; regulatory text", "OM08"],
    ["L11", "Meter test result", "ZHBL / meter test", "–", "4.5"],
    ["L12", "Backflow notice re-issue (mass letters stay S/4)", "ZBKF", "Cross-Connection", "Volumes"],
    ["L13", "To confirm (#304–#319 inventory)", "–", "–", "BPD-08"],
], [0.4, 2.2, 1.4, 1.6, 1.4], size=6.0)
D.body("1) 13 vs 16 letters – reconcile before building value mapping NNWW_SCV2_S4_LETTER (L01–L13 → Z3xx). "
       "2) The S/4 paperless / communication preference decides e-mail or paper; D3 / D7 delivery channel only as override; no double sending (TR10 says 'letter follows'). "
       "3) S/4 holds the mailing address; an alternative address in the request (estate, third party) needs role restriction and audit. "
       "4) ZADJ, ZCMP, ZWQL letters only after approval – Request Letter visible by case status. "
       "5) FAIL returns (closed contract account, BP without address) appear in 'Failed letters' for re-request. "
       "6) Correspondence history shows issued letters; PDF link from S/4 archive / print only if needed on the case (decision). "
       "7) Inbound option B needs a capture product, API build and letter interaction role – option A covers the volume with no build. "
       "8) Letter language follows S/4 correspondence language; large print via S/4 / print vendor. "
       "9) Clean core – Adobe forms rebuilt in S/4 2025, old custom programs retired.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["LR01", "Adjustment notice after approval", "ZADJ → Request Letter L01 → S/4 Z3xx → print / e-mail; ID back"],
    ["LR02", "Credit reference letter for a landlord", "Contract account → L03; history shows it"],
    ["LR03", "Executor asks for a deceased-account letter", "L05 Senior CSR only; estate address override with note"],
    ["LR04", "Complaint answered formally", "ZCMP approval → L09; signed PDF"],
    ["LR05", "'Did you send my letter?'", "Correspondence history on the contract account"],
    ["LR06", "Letter request fails (no address)", "FAIL; Failed letters view; fix in S/4, re-request"],
    ["LR07", "Paperless customer", "S/4 sends by e-mail; no print"],
    ["LR08", "Dunning / disconnection notice question", "S/4 mass correspondence; history read; no SC V2 request"],
    ["LR09", "Customer mails a written dispute", "Scan → ZCOR attachment → ZCMP / ZBIL case"],
    ["LR10", "Backflow tester mails a test report", "Scan → ZBKF case attachment (or backflow system)"],
    ["LR11", "CSR without collections role tries a shut-off letter", "Letter type not offered (code-list restriction)"],
    ["LR12", "Re-print a lost letter", "Re-request same type, or S/4 reprint from history"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Letter catalogue: codes, S/4 correspondence types, forms, case types, approval, channel, roles", "BPD-08"],
    ["2", "Correspondence types Z3xx, Adobe forms (clean-core rebuild), print vendor output, paperless rules", "S/4"],
    ["3", "Custom service Request Letter (D3 / D7) with code list L01–L13; code-list restriction by role (L04, L05)", f"{AS} Extensibility"],
    ["4", "Request Letter button on case types (ZADJ, ZHBL, ZCMP, ZBKF, ZPAY, ZMOV, ZWQL as catalogued) and contract account; visible after approval", "Adaptation / dynamic properties"],
    ["5", "Request / status iFlows; value mapping NNWW_SCV2_S4_LETTER", "Integration Suite"],
    ["6", "Timeline event 'Letter requested / produced'; view 'Failed letters'", "SC V2"],
    ["7", "Correspondence history tab in agent roles (standard)", "Roles"],
    ["8", "Inbound option A: ZCOR assignment on Case / interactions; mailroom procedure. Option B only if chosen: letter interaction service + app, scanning API", "4.7 / integration"],
    ["9", "Document Presentment mashup – not configured", "–"],
    ["10", "When to e-mail vs letter, approval first, failed-letter handling", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["LRT-1", "Request L01 after ZADJ approval", "S/4 correspondence; ID and status on the case"],
    ["LRT-2", "Request before approval", "Button hidden / blocked"],
    ["LRT-3", "L05 by a standard CSR", "Not offered"],
    ["LRT-4", "Request for a closed contract account", "FAIL with message; in Failed letters"],
    ["LRT-5", "Paperless customer", "E-mail output, no print"],
    ["LRT-6", "Correspondence history", "Issued letter with date / status"],
    ["LRT-7", "All 13 codes", "Each maps to the right Z3xx type and form"],
    ["LRT-8", "Scanned letter attached", "ZCOR attachment visible per access rules"],
    ["LRT-9", "Alternative address override", "Letter to override address; note and audit present"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Final letter list (13 vs 16) and codes", "BPD-08"],
    ["Approval and role per letter", "BPD-08"],
    ["Delivery channel rule (S/4 preference vs override)", "BPD-08"],
    ["PDF back to the case", "BPD-08 / integration"],
    ["Inbound letters option A vs B", "BPD-08"],
    ["Document Presentment (not used)", "BPD-08"],
    ["Spanish letters", "BPD-08"],
], [4.6, 2.4], size=6.6)
D.h("4.5.3 Decisions and tests", 3)
D.table(["Decision", "Where decided"], [
    ["Which CSR letters stay (16 letter types #304–#319 per Solution Design; BPD-08 question lists 13 – reconcile; working list L01–L13 in 4.5.2B); per letter S/4 correspondence type, case types, print or e-mail and approval", "BPD-08 (08.1)"],
    ["Branding and template standards; languages", "BPD-08 (08.2)"],
    ["Which correspondence history agents must see", "BPD-08 (08.3)"],
    ["Customer e-mails automatic (autoflow) or agent-triggered only", "BPD-03 / BPD-08"],
    ["Main-break notices from SC V2, the outage tool or the portal", "BPD-06 (main breaks) / BPD-08"],
], [4.6, 2.4], size=6.6)
D.table(["Test", "Steps", "Expected"], [
    ["OT-1", "E-mail to a shared mailbox creates a case", "Acknowledgement e-mail with case ID (OM01)"],
    ["OT-2", "Complete a case for a customer with language Spanish (if used)", "Resolution e-mail in the customer's language (OM02)"],
    ["OT-3", "Request letter from a ZMOV case", "S/4 letter produced; status (and PDF) back on the case (OM05)"],
    ["OT-4", "Customer asks for a bill copy", "Invoice PDF retrieved and attached to an e-mail (OM11)"],
    ["OT-5", "Generate a case PDF (if a form template is used)", "Main template logo, address and footer appear"],
    ["OT-6", "Agent of another team opens the template list", "Restricted templates not offered"],
], [0.6, 3.0, 3.4], size=6.6)

D.h("4.6 Mobile app (supervisors only)", 2)
D.body("Mobile Administration (Settings › Mobile Administration) controls the SAP Sales and Service Cloud mobile app (iOS / Android). The Solution Guide documents the role service Mobile Admin Service (sap.crm.service.mobileAdminService, app sap.crm.mobileadminservice.uiapp.mobile), mobile home-page cards (§5.3.2) and the Mobile Usage switch on mashups. Any other Mobile Administration settings are to be checked in the tenant. The mobile app uses the same business roles as the desktop; it is not a field-service tool – field crews use Clevest.")
D.table(["User group", "Mobile app", "Reason"], [
    ["CSRs (contact centre, walk-in)", "No", "Desktop agent workspace with CTI, e-mail and S/4 mashups"],
    ["Back office (billing, collections)", "No", "Desktop work"],
    ["Supervisors / managers", "Yes, optional", "Approvals away from the desk (5.0.0D), escalation and SLA alerts (5.0.0E), case look-up, analytics stories"],
    ["Field crews", "No – Clevest", "Field orders go S/4 → Clevest"],
    ["Water Quality / Compliance leads", "Optional", "Regulatory milestone alerts and case status"],
], [2.0, 1.2, 3.8], size=6.6)
D.table(["#", "Where", "What to do", "Note"], [
    ["1", f"{AS} Users and Control › Business Roles", "Supervisors keep their normal role (mobile shows only what the role allows); Mobile Admin Service for administrators only", ""],
    ["2", f"{AS} System Preferences › Home Page Mobile Relevant Cards", "Mark cards as mobile relevant", "SG §5.3.2"],
    ["3", f"{AS} Mobile Administration › Home Page", "Show approvals, notifications, my team's cases, escalations; hide desktop-only cards", ""],
    ["4", "Mashups (S/4, Clevest, portal)", "Mobile Usage off unless tested on a phone", ""],
    ["5", "Sign-in", "Single sign-on via SAP Cloud Identity / customer identity provider, as on desktop", ""],
    ["6", "Device policy (customer IT)", "Company or personal devices; device management (e.g. Intune) required or not", "Customer IT decision"],
    ["7", "Notifications", "Push notifications are the in-app notifications sent by autoflow and approvals", "No separate setup expected – verify"],
    ["8", f"{AS} Mobile Administration (other entries)", "Review the menu in the tenant and record any settings used", "Not in the Solution Guide"],
], [0.3, 2.3, 3.0, 1.4], size=6.4)
D.body("Configuration Reference v1.19 lists Mobile Administration settings S081–S099. Relevant only if a mobile persona is confirmed: S081 Tenant, S082 General (offline / sync), S083 Home Page, S092 Case (supervisors), S087 Account (key-account handlers). Sales objects (Opportunity, Lead, Sales Quote, Sales Order, Competitor, Subscription Contract) stay at SAP defaults; Appointment, Contact, Visit, Task, Registered Product, Individual Customer, Product, Phone Call normally not configured. Without a confirmed persona, Mobile Administration is out of scope for phase 1 and all settings stay at SAP defaults.", "Settings catalog:")
D.table(["Decision", "Where decided"], [
    ["Which user groups get the app (supervisors only?)", "BPD-03 / BPD-12"],
    ["Company or personal devices; device management required", "BPD-12 (security) / customer IT"],
    ["Approving adjustments on a phone acceptable to audit", "BPD-04 / audit"],
    ["Which home-page cards appear on mobile", "BPD-03"],
], [4.6, 2.4], size=6.6)
D.table(["Test", "Steps", "Expected"], [
    ["MO-1", "Supervisor signs in to the app with single sign-on", "Only the enabled home-page cards are shown"],
    ["MO-2", "ZADJ approval request raised", "Push notification on the phone; approving lets the case continue"],
    ["MO-3", "Escalate a case of the supervisor's team", "Escalation alert reaches the phone"],
    ["MO-4", "User without the role opens the app", "Cannot open cases"],
    ["MO-5", "Open a case with mashups", "Mashups with Mobile Usage off are not shown"],
], [0.6, 3.0, 3.4], size=6.6)

D.h("4.7 Data Administration – attachments, MIME types and audit logs", 2)
D.body("Settings › Data Administration (Solution Guide §42) controls what can be attached to records and which notes can be written. Notes are covered in 4.4; this section covers attachments, file formats and the related audit logs (Settings › Logs and Changes, §43).")
D.table(["Area", "What it does", "Key rules"], [
    ["Attachment and Link Types", "Own document or link types", "Code starts with Z; type Document or Link"],
    ["Attachment and Link Type Assignment", "Types offered per business service", "Assigned per business service"],
    ["MIME Types for Attachments", "Allowed / blocked file formats and extensions", "Long SAP-delivered list; text/html needed for HTML e-mail and note templates"],
    ["Attachment Configuration", "Max file size, password-protected files, thumbnails, download link validity", "≤200 MB; link validity ≤10 min; SAP advises against password-protected files"],
    ["Note Types / Assignment / Templates", "Kinds of notes, where allowed, preset texts", "See 4.4"],
    ["Logs and Changes › Audit Logs / Changes", "Security log (logins, configuration changes, personal data accessed / modified) and configuration change history", "Retention 7–14 months (default 7); export ≤30 days at a time, once per 24 h"],
], [1.8, 2.6, 2.6], size=6.4)
D.table(["Code", "Type", "Description", "Used on", "Example"], [
    ["ZPHO", "Document", "Photo / site evidence", "Case, Service Order", "Leak, meter, main-break or water-quality photo"],
    ["ZINV", "Document", "Repair / plumber invoice", "Case (ZADJ)", "Proof of leak repair"],
    ["ZLEG", "Document", "Legal document", "Case, Individual Customer, Account", "Bankruptcy notice, court order, estate letter"],
    ["ZOWN", "Document", "Ownership / tenancy proof", "Case (ZMOV), Individual Customer", "Lease, settlement statement, deed"],
    ["ZMED", "Document", "Medical / critical-need certificate", "Case, Individual Customer", "Medical hold – sensitive, see below"],
    ["ZLAB", "Document", "Lab / sample result", "Case (ZWQL)", "Water-quality sample result"],
    ["ZCOR", "Document", "Customer correspondence", "Case, interactions", "Scanned letter, e-mail attachment"],
    ["ZREG", "Document", "Regulatory / council record", "Case (ZCMP, ZWQL)", "Regulator inquiry, formal response"],
    ["ZMIG", "Document", "Migrated CRM attachment", "Case, customer", "Only if CRM attachments are migrated"],
    ["ZLNK", "Link", "External system link", "Case, Premise", "GIS map, Sentryx, S/4 document"],
], [0.5, 0.7, 1.6, 1.8, 2.4], size=6.4)
D.table(["Setting", "Recommendation", "Why"], [
    ["Max file size", "25 MB", "Matches typical e-mail limits"],
    ["Password-protected files", "Off", "Cannot be scanned or opened by colleagues"],
    ["Thumbnails", "On", "Quick photo preview"],
    ["Download link validity", "5 min", "Short-lived links (max 10)"],
    ["MIME allow", "pdf, jpeg / jpg, png, heic (add if missing), tiff, docx / doc, xlsx / xls, msg / eml (message/rfc822), txt, text/html", "What customers and staff send; templates"],
    ["MIME block", "x-bat, x-javascript, x-perl, x-shockwave-flash; macro-enabled Office (…macroEnabled.12); zip, rar, gzip, tar; application/octet-stream", "Malware risk; archives hide content – check octet-stream does not block legitimate uploads"],
    ["Audit log retention", "14 months", "Annual audit cycle plus margin; longer via IT exports"],
], [1.4, 3.4, 2.2], size=6.4)
D.body("ZMED and ZLEG: anyone who can open the case can see its attachments. Options: (a) keep in SC V2 with org-unit restriction, (b) record only a flag and expiry date in SC V2 (EX05) and keep the document in the records system / S/4 – recommended for medical documents. Never attach documents showing SSN, bank / card numbers or driver's licence (reminder in NT01–NT07 footers). Attachments follow the record's retention rules – agree retention per type with records management.", "Sensitive documents:")
D.table(["ID", "Use case", "Setting"], [
    ["DA01", "Customer e-mails leak photos – attached to the e-mail case", "MIME jpeg / heic; ZPHO; e-mail to case (5.0.0C)"],
    ["DA02", "Leak adjustment needs a plumber invoice before approval", "ZINV on ZADJ; validation if custom logic supports attachment checks (verify), else checklist step"],
    ["DA03", "Move-in needs ownership / tenancy proof", "ZOWN on ZMOV and Individual Customer"],
    ["DA04", "Bankruptcy or estate case", "ZLEG with restricted access"],
    ["DA05", "Water-quality complaint with lab result", "ZLAB + ZREG note; regulatory retention"],
    ["DA06", "Agent adds a GIS or Sentryx link", "ZLNK link type"],
    ["DA07", "Malicious file sent by e-mail", "Blocked MIME type – upload rejected"],
    ["DA08", "Audit asks who viewed a customer's personal data", "Audit log 'Personal data accessed'; 14-month retention; export"],
    ["DA09", "Migrated CRM documents", "ZMIG (if in migration scope)"],
], [0.5, 3.0, 3.5], size=6.4)
D.table(["#", "Where", "What to do", "Note"], [
    ["1", f"{AS} Data Administration › MIME Types for Attachments", "Allow / block per the list; text/html first", "Templates depend on it"],
    ["2", f"{AS} Data Administration › Attachment Configuration", "25 MB; password-protected off; thumbnails on; link validity 5 min", ""],
    ["3", f"{AS} Data Administration › Attachment and Link Types", "Create ZPHO … ZLNK", ""],
    ["4", f"{AS} Data Administration › Attachment and Link Type Assignment", "Per business service: Case, Individual Customer, Account, Service Order, E-mail / Letter interaction", ""],
    ["5", "Note types and templates", "See 4.4", ""],
    ["6", f"{AS} Logs and Changes › Audit Logs", "Retention 14 months; owner for exports if required", ""],
    ["7", "Transport", "Not stated in the guide – plan to re-key per tenant (as note types)", "Verify"],
], [0.3, 2.6, 3.0, 1.1], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["DT-1", "Upload jpg, heic and pdf to a case", "Accepted with the right type"],
    ["DT-2", "Upload .bat, .xlsm and .zip", "Rejected"],
    ["DT-3", "Upload a 30 MB file", "Rejected with size message"],
    ["DT-4", "Check types on ZADJ and on a service order", "ZINV offered on ZADJ; ZOWN not offered on service orders"],
    ["DT-5", "Use a download link after 5 minutes", "Link expired"],
    ["DT-6", "E-mail with a photo to a shared mailbox", "Case created with the attachment"],
    ["DT-7", "View a customer; check audit log and export", "'Personal data accessed' logged; export works"],
    ["DT-8", "User without org access opens a restricted case", "Case and attachments not accessible"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Attachment type list and naming", "BPD-03"],
    ["Medical and legal documents: SC V2 with restriction or flag only", "BPD-01 / BPD-12"],
    ["File size limit and formats (incl. HEIC)", "BPD-12 / customer IT"],
    ["Retention per type; CRM attachments migrated or not", "BPD-12 / migration"],
    ["Audit log retention and exports owner", "BPD-12"],
], [4.6, 2.4], size=6.6)

D.h("4.8 Tasks, Customer Insights, Business Documents and Surveys", 2)
D.table(["Area", "What it is", "Scope"], [
    ["Tasks", "Personal to-dos in Task Manager (My Day / My Planned / My Important) linked to customers and cases", "In scope – call-backs, follow-ups (appointments only for office meetings – 5.0.0AK)"],
    ["Customer Insights", "Overview on the account page: key metrics, highlights, timeline", "Limited – open cases, activities, custom highlights; no custom metrics at go-live (4.8.4)"],
    ["Business Documents", "Generative-AI extraction from attachments / e-mails into structured records on a case", "Not for go-live – phase 2 pilot (4.8.5)"],
    ["Surveys", "Survey design / runtime services and question bank – documented for sales reps", "Out of scope – customer surveys via Feedback (5.0.0F); detail in 4.8.2"],
], [1.4, 3.3, 2.3], size=6.6)
D.body("Task Manager: My Day (overdue and today), My Planned (by due date), My Important (urgent / immediate). Fields: subject, account, contact, category (default General Task), priority (default Normal), start / due date (default today), related items (e.g. case), owner, notes, attachments. Users set defaults in User Settings; administrators in general settings. A task is a free-standing reminder, unlike a case To-Do step. The autoflow e-mail action supports tasks.", "Tasks:")
D.table(["ID", "Use case", "How"], [
    ["TK01", "Call back with meter-test results", "Phone call 'Callback Required' or task linked to the case with due date"],
    ["TK02", "Chase a missing document (plumber invoice, lease)", "Task on ZADJ / ZMOV due in 10 days"],
    ["TK03", "Supervisor quality review", "Task to supervisor, category ZQA (4.8.1)"],
    ["TK04", "Back-office follow-up after an S/4 posting", "Task on the case for the next working day"],
    ["TK05", "Migrated CRM activities", "Task with ZMIG notes (migration A4a)"],
    ["TK06", "Overdue reminder", "Scheduled autoflow: due date passed, status Open → e-mail owner"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Note"], [
    ["1", "Task categories ZCB Call-back, ZDC Document chase, ZFU Follow-up, ZQA QA review, ZRG Regulatory follow-up, ZMG Migrated (4.8.1)", "Maintenance path not in the guide – verify"],
    ["2", "Defaults (priority, due date)", "General settings"],
    ["3", "Note type assignment for Task (4.4.1)", "Includes ZMIG"],
    ["4", "Roles: Task service and Task Manager app for CSRs, back office, supervisors", ""],
    ["5", "Optional overdue autoflow (TK06)", "5.0.0E"],
], [0.3, 4.2, 2.5], size=6.4)
D.body("Standard key metrics are sales-oriented (leads, opportunities, quotes, credit-limit usage, invoices, purchase orders, contracts, sales orders); only Open Cases and Activities apply. The S/4 integration package covers SD data, not utilities billing or contract accounts. Custom key metrics: ≤5, from a generic Integration Suite iFlow with a fixed JSON response (bar, column, pie, indicator). Custom highlights come from saved advanced filters. Roles: insightsService, insightsHighlightsService, Signal; apps …uiapp.insights and …insightsAdminApp. The guide describes the account details page – verify display for Individual Customers.", "Customer Insights:")
D.table(["ID", "Metric / highlight", "Source", "Go-live"], [
    ["CI01", "Open cases (standard)", "SC V2", "Yes"],
    ["CI02", "Cases last 12 months by type (custom, pie)", "SC V2 via iFlow", "Optional"],
    ["CI03", "Balance / overdue amount (custom, indicator)", "S/4 FI-CA via iFlow", "Only if add-on tabs are not enough"],
    ["CI04", "Consumption last 12 months (custom, column)", "S/4 / Sentryx via iFlow", "Only if add-on tabs are not enough"],
    ["CI05", "Open service orders (custom, indicator)", "S/4 via iFlow", "Optional"],
    ["CI06", "Highlight: open complaint / escalated case", "Custom highlight (filter)", "Yes"],
    ["CI07", "Highlight: case waiting on customer", "Custom highlight (filter)", "Yes"],
], [0.5, 2.8, 1.9, 1.8], size=6.4)
D.body("Structured header / line-item records on a case filled manually or by generative AI from attachments, e-mails or case text; schemas Invoice, Payment advice, Purchase order or custom; actions call external APIs; enabled per case type; export / import between tenants. SAP caveats: extraction schemas are not covered by SAP support or warranty; the product does not support collection, processing and storage of personal data; generative AI activation and Content Security Policy 'unsafe-eval' required. Phase 2 candidates: BD01 plumber invoice → ZADJ amount / date / vendor; BD02 commercial remittance advice; BD03 backflow test report. Not in go-live scope.", "Business Documents:")
D.body("Surveys – Design Time / Runtime / Administration and Question Bank are documented for sales representatives; the Service guide has no survey chapter. Customer satisfaction uses Feedback Flow or the case-flow Feedback step (5.0.0F). Internal checklists via Surveys only after go-live, if at all.", "Surveys:")
D.table(["Test", "Steps", "Expected"], [
    ["TI-1", "Create a task from a case due today", "In My Day; linked to the case"],
    ["TI-2", "Leave a task overdue (TK06 active)", "Reminder e-mail to owner"],
    ["TI-3", "Open an individual customer and an account", "Insights with Open Cases and custom highlights – note where it appears"],
    ["TI-4", "(If built) custom metric", "iFlow data in the right chart"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Mail server (default or customer); outbound BCC archive", "BPD-12 / customer IT"],
    ["Restricted-availability requests (SMTP OAuth, e-mail failure notification); e-mail restriction and recipient language are generally available", "Build team"],
    ["Task categories; who uses Task Manager", "BPD-03"],
    ["Customer Insights: highlights only or custom metrics (which) – 4.8.4", "BPD-01 / BPD-03"],
    ["Business Documents phase 2 pilot (BD02 recommended – 4.8.5)", "Post go-live roadmap"],
    ["Surveys out of scope; Feedback step or Feedback Flow", "BPD-08"],
], [4.6, 2.4], size=6.6)

D.h("4.8.1 Tasks – detailed design", 3)
D.table(["Item", "Rule (Solution Guide §49, autoflow §29, What's New)"], [
    ["Task Manager", "My Day (overdue + today; group by status / priority; Due Today Only); My Planned (active tasks owned / organized by me, Due Earlier … Due In the Future; no drag and drop between groups); My Important (Urgent / Immediate; filter status, due date, priority, category)"],
    ["Task card", "Subject, priority, status, date, start or due date / time, related items; notes and attachments icons"],
    ["Fields and defaults", "Subject (default Activity Task), account, primary contact (from account), category (default General Task), start / due (default due today), related items, priority (Normal), owner and organizer (logged-in user), status Open; defaults in general settings"],
    ["Statuses / priorities", "Open, In Process, Completed, Canceled (completed hidden by default); Immediate, Urgent, Normal, Low"],
    ["User settings", "Each user sets defaults for new tasks and filters for My Day / My Planned"],
    ["Create from", "Task Manager, account / customer, case Activities section (restricted availability, July 2025), Customer Hub"],
    ["Automation", "Autoflow supports Tasks (Send Email, scheduled rules); no 'create task' autoflow action; case-flow To-Do steps are checklist steps, not tasks"],
    ["Agent Inbox", "Generally available since October 2026; can list tasks with other assignments"],
    ["Other", "Note types on Task (4.4.1); Data Import (migration); tasks count as limited-user transactions"],
], [1.3, 5.7], size=6.0)
D.body("Personal follow-ups linked to a case or customer – not a team queue or routing tool; cases and service orders carry the work.", "Scope:")
D.table(["Need", "Use", "Not"], [
    ["Promise to call / e-mail back by a time", "Task (Call-back) linked to the case", "Appointment"],
    ["Chase a document / reply by a date", "Task (Document chase); case in Customer Action", "–"],
    ["Check an S/4 result next day", "Task (Follow-up)", "–"],
    ["Supervisor QA review", "Task to supervisor (QA review)", "–"],
    ["Work a team must pick up", "Case routed to the team (5.0.0M)", "Task"],
    ["Step the agent must do in the process", "Case-flow To-Do / Input step (5.0.0H)", "Task"],
    ["Field work", "Service order (5.0.0AH)", "Task / visit"],
    ["Office meeting with the customer", "Appointment (5.0.0AK)", "Task"],
    ["Approval", "Approval step (5.0.0D)", "Task"],
], [2.4, 3.0, 1.6], size=6.2)
D.table(["Category", "Default due", "Priority", "Typical owner"], [
    ["ZCB Call-back", "Same day / time promised", "Normal (Urgent if today)", "Creating agent"],
    ["ZDC Document chase", "+10 working days", "Normal", "Creating agent / back office"],
    ["ZFU Follow-up (S/4 / field result)", "Next working day", "Normal", "Back office"],
    ["ZQA QA review", "+5 working days", "Low", "Supervisor"],
    ["ZRG Regulatory follow-up (WQ / backflow deadline)", "Per regulation", "Urgent", "Water Quality / Cross-Connection"],
    ["ZMG Migrated CRM activity", "As migrated", "Normal", "Original owner or team lead"],
], [2.2, 1.6, 1.4, 1.8], size=6.2)
D.body("Always link to the case and customer (timeline, case owner sees it); owner is a person – supervisors reassign during absence, no team-owned tasks; close with an outcome note, Canceled needs a reason; no sensitive data in the subject; overdue control by scheduled autoflow (TK06) and a supervisor view 'Overdue tasks by team'.", "Rules:")
D.body("1) Category settings path not described in the Solution Guide – verify; fallback General Task + subject prefix. "
       "2) Tasks are personal – leaver procedure (5.0.0X) reassigns open tasks. "
       "3) Tasks are not a queue – that bypasses routing, service levels and reporting. "
       "4) Due dates are calendar dates (no working-day calendar) – agents pick working days. "
       "5) Agent Inbox combines cases and tasks for back office (4.8.3). "
       "6) Open CRM 7.0 activities migrate as ZMG tasks only if still open; closed ones as ZMIG notes. "
       "7) Overdue / completed tasks per team from the task list / analytics (10.12).", "Review points:")
D.table(["ID", "Use case (TK01–TK06 in 4.8)", "Handling"], [
    ["TK07", "Water-quality follow-up sample due in 30 days", "Task ZRG, Urgent, Water Quality owner"],
    ["TK08", "Agent on leave with open tasks", "Supervisor reassigns"],
    ["TK09", "Callback tomorrow 10 am", "Task ZCB start / due 10 am; call result Callback required (4.2.0)"],
    ["TK10", "Agent uses a task to hand work to Billing", "Not allowed – re-route the case (5.0.0M)"],
    ["TK11", "Task completed", "Completed + outcome note; on the timeline"],
    ["TK12", "Back office sees cases and tasks together", "Agent Inbox (if decided)"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Decision: categories, owners, Agent Inbox use", "BPD-03"],
    ["2", "Task service + Task Manager app for CSRs, back office, supervisors, Water Quality / Cross-Connection; not limited users", f"{AS} Users and Control (2.4.1)"],
    ["3", "Categories ZCB, ZDC, ZFU, ZQA, ZRG, ZMG (verify path)", "Task settings / code list"],
    ["4", "Defaults priority Normal, due today, status Open", "General settings"],
    ["5", "Case Activities section on case layouts", "Adaptation"],
    ["6", "Note types on Task incl. ZMIG", "4.4.1"],
    ["7", "Scheduled autoflow TK06 overdue reminder", "5.0.0E"],
    ["8", "Overdue tasks by team; tasks by category", "10.12"],
    ["9", "Task assignment type in Agent Inbox", "4.8.3"],
    ["10", "Leaver procedure reassigns open tasks", "5.0.0X"],
    ["11", "Task vs case vs appointment vs service order", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["TI-5", "Task with priority Urgent", "In My Important"],
    ["TI-6", "Each category", "Selectable; filter works"],
    ["TI-7", "Reassign to another employee", "New owner sees it in My Planned"],
    ["TI-8", "Complete with outcome note", "Hidden by default; visible with Completed filter; note on timeline"],
    ["TI-9", "Role without task app", "No Task Manager"],
    ["TI-10", "Migrated open task", "ZMG, ZMIG notes, correct owner"],
    ["TI-11", "Agent Inbox (if configured)", "Tasks listed with cases"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Task categories and defaults", "BPD-03"],
    ["Who uses Task Manager", "BPD-03"],
    ["Agent Inbox for back office", "BPD-03"],
    ["Overdue reminder TK06 on / off", "BPD-03"],
    ["Migration of open CRM activities as tasks", "Data migration"],
    ["Supervisor overdue-task view", "CS management"],
], [4.6, 2.4], size=6.6)

D.h("4.8.2 Surveys", 3)
D.table(["Item", "Rule (Solution Guide §11 roles, §17 case flow, §34.3; What's New)"], [
    ["Surveys module (native)", "Surveys – Design Time (surveyDesignService, app …surveydesignservice.uiapp.survey), Surveys – Runtime (surveyService – employees answer), Surveys Administration (…uiapp.surveyAdminApp), Question Bank; documented for sales representatives – internal questionnaires on visits / accounts, not sent to customers"],
    ["What's New", "Surveys in the individual customer Activity History tab (restricted availability, October 2026); no other survey changes"],
    ["Customer feedback", "Feedback Flow (Business Flow › Feedback Flow; Case only) sends a survey e-mail (template with link, sender channel, role-based recipient); case-flow Feedback step with channel, template, survey, preconditions; Feedback object stores responses (e.g. NPS) linked to the case – response capture designed for Qualtrics"],
    ["Other tools", "Any survey tool can be linked from the template; results stay in that tool unless integrated"],
], [1.4, 5.6], size=6.2)
D.table(["Survey need", "Approach", "SC V2 component"], [
    ["Customer satisfaction after a case (CSAT, resolved?)", "Feedback step / Feedback Flow → link to the City survey tool (Qualtrics if licensed)", "5.0.0F (decision BPD-08)"],
    ["Relationship / annual NPS", "Survey tool campaign", "None"],
    ["Post-call IVR survey", "Zoom post-call survey (if licensed)", "None – Zoom analytics"],
    ["Supervisor QA scorecard", "Go-live: task ZQA + note template (4.8.1, 4.4); later option native Surveys runtime", "Native Surveys not used at go-live"],
    ["Regulatory questionnaires (service-line material, cross-connection hazard)", "Customer portal / backflow system; SC V2 forms when captured by phone (5.0.0I)", "Forms, not Surveys"],
    ["Field inspection checklists", "Clevest / backflow system", "None"],
    ["Employee / training surveys", "City HR tools", "None"],
], [2.2, 3.0, 1.8], size=6.2)
D.body("Native Surveys module not used at go-live – it serves internal sales questionnaires, not customer surveys.", "Scope:")
D.body("1) Native Surveys are not customer surveys – do not build CSAT in Design Time. "
       "2) Structured data captured with the customer (service-line material, hazard questions) belongs in forms on the case (5.0.0I). "
       "3) QA scorecard option: verify whether a survey can relate to a case / employee before choosing it over task + note template. "
       "4) Fatigue and exclusions as in 5.0.0F – no survey for collections, disconnection, water quality, regulatory or deceased cases; one per customer per period. "
       "5) Without Qualtrics, CSAT results stay in the survey tool; the case shows only the invitation e-mail. "
       "6) Keep survey apps out of all business roles. "
       "7) Survey links carry only a case ID token, never account numbers.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["SY01", "Billing case completed by phone", "Feedback step → survey e-mail (FB01, 5.0.0F)"],
    ["SY02", "Collections case closed", "No survey (exclusion)"],
    ["SY03", "Low CSAT score (Qualtrics)", "Feedback on the case; follow-up case / task"],
    ["SY04", "Annual NPS", "Survey tool campaign; not SC V2"],
    ["SY05", "Supervisor scores a call", "Task ZQA + QA note template"],
    ["SY06", "Service-line material captured by phone", "Form on the case (5.0.0I)"],
    ["SY07", "IVR survey after the call", "Zoom post-call survey; Zoom analytics"],
    ["SY08", "Agent looks for a Surveys work center", "Not visible"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Native Surveys: no surveys, question bank or settings; no survey services / apps in roles", f"{AS} Users and Control (2.4.1)"],
    ["2", "Customer feedback per 5.0.0F (tool, Feedback step per case type, invitation template, exclusions)", "5.0.0F"],
    ["3", "QA note template + task category ZQA", "4.4, 4.8.1"],
    ["4", "Regulatory questionnaires via forms or customer portal", "5.0.0I"],
    ["5", "Surveys not relevant; Feedback per 5.0.0F", "13.0"],
], [0.3, 4.6, 2.1], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["SYT-1", "Agent / supervisor menu", "No Surveys work centers"],
    ["SYT-2", "Complete a surveyed case type", "Survey e-mail sent (FF-1)"],
    ["SYT-3", "Complete an excluded case type", "No survey (FF-2)"],
    ["SYT-4", "QA review", "ZQA task + QA note on the case"],
    ["SYT-5", "Service-line questionnaire by phone", "Form data saved on the case"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Native Surveys not used at go-live", "BPD-08"],
    ["Customer survey tool / Qualtrics", "BPD-08 (5.0.0F)"],
    ["QA scorecard: task + note template vs native Surveys later", "CS management"],
    ["Zoom post-call survey", "BPD-03"],
    ["Regulatory questionnaires: forms vs portal", "BPD-07 / Water Quality"],
], [4.6, 2.4], size=6.6)

D.h("4.8.3 Agent Inbox", 3)
D.table(["Item", "Rule (SAP Help: Agent Inbox, Configure Agent Inbox, Sort and Filter; What's New January / October 2026)"], [
    ["What", "Consolidated work center listing all work items assigned to me; items stay until they reach a completion state"],
    ["Work item types", "Cases, service orders, service quotations, tasks only – no e-mails, chats, phone calls or approvals"],
    ["Personal, not a queue", "Assignments to the logged-in user; no team / unassigned queue – team pick-up stays in the case work list (5.0.0M)"],
    ["Access", "Left navigation (full list) and side panel icon at the top right (October 2026); filters apply to both"],
    ["Filters / sort", "In-process vs closed, entity type, priority, status; sort by priority, status or due date; Display ID → quick view; Open in Detail View"],
    ["Availability", "January 2026 by ticket (CEC-CRM-AIB); since October 2026 in all tenants, no ticket"],
    ["Configuration", "Agent Inbox service in business roles; System Settings › Agent Inbox › Assignments – choose Cases, Tasks, Service Orders, Service Quotes"],
    ["Restriction", "Only items assigned after configuration appear – earlier assignments are not processed; deactivating a type keeps existing entries but adds no new ones"],
], [1.4, 5.6], size=6.2)
D.table(["User group", "Agent Inbox?", "Entity types", "Why"], [
    ["Back office (Billing, Collections, Metering & AMI, Water Quality, Cross-Connection, Engineering / New Service)", "Yes", "Cases + Tasks (+ Service Orders for Field Services Dispatch)", "Own cases routed by employee rules (5.0.0B) and tasks (4.8.1) in one list"],
    ["Contact-centre CSRs", "Optional", "Cases + Tasks", "Mostly live work; own callbacks / cases in the side panel – BPD-03"],
    ["Supervisors", "Yes (own work)", "Cases + Tasks", "Team monitoring stays in case views / analytics (5.0.0M)"],
    ["Service quotes", "Off", "–", "Not used at go-live (5.0.0AI)"],
    ["Limited users", "No", "–", "–"],
], [2.4, 0.9, 1.7, 2.0], size=6.0)
D.body("Team queues stay in the case work list (saved queries 'Unassigned – <team>'; Assign to Me) – once assigned the case appears in the inbox; e-mail work via e-mail-created cases, unrelated e-mails stay in the e-mail work center; configure types and roles before the migration load and cutover so migrated open cases / tasks appear; service orders appear only for users assigned on the order (verify party role).", "Rules:")
D.body("1) Corrects the earlier settings-card idea – 'queues per service team' is not possible, the inbox is personal. "
       "2) Cutover order – only post-configuration assignments appear; add to the cutover checklist before the case migration load (11). "
       "3) No interactions – e-mails, chats and calls are still worked in their own areas. "
       "4) Approvals are not in the inbox – notifications / approval e-mails (5.0.0D, 4.13). "
       "5) Confirm which party role feeds the inbox per type (processor, task owner, service-order employee responsible) in TEST. "
       "6) Avoid duplicate work lists – set a default work center per role and train inbox vs 'My cases'.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["AG01", "Billing analyst starts the day", "Inbox sorted by due date: own ZADJ / ZHBL cases and tasks"],
    ["AG02", "Back office takes a case from the team queue", "Case list 'Unassigned – Billing' → Assign to Me → in inbox"],
    ["AG03", "Callback task due today", "Task ZCB in inbox and side panel"],
    ["AG04", "Water Quality sees urgent ZWQL first", "Sort by priority"],
    ["AG05", "Dispatcher follows own service orders", "Service orders type (Field Services Dispatch)"],
    ["AG06", "CSR checks own items during a call", "Side panel"],
    ["AG07", "Supervisor reviews team backlog", "Case views / analytics, not the inbox"],
    ["AG08", "Case assigned before configuration", "Not listed; re-assign or open from case list"],
    ["AG09", "Approval waiting for a manager", "Not in inbox; approval notification / e-mail"],
    ["AG10", "Service quotes type off", "No quotes appear"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Decision: user groups, entity types, CSR use", "BPD-03"],
    ["2", "Agent Inbox service in back-office, supervisor (optionally CSR) roles", f"{AS} Users and Control (2.4.1)"],
    ["3", "Cases on, Tasks on, Service Orders on, Service Quotes off", "System Settings › Agent Inbox › Assignments"],
    ["4", "Team case views 'Unassigned – <team>' and Assign to Me", "5.0.0M"],
    ["5", "Default work center / home page per role", "Adaptation"],
    ["6", "Configure inbox and roles before the case / task migration load", "Cutover (11)"],
    ["7", "Verify party roles feeding the inbox per type", "TEST"],
    ["8", "Inbox vs case views vs e-mail work center vs approvals", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["AGT-1", "Assign a case to a back-office user", "In inbox and side panel"],
    ["AGT-2", "Create a task for the user", "In inbox"],
    ["AGT-3", "Service order with the dispatcher responsible", "Listed for the dispatcher"],
    ["AGT-4", "Service Quotes type off", "No quotes"],
    ["AGT-5", "Filter priority / status; sort by due date", "List and side panel follow"],
    ["AGT-6", "Item assigned before configuration", "Not listed (restriction)"],
    ["AGT-7", "Deactivate Tasks type", "Existing tasks remain; new not added"],
    ["AGT-8", "Role without Agent Inbox service", "No inbox / side panel icon"],
    ["AGT-9", "Migrated open case assigned at load", "Listed for the owner"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Agent Inbox for back office and supervisors; CSRs optional", "BPD-03"],
    ["Entity types (Cases, Tasks, Service Orders on; Quotes off)", "BPD-03"],
    ["Default work center per role", "BPD-03"],
    ["Cutover timing (before migration load)", "Cutover plan"],
], [4.6, 2.4], size=6.6)

D.h("4.8.4 Customer Insights – detailed design", 3)
D.table(["Item", "Rule (Solution Guide §14.5, §30.5.4, §31.2.4; What's New)"], [
    ["Purpose", "Key Metrics, Highlights and Timeline on the account details page; written for sales accounts – display on individual customers not stated (verify)"],
    ["Roles", "insightsService, insightsHighlightsService, Signal; apps …insightsserviceservice.uiapp.insights and …uiapp.insightsAdminApp"],
    ["Standard key metrics", "Active Leads, Active Opportunities, Active Sales Quotes, Credit Limit Usage, Recent Invoices, Purchase Orders, Contracts, Open Cases, Activities, Active Sales Orders – only Open Cases and Activities fit"],
    ["Custom key metrics", "All Settings › Customer Insights › Key Metrics › Create: name, chart title, Bar / Column / Pie / Indicator, communication system, path, navigation URL; generic iFlow with fixed JSON response"],
    ["Highlights", "All Settings › Customer Insights › Highlights: switch Appointments, Opportunities, Expiring Quotes, Leads, Cases, Overdue Invoices, Signals; timeframes; number of top signals; fiscal year required"],
    ["Custom highlights", "All Settings › Customer Insights › Custom Highlights: title + entity + saved advanced filter → Save and Activate"],
    ["Timeline", "Interactions and entities with date filter (current week … all time); Timeline Filters will be deprecated – Timeline Configuration takes precedence"],
    ["S/4 integration", "Package 'Customer Insights Integration with SAP S/4HANA' brings SD data (invoices, contracts, POs, credit limit) – not FI-CA / IS-U, not relevant"],
    ["Utilities Insights (Add-On)", "Generative AI Generate Summary on premise billed consumption (pattern, spike / dip reasons, last 12 bills); Activate Utilities Insights + adaptation; S/4 enhancement points for temperature / comparison"],
    ["Account Synopsis", "Generative AI company profile (business overview, competitors, culture) – B2B sales"],
    ["What's New", "October 2026 AI cards Relationship & Engagement and Sales Funnel Snapshot (sales); August 2025 sentiment trend in interaction summary"],
], [1.4, 5.6], size=6.0)
D.body("Limited – the agent's main customer view is the Customer Hub (4.11) and the Add-On tabs (contract accounts, premise, Financials, billed consumption, meter, move); Insights adds warning highlights and the timeline on the account page.", "Scope:")
D.table(["Element", "Use", "Go-live"], [
    ["Key metrics Open Cases (CI01), Activities", "Yes", "Yes"],
    ["Sales metrics (leads, opportunities, quotes, SD invoices / orders, credit limit)", "Off", "–"],
    ["Custom highlights: escalated / complaint (CI06), waiting on customer (CI07), open ZWQL, open service order", "Yes", "Yes"],
    ["Custom highlight: overdue callback task", "Optional", "Optional"],
    ["Standard highlights Cases / Appointments (30 days)", "On", "Yes"],
    ["Standard highlights Leads / Opportunities / Expiring Quotes / Overdue Invoices / Signals", "Off", "–"],
    ["Custom metrics CI02–CI05 (iFlow)", "Add-On tabs already show balance and consumption", "Phase 2 if a gap is found"],
    ["Timeline via Timeline Configuration", "Calls, e-mails, chats, tasks, appointments, cases, service orders, notes", "Yes"],
    ["S/4 SD integration package", "Not relevant", "–"],
    ["Utilities Insights consumption summary", "Candidate for high-bill calls (ZHBL)", "Decision (13.x)"],
    ["Account Synopsis; Relationship & Engagement / Sales Funnel cards", "Not relevant", "–"],
], [3.2, 2.5, 1.3], size=6.0)
D.body("At most 5–6 highlights, only things to act on; sensitive conditions (critical need, deceased, fraud) come from customer indicators / alerts, not Insights; custom highlights reuse shared advanced filters that also drive case views; no financial data copied into SC V2 – balance stays in the Add-On Financials tab.", "Rules:")
D.body("1) Display on individual customers not described – check in TEST; if absent, Insights serves commercial accounts only and the Customer Hub covers residential. "
       "2) Configure Timeline Configuration only (Timeline Filters deprecated). "
       "3) Fiscal year must be defined for highlights. "
       "4) Each custom metric needs an iFlow and adds latency on page open. "
       "5) Utilities Insights is generative AI – Gen AI activation (CEC-CRM-ML), acknowledgment and City IT data-flow review; S/4 enhancement points are an S/4 development choice. "
       "6) Signals need an external source – none, off.", "Review points:")
D.table(["ID", "Use case (CI01–CI07 in 4.8)", "Handling"], [
    ["CI08", "Open water-quality case at the address", "Highlight Open ZWQL"],
    ["CI09", "Crew visit scheduled", "Highlight open service order"],
    ["CI10", "Last 6 months of contacts", "Timeline, last 6 months, calls and e-mails"],
    ["CI11", "High-bill call: explain the spike", "Billed consumption tab + Generate Summary (if decided)"],
    ["CI12", "Commercial account review", "Insights on the account page"],
    ["CI13", "Agent looks for balance in Insights", "Not there by design – Financials tab"],
    ["CI14", "Critical-need customer", "Indicator / alert, not a highlight"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "insightsService, insightsHighlightsService and insights app for CSR, back office, supervisor; admin app for admins", f"{AS} Users and Control (2.4.1)"],
    ["2", "Fiscal year", "Language, Region and Currency"],
    ["3", "Key metrics Open Cases and Activities only", "Customer Insights › Key Metrics"],
    ["4", "Highlights Cases and Appointments (30 days) on; others off", "Customer Insights › Highlights"],
    ["5", "Shared advanced filters: escalated / complaint, Customer Action, open ZWQL, open service order, overdue ZCB task", "Work lists"],
    ["6", "Custom highlights from those filters; Save and Activate", "Customer Insights › Custom Highlights"],
    ["7", "Timeline entities and events; no Timeline Filters", "Timeline Configuration"],
    ["8", "If decided: Gen AI activation, Activate Utilities Insights, adaptation for Generate Summary", "Machine Learning; adaptation"],
    ["9", "No custom metrics at go-live (CI02–CI05 Phase 2)", "–"],
    ["10", "Verify display on individual customers vs accounts", "TEST"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["TI-12", "Customer with an escalated case", "Highlight; click opens the case"],
    ["TI-13", "Case in Customer Action", "Waiting-on-customer highlight"],
    ["TI-14", "Open ZWQL at the premise", "Water-quality highlight"],
    ["TI-15", "Sales metrics / highlights", "Not visible"],
    ["TI-16", "Timeline last 6 months, filter calls", "Only calls in the period"],
    ["TI-17", "Role without insights services", "No Insights block"],
    ["TI-18", "(If decided) Generate Summary on billed consumption", "12-bill summary with spike reasons"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Highlights list (max 6)", "BPD-03"],
    ["Insights on individual customers (TEST result)", "BPD-01"],
    ["Custom metrics: none at go-live", "BPD-03"],
    ["Utilities Insights consumption summary", "AI decision / City IT"],
    ["Timeline entities and events", "BPD-12"],
], [4.6, 2.4], size=6.6)

D.h("4.8.5 Business Documents", 3)
D.table(["Item", "Rule (Solution Guide §25, §19.3.2.3; What's New)"], [
    ["Purpose", "Structured header / line-item table on a case representing a back-end record; create, update or display it via actions; Business Documents tab on the case"],
    ["Input options", "Manual Entry (quick create form); Document Extraction (Beta) – generative AI from attachments by schema, optionally on case creation by rule; Entity Extraction from case fields; extracted data also stored as a JSON attachment"],
    ["Designer", "System Settings › Enterprise Service › Business Documents › Create; versions (one draft, one active per validity period); Business Units tab for admin access; columns Text, Checkbox, Number, Date, Dropdown (code list or dynamic API), Buttons; Source and Status fixed; conditions required / read-only / hidden / disabled / multi-select with rules; Read-Only Conditions; Validate"],
    ["Actions", "API calls via SAP Cloud Integration (Business Document Integration outbound configuration); Post and Lookup types; request / response JSON schemas for the iFlow mapping; posted document becomes read-only; response can return object number and URL"],
    ["Rules / code lists", "Validations and determinations in Extensibility Administration › Business Document Service; Extensibility › Custom Code Lists"],
    ["Schemas", "System Settings › Enterprise Service › Document Extraction (Beta); standard Invoice, Payment advice, Purchase order – copy or create; Content Security Policy entries required"],
    ["Case type", "Features Settings › Business Documents on → Additional Features tab; only one business document per case type"],
    ["What's New", "December 2025: case-flow step preconditions on business document fields"],
    ["SAP caveats", "§25: the product does not provide the technical capabilities to support collection, processing and storage of personal data; Document Extraction is beta – test use only, no support or warranty, no end-user personal data"],
], [1.3, 5.7], size=6.0)
D.body("Not at go-live – Business Documents off on all case types; structured capture uses forms (5.0.0I) and S/4 postings run through the Add-On. Reasons: residential personal data vs SAP's statement and beta status; forms already cover the intake; a second posting route via iFlows would duplicate the Add-On; one business document per case type and an iFlow per action.", "Scope:")
D.table(["ID", "Phase 2 candidate", "Case type", "Input", "Action", "Personal data?"], [
    ["BD01", "Plumber invoice for leak adjustment (amount, date, vendor, repair)", "ZADJ", "Extraction (Invoice schema, copied)", "None – adjustment via Add-On", "Yes – blocked until allowed"],
    ["BD02", "Commercial remittance advice (paid invoices, amounts)", "ZPAY", "Extraction (Payment advice)", "Lookup open items (S/4)", "Business data, low risk"],
    ["BD03", "Backflow test report (device, date, result, licence)", "ZBKF", "Custom schema or manual", "Post to backflow system if an API exists", "Mostly device data; tester name"],
    ["BD04", "Developer meter-set request line items", "ZNSV", "Manual entry", "Post to S/4 if a service-order API is designed", "Business data"],
], [0.5, 2.0, 0.6, 1.4, 1.4, 1.1], size=5.8)
D.body("1) City IT and Legal must approve any AI extraction on customer documents; retention / ILM does not cover the extraction JSON attachment. "
       "2) Re-check What's New quarterly for Document Extraction general availability and the personal-data statement. "
       "3) Keep the switch off on every case type so agents see no empty Additional Features tab. "
       "4) Gen AI activation (CEC-CRM-ML), Content Security Policy entries and the AI decision (13.x) are prerequisites. "
       "5) One business document per case type – an invoice and a meter-test record on ZADJ would need a combined schema or separate case types.", "Review points:")
D.table(["ID", "Use case", "Handling at go-live"], [
    ["BD01", "Customer e-mails a plumber invoice", "Attachment on ZADJ; agent reads it; leak-adjustment form + approval (5.0.0D); posting via Add-On"],
    ["BD02", "Commercial remittance advice", "Attachment on ZPAY; applied in S/4 via Add-On / back office"],
    ["BD03", "Backflow test report arrives", "Attachment on ZBKF; Cross-Connection keys it into the backflow system"],
    ["BD04", "Developer requests 12 meters", "Form or attachment on ZNSV; Engineering creates orders"],
    ["BD05", "Admin opens case type settings", "Business Documents switch off"],
    ["BD06", "(Phase 2) remittance advice pilot", "Extraction → agent checks → Lookup open items"],
], [0.5, 2.4, 4.1], size=6.4)
D.table(["#", "Step", "Where"], [
    ["G1", "Business Documents off on all case types", "Case Type › Features Settings"],
    ["G2", "No business documents, schemas or Document Extraction settings; no Business Document Service roles for business users", "Settings; 2.4.1"],
    ["G3", "Settings card Business Document = Not relevant", "13.0"],
    ["P1", "Pilot: City IT / Legal approval; check general availability and personal-data status", "Governance"],
    ["P2", "Gen AI activation; Content Security Policy entries", "Machine Learning; Security"],
    ["P3", "Copy Payment advice schema; header and line fields; Save and Activate", "Document Extraction (Beta)"],
    ["P4", "Code lists", "Extensibility › Custom Code Lists"],
    ["P5", "Outbound configuration and Lookup iFlow for open items", "Business Document Integration; Integration Suite"],
    ["P6", "Business document: columns, conditions, Input Options, actions, Validate, activate version", "Enterprise Service › Business Documents"],
    ["P7", "Validations and determinations", "Business Document Service"],
    ["P8", "ZPAY › Business Documents on → assign", "Case Type › Features Settings"],
    ["P9", "Optional case-flow step precondition on a business document field", "5.0.0H"],
    ["P10", "Export / import to production", "Export Business Document to New Tenant"],
], [0.4, 4.4, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["BDT-1", "Open any case type in settings", "Business Documents off"],
    ["BDT-2", "Open a ZADJ case", "No Business Documents tab; form and attachments only"],
    ["BDT-3", "(Pilot) fictitious remittance advice on ZPAY", "Header and lines extracted; JSON attachment on the case"],
    ["BDT-4", "(Pilot) Lookup action", "Open items returned; object number and URL"],
    ["BDT-5", "(Pilot) Post action", "Document read-only"],
    ["BDT-6", "(Pilot) required field missing", "Validation stops the save"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Business Documents off at go-live", "BPD-07"],
    ["Phase 2 pilot candidate (BD02 recommended)", "Post go-live roadmap"],
    ["City IT / Legal position on AI extraction of customer documents", "City IT / Legal"],
    ["Posting route: Add-On only or business document actions for non-utility records", "Integration design"],
], [4.6, 2.4], size=6.6)

D.h("4.9 Interaction channels, calendars and service objects – scope", 2)
D.table(["Area", "What it is (Solution Guide)", "Scope", "Section"], [
    ["Phone calls", "Inbound / outbound call activities (phoneService, app …uiapp.phone); call results code list; CTI (ctiService, CTI Configuration + CSP script source); live interaction widget (≤5 providers, channels with unique IDs, identify customer by phone)", "Core", "4.2, 4.2.0 + below"],
    ["Chat / SMS", "Third-party chat or SMS provider in the widget; notify / accept / end events create chat activities; transcripts on the timeline", "Zoom web chat on portal / website – decision; design in 4.2.1; SMS Phase 2 in 4.2.2", "4.2 + below"],
    ["In-person interactions", "Face-to-face contacts (counter, kiosk, video call) with own work center; Z interaction types; individual customers only – not accounts / contacts", "In scope – walk-in centre", "4.2.4 + below"],
    ["Calendars", "Working-day and holiday calendars per org unit / employee (service levels); Global Calendar of appointments and visits per org unit (appointments: 5.0.0AK)", "Working-day / holiday calendars in scope; Global Calendar not needed", "2.3, 5.0.0"],
    ["Tasks", "Task Manager", "In scope", "4.8"],
    ["Service catalogs", "Category trees", "In scope", "5.0.0G"],
    ["Visits", "Sales visit planning (route groups, visit plans, dynamic visit planning)", "Out of scope", "5.0.0AJ"],
    ["Functional locations", "Physical location of serviced objects with products / registered products; custom party types", "Out of scope – premises, connection objects, installations and devices stay in S/4 IS-U and show via the Utilities add-on", "–"],
    ["Product installation points / installed base", "Installation point (product, quantity, unit) and installed-base hierarchy; custom party types", "Out of scope – same reason; do not model premises or meters as SC V2 service objects", "–"],
], [1.3, 2.9, 1.9, 0.9], size=6.2)
D.table(["ID", "Use case", "Configuration"], [
    ["IC01", "Inbound call: customer identified by phone number / contract account from IVR", "Widget channel Phone; identify by phone; CAD Custom_1 = contract account (D8)"],
    ["IC02", "Call outcome recorded", "Call results: Resolved, Case created, Callback required, Transferred, Abandoned"],
    ["IC03", "Callback promised", "Phone call 'Callback Required' with date / time or a task (TK01)"],
    ["IC04", "Outbound call from the case", "Call button through CTI; logged as outbound phone call"],
    ["IC05", "Call recording", "Recording link on the timeline; playback in the provider widget"],
    ["IC06", "Portal chat escalated to an agent (if chat exists)", "Widget channel Chat; transcript on the timeline; case from chat"],
    ["IC07", "Walk-in customer at the counter", "In-person interaction type ZWLK Walk-in counter; case from the interaction"],
    ["IC08", "Payment kiosk / cashier contact", "Type ZPAY Cashier / kiosk (if tracked)"],
    ["IC09", "Commercial account walks in", "In-person not available for accounts – log as phone call with a note, or as an interaction on the contact person if the tenant allows (verify)"],
    ["IC10", "Service levels count working time only", "Working-day calendar with City holidays per org unit; 24×7 calendar for SL-URG"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Roles: phoneService + app …uiapp.phone; ctiService + apps …uiapp.cti (agents) and …uiapp.ctiAdmin (admins); in-person interaction service; chat (provider-dependent)", f"{AS} Users and Control › Business Roles"],
    ["2", "Widget provider, URL and channels (Phone; Chat / SMS if used); active switch", f"{AS} Agent Desktop › Live Interaction Widget Settings"],
    ["3", "CTI provider and Content Security Policy script source", f"{AS} CTI › CTI Configuration; General › Content Security Policy"],
    ["4", "Call results", f"{AS} Phone Calls › Call Results"],
    ["5", "In-person interaction types (codes start with Z): ZWLK Walk-in counter, ZPAY Cashier / kiosk, ZVID Video call (if used)", f"{AS} In-Person Interaction › In-Person Interaction Types"],
    ["6", "Interaction Log create form: show in-person option", "Adaptation"],
    ["7", "Working-day and holiday calendars; employee working hours and time zone", f"{AS} Company › Employees / calendars"],
    ["8", "Note type assignment for Phone Call, Chat, In-Person Interaction (4.4.1)", f"{AS} Data Administration"],
    ["9", "Catalog entities (Phone Call / Chat) only if contact reasons are captured on interactions (5.0.0G)", f"{AS} Service Catalogs"],
], [0.3, 4.2, 2.5], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["CH-1", "Inbound test call with a known phone number", "Customer identified; phone call activity created"],
    ["CH-2", "Set a call result and a callback", "Result saved; callback visible"],
    ["CH-3", "Outbound call from a case", "Outbound activity on the timeline"],
    ["CH-4", "Chat session (if in scope)", "Chat activity and transcript on the timeline"],
    ["CH-5", "Walk-in interaction for an individual customer", "In-person activity with type ZWLK; case created from it"],
    ["CH-6", "Case created Friday 16:00 with SL-STD", "Due dates skip the weekend and holidays"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Chat / SMS channel – which platform, if any (4.2.1, 4.2.2)", "BPD-03 / contact-centre vendor"],
    ["In-person types to track; handling of commercial walk-ins", "BPD-03"],
    ["Call result list", "BPD-03"],
    ["Confirm functional locations, installation points, installed base and visits out of scope", "BPD-03 / solution design"],
], [4.6, 2.4], size=6.6)

D.h("4.10 Interactions – scope, configuration and use cases", 2)
D.body("An interaction is a live or recorded customer contact handled in Agent Desktop (Solution Guide §18) and stored as an activity on the timeline. Routing of phone, chat and SMS is done by the contact-centre platform, not by SC V2.")
D.table(["Building block", "What it does", "SG"], [
    ["Channels", "Phone, chat, SMS via the third-party widget (≤5 providers); e-mail, in-person and letter as SC V2 objects", "§18.3, 18.7"],
    ["Automatic activity", "Create Activity from Interaction – inbound / outbound; Open Agent Desktop on accept", "§18.1.1"],
    ["Customer search", "Identify by phone number or e-mail; manual confirmation if no or several matches", "§18.2"],
    ["Customer Hub", "Customer details, Timeline tab, Entities tab, knowledge base, 'What would you like to do?' (message / case)", "§18.4"],
    ["Session Information", "Wrong Customer?, subject, phone, direction, start / end, notes, category / sub-category, linked items", "§18.6"],
    ["Timeline configuration", "Event visibility per subscribing entity", "§18.1.2"],
    ["Widget payload", "Notify / accept / end events with ANI, external reference ID and custom fields", "§18.7"],
], [1.5, 4.6, 0.9], size=6.4)
D.table(["Interaction type", "Scope", "Notes"], [
    ["Phone (inbound / outbound)", "Core", "New contact-centre vendor; IVR passes contract account and authentication flag (D8); recording link on the timeline"],
    ["E-mail", "Core", "Mailboxes create cases (4.3); replies on the case timeline"],
    ["In-person", "In scope – walk-in centre", "Z types; individual customers only (4.2.4)"],
    ["Letter – inbound", "Decision", "A: scanned letter as ZCOR attachment on the case (simplest, recommended in 4.5.2B). B: letter interaction via scanning API"],
    ["Letter – outbound", "Not in SC V2", "S/4 correspondence via D3 / D7 (4.5.2A, catalogue 4.5.2B); SC V2 letter interaction needs the OpenText mashup – not used"],
    ["Chat / SMS", "Decision", "Zoom web chat – decision (4.2.1); SMS Phase 2 (4.2.2)"],
    ["Migrated history", "In scope", "24 months of CRM interactions (data migration); ZMIG notes for reconciliation"],
], [1.6, 1.4, 4.0], size=6.4)
D.table(["ID", "Use case", "Feature"], [
    ["IN01", "IVR-authenticated call opens the right customer", "Accept event → hub; contract account from the IVR data, else phone-number search"],
    ["IN02", "Unknown or shared phone number", "No / several matches → Wrong Customer? or contract account / premise search"],
    ["IN03", "Billing question resolved on the call", "Phone activity with category, notes, call result; no case"],
    ["IN04", "Call needs follow-up", "Case from the hub, linked under Linked Items"],
    ["IN05", "Repeat caller", "Timeline with earlier calls, e-mails, cases and migrated CRM history"],
    ["IN06", "Callback promised", "Outbound call or task; outbound activity created automatically"],
    ["IN07", "Walk-in pays and reports a leak", "In-person type ZWLK → case"],
    ["IN08", "Commercial walk-in", "Against the contact person or as a phone activity with a note (verify)"],
    ["IN09", "Scanned complaint letter", "ZCOR attachment on ZCMP, or letter interaction (decision)"],
    ["IN10", "Main-break call surge", "Category 'Main break'; linked to the ZINC parent case"],
    ["IN11", "Contact-reason reporting", "Interaction category from the catalog → Contact reasons story (10.12)"],
    ["IN12", "Agent reviews a customer before calling", "Timeline filter by channel / period and keyword search"],
], [0.5, 2.4, 4.1], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Roles: interaction, phone, CTI, in-person, letter services and apps (as scoped)", f"{AS} Users and Control › Business Roles"],
    ["2", "Create Activity inbound and outbound; Open Agent Desktop", f"{AS} Agent Desktop › General Settings"],
    ["3", "Provider, URL, Phone channel (identify by phone); Chat / SMS if used; Active", f"{AS} Agent Desktop › Live Interaction Widget Settings"],
    ["4", "CTI provider; provider domain as CSP script source", f"{AS} CTI › CTI Configuration; General › Content Security Policy"],
    ["5", "Widget data mapping: ANI, external reference ID, Custom_1 contract account, Custom_2 IVR intent, Custom_3 auth flag, recording ID", "Vendor adapter (D8)"],
    ["6", "Call results list", f"{AS} Phone Calls › Call Results"],
    ["7", "In-person types ZWLK, ZPAY, ZVID (if used); show option on the Interaction Log create form", f"{AS} In-Person Interaction › Types; Adaptation"],
    ["8", "Catalog for Phone Call / Chat / E-mail if interactions get a category – 10–15 contact reasons", f"{AS} Service Catalogs (5.0.0G)"],
    ["9", "Note type assignment on Phone Call, Chat, In-Person, E-mail", f"{AS} Data Administration (4.4.1)"],
    ["10", "Interaction, case, move, payment, service-order events for Account, Individual Customer, Case", f"{AS} Timeline › Timeline Configuration"],
    ["11", "Utilities search by contract account / premise in the hub; Move-In, Move-Out, Make Payment", "Adaptation"],
    ["12", "Letter interaction service, app and scanning API – only for option B", f"{AS} Users and Control; integration"],
    ["13", "Interaction-history load; CRM channel → SC V2 activity type", "Data migration"],
], [0.3, 4.2, 2.5], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["IT-1", "Inbound call with an IVR contract account", "Hub opens on that customer; phone activity created"],
    ["IT-2", "Call from an unknown number", "Manual search; Wrong Customer? switches customer"],
    ["IT-3", "Category, notes, call result; end call", "Activity complete with end time; on the timeline"],
    ["IT-4", "Case from the hub", "Linked under Linked Items"],
    ["IT-5", "Outbound call from a case", "Outbound activity"],
    ["IT-6", "Walk-in for an individual customer", "In-person activity type ZWLK"],
    ["IT-7", "Migrated customer's timeline", "CRM history visible; counts reconcile"],
    ["IT-8", "Recording link", "Plays in the widget"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Chat / SMS yes or no, platform", "BPD-03 / contact-centre vendor"],
    ["Inbound letters: attachment (A) or letter interaction (B)", "BPD-08"],
    ["Category on every interaction or only on cases", "BPD-03"],
    ["Commercial walk-ins", "BPD-03"],
    ["Call result and in-person type lists", "BPD-03"],
    ["IVR fields the vendor can pass", "D8 / vendor"],
], [4.6, 2.4], size=6.6)

D.h("4.11 Knowledge base – scope, configuration and use cases", 2)
D.body("SC V2 has no native authoring knowledge base. An external knowledge base is integrated as a side panel in Agent Desktop (Solution Guide §18.5); the SC V2 Library (§46) is a file store, not a knowledge base.")
D.table(["Option", "Providers", "Agent features"], [
    ["A. Native widget", "SAP Knowledge Central by NICE / NICE CXone Expert (MindTouch), SAP Build Work Zone advanced edition, Generic (any provider via two APIs)", "Recommended articles from the linked case or registered product, search, top trending, open in tab / help centre, copy article URL, e-mail article"],
    ["B. Mashup", "CXone Expert, Work Zone, any provider widget URL (Microsoft SharePoint no longer works as an iframe mashup – custom integration flow with the widget method)", "Whatever the provider's widget offers (usually search and view)"],
    ["C. Library", "SC V2", "Folders and files, search, public / private folders, access restrictions, attach to records"],
], [1.1, 2.9, 3.0], size=6.4)
D.body("Work Zone native: CA-signed certificate in SC V2 (self-signed not accepted, OAuth SAML bearer); same user name and e-mail in both systems. CXone Expert native: single administrator-user access only.", "Restrictions:")
D.table(["If the CSR content lives in…", "Choose", "Why"], [
    ["SharePoint / City intranet", "A. Generic widget through a custom integration flow (SharePoint iframe mashup discontinued by Microsoft)", "No new licence; integration-flow build effort"],
    ["Work Zone (licensed) or a new KB tool", "A. Native widget", "Case-based recommendations, copy / e-mail article links"],
    ["Nowhere central, a few documents", "C. Library for go-live, KB tool later", "Cheapest; no recommendations"],
], [2.2, 2.2, 2.6], size=6.4)
D.body("Knowledge panel in scope; source is a decision. Customer-facing portal FAQ content is outside SC V2. E-mailing article links only if articles are publicly reachable.", "Scope:")
D.table(["ID", "Use case", "Feature"], [
    ["KB01", "Explain an estimated read on a billing call", "Panel search during the call"],
    ["KB02", "ZHBL case opened – relevant articles appear", "Native widget recommendations from the linked case"],
    ["KB03", "Current rate schedule", "Library folder Rates or KB article"],
    ["KB04", "Leak adjustment policy before submitting ZADJ", "Policy article; link in the ZJST / ZINT note"],
    ["KB05", "Customer wants backflow testing instructions", "E-mail article (native) or e-mail template with the link"],
    ["KB06", "Main break script for all agents", "Top trending / pinned article"],
    ["KB07", "Move-in document requirements", "Article listing ID and ownership proof (ZOWN)"],
    ["KB08", "Water-quality (lead / LCRR) call", "Regulatory script followed verbatim"],
    ["KB09", "New hire on the floor", "Search plus Library training folder"],
    ["KB10", "Supervisor updates a procedure", "Updated in the source KB; SC V2 shows the new version"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Option", "Step", "Where"], [
    ["A1", "Native", "Work Zone: SAML trusted IdP – IdP ID = tenant host without https://, name ID format emailAddress, X.509 certificate, user attribute SCIM username", "Work Zone Administration Console"],
    ["A2", "Native", "Work Zone: OAuth client – name = tenant host, integration URL = tenant URL, certificate blank", "Work Zone › External Integrations › OAuth Clients"],
    ["A3", "Native", "Upload CA-signed certificate; communication system, outbound HTTPS, OAuth 2.0 SAML bearer", f"{AS} Integration › Communication Systems"],
    ["A4", "Native", "Copy 'Knowledge Base Provider: SAP Build Work Zone' (or Generic / NICE CXone Expert); API paths 'Retrieve articles based on…' and 'Get Top Trending Articles from…'; activate", f"{AS} Integration › Communication Configuration"],
    ["A5", "Native", "CXone Expert only: user, key, secret", f"{AS} Knowledge Base Provider Settings"],
    ["A6", "Native", "Knowledge base service and app (agents), admin app (administrators)", f"{AS} Users and Control › Business Roles"],
    ["B1", "Mashup", "Widget URL from the provider; HTML / URL mashup (not SharePoint – use the widget integration method)", f"{AS} Extensibility › Mashups"],
    ["B2", "Mashup", "Add as a tab on the right pane of Agent Desktop; provider domain in CSP if needed", "Adaptation; General › Content Security Policy"],
    ["C1", "Library", "File type filter categories (Policies, Scripts, Rates); allow file types in MIME Types first", f"{AS} Library › File Type Filter Configuration"],
    ["C2", "Library", "libraryService with apps libraryApp (agents) and libraryAdminApp (content owners)", f"{AS} Users and Control › Business Roles"],
    ["C3", "Library", "Folders: Billing, Collections, Moves, Field, Water Quality, Backflow, Scripts, Training; restricted write; subfolders inherit", "Library"],
    ["G1", "All", "Governance: owner per topic, review cycle (e.g. 6 months), article names aligned to case categories (5.0.0G), regulatory scripts approved by Water Quality", "Process"],
], [0.4, 0.7, 3.9, 2.0], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["KT-1", "Open the panel during a call; search a known article", "Found and previewed"],
    ["KT-2", "Open a ZHBL case (native)", "Matching articles recommended"],
    ["KT-3", "Copy link into a note / e-mail article", "URL inserted; customer can open it (public articles only)"],
    ["KT-4", "Top trending list (native)", "Current most-used articles"],
    ["KT-5", "User without the role", "No panel / no Library access"],
    ["KT-6", "Restricted Library folder", "Hidden from unauthorised users, also when attached to a record"],
    ["KT-7", "Article updated in the source", "New version shown in SC V2"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Knowledge source and licence (SharePoint, Work Zone, NICE, Library)", "BPD-03 / City IT"],
    ["Native widget vs mashup", "BPD-03"],
    ["Public vs internal articles (e-mailing articles)", "BPD-03"],
    ["Content owners and review cycle", "CS management"],
    ["Migration of current CRM / intranet content and who does it", "BPD-03 / data migration"],
], [4.6, 2.4], size=6.6)

D.h("4.12 Library – scope, configuration and use cases", 2)
D.body("The Library (Solution Guide §46) is a central file store in SC V2: folders and files that all or selected users search, view, download and attach to records. It is not a knowledge base (no articles, recommendations or authoring – 4.11).")
D.table(["Feature", "Rule"], [
    ["Folders", "Up to 5 levels; delete only when empty; folders cannot be moved, only files"],
    ["Upload", "Max 6 files per upload; no duplicate name at the same level; size and type from Attachment Configuration and MIME Types"],
    ["Access", "Public, or private restricted by sales area, employees or territories; Owner switch gives admin rights; subfolders and files inherit; a moved file takes the new folder's access"],
    ["Search", "File and folder names only (not content); results respect access; filters file type, upload date, uploaded by, access; Library is a global search entity"],
    ["Attach to records", "'Add From Library' in Attachments (Account, Contact …); restricted files stay hidden from users without access even when attached"],
    ["Other", "Download (several files as one zip), move, rename, delete; table and tile views"],
    ["Versions", "No versioning described – replace = upload under a new name, then remove / rename the old file; verify impact on records where the old file is attached"],
], [1.3, 5.7], size=6.4)
D.body("In scope as the shared store for fixed reference documents CSRs use or send. Not for case evidence (attachments, 4.7) or step-by-step procedures (knowledge base, 4.11); go-live fallback if no knowledge base is chosen (4.11 option C).", "Scope:")
D.table(["Content", "Library?", "Why"], [
    ["Rate schedules, fee lists, tariff PDFs", "Yes", "Read and sent often; change once or twice a year"],
    ["Customer forms (backflow test, deferred payment application, landlord agreement)", "Yes", "Attached to records or sent"],
    ["Policies (adjustments, collections, medical certificate)", "Yes, or knowledge base", "Internal only"],
    ["Call scripts (main break, lead / LCRR)", "Knowledge base if any, else Library", "Needs fast search"],
    ["Training material, quick reference cards", "Yes – restricted folder", ""],
    ["Customer documents (ID, lease, death certificate)", "No", "Case / account attachments with types and restrictions (4.7)"],
    ["Bills and letters", "No", "S/4 correspondence history and bill PDF (4.5)"],
], [2.8, 1.6, 2.6], size=6.4)
D.body("No sales areas or territories are used – control access with public / private and named employees; owners are the content leads per topic; agents read.", "Access model:")
D.table(["ID", "Use case", "Feature"], [
    ["LB01", "Current residential rate on a call", "Name search 'Rates 2027' in public Rates folder"],
    ["LB02", "Customer needs the backflow test form", "Attach from Library to ZBKF case / e-mail (verify e-mail)"],
    ["LB03", "Landlord asks for the owner agreement form", "Forms folder file attached to the account"],
    ["LB04", "Supervisor checks the adjustment policy", "Private Policies folder: supervisors, billing"],
    ["LB05", "Rate change on 1 July", "Owner uploads 'Rates 2027-07', removes / renames the old file, checks attached records"],
    ["LB06", "New hire training", "Training folder for trainers and new hires"],
    ["LB07", "Main break script (no knowledge base)", "Scripts folder, name '00 Main break script'"],
    ["LB08", "Hypercare quick reference cards", "Project folder, removed after hypercare"],
    ["LB09", "Agent without access opens a record with a restricted attachment", "File not listed (by design)"],
    ["LB10", "All forms uploaded this year", "Filter upload date and file type"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Allow PDF, DOCX, XLSX, PNG, JPG (as for attachments)", f"{AS} Data Administration › MIME Types (4.7)"],
    ["2", "Size limit per City policy", f"{AS} Data Administration › Attachment Configuration"],
    ["3", "File type filter categories Documents (PDF, DOCX), Spreadsheets (XLSX), Images (PNG, JPG) – SAP delivers them empty: add types or delete", f"{AS} Library › File Type Filter Configuration"],
    ["4", "Z_CSR and agent roles: libraryService + libraryApp; Z_ADMIN and content owners also libraryAdminApp", f"{AS} Users and Control › Business Roles"],
    ["5", "Folder structure (table below), max 3 levels", "Library"],
    ["6", "Naming rule: topic – effective date (e.g. 'Rates – Residential – 2027-07'); keywords in the name because search reads names only", "Process"],
    ["7", "Initial load from current CRM / intranet (owners decide); ≤6 files per upload; access check", "Library"],
    ["8", "Governance: 6-monthly owner review; outdated files removed / renamed; regulatory documents approved by Water Quality", "Process"],
], [0.3, 4.4, 2.3], size=6.2)
D.table(["Folder", "Access", "Owner"], [
    ["01 Rates and Fees", "Public", "Billing lead"],
    ["02 Customer Forms", "Public", "CS lead"],
    ["03 Policies", "Private: supervisors, billing, CS lead", "CS manager"],
    ["04 Scripts", "Public", "CS lead / Water Quality (regulatory)"],
    ["05 Training", "Private: trainers, new hires", "Training lead"],
    ["06 Project / Hypercare", "Private: project team", "Project lead (removed after hypercare)"],
], [1.8, 2.8, 2.4], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["LT-1", "Agent searches 'Rates'", "Public rate files found"],
    ["LT-2", "Agent opens 03 Policies", "Not visible"],
    ["LT-3", "Supervisor opens 03 Policies", "Visible, read only unless owner"],
    ["LT-4", "Owner uploads 7 files at once", "Limited to 6"],
    ["LT-5", "Upload a duplicate name at the same level", "Rejected"],
    ["LT-6", "Attach a Library form to an account", "Listed under Attachments"],
    ["LT-7", "Restricted file attached; agent without access opens the account", "Not listed"],
    ["LT-8", "Move a file from public to private folder", "Gets the private access"],
    ["LT-9", "Upload a disallowed type (.exe)", "Rejected"],
], [0.6, 3.2, 3.2], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Library vs knowledge base for policies and scripts", "BPD-03 (with 4.11)"],
    ["Folder list, owners, access groups", "BPD-03"],
    ["Library files as e-mail attachments (verify in tenant)", "BPD-03"],
    ["Handling of records with an outdated attachment after replacement", "BPD-03"],
    ["Documents to migrate and who uploads", "BPD-03 / data migration"],
], [4.6, 2.4], size=6.6)

D.h("4.13 Notifications – scope, configuration and use cases", 2)
D.body("Notifications in SC V2 are in-app messages to employees – the bell and the Notifications page (Solution Guide §4.2). Customer messages are a separate topic (see scope).")
D.table(["Type", "Source", "User actions"], [
    ["Info notifications", "Autoflow action Send Info Notification (immediate or scheduled); approval result (Approved / Rejected)", "View, dismiss, open the record"],
    ["Approvals", "Approval process (5.0.0D)", "Approve / reject with a note, open the record; not cleared until acted on"],
    ["Reminders", "Task due dates (4.8)", "Filter by priority, view, dismiss, open the task"],
], [1.3, 3.4, 2.3], size=6.4)
D.table(["Related channel", "Rule"], [
    ["Approval e-mails", "'Enable Email Notifications' in the approval set-up; template link {{uiLink}} opens the record after login; own e-mail channel for approval e-mails (restricted availability, April 2026)"],
    ["Send Event Notification", "System-to-system event to a third-party system (communication system + subscribe path) – not a user message"],
    ["Mobile push", "Same info and approval notifications on the mobile app (4.6, supervisors only)"],
    ["Send Info Notification rules", "Language, subject, description with placeholders ('{'); recipients = roles and / or named employees (no processor / team option – verify); scheduled: before / after / on a date field, offset 1 h–180 days, max 5 info actions per rule"],
    ["Bell panel", "Latest 5; Show All for the full list; Clear All clears info and reminders, not approvals"],
], [1.7, 5.3], size=6.4)
D.body("In scope: in-app info notifications, approval notifications, task reminders; approval e-mails only for approvers outside the contact centre. Not this topic: outage / main-break customer messages (outage tool / portal), customer e-mails (4.5), letters (S/4, D3 / D7), S/4 PM service notifications (standard integration).", "Scope:")
D.table(["Notification", "Recipient", "Trigger"], [
    ["Escalation alert", "Supervisor role", "Case Escalated"],
    ["SLA warning", "Processor + supervisor role", "2 h before resolution due, not completed (scheduled)"],
    ["Regulatory milestone", "Water Quality / Compliance role", "2 days before completion due, ZWQL / ZCMP (scheduled)"],
    ["Approval request", "Approver role", "ZADJ / ZCOL / ZCMP approval step"],
    ["Approval result", "Requester", "Approved / Rejected (system)"],
    ["High-value adjustment", "Billing lead", "ZADJ amount > $1,000 approved"],
    ["Back-office exception", "Billing back-office role", "ZBPM created from S/4 (D4)"],
    ["Main break surge", "Supervisors, CS manager", "New ZINC parent"],
    ["Field completion", "Processor (if possible) or team role", "Status Z5 from S/4"],
    ["Medical hold expiring", "Collections role", "5 days before hold end date (scheduled)"],
    ["Task due", "Task owner", "Task reminder"],
], [1.7, 2.2, 3.1], size=6.4)
D.table(["ID", "Use case", "Feature"], [
    ["NT01", "Supervisor learns of an escalated complaint", "Immediate autoflow → info notification to supervisor role"],
    ["NT02", "Agent warned before a deadline is missed", "Scheduled 2 h before resolution due"],
    ["NT03", "Water-quality case near its regulatory deadline", "Scheduled 2 days before; ZWQL"],
    ["NT04", "Supervisor approves a $1,200 leak adjustment from the bell", "Approval notification with note"],
    ["NT05", "Agent sees the adjustment was approved", "Approval result info notification"],
    ["NT06", "Finance manager outside daily SC V2 use", "Approval e-mail with {{uiLink}}"],
    ["NT07", "Billing back office told of a new S/4 exception", "On create ZBPM → billing role"],
    ["NT08", "Main break opened", "On create ZINC parent → supervisors"],
    ["NT09", "Medical hold about to expire", "Scheduled 5 days before hold end date (extension field)"],
    ["NT10", "Callback task due", "Task reminder"],
    ["NT11", "Field order completed", "Status Z5 → processor or team role"],
    ["NT12", "Agent clears old alerts", "Clear All (approvals stay)"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Recipient roles exist: supervisor, back office, Water Quality, collections (notifications go by role)", f"{AS} Users and Control (2.4.1)"],
    ["2", "Immediate autoflows: escalation, ZBPM created, ZINC created, Z5 set, ZADJ > $1,000 approved – Send Info Notification, EN, subject e.g. 'Case {{ID}} escalated – {{Subject}}', roles / employees", "Business Flow › Autoflow (5.0.0E)"],
    ["3", "Scheduled autoflows: SLA warning (−2 h resolution due), regulatory (−2 days completion due), medical hold (−5 days hold end date); offset 1 h–180 days; ≤5 info actions per rule", "Business Flow › Autoflow"],
    ["4", "Approvals: approver determination, e-mail template with {{uiLink}}, Enable Email Notifications only for approvers outside the contact centre", "Business Flow › Approval (5.0.0D)"],
    ["5", "Task reminders on tasks / task templates", "4.8"],
    ["6", "Mobile push for supervisors – only if 4.6 approved", "Mobile Administration"],
    ["7", "Noise control: no notifications for routine events; one rule per purpose; review volumes after 2 weeks of hypercare", "Process"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["NF-1", "Escalate a case", "Supervisor notified; click opens the case"],
    ["NF-2", "Resolution due in 2 h, not completed", "Processor and supervisor warned on time"],
    ["NF-3", "ZADJ approval step", "Approver approves in the bell with a note; requester gets the result"],
    ["NF-4", "Approval e-mail", "Arrives; link opens the record after login"],
    ["NF-5", "Clear All", "Info and reminders cleared; approvals stay"],
    ["NF-6", "Task with a reminder", "Reminder at the due time"],
    ["NF-7", "ZBPM created from S/4", "Billing role notified"],
    ["NF-8", "Placeholder in the subject", "Case ID and subject filled"],
    ["NF-9", "User without the recipient role", "Nothing received"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Final notification list and recipients", "BPD-03 / BPD-04"],
    ["Processor / owner as recipient (verify) or team roles", "BPD-03"],
    ["Approvers who also get e-mail", "BPD-04"],
    ["SLA warning lead times", "BPD-03"],
    ["Mobile push yes / no", "4.6"],
], [4.6, 2.4], size=6.6)

D.h("4.14 Global Search – scope, configuration and use cases", 2)
D.body("Global Search is the search bar on every screen (Solution Guide §7): basic search (first 3 hits, Show More, quick view); syntax search (not case-sensitive, * wildcard, words = prefix AND – 'john sm' → john* AND sm*, quotes for exact phrase); advanced search for one entity (filters) or several; saved searches.")
D.table(["Item", "Rule"], [
    ["Entities (SG)", "Cases, Individual Customers, Accounts, Library, Installed Bases, Registered Products, Installation Points. Contract Account and Premise are not in SAP's list – the settings workbook says the utilities add-on adds them: verify in the tenant"],
    ["Not in Global Search", "Contacts, tasks, service orders, e-mails – own work-list search"],
    ["Filter Configuration", "Filter fields per entity for advanced search"],
    ["Search Admin", "Display on Hover switch"],
    ["Searchable fields", "Extensibility Administration › Field Query Properties: searchable / filterable / sortable"],
    ["Limits", "10 standard attributes searchable and 50 sortable / filterable per tenant; 10 search-relevant extension fields per entity (one property on = counts for all three); integer, number, date-time, object not searchable"],
    ["Utilities object search", "ISU finder in S/4 (meter serial number, installation, POD …): 'Get Utilities Object IDs' + iFlow + isu_c4c_v2_object_search, in a mashup work center; one object ID at a time"],
], [1.5, 5.5], size=6.4)
D.body("In scope. Agents find customers by Agent Desktop identification (phone / IVR contract account, 4.10), Global Search (name, address, contract account, case ID) and utilities object search (meter, installation).", "Scope:")
D.table(["Agent enters", "Found in", "Configuration"], [
    ["Name, phone, e-mail", "Individual Customers / Accounts", "Standard"],
    ["Contract account number", "Contract Account entity if indexed; else Contract Account work list / Agent Desktop search", "Verify; else searchable extension field on Case / Individual Customer"],
    ["Premise address", "Premise entity if indexed; else Agent Desktop premise search", "Verify"],
    ["Case ID, subject", "Cases", "Standard"],
    ["Contract account / premise on a case", "Cases", "Extension fields Contract account, Premise ID – searchable"],
    ["Meter serial, installation, POD", "Utilities object search work center", "Get Utilities Object IDs + iFlow + SOAP binding"],
    ["S/4 order number", "Cases", "Extension field S/4 order no. – searchable"],
    ["Rate sheet, form", "Library", "File names"],
], [1.7, 2.8, 2.5], size=6.4)
D.table(["#", "Case field (search-relevant budget, max 10)", "Property"], [
    ["1", "Contract account", "Searchable"], ["2", "Premise ID", "Searchable"], ["3", "S/4 order number", "Searchable"],
    ["4", "Letter Type (key-user extension)", "Filterable"], ["5", "Adjustment amount", "Sortable (if type allows)"], ["6", "Regulatory reference", "Searchable"],
    ["7–10", "Reserve", ""],
], [0.5, 4.0, 2.5], size=6.4)
D.body("Individual Customer: contract account (if not standard), legacy CRM ID (searchable, hypercare), critical-need flag (filterable). Installed Bases, Registered Products and Installation Points not used (4.9).", "Other entities:")
D.table(["ID", "Use case", "Feature"], [
    ["GS01", "Customer gives a contract account number", "Search number → contract account / customer"],
    ["GS02", "Caller gives only an address", "Premise / address search"],
    ["GS03", "Agent types 'smi 23rd'", "Prefix AND match"],
    ["GS04", "Exact name", "Quoted search"],
    ["GS05", "Case number from an e-mail", "Case ID → quick view"],
    ["GS06", "Field crew quotes an S/4 order number", "Searchable extension field"],
    ["GS07", "Meter number in a reading complaint", "Utilities object search → premise / installation"],
    ["GS08", "Supervisor: open ZWQL cases in a ZIP code", "Advanced case search with filters → saved search"],
    ["GS09", "Backflow form", "Library result"],
    ["GS10", "Hypercare: old CRM ID", "Legacy-ID field searchable"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Verify whether Contract Account and Premise are in Global Search / Filter Configuration", "Tenant check"],
    ["2", "Extension fields: contract account, premise ID, S/4 order no., regulatory reference (Case); legacy CRM ID (Individual Customer / Account)", f"{AS} Extensibility (6.1)"],
    ["3", "Mark searchable / filterable / sortable; Show Limits; keep within limits; record budget in the build tracker", f"{AS} Extensibility Administration › Field Query Properties"],
    ["4", "Filters – Case: type, status, priority, category, team, created on, postal code, contract account; Individual Customer / Account: city, postal code, status, critical-need; Contract Account / Premise if present", f"{AS} Global Search › Filter Configuration"],
    ["5", "Display on Hover (recommendation: off)", f"{AS} Global Search › Search Admin"],
    ["6", "Get Utilities Object IDs active in 'Integrate Service Cloud Utilities with SAP S/4HANA – Move'; iFlow (Premise package); SOAMANAGER binding isu_c4c_v2_object_search; custom work center + mashup; add to CSR / back-office roles", "SC V2 / CPI / S/4"],
    ["7", "Contract account / premise search on Agent Desktop customer search", "Adaptation (4.1)"],
    ["8", "Saved searches for supervisors (open regulatory, past due, pending back office)", "Advanced search"],
    ["9", "Training: wildcard / quote rules; which search for what", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["GT-1", "Contract account number", "Found (or documented alternative works)"],
    ["GT-2", "Premise address", "Premise / customer found"],
    ["GT-3", "'smi 23rd'", "Prefix AND match"],
    ["GT-4", "Quoted name", "Exact matches"],
    ["GT-5", "Case ID", "Quick view"],
    ["GT-6", "S/4 order number", "Case found"],
    ["GT-7", "Meter serial in utilities object search", "Object ID; navigate to premise"],
    ["GT-8", "Advanced case search, saved", "Correct results; reusable"],
    ["GT-9", "11th search-relevant field on Case", "Blocked"],
    ["GT-10", "Legacy CRM ID", "Customer found"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Contract Account / Premise in index or alternative", "Tenant verification / BPD-01"],
    ["Search-relevant field budget per entity", "Build / BPD-03"],
    ["Filter fields per entity", "BPD-03"],
    ["Utilities object search in scope", "BPD-01"],
    ["Display on Hover", "BPD-03"],
    ["Legacy CRM ID kept after hypercare", "Data migration"],
], [4.6, 2.4], size=6.6)

# ================================================================ 6 case management
D.page_break()
D.h("5. Case Management", 1)
steps([
    ("Service catalogs", f"{AS} Service Catalogs › Catalog Definition", "Four catalogs (Billing & Payments, Customer & Account, Metering & Field, Regulatory), ≤4 levels; import from workshop workbook – IDs permanent, deactivation irreversible", "SG 388–391"),
    ("Status dictionary", f"{AS} Cases › Status Dictionary Entries", "Z1 Pending Back Office, Z2 Field Order Created, Z3 Pending Approval, Z5 Field Work Completed, Z6 Regulatory Review (In process / Processor); Z7 Awaiting Third Party (In process / Requestor)", "SG 368–369"),
    ("Status schemas", f"{AS} Cases › Status Schemas", "ZA Standard, ZF Field, ZR Regulatory (statuses per Case Design §2.4; ZR incl. Z2 / Z5 for water-quality visits; optional Z8 Cancelled) – detail in 5.0.0N", "SG 369–370"),
    ("Priorities", f"{AS} Cases › Priorities", "Colours for Immediate / Urgent / Normal / Low (4 fixed codes; definitions and rules in 5.0.0P)", "SG 371"),
    ("Party schema", f"{AS} Cases › Party Schema", "Processor (40) and Service & Support Team (28) consistent with routing – Enforce consistency on both (5.0.0M); custom roles Z01–Z04 and code-list restrictions in 5.0.0O", "SG 370–371"),
    ("Case types", f"{AS} Cases › Case Types › copy Sample", "16 types (next table); phases and steps; number range; catalog assigned while draft; relationship settings for ZINC (subcases complete with parent)", "SG 365–367"),
    ("Service levels", f"{AS} Cases › Service Levels", "SL-STD, SL-FIN, SL-FLD, SL-URG (24×7 calendar), SL-REG; one definition per priority variant", "SG 372–373"),
    ("SLA determination", f"{AS} Cases › Service Level Determination", "Rules: case type × category × priority", "SG 373–374"),
    ("Routing to team", f"{AS} Cases › Case Routing to Team", "Rules: case type, category, division, language, account class → service unit", "SG 375–376"),
    ("Routing to employee", f"{AS} Cases › Case Routing to Employee", "Supervisors and key-account handlers only", "SG 374–375"),
    ("E-mail to case", "Email channel settings", "Case type per mailbox; enable ML case-type determination after 6 months", "SG 306, 532"),
    ("Auto-creation monitor", f"{AS} Cases › Case Auto Creation Monitoring", "Daily check by supervisor", "SG 387"),
])
kv(["Case type", "Schema", "Service level", "Catalog", "Key flow features"], [
    ["ZBIL Billing inquiry", "ZA", "SL-STD", "Billing & Payments", "Guided steps; letter request"],
    ["ZHBL High bill / usage", "ZF", "SL-STD", "Billing & Payments", "Mashup Sentryx usage; subcase ZADJ; service order"],
    ["ZADJ Adjustment / credit", "ZA", "SL-FIN", "Billing & Payments", "Input + validation; approval step"],
    ["ZPAY Payment & arrangement", "ZA", "SL-STD", "Billing & Payments", "Customer Hub actions"],
    ["ZCOL Collections / disconnection", "ZA", "SL-URG / SL-STD", "Billing & Payments", "Approval for holds; autoflow on reconnect"],
    ["ZMOV Move exception", "ZA", "SL-STD", "Customer & Account", "Deep link to S/4 owner allocation / mass move"],
    ["ZACC Account maintenance", "ZA", "SL-STD", "Customer & Account", "Attachments (ownership, death certificate)"],
    ["ZMTR Meter / AMI", "ZF", "SL-FLD", "Metering & Field", "AMI ping; service order"],
    ["ZFLD Field service", "ZF", "SL-FLD / SL-URG", "Metering & Field", "Service order; Z2 / Z5 via integration or Assignment step (verify)"],
    ["ZWQL Water quality", "ZR", "SL-URG / SL-REG", "Regulatory", "Form; service order; supervisor to-do"],
    ["ZBKF Backflow", "ZR", "SL-STD / SL-REG", "Regulatory", "Form; deep link to S/4 EAM"],
    ["ZNSV New service", "ZF", "SL-STD", "Metering & Field", "Chargeable service order"],
    ["ZTPJ Third party", "ZR", "SL-STD", "Billing & Payments", "Status Z7"],
    ["ZCMP Complaint / compliment", "ZR", "SL-STD / SL-REG", "Customer & Account", "Approval; letter"],
    ["ZINC Main break", "ZF", "SL-URG", "Metering & Field", "Parent–child; notify affected customers via outage tool / portal (not SC V2 mass e-mail – 4.3.1)"],
    ["ZBPM Back-office exception", "ZA", "SL-STD", "Billing & Payments", "Created by S/4 event (D4)"],
], [1.9, 0.6, 1.1, 1.3, 2.1], size=7.2)
D.h("5.0.0 Worked example – service levels and service level determination", 3)
D.body("Service Levels define the targets (milestones Initial Review, Response, Resolution, Completion with a working-day calendar, time zone and working hours); Service Level Determination is the rules table that picks the service level for a case on create or change. The service level sets the case due dates, which drive the SLA Compliance story (10.12), escalation autoflows and ageing views (Solution Guide §19.1.6–19.1.7).")
D.table(["#", "Where", "What to do", "Note"], [
    ["1", f"{AS} General / working-day calendars", "Working-day calendar with City holidays; a 24×7 calendar (all 7 days, 00:00–24:00) for SL-URG", "No working hours = 24×7 by default"],
    ["2", f"{AS} Cases › Service Levels", "Create each service level: name, milestones and durations, calendar, time zone (Eastern), daily time ranges › Save › Activate", "Hours count working hours only; days count working days but ignore time ranges"],
    ["3", "Same", "One service level per duration variant (e.g. SL-STD-HIGH / SL-STD-NORMAL) where priority must change the targets", "Attribute-specific durations within one service level are not supported"],
    ["4", f"{AS} Cases › Service Level Determination", "Adapt Columns once: case type, category, priority (+ channel or account class only if needed); result column = service level", "≤15 columns incl. result; extra columns slow evaluation"],
    ["5", "Same", "Add rows (fields in a row = AND; rows top to bottom, first match wins); specific rows first, catch-all last › ✓ › Activate", "Large tables: export to Excel, edit, import"],
    ["6", "Test", "Create one case per rule row (checklist below)", "Due dates on the case match the targets"],
], [0.3, 1.8, 3.0, 1.9], size=6.4)
D.body("Durations are proposals until the BPD-03 workshop (question 03.10, response and resolution targets) confirms them:", "Service levels:")
D.table(["Service level", "Calendar", "Milestones (proposal)", "Used for"], [
    ["SL-STD", "Business hours Mon–Fri, City holidays", "Response 1 day; Resolution 5 days", "General inquiries – ZBIL, ZPAY, ZMOV, ZACC, ZHBL, ZTPJ, ZBPM"],
    ["SL-STD-H", "Business hours", "Response 4 h; Resolution 2 days", "Same types as SL-STD with priority Urgent (5.0.0L)"],
    ["SL-FIN", "Business hours", "Response 1 day; Resolution 10 days (approval included)", "Adjustments – ZADJ"],
    ["SL-FLD", "Business hours", "Response 1 day; Completion per field order type", "Field and meter – ZFLD, ZMTR, ZNSV"],
    ["SL-URG", "24×7", "Response 2 h; Resolution 24 h", "No water, main break (ZINC), urgent water quality, after-hours reconnection"],
    ["SL-REG", "Business hours", "Completion = regulatory deadline", "Water quality / LCRR, formal complaints, backflow – ZWQL, ZCMP, ZBKF"],
], [1.0, 1.6, 2.0, 2.4], size=6.6)
D.body("Rows are evaluated top to bottom; the first match wins:", "Determination rules:")
D.table(["#", "Case type", "Category", "Priority", "Service level"], [
    ["1", "ZINC", "MF_INC_PLANNED (planned outage inquiry, 5.0.0G)", "*", "SL-STD"],
    ["2", "ZINC", "*", "*", "SL-URG"],
    ["3", "ZWQL", "Health / illness reported", "*", "SL-URG"],
    ["4", "ZCOL", "Reconnection", "Immediate", "SL-URG"],
    ["5", "ZWQL, ZCMP, ZBKF", "*", "*", "SL-REG"],
    ["6", "ZADJ", "*", "*", "SL-FIN"],
    ["7", "ZFLD, ZMTR, ZNSV", "*", "Immediate", "SL-URG"],
    ["8", "ZFLD, ZMTR, ZNSV", "*", "*", "SL-FLD"],
    ["9", "*", "*", "Urgent", "SL-STD-H (5.0.0L)"],
    ["10", "*", "*", "*", "SL-STD"],
], [0.3, 1.6, 2.0, 1.0, 2.1], size=6.6)
D.table(["Test", "Case to create", "Expected"], [
    ["SLD-1", "ZINC main break, any priority", "SL-URG (row 2); due dates run through nights and weekends"],
    ["SLD-1a", "ZINC with category MF_INC_PLANNED", "SL-STD (row 1 before row 2)"],
    ["SLD-2", "ZWQL with category 'Health / illness reported'", "SL-URG (row 3 before row 5)"],
    ["SLD-3", "ZWQL other category; ZCMP; ZBKF", "SL-REG"],
    ["SLD-4", "ZCOL Reconnection, priority Immediate vs Normal", "Immediate → SL-URG; Normal → SL-STD (catch-all); Urgent → SL-STD-H"],
    ["SLD-5", "ZADJ", "SL-FIN"],
    ["SLD-6", "ZFLD / ZMTR / ZNSV", "SL-FLD"],
    ["SLD-7", "ZBIL created Friday 15:00", "SL-STD; Response due Monday 15:00 (1 day = working day)"],
    ["SLD-8", "Change case type or category on an open case", "Service level and due dates re-determined"],
    ["SLD-9", "Case created on a City holiday", "Holiday skipped in due-date calculation"],
], [0.6, 2.8, 3.6], size=6.6)

D.h("5.0.0A Worked example – case routing to team", 3)
D.body("Case Routing to Team is the rules table that places a case in the right service team (org unit with the Service function) when it is created or changed; team members see it in their queue (Solution Guide §19.1.9). It works like Service Level Determination: Adapt Columns once (≤15 columns incl. the result), fields in a row = AND, rows top to bottom with first match winning, Activate; Excel export / import for large tables.")
D.table(["Setting", "Decides", "Client use"], [
    ["Case Routing to Team", "Which team owns the case", "Main routing for all case types"],
    ["Case Routing to Employee", "Which individual gets the case", "Key accounts and named supervisors only"],
    ["Party schema", "Party roles on the case (Service & Support Team, Processor)", "Team routing fills the team; processor by pick-up, manual assignment or employee routing"],
    ["Service Level Determination (5.0.0)", "Due dates", "Runs separately – routing does not change the service level"],
], [1.8, 2.2, 3.0], size=6.6)
D.table(["#", "Where", "What to do", "Note"], [
    ["1", f"{AS} Company › Organizational Structure", "Service teams as org units with function Service; employees assigned (section 2.3)", "Customer Service Center, Billing, Credit & Collections, Metering & AMI, Field Services Dispatch, Water Quality, Cross-Connection Control, Engineering / New Service, Supervisors"],
    ["2", f"{AS} Cases › Case Routing to Team", "Adapt Columns: case type, category, channel / source (+ language or account class only if specialist teams exist); result = service team", "Every extra column slows evaluation"],
    ["3", "Same", "Add the rows below; catch-all row last › ✓ › Activate", "First match wins"],
    ["4", "Test in tenant", "Change category / case type on an open case and check whether routing is re-evaluated on save (test RT-2). Autoflow has no 're-run routing' action (5.0.0E); if routing is not re-evaluated, the agent or supervisor reassigns the team", "Decide the fallback before go-live"],
    ["5", "Test", "Checklist below", "Team on the case and in the team queue"],
], [0.3, 1.8, 2.9, 2.0], size=6.4)
D.body("Proposal – confirm in the BPD-03 routing workshop (questions 03.9–03.11):", "Routing rules:")
D.table(["#", "Case type", "Category", "Channel / other", "Service team"], [
    ["1", "ZWQL", "*", "*", "Water Quality"],
    ["2", "ZBKF", "*", "*", "Cross-Connection Control"],
    ["3", "ZINC", "*", "*", "Field Services Dispatch"],
    ["4", "ZFLD, ZMTR", "AMI / meter categories", "*", "Metering & AMI"],
    ["5", "ZFLD", "*", "*", "Field Services Dispatch"],
    ["6", "ZNSV", "*", "*", "Engineering / New Service"],
    ["7", "ZADJ, ZHBL, ZBPM", "*", "*", "Billing"],
    ["8", "ZCOL, ZPAY, ZTPJ", "*", "*", "Credit & Collections"],
    ["9", "ZCMP", "*", "*", "Supervisors"],
    ["10", "*", "*", "E-mail from billing@", "Billing"],
    ["11", "*", "*", "*", "Customer Service Center"],
], [0.3, 1.5, 1.7, 1.5, 2.0], size=6.6)
D.table(["Decision", "Options", "Proposal"], [
    ["Front office vs back office", "a) route at creation – agent hands every case to the team; b) agent keeps cases solved during the call; route only on hand-off (status Z1 Pending Back Office or category change)", "b) – rows 7 and 8 apply on hand-off; confirm in BPD-03"],
    ["Specialist teams", "Language (e.g. Spanish), commercial / key accounts", "Add columns only if such teams exist"],
    ["Visibility", "All agents see all cases vs restriction by org unit", "Decide with the role design; affects test 4"],
], [1.6, 3.4, 2.0], size=6.6)
D.table(["Test", "Steps", "Expected"], [
    ["RT-1", "Create one case per rule row", "Service team on the case as in the table"],
    ["RT-2", "Recategorise an open case (e.g. ZBIL → ZADJ)", "Case moves to Billing"],
    ["RT-3", "Case that matches no specific row", "Customer Service Center (catch-all)"],
    ["RT-4", "Open the team queue as a member, and as a member of another team", "Visible to the team; hidden from others if access is restricted by org unit"],
    ["RT-5", "Agent solves a ZBIL case during the call", "Agent stays processor; no hand-off (if option b)"],
    ["RT-6", "E-mail to billing@", "Case created in Billing (row 10)"],
], [0.6, 3.0, 3.4], size=6.6)

D.h("5.0.0B Worked example – case routing to employee", 3)
D.body("Case Routing to Employee is the rules table that assigns a case directly to a named employee (fills the Processor) when it is created or changed (Solution Guide §19.1.8). Same mechanics as team routing: Adapt Columns (≤15 incl. result), fields in a row = AND, first matching row wins, Activate; Excel export / import. Use it for exceptions only – team routing (5.0.0A) stays the default, and both can run on the same case (team for back-up and reporting, processor for the named owner).")
D.table(["", "Case Routing to Team", "Case Routing to Employee"], [
    ["Result", "Service & Support Team", "Processor (named person)"],
    ["Pick-up", "Team members pick from the queue", "Already assigned"],
    ["Maintenance", "Stable – teams change rarely", "Change rules whenever people change role, leave or are absent"],
    ["Use", "Default for all cases", "Exceptions: formal complaints, key accounts, specialist back-office work, partner liaison"],
], [1.2, 2.6, 3.2], size=6.6)
D.table(["#", "Where", "What to do", "Note"], [
    ["1", f"{AS} Company › Employees / Organizational Structure", "Named employees active, in an org unit that can see the cases (if access is restricted by org unit)", "Otherwise the processor cannot open the case"],
    ["2", f"{AS} Cases › Case Routing to Employee", "Adapt Columns: case type, category, account class (+ third party only if used); result = employee", "Keep columns minimal"],
    ["3", "Same", "Add the rows below; no catch-all row (unmatched cases stay with team routing) › ✓ › Activate", "A catch-all would send every unmatched case to one person"],
    ["4", "Support runbook", "Review the rules on every staff change and before planned absences", "Owner: CS supervisor / SCv2 admin"],
    ["5", "Test", "Checklist below", "Processor and team both set"],
], [0.3, 1.9, 3.0, 1.8], size=6.4)
D.body("Examples – confirm roles, account classes and names in the BPD-03 routing workshop:", "Routing rules:")
D.table(["#", "Case type", "Category / condition", "Employee (role)", "Why"], [
    ["1", "ZCMP", "Council / regulator complaint", "Customer Service manager", "One accountable owner for formal complaints"],
    ["2", "*", "Account class = key / commercial account (large industrial, City departments, military facilities)", "Key-account handler", "One contact for large customers"],
    ["3", "ZBPM / ZACC", "Bankruptcy / deceased estate", "Back-office specialist", "Specialist, low-volume work"],
    ["4", "ZTPJ", "Third party HRSD / JCSA", "Third-party liaison", "Single contact with the partner"],
], [0.3, 1.0, 2.6, 1.4, 1.7], size=6.6)
D.table(["Risk", "Mitigation"], [
    ["Named employee absent or left – cases wait in a personal queue", "Keep the team set; supervisor reassigns from the team queue; rule review on staff changes"],
    ["Used for workload balancing", "Use team queues instead; employee routing does not balance load"],
    ["Employee cannot see the case", "Employee's org unit must have access when cases are restricted by org unit"],
], [3.0, 4.0], size=6.6)
D.table(["Test", "Steps", "Expected"], [
    ["RE-1", "Create a case for each rule", "Processor = named employee; Service & Support Team still set"],
    ["RE-2", "Case matching no employee rule", "No processor; case in the team queue"],
    ["RE-3", "Change the employee in a rule, create a new case", "New case to the new employee; existing cases unchanged"],
    ["RE-4", "Sign in as the named employee", "Case in My Cases"],
], [0.6, 3.0, 3.4], size=6.6)

D.h("5.0.0C Worked example – case auto creation monitoring (e-mail to case)", 3)
D.body("Case Auto Creation Monitoring is the error log for e-mail to case: when an e-mail reaches an inbound channel and no case can be created, an entry with the exception message and status Open is written. After fixing the cause, Reprocess sets the entry to Reprocessed; if the case is then created it appears normally, otherwise a new Open entry is logged (Solution Guide §19.3.5). It covers e-mail to case only – not integration messages, events or data imports. A failed entry is a customer e-mail with no case, no SLA and no owner, visible only on this screen.")
D.table(["#", "Where", "What to do", "Note"], [
    ["1", f"{AS} Cases › Case Auto Creation Monitoring", "Filter status Open; open the entry and read the exception message", "Pin the screen for the supervisor"],
    ["2", f"{AS} Email › Channels (or the setting named in the message)", "Fix the cause (table below)", "Channel per shared mailbox: customerservice@, billing@, collections@, waterquality@, backflow@"],
    ["3", "Case Auto Creation Monitoring", "Reprocess the entry", "Reprocessed + case created, or a new Open entry with the next reason"],
    ["4", "Cases", "Check the new case: case type, team, service level, customer", "Agent informs the customer if the delay was long"],
], [0.3, 2.0, 2.6, 2.1], size=6.4)
D.body("SAP does not list failure reasons; these are the usual causes to look for in the exception message:", "Typical causes:")
D.table(["Cause", "Fix"], [
    ["Channel inactive, or its case type inactive or changed", "Activate the channel / case type; check the case type set on the channel"],
    ["A field mandatory for the case type is not filled from an e-mail (mandatory-field or dynamic property rule)", "Limit the rule to agent-created cases, or default the value on the channel"],
    ["No customer determined and no default account on the channel", "Maintain the channel's default account"],
    ["Attachment too large or MIME type not allowed", "Attachment configuration / MIME types (section 4.4)"],
    ["Category, routing or service level rule error after a change", "Correct the rule (5.0.0, 5.0.0A), then reprocess"],
], [3.4, 3.6], size=6.6)
D.table(["When", "Routine", "Owner"], [
    ["Daily (operations)", "Check Open entries; target zero at end of day", "Supervisor checks; SCv2 admin fixes channel / rule causes"],
    ["Cutover day (mailbox switch from CRM)", "Hourly check from the moment the forwarding is switched; test e-mail to every mailbox first", "Hypercare lead + SCv2 admin"],
    ["Hypercare", "Open-entry count on the hypercare board (analytics AN27) and in the daily stand-up", "Hypercare lead"],
    ["After any change to case types, mandatory fields or channels", "Test e-mail to each affected mailbox; nothing logged", "SCv2 admin"],
], [1.8, 3.4, 1.8], size=6.6)
D.table(["Test", "Steps", "Expected"], [
    ["AC-1", "Send a test e-mail to each shared mailbox", "Case created with the right case type, team and service level; no log entry"],
    ["AC-2", "Deactivate a test channel's case type (or make a field mandatory) and send an e-mail", "Entry with status Open and a readable exception message"],
    ["AC-3", "Fix the cause and Reprocess", "Status Reprocessed; case created"],
    ["AC-4", "Reprocess without fixing", "New Open entry logged"],
], [0.6, 3.2, 3.2], size=6.6)

D.h("5.0.0D Worked example – approvals", 3)
D.body("An approval stops a case at a defined point until one or more people approve it; on rejection the case returns to the agent with a comment for revision and resubmission (Solution Guide §34.2). Approvals are available for Case only; one case can have several active approval processes. External approval via SAP Build Process Automation needs a BPA licence and is not in scope.")
D.table(["Feature", "Behaviour"], [
    ["Conditions", "Groups on standard or extension fields; AND within a group, OR between groups; ≤10 AND and ≤10 OR conditions per rule; ≤10 steps per process"],
    ["Approvers", "Direct approvers (named, ≤10 per rule) or Responsibles (e.g. processor, manager of processor)"],
    ["Several approvers", "Parallel only – All Approvals Required = everyone must approve, otherwise one is enough; sequential approval is not supported"],
    ["Run All Steps", "On: every step is evaluated and only steps whose conditions are met are triggered (others Not Applicable). Off: the process ends at the first step whose condition is not met"],
    ["Automatic Approval", "Step auto-approved when no approver can be determined – keep off for financial approvals"],
    ["Notifications", "In-app always; e-mail if Email Notifications is on (needs Approval Request and Approval Response templates for Case – 4.5)"],
    ["Result to requester", "Approved, Auto Approved, Rejected, Not Applicable"],
    ["Use in the process", "Selected in an Approval step of the case type flow (Case designer)"],
    ["Access", "Approvers need the Case service, read access to the case and write access to its notes; admins need the approval services"],
], [1.6, 5.4], size=6.6)
D.table(["#", "Where", "What to do", "Note"], [
    ["1", "Prerequisites", "Managers on org units (2.3) if 'manager of processor' is used; approval request / response e-mail templates; extension field 'Adjustment amount' on Case", "Conditions can only use fields that exist"],
    ["2", f"{AS} Business Flow › Approval › + › Create Approval Process", "Process name; entity Case; Run All Steps (for amount bands); task subject and description; Email Notifications on", ""],
    ["3", "Same – per step", "Conditions (field, operator, value); approvers (direct / responsible); All Approvals Required and Automatic Approval as needed", "Automatic Approval off for money"],
    ["4", "Same", "Save and Activate", ""],
    ["5", f"{AS} Cases › Case Types › e.g. ZADJ › Case Flow", "Approval step selecting the process; set status Z3 Pending Approval while waiting with an Assignment step in the case flow (immediate autoflow field updates are not clearly documented – 5.0.0E); activate the case type version", "Ageing and SLA reports then show waiting approvals"],
    ["6", "Test", "Checklist below", ""],
], [0.3, 2.1, 3.2, 1.4], size=6.4)
D.body("Proposal – confirm the approval matrix in BPD-03 (03.11) and BPD-04 (04.5–04.6):", "Approval processes:")
D.table(["Process", "Case type", "Steps and conditions", "Approvers"], [
    ["Adjustment approval", "ZADJ", "Step 1 amount ≤ $100; step 2 $100 < amount ≤ $1,000; step 3 amount > $1,000; Run All Steps on", "Step 1 manager of processor (team lead); steps 2–3 direct: billing supervisor / billing manager"],
    ["Fee waiver", "ZCOL / ZADJ, category Fee waiver", "Any amount", "Credit & Collections supervisor"],
    ["Disconnection hold", "ZCOL, category medical / dispute hold", "Hold end date > 30 days ahead or medical reason", "Credit & Collections lead"],
    ["Deposit waiver", "ZMOV / ZACC, category Deposit waiver", "Any", "Credit supervisor"],
    ["Formal complaint response", "ZCMP", "Before the response letter (OM09)", "Customer Service manager (+ Legal with All Approvals Required if needed)"],
    ["Backdated move beyond limit", "ZMOV", "Move date more than n days in the past (n per BPD-02)", "Customer Service back-office lead"],
], [1.4, 1.5, 2.3, 1.8], size=6.4)
D.table(["Risk", "Mitigation"], [
    ["Amount bands without Run All Steps – amounts above the first band end Not Applicable and nobody approves", "Run All Steps on; test each band"],
    ["'Team lead then supervisor' expected in sequence", "Not supported – use one approver level per amount band, or parallel approvers with All Approvals Required"],
    ["Missing manager + Automatic Approval on = automatic yes", "Automatic Approval off for financial approvals; managers maintained on org units"],
    ["Approval mistaken for posting", "Approval only authorises; the back office posts the credit in S/4 (ZADJ 'Post' phase)"],
], [3.4, 3.6], size=6.6)
D.table(["Test", "Steps", "Expected"], [
    ["AP-1", "ZADJ case, amount $50", "Team lead receives the request; steps 2–3 Not Applicable; approval lets the case continue"],
    ["AP-2", "ZADJ case, amount $500", "Only the billing supervisor receives it"],
    ["AP-3", "ZADJ case, amount $2,500", "Only the billing manager receives it"],
    ["AP-4", "Reject with a comment", "Case returns to the agent; resubmission restarts the approval"],
    ["AP-5", "Processor without manager, Automatic Approval off", "Step cannot be determined – check result and agent message"],
    ["AP-6", "Email Notifications on", "Request and response e-mails sent with the templates"],
    ["AP-7", "Approver opens the case", "Can read the case and add a note; without the Case service, cannot"],
    ["AP-8", "While waiting", "Case status Z3 Pending Approval; visible in the ageing story (AN02)"],
], [0.6, 2.6, 3.8], size=6.6)

D.h("5.0.0E Worked example – autoflow", 3)
D.body("An autoflow is an 'if this happens, then do that' rule on a business entity: when the conditions are met, actions run immediately or on a schedule (Solution Guide §34.1). Settings › Business Flow › Autoflow.")
D.table(["", "Autoflow rule", "Scheduled autoflow rule"], [
    ["Runs", "Immediately – On create, On update, or Explicit Trigger (Autoflow step in the case flow submitted by the agent)", "Before / after / on a date of the record (e.g. 10 days after a status change, 2 hours before a due date); times in UTC"],
    ["Conditions", "Standard or extension fields; operators incl. Is Changed; Previous value for changes (e.g. Not Escalated → Escalated); ≤15 AND and ≤15 OR per rule", "Same without Previous value; ≤15 AND and ≤10 OR per rule"],
    ["Typical use", "Notify, e-mail or send an event the moment something changes", "Reminders, follow-ups, time-based escalation"],
], [1.0, 3.0, 3.0], size=6.6)
D.table(["Action", "What it does", "Notes"], [
    ["Send Email", "E-mail with an e-mail template; sender from an e-mail channel; recipients by role (e.g. case contact) or named", "Cases, leads and tasks only; templates per 4.5"],
    ["Send Info Notification", "In-app notification to roles or named employees; placeholders in subject and text", "e.g. supervisor alerts"],
    ["Send Event Notification", "Event to an external system via a communication system and subscribe path", "e.g. Integration Suite for portal status (alternative to Standard Events, 4.12A)"],
    ["Update Field", "Sets field values (≤25 rows per card)", "Documented for scheduled rules; check what immediate rules offer in the tenant"],
], [1.5, 3.2, 2.3], size=6.6)
D.body("Limits and practice: ≤50 rules per entity; ≤5 action cards per action type; On create / On update rules run synchronously while the user saves – consolidate rules; rules affect all users of the entity; no language-dependent fields in conditions. Rule Logs (Autoflow › More › Rule Logs) show Not Executed / Completed / Completed with Errors and allow retry; 'Log All Rules' logs every evaluation for 5 minutes for debugging. Explicit Trigger rules are selected in a case type's Autoflow step.", "Limits:")
D.table(["#", "Where", "What to do", "Note"], [
    ["1", "Prerequisites", "E-mail templates and channels (4.3, 4.5); extension fields used in conditions; communication system for event actions", ""],
    ["2", f"{AS} Business Flow › Autoflow › + › Rule (or Scheduled Rule)", "Entity; event type (On create / On update / Explicit Trigger) or schedule; conditions", "Use Previous value for 'changed from … to …'"],
    ["3", "Same", "Actions (≤5 cards per type); Save; Activate", ""],
    ["4", "Case type › Case Flow", "Autoflow step selecting Explicit Trigger rules (e.g. ZADJ 'Inform customer')", ""],
    ["5", "Rule Logs", "Check runs during test; retry failed actions after the fix", ""],
], [0.3, 2.3, 3.0, 1.4], size=6.4)
D.body("Proposal – confirm in BPD-03 and BPD-08 (automatic customer e-mails, 4.5.3):", "Rules:")
D.table(["Rule", "Type", "Condition", "Action"], [
    ["Acknowledgement", "On create", "Case, channel = e-mail or portal", "Send Email – acknowledgement template to case contact (OM01)"],
    ["Resolution e-mail", "On update", "Status changed to Completed; case type in ZBIL, ZPAY, ZMOV …", "Send Email – resolution template (OM02)"],
    ["Escalation alert", "On update", "Escalation Status changed Not Escalated → Escalated", "Info notification to team supervisor"],
    ["SLA warning", "Scheduled", "2 h before Resolution Due; status not Completed", "Info notification to processor and supervisor"],
    ["Customer-action reminder", "Scheduled", "10 days after status = Customer Action", "Send Email – reminder (OM04)"],
    ["Regulatory milestone", "Scheduled", "2 days before Completion Due; case type ZWQL / ZCMP", "Info notification to Water Quality / Compliance"],
    ["Field order update", "On update", "Case status changed to Z2 / Z5", "Send Email – appointment / completion notice (OM03)"],
    ["Case status to portal", "On update", "Status changed (only if portal status display is approved)", "Send Event Notification via Integration Suite"],
    ["ZADJ inform customer", "Explicit Trigger", "Autoflow step 'Inform customer' in ZADJ", "Send Email – decision template"],
], [1.4, 0.9, 2.3, 2.4], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["AF-1", "Create an e-mail case", "Acknowledgement received; Rule Logs Completed"],
    ["AF-2", "Escalate a case", "Supervisor receives the in-app notification"],
    ["AF-3", "Test case with Resolution Due 3 h ahead", "Warning about 2 h before the due time (UTC considered)"],
    ["AF-4", "Customer Action reminder (test rule with a short duration)", "Reminder sent"],
    ["AF-5", "Rule pointing to an inactive template", "Completed with Errors in Rule Logs; retry after the fix"],
    ["AF-6", "Save a case with all rules active", "No noticeable save delay"],
], [0.6, 3.0, 3.4], size=6.6)

D.h("5.0.0F Business Flow overview and feedback flow", 3)
D.body("Settings › Business Flow holds the no-code process automation of SC V2. Scope:", "Overview:")
D.table(["Item", "What it does", "Scope", "Section"], [
    ["Autoflow (immediate)", "On create / on update / explicit trigger → e-mail, in-app notification, event", "In scope – acknowledgement, resolution, escalation alert, field-order notice, ZADJ inform customer", "5.0.0E"],
    ["Scheduled autoflow", "Before / after / on a date → e-mail, notification, field update", "In scope – SLA warning, customer-action reminder, regulatory milestone", "5.0.0E"],
    ["Approval", "Case approval steps with conditions and approvers", "In scope – ZADJ amount bands, waivers, holds, complaint response, backdated move", "5.0.0D"],
    ["Feedback Flow", "Survey invitation at a case milestone", "Decision needed – depends on Qualtrics or another survey tool", "below"],
    ["External approval (Build Process Automation)", "Approval in SAP Build", "Out of scope – no BPA licence", "5.0.0D"],
    ["Related: Business Alerts (internal / external)", "Banners in the agent workspace", "In scope via S/4 alerts (G12)", "Integration"],
], [1.6, 2.0, 2.6, 0.8], size=6.4)
D.body("Feedback Flow (Settings › Business Flow › Feedback Flow; Solution Guide §34.3) sends a survey e-mail when a case reaches a milestone; the response is stored as a Feedback record linked to the case. Only Case is supported. SC V2 sends the invitation only – the survey and the return of answers come from Qualtrics (separate licence). Without Qualtrics the template can link to the customer's own survey tool, but answers stay there unless an integration is built.", "Feedback flow:")
D.table(["ID", "Use case", "Trigger", "Survey"], [
    ["FB01", "Post-contact satisfaction", "Case Completed; channel phone / walk-in; ZBIL, ZPAY, ZGEN", "CSAT 1–5, 'issue resolved?', comment"],
    ["FB02", "Move experience", "ZMOV Completed", "Ease of start / stop service"],
    ["FB03", "Field visit quality", "ZFLD / service order completed", "Crew on time, problem fixed"],
    ["FB04", "Complaint closure", "ZCMP Completed (only if upheld / resolved – agree with Customer Service)", "Satisfaction with handling"],
    ["FB05", "Annual relationship NPS", "Campaign from the survey tool", "Out of SC V2 scope"],
], [0.5, 1.5, 2.8, 2.2], size=6.4)
D.table(["Rule", "How"], [
    ["Exclusions", "No survey for collections / disconnection, water quality, regulatory or deceased-customer cases – restrict by case type and category"],
    ["Fatigue", "At most one survey per customer per n days – no built-in throttle; survey tool or custom check"],
    ["Consent", "Only contacts with an e-mail address and survey consent"],
    ["Results", "Qualtrics: feedback on the case and in analytics, low score creates a follow-up. Otherwise reported from the survey tool"],
], [1.4, 5.6], size=6.6)
D.table(["#", "Where", "What to do", "Note"], [
    ["1", "Decision", "Qualtrics (licence + connector) or the customer's survey tool (link only)", "BPD-08"],
    ["2", f"{AS} Email Templates", "Survey invitation template with survey link and case ID placeholder; branding template (4.5)", ""],
    ["3", f"{AS} Email › Channels", "No-reply or customer-service sender", ""],
    ["4", f"{AS} Business Flow › Feedback Flow › +", "Entity Case; description; subject; template; sender; role-based recipient = case contact; Save; Activate", ""],
    ["5", "Conditions", "Use the case-flow Feedback step (channel, template, survey, preconditions) in the case types to be surveyed – this gives per-case-type control (4.8); alternatively an autoflow rule (status Completed, case type in list, contact e-mail not null)", "Verify"],
    ["6", "Qualtrics only", "Connector; feedback visible on the case; low-score follow-up rule", ""],
], [0.3, 2.2, 3.4, 1.1], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["FF-1", "Complete a ZBIL phone case", "Survey e-mail to the case contact"],
    ["FF-2", "Complete a ZCOL case", "No survey"],
    ["FF-3", "Contact without e-mail address", "Nothing sent; no error on the case"],
    ["FF-4", "(Qualtrics) answer the survey", "Feedback record on the case; low score triggers a follow-up"],
    ["FF-5", "Open the link in the e-mail", "Correct survey opens with the case ID"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Surveys today? Tool; Qualtrics planned?", "BPD-08"],
    ["Case types surveyed and excluded", "BPD-08"],
    ["Frequency limit and consent rule", "BPD-08 / BPD-01"],
    ["Who acts on low scores, and how fast", "BPD-08"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0G Worked example – service catalogs", 3)
D.body("A service catalog (Settings › Service Catalogs › Catalog Definition; Solution Guide §20) is a tree of categories – the reason for the contact. The case type says how a case is processed; the category says why. Service levels, routing, analytics and machine learning use the category.")
D.table(["SAP rule", "Consequence"], [
    ["Up to 4 levels (top + 3 subcategory levels)", "Use 3 in practice"],
    ["Category ID cannot be changed once saved; name and description can", "Agree IDs and a naming convention first"],
    ["Deactivation is irreversible for catalogs and categories", "Never deactivate casually; never reuse an ID"],
    ["Catalog used for selected entities: case, e-mail, chat, phone call", "Decide whether interactions get a contact reason"],
    ["One catalog per case type, selectable only while the case type is a draft", "Catalogs before case types (5.0.1)"],
    ["Copy; translate one by one or by bulk import", "Spanish only if required"],
    ["Import from a spreadsheet template (Data Import – Service Categories and Catalogs)", "Import the same file in each tenant so IDs match; transport by change project not stated – verify"],
    ["ML case categorisation needs ≥1,000 categorised cases and ≥500 per category; readiness report", "Keep categories few and well used"],
], [3.6, 3.4], size=6.4)
D.body("Four catalogs tied to case types (5.1 table); entity Case required, Phone Call / E-mail only if decided (BPD-03); level 1 = topic, level 2 = reason, level 3 only where routing or service level differ. Used by service level determination (5.0.0), routing (5.0.0A / B), analytics (10.12), ML categorisation and migration mapping from CRM categorisation schemas.", "Scope:")
D.table(["Catalog", "Level 1 (examples)", "Level 2 (examples)"], [
    ["Billing & Payments (BP)", "BP_BILL Bill inquiry; BP_HBL High bill; BP_ADJ Adjustments; BP_PAY Payments; BP_ARR Payment arrangement; BP_COL Collections / disconnection; BP_TPJ Third party", "BP_ADJ_LEAK, BP_ADJ_FROZEN, BP_ADJ_XMTR, BP_ADJ_EST, BP_ADJ_FEE, BP_ADJ_COURT; BP_COL_HOLD_MED, BP_COL_HOLD_DISP, BP_COL_RECON"],
    ["Customer & Account (CA)", "CA_MOV Start / stop / transfer; CA_ACC Account maintenance; CA_CMP Complaint; CA_CPL Compliment; CA_INF General information", "CA_MOV_IN, CA_MOV_OUT, CA_MOV_XFER; CA_ACC_NAME, CA_ACC_DECEASED, CA_ACC_BANKR; CA_CMP_STAFF, CA_CMP_SERVICE, CA_CMP_REGUL"],
    ["Metering & Field (MF)", "MF_MTR Meter / AMI; MF_FLD Field service; MF_NSV New service; MF_INC Main break / outage", "MF_MTR_READ, MF_MTR_TEST, MF_MTR_AMIALERT; MF_FLD_LEAK, MF_FLD_PRESSURE, MF_FLD_TURNON; MF_INC_MAIN, MF_INC_NOWATER"],
    ["Regulatory (RG)", "RG_WQL Water quality; RG_BKF Backflow / cross-connection; RG_LCR Lead service line (LCRR)", "RG_WQL_TASTE, RG_WQL_COLOR, RG_WQL_ILLNESS; RG_BKF_TEST, RG_BKF_DISPUTE; RG_LCR_INQ, RG_LCR_MATERIAL"],
], [1.4, 2.8, 2.8], size=6.2)
D.body("No overlap at one level; an 'Other' category (…_OTH) per level 1, monitored (>5 % = catalog gap); agent-friendly names, no personal data; level 3 only where it changes routing, service level, approval or reporting; mandatory lowest level via custom-logic validation only if supported (verify); every category covered by a service level / routing rule or deliberately by the catch-all.", "Design rules:")
D.table(["ID", "Use case", "Catalog use"], [
    ["SC01", "Adjustments › Leak on ZADJ", "SL-FIN and Billing back office set automatically (5.0.0 / 5.0.0A)"],
    ["SC02", "Water-quality illness report", "RG_WQL_ILLNESS → SL-URG, Water Quality team, ZREG note"],
    ["SC03", "Top 10 contact reasons per month", "Analytics story by category"],
    ["SC04", "Contact reason on a call without a case", "Catalog assigned to Phone Call (if decided)"],
    ["SC05", "New reason during the year", "New subcategory (new ID); update service level / routing tables and analytics"],
    ["SC06", "Reason no longer used", "Deactivate (irreversible); never reuse the ID; history kept"],
    ["SC07", "CRM history migrated", "Mapping CRM categorisation codes → SC V2 IDs; unmapped → …_OTH"],
    ["SC08", "E-mail cases categorised automatically", "ML case categorisation once volume allows; readiness report first"],
    ["SC09", "Spanish-speaking agents", "Bulk-imported translations (if required)"],
], [0.5, 2.4, 4.1], size=6.4)
D.table(["#", "Step", "Note"], [
    ["1", "BPD-03 agrees the catalog workbook (ID, name, description, level, parent, entities, case types)", ""],
    ["2", "Catalog Definition › export template", ""],
    ["3", "Fill and import in DEV; check the tree", ""],
    ["4", "Entities per catalog", "Case; Phone Call / E-mail if decided"],
    ["5", "Activate catalogs and categories", "Check names first – IDs are final"],
    ["6", "Translations (if required)", ""],
    ["7", "Case types (draft): select catalog; activate (5.0.1)", ""],
    ["8", "Service level determination and routing rules with category IDs", "5.0.0, 5.0.0A / B"],
    ["9", "Analytics stories by category", "10.12"],
    ["10", "TEST and PRD: import the same file; compare IDs", "Checklist"],
    ["11", "Migration: load CRM → SC V2 category mapping", "Migration guide"],
    ["12", "After go-live: categorisation readiness report quarterly", "Chapter 10 AI"],
], [0.3, 4.4, 2.3], size=6.4)
D.body("Owner: Customer Service process owner with the SC V2 admin. Every change is a request naming the service-level, routing, analytics and ML impact. Quarterly review: 'Other' usage, unused categories, categories under 500 cases.", "Governance:")
D.table(["Test", "Steps", "Expected"], [
    ["CT-1", "Open the category picker on each case type", "Only the assigned catalog's categories"],
    ["CT-2", "Set BP_ADJ_LEAK on ZADJ", "SL-FIN and Billing team"],
    ["CT-3", "Try a deactivated category on a new case; open an old case", "Not selectable; old case still shows it"],
    ["CT-4", "Compare DEV / TEST / PRD", "Same IDs"],
    ["CT-5", "Open a migrated case", "Mapped category; unmapped → …_OTH"],
    ["CT-6", "Categorise a phone call (if decided)", "Contact reason saved"],
    ["CT-7", "Analytics story by category", "Correct grouping"],
], [0.6, 3.0, 3.4], size=6.6)
D.body("Sections 5.0.0AA–5.0.0AG reference contact reasons not in the tables above. Add them to the catalog workbook before import (IDs are permanent).", "Catalog additions from 5.0.0AA–AG:")
D.table(["Referenced in", "Need", "Category (catalog › level 1 › level 2)", "Case type", "Service level / routing"], [
    ["5.0.0AG MP01", "Discoloured water after flushing", "Regulatory › RG_WQL › RG_WQL_FLUSH", "ZWQL", "As other RG_WQL (not the illness row); Water Quality"],
    ["5.0.0AG MP02", "Planned outage inquiry", "Metering & Field › MF_INC › MF_INC_PLANNED", "ZINC", "SL-STD via determination row 1 (above ZINC * → SL-URG, 5.0.0); Field Services Dispatch"],
    ["5.0.0AG MP03 / MP05", "Meter exchange / test appointment; AMI wave", "Metering & Field › MF_MTR › MF_MTR_EXCH; temporary level 3 MF_MTR_EXCH_W1, _W2 … per wave", "ZMTR", "SL-FLD; Metering & AMI; deactivate wave category after the wave, new ID per wave"],
    ["5.0.0AB RP04", "Hydrant meter rental / return (no separate case type)", "Metering & Field › MF_NSV › MF_NSV_HYDRANT", "ZNSV", "SL-STD; Engineering / New Service"],
    ["5.0.0AF WA01", "Repeat repair (re-work)", "Metering & Field › MF_FLD › MF_FLD_REWORK", "ZFLD", "SL-FLD; Field Services Dispatch; drives the repeat-repair check"],
    ["5.0.0AF WA03", "Service-line coverage inquiry", "Customer & Account › CA_INF › CA_INF_SLCOVER (only if a programme is endorsed)", "ZACC or no case (Library)", "Catch-all"],
    ["5.0.0AD FL02", "Hydrant damage", "Metering & Field › MF_INC › MF_INC_HYDRANT", "ZINC", "SL-URG (row 2); Field Services Dispatch"],
    ["5.0.0AB RP03", "Backflow test overdue", "Existing RG_BKF_TEST", "ZBKF", "Unchanged"],
], [1.0, 1.4, 2.0, 0.8, 1.8], size=6.0)
D.body("1) Each new category needs a service-level / routing row or deliberately falls to the catch-all – MF_INC_PLANNED is the only one that needed a new row: row 1 of the 5.0.0 determination table (ZINC + MF_INC_PLANNED → SL-STD, above ZINC * → SL-URG). "
       "2) Wave categories make irreversible deactivation real: one new ID per AMI wave, never reused. "
       "3) Keep categories few – each addition is a distinct, frequent reason.", "Impact:")
D.table(["ID", "Use case", "Catalog use"], [
    ["SC10", "Brown water during flushing", "RG_WQL_FLUSH → RG_WQL service level, Water Quality"],
    ["SC11", "Planned outage inquiry", "MF_INC_PLANNED → SL-STD via determination row 1, Field Services Dispatch"],
    ["SC12", "Contractor returns hydrant meter", "ZNSV / MF_NSV_HYDRANT → Engineering / New Service"],
    ["SC13", "Leak recurs after repair", "MF_FLD_REWORK; dispatcher sees prior case at premise"],
], [0.5, 2.4, 4.1], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["CT-8", "Create a case with each new category", "Expected service level and team (MF_INC_PLANNED → SL-STD, not SL-URG)"],
    ["CT-9", "Deactivate an AMI wave category after the wave", "Not selectable on new cases; old cases still show it"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Catalog tree, IDs, number of levels", "BPD-03"],
    ["Category on calls / e-mails or cases only", "BPD-03"],
    ["Owner and change process", "BPD-03"],
    ["Mandatory lowest level (custom logic)", "BPD-03 / build"],
    ["Spanish translations", "BPD-03"],
    ["CRM → SC V2 category mapping owner", "Migration"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0H Worked example – case types", 3)
D.body("A case type (Settings › Cases › Case Types; Solution Guide §19.1) is the process template: status schema, phases and steps, number range, service catalog, main / subcase completion and additional features. The case type says how a case is handled; the category says why (5.0.0G). All settings per type in one table: build sheet 5.0.0Q.")
D.table(["SAP rule", "Consequence"], [
    ["Created by copying an active case type (Sample Case Type)", "Build one template type first (standard Intake and Close), then copy it"],
    ["Code starts with Z, max 4 characters, no special characters", "Current codes fit"],
    ["Business units chosen at creation", "Who can use the type (5.0.0S)"],
    ["Primary catalog only while draft – cannot be changed later; additional catalogs can be assigned to an active type (April 2026, 5.0.0QA)", "Catalogs first (5.0.0G)"],
    ["Case flow = phases with steps: To-Do, Autoflow, Approval, Mashup, Feedback, Input, Assignment", "Step guide below"],
    ["Step preconditions: an unmet mandatory step blocks the phase; an optional step does not", "Mandatory steps for controls (evidence, approval)"],
    ["Optional number range per type", "Decision: one shared range or one per type – recommendation shared (5.0.0R)"],
    ["Relationship settings: completion of main and subcases", "ZINC parent / child; ZHBL → ZADJ subcase"],
    ["Additional features (business document) and feature settings", "Business documents not for go-live (4.8.5)"],
    ["Activate or Close (draft); changes to an active type go into a new version", "Verify how open cases behave on a new version"],
    ["ML case type determination (e-mail → case) needs ≥1,000 cases and ≥500 per type", "Few, well-used types; enable ~6 months after go-live"],
], [3.6, 3.4], size=6.4)
D.body("Separate case type only when the process differs (phases, steps, approval, mashup, form), the status schema differs, the catalog or service-level family differs, or ownership / reporting genuinely differs. A different reason with the same steps is a category.", "When to create a case type:")
D.table(["Step type", "Use", "Example"], [
    ["To-Do", "Instruction / checklist confirmed by the agent", "Verify identity (NT01); check read history"],
    ["Input", "Case fields entered in the flow", "Adjustment amount and reason (ZADJ); move date (ZMOV)"],
    ["Mashup", "External screen in the flow", "S/4 owner allocation (ZMOV); Sentryx usage (ZHBL); backflow EAM (ZBKF)"],
    ["Approval", "Approval process (5.0.0D)", "ZADJ bands; ZCOL hold; ZCMP response"],
    ["Autoflow", "Explicit-trigger rule (5.0.0E)", "Inform customer (ZADJ); letter request"],
    ["Assignment", "Sets field values, e.g. status", "Z3 before approval; Z1 Pending Back Office"],
    ["Feedback", "Survey e-mail with preconditions (5.0.0F)", "Close step on ZBIL, ZMOV, ZFLD if surveys approved"],
], [1.0, 2.6, 3.4], size=6.4)
D.body("Standard phases for every type: Intake (identity, category, contact details) → Investigate → Resolve → Close (ZRES resolution note, customer informed, optional Feedback step).", "Phases:")
D.table(["Type", "Schema / SL", "Investigate / Resolve – main steps", "Special"], [
    ["ZBIL Billing inquiry", "ZA / SL-STD", "Bill check (Financials tab), explain, optional letter request", "Feedback step"],
    ["ZHBL High bill / usage", "ZF / SL-STD", "Sentryx mashup, read history, field order if needed", "Subcase ZADJ"],
    ["ZADJ Adjustment", "ZA / SL-FIN", "Input amount / reason, evidence (ZINV attachment), Assignment Z3, Approval, back office posts in S/4, inform customer", "5.0.1"],
    ["ZPAY Payment / arrangement", "ZA / SL-STD", "Customer Hub arrangement action, confirmation", "Letter OM06"],
    ["ZCOL Collections / disconnection", "ZA / SL-URG or SL-STD", "Input hold reason / end date, Approval (hold), reconnect order", "Validation EX03"],
    ["ZMOV Move exception", "ZA / SL-STD", "Owner-allocation mashup, ownership proof (ZOWN), confirmation", "Letter OM05"],
    ["ZACC Account maintenance", "ZA / SL-STD", "Document check (ZLEG / ZOWN), update in S/4", "Restricted documents (4.7)"],
    ["ZMTR Meter / AMI", "ZF / SL-FLD", "AMI ping, read check, service order", ""],
    ["ZFLD Field service", "ZF / SL-FLD or SL-URG", "Service order (Z2), completion from S/4 (Z5)", "Status via integration or Assignment (verify)"],
    ["ZWQL Water quality", "ZR / SL-URG or SL-REG", "Intake form, sample order, supervisor To-Do, regulatory review (Z6)", "ZREG notes, ZLAB"],
    ["ZBKF Backflow", "ZR / SL-STD or SL-REG", "Form, EAM mashup, test result", ""],
    ["ZNSV New service", "ZF / SL-STD", "Chargeable service order, engineering review", ""],
    ["ZTPJ Third party", "ZR / SL-STD", "Hand-off, Awaiting Third Party (Z7)", ""],
    ["ZCMP Complaint / compliment", "ZR / SL-STD or SL-REG", "Investigation, Approval (response), letter", "Routing to employee"],
    ["ZINC Main break", "ZF / SL-URG", "Parent incident, child cases linked; notification via outage tool / portal", "Subcases complete with parent"],
    ["ZBPM Back-office exception", "ZA / SL-STD", "Created by S/4 event (D4); resolve in S/4", "No customer-contact steps"],
], [1.5, 1.2, 3.0, 1.3], size=6.2)
D.body("ZHBL vs ZBIL – keep separate only if high-bill cases need the field / usage steps, otherwise a ZBIL category (BP_HBL). ZTPJ – could be a category plus status Z7 inside other types. ML – 16 types × 500 cases ≈ 8,000+ categorised cases before case type determination is realistic.", "Review points (BPD-03):")
D.table(["ID", "Use case", "Case type feature"], [
    ["TY01", "Leak adjustment above $1,000", "ZADJ: Input, evidence precondition, Assignment Z3, Approval band 3, autoflow inform"],
    ["TY02", "High bill needs a field check, then a credit", "ZHBL with field order, ZADJ subcase"],
    ["TY03", "Main break with 40 customer calls", "ZINC parent; child cases complete with the parent"],
    ["TY04", "Water-quality illness report", "ZWQL: form, SL-URG, regulatory review phase, ZREG notes"],
    ["TY05", "Medical disconnection hold", "ZCOL: Input hold reason / end date, Approval, validation"],
    ["TY06", "Move-in with ownership proof", "ZMOV: owner-allocation mashup, ZOWN mandatory step precondition"],
    ["TY07", "S/4 billing exception creates a case", "ZBPM from event D4, back-office routing"],
    ["TY08", "E-mail to the billing mailbox becomes ZBIL", "Case type per mailbox; ML later"],
    ["TY09", "Process change after go-live", "New case type version – verify behaviour of open cases"],
    ["TY10", "Satisfaction after a move", "Feedback step at Close in ZMOV"],
], [0.5, 2.4, 4.1], size=6.4)
D.table(["#", "Step", "Note"], [
    ["1", "Prerequisites: status dictionary Z1–Z7, schemas ZA / ZF / ZR, party schema, priorities, number range decision, service catalogs (5.0.0G), approvals (5.0.0D), explicit-trigger autoflows (5.0.0E), mashups, forms, note types (4.4), attachment types (4.7), extension fields (6.1)", ""],
    ["2", "Template type (e.g. ZTPL, draft only): copy Sample; standard phases; Intake and Close steps", "Never used by agents"],
    ["3", "Per type: copy template › code, description › business units › General Settings (status schema, number range, catalog while draft) › Case Flow (phases, steps, preconditions) › Relationship Settings › Features › Activate", ""],
    ["4", "Rules using case types: service level determination, routing, autoflow conditions, feedback, analytics", "5.0.0–5.0.0F, 10.12"],
    ["5", "E-mail channels: case type per mailbox", "4.3"],
    ["6", "TEST / PRD: transport by change project or rebuild from this guide – cases and case types are transportable since May 2026 (utilities code lists and e-mail MTA / channels / templates since February 2026); compare codes, versions, catalog links", "Verify"],
    ["7", "After go-live: case type determination readiness report (~6 months)", "Chapter 10"],
], [0.3, 5.0, 1.7], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["TT-1", "Create a case of each type", "Right status schema, number range, catalog"],
    ["TT-2", "ZADJ without ZINV evidence", "Mandatory step precondition blocks the phase change"],
    ["TT-3", "ZADJ approval path", "Assignment sets Z3; approval result lets the case continue"],
    ["TT-4", "Explicit-trigger autoflow step", "Inform e-mail sent"],
    ["TT-5", "Mashup step", "Opens with the right premise / account"],
    ["TT-6", "Complete a ZINC parent", "Child cases complete"],
    ["TT-7", "Activate a new version", "New cases use it; check open cases"],
    ["TT-8", "E-mail to each mailbox", "Expected case type"],
    ["TT-9", "Service level and team per type and category", "As 5.0.0 / 5.0.0A"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Final list (ZHBL merged into ZBIL? ZTPJ as category?)", "BPD-03"],
    ["Number ranges: shared or per type (5.0.0R)", "BPD-03"],
    ["Mandatory vs optional steps per type", "BPD-03"],
    ["Types with a Feedback step", "BPD-08"],
    ["Subcase completion rules (ZINC, ZHBL → ZADJ)", "BPD-03"],
    ["Version policy: approver and release timing", "BPD-12 / change board"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0I Worked example – forms", 3)
D.body("Forms (Solution Guide §24) add structured data entry to a case: when forms are enabled for a case type, the case shows a Forms tab with the form chosen by form determination. Field-level design: Case Intake Forms Design v1.1 and Case Intake Forms Configuration Guide v1.1 (Functional Specifications).")
D.table(["Feature", "Rule"], [
    ["Versions", "One draft; several active versions but only one active per validity period; activate, copy, new version, delete"],
    ["Designer", "Heading, paragraph, text, text area, dropdown, radio buttons, checkbox group, checkbox, number, date (all / past / future), link, table, buttons"],
    ["Conditions", "Required, read only, hidden, deactivated, multiple selection – default or by rule; read-only condition for the whole form"],
    ["Variants", "Up to 5 per version, selected by assignment rule; only control configuration differs; first matching variant wins"],
    ["Data sources", "Code lists or dynamic lists from an API through Integration Suite"],
    ["Buttons", "Save / Reset / Cancel; custom buttons call an API via Form Integration (outbound configuration); post action sets the form read only on success"],
    ["Auto-fill / pre-fill", "Multiple auto-fill actions, one pre-fill action – restricted availability (ticket CEC-CRM-FORM)"],
    ["Rules", "Validations and determinations in Extensibility Administration › Form Service"],
    ["Other", "Form categories (4 levels); admin access by business unit; Excel upload optional; export / import between tenants as ZIP"],
    ["Personal data", "SAP: forms do not provide the technical capabilities to support personal data – no names, health details, IDs or bank data in form fields"],
    ["Release status", "Forms in cases generally available since December 2025 (no longer beta); auto-fill / pre-fill restricted availability (October 2025); scope and governance in 5.0.0IA"],
], [1.3, 5.7], size=6.4)
D.table(["Form", "Case type", "Purpose"], [
    ["ZNN_FRM_WQ Water Quality Complaint Intake", "ZWQL", "Type, general symptoms, plumbing, LCRR service-line material (pre-fill), sample and root cause in the Water Quality variant"],
    ["ZNN_FRM_ADJ Leak Adjustment Request", "ZADJ", "Leak type, repair date, billed periods (dynamic), consumption (pre-fill), last adjustment date"],
    ["ZNN_FRM_BKF Backflow Test Dispute / Device", "ZBKF", "Device list from EAM, test result, dispute reason"],
    ["ZNN_FRM_INC Main Break / Interruption Report", "ZINC", "Location, severity, nearby open incidents, work-order button"],
    ["ZNN_FRM_MOV Move-In Exception Capture", "ZMOV", "Exception reason; balance / contracts / locks check"],
    ["ZNN_FRM_PAY Payment Arrangement Intake", "ZPAY", "Hardship, plan options, amount due"],
    ["ZNN_FRM_COL Critical-Need / Medical Hold", "ZCOL", "Hold reason and end date; certificate as restricted attachment"],
], [2.4, 0.8, 3.8], size=6.4)
D.body("1) Drop post buttons that duplicate standard actions – ZNN_FRM_MOV_POST (Move wizard), ZNN_FRM_PAY_POST (Customer Hub instalment plan / promise to pay), ZNN_FRM_COL_POST (Locks tab); keep those forms for capture and validation (3 of 15 iFlows fewer). "
       "2) Auto-fill / pre-fill need SAP approval – raise the CEC-CRM-FORM ticket in sprint 1; fallback mashup / Customer Hub. "
       "3) WQ symptoms and COL stay general; medical certificate as a restricted attachment – new type ZMED needed (not yet in 4.7). "
       "4) ZINC work-order button targets Cityworks, which is not in the chapter 7 integration list – confirm target (Cityworks or S/4 via the standard service-order integration). "
       "5) Forms move by ZIP export / import – add to the cut-over checklist.", "Review points:")
D.table(["ID", "Use case", "Feature"], [
    ["FM01", "Brown water call", "Colour required if Discoloured; neighbours = yes → check for a ZINC parent"],
    ["FM02", "Illness concern", "Symptoms required; validation forces priority Immediate; no personal details"],
    ["FM03", "Lead question", "Service-line material pre-filled (LCRR); guidance for Lead / Unknown"],
    ["FM04", "Water Quality adds lab results", "Review variant; results table; root cause before closure"],
    ["FM05", "Leak adjustment request", "Billed periods from S/4; repair date past only; ZPHO evidence"],
    ["FM06", "Repeat leak adjustment", "Auto-fill last adjustment date"],
    ["FM07", "Backflow test dispute", "Device list from EAM; result posted by button"],
    ["FM08", "Main break with 30 callers", "INC form on child cases; nearby incidents listed"],
    ["FM09", "Move-in exception", "Reason and checks; move executed in the Move wizard"],
    ["FM10", "Hardship arrangement", "Hardship and options; plan created with the Customer Hub action"],
    ["FM11", "Medical hold", "Reason and end date; restricted attachment; approval"],
    ["FM12", "Case closed", "Form read only"],
], [0.5, 2.2, 4.3], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Custom code lists (WQ type, leak types, dispute reasons, hold reasons …)", f"{AS} Extensibility › Custom Code Lists"],
    ["2", "Communication system (Integration Suite); one outbound configuration per kept iFlow; activate", f"{AS} Forms › Form Integration"],
    ["3", "Categories: Regulatory (Water Quality, Cross-Connection), Billing (Adjustments), Credit & Collections (Arrangements, Holds), Customer Service (Moves), Field Operations (Incidents)", f"{AS} Forms › Form Categories"],
    ["4", "Per form: business-unit admin access; designer sections, controls, conditions; buttons with API (post only where kept); dynamic sources; download response JSON schema; read-only condition (Completed / Closed); Validate; activate", f"{AS} Forms"],
    ["5", "Variants (e.g. WQ 'Water Quality review' for the Water Quality role)", "Form Designer"],
    ["6", "Auto-fill / pre-fill actions after SAP approval", "Form Designer › More › Auto-Fill Actions"],
    ["7", "Validations / determinations (illness → Immediate; type → category)", f"{AS} Extensibility Administration › Form Service"],
    ["8", "Enable forms on the case types; form determination by case type and category (e.g. Adjustments › Leak → ZNN_FRM_ADJ)", f"{AS} Cases › Case Types / Form Determinations"],
    ["9", "Language adaptation only if Spanish UI; Excel upload off", f"{AS} Extensibility › Language Adaptation"],
    ["10", "TEST / PRD: export active version as ZIP, import in target; re-activate form integrations per tenant", f"{AS} Forms › Export to File / Import from File"],
], [0.3, 4.4, 2.3], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["FT-1", "Open a case of each form's case type / category", "Correct form on the Forms tab"],
    ["FT-2", "Conditional fields (WQ colour, illness)", "Required / hidden as designed"],
    ["FT-3", "Save with a required field empty", "Blocked"],
    ["FT-4", "Dynamic list (billed periods, devices)", "Values from S/4"],
    ["FT-5", "Pre-fill (LCRR material, consumption)", "Filled on open (if feature granted)"],
    ["FT-6", "Post button (backflow result)", "Posted; form read only"],
    ["FT-7", "Water Quality user opens a WQ case", "Review variant"],
    ["FT-8", "Close the case", "Form read only"],
    ["FT-9", "Illness = yes with priority Normal", "Validation message"],
    ["FT-10", "Import form ZIP into TEST", "Form active; integration works"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Final form list and fields", "BPD-02 / 03 / 04 / 07"],
    ["Remove duplicate post buttons (MOV, PAY, COL)", "BPD-02 / 04"],
    ["Auto-fill / pre-fill ticket and fallback", "Project / SAP"],
    ["ZINC work-order target (Cityworks or S/4)", "BPD-05 / integration"],
    ["Attachment type for medical certificates (ZMED)", "BPD-04"],
    ["Form owners (Water Quality, Billing, Collections, CS)", "CS management"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0IA Forms – scope and governance", 3)
D.table(["Item", "Rule (Solution Guide §24; What's New)"], [
    ["Forms in cases", "Generally available since December 2025, all systems"],
    ["Auto-fill / pre-fill", "Restricted availability (October 2025) – ticket CEC-CRM-FORM"],
    ["Excel upload", "Optional per form (Import From Excel on the Forms tab) – off"],
    ["Personal data", "Forms do not support personal data – same rule as Business Documents (4.8.5)"],
    ["Where it shows", "Forms tab on the case, one form per case by form determination (case type + category); not on accounts, service orders or tasks"],
    ["Reporting", "Form fields are not case fields – not in standard analytics or work-list filters (verify); routing, service-level, view or report values must be case fields / categories / extension fields"],
], [1.3, 5.7], size=6.2)
D.body("Forms are the standard way to capture structured, process-specific data on a case at go-live.", "Scope:")
D.table(["Need", "Use", "Not"], [
    ["Structured intake for one case type / category", "Form (5.0.0I)", "Notes"],
    ["Value for routing, service level, work lists or reports", "Case field / category / extension field", "Form only"],
    ["Step-by-step guidance with fields in the flow", "Case-flow Input / To-Do step (5.0.0H)", "Form"],
    ["Free-text structure for agents", "Note template (4.4)", "Form"],
    ["Customer self-service request", "Customer portal form → case by API", "SC V2 form"],
    ["Data from documents", "Attachment (Business Documents later, 4.8.5)", "–"],
    ["Posting the Add-On already does (move, instalment plan, locks)", "Add-On action", "Form post button"],
], [2.6, 2.8, 1.6], size=6.2)
D.table(["Form", "Case type", "Status"], [
    ["ZNN_FRM_WQ, ADJ, BKF, INC, MOV, PAY, COL", "As 5.0.0I", "Designed (v1.1)"],
    ["ZNN_FRM_HBL High-bill investigation checklist (read check, leak questions, usage history)", "ZHBL", "Candidate – BPD-07"],
    ["ZNN_FRM_CLM Damage claim intake (date, location, damage type, crew) – no injury details", "ZCLM / ZCMP", "Candidate – BPD-08"],
    ["ZNN_FRM_NSV New service / meter-set request (size, quantity, plans)", "ZNSV", "Candidate – BPD-05 (or Business Document BD04 later)"],
    ["Service-line material self-report (LCRR) by phone", "ZWQL", "Inside WQ (pre-fill)"],
], [3.6, 1.0, 2.4], size=6.2)
D.body("Naming ZNN_FRM_<area>, versions with validity dates, one draft at a time; no personal data in form fields – identity on the case / BP, certificates as restricted attachments (ZMED); a determination copies form answers needed for routing / reporting to case fields (e.g. illness → priority Immediate); form read only when the case is Completed / Closed; change control BPD owner approval → new version in DEV → ZIP → TEST → PRD (filled forms unchanged); admin access by business unit (CS configuration team); CRM 7.0 survey / fact-sheet data not migrated into forms (ZMIG notes); form data follows case data retention; English only unless the UI language decision changes.", "Rules:")
D.body("1) Check in TEST whether form data is reportable; if not, list the 5–10 answers to report (WQ type, leak type, dispute reason) and copy them to extension fields. "
       "2) One form per case – two needs (e.g. WQ + claim) need separate categories or a combined form. "
       "3) Candidate forms HBL / CLM / NSV need workshop decisions before Design v1.2. "
       "4) Raise CEC-CRM-FORM in sprint 1; pre-fill fallback Customer Hub / mashup. "
       "5) 12 iFlows after dropping duplicate post buttons; re-activate each form integration per tenant after import. "
       "6) Where a case type uses Input steps (5.0.0H), keep them to case fields and leave intake detail in the form.", "Review points:")
D.table(["ID", "Use case (FM01–FM12 in 5.0.0I)", "Handling"], [
    ["FM13", "Report of leak adjustments by leak type", "Determination copies leak type to an extension field"],
    ["FM14", "Agent wants to record a medical condition", "Not allowed – general critical need; ZMED restricted attachment"],
    ["FM15", "High-bill call", "ZHBL checklist form (if approved)"],
    ["FM16", "Damage claim after a main break", "ZCLM form (if approved); no injury details"],
    ["FM17", "New leak type mid-year", "New version with validity date; old cases keep old data"],
    ["FM18", "Request submitted in the customer portal", "Portal form → case by API; SC V2 form only if needed"],
    ["FM19", "Case needs a form and a flow step", "Input step for case fields; detail in the form"],
    ["FM20", "Migrated CRM case", "No form; ZMIG notes"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["11", "Final catalogue incl. HBL / CLM / NSV", "BPD-05 / 07 / 08"],
    ["12", "Extension fields + determinations for reported / routed form answers", f"{AS} Extensibility; Form Service"],
    ["13", "Business-unit admin access on every form", f"{AS} Forms › Business Units"],
    ["14", "Excel upload off on all forms", "Form settings"],
    ["15", "Change procedure: version with validity date, ZIP export / import, re-activate integrations", "Cutover checklist"],
    ["16", "Confirm forms follow case data retention", "Data retention (2026)"],
    ["17", "Training: form vs notes vs case fields; no personal data", "Training"],
    ["18", "Update Case Intake Forms Design to v1.2", "Functional Specifications"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["FT-11", "Report on leak type", "Value in extension field via determination"],
    ["FT-12", "Form answer in work-list filters / analytics", "Not available (gap confirmed) or available (adjust design)"],
    ["FT-13", "New version with future validity date", "Old version used until that date"],
    ["FT-14", "Admin outside the CS configuration unit opens Forms", "Form not visible"],
    ["FT-15", "Excel upload", "Not offered"],
    ["FT-16", "Case with no form determination match", "No form content"],
    ["FT-17", "Case data-retention run (TEST)", "Form data deleted with the case"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Final form catalogue (incl. HBL / CLM / NSV)", "BPD-05 / 07 / 08"],
    ["Form answers copied to case fields for reporting", "BPD-03 / CS management"],
    ["Form change control and owners", "CS management"],
    ["Excel upload off", "Build team"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0J Worked example – business alerts", 3)
D.body("Business Alerts (Solution Guide §35) are banners in the Alerts section of the Agent Desktop Overview tab, grouped by priority or as a flat list. They describe the customer in front of the agent – not user notifications (4.13). Placement, catalogue and governance in 5.0.0JA.")
D.table(["Type", "Source", "Entities", "How it works"], [
    ["External alerts", "External system via communication system / configuration; UI calls the API each time the component loads (live)", "Account, Contract Account, Premise, Contact, Individual Customer (Agent Desktop only)", "Request: user ID, login language, context entity, UUID, display ID. Response list: signalType, object, message, groupText, icon, color (red / yellow / green → error / warning / info), optional navigation URL"],
    ["Internal alerts", "Rules on SC V2 data", "Contact, Individual Customer, Account only", "Alert groups (code, description, colour band); alert types (name, group, entity, lifecycle Event, message, rule with Match Any / Match All / Count, roles, active)"],
], [1.0, 2.0, 1.6, 2.4], size=6.2)
D.body("Test evaluation criteria (saved filter) mandatory – fewer than 100 records in a test tenant; in production, rule changes apply after the weekend run; admin needs alertsService with apps businessAlertsAdmin and businessAlertsTypeAdmin. Utilities add-on: S/4 alerts via ISU_C4C_V2_ALERTS_GET (Note 3618340), CPI 'Get Alerts' iFlow and communication configuration 'Integrate Customer Insights with Alerts'; alerts also shown in the move-in / move-out / transfer wizards.", "SAP rules:")
D.body("External alerts from S/4 (G12) for everything S/4 owns (billing, collections, premise, device); internal alerts only on SC V2 data.", "Scope:")
D.table(["Alert", "Type", "Source / rule", "Colour", "Seen by"], [
    ["Critical-need / medical certificate on file", "External", "S/4 premise or BP critical-need flag", "Red", "All CSR roles"],
    ["Disconnection pending / disconnected", "External", "S/4 disconnection document status", "Red", "CSR, Collections"],
    ["Bankruptcy", "External", "S/4 BP / contract account lock", "Red", "CSR, Collections, Billing"],
    ["Broken promise to pay / active arrangement", "External", "S/4 FI-CA", "Yellow", "CSR, Collections"],
    ["Returned payment (NSF) / cash only", "External", "S/4 FI-CA payment lock / returns", "Yellow", "CSR, Collections"],
    ["Deposit required / outstanding", "External", "S/4 security deposit", "Yellow", "CSR"],
    ["Estimated reads ≥3 / meter access issue", "External", "S/4 meter reading history", "Yellow", "CSR, Metering"],
    ["Lead / galvanised service line (LCRR)", "External", "S/4 LCRR inventory on the premise", "Yellow", "CSR, Water Quality"],
    ["Backflow test overdue", "External", "S/4 EAM", "Yellow", "CSR, Cross-Connection"],
    ["Open main break in the area", "External", "ZINC near premise, if feasible", "Yellow", "CSR"],
    ["Planned work in area (flushing / planned outage)", "External", "S/4 EAM / outage tool by premise zone and date (5.0.0AG)", "Yellow", "CSR"],
    ["Open regulatory complaint (ZCMP / ZWQL)", "Internal", "Open case of that type (verify rule reaches cases)", "Red", "CSR, supervisors"],
    ["Repeat contact (≥3 cases in 30 days)", "Internal", "Count on cases (verify)", "Yellow", "CSR, supervisors"],
    ["Invalid e-mail address", "Internal", "Bounce / missing e-mail", "Green", "CSR"],
    ["Key account / commercial", "Internal", "Account classification", "Green", "CSR"],
    ["Authorised party / landlord on file", "Internal", "BP relationship exists", "Green", "CSR"],
], [2.0, 0.7, 2.2, 0.6, 1.5], size=6.2)
D.body("1) Internal rules only see Contact / Individual Customer / Account data – verify that Count reaches cases; else move case-based alerts into the G12 external API. "
       "2) External alerts are a live call on every panel load – keep S/4 logic light, cache in Integration Suite if needed, load-test. "
       "3) No sensitive detail in messages ('Critical-need customer – see premise'). "
       "4) Keep to 8–12 alerts. "
       "5) Critical-need also drives survey (5.0.0F) and disconnection (S/4) exclusions.", "Review points:")
D.table(["ID", "Use case", "Alert"], [
    ["BA01", "Call from a customer with a medical certificate", "Red critical-need before any collections talk"],
    ["BA02", "Call about a disconnection notice", "Red disconnection pending with link"],
    ["BA03", "New arrangement after a broken one", "Yellow broken promise to pay"],
    ["BA04", "Cheque offered", "Yellow cash only"],
    ["BA05", "Move-in at a lead service line premise", "LCRR alert in the move wizard"],
    ["BA06", "High bill after estimated reads", "Yellow estimated reads"],
    ["BA07", "Commercial customer, backflow overdue", "Yellow backflow overdue"],
    ["BA08", "Caller with open water-quality complaint", "Red open regulatory complaint with link"],
    ["BA09", "Fourth call in a month", "Yellow repeat contact"],
    ["BA10", "E-mail bounced", "Green invalid e-mail"],
    ["BA11", "Property manager calls", "Green authorised party"],
    ["BA12", "Bankruptcy filed", "Red bankruptcy – no collection activity"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["E1", "Copy / adjust FM from ISU_C4C_V2_ALERTS_GET (Note 3618340) with the client's alert logic; message, group, colour, URL; language from request", "S/4"],
    ["E2", "Deploy 'Get Alerts' iFlow (utilities package) or custom iFlow in the extensions package; map request / response", "Integration Suite"],
    ["E3", "Copy 'Integrate Customer Insights with Alerts'; API path = iFlow endpoint; activate; check response", f"{AS} Integration › Communication Configurations"],
    ["E4", "Unhide Alerts section (Agent Desktop overview, utilities objects); Move Processes › General › Alerts = On", f"Adaptation; {AS} Utilities"],
    ["E5", "Load test: panel load with alerts < 2 s", "Test"],
    ["I1", "Admin role: alertsService + businessAlertsAdmin + businessAlertsTypeAdmin", f"{AS} Users and Control"],
    ["I2", "Alert groups HIGH (red), MEDIUM (yellow), INFO (green)", f"{AS} Business Alerts › Alert Groups"],
    ["I3", "Alert types: name, group, entity, lifecycle Event, message, rule (Match Any / All / Count), test criteria (<100 records in TEST), roles, active", f"{AS} Business Alerts › Alert Types"],
    ["I4", "Saved filters for test criteria per entity", "Entity work lists"],
    ["I5", "PRD: plan rule changes around the weekend run", "Change process"],
    ["G1", "Final list and wording in BPD-03 workshop 5 (G12); owner per alert; review after hypercare", "Governance"],
], [0.4, 4.4, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["BT-1", "Customer with critical-need flag in S/4", "Red alert on overview"],
    ["BT-2", "Remove flag in S/4, reload", "Alert gone (live call)"],
    ["BT-3", "Pending disconnection", "Red alert with working link"],
    ["BT-4", "Move-in at LCRR premise", "Alert in move wizard"],
    ["BT-5", "Internal 'Authorised party' with relationship", "Green alert"],
    ["BT-6", "User without the alert role", "Internal alert not shown"],
    ["BT-7", "Deactivate an alert type", "No longer shown"],
    ["BT-8", "20 parallel Agent Desktop loads", "Alerts within target time; no iFlow errors"],
    ["BT-9", "Spanish login (if used)", "Message in Spanish when S/4 returns it"],
    ["BT-10", "Case-based internal rule (open ZCMP)", "Works, or logic moved to G12"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Final alert list, wording, colours", "BPD-03 workshop 5 (G12)"],
    ["Case-based alerts internal or external", "BPD-03 / integration"],
    ["Roles per alert", "BPD-03"],
    ["Wording of sensitive alerts", "BPD-03 / Privacy"],
    ["Performance target and caching", "Integration"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0JA Business alerts – placement, catalogue and governance", 3)
D.table(["Item", "Rule (Solution Guide §35; What's New 2025)"], [
    ["Where alerts show", "Agent Desktop Overview › Alerts (grouped by priority or flat list; Show More); external alerts also in the premise and contract account left panels (July 2025) and in move-in / move-out / transfer, expanded or collapsed by default (June 2025); changes refreshed across customer views (September 2025)"],
    ["External alert entities", "Account, Contract Account, Premise, Contact, Individual Customer – Agent Desktop only; not on case or service-order pages"],
    ["Internal alert rules", "Array functions Match Any / Match All / Count generally available (October 2025)"],
    ["Internal alert evaluation", "On events; Test Evaluation Criteria limits updated records (<100 in TEST); in production rule changes apply after the weekend run – migrated records show internal alerts only after an event or the weekend run"],
], [1.4, 5.6], size=6.2)
D.body("In scope – external S/4 alerts (G12) are the main source; a few internal alerts on SC V2 data.", "Scope:")
D.table(["Signal", "Tool", "Audience"], [
    ["Fact about the customer / premise / account to know while talking", "Business alert (5.0.0J)", "Agent – Agent Desktop, move wizard, premise / contract account"],
    ["Something a user must act on (escalation, approval, assignment)", "Notification (4.13) / autoflow Send Info Notification (5.0.0E)", "Named users / roles"],
    ["Case service-level breach risk", "Service-level milestone alerts (5.0.0L)", "Owner / supervisor"],
    ["Summary of open work on the account", "Customer Insights highlight (4.8.4)", "Account page"],
    ["Message to the customer", "Autoflow e-mail / letter (4.3, 4.5)", "Customer"],
    ["Operational broadcast (main break, boil water)", "Planned-work / ZINC alert + Library article + outage tool", "Agents and public"],
], [2.6, 2.6, 1.8], size=6.2)
D.table(["Catalogue field", "Content (handover to the S/4 build, G12)"], [
    ["Alert ID", "A01… – stable code used in the function module"],
    ["Message", "≤80 characters, plain, no sensitive detail, ends with where to look ('– see premise')"],
    ["Group / colour", "HIGH red / MEDIUM yellow / INFO green"],
    ["Entities", "BP, contract account, premise (one alert may show on several)"],
    ["Source and logic", "S/4 table / status and exact condition"],
    ["Navigation URL", "Add-On tab, case, S/4 UI or none"],
    ["Roles", "Internal alerts: roles; external: logic in the function module"],
    ["Owner", "Business owner approving the wording and keeping it valid"],
    ["Agent action", "What the agent must do or say"],
], [1.4, 5.6], size=6.2)
D.body("Filled-in catalogue for go-live (proposal) – 12 alerts within the 8–12 limit. Sources are the proposed S/4 logic for the G12 function module; the S/4 IS-U / FI-CA team confirms fields and conditions. Messages ≤80 characters, no sensitive detail.", "Alert catalogue A01–A12:")
D.table(["ID", "Message (≤80 characters)", "Colour", "Type / entities", "Source and logic (proposal – confirm with S/4 team)", "Link"], [
    ["A01", "Critical-need customer – no collection pressure – see premise", "Red", "External; BP, premise, contract account", "Critical-need / medical certificate indicator on BP or premise, valid today (confirm field)", "Premise (Add-On)"],
    ["A02", "Disconnection pending – notice issued – see contract account", "Red", "External; contract account, premise", "Open disconnection document (EDISCDOC) not completed; text 'Disconnected' if status completed and not reconnected", "Contract account"],
    ["A03", "Bankruptcy – no collection activity – refer to Credit & Collections", "Red", "External; BP, contract account", "FI-CA lock with bankruptcy / insolvency lock reason (DFKKLOCKS), valid today", "None"],
    ["A04", "Payment arrangement active – see contract account", "Yellow", "External; contract account", "Open promise to pay (DFKKPP) or installment plan; text 'Broken arrangement' if the last one was broken within 12 months", "Contract account"],
    ["A05", "Cash / certified funds only – no cheques or bank debit", "Yellow", "External; BP, contract account", "Payment method lock after returned payments (DFKKLOCKS incoming-payment lock, returns history)", "None"],
    ["A06", "Estimated reads 3+ cycles – check meter access – see premise", "Yellow", "External; premise, contract account", "Last 3 billing-relevant meter reading results (EABL) estimated", "Premise (Add-On)"],
    ["A07", "Lead or galvanised service line on record – see premise", "Yellow", "External; premise", "LCRR service-line inventory material on the premise / connection object (confirm attribute)", "Premise (Add-On)"],
    ["A08", "Backflow test overdue – refer to Cross-Connection", "Yellow", "External; premise, BP", "Backflow device maintenance plan / test order past due date (S/4 EAM)", "None"],
    ["A09", "Open regulatory complaint – supervisor aware – see cases", "Red", "Internal (fallback: external via G12); account / individual customer", "Open ZCMP or ZWQL case (verify the internal rule reaches cases, 5.0.0J review point 1)", "Case list"],
    ["A10", "Repeat contact – 3+ cases in 30 days – offer supervisor callback", "Yellow", "Internal (fallback external); account / individual customer", "Count of cases created in the last 30 days ≥ 3 (verify)", "Case list"],
    ["A11", "E-mail address invalid or missing – confirm and update", "Green", "Internal; contact, individual customer, account", "E-mail empty or flagged invalid after bounce", "None"],
    ["A12", "Authorised party on file – check before sharing account details", "Green", "Internal; individual customer, account", "BP relationship 'authorised party' / landlord exists (5.0.0O)", "Relationships"],
], [0.35, 1.85, 0.45, 1.15, 2.2, 0.8], size=5.6)
D.table(["ID", "Seen by (roles)", "Owner", "Agent action", "Priority link (5.0.0PA)"], [
    ["A01", "All CSR, Collections, Billing", "CS manager", "No collection pressure; refer critical-need process; on collection / disconnection cases set Urgent", "Agent sets Urgent"],
    ["A02", "CSR, Collections", "Credit & Collections manager", "Check payment / arrangement; ZPAY or ZCOL", "Urgent (ZPAY form rule)"],
    ["A03", "CSR, Collections, Billing", "Credit & Collections manager", "No payment demands; hand off to Credit & Collections", "–"],
    ["A04", "CSR, Collections", "Credit & Collections manager", "Confirm instalment due; broken → arrangement rules", "–"],
    ["A05", "CSR, Collections", "Credit & Collections manager", "Offer card / cash channels only", "–"],
    ["A06", "CSR, Metering", "Metering manager", "Ask for meter access; ZMTR if needed", "–"],
    ["A07", "CSR, Water Quality", "Water Quality manager", "Give LCRR information; ZWQL if concern", "–"],
    ["A08", "CSR, Cross-Connection", "Cross-Connection manager", "Remind of test; ZBKF if questions", "–"],
    ["A09", "CSR, supervisors", "CS manager", "Acknowledge; add interaction to open case", "Existing case priority"],
    ["A10", "CSR, supervisors", "CS manager", "Offer supervisor callback; consider ZCMP", "–"],
    ["A11", "CSR", "CS manager", "Confirm and update e-mail", "–"],
    ["A12", "CSR", "CS manager", "Verify caller identity against authorised party", "–"],
], [0.35, 1.5, 1.4, 2.65, 1.1], size=5.8)
D.body("Not in the go-live 12: deposit required / outstanding, key account / commercial, open main break in the area, planned work in the area. Planned work (5.0.0AG) replaces A10 or A12 if the outage feed is live at go-live; main breaks are communicated by Library article and ZINC broadcast. Changes to the catalogue go through the quarterly review (G3).", "Deferred:")
D.body("8–12 alerts at most; red only when the agent must change what they do (critical need, disconnection, bankruptcy, regulatory complaint); neutral wording, no medical / legal detail or account numbers; colour never the only signal (group text carries meaning); one owner per alert, reviewed after hypercare and then quarterly; move wizard alerts expanded by default; premise / contract account panels use the same function module as the overview; plan a weekend run (or mass update event) before go-live so migrated customers show internal alerts on day 1.", "Rules:")
D.body("1) Cutover timing for internal alerts – add to the cutover checklist. "
       "2) The external call now runs on overview, premise panel, contract account panel and move wizard – load-test all four (BT-8), consider caching in Integration Suite. "
       "3) Alerts do not show on the case detail page – back office uses the Customer Hub, or a critical-need case field (decision). "
       "4) If typical TEST customers show more than 3 alerts, cut or demote. "
       "5) Spanish messages only if S/4 texts are maintained.", "Review points:")
D.table(["ID", "Use case (BA01–BA12 in 5.0.0J)", "Handling"], [
    ["BA13", "Agent opens a premise from search", "Alerts in the premise left panel"],
    ["BA14", "Agent opens a contract account", "Alerts in the contract account left panel"],
    ["BA15", "Move-in for a critical-need customer", "Alert expanded in the move wizard"],
    ["BA16", "Back office works a case from the work list", "No alert on the case page; Customer Hub (or critical-need case field if decided)"],
    ["BA17", "Agent needs to escalate", "Notification / autoflow, not an alert"],
    ["BA18", "Migrated customer on day 1 with internal alert condition", "Shown after the pre-go-live weekend run"],
    ["BA19", "S/4 removes the disconnection lock during the call", "Alert refreshed on reload / across views"],
    ["BA20", "Customer with 5 alerts", "Grouped by priority; red first; Show More"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["G2", "Alert catalogue approved per alert; owner signs off wording", "BPD-03 workshop 5 (G12)"],
    ["E6", "Unhide external alerts in premise and contract account left panels", "Adaptation"],
    ["E7", "Move processes: alerts expanded by default", f"{AS} Utilities › Move Processes"],
    ["E8", "Load test overview, premise panel, contract account panel and move wizard", "Test"],
    ["I6", "Cutover: weekend run (or mass event) after migration load, before go-live; check counts", "Cutover plan"],
    ["G3", "Review after hypercare, then quarterly (usage, fatigue, wording)", "Governance"],
    ["G4", "Decision: critical-need case field for back office (BA16)", "BPD-03"],
], [0.4, 4.4, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["BT-11", "Premise with a critical-need customer", "Red alert in the premise left panel"],
    ["BT-12", "Open the contract account", "Same alert in the left panel"],
    ["BT-13", "Start move-in", "Alerts expanded by default"],
    ["BT-14", "Customer with 5+ alerts", "Grouped, red first, Show More"],
    ["BT-15", "Migrated customer after the weekend run", "Internal alert shown"],
    ["BT-16", "Open a case detail page", "No alert (expected); critical-need field if decided"],
    ["BT-17", "Wording check", "No sensitive detail; ≤80 characters"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Alert catalogue and owners", "BPD-03 workshop 5 (G12)"],
    ["Move wizard default expanded", "BPD-02"],
    ["Critical-need visibility on cases for back office", "BPD-03 / Privacy"],
    ["Cutover weekend-run timing", "Cutover plan"],
    ["Review cadence after hypercare", "CS management"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0K Worked example – calendars", 3)
D.body("Calendar covers (1) working-day and holiday calendars behind service-level due dates, employee working hours and the move date picker, and (2) the Calendar work centre for users' activities. Cross-system alignment, closures and personal calendar in 5.0.0KA.")
D.table(["Setting", "What it does", "Rule / SG"], [
    ["Working Day Calendars", "Working weekdays per pattern; reference to a holiday calendar", "§8.3.3"],
    ["Holiday Calendars / Holidays", "Holiday dates per region / organisation", "Role: holidayCalendarService + app"],
    ["Service level › Working Day Calendar, Time Zone, Working Configuration", "Due dates per milestone (initial review, response, resolution, completion)", "Hours = operating hours only; days = working days, ignoring daily ranges; no operating hours = 24×7; deliberate 24×7 = 7 days 12 AM–12 AM"],
    ["Employee › Working Hours", "Time zone, working-day calendar, weekly hours", "§8.3.3"],
    ["Move wizard", "Shows working days and holidays when picking move dates", "§30.5.8"],
    ["Calendar › General / Card Colors", "Default view, activity types, colours", "Workbook S228–S229"],
    ["Global Calendar", "Appointments / visits per org unit (calendarService)", "Sales-oriented"],
], [2.0, 2.6, 2.4], size=6.2)
D.body("Mon–Fri 08:00–18:00, case Wednesday 15:00: 2 days → Friday 15:00; 48 hours → next Wednesday 13:00.", "SAP example:")
D.body("In scope: working-day calendars, holiday calendar, employee working hours, calendars on each service level. Light use: Calendar work centre for tasks / callbacks. Not used: Global Calendar; Groupware / Outlook calendar sync.", "Scope:")
D.table(["Calendar (proposal – confirm hours)", "Working days / hours", "Used by"], [
    ["ZCC_STD Contact Centre", "Mon–Fri, contact-centre hours (e.g. 08:00–17:00 ET)", "SL-STD, SL-FIN; CSR employees"],
    ["ZBO_STD Back Office", "Mon–Fri, office hours", "SL-FLD back-office part; Billing, Collections, Metering employees"],
    ["ZREG Regulatory", "Business days or calendar days as the regulation defines", "SL-REG (ZWQL, ZCMP regulatory)"],
    ["Z24X7 Emergency", "7 days, 00:00–24:00", "SL-URG (main break, no water, illness concern)"],
    ["Holiday calendar ZCITY", "City-observed holidays (City HR list) with observed dates for weekend holidays", "ZCC_STD, ZBO_STD (ZREG if business days)"],
], [2.0, 2.6, 2.4], size=6.4)
D.body("1) Regulatory deadlines: calendar or business days decides ZREG vs 24×7 with day durations. "
       "2) 'Within 1 business day' → use days (skips weekends / holidays); hours only for short in-day targets (e.g. 4 h initial review). "
       "3) Move date calendar should match the S/4 factory calendar – answered by the September 2025 feature (working-day calendar in move processes, 5.0.0KA). "
       "4) Load next year's holidays before end of Q3 – owner and reminder. "
       "5) Employee time zone ET; check remote staff.", "Review points:")
D.table(["ID", "Use case", "Calendar behaviour"], [
    ["CA01", "Billing case Friday 16:00, 2-day resolution", "Due Tuesday 16:00"],
    ["CA02", "Case the day before Thanksgiving", "Holiday(s) skipped"],
    ["CA03", "Main break Saturday 02:00", "Z24X7 – weekend counts"],
    ["CA04", "4-hour initial review, case at 16:00", "Rolls into next working morning"],
    ["CA05", "Water-quality regulatory deadline in calendar days", "SL-REG with 24×7 or ZREG per regulation"],
    ["CA06", "Move-in requested on a holiday", "Shown as holiday in the date picker"],
    ["CA07", "Agent's callbacks for tomorrow", "Calendar work centre / task list"],
    ["CA08", "New year", "Next year's holidays loaded by Q3"],
    ["CA09", "SLA warning 2 h before due", "Uses the calculated due date (4.13)"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Admin: workingDayCalendarService, holidayCalendarService + apps; Global Calendar not assigned", f"{AS} Users and Control"],
    ["2", "ZCITY holiday calendar; holidays with date, description, observed date – current and next year", f"{AS} Calendar › Holiday Calendars / Holidays"],
    ["3", "ZCC_STD, ZBO_STD, ZREG (if business days), Z24X7 – weekdays and ZCITY (not Z24X7)", f"{AS} Calendar › Working Day Calendars"],
    ["4", "Per service level: calendar, time zone America/New_York, working configuration; SL-URG Z24X7; milestones in days or hours; activate", f"{AS} Cases › Service Levels (5.0.0)"],
    ["5", "Employees: time zone ET, calendar ZCC_STD / ZBO_STD, weekly hours (bulk via Data Import)", f"{AS} Company › Employees › Working Hours"],
    ["6", "Move date calendar = S/4 factory calendar (verify setting)", f"{AS} Utilities › Move Processes"],
    ["7", "Default view; colours for tasks, phone calls, appointments (optional)", f"{AS} Calendar › General / Card Colors"],
    ["8", "Yearly holiday load (owner CS operations), check against S/4 factory calendar", "Run book"],
], [0.3, 4.4, 2.3], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["CLT-1", "SL-STD case Friday 16:00, 2 days", "Due Tuesday 16:00"],
    ["CLT-2", "Case before a City holiday", "Holiday skipped"],
    ["CLT-3", "SL-URG case Saturday night", "24×7 clock"],
    ["CLT-4", "4 h initial review at 16:00", "Next working morning"],
    ["CLT-5", "Service level without operating hours (negative)", "24×7 assumed – documented"],
    ["CLT-6", "Move-in on a holiday", "Shown as holiday"],
    ["CLT-7", "Employee without calendar", "Flagged in user-load checklist"],
    ["CLT-8", "Next year's holidays", "Correct due dates in January"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Contact-centre and back-office hours", "BPD-03"],
    ["City holiday list and observed-date rules", "City HR"],
    ["Regulatory deadlines: calendar or business days", "BPD-07 / Water Quality"],
    ["Milestones in hours or days per service level", "BPD-03"],
    ["Move date calendar = S/4 factory calendar", "BPD-02"],
    ["Owner of the yearly holiday load", "CS operations"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0KA Calendars – cross-system alignment, closures and personal calendar", 3)
D.table(["Item", "Rule (Solution Guide §8.3.3, §41.6.8, §45; What's New)"], [
    ["Move processes", "Working Day Calendar supported in utilities move processes (September 2025) – assign it in Move Processes and keep it identical to the S/4 factory calendar"],
    ["Employee working hours (Data Import)", "Employee Working Hours (type, valid from / to, time zone, working-day calendar) + Operating Periods (weekday, start, end)"],
    ["Groupware (Outlook / Gmail)", "groupwareSsiService with apps groupwareSsi / groupwareSsiAdmin; not part of the default SKU fetch – separate licence"],
    ["Microsoft Teams", "Appointments can create Teams meetings; needs Entra application permissions incl. Calendars.ReadWrite on all mailboxes"],
    ["Time zone", "America/New_York everywhere (daylight saving), never a fixed UTC offset"],
], [1.6, 5.4], size=6.2)
D.table(["System", "Calendar used for", "Owner of yearly load"], [
    ["SC V2", "Service-level due dates, employee working hours, move date picker", "CS operations (5.0.0K step 8)"],
    ["S/4", "Factory calendar: billing, dunning, disconnection days, move date validation, payment due dates, correspondence", "S/4 basis / FI-CA"],
    ["Zoom Contact Center / IVR", "Open / closed / holiday routing and messages, callback windows", "Contact centre / Zoom admin"],
    ["Clevest", "Crew shifts, appointment slots, on-call", "Field Operations"],
    ["Customer portal", "Move date picker, office-hours text, chat availability", "Portal team"],
], [1.6, 3.6, 1.8], size=6.2)
D.body("City HR publishes the holiday list (observed dates for weekend holidays) by end of Q3; all five owners load it; CS operations samples dates in each system; the SC V2 move calendar and the S/4 factory calendar must match.", "Rule:")
D.body("Zoom emergency-closed message and routing the same day; do not edit the SC V2 holiday calendar on the day – recalculation of existing due dates is unverified and changes hit every service level; supervisors manage affected cases and the day is marked as a service-level reporting exception; Clevest and S/4 follow their own emergency procedures; if closures are frequent, test a retroactive holiday in TEST.", "Unplanned closures:")
D.body("Calendar work centre in light use (tasks / callbacks, office-meeting appointments 5.0.0AK, phone calls; default Week view; colours per activity type); Groupware / Outlook sync not at go-live (separate licence, open item); Teams meetings not in scope (tenant-wide mailbox permissions, City IT security review); Global Calendar not used.", "Personal calendar:")
D.body("Loaded with users via Data Import (America/New_York, ZCC_STD or ZBO_STD, weekly hours); keeps employee data complete – routing does not depend on it, agent availability comes from Zoom presence; leavers / role changes end-dated (5.0.0X).", "Employee working hours:")
D.body("1) Confirm the move calendar field and that it matches the S/4 factory calendar (CLT-9). "
       "2) Effect of a retroactive holiday on open cases unknown – test once (CLT-11). "
       "3) Zoom holiday schedule is not connected to SC V2 – a missed load makes IVR and due dates disagree. "
       "4) Test a case across the March / November daylight-saving change (CLT-12). "
       "5) Saturday / extended hours need a Saturday range in ZCC_STD or a separate calendar (BPD-03). "
       "6) ZREG vs 24×7 still open (5.0.0K review point 1).", "Review points:")
D.table(["ID", "Use case (CA01–CA09 in 5.0.0K)", "Handling"], [
    ["CA10", "Move-out requested the day after Thanksgiving", "Non-working day in the move date picker (SC V2 = S/4)"],
    ["CA11", "Snow day closure", "Zoom emergency message; SC V2 calendar unchanged; supervisors manage due cases; report exception"],
    ["CA12", "Holiday missing in Zoom but in SC V2", "Found by the yearly cross-system check"],
    ["CA13", "Agent views tomorrow's callbacks and an office meeting", "Calendar work centre, Week view"],
    ["CA14", "Manager wants Outlook invites", "Not at go-live (Groupware licence, open item)"],
    ["CA15", "50 new agents loaded", "Employee working hours via Data Import"],
    ["CA16", "Case Saturday before the March clock change, 2-day target", "Due date correct in Eastern time"],
    ["CA17", "Contact centre opens Saturday mornings (if decided)", "ZCC_STD with Saturday range"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["9", "Move Processes › Working Day Calendar = calendar matching the S/4 factory calendar", f"{AS} Utilities › Move Processes"],
    ["10", "Cross-system holiday checklist (SC V2, S/4, Zoom, Clevest, portal) – owners, end of Q3, sample check", "Run book"],
    ["11", "Employee Working Hours + Operating Periods in the user Data Import templates", "Data Import"],
    ["12", "Calendar › General: default Week view; card colours", f"{AS} Calendar"],
    ["13", "Groupware and Global Calendar services not assigned; Teams integration not configured", f"{AS} Users and Control"],
    ["14", "Unplanned-closure procedure (Zoom message, case handling, report exception)", "Run book"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["CLT-9", "Move-in date picker on an S/4 factory-calendar holiday", "Non-working; S/4 accepts the dates offered"],
    ["CLT-10", "Employee working hours via Data Import", "Calendar and time zone on the employee"],
    ["CLT-11", "(TEST) add a holiday after cases exist", "Record whether open due dates change"],
    ["CLT-12", "Case across the daylight-saving change", "Due date correct in Eastern time"],
    ["CLT-13", "Calendar work centre for an agent", "Tasks, appointments, calls with colours"],
    ["CLT-14", "Zoom holiday schedule vs SC V2 holiday list", "Same dates"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Move calendar = S/4 factory calendar", "BPD-02"],
    ["Cross-system holiday owners and deadline", "CS operations"],
    ["Unplanned-closure procedure", "CS management"],
    ["Outlook / Groupware sync (open item, licence)", "City IT / CS management"],
    ["Saturday / extended hours", "BPD-03"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0L Worked example – service levels full design (milestones, variants, status behaviour, alerts)", 3)
D.body("Extends 5.0.0 with all four milestones, priority variants, the status behaviour for customer wait time and the alert / reporting chain (Solution Guide §19.1.6–19.1.7, §44.5). Scope frame, regulatory register, KPIs and governance in 5.0.0LA.")
D.table(["Element", "Rule"], [
    ["Milestones", "Due Date for Initial Review, Response, Resolution, Completion – each optional"],
    ["Duration", "Hours = operating hours only; days = working days, ignoring daily time ranges"],
    ["Calendar", "Working Day Calendar, Time Zone, Working Configuration (5.0.0K); none = 24×7"],
    ["Variants", "No attribute-specific durations – one service level per variant (e.g. priority)"],
    ["Determination", "≤15 columns incl. result; row = AND; top to bottom, first match wins; activate; Excel export / import"],
    ["When it runs", "Case create and edit; due dates recalculated when case type, category or priority changes"],
    ["Status link", "Lifecycle status of each status code drives SLA calculation; assignment status (Processor / Requestor) used for case duration"],
    ["Pause on Customer Action", "Not documented whether the clock stops in Requestor Action statuses (Customer Action, Z7) – verify in TEST"],
    ["Reporting", "SLA Compliance Metrics (Due On vs actual); Case Escalation Metrics (Escalation Status)"],
    ["Alerts", "No built-in SLA alert – scheduled autoflows on due-date fields (4.13 / 5.0.0E)"],
], [1.6, 5.4], size=6.4)
D.body("Proposals – confirmed in BPD-03 (03.10); regulatory deadlines by Water Quality / Compliance:", "Service levels:")
D.table(["Service level", "Calendar", "Initial Review", "Response", "Resolution", "Completion", "Case types"], [
    ["SL-STD", "ZCC_STD", "4 h", "1 day", "5 days", "10 days", "ZBIL, ZPAY, ZMOV, ZACC, ZHBL, ZTPJ, ZBPM, ZCOL normal"],
    ["SL-STD-H", "ZCC_STD", "2 h", "4 h", "2 days", "5 days", "Same, priority Urgent"],
    ["SL-FIN", "ZBO_STD", "4 h", "1 day", "10 days (approval incl.)", "15 days", "ZADJ"],
    ["SL-FLD", "ZBO_STD", "4 h", "1 day", "Per field order type (e.g. 5 days)", "10 days", "ZFLD, ZMTR, ZNSV"],
    ["SL-URG", "Z24X7", "30 min", "2 h", "24 h", "3 days", "ZINC, ZWQL health, ZCOL reconnect Immediate, no water"],
    ["SL-REG", "ZREG or 24×7 (5.0.0K)", "4 h", "1 day", "Per regulation", "= regulatory deadline", "ZWQL other, ZCMP formal, ZBKF"],
], [0.8, 0.9, 0.7, 0.6, 1.1, 1.0, 1.9], size=6.0)
D.body("Determination table: 10 rows as in 5.0.0 (planned-outage ZINC → SL-STD first, then URG rows, REG, FIN, FLD Immediate → URG, FLD, any Urgent → SL-STD-H, catch-all SL-STD).")
D.body("1) Customer wait time: if Customer Action / Z7 does not pause the clock, measure Response and Initial Review as agent-controlled targets and report Resolution / Completion separately for cases with Customer Action – or reset via category change only if that re-runs determination. "
       "2) Priority changes recalculate due dates – decide who may raise / lower priority. "
       "3) SL-REG must match each deadline – split into SL-REG-WQ / SL-REG-BKF if deadlines differ. "
       "4) Keep the table small (10 rows, 3 condition columns). "
       "5) Migrated open cases get due dates on import / first edit – agree whether to keep CRM due dates (extension field). "
       "6) Escalation Status is manual or set by autoflow – not by the service level.", "Review points:")
D.table(["ID", "Use case", "Behaviour"], [
    ["SV01", "Billing inquiry Monday 10:00", "SL-STD: review 14:00, response Tuesday 10:00, resolution next Monday 10:00"],
    ["SV02", "Same, priority Urgent", "SL-STD-H – shorter targets"],
    ["SV03", "Main break Saturday 02:00", "SL-URG: response 04:00 Saturday"],
    ["SV04", "ZWQL health concern", "SL-URG (row 3 before row 5)"],
    ["SV05", "Formal complaint", "SL-REG completion = regulatory deadline"],
    ["SV06", "Adjustment waiting for approval", "SL-FIN 10-day resolution includes approval"],
    ["SV07", "Priority Normal → Urgent", "Due dates recalculated"],
    ["SV08", "Customer Action for documents", "Pause or not (verify); reporting handles it"],
    ["SV09", "Resolution due in 2 h, open", "Scheduled autoflow warns processor and supervisor"],
    ["SV10", "Resolution due passed", "Autoflow sets Escalated, notifies team lead"],
    ["SV11", "Monthly compliance review", "SLA Compliance story by case type / team / service level"],
    ["SV12", "Holiday during a case", "Holiday skipped (5.0.0K)"],
], [0.5, 2.4, 4.1], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Calendars ZCC_STD, ZBO_STD, ZREG, Z24X7, ZCITY", "5.0.0K"],
    ["2", "Check lifecycle / assignment status per Z-status: Z1, Z2, Z3, Z5, Z6 In Process / Processor; Z7 and Customer Action In Process / Requestor", f"{AS} Cases › Status Dictionary Entries"],
    ["3", "Six service levels: milestones, durations (days vs hours), calendar, America/New_York, working configuration; activate", f"{AS} Cases › Service Levels"],
    ["4", "Columns case type, category, priority; 10 rows in order; activate; export to Excel as baseline (build tracker)", f"{AS} Cases › Service Level Determination"],
    ["5", "Autoflows: SLA warning −2 h Resolution Due; regulatory −2 days Completion Due; breach at Resolution Due → Escalated + notification", "Business Flow (4.13 / 5.0.0E)"],
    ["6", "Copy SAP_SLA Compliance Metrics and Case Escalation Metrics; filters service level, case type, team", "Analytics (10.x)"],
    ["7", "Test pause behaviour; document outcome", "TEST"],
    ["8", "Due-date rule for open migrated cases", "Data migration"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["ST-1", "ZBIL Monday 10:00, Normal", "SL-STD; 4 due dates correct"],
    ["ST-2", "ZBIL, Urgent", "SL-STD-H"],
    ["ST-3", "ZINC Saturday night", "SL-URG 24×7"],
    ["ST-4", "ZWQL health", "SL-URG"],
    ["ST-5", "ZCMP formal", "SL-REG; Completion = deadline"],
    ["ST-6", "ZFLD Immediate vs Normal", "SL-URG vs SL-FLD"],
    ["ST-7", "Change priority on open case", "Due dates recalculated"],
    ["ST-8", "Customer Action for 2 days", "Pause behaviour recorded"],
    ["ST-9", "Resolution due −2 h", "Warning notification"],
    ["ST-10", "Resolution due passed", "Escalated + notification"],
    ["ST-11", "Export / import rules table", "Identical after import"],
    ["ST-12", "Migrated open case", "Due dates per agreed rule"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Targets per service level and milestone", "BPD-03 (03.10)"],
    ["Regulatory deadlines per case type", "Water Quality / Compliance"],
    ["Priority variants", "BPD-03"],
    ["Who may change priority", "BPD-03"],
    ["Customer wait-time handling", "After TEST result"],
    ["Escalation rule (automatic at breach or manual)", "BPD-03"],
    ["Due dates on migrated cases", "Data migration"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0LA Service levels – scope frame, regulatory register, KPIs and governance", 3)
D.table(["Item", "Rule (Solution Guide §19.1.6–19.1.7, §31, §44.5.4)"], [
    ["Customer working hours", "Due dates can follow the customer's calendar / time zone – not needed (one time zone)"],
    ["Determination performance", "Use only needed columns – 3 of 15"],
    ["SLA Compliance story", "Initial Review / Initial Response / Initial Resolution / Completion Due On vs actual; open cases past due and the updates that changed the SLA"],
    ["Email Drafter (Gen AI)", "Standard prompt 'Update the Service Level timelines' – part of the AI decision"],
    ["Objects", "Cases only – service orders, e-mails and chats have no service level of their own"],
], [1.6, 5.4], size=6.2)
D.table(["Kind", "Example target", "System", "Owner / report"], [
    ["Case service level", "Respond in 1 working day, resolve in 5", "SC V2 (5.0.0 / 5.0.0L)", "CS management; SLA Compliance story"],
    ["Contact-centre service level", "80 % of calls answered in 30 s; abandonment < 5 %", "Zoom Contact Center", "Contact-centre manager; Zoom analytics"],
    ["Field / back-end deadlines", "Meter test in 10 days, same-day reconnect, dunning steps", "Clevest / S/4", "Field Ops / Billing"],
], [1.5, 2.2, 1.4, 1.9], size=6.2)
D.body("SC V2 case service levels measure the whole case end to end – SL-FLD includes the field part while the order due date stays in Clevest; Zoom targets are not duplicated in SC V2.", "Rule:")
D.table(["Channel", "Service level"], [
    ["Phone / walk-in → case", "Determined by case type / category / priority"],
    ["E-mail → case (4.3)", "Same determination; acknowledgment promises the SL-STD response time"],
    ["Chat → case (4.2.1)", "Same as phone"],
    ["Portal request → case", "Same; portal shows case status, not due dates"],
    ["Service order (5.0.0AH)", "None in SC V2 – Clevest due date; the case keeps SL-FLD"],
], [2.0, 5.0], size=6.4)
D.table(["Regulatory item (to fill with Water Quality / Compliance)", "Case type", "Deadline source", "Calendar / business days", "Service level"], [
    ["Water-quality complaint (non-health) response", "ZWQL", "City policy / VDH guidance", "Confirm", "SL-REG-WQ"],
    ["Lead (LCRR) tap-sample result notice", "ZWQL (lead)", "EPA LCRR / LCRI", "Confirm", "SL-REG-WQ or SL-REG-PB"],
    ["Backflow test notice / follow-up", "ZBKF", "City cross-connection ordinance", "Confirm", "SL-REG-BKF"],
    ["Formal complaint (written response)", "ZCMP", "City customer-service policy", "Confirm", "SL-REG"],
    ["Billing dispute before disconnection", "ZBIL dispute", "City code / S/4 dunning hold", "Confirm", "SL-STD + S/4 dunning lock"],
], [2.4, 0.9, 1.5, 1.0, 1.2], size=6.0)
D.body("No deadline numbers in the guide until Water Quality / Compliance confirm them; then split SL-REG where deadlines differ (5.0.0L review point 3).", "Note:")
D.table(["KPI", "Definition"], [
    ["Response compliance %", "First response before Initial Response Due On ÷ cases with a response due in the period"],
    ["Resolution compliance %", "Completed / Solved before Initial Resolution Due On ÷ cases due"],
    ["Completion compliance %", "Closed before Completion Due On ÷ cases due"],
    ["Excluded", "Z8 Cancelled, migrated (ZMIG source), test cases; Customer Action time reported separately if the clock does not pause"],
    ["Breakdown", "Service level, case type, team, priority, channel"],
], [1.6, 5.4], size=6.4)
D.body("Agents and templates quote 'within N business days', not the system due date; TR01 acknowledgment uses SL-STD wording and regulatory templates the wording approved by Compliance; the portal shows status only; Email Drafter timeline prompt only if approved, always reviewed by the agent.", "Customer commitments:")
D.body("Service levels and the determination table change only with CS manager approval (Compliance for SL-REG); Excel export before every change as baseline; changes apply to cases determined or recalculated afterwards; review after hypercare and then quarterly; calendars per 5.0.0K / 5.0.0KA.", "Governance:")
D.body("1) Clock pause in Customer Action still unverified – KPI exclusions depend on it. "
       "2) Check whether changing a service level alters due dates of open cases only on edit. "
       "3) Contact-centre targets live in the Zoom contract / SOW – add Zoom reports to the supervisor pack. "
       "4) If Clevest due dates exceed SL-FLD resolution, cases breach for reasons outside CS – align or derive from field order type. "
       "5) Regulatory register complete before SIT.", "Review points:")
D.table(["ID", "Use case (SV01–SV12 in 5.0.0L)", "Handling"], [
    ["SV13", "Bill e-mail Friday 17:30", "ZBIL via e-mail → SL-STD; acknowledgment promises 1 business day"],
    ["SV14", "Supervisor checks call answer rate", "Zoom analytics, not SC V2"],
    ["SV15", "Meter-test case waits for Clevest", "SL-FLD runs; order due date in Clevest; aligned targets"],
    ["SV16", "Lead sample result notice", "SL-REG-PB / WQ with confirmed deadline"],
    ["SV17", "Cancelled duplicate case", "Excluded from compliance (Z8)"],
    ["SV18", "Monthly KPI pack", "Compliance by team and channel"],
    ["SV19", "SL-STD resolution shortened to 4 days", "Approved change; Excel baseline; new cases use 4 days"],
    ["SV20", "'When will this be fixed?'", "Agent quotes 'within 5 business days'"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["9", "Regulatory deadline register signed off; split SL-REG where needed", "Water Quality / Compliance"],
    ["10", "Compliance story filters exclude Z8 and ZMIG; breakdown by channel", "Analytics (10.x)"],
    ["11", "TR01 and regulatory templates with approved timeline wording", "4.3.3"],
    ["12", "Email Drafter timeline prompt (only if approved)", "Machine Learning › Email Drafter"],
    ["13", "Change procedure: approval, Excel baseline, TEST check, activation; quarterly review", "Governance"],
    ["14", "Supervisor pack: SC V2 stories + Zoom contact-centre reports", "CS management"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["ST-13", "E-mail-created ZBIL case", "SL-STD; acknowledgment wording matches"],
    ["ST-14", "Service order on a ZFLD case", "No service level on the order; case keeps SL-FLD"],
    ["ST-15", "Change SL-STD in TEST, edit an old case", "Record whether due dates change"],
    ["ST-16", "Compliance story with a Z8 case", "Excluded"],
    ["ST-17", "Lead case", "SL-REG-PB / WQ with confirmed deadline"],
    ["ST-18", "Determination export before a change", "Baseline in the build tracker"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Regulatory deadline register", "Water Quality / Compliance"],
    ["KPI definitions and exclusions", "CS management"],
    ["Customer timeline wording", "BPD-03 / Compliance"],
    ["SL-FLD vs Clevest due-date alignment", "BPD-05"],
    ["Change approval and review cadence", "CS management"],
    ["Email Drafter timeline prompt", "AI decision"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0M Worked example – case routing end-to-end (sources, party consistency, versions, operations)", 3)
D.body("Ties 5.0.0A (team routing), 5.0.0B (employee routing) and 5.0.0C (e-mail to case) together and adds case sources, party-role consistency, rule versioning, unassigned-work handling and governance (Solution Guide §19.1.4, §19.1.8–19.1.9, §53). Queue operation, migration and governance in 5.0.0MA.")
D.table(["Layer", "What it does", "Rule"], [
    ["Channel → case", "E-mail channel creates a case with fixed case type and default account per address", "One channel per address; phone / chat routing to agents is done by the CTI / chat provider"],
    ["Case Routing to Team", "Fills Service & Support Team (28); case in the team queue", "Rule table (5.0.0A)"],
    ["Case Routing to Employee", "Fills Processor (40) with a named person", "Rule table (5.0.0B)"],
    ["Party Role Determination", "Determination steps per role; active / mandatory / unique", "'Enforce consistency with source party' on 40 and 28 keeps the processor within the team – manual change of one clears / updates the other"],
], [1.5, 2.6, 2.9], size=6.4)
D.body("Adapt Columns ≤15 incl. result; row = AND; top to bottom, first match wins; operators incl. Between; insert above / below, Swap Rows; Save Active Version (max 20 kept, oldest deleted), View Versions; Excel export / import; Activate. Runs on create and edit – re-routing after category / case-type change to verify (RT-2); no autoflow 're-run routing' action. No load balancing (no round-robin, capacity or skills) – queue pick-up and supervisor assignment balance work.", "Rule tables (§53):")
D.table(["Case source", "Routing in", "Result"], [
    ["Agent creates case during a call", "Team rules (option b – agent keeps it unless handing off)", "Agent processor, or team queue on hand-off"],
    ["E-mail to customerservice@ / billing@", "E-mail channel (case type) + team rules (row 10)", "CSC or Billing"],
    ["Portal / web form (SEW, outside SvC)", "Case type from the form + team rules", "Team per case type"],
    ["Intake form (ZNN_FRM_*)", "Case type + category from the form", "Team per rules"],
    ["S/4 event (ZBPM, D4)", "Team rules row 7", "Billing"],
    ["Main break (ZINC)", "Row 3", "Field Services Dispatch"],
    ["Phone / chat", "CTI routes the interaction to the agent; case follows agent / rules", "—"],
], [2.0, 2.8, 2.2], size=6.4)
D.body("1) If edit does not re-run routing: hand-off = status Z1 + manual team change (consistency clears processor) – in process and training. "
       "2) With Enforce consistency on, a manual team change clears the processor – tell agents. "
       "3) No load balancing – supervisor view 'Unassigned by team' and a daily check. "
       "4) Save an active version before every change; export to Excel for the build tracker; change control. "
       "5) Visibility by org unit hides routed cases from other teams – decide with the role design (RT-4). "
       "6) After-hours: who picks up SL-URG cases (ZINC, ZWQL health) at night – on-call team or CSC night shift (BPD-03).", "Review points:")
D.table(["ID", "Use case", "Routing"], [
    ["CR01", "Agent resolves a billing question during the call", "Agent stays processor"],
    ["CR02", "Agent hands an adjustment to the back office", "Z1 → Billing queue; processor cleared"],
    ["CR03", "E-mail to billing@", "ZBIL in Billing queue"],
    ["CR04", "Water-quality complaint from the portal", "Water Quality queue"],
    ["CR05", "Main break at night", "Field Services Dispatch / on-call"],
    ["CR06", "Formal complaint to the Council", "CS manager as processor (employee rule)"],
    ["CR07", "Key commercial account", "Key-account handler (employee rule)"],
    ["CR08", "S/4 back-office exception", "Billing (ZBPM)"],
    ["CR09", "Wrong team – supervisor moves the case", "Team changed; processor cleared"],
    ["CR10", "Rule change goes wrong", "Restore previous active version"],
    ["CR11", "Morning check of unassigned cases", "Supervisor view by team; assign"],
    ["CR12", "Named employee on leave", "Supervisor reassigns; rule updated"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Service teams as org units with Service function; employees assigned", f"{AS} Company › Organizational Structure (2.3)"],
    ["2", "Roles 28 and 40 active; determination step routing rules; Enforce consistency with source party on both", f"{AS} Cases › Party Schema"],
    ["3", "One channel per address with case type and default account", "Email Channel Settings (5.0.0C)"],
    ["4", "Columns case type, category, channel; 11 rows; activate; Save Active Version; export", f"{AS} Cases › Case Routing to Team (5.0.0A)"],
    ["5", "Columns case type, category, account class; 4 rows, no catch-all; activate; save version", f"{AS} Cases › Case Routing to Employee (5.0.0B)"],
    ["6", "Hand-off: Z1 Pending Back Office + team change; optional autoflow field for reporting", "Process / 5.0.0E"],
    ["7", "Views 'Unassigned by team', 'Open by team / age', 'Z1 pending back office'; Case Insights story", "Case work list / Analytics (10.x)"],
    ["8", "On-call team or CSC night shift for SL-URG", "Org structure / BPD-03"],
    ["9", "Rule owner (CS supervisor / SC V2 admin); change control; review on staff changes", "Governance (5.0.0B runbook)"],
], [0.3, 4.4, 2.3], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["CRT-1", "One case per team rule", "Correct team"],
    ["CRT-2", "Change category on open case", "Re-routed, or manual process documented"],
    ["CRT-3", "Manual team change", "Processor cleared"],
    ["CRT-4", "Processor from another team set by hand", "Blocked or cleared"],
    ["CRT-5", "E-mail to each channel", "Case type and team correct"],
    ["CRT-6", "Portal / intake form case", "Team per case type"],
    ["CRT-7", "S/4 ZBPM case", "Billing"],
    ["CRT-8", "Employee rule + team", "Both set"],
    ["CRT-9", "Restore previous rule version", "Old rules active"],
    ["CRT-10", "Excel export / import", "Identical table"],
    ["CRT-11", "Visibility restricted by org unit", "Other team cannot see the case"],
    ["CRT-12", "Main break at 02:00", "On-call team gets it"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Front-office / back-office model (option b)", "BPD-03"],
    ["Re-routing on change or manual hand-off", "After CRT-2"],
    ["Party consistency on (recommended)", "Build"],
    ["Visibility by org unit", "Role design"],
    ["After-hours ownership", "BPD-03"],
    ["Rule owner and change control", "CS operations / SC V2 admin"],
    ["Employee-routing exceptions", "BPD-03"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0MA Case routing – queue operation, migration and governance", 3)
D.table(["Item", "Rule (What's New; Solution Guide §19.1.8–19.1.9)"], [
    ["Routing Rule Tables per case type (Beta, July 2025)", "Separate team / employee tables linked to case types – beta; single table (11 rows) stays; review at general availability"],
    ["Assign to Me in the case list (April 2026)", "Agent assigns several cases to themselves from a work list – the pick-up action for team queues"],
    ["Agent Inbox (October 2026)", "Picked-up cases appear in the personal inbox (4.8.3); team queues stay in work lists"],
    ["E-mail monitor reprocess multiple (September 2026)", "Several failed e-mails reprocessed at once after a routing / channel fix (5.0.0C)"],
    ["Service orders to SAP FSM (October 2026, restricted)", "Not relevant – SC V2 → S/4 → Clevest"],
    ["Assignment rules / page layouts limit 25 (November 2025)", "Page-layout assignment, not case routing"],
], [2.2, 4.8], size=6.2)
D.table(["Queue element", "Rule"], [
    ["Queue", "Saved query 'Unassigned – <team>' (team set, processor empty, status open), sorted by priority then Resolution Due"],
    ["Pick-up", "Assign to Me (one or several); oldest / most urgent first, no cherry-picking"],
    ["Push", "Supervisor assigns when a case sits more than 4 working hours (SL-STD initial review)"],
    ["Personal work", "Agent Inbox (back office) or 'My open cases'"],
    ["No load balancing", "No automatic distribution – supervisor view and daily check"],
    ["Pick-up limit", "At most N cases at a time (team rule, e.g. 5)"],
], [1.4, 5.6], size=6.4)
D.table(["What", "Routed by", "How"], [
    ["Calls / chats (live)", "Zoom (queues, skills e.g. Spanish, IVR menu, hours)", "Agent availability / presence in Zoom"],
    ["E-mail", "SC V2 e-mail channel → case → team routing", "5.0.0C / 5.0.0A"],
    ["Cases", "SC V2 team / employee routing", "Rule tables"],
    ["Field work", "Service order → S/4 → Clevest dispatch", "5.0.0AH"],
], [1.4, 3.0, 2.6], size=6.4)
D.body("Language and skill routing for calls lives in Zoom; no language column in SC V2 unless a Spanish back-office team exists (5.0.0A).", "Rule:")
D.body("Open CRM 7.0 cases load with Service & Support Team from the CRM org unit and Processor from the CRM employee responsible (mapping table in the data migration design); unknown employee or unmapped team → team only, processor empty, so the case lands in 'Unassigned – <team>' on day 1; routing is not re-run on import (CRT-13).", "Migration:")
D.table(["Routing KPI", "Source"], [
    ["Unassigned cases by team and age", "Work-list view / Case Insights"],
    ["Time from create to first assignment", "Case history / story (verify field availability)"],
    ["Re-routes per case (team changes)", "Change history – target fewer than 1 in 10 cases"],
    ["Open cases per agent", "Work list by processor"],
], [2.6, 4.4], size=6.4)
D.body("New / renamed team or staff move: org structure (2.3) → routing table → saved views → roles / visibility, through change control; Save Active Version before every change (max 20 kept); leavers' open cases and tasks reassigned before the user is locked (5.0.0X).", "Governance:")
D.body("1) Do not use the beta per-case-type tables in production – re-check at general availability. "
       "2) Pick-up discipline is a process rule – supervisors monitor it with the KPIs. "
       "3) Assign to Me sets the processor; with team consistency on, an agent outside the case team changes / clears the team – test (CRT-14). "
       "4) CRM org unit → team mapping signed off before mock loads. "
       "5) Spanish e-mails / cases: language column with a Spanish team, or supervisor push.", "Review points:")
D.table(["ID", "Use case (CR01–CR12 in 5.0.0M)", "Handling"], [
    ["CR13", "Billing analyst takes three cases from the queue", "Assign to Me on three rows; in the Agent Inbox"],
    ["CR14", "Case unassigned for 5 working hours", "Supervisor assigns from 'Unassigned – Billing'"],
    ["CR15", "Spanish-speaking caller", "Zoom routes to a Spanish-skilled agent; case follows the agent"],
    ["CR16", "Migrated open case, CRM employee left", "Team only; unassigned queue on day 1"],
    ["CR17", "New 'Lead Service Line' team", "Org unit → routing row → view → roles; version saved"],
    ["CR18", "Collections agent uses Assign to Me on a Billing case", "Per consistency rule (test)"],
    ["CR19", "40 e-mails failed after a channel change", "Fix, reprocess multiple in the e-mail monitor"],
    ["CR20", "Supervisor reviews re-routes", "Re-route KPI; wrong categories fixed in the catalog"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["10", "Saved views 'Unassigned – <team>' sorted by priority then Resolution Due, shared with team roles", "Case work list"],
    ["11", "Assign to Me available for team roles (edit rights)", f"{AS} Users and Control (2.4.1)"],
    ["12", "Team rules: pick-up order, limit, supervisor push after 4 working hours", "Desk procedure / training"],
    ["13", "Migration mapping CRM org unit → team, employee → processor, fallback team only", "Data migration"],
    ["14", "Routing KPIs in the supervisor pack", "Analytics (10.x)"],
    ["15", "Org-change procedure in the run book", "Run book"],
    ["16", "Per-case-type routing tables not activated (beta)", "Review at general availability"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["CRT-13", "Load migrated open cases (team + processor; team only)", "As mapped; team-only case in the unassigned view"],
    ["CRT-14", "Assign to Me by a member of another team", "Behaviour per consistency rule recorded"],
    ["CRT-15", "Assign to Me on 3 cases", "All assigned; in the Agent Inbox"],
    ["CRT-16", "Unassigned view sort", "Priority, then Resolution Due"],
    ["CRT-17", "Reprocess multiple failed e-mails", "Cases created and routed"],
    ["CRT-18", "New team via the org-change procedure", "Cases route to it; view and roles work"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Single table vs beta per-case-type tables (single at go-live)", "Build"],
    ["Pick-up rules (order, limit, push time)", "BPD-03"],
    ["Spanish handling for cases", "BPD-03"],
    ["Migration team / processor mapping and fallback", "Data migration"],
    ["Routing KPIs in the supervisor pack", "CS management"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0N Worked example – status dictionary and status schemas", 3)
D.body("A status schema is the list of statuses a case type can use, built from status dictionary entries (Solution Guide §19.1.2–19.1.3). Approval status, customer view, S/4 alignment and monitoring in 5.0.0NA.")
D.table(["Item", "Rule"], [
    ["Dictionary entry", "Code (custom starts with Z or Y), description, lifecycle (Open / In Process / Completed / Closed), assignment (Processor / Requestor action / Not assigned)"],
    ["Allowed combinations", "Open–Processor; In Process–Processor; In Process–Requestor; Completed–Requestor; Closed–Not assigned"],
    ["Lifecycle", "Drives SLA calculation and allowed transitions; assignment status shows whose turn it is (case duration)"],
    ["Transitions", "Open → In Process / Customer Action / Completed; In Process ↔ Customer Action → Completed; Completed → In Process / Customer Action / Closed (reopen until Closed); Closed final – no change, not allowed for new cases"],
    ["Schema", "ID 2 characters starting with Z or Y; initial status must have lifecycle Open; Closed can be included but not visible; Hide / Set as Visible; only unused statuses can be deleted"],
    ["Standard entries", "Rename allowed, delete not"],
    ["Assignment", "Each case type points to one schema (Case Type › General Settings)"],
    ["Not documented", "Transition rules per schema, status reasons, auto-close of Completed cases – use autoflow for status-driven automation"],
], [1.5, 5.5], size=6.4)
D.table(["Code", "Description", "Lifecycle / assignment", "Use"], [
    ["01", "Open", "Open / Processor", "Standard, initial"],
    ["02", "In Process", "In Process / Processor", "Standard"],
    ["04", "Customer Action", "In Process / Requestor", "Waiting for customer documents or reply"],
    ["Z1", "Pending Back Office", "In Process / Processor", "S/4 work in progress (hand-off, 5.0.0M)"],
    ["Z2", "Field Order Created", "In Process / Processor", "Service order sent (S/4 → Clevest)"],
    ["Z3", "Pending Approval", "In Process / Processor", "Approval step open (5.0.0D)"],
    ["Z5", "Field Work Completed", "In Process / Processor", "Order confirmed; agent verifies and informs"],
    ["Z6", "Regulatory Review", "In Process / Processor", "Water quality, LCRR, formal complaint"],
    ["Z7", "Awaiting Third Party", "In Process / Requestor", "HRSD / JCSA / York / agency"],
    ["Z8 (option)", "Cancelled", "Completed / Requestor", "Duplicate / withdrawn – excluded in reports"],
    ["05", "Completed", "Completed / Requestor", "Resolution given"],
    ["06", "Closed", "Closed / Not assigned", "Final (hidden)"],
], [0.8, 1.5, 1.8, 2.9], size=6.4)
D.body("Z4 is not used (dropped in the case design) – do not reuse the code without updating the design. The training tenant holds a sandbox test set YA–YI ('UC …') – not the project design, not copied to DEV.")
D.table(["Schema", "Visible statuses (06 hidden)", "Case types"], [
    ["ZA Standard", "01, 02, 04, Z1, Z3, (Z8), 05", "ZBIL, ZADJ, ZPAY, ZCOL, ZMOV, ZACC, ZBPM"],
    ["ZF Field", "01, 02, 04, Z1, Z2, Z5, (Z8), 05", "ZHBL, ZMTR, ZFLD, ZNSV, ZINC"],
    ["ZR Regulatory", "01, 02, 04, Z2, Z3, Z5, Z6, Z7, (Z8), 05", "ZWQL, ZBKF, ZCMP, ZTPJ (Z2 / Z5 added for water-quality visits)"],
], [1.2, 2.8, 3.0], size=6.4)
D.body("1) Cancelled: Closed cannot be visible – a) category 'Withdrawn / duplicate' + 05, or b) Z8 Cancelled (Completed / Requestor) in every schema; recommendation b. "
       "2) Completed → Closed: no documented auto-close – scheduled autoflow (Completed + 10 days → 06, verify autoflow can set 06), supervisor mass update, or leave in Completed (reopen possible); define the reopen rule. "
       "3) 04 / Z7 are Requestor statuses – SLA pause unconfirmed (5.0.0L ST-8). "
       "4) Automatic statuses: Z2 / Z5 from service-order status (autoflow), Z3 by Assignment step, Z1 by agent on hand-off; restrict or train manual Z2 / Z5. "
       "5) Migration: CRM 7.0 user status → code mapping; open cases only Open / In Process; closed CRM cases as history (06). "
       "6) Keep schemas small (6–9 visible statuses).", "Review points:")
D.table(["ID", "Use case", "Status flow"], [
    ["SS01", "Billing question solved during the call", "01 → 05"],
    ["SS02", "Customer must send a lease", "02 → 04 → 02 → 05"],
    ["SS03", "Adjustment above threshold", "02 → Z3 → Z1 → 05"],
    ["SS04", "Leak investigation", "02 → Z2 → Z5 → 05"],
    ["SS05", "Water-quality complaint with visit", "02 → Z6 → Z2 → Z5 → 05"],
    ["SS06", "Sewer issue for HRSD", "02 → Z7 → 05"],
    ["SS07", "Back-office exception from S/4", "01 → Z1 → 05"],
    ["SS08", "Duplicate case", "→ Z8 Cancelled (option b)"],
    ["SS09", "Customer replies after Completed", "05 → 02 (reopen)"],
    ["SS10", "10 days after Completed", "→ 06 Closed (autoflow or batch)"],
    ["SS11", "Closed → In Process", "Not possible"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Rename standard entries if needed; add Z1, Z2, Z3, Z5, Z6, Z7 (Z8 if chosen) with lifecycle / assignment", f"{AS} Cases › Status Dictionary Entries"],
    ["2", "ZA, ZF, ZR: description; Add Status to Schema; Initial Status 01; visible flags (06 hidden); save", f"{AS} Cases › Status Schemas"],
    ["3", "Assign schema per case type (order: dictionary → schemas → case types, 5.0.0H)", "Case Types › General Settings"],
    ["4", "Assignment steps: Z3 before Approval; Z1 on hand-off steps", "Case Flow (5.0.0H)"],
    ["5", "Autoflows: service-order status → Z2 / Z5; Completed + X days → 06 (if supported); 04 + 7 days → reminder", "Business Flow (5.0.0E / 4.13)"],
    ["6", "Work lists per status (Z1, 04 > 7 days, Z7); Case Insights by status", "Work lists / Analytics (10.x)"],
    ["7", "CRM status → code mapping table", "Data migration"],
    ["8", "One-page status guide (when, who sets it)", "Training"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SST-1", "New case of each type", "Initial 01; correct schema"],
    ["SST-2", "Status dropdown per schema", "Only that schema's visible statuses"],
    ["SST-3", "02 → 04 → 02 → 05", "Allowed"],
    ["SST-4", "Completed → 02", "Reopen works"],
    ["SST-5", "Closed → anything", "Blocked"],
    ["SST-6", "Approval step", "Z3 set automatically"],
    ["SST-7", "Service order released / confirmed", "Z2 / Z5 by autoflow"],
    ["SST-8", "Delete a status in use", "Blocked"],
    ["SST-9", "Customer Action 2 days", "SLA behaviour recorded (5.0.0L)"],
    ["SST-10", "Completed + 10 days", "Closed (if supported)"],
    ["SST-11", "Cancelled case", "Z8 or agreed option; excluded in reports"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Z2 / Z5 in ZR (recommended)", "BPD-07 / BPD-03"],
    ["Cancelled status Z8 (recommended) or category", "BPD-03"],
    ["Auto-close period and method", "BPD-03"],
    ["Reopen rule", "BPD-03"],
    ["CRM status mapping", "Data migration"],
    ["Who may set which status", "BPD-03 / role design"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0NA Case status – approval status, customer view, S/4 alignment and monitoring", 3)
D.table(["Item", "Rule (What's New 2026; no auto-close or Kanban section in the January 2026 Solution Guide)"], [
    ["Approval Status for Case (January 2026)", "Approval status of a case-flow step shown in the case header; usable as autoflow trigger"],
    ["Case Kanban view (June 2026)", "Board with a column per status; up to 60 cases per column, loaded on scroll"],
    ["Automation Log (February 2026)", "Processing status of autoflow rules and case actions, incl. status-setting autoflows"],
    ["Case processing for inactive data (June 2026)", "Cases linked to inactive categories / BP roles / service objects can still be processed and closed"],
    ["Data retention (2026)", "Retention rules by case type and category act on closed cases (1.0)"],
], [2.0, 5.0], size=6.2)
D.body("Keep Z3 for queue views and service-level reporting but set it by autoflow from the header approval status (approved → Z1 or 02; rejected → 02 with note), not by an Assignment step; alternative: drop Z3 and use the approval-status field in views if it is filterable (decide after SST-12).", "Z3 vs approval status:")
D.table(["Internal code", "Customer sees (portal / letters)", "Automatic customer message"], [
    ["01, 02, Z1, Z3, Z6", "Received / In progress", "Acknowledgment on create (TR01)"],
    ["04 Customer Action", "Waiting for your reply", "Document request e-mail; reminder after 7 days (autoflow)"],
    ["Z2, Z5", "Visit scheduled / completed", "Optional (Clevest / portal notifications)"],
    ["Z7 Awaiting Third Party", "In progress (with partner agency)", "None"],
    ["05 Completed", "Resolved", "Resolution e-mail; survey if approved (5.0.0F)"],
    ["Z8 Cancelled", "Closed", "None, or 'request withdrawn' if customer-initiated"],
    ["06 Closed", "Closed", "None"],
], [1.6, 2.2, 3.2], size=6.2)
D.body("Internal codes are never shown to customers; the SEW portal integration (outside SvC) maps them to the five customer statuses.", "Rule:")
D.table(["Event", "Case status", "Set by"], [
    ["Service order released to S/4", "Z2", "Autoflow on service-order status"],
    ["Clevest completes, S/4 confirms the order", "Z5", "Autoflow on service-order status"],
    ["Order cancelled in S/4", "02 + task ZFU to the agent", "Autoflow + task (4.8.1)"],
    ["Adjustment posted in S/4", "Agent sets 05 after checking", "Agent (no auto-complete)"],
    ["S/4 back-office exception (ZBPM)", "01 → Z1", "Inbound integration (D4)"],
], [2.6, 2.0, 2.4], size=6.4)
D.body("Kanban view per team for supervisors (columns 01 / 02 / 04 / Z1 / Z3 / Z7); time-in-status work-list views 04 > 7 days, Z7 > 14 days, Z1 > 3 days; Case Insights by status; automation log checked daily in hypercare for failed status autoflows.", "Monitoring:")
D.body("05 → 06 by scheduled autoflow after 10 days (or weekly supervisor mass update); reopen only while 05; a reply after 06 creates a new linked case (5.0.0C); retention by case type / category acts on 06 – longer for ZWQL, ZCMP, ZBKF (records schedule).", "Closure and retention:")
D.body("1) Approval status filterable in work lists and stories? Decides Z3 kept vs dropped (SST-12). "
       "2) Autoflow setting 06 still unverified (SST-13). "
       "3) Customer status mapping belongs in the SEW portal interface spec. "
       "4) Early closure of regulatory cases starts retention early – check periods with the City records officer. "
       "5) Kanban shows every visible status – too many columns for ZR; use filters / saved Kanban per team.", "Review points:")
D.table(["ID", "Use case (SS01–SS11 in 5.0.0N)", "Handling"], [
    ["SS12", "Leak adjustment needs approval", "Approval status Pending in header; autoflow sets Z3; approved → Z1"],
    ["SS13", "Approval rejected", "Autoflow → 02; agent informs the customer"],
    ["SS14", "Customer checks the portal during Z1", "Portal shows In progress"],
    ["SS15", "Case in 04 for 7 days", "Reminder e-mail; agent task"],
    ["SS16", "S/4 cancels the service order", "Case back to 02; ZFU task"],
    ["SS17", "Supervisor reviews team workload", "Kanban view by status"],
    ["SS18", "Status autoflow fails", "Automation log; fix and set status manually"],
    ["SS19", "Customer replies 3 weeks after closure", "New case linked to the old one"],
    ["SS20", "Migrated case with an inactive category", "Can still be processed and closed"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["9", "Autoflows: approval status → Z3 / Z1 / 02; service order cancelled → 02 + task; 04 + 7 days → reminder; 05 + 10 days → 06 (verify)", "Business Flow (5.0.0E)"],
    ["10", "Kanban view saved per team (status filter)", "Case work list"],
    ["11", "Time-in-status views 04 > 7 days, Z7 > 14 days, Z1 > 3 days", "Case work list"],
    ["12", "Customer status mapping table in the SEW portal interface spec; template wording", "Integration / 4.3.3"],
    ["13", "Automation log in the daily hypercare checklist", "Run book"],
    ["14", "Retention periods per case type / category with the City records officer", "Data retention"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SST-12", "Approval step pending", "Approval status in header; Z3 by autoflow; filterability recorded"],
    ["SST-13", "Autoflow 05 + 10 days → 06", "Closed, or limitation recorded"],
    ["SST-14", "Service order cancelled in S/4", "Case 02; ZFU task"],
    ["SST-15", "Portal view for Z1 / 04 / 05", "In progress / Waiting for your reply / Resolved"],
    ["SST-16", "Kanban view for Billing", "Column per status; 60 per column; scroll loads more"],
    ["SST-17", "Force a status-autoflow error", "Entry in the automation log"],
    ["SST-18", "E-mail reply after 06", "New linked case"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Z3 kept (set by autoflow) or replaced by the approval-status field", "BPD-03 after SST-12"],
    ["Customer status mapping (portal / letters)", "BPD-10 / SEW portal interface"],
    ["Auto-close period and method", "BPD-03"],
    ["Service-order cancellation handling", "BPD-05"],
    ["Retention periods for regulatory case types", "City records officer"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0O Worked example – party roles and party schemas", 3)
D.body("A party schema sets which party roles (involved people and organisations) a document can carry and how each is filled automatically (Solution Guide §19.1.4 Cases, §22.1.7 Service Orders, §50 Party Processing). 2025–2026 features, communication, copy control and sub-cases in 5.0.0OA.")
D.table(["Item", "Rule"], [
    ["Party role", "Standard (e.g. 28 Service and Support Team, 40 Processor); custom roles start with Z (Party Processing › Party Roles); party category controls value help (employee, account, individual customer, contact, org unit, all customers, all persons, supplier, competitor); description rename applies to all entities"],
    ["Relationship type", "Custom role can be filled from an account relationship (e.g. Account has Property Manager); only the main relationship is copied"],
    ["Schema per entity", "Cases, Service Order, Service Quote, Returns each have one schema – not per case type; restrict roles per document type with Code List Restrictions"],
    ["Switches", "Active, Mandatory, Unique – missing mandatory / duplicate unique roles show an error but still save (inconsistent document); some standard roles cannot be deactivated"],
    ["Determination (custom roles)", "1) From Business Rules (entities with rule tables – case routing fills 40 / 28); 2) From Business Partner Relationship; 3) From Logon User (employee categories); steps on / off per role"],
    ["Consistency", "Enforce consistency with source party on 40 and 28 keeps processor within team (5.0.0M)"],
    ["Integration", "Service-order roles map to S/4 partner functions via Value Mapping; default group 'Integration with SAP S/4HANA' read-only – child group for custom roles"],
    ["Admin", "partyProcessingService + partyProcessingApp + partySchemeApp"],
], [1.6, 5.4], size=6.2)
D.table(["Party role (case)", "Active / Mandatory / Unique", "Determination", "Use"], [
    ["Account / Individual Customer (standard)", "✓ / ✓ / ✓", "From the case customer", "Customer the case is for"],
    ["Contact (standard)", "✓ / – / ✓", "Main contact of the account", "Commercial accounts, property managers"],
    ["28 Service and Support Team", "✓ / ✓ / ✓", "Case Routing to Team", "Team queue (5.0.0A)"],
    ["40 Processor", "✓ / – / ✓", "Case Routing to Employee, pick-up, logon user (optional)", "Owner (5.0.0B)"],
    ["Z01 Property Manager / Landlord", "✓ / – / ✓", "BP relationship Property Manager of / Landlord–Tenant", "Landlord / property manager calls on a tenant account"],
    ["Z02 Authorised Party", "✓ / – / –", "BP relationship Authorised Party for", "Person allowed to act for the customer (privacy check)"],
    ["Z03 Third-Party Agency", "✓ / – / ✓", "Manual (account category)", "HRSD, JCSA, York County on ZTPJ / Z7 cases"],
    ["Z04 Contractor / Plumber", "✓ / – / –", "Manual (all-parties category)", "Backflow tester, plumber on ZBKF / ZNSV"],
    ["Reported By (standard, if available)", "✓ / – / ✓", "Logon user or manual", "Non-customer reports (main break)"],
], [1.8, 1.1, 2.2, 1.9], size=6.2)
D.body("Account, Contact, Bill-To, Payer, Service and Support Team (7.x) with value mapping to S/4 partner functions; custom case roles are not sent to S/4 unless mapped.", "Service-order schema:")
D.body("1) Keep custom roles minimal – schema is per entity; hide per case type with Code List Restrictions. "
       "2) Only the main relationship is copied – additional authorised parties added manually (Z02 not Unique). "
       "3) Mandatory does not block saving – use validations or step preconditions for data quality. "
       "4) Z02 supports the identity check; agent still verifies before disclosure (BPD-01). "
       "5) Custom service-order roles need a child mapping group or replication may fail / drop the role. "
       "6) Passer-by reporters: contact or name in a note (no BP – privacy, volume). "
       "7) Only 'starts with Z' is documented – check code length in the tenant before fixing Z01–Z04.", "Review points:")
D.table(["ID", "Use case", "Party role"], [
    ["PS01", "Case for an individual customer", "Customer filled; team from routing"],
    ["PS02", "Property manager calls about a tenant account", "Z01 from relationship"],
    ["PS03", "Authorised daughter calls for her mother", "Z02; agent checks relationship"],
    ["PS04", "ZTPJ handed to HRSD", "Z03 = HRSD; status Z7"],
    ["PS05", "Backflow test by registered tester", "Z04 on ZBKF"],
    ["PS06", "Supervisor moves case to another team", "Processor cleared"],
    ["PS07", "Case routed to a named employee", "40 from employee rule; 28 set"],
    ["PS08", "Passer-by reports a main break", "Reported By or note (decision)"],
    ["PS09", "Service order from a case", "Account / Bill-To / Payer → S/4 partner functions"],
    ["PS10", "Billing case", "Z03 / Z04 hidden by code-list restriction"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Admin: partyProcessingService + partyProcessingApp + partySchemeApp", f"{AS} Users and Control"],
    ["2", "Relationship types Landlord–Tenant, Property Manager of, Authorised Party for", f"{AS} Business Partners › Relationships (2.x)"],
    ["3", "Z01–Z04: code, description, party category, relationship type / source party (Z01 / Z02 = Account + relationship)", f"{AS} Party Processing › Party Roles"],
    ["4", "Add Z01–Z04; Active / Mandatory / Unique per table; Z01 / Z02 From BP Relationship only; 40 / 28 From Business Rules + Enforce consistency; deactivate unused standard roles", f"{AS} Cases › Party Schema"],
    ["5", "Party roles per case type: Z03 only ZTPJ / ZCMP / ZWQL; Z04 only ZBKF / ZNSV / ZFLD", f"{AS} Extensibility › Code List Restrictions"],
    ["6", "Account, Contact, Bill-To, Payer, Service & Support Team; check mandatory roles for replication", f"{AS} Service Order › Party Schema"],
    ["7", "Child mapping group under 'Integration with SAP S/4HANA' for custom service-order roles; assign in communication configuration", f"{AS} Integration › Value Mapping (7.3)"],
    ["8", "Relationships loaded before cases; migrated cases carry customer / team / processor only", "Data migration"],
    ["9", "Role meanings; authorised-party check", "Training"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["PST-1", "Case on tenant with property manager", "Z01 determined"],
    ["PST-2", "Account with 2 authorised parties", "Main copied; second manual"],
    ["PST-3", "Second Z01 on a case", "Unique error (still saves)"],
    ["PST-4", "Team change", "Processor cleared"],
    ["PST-5", "Billing case", "Z03 / Z04 not selectable"],
    ["PST-6", "ZTPJ with Z03 = HRSD", "Saved; in involved parties"],
    ["PST-7", "Service order from a case", "S/4 partner functions correct"],
    ["PST-8", "Custom service-order role without mapping (negative)", "Error / dropped role documented"],
    ["PST-9", "Mandatory role missing", "Error shown; behaviour documented"],
    ["PST-10", "Rename a role description", "Changed everywhere"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Custom roles Z01–Z04 and codes", "BPD-01 / BPD-03"],
    ["Mandatory roles on the case", "BPD-03"],
    ["Passer-by reporters", "BPD-04 / Privacy"],
    ["Code-list restrictions per case type", "BPD-03"],
    ["Service-order roles and value mapping", "Integration"],
    ["Authorised-party privacy rules", "BPD-01"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0OA Party roles – 2025–2026 features, communication, copy control and sub-cases", 3)
D.table(["Release", "Feature", "Impact"], [
    ["June 2025", "Determination step for processor / team consistency", "Already used (5.0.0M)"],
    ["July 2025", "Custom All Parties / All Customers / All Persons categories in the case schema", "Z04 Contractor searches several BP types"],
    ["July 2025", "Reported By changes, involved-party enhancements", "Passer-by reporter decision (PS08)"],
    ["August 2025", "Default party assignment reason for e-mail-to-case", "Agent sees why the default account was used (5.0.0C)"],
    ["August 2025", "Filter case list by custom parties", "All cases for HRSD (Z03), a plumber (Z04), a property manager (Z01)"],
    ["September 2025 (restricted)", "Custom party roles in autoflow e-mails, notifications and approvals", "E-mail property manager / agency on status change – ticket"],
    ["November 2025 – May 2026", "Outbound calls to involved parties via CTI, logged on the case", "Agent calls Z01 / Z03 / Z04 through Zoom"],
    ["December 2025", "E-mail composer offers only relevant party types in To", "Z01 / Z02 / Z03 as recipients"],
    ["February 2026 (restricted)", "Custom party determination steps for custom parties", "Z03 from category (sewer → HRSD) – ticket"],
    ["February 2026", "Party determination for copied cases / sub-cases", "ZINC child cases"],
    ["March 2026", "Copy control in party schema", "Which roles copy case → service order / follow-ups"],
    ["June 2026 (restricted)", "Party schema transport by change project", "DEV → TEST → PRD instead of re-entry – ticket"],
    ["June 2026", "Partner and partner contact in cases", "Not needed"],
    ["August 2026", "Secondary org-unit assignment for the team role", "Cross-trained staff processor on both teams' cases with consistency on"],
    ["September 2026", "All involved parties copied case → service order", "Z01–Z04 copied too – copy control or mapping"],
    ["May 2026", "Timeline updates when a case is re-assigned to another customer", "Customer correction keeps timelines right"],
], [1.3, 3.0, 2.7], size=6.0)
D.table(["Role", "E-mail from case", "Autoflow / approval", "Outbound call"], [
    ["Z01 Property Manager / Landlord", "Yes (composer)", "Status e-mails if restricted feature granted", "Yes (Zoom CTI)"],
    ["Z02 Authorised Party", "Yes, after identity check", "No automatic e-mails (privacy)", "Yes"],
    ["Z03 Third-Party Agency", "Yes (hand-off e-mail)", "Hand-off notice on Z7 (restricted)", "Yes"],
    ["Z04 Contractor / Plumber", "Yes", "No", "Yes"],
], [2.0, 1.5, 2.3, 1.2], size=6.2)
D.body("Automatic e-mails only to the customer and Z01 / Z03, never to Z02; the agent confirms authority each time (BPD-01).", "Rule:")
D.body("Since September 2026 all case parties copy to the service order – custom roles without S/4 value mapping may block or drop on replication. Proposal: copy control so only Account, Contact, Bill-To / Payer and team copy; Z01–Z04 not copied (access notes via order text); alternative map Z01 to an S/4 partner function if Field needs it.", "Service-order copy:")
D.body("ZINC child cases keep each caller as customer, team Field Services Dispatch from routing, processor empty (parent owner coordinates); copied cases copy the customer, not the processor.", "Sub-cases:")
D.body("Secondary org-unit assignment (2.3) lets staff working in two teams use Assign to Me on both queues with consistency on (5.0.0MA review point 3); Z03 from category via custom determination if granted (ZTPJ sewer → HRSD; outside service area → JCSA / York County), otherwise manual; party schema by change project if granted, otherwise a re-entry checklist per tenant.", "Other:")
D.body("1) Raise tickets for autoflow to custom roles, custom determination and change-project transport in sprint 1 (with CEC-CRM-FORM). "
       "2) Test service-order replication with Z01 on the case (PST-14). "
       "3) Custom-party filter also lists cases where someone is an authorised party – restrict to supervisors or train. "
       "4) Keep secondary org units in sync with routing teams (5.0.0MA). "
       "5) Decide Reported By for passer-by reports – name only (no BP) or contact.", "Review points:")
D.table(["ID", "Use case (PS01–PS10 in 5.0.0O)", "Handling"], [
    ["PS11", "Agent e-mails the property manager", "Z01 offered in the composer To"],
    ["PS12", "ZTPJ handed to HRSD; agency notified", "Z7 → autoflow e-mail to Z03 (if granted)"],
    ["PS13", "Agent calls the plumber from Involved Parties", "Zoom CTI; logged on the case"],
    ["PS14", "Supervisor lists open cases handed to JCSA", "Case list filter Z03 = JCSA"],
    ["PS15", "Service order from a case with Z01", "Only Account / Contact / Bill-To / Payer / team copied"],
    ["PS16", "Main break with 30 child cases", "Callers as customers; team set; no processor"],
    ["PS17", "Analyst covering Billing and Collections picks up ZCOL", "Allowed via secondary org unit"],
    ["PS18", "E-mail case on the default account", "Reason shown; customer corrected; timeline updated"],
    ["PS19", "Sewer ZTPJ category", "Z03 = HRSD (if custom determination granted)"],
    ["PS20", "Party schema moved to PRD", "Change project (if granted) or checklist"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["10", "Tickets: custom roles in autoflow / approval; custom party determination; party schema change project", "SAP"],
    ["11", "Copy control case → service order: Account, Contact, Bill-To, Payer, team only", f"{AS} Party Processing › Party Schema"],
    ["12", "Sub-case / copied-case determination: customer copied, team by routing, processor not copied", "Party Schema (Cases)"],
    ["13", "Secondary org-unit assignments for cross-trained staff", "Organizational Structure (2.3)"],
    ["14", "Autoflow e-mails to Z01 / Z03 on agreed statuses (if granted); never Z02", "Business Flow (5.0.0E)"],
    ["15", "Custom determination Z03 from category (if granted)", "Party Schema"],
    ["16", "Saved case list filters by custom party for supervisors", "Case work list"],
    ["17", "Reported By usage", "BPD-04"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["PST-11", "E-mail composer on a case with Z01", "Z01 selectable"],
    ["PST-12", "Outbound call to Z04", "Zoom call; logged on the case"],
    ["PST-13", "Filter case list Z03 = HRSD", "Only those cases"],
    ["PST-14", "Service order from a case with Z01 / Z03", "Copy control respected; replication OK"],
    ["PST-15", "Create a ZINC sub-case", "Caller as customer; team set; processor empty"],
    ["PST-16", "Cross-trained agent Assign to Me on other team's case", "Allowed"],
    ["PST-17", "(If granted) Z7 on ZTPJ", "Autoflow e-mail to Z03"],
    ["PST-18", "(If granted) ZTPJ sewer category", "Z03 = HRSD"],
    ["PST-19", "(If granted) transport party schema", "Identical in TEST"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Copy control to the service order (Z roles not copied or Z01 mapped)", "BPD-05 / integration"],
    ["Automatic e-mails to Z01 / Z03, never Z02", "BPD-01 / Privacy"],
    ["Restricted-availability tickets", "Build team"],
    ["Secondary org units for cross-trained staff", "BPD-03"],
    ["Reported By for passer-by reports", "BPD-04 / Privacy"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0P Worked example – priorities", 3)
D.body("Case priority is a fixed list of four codes – Immediate, Urgent, Normal, Low (Solution Guide §19.1.5). There is no 'High': 5.0.0 / 5.0.0L use Urgent for the SL-STD-H variant. Signals, channels, critical need and audit in 5.0.0PA.")
D.table(["Item", "Rule"], [
    ["Values", "4 fixed codes – no add / delete / rename; only the colour is configurable (Settings › Cases › Priorities)"],
    ["Used in", "Service Level Determination (5.0.0 / 5.0.0L), routing rules (5.0.0A / B), autoflow conditions, work lists / filters, analytics, ML eligibility filter, data import (Priority Code)"],
    ["Set by", "Agent; Form validation / determination (5.0.0I); autoflow Update Field (verify on immediate rules, 5.0.0E); e-mail / API / portal mapping; data migration"],
    ["Default", "Not documented – check in the tenant (expected Normal)"],
    ["Change", "Re-runs service level determination – due dates change (5.0.0L ST-7)"],
    ["Not available", "Priority per case type, impact × urgency matrix, automatic escalation by priority"],
], [1.3, 5.7], size=6.4)
D.table(["Priority", "Definition (proposal)", "Examples", "Service level", "Set by"], [
    ["Immediate", "Risk to health, safety or property; no water", "Main break, no water, illness concern, sewage backup, same-day reconnection", "SL-URG", "Form validation (illness); agent per checklist; ZINC always (autoflow / default)"],
    ["Urgent", "Within 1–2 business days; financial or regulatory impact", "Disconnection pending, critical-need customer, high bill with suspected leak, council complaint", "SL-STD-H", "Agent; autoflow on critical-need flag (if possible)"],
    ["Normal", "Standard request", "Billing questions, moves, account changes", "SL-STD / FIN / FLD / REG", "Default"],
    ["Low", "No customer impact or deadline", "Information requests, compliments, internal follow-ups", "SL-STD", "Agent"],
], [0.8, 1.6, 2.2, 1.0, 1.4], size=6.2)
D.body("Immediate red, Urgent orange, Normal blue / neutral, Low grey (aligned with alert colours, 5.0.0J).", "Colours:")
D.body("1) 'High' replaced by 'Urgent' in 5.0.0 / 5.0.0L. "
       "2) Priority sets targets – raising it to get attention distorts SLA reports; checklist and weekly supervisor review of Immediate / Urgent. "
       "3) Agents may raise; only supervisors lower Immediate / Urgent – no field permission per value, so training or a Case Validation extension. "
       "4) Regulatory types get SL-REG regardless of priority (except health category). "
       "5) Escalation Status is a separate field – Immediate does not mean escalated. "
       "6) Map CRM 7.0 priorities to the four codes in data migration. "
       "7) Default by case type is not a setting – ZINC = Immediate via autoflow on create or intake form (verify).", "Review points:")
D.table(["ID", "Use case", "Priority", "Effect"], [
    ["PR01", "Main break reported", "Immediate (auto)", "SL-URG; Field Dispatch"],
    ["PR02", "Illness concern on water-quality form", "Immediate (form)", "SL-URG"],
    ["PR03", "Reconnection after payment", "Immediate", "SL-URG; same-day order"],
    ["PR04", "Disconnection notice, critical-need customer", "Urgent", "SL-STD-H; alert shown"],
    ["PR05", "Billing question", "Normal (default)", "SL-STD"],
    ["PR06", "Compliment", "Low", "SL-STD; low in queue"],
    ["PR07", "Agent raises Normal → Urgent", "Urgent", "Due dates shorter"],
    ["PR08", "Agent lowers Immediate → Normal", "—", "Blocked or supervisor review"],
    ["PR09", "Supervisor reviews Immediate cases", "—", "Work list by priority"],
    ["PR10", "Migrated CRM case 'Very high'", "Immediate", "SL per rules"],
], [0.5, 2.6, 1.3, 2.6], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Colours for the four codes", f"{AS} Cases › Priorities"],
    ["2", "Row 8 priority Urgent → SL-STD-H; rows 3 and 6 Immediate", f"{AS} Cases › Service Level Determination (5.0.0)"],
    ["3", "Use priority in routing only if a team differs (not in current proposal)", "5.0.0A / B"],
    ["4", "Illness → Immediate validation / determination", "Forms (5.0.0I)"],
    ["5", "ZINC on create → Immediate (verify Update Field); optional critical-need → Urgent", "Autoflow (5.0.0E)"],
    ["6", "Optional: block lowering Immediate / Urgent except supervisors", "Case Validation extension"],
    ["7", "Work lists 'Immediate / Urgent open', 'Priority changed last 7 days' (if reportable)", "Work lists"],
    ["8", "Case Insights and SLA compliance by priority", "Analytics (10.x)"],
    ["9", "CRM priority mapping", "Data migration"],
    ["10", "One-page priority checklist", "Training"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["PRT-1", "New case without priority", "Default recorded (expected Normal)"],
    ["PRT-2", "ZINC created", "Immediate"],
    ["PRT-3", "Illness concern form", "Immediate"],
    ["PRT-4", "Urgent ZBIL", "SL-STD-H"],
    ["PRT-5", "Normal → Urgent on open case", "Due dates recalculated"],
    ["PRT-6", "Agent lowers Immediate", "Blocked (validation) or visible in review"],
    ["PRT-7", "Colours", "Shown in lists and on the case"],
    ["PRT-8", "Data import with Priority Code", "Mapped value"],
    ["PRT-9", "Analytics by priority", "Counts match"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Priority definitions and examples", "BPD-03"],
    ["Who may lower priority; training or validation", "BPD-03"],
    ["Automatic Immediate for ZINC; Urgent for critical-need", "BPD-03 / BPD-04"],
    ["CRM priority mapping", "Data migration"],
    ["Colours", "BPD-03"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0PA Priorities – signals, channels, critical need and audit", 3)
D.table(["Item", "Rule (Solution Guide §19.1.5, §31, §44.5.3; no priority changes in What's New since June 2025)"], [
    ["Escalation Status", "Separate field (Not Escalated / Escalated), manual or autoflow; Case Escalation Metrics story; independent of priority"],
    ["Gen AI Case Summary", "Interaction summary can include Priority Code (optional)"],
    ["ML eligibility", "Extension point 'Custom Processing for Inference Eligibility Check' filters by case type, priority etc. before AI categorization"],
    ["Change history", "Priority changes recorded in case change history (who / when)"],
], [1.5, 5.5], size=6.2)
D.table(["Signal", "Means", "Set by", "Seen in"], [
    ["Priority", "How fast the case must be handled (drives service level)", "Agent / form / autoflow", "Case, lists, queue sort, Kanban"],
    ["Escalation Status", "Management attention needed (complaint, breach, VIP)", "Supervisor / autoflow at breach (5.0.0L)", "Escalation story, highlight CI06"],
    ["Business alert", "Fact about the customer (critical need, disconnection)", "S/4 / rules (5.0.0J)", "Agent Desktop, panels"],
    ["Service level", "Due dates per milestone", "Determination (5.0.0L)", "Due-date fields, compliance story"],
], [1.2, 2.4, 1.8, 1.6], size=6.2)
D.body("Immediate is not escalated – an escalated case keeps its priority unless its targets must change too.", "Rule:")
D.table(["Source", "Default", "Rule"], [
    ["Phone / walk-in", "Normal", "Agent per checklist; emergencies Immediate"],
    ["Zoom IVR emergency option (main break, no water, sewage)", "–", "Routed to an agent at once; agent creates ZINC / ZFLD Immediate"],
    ["E-mail", "Normal", "Never Immediate – auto-reply gives the emergency phone number; agent raises if needed"],
    ["Portal request", "Normal", "No emergency case type; emergency message points to the phone line (SEW portal)"],
    ["Chat", "Normal", "As phone"],
    ["S/4 event (ZBPM)", "Normal", "Interface may send Urgent for disconnection-related exceptions (D4)"],
    ["Main-break child cases", "Immediate", "As parent (ZINC autoflow on create)"],
    ["Migration", "Mapped", "CRM priority mapping (PR10)"],
], [2.2, 0.8, 4.0], size=6.2)
D.body("The critical-need flag is in S/4 and shown as an external alert (5.0.0J); autoflow cannot read external alerts, so it cannot set Urgent. The agent sets Urgent when the red critical-need alert shows on a collections / disconnection / no-water case (checklist), reviewed weekly; option – an SC V2 BP critical-need indicator replicated from S/4 enables an autoflow (BPD-01 / G12, privacy review).", "Critical need:")
D.body("Weekly supervisor review of Immediate / Urgent opened in the last 7 days and of priority changes (change history); only supervisors lower Immediate / Urgent (training or Case Validation extension); KPI share of Immediate + Urgent below 15 % of cases.", "Audit:")
D.body("Case Summary includes Priority Code if the AI decision approves it; AI categorization (if used) skips Immediate cases through the eligibility filter.", "AI:")
D.body("1) 4.2.3 corrected from 'High' to Urgent. "
       "2) Critical-need automation blocked without an SC V2 indicator – BPD-01 / privacy. "
       "3) E-mail auto-reply (TR01) must give the emergency number. "
       "4) Check whether sub-cases inherit priority or need the ZINC on-create autoflow (PRT-12). "
       "5) The breach escalation autoflow (5.0.0L) must not change priority.", "Review points:")
D.table(["ID", "Use case (PR01–PR10 in 5.0.0P)", "Handling"], [
    ["PR11", "E-mail reports water gushing in the street", "Case Normal; agent calls and creates ZINC Immediate; auto-reply gave the emergency number"],
    ["PR12", "Portal request marked urgent by the customer", "Normal; agent reviews; portal points emergencies to phone"],
    ["PR13", "Critical-need customer, disconnection notice", "Red alert → agent sets Urgent"],
    ["PR14", "Council member complaint via Communications", "ZCMP Urgent + Escalated"],
    ["PR15", "Resolution due passed on a Normal case", "Escalated by autoflow; priority unchanged"],
    ["PR16", "30 child cases for a main break", "All Immediate"],
    ["PR17", "Supervisor weekly review", "Immediate / Urgent last 7 days; priority changes"],
    ["PR18", "AI categorization on an Immediate case", "Skipped (eligibility filter)"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["11", "Correct 4.2.3 to Urgent", "This guide"],
    ["12", "TR01 auto-reply with emergency number; portal emergency message", "4.3.3 / SEW portal interface"],
    ["13", "Sub-case priority via ZINC on-create autoflow; test", "Autoflow (5.0.0E)"],
    ["14", "Critical-need agent checklist; option SC V2 indicator + autoflow", "Training / BPD-01"],
    ["15", "Views 'Immediate / Urgent last 7 days', 'Priority changed'; Escalation story copy", "Work lists / Analytics"],
    ["16", "Priority Code in interaction summary (if approved); eligibility filter excluding Immediate (if AI categorization)", "Machine Learning"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["PRT-10", "E-mail-created case", "Normal; auto-reply shows emergency number"],
    ["PRT-11", "Escalate a case", "Escalation Status changes; priority unchanged"],
    ["PRT-12", "ZINC sub-case", "Immediate"],
    ["PRT-13", "Change priority; open change history", "Who / when recorded"],
    ["PRT-14", "Critical-need customer on ZCOL", "Alert; agent sets Urgent; due dates shorter"],
    ["PRT-15", "(If AI categorization) Immediate case", "Not categorized by AI"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Priority by channel (e-mail / portal never Immediate)", "BPD-03"],
    ["Critical need: checklist or SC V2 indicator + autoflow", "BPD-01 / Privacy"],
    ["Immediate + Urgent share KPI", "CS management"],
    ["Priority in AI summary / eligibility filter", "AI decision"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0Q Worked example – case type build sheet", 3)
D.body("Collects the per-type settings from 5.0.0A, D, G, I, L, N, O and P into one build sheet and adds the Solution Guide §19.3.2 points not covered in 5.0.0H. 2025–2026 case-type features applied in 5.0.0QA.")
D.table(["SAP rule", "Effect"], [
    ["Case type marks relevance for external pricing, contract use, work cases, ATP", "All off – no pricing, contracts or ATP in SC V2; chargeable work priced in S/4 (ZNSV)"],
    ["Inactive case types can be reactivated, copied or given a new version", "Use for seasonal types (e.g. LCRR outreach) instead of a new type each year"],
    ["One business document per case type; Business Documents switch adds Additional Features tab", "Off for go-live (4.8.5)"],
    ["Standard statuses 01 / 02 / 04 / 05 / 06 delivered", "5.0.0N"],
    ["Unmet precondition on the first step of the first phase – system jumps to the next processable step", "No precondition on the first Intake step"],
], [3.4, 3.6], size=6.4)
D.table(["Type", "Schema", "Service level", "Team", "Catalog", "Form", "Approval", "Party roles", "Priority", "Feedback", "Subcase"], [
    ["ZBIL", "ZA", "SL-STD / Urgent → H", "CSC (Billing on hand-off)", "Billing & Payments", "–", "–", "std", "Normal", "✓", "–"],
    ["ZHBL", "ZF", "SL-STD", "CSC → Billing", "Billing & Payments", "–", "–", "std", "Normal", "–", "ZADJ"],
    ["ZADJ", "ZA", "SL-FIN", "Billing", "Billing & Payments", "FRM_ADJ", "✓ bands", "std", "Normal", "–", "child of ZHBL"],
    ["ZPAY", "ZA", "SL-STD", "Credit & Collections", "Billing & Payments", "FRM_PAY", "–", "std", "Normal", "–", "–"],
    ["ZCOL", "ZA", "SL-URG (reconnect Immediate) / SL-STD", "Credit & Collections", "Billing & Payments", "FRM_COL", "✓ hold", "std", "Normal", "–", "–"],
    ["ZMOV", "ZA", "SL-STD", "CSC", "Customer & Account", "FRM_MOV", "–", "+Z01", "Normal", "✓", "–"],
    ["ZACC", "ZA", "SL-STD", "CSC", "Customer & Account", "–", "–", "+Z01 / Z02", "Normal", "–", "–"],
    ["ZBPM", "ZA", "SL-STD", "Billing", "Billing & Payments", "–", "–", "std", "Normal", "–", "–"],
    ["ZMTR", "ZF", "SL-FLD / Immediate → URG", "Metering & AMI", "Metering & Field", "–", "–", "std", "Normal", "–", "–"],
    ["ZFLD", "ZF", "SL-FLD / Immediate → URG", "Field Dispatch (Metering for AMI)", "Metering & Field", "–", "–", "+Z04", "Normal", "✓ (after Z5)", "–"],
    ["ZNSV", "ZF", "SL-FLD", "Engineering / New Service", "Metering & Field", "–", "–", "+Z04", "Normal", "–", "–"],
    ["ZINC", "ZF", "SL-URG", "Field Dispatch", "Metering & Field", "FRM_INC", "–", "+Reported By", "Immediate (auto)", "–", "parent"],
    ["ZWQL", "ZR", "SL-URG (health) / SL-REG", "Water Quality", "Regulatory", "FRM_WQ", "–", "+Z03", "Normal; illness → Immediate", "–", "–"],
    ["ZBKF", "ZR", "SL-REG", "Cross-Connection", "Regulatory", "FRM_BKF", "–", "+Z04", "Normal", "–", "–"],
    ["ZCMP", "ZR", "SL-REG", "Supervisors (CS manager by employee rule)", "Regulatory or Customer & Account", "–", "✓ response", "+Z03", "Normal", "–", "–"],
    ["ZTPJ", "ZR", "SL-STD", "Credit & Collections (confirm)", "Billing & Payments", "–", "–", "+Z03", "Normal", "–", "–"],
], [0.45, 0.45, 1.0, 1.0, 0.85, 0.55, 0.5, 0.55, 0.65, 0.5, 0.5], size=5.6)
D.body("External pricing, contract, work case and ATP off; business documents off; number range per decision (shared recommended); optional Z8 Cancelled in every schema (5.0.0N); business units = Service Organization (or all nine service units if not inherited) except ZBPM (Billing, Credit & Collections + integration user) and ZTPL (admin only) – 5.0.0S. Forms are ZNN_FRM_* (Intake Forms Design).", "All types:")
D.body("1) ZCMP catalog – settled in 5.0.0QA: primary Regulatory + additional catalog Customer & Account (multiple catalogs per case type, April 2026). "
       "2) ZTPJ team – routing row 8 gives Credit & Collections; third-party sewer cases may belong to Billing – confirm. "
       "3) ZFLD feedback step needs Z5 (order completed) as precondition. "
       "4) ZINC 'Reported By' depends on the party schema decision (5.0.0O PS08).", "Inconsistencies to settle:")
D.table(["ID", "Use case", "Case type feature"], [
    ["TY11", "Seasonal LCRR outreach type used once a year", "Inactive type reactivated / new version"],
    ["TY12", "Intake step 1 with a precondition", "System skips to next processable step – avoid"],
    ["TY13", "New category on ZBIL after go-live", "Catalog change only, no new type version (5.0.0G)"],
    ["TY14", "New phase on ZADJ after go-live", "New version; open cases stay on old version (verify, TT-7)"],
    ["TY15", "Case created with the wrong type", "No type change after creation (verify) – Z8 and create correct type"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "General Settings: external pricing, contract use, work case, ATP off", "Case Type › General Settings"],
    ["2", "Features Setting: Business Documents off", "Case Type › Features Setting"],
    ["3", "First Intake step without precondition", "Case Flow"],
    ["4", "Build sheet as a build-tracker tab; check every rule table (service levels, routing, autoflow, code-list restrictions) against it", "Build tracker"],
    ["5", "Post go-live changes to active types via change control as new version; document open-case behaviour (TT-7)", "Change board"],
    ["6", "Check whether case type can be changed on an existing case", "TEST"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["TT-10", "Settings of each type", "Match the build sheet (schema, catalog, form, number range, flags off)"],
    ["TT-11", "Deactivate and reactivate a test type", "Works; new version possible"],
    ["TT-12", "Change case type on an open case", "Behaviour recorded"],
    ["TT-13", "Precondition on first Intake step (negative)", "Jump behaviour recorded; design avoids it"],
    ["TT-14", "Code-list restriction per type", "Only listed party roles selectable (5.0.0O)"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["ZCMP catalog", "BPD-03 / BPD-08"],
    ["ZTPJ team", "BPD-03"],
    ["Wrong case type correction (Z8 + new case or type change)", "BPD-03 after TT-12"],
    ["Version policy owner", "BPD-12 / change board"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0QA Case types – 2025–2026 features applied", 3)
D.table(["Release", "Feature", "Apply to"], [
    ["September 2025", "Implicit save in case flow; custom-tab improvements", "Step input not lost; training only"],
    ["September 2025 / 2026", "Kanban case-type dropdown; card view for case types", "UI only"],
    ["December 2025", "Default case type based on role", "Role defaults below"],
    ["December 2025", "Business document fields in step preconditions", "Not used (4.8.5)"],
    ["January 2026", "Approval status in header; collapse case-flow panel (default state)", "Z3 by autoflow (5.0.0NA); panel expanded for CSRs, collapsed for back office (decision)"],
    ["March 2026", "Lock cases awaiting approval (case-type option)", "On for ZADJ, ZCOL (medical hold), ZCMP response approval"],
    ["March / April 2026", "Appointment from a case action step (with log)", "Office meetings only (5.0.0AK); not in go-live flows"],
    ["April 2026", "Case-flow translation dictionary", "English only; Spanish if the UI language decision changes"],
    ["April 2026", "Category level picked from a list in case steps", "Input steps with category"],
    ["April 2026", "Multiple catalogs per case type", "ZCMP primary Regulatory + additional Customer & Account; corrects 5.0.0H (additional catalogs on active types)"],
    ["May 2026", "Case types and cases in change project", "Transport DEV → TEST → PRD with dependencies"],
    ["May 2026", "Data retention by case type", "Regulatory types longer (5.0.0NA)"],
    ["May 2026", "Copy sub-case keeping the parent link", "ZINC – copy a child case for the next caller"],
    ["July 2026", "Auto-complete conditions for Input steps", "ZADJ leak details; ZWQL intake (type + symptoms)"],
    ["July 2026 (restricted)", "Delete e-mail attachments when creating sub-cases / copies", "Customer documents not duplicated – ticket"],
    ["August 2026", "Auto-trigger for the approval step", "ZADJ / ZCOL auto-submitted; ZCMP manual"],
    ["October 2026", "Business Information Extraction for case type (Gen AI, e-mail-to-case)", "Alternative to ML model (AI design 02) – AI decision; default e-mail channel fixes the type"],
], [1.3, 2.9, 2.8], size=6.0)
D.table(["Role", "Default case type"], [
    ["Z_CSR (contact centre, walk-in)", "ZBIL"],
    ["Billing", "ZADJ"],
    ["Credit & Collections", "ZCOL"],
    ["Metering & AMI / Field Dispatch", "ZFLD"],
    ["Water Quality", "ZWQL"],
    ["Cross-Connection", "ZBKF"],
    ["Engineering / New Service", "ZNSV"],
    ["Supervisors", "ZCMP"],
], [3.5, 3.5], size=6.4)
D.table(["Type", "Lock while awaiting approval", "Auto-submit approval step"], [
    ["ZADJ", "On", "On (bands, 5.0.0D)"],
    ["ZCOL (medical hold)", "On", "On"],
    ["ZCMP (formal response)", "On", "Off – supervisor submits after review"],
], [2.0, 2.5, 2.5], size=6.4)
D.body("ZCMP primary catalog Regulatory, additional catalog Customer & Account; case types, schemas, forms, rule tables (and party schema with ticket, 5.0.0OA) transported by change project, manual re-build only as fallback; changes to active types as new versions through change control (open cases keep their version, TT-7); ZINC next caller via copy sub-case (parent link kept, party determination per 5.0.0OA); e-mail attachments deleted in quick create when copying (ticket).", "Rules:")
D.body("1) 5.0.0H corrected – only the primary catalog is fixed at draft. "
       "2) Check what stays editable on a locked case awaiting approval, e.g. notes (TT-16). "
       "3) Auto-complete conditions must be precise or steps complete too early. "
       "4) Role default does not replace choosing the right type – wrong-type correction stays Z8 + new case (5.0.0Q). "
       "5) Change-project transport needs catalogs, schemas, service levels, forms and code lists first or together – agree the order. "
       "6) Business Information Extraction sends e-mail content to Gen AI – privacy review first.", "Review points:")
D.table(["ID", "Use case (TY11–TY15 in 5.0.0Q)", "Handling"], [
    ["TY16", "CSR clicks New case", "ZBIL pre-selected"],
    ["TY17", "Leak adjustment above threshold", "Approval auto-submitted; case locked until decided"],
    ["TY18", "Agent changes the amount after submission", "Blocked"],
    ["TY19", "Formal complaint about a billing error", "ZCMP with additional Customer & Account category"],
    ["TY20", "Leak details captured", "Input step auto-completed"],
    ["TY21", "Next caller for the same main break", "Copy sub-case; parent kept; attachments not copied"],
    ["TY22", "ZADJ change moved DEV → TEST", "Change project with dependencies"],
    ["TY23", "Back-office user opens a case", "Case-flow panel collapsed (if decided)"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["7", "Default case type per role", f"{AS} Cases / role settings"],
    ["8", "Lock cases awaiting approval: ZADJ, ZCOL, ZCMP", "Case Type › General Settings"],
    ["9", "Auto-trigger approval step: ZADJ, ZCOL on; ZCMP off", "Case Flow › Approval step"],
    ["10", "Additional catalog Customer & Account on ZCMP", "Case Type › Catalogs"],
    ["11", "Auto-complete conditions on Input steps (ZADJ, ZWQL)", "Case Flow"],
    ["12", "Case-flow panel default; translation dictionary only if Spanish", "Case Type settings"],
    ["13", "ZINC copy sub-case; attachment deletion in quick create (ticket)", "Case Type / SAP"],
    ["14", "Change-project transport order for case types and dependencies", "Transport plan"],
    ["15", "5.0.0H catalog rule corrected", "This guide"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["TT-15", "New case as CSR / Billing / Water Quality", "ZBIL / ZADJ / ZWQL"],
    ["TT-16", "Submit ZADJ approval; edit amount, add note", "Amount locked; note behaviour recorded"],
    ["TT-17", "ZADJ reaches the approval step", "Auto-submitted"],
    ["TT-18", "ZCMP with a Customer & Account category", "Selectable"],
    ["TT-19", "Fill leak details", "Input step auto-completed"],
    ["TT-20", "Copy a ZINC sub-case", "Parent link kept; attachments removable"],
    ["TT-21", "Transport ZADJ by change project", "Type, flow and references intact"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Default case type per role", "BPD-03"],
    ["Lock and auto-submit per approval type", "BPD-03 / BPD-07"],
    ["ZCMP additional catalog", "BPD-03 / BPD-08"],
    ["Case-flow panel default state", "BPD-03"],
    ["Change-project transport order", "Transport plan"],
    ["Business Information Extraction for case type", "AI decision / Privacy"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0R Worked example – number ranges", 3)
D.body("A number range supplies the display ID of new records (Solution Guide §33, §14.1.1.2, §19.3.2, §37.1.4). Utilities objects, ID map and tenant refresh in 5.0.0RA.")
D.table(["Item", "Rule"], [
    ["Where", "Per object, no central menu: Business Partners › Number Range; Case Types › View/edit number range table (shared or per type); Products › Number Range for Products. Service orders, tasks etc. not described – check in the tenant"],
    ["Fields", "From, To, Current Value"],
    ["Automatic", "+1 from current value; current value moves in offset / buffer blocks – gaps possible"],
    ["Manual", "Possible (user enters the number)"],
    ["Warning", "Changing a range already in use can cause errors – size generously"],
    ["Data import", "Accounts / individual customers: give the ID or the range draws one; case template has no Case ID – migrated cases get new SC V2 numbers"],
    ["Per tenant", "Configured per tenant – DEV / TEST / PRD overlap unless set differently"],
], [1.2, 5.8], size=6.4)
D.table(["Object", "Proposal", "Why"], [
    ["BPs created in SC V2 (move-in wizard, new contact)", "Aligned with S/4: S/4 assigns the number, or the SC V2 range is a reserved block in S/4's external range", "One BP number for agents and S/4 users – ownership agreed in BPD-01 (standard BP replication)"],
    ["Replicated S/4 BPs", "S/4 number kept as SC V2 ID", "Same ID in both systems"],
    ["Cases", "One shared range for all 16 types, e.g. 1000000–9999999", "Simple; ~9 M headroom; type visible on the case"],
    ["Case IDs vs CRM 7.0", "Start above the highest CRM 7.0 case number (or a clearly different pattern)", "No confusion during hypercare"],
    ["Migrated cases", "New SC V2 number; CRM number in extension field 'Legacy case ID' (searchable, 4.14)", "Import template has no Case ID"],
    ["Service orders", "If configurable: own range, distinct from cases", "Customers and crews quote order numbers"],
    ["DEV / TEST / PRD", "Same design; optional different start in TEST (e.g. 9000000)", "Test numbers recognisable"],
], [1.8, 3.0, 2.2], size=6.4)
D.body("1) BP number ownership is the main decision – recommendation S/4 owns the number (or reserved block); check what BP replication supports. "
       "2) Contract account and premise numbers are owned by S/4; since July 2026 SC V2 also has number ranges for contract accounts and premises – use per 5.0.0RA (unset or aligned with a reserved S/4 external interval). "
       "3) Gaps are normal (buffer) – state in regulatory reporting notes. "
       "4) Never change a range in use – size for 10+ years (e.g. 150,000 cases / year → 1.5 M fits 7 digits). "
       "5) Letters, e-mails and the SEW portal show the case ID – check format. "
       "6) Manual numbering not used.", "Review points:")
D.table(["ID", "Use case", "Number range"], [
    ["NR01", "Agent creates a case", "Next number from the shared range"],
    ["NR02", "Customer quotes case number from an e-mail", "Global Search by case ID (4.14)"],
    ["NR03", "New customer in the move-in wizard", "BP number per ownership decision; same in S/4"],
    ["NR04", "S/4 BP replicated", "S/4 number kept"],
    ["NR05", "Migrated CRM case", "New number; CRM number in Legacy case ID"],
    ["NR06", "Old CRM number quoted in hypercare", "Found via Legacy case ID"],
    ["NR07", "Test e-mail from TEST", "9xxxxxx shows it is a test"],
    ["NR08", "Auditor sees gaps", "Buffer behaviour documented"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Decide BP number ownership; check against BP replication", "BPD-01 (BP replication)"],
    ["2", "From / To / Current Value per decision; check against S/4 BP number range intervals (S/4 team)", f"{AS} Business Partners › Number Range"],
    ["3", "In template type ZTPL create the shared case range (e.g. 1000000–9999999 or above CRM max); copied types inherit it", "Case Types › View/edit number range table (5.0.0H / Q)"],
    ["4", "Service orders: check for a number range setting; if present, separate range", "TEST"],
    ["5", "Extension field Legacy case ID on Case, searchable", "Extensibility (6.1) / 4.14"],
    ["6", "TEST tenant: different start (optional)", "TEST"],
    ["7", "Check case ID display in letters, portal, e-mail templates", "4.5 / SEW"],
    ["8", "Document ranges in build tracker; changes via change control", "Governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["NRT-1", "Cases of 3 different types", "One shared range"],
    ["NRT-2", "Many cases (load test)", "Gaps documented; no duplicates"],
    ["NRT-3", "New BP in move-in wizard", "Same number in SC V2 and S/4"],
    ["NRT-4", "Replicated S/4 BP", "S/4 number"],
    ["NRT-5", "Migrated case", "New number + Legacy case ID"],
    ["NRT-6", "Global Search by legacy ID", "Found"],
    ["NRT-7", "Case number in letter / e-mail / portal", "Displayed correctly"],
    ["NRT-8", "Account import without ID", "Number drawn from range"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["BP number ownership (S/4 or reserved block)", "BPD-01 / integration"],
    ["Case range start value and digits", "BPD-03"],
    ["Shared vs per-type range (shared recommended)", "BPD-03"],
    ["Service-order range", "After tenant check"],
    ["TEST start value", "Build"],
    ["Legacy case ID field", "Data migration"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0RA Number ranges – utilities objects, ID map and tenant refresh", 3)
D.table(["Item", "Rule (SAP Help 'Number Range in Utilities', July 2026)"], [
    ["Number Range in Utilities", "All Settings › Utilities › Premise or Contract Account → select the number range and define it (From / To / Current Value)"],
    ["Purpose (inference)", "Numbers for contract accounts / premises created in SC V2 (move-in, new premise); interplay with S/4 numbering not described – verify in TEST"],
], [1.6, 5.4], size=6.4)
D.body("S/4 stays the number owner for contract accounts and premises (billing, dunning, payments, IVR and portal use the S/4 number). If TEST shows the SC V2 ID is only an internal display ID and the S/4 number is shown / searched, leave the SC V2 range unset; if SC V2 proposes the number to S/4 (external numbering), define it identical to an S/4 external interval reserved for SC V2 (S/4 FI-CA / IS-U team), as for BPs in 5.0.0R. Premises are normally created in S/4 – the premise range only matters if SC V2 premise creation comes into scope.", "Contract account and premise:")
D.table(["ID", "Owner", "Format (proposal / S/4 standard)", "Who quotes it"], [
    ["Business partner", "S/4 (5.0.0R)", "10 digits", "Agents / back office"],
    ["Contract account", "S/4", "12 digits", "Customer (bill, portal, IVR) – main search key"],
    ["Premise", "S/4", "10 digits", "Field / back office"],
    ["Case", "SC V2 shared range", "7 digits above CRM maximum", "Customer (e-mails, letters, portal)"],
    ["Legacy CRM case", "CRM 7.0", "As migrated", "Customer during hypercare"],
    ["SC V2 service order", "SC V2 (if range exists)", "Separate range", "Agents"],
    ["S/4 service / PM order", "S/4", "S/4 range", "Back office / Field"],
    ["Clevest work order", "Clevest", "Clevest", "Crews"],
    ["Letter / correspondence", "S/4 FI-CA correspondence", "S/4", "Printed on letters (4.5.2B)"],
], [1.6, 1.6, 1.8, 2.0], size=6.2)
D.body("Customers are asked for the contract account number first (IVR / portal pass it, PC01); the case number is quoted in every e-mail and letter; customer-facing texts show only case and contract account numbers, never internal order numbers; Global Search finds a case by case ID, legacy ID and contract account (4.14).", "Rules:")
D.body("A TEST refresh from PRD brings PRD current values – reset TEST ranges to the TEST start (9xxxxxx) after each refresh (refresh checklist); ranges are not transported by change project – set per tenant from the build tracker; replicated contract accounts / premises carry the S/4 number and must not draw from the SC V2 range (NRT-10); migrated cases get a new number + Legacy case ID (5.0.0R).", "Tenant refresh and import:")
D.body("1) Test what the SC V2 contract account / premise range controls before deciding (NRT-9). "
       "2) Reserved S/4 external intervals for BP / contract account if SC V2 assigns numbers. "
       "3) Number-range resets in the refresh checklist. "
       "4) Check the CRM case maximum – start at 2,000,000 or use 8 digits if needed. "
       "5) IVR / portal validate the 12-digit contract account format – keep consistent with S/4.", "Review points:")
D.table(["ID", "Use case (NR01–NR08 in 5.0.0R)", "Handling"], [
    ["NR09", "Move-in creates a new contract account", "S/4 number; same in SC V2 (per TEST result)"],
    ["NR10", "Caller gives the contract account number from the bill", "Search by contract account"],
    ["NR11", "Customer quotes a Clevest work-order number", "Agent finds the case via service order / S/4 order link"],
    ["NR12", "TEST refreshed from PRD", "Ranges reset to the TEST start"],
    ["NR13", "Premise replicated from S/4", "S/4 number kept; no SC V2 range draw"],
    ["NR14", "Letter shows case and contract account numbers", "Matches SC V2 / S/4"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["9", "Test contract account / premise range behaviour (move-in, replication)", "TEST"],
    ["10", "Leave unset or align with a reserved S/4 external interval", f"{AS} Utilities › Contract Account / Premise › Number Range"],
    ["11", "ID map in the build tracker and agent quick-reference card", "Build tracker / training"],
    ["12", "Reset TEST number ranges after a tenant copy", "Refresh checklist"],
    ["13", "Templates, letters and portal show only case and contract account numbers", "4.3.3 / 4.5"],
    ["14", "5.0.0R review point 2 corrected", "This guide"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["NRT-9", "Move-in creating a contract account", "Same number in SC V2 and S/4; SC V2 range behaviour recorded"],
    ["NRT-10", "Replicate a premise / contract account from S/4", "S/4 number; SC V2 current value unchanged"],
    ["NRT-11", "Global Search by contract account, case ID, legacy ID", "All found"],
    ["NRT-12", "After a TEST refresh", "Ranges reset; new cases 9xxxxxx"],
    ["NRT-13", "E-mail / letter templates", "Only case and contract account numbers"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Use of the SC V2 contract account / premise range", "BPD-02 after NRT-9"],
    ["Reserved S/4 external intervals", "S/4 FI-CA / IS-U team"],
    ["Case range start / digits after checking the CRM maximum", "BPD-03 / data migration"],
    ["Refresh checklist owner", "Basis / build team"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0S Worked example – business units", 3)
D.body("In the Solution Guide 'business unit' means org units from the organizational structure (§8.1, §19.3.2, §24, §25). They appear in three places (2025–2026 features, unit matrix and team change governance in 5.0.0SA):")
D.table(["Where", "What it does", "Rule"], [
    ["Case type creation", "Which units can use the case type", "Chosen at creation; change later and sub-unit inheritance not documented – verify"],
    ["Forms / Business Documents (admin)", "Only admins in those units can edit in Settings", "Empty = all admins with Forms access"],
    ["Access restriction rules (business roles)", "Data visibility: My Service Organization, My Organizational Unit, Specific Organizational Unit, Employee / Reporting to Me …", "Per business service (§13.2); for accounts / individual customers org-unit restriction only where Trusted Authorization Unit is filled (adaptation)"],
], [1.8, 2.5, 2.7], size=6.4)
D.body("Company on top; one service organization (no stacking); service units below without interrupting the Service function; child validity within parent; deletion is logical (stays on old records, not selectable); one primary unit per employee; managers see subordinates' data.", "Org structure rules (§8.1):")
D.body("Org units from 2.3: Company, one Service Organization, technical Sales Organization (service-order sales area), nine service units (CSC, Billing, Credit & Collections, Metering & AMI, Field Services Dispatch, Water Quality, Cross-Connection Control, Engineering / New Service, Supervisors).", "Scope:")
D.table(["Case type", "Business units", "Why"], [
    ["ZBIL, ZHBL, ZADJ, ZPAY, ZCOL, ZMOV, ZACC, ZMTR, ZFLD, ZNSV, ZWQL, ZBKF, ZCMP, ZTPJ, ZINC", "Service Organization (all units) – or all nine units if not inherited", "CSC creates almost all types during calls; back office creates follow-ups"],
    ["ZBPM Back-office exception", "Billing, Credit & Collections (+ integration user)", "Created by S/4 events (D4), not by agents"],
    ["ZTPL template", "None / admin unit only", "Never used by agents (5.0.0H)"],
], [2.4, 2.4, 2.2], size=6.4)
D.body("Empty (all SC V2 admins) for go-live; optionally ZNN_FRM_WQ / BKF restricted to Water Quality / Cross-Connection admins if they maintain their own forms.", "Forms admin access:")
D.table(["Role", "Restriction (proposal)", "Effect"], [
    ["Z_CSR, Z_SUPERVISOR", "My Service Organization", "All cases visible – CSC answers calls on any case"],
    ["Back-office roles", "My Service Organization (recommended) or My Organizational Unit", "Own-unit restriction hides other teams' cases – privacy vs harder hand-offs"],
    ["Accounts / individual customers", "No org-unit restriction (no Trusted Authorization Unit)", "All customers visible; sensitive data protected by case / attachment restrictions (4.7)"],
], [1.8, 2.6, 2.6], size=6.4)
D.body("1) Inheritance: if the Service Organization does not include sub-units, select all nine on every type – test on ZTPL first. "
       "2) If business units cannot be changed after creation, a new team needs a new version / copy of every type – Service Organization is future-proof if inherited. "
       "3) With one service org, My Service Organization = everything; My Organizational Unit for back office needs reporting-line managers and a clear hand-off. "
       "4) Supervisors must be managers of the units they supervise, not only members of 'Supervisors'. "
       "5) Valid From before the go-live data load; never backdate a child before its parent. "
       "6) Integration user (ZBPM) needs a role that allows creating ZBPM.", "Review points:")
D.table(["ID", "Use case", "Effect"], [
    ["BU01", "CSC agent creates ZWQL during a call", "Allowed"],
    ["BU02", "Agent tries to create ZBPM", "Type not offered"],
    ["BU03", "S/4 event creates ZBPM", "Integration user allowed"],
    ["BU04", "Billing clerk opens a Field case", "Visible (My Service Org) or hidden (My Org Unit)"],
    ["BU05", "New team 'Conservation' in 2027", "Added under service org; types reachable if inherited"],
    ["BU06", "Supervisor sees team cases", "Manager of the unit"],
    ["BU07", "Water Quality admin edits WQ form", "Allowed if form business unit = Water Quality"],
    ["BU08", "Team dissolved", "Logically deleted; old cases keep it"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Check 2.3 units, functions (Service on every service unit), validity, addresses", f"{AS} Company › Organizational Structure"],
    ["2", "Primary unit per employee; supervisors as managers of their units", "Org unit › Employees / Managers"],
    ["3", "Test business-unit selection on ZTPL (Service Org only vs all units; inheritance)", "Case Types"],
    ["4", "Set business units per table when copying types", "Case Types (5.0.0H / Q)"],
    ["5", "Business Units tab empty or restricted", "Forms / Business Documents"],
    ["6", "Restriction rules per business service (Case, Service Order, Contract Account, Premise, Accounts / Individual Customers)", "Business roles (2.4)"],
    ["7", "Integration user role allowed to create ZBPM", "Business roles"],
    ["8", "Org changes with valid-from dates; new units checked against case types and roles", "Governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["BUT-1", "Type with Service Org only; CSC user creates a case", "Works (inherited) or not (select units)"],
    ["BUT-2", "CSC user creates ZBPM", "Not offered"],
    ["BUT-3", "Integration creates ZBPM", "Created"],
    ["BUT-4", "Billing user opens Field case (My Org Unit)", "Hidden, or visible with My Service Org"],
    ["BUT-5", "Supervisor as manager", "Sees subordinates' cases"],
    ["BUT-6", "Change business units on an active type", "Possible or new version needed (recorded)"],
    ["BUT-7", "Admin outside Water Quality edits WQ form", "Blocked (if restricted)"],
    ["BUT-8", "Logically delete a test unit", "Old cases show it; not selectable"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Case types per business unit (ZBPM restricted)", "BPD-03"],
    ["Service Org vs all units", "After BUT-1 / BUT-6"],
    ["Back-office visibility: My Service Org or My Org Unit", "Role design / Privacy"],
    ["Supervisors as managers", "BPD-03"],
    ["Form admin restriction", "Build"],
    ["Trusted Authorization Unit (not used)", "Role design"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0SA Business units – 2025–2026 features, unit matrix and team change governance", 3)
D.table(["Release", "Feature", "Apply to"], [
    ["July 2025", "Org-unit-based access in service objects", "Service orders: My Service Organization for all; no own-unit restriction at go-live"],
    ["October 2025 (restricted) / February 2026", "E-mail access by channel organization", "collections@ → Credit & Collections only (4.3, EM03); other mailboxes → Service Organization"],
    ["April 2026", "Language property for org-unit names (integration template)", "English; only if org units are integrated (not planned)"],
    ["August 2026", "Org units from SAP CRM (CRM integration)", "Not used – org units built in SC V2 (2.3); no CRM org units at migration"],
    ["August 2026", "Secondary org units in case party processing (team role)", "Cross-trained staff work both queues (5.0.0OA / MA); effect on My Organizational Unit to verify (BUT-11)"],
    ["September 2026", "Non-reporting-line org units in Sales Data value help", "Technical sales area only – no impact"],
    ["October 2026", "Change project keeps target-tenant role restrictions (Specific Org Unit / Employee)", "PRD-specific rules maintained in PRD, not overwritten by transports; documented in build tracker"],
], [1.5, 2.7, 2.8], size=6.0)
D.table(["Service unit", "Case types created", "Routing team (5.0.0M)", "Mailbox / channel org", "Approvals (manager)", "Visibility"], [
    ["CSC", "All except ZBPM", "CSC queue", "customerservice@", "CSC supervisor", "My Service Org"],
    ["Billing", "ZHBL, ZADJ, ZBPM, ZBIL", "Billing", "billing@ (if separate)", "Billing manager (ZADJ bands)", "My Service Org"],
    ["Credit & Collections", "ZPAY, ZCOL, ZTPJ, ZBPM", "Credit & Collections", "collections@ (restricted)", "C&C manager (medical hold)", "My Service Org"],
    ["Metering & AMI", "ZMTR, ZFLD (AMI)", "Metering", "–", "–", "My Service Org"],
    ["Field Services Dispatch", "ZFLD, ZINC", "Field Dispatch", "–", "–", "My Service Org"],
    ["Water Quality", "ZWQL", "Water Quality", "waterquality@", "–", "My Service Org"],
    ["Cross-Connection", "ZBKF", "Cross-Connection", "backflow@", "–", "My Service Org"],
    ["Engineering / New Service", "ZNSV", "Engineering", "–", "–", "My Service Org"],
    ["Supervisors", "ZCMP", "Supervisors", "–", "CS manager (ZCMP response)", "My Service Org + team reports"],
], [1.2, 1.3, 1.1, 1.2, 1.2, 1.0], size=5.8)
D.body("Mailbox names as in 4.3; final per BPD-02.")
D.body("New team (e.g. Conservation 2027) – one change ticket: org unit with valid-from date, Service function, manager, employees (primary / secondary), routing rule row, queue, case types (if not inherited, 5.0.0S review point 1), mailbox and channel org, reports. Team merge or dissolve: re-route open cases first, then logically delete the unit (history kept), update routing tables (versioned, 5.0.0QA) and approvals along the reporting line. Employee moves: primary unit changed with valid-from date; open cases stay with the processor, supervisors reassign if needed.", "Team change governance:")
D.body("Org structure built per tenant (or imported) from the same 2.3 source file – not transported by change project (verify against current change-project scope); PRD-specific Specific Organizational Unit restrictions maintained in PRD and preserved since October 2026.", "Transport and tenants:")
D.body("1) If secondary units count for My Organizational Unit, cross-trained staff see both teams' cases – no impact while My Service Org is used everywhere. "
       "2) Service orders stay open for all at go-live; restrict only for a privacy need. "
       "3) CRM org-unit replication stays off in the migration scope (2.6 / cutover). "
       "4) DEV / TEST / PRD org structures must match – load from the same file and compare. "
       "5) collections@ restriction hides these e-mails from CSC – hand-off via case only; confirm with CSC (BPD-02).", "Review points:")
D.table(["ID", "Use case (BU01–BU08 in 5.0.0S)", "Handling"], [
    ["BU09", "Cross-trained CSC agent also works the Billing queue", "Secondary org unit Billing; Assign to Me on both"],
    ["BU10", "CSC agent tries to read a collections@ e-mail", "Not visible; case visible"],
    ["BU11", "Field service order viewed by Billing", "Visible (My Service Org)"],
    ["BU12", "Conservation team created in 2027", "Governance checklist, one change ticket"],
    ["BU13", "Billing and Credit & Collections merged", "Open cases re-routed; unit logically deleted"],
    ["BU14", "DEV → PRD transport", "PRD Specific Org Unit restrictions kept"],
    ["BU15", "CRM migration", "No CRM org units replicated"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["9", "Business unit matrix (units × case types × routing × mailbox × approvals × visibility)", "Build tracker"],
    ["10", "Secondary org units for cross-trained staff", "Org unit › Employees (5.0.0OA / MA)"],
    ["11", "Service order access per business service: My Service Organization", "Business roles (2.4)"],
    ["12", "Channel organization on collections@", "4.3"],
    ["13", "Load org structure from the same file in DEV / TEST / PRD; compare", "Build / cutover"],
    ["14", "Document PRD-specific restrictions; check after each transport", "Build tracker"],
    ["15", "Team-change checklist", "Change control"],
    ["16", "CRM org-unit replication off", "Migration scope"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["BUT-9", "User with secondary unit Billing", "Assign to Me on Billing queue works"],
    ["BUT-10", "CSC user opens a collections@ e-mail", "Not visible"],
    ["BUT-11", "Secondary unit and My Organizational Unit restriction (test role)", "Behaviour recorded"],
    ["BUT-12", "Billing user opens a Field service order", "Visible"],
    ["BUT-13", "Transport DEV → PRD with a PRD-only Specific Org Unit rule", "Rule kept"],
    ["BUT-14", "Compare org structures DEV / TEST / PRD", "Identical"],
    ["BUT-15", "Dissolve a test unit with open cases", "Checklist; cases re-routed first"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Business unit matrix", "BPD-03"],
    ["Secondary org units – who and which teams", "BPD-03 / HR"],
    ["Service-order visibility", "Role design"],
    ["collections@ restriction accepted by CSC", "BPD-02"],
    ["Team-change checklist owner", "Change board"],
    ["CRM org-unit replication off", "Data migration"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0T Worked example – distribution channels, divisions and sales area", 3)
D.body("A distribution channel is the sales-area element 'how goods or services reach the customer' (Solution Guide §8.4–8.5, §8.1.5, §8.3.4, §14.3.9, §22.1.9).")
D.table(["Item", "Rule"], [
    ["Configure", "Settings › Company › Distribution Channel (code, description); Company › Divisions"],
    ["Sales area", "Sales organization + distribution channel + division – on sales / service documents (service orders, quotes), account / individual customer sales data, employee sales responsibility"],
    ["Restrictions", "Sales Data Restriction on a sales org; role rules My Sales Data / Distribution Chains of My Sales Orgs; Code List Restrictions with control field distribution channel"],
    ["Integration", "Service orders carry the sales area to S/4; org model Legacy (default – S/4 org IDs mapped via Organizational Center ID) or Enterprise (iFlow parameter true); no org replication from S/4 – ID mapping manual or by Data Import; channel / division via value mapping"],
    ["Not the same as", "Utilities divisions (S/4 IS-U water, wastewater … on installations / contracts) – shown in Premise / Contract Account from S/4 data; premise services only for division categories 01, 02, 03, 91 – see 5.0.0U"],
], [1.3, 5.7], size=6.4)
D.body("Technical only – no pricing, sales orders or quotes in SC V2; the channel exists so service orders (and BP sales data if replicated) carry a valid S/4 sales area.", "Scope:")
D.table(["Item", "Proposal", "Why"], [
    ["Distribution channel", "One code mirroring S/4 service-order sales area (e.g. 10 Direct – confirm with S/4 team)", "Valid sales area"],
    ["Division (SD)", "One code mirroring S/4 (e.g. 00 cross-division or S/4 service division)", "Valid sales area"],
    ["Sales organization", "Technical Sales Org (2.3) mapped to S/4 sales org", "Valid sales area"],
    ["Sales area on service orders", "Defaulted single combination; agents never choose", "No business meaning for agents"],
    ["BP sales data", "Only if BP replication brings customer sales areas or S/4 needs them for service orders", "Check with the standard BP replication"],
    ["Employee sales responsibility", "Not used", "No sales process"],
    ["Sales Data Restriction / My Sales Data / code-list restriction by channel", "Not used", "One channel; access by service org (5.0.0S)"],
    ["Utilities divisions (water / wastewater)", "From S/4; check division categories so premise services display", "Display rule 01 / 02 / 03 / 91"],
    ["Library access by sales area", "Not used (4.12)", "—"],
], [1.9, 3.1, 2.0], size=6.4)
D.body("1) Values must equal S/4 or service-order replication fails / uses the wrong sales area – take them from the S/4 service-order configuration. "
       "2) Confirm the S/4 org model; set the iFlow parameter; ID mapping manually or by Data Import. "
       "3) Check how a service order from a case gets its sales area – if not defaulted, customer sales data or employee sales responsibility may be needed (DCT-1). "
       "4) Water / wastewater divisions need categories the add-on recognises, or the premise services tile stays empty. "
       "5) One channel and one division – a second only if S/4 genuinely needs two sales areas.", "Review points:")
D.table(["ID", "Use case", "Effect"], [
    ["DCH01", "Service order from a leak case", "Sales area defaulted, replicated to S/4"],
    ["DCH02", "S/4 service order created", "Same sales area; no mapping error"],
    ["DCH03", "Premise shows water and wastewater services", "Utilities divisions from S/4 recognised"],
    ["DCH04", "Second channel created by mistake", "Not offered to agents; governance"],
    ["DCH05", "BP replicated with S/4 sales data", "Sales area matches SC V2 values"],
    ["DCH06", "Org model check", "iFlow parameter and ID mapping correct"],
], [0.6, 2.8, 3.6], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Get S/4 sales org, channel, division for service orders; confirm org model", "S/4 team"],
    ["2", "Create the one channel (same code as S/4)", f"{AS} Company › Distribution Channel"],
    ["3", "Create the one division (same code as S/4)", f"{AS} Company › Divisions"],
    ["4", "Technical Sales Organization with Sales Organization function", "Organizational Structure (2.3)"],
    ["5", "S/4 org IDs ↔ Organizational Center IDs (Legacy) or Enterprise mapping; Data Import for bulk", "Integration › ID Mapping"],
    ["6", "Channel and division under the 'Integration with SAP S/4HANA' child group", "Value Mapping (7.3)"],
    ["7", "Enterprise Organizational Model parameter as S/4", "Service-order iFlow"],
    ["8", "Test sales-area defaulting; add customer sales data or employee sales responsibility only if needed", "TEST"],
    ["9", "Confirm S/4 division categories for water / wastewater", "S/4 team"],
    ["10", "Do not configure Sales Data Restriction, My Sales Data rules or code-list restrictions by channel", "—"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["DCT-1", "Service order from a case", "Sales area filled; no agent input"],
    ["DCT-2", "Replicate to S/4", "Right sales area in S/4"],
    ["DCT-3", "Wrong mapping (negative, TEST)", "Error visible in message monitoring"],
    ["DCT-4", "BP with S/4 sales data", "Sales area matches"],
    ["DCT-5", "Premise with water + wastewater", "Both services shown"],
    ["DCT-6", "Org model parameter", "Matches S/4; org IDs correct"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["S/4 sales org / channel / division values", "S/4 team"],
    ["Org model (Legacy / Enterprise)", "Integration"],
    ["Customer sales data needed", "After DCT-1"],
    ["Utilities division categories", "S/4 team"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0U Worked example – divisions (utilities and sales)", 3)
D.body("Two different concepts share the name. For the client the utilities divisions (water, sewer, solid waste) matter far more than the technical sales division.")
D.table(["", "Sales division (Company › Divisions)", "Utilities division (S/4 IS-U)"], [
    ["What", "Part of the sales area (sales org + channel + division)", "Service type on installations, contracts, payment plans – water, sewer, solid waste"],
    ["Configured in", "SC V2 Settings › Company › Divisions (§8.5)", "S/4 customising (division + division category); SC V2 only displays it"],
    ["Use", "Technical only – one code from S/4 for service orders (5.0.0T)", "Core – shows which services a premise / customer has"],
], [1.0, 2.8, 3.2], size=6.4)
D.table(["Where", "Behaviour", "SG"], [
    ["Premise › Services", "Division icon, Installation ID, service status per service", "§30.5"],
    ["Contract account › Contracts", "Contract division, move-in date", "§30.4"],
    ["Payment / installment / budget billing plans", "Shown by division", "§30.4"],
    ["Move-in / move-out / transfer wizard", "Services step lists only installations with division category 01, 02, 03 or 91", "§30.5.8"],
    ["Case", "No standard field – project extension field Division (6.1 / EX01)", "—"],
], [2.0, 4.2, 0.8], size=6.4)
D.table(["Topic", "Proposal", "Reference"], [
    ["Move wizard services step", "Water (category 03) shown; sewer / solid waste only if their categories are 01 / 02 / 03 / 91 – else G13 (contingent)", "G13 (contingent)"],
    ["G13 (contingent) options", "A: response exit adds sewer / solid-waste installations; B: S/4 determination moves them in with water – recommendation B if S/4 can do it (no SC V2 development)", "Enhancement FS / TDD"],
    ["Interim / fallback", "Back office adds sewer / solid-waste contracts in S/4 after the move (Z1, ZMOV)", "5.0.0M"],
    ["Case field Division", "Code list water / sewer / solid waste / all; agent fills (derivation from premise to verify); routing, analytics, search filter", "6.1, 4.14"],
    ["Routing by division", "Only if a team is division-specific (e.g. solid waste → third party / ZTPJ)", "5.0.0A"],
    ["Service levels", "Not by division", "5.0.0L"],
    ["Payment arrangements", "Shown by division – agents explain water vs sewer charges", "Customer Hub"],
    ["Analytics", "Cases by division", "10.12"],
    ["Sales division", "One technical code", "5.0.0T"],
], [1.7, 4.0, 1.3], size=6.2)
D.body("1) Division categories decide wizard behaviour – get S/4 division → category early; G13 (contingent) only if sewer / solid waste fall outside 01 / 02 / 03 / 91 (SAP confirmation open). "
       "2) Solid waste may be a City service billed by the waterworks – confirm ownership of complaints (ZTPJ / third party) and whether they belong in SC V2. "
       "3) Do not mix the two concepts – 'Division' on a case means the utilities division. "
       "4) Automatic derivation of the Division field needs an extension / mashup call – manual at go-live. "
       "5) HRSD wastewater charges – confirm whether they appear as a division on contracts.", "Review points:")
D.table(["ID", "Use case", "Division effect"], [
    ["DV01", "Move-in at premise with water + sewer + solid waste", "All three moved in (category shown, G13 (contingent) or S/4 determination)"],
    ["DV02", "Agent views premise services", "Icons per division with status"],
    ["DV03", "Question about sewer charges", "Sewer contract in contract account; plan by division"],
    ["DV04", "Solid-waste pickup complaint", "Division solid waste → routed per decision"],
    ["DV05", "Move-out", "All divisions ended"],
    ["DV06", "Complaints by division report", "Analytics on Division field"],
    ["DV07", "Service order for a water leak", "Sales division (technical) on order; utilities division water on case"],
    ["DV08", "Unrecognised division category", "Not in wizard; back office completes in S/4"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Document divisions and division categories; send to SAP for confirmation (G13 contingent)", "S/4"],
    ["2", "Decide G13 (contingent): not needed / A / B", "BPD-02"],
    ["3", "Extension field Division on Case (code list; searchable / filterable within budget)", "6.1 / 4.14"],
    ["4", "Division column in routing only if a division-specific team exists", "5.0.0A"],
    ["5", "Check services step with each division in TEST", f"{AS} Utilities › Move Processes"],
    ["6", "Division as dimension in Case Insights / custom stories", "Analytics (10.12)"],
    ["7", "One technical sales division", "5.0.0T"],
    ["8", "What a division is; services step; fallback", "Training"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["DVT-1", "Move-in, water only", "Water listed and moved in"],
    ["DVT-2", "Move-in, water + sewer + solid waste", "All moved in (or gap documented)"],
    ["DVT-3", "Move-out, 3 divisions", "All ended"],
    ["DVT-4", "Premise services tile", "All divisions with status"],
    ["DVT-5", "Payment plan by division", "Shown per division"],
    ["DVT-6", "Case with Division solid waste", "Routed / reported correctly"],
    ["DVT-7", "Analytics by division", "Counts match"],
    ["DVT-8", "Unrecognised category (TEST data)", "Fallback works"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["S/4 division codes and categories", "S/4 team"],
    ["G13 (contingent): not needed / A / B", "After SAP confirmation"],
    ["Solid-waste ownership and routing", "BPD-03"],
    ["Case Division field: manual or derived", "BPD-03"],
    ["HRSD wastewater representation", "BPD-02 / billing"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0V Worked example – sales organization (technical)", 3)
D.body("A sales organization is an org unit with the Sales Organization function – the top of a sales hierarchy (Solution Guide §8.1.1–8.1.2, §8.1.5).")
D.table(["Rule", "Detail"], [
    ["Place", "Directly below the Company, parallel to the Service Organization; sales and service organizations cannot be stacked; SAP recommends one of each"],
    ["Required for", "All sales-relevant master data and pricing; the sales area (sales org + channel + division) is on sales and service documents incl. service orders"],
    ["Below it", "Sales units; do not interrupt the Sales function"],
    ["Restrictions", "Sales Data Restriction tab (allowed channel / division); role rules My Sales Organization, My Sales Data, Sales Areas of My Sales Orgs"],
    ["Validity", "Valid From / To inside the Company's validity; logical deletion"],
    ["Integration", "Service orders: S/4 sales org via Organizational Center ID (Legacy) or Sales Organization ID (Enterprise); no org replication – ID mapping manual or Data Import"],
], [1.3, 5.7], size=6.4)
D.body("One technical sales organization – only so service orders (and BP sales data if replicated) carry a valid S/4 sales area; no leads, opportunities, quotes or pricing in SC V2.", "Scope:")
D.table(["Item", "Proposal", "Why"], [
    ["Org unit", "'Sales Organization (technical)', function Sales Organization, below Company, company address", "SAP structure rule"],
    ["Sales units below", "None", "No sales teams"],
    ["Employees", "None (technical / integration user only if defaulting needs it)", "Out of routing, approvals and manager access"],
    ["Service function", "Not on this node; service teams under the Service Organization (2.3)", "No stacking"],
    ["Sales area", "Sales org + one channel + one division identical to S/4 (5.0.0T / 5.0.0U)", "Service-order replication"],
    ["Sales Data Restriction", "Optional – only the one channel / division", "Data quality"],
    ["Role restriction rules", "No sales-based rules; access by service org (5.0.0S)", "Otherwise users lose access"],
    ["BP sales data", "Only if S/4 replication sends it or S/4 requires it (DCT-1)", "No manual sales data on 100k+ BPs"],
    ["Mapping", "Legacy: S/4 sales org → Organizational Center ID; Enterprise: Sales Organization ID", "Service-order integration"],
    ["Products / quotes / pricing", "Not used", "No sales scope"],
], [1.7, 3.3, 2.0], size=6.4)
D.body("1) Needed only if S/4 orders need a sales area – confirm with the S/4 team; pure PM / EAM orders may not. "
       "2) No employees on the node – managers would get subordinate access; members are not in service routing. "
       "3) Sales-based restriction rules make users without sales assignment see nothing – keep service roles on service-org rules. "
       "4) If the sales area defaults from customer sales data and BPs have none, replication fails – test early (DCT-1). "
       "5) Describe it as 'technical' so nobody uses it for real work.", "Review points:")
D.table(["ID", "Use case", "Effect"], [
    ["SO01", "Service order from a leak case", "Sales area = technical sales org / channel / division"],
    ["SO02", "Replicated to S/4", "S/4 sales org via ID mapping"],
    ["SO03", "Employee assigned to the sales org by mistake", "Not in service routing; corrected"],
    ["SO04", "Role with My Sales Organization (negative)", "User sees nothing; rule removed"],
    ["SO05", "BP replicated with sales data", "Sales area matches"],
    ["SO06", "Second sales org created", "Not allowed; change control"],
], [0.5, 2.8, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Confirm S/4 sales org / channel / division for service orders; org model", "S/4 team"],
    ["2", "Create 'Sales Organization (technical)' below Company; Valid From inside Company validity; address; currency from Company", f"{AS} Company › Organizational Structure"],
    ["3", "Sales Data Restriction: one channel and division (optional)", "Org unit › Sales Data Restriction"],
    ["4", "Distribution channel / division", "5.0.0T"],
    ["5", "ID mapping S/4 sales org ↔ node (Organizational Center ID or Enterprise field)", "Integration › ID Mapping"],
    ["6", "Org model parameter", "Service-order iFlow"],
    ["7", "No sales-based restriction rules on service roles", "Business roles (2.4)"],
    ["8", "Test sales-area defaulting (DCT-1); customer sales data / sales responsibility only if needed", "TEST"],
    ["9", "No employees, no sub-units, no second sales org", "Governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SOT-1", "Service order from a case", "Sales org filled automatically"],
    ["SOT-2", "Replicate to S/4", "Correct S/4 sales org"],
    ["SOT-3", "Wrong ID mapping (negative, TEST)", "Error in message monitoring"],
    ["SOT-4", "Role restriction check", "No sales-based rules"],
    ["SOT-5", "Employees on sales org", "None"],
    ["SOT-6", "Sales Data Restriction", "Only allowed channel / division"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Sales org needed (S/4 sales area on orders)", "S/4 team / integration"],
    ["S/4 sales org value and org model", "S/4 team"],
    ["Sales Data Restriction on / off", "Build"],
    ["Customer sales data needed", "After DCT-1"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0W Worked example – service organization and service units", 3)
D.body("The service organization is the top org unit of the service hierarchy; service units below it are the teams that process service requests (Solution Guide §8.1, §34 Approval, §41.6.12 Org Unit import, §22.1.9).")
D.table(["Rule", "Detail"], [
    ["Place", "Directly below the Company; one service organization per org structure (no stacking); parallel to the sales organization"],
    ["Service units", "Any number of levels; every unit on the path needs the Service function – a non-service unit in between interrupts application logic"],
    ["Depends on it", "Case routing (team = service unit, party role 28); queues; access rules My Service Organization / My Organizational Unit; approvals along the reporting line (manager of processor); manager access to subordinates; analytics by team; service orders (Service and Support Team; Enterprise model: Organizational Center ID → S/4 Enterprise Service Organization)"],
    ["Employees", "One primary unit per employee (others secondary); managers per unit"],
    ["Validity", "Valid From / To; child inside parent; changes with valid-from date; logical deletion"],
    ["Data Import", "Org units with parent (reporting line), validity, functions, employee assignments; one reporting-line parent at a time"],
], [1.3, 5.7], size=6.4)
D.table(["Org unit (proposal)", "Function", "Manager (role)", "Members", "Used for"], [
    ["Customer Service & Operations", "Service Organization", "Customer Service Director", "Managers only", "Top of service hierarchy; My Service Organization"],
    ["Customer Service Center", "Service", "CSC Manager", "CSRs, senior CSRs", "Default team (catch-all routing)"],
    ["↳ CSC Team A / B (optional)", "Service", "Team leads", "CSRs", "Only if team leads approve / see own agents"],
    ["Billing", "Service", "Billing Supervisor", "Billing clerks", "ZADJ, ZHBL, ZBPM"],
    ["Credit & Collections", "Service", "Collections Supervisor", "Collectors", "ZCOL, ZPAY, ZTPJ"],
    ["Metering & AMI", "Service", "Metering Supervisor", "Meter analysts", "ZMTR, AMI"],
    ["Field Services Dispatch", "Service", "Dispatch Supervisor", "Dispatchers (on-call)", "ZFLD, ZINC"],
    ["Water Quality", "Service", "WQ Manager", "WQ staff", "ZWQL"],
    ["Cross-Connection Control", "Service", "CCC Supervisor", "Inspectors", "ZBKF"],
    ["Engineering / New Service", "Service", "Engineering Manager", "Engineers", "ZNSV"],
    ["Supervisors", "Service", "CS Manager", "Escalation supervisors", "ZCMP (formal complaints)"],
], [1.7, 1.0, 1.3, 1.3, 1.7], size=6.2)
D.table(["Case", "Processor's unit", "Approver (5.0.0D)"], [
    ["ZADJ band 1–2", "Billing / CSC", "Unit manager (manager of processor)"],
    ["ZADJ band 3", "Billing", "Named approver (Finance), not reporting line"],
    ["ZCOL hold", "Credit & Collections", "Collections Supervisor"],
    ["ZCMP response", "Supervisors", "CS Manager"],
], [1.6, 2.0, 3.4], size=6.4)
D.body("1) Managers are mandatory for 'manager of processor' approvals – a unit without a manager routes to no one (automatic approval must stay off for money). "
       "2) Managers of the service org see all subordinates' data – Director only, no IT / admin staff. "
       "3) The Supervisors unit only routes ZCMP; supervision comes from the manager on each team. "
       "4) CSC sub-teams only if needed – each level adds maintenance and does not balance load. "
       "5) Water Quality, Engineering, CCC may belong to other City departments – modelled here anyway (one service org allowed); SC V2 reporting line may differ from HR. "
       "6) Org changes dated – never backdate. "
       "7) S/4 service org / work center mapped to the SC V2 service org (5.0.0T / V). "
       "8) Load by Data Import so DEV / TEST / PRD match; employee IDs differ per tenant – map by user / e-mail.", "Review points:")
D.table(["ID", "Use case", "Effect"], [
    ["SV-O01", "Case routed to Billing", "Billing queue"],
    ["SV-O02", "ZADJ band 1 approval", "Billing Supervisor"],
    ["SV-O03", "CSC Manager views CSC cases", "Manager access"],
    ["SV-O04", "Director views everything", "Manager of service org"],
    ["SV-O05", "Billing Supervisor on leave", "Deputy as second manager or rule fallback"],
    ["SV-O06", "New team 'Conservation' from 1 July", "New unit, Valid From 1 July"],
    ["SV-O07", "CSR moves to Collections", "Primary unit changed with date; routing / approvals follow"],
    ["SV-O08", "Unit without manager (negative)", "Approval not routed – detected by test"],
    ["SV-O09", "Service order replicated", "S/4 service org via mapping"],
], [0.6, 2.7, 3.7], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Service org 'Customer Service & Operations' below Company; nine service units (Service function), validity, addresses", f"{AS} Company › Organizational Structure"],
    ["2", "Managers on every unit incl. service org; deputies as second manager where approvals must not stop", "Org unit › Managers"],
    ["3", "Employees: primary (+ secondary) unit, time zone, working-day calendar (5.0.0K)", f"{AS} Company › Employees"],
    ["4", "Data Import template (Organizational Unit + assignments) as build source for TEST / PRD", "Data Import"],
    ["5", "Approvals: manager of processor for bands 1–2, ZCOL, ZCMP; named approvers band 3; automatic approval off", "5.0.0D"],
    ["6", "Routing teams = these units", "5.0.0A / B"],
    ["7", "Restriction My Service Organization (or My Org Unit for back office)", "Business roles (2.4 / 5.0.0S)"],
    ["8", "S/4 service org ↔ SC V2 service org", "5.0.0T / V"],
    ["9", "HR-driven change requests; monthly check that every unit has a manager", "Governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SOG-1", "Org structure check", "One service org; Service function everywhere; managers set"],
    ["SOG-2", "ZADJ band 1 by Billing clerk", "Approval to Billing Supervisor"],
    ["SOG-3", "Unit without manager (TEST)", "Not routed – detected"],
    ["SOG-4", "CSC Manager login", "Sees CSC cases"],
    ["SOG-5", "Director login", "Sees all"],
    ["SOG-6", "Future-dated unit", "Active from its date"],
    ["SOG-7", "Employee moved", "Routing / approvals follow from valid-from"],
    ["SOG-8", "Data Import into TEST", "Identical to DEV"],
    ["SOG-9", "Service order replicated", "S/4 service org correct"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Service org name and top manager", "BPD-03"],
    ["CSC sub-teams", "BPD-03"],
    ["Managers and deputies per unit", "BPD-03 / HR"],
    ["Departments outside CS under the service org", "BPD-03"],
    ["Approvers: reporting line vs named", "BPD-04 / Finance"],
    ["Org change process (HR → SC V2 admin)", "Governance"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0X Worked example – employees", 3)
D.body("An employee is a business partner of type internal (or external) employee representing a person working for the client (Solution Guide §8.3, §13.1.2, §41.6.8).")
D.table(["Item", "Rule"], [
    ["Record", "Settings › Company › Employees – manual or Data Import (Employee template)"],
    ["Mandatory", "Employee ID, first name, last name, employee type (internal / external) with Valid From / To"],
    ["Data", "Name, language, workplace address, phone, e-mail; org assignment (primary + secondary), managers of units; working hours (type, time zone, working-day calendar, weekly hours); sales responsibility; External IDs; attachments; change history"],
    ["Business user", "Linked to one employee; employee e-mail must be unique; user name defaults to last + first name; welcome e-mail (SSO URL if SSO on); roles on the user"],
    ["Leavers", "Valid To – not usable in new processes from that date; lock / delimit the business user (2.4)"],
    ["Replication", "No standard employee replication from S/4 / HR described – Data Import or SCIM for users (2.4)"],
    ["Data protection", "Personal data – disclosure / deletion rules (§13)"],
], [1.3, 5.7], size=6.4)
D.table(["Field / topic", "Proposal", "Why"], [
    ["Employee ID", "City HR employee number (same in all tenants)", "Stable key for import, audit, mapping"],
    ["Type", "Internal; External for contractors / temp-agency CSRs (Valid To = contract end)", "Visible as contractors; end automatically"],
    ["E-mail", "City e-mail = SSO subject (2.4); unique", "User creation and SSO"],
    ["Language", "English", "—"],
    ["Org assignment", "One primary service unit (5.0.0W); secondary only for two-team staff", "Routing, queues, access"],
    ["Manager", "Supervisors as managers of their units", "Approvals, 'reporting to me'"],
    ["Working hours", "America/New_York; ZCC_STD (CSC) or ZBO_STD (back office); weekly hours from HR", "Calendars (5.0.0K)"],
    ["External IDs", "HR number; S/4 personnel number / user if service orders or BPEM need mapping", "Integration (5.0.0O)"],
    ["Sales responsibility", "Not used (5.0.0V)", "No sales process"],
    ["Signature", "E-mail signature from the employee record", "Outbound e-mail (4.3)"],
    ["Photo, DOB, gender, marital status, nationality", "Not maintained", "Data minimisation"],
    ["Field crews", "Not SC V2 employees – S/4 / Clevest data on orders", "No SC V2 login"],
    ["Technical users", "API / communication users are not employees (2.4)", "—"],
], [1.8, 3.2, 2.0], size=6.4)
D.body("1) Joiner / mover / leaver covers employee, org unit, user, roles and rules naming the employee (routing 5.0.0B, approvers 5.0.0D, notification recipients 4.13, Library owners 4.12). "
       "2) Leavers: supervisor reassigns open cases and removes them from rules before Valid To; monthly report of open cases of employees with Valid To. "
       "3) Shared mailboxes cannot be employees / users – e-mail channels only (4.3). "
       "4) Contractors: External, Valid To = contract end. "
       "5) SCIM vs Data Import: decide whether SCIM also creates employees or only users – test early. "
       "6) Same Employee ID in every tenant; rules and imports use Employee ID / e-mail, not technical IDs. "
       "7) Do not load unneeded personal fields.", "Review points:")
D.table(["ID", "Use case", "Employee effect"], [
    ["EM01", "New CSR joins", "Employee (HR no., e-mail, CSC, ET, ZCC_STD) → user + Z_CSR → SSO day 1"],
    ["EM02", "CSR moves to Collections", "Primary unit from a date; roles adjusted"],
    ["EM03", "Supervisor appointed", "Manager of unit; approvals route to them"],
    ["EM04", "Employee leaves", "Cases reassigned; rules updated; Valid To; user locked"],
    ["EM05", "Summer temp CSR", "External employee, Valid To = contract end"],
    ["EM06", "Case routed to a named employee", "Employee in 5.0.0B; updated on staff change"],
    ["EM07", "E-mail reply to customer", "Signature from employee"],
    ["EM08", "Audit: who approved an adjustment", "Employee on approval history"],
    ["EM09", "Field technician", "Not an SC V2 employee"],
    ["EM10", "Employee data subject request", "Disclosure / deletion per §13"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Employee template: Employee ID, names, language, workplace address, e-mail / phone, type + validity, working hours, external IDs; org-unit assignments", "Data Import (§41.6.8)"],
    ["2", "Load DEV, then TEST / PRD from the same HR extract (minimal fields)", "Data Import"],
    ["3", "Managers on org units", "5.0.0W"],
    ["4", "Business users (SCIM or admin), roles, SSO", "2.4"],
    ["5", "Time zone ET; calendars ZCC_STD / ZBO_STD", "5.0.0K"],
    ["6", "E-mail signature placeholders", "4.3"],
    ["7", "List of rules naming employees (5.0.0B, 5.0.0D, 4.13, 4.12)", "Build tracker"],
    ["8", "Joiner / mover / leaver run book: HR request → SC V2 admin / SCIM; checklist incl. rules and open cases", "Run book"],
    ["9", "Reports: open cases of employees with Valid To; units without manager", "Work lists / Analytics"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["EMT-1", "Import employees", "HR IDs, ET, calendar"],
    ["EMT-2", "Create user for employee", "Linked; welcome / SSO e-mail"],
    ["EMT-3", "Two employees, same e-mail", "User creation blocked"],
    ["EMT-4", "Move to another unit from a date", "Routing / approvals change from that date"],
    ["EMT-5", "Leaver Valid To", "Not selectable; user locked"],
    ["EMT-6", "External past Valid To", "Cannot be used"],
    ["EMT-7", "E-mail reply", "Signature correct"],
    ["EMT-8", "Employee named in routing rule leaves (negative)", "Detected by checklist / report"],
    ["EMT-9", "SCIM provisioning (if used)", "User created / locked; employee as decided"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Employee ID = HR number", "HR / BPD-01"],
    ["SCIM scope (users only or employees too)", "IT security"],
    ["Contractors as external employees", "HR"],
    ["Personal fields excluded", "Privacy"],
    ["Joiner / mover / leaver owner", "HR / CS operations"],
    ["S/4 personnel number mapping", "Integration"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0Y Worked example – territories (not used)", 3)
D.body("Territories are a Sales Cloud structure – a hierarchy of sales areas covering accounts. The Solution Guide has no dedicated chapter; they appear in account / lead routing rule tables, a number range, the restriction rule My Territory Hierarchy, Library access and adaptation assignment rules. They do not route cases (service teams do, 5.0.0A / M).")
D.table(["Where", "What it does", "Reference"], [
    ["Territories › Account Routing to Territory", "Rule table assigning accounts to territories (country, postal code Between, industry)", "Workbook S128; SG §53"],
    ["Territories › Number Range", "Territory IDs", "S129"],
    ["Leads › Lead Routing to Territory", "Leads to territories", "S251"],
    ["Access restriction rules", "My Territory Hierarchy", "SG §13.2"],
    ["Library", "Private folders by territory", "SG §46 (4.12)"],
    ["Adaptation assignment rules", "Layouts per territory", "SG §9"],
], [2.2, 3.4, 1.4], size=6.4)
D.body("Not in scope (settings cards 13.0: Not relevant).", "Scope:")
D.table(["Possible reason", "Why not", "Use instead"], [
    ["Geographic routing of field cases", "Case routing cannot use territories; dispatch in S/4 / Clevest by work center", "Routing by category; S/4 work-center determination"],
    ["Key-account coverage", "Few key accounts; no sales coverage process", "Employee routing by account class (5.0.0B); Z01 roles (5.0.0O)"],
    ["Data access by area", "One service area; agents serve the whole city", "My Service Organization (5.0.0S)"],
    ["Library access by area", "No regional content", "Public / named employees (4.12)"],
    ["Layouts per area", "One contact centre", "Layouts by business role"],
    ["Reporting by district", "District comes from premise / S/4", "Postal code or extension field 'District' (6.1 / 10.12)"],
], [1.8, 2.8, 2.4], size=6.4)
D.body("1) District-based field dispatch belongs in S/4 (work center / planner group by premise or functional location). "
       "2) If commercial account management is added later, revisit with Sales Cloud features (territories, account teams, account routing). "
       "3) District reporting via premise postal code or a District field, not territories. "
       "4) Check that no territory rule is active by default so replicated accounts get no territory.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["TR01", "Main break in the north district", "ZINC → Field Services Dispatch; S/4 work center by location"],
    ["TR02", "Large industrial customer calls", "Employee routing by account class"],
    ["TR03", "Cases by district", "Analytics by postal code / District field"],
    ["TR04", "Agent from another team opens a case", "Access by service org"],
    ["TR05", "Account replicated from S/4", "No territory"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No territory rules, hierarchy or number range", f"{AS} Territories"],
    ["2", "No My Territory Hierarchy rule; no Territories work centre", "Business roles (2.4)"],
    ["3", "No territory-based Library access", "4.12"],
    ["4", "Layout assignment by business role", "Adaptation"],
    ["5", "Optional extension field District for reporting", "6.1"],
    ["6", "Not-relevant cards check", "13.0 governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["TRT-1", "Account Routing to Territory", "No active rules"],
    ["TRT-2", "Business roles", "No territory rule / work centre"],
    ["TRT-3", "Account replicated from S/4", "No territory"],
    ["TRT-4", "Cases by district (if field exists)", "Counts by district"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Territories not used", "BPD-03"],
    ["District reporting: postal code or District field", "BPD-03 / analytics"],
    ["Revisit if commercial account management is added", "Roadmap"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0Z Worked example – plants", 3)
D.body("A plant is an S/4 operational unit (site, depot) assigned to one company code (Solution Guide §8.2, §37.3.1.1.2).")
D.table(["Item", "Rule"], [
    ["Configure", "Settings › Company › Plant: ID, name, company, status (Active / Blocked / Deleted), country, address, communication; manual possible, normally replicated from S/4"],
    ["Used for", "Products: plant assignment and stock overview per plant (synced from S/4); plant selection by stock in sales orders / quotes"],
    ["S/4 meaning", "Inventory per plant; plant maintenance – maintenance planning plant / maintenance plant on PM and maintenance service orders"],
    ["Not used for", "Case routing, service teams, access, calendars"],
], [1.3, 5.7], size=6.4)
D.body("Minimal – probably not needed. Plants matter in SC V2 only for stocked products; orders use service products (SERV, item category groups DIEN / LEIS, 8.2) without plant or stock. Field crews work in S/4 / Clevest; the maintenance planning plant is determined in S/4.", "Scope:")
D.table(["Item", "Proposal", "Why"], [
    ["Plants in SC V2", "Not created unless product replication or service-order items require them", "No stocked products, ATP or stock overview"],
    ["If required", "Replicate from S/4 – only plants on SERV products (e.g. utility plant / depot)", "Same IDs; no manual drift"],
    ["Maintenance planning plant", "Determined in S/4 for the maintenance service order / PM order (service org, technical object or order type)", "Plant maintenance is S/4-side"],
    ["Stock overview / plant selection", "Not used", "No spare-parts sales or stock checks"],
    ["Meters / devices", "Device stock stays in S/4 IS-U / EAM", "Not an SC V2 process"],
    ["Settings card", "S002 Plant – not used unless products need plants (13.0)", "Consistent"],
], [1.8, 3.4, 1.8], size=6.4)
D.body("1) If S/4 sends plant data with SERV products, SC V2 may need the plants (or drops / rejects the plant part) – test product replication in DEV; replicate only referenced plants. "
       "2) Check whether service-order items need a plant for S/4 replication (MSO1 / MSI1 with SERV normally not). "
       "3) Maintenance planning plant must be derivable in S/4 for every order type, or S/4 order creation fails. "
       "4) Never create plants manually in SC V2. "
       "5) Spare-parts or meter sales in SC V2 later would bring plants, stock and ATP into scope.", "Review points:")
D.table(["ID", "Use case", "Plant effect"], [
    ["PL01", "Leak-repair service order", "SERV product, no plant in SC V2; S/4 sets planning plant"],
    ["PL02", "Order replicated to S/4", "Maintenance service order / PM order with right planning plant"],
    ["PL03", "SERV product replicated with plant data", "Plants replicated first or plant data ignored (test result)"],
    ["PL04", "Is a meter in stock?", "Not an SC V2 process"],
    ["PL05", "New depot in S/4", "Replicated only if products reference it"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Confirm: SERV products carry plant data? Items need a plant? Planning-plant determination per order type?", "S/4 team"],
    ["2", "Product replication test – plant part of payload, errors", "DEV (8.2)"],
    ["3", "If needed: replicate plants (master-data integration or Data Import with S/4 IDs); Active; company = SC V2 company", f"{AS} Company › Plant"],
    ["4", "Maintenance planning plant determination for MSO1 / PM orders", "S/4 configuration"],
    ["5", "Do not configure stock overview / plant selection", "—"],
    ["6", "No manual plant creation in SC V2", "Governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["PLT-1", "Replicate SERV products", "Success; plant handling recorded"],
    ["PLT-2", "Service order with SERV item", "Created without plant"],
    ["PLT-3", "Replicate to S/4", "Correct maintenance planning plant"],
    ["PLT-4", "Plants in SC V2 (if replicated)", "IDs = S/4; Active"],
    ["PLT-5", "Order type without planning-plant rule (negative, TEST)", "S/4 error in message monitoring"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Plants needed in SC V2", "After PLT-1 / PLT-2"],
    ["Which plants are replicated", "S/4 team"],
    ["Maintenance planning plant determination", "S/4 team"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AA Worked example – products", 3)
D.body("A product is an item offered for sale – a service or a physical item – with ID, name, unit of measure and status; agents can also use products to categorise, route or analyse case text (Solution Guide §37).")
D.table(["Item", "Rule"], [
    ["Access", "Business service Product in the role; app sap.crm.md.service.productService; unrestricted read / write by default – restrict per role"],
    ["Settings › Products", "Units of Measure (code, description, decimals, Visible); Sales Status Schema (codes → In Preparation / Active / Blocked / Obsolete, one default per status); Number Range for Products; GTIN; Billing Cycle (subscriptions)"],
    ["Replication", "Inbound configuration Replicate Product from SAP S/4HANA (+ iFlow); initial load by migration"],
    ["Manual products", "Name, UoM, Status mandatory; start In Preparation; cannot be sent to S/4 nor change S/4 – unusable on replicated service orders"],
    ["Product data", "Sales organizations (per-org status, customer part numbers), plants, quantity conversion, descriptions, External IDs, attachments; Changes"],
    ["Status rule", "Blocking the header blocks all sales orgs; re-activating the header does not re-activate them – set each Active"],
    ["Deletion", "§37.3.3 – only unused products"],
], [1.3, 5.7], size=6.4)
D.body("Limited – only S/4 service products (material type SERV) as items on SC V2 service orders replicated to S/4 maintenance service orders (chapter 8; migration object M06, tens of products). No sales, quotes, pricing, stock, GTIN or subscriptions; moves use IS-U rate categories and divisions, not products.", "Scope:")
D.table(["Item", "Proposal", "Why"], [
    ["Source", "Replicated from S/4 only; no manual products", "Manual products cannot go to S/4"],
    ["Product set", "Per service, e.g. leak repair, meter test (customer request), meter re-read, turn-on / turn-off, new service connection, hydrant meter, backflow inspection, water quality sample (final list BPD-05 / S/4)", "One product per chargeable or plannable service"],
    ["Material type / item category groups", "SERV; DIEN / LEIS (NORM only if a physical item is billed)", "S/4 maintenance service (8.3)"],
    ["UoM", "As S/4: EA, H (resource-related billing)", "Value mapping (8.1)"],
    ["Sales status schema", "Mirror S/4: Active / Blocked / Obsolete; default Active", "Agents pick Active only"],
    ["Sales organization data", "Technical sales org (5.0.0V), one channel (5.0.0T); status Active", "Service-order sales area"],
    ["Plants", "None unless replication requires them (5.0.0Z)", "—"],
    ["Number range", "Not used (external numbers from S/4)", "Same IDs"],
    ["GTIN, billing cycle, customer part numbers, quantity conversion", "Not used", "No retail / subscription"],
    ["Products on cases", "Not used for categorisation / routing – case categories do it (5.0.0Q / A)", "Category drives SLA and routing"],
    ["Registered products / installed base", "Not used (13.0)", "Meters / devices stay in IS-U"],
    ["Access", "Read-only for agent roles; write for integration / admin", "No local drift from S/4"],
    ["Pricing", "Price determined by S/4 (pricing simulation webhook / replicated net, tax, gross – 5.0.0AH); no price maintenance in SC V2", "Fees billed by S/4 FI-CA"],
], [1.8, 3.4, 1.8], size=6.2)
D.body("1) S/4 (BPD-05 / service team) owns the SERV product list; new services start in S/4. "
       "2) Product + order type map to the S/4 PM order type and item category (8.1) – every product needs the mapping; replication tests cover every product. "
       "3) Fees (meter test, hydrant meter, new connection) billed from S/4 – CSRs quote the S/4 price (simulation / replicated amounts) or the Library / rate table (4.12). "
       "4) Products are unrestricted by default – remove write in Z_CSR and other agent roles. "
       "5) A product blocked in S/4 must be blocked per sales org in SC V2 – check replication of the sales-org status. "
       "6) Service orders are created in SC V2 (5.0.0AH), so products are in scope – settings card In scope. "
       "7) Business Information Extraction can read Product ID / Name – not needed, leave off.", "Review points:")
D.table(["ID", "Use case", "Product effect"], [
    ["PR01", "Meter test request", "Item Meter test → S/4 order type / item category"],
    ["PR02", "Leak repair dispatched", "Item Leak repair; S/4 PM order for the crew"],
    ["PR03", "New service connection (chargeable)", "Item New connection; S/4 resource-related billing"],
    ["PR04", "Customer asks meter-test fee", "S/4 price (simulation) or Library / rate table; no price maintained in SC V2"],
    ["PR05", "New service added in S/4", "Replicated; usable after value mapping"],
    ["PR06", "Product discontinued in S/4", "Blocked – not selectable"],
    ["PR07", "Agent edits product (negative)", "Read only"],
    ["PR08", "Admin creates product manually (negative)", "Not allowed; cannot replicate to S/4"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Service orders are created in SC V2 – products in scope", "5.0.0AH, chapter 8"],
    ["2", "SERV products, item category groups, sales-area data for technical sales org / channel / division", "S/4"],
    ["3", "Units of Measure EA, H; Sales Status Schema mirroring S/4", f"{AS} Products"],
    ["4", "Inbound Replicate Product from SAP S/4HANA + iFlow; value mapping UoM, sales org, channel, division", "8.1, 9"],
    ["5", "Initial load M06 and delta; External IDs = S/4 material numbers", "10.8"],
    ["6", "Value mapping product / order type → S/4 PM order type, item category", "8.1"],
    ["7", "Product service read-only for agents; write for integration / admin", "Business roles (2.4)"],
    ["8", "Leave off GTIN, billing cycle, number range, customer part numbers, products on cases, extraction", "—"],
    ["9", "No manual product creation; new services start in S/4", "Governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["PRT-1", "Initial replication (M06)", "All SERV products, Active, External ID = S/4"],
    ["PRT-2", "Service order with each product", "Replicated with right order type / item category"],
    ["PRT-3", "Product blocked in S/4", "Blocked; not selectable"],
    ["PRT-4", "New product in S/4", "Delta replicated"],
    ["PRT-5", "CSR edits product", "Not allowed"],
    ["PRT-6", "Chargeable service end-to-end", "S/4 price shown; S/4 billing / FI-CA posting"],
    ["PRT-7", "Product without value mapping (negative, TEST)", "S/4 replication error in monitoring"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Service orders created in SC V2 – decided yes", "5.0.0AH"],
    ["Final SERV product list", "BPD-05 / S/4"],
    ["Product → S/4 order type / item category mapping", "Integration"],
    ["Fee display (pricing simulation vs Library)", "BPD-05"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AB Worked example – registered products (not used)", 3)
D.body("A registered product is a customer's instance of a product, normally with a serial number – the anchor for service on customer-owned equipment (Solution Guide §40).")
D.table(["Item", "Rule"], [
    ["Content", "Product, Serial ID, description, account / individual customer, location, involved parties (copied from the customer), user status, sales data, notes, attachments, image, item hierarchy"],
    ["Used on", "Cases (Registered Product field, Linked items); service orders (several, one primary); warranties; maintenance plans; recommended articles; GenAI Registered Product Summary; Business Information Extraction (serial ID)"],
    ["Configure", "Settings › Categories › Registered Products Category; custom party types; search-field adaptation"],
    ["Source", "Manual, Data Import, or replication of equipment from SAP ERP / S/4"],
    ["Related", "Installed base, installation points, functional locations – not used (4.9)"],
    ["Data protection", "Deletion supported for installed base / registered products (§13)"],
], [1.3, 5.7], size=6.4)
D.body("Not in scope at go-live (settings card 13.0: Not relevant – do not model meters as registered products).", "Scope:")
D.table(["Candidate", "Why not registered products", "Where instead"], [
    ["Meters / AMI endpoints", "IS-U devices belong to installation / premise, not the customer; ownership moves with move-in / out; would duplicate the device master and go stale on exchange", "S/4 IS-U device via utilities premise / installation view (4.9); meter number on case if needed"],
    ["Service line / connection", "Network technical object, not a customer product", "IS-U connection object / premise"],
    ["Customer-owned backflow assemblies", "Closest fit (serialized, customer-owned, annual tests) but mastered in S/4 or a backflow system with tester results there", "Backflow system / S/4 equipment; ZBKF extension field (serial / location)"],
    ["Rented hydrant meters", "Serialized, rented to contractors; S/4 equipment / device with deposits", "S/4; ZNSV case (category MF_NSV_HYDRANT, 5.0.0G) with meter number field"],
    ["Water heaters, appliances", "Not a utility service", "—"],
], [1.6, 3.0, 2.4], size=6.2)
D.body("1) Backflow assemblies are the one realistic future use – if cross-connection control moves into SC V2 (assembly register, test reminders, test-result cases), registered products with categories (RPV, DCVA, PVB) and a test-due field could model it; revisit later with the CCC team (master-data owner, tester-portal integration). "
       "2) Do not activate S/4 equipment → registered product replication – it would pull meters and network assets. "
       "3) Confirm the utilities add-on shows the installation's device on the case; if agents need the meter number searchable, use an extension field and Global Search (4.14). "
       "4) Recommended articles, summary and serial-ID extraction keyed on registered products do not apply – articles by case category. "
       "5) Hide the unused Registered Product field on all case types.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["RP01", "Stuck meter reported", "ZMTR; device from premise / installation view; meter number field"],
    ["RP02", "Meter exchanged in S/4", "No SC V2 master update"],
    ["RP03", "Backflow test overdue question", "ZBKF; assembly serial field; test data in backflow system"],
    ["RP04", "Contractor returns hydrant meter", "ZNSV case (MF_NSV_HYDRANT); meter number; deposit in S/4"],
    ["RP05", "Agent opens a case", "No Registered Product field"],
    ["RP06", "Customer moves out", "Devices stay with premise"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No categories, party types, data or equipment replication", f"{AS} Categories › Registered Products Category"],
    ["2", "No Registered Products work centre / service", "Business roles (2.4, 13.0)"],
    ["3", "Hide Registered Product field on cases and service orders", "Adaptation"],
    ["4", "Registered Product Summary off", "AI design"],
    ["5", "Extension fields: Meter number (if needed), Backflow assembly serial (ZBKF), Hydrant meter number", "6.1"],
    ["6", "Not-relevant cards check; revisit for CCC phase", "13.0 governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["RPT-1", "Business roles", "No registered products work centre"],
    ["RPT-2", "Open a case of each type", "No Registered Product field"],
    ["RPT-3", "S/4 equipment replication", "Not active; none created"],
    ["RPT-4", "ZMTR case", "Device via utilities objects / meter number field"],
    ["RPT-5", "ZBKF case", "Assembly serial field present (searchable if indexed)"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Registered products not used at go-live", "BPD-05"],
    ["Device reference on cases: utilities view or meter number field", "BPD-05"],
    ["Backflow assembly register in SC V2 later", "CCC / roadmap"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AC Worked example – installed bases (not used)", 3)
D.body("An installed base is a hierarchy of items installed at a customer's location – a site with its equipment (Solution Guide §27, §41.6.11).")
D.table(["Item", "Rule"], [
    ["Content", "Description, ID, account / individual customer, contact, location, status; items (registered products, products, installation points, sub-installed bases); involved parties; sales data; notes, attachments, change history"],
    ["Used on", "Cases (Case Installed Bases in the case import, §41.6.3.3.4); service orders; Global Search entity; knowledge / AI context"],
    ["Configure", "Settings › Installed Base › Custom Party Type; search-field adaptation"],
    ["Data Import", "Installed Base template; depends on account / individual customer (customer, ship-to, bill-to, owner, payer), contact, employee (technician, responsible), org unit (planner, team, sales org); parent installed base for hierarchies"],
    ["Data protection", "Deletion supported (§13)"],
], [1.3, 5.7], size=6.4)
D.body("Not in scope (settings card 13.0: Not relevant – the hierarchy duplicates IS-U technical master data; 4.9).", "Scope:")
D.table(["Candidate", "Why not installed base", "Where instead"], [
    ["Premise → installation → device", "Exactly what IS-U models; replicated technical objects already show it in the Utilities add-on (4.9)", "IS-U technical objects; utilities views"],
    ["Apartment complex / multi-unit property", "It is the connection object with many premises; owner / manager is a BP relationship (Z01, 5.0.0O)", "IS-U connection object; BP relationships"],
    ["City facilities / large commercial sites", "Several meters, fire lines, backflow at one site = connection object / premises / installations", "IS-U; account hierarchy if needed"],
    ["Fire lines, backflow assemblies", "As registered products (5.0.0AB) – mastered in S/4 / backflow system", "S/4 equipment / backflow system; ZBKF fields"],
    ["Network assets (mains, hydrants, valves)", "Utility-owned, not at the customer; S/4 EAM functional locations / equipment", "S/4 EAM; ZINC location fields"],
], [1.7, 3.0, 2.3], size=6.2)
D.body("1) One technical-object model – replicated IS-U objects (premise, connection object, installation, PoD) are the utility's installed base; a second hierarchy goes stale on moves, meter exchanges, premise splits. "
       "2) Multi-unit property questions answered by the connection-object view and BP relationships – confirm the add-on shows premises per connection object. "
       "3) CRM 7.0 cases referencing IBase / iObjects map to premise / installation references, not SC V2 installed bases – check the CRM extract. "
       "4) Remove Installed Bases from Global Search entities. "
       "5) Revisit only with registered products if a backflow / fire-line asset register moves to SC V2 (5.0.0AB).", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["IB01", "Property manager asks about all units in a complex", "Connection object / premises view; Z01 relationship"],
    ["IB02", "Leak at a City facility with several meters", "ZINC / ZFLD with premise / installation reference"],
    ["IB03", "Meter exchanged at a premise", "IS-U only"],
    ["IB04", "Migrated CRM case with IBase reference", "Mapped to premise / installation"],
    ["IB05", "Agent searches globally", "No Installed Base entity"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No custom party types, data or import", f"{AS} Installed Base"],
    ["2", "No Installed Base work centre / service", "Business roles (2.4, 13.0)"],
    ["3", "Hide installed-base references on cases / service orders", "Adaptation"],
    ["4", "Installed Bases not in searchable entities", "Global Search (4.14)"],
    ["5", "Case Installed Bases sheet empty; CRM IBase references → premise / installation", "Migration (10.x)"],
    ["6", "Not-relevant cards check", "13.0 governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["IBT-1", "Business roles", "No Installed Base work centre"],
    ["IBT-2", "Open case / service order", "No installed-base field"],
    ["IBT-3", "Global Search", "No Installed Base entity"],
    ["IBT-4", "Migrated case with CRM IBase reference", "Premise / installation populated"],
    ["IBT-5", "Connection object view", "All premises of a complex visible"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Installed bases not used", "BPD-03"],
    ["Mapping of CRM IBase references in case migration", "Migration"],
    ["Revisit with a future asset register", "Roadmap (5.0.0AB)"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AD Worked example – functional locations (not used)", 3)
D.body("A functional location is the physical place of an object serviced or maintained under a service / maintenance plan; it can carry products or registered products (Solution Guide §28, §41.6.9).")
D.table(["Item", "Rule"], [
    ["Content", "Description, ID, account / individual customer, contact, location / address, status; involved parties incl. custom parties (account, employee, individual customer, organization); sales data; descriptions; External IDs; notes; attachments"],
    ["Used on", "Cases (Case Functional Locations in the case import, §41.6.3.3.3); service orders; installation points"],
    ["Configure", "Settings › Functional Locations › Custom Party Type; search-field adaptation"],
    ["Source", "Manual or Data Import (Functional Location template); no standard replication of S/4 EAM functional locations described"],
    ["Not", "A GIS / map object – no network topology or asset hierarchy logic"],
], [1.3, 5.7], size=6.4)
D.body("Not in scope (settings card 13.0: Not relevant; 4.9).", "Scope:")
D.table(["Candidate", "Why not SC V2 functional locations", "Where instead"], [
    ["Premise / connection object", "Already replicated IS-U technical objects with address (4.9)", "IS-U"],
    ["Network assets (mains, hydrants, valves, pump stations, tanks)", "Utility-owned, maintained in the asset system of record (S/4 EAM or Cityworks / GIS – to confirm); no standard replication; a copy would go stale", "S/4 EAM or Cityworks / GIS; work orders there"],
    ["Main break / hydrant damage location on ZINC", "Agents need address / intersection / landmark and optionally an asset ID, not a master record", "ZINC location fields: address / cross streets, coordinates, Asset ID, Asset type"],
    ["Treatment plant / facility complaints", "Rare; free-text location", "ZWQL / ZCMP location text"],
], [1.8, 3.0, 2.2], size=6.2)
D.body("1) Asset system of record (S/4 EAM vs Cityworks / GIS) decides where ZINC and field cases create work orders and the Asset ID format. "
       "2) A GIS map mashup on ZINC (City GIS / ArcGIS) can show location and nearby open incidents and return coordinates / asset ID – lighter than replicating assets; decide in integration design. "
       "3) S/4 maintenance orders need the reference object (functional location / equipment) for planning plant and work center (5.0.0Z) – derived in S/4 from premise or asset ID, not sent from SC V2. "
       "4) CRM 7.0 cases referencing functional locations / equipment map to Asset ID text or premise. "
       "5) Duplicate incidents grouped by parent–child ZINC and location fields (5.0.0M); make Asset ID / location filterable.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["FL01", "Main break at an intersection", "ZINC with cross streets / coordinates; Field Services Dispatch"],
    ["FL02", "Hydrant knocked over, number known", "ZINC; Asset type hydrant; Asset ID; work order in S/4 / Cityworks"],
    ["FL03", "20 calls on the same main break", "Child cases linked to parent ZINC by location / asset ID"],
    ["FL04", "Low pressure at a premise", "ZFLD with premise reference"],
    ["FL05", "Odor near a treatment plant", "ZWQL / ZCMP with location text"],
    ["FL06", "Migrated CRM case with equipment reference", "Asset ID text / premise"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No custom party types, data or import", f"{AS} Functional Locations"],
    ["2", "No Functional Locations work centre / service", "Business roles (2.4, 13.0)"],
    ["3", "Hide functional-location references on cases / service orders", "Adaptation"],
    ["4", "Not a searchable entity", "Global Search (4.14)"],
    ["5", "ZINC (and ZFLD if needed): Incident location, Latitude / Longitude, Asset type (hydrant, valve, main, meter box, other), Asset ID – filterable", "Extension fields (6.1)"],
    ["6", "Optional GIS map mashup on ZINC", "Mashups / integration"],
    ["7", "Case Functional Locations sheet empty; CRM references → Asset ID / premise", "Migration (10.x)"],
    ["8", "Not-relevant cards check", "13.0 governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["FLT-1", "Business roles", "No Functional Locations work centre"],
    ["FLT-2", "Open ZINC", "Location / asset fields; no functional-location field"],
    ["FLT-3", "ZINC with hydrant asset ID", "Work order in the asset system with asset reference"],
    ["FLT-4", "Filter open ZINC by location / asset", "Duplicates found"],
    ["FLT-5", "Global Search", "No Functional Location entity"],
    ["FLT-6", "GIS mashup (if built)", "Map shows location; coordinates filled"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Functional locations not used", "BPD-04 / BPD-05"],
    ["Asset system of record and asset ID format", "Asset management / integration"],
    ["GIS mashup on ZINC", "Integration design"],
    ["Reference-object derivation for S/4 maintenance orders", "S/4 team"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AE Worked example – product installation points (not used)", 3)
D.body("A product installation point is the physical location of an object that needs servicing or maintenance, with product, quantity and unit of measure (Solution Guide §26, §41.6.15).")
D.table(["Item", "Rule"], [
    ["Content", "Description, ID, type, reference product + quantity / UoM, account / individual customer / contact, ship-to, bill-to, payer, owner, location, involved parties (technician, responsible, planner, team, sales org), parent installation point, External IDs, notes, attachments"],
    ["Created from", "Installed base, functional location, registered product, or Data Import"],
    ["Configure", "Settings › Product Installation Points › Custom Party Type; search-field adaptation"],
    ["Used in", "Installed-base / functional-location structures; service context; Global Search entity 'Installation Points'"],
    ["Source", "Manual or Data Import; no standard S/4 replication described"],
], [1.3, 5.7], size=6.4)
D.body("The SC V2 product installation point is not the IS-U installation. The IS-U installation (billing grouping of devices / registers under a premise, with rate category) comes in through the Utilities add-on technical objects (4.9). Keep the two apart in design, training and migration mapping.", "Name clash:")
D.body("Not in scope (settings card 13.0: Not relevant – installation points belong to IS-U; 4.9).", "Scope:")
D.table(["Candidate", "Why not product installation points", "Where instead"], [
    ["IS-U installation (water / sewer / solid waste per premise)", "Different object; replicated via the add-on with rate category and division", "IS-U installation via utilities technical objects"],
    ["Meter position / register", "Device installation in IS-U", "IS-U device / device location"],
    ["Fire line / irrigation connection", "IS-U installation or connection object", "IS-U"],
    ["Backflow assembly position", "Asset register outside SC V2 (5.0.0AB)", "Backflow system / S/4; ZBKF fields"],
    ["Network asset positions", "Asset system (5.0.0AD)", "S/4 EAM / Cityworks"],
], [1.9, 2.8, 2.3], size=6.2)
D.body("1) 'Installation' always means the IS-U installation – add to glossary and training. "
       "2) CRM 7.0 IS-U installation references map to the utilities installation / premise, never to the Product Installation Point template. "
       "3) Verify the IS-U installation (or premise / PoD) is findable by ID via the add-on and the standard Installation Points entity is off in Global Search (4.14). "
       "4) Do not model premise › installation › device as installed base › installation point › registered product (5.0.0AC).", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["IP01", "Which services a premise has (water / sewer / solid waste)", "IS-U installations in the utilities premise view"],
    ["IP02", "Agent searches an installation number", "Utilities objects / premise, not SC V2 installation point"],
    ["IP03", "Rate category question", "IS-U installation (rate category)"],
    ["IP04", "Migrated CRM case with installation reference", "Utilities installation / premise"],
    ["IP05", "Meter exchange", "IS-U only"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No custom party types, data or import", f"{AS} Product Installation Points"],
    ["2", "No work centre / service", "Business roles (2.4, 13.0)"],
    ["3", "Installation Points entity off; IS-U installation / premise / PoD searchable via add-on", "Global Search (4.14)"],
    ["4", "Hide installation-point references", "Adaptation"],
    ["5", "Installation references → utilities objects", "Migration (10.x)"],
    ["6", "'Installation' = IS-U installation", "Glossary / training"],
    ["7", "Not-relevant cards check", "13.0 governance"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["IPT-1", "Business roles", "No Product Installation Points work centre"],
    ["IPT-2", "Global Search for an installation number", "IS-U object via utilities; no SC V2 installation-point hits"],
    ["IPT-3", "Premise view", "IS-U installations per division"],
    ["IPT-4", "Migrated case with installation reference", "Utilities installation / premise populated"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Product installation points not used", "BPD-03"],
    ["Installation terminology in training / glossary", "Training"],
    ["Mapping of installation references in migration", "Migration"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AF Worked example – warranties (not used)", 3)
D.body("A warranty is assigned to a registered product (or installation point); its coverage is determined on the service order (Solution Guide §29).")
D.table(["Item", "Rule"], [
    ["Master", "Warranties worklist: name, ID, status, duration, External ID; manual or Data Import (warranty start / end on registered products, functional locations)"],
    ["Assignment", "To a registered product / installation point with start and end dates"],
    ["Determination", "Service order header via webhook – registered product + service date + service order type; inherited by items"],
    ["Effect", "External pricing (item) via the S/4 accounting indicator – work free or reduced under warranty"],
    ["Other uses", "Registered Product Summary (GenAI) shows coverage; agents see warranties / entitlements on the registered product"],
    ["Prerequisites", "Registered products (5.0.0AB), SC V2 service orders (8), webhook / communication configuration (8.1), S/4 accounting indicator"],
], [1.3, 5.7], size=6.4)
D.body("Not in scope – every prerequisite is out of scope (registered products not used, warranty determination not used in 8.1); no Warranties settings card in 13.0.", "Scope:")
D.table(["Warranty-like need", "Why not SC V2 warranties", "Handling"], [
    ["Meter / AMI manufacturer warranty", "Utility-owned devices; vendor claims in asset / meter-shop processes", "S/4 IS-U / EAM equipment warranty or meter shop"],
    ["Repair re-work (leak recurs within 30 / 90 days, no charge)", "Policy, not a product warranty", "Check prior ZFLD / ZINC at the premise (case history, BPD-05); no charge in S/4 billing / DIP"],
    ["New service connection workmanship guarantee", "Contractual, rare; Engineering", "ZNSV case + note; S/4 order / contract"],
    ["Customer service-line protection programmes", "Not the utility's product; partner-managed if any", "Library article / referral (4.12); category 'Service line coverage inquiry' if needed"],
    ["Customer-owned backflow assembly warranty", "Customer–vendor matter", "Out of scope"],
], [1.9, 2.4, 2.7], size=6.2)
D.body("1) A re-work / no-charge policy is an agent / dispatcher check (case history at premise) plus S/4 billing control – confirm in BPD-05. "
       "2) Chargeable services (5.0.0AA) are priced and billed in S/4 – warranty price reduction does not apply. "
       "3) Meter warranty claims stay in S/4 / meter shop; SC V2 only receives the customer complaint (ZMTR). "
       "4) Revisit only if registered products are introduced for backflow assemblies (5.0.0AB).", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["WA01", "Leak recurs 3 weeks after repair", "New ZFLD; dispatcher sees prior case; no charge per policy in S/4"],
    ["WA02", "New AMI meter fails within a year", "ZMTR; exchange in S/4; vendor claim in meter shop"],
    ["WA03", "Service-line coverage offers question", "Library article / referral"],
    ["WA04", "Service order created", "No warranty determination; pricing from S/4"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No warranties created or imported", "Warranties"],
    ["2", "Warranty determination not configured", "Webhook (8.1)"],
    ["3", "Hide warranty fields on service orders / registered-product views", "Adaptation"],
    ["4", "No Warranty work centre", "Business roles (2.4)"],
    ["5", "Optional: field cases at this premise in the last 90 days", "Analytics / work list"],
    ["6", "Optional: Library article on service-line coverage offers", "Library (4.12)"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["WAT-1", "Create service order", "No warranty call; no warranty field"],
    ["WAT-2", "Business roles", "No Warranties work centre"],
    ["WAT-3", "Repeat field case at same premise", "Prior case visible to dispatcher"],
    ["WAT-4", "Chargeable service end-to-end", "S/4 pricing / billing unaffected by warranty"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Warranties not used", "BPD-05"],
    ["Re-work / no-charge policy and where checked", "BPD-05"],
    ["Service-line coverage programme referral", "Customer service policy"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AG Worked example – maintenance plans (not used)", 3)
D.body("The Solution Guide version used has no Maintenance Plans chapter or settings, and Configuration Reference v1.19 lists none. Maintenance plans appear only as something a registered product can be added to and in the functional location / installation point definitions. In SC V2 a maintenance plan is at most a recurring-service object for customer-owned registered products / installed bases. Preventive maintenance of utility assets is S/4 EAM (maintenance plans / strategies, IP01 / IP10, IP30 scheduling → PM orders). If a newer release adds a maintenance-plan object, check it against the then-current guide – it would still depend on registered products.")
D.body("Not in SC V2 – recurring maintenance concerns utility-owned assets or customer obligations tracked elsewhere, never customer-product service.", "Scope:")
D.table(["Recurring activity", "System of record", "SC V2 role"], [
    ["Hydrant / unidirectional flushing", "S/4 EAM maintenance plans or Cityworks (5.0.0AD)", "ZWQL / ZFLD for discoloured water / low pressure; Library article + planned-work alert (4.12, 5.0.0J)"],
    ["Valve exercising, tank / pump-station maintenance", "S/4 EAM / Cityworks", "None (internal)"],
    ["Large / commercial meter testing", "S/4 IS-U / EAM (meter test plans, inspection)", "ZMTR for appointment questions; notices via S/4 correspondence"],
    ["Periodic meter replacement (sampling / age)", "S/4 IS-U (replacement lots)", "ZMTR for exchange-appointment inquiries"],
    ["Backflow annual test (customer obligation)", "Backflow system / S/4 (due dates, notices)", "ZBKF; test-due date field if needed (5.0.0AB)"],
    ["Cross-connection survey cycles", "Backflow / CCC system", "ZBKF"],
    ["Planned outages for maintenance", "S/4 EAM / outage tool", "Planned-work alert / Library; ZINC parent for related calls"],
], [2.0, 2.3, 2.7], size=6.2)
D.body("1) Agents must know about flushing / outages before customers call – owner and channel (external planned-work alert by premise zone, Library page, or outage-tool mashup), cut-off e.g. 48 hours before the work. "
       "2) Proactive notification comes from the outage / notification tool or S/4 correspondence, not SC V2 mass e-mail (4.3.1). "
       "3) AMI exchange waves spike call volume – temporary category, alert and Library article per wave. "
       "4) Revisit only if SC V2 releases a maintenance-plan object and registered products are introduced (5.0.0AB); utility asset PM stays in S/4 EAM.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["MP01", "Brown water during scheduled flushing", "Planned-work alert / Library zone; ZWQL 'Discoloured water after flushing'; advice script"],
    ["MP02", "Planned shut-off tomorrow – why?", "Planned-work alert; ZINC inquiry (child of planned-work parent if any)"],
    ["MP03", "When is my large meter tested?", "ZMTR; test date from S/4"],
    ["MP04", "Backflow test overdue letter", "ZBKF; due date from backflow system / field"],
    ["MP05", "AMI exchange wave in a district", "Campaign category / alert / Library; ZMTR appointments"],
    ["MP06", "Valve exercising", "No SC V2 involvement"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No maintenance-plan configuration – utility PM in S/4 EAM / Cityworks", "—"],
    ["2", "External alert 'Planned work in area' by premise zone and date (G12), owner Operations", "Business alerts (5.0.0J)"],
    ["3", "Library folder 'Planned work / flushing schedule', maintained weekly", "Library (4.12)"],
    ["4", "Confirm flushing, planned outage, meter-exchange categories", "Case catalog (5.0.0Q)"],
    ["5", "Optional ZBKF 'Test due date'; outage-tool / GIS mashup", "6.1; 5.0.0AD"],
    ["6", "Operations informs CSC 48 h before planned work; Communications updates alert / Library", "Run book"],
], [0.3, 4.5, 2.2], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["MPT-1", "Premise in a planned-work zone", "Alert shown for the validity period"],
    ["MPT-2", "Library flushing page", "Current schedule; found in < 30 s"],
    ["MPT-3", "ZWQL with category 'after flushing'", "Routing and SLA per catalog"],
    ["MPT-4", "AMI wave category active / inactive", "Selectable only during the wave"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Maintenance plans not used in SC V2", "BPD-05 / asset management"],
    ["Planned-work information channel and owner", "Operations / Communications"],
    ["Campaign categories for AMI waves", "BPD-05"],
    ["ZBKF test-due date field", "CCC"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AH Worked example – service orders", 3)
D.body("A service order is a short-term agreement for one-off services, created from the worklist or the agent desktop and replicated both ways with S/4HANA Service (Solution Guide §22).")
D.table(["Item", "Rule"], [
    ["Enablement", "Not on by default – SAP incident CEC-CRM-SRVO for every tenant"],
    ["Settings › Service Orders", "Service order types, priorities (colour), user status, reason for rejection, item status, item categories – each needs a value mapping to S/4"],
    ["Party schema", "Account, Contact, Bill-To, Ship-To, Payer, Owner, Service and Support Team; mandatory / unique; determination steps"],
    ["Webhooks", "External pricing simulation; external warranty and contract determination (not used, 5.0.0AF)"],
    ["Org model", "Legacy or Enterprise org model for the S/4 integration; IDs mapped, no org replication"],
    ["Authorisation", "Business service Service Order in the role (§22.2)"],
    ["Replication", "Integrate Service Order with External System (outbound replicate / confirm, inbound replicate / confirm) + iFlows in SAP Service Cloud Integration with SAP S/4HANA Private Edition; S/4 2022 or later; S/4 ID in header and document flow; Replicate button retries"],
    ["After replication", "Changes replicate automatically; items cannot be changed – delete and re-add"],
    ["Synced both ways", "Header: description, type, parties, registered product, priority, requested start / end, sales area, rejection, lifecycle status, net / tax / gross. Items: line, description, product, item category, planned qty / UoM, requested dates"],
    ["Synced S/4 → SC V2 only", "Credit status, user status, item planned from / to, item amounts"],
    ["Cancel", "Actions › Cancel + reason → Completed; S/4 order rejected with the same reason"],
    ["Other", "Customer / internal memo (replicated); document flow; timeline; Changes tab; custom fields, sections, mashups; code-list restrictions; dynamic property rules"],
], [1.4, 5.6], size=6.2)
D.body("In scope (Functional Scope by Model: Service Orders = In; standard service-order interface). Customer-requested field work is an SC V2 service order created from the case, replicated to an S/4 maintenance service order (MSO1 / MSI1) that creates the PM order Clevest executes; status flows back. System-generated orders stay in S/4 (move-in / out, AMI disconnect / reconnect, dunning, periodic meter replacement, AMI alerts) – visible via the premise order count and a deep link.", "Scope:")
D.table(["Order type (8.1)", "Case type / category", "Service product (5.0.0AA)", "Notes"], [
    ["ZLK Leak investigation", "ZFLD (MF_FLD_LEAK, MF_FLD_REWORK), ZINC", "Leak investigation", "ZINC main break: priority Immediate"],
    ["ZPF Pressure / flow check", "ZFLD (MF_FLD_PRESSURE)", "Pressure check", ""],
    ["ZTO Turn-on / off on request", "ZFLD (MF_FLD_TURNON)", "Turn-on / off", "Not dunning or move-driven (S/4)"],
    ["ZMT Meter test", "ZMTR (MF_MTR_TEST), ZHBL", "Meter test", "Chargeable per policy"],
    ["ZMS Meter size change", "ZNSV / ZMTR", "Meter size change", "Chargeable"],
    ["ZWQ Water-quality visit", "ZWQL", "WQ sample / visit", "SL-URG / SL-REG on the case"],
    ["ZNC New connection", "ZNSV", "New connection", "Chargeable, resource-related"],
    ["ZHY Hydrant meter", "ZNSV (MF_NSV_HYDRANT)", "Hydrant meter rental", "Deposit / charges in S/4"],
    ["—", "ZBKF", "—", "Deep link to S/4 EAM / backflow system; no SC V2 order"],
], [1.6, 2.0, 1.4, 2.0], size=6.2)
D.table(["Setting", "Proposal"], [
    ["Priorities", "Immediate / Urgent / Normal / Low as cases (5.0.0P); value mapping to PM priorities 1–4; Immediate red"],
    ["User status", "Released, Dispatched, En route, On site, Completed, Unable to complete (no access) – set by S/4 → SC V2 sync; read-only for agents"],
    ["Reason for rejection", "Customer cancelled, Duplicate, No access, Resolved by phone, Created in error"],
    ["Item status / categories", "Item categories map to S/4 MSI1 item categories per process (fixed price vs resource-related); item status as delivered, mapped"],
    ["Party schema", "Account (sold-to, mandatory), Contact, Bill-To / Payer (contract-account holder, chargeable work), Service and Support Team = Field Services Dispatch (5.0.0W); Ship-To / Owner not used"],
    ["Extension fields", "Premise, installation, device (→ S/4 reference objects via NNWW extension iFlow); Case ID; access / gate notes"],
    ["Validations", "Premise mandatory; block a second open order of the same type at the same premise (validation rule)"],
    ["Case link", "Created from the case (document flow); autoflow case Z2 on replication, Z5 on completion (5.0.0N); customer notified"],
    ["Notes", "Customer / internal memo → S/4 notes (value mapping)"],
    ["Pricing", "Determined in S/4; replicated net / tax / gross shown; optional pricing simulation webhook to quote before save; no price maintenance in SC V2"],
    ["Org model", "Legacy vs Enterprise with the S/4 team; map service org (5.0.0W) and technical sales area (5.0.0T / V)"],
    ["Authorisation", "Z_CSR create / cancel own; Z_FIELD_DISPATCH change / cancel; Z_SUPERVISOR all; back office read"],
    ["Timeline", "Creation, status changes, notes, replication events"],
], [1.4, 5.6], size=6.2)
D.body("1) Service orders in SC V2 close the 5.0.0AA decision – products in scope; settings card Products now In scope. "
       "2) Pricing: S/4 determines the price (simulation webhook / replicated amounts); no price maintenance in SC V2 (5.0.0AA aligned). "
       "3) Items locked after replication – delete and re-add; train agents, limit item edits to dispatch. "
       "4) Cancellation chain SC V2 → S/4 rejected → PM 'do not execute' → Clevest job withdrawn (RFP §1.2) – test end to end incl. orders en route. "
       "5) Only user status / planned dates come back – agree the Clevest → PM → MSO status chain so 'On site' / 'Unable to complete' reach SC V2. "
       "6) The duplicate-check validation sees only SC V2 orders – also query the premise order count for S/4-generated orders. "
       "7) ZINC main breaks: decide whether crews are dispatched by phone / Cityworks first and the order raised after – the order must not delay the emergency. "
       "8) Raise the CEC-CRM-SRVO incident early for all three tenants.", "Review points:")
D.table(["ID", "Use case", "Behaviour"], [
    ["SO01", "Leak at the meter", "ZFLD → ZLK (premise, device) → MSO / PM → Clevest; case Z2"],
    ["SO02", "Technician completes", "User status Completed, planned dates back; case Z5; customer notified"],
    ["SO03", "Customer cancels turn-on before visit", "Cancel 'Customer cancelled' → S/4 rejected → Clevest job withdrawn"],
    ["SO04", "Meter test on a high bill", "ZHBL → ZMT; result may drive a ZADJ subcase"],
    ["SO05", "New connection quote and billing", "ZNSV → ZNC; S/4 price shown; billed to FI-CA on completion"],
    ["SO06", "Contractor rents hydrant meter", "ZNSV / MF_NSV_HYDRANT → ZHY; deposit in S/4"],
    ["SO07", "Second leak order, same premise (negative)", "Blocked by validation"],
    ["SO08", "Order without premise (negative)", "Validation error; not replicated"],
    ["SO09", "Unable to complete – no access", "User status; agent calls customer; new appointment / order"],
    ["SO10", "Move-in turn-on", "Created by S/4; premise count / deep link"],
    ["SO11", "Replication error", "Monitoring; Replicate after fix"],
], [0.5, 2.4, 4.1], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Incident CEC-CRM-SRVO for DEV / TEST / PRD", "SAP"],
    ["2", "MSO1 / MSI1, item categories, PM order-type / priority mapping, SERV products, FI-CA billing, IUEQ, Notes 3246547 / 3330419", "S/4 (8.3)"],
    ["3", "Order types ZLK, ZPF, ZTO, ZMT, ZMS, ZWQ, ZNC, ZHY; priorities; user statuses; rejection reasons; item status / categories", f"{AS} Service Orders"],
    ["4", "Party schema: Account mandatory / unique; Contact; Bill-To / Payer; Service and Support Team", f"{AS} Service Order › Party Schema"],
    ["5", "Value mapping: order type → MSO1 + item category; priority; user status; rejection; channel; division; item category; UoM; note types", "8.1"],
    ["6", "Org model; ID mapping for service org and sales area", "8.1"],
    ["7", "Integrate Service Order with External System; SAP iFlows + NNWW extension iFlow (reference objects) + utilities application extension (status back)", "Integration (9)"],
    ["8", "Extension fields premise / installation / device / case ID; validations (validation rule)", "6.1"],
    ["9", "Optional pricing simulation webhook for chargeable types", "8.1"],
    ["10", "Autoflow: case Z2 on replication, Z5 on completion, notification", "5.0.0E / N"],
    ["11", "Service Order service per role; code-list restriction on user status", "2.4"],
    ["12", "Layouts / timeline: reference-object section, document flow, amounts, planned dates", "Adaptation"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SOT-1", "ZLK from ZFLD case", "MSO + PM in S/4; S/4 ID in header / document flow; case Z2"],
    ["SOT-2", "Reference objects", "Premise / installation / device on MSO / PM"],
    ["SOT-3", "Completion in Clevest", "Completed + planned dates in SC V2; case Z5; notification"],
    ["SOT-4", "Cancel after dispatch", "S/4 rejected; PM do-not-execute; Clevest job withdrawn"],
    ["SOT-5", "Chargeable ZNC", "S/4 price shown; billing → FI-CA"],
    ["SOT-6", "Duplicate order same premise / type", "Blocked"],
    ["SOT-7", "Order without premise", "Validation error"],
    ["SOT-8", "Unmapped order type", "Error in monitoring; Replicate after mapping"],
    ["SOT-9", "Change item after replication", "Not allowed; delete / re-add works"],
    ["SOT-10", "CSR sets user status", "Not allowed"],
    ["SOT-11", "Priority Immediate", "PM priority 1; red in SC V2"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Legacy vs Enterprise org model", "S/4 team / integration"],
    ["Final order types and S/4 item-category mapping", "BPD-05 / S/4"],
    ["User-status set and Clevest → S/4 → SC V2 chain", "BPD-05 / integration"],
    ["Pricing simulation for chargeable orders", "BPD-05"],
    ["Emergency dispatch for main breaks", "BPD-04 / operations"],
    ["Duplicate check incl. S/4-only orders", "BPD-05 / build"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AI Worked example – service quotes (go-live: not used; Phase 2 option)", 3)
D.body("Service quote processing offers services on specific terms with fixed conditions; the customer reviews the costs and accepts or rejects (Solution Guide §21).")
D.table(["Item", "Rule"], [
    ["Enablement", "Not on by default – SAP incident CEC-CRM-SRVQ (separate from service orders, CEC-CRM-SRVO)"],
    ["Settings › Service Quotes", "Service quotation types, service item categories, rejection reasons, party schema (mandatory, determination steps)"],
    ["Accept / reject", "Actions › Accept or Reject with reason → lifecycle Completed"],
    ["Replication", "Inbound Replicate / Confirm Service Quotation from External System; outbound Replicate / Confirm to External System; iFlows in SAP Service Cloud Integration with SAP S/4HANA (both directions)"],
    ["S/4 release", "Released or completed quotations replicate from S/4HANA 2025 FPS0 or later; earlier releases need a Last Changed extension field (Key User Extensibility) – target S/4HANA 2025 meets this"],
    ["Replicated fields", "Header: description, order type (create only), parties, registered product, requested start / end, sales area, net / gross / tax, lifecycle status. Items: line, description, product, item category, planned qty / UoM"],
    ["Flow", "Priced in S/4 → replicated to SC V2 → agent presents and records acceptance → acceptance replicated to S/4 → follow-up S/4 service order"],
    ["API", "service-quotation-service/serviceQuotations (POST / PATCH / PUT / GET)"],
    ["Other", "Custom header fields, code-list restrictions, custom code lists, one status schema per entity (5.0.0N)"],
], [1.4, 5.6], size=6.2)
D.body("Not at go-live; Phase 2 option – consistent with the settings card (13.0: Not relevant – quotes prepared in S/4 / engineering, revisit with ZNSV), the Functional Scope by Model (Phase 2 option: SC V2 service quotes for new connections, mapped to S/4 MSQ1) and 8.3 (MSQ1 quotation if used).", "Scope:")
D.table(["Need", "Go-live", "Phase 2 with service quotes"], [
    ["New service connection / tap fee (ZNSV, engineering estimate)", "Engineering estimate in S/4 (or outside); CSR gives the amount from the ZNSV case / letter; payment, then ZNC order", "S/4 MSQ1 quote → SC V2 → CSR presents, Accept / Reject → acceptance creates S/4 ZNC order"],
    ["Meter size change (ZMS)", "Rate table / pricing simulation on the service order (5.0.0AH)", "Quote only if engineering work needed"],
    ["Hydrant meter rental (ZHY)", "Fixed fee and deposit (rate table); ZHY order", "Not needed"],
    ["Meter test fee (ZMT)", "Fixed fee per policy", "Not needed"],
    ["Damage claims / third-party repairs", "ZCMP / claims; S/4 billing", "Not service quotes"],
], [1.8, 2.6, 2.6], size=6.2)
D.body("1) If customers must formally accept a written estimate before work and this is frequent in the contact centre, Phase 2 quotes give an audit trail (acceptance in SC V2 → S/4); if engineering deals directly with developers / plumbers, quotes stay in S/4 (BPD-05). "
       "2) Release requirement met (S/4HANA 2025, FPS0 or later) – confirm FPS at build. "
       "3) Service quotes have their own status schema (5.0.0N) – Phase 2 only. "
       "4) Acceptance does not collect payment – prepayment / deposit in S/4 FI-CA (down payment request), order released after payment. "
       "5) Estimate letters from S/4 output (BPD-08 letter catalogue), not SC V2.", "Review points:")
D.table(["ID", "Use case", "Go-live", "Phase 2 option"], [
    ["SQ01", "Developer asks cost of a new 1\" service", "ZNSV; engineering estimate; amount in note / letter", "MSQ1 quote replicated; CSR presents; Accept → ZNC order"],
    ["SQ02", "Customer accepts by phone", "Note on ZNSV; engineering creates order", "Accept in SC V2 → S/4 → follow-up order"],
    ["SQ03", "Customer rejects (too expensive)", "ZNSV closed with reason", "Reject 'Price'; quote Completed"],
    ["SQ04", "Meter size change fee", "Pricing simulation on ZMS order", "Same"],
    ["SQ05", "Hydrant meter rental", "Rate table; ZHY order", "Same"],
], [0.5, 1.9, 2.3, 2.3], size=6.2)
D.table(["#", "Step", "When"], [
    ["1", "No CEC-CRM-SRVQ incident; no service-quote settings or replication", "Go-live"],
    ["2", "No Service Quotes work centre in roles (2.4, 13.0)", "Go-live"],
    ["3", "Chargeable pricing via service orders (5.0.0AH) and Library / rate table (4.12)", "Go-live"],
    ["4", "Incident CEC-CRM-SRVQ (DEV / TEST / PRD)", "Phase 2"],
    ["5", "Quotation type ZNQ New connection quote (+ ZMQ meter size change if needed); item categories mapped to MSQ1 items", "Phase 2"],
    ["6", "Rejection reasons Price, Timing, Went with another contractor, Project cancelled, Duplicate", "Phase 2"],
    ["7", "Party schema: Account mandatory, Contact, Bill-To / Payer, Service and Support Team = Engineering / New Service", "Phase 2"],
    ["8", "Quotation replication / confirmation in and out; iFlows; S/4 MSQ1 → MSO1 follow-up", "Phase 2"],
    ["9", "Service-quote status schema (5.0.0N); role Z_ENGINEERING; CSRs accept / reject only", "Phase 2"],
    ["10", "Autoflow on Accept: ZNSV case Z2 / engineering task; down payment in S/4", "Phase 2"],
], [0.3, 5.0, 1.7], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["SQT-1", "Business roles (go-live)", "No Service Quotes work centre"],
    ["SQT-2", "Chargeable ZNC order (go-live)", "S/4 price on the service order"],
    ["SQT-3", "MSQ1 released in S/4 (Phase 2)", "Quote in SC V2 with net / tax / gross"],
    ["SQT-4", "Accept in SC V2 (Phase 2)", "Acceptance in S/4; follow-up order"],
    ["SQT-5", "Reject with reason (Phase 2)", "Quote Completed; reason in S/4"],
], [0.6, 3.0, 3.4], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Service quotes not at go-live", "BPD-05"],
    ["Phase 2 new-connection quotes in SC V2", "BPD-05 / roadmap"],
    ["Payment-before-work handling (S/4 down payment)", "BPD-05 / FI-CA"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AJ Visits (not used)", 3)
D.table(["Item", "Rule (Solution Guide §14.3.10; Sales Cloud visit features; What's New)"], [
    ["Purpose", "Sales / account visit management – planned visits to accounts (individual customers since May 2026) by reps working from the SC V2 app"],
    ["Visit planning", "Visit plans per account / sales area / visit type (frequency, visiting days, duration, preparation time); route groups; dynamic visit planning with user work times; account Visiting Information (due date, next planned, last visited, visiting / delivery hours)"],
    ["Visit object", "Type, owner, date / time, check-in / check-out, tasks / surveys / notes; overdue filters (November 2025)"],
    ["Service link", "Create visits from a case (restricted availability, September 2025); visit summary as attachment in autoflow e-mails (September 2026)"],
    ["Prerequisites", "Sales data on the account (sales org / distribution channel / division), visit types, visit roles, mobile app for reps; visits count as limited-user transactions"],
    ["Not provided", "No crew dispatch, scheduling optimisation, work orders, materials, time confirmation or S/4 order integration – field service / EAM"],
], [1.3, 5.7], size=6.2)
D.body("Not used.", "Scope:")
D.table(["Need that sounds like a 'visit'", "Where it is handled", "Why not SC V2 visits"], [
    ["Field crew visit – leak, meter, turn-on / off, re-read, investigation", "Service order → S/4 PM order → Clevest (5.0.0AH); status back to the case (Z2 / Z5)", "Crews are not SC V2 users; dispatch and completion in S/4 / Clevest"],
    ["Water-quality home visit / sampling", "ZWQ service order or Water Quality scheduling; ZWQL Z2 / Z5", "Regulatory record in the WQ system"],
    ["Backflow / cross-connection inspection", "Backflow system + ZBKF case; inspection order if dispatched", "Compliance schedule in the backflow system"],
    ["AMI meter exchange appointments", "Clevest / AMI vendor by wave (MF_MTR_EXCH)", "Mass work scheduling"],
    ["Customer appointment at the office", "In-person type ZAPT (4.2.4)", "Not a field visit"],
    ["Commercial / key-account relationship visits", "Not in scope; revisit if account management is added (5.0.0Y)", "Needs sales org / territories / visit plans"],
    ["Customer-promised callback", "Task (4.8) or phone call result (4.2.0)", "–"],
], [2.0, 2.8, 2.2], size=6.0)
D.body("1) 'Create visits from a case' produces an SC V2 visit with no S/4 order, no Clevest dispatch and no cost / time capture – always use service orders. "
       "2) Mobile app is supervisors-only (4.6); visits assume reps on mobile. "
       "3) Sales org / distribution channel / division exist only for integration (5.0.0T / 5.0.0V), not visit planning. "
       "4) Global Calendar stays unused (4.9); field appointments come from S/4 / Clevest. "
       "5) Future WQ / cross-connection inspectors not on Clevest: decide visit from case + mobile vs a service order – service order recommended. "
       "6) Keep visit apps out of roles; hide 'Create visit' on the case if the restricted feature appears.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["VS01", "Leak investigation at a premise", "ZLK service order → Clevest; case Z2 / Z5"],
    ["VS02", "Water-quality sampling visit", "ZWQ order (or WQ scheduling); ZWQL statuses"],
    ["VS03", "Backflow inspection due", "Backflow system; ZBKF case if the customer contacts us"],
    ["VS04", "AMI meter exchange appointment", "Clevest / AMI vendor wave; MF_MTR_EXCH for questions"],
    ["VS05", "'When is the crew coming?'", "Service-order status / planned date on the case (TR05)"],
    ["VS06", "Developer meets Engineering at the office", "In-person ZAPT; ZNSV case"],
    ["VS07", "Agent tries to create a visit from a case", "Not offered (role / adaptation)"],
    ["VS08", "Commercial account review meeting", "Not supported; task or appointment if needed"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "No visit types, visit plans, route groups or dynamic visit planning", "–"],
    ["2", "No visit services / apps in business roles", f"{AS} Users and Control (2.4.1)"],
    ["3", "Hide 'Create visit' on the case if the restricted feature appears", "Adaptation"],
    ["4", "Field work via service orders; dates back to the case", "5.0.0AH, TR05"],
    ["5", "Settings card Visits = Not relevant", "13.0"],
    ["6", "Decision record: visits not used, field work via service orders", "BPD-05"],
], [0.3, 4.6, 2.1], size=6.4)
D.table(["Test", "Steps", "Expected"], [
    ["VST-1", "Agent role menu", "No Visits work center"],
    ["VST-2", "Case detail actions", "No 'Create visit'"],
    ["VST-3", "Field follow-up from a case", "Service order created and replicated (5.0.0AH tests)"],
    ["VST-4", "Account detail", "No visit plan / visiting information used"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Visits not used", "BPD-05"],
    ["Future WQ / inspector home visits: service order vs visit (default service order)", "BPD-05 / Water Quality"],
    ["Revisit if commercial account management is added", "Roadmap"],
], [4.6, 2.4], size=6.6)

D.h("5.0.0AK Appointments (office meetings only)", 3)
D.table(["Item", "Rule (Solution Guide §13–14, §45.2.4; What's New)"], [
    ["Object", "Appointment activity: subject, start / end, owner, attendees (employees, customer / contact), location, related account / case; worklist, quick view, detail; user Calendar and Global Calendar (calendarService) per org unit"],
    ["Create from", "Appointments work center, account / individual customer, case Activities section (restricted availability, July 2025), Customer Hub follow-up (restricted availability, June 2026)"],
    ["Automation", "Create Appointment from a case action step (March 2026) with status logging (April 2026); appointments can schedule a phone call"],
    ["Microsoft Teams", "Optional Teams meeting on an appointment (cannot be removed once saved); needs Teams integration and Azure set-up"],
    ["Not provided", "No crew scheduling, slot / capacity booking for field work or customer self-booking – field service"],
    ["Licensing", "Appointments count as limited-user transactions"],
], [1.3, 5.7], size=6.2)
D.body("Limited use – office meetings only.", "Scope:")
D.table(["Appointment need", "Where", "SC V2 appointment?"], [
    ["Field appointment – leak check, meter test, turn-on, AMI exchange, WQ sampling", "Service order → S/4 → Clevest; planned date / window back to the case (5.0.0AH, TR05)", "No"],
    ["Customer self-booking", "Customer portal / Clevest if offered", "No"],
    ["Callback at a promised time", "Task with due date / time (4.8, call result Callback required)", "No"],
    ["Office meeting – developer with Engineering / New Service, payment-plan counselling, formal complaint meeting, estate meeting", "SC V2 appointment linked to the case, owner = employee; in-person ZAPT logged on arrival (4.2.4)", "Yes"],
    ["Internal meeting", "Outlook / Teams", "No"],
    ["Video appointment (if offered)", "Zoom link in location / notes", "Optional"],
], [2.6, 3.0, 1.4], size=6.2)
D.body("Created from the case (Activities section) to stay linked; types Office meeting, Complaint meeting, Payment counselling, Developer meeting (delivered or Z codes – verify setting); no automatic create-appointment action step at go-live (option for ZCMP manager meeting after Investigation – decision); no Teams collaboration (Zoom platform, CSRF Strict); confirmation by agent with template TR24; Global Calendar not used; no Outlook sync configured (verify availability).", "Rules:")
D.body("1) Never book field appointments as SC V2 appointments – no dispatch or crew calendar and conflicting dates for the customer. "
       "2) Employees live in Outlook – without sync, risk of double booking; option: owner also accepts an Outlook invite, or keep office meetings only in Outlook and log ZAPT (decision). "
       "3) Engineering / New Service and supervisors need the appointment app; limited users count transactions. "
       "4) Teams is the only SAP-integrated meeting tool – Zoom links are text only. "
       "5) No sensitive details in subject / description (visible to all with access). "
       "6) Office meetings are counted via ZAPT in-person interactions, not appointments.", "Review points:")
D.table(["ID", "Use case", "Handling"], [
    ["AM01", "Developer books a meeting on a new connection", "Appointment from ZNSV, owner Engineering; TR24; ZAPT on arrival"],
    ["AM02", "Formal complaint needs a manager meeting", "Appointment from ZCMP (manual or action step if decided)"],
    ["AM03", "Payment-plan counselling", "Appointment from ZPAY / ZCOL; ZAPT on arrival"],
    ["AM04", "Executor meeting on a deceased account", "Appointment from ZTPJ / contract account; restricted role"],
    ["AM05", "Callback at 3 pm", "Task with due time – not an appointment"],
    ["AM06", "Leak check visit requested", "Service order → Clevest; date on the case – not an appointment"],
    ["AM07", "AMI exchange date question", "Clevest / AMI wave – no appointment"],
    ["AM08", "Manager reviews tomorrow's meetings", "My Calendar / appointments worklist"],
    ["AM09", "Customer cancels a meeting", "Appointment cancelled; note on the case"],
    ["AM10", "Agent tries Teams collaboration", "Not available"],
], [0.5, 2.6, 3.9], size=6.4)
D.table(["#", "Step", "Where"], [
    ["1", "Decision: office meetings only; SC V2 calendar vs Outlook; ZCMP action step", "BPD-03"],
    ["2", "Appointment service + app for Engineering / New Service, Credit & Collections, supervisors, CS managers; not limited users", f"{AS} Users and Control (2.4.1)"],
    ["3", "Appointment types: Office meeting, Complaint meeting, Payment counselling, Developer meeting", "Appointment settings (verify)"],
    ["4", "Case Activities section on ZNSV, ZCMP, ZPAY, ZCOL, ZTPJ layouts", "Adaptation"],
    ["5", "Optional ZCMP action step 'Create appointment'; automation log check", "5.0.0H / 5.0.0Q, 5.0.0E"],
    ["6", "E-mail template TR24 Office appointment confirmation", "4.3.3"],
    ["7", "Teams integration not configured; Global Calendar not used", "–"],
    ["8", "Field via service orders, callbacks via tasks, office meetings via appointments + ZAPT", "Training"],
], [0.3, 4.6, 2.1], size=6.2)
D.table(["Test", "Steps", "Expected"], [
    ["AMT-1", "Appointment from ZNSV case", "Linked to the case; in owner's calendar"],
    ["AMT-2", "Send TR24", "Date / time / location in US format, Eastern time"],
    ["AMT-3", "ZCMP action step (if configured)", "Appointment created; status log entry"],
    ["AMT-4", "Role without appointment app", "No work center / create option"],
    ["AMT-5", "Cancel an appointment", "Cancelled; visible on the case"],
    ["AMT-6", "Teams option", "Not offered"],
    ["AMT-7", "Field follow-up from a case", "Service order, not appointment (5.0.0AH)"],
], [0.6, 2.8, 3.6], size=6.6)
D.table(["Decision", "Where decided"], [
    ["Appointments for office meetings only", "BPD-03"],
    ["SC V2 calendar vs Outlook for office meetings", "BPD-03 / City IT"],
    ["Appointment types list", "BPD-03"],
    ["ZCMP automatic manager-meeting step", "BPD-03"],
    ["TR24 template", "BPD-08"],
    ["Video meetings (Zoom link only)", "BPD-03"],
], [4.6, 2.4], size=6.6)

D.h("5.0.1 Worked example – case type ZADJ Adjustment / credit and its categories", 3)
D.body("ZADJ is a case type (the process); its categories (the reason) come from the Billing & Payments service catalog. A catalog can only be attached to a case type while the case type is still a draft, so build in this order: catalog and categories → status schema → case type → determination rules → test.")
D.table(["#", "Where", "What to do", "Value / note"], [
    ["1", f"{AS} Service Catalogs › Catalog Definition", "Open or create catalog Billing & Payments (Name, ID, Description) › select the entities it is used for", "Entities: Case (add Email / Phone Call if agents categorise those too)"],
    ["2", "Same catalog", "Add Parent Category 'Adjustments' › Add Subcategory per reason (Name, ID, Description) › Save", "IDs are permanent – agree them first; up to 4 levels; proposal in the table below"],
    ["3", "Same catalog", "Activate the catalog (header) and the categories", "Deactivation is irreversible – a deactivated category cannot be re-activated"],
    ["4", f"{AS} Cases › Status Dictionary Entries; Status Schemas", "Check Z3 Pending Approval exists and schema ZA contains it", "Schema ZA: Open, In Process, Z3, Customer Action, Completed, Closed"],
    ["5", f"{AS} Cases › Case Types", "Select the active Sample Case Type › Action › Copy to New Case Type › code ZADJ, description 'Adjustment / credit', business units › Create", "Code starts with Z, ≤4 characters, no spaces"],
    ["6", "ZADJ › General Settings", "Status schema ZA; number range (View/edit number range table); select catalog Billing & Payments – now, while draft", "Catalog cannot be added after activation"],
    ["7", "ZADJ › Case Flow", "Phases and steps (next table); add preconditions where a step needs data first", "Steps: To-Do, Input, Approval, Autoflow, Mashup, Assignment"],
    ["8", "ZADJ › Relationship Settings", "Completion mechanism for main and subcases (ZADJ is often a subcase of ZHBL)", "Parent ZHBL completes after ZADJ"],
    ["9", "ZADJ › Additional Features / Feature Settings", "Business document if needed; enable features used (notes, attachments, forms)", "Leak-adjustment request form (section 5.1)"],
    ["10", "ZADJ", "Save › Close (draft) for review, then Activate", "Active version used for new cases"],
    ["11", f"{AS} Cases › Service Level Determination; Case Routing to Team", "Rule: case type ZADJ (× category × priority) → SL-FIN; route to Billing back office", "Service level SL-FIN"],
    ["12", f"{AS} Business Flow › Approval", "Approval on ZADJ by amount band (e.g. ≤ $100 team lead, > $100 billing supervisor – values per BPD-04)", "Parallel only, ≤10 steps / approvers"],
    ["13", f"{AS} Extensibility › Page Layouts / Forms determination", "Mandatory fields for ZADJ; leak-adjustment form determined for category Adjustments › Leak", "Per Case Intake Forms guide"],
    ["14", "Test", "Create a ZADJ case for a test customer › pick category › run the flow › request approval › approve › complete", "Category list shows only Billing & Payments; SLA SL-FIN; approval reaches the approver; Z3 while pending"],
], [0.3, 1.8, 2.9, 2.0], size=6.4)
D.table(["Category ID (proposal)", "Name", "Level", "Use"], [
    ["BP_ADJ", "Adjustments", "1", "Parent – not selectable alone if the case type requires a leaf"],
    ["BP_ADJ_LEAK", "Leak adjustment", "2", "Customer-side leak repaired; policy share of excess usage"],
    ["BP_ADJ_FROZEN", "Frozen / burst pipe", "2", "Weather-related burst"],
    ["BP_ADJ_XMTR", "Cross-meter / wrong premise", "2", "Meter linked to the wrong premise; rebill both"],
    ["BP_ADJ_EST", "Estimated read correction", "2", "Estimate replaced by actual read"],
    ["BP_ADJ_FEE", "Fee waiver", "2", "Late, reconnect or NSF fee waived"],
    ["BP_ADJ_COURT", "Courtesy credit", "2", "Goodwill credit within the agent limit"],
], [1.6, 1.6, 0.5, 3.3], size=6.6)
D.table(["Phase", "Step", "Type", "Detail"], [
    ["Intake", "Capture adjustment request", "Input", "Category, period, amount requested, contract account; leak-adjustment form for BP_ADJ_LEAK"],
    ["Intake", "Evidence received", "To-Do (mandatory)", "Plumber invoice / photos attached (attachment type ZPHO); precondition: attachment present"],
    ["Review", "Check policy and history", "To-Do (mandatory)", "Adjustments in last 12 months; ZINT note with the Adjustment justification template (NT03)"],
    ["Review", "Approval", "Approval", "By amount band; status Z3 while pending"],
    ["Post", "Post credit in S/4HANA", "To-Do / Mashup", "Back office posts in S/4 (FI-CA); reference in the case"],
    ["Close", "Inform customer", "Autoflow", "Resolution e-mail; ZRES note"],
], [0.9, 1.7, 1.2, 3.2], size=6.6)

D.h("5.1 Business flow, approvals, forms and alerts", 2)
steps([
    ("Autoflow", f"{AS} Business Flow › Autoflow (≤50 rules / entity)", "Case: escalation → supervisor notification; completed → resolution e-mail; service-order status change → customer e-mail. Case status Z2 / Z5 from service-order status via integration or case-flow assignment – verify. Rules in 5.0.0E", "SG 557–563"),
    ("Scheduled autoflow", f"{AS} Business Flow › Scheduled Autoflow", "Customer Action > 10 days → reminder; callback due; regulatory milestone − 2 days", "SG 564–569"),
    ("Approvals", f"{AS} Business Flow › Approval", "ZADJ by amount band; ZCOL holds / waivers; ZCMP formal response. Parallel only (no sequential) – ≤10 steps / approvers", "SG 571–576"),
    ("Feedback", f"{AS} Business Flow › Feedback", "Decision needed – see 5.0.0F (Qualtrics not licensed today)", "SG 576–578"),
    ("Forms", "Forms › Create Forms", "Water-quality intake, leak-adjustment request, backflow test dispute, main-break report (no personal data)", "SG 428–438"),
    ("Internal alerts", f"{AS} Alerts › Alert Groups / Alert Types", "Repeat contact (≥3 cases in 30 days), open complaint, key account – full alert list, SAP rules and external S/4 alerts in 5.0.0J", "SG 579–585"),
])

# ================================================================ 7 extensibility
D.h("6. Extensibility Configuration", 1)
steps([
    ("Extension fields – Case", f"{AS} Extensibility › Extensibility Administration › Case › Custom Fields", "Contract account, premise, installation, division, S/4 order no./status, BPEM no., device no., AMI alert type, adjustment amount / reason, jurisdiction, regulatory flag, letter type, callback date", "SG 92–100"),
    ("Extension fields – Individual Customer / Account", "… › Individual Customer / Account", "Language preference, critical-need flag, bankruptcy status, owner / tenant", "SG 92"),
    ("Extension fields – Contract Account / Premise / Move / Service Order", "… › entity", "Per Case Design §3 (bankruptcy, PromisePay, jurisdiction, hydrant, backflow, LCRR material, access notes; move reason; order premise / installation / device)", "SG 92; AO 50–56"),
    ("Custom logic enablement", "SAP support ticket", "Request custom logic for Case, Move Integration Service, Contract Account, Individual Customer, Account, Service Order", "SG 101, 122"),
    ("Validations / determinations", "Extensibility Administration › entity › Validations / Determinations", "Per Case Design §2.8 and §3 (validation rule) – re-key per tenant (not transported)", "SG 101–106"),
    ("External hook", "Extensibility Administration › Case › External Hooks", "Pre-hook to CPI endpoint checking open S/4 orders / BPEM", "SG 107–110"),
    ("Page layouts and rules", f"{AS} Extensibility › Page Layouts / Dynamic Property Rules", "Layouts per business role; mandatory fields by case type", "SG 123–129"),
    ("Mashups", f"{AS} Extensibility › Mashups", "S/4 Fiori deep links (owner allocation, BPEM, backflow, service-order list); Sentryx usage; CAA1 web GUI (if kept)", "SG 133–146; AO 19"),
    ("Letter request custom service", f"{AS} Extensibility › Custom Services", "Entity-based custom service 'Request Letter' → CPI (D3 / D7)", "SG 152–156"),
])

D.h("6.1 Worked example – extensibility scope, transport and use cases", 2)
D.body("Extensibility adds client-specific fields, rules, screens and connections without changing SAP code (Solution Guide §11).")
D.table(["Tool", "What it does", "Key limits", "Scope"], [
    ["Extension fields", "New fields on an entity (text, number, amount, date, checkbox, code list …)", "150 per root entity, 30 per sub-entity; ≤100 codes in a field code list; ≤10 searchable; deletion loses data", "Core – case, customer, contract account, premise, move, service order"],
    ["Custom logic – validations", "Block a save with a message", "20 per entity; enabled per entity by SAP support ticket", "In scope"],
    ["Custom logic – determinations", "Set a field value on save", "10 per entity; ≤20 Else-If branches", "In scope"],
    ["Custom logic – external hooks", "Call an external API before / after save", "Must be fast; not copied in tenant copies", "Limited – one S/4 check via Integration Suite"],
    ["Dynamic property rules", "Mandatory / read-only / hidden by condition or role", "Some entities need a support ticket", "In scope – mandatory fields by case type"],
    ["Page layouts + assignment rules", "Layouts per role or condition", "–", "In scope – CSR, back office, supervisor"],
    ["Custom code lists + restrictions", "Own picklists; dependent or role-based filtering", "100 lists × 2,000 values", "In scope – jurisdiction, adjustment / hold reason, letter type"],
    ["Mashups (HTML, URL, web component)", "Embed / link external screens with parameters", "URL allowed in Content Security Policy", "Core – S/4 Fiori, Sentryx, Clevest / GIS links"],
    ["Custom services", "Own objects with list, detail, quick-create, timeline; data outside SC V2", "30 total, ≤15 entity-based", "One – 'Request Letter' (D3 / D7)"],
    ["Forms", "Intake forms on a case", "–", "Per Case Intake Forms guide"],
    ["Language adaptation", "Rename labels, translations", "–", "Spanish only if required"],
    ["SAP Build Apps", "Low-code apps embedded in SC V2", "Included from 100 users, otherwise licence", "Out of scope for go-live"],
    ["Side-by-side (BTP / Kyma / CAP)", "Full custom applications", "Separate BTP licence", "Out of scope – only Integration Suite licensed"],
], [1.4, 2.0, 1.9, 1.7], size=6.2)
D.table(["Transport rule (change project, SG §51.5, §56.5.24)", "Consequence"], [
    ["Transported: extension fields, field attributes, page layouts, assignment rules, data privacy; mashups", "Create once in DEV; edit mashup URLs in the target"],
    ["Not transported: custom logic (validations, determinations, dynamic properties, external hooks), custom logic administration, code-list restrictions, custom services, language adaptation", "Rebuild in TEST and PRD from a re-key checklist"],
    ["Business roles are transported, but not their user assignments and not Specific Employee / Org Unit restriction rules (SG 56.5.24)", "Transport roles first (same ID, name and description), then layouts and assignment rules; set user assignments and PRD-specific rules per tenant"],
    ["Initial-load publishing deletes all custom logic in the target", "Rebuild custom logic after every initial load"],
    ["Field with same name but different type, or extra fields in the target, fail the initial load", "Create extension fields in DEV only"],
], [4.0, 3.0], size=6.4)
D.table(["ID", "Use case", "Tool", "Detail"], [
    ["EX01", "S/4 context on the case", "Extension fields", "Contract account, premise, installation, division, device, S/4 order no. / status, BPEM no."],
    ["EX02", "Adjustment approval data", "Field + validation", "Adjustment amount and reason required before the ZADJ approval step"],
    ["EX03", "Disconnection hold", "Fields + validation", "Hold reason and end date; end date in the future and ≤90 days (confirm)"],
    ["EX04", "Jurisdiction default", "Determination", "Jurisdiction from the premise – used for routing and service levels"],
    ["EX05", "Critical-need customer", "Customer field + alert", "Medical / critical-need flag as a banner; excluded from surveys and disconnection"],
    ["EX06", "Mandatory fields by case type", "Dynamic property rules", "ZMOV move date; ZWQL sample location; ZCMP complaint source"],
    ["EX07", "Role-specific screens", "Page layouts", "CSR (simple), back office (S/4 fields), supervisor (approval / SLA fields)"],
    ["EX08", "Dependent picklists", "Code lists + restrictions", "Category → adjustment reason; letter type by case type"],
    ["EX09", "Duplicate field-order check", "External hook (pre-save)", "Integration Suite checks open S/4 orders at the premise → warning"],
    ["EX10", "S/4 screens inside SC V2", "Mashups", "Owner allocation, BPEM, backflow, service-order list, Sentryx usage"],
    ["EX11", "Letter request", "Custom service", "'Request Letter' → Integration Suite → S/4 (OM05–OM07)"],
    ["EX12", "Reporting dimensions", "Extension fields", "Amounts, reasons, jurisdiction available in analytics (10.12)"],
], [0.5, 1.6, 1.5, 3.4], size=6.4)
D.table(["#", "Step", "Where", "Transported?"], [
    ["1", "Support ticket to enable custom logic / dynamic properties for Case, Individual Customer, Account, Contract Account, Move, Service Order", "SAP support (component per SG §11.2.7)", "– (per tenant)"],
    ["2", "Custom code lists", f"{AS} Extensibility › Code Lists", "Yes"],
    ["3", "Extension fields per entity (Case Design §3)", "Extensibility Administration › entity › Custom Fields", "Yes"],
    ["4", "Field attributes; searchable / filterable (≤10 searchable)", "Same", "Yes"],
    ["5", "Page layouts + assignment rules per role", f"{AS} Extensibility › Page Layouts", "Yes (roles must exist in target)"],
    ["6", "Dynamic property rules", "Extensibility Administration › entity", "No"],
    ["7", "Validations and determinations", "Same › Validations / Determinations", "No"],
    ["8", "External hook – Integration Suite endpoint and communication system", "Same › External Hooks", "No"],
    ["9", "Code-list restrictions (Validation Relevant off for replicated fields)", f"{AS} Extensibility › Code List Restrictions", "No"],
    ["10", "Mashups – allow URL in Content Security Policy, create, add to tabs", f"{AS} Extensibility › Mashups", "Yes (edit URL in target)"],
    ["11", "Custom service 'Request Letter'", f"{AS} Extensibility › Custom Services", "No"],
    ["12", "Monitor hook errors", "Custom Logic › Application Logs", "–"],
], [0.3, 3.0, 2.4, 1.3], size=6.4)
D.table(["Risk", "Mitigation"], [
    ["Field sprawl", "Every field agreed in the design with owner and purpose"],
    ["Slow external hook slows every save", "One hook only; short timeout; warn rather than block when S/4 is unavailable"],
    ["Custom logic lost on initial load / not transported", "Re-key checklist; retest after each transport"],
    ["Deleting a field loses its data", "Never delete after migration – hide instead"],
    ["Role user assignments and Specific Employee / Org Unit rules not transported", "Transport roles before layouts and assignment rules; set user assignments and PRD-specific rules per tenant"],
], [3.0, 4.0], size=6.6)
D.table(["Test", "Steps", "Expected"], [
    ["EXT-1", "Open a case filled by integration / migration", "Each extension field on the right layout and populated"],
    ["EXT-2", "Save ZADJ without amount", "Blocked with the validation message"],
    ["EXT-3", "Save a case with a premise", "Jurisdiction determined"],
    ["EXT-4", "Save ZMOV without move date", "Not possible"],
    ["EXT-5", "Open a case as back office and as CSR", "Each sees its own layout"],
    ["EXT-6", "External hook with an open S/4 order; then with S/4 unavailable", "Warning shown; save still works when S/4 is down; entry in application log"],
    ["EXT-7", "Open each mashup", "Opens with the correct customer / premise"],
    ["EXT-8", "After transport to TEST", "Fields and layouts arrived; custom logic rebuilt per checklist"],
], [0.6, 3.0, 3.4], size=6.6)

# ================================================================ 8 utilities add-on
D.page_break()
D.h("7. Utilities Add-On Configuration", 1)
steps([
    ("Communication system", f"{AS} Integration › Communication Systems", "Display ID = S/4 business system ID; inbound certificate; outbound to CPI host (client certificate / OAuth – not Basic in PRD)", "AO 4–5; SG 780–782"),
    ("Communication configurations", f"{AS} Integration › Communication Configurations › copy", "Premise, Move, Common, Financials, Collections, Contract Account, Master Data (+ 'Integrate Customer Insights with Alerts'); API paths = iFlow endpoints; activate HTTP Data services in scope", "AO 5–6"),
    ("General settings", f"{AS} Utilities › General Settings", "Meter Reading Table switch on", "AO 12–13"),
    ("Code-list import", f"S/4: report ISU_C4C_V2_CODE_LIST_MAPPING → {AS} Utilities › General Settings › Import", "Meter-reading reasons, invoice-reversal reasons, all lock reasons, disconnection process variant and activity status", "AO 13, 23–24, 37"),
    ("Dynamic code lists", f"{AS} (entity) › field", "NNWW-specific codes where S/4 has none", "AO 13–14"),
    ("Move settings", f"{AS} Utilities › Move Processes › General", "Date threshold (e.g., −30 / +60 days – confirm); default address type Premise; country US; USD; default CA New; services active; show deposit and alerts", "AO 14"),
    ("Terms & conditions", f"{AS} Utilities › Move Processes › Terms & Conditions", "NNWW service terms text", "AO 15"),
    ("Adaptation (unhide)", "Adaptation mode", "Disconnection Documents card and tab, Create Invoice, Actions / Reverse, Locks tab, Bank Data tab, Generate Summary, AMI Reconnect, Alerts section; Show Financial Metrics", "AO 20–37, 45"),
    ("Utilities Insights", "Settings (Activate Utilities Insights)", "Enable GenAI premise consumption summary", "AO 34; SG 550"),
    ("Contract-account creation", "S/4 SICF /sap/bc/gui/sap/its/webgui; SCv2 HTML mashup CAA1", "Only if decided (recommended: create CAs in move / transfer only)", "AO 19"),
    ("Object search", "Move configuration › HTTP Data 'Get Utilities Object IDs'", "Deploy iFlow; bind isu_c4c_v2_object_search", "AO 46–47"),
    ("External alerts", "S/4: FM from ISU_C4C_V2_ALERTS_GET (Note 3618340); CPI 'Get Alerts' sample", "NNWW alert logic (G12)", "AO 45–46"),
    ("Audit log", "S/4 table ISU_C4C_V2_AUDIT / view ISU_C4C_V2_ADT_V", "Retention and audit reporting agreed with NNWW Security", "AO 48"),
])
D.h("7.1 S/4HANA notes and proxies", 2)
steps([
    ("Software level", "S/4 system", "S/4HANA 2025 on RISE (SOW target; above the IS-UT 808 FPS1 minimum of the guides); re-validate Note 3502558, premise-replication Note 3484932 and crosswalk Note 3253818 for 2025", "IL 8, 11, 26"),
    ("Previous-release notes", "SNOTE", "3664153, 3646536, 3674953, 3675062, 3675006, 3625979, 3669455 (+3400650), 3675547 – with their manual steps", "AO 11–12"),
    ("Current-release notes", "SNOTE in order", "3570297, 3343911, 3681432, 3691972, 3691975; 3677508, 3677573, 3678732 (pre 3431888), 3676682; 3691715, 3691716, 3691733 (pre 3555616), 3691714 (pre 3572538, 3659632), 3691720 (pre 3664153); 3683175", "AO 9–11"),
    ("Service definitions", "SE80 package ISU_C4C_PROXY", "Create / adjust ISU_C4C_V2_CA_PAYMENT_DATA, _PREMISE_BP, _CA_OVERVIEW, _BP_UTIL_DATA, _CONTRACTS_GET, _INVOICES, _BILL_DOCUMENT, _INSTALLMENT_PLAN, _PAYMENT_PLAN; activate", "AO 7–12"),
    ("Repair", "Reports WS_MANUAL_WEBI_AFTER_IMPORT, WEBI_CHECK_REPAIR", "Only if generation errors", "AO 8"),
])
D.h("7.2 Integration Suite (CPI) – utilities packages and iFlow deployment", 2)
D.table(["#", "Step", "Detail"], [
    ["1", "Copy packages", "CPI › Discover › Integration: copy SAP Service Cloud V2 for Utilities Master Data, Contract Account and Premise integration packages (role AuthGroup.IntegrationDeveloper). Never edit SAP iFlows (clean core – SAP Note cited as 3531297, verify); use externalised parameters and exits"],
    ["2", "Security material", "Monitor › Manage Security › Security Material: user credentials for the SC V2 inbound communication user and the S/4 technical user (names must match the iFlow receiver); or X.509 key pair in the keystore with its alias"],
    ["3", "Deployment method", "Method 1 (recommended): configure and deploy each iFlow. Method 2: Automated Integration Flow Deployment Configurator (Cloud Connector location, S/4 client / host / port) – runtime variables with 400-day retention and annual re-deploy"],
    ["4", "Async replication iFlows (S/4 → CPI → SC V2)", "Sender: user role ESBMessaging.send. Receiver: SC V2 host (no https://), port 443, Internet, chunking on, credential. SOAP: SAP RM, SAP Message ID. Copy the endpoint for SOAMANAGER"],
    ["5", "Sync GET / POST iFlows (SC V2 → CPI → S/4)", "Receiver: S/4 virtual host / port + service path + client (e.g. /sap/bc/srt/scs/sap/isu_c4c_v2_promise_to_pay?sap-client=…), proxy On-Premise via Cloud Connector, credential; location ID if more than one Cloud Connector"],
    ["6", "Custom exits", "More tab: Custom Exit (async) or Request / Response Exit (sync) = true; ProcessDirect receiver to the local exit iFlow; payload kept in CNSRequestPayload / S4HResponsePayload for Groovy"],
    ["7", "Cloud Connector", "Cloud-to-on-premise mapping (ABAP, HTTPS, virtual host), resource /sap/bc/srt/ active; check in BTP cockpit"],
    ["8", "S/4 SOAMANAGER", "Bind inbound isu_c4c_v2_* services; outbound logical ports with CPI endpoints for CO_ISU_C4C_V2_PREM_CONNOBJ_REP, CO_FKK_MDG_CONTRACT_ACCOUNT_BU, CO_ISU_C4C_V2_POD_REPL, CO_ISU_C4C_V2_UTIL_PREMISE_POD"],
    ["9", "SC V2", "Communication system with the CPI runtime host; copy the utilities communication configurations; API paths match CPI endpoints (chapter 7 above)"],
    ["10", "Package updates", "Design › package › Update package; enhanced iFlows redeploy; new iFlows configure and deploy"],
    ["11", "Verification", "All iFlows Started; S/4 exposed in BTP cockpit; ping the four logical ports; initial / delta replication and a sync lookup succeed in SC V2 message monitoring"],
], [0.3, 1.8, 4.9], size=6.2)
D.h("7.3 Value mapping and code lists – where each code is maintained", 2)
D.table(["Layer", "Where", "Codes", "Rule"], [
    ["SC V2 value mapping", f"{AS} Integration › Value Mapping (own group with parent 'Integration with SAP S/4HANA')", "Party role, partner number type, region (local context = country); service order / quotation codes only if SC V2 service orders are used", "Pass-through where codes match; raise error for critical codes"],
    ["Utilities code-list import", "S/4 report ISU_C4C_V2_CODE_LIST_MAPPING → Utilities › General Settings", "13 lists: lock reasons, billing / release blocks, invoice reversal reason, disconnection process variant and activity status, meter reading reasons", "Mandatory; values without S/4 description show a hyphen"],
    ["CPI value mapping", "CPI iFlow value mapping", "Field-length mismatches (e.g. 2-character S/4 classification → 1-character ABC); logical system ↔ communication system per tier", "Explicit"],
    ["Direct alignment", f"{AS} Business Partners code lists", "Industries, titles, legal forms, ID types, relationship categories", "Same keys as S/4 – no mapping"],
], [1.4, 2.0, 2.4, 1.2], size=6.2)
D.body("After each transport, re-assign the communication system and value mapping group on every copied communication configuration – they are not transported. Service order value mappings are deferred while field orders run as S/4 orders (standard service-order integration); this conflicts with the SC V2 service order set-up in chapter 8 – confirm the service order scope.", "Transport and scope:")


# ================================================================ 9 service orders
D.h("8. Service Orders and Products", 1)
D.h("8.1 SCv2 service order configuration", 2)
steps([
    ("Enable service orders", "SAP incident CEC-CRM-SRVO", "Request for all three tenants; scope, settings and tests in 5.0.0AH", "SG 402"),
    ("Service order types", f"{AS} Service Orders › Service Order Types", "ZLK Leak investigation, ZMT Meter test, ZTO Turn-on / off on request, ZPF Pressure / flow check, ZWQ Water-quality visit, ZNC New connection, ZMS Meter size change, ZHY Hydrant meter", "SG 402–403"),
    ("Priorities, user status, rejection reasons, item status, item categories", f"{AS} Service Orders › …", "Priorities as case; user status mirrors S/4 MSO statuses; rejection 'Customer cancelled', 'Duplicate', 'No access'", "SG 403–406"),
    ("Party schema", f"{AS} Service Order › Party Schema", "Account, Contact, Bill-To, Payer, Service and Support Team", "SG 406–407"),
    ("Value mapping", f"{AS} Integration › Value Mapping (group under 'Integration with SAP S/4HANA')", "Order type → MSO1 / item category per process; priority; user status; rejection reason; distribution channel; division; item category; UoM; note types", "SG 788–789; SI 7–8"),
    ("Enterprise org model", "iFlow parameter + ID mapping", "Set per S/4 org model; map service organisation and sales area IDs (ID mapping or Data Import – org replication not available)", "SG 410–411"),
    ("Webhooks", "Communication configuration HTTP Data", "Pricing simulation optional for chargeable orders; warranty determination not used (5.0.0AF)", "SG 407–409"),
    ("Authorisation", "Role › business service 'Service Order (S/4HANA)'", "Verify the service name present in the tenant (documentation differs)", "SG 231, 411; SI 4"),
])
D.h("8.2 Products", 2)
steps([
    ("Product replication", "Communication configuration 'Replicate Product from SAP S/4HANA' + iFlow", "SERV service products used on NNWW orders (and resource-related products if needed); scope, mapping and roles in 5.0.0AA", "SG 609"),
    ("UoM and sales status", f"{AS} Products › Units of Measure / Sales Status Schema", "Aligned with S/4", "SG 606–608"),
])
D.h("8.3 S/4HANA Service – Maintenance Service for Utilities", 2)
steps([
    ("FI-CA for service", "IMG › Service › Master Data › Contract Account › Define Basic Settings", "Activate FI-CA as open-item accounting (available since S/4HANA 2023 FPS00, so in the 2025 target; check the Note 3330419 restrictions for 2025)", "MS 4"),
    ("Item-based accounting", "IMG › Service › Transactions › Settings for Service Transactions › Integration", "Enable item-based accounting (PM order as CO object)", "MS 4"),
    ("Organisational model", "HRALX / PLOGI; org units for service", "Service organisation and service team; BP–org unit integration", "MS 4–8"),
    ("Partner processing", "Partner determination procedures", "Sold-to access sequence IUEQ (activity partner → preceding sold-to → IS-U device sold-to)", "MS 9"),
    ("Products", "Material type SERV; item category groups DIEN / LEIS / NORM", "Maintenance-service products per NNWW service order type", "MS 13"),
    ("Transaction types", "MSO1 order / MSI1 item (MSQ1 quotation if used)", "Item category per NNWW process", "MS 14–15"),
    ("PM integration", "Map order types; map priorities", "MSO1 + MSI1 → NNWW PM order types (e.g., leak, meter test, new connection); priority mapping", "MS 16–17"),
    ("Billing", "BSVO / SVOB, copy control; DIP profile MS000001 for resource-related billing", "Billing on completion for fixed-price services; FI-CA posting", "MS 17–21"),
    ("Notes", "SNOTE", "3246547 (IS-U integration with S/4HANA Service), 3330419 (restrictions documented for 2023; re-check for 2025)", "MS 4"),
])

# ================================================================ 10 integration
D.page_break()
D.h("9. Integration Configuration", 1)
D.h("9.1 Connectivity and certificates", 2)
steps([
    ("Cloud Connector", "Cloud to On-Premise › Access Control", "ABAP system, HTTPS, virtual host:443; resources /sap/bc/srt/ (utilities) and /sap/opu/odata/ (service orders); principal type None", "IL 19–20"),
    ("Certificate trust", "S/4 Maintain Certificate Trust List", "Upload CPI tenant certificate (Base-64)", "IL 9–10"),
    ("Integration admin role", f"{AS} Users and Control › Roles", "Services: adminService, dataConnectorService, inbound/outboundDataConnectorService, valueMappingService, externalIdMappingService …; apps: Communication Systems, Message / Event Monitoring, Value Mapping, External ID Mapping", "SG 776–778"),
])
D.h("9.2 S/4HANA web services", 2)
steps([
    ("Outbound consumer proxies", "SOAMANAGER › Web Service Configuration", "CO_ISU_C4C_V2_PREM_CONNOBJ_REP, CO_FKK_MDG_CONTRACT_ACCOUNT_BU, CO_ISU_C4C_V2_POD_REPL, CO_ISU_C4C_V2_UTIL_PREMISE_POD – logical port to CPI endpoint, X.509, SAP RM", "IL 10–11"),
    ("Inbound services", "SOAMANAGER › Simplified Web Service Configuration", "All isu_c4c_v2_* services in scope (≈47) – X.509 or basic for the CPI user", "IL 12–14"),
    ("Service order OData", "/IWFND/MAINT_SERVICE", "API_SERVICE_ORDER_SRV and API_BUSINESS_PARTNER; technical user role", "SI 5–6"),
    ("Service order notification", "SPROXY CO_CRMS4_SRVO_NOTIFY_REQUEST → WSDL; SOAMANAGER domain, logon data, integration scenario", "Endpoint <CPI>/cxf/S4/CNS/ServiceOrderNotification_Out", "SI 6–7"),
])
D.h("9.3 Cloud Integration", 2)
steps([
    ("Copy packages", "Discover › Integrations", "SCv2 for Utilities Master Data / Contract Account / Premise; SAP Service Cloud Integration with SAP S/4HANA (service orders, products); never edit originals (Note 3531297)", "IL 14–16; SI 9"),
    ("Security material", "Monitor › Security Material", "S/4 technical user; SCv2 communication-system user; SCv2 API user (service orders)", "IL 15; SI 9–10"),
    ("Configure sync iFlows", "Automated Integration Flow Deployment Configurator", "CloudConnectorLocationID, S4Client, S4HostandPort → Deploy All", "IL 17–18"),
    ("Replication iFlows", "Configure › Receiver = SCv2 host:443", "Premise connection object, contract account, POD, premise-POD", "IL 18–19"),
    ("Service order iFlows", "Configure both directions", "Is application extension enabled = true → utilities extension iFlow (standard service-order integration); Extension_Enabled; ReceiverDisplayId; SAP client; currency USD; language EN", "SI 10–12"),
    ("Custom exits", "Externalized parameters", "Custom Exit / Request Exit / Response Exit = true where NNWW fields are mapped (key-user extension)", "IL 29–33"),
    ("NNWW iFlows", "Own package 'NNWW SCv2 Extensions'", "Alerts (G12), letter request (D3 / D7), S/4 events → cases (D4), SMS to case (SC-I07, if decided), automatic interaction from case (SC-I08, if decided), IVR / SEW APIs (outside SvC)", "Solution Design §8.3"),
    ("Address validation (G10)", "SAP standard package 'SAP Sales Cloud and SAP Service Cloud Version 2 Integration with SAP DQM'", "Copy and deploy the SAP package; flows 'Cleanse Address in SAP DQM' and region; OAuth client credentials from the DQM service key; no custom code (G10 option B)", "DQM Address Validation Setup Guide v1.0"),
])
D.h("9.4 SCv2 integration objects", 2)
steps([
    ("Communication systems", f"{AS} Integration › Communication Systems", "S/4 (via CPI), Work Zone (KB), CTI vendor if server-side", "SG 780–782"),
    ("Service order configuration", "Copy 'Integrate Service Order with External System'", "Inbound replicate / confirm; outbound path /http/c4c/v2/s4/serviceOrderToS4", "SI 8–9"),
    ("External ID mapping", f"{AS} Integration › External ID Mapping", "Checked after initial load", "SG 790"),
    ("Monitoring", "Integration › Message Monitoring / Event Monitoring", "Daily check; alert routing to 24/7 support", "SG 778–779"),
])
D.h("9.5 Replication set-up and initial load", 2)
steps([
    ("Contract accounts", "DRFIMG: BO type DRF_0036, outbound implementation DRF_0036_3, PACK_SIZE_BULK = 20; FQEVENTS 1031 → FKK_MDG_OUTBOUND", "Target = SCv2 business system", "IL 21–23"),
    ("Technical objects", "BAdI ISU_C4C_V2_TECH_OBJS_REPL; report ISU_C4C_V2_TECH_OBJECTS_REPL; SWE2 receiver ISU_C4C_V2_TECHOBJ_REP (CONNOBJ change; PREMISES create / change)", "Replace old technical-master-data flow in Master Data configuration", "IL 25–27"),
    ("Business partners", "DRFOUT outbound implementation 986_3", "BPs and relationships after CVI", "IL 28"),
    ("Initial load order", "—", "1 Contract accounts → 2 technical objects → 3 business partners → 4 products; small chunks, check Message Monitoring after each", "IL 20"),
])

# ================================================================ 11 AI & analytics
D.h("10. AI and Analytics", 1)
# AI configuration – content of the AI Configuration Design v1.0, read at build time so both documents stay aligned
import docx as _docx
_AI = os.path.join(os.path.dirname(OUT), "NNWW_SCv2_AI_Configuration_Design_v1.0.docx")
if not os.path.exists(_AI):  # the AI design stayed in Service Cloud when the current documents moved to Latest Docs
    _AI = os.path.join(os.path.dirname(os.path.dirname(OUT)), "NNWW_SCv2_AI_Configuration_Design_v1.0.docx")
AI_T, AI_X, _cur = {}, {}, ""
if os.path.exists(_AI):
    _d = _docx.Document(_AI)
    for _el in _d.element.body.iterchildren():
        _tag = _el.tag.split("}")[1]
        if _tag == "p":
            _p = _docx.text.paragraph.Paragraph(_el, _d)
            if _p.style.name.startswith("Heading"):
                _cur = _p.text.strip().split(" ", 1)[-1]
            elif _p.text.strip() and _cur:
                AI_X.setdefault(_cur, []).append(_p.text.strip())
        elif _tag == "tbl" and _cur:
            _t = _docx.table.Table(_el, _d)
            AI_T.setdefault(_cur, [[c.text.strip() for c in r.cells] for r in _t.rows])


def ai_bullets(key):
    for t in AI_X.get(key, []):
        lead, _, rest = t.partition(". ")
        D.bullet(rest, lead + ".") if rest and len(lead) < 45 else D.bullet(t)


def ai_table(key, widths, size=7.4):
    if key in AI_T:
        D.table(AI_T[key][0], AI_T[key][1:], widths, size=size)


D.body("SAP Service Cloud V2 AI is configured as SAP-delivered features only – Intelligent Services (classic machine learning, embedded), generative AI on SAP AI Units, "
       "and Joule. This chapter carries the full AI Configuration Design v1.0: principles, licensing, the feature catalogue with NNWW decisions, rollout, configuration steps, "
       "prompts, AI Unit usage, governance, testing, KPIs and open decisions. Analytics configuration closes the chapter (10.12).")
D.h("10.1 AI principles", 2)
ai_bullets("Principles")
D.h("10.2 Licensing and consumption model", 2)
for t in AI_X.get("Licensing and Consumption Model", []):
    D.bullet(t)
D.h("10.3 AI feature catalogue and decisions", 2)
ai_table("Feature Catalogue and Decisions", [1.1, 0.7, 1.4, 1.4, 1.0, 0.8, 0.6], size=6.8)
D.h("10.4 AI rollout plan", 2)
ai_table("Rollout Plan", [0.8, 1.2, 3.0, 2.0])
for t in AI_X.get("Rollout Plan", []):
    D.body(t)
D.h("10.5 AI configuration steps", 2)
if "Configuration Steps" in AI_T:
    steps([tuple(r[1:5]) for r in AI_T["Configuration Steps"][1:]])
else:
    steps([
        ("Generative AI", "SAP incident CEC-CRM-ML; role › mlScenarioManagementGenAIService", "Case summary, e-mail drafter, account synopsis, AI duplicate check, business-information extraction, Utilities Insights; PII-removal exit", "SG 538–550"),
        ("Intelligent services", f"{AS} Machine Learning › Intelligent Service", "After ~6 months of cases: case categorisation, case-type determination, similar-case recommendation, sentiment", "SG 517–537")])
ai_screens({"S072", "S071", "S074", "S076"}, "used by the AI configuration steps above")
D.h("10.6 E-mail drafter prompt catalogue", 2)
for t in AI_X.get("E-mail Drafter Prompt Catalogue", []):
    D.body(t)
ai_table("E-mail Drafter Prompt Catalogue", [1.4, 1.4, 4.2])
D.h("10.7 AI Unit usage model", 2)
for t in AI_X.get("AI Unit Usage Model", []):
    D.body(t)
ai_table("AI Unit Usage Model", [2.0, 3.4, 1.6])
D.h("10.8 AI governance", 2)
ai_table("Governance", [1.6, 5.4])
D.h("10.9 AI testing", 2)
for t in AI_X.get("Testing", []):
    D.bullet(t)
D.h("10.10 AI KPIs", 2)
ai_table("KPIs", [4.0, 3.0])
D.h("10.11 AI open decisions", 2)
ai_table("Open Decisions", [0.4, 4.8, 1.8])
D.h("10.12 Analytics configuration", 2)
steps([
    ("SAC single sign-on", f"{AS} Analytics › SSO Configuration for SAP Analytics Cloud", "Onboard SAC tenant; two IAS SAML applications; link IdP", "SG 731–734"),
    ("Roles", f"{AS} Users and Control › Business Roles", "Designers (analyst, supervisor lead): sap.crm.service.analyticsBusinessUserStoriesService + app …anaStoryBusinessUser. Viewers (supervisors, managers): sap.crm.service.analyticsUserStoriesService + its app", "SG 734–738"),
    ("Stories", "Analytics › Design Stories / Standard Stories", "Copy SAP_Case Insights, Agents Performance, Case Escalation, SLA Compliance (never edit the SAP_ originals – overwritten on update); publish to supervisor role", "SG 734–745"),
    ("Custom stories", f"{AS} Analytics › Design Stories › New", "Query Designer: drag a standard analytical model, add related models and extension fields; use the Counter field for counts; build the go-live stories in the table below", "SG 734–736"),
    ("Per tenant", "Each tenant", "Stories are not carried by tenant copy or transport (planned feature) – rebuild or re-save in PRD; list them in the cutover checklist", "SG 730"),
])
D.body("Scope: embedded SAP Analytics Cloud on SC V2 data only – standard analytical models (cases, interactions, e-mails, phone calls, tasks, accounts …) and extension fields. Not available (Jan 2026): S/4HANA or other source data, home-page tiles, hierarchies, currency / unit conversion, multi-select code-list values, relative date selection, reuse of models across stories, ID-based sorting.", "Scope and limits:")
D.table(["Story (go-live set)", "Base", "Content", "Users"], [
    ["Supervisor backlog", "Copy of SAP_Case Insights", "Open, unassigned and escalated cases by case type (ZBIL, ZADJ, ZWQL …), service team, priority, source", "Supervisors (daily)"],
    ["SLA and regulatory deadlines", "Copy of SAP_SLA Compliance Metrics", "Cases past initial response / resolution / completion due; filter ZWQL, ZCMP, ZBKF and SL-REG / SL-URG", "Supervisors, Water Quality, Compliance"],
    ["Agent productivity", "Copy of SAP_Agents Performance Metrics", "Open and closed cases per agent and priority", "Supervisors, CS management"],
    ["Contact reasons", "Custom (cases + interactions)", "Volume by service category and channel; first-contact proxy = completed same day without subcase", "CS management"],
    ["Adjustments and approvals", "Custom (cases, extension field amount)", "ZADJ count and amount by category; approval cycle time; ageing in Z3", "Billing, Finance"],
    ["Hypercare", "Custom (cases, e-mails, notes)", "Daily e-mail-to-case volume, backlog trend, ZMIG note counts for reconciliation R5", "Project, hypercare lead"],
], [1.4, 1.5, 2.8, 1.3], size=6.6)
D.table(["KPI outside SC V2 analytics", "Source"], [
    ["AHT, ACD, abandon rate, telephony service level", "Contact-centre / IVR platform reporting"],
    ["Bills, payments, consumption, dunning, write-offs", "S/4HANA analytics (Fiori) or the client's BI"],
    ["Cross-system KPIs (contacts per 1,000 bills, adjustment amount vs cases)", "Extract SC V2 data via APIs into the client's BI / data warehouse – integration item to decide"],
], [3.2, 3.8], size=6.8)

D.table(["Topic / issue", "Rule or fix"], [
    ["SAC onboarding", "Status In Progress ~20–30 min (resets after 1 h on failure); two SAML apps (SAC and BTP) in the identity service"],
    ["Non-replicated SAC users", "Analytics › Non-Replicated SAC Users: read the reason, fix the IdP record, Replicate"],
    ["Roles", "Designers: analyticsBusinessUserStoriesService + anaStoryBusinessUser; viewers: analyticsUserStoriesService + anaStoryAdmin (SG §44.3–44.4) – some external guides have these swapped"],
    ["Story does not open", "Allow pop-ups for the tenant; in Edge, add the tenant, [*.]cloud.sap and the IdP to tracking-prevention exceptions"],
    ["'User account not active'", "Subject name identifier mismatch or failed replication – check IdP attributes, replicate"],
    ["User cannot see a story", "Assign the story to the user's role (Assign / Unassign Roles)"],
    ["Tenant refresh", "Analytics settings (SSO, stories, non-replicated users) are not copied – configure per tenant"],
    ["Custom service entities", "Restricted availability (ticket); as cited ≤15 entities, 25 fields each, 3 M records"],
    ["Home-page SAC widgets", "Restricted availability; as cited up to 5 query tiles"],
    ["API usage", "Aggregated API statistics story to watch throttling (HTTP 429) against the tenant's daily API limit"],
], [1.7, 5.3], size=6.4)

D.h("10.12.1 Analytics use cases", 3)
D.body("Use cases that run on SC V2 data only (cases, categories, interactions, e-mails, phone calls, tasks, notes, approvals, service-order links, extension fields). Priority 'Day one' = build for go-live (with the story set above); 'Later' = post-go-live backlog. Confirm in the BPD-03 supervision and analytics workshop (questions 03.20–03.23). Fields marked 'verify' depend on what the standard analytical models expose in the tenant.")
D.body('1. Contact-centre supervision (daily)', 'Area:')
D.table(['ID', 'Use case', 'Data (SC V2 models / fields)', 'Measure / breakdown', 'Users', 'Decision supported', 'Priority', 'Prerequisite'], [['AN01', 'Live backlog board', 'Case: status, case type, priority, service team, processor, escalation flag; Counter', 'Open / unassigned / escalated count by team × case type × priority', 'Supervisors', 'Move agents between queues before SLAs break', 'Day one', 'Routing to teams live; teams = service units'], ['AN02', 'Ageing cases', 'Case: created on, status (incl. Z1, Z3, Z7), case type', 'Open cases in age bands 0–3 / 4–7 / 8–14 / >14 days by status', 'Supervisors, back-office leads', 'Chase stuck cases; find approval / back-office / third-party bottlenecks', 'Day one', 'Z statuses used consistently'], ['AN03', 'Callback commitments', 'Task (or case) with due date and owner', 'Callbacks due today, overdue, completed late', 'Supervisors, agents', 'Keep promised callbacks', 'Later', 'Callback recorded as task with due date'], ['AN04', 'Repeat contacts', 'Case and interactions per account / individual customer, created on', 'Customers with ≥3 cases or interactions in 30 days; top categories for them', 'Supervisors, CS management', 'Supervisor call-back; root-cause fixes', 'Later', 'Interactions linked to the customer'], ['AN05', 'Agent workload and productivity', 'Case: processor, priority, case type, status, completed on', 'Cases opened / completed per agent per day; open by priority', 'Supervisors, CS management', 'Coaching, fair distribution, staffing', 'Day one', 'Agent-level reporting agreed (Q 03.23)']], [0.45, 0.9, 1.35, 1.25, 0.8, 1.0, 0.5, 0.95], size=6.0)
D.body('2. Service levels and regulatory compliance', 'Area:')
D.table(['ID', 'Use case', 'Data (SC V2 models / fields)', 'Measure / breakdown', 'Users', 'Decision supported', 'Priority', 'Prerequisite'], [['AN06', 'SLA compliance by case type', 'Case: initial response / resolution / completion due and actual, service level, case type', '% within each due date by SL-STD / SL-FIN / SL-FLD / SL-URG / SL-REG', 'CS management, City reporting', 'Report performance; tune service levels', 'Day one', 'Service level determination live'], ['AN07', 'Water-quality and LCRR deadlines', 'Case ZWQL / LCRR category: due dates, status, category', 'Due in 48 h, overdue, closed within regulatory time', 'Water Quality, Compliance', 'No missed regulatory responses; audit evidence', 'Day one', 'SL-REG on regulatory categories'], ['AN08', 'Formal complaints', 'Case ZCMP: source / category (council, regulator, customer), dates', 'Volume by source; time to formal response', 'CS management, City', 'Complaint reporting', 'Later', 'Complaint source as category or extension field'], ['AN09', 'Backflow follow-up', 'Case ZBKF: status, category, due dates', 'Open disputes; overdue follow-ups', 'Cross-Connection Control', 'Keep programme on track', 'Later', 'ZBKF categories agreed']], [0.45, 0.9, 1.35, 1.25, 0.8, 1.0, 0.5, 0.95], size=6.0)
D.body('3. Billing, collections and adjustments', 'Area:')
D.table(['ID', 'Use case', 'Data (SC V2 models / fields)', 'Measure / breakdown', 'Users', 'Decision supported', 'Priority', 'Prerequisite'], [['AN10', 'High-bill inquiries', 'Case ZHBL with subcases ZADJ / service order; category; created on', 'Weekly volume; share leading to adjustment or meter test', 'Billing, CS management', 'Detect billing / estimation issues early', 'Day one', 'ZHBL–ZADJ relationship used'], ['AN11', 'Adjustments', 'Case ZADJ: category, extension field adjustment amount, status', 'Count and amount by category (leak, frozen, courtesy, fee waiver) and month', 'Billing, Finance', 'Finance control; policy limits; seasonal patterns', 'Day one', "Extension field 'Adjustment amount' on Case"], ['AN12', 'Approval cycle', 'Case ZADJ / ZCOL: time in Z3, approver', 'Request-to-approval time; waiting by approver', 'Billing / Collections supervisors', 'Remove approval delays; adjust amount bands', 'Later', 'Approvals on ZADJ / ZCOL live'], ['AN13', 'Payment arrangements and holds', 'Case ZPAY / ZCOL: category, hold reason and end date (extension fields)', 'Arrangements by type; holds by reason; holds ending in 7 days', 'Credit & Collections', 'Workload; review holds before they expire', 'Later', 'Hold reason / end date fields'], ['AN14', 'Back-office exceptions', 'Case ZBPM (created by S/4 events, D4): category, status', 'Created vs closed; backlog by category', 'Billing back office', 'One view of back-office backlog', 'Later', 'D4 live']], [0.45, 0.9, 1.35, 1.25, 0.8, 1.0, 0.5, 0.95], size=6.0)
D.body('4. Field service and operations', 'Area:')
D.table(['ID', 'Use case', 'Data (SC V2 models / fields)', 'Measure / breakdown', 'Users', 'Decision supported', 'Priority', 'Prerequisite'], [['AN15', 'Field-related cases', 'Case ZFLD / ZMTR: status Z2 / Z5 with timestamps', 'Time from order created (Z2) to work completed (Z5)', 'Field Services, CS management', "Field responsiveness from the customer's side", 'Later', 'Service-order status autoflow Z2 / Z5'], ['AN16', 'Main breaks', 'Case ZINC parent with child cases; area (premise / extension field); created on', 'Children and contacts per incident, by area and day', 'Field Services, Communications', 'Size customer impact; plan proactive messages', 'Later', 'ZINC parent–child used; area field'], ['AN17', 'AMI-related contacts', 'Case categories for AMI (leak alert, valve, no reads)', 'Volume by AMI category and week', 'Metering & AMI', 'Effect of AMI alerts on contact volume', 'Later', 'AMI categories in the catalog'], ['AN18', 'Move volumes', 'Case ZMOV and move categories; created on', 'Weekly volume; month-end and student-move peaks', 'CS management', 'Staff for peaks', 'Later', 'Move categories agreed']], [0.45, 0.9, 1.35, 1.25, 0.8, 1.0, 0.5, 0.95], size=6.0)
D.body('5. Channels and self-service', 'Area:')
D.table(['ID', 'Use case', 'Data (SC V2 models / fields)', 'Measure / breakdown', 'Users', 'Decision supported', 'Priority', 'Prerequisite'], [['AN19', 'Contact reasons by channel', 'Case and interactions: category, source / channel', 'Top 20 categories per channel (phone, e-mail, chat, walk-in, portal)', 'CS management', 'Which reasons to move to self-service', 'Day one', 'Catalog agreed (BPD-03)'], ['AN20', 'E-mail to case', 'Case from e-mail: mailbox / channel, first response', 'Volume per shared mailbox; time to first response', 'Supervisors', 'Mailbox staffing; later ML case-type determination', 'Day one', 'Mailbox per case type configured'], ['AN21', 'First-contact resolution proxy', 'Case: created / completed date, subcase flag, reopen', '% completed same day without subcase or reopen', 'CS management', 'Track FCR target; training', 'Later', 'Agreed FCR definition'], ['AN22', 'Self-service failure', "Cases with category 'portal transaction failed'", 'Volume by portal function', 'CS, portal owner', 'Fix portal journeys', 'Later', 'Category for portal failures']], [0.45, 0.9, 1.35, 1.25, 0.8, 1.0, 0.5, 0.95], size=6.0)
D.body('6. Quality, knowledge and AI', 'Area:')
D.table(['ID', 'Use case', 'Data (SC V2 models / fields)', 'Measure / breakdown', 'Users', 'Decision supported', 'Priority', 'Prerequisite'], [['AN23', 'Note discipline', 'Case with notes: note type ZRES present at closure; template usage', 'Closed cases without ZRES; template use by case type', 'QA, supervisors', 'QA checks; reinforce standards', 'Later', 'Note types live (4.4); notes exposed in the data model – verify'], ['AN24', 'Category accuracy', 'Case change history / category changed after creation', 'Share of cases recategorised, by original category', 'CS management, catalog owner', 'Improve catalog; prepare AI classification', 'Later', 'Change data available in the model – verify'], ['AN25', 'AI adoption', 'Cases with AI summary / drafted e-mail used (if in the data model)', 'Usage by feature and team', 'CS management, AI owner', 'AI value and AI Unit consumption', 'Later', 'AI features live (chapter 10); data availability – verify']], [0.45, 0.9, 1.35, 1.25, 0.8, 1.0, 0.5, 0.95], size=6.0)
D.body('7. Project, migration and hypercare', 'Area:')
D.table(['ID', 'Use case', 'Data (SC V2 models / fields)', 'Measure / breakdown', 'Users', 'Decision supported', 'Priority', 'Prerequisite'], [['AN26', 'Migration reconciliation', 'Phone Call / Email / Task with extension field CRM Reference; ZMIG notes; Original Date', 'Migrated records and notes by month vs CRM extract counts', 'Migration lead, data owner', 'Sign-off of R5 business validation', 'Day one', 'Migration extension fields (A4)'], ['AN27', 'Hypercare board', "Case and e-mail volume; backlog; category 'go-live issue'", 'Daily volume, backlog trend, go-live issues open', 'Project, hypercare lead', 'Steer stabilisation; decide end of hypercare', 'Day one', 'Category or tag for go-live issues'], ['AN28', 'Integration health', 'Aggregated API Statistics (usage statistics)', 'API calls per service; 429 responses', 'Integration support', 'Detect integration overload early', 'Day one', 'Usage statistics data source (SG 44.6)']], [0.45, 0.9, 1.35, 1.25, 0.8, 1.0, 0.5, 0.95], size=6.0)
D.body("What makes these use cases work:", "Prerequisites:")
D.table(["#", "Prerequisite", "Why"], [
    ["1", "Agreed service catalog and case types (BPD-03)", "Most use cases break down by category and case type; change after go-live breaks trends"],
    ["2", "Extension fields for key values (adjustment amount, hold reason / end date, jurisdiction, area)", "Only fields in the model can be counted or summed"],
    ["3", "Status discipline (Z1–Z7) and approvals in the flow", "Ageing and bottleneck reports depend on statuses being set"],
    ["4", "Categories or tags for special events (main break, go-live issue, portal failure)", "Lets incidents and hypercare be measured separately"],
    ["5", "Agreed KPI definitions (FCR, repeat contact, SLA met)", "Same number in every story and report"],
    ["6", "Viewer and designer roles; stories rebuilt in PRD", "Stories are not transported (planned feature)"],
], [0.3, 3.0, 3.7], size=6.6)

ai_screens({"S045", "S046", "S047"}, "analytics configuration")

# ================================================================ 12 go-live
D.h("11. Transport, Data Migration and Go-Live Checklist", 1)
kv(["#", "Check"], [[i + 1, c] for i, c in enumerate([
    "All change projects published, transported and published in PRD; non-transportable items re-keyed from this guide",
    "Custom logic, code-list restrictions and custom services re-created and tested in PRD",
    "IAS / SSO active; business users provisioned; roles assigned; SCIM decision applied",
    "Communication systems and configurations active in PRD with PRD endpoints; certificates valid; Cloud Connector location IDs correct",
    "Initial load complete (CA, technical objects, BP, products); External ID mapping checked; Message Monitoring clean",
    "CRM interaction history (24 months) imported (data migration); counts reconciled",
    "E-mail forwarding switched from CRM to SCv2 mailboxes; CTI vendor pointed to PRD tenant",
    "Service-order end-to-end test SCv2 → S/4 MSO → PM → Clevest → status back passed in QA",
    "Go-live date set in Tenant Configuration; CRM 7.0 switched to read-only",
])], [0.4, 6.6], size=8)

D.h("12. SAP Documentation Gaps to Resolve", 1)
kv(["Topic", "Gap / inconsistency", "Action"], [
    ["Change project", "Only some entities are listed as transportable; org structure not stated; What's New adds case types (May 2026), utilities code lists and e-mail settings (February 2026)", "Keep configuration workbook; verify in first transport"],
    ["Menu paths", "Different paths given for change project, IdP configuration, code-list import and value mapping", "Confirm in tenant during build"],
    ["Utilities roles", "No consolidated list of utilities business services / roles", "Use service list in §2.4; test role by role"],
    ["Service-order service name", "serviceOrderService vs s4hopServiceOrderService", "Verify in tenant"],
    ["Utilities service-order extension iFlow", "'Support for Utilities' ProcessDirect target not named", "Raise with SAP (component CEC-CRM-UTIL); NNWW extension iFlow as fallback"],
    ["Contract-account DRF", "Guide refers to 'SAP Marketing Cloud' business system (copy error)", "Use SCv2 business system"],
    ["Software level", "Guides state IS-UT 808 SP0 or FPS1 minimums (written for S/4HANA 2023)", "Target is S/4HANA 2025 (SOW), above both; re-validate the listed notes and integration package versions for 2025"],
    ["Number ranges", "No central menu path in SG ch. 33", "Configure per object (BP, products, case types)"],
], [1.6, 3.0, 2.4], size=7.6)

# ================================================================ 13 system settings reference (workbook)
AREAS = [("CDD-01", "2", "Tenant Foundation"), ("CDD-02", "3", "Customer Model and Master Data"), ("CDD-03", "4", "Agent Desktop, Channels, Notes and Knowledge"),
         ("CDD-04", "5", "Case Management"), ("CDD-05", "6", "Extensibility"), ("CDD-06", "7", "Utilities Add-On"), ("CDD-07", "8", "Service Orders and Products"),
         ("CDD-08", "9", "Integration"), ("CDD-09", "10", "AI and Analytics")]
D.h("13. System Settings Reference by Configuration Area", 1)
D.body(f"Every SAP Service Cloud V2 system setting in scope for NNWW, from the System Settings Configuration Workbook {SR.WB_VER} (Configuration Reference {SR.REF_VER}), "
       "grouped by the configuration areas of chapters 2–10 and the NNWW CDDs. Sales settings and settings marked not relevant for utilities are left out. "
       "The workbook's example codes are replaced by the NNWW codes of this guide (case types, status schemas, statuses, roles, service levels). "
       "The NNWW value of each setting is agreed in the BPD workshops and recorded in the workbook's Client Decision column.")
_sum = [r for r in SR._book()["Summary"].iter_rows(values_only=True) if r and r[0] and r[1] is not None]
kv([str(c) for c in _sum[0][:7]], [[SR.adapt(c) if c is not None else "" for c in r[:7]] for r in _sum[1:]], [2.6, 0.8, 0.7, 0.7, 0.7, 0.7, 0.8], size=7.4)
import nnww_scv2_alignment as A_
import build_scv2_settings_cards_workbook as SCW  # card applicability (also in the Add-On configuration workbook v1.2)
D.h("13.0 Settings cards – applicability and proposed configuration", 2)
D.body("Every System Settings card reviewed for this project: In scope, Partial, Decision (depends on an open scope decision) or Not relevant (with the reason). "
       "The setting-level detail (path, SAP rule, proposed value, client value) is in 'SC V2 Add-On for Utilities – Configuration Workbook with Example Values v1.2', sheets Settings Cards and Card Settings.")
_cnt = {}
for c in SCW.CARDS:
    _cnt[c[3]] = _cnt.get(c[3], 0) + 1
kv(["Applicability", "Cards"], [[k, f"{_cnt.get(k, 0)}: " + ", ".join(c[1] for c in SCW.CARDS if c[3] == k)] for k in (SCW.IN, SCW.PART, SCW.DEC, SCW.NO)], [1.2, 5.8], size=6.8)
D.table(["Card", "Applicability", "Why / why not", "Use cases", "Proposed configuration", "Guide"],
        [[c[1], c[3], A_.realign(c[4]), c[5], A_.realign(c[6]), c[7]] for c in SCW.CARDS], [0.9, 0.7, 1.5, 1.3, 2.1, 0.5], size=5.8)
D.body("Agent Inbox, Financial Services Delivery and Service Contract are not described in the January 2026 Solution Guide or the settings workbook v1.19: Agent Inbox is generally available in all tenants since October 2026 and described in SAP Help – design in 4.8.3; the other two are classified from their purpose.", "Note:")
for i, (cid, sec, name) in enumerate(AREAS, start=1):
    D.h(f"13.{i} {name} (chapter {sec}, {cid})", 2)
    cards = SR.settings(cid)
    for card, items in cards.items():
        D.h(f"Settings – {card}", 3)
        D.table(["ID", "Setting", "What to configure", "Key fields / values", "Path"],
                [[it["ID"], it["Setting"], " ".join(f"{n + 1}) {t}" for n, t in enumerate(SR.steps(it.get("Configuration Required (Detailed Steps)", "")))),
                  it.get("Key Fields / Values", ""), it.get("Navigation Path", "").replace("User Menu > Settings > All Settings > ", AS + " ").replace(" > ", " › ")] for it in items],
                [0.45, 1.05, 3.1, 1.3, 1.1], size=6.6)
        for it in items:  # screens not already shown under a configuration step
            f = None if it["ID"] in SHOWN else SS.shot(cid, it)
            if f:
                figure(f, f"{it['Setting']} ({it['ID']})", it["ID"])
    for sheet, groups in SR.sheets(cid):
        D.h(f"Guide – {sheet}", 3)
        for g, hdr, rows in groups:
            D.body(g, "Topic:")
            D.table(list(hdr), [list(r) for r in rows], [1.6, 5.4], size=6.8)

# ================================================================ 14 AI detail (AI repository)
import nnww_ai_detail as AID
AID.render(D, "14")

# BPD Catalogue v2.0: contact-center sections belong to the new BPD-09; surveys to BPD-08
_BPD09 = ("4.2.0 ", "4.2.1 ", "4.2.2 ", "4.2.3 ", "4.2.4 ", "4.2.5 ", "4.6 ", "4.8.1 ", "4.8.3 ", "4.8.4 ", "4.9 ", "4.10 ", "4.11 ",
          "4.14 ", "5.0.0J ", "5.0.0JA ", "10.12.1 ")
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_new, _moved = None, 0
for _el in D.doc.element.body.iterchildren():
    if _el.tag == _W + "p":
        _st = _el.find(".//" + _W + "pStyle")
        if _st is not None and _st.get(_W + "val", "").startswith("Heading"):
            _h = "".join(x.text or "" for x in _el.iter(_W + "t")) + " "
            _new = "BPD-09" if _h.startswith(_BPD09) else "BPD-08" if _h.startswith("4.8.2 ") else None
            continue
    if _new:
        for _t in _el.iter(_W + "t"):
            if _t.text and "BPD-03" in _t.text:
                _t.text = _t.text.replace("BPD-03 workshop 5 (G12)", "BPD-09 alerts workshop (G12)").replace("BPD-03", _new)
                _moved += 1
        for _t in _el.iter(_W + "t"):  # analytics questions moved to the BPD-09 questionnaire (09.25-09.28)
            if _t.text and ("03.2" in _t.text):
                _t.text = _t.text.replace("03.20–03.23", "09.25–09.28").replace("Q 03.23", "Q 09.28")
print("BPD-03 references moved:", _moved)

# Address validation decided: SAP DQM (G10 option B). Texts from the settings workbook and the AI repository still offer HERE Maps / DQM as a choice.
import re as _re
_DQM = [
    (r"address validation \(Spatial Services > Address Validation with HERE Maps\)", "address validation (SAP DQM, G10 option B)"),
    (r"\(HERE Maps unless SAP DQM or another system is integrated\)", "(SAP DQM, G10 option B; once DQM is connected it replaces HERE Maps)"),
    (r"align with the Spatial Service / address validation decision", "checked by SAP DQM (G10 option B) when entered in SCv2"),
    (r"1\) Decide the address authority: HERE Maps.*?\(it validates instead of HERE\)\.",
     "1) Address authority decided: SAP DQM through SAP's standard integration (G10 option B). 2) Connect DQM as in the DQM Address Validation Setup Guide v1.0; once connected, DQM validates instead of HERE Maps."),
    (r"Values / Decision to Agree: HERE vs DQM vs none; override rule;", "Values / Decision to Agree: override rule;"),
    (r"1\) Decide the single address authority with the S/4HANA team: HERE Maps.*?it validates in place of HERE\.",
     "1) Address authority decided: SAP Data Quality Management (DQM) through SAP's standard integration (G10 option B). 2) Connect DQM as in the DQM Address Validation Setup Guide v1.0 (BTP service, Cloud Integration package, communication system, region value mapping); DQM validates in place of HERE Maps; test address entry on individual customer, account, contact and move mailing address. 3) Addresses from SEW and the migration are not checked by DQM – rule to agree."),
    (r"Address validation switch \(HERE Maps\), Address authority decision, ", "SAP DQM connection (G10 option B), "),
    (r"HERE Maps unless SAP DQM is integrated", "SAP DQM (G10 option B; replaces HERE Maps)"),
    (r"Customer Service \(Newport News\)", "Customer Service (Main)"),
    # review of v1.8: page layouts (2.4.2) and the open DQM points
    (r"1\) Define layouts per role \(e\.g\., Billing Agent, Move Agent, Supervisor\)\.",
     "1) Define the four page layouts by role from 2.4.2: PL_FRONT_OFFICE, PL_BILLING_COLLECTIONS, PL_FIELD_METERING, PL_SPECIALIST."),
    (r"3\) Start adaptation, select the new layout and hide/show sections and fields, set mandatory/read-only\.",
     "3) Start Adaptation changes the main layout only (SG 9.1). Test whether a page layout can be opened in adaptation and its sections, fields, search list and Create list changed (AD-15); if not, use the fallback in 2.4.2. Set mandatory / read-only with field attributes or role-based attributes."),
    (r"4\) Agree an override for addresses not yet in the map data \(new construction\)\.",
     "4) Agree the exception rule for addresses DQM does not know (for example new construction) and test whether an unchecked address can be saved."),
    (r"Values / Decision to Agree: override rule; privacy approval",
     "Values / Decision to Agree: exception rule for addresses DQM does not know [rule to agree]; whether an unchecked address can be saved [to test]; how SEW, interface and migrated addresses are checked [rule to agree]; privacy approval"),
    (r"5\) Define the override for valid addresses missing from map data \(new construction\)\.",
     "5) Define the exception rule for valid addresses DQM does not know (for example new construction) [rule to agree] and test whether an unchecked address can be saved [to test]. DQM is in scope (licence confirmed)."),
    (r"3\) Addresses from SEW and the migration are not checked by DQM",
     "3) Addresses from SEW, other interfaces and the migration are not checked by DQM"),
]
_hits = {a: 0 for a, _ in _DQM}
def _paras(doc):
    yield from doc.paragraphs
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                yield from c.paragraphs
for _p in _paras(D.doc):
    _t = _p.text
    _n = _t
    for _a, _b in _DQM:
        _n, _k = _re.subn(_a, lambda m, b=_b: b, _n)
        _hits[_a] += _k
    if _n != _t and _p.runs:
        _p.runs[0].text = _n
        for _r in _p.runs[1:]:
            _r.text = ""
print("DQM decision applied:", sum(_hits.values()), "| patterns not found:", [a[:40] for a, k in _hits.items() if not k])
D.save(OUT)
if __name__ == "__main__":  # not when the CDD generator records this guide
    # BPD-10 New Services (v1.9): ops on this output, ids as in v1.8 (tools/config_guide_bpd10_ops.json, applied before aliasing)
    import subprocess as _sp, json as _js, tempfile as _tf
    # then the MiPortal ops (SEW replaced, 18 Dec 2026; ids as after the BPD-10 ops)
    for _name in ("config_guide_bpd10_ops.json", "config_guide_miportal_ops.json", "config_guide_wq_ops.json", "config_guide_nsi_ops.json"):
        _fp = os.path.join(os.path.dirname(os.path.abspath(__file__)), _name)
        if not os.path.exists(_fp):
            continue
        _spec = [dict(path=OUT, bpd_file=os.path.basename(OUT), new_version=VER[1:], change="", inplace=True, ops=_js.load(open(_fp, encoding="utf-8")))]
        _f = os.path.join(_tf.gettempdir(), "cg_ops_spec.json"); _js.dump(_spec, open(_f, "w", encoding="utf-8"), ensure_ascii=False)
        _r = _sp.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "update_bpds_client_processes.py"), "--spec", _f],
                     capture_output=True, text=True, encoding="utf-8")
        print(_name, ":", _r.stdout.strip().splitlines()[-2:] if _r.stdout else _r.stderr[-500:])
    import nnww_client_alias as CA  # client name -> "Utility Client" (name only)
    print(OUT, "client name left:", CA.alias_docx(OUT))
