# -*- coding: utf-8 -*-
"""Zoom Contact Center questions and information requests - one list shared by the information request
workbook (build_uc_scv2_client_kickoff_pack.py) and the AS-IS / TO-BE application architecture
(build_uc_application_architecture.py), so IDs and wording stay the same in both."""

# id, topic, question, why it matters (design item it decides)
QUESTIONS = [
    ("ZQ01", "Adapter", "Does Zoom deliver a connector for SAP Service Cloud V2 (screen-pop, call logging, softphone in the agent desktop), is one on Zoom's roadmap (date), or is Zoom Smart Embed / the Zoom CTI widget the only option?",
     "Decides D8: configuration only if delivered, otherwise a WRICEF build needing agreement"),
    ("ZQ02", "Licences", "Which Zoom Contact Center edition and add-ons are licensed (agents, supervisors; recording, transcription, AI Expert Assist, virtual agent, workforce and quality management)?",
     "What can be shown in Service Cloud V2 (recording link, transcript, summary)"),
    ("ZQ03", "Timeline", "When does Zoom go live, and will it run against the current CRM first (interim CTI) or go live together with Service Cloud V2?",
     "Transition architecture and test planning"),
    ("ZQ04", "Channels", "Which channels run in Zoom (voice, chat, SMS, video, e-mail) and which of them must create interactions or cases in Service Cloud V2?",
     "Channel split between Zoom and Service Cloud V2"),
    ("ZQ05", "IVR self-service", "Which self-service functions will the new Zoom IVR offer (balance, last payment, payment arrangement, outage message), and who builds its connection to S/4HANA?",
     "S/4HANA APIs exposed through Integration Suite / API Management for the IVR"),
    ("ZQ06", "Identification", "How does the IVR identify the caller (account number, phone number, PIN / passphrase), and can it pass the result to the agent as call-attached data?",
     "Screen-pop by account, then by phone number; identification step in SOP 12"),
    ("ZQ07", "Payments", "Will phone card payments stay with the SEW IVR (transfer from Zoom), and can recording be paused automatically during card entry?",
     "PCI scope; G11 fallback; no card data in Service Cloud V2 or transcripts"),
    ("ZQ08", "Recording", "Where are recordings and transcripts stored, how long are they kept, and can a secure link (Zoom login required) be written to the Service Cloud V2 timeline?",
     "Recording link and transcript on the interaction (D8); retention aligned with SOP 4"),
    ("ZQ09", "Routing", "Which queues, skills, business hours, overflow and callback rules are configured in Zoom, and who administers them?",
     "Voice routing stays in Zoom; Service Cloud V2 routes e-mail and cases"),
    ("ZQ10", "Wrap-up", "What wrap-up / disposition codes do agents use, and can they be aligned with Service Cloud V2 interaction reasons?",
     "One code list; SOP 3"),
    ("ZQ11", "Outbound", "Are outbound calls, click-to-dial from the customer record, or scheduled callbacks needed?",
     "Outbound features of the adapter"),
    ("ZQ12", "Identity", "Which identity provider signs agents in to Zoom – the same City directory federated to SAP Cloud Identity Services?",
     "Single sign-on for the embedded softphone"),
    ("ZQ13", "Reporting", "Which telephony KPIs must be combined with case KPIs, and does Zoom offer a reporting API or data export?",
     "Supervisor reporting; SOP 5"),
    ("ZQ14", "Test tenant", "Is a Zoom sandbox / test tenant with test numbers available for integration testing, and who is the Zoom technical contact?",
     "Integration and end-to-end testing"),
    ("ZQ15", "Desktop", "What agent desktop set-up is used (browser, virtual desktop, headsets), and are there network or firewall constraints for WebRTC?",
     "Softphone in the browser-based agent desktop"),
    ("ZQ16", "Ownership", "Who owns the Zoom contract and implementation (City IT, Zoom, a partner), and who builds and supports the Service Cloud V2 side of the integration?",
     "SOW responsibility; change control if D8 is needed"),
    ("ZQ17", "Smart Embed", "Is the Zoom Contact Center Smart Embed module licensed (it is the prerequisite for every embedded option – the Synqed connector and a D8 build alike)?",
     "Whether any embedded softphone is possible without an extra Zoom licence"),
    ("ZQ18", "Synqed connector", "Would the City accept the Synqed connector for SAP Customer Experience from the Zoom Marketplace (third-party, client-side, licence cost), and can Synqed show it on Service Cloud V2 with SAP certification or a reference customer?",
     "Option A′ (buy, configure) instead of the D8 build; proof of concept against the SvC V2 test tenant"),
]

# area, information requested, why we need it, format
REQUESTS = [
    ("Zoom Contact Center", "Zoom order form or licence list (edition, add-ons, agent and supervisor counts)", "Feature scope of the contact-centre integration", "Order form / list"),
    ("Zoom Contact Center", "Zoom implementation plan and go-live date", "Transition architecture and test plan", "Plan"),
    ("Zoom Contact Center", "IVR call-flow design (menus, self-service functions, identification, payment transfer)", "IVR-to-S/4HANA APIs and screen-pop design", "Flow diagram / document"),
    ("Zoom Contact Center", "Queue, skill, business-hours and wrap-up code lists", "Routing split and interaction reasons", "Spreadsheet / export"),
    ("Zoom Contact Center", "Zoom connector / API documentation for SAP Service Cloud V2 (or Smart Embed) and sandbox access", "Adapter decision (D8) and integration testing", "Vendor documentation / access"),
    ("Zoom Contact Center", "Synqed connector quote, Service Cloud V2 demo and SAP certification / reference evidence", "Option A′ evaluation", "Vendor quote / demo"),
]
