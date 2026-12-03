# -*- coding: utf-8 -*-
"""Service Cloud V2 client connect – agenda with Topic / Objective / Discussion Points, decisions and inputs
needed from the City. Content from the SOW-aligned SCv2 Solution Document v1.1, BPD drafts and SOP alignment.

Usage: python build_uc_scv2_client_connect_agenda.py
"""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Utility_Client_SCv2_Client_Connect_Agenda_v1.0.docx")
DATE = datetime.date.today().strftime("%d %B %Y")

AGENDA = [
    ("1. Introductions and session objectives", "10 min",
     ["Confirm attendees, roles and the City's decision makers for customer service",
      "Objective: shared understanding of the Service Cloud V2 scope, approach and the decisions needed in the next 4–6 weeks",
      "Agree how we work together: single point of contact, cadence, document review turnaround"]),
    ("2. Why Service Cloud V2 – the business case for customer service", "10 min",
     ["CRM ICWeb is replaced by SAP Service Cloud V2 with the Add-On for Utilities as the agent desktop",
      "What changes for agents: one 360° customer view, guided moves, cases with service levels, e-mail and phone in one workspace, AI assistance",
      "What stays: S/4HANA 2025 Utilities remains the system of record for contracts, billing, payments and devices",
      "City priorities and pain points today: call volumes, handle time, first-contact resolution, backlog"]),
    ("3. Scope confirmation (Statement of Work)", "15 min",
     ["Track 2 customer service: customer and account management, premise and service location, billing and payment inquiries, move-in / move-out, customer interactions",
      "Track 3 integration: SAP-delivered SvC for Utilities ↔ S/4HANA content (accounts, premises, reads and consumption, devices / AMI, moves, billing, payments and arrangements, deposits, collections and dunning, exceptions), all on SAP BTP Integration Suite",
      "Out of scope: existing ICWeb custom views; custom integrations or extensions beyond SAP-delivered content unless explicitly agreed; SSO for non-SAP applications",
      "Confirm there is no scope the City expects that is not in the SOW"]),
    ("4. Delivery approach and timeline", "10 min",
     ["Hybrid approach: gated phases with deliverables – Preparation M1, Discover M2–M3, Design M4–M5, Deliver M6–M12, Deploy M13, Hypercare M14–M16",
      "Build in sprints during Deliver (planned from the WRICEF inventory), then SIT1, SIT2 and UAT aligned to the S/4HANA conversion dry runs",
      "Go-live together with the S/4HANA 2025 production conversion",
      "City responsibilities: key users in workshops and UAT, timely sign-offs, UAT ownership"]),
    ("5. Business processes – BPD-01 to BPD-08", "15 min",
     ["Walk through the eight Business Process Designs: master data; move-in / out / transfer; interactions and cases; billing inquiries; payments and collections; metering, AMI and field orders; water quality and backflow; communications and self-service",
      "Workshop plan: which BPDs first, who attends, pre-workshop questionnaires",
      "Sign-off model: one owner per BPD"]),
    ("6. Existing SOPs and how they fit", "10 min",
     ["All 55 current SOPs map to the eight BPDs; no new process area needed",
      "What happens to each SOP: becomes an SvC work instruction, starts in SvC and finishes in S/4HANA, stays a back-office S/4HANA SOP, or stays with the Zoom contact centre",
      "Five SOPs need City clarification: OIS synchronisation, 'Override Revert One Time', memo payments, and the two loan-payment SOPs",
      "Agree SOP owners for the rewrite and the use of rewritten SOPs as training material"]),
    ("7. Integration and the contact centre", "10 min",
     ["Standard first: SAP-delivered SvC for Utilities integration packages, activated and tested end to end",
      "Zoom Contact Center / IVR: screen-pop, automatic call logging, IVR context and recording link in SvC",
      "AMI (Sentryx via S/4HANA MDM): reads, hourly consumption and remote turn-on / off visible to agents; SvC does not connect to Sentryx directly",
      "Custom flows (for example extension fields, alerts, letter requests, BPEM exceptions to cases) need explicit agreement – confirm the City's position"]),
    ("8. ICWeb transition and data", "5 min",
     ["Customers, accounts and premises are replicated from S/4HANA, not migrated",
      "Open cases and the interaction history the City wants to keep: how far back, which channels",
      "ICWeb custom screens are replaced by standard SvC screens and configuration – early demos to manage expectations"]),
    ("9. Security, roles and access", "5 min",
     ["Single sign-on through SAP Cloud Identity Services with the City directory",
      "Business roles for agents, supervisors, back office and administrators; manual SoD checks (no GRC tooling)",
      "City inputs: directory integration owner, role owners"]),
    ("10. AI in Service Cloud V2", "5 min",
     ["Initial release uses SAP-delivered AI: case summary, e-mail drafting, classification, translation",
      "Custom AI agents (for example high-bill or move assistant) are roadmap items, not initial scope",
      "City position on AI use, data privacy and the AI Units licence"]),
    ("11. Licences, tenants and readiness", "5 min",
     ["Licences provided by the City: Service Cloud V2 and Utilities add-on, Integration Suite, Cloud Identity Services, AI Units",
      "Tenant requests (development, test, production) and S/4HANA 2025 prerequisites",
      "Named contacts at SAP for the subscription"]),
    ("12. Decisions, actions and next steps", "10 min",
     ["Confirm decisions listed below and owners",
      "Agree the first workshop dates and the questionnaire hand-out",
      "Next meeting and reporting cadence"]),
]

DECISIONS = [
    ("D1", "Customer service sponsor and BPD owners (one per BPD-01 … BPD-08)", "City", "Before first workshop"),
    ("D2", "Key users per BPD and availability for workshops and UAT", "City", "Week 2"),
    ("D3", "Position on custom integrations and extensions beyond SAP-delivered content (agree, defer or drop each)", "City + integrator", "Design phase (WRICEF inventory)"),
    ("D4", "Interaction history to migrate from ICWeb (period, channels)", "City", "Discover"),
    ("D5", "Clarify the five open SOPs (OIS sync, Override Revert One Time, memo payments, two loan payments)", "SOP owners", "BPD-02 / BPD-05 workshops"),
    ("D6", "Zoom contact-centre contact, CTI connector and test tenant", "City IT", "Discover"),
    ("D7", "Licence and tenant confirmation (SvC, Utilities add-on, Integration Suite, Identity Services, AI Units)", "City", "Preparation"),
    ("D8", "Use of SAP-delivered AI in the initial release", "City", "Design"),
]

INPUTS = [
    "Current call and case volumes, top contact reasons, service-level targets",
    "List of ICWeb screens and reports the agents use daily (to plan demos of the standard replacement)",
    "Organisation chart for customer service, billing, collections and field teams",
    "E-mail mailboxes and channels in use; customer portal (SEW) touchpoints",
    "Any regulatory or audit requirements for customer records and call recordings",
]

D = BrandedDoc("Utility Client  |  Service Cloud V2 Client Connect", f"v1.0  |  {DATE}")
D.title("Service Cloud V2 – Client Connect Session",
        "Agenda, objectives and discussion points, decisions and inputs needed",
        "Utility Client – S/4HANA Migration Project, customer service (Track 2) and Service Cloud integration (Track 3)")
D.table(["Item", "Detail"], [
    ["Purpose", "Align with the City on the Service Cloud V2 scope, delivery approach, business processes and the decisions needed to start the workshops"],
    ["Duration", "About 2 hours (timings indicative)"],
    ["Pre-read", "SCv2 Solution Document v1.1 (chapters 1, 2 and 13); BPD Catalogue; SOP to SCv2 BPD Alignment"],
    ["Outcome", "Confirmed scope and approach, named owners, first workshop dates, decision list with owners and dates"],
], [1.3, 5.7], size=8.2)

D.h("1. Agenda – Topic and Objective / Discussion Points", 1)
D.table(["Topic", "Time", "Objective / Discussion Points"],
        [[t, m, "\n".join("• " + x for x in pts)] for t, m, pts in AGENDA], [1.7, 0.55, 4.75], size=7.6)

D.h("2. Decisions Needed", 1)
D.table(["#", "Decision", "Owner", "When"], [list(d) for d in DECISIONS], [0.4, 3.9, 1.2, 1.5], size=7.8)

D.h("3. Inputs Requested from the City", 1)
for x in INPUTS:
    D.bullet(x)

D.h("4. Key Messages", 1)
for lead, t in [
    ("Standard first:", "SAP-delivered Service Cloud V2 and Utilities capability, configured rather than customised; extensions only where a confirmed gap is agreed."),
    ("No surprise for agents:", "early demos of the standard screens replace one-for-one ICWeb rebuilds."),
    ("One go-live:", "Service Cloud V2 goes live with the S/4HANA 2025 conversion; testing follows the conversion dry runs."),
    ("Your SOPs carry forward:", "every current SOP has a place in the new processes and becomes training material."),
]:
    D.bullet(t, lead)
D.save(OUT)
if __name__ == "__main__":
    import nnww_client_alias as CA
    print(OUT, "client name left:", CA.alias_docx(OUT))
