# -*- coding: utf-8 -*-
"""Create v1.1 of the five NNWW AI agent designs (originals untouched).

Aligns them with: AI Configuration Design v1.5 (Joule entitlement, AI Units 50, prompt limits, Text Editing,
Business Information Extraction), Business Role Matrix v1.13 (5.12), SCv2 Predictive AI Architecture and Build Guide v1.1
(section 11), and the latest Bill of Materials (BTP Enterprise Agreement credits; no named runtime line for the CAP tool service).

Usage: python update_nnww_agent_designs_v1_1.py "<...\\AI Agenets\\Design Documents>"
"""
import os, sys, copy
import docx

SRC = sys.argv[1]
DATE = "8 Dec 2026"

JOULE = ("SAP lists Joule for Service Cloud V2 under SKU 8019544 or 8019164 (Solution Guide 35.3); 8019164 is the "
         "AI Units line on NNWW's latest Bill of Materials. Joule may therefore already be covered for SCv2 – confirm with the SAP account team. "
         "It still needs the early-adopter sign-up, an SAP case on CEC-CRM-JOU and BTP onboarding (AI Configuration Design v1.5, section 12J). "
         "Joule for S/4HANA Private Edition and Joule Studio / Agent Builder entitlement are separate questions to confirm.")
RUNTIME = ("For the NNWW CAP tool service the latest Bill of Materials has no named BTP runtime line (Cloud Foundry / Kyma, HANA Cloud, "
           "SAP AI Core); it carries a BTP Enterprise Agreement funded by cloud credits. Confirm that the credits and service entitlements cover the "
           "CAP runtime, persistence and MCP endpoint before build; otherwise the agent stays a prototype (AMI BOM analysis: agent runtime deferred).")
UNITS = ("50 on the latest Bill of Materials (line 8019164) – about 5,000 capacity units a year if bought in blocks of 100, down from "
         "75 × 100 on the December 2025 BOM. Agent generations share this pool with SCv2 generative AI.")
LINK = ("How this agent fits the SCv2 AI layers (Predictive AI models, generative AI, Joule, custom agents): SCv2 Predictive AI Architecture and "
        "Build Guide v1.1, section 11; roles in the Business Role Matrix v1.13, section 5.12.")

COMMON = [("Joule.", JOULE), ("Runtime.", RUNTIME), ("AI Units.", UNITS), ("Architecture.", LINK)]

AGENTS = {
    "NNWW - Customer Service Agent design.docx": dict(
        extra=[("SCv2 features.", "Reuses AI Configuration Design v1.5 (not v1.0): E-mail Drafter custom prompts up to 1,500 characters with Dynamic Values, "
                "assigned to up to 3 business roles or unassigned (all roles); new Text Editing (Draft with a Prompt, Enhance Writing, Adjust Length, Change Tone); "
                "Business Information Extraction gives contract account ID, category and case type on e-mail cases from phase 2 – the agent can use them to pick the contact type."),
               ("Role names.", "Old role names Z_CSR, Z_BILLING, Z_COLLECTIONS are replaced by the role matrix codes (CCC, CCS, SUP, RSO …).")],
        para=[("NNWW's SCv2 AI design makes Joule a post-hypercare option, so deployment follows the Joule business case.",
               "NNWW's SCv2 AI design (v1.3) now treats Joule as 'confirm entitlement', because SKU 8019164 is the AI Units line on the latest BOM; deployment follows that confirmation and the Joule onboarding."),
              ("NNWW SCv2 AI Configuration Design v1.0", "NNWW SCv2 AI Configuration Design v1.5"),
              ("how much of the 75 × 100 AI Unit pool goes to this agent?", "how much of the 50 AI Units on the latest BOM go to this agent?"),
              ("When will NNWW license Joule and Joule Premium for Customer Experience,", "Does SKU 8019164 cover Joule for SCv2, is Joule Premium for Customer Experience needed,")],
        cells=[("for the Z_CSR, Z_BILLING, Z_COLLECTIONS and supervisor roles", "for the case-working roles in Business Role Matrix v1.13, 5.12 (CCC, CCS, SUP, DIG, RSO, business desk) – administrator always; business users if the test-tenant check (AI-D01) proves it necessary"),
               ("Same roles and AI Unit pool (75 × 100 capacity units)", "Same roles and AI Unit pool (50 AI Units on the latest BOM)"),
               ("Up to 500 characters each, each assigned to at most 3 roles", "Up to 1,500 characters each with Dynamic Values; assigned to at most 3 roles, or unassigned for all roles; plus three SAP standard prompts"),
               ("Post-hypercare option", "Confirm entitlement (SKU 8019164 on the BOM), then early-adopter onboarding"),
               ("Cost against the 75 × 100 pool", "Cost against the 50 AI Units"),
               ("Sold only within Joule Premium for Customer Experience, paid in AI Units", "Solution Guide 35.2.3 documents E-mail Drafter as SCv2 generative AI on AI Units; confirm whether 'E-mail Draft Recommender' is a separate Joule Premium skill")]),
    "NNWW - BPEM Resolution Analyst agent design.docx": dict(
        extra=[("SCv2 link.", "Customer-facing follow-up of BPEM findings runs through the Customer Service Agent and SCv2 cases; SCv2 Predictive AI does not see BPEM cases (S/4 objects).")], para=[], cells=[]),
    "NNWW - Billing Analyst agent design.docx": dict(
        extra=[("SCv2 link.", "High-bill contacts (case type ZHBL) are categorised in SCv2 by Business Information Extraction from phase 2 (3–6 months after go-live) and later by model ZNN_CASE_CAT_01; Utilities Insights gives agents the 12-cycle consumption summary. The Billing Analyst's findings reach the customer only through the Customer Service Agent.")], para=[], cells=[]),
    "NNWW - Finance Analyst (FI-CA) agent design.docx": dict(
        extra=[("SCv2 link.", "Payment and collections contacts (ZPAY, ZCOL) in SCv2 use the payment-arrangement prompt P02 and the role matrix restrictions; this agent's postings stay in S/4 behind the BPEM Resolution Analyst.")], para=[], cells=[]),
    "NNWW - Meter Reading Analyst agent design.docx": dict(
        extra=[("SCv2 link.", "Metering contacts (ZMTR) in SCv2 – leak and read questions – use prompt P06 and the topic analyzer (ZNN_TOPIC_01) for read-problem trends; read corrections stay in S/4 with this agent.")], para=[], cells=[]),
}


def replace_in_paragraph(p, old, new):
    if old not in p.text:
        return False
    for r in p.runs:
        if old in r.text:
            r.text = r.text.replace(old, new); return True
    full = p.text.replace(old, new)          # spans runs: keep first run's formatting
    for i, r in enumerate(p.runs):
        r.text = full if i == 0 else ""
    return True


def insert_after(par, text, bold_lead=None, style=None):
    new = copy.deepcopy(par._p)
    par._p.addnext(new)
    np_ = docx.text.paragraph.Paragraph(new, par._parent)
    for r in list(np_.runs):
        r._r.getparent().remove(r._r)
    if style is not None:
        np_.style = style
    if bold_lead:
        rb = np_.add_run(bold_lead + " "); rb.bold = True
    np_.add_run(text)
    return np_


for fname, cfg in AGENTS.items():
    d = docx.Document(os.path.join(SRC, fname))
    done, missing = 0, []
    for old, new in cfg["para"]:
        if [p for p in d.paragraphs if replace_in_paragraph(p, old, new)]:
            done += 1
        else:
            missing.append(old[:50])
    for old, new in cfg["cells"]:
        hit = False
        for t in d.tables:
            for row in t.rows:
                for c in row.cells:
                    for p in c.paragraphs:
                        hit |= replace_in_paragraph(p, old, new)
        done += hit
        if not hit:
            missing.append(old[:50])
    # version block after the date line (paragraph 1)
    date_p = d.paragraphs[1]
    body_style = d.paragraphs[2].style
    last = insert_after(date_p, f"{DATE} · aligned with the SCv2 AI Configuration Design v1.5, the Business Role Matrix v1.13 and the latest Bill of Materials. Version 1.0 (22 Oct 2026) is unchanged.", "Version 1.1.", style=body_style)
    for lead, txt in COMMON + cfg["extra"]:
        last = insert_after(last, txt, lead, style=body_style)
    out = os.path.join(SRC, fname.replace(".docx", " v1.1.docx"))
    d.save(out)
    print(f"{out}  replacements={done}  missing={missing}")
