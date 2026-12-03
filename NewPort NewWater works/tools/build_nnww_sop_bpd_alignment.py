# -*- coding: utf-8 -*-
"""NNWW existing SOPs (55, 'NNWW SOPs' register) aligned to the SCv2 BPD set (BPD Catalogue v1.4) and the
59 SCv2 processes of Solution Design v1.1.

Output: NNWW_SOP_to_SCv2_BPD_Alignment_v1.0.xlsx (mapping register) and .docx (summary, per-BPD view,
SOP rewrite plan) in Solution Design/Service Cloud.

Disposition codes
  SCv2      – SOP is rewritten as an SCv2 work instruction inside the BPD (agent performs it in Service Cloud)
  SCv2+S4   – agent starts it in SCv2 (request / case), S/4HANA executes; SOP rewritten for both steps
  S4        – back-office SOP stays, rewritten for S/4HANA 2025 / Fiori; SCv2 only shows the result
  CC        – contact-centre platform SOP (Zoom); stays with the platform, SCv2 touchpoint via CTI
  CONFIRM   – fit needs confirmation in the BPD workshop (term or object not yet known in the design)
"""
import os, sys, datetime
from collections import Counter, OrderedDict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTD = os.path.join(ROOT, "Solution Design", "Service Cloud")
BASE = os.path.join(OUTD, "NNWW_SOP_to_SCv2_BPD_Alignment_v1.0")
DATE = datetime.date.today().strftime("%d %B %Y")

from nnww_sop_register import BPD, DISP, S

# ---------------------------------------------------------------- workbook
HDR = ["SOP #", "Functional area (current)", "SOP (current)", "BPD", "BPD title", "SCv2 process (Solution Design v1.1)", "Disposition", "Disposition meaning", "Future-state fit (how the SOP maps)", "SOP owner", "Rewrite status"]
rows = [[n, a, p, b, BPD[b], pr, d, DISP[d], f, "", "Open"] for n, a, p, b, pr, d, f in S]
byb = Counter(s[3] for s in S); byd = Counter(s[5] for s in S)
summ = [[b, t, byb[b]] + [sum(1 for s in S if s[3] == b and s[5] == k) for k in DISP] for b, t in BPD.items()]
xlsx(BASE + ".xlsx", [
    ("SOP to BPD", HDR, rows),
    ("Summary by BPD", ["BPD", "Title", "SOPs"] + list(DISP), summ + [["Total", "", len(S)] + [byd[k] for k in DISP]]),
    ("Dispositions", ["Code", "Meaning", "SOPs"], [[k, v, byd[k]] for k, v in DISP.items()]),
])

# ---------------------------------------------------------------- document
D = BrandedDoc("Newport News Waterworks  |  SOP to SCv2 BPD Alignment", f"v1.0  |  {DATE}")
D.title("Existing SOPs aligned to the Service Cloud V2 Business Processes",
        "How each current NNWW Standard Operating Procedure fits the SCv2 BPD set and the 59 SCv2 processes, and what happens to it at go-live",
        "Newport News Waterworks – CRM ICWeb to SAP Service Cloud V2")
D.table(["Item", "Detail"], [
    ["Source", "NNWW SOP register 'NNWW SOPs' – 55 SOPs in 7 functional areas (Zoom Contact Center, Account Management, Credit & Collections, Move In / Move Out, Contacts, Payments)"],
    ["Target", "SCv2 BPD Catalogue v1.4 (BPD-01 … BPD-08) and the SCv2 process catalogue of Solution Design v1.1 (process IDs 1.1 … 11.2)"],
    ["Register", os.path.basename(BASE) + ".xlsx – one row per SOP with owner and rewrite status for tracking"],
    ["Status", "Proposal for validation with the SOP owners in the BPD workshops"],
], [1.4, 5.6], size=8.2)

D.h("1. Summary", 1)
D.body(f"All 55 SOPs fit the identified business processes: every SOP maps to one of the eight BPDs and to an SCv2 process. "
       f"{byd['SCv2']} become SCv2 work instructions, {byd['SCv2+S4']} start in SCv2 and finish in S/4HANA, {byd['S4']} stay back-office SOPs in S/4HANA "
       f"(mostly payment processing, collections and owner allocation, which SCv2 only displays), {byd['CC']} remain contact-centre platform SOPs for Zoom with an SCv2 "
       f"touchpoint, and {byd['CONFIRM']} need a term or object confirmed in the workshop.")
D.table(["BPD", "Title", "SOPs"] + list(DISP), [[str(c) for c in r] for r in summ] + [["Total", "", str(len(S))] + [str(byd[k]) for k in DISP]],
        [0.6, 2.3, 0.5, 0.65, 0.75, 0.6, 0.5, 0.75], size=7.4)
D.table(["Disposition", "Meaning", "SOPs"], [[k, v, str(byd[k])] for k, v in DISP.items()], [0.9, 5.4, 0.7], size=7.6)

D.h("2. Observations", 1)
for lead, t in [
    ("No gaps in the BPD set:", "every SOP lands in an existing BPD and process; no new BPD is needed. BPD-06 (metering, AMI, field orders) and BPD-07 (water quality, backflow) have no current SOP in the register, so their procedures are written new from the signed BPDs."),
    ("Payments is mostly back office:", f"{sum(1 for s in S if s[1] == 'Payments' and s[5] == 'S4')} of the {sum(1 for s in S if s[1] == 'Payments')} Payments SOPs are cash desk, payment lots, lockbox, reversals and exceptions in S/4HANA FI-CA. They belong to the S/4HANA (Track 2 FI-CA) SOP set; BPD-05 references them for what the agent sees (payment history, clarification status)."),
    ("Default customer = owner allocation:", "SOPs 28–33 are the landlord / default-customer process (process 4.6, S/4HANA owner allocation). The agent captures the landlord request as an SCv2 case; S/4HANA executes."),
    ("Contact SOPs become case types:", "High bill, lost bill, payment assistance and billing requests (SOPs 23–27) map directly to SCv2 case types and interaction reasons in BPD-03 / BPD-04 / BPD-05."),
    ("Zoom stays the telephony platform:", "SOPs 1–5 keep their Zoom procedures; the SCv2 parts (screen-pop, wrap-up codes, recording link, combined KPIs) are added to BPD-03."),
    ("To confirm:", "OIS (SOP 18), override revert one time (30), memo payments (43) and the loan payments (45, 46) – terms not yet in the SCv2 design; the workshop decides the S/4HANA object."),
]:
    D.bullet(t, lead)

D.h("3. SOPs by BPD", 1)
for i, (b, t) in enumerate(BPD.items(), start=1):
    items = [s for s in S if s[3] == b]
    D.h(f"3.{i} {b} {t} ({len(items)} SOPs)", 2)
    if not items:
        D.body("No current SOP – the BPD defines new procedures (for example water-quality and backflow cases); SOPs are written from the signed BPD.")
        continue
    D.table(["#", "SOP (current)", "SCv2 process", "Disp.", "Future-state fit"], [[str(s[0]), s[2], s[4], s[5], s[6]] for s in items],
            [0.35, 1.7, 1.35, 0.6, 3.0], size=6.8)

D.h("4. SOP Rewrite Plan", 1)
D.table(["Step", "What", "When"], [
    ["1", "Validate this mapping with each SOP owner; resolve the five CONFIRM items", "BPD workshops (Explore)"],
    ["2", "Attach the SOP list to each BPD as 'procedures replaced / impacted'; SCv2 and SCv2+S4 SOPs become work instructions in the BPD's future-state steps", "BPD sign-off"],
    ["3", "Rewrite SCv2 and SCv2+S4 SOPs as SCv2 work instructions with screenshots from the configured tenant (Configuration Guide v1.3 screens as a starting point)", "Realize, after CDD configuration"],
    ["4", "Hand the S4 SOPs to the S/4HANA Track 2 (FI-CA, IS-U) team for the S/4HANA 2025 / Fiori rewrite", "Realize"],
    ["5", "Update the Zoom SOPs with the SCv2 touchpoints (CTI screen-pop, wrap-up codes, recording link)", "After CTI integration test"],
    ["6", "Use the rewritten SOPs as end-user training material and UAT script input", "Test / training"],
], [0.5, 4.9, 1.6], size=7.6)
D.save(BASE + ".docx")
print(BASE + ".docx /.xlsx", dict(byb), dict(byd))
