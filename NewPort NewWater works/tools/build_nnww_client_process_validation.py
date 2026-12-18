# -*- coding: utf-8 -*-
"""NNWW current-process documents (Client Documents folder) validated against the SCv2 BPD set.

Input : tools/client_process_validation.json  (verified analysis per process area; see the review workflow)
Output: Solution Design/Service Cloud/Latest Docs/NNWW_SCv2_Client_Process_Validation_v1.0.docx and .xlsx

For each client process: the as-is procedure, the matching BPD and SCv2 process, what is validated or corrected,
the proposed SCv2 / S/4HANA solution, why it is the best option, which alternatives were rejected and how a core
change or new development is avoided. Lists the BPD corrections (applied in the next BPD versions) and the new BPD-10.
Usage: python tools/build_nnww_client_process_validation.py
"""
import os, sys, json, datetime
from collections import Counter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUTD = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
BASE = os.path.join(OUTD, "NNWW_SCv2_Client_Process_Validation_v1.0")
DATE = "18 December 2026"
DATA = json.load(open(os.path.join(HERE, "client_process_validation.json"), encoding="utf-8"))
AREAS = DATA["areas"]            # [{area, title, entries, area_observations, new_bpd_needed}]
BPDV = DATA["bpd_versions"]      # {"BPD-01": "v0.5", ...} new versions with the corrections
BPD10 = DATA["bpd10"]            # {"decision":..., "rationale":[...], "file":...}
BPDT = {"BPD-01": "Customer and Account Master Data", "BPD-02": "Move-In, Move-Out and Transfer", "BPD-03": "Case Management and Complaints",
        "BPD-04": "Billing Inquiries, Corrections and Exceptions", "BPD-05": "Payments, Collections and Third-Party Jurisdictions",
        "BPD-06": "Metering, AMI and Field Service Orders", "BPD-07": "Water Quality, Backflow and Regulatory Cases",
        "BPD-08": "Customer Communications and Self-Service", "BPD-09": "Agent Desktop, Channels and Contact Center",
        "BPD-10": "New Services and Development Requests"}

ENT = [dict(e, _area=a["title"]) for a in AREAS for e in a["entries"]]
for i, e in enumerate(ENT, 1):
    e["_id"] = f"CP-{i:02d}"
DOCS = sorted({f for e in ENT for f in e["doc_files"]})
ST = Counter(e["validation_status"] for e in ENT)
FIT = Counter(e["fit"] for e in ENT)
WHERE = Counter(e["solution_where"] for e in ENT)
CORR = [(e, c) for e in ENT for c in e["bpd_corrections"]]
BYB = Counter(c["bpd_file"][:6].replace("BPD ", "BPD-") for _, c in CORR)
SAPV = Counter(e.get("sap_check", {}).get("verdict", "Not checked") for e in ENT)
# where each correction was applied (BPD-06 10.2 content went to the new BPD-10; see build_bpd_client_corrections.py)
_ns = {}
_src = open(os.path.join(HERE, "build_bpd_client_corrections.py"), encoding="utf-8").read()
exec(_src[_src.index("DROP_06 = "):_src.index("def steps")], _ns)
DROP_06 = _ns["DROP_06"]


def applied_in(c):
    b = c["bpd_file"][:6].replace("BPD ", "BPD-")
    moved = b == "BPD-06" and (c["unit_id"] in DROP_06 or (not c["current_text"] and c["unit_id"] not in ("P67", "P179"))
                               or (c["unit_id"] == "P179" and not c["current_text"] and not c["proposed_text"].startswith("Exception – up-front")))
    return "BPD-10 v0.1 (10.2 moved from BPD-06)" if moved else BPDV.get(b, "")


def tgt(c):
    return "BPD-10" if applied_in(c).startswith("BPD-10") else c["bpd_file"][:6].replace("BPD ", "BPD-")


BYB = Counter(tgt(c) for _, c in CORR)


def cline(c):
    if tgt(c) == "BPD-10" and c["bpd_file"].startswith("BPD 06"):
        return f"• BPD-10 (moved from BPD-06) – {c['where']}: content carried into the BPD-10 v0.1 design"
    return f"• {c['bpd_file'][:6]} – {c['where']}: {c['proposed_text'][:220]}{'…' if len(c['proposed_text']) > 220 else ''}"


def sapc(e, refs=True):
    s = e.get("sap_check")
    if not s:
        return "—"
    t = s["verdict"] + ("\n" + "\n".join("• " + c for c in s["changes"]) if s["changes"] else "")
    return t + ("\nSAP references: " + "; ".join(s["references"]) if refs and s["references"] else "")


def main_bpd(e):
    return e["bpd"].split()[0].split("/")[0].strip().rstrip(",")


def j(xs, sep="; "):
    return sep.join(x for x in xs if x)


# ---------------------------------------------------------------- workbook
xlsx(BASE + ".xlsx", [
    ("Process register", ["ID", "Area", "Client process", "Client documents", "BPD", "SCv2 process", "Validation", "Fit", "Solution in", "Development",
                          "As-is (today)", "Proposed solution (to-be steps)", "SCv2 standard", "S/4HANA standard", "Configuration", "Why this is best",
                          "Alternatives rejected", "Core change avoided", "Open questions", "Confidence", "SAP standard check"],
     [[e["_id"], e["_area"], e["title"], "\n".join(e["doc_files"]), e["bpd"], ", ".join(e["scv2_process_ids"]), e["validation_status"], e["fit"],
       e["solution_where"], e["development_ref"] or "—", e["as_is_summary"], "\n".join(e["solution_steps"]), "\n".join(e["scv2_standard_used"]),
       "\n".join(e["s4_standard_used"]), "\n".join(e["configuration_items"]), "\n".join(e["rationale"]),
       "\n".join(f"{a['option']}: {a['why_not']}" for a in e["alternatives_rejected"]), e["core_change_avoided"], "\n".join(e["open_questions"]), e["confidence"], sapc(e)]
      for e in ENT]),
    ("SAP standard check", ["ID", "Client process", "Verdict", "What the SAP material changed", "SAP references"],
     [[e["_id"], e["title"], e.get("sap_check", {}).get("verdict", "—"), "\n".join(e.get("sap_check", {}).get("changes", [])),
       "\n".join(e.get("sap_check", {}).get("references", []))] for e in ENT]),
    ("Validation findings", ["ID", "Client process", "BPD", "Finding"], [[e["_id"], e["title"], e["bpd"], f] for e in ENT for f in e["validation_findings"]]),
    ("Client procedure changes", ["ID", "Client process", "Today (CRM 7.0 / IS-U)", "In SCv2"],
     [[e["_id"], e["title"], c["today"], c["in_scv2"]] for e in ENT for c in e["client_procedure_changes"]]),
    ("BPD corrections", ["ID", "BPD file (source version)", "Where", "Current text", "Corrected / added text", "Reason", "Applied in"],
     [[e["_id"], c["bpd_file"], f"{c['where']} ({c['unit_id']})", c["current_text"] or "(addition)", c["proposed_text"], c["reason"],
       applied_in(c)] for e, c in CORR]),
    ("Open questions", ["ID", "Client process", "BPD", "Question"], [[e["_id"], e["title"], e["bpd"], q] for e in ENT for q in e["open_questions"]]),
    ("Document inventory", ["Client document", "Process ID(s)", "BPD"],
     [[d, ", ".join(e["_id"] for e in ENT if d in e["doc_files"]), ", ".join(sorted({main_bpd(e) for e in ENT if d in e["doc_files"]}))] for d in DOCS]),
])

# ---------------------------------------------------------------- document
D = BrandedDoc("Newport News Waterworks  |  Client Process Validation for SCv2", f"v1.0  |  {DATE}")
D.title("Current NNWW Processes Validated for Service Cloud V2",
        "Each client process document checked against the SCv2 BPDs, corrected where needed, with the best standard SCv2 / S/4HANA solution and why",
        "Newport News Waterworks – CRM 7.0 replacement with SAP Service Cloud V2 and S/4HANA Utilities")
D.table(["Item", "Detail"], [
    ["Source", f"NNWW 'Client Documents' folder: {len(DOCS)} documents – CRM 7.0 / IS-U work instructions (Word), current-state process flows (Visio) "
               "and the New Services SOP (PDF, June 2025)"],
    ["Compared with", "BPD drafts BPD-01 v0.4, BPD-02 v0.2, BPD-03 v0.3, BPD-04 to BPD-08 v0.2, BPD-09 v0.3; BPD Catalogue v2.1; "
                      "Solution Design v2.1; Configuration Guide v1.8"],
    ["SAP standard check", "Every proposed solution checked against SAP standard material: SAP Service Cloud V2 Solution Guide and Agent Console guide, "
                           "SCv2 Utilities integration with S/4HANA and the Utilities add-on guide, S/4HANA Utilities help (customer service, master data, "
                           "device management, work management, contract accounting, invoicing) and the S/4HANA Utilities customer-engagement cookbook. "
                           "Only SAP-authored material was used."],
    ["Result", f"{len(ENT)} client processes; {len(CORR)} BPD corrections applied in new BPD versions (BPD-06 10.2 content in the new BPD-10); new BPD-10 New Services and Development Requests; BPD Catalogue v2.2"],
    ["Register", os.path.basename(BASE) + ".xlsx – process register, findings, client procedure changes, BPD corrections, open questions, document inventory"],
    ["Status", "Proposal for review with the process owners in the BPD workshops"],
], [1.4, 5.6], size=8.2)

D.h("1. Summary", 1)
D.body(f"We read all {len(DOCS)} client documents and grouped them into {len(ENT)} processes. Every process has a home in the BPD set. "
       f"{ST['Matches the BPD']} match the BPD as written, {ST['Partly covered – BPD to correct']} are covered but the BPD needed a correction, "
       f"{ST['Not covered – BPD to add']} were missing from the BPD and have been added, and {ST['Back office (S/4HANA) – reference only']} are S/4HANA "
       "back-office procedures that the BPD only references.")
D.body("No process needs a change to the SCv2 core product. The proposals use SCv2 standard and the Utilities add-on, configuration, "
       "S/4HANA Utilities and FI-CA standard functions, existing integrations and a few process changes. Where an existing development "
       "(G or D number) is already in the design, it is reused; no new development is proposed.")
D.body(f"Each proposed solution was then checked against SAP standard material. {SAPV['Confirmed by SAP material']} were confirmed as written, "
       f"{SAPV['Corrected']} were corrected (feature names, menu paths, the more standard option or the right system) and "
       f"{SAPV['Not verifiable in the material']} could not be verified in the material and stay a test item. The corrections are in the solutions and "
       "in the BPD texts.")
D.table(["SAP standard check", "Processes"], [[k, str(v)] for k, v in SAPV.most_common()], [4.6, 1.2], size=8)
D.table(["Fit of the proposed solution", "Processes"], [[k, str(v)] for k, v in FIT.most_common()] + [["Total", str(len(ENT))]], [4.6, 1.2], size=8)
D.table(["Where the solution runs", "Processes"], [[k, str(v)] for k, v in WHERE.most_common()], [4.6, 1.2], size=8)
D.table(["BPD", "Title", "Client processes", "Corrections", "New version"],
        [[b, t, str(sum(1 for e in ENT if main_bpd(e) == b)), str(BYB.get(b, 0)), BPDV.get(b, "—")] for b, t in BPDT.items()],
        [0.7, 3.2, 1.0, 0.9, 1.0], size=7.8)

D.h("2. Why the solutions avoid core changes", 1)
for lead, t in [
    ("Order of preference:", "1) SCv2 standard and the Utilities add-on; 2) configuration (case types, categories, reasons, rules, page layouts, "
     "autoflow, workflows); 3) S/4HANA Utilities and FI-CA standard (postings, installment plans, dunning, disconnection, refunds, write-off, "
     "owner allocation, device management); 4) an existing integration or development already in the design; 5) a process change. "
     "A side-by-side extension on BTP is the last option and none is needed here."),
    ("Back office stays in S/4HANA:", "Finance, billing, collections and device steps are run where the data is mastered. SCv2 shows the result and "
     "starts the request. This avoids copying FI-CA logic into SCv2 and keeps one system of record."),
    ("Requests become cases:", "Steps that today are e-mails, paper forms or notes (fee sheets, pledges, refunds, leak adjustments, deceased accounts, "
     "demolition requests) become SCv2 cases with categories, attachments, approvals and service levels. This is configuration, and it adds "
     "tracking and reporting that the current process does not have."),
    ("Custom CRM screens are not rebuilt:", "CRM work-center pages, Z-dashboards and custom pop-ups are replaced by the SCv2 Agent Desktop, Customer "
     "Hub cards, alerts and page layouts by role (BPD-09)."),
    ("Upgrade safety:", "SCv2 is updated by SAP every quarter. Configuration and released APIs keep working after updates; core changes would not "
     "be possible in SCv2 and would block S/4HANA upgrades."),
]:
    D.bullet(t, lead)

D.h("3. New BPD-10 New Services and Development Requests", 1)
D.body(BPD10["decision"])
for t in BPD10["rationale"]:
    D.bullet(t)
D.body(f"Draft: {BPD10['file']}. Process 10.2 moves from BPD-06 to BPD-10; BPD-06 {BPDV.get('BPD-06', '')} keeps the field service orders and points to BPD-10.")

D.h("4. Results by BPD", 1)
n = 0
for b, t in BPDT.items():
    items = [e for e in ENT if main_bpd(e) == b]
    if not items:
        continue
    n += 1
    D.h(f"4.{n} {b} {t} ({len(items)} client processes)", 2)
    D.table(["ID", "Client process", "Validation", "Fit", "Solution in"],
            [[e["_id"], e["title"], e["validation_status"], e["fit"] + (f" ({e['development_ref']})" if e["development_ref"] else ""), e["solution_where"]] for e in items],
            [0.55, 2.6, 1.55, 1.4, 0.9], size=7)
    for e in items:
        D.h(f"{e['_id']} {e['title']}", 3)
        D.table(["Item", "Detail"], [
            ["Client documents", "\n".join(e["doc_files"])],
            ["Today", e["as_is_summary"] + (f"\nSystems: {e['systems_today']}" if e["systems_today"] else "")],
            ["BPD / SCv2 process", f"{e['bpd']} – {', '.join(e['scv2_process_ids'])}"],
            ["Validation", e["validation_status"] + ("\n" + "\n".join("• " + f for f in e["validation_findings"]) if e["validation_findings"] else "")],
            ["What changes for the client procedure", "\n".join(f"• Today: {c['today']}\n   In SCv2: {c['in_scv2']}" for c in e["client_procedure_changes"]) or "No change"],
            ["Proposed solution", "\n".join(f"{i}. {s}" for i, s in enumerate(e["solution_steps"], 1))],
            ["Standard and configuration used", j([("SCv2: " + "; ".join(e["scv2_standard_used"])) if e["scv2_standard_used"] else "",
                                                   ("S/4HANA: " + "; ".join(e["s4_standard_used"])) if e["s4_standard_used"] else "",
                                                   ("Configuration: " + "; ".join(e["configuration_items"])) if e["configuration_items"] else ""], "\n")],
            ["Fit", e["fit"] + (f" – {e['development_ref']}" if e["development_ref"] else "")],
            ["Why this is the best option", "\n".join("• " + r for r in e["rationale"])],
            ["Alternatives rejected", "\n".join(f"• {a['option']}: {a['why_not']}" for a in e["alternatives_rejected"]) or "—"],
            ["Core change avoided", e["core_change_avoided"]],
            ["SAP standard check", sapc(e)],
            ["BPD corrections", "\n".join(cline(c) for c in e["bpd_corrections"]) or "None"],
            ["Open questions", "\n".join("• " + q for q in e["open_questions"]) or "—"],
        ], [1.5, 5.5], size=7.2)

D.h("5. BPD corrections applied", 1)
D.body(f"{len(CORR)} corrections, applied in new BPD versions. Each correction keeps the BPD structure; additions are new rules, steps or questions. "
       f"{sum(1 for _, c in CORR if applied_in(c).startswith('BPD-10'))} corrections on BPD-06 process 10.2 are carried by the new BPD-10 instead, and BPD-06 v0.3 "
       "now points to BPD-10. Corrections on the same text were merged into one. The register lists the exact old and new text.")
D.table(["BPD", "Source", "New version", "Corrections", "Main topics"],
        [[b, next((c["bpd_file"] for _, c in CORR if c["bpd_file"].startswith(b.replace("-", " "))), "New (BPD-06 10.2 content)"), BPDV.get(b, ""), str(BYB[b]),
          "; ".join(sorted({e["title"].split(" – ")[0] for e, c in CORR if tgt(c) == b}))[:400]]
         for b in sorted(BYB)], [0.6, 2.0, 0.7, 0.7, 3.0], size=7)

D.h("6. Observations by area", 1)
for a in AREAS:
    D.h(a["title"], 3)
    for t in a["area_observations"]:
        D.bullet(t)

D.h("7. Open questions for NNWW", 1)
D.table(["ID", "Question"], [[e["_id"], q] for e in ENT for q in e["open_questions"]], [0.6, 6.4], size=7.2)

D.h("Appendix – Client document inventory", 1)
D.table(["Client document", "Process", "BPD"],
        [[d, ", ".join(e["_id"] for e in ENT if d in e["doc_files"]), ", ".join(sorted({main_bpd(e) for e in ENT if d in e["doc_files"]}))] for d in DOCS],
        [4.4, 1.4, 1.2], size=7)
D.save(BASE + ".docx")
print(BASE + ".docx", "| processes", len(ENT), "| documents", len(DOCS), "| corrections", len(CORR))
