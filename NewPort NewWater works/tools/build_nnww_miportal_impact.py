# -*- coding: utf-8 -*-
"""NNWW – MiPortal Impact and Integration Design v1.0.

Client decision (18 December 2026): the SEW customer portal is decommissioned and replaced by Avertra MiPortal on the
MiCustomer Digital Experience Platform. This document shows the impact on the SCv2 solution, the integration, the
developments, the BPDs and the other deliverables, per functional area of RFP section 2.3.

Content: tools/miportal_design.json (target design written from Avertra public material, our current SEW dependencies
and SAP standard material, then checked by an independent verifier).
Vendor help-centre sources written for other utilities are shown with neutral labels only.
Output: Solution Design/Service Cloud/Latest Docs/NNWW_SCv2_MiPortal_Impact_and_Integration_Design_v1.0.docx
Usage: python tools/build_nnww_miportal_impact.py
"""
import os, sys, re, json

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "NNWW_SCv2_MiPortal_Impact_and_Integration_Design_v1.0.docx")
VER, DATE = "v1.0", "18 December 2026"


def clean(t):
    """Neutral labels for vendor sources written for other utilities."""
    t = re.sub(r"https?://\S*(ffxwiki|ntua|fairfax|halifax)\S*", "Avertra public help centre / press release", t, flags=re.I)
    t = re.sub(r"helpcenterv2-ntua", "Avertra help centre B", t)
    t = re.sub(r"ffxwiki", "Avertra help centre A", t)
    return t


D = json.loads(clean(open(os.path.join(HERE, "miportal_design.json"), encoding="utf-8").read()))
for bad in ("Fairfax", "Halifax", "Navajo", "NTUA"):
    assert bad.lower() not in json.dumps(D).lower(), bad

for a in D["areas"]:
    a["area"] = re.sub(r"^\d+\s+", "", a["area"])
summary = D["summary"]
if "What changes:" in summary:
    summary = summary[summary.index("What changes:"):]
paras = [p.strip() for p in re.split(r"\n+|(?=What does not change:)|(?=Key risks:)", summary) if p.strip()]

doc = BrandedDoc("Newport News Waterworks  |  MiPortal Impact and Integration Design", f"{VER}  |  {DATE}")
doc.title("MiPortal Impact and Integration Design",
          "Impact of replacing the SEW customer portal with Avertra MiPortal (MiCustomer Digital Experience Platform) on the SAP Service Cloud V2 solution, the integration, the BPDs and the project documents",
          "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
doc.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 MiPortal Impact and Integration Design {VER}"],
    ["Version / date", f"{VER} – {DATE}"],
    ["Trigger", "Client decision: the SEW portal is decommissioned and replaced by Avertra MiPortal, built on the MiCustomer Digital Experience Platform (17 functional areas from RFP §2.3)"],
    ["Method", "1) Avertra public material (vendor claims, marked). 2) Every SEW dependency in the current design. 3) SAP standard material for third-party portal integration. "
               "4) Target design per functional area. 5) Independent check of the design against the sources."],
    ["Updated with this document", "BPD-01 … BPD-10 (new versions), Solution Design v2.2, Configuration Guide v1.9, Integration Design v1.3, Portal Contract Requests design v1.1, Development Register v1.5, BPD Catalogue v2.3"],
    ["Vendor claims", "Avertra statements come from Avertra's public material. They are not tested. Items marked [to confirm with Avertra] are not designed on until Avertra confirms them in writing (section 9)."],
], [1.6, 5.4], size=8)

doc.h("1. Summary", 1)
for p in paras:
    lead = next((l for l in ("What changes:", "What does not change:", "Key risks:") if p.startswith(l)), None)
    doc.body(p[len(lead):].strip() if lead else p, bold_lead=lead)

doc.h("2. Design principles", 1)
for p in D["principles"]:
    m = re.match(r"(P\d+)\s+(.*)", p)
    doc.bullet(m.group(2) if m else p, bold_lead=m.group(1) if m else None)

doc.h("3. Target solution by functional area", 1)
doc.body("Who owns the data and who does the work for each of the 17 portal functional areas. MiPortal = Avertra MiPortal / MiCustomer; S/4 = S/4HANA Utilities and FI-CA.")
doc.table(["#", "Functional area", "System of record", "MiPortal", "SCv2", "S/4HANA"],
          [[str(i + 1), a["area"], a["system_of_record"], a["miportal_role"], a["scv2_role"], a["s4_role"]] for i, a in enumerate(D["areas"])],
          [0.3, 1.0, 1.4, 1.5, 1.5, 1.3], size=7)
for i, a in enumerate(D["areas"]):
    doc.h(f"3.{i + 1} {a['area']}", 2)
    rows = [["Requirement", a.get("requirement", "")], ["Integration", a["integration"]], ["Change against SEW", a["change_vs_sew"]],
            ["BPD impact", a["bpd_impact"]], ["Why this is best", a["rationale"]], ["Rejected options", a.get("rejected", "")],
            ["Open questions", a["open_questions"]], ["Sources", a.get("sources", "")]]
    doc.table(["Item", "Detail"], [r for r in rows if r[1]], [1.5, 5.5], size=8)

doc.h("4. Interfaces", 1)
doc.body("New, changed and retired interfaces. IDs follow the Integration Register; OS-P = outside SCv2, portal landscape. The new IDs go into the Integration Register.")
order = {"new": 0, "changed": 1, "retired": 2, "unchanged": 3}
doc.table(["ID", "Name", "Status", "Source → target", "Pattern / API", "Owner", "Replaces / notes"],
          [[i["id"], i["name"], i["status"], f"{i['source']} → {i['target']}", f"{i['pattern']}; {i['api']}", i["owner"],
            "; ".join(x for x in (i.get("replaces", ""), i.get("notes", "")) if x and x != "-")]
           for i in sorted(D["interfaces"], key=lambda x: order.get(x["status"], 9))],
          [0.6, 1.2, 0.6, 1.2, 1.4, 0.8, 1.6], size=7)

doc.h("5. Developments", 1)
for p in [x.strip() for x in D["developments"].split("\n") if x.strip()]:
    doc.body(p)

doc.h("6. BPD impact", 1)
doc.table(["BPD", "Changes"], [[b["bpd"], b["changes"]] for b in D["bpd_changes"]], [1.6, 5.4], size=7)

doc.h("7. Other documents", 1)
doc.body("Documents updated with this release are listed in the document table. The others below are follow-ups; their changes are listed so that the next versions carry them.")
doc.table(["Document", "Changes"], [[b["doc"], b["changes"]] for b in D["doc_changes"]], [1.8, 5.2], size=7)

doc.h("8. Decisions and risks", 1)
doc.h("8.1 Decisions", 2)
for x in D["decisions"]:
    m = re.match(r"(MP-D\d+)\s+(.*)", x)
    doc.bullet(m.group(2) if m else x, bold_lead=m.group(1) if m else None)
doc.h("8.2 Risks", 2)
for x in D["risks"]:
    m = re.match(r"(R\d+)\s+(.*)", x)
    doc.bullet(m.group(2) if m else x, bold_lead=m.group(1) if m else None)

doc.h("9. Open questions for Avertra and NNWW", 1)
doc.body("These questions go into the Avertra MiPortal integration questionnaire and the BPD-08 workshop.")
for i, x in enumerate(D["open_questions"]):
    doc.bullet(x, bold_lead=f"Q{i + 1:02d}")

doc.h("10. Sources", 1)
doc.bullet("SAP: Utilities add-on integration guide for SCv2 with S/4HANA (INTEG), SAP S/4HANA 2025 feature scope and simplification list (FSD25, SIMPL25), "
           "Solution Guide for SAP Service Cloud Version 2 (SG), Utilities integration guide (UINT); page numbers are given in the tables.")
doc.bullet("Avertra: avertra.com product pages (platform, MiPortal, MiAgent, MiComm, MiVirtualAgent, MiOutage, MiLine), public help centres and press releases, "
           "Mendix customer story. These are vendor claims only.")
doc.bullet("NNWW: Solution Design v2.2, Integration Design v1.2, Integration Register v1.3, Portal Contract Requests design v1.0, BPD-01 … BPD-10, "
           "Development Register v1.4, CRM Developments Inventory v2.4, SEW material provided by NNWW.")
doc.save(OUT)
print(OUT)
