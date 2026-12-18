# -*- coding: utf-8 -*-
"""NNWW – NSI (New Service Install) Process Mapping and FRICE-W v1.0.

Maps the client's as-is Visio flows 'New Services Initiation' (steps 1.0-23.0) and 'New Services Installation
Closure' (steps 1.0-5.0) and the New Services SOP (June 2025) to the optimised S/4HANA + SCv2 process (T01-T20),
with the FRICE-W objects, optimisations, decisions and open questions.

Content: tools/nsi_design.json (design checked by an independent verifier); as-is transcription: tools/nsi_asis_flows.md.
Output: Solution Design/Service Cloud/Latest Docs/NNWW_SCv2_NSI_Process_Mapping_and_FRICEW_v1.0.docx
Usage: python tools/build_nnww_nsi_process_mapping.py
"""
import os, sys, re, json

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc

OUT = os.path.join(os.path.dirname(HERE), "Solution Design", "Service Cloud", "Latest Docs", "NNWW_SCv2_NSI_Process_Mapping_and_FRICEW_v1.0.docx")
VER, DATE = "v1.0", "18 December 2026"
D = json.load(open(os.path.join(HERE, "nsi_design.json"), encoding="utf-8"))

summary = D["summary"]
body = summary[summary.index("Result:") + len("Result:"):].strip() if "Result:" in summary else summary

def lead(x, pat):
    mm = re.match(pat, x)
    return (mm.group(2), mm.group(1)) if mm else (x, None)


doc = BrandedDoc("Newport News Waterworks  |  NSI Process Mapping and FRICE-W", f"{VER}  |  {DATE}")
doc.title("NSI Process Mapping and FRICE-W",
          "New Service Install: the client's current flows mapped to the optimised SAP S/4HANA Utilities and SAP Service Cloud V2 process, with the FRICE-W objects",
          "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
doc.table(["Item", "Detail"], [
    ["Document", f"NNWW SCv2 NSI Process Mapping and FRICE-W {VER}"],
    ["Version / date", f"{VER} – {DATE}"],
    ["Client sources", "Visio 'New Services: New Services Initiation' (steps 1.0–23.0); Visio 'New Services: New Services Installation Closure' (steps 1.0–5.0); "
                       "New Services SOP & Workflows (June 2025)"],
    ["Method", "1) Step-by-step transcription of both flows. 2) Current to-be design (BPD-10) and SAP standard objects. 3) Optimised to-be flow and step mapping. "
               "4) Independent check: every as-is step mapped, SAP claims checked, no ID clash."],
    ["Updated with this document", "BPD-10 New Services and Development Requests v0.2, Solution Design v2.2, Configuration Guide v1.9, Development Register v1.5, Integration Register v1.4"],
    ["Rule", "No SCv2 core change. Standard SCv2 and S/4HANA first. Items marked [to confirm] are not yet agreed."],
], [1.6, 5.4], size=8)

doc.h("1. Summary", 1)
for p in [x.strip() for x in body.split("\n") if x.strip()]:
    doc.body(p)

doc.h("2. Optimised to-be flow (T01–T20)", 1)
doc.body("One ZNSV case carries the request from the first e-mail to the move-in. S/4HANA holds the fee, the NSI order and the technical data. Cityworks does the field work.")
doc.table(["Step", "Lane", "System", "What happens", "Automation", "Output"],
          [[t["id"], t["lane"], t["system"], t["step"], t.get("automation", ""), t.get("output", "")] for t in D["tobe_flow"]],
          [0.4, 1.0, 0.9, 2.6, 1.2, 0.9], size=7)

doc.h("3. As-is to to-be step mapping", 1)
doc.body("Every step of the two client flows, with the to-be step that replaces it and what is gained.")
for flow in dict.fromkeys(s["flow"] for s in D["step_map"]):
    doc.h(flow, 2)
    rows = [[s["asis_step"], "; ".join(x for x in (s.get("asis_role", ""), s.get("asis_system", "")) if x), s["asis_action"], s["tobe_step"],
             "; ".join(x for x in (s.get("tobe_role", ""), s["tobe_system"]) if x), s["tobe_action"], s["optimisation"], s.get("object", "")]
            for s in D["step_map"] if s["flow"] == flow]
    doc.table(["As-is", "Role / system", "As-is action", "To-be", "Role / system", "To-be action", "Optimisation", "Object"], rows,
              [0.4, 0.8, 1.2, 0.5, 0.8, 1.3, 1.2, 0.8], size=6)

doc.h("4. FRICE-W objects", 1)
doc.body("Existing IDs are kept. Labels marked as placeholders are not register IDs; the S/4HANA programme assigns them. SC-I10 is a proposal and is not counted in the builds until agreed.")
doc.table(["ID", "Type", "Name", "System", "Status", "Description", "Owner"],
          [[f["id"], f["type"], f["name"], f["system"], f["status"], f["description"], f.get("owner", "")] for f in D["frice"]],
          [0.8, 0.7, 1.1, 0.6, 0.7, 2.3, 0.8], size=7)

doc.h("5. Optimisations", 1)
for i, x in enumerate(D["optimisations"]):
    t, l = lead(x, r"(O\d+)[\s.:–-]+(.*)")
    doc.bullet(t, bold_lead=l or f"O{i + 1:02d}")

doc.h("6. Rejected options", 1)
for x in D["rejected"]:
    doc.bullet(x)

doc.h("7. Decisions", 1)
for i, x in enumerate(D["decisions"]):
    t, l = lead(x, r"((?:NSI-)?D\d+)[\s.:–-]+(.*)")
    doc.bullet(t, bold_lead=l or f"N{i + 1:02d}")

doc.h("8. Open questions", 1)
for i, x in enumerate(D["open_questions"]):
    doc.bullet(x, bold_lead=f"Q{i + 1:02d}")

doc.save(OUT)
print(OUT)
