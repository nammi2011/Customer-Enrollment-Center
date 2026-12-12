# -*- coding: utf-8 -*-
"""NNWW - SCv2 Development Register v1.0 and Development Build Tracker v1.2 on the master development list.

Master list: D1-D9, G10-G12 (CRM Developments Inventory and Disposition v2.0 + G12), held in nnww_scv2_alignment.
Replaces the SC-ID based Development Build Plan / Tracker v1.1 and marks the SC-ID functional and technical
specifications (FS / TDD SC-*) as superseded by the Gap Designs FDD-TDD pack.

Usage: python build_nnww_scv2_development_register.py
"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_scv2_alignment as A

ROOT = os.path.dirname(HERE)
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
OUT = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Development_Register_v1.0.docx")
OUT_X = os.path.join(SC, "Latest Docs", "NNWW_SCv2_Development_Build_Tracker_v1.2.xlsx")
DATE = A.ALIGN_DATE

# Configuration Guide v1.4 sections each build depends on
CG = {
    "D1": "BPD-02 decisions; ZMOV (5.0.0H)", "D2": "BPD-02 decisions", "D3": "4.5, 4.5.2A, 4.5.2B letters",
    "D4": "ZBPM (5.0.0H), routing (5.0.0M), timeline (4.10)", "D5": "ZINC / ZNSV (5.0.0H), service orders (5.0.0AH)",
    "D6": "Contract account panel (7)", "D7": "4.5.2A letter request", "D8": "4.2 Phone (CTI) and chat, CSP (2.x)",
    "D9": "Approvals 5.0.0D, 5.0.0QA (SvC approval step is the default)", "G10": "Account address maintenance (BPD-01)",
    "G11": "Mashups (6), BPD-05", "G12": "Business alerts 5.0.0J, 5.0.0JA (catalogue A01–A08)",
}
# design document per build
import nnww_scv2_integration as IN
FDD = {k: IN.fdd_name(k) for k in A.DEVS}
# proposed build slot (Development Build Plan v1.1 iteration names: F1–F4 foundation build, sprints 1–3)
SLOT = {"D1": "F1–F2", "G12": "F2–F3", "G10": "F1", "D2": "F2–F4", "D3": "F2–F4", "D4": "Sprint 1", "D5": "Sprint 1",
        "D8": "Sprint 1 (stub until Zoom adapter confirmed)", "D6": "Sprint 2 (if agreed)", "D7": "Sprint 2 (if agreed)",
        "D9": "Sprint 3 (if agreed)", "G11": "Sprint 3 (if agreed)"}
DEPS = {"D2": "D1", "D7": "D3", "D5": "D4", "D9": "ZADJ approval step (5.0.0D)", "G12": "Alert catalogue sign-off (BPD-03 workshop 5)",
        "D8": "Zoom adapter check", "G10": "USPS reference data load"}
STAGES = ["Design (FDD / TDD approved)", "Build", "Unit test", "Code review / ATC", "SIT", "UAT", "Ready for cutover"]

# superseded SC-ID documents
SUPERSEDED = [
    ("FS SC-* v0.1 (22 functional specifications)", "Gap Designs FDD-TDD pack (D1–D9, G10–G12) – Part A"),
    ("TDD SC-* v1.0 (20 technical designs)", "Gap Designs FDD-TDD pack – Part B"),
    ("NNWW_SCv2_*_Test_Scripts_v1.0.xlsx (5 workbooks)", "Gap Designs Objects v1.2 (acceptance and unit tests per build); Interface Test Scripts v1.1"),
    ("NNWW_SCv2_Development_Build_Plan_v1.1 / Tracker v1.1", "This register and Development Build Tracker v1.2"),
    ("NNWW SCv2 Development Specifications v1.0 (22 summaries)", "This register §2 and the FDD-TDD pack"),
]

D = BrandedDoc("Newport News Waterworks  |  SCv2 Development Register", f"v1.0  |  {DATE}")
D.title("SCv2 Development Register", "One list of the developments still needed for the Service Cloud V2 front office",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Document", "NNWW SCv2 Development Register v1.0"],
    ["Basis", A.ALIGN_NOTE],
    ["Purpose", "Single register of what is built, where, by whom and when – used by the BPDs (FRICE-W), the Signavio models, the Solution Design (§6) and the build tracker"],
    ["Companion", "Development Build Tracker v1.2 (xlsx); Gap Designs FDD-TDD pack and Index v1.2; Integration Design v1.0; Solution Design v1.2 §6; BPD Catalogue v1.5 §10.2"],
], [1.4, 5.6], size=8)

D.h("1. Summary", 1)
req = [k for k, v in A.DEVS.items() if v[2].startswith("Required")]
opt = [k for k in A.DEVS if k not in req]
D.body(f"{len(A.DEVS)} builds: {len(req)} required ({', '.join(req)}) and {len(opt)} optional or conditional ({', '.join(opt)}). "
       "The S/4HANA items (D1, D2, D3, G10 option A, G12) are needed with any front office; the Integration Suite, SvC and Build items need explicit agreement under the SOW (Track 3). "
       "Everything else in the CRM inventory retires, is SAP standard or is configuration (Configuration Guide v1.4).")

D.h("2. Master Development List", 1)
D.table(["ID", "Development", "Platform", "Status", "Effort (d)", "Owner BPD", "Replaces"],
        [[k, v[0], v[1], v[2], v[3], A.OWNER[k], v[6]] for k, v in A.DEVS.items()], [0.4, 1.5, 1.3, 1.0, 0.55, 0.6, 1.65], size=6.6)
D.table(["ID", "SOW position", "Configuration Guide v1.4", "Design document", "Earlier ID"],
        [[k, v[4], CG[k], FDD[k], v[5]] for k, v in A.DEVS.items()], [0.4, 2.2, 1.6, 1.9, 0.9], size=6.6)

D.h("3. Purpose per Build", 1)
D.table(["ID", "So that …"], [[k, A.PURPOSE[k]] for k in A.DEVS], [0.5, 6.5], size=7.4)

D.h("4. Reconciliation of Earlier Development IDs", 1)
D.body("The 22 earlier IDs (Solution Design v1.1, Development Specifications v1.0, FS / TDD SC-*) map as follows. Items that are not builds are configuration, outside the SvC scope, contingent on SAP confirmation or data migration.")
D.table(["Earlier ID", "Now", "Note"], [[k, v[0], v[1]] for k, v in A.SC_TO_DG.items()], [0.8, 1.1, 5.1], size=7)
D.h("4.1 Superseded documents", 2)
D.table(["Document", "Superseded by"], [list(r) for r in SUPERSEDED], [3.2, 3.8], size=7.4)
D.body("Superseded documents stay in the archive for traceability; they are not maintained.")

D.h("5. Build Sequence and Dependencies", 1)
D.table(["ID", "Proposed slot", "Depends on"], [[k, SLOT[k], DEPS.get(k, "—")] for k in A.DEVS], [0.5, 3.0, 3.5], size=7.4)
D.body("Slots use the iteration names of the Development Build Plan v1.1 (foundation build F1–F4, SOW sprints 1–3). Optional items start only after written agreement (change control §4.5.1).")

D.h("6. Build Stages and Definition of Done", 1)
D.table(["#", "Stage"], [[str(i + 1), s] for i, s in enumerate(STAGES)], [0.4, 6.6], size=7.6)
for x in ["FDD / TDD approved by the owner BPD and the City IT lead before build", "Clean core: released APIs and enhancement spots, no modification of SAP objects, SAP-delivered iFlows configured not copied",
          "Unit and acceptance tests from the FDD-TDD pack passed and evidenced in the tracker", "BPD FRICE-W table, Signavio model and this register updated when scope changes"]:
    D.bullet(x)
D.save(OUT)

xlsx(OUT_X, [
    ("Register", ["ID", "Development", "Platform", "Status", "Effort (days)", "Owner BPD", "SOW position", "Configuration Guide v1.4", "Design document", "Earlier ID", "Replaces"],
     [[k, v[0], v[1], v[2], v[3], A.OWNER[k], v[4], CG[k], FDD[k], v[5], v[6]] for k, v in A.DEVS.items()]),
    ("Tracker", ["ID", "Development", "Stage", "Planned slot", "Status", "Evidence link", "Owner", "Notes"],
     [[k, v[0], st, SLOT[k], "Not started", "", "", ""] for k, v in A.DEVS.items() for st in STAGES]),
    ("Earlier IDs", ["Earlier ID", "Now", "Note"], [[k, *v] for k, v in A.SC_TO_DG.items()]),
    ("Superseded docs", ["Document", "Superseded by"], [list(r) for r in SUPERSEDED]),
])
print(OUT); print(OUT_X)
