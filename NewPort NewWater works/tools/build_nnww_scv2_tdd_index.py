# -*- coding: utf-8 -*-
"""NNWW - Technical Design Index (v1.0) for all 22 SCv2 developments, plus an Excel design register with links.

Reads the FS and TDD generators' data (no documents are regenerated) and checks that every FS / TDD file exists.

Usage: python build_nnww_scv2_tdd_index.py
"""
import os, sys, glob, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
os.environ.setdefault("NNWW_SC_LEGACY", "1")  # superseded SC-era document: keeps its SC data (Development Register v1.0)
ROOT = os.path.dirname(HERE)
DATE = "26 September 2026"


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


DOC_MARK = "# ================================================================== documents"
GEN = {
    "I": load("build_nnww_scv2_interface_tdd.py", DOC_MARK),
    "X": load("build_nnww_scv2_extension_tdd.py", DOC_MARK),
    "E": load("build_nnww_scv2_enhancement_tdd.py", DOC_MARK),
    "WFR": load("build_nnww_scv2_wfr_tdd.py", "for d, f in FS.items():"),
}
CFS = load("build_nnww_scv2_conversion_fs.py", "for d, f in FS.items():")
CTD = load("build_nnww_scv2_conversion_tdd.py", "# ================================================================== document\n")
BrandedDoc = GEN["I"]["BrandedDoc"]
SC = GEN["I"]["OUTDIR"].rsplit(os.sep, 1)[0]            # .../Solution Design/Service Cloud
TDDIR, FSDIR = os.path.join(SC, "Technical Designs"), os.path.join(SC, "Functional Specifications")
if not glob.glob(os.path.join(FSDIR, "FS SC-*.docx")):  # specs moved to 'Gap Designs FDD-TDD' (FS in the folder, TDD in its 'Technical Designs' subfolder)
    FSDIR = os.path.join(SC, "Gap Designs FDD-TDD")
if not glob.glob(os.path.join(TDDIR, "TDD SC-*.docx")):
    TDDIR = os.path.join(SC, "Gap Designs FDD-TDD", "Technical Designs")
OUT = os.path.join(SC, "NNWW_SCv2_Technical_Design_Index_v1.0.docx")
OUT_X = os.path.join(SC, "NNWW_SCv2_Development_Design_Register_v1.0.xlsx")

DEV = dict(GEN["I"]["DEV"])
STORY = GEN["I"]["STORY"]
SPEC = GEN["I"]["SPEC"]
TYPE = {"E": "Enhancement", "E/I": "Enhancement", "I": "Interface", "X": "Extension", "W": "Workflow", "F": "Form / page", "R": "Report", "C": "Conversion"}
ORDER = {"E": 0, "I": 1, "X": 2, "W": 3, "F": 4, "R": 5, "C": 6}

# ------------------------------------------------------------------ collect
FSD, TDD = {}, {}
for g in GEN.values():
    FSD.update(g["FS"]); TDD.update(g["TD"])
FSD.update(CFS["FS"])
devs = sorted(DEV, key=lambda d: (ORDER[d[3]], d))
assert len(devs) == 22, len(devs)


def find(folder, pattern):
    hits = sorted(glob.glob(os.path.join(folder, pattern)))
    return hits[0] if hits else None


ROWS = []
for d in devs:
    dv, f = DEV[d], FSD[d]
    bpd, st = STORY.get(d, ("—", None))
    fs_file = find(FSDIR, f"FS {d} *.docx")
    if d.startswith("SC-C"):
        td_file = os.path.join(SC, "NNWW_SCv2_Conversion_Technical_Design_v1.0.docx")
        objs = len(CTD["OBJECTS_LIST"])
        c02 = [o for o in CTD["OPEN"] if "initial load" in o.lower() or "message-volume" in o.lower()]
        opens = list(dict.fromkeys((c02 if d == "SC-C02" else [o for o in CTD["OPEN"] if o not in c02]) + (CFS["SPEC"][d]["open"] or [])))
        pattern = "Extract / transform / load (SC-C01) and standard replication with cleansing checks (SC-C02)"
    else:
        td_file = find(TDDIR, f"TDD {d} *.docx")
        t = TDD[d]
        objs = len(t.get("artifacts") or t.get("objects") or [])
        opens = list(dict.fromkeys(t["open"] + (SPEC[d]["open"] or [])))
        pattern = t["pattern"].split(".")[0].split(":")[0]
    assert fs_file and os.path.exists(fs_file), f"FS missing for {d}"
    assert td_file and os.path.exists(td_file), f"TDD missing for {d}"
    ROWS.append(dict(id=d, title=f["title"], type=TYPE[dv[1]], cx=dv[5], tech=dv[4], bpd=bpd, story=st["id"] if st else "—",
                     tests=len(f["tests"]), objs=objs, opens=opens, pattern=pattern, fs=fs_file, td=td_file, legacy=dv[6]))

DEPS = [
    ("SC-E01", "SC-E06", "Uses the shared AMI indicator ZCL_SC_E06_AMI"),
    ("SC-E01", "S/4 move hook", "Released BAdI in move processing (open point) – also used by SC-E02 and SC-E04 option B"),
    ("SC-E02", "SC-X03", "Move extension fields passed in the request exit"),
    ("SC-E03", "SC-X03", "Critical-need, bankruptcy, PromisePay flags"),
    ("SC-E07", "SC-I05", "Forwarding-address validation"),
    ("SC-I03", "SC-X03 / SC-X04", "Reference-object extension fields; premise validation V-SO-01"),
    ("SC-I06", "SC-E01 / SC-E02 / SC-I04", "Same move rules; business errors raise ZMOV case via event interface"),
    ("SC-X01", "S/4 correspondence", "Correspondence types Z304–Z319 and Adobe forms"),
    ("SC-X04", "SC-X03", "Rules use extension fields; hooks query S/4 orders / BPEM"),
    ("SC-W01", "SC-X01", "Second SCv2 custom service (limit 30 per tenant)"),
    ("SC-F01", "SEW", "SEW session API and hosted page"),
    ("SC-C01", "SC-C02", "BPs must be in SCv2 before history import (ID mapping)"),
    ("SC-C02", "S/4 conversion / CVI", "Initial load after S/4 go-live and CVI"),
]
SHARED = [
    ("Integration package", "NNWW SCv2 Custom Integration", "All NNWW iFlows (I, X, E, W developments)"),
    ("API proxies", "nnww-ivr-v1, nnww-sew-v1, nnww-sentryx-v1, nnww-sew-pay-v1", "SC-I02, SC-I06, SC-X02, SC-F01"),
    ("Custom services (SCv2)", "Letter Request, Posting Request", "SC-X01, SC-W01"),
    ("Extension fields (SCv2)", "≈[40] fields on 7 entities", "SC-X03 – used by E02, E03, I03, X04, C01"),
    ("Event interface", "NNWW_I04_Event_To_Case + ZSC_I04_EVT_OUT", "SC-I04 – reused by SC-I06"),
    ("AMI indicator", "ZCL_SC_E06_AMI", "SC-E06 – reused by SC-E01"),
    ("Technical users", "ZSC_IVR_TECH, ZSC_SEW_TECH, ZSC_LETTER_TECH, ZSC_W01_TECH, ZMIG_*", "One per consumer, least privilege"),
]
REVIEW = [
    ("1", "Technical walkthrough per design with NNWW IT and partner (where applicable)", "Nammiai technical lead"),
    ("2", "Resolve open points (§5); update TDD to v1.0 final", "Owner per open point"),
    ("3", "Security review of all external touchpoints (RFP §2.2.7)", "NNWW security + Nammiai architect"),
    ("4", "Sign-off per design (section 'Sign-off' of each TDD)", "NNWW IT lead"),
    ("5", "Build starts per design after sign-off; changes via change log", "Development team"),
]

# ------------------------------------------------------------------ document
D = BrandedDoc("Newport News Waterworks  |  SCv2 Technical Design Index", f"v1.0  |  {DATE}")
D.title("Technical Design Index – SAP Service Cloud V2 Developments", "All 22 developments: functional specifications, technical designs, dependencies and open points",
        "Newport News Waterworks – CRM 7.0 replacement (RFP #26-2778-1108)")
D.table(["Version", "Description", "Date", "Author"], [["1.0", "Index of FS v0.1 and TDD v1.0 draft for all developments", DATE, "Nammiai"]], [0.8, 3.6, 1.3, 1.3], size=8)

D.h("1. Purpose", 1)
D.body("This index lists every NNWW Service Cloud V2 development with its functional specification (FS) and technical design document (TDD), owning BPD, test coverage and open points. It is the entry point for design reviews, build planning and sign-off tracking. The Excel register NNWW_SCv2_Development_Design_Register_v1.0.xlsx holds the same list with links to each file and status columns.")

D.h("2. Summary", 1)
by = collections.OrderedDict()
for r in ROWS:
    by.setdefault(r["type"], []).append(r)
D.table(["Type", "Developments", "IDs", "Test cases", "Open points"],
        [[t, len(v), ", ".join(r["id"] for r in v), sum(r["tests"] for r in v), sum(len(r["opens"]) for r in v)] for t, v in by.items()] +
        [["Total", len(ROWS), "—", sum(r["tests"] for r in ROWS), sum(len(r["opens"]) for r in ROWS)]], [1.2, 1.0, 2.9, 0.9, 1.0], size=7.8)
cx = collections.Counter(r["cx"] for r in ROWS)
D.body(", ".join(f"{k}: {v}" for k, v in sorted(cx.items())), bold_lead="Complexity:")
D.body("FS v0.1 (functional review) and TDD v1.0 draft (technical review) exist for all 22 developments; the two conversions share one TDD.", bold_lead="Status:")

D.h("3. Development Index", 1)
D.table(["ID", "Development", "Type", "Cx", "BPD / story", "Tests", "Objects", "Open"],
        [[r["id"], r["title"], r["type"], r["cx"], f"{r['bpd']} / {r['story']}", r["tests"], r["objs"], len(r["opens"])] for r in ROWS],
        [0.65, 2.45, 0.95, 0.6, 1.15, 0.45, 0.55, 0.45], size=7.2)

D.h("3.1 Documents per development", 2)
D.table(["ID", "Functional specification", "Technical design"],
        [[r["id"], os.path.basename(r["fs"]), os.path.basename(r["td"])] for r in ROWS], [0.65, 3.1, 3.25], size=6.9)
D.body("Paths are relative to Solution Design/Service Cloud; FS files are in 'Functional Specifications', TDDs in 'Technical Designs' (conversions: Service Cloud folder).")

D.h("3.2 Technology and approach", 2)
D.table(["ID", "Technology", "Technical approach (from TDD)"], [[r["id"], r["tech"], r["pattern"]] for r in ROWS], [0.65, 2.2, 4.15], size=6.9)

D.h("4. Dependencies and Shared Objects", 1)
D.table(["Development", "Depends on", "Reason"], [list(x) for x in DEPS], [1.0, 1.7, 4.3], size=7.4)
D.h("4.1 Shared objects", 2)
D.table(["Object", "Name(s)", "Used by"], [list(x) for x in SHARED], [1.6, 2.9, 2.5], size=7.4)
D.h("4.2 Common standards (in every TDD)", 2)
for x in ["Landscape and transport route per component (SCv2 tenant transport, SAP Cloud Transport Management, CTS)",
          "Naming conventions: NNWW_<dev>_<purpose> (iFlows), nnww-<consumer>-v<major> (APIs), ZSC_<dev>_* (S/4)",
          "Clean core: no modifications; released APIs / BAdIs; SAP standard iFlows extended only through exits",
          "Security: least-privilege technical users, OAuth / X.509, no card data in SAP (PCI), no personal data in URLs or logs",
          "Monitoring: Cloud Integration / API Management alerts to NNWW 24 × 7 support; application log for S/4 logic"]:
    D.bullet(x)

D.h("5. Open Points by Development", 1)
D.table(["ID", "Open point"], [[r["id"], o] for r in ROWS for o in r["opens"]], [0.8, 6.2], size=7.2)
D.h("5.1 Cross-cutting decisions", 2)
for x in ["Released S/4 move hook in the target release (SC-E01, SC-E02, SC-E04)",
          "Partner selections and contracts: contact-centre / IVR vendor (SC-I01, SC-I02), address-validation provider (SC-I05), SEW API contract and payment session (SC-I06, SC-F01)",
          "SAP confirmations: utilities service-order extension iFlow (SC-I03), wizard division categories (SC-E04), initial-load message volume (SC-C02)",
          "NNWW rule values from BPD workshops: move rules, deposit / backdating, alert list, approval thresholds, letter catalogue, KPI list"]:
    D.bullet(x)

D.h("6. Review and Sign-off Process", 1)
D.table(["Step", "Activity", "Responsible"], [list(x) for x in REVIEW], [0.5, 4.4, 2.1], size=7.6)
D.table(["Role", "Name", "Date"], [["NNWW IT lead", "[Name]", "[Date]"], ["Nammiai solution architect", "[Name]", "[Date]"]], [2.5, 2.5, 2.0], size=8)
D.save(OUT)
print(OUT)

# ------------------------------------------------------------------ register workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Design Register"
hdr = ["ID", "Development", "Type", "Complexity", "Technology", "Owning BPD", "Enabler story", "Legacy objects", "Test cases", "Objects", "Open points",
       "FS file", "TDD file", "FS status", "TDD status", "Reviewer", "Review date", "Sign-off date", "Comments"]
wid = [9, 38, 13, 11, 34, 10, 12, 26, 9, 9, 10, 44, 44, 16, 16, 16, 12, 12, 30]
for j, (h, w) in enumerate(zip(hdr, wid), start=1):
    c = ws.cell(row=1, column=j, value=h)
    c.fill, c.font = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
for i, r in enumerate(ROWS, start=2):
    vals = [r["id"], r["title"], r["type"], r["cx"], r["tech"], r["bpd"], r["story"], r["legacy"], r["tests"], r["objs"], len(r["opens"]),
            os.path.basename(r["fs"]), os.path.basename(r["td"]), "v0.1 draft", "v1.0 draft", "", "", "", ""]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.font = Font(name="Segoe UI", size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, path in ((12, r["fs"]), (13, r["td"])):
        c = ws.cell(row=i, column=j)
        c.hyperlink = os.path.relpath(path, SC).replace(os.sep, "/")
        c.font = Font(name="Segoe UI", size=10, color="1B8A4C", underline="single")
dv = openpyxl.worksheet.datavalidation.DataValidation(type="list", formula1='"v0.1 draft,In review,Changes requested,Approved"', allow_blank=True)
dv2 = openpyxl.worksheet.datavalidation.DataValidation(type="list", formula1='"v1.0 draft,In review,Changes requested,Approved"', allow_blank=True)
ws.add_data_validation(dv); ws.add_data_validation(dv2)
dv.add(f"N2:N{len(ROWS) + 1}"); dv2.add(f"O2:O{len(ROWS) + 1}")
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:S{len(ROWS) + 1}"

ws2 = wb.create_sheet("Open Points")
for j, (h, w) in enumerate(zip(["ID", "Development", "Open point", "Owner", "Due", "Status", "Resolution"], [9, 34, 70, 18, 12, 12, 40]), start=1):
    c = ws2.cell(row=1, column=j, value=h)
    c.fill, c.font = PatternFill("solid", fgColor="0F5132"), Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
    ws2.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
k = 2
for r in ROWS:
    for o in r["opens"]:
        for j, v in enumerate([r["id"], r["title"], o, "", "", "Open", ""], start=1):
            c = ws2.cell(row=k, column=j, value=v)
            c.font = Font(name="Segoe UI", size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
        k += 1
ws2.freeze_panes = "A2"; ws2.auto_filter.ref = f"A1:G{k - 1}"
wb.save(OUT_X)
print(OUT_X, len(ROWS), "developments", k - 2, "open points")
