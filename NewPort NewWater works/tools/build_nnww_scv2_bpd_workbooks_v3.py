# -*- coding: utf-8 -*-
"""NNWW - SCv2 Pre-Workshop Questionnaires v2.0 and SAFe Backlog v2.0, from the Workshop Pack v3.0 sources.

Source: Solution Design/Service Cloud/Latest Docs/source/workshop_pack_v3/bpdNN.json (same as the pack).
The questionnaire goes to NNWW: internal remarks are cleaned out of the question text here (the JSON is not changed).
Usage: PYTHONPATH=tools python -P tools/build_nnww_scv2_bpd_workbooks_v3.py
"""
import glob
import json
import os
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

Q_VER, BL_VER, DATE, PACK = "2.0", "2.0", "28 December 2026", "NNWW_SCv2_BPD_Workshop_Pack_v3.0.docx"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LD = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC = os.path.join(LD, "source", "workshop_pack_v3")
OUT_Q = os.path.join(LD, f"NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v{Q_VER}.xlsx")
OUT_BL = os.path.join(LD, f"NNWW_SCv2_SAFe_Backlog_v{BL_VER}.xlsx")
OVR = os.path.join(LD, "source", "workbooks_v2")          # review fixes; the pack sources stay unchanged
V19 = os.path.join(LD, "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v1.9.xlsx")
V14 = os.path.join(LD, "NNWW_SCv2_SAFe_Backlog_v1.4.xlsx")


def ovr(name):
    out = {}
    for f in sorted(glob.glob(os.path.join(OVR, name))):
        d = json.load(open(f, encoding="utf-8"))
        for k, v in d.items():
            if isinstance(v, dict):
                out.setdefault(k, {}).update(v)
            else:
                out.setdefault(k, []).extend(v)
    return out

HDR_FILL = PatternFill("solid", fgColor="0F5132")
NEW_FILL = PatternFill("solid", fgColor="EAF4EC")
HDR_FONT = Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
BODY = Font(name="Segoe UI", size=10)
THIN = Side(style="thin", color="B7C9BD")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
FORBID = re.compile(r"cleco|smud|pg&e|\bpge\b|utility client|hcltech|facilitator", re.I)

DOD_STORY = ["Acceptance criteria met and demonstrated in the iteration review",
             "Configuration / code peer-reviewed and in the change project or transport",
             "Unit and integration tests passed; BDD scenarios automated where possible",
             "No open critical defects", "Role authorisations and NFRs checked",
             "Documentation (BPD chapter, configuration workbook) updated", "Accepted by the Product Owner"]
DOD_FEATURE = ["All stories done", "End-to-end test SCv2 - Integration Suite - S/4 - partner passed",
               "NFRs verified (performance, security, audit)", "Training material and knowledge articles updated",
               "Released to the test tenant and accepted by the NNWW process owner"]


def client_text(t):
    """Question text for NNWW: no internal drafting remarks or register codes."""
    t = str(t or "")
    t = re.sub(r"\s*\((?:[^()]*\bv2\.1\b[^()]*)\)", "", t)            # (v2.1: ...) remarks
    t = re.sub(r"\bthe v2\.1 ", "the earlier ", t)
    t = re.sub(r"\bv2\.1\b", "earlier", t)
    t = re.sub(r"\s*\[[^\]]*\b(?:confirm|propose|open)\b[^\]]*\]", "", t, flags=re.I)
    t = re.sub(r"\s*\((?:OD|AP|MSH|XF|CFG|RPT)-NSV-[^()]*\)", "", t)
    t = re.sub(r"\bThe draft proposes\b", "We propose", t)
    t = re.sub(r"\bthe draft proposes\b", "we propose", t)
    t = re.sub(r"\bThe draft (applies|says)", r"The proposed design \1", t)
    t = re.sub(r"\bthe draft (applies|says)", r"the proposed design \1", t)
    t = re.sub(r"\(draft: ", "(proposed: ", t)
    t = re.sub(r";\s*draft proposes ", "; proposed: ", t)
    t = re.sub(r"\bSvC(?: V2)?\b", "SCv2", t)
    t = re.sub(r"\s+\)", ")", t)
    t = re.sub(r"\(\s+", "(", t)
    t = re.sub(r"\s+([?,;]|\.(?!\.))", r"\1", t)
    return re.sub(r"\s{2,}", " ", t).strip()


LEAK = re.compile(r"\[[^\]]*confirm|\bdraft\b(?! date)|person-days|\bSOW\b|\bpack\b|\b(?:OD|AP|XF)-NSV|\bSvC\b|HCLTech|facilitator"
                  r"|cleco|smud|utility client", re.I)


def norm(t):
    return re.sub(r"[^a-z0-9]", "", str(t or "").lower())


def head(ws, headers, widths):
    for j, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=j, value=h)
        c.fill, c.font = HDR_FILL, HDR_FONT
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"


def row(ws, r, vals, fill=None):
    for j, v in enumerate(vals, start=1):
        c = ws.cell(row=r, column=j, value=v)
        c.font, c.border = BODY, BOX
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if fill:
            c.fill = fill


def load():
    B = [json.load(open(f, encoding="utf-8")) for f in sorted(glob.glob(os.path.join(SRC, "bpd*.json")))]
    if len(B) != 10:
        sys.exit(f"expected 10 BPD files, found {len(B)}")
    return B


def questionnaire(B):
    O = ovr("questions_*.json")
    QO, AO = O.get("questions", {}), O.get("answered", {})
    v19 = {}
    for ws in openpyxl.load_workbook(V19, read_only=True):
        if ws.title.startswith("BPD-"):
            for r in ws.iter_rows(min_row=2, values_only=True):
                if r and r[0]:
                    v19[str(r[0])] = r[3]
    internal = []
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "Instructions"
    ws0["A1"] = f"NNWW SAP Service Cloud V2 - Pre-Workshop Questionnaires v{Q_VER}"
    ws0["A1"].font = Font(name="Segoe UI", size=14, bold=True, color="0F5132")
    lines = [
        f"Version {Q_VER}, {DATE}. Replaces v1.9. The questions now follow the current BPDs; a new sheet BPD-10 covers New Services and Development Requests.",
        "Please complete the 'NNWW answer' column for your BPD at least one week before the first workshop of that BPD.",
        "Attach or reference supporting documents (procedures, sample letters / forms, volume reports) in the 'Supporting documents' column.",
        "'Workshop #' and 'Workshop' refer to the workshops of that BPD. 'Since v1.9' shows whether a question is new, reworded, unchanged or moved. Rows shaded green are new.",
        "Set 'Status' to Answered, Partly answered or Needs workshop when you reply. Where a question says 'Same question as ...', answer it once, in the BPD named.",
        "Question numbers are kept from earlier versions, so gaps in the numbering are expected.",
        "Sheet 'For confirmation' lists v1.9 questions that the design now answers: please confirm or correct the proposed answer.",
        "Sheet 'Glossary' explains the development and design codes used in some questions.",
    ]
    for i, l in enumerate(lines, start=3):
        ws0.cell(row=i, column=1, value=l).font = BODY
    ws0.column_dimensions["A"].width = 130
    trow = len(lines) + 4
    tab = [["BPD", "Title", "Approver", "Workshops", "Questions"]]
    counts = {}
    SINCE = {"new": "New", "reworded": "Reworded", "kept": "Unchanged", "moved": "Moved"}
    n = 0
    for b in B:
        ws = wb.create_sheet(b["bpd"])
        head(ws, ["Q", "Workshop #", "Workshop", "Question", "Since v1.9", "NNWW answer", "Respondent", "Supporting documents", "Status"],
             [8, 10, 34, 70, 13, 60, 18, 30, 16])
        wst = {str(w["no"]): w["title"] for w in b["workshops"]}
        r = 2
        for q in b["questions"]:
            o = QO.get(q["q"], {})
            if o.get("internal"):
                internal.append([b["bpd"], q["q"], o.get("owner", ""), o.get("action") or client_text(q["question"]), q["question"]])
                continue
            if o.get("internal_part"):
                internal.append([b["bpd"], q["q"], o.get("owner", ""), o["internal_part"], q["question"]])
            text = client_text(o.get("text") or q["question"])
            if o.get("see"):
                sid = str(o["see"]).split(" ")[0]
                text = ((text if sid in text else f"{text} (For the rest of this topic, see {o['see']}.)") if o.get("text")
                        else f"Same question as {o['see']}. Please answer it there.")
            st = q.get("status")
            since = SINCE.get(st, st or "")
            if st == "moved" and q.get("v21_ref"):
                since = f"Moved (was {q['v21_ref']})"
            elif st == "kept" and q["q"] in v19 and norm(v19[q["q"]]) != norm(text):
                since = "Reworded"
            row(ws, r, [q["q"], q["workshop"], wst.get(str(q["workshop"]), ""), text, since, "", "", "", "Open"],
                NEW_FILL if st == "new" else None)
            r += 1
            n += 1
        counts[b["bpd"]] = r - 2
        dv = DataValidation(type="list", formula1='"Open,Answered,Partly answered,Needs workshop"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"I2:I{max(r - 1, 2)}")
        ws.auto_filter.ref = f"A1:I{max(r - 1, 2)}"
        tab.append([b["bpd"], b["title"], client_text(b.get("approver") or "-"), len(b["workshops"]), r - 2])
    tab.append(["Total", "", "", sum(len(b["workshops"]) for b in B), n])
    for i, rw in enumerate(tab):
        for j, v in enumerate(rw, start=1):
            c = ws0.cell(row=trow + i, column=j, value=v)
            c.font, c.border = (HDR_FONT if i == 0 else BODY), BOX
            if i == 0:
                c.fill = HDR_FILL
    for col, w in zip("BCDE", (52, 34, 12, 12)):
        ws0.column_dimensions[col].width = w
    ws0.column_dimensions["A"].width = 130
    wc = wb.create_sheet("For confirmation")
    head(wc, ["BPD", "v1.9 Q", "Proposed answer (from the design)", "Status", "NNWW correction or comment", "Respondent"], [9, 16, 90, 20, 50, 18])
    r = 2
    for b in B:
        for a in b.get("answered_since_v21", []):
            o = AO.get(a.get("q"), {})
            base = str(a.get("q", "")).split(" ")[0]
            if o.get("drop") or base not in v19:
                continue
            ans = o.get("answer") or re.sub(r"\s*\((?:Question raised|[^()]*\bv2\.1\b)[^()]*\)", "", str(a.get("answer", "")))
            row(wc, r, [b["bpd"], a.get("q"), client_text(ans), "Open", "", ""])
            r += 1
    dv = DataValidation(type="list", formula1='"Open,Confirmed,Correction needed,Needs workshop"', allow_blank=True)
    wc.add_data_validation(dv)
    dv.add(f"D2:D{max(r - 1, 2)}")
    wc.auto_filter.ref = f"A1:F{max(r - 1, 2)}"
    wg = wb.create_sheet("Glossary")
    head(wg, ["Code", "Meaning"], [16, 100])
    gl = {}
    for b in B:
        for x in b["frice"]["developments"]:
            k = str(x["id"])
            if re.fullmatch(r"(?:D\d|G1\d|SC-I\d\d|OS-P\d\d)", k) and k not in gl:
                gl[k] = client_text(x["name"])
    gl.update({"MP-D05": "Decision: one payment processor for all payment channels",
               "ZACC, ZMOV, ZADJ ...": "Case types in SAP Service Cloud V2 (Z = NNWW-specific); each BPD sheet names the ones it uses",
               "SCv2": "SAP Service Cloud Version 2 - the new front-office system", "S/4": "SAP S/4HANA Utilities - the back-office system (billing, devices, orders)"})
    for i, (k, v) in enumerate(sorted(gl.items(), key=lambda kv: (not re.match(r"[DG]\d", kv[0]), kv[0])), start=2):
        row(wg, i, [k, v])
    wb.save(OUT_Q)
    txt = " ".join(str(c.value) for s_ in wb for rw in s_.iter_rows() for c in rw if c.value)
    hits = sorted(set(m.group(0).lower() for m in LEAK.finditer(txt)))
    print(OUT_Q, "| questions", n, counts, "| for confirmation", r - 2, "| moved to internal", len(internal), "| leaks", hits or "none")
    return internal


def backlog(B, internal):
    O = ovr("backlog_*.json")
    SO, FO = O.get("stories", {}), O.get("features", {})
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Backlog"
    cols = ["Issue ID", "Issue Type", "Parent ID", "Summary", "Description / Hypothesis", "Acceptance Criteria", "BPD",
            "Chapter / Ref", "Labels", "WSJF", "Story Points", "Previous ID", "Previous Parent"]
    head(ws, cols, [12, 15, 12, 50, 70, 80, 9, 14, 26, 8, 12, 14, 14])
    r, cnt = 2, {}

    def put(vals):
        nonlocal r
        row(ws, r, vals)
        cnt[vals[1]] = cnt.get(vals[1], 0) + 1
        r += 1

    def cap(a):
        a = a.strip().rstrip(".")
        return a[:1].upper() + a[1:]

    for b in B:
        bl, lab = b["backlog"], f"NNWW;SCv2;{b['bpd']}"
        e = bl["epic"]
        put([e["id"], "Epic", "", e["title"], f"{e.get('hypothesis', '')}\nMVP: {e.get('mvp', '')}",
             f"Outcomes: {e.get('outcomes', '')}\nLeading indicators: {e.get('leading', '')}\nNFRs: {e.get('nfr', '')}",
             b["bpd"], ", ".join(c.get("id", "") for c in b["chapters"]), lab, "", "", "", ""])
        ftype = {}
        for f in bl["features"]:
            o = FO.get(f["id"], {})
            enabler = f.get("type", "").lower().startswith("enabler") or f["id"].startswith("EN")
            ftype[f["id"]] = enabler
            acl = o.get("ac_list") or [a for a in re.split(r";\s*", str(f.get("ac", ""))) if a.strip()]
            put([f["id"], "Enabler Feature" if enabler else "Feature", e["id"], o.get("title") or f["feature"],
                 "Benefit hypothesis: " + str(f.get("benefit", "")), "\n".join("- " + cap(a) for a in acl), b["bpd"],
                 o.get("chapter", ""), lab, "", "", f.get("v21_ref", ""), o.get("previous_parent", "")])
        for s_ in bl["stories"]:
            o = SO.get(s_["id"], {})
            st = str(o.get("story") or s_["story"])
            title = o.get("title") or (st if len(st) <= 250 else st[:247].rsplit(" ", 1)[0] + "...")
            ac = str(o.get("ac") or s_.get("ac", "")).replace(" / Given", "\nGiven")
            put([s_["id"], "Enabler Story" if ftype.get(s_["feature"]) else "Story", s_["feature"], title, st, ac, b["bpd"],
                 s_.get("ref", ""), lab, "", "", s_.get("v21_ref", ""), o.get("previous_parent", "")])
    ws.auto_filter.ref = f"A1:M{r - 1}"
    wd = wb.create_sheet("Definition of Done")
    head(wd, ["Story DoD", "Feature DoD"], [70, 70])
    for i, (a, c) in enumerate(zip(DOD_STORY, DOD_FEATURE + [""] * 5), start=2):
        row(wd, i, [a, c])
    wch = wb.create_sheet("Changes vs v1.4")
    head(wch, ["ID", "Change", "Detail"], [14, 16, 100])
    for i, x in enumerate(O.get("changes_vs_v14", []), start=2):
        row(wch, i, [x.get("id"), x.get("change"), x.get("detail")])
    wi = wb.create_sheet("Vendor and team questions")
    head(wi, ["BPD", "Q", "Owner", "Question / action", "Original question"], [9, 8, 14, 70, 80])
    for i, x in enumerate(internal, start=2):
        row(wi, i, x)
    wr = wb.create_sheet("Read me")
    for i, l in enumerate([f"NNWW SCv2 SAFe Backlog v{BL_VER} - {DATE}", f"Built from the same sources as {PACK} (latest BPD drafts). Replaces v1.4.",
                           "New: BPD-10 New Services and Development Requests (EP-10). Every move, new item and re-parented item is listed in 'Changes vs v1.4'; 'Previous ID' and 'Previous Parent' show it per row.",
                           "Summary is a short title; the full user story is in Description. Feature 'Chapter / Ref' is the BPD chapter.",
                           "Feature numbering gaps are kept so IDs stay stable (FE-03.1 retired before v1.4; FE-06.3 moved to BPD-10).",
                           "Import: Issue ID / Parent ID give the hierarchy (Epic > Feature > Story). Labels are ';'-separated (Azure DevOps tags); for Jira, split them into separate Labels columns.",
                           "WSJF and story points are set before PI Planning. Items marked [confirm] or [propose] depend on open design points in the Workshop Pack.",
                           "Sheet 'Vendor and team questions' holds questions taken out of the NNWW questionnaire because SAP, Avertra, the S/4 team or the build team must answer them."], start=1):
        wr.cell(row=i, column=1, value=l).font = Font(name="Segoe UI", size=12 if i == 1 else 10, bold=i == 1, color="0F5132" if i == 1 else "000000")
    wr.column_dimensions["A"].width = 130
    wb.move_sheet("Read me", offset=-(len(wb.sheetnames) - 1))
    wb.active = 1
    wb.save(OUT_BL)
    ids = [ws.cell(i, 1).value for i in range(2, r)]
    dup = sorted({x for x in ids if ids.count(x) > 1})
    parents = set(ids)
    orphan = [ws.cell(i, 1).value for i in range(2, r) if ws.cell(i, 3).value and ws.cell(i, 3).value not in parents]
    long_t = [ws.cell(i, 1).value for i in range(2, r) if len(str(ws.cell(i, 4).value)) > 120 and ws.cell(i, 2).value.endswith("Story")]
    print(OUT_BL, "| rows", r - 2, cnt, "| duplicate IDs", dup or "none", "| orphans", orphan or "none",
          "| long story titles", len(long_t), "| changes", len(O.get("changes_vs_v14", [])), "| vendor/team questions", len(internal))


if __name__ == "__main__":
    BB = load()
    backlog(BB, questionnaire(BB))
