# -*- coding: utf-8 -*-
"""NNWW - SCv2 BPD Workshop Pack v3.x (internal, HCLTech facilitators).

Rewritten from the latest BPD drafts. Content: one JSON per BPD in
Solution Design/Service Cloud/Latest Docs/source/workshop_pack_v3/bpdNN.json (shape: see that folder's SPEC.md).
Usage: python -P tools/build_nnww_scv2_bpd_workshop_pack_v3.py   (PYTHONPATH=tools)
"""
import glob
import json
import os
import re
import sys

from nnww_docx_style import BrandedDoc

VER, DATE = "3.1", "28 December 2026"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LD = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
SRC = os.path.join(LD, "source", "workshop_pack_v3")
OUT = os.path.join(LD, f"NNWW_SCv2_BPD_Workshop_Pack_v{VER}.docx")

FORBID = re.compile(r"cleco|smud|pg&e|\bpge\b|duke energy|entergy", re.I)
FITS = ["Fit - standard", "Fit - configuration", "Fit + extension / deep link",
        "Fit - S/4 standard (from SCv2)", "Fit - partner system", "Gap - NNWW extension"]


def s(v):
    if v is None:
        return ""
    if isinstance(v, list):
        return "; ".join(s(x) for x in v)
    return str(v)


def load():
    out = []
    for f in sorted(glob.glob(os.path.join(SRC, "bpd*.json"))):
        out.append(json.load(open(f, encoding="utf-8")))
    hits = FORBID.findall(json.dumps(out, ensure_ascii=False))
    if hits:
        sys.exit(f"forbidden names: {sorted(set(hits))}")
    return out


def apply_overrides(B):
    """v3.1: take over the review rewrites used in Questionnaires v2.0 and SAFe Backlog v2.0 (source/workbooks_v2)."""
    import build_nnww_scv2_bpd_workbooks_v3 as WB
    QO, AO = WB.ovr("questions_*.json").get("questions", {}), None
    BO = WB.ovr("backlog_*.json")
    SO, FO = BO.get("stories", {}), BO.get("features", {})
    for b in B:
        keep, vend = [], []
        for q in b.get("questions", []):
            o = QO.get(q["q"], {})
            if o.get("internal"):
                vend.append({"q": q["q"], "owner": o.get("owner", ""), "action": o.get("action") or q["question"]})
                continue
            if o.get("internal_part"):
                vend.append({"q": q["q"], "owner": o.get("owner", ""), "action": o["internal_part"]})
            if o.get("text"):
                q = dict(q, question=o["text"])
            if o.get("see"):
                sid = str(o["see"]).split(" ")[0]
                q = dict(q, question=(q["question"] if o.get("text") and sid in q["question"] else
                                      (f"{q['question']} (For the rest of this topic, see {o['see']}.)" if o.get("text")
                                       else f"Same question as {o['see']}. Answer it there.")))
            keep.append(q)
        b["questions"], b["vendor_questions"] = keep, vend
        for f in b.get("backlog", {}).get("features", []):
            o = FO.get(f["id"], {})
            if o.get("title"):
                f["feature"] = o["title"]
            if o.get("ac_list"):
                f["ac"] = "; ".join(o["ac_list"])
        for st in b.get("backlog", {}).get("stories", []):
            o = SO.get(st["id"], {})
            for k in ("story", "ac"):
                if o.get(k):
                    st[k] = o[k]
            if o.get("title"):
                st["story"] = f"{o['title']}. {st['story']}"
            if o.get("previous_parent"):
                st["feature"] = f"{st['feature']} (was {o['previous_parent']})"
    return B


def procs(b):
    return [p for c in b.get("chapters", []) for p in c.get("processes", [])]


def main():
    B = apply_overrides(load())
    D = BrandedDoc("Newport News Waterworks  |  SCv2 BPD Workshop Pack  |  Internal (HCLTech)", f"v{VER}  |  {DATE}")
    D.title("BPD Workshop Pack", "Facilitator pack per BPD: processes, fit-to-standard, FRICE-W, backlog, workshops, decisions and questions",
            "Newport News Waterworks - SAP Service Cloud V2 front office (RFP #26-2778-1108)  |  Internal (HCLTech)")
    D.table(["Item", "Detail"], [
        ["Document", f"NNWW SCv2 BPD Workshop Pack v{VER} - internal facilitator pack (HCLTech)"],
        ["Audience", "HCLTech workshop facilitators, solution architects and consultants. Contains internal notes, risks and open design points: do not send to NNWW as is. The NNWW-facing questions are in the questionnaire sections."],
        ["Basis", "; ".join(f"{b['bpd']}: {b.get('source', '')}" for b in B)],
        ["Change in v3.1", f"{DATE}: same wording as Pre-Workshop Questionnaires v2.0 and SAFe Backlog v2.0. Questions use the client-safe rewrites (no effort, SOW or internal document references; duplicates point to the owning question). Questions for SAP, Avertra, the S/4 team or the build team move to a new 'Vendor and team questions' table per BPD. Stories start with a short title; feature titles and acceptance criteria as in the backlog; ST-07.003 / ST-07.004 in enabler voice, ST-08.006 acceptance criteria corrected; re-parented stories show their v1.4 parent. Companion files are now in step with this pack."],
        ["Change in v3.0", f"{DATE}: rewritten from the latest BPD drafts. Every BPD chapter now follows its current draft (processes, numbering, case types, configuration decisions, FRICE-W, open questions). New BPD-10 New Services and Development Requests (process 10.2 moved from BPD-06). New per workshop: objective, demo content and decisions to take. New per BPD: questions answered since v2.1, facilitator notes (open points, risks, preparation) and the changes against v2.1. New section 3.2 lists the open points across BPDs. v2.1 IDs are kept where the item still exists."],
        ["Companion files", "NNWW_SCv2_BPD_PreWorkshop_Questionnaires_v2.0.xlsx (the NNWW-facing questions of this pack, with answer columns) and NNWW_SCv2_SAFe_Backlog_v2.0.xlsx (import-ready backlog, changes against v1.4, vendor and team questions)."],
        ["Previous version", "NNWW_SCv2_BPD_Workshop_Pack_v3.0.docx (28 December 2026); change history v1.1 to v2.1 is kept in v2.1."]],
        [1.4, 5.6], size=7.6)

    D.h("1. How to Use This Pack", 1)
    D.body("Each BPD section is a facilitator brief. Read the overview and the facilitator notes first, then prepare the demo for each workshop from the 'Workshops' table, send the questionnaire two weeks before the first workshop, and close every workshop by recording the decisions listed for it.")
    D.table(["Fit rating", "Meaning"], [
        ["Fit - standard", "SCv2 Utilities add-on or S/4 delivers it as is; confirm in the demo"],
        ["Fit - configuration", "Delivered by SCv2 configuration (case types, rules, templates) - no code"],
        ["Fit + extension / deep link", "Standard fits; an NNWW extension adds NNWW data or rules (see FRICE-W)"],
        ["Fit - S/4 standard (from SCv2)", "The process runs in the S/4 back office; SCv2 shows status and links to it"],
        ["Fit - partner system", "Fulfilled by a partner system (for example MiPortal, Clevest, Cityworks) through Integration Suite"],
        ["Gap - NNWW extension", "No standard fit; closed by the listed development"]], [2.0, 5.0], size=7.8)
    D.table(["Workshop type", "What happens"], [
        ["Fit-to-standard demo", "Show SAP standard in the NNWW sandbox and capture the deltas."],
        ["Design", "Decide NNWW rules, values and extensions."],
        ["Fit-to-standard + design", "Short demo, then decide the deltas in the same session."],
        ["Playback", "Walk the approver through the finished BPD before sign-off."]], [2.0, 5.0], size=7.8)
    D.body("[confirm] = to be confirmed with NNWW or in the tenant; [propose] = design proposal; [open] = open action for the project team.", bold_lead="Marks.")

    D.h("2. SAFe 6 Backlog Conventions", 1)
    D.body("Epics carry a hypothesis with measurable outcomes and an MVP. Features carry a benefit hypothesis and acceptance criteria and fit one PI. Stories follow INVEST, fit one iteration and use the user-voice form. Acceptance criteria use Given / When / Then so they become acceptance tests. Enablers carry the extensions, integrations and conversions. WSJF and story points are set by Product Management before PI Planning.")
    D.table(["Level", "NNWW mapping", "Format"], [
        ["Epic", "One per BPD (EP-01 to EP-10)", "Hypothesis; business outcomes; leading indicators; MVP; NFRs"],
        ["Feature", "One business feature per chapter (FE-xx.n) plus one enabler feature per BPD with developments (EN-xx)", "Benefit hypothesis; acceptance criteria"],
        ["Story", "One user story per process plus one enabler story per development (ST-xx.nnn)", "As a <role>, I want <activity> so that <value>; Given / When / Then"]],
        [0.8, 3.1, 3.1], size=7.8)

    D.h("3. Summary", 1)
    rows, tot = [], [0] * 7
    for b in B:
        pl = procs(b)
        gap = sum(1 for p in pl if s(p.get("fit")).startswith("Gap"))
        devs = len(b.get("frice", {}).get("developments", []))
        leg = len(b.get("frice", {}).get("legacy", []))
        ws = b.get("workshops", [])
        hrs = sum(float(w.get("hours") or 0) for w in ws)
        q = len(b.get("questions", []))
        st = len(b.get("backlog", {}).get("stories", []))
        vals = [len(pl), gap, devs, leg, len(ws), q, st]
        tot = [a + v for a, v in zip(tot, vals)]
        rows.append([b["bpd"], b["title"], *[str(v) for v in vals], f"{hrs:g} h"])
    tot_h = sum(float(w.get("hours") or 0) for b in B for w in b.get("workshops", []))
    rows.append(["Total", "", *[str(v) for v in tot], f"{tot_h:g} h"])
    D.table(["BPD", "Title", "Processes", "Gaps", "Devs", "Legacy objects", "Workshops", "Questions", "Stories", "Hours"],
            rows, [0.6, 2.0, 0.6, 0.45, 0.45, 0.6, 0.65, 0.65, 0.55, 0.45], size=7.4)
    D.body(f"{tot[4]} workshops (about {tot_h:g} hours) and {tot[5]} questions. Each BPD closes with a playback and sign-off.")
    D.h("3.1 What changed against v2.1", 2)
    for b in B:
        ch = b.get("changes_vs_v21", [])
        if ch:
            D.body("", bold_lead=f"{b['bpd']} {b['title']}")
            for c in ch:
                D.bullet(s(c))

    D.h("3.2 Cross-BPD open points (internal)", 2)
    D.body("The drafts do not yet agree on these points. Settle them in the BPD owners' sync before the first workshop.")
    D.table(["#", "Open point", "BPDs", "Action"], [
        ["X1", "G15 (MiPortal request to case) has no single owner. BPD-03 and BPD-08 list it with no owner, BPD-07 says it is built under BPD-09, and v2.1 had the story ST-08.006 in BPD-08.", "01-10", "Name the owner BPD; move the enabler story there."],
        ["X2", "D5 (Cityworks work-order number to the case): the BPD-06 draft says BPD-10 does not depend on D5; the BPD-10 draft recommends it for the NSI orders.", "06, 10", "Agree the D5 scope, then align both drafts."],
        ["X3", "D4 EV-07 (failed MiPortal move): BPD-02 references it, BPD-03 owns D4, but neither says the EV-07 leg is in D4.", "02, 03", "Confirm EV-07 is in the D4 scope."],
        ["X4", "Some draft fit ratings are not in the standard list ('configuration + extension', 'workaround / process change'). The pack shows them as 'Fit + extension / deep link'.", "02, 03, 04, 10", "Confirm the mapping or add a rating."],
        ["X5", "Waves: only v2.1 gives a wave; the drafts do not state one.", "All", "Confirm the waves in the Workshop Plan."],
        ["X6", "Legacy objects named only by number in the drafts (for example #343-#346, #47-#51, #377-#389, #380) need their names and types.", "02, 06, 07, 08", "Take names and types from RFP Attachment A."],
        ["X7", "Some drafts contradict themselves (BPD-02 AMI wording and the 'service exemption' case type; BPD-06 case type for 5.5; BPD-08 SOP 9 mapped to a missing process 9.4; BPD-04 control C-04-02).", "02, 04, 06, 08", "Fix in the next draft versions."]],
        [0.35, 4.0, 0.85, 1.8], size=7.2)

    for b in B:
        D.page_break()
        D.h(f"{b['bpd']} {b['title']}", 1)
        D.table(["Approver", "Co-approver", "Chapters", "Wave", "Forms / documents", "Source"],
                [[s(b.get("approver")) or "-", s(b.get("co_approver")) or "-", ", ".join(c.get("id", "") for c in b.get("chapters", [])),
                  s(b.get("wave")) or "-", s(b.get("forms")) or "-", s(b.get("source"))]],
                [1.1, 1.0, 0.9, 0.45, 1.85, 1.7], size=7.2)
        for para in b.get("overview", []):
            D.body(s(para))
        fn = b.get("facilitator_notes", {})
        if any(fn.get(k) for k in ("open_points", "risks", "preparation")):
            D.h("Facilitator notes (internal)", 2)
            for k, lab in (("preparation", "Prepare"), ("open_points", "Open point"), ("risks", "Risk")):
                for x in fn.get(k, []):
                    D.bullet(s(x), bold_lead=lab + ":")

        D.h("Processes and fit-to-standard", 2)
        for c in b.get("chapters", []):
            D.h(f"{c.get('id', '')} - {c.get('title', '')}".strip(" -"), 3)
            if c.get("summary"):
                D.body(s(c["summary"]))
            D.table(["ID", "Process", "What it is (SAP delivery)", "SAP model / object", "Fit rating", "Gap resolution", "Legacy replaced"],
                    [[s(p.get("id")) + (f" (v2.1 {p['v21_ref']})" if p.get("v21_ref") else ""), s(p.get("name")), s(p.get("sap_delivery")),
                      s(p.get("model_object")), s(p.get("fit")), s(p.get("gap_resolution")) or "-", s(p.get("legacy_replaced")) or "-"]
                     for p in c.get("processes", [])],
                    [0.55, 1.05, 1.75, 1.2, 0.85, 0.95, 0.65], size=7)
        if b.get("config_decisions"):
            D.h("Configuration decisions", 2)
            D.table(["Topic", "Decision", "Ref"], [[s(x.get("topic")), s(x.get("decision")), s(x.get("ref"))] for x in b["config_decisions"]],
                    [1.3, 4.6, 1.1], size=7.2)
        D.h("FRICE-W details", 2)
        fr = b.get("frice", {})
        if fr.get("developments"):
            D.table(["ID", "Type", "Development", "Description", "Status", "Effort"],
                    [[s(x.get("id")), s(x.get("type")), s(x.get("name")), s(x.get("description")), s(x.get("status")), s(x.get("effort"))]
                     for x in fr["developments"]], [0.55, 0.4, 1.3, 2.95, 1.1, 0.7], size=7)
        else:
            D.body("No developments - standard and configuration only.")
        if fr.get("legacy"):
            D.body(f"{len(fr['legacy'])} legacy custom objects are replaced or retired by this BPD:", bold_lead="Legacy objects replaced.")
            D.table(["#", "Legacy object", "Type", "Domain", "Disposition"],
                    [[s(x.get("no")), s(x.get("object")), s(x.get("type")), s(x.get("domain")), s(x.get("disposition"))] for x in fr["legacy"]],
                    [0.4, 2.6, 0.45, 1.1, 2.45], size=7)

        bl = b.get("backlog", {})
        e = bl.get("epic", {})
        D.h("Agile backlog (SAFe 6)", 2)
        if e:
            D.h(f"Epic {e.get('id', '')} - {e.get('title', '')}", 3)
            D.table(["Element", "Content"], [["Epic hypothesis", s(e.get("hypothesis"))], ["Business outcomes", s(e.get("outcomes"))],
                                             ["Leading indicators", s(e.get("leading"))], ["MVP", s(e.get("mvp"))], ["Nonfunctional requirements", s(e.get("nfr"))]],
                    [1.5, 5.5], size=7.4)
        if bl.get("features"):
            D.h("Features", 3)
            D.table(["ID", "Type", "Feature", "Benefit hypothesis", "Acceptance criteria"],
                    [[s(x.get("id")), s(x.get("type")), s(x.get("feature")), s(x.get("benefit")), s(x.get("ac"))] for x in bl["features"]],
                    [0.65, 0.65, 1.5, 2.0, 2.2], size=7)
        if bl.get("stories"):
            D.h("Stories and acceptance criteria", 3)
            D.table(["ID", "Feature", "Ref", "Story", "Acceptance criteria (Given / When / Then)"],
                    [[s(x.get("id")), s(x.get("feature")), s(x.get("ref")), s(x.get("story")), s(x.get("ac"))] for x in bl["stories"]],
                    [0.7, 0.6, 0.5, 2.3, 2.9], size=6.9)

        D.h("Workshops", 2)
        ws = b.get("workshops", [])
        D.table(["#", "Workshop", "Type", "Processes", "Hours", "NNWW attendees"],
                [[s(w.get("no")), s(w.get("title")), s(w.get("type")), s(w.get("processes")), f"{float(w.get('hours') or 0):g} h", s(w.get("attendees"))]
                 for w in ws], [0.3, 2.1, 1.25, 1.0, 0.5, 1.85], size=7.2)
        for w in ws:
            D.h(f"Workshop {s(w.get('no'))} - {s(w.get('title'))}", 3)
            if w.get("objective"):
                D.body(s(w["objective"]), bold_lead="Objective.")
            if w.get("content"):
                D.body(s(w["content"]), bold_lead="Demo / content.")
            dec = w.get("decisions") or []
            if dec:
                D.body("", bold_lead="Decisions to take:")
                for x in dec:
                    D.bullet(s(x))

        D.h("Pre-workshop questionnaire", 2)
        D.table(["Q", "WS", "Question", "Status"],
                [[s(q.get("q")), s(q.get("workshop")), s(q.get("question")),
                  s(q.get("status")) + (f" (v2.1 {q['v21_ref']})" if q.get("v21_ref") and q.get("v21_ref") != q.get("q") else "")]
                 for q in b.get("questions", [])], [0.5, 0.35, 5.1, 1.05], size=7.1)
        D.body("Current procedures and desk guides, sample letters and forms, volume reports, and open audit findings for this area.",
               bold_lead="Supporting documents to request.")
        ans = b.get("answered_since_v21", [])
        if ans:
            D.h("Questions answered since v2.1", 3)
            D.table(["v2.1 Q", "Answer", "Source"], [[s(a.get("q")), s(a.get("answer")), s(a.get("source"))] for a in ans],
                    [0.6, 5.0, 1.4], size=7.1)
        vq = b.get("vendor_questions", [])
        if vq:
            D.h("Vendor and team questions (not sent to NNWW)", 3)
            D.table(["Q", "Owner", "Question / action"], [[s(x.get("q")), s(x.get("owner")), s(x.get("action"))] for x in vq],
                    [0.55, 1.0, 5.45], size=7.1)

    D.save(OUT)
    print(OUT, "| BPDs", len(B), "| processes", tot[0], "| workshops", tot[4], "| questions", tot[5], "| stories", tot[6])


if __name__ == "__main__":
    main()
