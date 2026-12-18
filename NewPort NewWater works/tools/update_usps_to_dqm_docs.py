# -*- coding: utf-8 -*-
"""Address validation through SAP DQM confirmed (G10 option B): remove USPS from the current documents outside the BPD set.

The edits are in usps_to_dqm_edits.json (one entry per file: decision, edits by text-unit id, next version).
Each document (.docx / .xlsx) is copied to its next version; decks (.pptx) and files without a version are changed in place.
Only the listed text changes; .docx files get a change-history entry. Utility_Client files are checked for the client name.
Usage: python tools/update_usps_to_dqm_docs.py [--check]   (--check writes nothing)
"""
import json, os, re, sys
import docx, openpyxl
from pptx import Presentation
import nnww_client_alias as CA
import update_g10_references as G

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CHECK = "--check" in sys.argv
G.DAY = DAY = "18 December 2026"
CHANGE = ("Address validation confirmed: SAP Data Quality Management (DQM) through SAP's standard integration (G10 option B, configuration only). "
          "USPS / postal-file option A, HERE Maps and the open decision IN-09 removed from the to-be text; DQM licence, privacy approval and the exception rule stay open.")
EDITS = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "usps_to_dqm_edits.json"), encoding="utf-8"))


def set_text(p, text, runs):
    if not runs:
        p.add_run(text) if hasattr(p, "add_run") else None
        return
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


def units_docx(d):
    """Same ids as scratch dump.py: P<i>, T<t>R<r>C<c>P<p> (nested with '.'), S<s>H/F..."""
    u = {}
    def cells(tables, pre):
        for ti, t in enumerate(tables):
            for ri, r in enumerate(t.rows):
                seen = set()
                for ci, c in enumerate(r.cells):
                    if id(c._tc) in seen:
                        continue
                    seen.add(id(c._tc))
                    for pi, p in enumerate(c.paragraphs):
                        u[f"{pre}T{ti}R{ri}C{ci}P{pi}"] = p
                    cells(c.tables, f"{pre}T{ti}R{ri}C{ci}.")
    for i, p in enumerate(d.paragraphs):
        u[f"P{i}"] = p
    cells(d.tables, "")
    for si, s in enumerate(d.sections):
        for nm, part in (("H", s.header), ("F", s.footer)):
            for i, p in enumerate(part.paragraphs):
                u[f"S{si}{nm}P{i}"] = p
            cells(part.tables, f"S{si}{nm}")
    return u


def units_pptx(pr):
    u = {}
    def shapes(sh, pre):
        for k, s in enumerate(sh):
            if s.shape_type == 6:
                shapes(s.shapes, f"{pre}G{k}.")
            if s.has_text_frame:
                for pi, p in enumerate(s.text_frame.paragraphs):
                    u[f"{pre}S{k}P{pi}"] = p
            if getattr(s, "has_table", False) and s.has_table:
                for ri, r in enumerate(s.table.rows):
                    for ci, c in enumerate(r.cells):
                        for pi, p in enumerate(c.text_frame.paragraphs):
                            u[f"{pre}S{k}R{ri}C{ci}P{pi}"] = p
    for n, sl in enumerate(pr.slides, 1):
        shapes(sl.shapes, f"slide{n}.")
        if sl.has_notes_slide:
            u[f"slide{n}.notes"] = sl.notes_slide.notes_text_frame.paragraphs[0]
    return u


def ptext(p):
    return "".join(r.text for r in p.runs)


def apply(units, edits, get, put):
    done, miss = 0, []
    for e in edits:
        if e["id"] not in units:
            miss.append(f"{e['id']}: unit not found"); continue
        t = get(units[e["id"]])
        if e["old"] not in t and e["old"].replace(" / ", "\n") in t:  # a line break was shown as ' / '
            e = dict(e, old=e["old"].replace(" / ", "\n"), new=e["new"].replace(" / ", "\n"))
        if e["old"] not in t:
            miss.append(f"{e['id']}: '{e['old'][:60]}' not found"); continue
        put(units[e["id"]], t.replace(e["old"], e["new"], 1)); done += 1
    return done, miss


def target(f, entry):
    if f.endswith(".pptx") or not entry.get("new_version"):
        return f
    m = re.search(r"([ _]v)(\d+\.\d+)(?=[ _.\-(])", os.path.basename(f))
    if not m:
        return f
    return os.path.join(os.path.dirname(f), os.path.basename(f).replace(m.group(0), m.group(1) + entry["new_version"], 1))


report = []
for entry in EDITS:
    if entry["decision"] == "KEEP" or not entry["edits"]:
        continue
    src = os.path.join(ROOT, entry["file"]); dst = target(src, entry)
    if src.endswith(".docx"):
        d = docx.Document(src); u = units_docx(d)
        n, miss = apply(u, entry["edits"], lambda p: p.text, lambda p, t: set_text(p, t, p.runs))
        if not CHECK:
            d.save(dst)
    elif src.endswith(".pptx"):
        d = Presentation(src); u = units_pptx(d)
        n, miss = apply(u, entry["edits"], ptext, lambda p, t: set_text(p, t, p.runs))
        if not CHECK:
            d.save(dst)
    else:
        wb = openpyxl.load_workbook(src)
        u = {f"{ws.title}!{c.coordinate}": c for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
        n, miss = apply(u, entry["edits"], lambda c: c.value, lambda c, t: setattr(c, "value", t))
        if not CHECK:
            wb.save(dst)
    extra = ""
    if not CHECK and dst.endswith(".docx") and dst != src:
        m = re.search(r"[ _]v(\d+\.\d+)", os.path.basename(src))
        extra = f"history {G.history(dict(dst=dst, old=m.group(1), new=entry['new_version'], change=CHANGE))}"
    if not CHECK and os.path.basename(dst).startswith("Utility_Client") and dst.endswith(".docx"):
        extra += f", client name left {CA.alias_docx(dst)}"
    report.append((os.path.relpath(dst, ROOT), n, miss, extra))

# second pass: corrections from the review of the first pass (ids refer to the new files)
FIXES = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "usps_to_dqm_fixes.json"), encoding="utf-8"))
LEAK = [(re.compile(r"\(Newport News, Hampton, HRSD\)"), "(the City, neighbouring cities and the regional sewer authority)"),
        (re.compile(r"\bNNWW\b"), "Utility Client")]
outputs = {}
for f, *_ in report:
    outputs[os.path.normpath(os.path.join(ROOT, f))] = [x for x in FIXES if os.path.normpath(os.path.join(ROOT, x["file"].replace("\\", "/"))) == os.path.normpath(os.path.join(ROOT, f))]
fixed, fmiss = 0, []
for path, fx in outputs.items():
    uc = os.path.basename(path).startswith("Utility_Client")
    if (not fx and not uc) or CHECK:
        continue
    if path.endswith(".docx"):
        d = docx.Document(path); u = units_docx(d); get = lambda p: p.text; put = lambda p, t: set_text(p, t, p.runs)
    elif path.endswith(".pptx"):
        d = Presentation(path); u = units_pptx(d); get = ptext; put = lambda p, t: set_text(p, t, p.runs)
    else:
        d = openpyxl.load_workbook(path); u = {f"{ws.title}!{c.coordinate}": c for ws in d for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
        get = lambda c: c.value; put = lambda c, t: setattr(c, "value", t)
    n, miss = apply(u, fx, get, put); fixed += n; fmiss += [f"{os.path.basename(path)} {m}" for m in miss]
    if uc:  # client name in anonymised files (some were there before this change)
        for k, x in u.items():
            t = get(x); t2 = t
            for rx, b in LEAK:
                t2 = rx.sub(b, t2)
            if t2 != t:
                put(x, t2); fixed += 1
    d.save(path)
print(f"second pass: {fixed} fixes, {len(fmiss)} misses"); [print("     MISS", m) for m in fmiss]

bad = len(fmiss)
for f, n, miss, extra in report:
    print(f"{f}: {n} edits {extra}")
    for m in miss:
        print("     MISS", m); bad += 1
print(f"{len(report)} files, {bad} misses")
sys.exit(1 if bad else 0)
