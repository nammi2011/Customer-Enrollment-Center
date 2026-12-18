# -*- coding: utf-8 -*-
"""Apply review fixes in place to documents created on the same day (new BPD versions, catalogue v2.2).
Input: JSON list [{file, unit_id, old, new} | {file, kind:'add_par', unit_id, style_from, text}] ; ids as in update_usps_to_dqm_docs.units_docx
(ids of the CURRENT file). Replacements run first, then the paragraph inserts (in reverse order per anchor, so order is kept).
Usage: python tools/apply_review_fixes.py fixes.json [--check]"""
import copy, json, os, sys
import docx
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
ns = {"__file__": os.path.join(HERE, "update_usps_to_dqm_docs.py")}
exec(open(ns["__file__"], encoding="utf-8").read().split("report = []")[0], ns)
units_docx, set_text = ns["units_docx"], ns["set_text"]
ROOT = os.path.dirname(HERE)
CHECK = "--check" in sys.argv
FX = json.load(open(sys.argv[1], encoding="utf-8"))
SEARCH = [os.path.join(ROOT, "Solution Design", "Service Cloud", "BPD Drafts"), os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")]


def path(f):
    if os.path.isabs(f) and os.path.exists(f):
        return f
    for d in SEARCH:
        p = os.path.join(d, os.path.basename(f))
        if os.path.exists(p):
            return p
    raise SystemExit("not found: " + f)


bad = 0
for f in sorted({x["file"] for x in FX}):
    p = path(f)
    d = docx.Document(p)
    u = units_docx(d)
    ok, miss, adds = 0, [], []
    for x in [x for x in FX if x["file"] == f]:
        q = u.get(x["unit_id"])
        if q is None:
            miss.append(f"{x['unit_id']}: unit not found"); continue
        if x.get("kind") == "add_par":
            adds.append((x, q)); continue
        t = q.text
        if x["old"] not in t:
            miss.append(f"{x['unit_id']}: '{x['old'][:70]}' not in '{t[:90]}'"); continue
        set_text(q, t.replace(x["old"], x["new"], 1), q.runs); ok += 1
    for x, q in reversed(adds):
        src = u.get(x.get("style_from")) or q
        n = copy.deepcopy(src._p)
        q._p.addnext(n)
        np_ = Paragraph(n, q._parent)
        set_text(np_, x["text"], np_.runs); ok += 1
    if not CHECK:
        d.save(p)
    bad += len(miss)
    print(f"{os.path.basename(p)}: {ok} applied")
    for m in miss:
        print("    MISS", m)
print("misses", bad)
sys.exit(1 if bad else 0)
