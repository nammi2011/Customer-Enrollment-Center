# -*- coding: utf-8 -*-
"""New version of the sprint workshop decks with current design references. Only text runs change; layout stays.

- Workshop Materials              -> WS Materials v1.4        (pre-reads: gap designs and Data Migration Design v1.3; timing of the bulk history)
The source folders are only read. The compressed decks are rebuilt by build_uc_scv2_compressed_workshop_decks.py. The new folder name is short: Windows limits a path to 259 characters.
"""
import os, re, glob, shutil
from pptx import Presentation

SC = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design", "Service Cloud")
LATEST = {}
for f in sorted(glob.glob(os.path.join(SC, "Gap Designs FDD-TDD", "Utility_Client_SCv2_*_FDD_TDD_v*.docx"))):
    m = re.search(r"SCv2_([DG]\d+)_FDD_TDD_(v\d\.\d)", f)
    LATEST[m[1]] = max(m[2], LATEST.get(m[1], ""))
assert len(LATEST) == 12, LATEST


def prereads(m):
    ids = m[1].split(" / ") + (["D5"] if m[1] == "D4" else [])  # D4 and D5 share one walkthrough (WS-S11-06)
    return "; ".join(f"{i} FDD / TDD {LATEST[i]}" for i in ids) + " (Gap Designs pack)"


RULES = [
    (re.compile(r"FS ((?:[DG]\d+)(?: / [DG]\d+)*) v0\.1; TDD \1 v1\.0 draft"), prereads),
    (re.compile(r"Data Migration Design v1\.0"), lambda m: "Data Migration Design v1.3"),
    (re.compile(r"Bulk history before go-live requires BPs in SCv2 PRD at T-4 weeks – confirm approach \(early BP load with deltas, or move bulk history to T-0 and size the window\)"),
     lambda m: "Bulk history: staged at T-4 weeks, imported on the cutover weekend (plan). Confirm, or load BPs early with deltas and import at T-4 weeks (C-D1)"),
]


def frames(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from frames(s.shapes)
        elif s.has_text_frame:
            yield s.text_frame
        elif getattr(s, "has_table", False) and s.has_table:
            for r in s.table.rows:
                for c in r.cells:
                    yield c.text_frame


def fix(path):
    prs, n = Presentation(path), []
    for i, s in enumerate(prs.slides, 1):
        for tf in list(frames(s.shapes)) + ([s.notes_slide.notes_text_frame] if s.has_notes_slide else []):
            for p in tf.paragraphs:
                old = "".join(r.text for r in p.runs); new = old
                for rx, fn in RULES:
                    new = rx.sub(fn, new)
                if new != old:
                    if len(p.runs) > 1:
                        hit = [r for r in p.runs if any(rx.search(r.text) for rx, _ in RULES)]
                        for r in hit:
                            for rx, fn in RULES:
                                r.text = rx.sub(fn, r.text)
                        assert "".join(r.text for r in p.runs) == new, (path, i, old)
                    else:
                        p.runs[0].text = new
                    n.append((i, old, new))
    if n:
        prs.save(path)
    return n


for src, dst in (("Workshop Materials", "WS Materials v1.4"),):
    a, b = os.path.join(SC, *src.split("/")), os.path.join(SC, *dst.split("/"))
    assert max(len(os.path.join(b, os.path.relpath(os.path.join(r, f), a))) for r, _, fs in os.walk(a) for f in fs) <= 259, dst
    shutil.copytree(a, b, dirs_exist_ok=True, ignore=shutil.ignore_patterns("~$*"))
    files = [f for f in glob.glob(os.path.join(b, "**", "*.pptx"), recursive=True)]
    decks = changes = 0
    for f in sorted(files):
        n = fix(f)
        decks += bool(n); changes += len(n)
        for i, o, w in n:
            print(f"  {os.path.basename(f)[:42]:42} s{i}: {w[:150]}")
    print(f"{dst}: {len(files)} decks, {decks} changed, {changes} texts")
