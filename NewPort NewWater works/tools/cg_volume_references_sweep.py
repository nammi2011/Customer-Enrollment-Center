"""Apply the verified Configuration Guide -> CG volume reference specs (cg_volume_references_specs.json):
new version of each document, edits, version labels, change record, footer. Run from the repo root."""
import json, os, shutil, subprocess, sys, copy, openpyxl, docx
from docx.oxml.ns import qn
ROOT = "Solution Design/Service Cloud"
specs = json.load(open("tools/cg_volume_references_specs.json", encoding="utf-8"))
CHANGE = ("Configuration Guide references point to the split volumes CG-00 to CG-09 (the single Configuration Guide v2.1 "
          "is frozen; CG-00 lists the volumes). Nothing else changed.")
def rel(p): return p[p.index(ROOT):]
patch, made = [], []
for d in specs:
    if d["no_live_refs"]: continue
    src = rel(d["path"]); dst = os.path.join(os.path.dirname(src), d["new_filename"])
    assert not os.path.exists(dst), dst
    shutil.copyfile(src, dst); made.append(dst)
    if d["kind"] == "docx":
        ops = [{"kind": "replace", "unit_id": e["unit"], "old": e["old"], "new": e["new"]}
               for e in d["version_ops"] + d["edits"] if not e["unit"].startswith("S0")]
        cr = d["change_record"]
        if cr.get("anchor", "").startswith("P"):
            ops.append({"kind": "add_par", "unit_id": cr["anchor"], "text": cr["cells"][0], "style_from": cr.get("style_from")})
        elif cr.get("anchor"):
            ops.append({"kind": "add_row", "unit_id": cr["anchor"], "cells": cr["cells"]})
        else:   # no change history in the document: add one line after the version line
            ops.append({"kind": "add_par", "unit_id": cr["fallback_anchor"], "text": cr["fallback_text"], "style_from": cr.get("style_from")})
        patch.append({"path": dst, "inplace": True, "ops": ops})
    else:
        wb = openpyxl.load_workbook(dst)
        for e in d["version_ops"] + d["edits"]:
            sh, c = e["unit"].split("!"); v = wb[sh][c].value
            assert isinstance(v, str) and v.count(e["old"]) == 1, (dst, e["unit"], e["old"])
            wb[sh][c].value = v.replace(e["old"], e["new"])
        cr = d["change_record"]
        if cr.get("cell"):
            sh, c = cr["cell"].split("!"); ssh, sc = cr["style_from"].split("!")
            wb[sh][c].value = cr["value"]; wb[sh][c]._style = copy.copy(wb[ssh][sc]._style)
            if c[1:].isdigit() and wb[ssh].row_dimensions[int(sc[1:])].height:
                wb[sh].row_dimensions[int(c[1:])].height = wb[ssh].row_dimensions[int(sc[1:])].height
        wb.save(dst)
json.dump(patch, open("tools/cg_volume_references_patch_ops.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
r = subprocess.run([sys.executable, "-P", "tools/update_bpds_client_processes.py", "--spec", "tools/cg_volume_references_patch_ops.json"], capture_output=True, text=True)
print(r.stdout[-3000:], r.stderr[-2000:])
# headers / footers
for d in specs:
    if d["no_live_refs"] or d["kind"] != "docx": continue
    dst = os.path.join(os.path.dirname(rel(d["path"])), d["new_filename"])
    subs = [(e["old"], e["new"]) for e in d["version_ops"] + d["edits"] if e["unit"].startswith("S0")]
    if d["footer"]: subs.append((d["footer"]["old"], d["footer"]["new"]))
    if not subs: continue
    doc = docx.Document(dst); n = 0
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            for p in hf._element.iter(qn("w:p")):
                ts = list(p.iter(qn("w:t"))); full = "".join(t.text or "" for t in ts)
                for o, nw in subs:
                    if o in full:
                        hit = [t for t in ts if t.text and o in t.text]
                        if hit: hit[0].text = hit[0].text.replace(o, nw)
                        else: ts[0].text = full.replace(o, nw); [setattr(t, "text", "") for t in ts[1:]]
                        full = "".join(t.text or "" for t in ts); n += 1
    doc.save(dst); print("hf", n, os.path.basename(dst))
print(len(made), "files made")
