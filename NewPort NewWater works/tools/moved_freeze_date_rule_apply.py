"""Apply moved_freeze_date_rule_specs.json: new version of each migration document with the moved-freeze-date rule. Run from the repo root."""
import json, os, shutil, subprocess, sys, openpyxl, docx
from docx.oxml.ns import qn
ROOT = "Solution Design/Service Cloud"
specs = json.load(open("tools/moved_freeze_date_rule_specs.json", encoding="utf-8"))
patch = []
for d in specs:
    src = d["path"][d["path"].index(ROOT):]; dst = os.path.join(os.path.dirname(src), d["new_filename"])
    assert not os.path.exists(dst), dst
    shutil.copyfile(src, dst)
    if d["kind"] == "docx":
        ops = []
        for o in d["ops"]:
            if o["kind"] == "replace": ops.append({"kind": "replace", "unit_id": o["unit"], "old": o["old"], "new": o["new"]})
            elif o["kind"] == "add_par": ops.append({"kind": "add_par", "unit_id": o["unit"], "text": o["text"], "style_from": o.get("style_from")})
            elif o["kind"] == "add_row": ops.append({"kind": "add_row", "unit_id": o["unit"], "cells": o["cells"]})
        patch.append({"path": dst, "inplace": True, "ops": ops})
    else:
        wb = openpyxl.load_workbook(dst)
        for o in d["ops"]:
            sh, c = o["unit"].split("!")
            if o["kind"] == "set_cell": wb[sh][c].value = o["value"]
            else:
                v = wb[sh][c].value; assert v.count(o["old"]) == 1, o["unit"]; wb[sh][c].value = v.replace(o["old"], o["new"])
        wb.save(dst)
json.dump(patch, open("tools/moved_freeze_date_rule_patch_ops.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
r = subprocess.run([sys.executable, "-P", "tools/update_bpds_client_processes.py", "--spec", "tools/moved_freeze_date_rule_patch_ops.json"], capture_output=True, text=True)
print(r.stdout[-2000:], r.stderr[-2000:])
for d in specs:
    if d["kind"] != "docx" or not d["footer"]: continue
    dst = os.path.join(os.path.dirname(d["path"][d["path"].index(ROOT):]), d["new_filename"])
    doc = docx.Document(dst); n = 0
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            for t in hf._element.iter(qn("w:t")):
                if t.text and d["footer"]["old"] in t.text:
                    t.text = t.text.replace(d["footer"]["old"], d["footer"]["new"]); n += 1
    doc.save(dst); print("hf", n, os.path.basename(dst))
