# -*- coding: utf-8 -*-
"""Build the NNWW New Services pack (Solution Design/Service Cloud/New Service).
Every file in New Service/source/*.json is one deliverable: {"kind": "docx|xlsx|pptx|bpmn", "file": <output name>, ...}.
Usage: python -P tools/build_nnww_new_services_pack.py [name-filter]   (PYTHONPATH=tools)
"""
import glob
import os
import sys

import nnww_new_services_render as R

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NS = os.path.join(ROOT, "Solution Design", "Service Cloud", "New Service")


def main(flt=""):
    for src in sorted(glob.glob(os.path.join(NS, "source", "*.json"))):
        if flt and flt.lower() not in os.path.basename(src).lower():
            continue
        spec = R.load(src)
        kind = spec["kind"]
        if kind == "bpmn":
            out = R.render_bpmn(spec, os.path.join(NS, spec.get("folder", "Signavio")))
            print("OK", os.path.basename(src), "->", len(out), "files")
            continue
        out = os.path.join(NS, spec["file"])
        {"docx": R.render_docx, "xlsx": R.render_xlsx, "pptx": R.render_pptx}[kind](spec, out)
        print("OK", os.path.basename(src), "->", spec["file"])


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "")
