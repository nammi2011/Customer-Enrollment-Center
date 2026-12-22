"""Configuration Guide volumes: name the Solution Guide (SG) edition in every volume.

CG-01, CG-02, CG-03, CG-05, CG-06, CG-07, CG-08, CG-09 v1.0 -> v1.1, CG-04 v1.2 -> v1.3, CG-00 v1.3 -> v1.4.
Each volume's 'SAP references' row names the edition its references use; CG-00's table at the
end of 1.0 is completed. Writes tools/cg_volumes_sg_editions_ops.json, copies each source volume to
its new version, applies the ops with tools/update_bpds_client_processes.py and fixes the footers.

Run from the repo root:  python -P tools/cg_volumes_sg_editions_apply.py
"""
import json
import os
import shutil
import subprocess
import sys

import docx
from docx.oxml.ns import qn

V = "Solution Design/Service Cloud/Latest Docs/Configuration Guide Volumes"
DATE_OLD, DATE_NEW = "20 December 2026", "22 December 2026"
OLD_SG = "SG = Solution Guide for SAP Service Cloud Version 2 (Jan 2026);"
TAIL = "the two editions number their chapters differently (see CG-00, end of 1.0);"

# volume id, file stem, title as in the Document row, old version, new version, November 2026 exceptions
VOLS = [
    ("CG-01", "Tenant_Foundation", "Tenant Foundation", "1.0", "1.1",
     "§11.13.2.4.1, §13.1.6.1, §19.1.1–19.1.10 (Agent Desktop and Interaction Log), §34.7 and §56.5.24"),
    ("CG-02", "Customer_Model_and_Master_Data", "Customer Model and Master Data", "1.0", "1.1", ""),
    ("CG-03", "Agent_Desktop_Channels_Notes_and_Knowledge", "Agent Desktop, Channels, Notes and Knowledge", "1.0", "1.1",
     "§46 and §46.1–46.8 (Data Administration and notes)"),
    ("CG-04", "Case_Management", "Case Management", "1.2", "1.3", ""),
    ("CG-05", "Extensibility", "Extensibility", "1.0", "1.1", "§56.5.24"),
    ("CG-06", "Utilities_Add-On", "Utilities Add-On", "1.0", "1.1", ""),
    ("CG-07", "Service_Orders_and_Products", "Service Orders and Products", "1.0", "1.1", ""),
    ("CG-08", "Integration", "Integration", "1.0", "1.1", ""),
    ("CG-09", "AI_and_Analytics", "AI and Analytics", "1.0", "1.1", ""),
]
CURRENT = "Current versions: CG-00 v1.4, CG-04 v1.3, all other volumes v1.1"


def R(u, a, b):
    return {"kind": "replace", "unit_id": u, "old": a, "new": b}


def path(vid, stem, ver):
    return f"{V}/Utility_Client_SCv2_{vid}_{stem}_v{ver}.docx"


def volume_spec(vid, stem, title, old, new, nov):
    if nov:
        sg = ("SG = Solution Guide for SAP Service Cloud Version 2: page and section numbers refer to the January 2026 "
              f"edition (824 pages), except {nov}, which {'refers' if nov.count('§') == 1 else 'refer'} to the November 2026 edition (1,112 pages); {TAIL}")
        used = f"January 2026, with November 2026 for {nov}"
    else:
        sg = ("SG = Solution Guide for SAP Service Cloud Version 2: all page and section numbers in this volume refer to "
              f"the January 2026 edition (824 pages); {TAIL}")
        used = "January 2026 for all references in this volume"
    ch = (f"{DATE_NEW}: the 'SAP references' row names the Solution Guide edition used ({used}). "
          f"No configuration content changed. {CURRENT}")
    return {"path": path(vid, stem, new), "inplace": True, "ops": [
        R("T0R1C1P0", f"{title} v{old}", f"{title} v{new}"),
        R("T0R7C1P0", OLD_SG, sg),
        {"kind": "add_row", "unit_id": "T0R8C0P0", "cells": [f"Change in v{new}", ch]},
    ]}


def cg00_spec():
    ch = (f"{DATE_NEW}: CG-01, CG-02, CG-03, CG-05, CG-06, CG-07, CG-08 and CG-09 issued as v1.1 and CG-04 as v1.3 – "
          "each 'SAP references' row now names the Solution Guide edition its references use (January 2026; November 2026 "
          "exceptions in CG-01, CG-03 and CG-05). The SG table at the end of 1.0 completed: CG-03 §46–46.8 and the chapter "
          f"references of CG-02 to CG-04 added. No configuration content changed. {CURRENT}")
    return {"path": path("CG-00", "Index_Landscape_and_Go-Live", "1.4"), "inplace": True, "ops": [
        R("T0R1C1P0", "Go-Live v1.3", "Go-Live v1.4"),
        R("T0R7C1P0", "– see the table at the end of 1.0; this applies to every volume;",
          "– see the table at the end of 1.0 and the 'SAP references' row of each volume;"),
        {"kind": "add_row", "unit_id": "T0R8C0P0", "cells": ["Change in v1.4", ch]},
        {"kind": "add_row", "unit_id": "T7R6C0P0", "cells": [
            "Chapter references, for example §18 Agent Desktop, §19 and §19.1.x Cases, §20 Service Categories, "
            "§34.1–34.3 Business Flow, §35 Business Alerts, §36 Emails, §39 Output Management, §52 Duplicate Check",
            "January 2026", "CG-02, CG-03, CG-04"]},
        R("T7R10C0P0", "§46.1–46.4 Data Administration (attachment and link types, MIME types)",
          "§46 and §46.1–46.8 Data Administration (attachment and link types, MIME types, notes and note types)"),
    ]}


def fix_footer(p, vid, old, new):
    d = docx.Document(p)
    k = 0
    for s in d.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            for t in hf._element.iter(qn("w:t")):
                for a, b in ((f"{vid} v{old}", f"{vid} v{new}"), (DATE_OLD, DATE_NEW)):
                    if t.text and a in t.text:
                        t.text = t.text.replace(a, b)
                        k += 1
    d.save(p)
    return k


def main():
    specs, jobs = [], []
    for vid, stem, title, old, new, nov in VOLS:
        jobs.append((vid, path(vid, stem, old), path(vid, stem, new), old, new))
        specs.append(volume_spec(vid, stem, title, old, new, nov))
    jobs.append(("CG-00", path("CG-00", "Index_Landscape_and_Go-Live", "1.3"),
                 path("CG-00", "Index_Landscape_and_Go-Live", "1.4"), "1.3", "1.4"))
    specs.append(cg00_spec())
    for _, src, dst, _, _ in jobs:
        if os.path.exists(dst):
            sys.exit(f"exists, not overwritten: {dst}")
    for _, src, dst, _, _ in jobs:
        shutil.copyfile(src, dst)
    spec_path = "tools/cg_volumes_sg_editions_ops.json"
    with open(spec_path, "w", encoding="utf-8") as f:
        json.dump(specs, f, ensure_ascii=False, indent=1)
    subprocess.run([sys.executable, "-P", "tools/update_bpds_client_processes.py", "--spec", spec_path], check=True)
    for vid, _, dst, old, new in jobs:
        print(vid, "footer/header fixes:", fix_footer(dst, vid, old, new))


if __name__ == "__main__":
    main()
