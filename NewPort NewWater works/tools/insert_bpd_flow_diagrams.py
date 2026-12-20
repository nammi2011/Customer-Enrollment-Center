# -*- coding: utf-8 -*-
"""Put the process flow of every SAP Signavio model into its BPD (section 'Process Flow Diagram').

The models and the pictures are built from the BPD step tables (nnww_signavio_bpmn.read_bpd), so picture, model and
step table always agree. Each BPD gets a new version with a change-history row; the pictures replace the placeholder
'[Process flow diagram to be inserted …]'. Bands of four steps keep the flow readable on a portrait page.

Usage: python tools/insert_bpd_flow_diagrams.py [--pkg v1.4]
"""
import os, re, sys, json, copy, tempfile, subprocess
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docx
import docx.document
_SAVE = docx.document.Document.save        # the Signavio data module switches on an ID rewrite at every save; BPD text must stay as it is
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
import nnww_signavio_bpmn as B

PKG = sys.argv[sys.argv.index("--pkg") + 1] if "--pkg" in sys.argv else "v1.4"
CHANGE = (f"Process flow diagrams inserted for every process (section 'Process Flow Diagram'). They are the SAP Signavio models of package {PKG}, "
          "built from the step tables of this BPD: lanes are the roles and systems, green boxes are user steps, blue boxes are system steps. No process content was changed.")
A = B.architecture()                                   # read before the new versions exist
docx.document.Document.save = _SAVE
PROC = {(g["bpd"], p["id"]): (g, p) for g in A for a in g["areas"] for p in a["procs"]}
tmp = tempfile.mkdtemp(prefix="bpdflow_")
spec = []
for bpd, (path, _) in B.latest_bpds().items():
    m = re.search(r" v(\d+)\.(\d+)\.docx$", path)
    spec.append(dict(bpd_file=os.path.basename(path), new_version=f"{m.group(1)}.{int(m.group(2)) + 1}", change=CHANGE, ops=[], _bpd=bpd,
                     _dst=path[:m.start()] + f" v{m.group(1)}.{int(m.group(2)) + 1}.docx"))
sp = os.path.join(tmp, "spec.json")
json.dump(spec, open(sp, "w", encoding="utf-8"), ensure_ascii=False)
print(subprocess.run([sys.executable, os.path.join(HERE, "update_bpds_client_processes.py"), "--spec", sp], capture_output=True, text=True, encoding="utf-8").stdout.strip().splitlines()[-1])

pid_rx = re.compile(r"^([A-Z]?\d+(?:\.\d+)+)\s")
total = 0
for e in spec:
    d = docx.Document(e["_dst"])
    ps = d.paragraphs
    h2, n = None, 0
    for i, p in enumerate(ps):
        if p.style.name == "Heading 2":
            h2 = p.text.strip()
        if p.text.strip() != "Process Flow Diagram":
            continue
        m = pid_rx.match(h2 or "")
        g, proc = PROC[(e["_bpd"], m.group(1))]
        files = B.flow_bands_png(proc, os.path.join(tmp, f"{e['_bpd']}_{m.group(1).replace('.', '_')}"))
        text = (f"Process flow of the SAP Signavio model '{proc['id']} {B.short(proc['name'], 70)}' (package {PKG}, folder {e['_bpd']}). "
                "Lanes are the roles and systems. Green boxes are user steps, blue boxes are system steps and grey boxes are steps of the customer or requestor. "
                "The numbers are the step numbers of the table below.")
        q = ps[i + 1]
        if q.text.strip().startswith("[Process flow diagram to be inserted"):
            if "current-state flows" in q.text:
                text += " The current-state flows are in the New Services SOP (June 2025)."
            for r in q.runs[1:]:
                r._r.getparent().remove(r._r)
            (q.runs[0] if q.runs else q.add_run()).text = text
            anchor = q
        else:                                          # an existing figure and its caption stay; the model flow follows
            j = i + 1
            while not ps[j].text.strip().startswith("Figure") and ps[j].style.name == "Normal" and j < i + 4:
                j += 1
            assert ps[j].text.strip().startswith("Figure"), (e["_dst"], h2, ps[j].text[:60])
            base = next(x for x in ps[j + 1:] if x.style.name == "Normal" and x.text.strip() and not x._p.xpath(".//w:drawing"))
            el = copy.deepcopy(base._p)
            ps[j]._p.addnext(el)
            anchor = Paragraph(el, ps[j]._parent)
            for r in anchor.runs[1:]:
                r._r.getparent().remove(r._r)
            anchor.runs[0].text = text
        for f in reversed(files):
            el = copy.deepcopy(anchor._p)
            anchor._p.addnext(el)
            pic = Paragraph(el, anchor._parent)
            for r in pic.runs:
                r._r.getparent().remove(r._r)
            pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pic.paragraph_format.space_after = 0
            pic.paragraph_format.keep_with_next = False      # bands may break across pages
            pic.add_run().add_picture(f, width=Inches(7.0))
        n += 1
    d.save(e["_dst"])
    total += n
    print(os.path.basename(e["_dst"]), "flows", n)
print("total", total)
