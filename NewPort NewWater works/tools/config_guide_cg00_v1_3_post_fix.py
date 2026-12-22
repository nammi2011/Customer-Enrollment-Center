"""CG-00 v1.3 follow-up fixes, run after
    python -P tools/update_bpds_client_processes.py --spec tools/config_guide_cg00_v1_3_sg_editions_ops.json

1. Footer: 'CG-00 v1.2 | 20 December 2026' -> 'CG-00 v1.3 | 22 December 2026'.
2. The patch tool merges replaced text into the bold label run; split 'Basis: ' and
   'Solution Guide editions: ' back into a bold label and a plain run.
3. Add an empty paragraph after the new 'SG reference' table so it does not touch the
   release-routine table that follows it.

Usage: python -P tools/config_guide_cg00_v1_3_post_fix.py "<path to CG-00 v1.3 docx>"
"""
import copy
import sys

import docx
from docx.oxml.ns import qn


def main(path):
    d = docx.Document(path)
    for s in d.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                   s.even_page_header, s.even_page_footer):
            for t in hf._element.iter(qn('w:t')):
                for a, b in (("CG-00 v1.2", "CG-00 v1.3"), ("20 December 2026", "22 December 2026")):
                    if t.text and a in t.text:
                        t.text = t.text.replace(a, b)
    for p in d.paragraphs:
        for lab in ("Basis: ", "Solution Guide editions: "):
            if (p.text.startswith(lab) and len(p.runs) >= 2 and p.runs[0].text.startswith(lab)
                    and len(p.runs[0].text) > len(lab)):
                rest = p.runs[0].text[len(lab):] + "".join(r.text for r in p.runs[1:])
                p.runs[0].text = lab
                for r in p.runs[2:]:
                    r._element.getparent().remove(r._element)
                p.runs[1].text = rest
                p.runs[1].bold = None
    tbl = [t for t in d.tables if t.cell(0, 0).text == "SG reference"][0]
    if tbl._element.getnext().tag == qn('w:tbl'):
        src = [p for p in d.paragraphs if p.text.startswith("No impact:")][0]._element
        spacer = copy.deepcopy(src)
        for r in spacer.findall(qn('w:r')):
            spacer.remove(r)
        tbl._element.addnext(spacer)
    d.save(path)


if __name__ == "__main__":
    main(sys.argv[1])
