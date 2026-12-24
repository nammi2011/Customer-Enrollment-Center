# -*- coding: utf-8 -*-
"""Build the two ZNSV (New Service case type) tenant documents from the evidence folder:
  1. NNWW_SCv2_New_Services_ZNSV_Test_Evidence_v1.0.docx            - test document with all test screenshots
  2. NNWW_SCv2_New_Services_ZNSV_Configuration_and_Test_Record_v1.0.docx - configuration steps + testing details
Screenshots and captions: Solution Design/Service Cloud/New Service/Tenant Build/evidence (log.txt = file|caption).
Content: znsv_tenant_content.py (same folder as this script).
Usage: python -P tools/build_nnww_znsv_tenant_docs.py   (PYTHONPATH=tools)
"""
import os

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image as DocxImage
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

import nnww_new_services_render as R
import znsv_tenant_content as C

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TB = os.path.join(ROOT, "Solution Design", "Service Cloud", "New Service", "Tenant Build")
EV = os.path.join(TB, "evidence")


def load_log():
    caps, notes = {}, []
    with open(os.path.join(EV, "log.txt"), encoding="utf-8") as f:
        for ln in f:
            ln = ln.rstrip("\n")
            if not ln.strip():
                continue
            k, _, v = ln.partition("|")
            if k == "NOTE":
                notes.append(v)
            else:
                caps[k] = v
    return caps, notes


CAPS, NOTES = load_log()
BY_ID = {}
for fn in CAPS:
    BY_ID[fn.split("_", 1)[0]] = fn


class Doc(R.Doc):
    """Adds the block {"t":"img","id":"T01"} (real screenshot from the evidence folder)."""

    def img(self, b, width):
        fn = BY_ID[b["id"]]
        cap = b.get("caption") or CAPS[fn]
        path = os.path.join(EV, fn)
        natural = DocxImage.from_file(path).px_width / 96.0   # small crops are not blown up
        self.doc.add_picture(path, width=Inches(min(6.3, width - 0.4, max(natural, 3.0))))
        p = self.doc.paragraphs[-1]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_after = Pt(1)
        q = self.doc.add_paragraph()
        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        q.paragraph_format.space_after = Pt(8)
        R.runs(q, f"**Figure {b['id']}** - {cap}", size=8.5, color=R.GREY)

    def orient(self, land):
        """Drop the empty spacer before a section break and shrink the break paragraph,
        so a full page of table does not spill onto a blank page."""
        if land == self.land:
            return False
        body = self.doc.element.body
        last = body[-2] if len(body) > 1 else None
        if last is not None and last.tag == qn("w:p") and not last.xpath(".//w:t") and not last.xpath(".//w:drawing") \
                and not last.xpath("./w:pPr/w:sectPr"):
            body.remove(last)
        changed = super().orient(land)
        brk = [p for p in body.iterchildren(qn("w:p")) if p.xpath("./w:pPr/w:sectPr")]
        if brk:
            pPr = brk[-1].get_or_add_pPr()
            sp = OxmlElement("w:spacing"); sp.set(qn("w:before"), "0"); sp.set(qn("w:after"), "0"); sp.set(qn("w:line"), "20"); sp.set(qn("w:lineRule"), "exact")
            pPr.insert(0, sp)
        return changed

    def box(self, kind, title, lines, width):
        super().box(kind, title, lines, width)
        t = self.doc.tables[-1]
        t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))

    def render(self, out):
        # numbered lists restart in every block: write the numbers as text
        for sec in self.spec["sections"]:
            nb = []
            for b in sec["blocks"]:
                if b.get("t") == "numbered":
                    nb += [{"t": "p", "text": f"{i}. {x}"} for i, x in enumerate(b["items"], 1)]
                else:
                    nb.append(b)
            sec["blocks"] = nb
        # same as the base renderer, plus the img block
        orig = R.Doc.shot
        Doc.shot = lambda s, b, w: s.img(b, w) if b.get("img") else orig(s, b, w)
        try:
            return super().render(out)
        finally:
            Doc.shot = orig


def img(i, caption=None):
    return {"t": "shot", "img": True, "id": i, "caption": caption}


def main(which="config"):
    """which: 'config' (default; the test document v1.0 is final) or 'all'."""
    builds = (C.test_evidence_spec, C.config_record_spec) if which == "all" else (C.config_record_spec,)
    for build in builds:
        spec = build(CAPS, NOTES, img)
        out = os.path.join(TB, spec["file"])
        Doc(spec).render(out)
        missing = [b["id"] for s in spec["sections"] for b in s["blocks"] if b.get("img") and b["id"] not in BY_ID]
        print("OK", spec["file"], "missing:", missing)


if __name__ == "__main__":
    import sys
    main(sys.argv[1] if len(sys.argv) > 1 else "config")
