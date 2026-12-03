# -*- coding: utf-8 -*-
"""Convert an NNWW Slides project (project/deck.json + project/slides/*.html, as published online) into an editable
PowerPoint deck in the Nammiai look (python-pptx via nnww_ami_deck.Deck).

Handles the building blocks the NNWW deck generators use: eyebrow + title, tables, card rows (h3 + lines), big-number
rows, chip rows, images, free text, dark cover / closing slides and presenter notes.

Usage: python nnww_slides_to_pptx.py <deck folder containing project/> <out.pptx> [blob=path ...]
"""
import os, re, sys, json
from bs4 import BeautifulSoup
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_ami_deck import Deck, DARK, GREEN, ACC, BODY, MUTED, BAND, WHITE, LIGHT

TOP, BOTTOM, X, W = 1.55, 6.85, 0.6, 12.1


def txt(el):
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)).strip() if el is not None else ""


def is_abs(el):
    return "absolute" in (el.get("style") or "")


def fsize(el):
    m = re.search(r"font-size:(\d+)px", el.get("style") or "")
    return int(m.group(1)) if m else 0


def est_lines(text, width_in, pt):
    cpl = max(8, width_in * 72 / (pt * 0.52))  # chars per line
    return max(1, -(-len(text) // int(cpl)))


class Converter:
    def __init__(self, footer, eyebrow, blobs):
        self.D = Deck(footer, eyebrow=eyebrow)
        self.blobs = blobs

    # ---------------------------------------------------------------- blocks
    def table(self, s, y, el, room):
        rows = el.find_all("tr")
        head = [txt(c) for c in rows[0].find_all(["th", "td"])]
        body = [[txt(c) for c in r.find_all(["td", "th"])] for r in rows[1:]]
        ws = [float(re.search(r"width:(\d+)%", c.get("style") or "width:10%").group(1)) for c in rows[0].find_all(["th", "td"])]
        tot = sum(ws)
        colw = [W * w / tot for w in ws]
        for pt in (12, 11, 10, 9, 8):
            rh = [0.18 + 0.19 * max(est_lines(c, cw - 0.12, pt) for c, cw in zip(r, colw)) * pt / 11 for r in [head] + body]
            if sum(rh) <= room:
                break
        self.D.table(s, X, y, W, head, body, ws, size=pt, row_h=0.18 + 0.19 * pt / 11)
        return y + sum(rh) + 0.15

    def cards(self, s, y, el, room):
        kids = [k for k in el.find_all("div", recursive=False)] or [el]
        n = len(kids)
        cols = 3 if n > 4 and n % 3 == 0 else n
        rws = -(-n // cols)
        w = (W - 0.25 * (cols - 1)) / cols
        size = 13 if cols <= 3 else 12
        need = max(0.5 + sum(0.3 * est_lines(txt(p), w - 0.3, size) for p in k.find_all("p")) for k in kids) + 0.2
        h = min(max(need, 1.2), (room - 0.25 * (rws - 1)) / rws)
        for i, k in enumerate(kids):
            r, c = divmod(i, cols)
            self.D.card(s, X + c * (w + 0.25), y + r * (h + 0.25), w, h, txt(k.find("h3")), [txt(p) for p in k.find_all("p")], size)
        return y + rws * h + 0.25 * (rws - 1) + 0.2

    def boxes(self, s, y, el, big):
        kids = el.find_all("div", recursive=False)
        n = len(kids)
        w = (W - 0.2 * (n - 1)) / n
        h = 1.7 if big else 1.0
        for i, k in enumerate(kids):
            ps = [txt(p) for p in k.find_all("p")]
            x = X + i * (w + 0.2)
            b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
            b.adjustments[0] = 0.06
            b.fill.solid(); b.fill.fore_color.rgb = WHITE if big else BAND
            b.line.color.rgb = RGBColor(0xD5, 0xDE, 0xD6) if big else BAND
            if big:
                self.D.text(s, x + 0.15, y + 0.1, w - 0.3, 0.9, [(ps[0], 36 if n <= 4 else 28, True, GREEN)])
                self.D.text(s, x + 0.15, y + 1.0, w - 0.3, 0.65, [(" ".join(ps[1:]), 11, False, MUTED)])
            else:
                self.D.text(s, x + 0.1, y + 0.08, w - 0.2, h - 0.12, [(ps[0], 12 if n <= 5 else 11, True, GREEN)] + [(p, 10, False, MUTED) for p in ps[1:]])
        return y + h + 0.2

    def picture(self, s, y, el, room):
        src = el.get("src", "")
        path = self.blobs.get(src.split("/")[-1]) or self.blobs.get(src)
        if not path or not os.path.exists(path):
            self.D.text(s, X, y, W, 0.5, [(f"[image: {el.get('alt', '')}]", 12, False, MUTED)])
            return y + 0.6
        from PIL import Image
        im = Image.open(path); ar = im.width / im.height
        w, h = W, W / ar
        if h > room:
            h, w = room, room * ar
        s.shapes.add_picture(path, Inches(X + (W - w) / 2), Inches(y), Inches(w), Inches(h))
        return y + h + 0.15

    def para(self, s, y, el):
        t = txt(el)
        size = 16 if fsize(el) >= 28 else 13
        h = 0.32 * est_lines(t, W, size) * size / 13 + 0.1
        self.D.text(s, X, y, W, h, [(t, size, False, BODY if fsize(el) >= 28 else MUTED)])
        return y + h + 0.1

    # ---------------------------------------------------------------- slides
    def dark(self, sec, cover):
        D = self.D
        notes = txt(sec.find("aside"))
        ps = [p for p in sec.find_all("p") if not is_abs(p)]
        if cover:
            D.title_slide(txt(sec.find("h1")), txt(ps[1]) if len(ps) > 1 else "", txt(ps[-1]) if len(ps) > 2 else "", notes=notes or None)
            return
        s = D._base(DARK)
        y = 1.6
        if ps:
            D.text(s, 0.7, y, 12, 0.4, [(txt(ps[0]).upper(), 13, True, RGBColor(0x9F, 0xD3, 0xB0))]); y += 0.5
        h = sec.find(["h1", "h2"])
        if h:
            D.text(s, 0.7, y, 12, 1.4, [(txt(h), 32, True, WHITE)]); y += 1.5
        for p in ps[1:]:
            D.text(s, 0.7, y, 12, 0.9, [(txt(p), 17, False, RGBColor(0xD6, 0xE7, 0xDB))]); y += 0.95
        if notes:
            s.notes_slide.notes_text_frame.text = notes

    def slide(self, html):
        sec = BeautifulSoup(html, "html.parser").section
        style = sec.get("style") or ""
        if "#0F3D2A" in style.split("color")[0] or sec.get("id") == "cover":
            return self.dark(sec, sec.find("h1") is not None)
        kids = [k for k in sec.children if getattr(k, "name", None) and not is_abs(k) and k.name != "aside"]
        h2 = sec.find("h2")
        eyebrow = ""
        if kids and kids[0].name == "p" and h2 is not None and kids.index(h2) == 1:
            eyebrow = txt(kids[0])
        body = kids[kids.index(h2) + 1:] if h2 in kids else kids
        s = self.D.slide(txt(h2), eyebrow or None, txt(sec.find("aside")) or None)
        y = TOP
        for i, el in enumerate(body):
            room = max(0.6, BOTTOM - y - 0.45 * sum(1 for e in body[i + 1:] if e.name == "p"))
            if el.name == "table":
                y = self.table(s, y, el, room)
            elif el.name == "img":
                y = self.picture(s, y, el, room)
            elif el.name == "div":
                if el.find("h3"):
                    y = self.cards(s, y, el, room)
                elif el.find("img"):
                    y = self.picture(s, y, el.find("img"), room)
                else:
                    big = any(fsize(p) >= 80 for p in el.find_all("p"))
                    y = self.boxes(s, y, el, big)
            elif el.name == "p":
                y = self.para(s, y, el)


def convert(deck_dir, out, blobs=None, footer=None, eyebrow="NEWPORT NEWS WATERWORKS · SAP SERVICE CLOUD V2"):
    proj = os.path.join(deck_dir, "project")
    deck = json.load(open(os.path.join(proj, "deck.json"), encoding="utf-8"))
    C = Converter(footer or f"Newport News Waterworks · SAP Service Cloud V2 · {deck['title'].replace('NNWW SCv2 ', '')}", eyebrow, blobs or {})
    for sid in deck["order"]:
        C.slide(open(os.path.join(proj, "slides", f"{sid}.html"), encoding="utf-8").read())
    if C.D.save(out):
        return C.D.n
    return 0


if __name__ == "__main__":
    bl = dict(a.split("=", 1) for a in sys.argv[3:])
    print(sys.argv[2], convert(sys.argv[1], sys.argv[2], bl), "slides")
