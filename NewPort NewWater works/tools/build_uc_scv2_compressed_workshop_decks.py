# -*- coding: utf-8 -*-
"""One PowerPoint deck per compressed SCv2 workshop (27), built by merging the content slides of the old workshop decks
each new workshop replaces, plus fresh intro, development and close-out slides.

- Old boilerplate (cover, agenda, objectives, decision log, actions, SAFe / refinement / sprint-review slides) is replaced.
- AMI / Sentryx content is removed (slides and table rows); old SC-xxx development IDs are mapped to D1–D9 / G10 / G11
  or removed where the item is now standard.
- Development reviews (DW1–DW3) are generated from the FDD / TDD pack, not from the old SC-xxx walkthroughs.
- Client name aliased to "Utility Client".

Usage: python build_uc_scv2_compressed_workshop_decks.py
"""
import os, sys, re, copy, glob, shutil, datetime
from collections import OrderedDict
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_client_alias as CA
from nnww_ami_common import xlsx

SRC_ROOT = os.path.join(os.path.expanduser("~"), "OneDrive", "Documents", "NewPort NewWater works", "Solution Design", "Service Cloud", "Workshop Materials")
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Workshop Decks v1.1")


def design_doc(g):
    """Latest FDD / TDD of a development in the Gap Designs pack (D1, D2, D9 v1.0; the others v1.1)."""
    return sorted(os.path.splitext(os.path.basename(f))[0] for f in glob.glob(os.path.join(ROOT, "Solution Design", "Service Cloud", "Gap Designs FDD-TDD", f"Utility_Client_SCv2_{g}_FDD_TDD_v*.docx")))[-1]


LOGO = os.path.join(os.path.expanduser("~"), "OneDrive", "Documents", "SAP Standard Material", "Nammiai Templates", "Logo", "logo_banner.png")


def load(fname, stop, last=False):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    argv, sys.argv = sys.argv, sys.argv[:1]
    exec(compile(src[:(src.rindex if last else src.index)(stop)], fname, "exec"), ns)
    sys.argv = argv
    return ns


C = load("build_uc_scv2_workshop_compression.py", "# ------------------------------------------------------------ document")
P = load("build_uc_scv2_gap_fdd_tdd_pack.py", "# =============================================================== writer")
NEW, MAP, OLD, per_new = C["NEW"], C["MAP"], C["OLD"], C["per_new"]
OLDR = {r[0]: r for r in OLD}
G, gap_row, gap_sow, DETAIL = P["G"], P["gap_row"], P["gap_sow"], P["DETAIL"]

# ------------------------------------------------------------ style (same as the original workshop decks)
FONT = "Segoe UI"
DARK, GREEN, ACC, BODY, MUTED, LIGHT, BAND, WHITE = (RGBColor(0x0F, 0x3D, 0x2A), RGBColor(0x0F, 0x51, 0x32), RGBColor(0x17, 0x7A, 0x42), RGBColor(0x1C, 0x1F, 0x1D),
                                                    RGBColor(0x4A, 0x55, 0x50), RGBColor(0xF7, 0xF8, 0xF5), RGBColor(0xED, 0xF2, 0xEC), RGBColor(0xFF, 0xFF, 0xFF))


class Deck:
    def __init__(self, n):
        self.n = n
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)

    def _base(self, bg=LIGHT):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        s.background.fill.solid(); s.background.fill.fore_color.rgb = bg
        return s

    def text(self, s, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP):
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = Inches(0.05)
        for i, p in enumerate(paras):
            if isinstance(p, str):
                p = (p, 14, False, BODY)
            t, size, bold, color = (list(p) + [14, False, BODY])[:4]
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            r = para.add_run(); r.text = t
            r.font.size, r.font.bold, r.font.name = Pt(size), bold, FONT
            r.font.color.rgb = color
            para.space_after = Pt(4)
        return tb

    def slide(self, title, eyebrow=None, notes=None):
        s = self._base()
        if eyebrow:
            self.text(s, 0.6, 0.28, 12, 0.35, [(eyebrow.upper(), 11, True, ACC)])
        tsz = 26 if len(title) <= 56 else (22 if len(title) <= 68 else 19)
        self.text(s, 0.6, 0.55, 12.1, 0.75, [(title, tsz, True, GREEN)])
        ln = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.3), Inches(12.1), Inches(0.03))
        ln.fill.solid(); ln.fill.fore_color.rgb = ACC; ln.line.fill.background()
        self.text(s, 0.6, 7.0, 10.5, 0.3, [(FOOT, 9, False, MUTED)])
        self.text(s, 12.0, 7.0, 0.7, 0.3, [("0", 9, False, MUTED)])
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def table(self, s, x, y, w, headers, rows, widths, size=11, row_h=0.32):
        rows = rows or [["—"] * len(headers)]
        shp = s.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(row_h * (len(rows) + 1)))
        tbl = shp.table
        tot = sum(widths)
        for j, wd in enumerate(widths):
            tbl.columns[j].width = Inches(w * wd / tot)
        for i in range(len(rows) + 1):
            tbl.rows[i].height = Inches(row_h)
            for j in range(len(headers)):
                c = tbl.cell(i, j)
                c.margin_left = c.margin_right = Inches(0.06); c.margin_top = c.margin_bottom = Inches(0.03)
                c.text = headers[j] if i == 0 else ("" if rows[i - 1][j] is None else str(rows[i - 1][j]))
                for p in c.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size, r.font.name = Pt(size), FONT
                        r.font.bold = i == 0
                        r.font.color.rgb = WHITE if i == 0 else BODY
                c.fill.solid()
                c.fill.fore_color.rgb = GREEN if i == 0 else (BAND if i % 2 == 0 else WHITE)
        return shp

    def card(self, s, x, y, w, h, title, lines, size=13):
        box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        box.adjustments[0] = 0.05
        box.fill.solid(); box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = RGBColor(0xD5, 0xDE, 0xD6)
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.08))
        bar.fill.solid(); bar.fill.fore_color.rgb = ACC; bar.line.fill.background()
        self.text(s, x + 0.15, y + 0.15, w - 0.3, h - 0.25, [(title, 15, True, GREEN)] + [(f"• {l}", size, False, BODY) for l in lines])

    def title_slide(self, subtitle, line):
        n = self.n
        s = self._base(DARK)
        plate = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(0.6), Inches(4.3), Inches(1.15))
        plate.fill.solid(); plate.fill.fore_color.rgb = LIGHT; plate.line.fill.background()
        if os.path.exists(LOGO):
            s.shapes.add_picture(LOGO, Inches(0.85), Inches(0.72), height=Inches(0.9))
        self.text(s, 0.7, 2.6, 12, 0.4, [("UTILITY CLIENT · SAP SERVICE CLOUD V2", 13, True, RGBColor(0x9F, 0xD3, 0xB0))])
        self.text(s, 0.7, 3.05, 12, 1.6, [(f"{n[0]}  {n[4]}", 30 if len(n[4]) < 70 else 24, True, WHITE)])
        self.text(s, 0.7, 4.85, 12, 0.5, [(subtitle, 18, False, RGBColor(0xD6, 0xE7, 0xDB))])
        self.text(s, 0.7, 6.4, 12, 0.5, [(line, 13, False, RGBColor(0xBF, 0xD8, 0xC8))])


def chunks(lst, k):
    return [lst[i:i + k] for i in range(0, len(lst), k)] or [[]]


# ------------------------------------------------------------ copying slides from the old decks
SC_TO = {"SC-E01": "D1", "SC-E02": "D1", "SC-I04": "D4", "SC-X01": "D3", "SC-W01": "D9 (optional)", "SC-I01": "D8 (conditional)",
         "SC-I05": "G10", "SC-F01": "G11 (optional)"}
SC_GONE = {"SC-E03", "SC-X02", "SC-X03", "SC-X04", "SC-I03", "SC-I02", "SC-I06", "SC-E05", "SC-E04", "SC-E07", "SC-R01", "SC-C01", "SC-C02", "SC-E06"}
AMI_RX = re.compile(r"\bAMI\b|Sentryx|implausible|valve", re.I)
SKIP_TITLES = re.compile(r"^(Agenda|Objectives and expected outcomes|Decision log|Actions and next steps|How we work in this workshop|FRICE-W for this BPD|"
                         r"Sprint \d+ results|Feedback|Definition of Ready|Stories planned|Acceptance criteria|Business requirement|Solution approach|"
                         r"Open points to decide|Test cases to confirm|Decide before build|Design decisions carried|Production configuration matches)")
SKIP_TYPES = {"Backlog refinement", "PI event", "Design walkthrough"}


def stitle(s):
    for sh in s.shapes:
        if sh.has_text_frame and sh.top is not None and abs(Emu(sh.top).inches - 0.55) < 0.05:
            return sh.text_frame.text.strip()
    return ""


def alltext(el):
    return " ".join(t.text or "" for t in el.iter(qn("a:t")))


def src_deck(oid):
    r = OLDR[oid]
    f = os.path.join(SRC_ROOT, r[8])
    return Presentation(f) if os.path.exists(f) else None


def copy_slide(src, D):
    dst = D.prs.slides.add_slide(D.prs.slide_layouts[6])
    for shp in list(dst.shapes):
        shp._element.getparent().remove(shp._element)
    bg = src._element.cSld.find(qn("p:bg"))
    if bg is not None:
        dst._element.cSld.insert(0, copy.deepcopy(bg))
    tree = dst.shapes._spTree
    for el in src.shapes._spTree:
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        tree.append(copy.deepcopy(el))
    if src.has_notes_slide:
        dst.notes_slide.notes_text_frame.text = src.notes_slide.notes_text_frame.text
    return dst


def clean_slide(s):
    """Remove AMI rows and obsolete development rows; map SC-xxx IDs; returns False if the slide should be dropped."""
    for sh in list(s.shapes):
        if sh.has_table:
            tbl = sh.table._tbl
            for tr in list(tbl.tr_lst)[1:]:
                t = alltext(tr)
                m = re.match(r"\s*Development (SC-\w\d+)", t)
                if AMI_RX.search(t) or (m and m.group(1) in SC_GONE):
                    tbl.remove(tr)
        elif sh.has_text_frame and abs(Emu(sh.top or 0).inches - 0.55) >= 0.05:
            for p in list(sh.text_frame.paragraphs):
                if AMI_RX.search(p.text) and len(sh.text_frame.paragraphs) > 1:
                    p._p.getparent().remove(p._p)
    for t in s._element.iter(qn("a:t")):
        if t.text:
            t.text = fix_text(t.text)
    return True


PHRASES = [("AMI quick view and service status", "Service status (devices and services)"),
           ("Order determination: AMI valve or field order", "Order determination: field order type"),
           ("Event: BPEM, AMI alert, instalment deactivated", "Event: BPEM, instalment deactivated"),
           ("consumption + AMI usage", "consumption history"),
           ("Newport News, Hampton, HRSD", "City and partner jurisdictions")]
ID_LIST = re.compile(r"(?:D\d|G1\d|SC-[A-Z]\d\d)[^,]*(?:,\s*(?:D\d|G1\d|SC-[A-Z]\d\d)[^,]*)+")


def fix_text(x):
    for a, b in PHRASES:
        x = x.replace(a, b)
    x = re.sub(r"Newport News(?! Waterworks)", "the City", x)
    if ID_LIST.fullmatch(x.strip()):  # development lists in table cells: map, de-duplicate, drop items that are now standard
        out = []
        for it in [i.strip() for i in x.split(",")]:
            k = re.match(r"SC-[A-Z]\d\d", it)
            it = SC_TO.get(k.group(0), None) if k else it
            if it and it not in out:
                out.append(it)
        return ", ".join(out) or "Standard / configuration"
    for k, v in SC_TO.items():
        x = x.replace(k, v)
    for k in SC_GONE:
        x = re.sub(r"\s*\(" + k + r"\)", "", x)
        x = re.sub(r"\s*\(" + k + r"( [^)]*)\)", r" (\1)", x).replace("( ", "(")
        x = re.sub(r"\(" + k + r" if needed\)", "", x)
        x = x.replace(k, "standard")
    return x.replace("Utility Client exits", "City-specific mapping").replace("calls Utility Client API", "calls the S/4HANA API")


def collect_decisions(src_slide):
    out = []
    for sh in src_slide.shapes:
        if sh.has_table:
            for r in list(sh.table.rows)[1:]:
                v = r.cells[1].text.strip()
                if v and not AMI_RX.search(v) and not re.search(r"SC-\w\d+", v):
                    out.append(v)
    return out


def merge_sources(D, n, keep=lambda title, typ: True):
    seen, titles, decisions = set(), {}, []
    for oid in per_new[n[0]]:
        typ = OLDR[oid][3]
        pr = src_deck(oid)
        if pr is None:
            print("  missing source deck", oid)
            continue
        for i, s in enumerate(pr.slides):
            t = stitle(s)
            if i == 0 or not t:
                continue
            if t == "Decision log":
                decisions += collect_decisions(s)
                continue
            if typ in SKIP_TYPES and not t.endswith("– SAP standard"):
                continue
            if SKIP_TITLES.match(t) or AMI_RX.search(t) or "Sentryx" in alltext(s._element) or not keep(t, typ):
                continue
            key = alltext(s._element)
            key = re.sub(r"Newport News Waterworks · SAP Service Cloud V2 · .*?(?=\s\d+\s*$|$)", "", key)
            key = re.sub(r"\s\d+\s*$", "", key)
            if key in seen:
                continue
            seen.add(key)
            d = copy_slide(s, D)
            clean_slide(d)
            titles[t] = titles.get(t, 0) + 1
            if titles[t] > 1:
                for sh in d.shapes:
                    if sh.has_text_frame and abs(Emu(sh.top or 0).inches - 0.55) < 0.05 and sh.text_frame.paragraphs[0].runs:
                        sh.text_frame.paragraphs[0].runs[0].text = f"{t} ({titles[t]})"
    return list(dict.fromkeys(decisions))


# ------------------------------------------------------------ fresh slides
def gaps_in(n):
    return [g for g in re.findall(r"[DG]\d+", n[7]) if g in G]


def s_agenda(D, n, extra=()):
    topics = [t.strip() for t in n[6].split(";") if t.strip()]
    total = {"2 h": 120, "3 h": 180, "½ day": 240, "1 day": 390}[n[3]]
    items = [("Welcome, objectives and ways of working", 15)] + [(t[:1].upper() + t[1:], 0) for t in topics] + [(e, 0) for e in extra] + [("Decisions, actions and next steps", 20)]
    free = max(total - 35 - (60 if n[3] == "1 day" else 15 if n[3] == "½ day" else 0), 10 * (len(items) - 2))
    k = max(1, len(items) - 2)
    items = [(t, m if m else max(10, int(round(free / k / 5.0)) * 5)) for t, m in items]
    if n[3] in ("1 day", "½ day"):
        items.insert(len(items) // 2, ("Break" + (" / lunch" if n[3] == "1 day" else ""), 60 if n[3] == "1 day" else 15))
    s = D.slide("Agenda", "Workshop", notes="Keep to time; decisions go to the decision log slide.")
    D.table(s, 0.6, 1.6, 8.2, ["Minutes", "Item"], [[m, t] for t, m in items][:13], [1.2, 8], size=12 if len(items) > 9 else 13, row_h=0.36 if len(items) > 9 else 0.42)
    D.card(s, 9.1, 1.6, 3.6, 4.6, "Who", [n[8], "Integrator: solution architect, functional and integration leads"], size=12)


def s_objectives(D, n, decisions, outputs):
    s = D.slide("Objectives and expected outcomes", "Workshop")
    objs = [t.strip() for t in n[6].split(";") if t.strip()][:6]
    D.card(s, 0.6, 1.6, 3.9, 5.0, "Objectives", objs, size=12)
    D.card(s, 4.7, 1.6, 3.9, 5.0, "Decisions needed", (decisions[:6] or ["See decision log"]), size=11)
    D.card(s, 8.8, 1.6, 3.9, 5.0, "Outputs", outputs + ["Replaces earlier sessions: " + ", ".join(per_new[n[0]])[:160]], size=11)


def s_method(D):
    s = D.slide("How we work in this workshop", "Fit-to-standard")
    for i, (t, d) in enumerate([("1 · Show", "SAP standard demo, process by process"), ("2 · Compare", "Your questionnaire answers against the standard"),
                                ("3 · Decide", "Fit, configuration value or justified delta"), ("4 · Record", "Decision log, open points, configuration values")]):
        D.card(s, 0.6 + i * 3.05, 1.7, 2.85, 2.2, t, [d])
    D.text(s, 0.6, 4.3, 12.1, 1.6, [("Rule of thumb", 14, True, GREEN), ("Standard first. A delta needs a business reason, an owner and a benefit. Only the twelve agreed developments (D1–D9, G10–G12) are built; anything new goes through change control.", 13, False, BODY)])


def s_gaps(D, gs, title="Remaining developments in this area"):
    if not gs:
        return
    if len(gs) > 6:
        for i, ch in enumerate((gs[:6], gs[6:]), 1):
            s_gaps(D, ch, f"{title} ({i}/2)")
        return
    s = D.slide(title, "Developments", notes="Everything else in this area is SAP standard or configuration. Designs: Gap Designs FDD-TDD pack.")
    D.table(s, 0.6, 1.6, 12.1, ["ID", "Development", "Where", "Needed?", "Effort (d)", "Design document"],
            [[g, gap_row(g)[1], gap_row(g)[3], gap_row(g)[4], gap_row(g)[5], design_doc(g)] for g in gs], [0.6, 3.6, 2.2, 1.7, 0.9, 3.1], size=11, row_h=0.45)


def s_decisions(D, topics):
    for i, ch in enumerate(chunks((list(topics) + [""] * max(0, 4 - len(topics)))[:24], 8)):
        s = D.slide("Decision log" + (f" ({i + 1})" if len(topics) > 8 else ""), "Close-out", notes="Record every decision with owner; minutes within 2 working days.")
        D.table(s, 0.6, 1.6, 12.1, ["#", "Decision topic", "City decision", "Owner", "Date"], [[f"D{8 * i + j + 1}", t, "", "", ""] for j, t in enumerate(ch)],
                [0.6, 5.4, 3.6, 1.4, 1.1], size=10.5, row_h=0.5)


def s_actions(D, nxt):
    s = D.slide("Actions and next steps", "Close-out")
    D.table(s, 0.6, 1.6, 12.1, ["#", "Action", "Owner", "Due"], [[f"A{i}", "", "", ""] for i in range(1, 6)], [0.6, 7.6, 2.3, 1.6], size=12, row_h=0.5)
    D.text(s, 0.6, 5.2, 12.1, 1.2, [("Next", 14, True, GREEN), (nxt, 13, False, BODY)])


def cut(t, n):
    """Shorten at a full step ('. ' or '; '), never inside a sentence."""
    if len(t) <= n:
        return t
    k = max(t[:n].rfind(". ") + 1, t[:n].rfind("; "))
    return t[:k] if k > 0 else t[:n].rsplit(" ", 1)[0] + " …"


def s_gap_detail(D, g):
    d, r = G[g], gap_row(g)
    s = D.slide(f"{g} {r[1]} – requirements{'' if len(d["rules"]) > 5 else ' and rules'}", "Functional design", notes=dict(DETAIL[g]["fun"])["Business need"])
    D.text(s, 0.6, 1.45, 12.1, 0.5, [(f"Where: {r[3]}  ·  Needed: {r[4]}  ·  {gap_sow(g)}  ·  Effort {r[5]} person-days", 11, False, MUTED)])
    D.table(s, 0.6, 1.95, 12.1, ["ID", "Requirement", "Priority"], [list(x) for x in d["req"]][:5], [1.0, 9.6, 1.5], size=10, row_h=0.36)
    if len(d["rules"]) > 5:  # long rule lists get their own slide; nothing is cut off
        s = D.slide(f"{g} – business rules", "Functional design")
        D.table(s, 0.6, 1.6, 12.1, ["ID", "Business rule", "Source / owner"], [list(x) for x in d["rules"]], [0.8, 8.8, 2.5], size=10.5, row_h=0.42)
    else:
        D.table(s, 0.6, 4.3, 12.1, ["ID", "Business rule", "Source / owner"], [list(x) for x in d["rules"]], [0.8, 8.8, 2.5], size=10, row_h=0.36)
    s = D.slide(f"{g} – future process and solution", "Functional and technical design", notes=d["arch"])
    D.table(s, 0.6, 1.6, 6.4, ["#", "Actor", "Step", "System"], [[i + 1, a, st, sy] for i, (a, st, sy) in enumerate(d["steps"])][:6], [0.3, 1.0, 3.8, 1.3], size=9.5, row_h=0.5)
    D.table(s, 7.2, 1.6, 5.5, ["Object (proposed)", "Name", "Purpose"], [list(x) for x in d["objects"]], [1.5, 2.0, 2.0], size=9, row_h=0.5 if len(d["objects"]) < 7 else 0.42)
    D.text(s, 0.6, 5.4, 12.1, 1.4, [("Architecture", 12, True, GREEN), (cut(d["arch"], 360), 10.5, False, BODY)])
    s = D.slide(f"{g} – acceptance tests and open points", "Decisions")
    D.table(s, 0.6, 1.6, 12.1, ["ID", "Scenario", "Expected result", "Agreed?"], [[*x, ""] for x in d["accept"]][:6], [0.9, 4.6, 5.0, 1.6], size=10, row_h=0.42)
    D.text(s, 0.6, 4.9, 12.1, 1.8, [("Open points", 13, True, GREEN), (dict(DETAIL[g]["tec"]).get("Effort / open points", "—"), 11, False, BODY),
                                    ("Exceptions: " + cut("; ".join(f"{a} → {b}" for a, b in d["exc"]), 420), 10, False, MUTED)])


def s_signoff(D, title, rows):
    s = D.slide(title, "Decision", notes="Sign-off or conditional sign-off with listed conditions and dates.")
    D.table(s, 0.6, 1.6, 12.1, ["Item", "Approver", "Decision (approve / conditional / reject)", "Signature", "Date"], [[r, "", "", "", ""] for r in rows][:10],
            [3.6, 2.2, 3.2, 1.8, 1.3], size=11, row_h=0.45)


def s_text(D, title, eyebrow, cards):
    s = D.slide(title, eyebrow)
    w = 12.1 / len(cards) - 0.2
    for i, (t, lines) in enumerate(cards):
        D.card(s, 0.6 + i * (w + 0.2), 1.6, w, 5.0, t, lines, size=12)


# ------------------------------------------------------------ build per workshop
SPRINT_W = lambda n: n[2].split(",")[0].split("–")[0].strip()
nexts = {NEW[i][0]: NEW[i + 1] for i in range(len(NEW) - 1)}
for old in glob.glob(os.path.join(OUT, "*", "*.pptx")):  # OneDrive can lock folders: remove files, keep folders
    try:
        os.remove(old)
    except OSError:
        pass
index = []
for n in NEW:
    nid, kind = n[0], re.match(r"[A-Z]+", n[0]).group(0)
    FOOT = f"Utility Client · SAP Service Cloud V2 · {nid} {n[4][:70]}"
    D = Deck(n)
    gs = gaps_in(n)
    D.title_slide(f"{n[1]} phase · {n[5]} · {n[3]}", f"Sprint {n[2]} · replaces {len(per_new[nid])} earlier session(s)")
    outputs = {"K": ["Shared goals and scope", "Named owners", "Questionnaires issued"], "FD": ["Decisions and configuration values", "Open points with owners", "Input to the BPD draft"],
               "DM": ["Agreed load scope and rules", "Mapping / reconciliation sign-off"], "DW": ["FDD / TDD accepted or changes listed", "Go / no-go for optional items"],
               "SO": ["BPD sign-offs", "Solution design accepted – Design gate input"], "PB": ["Stories accepted / rejected", "Backlog changes"],
               "T": ["Scenarios agreed", "Test exit / entry decisions"], "U": ["Testers and scripts ready", "UAT acceptance"], "TT": ["Trainers prepared", "Training materials confirmed"],
               "C": ["Go / no-go decision", "Actions to readiness"]}[kind]
    decisions = []
    if kind == "DW":
        s_agenda(D, n, [f"{g} {gap_row(g)[1]}" for g in gs][:5]); s_objectives(D, n, [f"Accept {g} design" for g in gs], outputs)
        s_gaps(D, gs, "Developments reviewed in this session")
        for g in gs:
            s_gap_detail(D, g)
        if nid == "DW3":
            opt = [g for g in gs if "ptional" in gap_row(g)[4]]
            s = D.slide("Optional items – go / no-go", "Decision", notes="Recommendation: defer optional items until after go-live unless the business case is clear.")
            D.table(s, 0.6, 1.6, 12.1, ["ID", "Item", "Effort (d)", "Recommendation", "City decision"], [[g, gap_row(g)[1], gap_row(g)[5], "Defer to after go-live", ""] for g in opt],
                    [0.7, 5.0, 1.2, 2.6, 2.6], size=12, row_h=0.55)
        s_signoff(D, "Design acceptance", [f"{g} FDD / TDD" for g in gs])
        decisions = [f"{g}: accept design / open points" for g in gs]
    else:
        tmp = Deck(n)  # merged content first, to collect the old decision topics
        keep = (lambda t, typ: not t.endswith("– SAP standard")) if kind == "SO" else (lambda t, typ: True)
        if kind == "U" and nid == "U2":
            keep = lambda t, typ: False
        decisions = merge_sources(tmp, n, keep)
        s_agenda(D, n); s_objectives(D, n, decisions, outputs)
        if kind == "K":
            s_text(D, "Scope of the Service Cloud V2 implementation", "Scope", [
                ("In scope", ["SAP Service Cloud V2 with the Utilities add-on", "Integration with S/4HANA Utilities (SAP-delivered)", "Contact centre, cases, moves, inquiries, self-service APIs", "Twelve agreed developments (D1–D9, G10–G12)"]),
                ("Out of scope", ["AMI / meter-data (MDUS) integration", "Sentryx", "S/4HANA back-office redesign (separate workstream)", "Anything new – via change control"]),
                ("How we deliver", ["Discover: 7 fit-to-standard and design workshops", "Design: 3 development reviews, sign-off day", "Build: sprints with 4 business playbacks", "Test, train, cutover"])])
            for i, ch in enumerate(chunks(NEW, 14)):
                s = D.slide(f"Workshop programme ({i + 1}/2)", "Programme")
                D.table(s, 0.6, 1.6, 12.1, ["ID", "Sprint", "Length", "Workshop", "BPDs"], [[x[0], x[2], x[3], x[4], x[5]] for x in ch], [0.6, 0.9, 0.8, 7.6, 2.2], size=10, row_h=0.34)
        if kind == "FD":
            s_method(D)
        if kind == "PB":
            s_text(D, "What we play back", "Playback", [("Increment", [t.strip() for t in n[6].split(";")]), ("Developments shown", gs or ["Standard and configuration only"]),
                                                       ("How to give feedback", ["Accept or reject each story", "Feedback becomes backlog items", "Scope changes go to change control"])])
        # append merged slides
        for s in list(tmp.prs.slides):
            copy_slide(s, D)
        if kind in ("FD", "PB"):
            s_gaps(D, gs)
        if kind == "SO":
            s_gaps(D, list(G), "Developments in the agreed design")
            s_signoff(D, "Solution design acceptance (Design gate input)", ["Solution design document", "WRICEF inventory (D1–D9, G10–G12)", "Configuration design (CDDs)"])
        if kind == "PB":
            s = D.slide("Stories for acceptance", "Playback")
            D.table(s, 0.6, 1.6, 12.1, ["Story", "BPD", "Description", "Accepted?", "Comment"], [["", "", "", "", ""] for _ in range(8)], [1.2, 1.0, 5.5, 1.4, 3.0], size=11, row_h=0.45)
            s = D.slide("Feedback", "Playback", notes="Feedback becomes backlog items; product owners decide priority.")
            D.table(s, 0.6, 1.6, 12.1, ["#", "Feedback", "From", "Backlog item"], [[i, "", "", ""] for i in range(1, 7)], [0.6, 7.5, 2.0, 2.0], size=12, row_h=0.5)
        if nid == "T2":
            s = D.slide("Test results", "Results")
            D.table(s, 0.6, 1.6, 12.1, ["Measure", "SIT1", "SIT2", "NFR / security"], [["Scenarios passed", "", "", ""], ["Open P1 / P2", "", "", ""], ["Open P3 / P4 with workaround", "", "", ""], ["Exit criteria met", "", "", ""]],
                    [5.0, 2.4, 2.4, 2.3], size=13, row_h=0.55)
        if nid == "U2":
            bp = [f"BPD-0{i}" for i in range(1, 9)]
            s = D.slide("UAT results by BPD", "Acceptance")
            D.table(s, 0.6, 1.6, 12.1, ["BPD", "Tests passed", "Open P1 / P2", "P3 / P4 with workaround", "Conditions"], [[b, "[x] / [y]", "", "", ""] for b in bp], [1.2, 2.0, 2.0, 2.8, 4.1], size=12, row_h=0.45)
            s_signoff(D, "UAT acceptance sign-off", [f"{b} acceptance" for b in bp])
        if kind == "C":
            s = D.slide("Go / no-go criteria", "Decision")
            D.table(s, 0.6, 1.6, 12.1, ["Criterion", "Status", "Comment"], [["UAT signed off (8 BPDs)", "", ""], ["No open P1 / P2", "", ""], ["Mock reconciliation and timings", "", ""],
                                                                        ["Training complete (≥ [95] %)", "", ""], ["Support model and rollback ready", "", ""]], [6, 2, 4.1], size=13, row_h=0.5)
    s_decisions(D, decisions or [f"{g}: confirm" for g in gs])
    nx = nexts.get(nid)
    s_actions(D, f"Next: {nx[0]} {nx[4]} (Sprint {nx[2]})" if nx else "Hypercare per cutover plan")

    # finalise: alias, footers, slide numbers
    k = 0
    for s in D.prs.slides:
        k += 1
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            tx = sh.text_frame.text
            if tx.startswith("Newport News Waterworks · SAP Service Cloud V2") or tx.startswith("Utility Client · SAP Service Cloud V2"):
                sh.text_frame.paragraphs[0].runs[0].text = FOOT
            elif sh.left is not None and abs(Emu(sh.left).inches - 12.0) < 0.05 and abs(Emu(sh.top).inches - 7.0) < 0.05:
                sh.text_frame.paragraphs[0].runs[0].text = str(k)
        for t in s._element.iter(qn("a:t")):
            if t.text:
                t.text = CA._sub(t.text).replace("NEWPORT NEWS WATERWORKS", "UTILITY CLIENT").replace("Newport News, Hampton", "partner cities")
        if s.has_notes_slide:
            nt = s.notes_slide.notes_text_frame
            nt.text = CA._sub(nt.text).replace("Newport News, Hampton", "partner cities")
    folder = os.path.join(OUT, {"Discover": "1 Discover", "Design": "2 Design", "Deliver": "3 Deliver", "Deploy": "4 Deploy"}[n[1]])
    os.makedirs(folder, exist_ok=True)
    fn = f"{nid} {re.sub(r'[\\/:*?\"<>|]', '-', n[4])[:90]}.pptx"
    D.prs.save(os.path.join(folder, fn))
    index.append([nid, n[1], n[2], n[3], n[4], len(D.prs.slides), ", ".join(per_new[nid]), os.path.join(os.path.basename(folder), fn)])
    print(f"{nid:4} {len(D.prs.slides):3} slides  {fn}")

xlsx(os.path.join(OUT, "Utility_Client_SCv2_Compressed_Workshop_Decks_Index.xlsx"),
     [("Decks", ["ID", "Phase", "Sprint", "Length", "Workshop", "Slides", "Merged from", "File"], index)])
print(len(index), "decks,", sum(r[5] for r in index), "slides")
