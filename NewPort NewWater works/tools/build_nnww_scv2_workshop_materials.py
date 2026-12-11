# -*- coding: utf-8 -*-
"""NNWW - Workshop material: one editable PowerPoint deck per workshop (all 132 workshops of the Workshop Plan by
Sprint), built on the SAP standard process (SCv2 object, standard capability, standard flow, SAP source reference)
and the NNWW process model, questionnaires, developments, stories and test scenarios.

Output: Solution Design/Service Cloud/Workshop Materials/Sprint NN (weeks)/<ID> <title>.pptx + index workbook.
SAP documents are referenced (title, section, page), not reproduced.

Usage: python build_nnww_scv2_workshop_materials.py
"""
import os, sys, re, shutil, collections
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_process_flows as PF


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


W = load("build_nnww_scv2_workshop_plan.py", "# ------------------------------------------------------------------ Word: workshop plan")
TP = load("build_nnww_scv2_training_plan.py", "# ------------------------------------------------------------------ session scheduling")
DM = load("build_nnww_scv2_data_migration_design.py", "\n# ================================================================== document")
WSH, WS, Q, QTEXT, SAP_OBJ, fit = W["WSH"], W["WS"], W["Q"], W["QTEXT"], W["SAP_OBJ"], W["fit"]
PROC, CONS, ROWS, PLAN, ITEMS, sweeks = W["PROC"], W["CONS"], W["ROWS"], W["PLAN"], W["ITEMS"], W["sweeks"]
WP, SP = W["WP"], W["SP"]
REG, nums = WP["REG"], WP["nums"]
IX = SP["BP"]["IX"]
FSD, TDD, CFS = IX["FSD"], IX["TDD"], IX["CFS"]
AT, E2E = W["AT"], W["E2E"]
BACKLOG = SP["BACKLOG"]
STORIES = {s["id"]: (b, s) for b, v in BACKLOG.items() for s in v["stories"]}
SC = SP["SC"]
OUTROOT = os.environ.get("NNWW_WM_OUT") or os.path.join(SC, "Workshop Materials")  # env: build outside OneDrive, then copy
LOGO = r"C:\Users\jnamm\OneDrive\Documents\SAP Standard Material\Nammiai Templates\Logo\logo_banner.png"
DAYS = W["DAYS"]

FONT = "Segoe UI"
DARK, GREEN, ACC, BODY, MUTED, LIGHT, BAND, WHITE = (RGBColor(0x0F, 0x3D, 0x2A), RGBColor(0x0F, 0x51, 0x32), RGBColor(0x17, 0x7A, 0x42), RGBColor(0x1C, 0x1F, 0x1D),
                                                    RGBColor(0x4A, 0x55, 0x50), RGBColor(0xF7, 0xF8, 0xF5), RGBColor(0xED, 0xF2, 0xEC), RGBColor(0xFF, 0xFF, 0xFF))
LANE_FILL = {"C": RGBColor(0xF1, 0xF2, 0xF1), "A": RGBColor(0xE8, 0xF4, 0xEC), "I": RGBColor(0xFD, 0xF3, 0xE3), "S": RGBColor(0xE6, 0xEE, 0xF7), "P": RGBColor(0xF4, 0xEC, 0xF7)}
LANE_EDGE = {"C": RGBColor(0x6B, 0x71, 0x6D), "A": RGBColor(0x1B, 0x8A, 0x4C), "I": RGBColor(0xC0, 0x7A, 0x12), "S": RGBColor(0x2F, 0x5F, 0x8F), "P": RGBColor(0x8E, 0x44, 0xAD)}


# ================================================================== pptx helpers
class Deck:
    def __init__(self, ws):
        self.ws = ws
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)
        self.n = 0

    def _base(self, bg=LIGHT):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        s.background.fill.solid(); s.background.fill.fore_color.rgb = bg
        self.n += 1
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

    def slide(self, title, eyebrow=None, notes=None, bg=LIGHT):
        s = self._base(bg)
        if eyebrow:
            self.text(s, 0.6, 0.28, 12, 0.35, [(eyebrow.upper(), 11, True, ACC)])
        tsz = 26 if len(title) <= 56 else (22 if len(title) <= 68 else 19)
        self.text(s, 0.6, 0.55, 12.1, 0.75, [(title, tsz, True, GREEN)])
        ln = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.3), Inches(12.1), Inches(0.03))
        ln.fill.solid(); ln.fill.fore_color.rgb = ACC; ln.line.fill.background()
        self.text(s, 0.6, 7.0, 10.5, 0.3, [(f"Newport News Waterworks · SAP Service Cloud V2 · {self.ws['id']} {self.ws['title'][:70]}", 9, False, MUTED)])
        self.text(s, 12.0, 7.0, 0.7, 0.3, [(str(self.n), 9, False, MUTED)])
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
                val = headers[j] if i == 0 else ("" if rows[i - 1][j] is None else str(rows[i - 1][j]))
                c.text = val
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

    def flow(self, s, ref, x, y, w, h):
        steps = PF.FLOWS[ref]
        lanes = [l for l in "CAISP" if any(st[0] == l for st in steps)]
        lh = h / len(lanes)
        lw = 1.55
        for i, l in enumerate(lanes):
            r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + i * lh), Inches(w), Inches(lh))
            r.fill.solid(); r.fill.fore_color.rgb = LANE_FILL[l] if i % 2 == 0 else WHITE
            r.line.color.rgb = RGBColor(0xD5, 0xDE, 0xD6)
            lab = PF.LANES[l] if l != "P" else ("Partner (" + ("Sentryx" if ref.startswith("5") else "Clevest" if ref in ("8.1", "8.2", "8.3") else "SEW / IVR" if ref.startswith("9") or ref == "7.2" else "partner") + ")")
            self.text(s, x + 0.05, y + i * lh, lw - 0.1, lh, [(lab, 10, True, LANE_EDGE[l])], anchor=MSO_ANCHOR.MIDDLE)
        n = len(steps)
        cw = (w - lw) / n
        bw, bh = cw - 0.18, min(lh - 0.14, 0.95)
        boxes = []
        for k, (l, t) in enumerate(steps):
            li = lanes.index(l)
            bx = x + lw + k * cw + 0.09
            by = y + li * lh + (lh - bh) / 2
            b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by), Inches(bw), Inches(bh))
            b.adjustments[0] = 0.12
            b.fill.solid(); b.fill.fore_color.rgb = WHITE
            b.line.color.rgb = LANE_EDGE[l]; b.line.width = Pt(1.5)
            tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = Inches(0.04)
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.add_run(); r.text = f"{k + 1}. {t}"
            r.font.size, r.font.name, r.font.color.rgb = Pt(9.5), FONT, BODY
            boxes.append((bx, by, bw, bh))
        for (x1, y1, w1, h1), (x2, y2, w2, h2) in zip(boxes, boxes[1:]):
            c = s.shapes.add_connector(MSO_CONNECTOR.ELBOW, Inches(x1 + w1), Inches(y1 + h1 / 2), Inches(x2), Inches(y2 + h2 / 2))
            c.line.color.rgb = MUTED; c.line.width = Pt(1.25)
            ln = c.line._get_or_add_ln()
            te = ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"})
            ln.append(te)

    def title_slide(self, subtitle, line):
        s = self._base(DARK)
        plate = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(0.6), Inches(4.3), Inches(1.15))
        plate.fill.solid(); plate.fill.fore_color.rgb = LIGHT; plate.line.fill.background()
        if os.path.exists(LOGO):
            s.shapes.add_picture(LOGO, Inches(0.85), Inches(0.72), height=Inches(0.9))
        self.text(s, 0.7, 2.6, 12, 0.4, [("NEWPORT NEWS WATERWORKS · SAP SERVICE CLOUD V2", 13, True, RGBColor(0x9F, 0xD3, 0xB0))])
        self.text(s, 0.7, 3.05, 12, 1.6, [(f"{self.ws['id']}  {self.ws['title']}", 34, True, WHITE)])
        self.text(s, 0.7, 4.75, 12, 0.5, [(subtitle, 18, False, RGBColor(0xD6, 0xE7, 0xDB))])
        self.text(s, 0.7, 6.4, 12, 0.5, [(line, 13, False, RGBColor(0xBF, 0xD8, 0xC8))])
        s.notes_slide.notes_text_frame.text = f"{self.ws['cat']} workshop. Objectives: " + "; ".join(self.ws["objectives"])

    def save(self, path):
        self.prs.save(path)


def chunks(lst, n):
    return [lst[i:i + n] for i in range(0, len(lst), n)] or [[]]


def when_txt(ws):
    return f"Sprint {ws['sprint']} · W{ws['week']} {DAYS[ws['day']]} {ws['start']} · {ws['dur']}"


def legacy(ref):
    ns_ = nums(PROC[ref][5])
    return "; ".join(f"#{k} {REG[k][3]}" for k in sorted(ns_)[:4]) + (" …" if len(ns_) > 4 else "") if ns_ else (PROC[ref][5] if PROC[ref][5] not in ("—", "") else "—")


def pname(ref, n=46):
    t = PROC[ref][1].split(" (")[0]
    return t if len(t) <= n else t[:n - 1] + "…"


def devs_of(ref):
    return [t.strip() for t in PROC[ref][4].split(",") if t.strip().startswith("SC-")]


# v1.3: content per the latest BPD details – Configuration Guide v1.4 decisions, case types, master development list D1–D9 / G10–G12
AL = WP["A"]
DEC_WS, BUILD_WS = WP["DEC_WS"], WP["BUILD_WS"]
AMI_RX = re.compile(r"\bAMI\b|Sentryx|valve", re.I)


def masters_of(ref):
    """Master-list builds behind the process's legacy development references (removed / no-development items dropped)."""
    out = []
    for d in devs_of(ref):
        for m in re.findall(r"\b[DG]\d{1,2}\b", AL.dg_for(d)):
            if AL.is_master(m) and m not in out:
                out.append(m)
    return out


def s_bpd_decisions(D, b, i=None, title="Proposed decisions to confirm"):
    dw = DEC_WS.get(b, {})
    rows = [[t, AL.relabel(d), s_, ""] for t, d, s_ in AL.BPD_DECISIONS.get(b, []) if i is None or dw.get(t, 1) == i]
    for k, ch in enumerate(chunks(rows, 6)):
        if not ch:
            return
        s = D.slide(title + (f" ({k + 1}/{len(chunks(rows, 6))})" if len(rows) > 6 else ""), "Configuration Guide v1.4",
                    notes="These are the proposed decisions from the Configuration Guide v1.4 for this BPD. Confirm each, or record what should change and why.")
        D.table(s, 0.6, 1.6, 12.1, ["Topic", "Proposed decision", "Reference", "NNWW confirms / changes"], ch, [1.9, 6.0, 1.9, 2.3], size=10.5, row_h=0.7)


def s_case_types(D, b):
    rows = [[k, v[0], v[2], v[3], v[4]] for k, v in AL.CASE_TYPES.items() if v[7] == b]
    if not rows:
        return
    s = D.slide(f"Case types for {b}", "Configuration Guide v1.4",
                notes="Case types, service levels and routing as proposed in the Configuration Guide v1.4. Confirm names, service level and the receiving unit.")
    D.table(s, 0.6, 1.6, 12.1, ["Case type", "Name", "Service level", "Routing", "Service unit"], rows, [1.2, 3.0, 2.6, 3.0, 2.3], size=11, row_h=0.45)


def s_master_builds(D, b, i=None, title=None):
    ds = [d for d in AL.DEVS if AL.OWNER[d] == b and (i is None or BUILD_WS[d] == i)]
    if not ds:
        return
    s = D.slide(title or f"Developments for {b} (master list)", "Development Register v1.0",
                notes="Builds on the master development list. Each needs a confirmed business rule set; if a build is not agreed under the SOW, the no-development fallback applies.")
    D.table(s, 0.6, 1.6, 12.1, ["ID", "Development", "Built in", "Need", "Person-days", "Replaces (CRM)"],
            [[d, AL.DEVS[d][0], AL.DEVS[d][1][:60], AL.DEVS[d][2], AL.DEVS[d][3], AL.DEVS[d][6]] for d in ds],
            [0.6, 3.0, 2.6, 2.0, 1.1, 2.8], size=10, row_h=0.6)


# ------------------------------------------------------------------ common slides
def s_agenda(D):
    s = D.slide("Agenda", "Workshop", notes="Keep to time; decisions go to the decision log slide.")
    D.table(s, 0.6, 1.6, 8.2, ["Minutes", "Item"], [[m, t] for m, t in D.ws["agenda"]], [1.2, 8], size=13, row_h=0.42)
    D.card(s, 9.1, 1.6, 3.6, 4.6, "Who", [D.ws["nnww"], "Integrator: " + D.ws["integ"]], size=12)


def s_objectives(D):
    s = D.slide("Objectives and expected outcomes", "Workshop")
    ws = D.ws
    D.card(s, 0.6, 1.6, 3.9, 5.0, "Objectives", ws["objectives"])
    D.card(s, 4.7, 1.6, 3.9, 5.0, "Decisions needed", ws["decisions"][:6] or ["—"], size=12)
    D.card(s, 8.8, 1.6, 3.9, 5.0, "Outputs", ws["outputs"] + (["Pre-reads: " + "; ".join(ws["inputs"])] if ws["inputs"] else []), size=12)


def s_questionnaire(D):
    qs = D.ws["questions"]
    for i, ch in enumerate(chunks(qs, 6)):
        if not ch:
            return
        s = D.slide("Questionnaire answers – recap" + (f" ({i + 1}/{len(chunks(qs, 6))})" if len(qs) > 6 else ""), "Your input",
                    notes="Replay the answers received; fill the NNWW answer column live where answers are missing.")
        D.table(s, 0.6, 1.6, 12.1, ["Q", "Question", "NNWW answer"], [[q, QTEXT.get(q, q), ""] for q in ch], [0.9, 6.5, 4.7], size=11, row_h=0.72)


def s_decisions(D, extra=()):
    s = D.slide("Decision log", "Close-out", notes="Record every decision with owner; minutes within 2 working days.")
    rows = [[f"D{i + 1}", d, "", "", ""] for i, d in enumerate(list(extra)[:8])] + [[f"D{len(extra) + i + 1}", "", "", "", ""] for i in range(max(0, 4 - len(extra)))]
    D.table(s, 0.6, 1.6, 12.1, ["#", "Decision topic", "NNWW decision", "Owner", "Date"], rows, [0.6, 5.4, 3.6, 1.4, 1.1], size=11, row_h=0.5)


def s_actions(D, next_txt):
    s = D.slide("Actions and next steps", "Close-out")
    D.table(s, 0.6, 1.6, 12.1, ["#", "Action", "Owner", "Due"], [[f"A{i}", "", "", ""] for i in range(1, 6)], [0.6, 7.6, 2.3, 1.6], size=12, row_h=0.5)
    D.text(s, 0.6, 5.2, 12.1, 1.2, [("Next", 14, True, GREEN), (next_txt, 13, False, BODY)])


def s_process_standard(D, ref):
    p = PROC[ref]
    s = D.slide(f"{ref} {pname(ref)} – SAP standard", "SAP Service Cloud V2 standard",
                notes=f"Process: {p[1]}. Show the SAP standard first. Standard capability: {p[3]}. Demo in the SCv2 test tenant following the numbered steps.")
    D.flow(s, ref, 0.6, 1.55, 12.1, 3.3)
    D.text(s, 0.6, 4.98, 2.6, 1.4, [("In SAP Service Cloud V2", 12, True, GREEN), (SAP_OBJ.get(ref, "—"), 10.5, False, BODY)])
    D.text(s, 3.3, 4.98, 5.0, 1.4, [("Standard capability", 12, True, GREEN), (p[3][:300] + ("…" if len(p[3]) > 300 else ""), 10, False, BODY)])
    D.text(s, 8.4, 4.98, 1.9, 1.4, [("Fit", 12, True, GREEN), (fit(p), 10.5, False, BODY)])
    D.text(s, 10.4, 4.98, 2.3, 1.4, [("Replaces (CRM / ECC)", 12, True, GREEN), (legacy(ref)[:170], 9.5, False, BODY)])
    D.text(s, 0.6, 6.45, 12.1, 0.5, [("SAP reference: " + " · ".join(PF.sapref(ref)), 8.5, False, MUTED)])


def s_process_fit(D, ref):
    p = PROC[ref]
    dv = devs_of(ref)
    rows = [["Standard fit", fit(p), "", ""]]
    for m in masters_of(ref):
        rows.append([f"Development {m}", AL.DEVS[m][0], "", "Confirm need / scope"])
    for d in dv:
        for o in [o for o in ROWS[d]["opens"] if not AMI_RX.search(o)][:2]:
            rows.append(["Decision", o[:110], "", ""])
    rows += [["Configuration value", "", "", ""], ["Configuration value", "", "", ""]]
    s = D.slide(f"{ref} {pname(ref)} – fit, deltas and decisions", "Fit-to-standard",
                notes="Walk the rows: confirm the standard, challenge each delta ('why not standard?'), capture values for the CDD.")
    D.table(s, 0.6, 1.6, 12.1, ["Topic", "SAP standard / proposal", "NNWW input", "Decision"], rows[:10], [2.0, 5.0, 2.8, 2.3], size=11, row_h=0.46)


def s_demo(D, refs):
    steps = []
    for r in refs:
        for l, t in PF.FLOWS[r]:
            if l in ("A", "S"):
                steps.append([r, PF.LANES[l], t])
    for i, ch in enumerate(chunks(steps, 11)):
        if not ch:
            return
        s = D.slide("Demo script" + (f" ({i + 1}/{len(chunks(steps, 11))})" if len(steps) > 11 else ""), "Show-and-tell",
                    notes="Demo in the SCv2 test tenant with the prepared NNWW sample customer / premise. Pause after each process for questions.")
        D.table(s, 0.6, 1.6, 12.1, ["Process", "Where", "Show"], ch, [1.0, 2.0, 9.1], size=11, row_h=0.4)


def s_method(D):
    s = D.slide("How we work in this workshop", "Fit-to-standard")
    for i, (t, d) in enumerate([("1 · Show", "SAP standard demo, process by process"), ("2 · Compare", "Your questionnaire answers against the standard"),
                                ("3 · Decide", "Fit, configuration value or justified delta"), ("4 · Record", "Decision log, open points, CDD values")]):
        D.card(D.prs.slides[-1], 0.6 + i * 3.05, 1.7, 2.85, 2.2, t, [d])
    D.text(s, 0.6, 4.3, 12.1, 1.6, [("Rule of thumb", 14, True, GREEN), ("Standard first. A delta needs a business reason, an owner and an estimated benefit – it becomes a development only if the playback confirms it.", 13, False, BODY)])


def s_bpd_context(D, b, refs):
    allrefs = [r.strip() for w in WS[b] for r in w[2].split(",") if r.strip() in PROC]
    allrefs = list(dict.fromkeys(allrefs))
    rows = [[r, PROC[r][1], fit(PROC[r]), "◆ this workshop" if r in refs else ""] for r in allrefs]
    s = D.slide(f"{b} {CONS[b][1]} – where this workshop fits", "Context", notes=f"Approver: {CONS[b][3]}. Rationale of the BPD: {CONS[b][6]}")
    D.table(s, 0.6, 1.6, 12.1, ["Process", "Name", "Fit (SAP standard)", ""], rows[:12], [0.9, 5.2, 4.2, 1.8], size=11, row_h=0.36)


# ------------------------------------------------------------------ deck builders by type
def build_fts(D):
    ws = D.ws
    b = ws["bpds"][0]
    refs = ws.get("refs") or []
    D.title_slide(f"{b} {CONS[b][1]} · {ws['cat']} workshop {ws.get('ws_no', '')}", when_txt(ws))
    s_agenda(D); s_objectives(D); s_bpd_context(D, b, refs); s_method(D); s_questionnaire(D)
    i = ws.get("ws_no")
    if i == 1:
        s_case_types(D, b)
    s_bpd_decisions(D, b, i)
    s_master_builds(D, b, i, title="Developments to confirm in this workshop")
    for r in refs:
        s_process_standard(D, r); s_process_fit(D, r)
    if refs:
        s_demo(D, refs)
    s_decisions(D, ws["decisions"])
    nxt = [w for w in WSH if b in w["bpds"] and w["di"] > ws["di"] and w["cat"] in ("Fit-to-standard", "Design", "Playback")]
    s_actions(D, f"Next {b} workshop: {nxt[0]['id']} {nxt[0]['title']} ({when_txt(nxt[0])})" if nxt else "BPD draft update and playback")


def build_playback(D):
    ws = D.ws
    if len(ws["bpds"]) != 1:
        return build_generic(D)
    b = ws["bpds"][0]
    D.title_slide(f"{b} {CONS[b][1]} · playback and sign-off", when_txt(ws))
    s_agenda(D); s_objectives(D)
    refs = list(dict.fromkeys(r.strip() for w in WS[b] for r in w[2].split(",") if r.strip() in PROC))
    for i, ch in enumerate(chunks(refs, 10)):
        s = D.slide(f"{b} scope and fit" + (f" ({i + 1}/{len(chunks(refs, 10))})" if len(refs) > 10 else ""), "Playback")
        D.table(s, 0.6, 1.6, 12.1, ["Process", "Name", "Fit", "Developments"], [[r, PROC[r][1], fit(PROC[r]), ", ".join(masters_of(r)) or "—"] for r in ch], [0.9, 5.0, 3.8, 2.4], size=11, row_h=0.4)
    for r in refs[:4]:
        s_process_standard(D, r)
    s_case_types(D, b)
    s_bpd_decisions(D, b, None, title=f"{b} decisions for sign-off")
    s_master_builds(D, b, None, title=f"{b} developments (master list) – confirm or drop")
    decs = [x for w in WSH if b in w["bpds"] and w["cat"] in ("Fit-to-standard", "Design") for x in w["decisions"]]
    s_decisions(D, list(dict.fromkeys(decs)))
    s = D.slide(f"{b} sign-off", "Decision", notes="Sign-off or conditional sign-off with listed conditions and dates.")
    D.table(s, 0.6, 1.6, 12.1, ["Role", "Name", "Decision (approve / conditional / reject)", "Signature", "Date"],
            [["Approver – " + CONS[b][3], "", "", "", ""]] + ([["Co-approver – " + CONS[b][4], "", "", "", ""]] if CONS[b][4] != "—" else []) + [["Nammiai solution architect", "", "", "", ""]],
            [3.2, 2.2, 3.2, 2.0, 1.5], size=12, row_h=0.6)
    D.text(s, 0.6, 4.2, 12.1, 1.5, [("Conditions (if conditional)", 14, True, GREEN), ("1. ", 13, False, BODY), ("2. ", 13, False, BODY)])


def build_walkthrough(D):
    ws = D.ws
    d = ws["dev"]
    f = dict(FSD.get(d, {}))
    t = TDD.get(d)
    ms = [m for m in re.findall(r"\b[DG]\d{1,2}\b", AL.dg_for(d)) if AL.is_master(m)]
    removed = AL.dg_for(d).startswith("Removed")
    # v1.3: requirement from the master list; AMI / Sentryx items are outside the SvC scope
    if ms:
        f["req"] = " ".join(f"{m}: {AL.PURPOSE[m][0].upper() + AL.PURPOSE[m][1:]}." for m in ms)
    elif removed:
        f["req"] = "Removed from the SvC scope: AMI / MDM integration runs in S/4HANA and Sentryx (Development Register v1.0). This walkthrough only confirms the removal."
    elif AMI_RX.search(f.get("req", "")):
        f["req"] = AL.relabel(AL.dg_for(d))
    f["tests"] = [] if removed else [x for x in f.get("tests", []) if not AMI_RX.search(" ".join(map(str, x)))]
    if removed or (t and AMI_RX.search(t["pattern"])):
        t = None
    D.title_slide(f"Development design walkthrough · {ROWS[d]['type']} · {ROWS[d]['cx']} complexity", when_txt(ws))
    s_agenda(D); s_objectives(D)
    s = D.slide("Business requirement", "Functional specification")
    D.text(s, 0.6, 1.6, 7.4, 4.8, [("Requirement", 14, True, GREEN), (f.get("req", "—"), 13, False, BODY), ("Owning BPD", 14, True, GREEN), (ROWS[d]["bpd"] + " – " + CONS[ROWS[d]["bpd"]][1], 13, False, BODY),
                                   ("Legacy objects replaced", 14, True, GREEN), (str(ROWS[d]["legacy"]), 12, False, BODY)])
    D.card(s, 8.3, 1.6, 4.4, 4.6, "Master list (Development Register v1.0)", ([] if ms else [AL.relabel(AL.dg_for(d))]) + [f"{m} – {AL.DEVS[m][0]} ({AL.DEVS[m][2]}, {AL.DEVS[m][3]} person-days)" for m in ms] + [ROWS[d]["tech"]], size=11)
    refs = [r for r in PROC if d in devs_of(r)]
    for r in refs[:3]:
        s_process_standard(D, r)
    if t:
        s = D.slide("Solution approach", "Technical design", notes="Explain in business terms; details are in the TDD.")
        D.text(s, 0.6, 1.6, 12.1, 1.3, [(t["pattern"], 13, False, BODY)])
        D.table(s, 0.6, 3.0, 12.1, ["ID", "Design decision", "Rationale"], [list(x) for x in t["decisions"]][:6], [0.6, 6.0, 5.5], size=11, row_h=0.5)
    s = D.slide("Open points to decide", "Decisions")
    D.table(s, 0.6, 1.6, 12.1, ["#", "Open point", "NNWW decision", "Owner", "By"], [[f"O{i + 1}", o.replace("Please provide the NNWW decision or input: ", ""), "", "", ""] for i, o in enumerate(W["dev_questions"](d))], [0.6, 6.2, 3.0, 1.3, 1.0], size=11, row_h=0.5)
    tests = f.get("tests", [])
    s = D.slide("Test cases to confirm", "Testing", notes="Confirm scenarios and test data; functional owner executes these in FUT.")
    D.table(s, 0.6, 1.6, 12.1, ["#", "Scenario", "Expected result", "Type"], [[i + 1, x[0], x[3], x[4]] for i, x in enumerate(tests[:10])], [0.5, 4.3, 5.9, 1.4], size=10.5, row_h=0.42)
    s_actions(D, f"Build {d} in Sprints {5 + PLAN[d][0]}–{5 + PLAN[d][1]}; demo in the sprint review")


def story_rows(sprint):
    return [r for r in ITEMS if r["sprint"] == sprint and r["kind"] == "User story"]


def build_refinement(D):
    ws = D.ws
    k = int(re.search(r"Sprint (\d+)", ws["title"]).group(1))
    sts = story_rows(k)
    D.title_slide(f"Backlog refinement for Sprint {k} · {len(sts)} user stories", when_txt(ws))
    s_agenda(D)
    s = D.slide(f"Stories planned for Sprint {k}", "Backlog")
    D.table(s, 0.6, 1.6, 12.1, ["Story", "BPD", "Process", "Story", "Pts"], [[r["id"], r["bpd"], r["ref"], r["text"][:95], r["pts"]] for r in sts][:11], [1.2, 0.9, 0.8, 8.4, 0.6], size=10.5, row_h=0.42)
    for i, ch in enumerate(chunks(sts, 3)):
        if not ch:
            break
        s = D.slide(f"Acceptance criteria ({i + 1}/{len(chunks(sts, 3))})", "Refinement", notes="Confirm Given / When / Then with key users; add test data.")
        rows = []
        for r in ch:
            _, st = STORIES[r["id"]]
            for g, w_, t in st["ac"]:
                rows.append([r["id"], f"Given {g}", f"When {w_}", f"Then {t}"])
        D.table(s, 0.6, 1.6, 12.1, ["Story", "Given", "When", "Then"], rows[:9], [1.2, 3.6, 3.2, 4.1], size=10, row_h=0.5)
    for r in sts[:2]:
        s_process_standard(D, r["ref"])
    s = D.slide("Definition of Ready", "Refinement")
    D.table(s, 0.6, 1.6, 12.1, ["Check", "Ready?"], [["Acceptance criteria agreed (Given / When / Then)", ""], ["BPD signed off; decisions available", ""], ["Enablers done or stubbed", ""],
                                                   ["Test data identified", ""], ["Estimated by the team", ""]], [9.5, 2.6], size=13, row_h=0.5)
    s_actions(D, f"Sprint {k} planning on day 1 of W{2 * k}")


def build_review(D):
    ws = D.ws
    k = ws["sprint"]
    sts = story_rows(k)
    en = sorted({r["ref"] for r in ITEMS if r["sprint"] == k and r["kind"] == "Enabler story" and r["slice"].split("/")[0] == r["slice"].split("/")[1]})
    D.title_slide(f"Sprint {k} review · {len(sts)} stories · {len(en)} developments completed", when_txt(ws))
    s_agenda(D)
    s = D.slide(f"Sprint {k} results", "Sprint review")
    D.table(s, 0.6, 1.6, 12.1, ["Item", "BPD", "Description", "Accepted?"], [[r["id"], r["bpd"], f"{r['ref']} {PROC[r['ref']][1]}", ""] for r in sts][:8] +
            [[d, ROWS[d]["bpd"], ROWS[d]["title"], ""] for d in en], [1.3, 1.0, 7.8, 2.0], size=11, row_h=0.4)
    for r in sts[:3]:
        s_process_standard(D, r["ref"])
    s = D.slide("Feedback", "Sprint review", notes="Feedback becomes backlog items; Product Management decides priority.")
    D.table(s, 0.6, 1.6, 12.1, ["#", "Feedback", "From", "Backlog item"], [[i, "", "", ""] for i in range(1, 7)], [0.6, 7.5, 2.0, 2.0], size=12, row_h=0.5)


def build_migration(D):
    ws = D.ws
    D.title_slide("Data migration workshop", when_txt(ws))
    s_agenda(D); s_objectives(D)
    if "mapping" in ws["title"].lower():
        s = D.slide("Interaction history mapping (CRM → SCv2)", "Mapping")
        D.table(s, 0.6, 1.6, 12.1, ["CRM source", "SCv2 target", "Rule", "Required"], [list(m) for m in DM["IR_MAP"]], [2.6, 3.4, 4.8, 1.3], size=10.5, row_h=0.4)
    s = D.slide("Cleansing rules and owners", "Data quality")
    D.table(s, 0.6, 1.6, 12.1, ["Issue", "Action", "Owner", "Objects"], [list(c) for c in DM["CLEANSE"]], [3.0, 5.0, 2.8, 1.3], size=10.5, row_h=0.42)
    s = D.slide("Reconciliation", "Quality gates")
    D.table(s, 0.6, 1.6, 12.1, ["Check", "Method", "Target"], [list(r) for r in DM["RECON"]], [2.4, 6.6, 3.1], size=11, row_h=0.45)
    s_decisions(D, ws["decisions"]); s_actions(D, "Next mock per Data Migration Design")


def build_uat_prep(D):
    ws = D.ws
    b = ws["bpds"][0]
    ats = [a for a in AT if a[1] == b]
    D.title_slide(f"UAT script walkthrough · {b} {CONS[b][1]} · {len(ats)} acceptance tests", when_txt(ws))
    s_agenda(D); s_objectives(D)
    for i, ch in enumerate(chunks(ats, 9)):
        s = D.slide(f"{b} acceptance tests ({i + 1}/{len(chunks(ats, 9))})", "UAT scripts")
        D.table(s, 0.6, 1.6, 12.1, ["Test", "Given", "When", "Then"], [[a[0], a[5], a[6], a[7]] for a in ch], [1.4, 3.6, 3.0, 4.1], size=9.5, row_h=0.5)
    s = D.slide(f"End-to-end scenarios touching {b}", "UAT scope")
    D.table(s, 0.6, 1.6, 12.1, ["Scenario", "Name", "Priority"], [[e[0], e[1], e[5]] for e in E2E if b in e[2]], [1.4, 9.0, 1.7], size=11, row_h=0.4)
    s_questionnaire(D)
    s = D.slide("Testers and schedule", "UAT")
    D.table(s, 0.6, 1.6, 12.1, ["Tester", "Department", "Scripts", "Days available"], [["", "", "", ""] for _ in range(5)], [3.5, 3.0, 3.6, 2.0], size=12, row_h=0.5)
    s_actions(D, f"UAT for {b} in Sprint {20 if b <= 'BPD-04' else 21}")


def build_training(D):
    ws = D.ws
    role = next((r for r, dp in W["ROLES"] if r in ws["title"]), None)
    zmap = {"CSR": "Z_CSR", "Supervisor": "Z_SUPERVISOR", "Billing": "Z_BILLING", "Collections": "Z_COLLECTIONS", "Metering": "Z_METERING", "Field / dispatch": "Z_FIELD"}
    z = zmap.get(role, "Z_CSR")
    mods = TP["curriculum"](z)
    D.title_slide(f"{ws['cat']} · role {role}", when_txt(ws))
    s_agenda(D); s_objectives(D)
    s = D.slide(f"Curriculum for {role}", "Training")
    D.table(s, 0.6, 1.6, 12.1, ["Module", "Title", "Hours", "Delivery"], [[m[0], m[1], f"{m[2]:g}", m[3]] for m in mods], [1.0, 8.2, 1.2, 1.7], size=11, row_h=0.4)
    # v1.3: what the role works with, per the latest BPD details (Training Plan v1.2 §4.3)
    MB = TP["MOD_BPD"]
    s = D.slide(f"What {role} works with in SvC", "BPD alignment",
                notes="Case types, decisions and developments per module from the signed BPDs and the Configuration Guide v1.4; optional and contingent developments are taught only once agreed and built.")
    D.table(s, 0.6, 1.6, 12.1, ["Module", "BPDs", "Case types", "Developments (master list)"],
            [[m[0], ", ".join(MB[m[0]][0]) or "—", ("all 16" if m[0] == "M14" else ", ".join(f"{c} {AL.CASE_TYPES[c][0]}" for c in MB[m[0]][1])) or "—",
              ", ".join(f"{d} ({AL.DEVS[d][2].split(' (')[0]})" for d in MB[m[0]][2]) or "Standard"] for m in mods], [1.0, 2.4, 5.6, 3.1], size=10.5, row_h=0.42)
    for m in [m for m in mods if m[4]][:4]:
        s = D.slide(f"{m[0]} {m[1]}", "Module", notes="Exercises follow the end-to-end scenarios; use the training tenant customers.")
        D.text(s, 0.6, 1.6, 5.2, 4.6, [("Learning objectives", 14, True, GREEN)] + [(f"• {o}", 13, False, BODY) for o in m[6]] + [("Exercises", 14, True, GREEN), (", ".join(m[7]), 12, False, BODY)])
        D.flow(s, m[4][0], 6.0, 1.6, 6.7, 4.4)
    s_actions(D, "Trainer certification / attendance recorded in the Training Tracker")


def build_generic(D):
    ws = D.ws
    D.title_slide(ws["cat"], when_txt(ws))
    s_agenda(D); s_objectives(D)
    if ws["cat"] in ("Test",) and "scenario" in ws["title"].lower():
        for i, ch in enumerate(chunks(E2E, 9)):
            s = D.slide(f"End-to-end scenarios ({i + 1}/{len(chunks(E2E, 9))})", "SIT")
            D.table(s, 0.6, 1.6, 12.1, ["Scenario", "Name", "BPDs", "Priority"], [[e[0], e[1], e[2], e[5]] for e in ch], [1.3, 6.6, 2.8, 1.4], size=11, row_h=0.45)
    if ws["cat"] == "UAT sign-off":
        s = D.slide("UAT results", "Acceptance")
        D.table(s, 0.6, 1.6, 12.1, ["Measure", "Result"], [["Acceptance tests passed", "[x] / [y]"], ["Open P1 / P2 defects", "[0]"], ["Open P3 / P4 with workaround", "[x]"], ["Conditions", ""]], [6, 6.1], size=13, row_h=0.55)
        s = D.slide("Acceptance sign-off", "Decision")
        D.table(s, 0.6, 1.6, 12.1, ["Role", "Name", "Decision", "Signature", "Date"], [["Approver", "", "", "", ""], ["Co-approver", "", "", "", ""], ["Test lead", "", "", "", ""]], [2.6, 2.6, 2.6, 2.6, 1.7], size=12, row_h=0.6)
    if "go / no-go" in ws["title"].lower() or "go-live" in ws["title"].lower() or "readiness" in ws["title"].lower():
        s = D.slide("Criteria", "Decision")
        D.table(s, 0.6, 1.6, 12.1, ["Criterion", "Status", "Comment"], [["UAT sign-offs (8 BPDs)", "", ""], ["No open P1 / P2", "", ""], ["Mock reconciliation / timings", "", ""],
                                                                       ["Training ≥ [95] %", "", ""], ["Support and rollback ready", "", ""]], [6, 2, 4.1], size=13, row_h=0.5)
    s_pi_decisions(D)
    s_decisions(D, ws["decisions"]); s_actions(D, "See Workshop Plan by Sprint for the next session")


def s_pi_decisions(D):
    """PI planning workshops: BPD / CDD decisions from the reference-adapted rewrite (same content as the PI decks)."""
    t = D.ws["title"].lower()
    if D.ws["cat"] != "PI event" or "planning" not in t:
        return
    import nnww_ami_workshop_confirm as WC
    pi = 1 if "pi 1" in t else 2 if "pi 2" in t else 3 if "pi 3" in t else 4 if "deploy" in t else 0
    if pi in (1, 2):
        for b in WC.SCV2_WAVE[pi]:
            q, v, cids = WC.decision_counts(b)
            s = D.slide(f"Decide before build: {b} {CONS[b][1]}", "Design decisions",
                        notes=f"{b}: {q} open questions and {v} values marked [confirm] in {cids}. Record the NNWW decision live; stories that depend on an open item are not ready.")
            D.table(s, 0.6, 1.6, 12.1, ["Decision for NNWW", "Proposed value", "Source", "NNWW decision"], [[*r, ""] for r in WC.decisions(b)], [5.0, 3.3, 1.2, 2.6], size=10, row_h=0.55)
    elif pi == 3:
        s = D.slide("Design decisions carried into test", "Design decisions",
                    notes="Entry to SIT 1 (S16) needs every BPD decision logged and every [confirm] value applied in QAS configuration.")
        D.table(s, 0.6, 1.6, 12.1, ["BPD", "Name", "Open questions", "[confirm] values", "CDDs", "All logged"], WC.scv2_test_rows(CONS), [1.0, 4.4, 1.4, 1.4, 2.4, 1.5], size=12, row_h=0.5)
    elif pi == 4:
        s = D.slide("Production configuration matches the signed CDDs", "Cutover readiness",
                    notes="Before go / no-go, production configuration is compared with the confirmed values in each signed CDD (v1.0); any value still marked [confirm] is a go / no-go finding.")
        D.table(s, 0.6, 1.6, 12.1, ["CDD", "Area", "[confirm] values", "Moves to production by", "Checked"], WC.scv2_config_rows(), [1.0, 3.8, 1.5, 4.4, 1.4], size=12, row_h=0.5)


BUILD = {"Fit-to-standard": build_fts, "Design": build_fts, "Playback": build_playback, "Design walkthrough": build_walkthrough, "Backlog refinement": build_refinement,
         "Sprint review": build_review, "Data migration": build_migration, "UAT preparation": build_uat_prep, "Training": build_training}

# ================================================================== generate
if os.path.isdir(OUTROOT):
    shutil.rmtree(OUTROOT)
index = []
for ws in WSH:
    folder = os.path.join(OUTROOT, f"Sprint {ws['sprint']:02d} ({sweeks(ws['sprint'])})")
    os.makedirs(folder, exist_ok=True)
    D = Deck(ws)
    fn = BUILD.get(ws["cat"], build_generic)
    if ws["cat"] in ("Fit-to-standard", "Design") and not ws.get("refs"):
        fn = build_generic
    fn(D)
    name = re.sub(r'[\\/:*?"<>|]', "-", f"{ws['id']} {ws['title']}")[:110] + ".pptx"
    D.save(os.path.join(folder, name))
    index.append([ws["id"], f"S{ws['sprint']}", f"W{ws['week']} {DAYS[ws['day']]} {ws['start']}", ws["cat"], ws["title"], ", ".join(ws["bpds"]) if len(ws["bpds"]) < 4 else "All",
                  ", ".join(ws.get("refs") or []) or ws.get("dev", ""), D.n, os.path.relpath(os.path.join(folder, name), OUTROOT)])

wb = openpyxl.Workbook(); sh = wb.active; sh.title = "Workshop materials"
hdr = ["ID", "Sprint", "When", "Type", "Workshop", "BPD", "Processes / development", "Slides", "File"]
for j, (h, wd) in enumerate(zip(hdr, [12, 7, 16, 18, 50, 16, 24, 7, 70]), start=1):
    c = sh.cell(row=1, column=j, value=h); c.fill = PatternFill("solid", fgColor="0F5132"); c.font = Font(bold=True, color="FFFFFF", name="Segoe UI")
    sh.column_dimensions[openpyxl.utils.get_column_letter(j)].width = wd
for i, r in enumerate(index, start=2):
    for j, v in enumerate(r, start=1):
        c = sh.cell(row=i, column=j, value=v); c.font = Font(name="Segoe UI", size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
    sh.cell(row=i, column=9).hyperlink = r[8].replace("\\", "/")
sh.freeze_panes = "A2"; sh.auto_filter.ref = f"A1:I{len(index) + 1}"
wb.save(os.path.join(OUTROOT, "NNWW_SCv2_Workshop_Materials_Index.xlsx"))
print(OUTROOT, len(index), "decks", sum(r[7] for r in index), "slides")
