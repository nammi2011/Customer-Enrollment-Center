# -*- coding: utf-8 -*-
"""Apply the corrections from the client current-process validation to the BPD drafts (new version of each BPD).

Input : tools/bpd_client_corrections.json  [{bpd_file, new_version, change, ops:[...]}]
  op kinds
    replace      {unit_id, old, new}                 replace text inside one unit (ids as in update_usps_to_dqm_docs.units_docx)
    add_par      {unit_id, text}                     new paragraph after a body paragraph, same style (rules, bullets)
    add_row      {unit_id, cells:[...]}              new table row after the row of unit_id (copy of that row), cells set left to right
    add_section  {after_table, heading, rows:[[..]]} heading (style of the heading above that table) + copy of that table with new rows
    delete_range {unit_id, until_id}                 remove body paragraphs and tables from unit_id up to (not including) until_id
    add_table    {unit_id, table, rows, [header]}    copy of table Tn (header row kept) inserted after paragraph unit_id
    add_par may carry style_from: the new paragraph copies that unit's paragraph (e.g. a heading) instead of the anchor
    delete_row   {unit_id}                           remove the table row that holds unit_id
Output: 'BPD nn ... v0.x.docx' next to the source; the source is not changed. A change-history row is added.
Ids refer to the SOURCE document (all ops are resolved before anything is inserted).
Usage: python tools/update_bpds_client_processes.py [--spec <file>] [--check]
  spec entry: path (relative to the repo root or absolute) or bpd_file; new_version; change; ops; inplace (patch the file itself, no history)
"""
import copy, json, os, re, sys
import docx
from docx.text.paragraph import Paragraph
from docx.table import Table

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
ns = {"__file__": os.path.join(HERE, "update_usps_to_dqm_docs.py")}
exec(open(ns["__file__"], encoding="utf-8").read().split("report = []")[0], ns)
units_docx, set_text = ns["units_docx"], ns["set_text"]
import update_g10_references as G

ROOT = os.path.dirname(HERE)
BD = os.path.join(ROOT, "Solution Design", "Service Cloud", "BPD Drafts")
CHECK = "--check" in sys.argv
G.DAY = os.environ.get("BPD_DAY", "18 December 2026")
SPEC_FILE = sys.argv[sys.argv.index("--spec") + 1] if "--spec" in sys.argv else os.path.join(HERE, "bpd_client_corrections.json")
SPEC = json.load(open(SPEC_FILE, encoding="utf-8"))


def put_par(p, text):
    set_text(p, text, p.runs)


def put_cell(cell, text):
    ps = cell.paragraphs
    lines = text.split("\n")
    put_par(ps[0], lines[0])
    for p in ps[1:]:
        p._p.getparent().remove(p._p)
    for ln in lines[1:]:
        q = copy.deepcopy(ps[0]._p)
        cell._tc.append(q)
        put_par(Paragraph(q, cell), ln)


def row_of(unit_par):
    tr = unit_par._p
    while tr is not None and not tr.tag.endswith("}tr"):
        tr = tr.getparent()
    return tr


def table_el(d, tid):
    t = d.tables[int(tid.lstrip("T"))]
    return t


def nxt(v):
    a, b = v.split(".")
    return f"{a}.{int(b) + 1}"


def doc_control(dst, old, new, change, old_name):
    """Document Control table: fill the placeholder row of the new version (or add a row after the old one), keep a
    placeholder for the next review; file name, version saved, cover and footer labels. Returns (rows, labels)."""
    d = docx.Document(dst)
    rows = 0
    for t in d.tables:
        head = [c.text.strip() for c in t.rows[0].cells]
        if head[:2] == ["File Name", d.tables[0].rows[0].cells[0].text.strip()] or head[0] == "File Name":
            for r in t.rows:
                k = r.cells[0].text.strip()
                if k == "File Name":
                    G.put(r.cells[1], os.path.basename(dst)[:-5])
                elif k == "Version Saved":
                    G.put(r.cells[1], G.DAY)
        if head == ["Version", "Description of Change", "Date", "Author"]:
            lab = [r.cells[0].text.strip() for r in t.rows]
            if new in lab and t.rows[lab.index(new)].cells[1].text.strip().startswith("["):
                i = lab.index(new)
                ph = copy.deepcopy(t.rows[i]._tr)
                G.put(t.rows[i].cells[1], change); G.put(t.rows[i].cells[2], G.DAY); G.put(t.rows[i].cells[3], "Nammiai")
                if nxt(new) not in lab:
                    t.rows[i]._tr.addnext(ph)
                    G.put(t.rows[i + 1].cells[0], nxt(new))
            else:
                i = lab.index(old)
                t.rows[i]._tr.addnext(copy.deepcopy(t.rows[i]._tr))
                r = t.rows[i + 1]
                G.put(r.cells[0], new); G.put(r.cells[1], change); G.put(r.cells[2], G.DAY); G.put(r.cells[3], "Nammiai")
                lab = [r.cells[0].text.strip() for r in t.rows]
                if lab.count(new) > 1:       # an old placeholder with the same label moves to the next number
                    j = [k for k, x in enumerate(lab) if x == new][-1]
                    G.put(t.rows[j].cells[0], nxt(new))
            rows += 1
    if not rows:                                  # other documents (catalogue): their own change history
        d.save(dst)
        rows = G.history(dict(dst=dst, old=old, new=new, change=change))
        d = docx.Document(dst)
    nver = 0
    parts = [d.element.body] + [hf._element for s in d.sections for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer) if not hf.is_linked_to_previous]  # no empty first-page parts
    for part in parts:
        for t in part.iter(docx.oxml.ns.qn("w:t")):
            if t.text and re.search(r"Version 0\.\d+", t.text):
                t.text = re.sub(r"Version 0\.\d+", f"Version {new}", t.text); nver += 1
    d.save(dst)
    return rows, nver


report, bad = [], 0
for spec in SPEC:
    src = os.path.join(ROOT, spec["path"]) if spec.get("path") else os.path.join(BD, spec["bpd_file"])
    m = re.search(r"[ _]v(\d+\.\d+)\.docx$", src)
    if spec.get("inplace"):                       # a builder output that is patched where it is (no new version, no history)
        src = spec["path"] if os.path.isabs(spec["path"]) else src
        dst = src
    else:
        dst = src[:m.start(1)] + spec["new_version"] + ".docx"
    d = docx.Document(src)
    u = units_docx(d)
    miss, done, later = [], 0, []
    for op in spec["ops"]:
        k = op["kind"]
        if k == "delete_range":        # body elements from unit_id up to (not including) until_id, tables included
            a_, z_ = u.get(op["unit_id"]), u.get(op["until_id"])
            if a_ is None or z_ is None:
                miss.append(f"{op['unit_id']}..{op['until_id']}: unit not found"); continue
            later.append((op, (a_._p, z_._p)))
            continue
        if k == "delete_row":
            p = u.get(op["unit_id"])
            if p is None or row_of(p) is None:
                miss.append(f"{op['unit_id']}: row not found"); continue
            later.append((op, row_of(p)))
            continue
        if k == "add_section":
            t = table_el(d, op["after_table"])
            later.append((op, t))
            continue
        p = u.get(op["unit_id"])
        if p is None:
            miss.append(f"{op['unit_id']}: unit not found"); continue
        if k == "replace":
            t = p.text
            if op.get("_whole"):
                put_par(p, op["new"]); done += 1; continue
            if op["old"] not in t:
                miss.append(f"{op['unit_id']}: '{op['old'][:60]}' not found"); continue
            put_par(p, t.replace(op["old"], op["new"], 1)); done += 1
        elif k == "add_par":
            if op.get("style_from") and op["style_from"] not in u:
                miss.append(f"{op['style_from']}: style unit not found"); continue
            later.append((dict(op, _style=u.get(op.get("style_from"))), p))
        elif k == "add_table":
            later.append((dict(op, _tbl=d.tables[int(op["table"].lstrip("T"))]._tbl), p))
        elif k == "add_row":
            tr = row_of(p)
            if tr is None:
                miss.append(f"{op['unit_id']}: not in a table"); continue
            later.append((op, tr))
    # insert after all ids were resolved; process in reverse so several inserts after one anchor keep their order
    for op, anchor in reversed(later):
        if op["kind"] == "delete_range":
            el, stop = anchor
            while el is not None and el is not stop:
                nx = el.getnext()
                el.getparent().remove(el)
                el = nx
            done += 1
        elif op["kind"] == "delete_row":
            anchor.getparent().remove(anchor); done += 1
        elif op["kind"] == "add_par":
            q = copy.deepcopy((op.get("_style") or anchor)._p)
            anchor._p.addnext(q)
            np_ = Paragraph(q, anchor._parent)
            if op.get("runs") and len(np_.runs) >= len(op["runs"]):      # keep run formatting (e.g. bold label + text)
                for r, v in zip(np_.runs, op["runs"] + [""] * (len(np_.runs) - len(op["runs"]))):
                    r.text = v
            else:
                put_par(np_, op.get("text") or "".join(op["runs"]))
            done += 1
        elif op["kind"] == "add_table":
            nt_el = copy.deepcopy(op["_tbl"])
            trs = nt_el.findall(docx.oxml.ns.qn("w:tr"))
            keep = op.get("header_rows", 1)
            tmpl = trs[keep] if len(trs) > keep else trs[-1]
            for tr in trs[keep:]:
                nt_el.remove(tr)
            for r in op["rows"]:
                nt_el.append(copy.deepcopy(tmpl))
            anchor._p.addnext(nt_el)
            nt = Table(nt_el, anchor._parent)
            if op.get("header"):
                for c, v in zip(nt.rows[0].cells, op["header"]):
                    put_cell(c, v)
            for ri, r in enumerate(op["rows"], start=keep):
                for c, v in zip(nt.rows[ri].cells, r):
                    put_cell(c, v)
            done += 1
        elif op["kind"] == "add_row":
            nr = copy.deepcopy(anchor)
            anchor.addnext(nr)
            cells = [c for c in nr.iter() if c.tag.endswith("}tc")]
            from docx.table import _Cell
            for c, v in zip(cells, op["cells"]):
                put_cell(_Cell(c, None), v)
            done += 1
        elif op["kind"] == "add_section":
            t = anchor
            tbl = t._tbl
            # heading: the closest heading paragraph before the table
            prev = tbl.getprevious()
            while prev is not None and not (prev.tag.endswith("}p") and Paragraph(prev, t._parent).style.name.startswith("Heading")):
                prev = prev.getprevious()
            # the table belongs to '<heading 2> / Process Flow Diagram / Process Flow Steps': copy that block's first heading level
            block_head = prev
            while block_head is not None:
                if block_head.tag.endswith("}p") and Paragraph(block_head, t._parent).style.name == op.get("heading_style", "Heading 2"):
                    break
                block_head = block_head.getprevious()
            new_tbl = copy.deepcopy(tbl)
            nt = Table(new_tbl, t._parent)
            trs = new_tbl.findall(docx.oxml.ns.qn("w:tr"))
            tmpl = trs[1]
            for tr in trs[1:]:
                new_tbl.remove(tr)
            for r in op["rows"]:
                new_tbl.append(copy.deepcopy(tmpl))
            nt = Table(new_tbl, t._parent)
            for ri, r in enumerate(op["rows"], start=1):
                for c, v in zip(nt.rows[ri].cells, r):
                    put_cell(c, v)
            # spacer after the source table (if any) stays; insert heading + sub-headings + table after it
            after = tbl.getnext() if tbl.getnext() is not None and tbl.getnext().tag.endswith("}p") and not Paragraph(tbl.getnext(), t._parent).text.strip() else tbl
            h = copy.deepcopy(block_head)
            after.addnext(h)
            put_par(Paragraph(h, t._parent), op["heading"])
            last = h
            for sub in op.get("subheadings", []):
                sh = copy.deepcopy(prev)
                last.addnext(sh)
                put_par(Paragraph(sh, t._parent), sub)
                last = sh
            last.addnext(new_tbl)
            done += 1
    if not CHECK and spec.get("inplace"):
        d.save(dst)
        hist, nver = "-", "-"
    elif not CHECK:
        d.save(dst)
        hist, nver = doc_control(dst, m.group(1), spec["new_version"], spec["change"], os.path.basename(src)[:-5])
    else:
        hist = nver = "-"
    bad += len(miss)
    report.append((os.path.basename(dst), len(spec["ops"]), done, miss, hist, nver))

for f, n, done, miss, hist, nver in report:
    print(f"{f}: {done}/{n} applied, history {hist}, version labels {nver}")
    for x in miss:
        print("     MISS", x)
print(f"{len(report)} BPDs, {bad} misses")
sys.exit(1 if bad else 0)
