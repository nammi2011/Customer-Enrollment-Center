"""Apply a JSON change spec to a copy of a Word document (new version; the source is never changed).

Usage: python -P tools/apply_doc_updates.py spec.json [--check]

Spec: {"source": path, "output": path, "ops": [ ... ]}   (paths relative to the repo root 'NewPort NewWater works')
Ops (applied in order):
  {"op":"replace", "find":s, "with":s, "count":n?}             text in body paragraphs, table cells, headers and footers
  {"op":"set_cell", "table":T, "row_contains":s, "col":i, "text":s}
  {"op":"add_rows", "table":T, "rows":[[..],..], "after_row_contains":s?}   (default: append at the end)
  {"op":"delete_rows", "table":T, "row_contains":s}
  {"op":"insert", "heading":H, "where":"end"|"after", "blocks":[B,..]}
        "end"  = at the end of the heading's section (before the next heading of the same or higher level)
        "after"= directly after the heading paragraph
  T (table locator): {"heading":H, "nth":0}  = the nth table after the heading H   or  {"index":i}  or  {"header":[cell texts]}
  H (heading locator): "text" or ["Parent heading", "Child heading", ...]  (exact heading text, searched in order)
  B (block): {"h":text,"level":n} | {"p":text,"bold_lead":s?} | {"b":text} | {"table":{"header":[..],"rows":[[..]]}}
Each op fails loudly if its target is not found; --check runs everything without saving.
"""
import copy, json, re, sys
from pathlib import Path
import docx
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent


def body_items(d):
    for el in d.element.body.iterchildren():
        t = el.tag.split('}')[1]
        if t == 'p':
            yield 'p', Paragraph(el, d)
        elif t == 'tbl':
            yield 't', Table(el, d)


def hlevel(p):
    n = p.style.name if p.style is not None else ''
    m = re.match(r'Heading (\d)', n)
    return int(m.group(1)) if m else None


def find_heading(d, H):
    path = [H] if isinstance(H, str) else list(H)
    items = list(body_items(d))
    start = 0
    hit = None
    for want in path:
        hit = None
        for i in range(start, len(items)):
            k, o = items[i]
            if k == 'p' and hlevel(o) and o.text.strip() == want.strip():
                hit = i
                break
        if hit is None:
            raise SystemExit(f"heading not found: {want!r} (path {path})")
        start = hit + 1
    return items, hit


def find_table(d, T):
    if 'index' in T:
        return d.tables[T['index']]
    if 'header' in T:
        want = [x.strip() for x in T['header']]
        for t in d.tables:
            got = [c.text.strip() for c in t.rows[0].cells]
            if got[:len(want)] == want:
                return t
        raise SystemExit(f"table with header {want} not found")
    items, i = find_heading(d, T['heading'])
    nth = T.get('nth', 0)
    for k, o in items[i + 1:]:
        if k == 't':
            if nth == 0:
                return o
            nth -= 1
    raise SystemExit(f"table not found after {T['heading']}")


def set_par_text(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def set_cell_text(cell, text):
    ps = cell.paragraphs
    set_par_text(ps[0], str(text))
    for p in ps[1:]:
        p._p.getparent().remove(p._p)


def replace_in_par(p, a, b):
    if a not in p.text:
        return 0
    for r in p.runs:                      # keep formatting when the text sits in one run
        if a in r.text:
            r.text = r.text.replace(a, b)
            return 1
    full = p.text.replace(a, b)
    set_par_text(p, full)
    return 1


def all_pars(d):
    for p in d.paragraphs:
        yield p
    keep, seen = [], set()                 # keep the elements alive so id() stays unique
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                keep.append(c._tc)
                for p in c.paragraphs:
                    yield p
                for nt in c.tables:
                    for nr in nt.rows:
                        for nc in nr.cells:
                            yield from nc.paragraphs
    for s in d.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            try:
                for p in part.paragraphs:
                    yield p
                for t in part.tables:
                    for row in t.rows:
                        for c in row.cells:
                            yield from c.paragraphs
            except Exception:
                pass


def row_match(t, s):
    for r in t.rows:
        if any(s in c.text for c in r.cells):
            return r
    raise SystemExit(f"row containing {s!r} not found in table {[c.text[:20] for c in t.rows[0].cells]}")


def add_rows(t, rows, after=None):
    tmpl = t.rows[-1]._tr if len(t.rows) > 1 else t.rows[0]._tr
    anchor = row_match(t, after)._tr if after else t.rows[-1]._tr
    for vals in rows:
        new = copy.deepcopy(tmpl)
        anchor.addnext(new)
        anchor = new
        # fill cells
        from docx.table import _Row
        r = _Row(new, t)
        cells = r.cells
        if len(vals) != len(cells):
            raise SystemExit(f"row has {len(vals)} values, table has {len(cells)} columns: {vals}")
        for c, v in zip(cells, vals):
            set_cell_text(c, v)


def style_template(d, ncols):
    for t in d.tables:
        if len(t.columns) == ncols and len(t.rows) >= 2:
            return t
    for t in d.tables:
        if len(t.rows) >= 2:
            return t
    return None


def _shaded(tc):
    shd = tc.find('.//' + qn('w:shd'))
    f = shd.get(qn('w:fill')) if shd is not None else None
    return f not in (None, 'auto', 'FFFFFF', 'ffffff')


def grid_template(d):
    """A header-row table: every header cell shaded, body row not shaded, no merges; the widest one wins."""
    best = None
    for t in d.tables:
        trs = t._tbl.findall(qn('w:tr'))
        if len(trs) < 2:
            continue
        h = trs[0].findall(qn('w:tc'))
        b = trs[1].findall(qn('w:tc'))
        if len(h) < 2 or len(h) != len(b):
            continue
        if t._tbl.find('.//' + qn('w:gridSpan')) is not None or t._tbl.find('.//' + qn('w:vMerge')) is not None:
            continue
        if not all(_shaded(tc) for tc in h) or any(_shaded(tc) for tc in b):
            continue
        if best is None or len(h) > len(best._tbl.findall(qn('w:tr'))[0].findall(qn('w:tc'))):
            best = t
    return best


def new_table(d, header, rows):
    n = len(header)
    gt = grid_template(d)
    if gt is not None:
        from docx.table import _Row
        src = gt._tbl
        el = copy.deepcopy(src)
        grid = el.find(qn('w:tblGrid'))
        total = sum(int(g.get(qn('w:w'))) for g in grid.findall(qn('w:gridCol'))) or 9000
        allrows = [header] + rows
        wts = []
        for i in range(n):
            m = max(len(str(r[i])) if i < len(r) else 0 for r in allrows)
            wts.append(max(9, min(m, 70)) ** 0.85)
        ws = [int(total * w / sum(wts)) for w in wts]
        # no column narrower than its longest word (about 110 twips per character at 9-10 pt, plus cell margins)
        need = [max((len(x) for r in allrows if i < len(r) for x in str(r[i]).split()), default=4) * 110 + 220 for i in range(n)]
        for _ in range(3):
            short = [i for i in range(n) if ws[i] < need[i]]
            if not short:
                break
            extra = sum(need[i] - ws[i] for i in short)
            donors = [i for i in range(n) if i not in short and ws[i] > need[i]]
            room = sum(ws[i] - need[i] for i in donors)
            if room <= 0:
                break
            take = min(extra, room)
            for i in short:
                ws[i] += int((need[i] - ws[i]) * take / extra)
            for i in donors:
                ws[i] -= int((ws[i] - need[i]) * take / room)
        for g in grid.findall(qn('w:gridCol')):
            grid.remove(g)
        for w in ws:
            gc = grid.makeelement(qn('w:gridCol'), {qn('w:w'): str(w)})
            grid.append(gc)
        trs = el.findall(qn('w:tr'))
        htr, btr = trs[0], trs[1]
        for tr in trs:
            el.remove(tr)

        def build(model_tr, vals):
            tr = copy.deepcopy(model_tr)
            tcs = tr.findall(qn('w:tc'))
            model_tc = tcs[0]
            for tc in tcs:
                tr.remove(tc)
            for w, v in zip(ws, vals):
                tc = copy.deepcopy(model_tc)
                tcw = tc.find('.//' + qn('w:tcW'))
                if tcw is not None:
                    tcw.set(qn('w:w'), str(w))
                    tcw.set(qn('w:type'), 'dxa')
                tr.append(tc)
            el.append(tr)
            for c, v in zip(_Row(tr, Table(el, d)).cells, vals):
                set_cell_text(c, v)

        build(htr, header)
        for r in rows:
            if len(r) != n:
                raise SystemExit(f"table row has {len(r)} values, header has {n}: {r}")
            build(btr, r)
        return el
    tm = style_template(d, n)
    if tm is not None and len(tm.columns) == n:
        el = copy.deepcopy(tm._tbl)
        t = Table(el, d)
        while len(t.rows) > 2:
            el.remove(t.rows[-1]._tr)
        for c, v in zip(t.rows[0].cells, header):
            set_cell_text(c, v)
        body_tmpl = copy.deepcopy(t.rows[1]._tr)
        el.remove(t.rows[1]._tr)
        last = t.rows[0]._tr
        from docx.table import _Row
        for vals in rows:
            tr = copy.deepcopy(body_tmpl)
            last.addnext(tr)
            last = tr
            for c, v in zip(_Row(tr, t).cells, vals):
                set_cell_text(c, v)
        return el
    t = d.add_table(rows=1 + len(rows), cols=n)
    if tm is not None and tm.style is not None:
        t.style = tm.style
    for c, v in zip(t.rows[0].cells, header):
        set_cell_text(c, v)
        for r in c.paragraphs[0].runs:
            r.bold = True
    for row, vals in zip(t.rows[1:], rows):
        for c, v in zip(row.cells, vals):
            set_cell_text(c, v)
    el = t._tbl
    el.getparent().remove(el)
    return el


def style_name(d, *names):
    have = {s.name for s in d.styles}
    for n in names:
        if n in have:
            return n
    return None


def make_par(d, text, style=None, bold_lead=None):
    p = d.add_paragraph()
    if style:
        p.style = d.styles[style]
    if bold_lead:
        p.add_run(bold_lead + " ").bold = True
    p.add_run(text)
    el = p._p
    el.getparent().remove(el)
    return el


def body_par_style(d):
    # the most common non-heading paragraph style in the body
    from collections import Counter
    c = Counter(p.style.name for p in d.paragraphs if p.style is not None and p.text.strip() and not hlevel(p)
                and len(p.text) > 40 and 'List' not in p.style.name and 'TOC' not in p.style.name)
    if c:
        return c.most_common(1)[0][0]
    return style_name(d, 'Body Text', 'Normal')


def bullet_template(d):
    """A body paragraph that uses a Word bullet list (numFmt = bullet): reuse its paragraph properties."""
    try:
        numbering = d.part.numbering_part.element
    except Exception:
        return None
    fmt = {}
    for num in numbering.findall(qn('w:num')):
        aid = num.find(qn('w:abstractNumId')).get(qn('w:val'))
        fmt[num.get(qn('w:numId'))] = aid
    bullet_abs = set()
    for an in numbering.findall(qn('w:abstractNum')):
        lvl0 = an.find(qn('w:lvl'))
        nf = lvl0.find(qn('w:numFmt')) if lvl0 is not None else None
        if nf is not None and nf.get(qn('w:val')) == 'bullet':
            bullet_abs.add(an.get(qn('w:abstractNumId')))
    for p in d.paragraphs:
        pPr = p._p.pPr
        if pPr is None or pPr.numPr is None or not p.text.strip():
            continue
        nid = pPr.numPr.find(qn('w:numId'))
        ilvl = pPr.numPr.find(qn('w:ilvl'))
        if nid is None or (ilvl is not None and ilvl.get(qn('w:val')) != '0'):
            continue
        if fmt.get(nid.get(qn('w:val'))) in bullet_abs and p._p.getparent() is d.element.body:
            return p._p
    return None


def insert(d, H, where, blocks):
    items, i = find_heading(d, H)
    hl = hlevel(items[i][1])
    if where == 'after':
        anchor = items[i][1]._p
    else:
        anchor = items[i][1]._p
        for k, o in items[i + 1:]:
            if k == 'p' and hlevel(o) and hlevel(o) <= hl:
                break
            if k == 'p' and o._p.getparent() is not d.element.body:
                continue
            # stop before section properties paragraph? keep simple
            anchor = o._p if k == 'p' else o._tbl
    bstyle = body_par_style(d)
    bul = style_name(d, 'List Bullet', 'List Paragraph')
    for b in blocks:
        if 'h' in b:
            el = make_par(d, b['h'], style_name(d, f"Heading {b.get('level', hl + 1)}"))
        elif 'p' in b:
            el = make_par(d, b['p'], bstyle, b.get('bold_lead'))
        elif 'b' in b:
            tmpl = bullet_template(d)
            if tmpl is not None:
                el = copy.deepcopy(tmpl)
                for r in el.findall(qn('w:r')) + el.findall(qn('w:hyperlink')):
                    el.remove(r)
                p_ = Paragraph(el, d)
                p_.add_run(b['b'])
            else:
                el = make_par(d, b['b'] if bul == 'List Bullet' else "• " + b['b'], bul or bstyle)
        elif 'table' in b:
            el = new_table(d, b['table']['header'], b['table']['rows'])
            anchor.addnext(el)
            anchor = el
            sp = make_par(d, "", bstyle)        # spacing paragraph after a table
            anchor.addnext(sp)
            anchor = sp
            continue
        else:
            raise SystemExit(f"bad block {b}")
        anchor.addnext(el)
        anchor = el


def run(spec, check=False):
    src = ROOT / spec['source']
    out = ROOT / spec['output']
    if src.resolve() == out.resolve():
        raise SystemExit("output must differ from source")
    d = docx.Document(str(src))
    log = []
    for n, op in enumerate(spec['ops']):
        k = op['op']
        if k == 'replace':
            cnt = 0
            lim = op.get('count')
            for p in all_pars(d):
                if lim is not None and cnt >= lim:
                    break
                cnt += replace_in_par(p, op['find'], op['with'])
            if cnt == 0:
                raise SystemExit(f"op {n}: text not found: {op['find']!r}")
            log.append(f"replace x{cnt}: {op['find'][:50]!r}")
        elif k == 'set_cell':
            t = find_table(d, op['table'])
            set_cell_text(row_match(t, op['row_contains']).cells[op['col']], op['text'])
            log.append(f"set_cell {op['row_contains'][:30]!r}")
        elif k == 'add_rows':
            t = find_table(d, op['table'])
            add_rows(t, op['rows'], op.get('after_row_contains'))
            log.append(f"add_rows {len(op['rows'])}")
        elif k == 'delete_rows':
            t = find_table(d, op['table'])
            r = row_match(t, op['row_contains'])
            r._tr.getparent().remove(r._tr)
            log.append(f"delete_row {op['row_contains'][:30]!r}")
        elif k == 'insert':
            insert(d, op['heading'], op.get('where', 'end'), op['blocks'])
            log.append(f"insert {len(op['blocks'])} blocks at {op['heading']}")
        else:
            raise SystemExit(f"op {n}: unknown op {k}")
    if not check:
        out.parent.mkdir(parents=True, exist_ok=True)
        import time
        for i in range(4):
            try:
                d.save(str(out))
                break
            except OSError:
                time.sleep(4)
        else:
            d.save(str(out))
    return log


if __name__ == '__main__':
    spec = json.load(open(sys.argv[1], encoding='utf-8'))
    log = run(spec, '--check' in sys.argv)
    print(f"{len(log)} ops OK" + (" (check only)" if '--check' in sys.argv else f" -> {spec['output']}"))
    for l in log:
        print("  ", l)
