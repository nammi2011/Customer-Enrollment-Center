"""Tidy new document versions made by apply_doc_updates.py (in place, new versions only):
typed '• ' lines -> the document's own Word bullets; tables with an 'IMP' column -> no column narrower than its longest word.
Usage: python -P tools/tidy_doc_updates.py <docx> [...]"""
import copy, sys, time
import docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
sys.path.insert(0, __file__.rsplit('\\', 1)[0].rsplit('/', 1)[0])
from apply_doc_updates import bullet_template

for f in sys.argv[1:]:
    d = docx.Document(f)
    tm = bullet_template(d)
    nb = 0
    if tm is not None:
        for p in d.paragraphs:
            if p.text.startswith('• ') and (p._p.pPr is None or p._p.pPr.numPr is None):
                txt = p.text[2:]
                new = copy.deepcopy(tm.find(qn('w:pPr')))
                old = p._p.find(qn('w:pPr'))
                if old is not None:
                    p._p.remove(old)
                p._p.insert(0, new)
                runs = p.runs
                bold = [(r.text, r.bold) for r in runs]
                for r in runs:
                    r._r.getparent().remove(r._r)
                s = ''.join(t for t, _ in bold)[2:]
                # keep a bold lead if the first run was bold
                if bold and bold[0][1] and len(bold) > 1:
                    lead = bold[0][0][2:] if bold[0][0].startswith('• ') else bold[0][0]
                    p.add_run(lead).bold = True
                    p.add_run(s[len(lead):])
                else:
                    p.add_run(s)
                nb += 1
    nt = 0
    for t in d.tables:
        hdr = [c.text.strip() for c in t.rows[0].cells]
        if 'IMP' not in hdr or t._tbl.find('.//' + qn('w:gridSpan')) is not None:
            continue
        grid = t._tbl.find(qn('w:tblGrid'))
        cols = grid.findall(qn('w:gridCol'))
        if len(cols) != len(hdr):
            continue
        ws = [int(g.get(qn('w:w'))) for g in cols]
        n = len(ws)
        need = [max((len(x) for r in t.rows for x in r.cells[i].text.replace(',', ', ').split()), default=4) * 110 + 220 for i in range(n)]
        short = [i for i in range(n) if ws[i] < need[i]]
        if not short:
            continue
        extra = sum(need[i] - ws[i] for i in short)
        donors = [i for i in range(n) if i not in short and ws[i] > need[i]]
        room = sum(ws[i] - need[i] for i in donors)
        if room <= 0:
            continue
        take = min(extra, room)
        for i in short:
            ws[i] += int((need[i] - ws[i]) * take / extra)
        for i in donors:
            ws[i] -= int((ws[i] - need[i]) * take / room)
        for g, w in zip(cols, ws):
            g.set(qn('w:w'), str(w))
        for r in t.rows:
            for c, w in zip(r.cells, ws):
                tcw = c._tc.find('.//' + qn('w:tcW'))
                if tcw is not None:
                    tcw.set(qn('w:w'), str(w)); tcw.set(qn('w:type'), 'dxa')
        nt += 1
    for i in range(4):
        try:
            d.save(f); break
        except OSError:
            time.sleep(4)
    print(f"{nb} bullets, {nt} tables | {f.rsplit('/', 1)[-1]}")
