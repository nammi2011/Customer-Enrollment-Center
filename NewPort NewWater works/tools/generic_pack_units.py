# -*- coding: utf-8 -*-
"""Text units of a docx (body paragraphs and table-cell paragraphs, in document order) for in-place rewriting."""
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph


def units(d):
    """Yield (uid, paragraph, h1_index) in body order; merged cells appear once."""
    h1 = 0
    pi = ti = 0
    for el in d.element.body.iterchildren():
        tag = el.tag.split('}')[1]
        if tag == 'p':
            p = Paragraph(el, d)
            if p.style is not None and p.style.name == 'Heading 1':
                h1 += 1
            yield f"p{pi}", p, h1
            pi += 1
        elif tag == 'tbl':
            t = Table(el, d)
            seen = []                       # keep the elements alive: id() of a freed proxy can be reused
            for r, row in enumerate(t.rows):
                for c, cell in enumerate(row.cells):
                    if any(cell._tc is x for x in seen):
                        continue
                    seen.append(cell._tc)
                    for k, p in enumerate(cell.paragraphs):
                        yield f"t{ti}.{r}.{c}.{k}", p, h1
            ti += 1
