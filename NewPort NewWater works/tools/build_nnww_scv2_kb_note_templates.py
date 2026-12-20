# -*- coding: utf-8 -*-
"""NNWW - Knowledge article KB-NT-001 'Note templates for the Interaction Log' (15 templates, one per contact reason).

Why: the test tenant offers note templates only for Case notes (Object Type = Case, Channel Type = Note; checked 19 December 2026).
Agents copy the block for the contact reason from this article in the Knowledge panel into the Interaction Log note
(fallback T2 a in the Interaction Log Note Templates Guide v1.0).

The knowledge base source is still a decision (Configuration Guide 4.11: SAP Build Work Zone, NICE CXone Expert, or the
SCv2 Library as fallback), so two outputs are built:
  - Latest Docs/Note Templates/KB-NT-001_Note_Templates_Article.html : plain HTML to paste or import into the knowledge base
  - Latest Docs/NNWW_SCv2_KB_Article_Note_Templates_v1.0.docx       : the same article in Word (review, or upload to the Library)
The 15 templates are read from build_nnww_scv2_note_templates.py so the article and the Case templates never differ.

Usage: python tools/build_nnww_scv2_kb_note_templates.py
"""
import os, sys, html
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from nnww_docx_style import BrandedDoc

src = open(os.path.join(HERE, "build_nnww_scv2_note_templates.py"), encoding="utf-8").read()
ns = {"__file__": os.path.join(HERE, "build_nnww_scv2_note_templates.py")}
exec(compile(src[:src.index("\ndef template_html")], "build_nnww_scv2_note_templates.py", "exec"), ns)
TEMPLATES, TOP, END, LD, HTML_DIR = ns["TEMPLATES"], ns["TOP"], ns["END"], ns["LD"], ns["HTML_DIR"]

VER, DATE = "v1.0", "19 December 2026"
ART_ID, TITLE = "KB-NT-001", "Note templates for the Interaction Log"
OUT_DOCX = os.path.join(LD, f"NNWW_SCv2_KB_Article_Note_Templates_{VER}.docx")
OUT_HTML = os.path.join(HTML_DIR, f"{ART_ID}_Note_Templates_Article.html")

META = [
    ("Article ID", ART_ID),
    ("Audience", "Customer service agents (internal article – not for customers)"),
    ("Owner", "Customer Service lead"),
    ("Version / date", f"{VER} – {DATE}"),
    ("Review", "Every 6 months, and when a contact reason is added or changed"),
    ("Search words", "note template, interaction log, call note, notes, contact reason, " + ", ".join(t[0] for t in TEMPLATES)),
]
WHY = ("Every call note has the same structure, so the next agent finds the facts quickly. Service Cloud offers note templates only "
       "in Case notes. In the Interaction Log you copy the template from this article.")
HOW = [
    "Select the contact reason in the Interaction Log first.",
    "In this article, find the block with the same reason code (for example CR_HBL).",
    "Copy the block (from the reason title to 'Follow-up') and paste it into Notes in the Interaction Log.",
    "Write after each label. Delete lines that do not apply. Save.",
    "If you create a case, write the case ID in 'Follow-up'. In the case note, choose the same template with 'Add Template'.",
]
RULES = [
    "Facts only, short. No opinions about the customer.",
    "Never write full card or bank numbers, passwords or Social Security numbers.",
    "Health: write only 'illness reported – yes'. No medical details.",
    "The template helps the note. It does not replace the contact reason field.",
]


def block_lines(lines):
    return TOP + lines + END


# ---------------------------------------------------------------- HTML article
h = html.escape
parts = [f"<h1>{h(TITLE)}</h1>",
         "<table border=\"1\" cellpadding=\"4\" cellspacing=\"0\">" +
         "".join(f"<tr><th align=\"left\">{h(k)}</th><td>{h(v)}</td></tr>" for k, v in META) + "</table>",
         "<h2>Why</h2>", f"<p>{h(WHY)}</p>",
         "<h2>How to use</h2>", "<ol>" + "".join(f"<li>{h(t)}</li>" for t in HOW) + "</ol>",
         "<h2>Rules</h2>", "<ul>" + "".join(f"<li>{h(t)}</li>" for t in RULES) + "</ul>",
         "<h2>Contents</h2>", "<ul>" + "".join(f"<li><a href=\"#{rid}\">{h(rid)} – {h(reason)}</a></li>" for rid, _, reason, _ in TEMPLATES) + "</ul>"]
for rid, name, reason, lines in TEMPLATES:
    parts.append(f"<h2 id=\"{rid}\">{h(rid)} – {h(reason)}</h2>")
    parts.append(f"<p><em>Case note template: {h(name)}. Copy from here:</em></p>")
    parts.append("<blockquote>" + f"<p><strong>{h(reason.upper())}</strong></p>" +
                 "".join(f"<p><strong>{h(l)}:</strong>&nbsp;</p>" for l in block_lines(lines)) + "</blockquote>")
parts.append(f"<p><small>{h(ART_ID)} {h(VER)} – source: NNWW SCv2 Interaction Log Note Templates Guide v1.0; contact reasons: "
             "Contact Reporting and Agent Activity Setup Guide v1.0.</small></p>")
doc_html = ("<!DOCTYPE html>\n<html lang=\"en\"><head><meta charset=\"utf-8\"><title>" + h(TITLE) + "</title></head><body>\n" +
            "\n".join(parts) + "\n</body></html>\n")
os.makedirs(HTML_DIR, exist_ok=True)
with open(OUT_HTML, "w", encoding="utf-8", newline="\n") as fh:
    fh.write(doc_html)

# ---------------------------------------------------------------- Word article
D = BrandedDoc(f"Newport News Waterworks  |  Knowledge article {ART_ID}", f"{VER}  |  {DATE}")
D.title(TITLE, "Copy the block for the contact reason into the Interaction Log note", f"Knowledge article {ART_ID} – internal")
D.table(["Item", "Detail"], [list(r) for r in META], [1.4, 5.6], size=8.0)
D.h("Why", 1)
D.body(WHY)
D.h("How to use", 1)
for i, t in enumerate(HOW, 1):
    D.body(t, bold_lead=f"{i}.")
D.h("Rules", 1)
for t in RULES:
    D.bullet(t)
D.h("Contents", 1)
D.table(["Code", "Contact reason", "Case note template"], [[rid, reason, name] for rid, name, reason, _ in TEMPLATES], [1.0, 3.2, 2.8], size=7.8)
D.page_break()
D.h("The 15 templates", 1)
for rid, name, reason, lines in TEMPLATES:
    D.h(f"{rid} – {reason}", 2)
    D.table([reason.upper()], [[f"{l}:"] for l in block_lines(lines)], [7.0], size=8.2)
D.body("Source: NNWW SCv2 Interaction Log Note Templates Guide v1.0; contact reasons from the Contact Reporting and Agent Activity Setup Guide v1.0.")
D.h("Publishing (for the knowledge base owner)", 1)
for t in ["Build Work Zone or NICE CXone Expert: create an internal article, paste the HTML file " + os.path.basename(OUT_HTML) +
          " in the source / HTML view, keep the anchors so the contents links work, set the search words above.",
          "Library (fallback, Configuration Guide 4.11 option C): upload this Word file to a public Library folder 'Agent guides'.",
          "When a template changes, change build_nnww_scv2_note_templates.py, rebuild both files, upload the Case template and update this article on the same day."]:
    D.bullet(t)
D.save(OUT_DOCX)
print(OUT_DOCX)
print(OUT_HTML)
