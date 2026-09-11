# -*- coding: utf-8 -*-
"""ONE-SHOT patch (do not re-run): repoint deck demo links from the (dead) org host to the live nammi2011 host."""
from pptx import Presentation

DECK = r"C:\Users\jnamm\OneDrive\Desktop\Service Cloud for Utilities\Enrollment Center\Enrollment Center - Client Presentation v1.0.pptx"
ORG = "sri-varahi-global-business-services-llc.github.io/enrollment-center-demo"
NEW = "nammi2011.github.io/enrollment-center-demo"

prs = Presentation(DECK)
count = 0
for slide in prs.slides:
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if ORG in run.text:
                    run.text = run.text.replace(ORG, NEW)
                    count += 1
prs.save(DECK)
print("deck link replacements:", count)
