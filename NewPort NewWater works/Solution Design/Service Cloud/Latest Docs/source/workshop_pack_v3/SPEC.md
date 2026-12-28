# Workshop Pack v3.0 - per-BPD JSON spec

Goal: rewrite the NNWW SCv2 BPD Workshop Pack (v2.1, built from older BPD drafts v0.2/v0.3) so that each BPD
chapter matches the LATEST BPD draft. Audience: HCLTech internal team (facilitators and consultants
preparing the workshops). Internal notes, risks and open design points are welcome.

Inputs per BPD (all in this folder):
- `bpdNN.txt`  : text dump of the latest BPD draft (headings with #, tables between [TABLE] and [/TABLE]). This is the MASTER.
- `v21_BPDNN.txt` : the same BPD's section in Workshop Pack v2.1 (old). Use it for structure, IDs and questions to keep.
- `v21_front.txt` : front matter of v2.1 (fit ratings, SAFe conventions, summary, change history).
BPD-10 New Services has no v2.1 section: in v2.1 its process sat in BPD-06 (read `v21_BPD06.txt` for the
New-service process, its workshop and questions, and move them to BPD-10).

Rules
- Latest BPD draft wins over v2.1 on every fact: process list and numbering, chapter titles, case types, configuration
  decisions, FRICE-W, approver, legacy objects, open questions. Do not invent facts. If the draft does not say it, leave it out
  or mark it "[confirm]".
- Process IDs: use the latest BPD draft numbering. Where v2.1 used another number for the same process, give it in `v21_ref`.
- Keep v2.1 IDs where the item still exists: epic EP-NN, feature FE-NN.n / EN-NN, story ST-NN.nnn, question NN.n.
  New items get the next free number in that BPD. BPD-10 uses EP-10, FE-10.n, EN-10, ST-10.nnn, questions 10.n.
  Items that moved (e.g. BPD-06 New-service items to BPD-10) get the new BPD's numbering and `v21_ref` = old ID.
- Questions: keep the v2.1 questions that are still open; reword to match the latest draft; drop ones the draft now answers
  (list them in `answered_since_v21` with the answer and source section); add the draft's open questions (Appendix B / open
  questions / design decisions marked to confirm) that are not yet covered. Every question names its workshop number.
- Workshops: one per chapter or topic as in the draft's process areas, plus a final "playback and sign-off". Give a concrete
  objective, the demo / design content, and the decisions to take (from the draft's design decisions, [confirm] items and
  open questions). Durations in hours (0.5 steps).
- Backlog: one epic per BPD, one business feature per chapter plus one enabler feature (EN-NN) when the BPD has
  developments/integrations; one user story per process; one enabler story per development. BDD acceptance criteria
  (Given / When / Then). Keep v2.1 wording where still right.
- Plain, simple English. Short sentences. No names of other utilities or other clients. NNWW, Avertra MiPortal, Clevest,
  Cityworks, Sentryx, InvoiceCloud, HRSD etc. are fine where the draft names them (they are NNWW's systems/partners).
  Do not name "Cleco_Fiori_Analysis". SEW is decommissioned (MiPortal replaces it).
- Fit rating values exactly one of: "Fit - standard", "Fit - configuration", "Fit + extension / deep link",
  "Fit - S/4 standard (from SCv2)", "Fit - partner system", "Gap - NNWW extension".

JSON shape (write UTF-8, indent 1):
{
 "bpd": "BPD-07",
 "title": "...",                          // from latest draft
 "source": "BPD 07 ... v0.6 (date saved)", // file name + version + saved date from the draft's control table
 "approver": "...", "co_approver": "...", "wave": "...", "forms": "...",
 "overview": ["2-4 short paragraphs: scope, what changed in the design, role of each system"],
 "chapters": [ {"id": "CS-12 or the draft's area id", "title": "...", "summary": "1-3 sentences",
     "processes": [ {"id": "8.3", "v21_ref": "", "name": "...", "sap_delivery": "...", "model_object": "...",
                     "fit": "Fit - configuration", "gap_resolution": "— or dev id + short text", "legacy_replaced": "#36, #38 or —"} ] } ],
 "config_decisions": [ {"topic": "...", "decision": "...", "ref": "CG section / draft section"} ],
 "frice": { "developments": [ {"id": "D5 / G15 / ...", "type": "R/I/C/E/F/W", "name": "...", "description": "...", "status": "...", "effort": "..."} ],
            "legacy": [ {"no": "36", "object": "...", "type": "I", "domain": "...", "disposition": "..."} ] },
 "backlog": { "epic": {"id": "EP-07", "title": "...", "hypothesis": "...", "outcomes": "...", "leading": "...", "mvp": "...", "nfr": "..."},
              "features": [ {"id": "FE-07.1", "type": "Business|Enabler", "feature": "...", "benefit": "...", "ac": "..."} ],
              "stories": [ {"id": "ST-07.001", "feature": "FE-07.1", "ref": "8.3", "story": "As a ..., I want ... so that ...", "ac": "Given ..., when ..., then ... / Given ..."} ] },
 "workshops": [ {"no": 1, "title": "...", "type": "Fit-to-standard demo|Design|Fit-to-standard + design|Playback", "processes": "8.3",
                 "hours": 2, "attendees": "NNWW roles", "objective": "...", "content": "what we demo / walk through",
                 "decisions": ["decision to take", "..."]} ],
 "questions": [ {"q": "07.1", "workshop": 1, "question": "...", "status": "kept|reworded|new|moved", "v21_ref": ""} ],
 "answered_since_v21": [ {"q": "07.6", "answer": "...", "source": "draft section"} ],
 "facilitator_notes": { "open_points": ["..."], "risks": ["..."], "preparation": ["what to prepare / demo data / tenant set-up"] },
 "changes_vs_v21": ["short bullet per material change"]
}
