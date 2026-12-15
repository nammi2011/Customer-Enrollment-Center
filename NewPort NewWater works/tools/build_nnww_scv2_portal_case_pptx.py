# -*- coding: utf-8 -*-
"""PowerPoint version of the design 'Portal Contract Requests with Case Management' v1.0 (Word).

Diagrams come from nnww_scv2_portal_case_figures.py and are drawn as native, editable shapes. Theme, layouts, canvas and
helpers come from build_uc_application_architecture_pptx.py. Usage: python build_nnww_scv2_portal_case_pptx.py
"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Emu, Inches, Pt
import build_uc_application_architecture_pptx as PB
import nnww_scv2_portal_case_figures as F
from uc_application_architecture_figures import C

OUT = os.path.join(PB.ROOT, "Solution Design", "Service Cloud", "Latest Docs", "NNWW_SCv2_Portal_Contract_Requests_with_Case_Management_v1.0.pptx")
TITLE = "Portal Contract Requests with Case Management"


class Canvas(PB.PptCanvas):
    def rect(self, x, y, w, h, ec, fc):
        b = self.s.shapes.add_shape(MSO_SHAPE.RECTANGLE, self.X(x), self.Y(y + h), Emu(int(w * self.sx * 914400)), Emu(int(h * self.sy * 914400)))
        b.shadow.inherit = False; b.fill.solid(); b.fill.fore_color.rgb = PB.rgb(fc); b.line.color.rgb = PB.rgb(ec); b.line.width = Pt(0.75)
        b.name = "Box" if w < 20 else "Lane"
        self.frame(b.text_frame, MSO_ANCHOR.MIDDLE, 0.05, 0.02)
        if w < 20:
            self.boxes[(x, y, w, h)] = b


def card(s, x, y, w, h, title, lines, kind, size=16):
    b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)); b.name = title
    b.adjustments[0] = 0.04; b.shadow.inherit = False; b.fill.solid(); b.fill.fore_color.rgb = PB.rgb(C[kind][1]); b.line.color.rgb = PB.rgb(C[kind][0]); b.line.width = Pt(1.5)
    PB.PptCanvas.frame(b.text_frame, MSO_ANCHOR.TOP, 0.2, 0.15)
    for i, t in enumerate([title] + lines):
        p = b.text_frame.paragraphs[0] if i == 0 else b.text_frame.add_paragraph()
        p.alignment = PB.PP_ALIGN.LEFT; p.space_after = Pt(8); PB.PptCanvas.run(p, t, size + 4 if i == 0 else size, i == 0, "#1C1F1D")


def line(s, y, text, size=16, bold=False):
    tb = s.shapes.add_textbox(Inches(0.6), Inches(y), Inches(12.1), Inches(0.5)); tb.name = "Text: " + text[:25]
    PB.PptCanvas.frame(tb.text_frame, MSO_ANCHOR.TOP); PB.PptCanvas.run(tb.text_frame.paragraphs[0], text, size, bold, "#1C1F1D")


PB.TITLE = TITLE
prs = PB.base(keep=(0,))
for l in prs.slide_layouts:  # footer of the layouts
    for x in l.shapes:
        if x.has_text_frame and x.text_frame.text == "Utility Client  |  " + TITLE:
            x.text_frame.paragraphs[0].runs[0].text = "NNWW  |  " + TITLE
prs.core_properties.subject = "Presentation version of the design document v1.0"
s = prs.slides[0]
for x, t in zip([x for x in s.shapes if x.has_text_frame and x.text_frame.text.strip()],
                ("Portal Contract Requests", "How Case Management supports move-in, move-out, transfer and contract changes from the customer portal", "NNWW  |  Draft  |  " + PB.DATE)):
    x.text_frame.paragraphs[0].runs[0].text = t
PB.notes(s, "Presentation version of the design document 'Portal Contract Requests with Case Management' v1.0. The document has the field mapping, the error handling and the 19 test cases.")
new = lambda t: PB.new_slide(prs, t, True)

s = new("Normal portal requests should finish without staff; a case handles the rest")
for i, (t, l, k) in enumerate((("1. Automatic", ["All rules in S/4HANA pass.", "S/4HANA creates or changes the contract.", "No case."], "p1"),
                               ("2. Review first", ["A person must check a document or approve.", "A case opens before anything changes in S/4HANA.", "New build G15, needs agreement."], "p2"),
                               ("3. Failed", ["The check passed, but S/4HANA could not finish.", "A case opens with the error and an agent corrects it.", "Already designed (D4)."], "p3"))):
    card(s, 0.6 + i * 4.1, 1.25, 3.9, 3.0, t, l, k)
line(s, 4.6, "S/4HANA stays the owner of the contract. The case tracks the work around it.", 18, True)
line(s, 5.15, "Closing a case never changes a contract by itself. We ask you to agree the review path as a change request.")
PB.notes(s, "Contract means the utility service contract in S/4HANA for water, sewer or solid waste. The Statement of Work excludes custom integrations unless they are agreed, so path 2 needs a decision.")

s = new("For moves, the check in S/4HANA decides which path a request takes")
F.paths(None, Canvas(s, 70.8, 42.5, 1.5, x0=0.6, w=12.1, y0=1.15, y1=6.85, font=1.95))
PB.notes(s, "Every move request first runs as a dry run: S/4HANA checks it and saves nothing. The rules are the same ones the agents use. Rate changes, name changes, new connections and requests from unknown persons go directly to path 2.")

s = new("Normal moves are automatic; exceptions and changes go to a review")
PB.table(s, ["Customer request", "Path", "Case type", "Why a person is needed"], [
    ["Normal move-in, move-out, transfer", "1", "None", "–"],
    ["Change or cancel a future move", "1", "None", "–"],
    ["Move already billed, or dated too far back", "2", "ZMOV Move exception", "Correction or approval"],
    ["Someone is still active at the address", "2", "ZMOV Move exception", "Proof of tenancy or ownership"],
    ["Landlord, hydrant, bankruptcy, deceased", "2", "ZMOV Move exception", "Handled in S/4HANA from the case"],
    ["Deposit waiver, rate category change", "2", "ZMOV Move exception", "Approval or eligibility check"],
    ["Name change", "2", "ZACC Account maintenance", "Proof of the new name"],
    ["New connection, meter size change", "2", "ZNSV New service", "Engineering review"],
    ["Passed the check but not completed", "3", "ZMOV Move exception", "Error in S/4HANA"]],
    [4.4, 0.8, 3.2, 3.7], top=1.15, size=14, rowh=0.55)
PB.notes(s, "A person who has never been a customer also starts with a review until the client decides otherwise. Simple rate changes can become automatic later.")

s = new("Review path: the customer follows the status, the agent makes the change")
F.swim(None, Canvas(s, 71.2, 41.2, 1.2, x0=0.7, w=12.1, y0=1.1, y1=6.9, font=1.85))
PB.notes(s, "The contract changes only in step 11, after the agent starts the move or rate change in step 10. S/4HANA checks the request again at that moment. Landlord, hydrant and bankruptcy moves are done in the S/4HANA app opened from the case.")

s = new("Case setup: three existing case types, two new categories, eight new fields")
PB.table(s, ["Case type", "Steps", "Team", "Service level"], [
    ["ZMOV Move exception", "Review, approve if needed, start the change, confirm", "Customer Service Center; rate changes proposed for Billing", "Standard"],
    ["ZACC Account maintenance", "Check the proof, update the customer, confirm", "Customer Service Center", "Standard"],
    ["ZNSV New service", "Check size and plans, engineering review, order, confirm", "Engineering / New Service", "Field"]],
    [2.9, 4.5, 3.3, 1.4], top=1.15, size=14, rowh=0.68)
for i, (t, l) in enumerate((("New", ["Source \"Portal\"", "Categories: change a move, change a rate", "Fields such as request number and result"]),
                            ("Reused", ["Document types for ownership and legal proof", "Approvals: deposit waiver, backdated move", "Planned e-mail templates where they fit"]),
                            ("Proposed times", ["First response: 1 business day", "Solution: 5 business days", "Urgent if the move is 2 business days away or less"]))):
    card(s, 0.6 + i * 4.1, 4.2, 3.9, 2.45, t, l, ("new", "keep", "ext")[i], 14)
PB.notes(s, "Standard service level is SL-STD, field is SL-FLD. Categories can only be assigned while a case type is in draft, so they must be agreed before ZMOV is activated. The eight fields are listed in section 6.3 of the document.")

s = new("The portal shows six simple texts instead of internal case statuses")
F.status(None, Canvas(s, 70.8, 17.4, 0.6, x0=0.6, w=12.1, y0=1.15, y1=3.75, font=1.9))
PB.table(s, ["Portal text", "What it means for the customer"], [
    ["Received / In review", "We have your request and are working on it. No action needed"],
    ["We need something from you", "Please add a document or answer a question"],
    ["Completed", "The contract is created or changed"],
    ["Not approved", "The reason, and how to contact us"],
    ["Cancelled", "The request was withdrawn or was a duplicate"]], [3.9, 8.2], top=4.05, size=14, rowh=0.43)
PB.notes(s, "The codes in the boxes are the case statuses behind each text. Notes, approval comments and the reason for a review are never shown if they concern another person.")

s = new("The portal always gets a clear answer, and no request is processed twice")
PB.table(s, ["Situation", "Message to the customer", "Case"], [
    ["Finished", "Done, with the confirmation number", "No"],
    ["Review needed", "We received your request and will review it", "Yes (G15)"],
    ["Field missing or wrong", "Please correct the marked field", "No"],
    ["S/4HANA did not finish", "We are looking into your request", "Yes (D4)"],
    ["S/4HANA not available", "Please try again later. Nothing was saved", "No"]], [3.6, 6.7, 1.8], top=1.15, size=15, rowh=0.56)
card(s, 0.6, 4.85, 5.95, 1.35, "One request, one case", ["The request number stops duplicates. A repeated request gets the first answer again."], "keep", 14)
card(s, 6.75, 4.85, 5.95, 1.35, "One interface for every portal", ["Each portal has its own login. A second portal needs no new design."], "keep", 14)
PB.notes(s, "This changes the earlier SEW design, which returned an error and opened a case for every rule that did not pass. If Service Cloud V2 is not available, the request waits in a queue. D4 needs a small addition to check the portal request number.")

s = new("Recommended: build the full review path, with e-mail as the fallback")
PB.table(s, ["Option", "What you get", "What is missing", "Development"], [
    ["A. Full review path (recommended)", "Case with data and documents, status on the portal, no duplicates", "–", "G15: 13 to 19 person-days"],
    ["B. E-mail from the portal", "A structured e-mail opens a case with the attachments", "No status on the portal; agent fills in the type and fields; duplicates possible", "None in Service Cloud V2, small change at the portal"],
    ["C. No review path", "Automatic and failed requests only", "Customers must call for everything else", "None"]],
    [2.7, 3.6, 3.3, 2.5], top=1.15, size=15, rowh=1.0)
line(s, 5.6, "Option B can be used at go-live and replaced by option A later. The case setup stays the same.", 16, True)
line(s, 6.1, "Effort is our indicative estimate (±30 %) for build and unit test. Work at the portal supplier and in S/4HANA is not included.", 14)
PB.notes(s, "G15 is a proposed number. It is not on the master development list and is not approved. The estimate was made by comparison with D4, D5 and D7. Integration and user testing are also not included.")

s = new("Five decisions are needed before the build starts")
PB.table(s, ["No.", "Decision", "Our recommendation", "Who"], [
    ["1", "Which requests may finish without staff?", "Normal moves only; rate changes start with a review", "Customer Service"],
    ["2", "Is the custom integration G15 agreed?", "Yes, as a change request; option B until then", "Project sponsor"],
    ["3", "Can a new customer complete a move-in online?", "Review first at go-live", "Customer Service, Credit"],
    ["4", "Who approves rate changes, and which team handles them?", "Billing team; billing supervisor for exceptions", "Billing"],
    ["5", "How old may a move date be, and when is an unanswered request cancelled?", "Date limit in BPD 02; reminder after 5 and cancel after 10 more business days", "Customer Service"]],
    [0.7, 4.6, 4.6, 2.2], top=1.15, size=15, rowh=0.85)
PB.notes(s, "Decisions 1 and 2 matter most. Without decision 2 the build cannot start.")

s = new("Open points to confirm before we finish the design")
PB.table(s, ["No.", "Question", "Who answers"], [
    ["1", "May a portal call the move services that SAP delivers for Service Cloud V2?", "SAP"],
    ["2", "Can the portal upload documents and show a request status?", "SEW or the other portal supplier"],
    ["3", "Which other portal is meant, and does it support the same interface?", "NNWW IT"],
    ["4", "Do the case and document interfaces support this use, and does routing run for these cases?", "Integration team, in the D4 prototype"],
    ["5", "How many portal requests are there per month, by type?", "NNWW, from the current portal"]],
    [0.7, 7.6, 3.8], top=1.15, size=15, rowh=0.8)
PB.notes(s, "Point 1 is the most important one. The direct connection from the portal to S/4HANA depends on it.")
def keep(tf):  # no line break inside e-mail and person-days
    for p in tf.paragraphs:
        for r in p.runs:
            r.text = r.text.replace("e-mail", "e\u2011mail").replace("person-days", "person\u2011days")


for s in prs.slides:
    for x in s.shapes:
        if x.has_text_frame:
            keep(x.text_frame)
        elif x.has_table:
            for r in x.table.rows:
                for c in r.cells:
                    keep(c.text_frame)
prs.save(OUT); print(OUT, len(prs.slides))
