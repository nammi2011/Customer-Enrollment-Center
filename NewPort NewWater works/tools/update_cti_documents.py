# -*- coding: utf-8 -*-
"""Correct the older CTI documents to the facts of the Phone (CTI) Integration Setup Guide v1.0 (17 December 2026).

Each document is copied to its next version. Only the outdated CTI text, the version labels, the history and
the TDD figure change. Every replacement must be found, otherwise the script stops.
Usage: python tools/update_cti_documents.py
"""
import copy, os, re, tempfile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import _Cell

HERE = os.path.dirname(os.path.abspath(__file__))
SC = os.path.join(os.path.dirname(HERE), "Solution Design", "Service Cloud")
GD = os.path.join(SC, "Gap Designs FDD-TDD")
DAY, AUTHOR = "17 December 2026", "Nammiai"


class Doc:
    def __init__(self, src):
        self.d = Document(src); self.src = src

    def pars(self):
        for p in self.d.paragraphs:
            yield p
        for t in self.d.tables:
            for tc in t._tbl.iter(qn("w:tc")):
                yield from _Cell(tc, t).paragraphs
        for s in self.d.sections:
            for part in (s.header, s.footer):
                yield from part.paragraphs

    def rep(self, old, new, n=1, exact=False):
        """Replace text in n paragraphs (n=None: one or more) and keep the format of the run."""
        hits = 0
        for p in self.pars():
            if (p.text.strip() != old) if exact else (old not in p.text):
                continue
            run = next((r for r in p.runs if old in r.text), None)
            if run is not None:
                run.text = run.text.replace(old, new)
            else:
                full = p.text.replace(old, new)
                p.runs[0].text = full
                for r in p.runs[1:]:
                    r.text = ""
            hits += 1
        assert hits == n or (n is None and hits), (os.path.basename(self.src), old[:70], hits)

    def table(self, *heads):
        for t in self.d.tables:
            if [c.text.strip() for c in t.rows[0].cells][:len(heads)] == list(heads):
                return t
        raise AssertionError(heads)

    @staticmethod
    def put(cell, text):
        p = cell.paragraphs[0]
        if p.runs:
            p.runs[0].text = text
            for r in p.runs[1:]:
                r.text = ""
        else:
            p.add_run(text)

    def add_row(self, t, values, after):
        """Copy the row whose first cell is `after` and place it behind it."""
        row = next(r for r in t.rows if r.cells[0].text.strip() == after)
        new = copy.deepcopy(row._tr); row._tr.addnext(new)
        cells = next(r for r in t.rows if r._tr is new).cells
        for c, v in zip(cells, values):
            self.put(c, v)

    def cell(self, t, key, col, text):
        row = next(r for r in t.rows if r.cells[0].text.strip() == key)
        self.put(row.cells[col], text)

    def picture(self, number, path):
        """Put a new picture into the place of an inline picture and keep its width."""
        shp = self.d.inline_shapes[number]
        rid, _ = self.d.part.get_or_add_image(path)
        shp._inline.graphic.graphicData.pic.blipFill.blip.embed = rid
        from PIL import Image
        w, h = Image.open(path).size
        shp.height = int(shp.width * h / w)

    def save(self, out):
        self.d.save(out); print(os.path.relpath(out, SC))


IDENT = "Finds the customer by the calling number (ANI)"

# ------------------------------------------------------------------ FS SC-I01 v0.2
x = Doc(os.path.join(GD, "FS SC-I01 CTI - Contact-Centre Integration v0.1.docx"))
x.rep("v0.1  |  26 September 2026", f"v0.2  |  {DAY}")
x.rep("Draft v0.1 for functional review", "Draft v0.2 for functional review")
x.add_row(x.table("Version", "Description"), ["0.2", "Customer is found by the calling number; IVR values are shown to the agent and finding the customer with them must be tested; XML or JSON; number format; two new test cases. "
                                              "Basis: Phone (CTI) Integration Setup Guide v1.0", DAY, AUTHOR], "0.1")
x.rep("window.postMessage (JSON)", "window.postMessage. SAP allows XML and JSON; the format is confirmed by test")
t = x.table("Operation", "Business meaning")
x.cell(t, "NOTIFY", 2, "Shows the caller number and the IVR values to the agent. No record is created")
x.cell(t, "ACCEPT", 2, f"{IDENT}, opens the Agent Desktop with the customer and creates the phone call activity")
x.cell(t, "END", 2, "Adds the end time and the RecordingId. The agent selects the call result")
t = x.table("Source field", "Target field")
x.cell(t, "ANI", 2, "Customer identification. Must be sent with + and country code, for example +17575550123 (SAP KBA 3705829)")
x.cell(t, "CustomerID", 2, "Shown to the agent, if the IVR identified the customer")
x.cell(t, "Custom_1", 2, "Shown to the agent. Finding the customer with it is not confirmed (test TC-I01-09)")
x.cell(t, "ExternalID", 2, "One ID for the whole call, the same in every message")
x.cell(t, "ExternalID", 0, "ExternalReferenceID")
x.add_row(t, ["Custom_4", "Language / queue", "Proposal"], "Custom_3")
x.rep("Vendor widget posts events to SCv2 (postMessage JSON)", "Adapter posts events to SCv2 (postMessage, XML or JSON)")
x.rep("NOTIFY: SCv2 identifies customer by ANI / contract account", "NOTIFY: SCv2 shows the caller number and the IVR values")
x.rep("ACCEPT: screen-pop Customer Hub and create interaction", "ACCEPT: SCv2 finds the customer by the calling number, opens the Customer Hub and creates the interaction")
x.rep("Unknown ANI → customer search opens", "Unknown or hidden number → no customer is shown and the agent searches; several customers with the same number → the agent confirms the customer")
x.rep("Contact-centre vendor selection with SCv2 widget support", "Contact-centre platform with an SCv2 adapter (Synqed connector or own adapter D8 for Zoom); phone numbers of the customers with country code")
x.rep("Vendor and adapter availability", "Choice of the adapter; XML or JSON; use of the Call Attached Data setting to find the customer")
t = x.table("ID", "Scenario")
x.add_row(t, ["TC-I01-10", "Number without country code", "ANI sent as 7575550123", "Inbound call", "Adapter sends +17575550123; customer is found", "Positive"], "TC-I01-08")
x.add_row(t, ["TC-I01-09", "IVR account, unknown number", "IVR sets Custom_1; number not in SCv2", "Inbound call", "Account number is shown to the agent. Record whether the customer is found with the setting Call Attached Data", "Positive"], "TC-I01-08")
# test scripts: copy heading and table of TC-I01-08 twice
body = list(x.d.element.body)
head = next(p for p in x.d.paragraphs if p.text.strip() == "TC-I01-08 Widget unavailable")
tbl = head._p.getnext()
assert tbl.tag.endswith("}tbl")
last = tbl.getnext()  # empty line behind the table
from docx.table import Table
from docx.text.paragraph import Paragraph
for tid, name, data, res in (("TC-I01-09", "IVR account, unknown number", "IVR sets Custom_1; number not in SCv2", "Account number is shown; result of the search is recorded"),
                             ("TC-I01-10", "Number without country code", "ANI sent as 7575550123", "Adapter sends +17575550123; customer is found")):
    h2, t2, l2 = copy.deepcopy(head._p), copy.deepcopy(tbl), copy.deepcopy(last)
    last.addnext(h2); h2.addnext(t2); t2.addnext(l2); last = l2
    hp = Paragraph(h2, head._parent); hp.runs[0].text = f"{tid} {name}"
    for r in hp.runs[1:]:
        r.text = ""
    tt = Table(t2, head._parent)
    Doc.put(tt.rows[2].cells[1], f"Prepare test data: {data}"); Doc.put(tt.rows[4].cells[2], res)
x.save(os.path.join(GD, "FS SC-I01 CTI - Contact-Centre Integration v0.2.docx"))

# ------------------------------------------------------------------ TDD SC-I01 v1.1
x = Doc(os.path.join(GD, "Technical Designs", "TDD SC-I01 CTI - Contact-Centre Integration v1.0.docx"))
x.rep("v1.0 draft  |  26 September 2026", f"v1.1 draft  |  {DAY}")
x.rep("CTI / Contact-Centre Integration v0.1", "CTI / Contact-Centre Integration v0.2")
x.rep("FS SC-I01 v0.1", "FS SC-I01 v0.2", exact=True)
x.add_row(x.table("Version", "Description"), ["1.1 draft", "Decision D2 changed: the customer is found by the calling number. IVR values are shown; finding the customer with them must be tested. Payload, setup paths, security entry and figure corrected. "
                                              "Basis: Phone (CTI) Integration Setup Guide v1.0", DAY, AUTHOR], "1.0 draft")
x.rep("window.postMessage (JSON)", "window.postMessage (XML or JSON, confirmed by test UT-I01-05)")
x.rep("Contact-centre platform (vendor TBD; City voice standard Mitel)", "Zoom Contact Center (named in the SOW; City voice standard Mitel)")
t = x.table("ID", "Decision")
x.cell(t, "D2", 1, "Customer is found by the calling number (ANI). IVR values (CustomerID, Custom_1 to Custom_4) are passed on and shown to the agent")
x.cell(t, "D2", 2, "SAP documents the phone number as search field. SAP's CTI guide says that IVR values are displayed as they are. The setting Call Attached Data may also find the customer; this is not documented and is tested (UT-I01-06)")
x.add_row(t, ["D4", "The adapter corrects the number to + and country code and uses one reference ID for the whole call", "SAP KBA 3705829: a caller is not found when the + is missing"], "D3")
t = x.table("Operation", "Business meaning")
x.cell(t, "NOTIFY", 2, "Shows the caller number and the IVR values to the agent. No record is created")
x.cell(t, "ACCEPT", 2, f"{IDENT}, opens the Agent Desktop with the customer and creates the phone call activity")
x.cell(t, "END", 2, "Adds the end time and the RecordingId. The agent selects the call result")
t = x.table("Step", "Component")
x.cell(t, "3", 2, "Show the caller number and the IVR values in the live activity center")
x.cell(t, "4", 2, "ACCEPT: SCv2 searches the number, opens the Customer Hub and creates the phone call activity. No match or several matches: the agent confirms the customer")
x.cell(t, "5", 2, "TRANSFER: context passed with the call; receiving agent's SCv2 receives NOTIFY with the same ExternalReferenceID (SAP shows no example, test it)")
x.cell(t, "6", 2, "END: end time and RecordingId are added; the agent selects the call result")
t = x.table("Connection", "Adapter / protocol")
x.cell(t, "Provider URL", 1, "SCv2 System Settings → CTI → CTI Configuration (same as Agent Desktop → Live Interaction Widget Settings)")
x.cell(t, "Provider URL", 2, "https://[adapter-host]/[page]")
x.cell(t, "Content Security Policy", 1, "SCv2 System Settings → General → Content Security Policy Settings: script source and frame source")
x.cell(t, "Content Security Policy", 2, "[adapter-host]")
x.cell(t, "Channel / queue", 1, "SCv2 CTI Configuration → Channels: type Phone, Identify Customer By = Phone, Active")
t = x.table("Source field", "Target field")
x.cell(t, "ANI", 2, "Customer identification, with + and country code")
x.cell(t, "CustomerID", 2, "Shown to the agent, if the IVR identified the customer")
x.cell(t, "Custom_1", 2, "Shown to the agent; search with it is tested")
x.cell(t, "ExternalID", 2, "One ID for the whole call")
x.cell(t, "ExternalID", 0, "ExternalReferenceID")
x.add_row(t, ["Custom_4", "Language / queue", "Proposal"], "Custom_3")
x.rep("field names per SAP live-activity payload specification – verified in build", "field names as in SAP's guide for third-party CTI providers of 19 August 2026. JSON with the same names is also allowed")
pay = next(t for t in x.d.tables if len(t.rows) == 1 and '"Type": "CALL"' in t.rows[0].cells[0].text).rows[0].cells[0]
xml = ["<payload>", "  <Type>CALL</Type>", "  <EventType>INBOUND</EventType>", "  <Action>NOTIFY</Action>", "  <ANI>+17575550123</ANI>",
       "  <ExternalReferenceID>3f2b6c1e-8d4a-4f7e-9a51-2c0d7e9b4a10</ExternalReferenceID>", "  <CustomerID></CustomerID>", "  <Custom_1>210000045678</Custom_1>",
       "  <Custom_2>BALANCE</Custom_2>", "  <Custom_3>Y</Custom_3>", "  <Custom_4>EN</Custom_4>", "</payload>"]
ps = pay.paragraphs
good = next(r for p in ps[1:] for r in p.runs if r.font.size)
for r in ps[0].runs:
    r.font.name, r.font.size = good.font.name, good.font.size
assert len(ps) >= len(xml)
for i, p in enumerate(ps):
    if i < len(xml):
        p.runs[0].text = xml[i]
        for r in p.runs[1:]:
            r.text = ""
    else:
        p._p.getparent().remove(p._p)
t = x.table("Situation", "Handling")
x.cell(t, "Unknown / ambiguous ANI", 1, "No customer, or several: the agent searches or confirms the customer")
x.cell(t, "Event out of sequence (END before ACCEPT)", 1, "Not described by SAP; tested in build. The adapter sends events in the right order")
x.rep("Unknown ANI → customer search opens", "Unknown or hidden number → the agent searches")
x.rep("Vendor host only in CSP / trusted sites; postMessage origin check in widget", "Only the adapter host in the Content Security Policy; the adapter accepts messages only from the phone system and from the SCv2 address")
t = x.table("Artifact", "Type")
x.cell(t, "Vendor widget", 1, "Synqed connector or own adapter (D8)"); x.cell(t, "Vendor widget", 2, "Translates Zoom Smart Embed events into SAP events")
x.cell(t, "Trusted site / CSP entry", 2, "Adapter host")
t = next(t for t in x.d.tables if len(t.rows) > 1 and t.rows[1].cells[0].text.strip() == "UT-I01-01")
x.cell(t, "UT-I01-02", 2, "Caller number and IVR values are shown; no record is created")
x.cell(t, "UT-I01-03", 2, "Customer is found by the number; activity is created and completed with RecordingId")
x.add_row(t, ["UT-I01-06", "Call Attached Data = Custom 1, with a business partner and then a contract account in Custom_1", "Record whether the customer is found, and with which value"], "UT-I01-04")
x.add_row(t, ["UT-I01-05", "Same events once as XML and once as JSON, with ACCEPT", "Record which format works. Spadoom, a consulting company, reports that only XML, NOTIFY and END work"], "UT-I01-04")
for row in t.rows:
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
x.rep("TC-I01-08 and scripts are in FS SC-I01 and NNWW_SCv2_Interface_Test_Scripts_v1.0.xlsx", "TC-I01-10 and scripts are in FS SC-I01 v0.2")
x.rep("Contact-centre vendor and adapter availability for SCv2", "Choice of the adapter for Zoom: Synqed connector or own adapter (D8)")
for p in [p for p in x.d.paragraphs if p.text.strip() == "Vendor and adapter availability"]:
    p._p.getparent().remove(p._p)
src = open(os.path.join(HERE, "build_nnww_scv2_interface_tdd.py"), encoding="utf-8").read()
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
ff = os.path.join(HERE, "build_nnww_scv2_solution_design_figures.py")
fs = open(ff, encoding="utf-8").read()
FG = {"__file__": ff}
exec(compile(fs[:fs.index("# ---------------------------------------------------------------- Figure 1")], ff, "exec"), FG)
ns = {"FG": FG, "plt": plt}
a = src.index("def flow_figure"); b = src.index("# ==================================================================", a)
exec(compile(src[a:b], "fig", "exec"), ns)
fig = os.path.join(tempfile.gettempdir(), "fig_tdd_sc_i01_v11.png")
ns["flow_figure"]("SC-I01", "CTI / Contact-Centre Integration",
                  [("Zoom Contact Center", "IVR, queues, agents\nRecording\nSmart Embed", "ext"), ("CTI adapter", "Synqed or own (D8)\nFrame in SCv2\nNumber with + and\ncountry code", "ext"),
                   ("SCv2 agent desktop", "Shows IVR values\nFinds customer by\ncalling number\nOpens Customer Hub\nPhone call activity", "scv2")],
                  [(0, 1, "Zoom events", True), (1, 2, "postMessage", True)], fig)
assert len(x.d.inline_shapes) == 2, len(x.d.inline_shapes)
x.picture(1, fig)
x.save(os.path.join(GD, "Technical Designs", "TDD SC-I01 CTI - Contact-Centre Integration v1.1.docx"))

# ------------------------------------------------------------------ D8 FDD / TDD v1.2 (aliased document: no client name)
x = Doc(os.path.join(GD, "Utility_Client_SCv2_D8_FDD_TDD_v1.1.docx"))
x.add_row(x.table("Version", "Description"), ["1.2", "Caller identification corrected: the customer is found by the calling number; IVR values are shown to the agent and finding the customer with them must be tested. "
                                              "Connector option from the Zoom Marketplace added. Basis: Phone (CTI) integration setup guide v1.0", DAY, "Integrator"], "1.1")
for p in x.pars():
    if re.search(r"\bv1\.1\b", p.text) and p.text.strip() not in ("",) and "Inventory" not in p.text:
        for r in p.runs:
            new_text = re.sub(r"\bv1\.1\b", "v1.2", r.text).replace("11 December 2026", DAY)
            if new_text != r.text:  # do not touch runs that hold the page number field
                r.text = new_text
x.cell(x.table("Item", "Detail"), "Needed?", 1, "Required only if Zoom has no delivered SvC V2 adapter and the Synqed connector from the Zoom Marketplace is not chosen or fails its demonstration")
t = x.table("ID", "Rule")
x.cell(t, "BR-01", 1, "Find the customer by the calling number, sent with + and country code. Show the business partner and contract account from the IVR to the agent; finding the customer with them is tested. "
                      "Several customers with the same number: the agent confirms the customer")
x.rep("No match", "No match or hidden number", exact=True)
x.cell(x.table("ID", "Scenario"), "AT-01", 2, "Caller number and contract account are shown; the customer with this number opens; activity with start time")
x.rep("1. Notify: show caller number and context", "1. Notify: correct the number to + and country code; show caller number and context; no record is created")
x.rep("2. Accept: create the activity, find the customer, open the Customer Hub", "2. Accept: create the activity, find the customer by the calling number, open the Customer Hub")
t = x.table("Source", "Target")
x.cell(t, "ANI", 2, "With + and country code; used to find the customer"); x.cell(t, "CustomerID", 2, "If identified by the IVR; shown to the agent")
x.cell(t, "Custom_1", 2, "Shown to the agent; search with it is tested")
t = next(t for t in x.d.tables if len(t.rows) > 1 and t.rows[1].cells[0].text.strip() == "UT-01")
x.cell(t, "UT-01", 1, "Screen-pop by number and by shared number; business partner and contract account from the IVR with the setting Call Attached Data")
x.cell(t, "UT-01", 2, "Number: right customer, or the agent confirms. IVR values: record whether the customer is found")
x.cell(t, "UT-02", 1, "Accept, transfer and end, as XML and as JSON"); x.cell(t, "UT-02", 2, "Activity complete; working format recorded")
x.rep("Zoom domain in the content security policy", "adapter domain in the content security policy")
x.save(os.path.join(GD, "Utility_Client_SCv2_D8_FDD_TDD_v1.2.docx"))

# ------------------------------------------------------------------ Configuration Reference v1.22
x = Doc(os.path.join(SC, "Service Cloud V2 System Settings - Configuration Reference v1.21.docx"))
x.rep("Version 1.21 · 2026-12-16", "Version 1.22 · 2026-12-17")
x.rep("Configuration Reference v1.21", "Configuration Reference v1.22", None)
x.rep("(same content; the workbook adds", "(same content except the corrections of v1.20 to v1.22; the workbook adds")
CSP = "add the provider domain as a script source."
x.rep(CSP, "add the provider domain as a script source. Add it as a frame source too, because other providers ask for it.")
x.rep("6) Agree with the provider which call data is passed (ANI, DNIS, IVR-collected contract account or premise) and configure caller identification and screen-pop in Agent Desktop settings.", "6) Agree with the provider which call data is passed. The number (ANI) must have + and the country code, for example +17575550123 (KBA 3705829). "
      "IVR values such as the contract account are shown to the agent. Then configure caller identification and screen-pop in Agent Desktop settings (S185, S187).")
x.rep("5) Map the provider's channel IDs to these channel types.", "5) Map the provider's channel IDs to these channel types. Under Customer Identification Settings, the field Call Attached Data (CAD) can be set to a value such as Custom 1. "
      "SAP's guides do not say which value it expects; test it.")
x.rep("How an incoming call/chat is matched to a customer (phone, email, contract account, premise).", "Which record types are searched and shown when a call or chat arrives.")
x.rep("1) Define the lookup sequence with the CTI/IVR team: ANI phone number -> account/individual customer/contact; IVR-collected contract account or premise ID -> customer.",
      "1) Plan with the calling number (ANI) as the way to find the customer.")
x.rep(" and set the identification fields and sequence offered in the tenant.", ". The screen lists record types with the switch Show in Search Results: Account, Contact, Individual Customer, Employee, Supplier, Supplier Contact and Lead. "
      "Leave the customer types on and switch off the others if they are not needed. The screen has no search sequence.")
x.rep("Lookup sequence, Identify Customer By, CAD fields", "Entity Name, Show in Search Results, Identify Customer By, CAD fields")
x.rep("Add contract account / premise lookups so IVR-collected data identifies the customer.", "Correct the phone numbers before go-live. Finding the customer with a contract account or premise from the IVR is not confirmed; test it.")
x.rep("The match field is set per channel in Identify Customer By, under Live Interaction Widget Settings (S185).", "The match field is set per channel in Identify Customer By, under Live Interaction Widget Settings (S185). "
      "The number must be sent with + and the country code; otherwise the caller may not be found (KBA 3705829).")
x.rep("Any other use of them needs a custom extension (guide p.432-433).", "Any other use of them needs a custom extension (guide p.432-433). The settings screen also has a field Call Attached Data under Customer Identification Settings; its use is not described, so test it.")
t = next(t for t in x.d.tables if t.rows[0].cells[0].text.strip() == "Decision or test" and any("Call-attached data" == r.cells[0].text.strip() for r in t.rows))
x.cell(t, "Call-attached data", 1, "Which IVR values the vendor sends (BP, contract account), where they display, and whether the Call Attached Data setting finds the customer")
old = next(p for p in x.d.paragraphs if p.text.startswith("v1.21 correction:"))
new = copy.deepcopy(old._p)
next(p for p in x.d.paragraphs if p.text.startswith("Call-attached data. The widget"))._p.addnext(new)
np_ = Paragraph(new, old._parent)
np_.runs[0].text = ("v1.22 correction: phone integration (S063, S185, S187 and the Agent Desktop chapters). The caller is found by the calling number, sent with + and the country code. The screen Caller Identification Configuration "
                    "switches record types on or off; it has no search sequence. Values from the IVR are shown to the agent; finding the customer with them is not confirmed and must be tested. "
                    "Sources: SAP guide for third-party CTI providers of 19 August 2026, SAP KBA 3705829. Detailed steps: NNWW SCv2 Phone (CTI) Integration Setup Guide v1.0.")
for r_ in np_.runs[1:]:
    r_.text = ""
x.save(os.path.join(SC, "Service Cloud V2 System Settings - Configuration Reference v1.22.docx"))
