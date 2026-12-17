# -*- coding: utf-8 -*-
"""Word guide and Excel checklist: phone (CTI) integration with caller screen pop in SAP Service Cloud V2.
Usage: python tools/build_nnww_scv2_cti_setup_guide.py
"""
import os
import tempfile
from docx import Document
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
OUT = os.path.join(DIR, "NNWW_SCv2_CTI_Phone_Integration_Setup_Guide_v1.0.docx")
XLS = os.path.join(DIR, "NNWW_SCv2_CTI_Phone_Integration_Checklist_v1.0.xlsx")
SHOTS = os.path.join(DIR, "Utility_Client_SCv2_Configuration_Guide_v1.4.docx")
DATE = "17 December 2026"
TMP = tempfile.gettempdir()

CITY, ZOOM, SC, DATA, INT, KEY = "City IT", "Zoom administrator", "Service Cloud admin", "Data migration team", "Integration team", "Customer Service"

CHECKLIST = [
    ("1 Decide and buy", [
        ("Choose the adapter: Synqed connector or own adapter (section 2)", CITY),
        ("Zoom Contact Center licence is in place, with the Smart Embed module", CITY),
        ("Synqed has shown the voice screen pop in a Service Cloud V2 test tenant (only for option A)", INT),
        ("Development D8 is agreed as a change (only for option B)", CITY),
        ("Zoom test account with test phone numbers is available", ZOOM),
        ("Rule for checking the caller's identity is approved", KEY),
        ("One layout for the IVR data fields is agreed (section 8)", INT),
    ]),
    ("2 Customer data", [
        ("Customers are replicated from S/4HANA to Service Cloud V2", DATA),
        ("All phone and mobile numbers have the country code, for example +17575550123", DATA),
        ("Customers without a phone number are counted and reported", DATA),
        ("Numbers used by more than one customer are reviewed", DATA),
        ("Test numbers such as 999-999-9999 are removed", DATA),
    ]),
    ("3 Zoom", [
        ("Queues, skills and agents are set up, and a test call reaches an agent", ZOOM),
        ("Smart Embed is set up and the domain of the adapter is approved", ZOOM),
        ("Caller number is sent to the agent on inbound calls", ZOOM),
        ("IVR variables are set to display in the desktop client", ZOOM),
        ("Single sign-on to Zoom works for agents", CITY),
        ("Recording stops while a customer gives card data", ZOOM),
    ]),
    ("4 Adapter", [
        ("Adapter is installed or deployed, and its address opens in Chrome and Edge", INT),
        ("Adapter sends the number with + and country code, without spaces or dashes", INT),
        ("Notify, Accept and End events arrive in Service Cloud V2", INT),
        ("One reference ID is used for the whole call", INT),
        ("Adapter accepts events only from Zoom and from the Service Cloud V2 address", INT),
    ]),
    ("5 Service Cloud V2", [
        ("Agent role has the CTI, Phone Call and Agent Desktop services and apps", SC),
        ("Administrator role has the CTI administration app", SC),
        ("Provider name, ID and URL are saved, and the provider is switched on", SC),
        ("Phone channel is active and Identify Customer By is set to Phone", SC),
        ("Domain of the adapter is in the Content Security Policy", SC),
        ("Agent Desktop opens by itself and inbound activities are created", SC),
        ("Caller Identification shows Individual Customer, Account and Contact", SC),
        ("Call results are maintained", SC),
        ("Calls are visible on the timeline", SC),
    ]),
    ("6 Test and go-live", [
        ("All tests in section 9 are passed", KEY),
        ("Test with real headsets, browsers and network of the contact centre is passed", CITY),
        ("Agents are trained, including several matches and no match", KEY),
        ("Agents know how to work when the widget is down", KEY),
        ("Production has its own adapter address, provider entry and security entry", SC),
        ("Support contacts for Zoom, the adapter and SAP are written down", CITY),
        ("First live calls are watched by the project team", INT),
    ]),
]

TESTS = [
    ("T01", "Call from a number that belongs to one customer", "The notice appears. After the agent answers, Agent Desktop opens with this customer"),
    ("T02", "Look at the customer's timeline after T01", "The phone call is there with start and end time"),
    ("T03", "Call from a mobile number of the customer", "Same customer is found"),
    ("T04", "Call from a number used by three customers", "The agent can choose. The system does not pick one by itself"),
    ("T05", "Call from a number that is not in the system", "No customer is shown. The agent can search by name, address or contract account"),
    ("T06", "Call with a hidden number", "No wrong customer is shown. The agent searches"),
    ("T07", "Same customer, number sent without +1", "Record the result. The adapter must correct the format"),
    ("T08", "Caller typed the contract account in the IVR and calls from an unknown number", "Record which value finds the customer: business partner or contract account"),
    ("T09", "Agent opens the wrong customer and selects Wrong Customer?", "The correct customer can be chosen and the call moves to that customer"),
    ("T10", "Transfer to a second agent", "The second agent sees the same customer and IVR data"),
    ("T11", "Agent selects a phone number to call a customer", "Zoom starts the call"),
    ("T12", "Caller hangs up before the agent answers", "No phone call activity is created"),
    ("T13", "Two calls, one after the other", "The first call is closed and no old notice stays on the screen"),
    ("T14", "User without the CTI service signs in", "The widget is not shown"),
    ("T15", "Adapter or Zoom is not available", "Service Cloud V2 works. The agent records the call by hand"),
    ("T16", "Send the events once as XML and once as JSON", "Record which format works. Use that one"),
]


def figure():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    plt.rcParams["font.family"] = "Segoe UI"
    fig, ax = plt.subplots(figsize=(10, 4.5), dpi=200)
    ax.set_xlim(0, 100); ax.set_ylim(0, 45); ax.axis("off")

    def box(x, y, w, h, head, text, fill, ink="white"):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.2", fc=fill, ec="#0F5132", lw=1.2))
        ax.text(x + w / 2, y + h - 2.8, head, ha="center", va="center", fontsize=11, fontweight="bold", color=ink)
        ax.text(x + w / 2, y + (h - 4.4) / 2, text, ha="center", va="center", fontsize=8.8, color=ink, linespacing=1.35)

    def arrow(a, b, label=None, at=None):
        ax.annotate("", xy=b, xytext=a, arrowprops=dict(arrowstyle="-|>", color="#0F5132", lw=1.6, mutation_scale=14))
        if label:
            ax.text(*at, label, ha="center", va="center", fontsize=8.6, color="black", linespacing=1.3)

    box(0.5, 27, 17, 16, "Customer", "Calls the\ncontact centre", "#EEF6F0", "black")
    box(26.5, 27, 20, 16, "Zoom", "Menu, queue and\nfree agent", "#1B8A4C")
    box(55.5, 27, 17, 16, "Adapter", "Translates Zoom\nevents for SAP", "#B45309")
    box(82, 27, 17.5, 16, "Service Cloud V2", "Finds the customer\nby phone number", "#0F5132")
    arrow((17.8, 35), (26.2, 35), "1  Call", (22, 37.2))
    arrow((46.8, 35), (55.2, 35), "2  Ringing", (51, 37.2))
    arrow((72.8, 35), (81.7, 35), "3  Number", (77.2, 37.2))
    box(55.5, 1, 44, 15, "Agent screen (Agent Desktop)", "Customer details, contract accounts,\ncases and timeline", "#1B8A4C")
    arrow((90.7, 26.7), (90.7, 16.3)); ax.text(89.3, 21.5, "4  Agent answers: customer opens", ha="right", va="center", fontsize=8.6)
    box(0.5, 1, 46, 15, "SAP S/4HANA", "Business partner with phone numbers.\nCopied to Service Cloud V2 before any call", "#EEF6F0", "black")
    arrow((46.8, 8.5), (55.2, 8.5))
    p = os.path.join(TMP, "cti_flow.png")
    fig.savefig(p, bbox_inches="tight", pad_inches=0.05); plt.close(fig)
    return p


def screens():
    """Take the two SAP training-tenant screens from the Configuration Guide v1.4."""
    doc = Document(SHOTS); ps = doc.paragraphs; res = {}
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
    for i, p in enumerate(ps):
        for key, start in (("widget", "Figure – Live Interaction Widgets"), ("caller", "Figure – Caller Identification")):
            if p.text.startswith(start):
                blip = next(ps[i - 1]._p.iter(ns))
                f = os.path.join(TMP, f"cti_{key}.png")
                with open(f, "wb") as h:
                    h.write(doc.part.related_parts[blip.get(rel)].blob)
                res[key] = f
    return res


d = BrandedDoc("NNWW – Phone (CTI) Integration Setup Guide", f"Version 1.0  |  {DATE}")


def table(*a, keep=False, **k):
    t = d.table(*a, **k)
    if keep:  # keep a short table on one page
        for r in t.rows[:-1]:
            for c in r.cells:
                c.paragraphs[0].paragraph_format.keep_with_next = True
    for r in t.rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    return t


def steps(prefix, rows):
    table(["Step", "What to do", "Check"], [(f"{prefix}{i}", a, b) for i, (a, b) in enumerate(rows, 1)], [0.5, 4.5, 2.05], size=8.5)


d.title("Phone (CTI) Integration", "How to show the customer's details when an existing customer calls, with setup steps and checklist",
        f"Newport News Waterworks  |  Version 1.0  |  {DATE}")
d.h("1. Short answer")
d.body("Yes, an adapter is needed. SAP Service Cloud V2 has no phone system of its own. It needs a small program, the CTI adapter (also called widget), "
       "that passes the call from the phone system to the agent's screen.")
table(["Question", "Answer"], [
    ("Do we need an adapter?", "Yes. Zoom Contact Center is named in the SOW, and we found no adapter made by Zoom or SAP for Service Cloud V2. Section 2 shows the two options."),
    ("Do we need a new interface in Integration Suite?", "Not for the caller screen. The adapter and Service Cloud V2 talk inside the agent's browser."),
    ("Do we need a new S/4HANA interface?", "No. The normal customer replication is enough, if the phone numbers are correct."),
    ("How is the customer found?", "By the calling number. Service Cloud V2 compares it with the phone numbers of its customers."),
    ("When do the details open?", "The agent sees a notice while the phone rings. The customer opens when the agent answers."),
    ("Is there extra work for IVR self-service?", "Yes, but it is a separate topic: the IVR reads S/4HANA through Integration Suite (SC-I02)."),
], [2.35, 4.7], size=8.5)
d.figure(figure(), "From the call to the customer screen. The adapter is the part that is missing today", 6.7)
d.body("The steps follow SAP's guides and were not tested in a tenant yet. Section 10 lists what must be tested or confirmed.")

d.h("2. Which adapter")
table(["", "A: Synqed connector", "B: own adapter (D8)"], [
    ("What it is", "Product from the Zoom Marketplace. It sits between Zoom Smart Embed and SAP", "Small web page that we build. It contains Zoom Smart Embed and translates the events"),
    ("Service Cloud V2", "Named in the vendor's listing", "Built to SAP's CTI guide"),
    ("Functions", "Screen pop, click to call, and notes and wrap-up codes in both systems", "Only what we build"),
    ("Cost", "List price on AWS Marketplace: 179.88 USD for each named user for 12 months. Deployment services are extra", "8 to 15 days in the Development Build Tracker, plus hosting and support"),
    ("Not known yet", "How it finds the caller, IVR data, recording link, references for V2", "Microphone inside the SAP screen, recording link"),
    ("Approval", "City accepts a third-party product", "D8 is outside the agreed scope. It needs a change"),
], [1.25, 2.9, 2.9], size=8.5)
d.body("Ask Synqed for a demonstration in a Service Cloud V2 test tenant first. Build D8 only if the demonstration fails tests T01 to T08. "
       "Both options need a Zoom Contact Center licence and the Smart Embed module.", "Recommendation.")
d.body("Ask Zoom once more whether it plans its own adapter (question ZQ01). If the City chooses another phone system, only parts B and C change. SAP names Sinch, Genesys, ComBox and Amazon Connect as providers.", "Before you decide.")

d.h("3. Before you start")
for a, b in (
        ("Zoom.", "Contact Center licence, Smart Embed module, administrator, and a test account with test numbers."),
        ("Service Cloud V2.", "Test tenant, administrator, and customers replicated from S/4HANA."),
        ("Browser.", "Google Chrome or Microsoft Edge. Smart Embed supports only these two."),
        ("Identity rule.", "A phone number does not prove who is calling. Numbers are shared, reassigned and can be faked. The agent checks the identity before giving any account information."),
        ("Values.", "Write down the address (URL) of the adapter and its domain. They are needed in steps D3 and D6.")):
    d.bullet(b, a)

d.h("4. Part A: prepare the phone numbers")
d.body("This part decides if the screen pop works. SAP KBA 3705829 describes callers who were not found although the number was in the system. The number sent by the phone system had no + and country code.")
steps("A", [
    ("List the phone and mobile numbers of all active business partners in S/4HANA, with the country of each number.", "Number of customers without a phone is known"),
    ("Correct numbers that are not valid: too short, area code missing, test numbers, text in the field.", "Only valid US numbers with 10 digits are left"),
    ("Set the country US for each number, so that the number gets the country code +1.", "Sample shows +1 757 555 0123"),
    ("Replicate a sample and look at the numbers in Service Cloud V2, for phone and for mobile.", "Same number, with country code"),
    ("List numbers that belong to more than one customer, for example landlords and property managers. Decide with Customer Service which to keep.", "List is reviewed"),
    ("Agree who corrects a wrong number after go-live. S/4HANA is the leading system.", "Rule is written down"),
])
table(["Number as sent", "What the adapter must send", "Note"], [
    ("7575550123", "+17575550123", "Add +1 to a 10-digit US number"),
    ("17575550123", "+17575550123", "Add +"),
    ("(757) 555-0123", "+17575550123", "Remove brackets, spaces and dashes"),
    ("anonymous, or empty", "No number", "The agent searches by hand"),
], [2.0, 2.4, 2.65], size=8.5, keep=True)

d.h("5. Part B: set up Zoom")
steps("B", [
    ("Set up the phone numbers, the voice queue, the skills and the agents.", "A test call reaches an agent in Zoom"),
    ("Zoom Admin Center > Product configuration > Contact Center > Integrations > Add Integration. Set up the Smart Embed integration and approve the domain of the adapter. The name of the entry was not checked.", "Smart Embed page opens for a test agent"),
    ("Connect Zoom to the City's sign-in, so that agents do not need a second password.", "Agent is signed in without a new password"),
    ("In the IVR flow, save the typed contract account and the result of the identity check as global variables. Set them to display in the desktop client. Others are not passed on.", "Variables are visible in the test call"),
    ("Voice queue > Outbound Settings > Queue Caller ID Number: enter the number that customers see when an agent calls.", "Test call shows the City's number"),
    ("Recording: decide on storage and retention, and stop the recording during card payments.", "No card data in a test recording"),
])

d.h("6. Part C: set up the adapter")
d.h("Option A: Synqed connector", 2)
steps("CA", [
    ("Ask Synqed for an offer, a demonstration and the architecture review. Ask the questions in section 10.", "Demonstration passed T01 to T08"),
    ("After the subscription, Synqed sends the application package and the deployment guide. Follow that guide.", "Application is active in the Zoom account"),
    ("Write down the adapter address, its domain and the format of the events.", "Values are ready for part D"),
])
d.h("Option B: own adapter", 2)
steps("CB", [
    ("Build a small web page and host it, for example on SAP BTP. Use a separate address for test and for production.", "Page opens with https"),
    ("Put Zoom Smart Embed into the page as Zoom describes, with the permission for the microphone.", "Agent can sign in and take a call on the page"),
    ("Allow the page to be shown inside Service Cloud V2, and only there.", "Page opens in the SAP screen and not on another site"),
    ("Translate the events as in the table below. Correct the phone number as in part A.", "Service Cloud V2 reacts to a test event"),
    ("Accept messages only from zoom.us and from the Service Cloud V2 address. Do not write phone numbers into logs.", "Event from another address is ignored"),
    ("Test the sound inside Service Cloud V2. If the microphone is blocked, use the Zoom setting 'Use Zoom Desktop Client for CTI voice media'.", "Both sides hear each other"),
])
table(["What happens", "Zoom event", "What the adapter sends to Service Cloud V2", "Result"], [
    ("Phone rings", "zcc-call-ringing", "CALL, INBOUND, NOTIFY with number and reference", "Notice. No record is created"),
    ("IVR data", "zcc-get-variables", "CustomerID and Custom_1 to Custom_4 in the same message", "Shown to the agent"),
    ("Agent answers", "zcc-call-connected", "CALL, INBOUND, ACCEPT", "Phone call activity with start time"),
    ("Call ends", "zcc-call-ended", "CALL, UPDATEACTIVITY, END", "End time is added"),
    ("Recording is ready", "zcc-call-recording", "RecordingId, together with END", "Link to the recording"),
    ("Agent calls a customer", "onclicktoact", "Service Cloud V2 sends Direction OUT and PhoneNumber to the adapter", "Zoom starts the call"),
], [1.2, 1.4, 2.75, 1.7], size=8, keep=True)
d.body("Example of the first event, as in SAP's guide, with a fictitious number:", "Message.")
d.body('<payload><Type>CALL</Type><EventType>INBOUND</EventType><Action>NOTIFY</Action><ANI>+17575550123</ANI>'
       '<ExternalReferenceID>3f2b6c1e-8d4a-4f7e-9a51-2c0d7e9b4a10</ExternalReferenceID></payload>')
d.body("Create one reference ID for each call and use it in every message of that call.", "Reference.")
d.body("SAP allows XML and JSON, and describes ACCEPT. The consulting company Spadoom reports that only XML works, and that only NOTIFY and END have an effect. Check this first (T01 and T16).", "Attention.")

d.h("7. Part D: configure Service Cloud V2")
d.body("All paths start at User Menu > System Settings.")
steps("D", [
    ("Administrator role: add the business service sap.crm.service.ctiService and the app sap.crm.ctiservice.uiapp.ctiAdmin.", "CTI Configuration can be opened"),
    ("Agent role: add the same service with the app sap.crm.ctiservice.uiapp.cti, the Phone Call service with its app, and the Agent Desktop service.", "Test agent sees the CTI widget"),
    ("All Settings > CTI > CTI Configuration, or Agent Desktop > Live Interaction Widget Settings. Add a provider: name 'Zoom Contact Center', ID 'ZOOM_CC' (our proposal, or the ID from the adapter vendor), and the URL of the adapter. A maximum of 5 providers is allowed.", "Provider is saved and switched on"),
    ("Same screen: switch on Activate Outbound Telephony for click to call. Leave Call Attached Data on 'None' first. Change it to 'Custom 1' only for test T08.", "Settings are saved"),
    ("Same screen, Channels > add: type Phone, ID 'PHONE' (or the ID from the adapter vendor), Identify Customer By 'Phone', Active on.", "Phone channel is active"),
    ("All Settings > General > Content Security Policy Settings. Add the domain of the adapter as Script Source, as SAP describes, and also as Frame Source, as other providers ask. Add only this domain.", "Widget opens without an error"),
    ("Agent Desktop > General Settings. Select Open Agent Desktop, Create Activity from Interaction - Inbound and - Outbound.", "All three are selected"),
    ("Agent Desktop > Caller Identification Configuration. Leave Individual Customer, Account and Contact on. Switch off Employee, Supplier, Supplier Contact and Lead if they are not needed.", "Only customers appear in the result"),
    ("All Settings > Phone Calls > Call Results. Add the results from the Configuration Guide v1.4, section 4.2.", "Agent can select a result"),
    ("Timeline > Timeline Configuration. Show phone calls for customers and accounts.", "Call is on the timeline"),
    ("Sign out and in again. Open the CTI widget in the top bar and sign in to Zoom.", "Agent status is Available"),
])
shots = screens()
d.figure(shots["widget"], "Steps D3 to D5: provider, outbound calls, call attached data and channels (SAP training tenant, not the client's values)", 5.6)
d.figure(shots["caller"], "Step D8: which record types are searched (SAP training tenant, not the client's values)", 5.0)

d.h("8. What the agent sees")
table(["Situation", "Result", "What the agent does"], [
    ("One customer has the number", "This customer opens", "Checks the identity, then helps"),
    ("Several customers have the number", "The agent must confirm the customer", "Asks for name and address, then selects"),
    ("No customer has the number", "No customer is shown", "Searches by contract account, address or name. Adds the number if the customer agrees"),
    ("Number is hidden", "No customer is shown", "Same as above"),
    ("Wrong customer is shown", "Session Information > Wrong Customer?", "Searches and selects the right one"),
    ("Customer typed the contract account in the IVR", "Number is shown to the agent. Finding the customer with it must be tested", "Uses it for the search if needed"),
], [2.1, 2.5, 2.45], size=8.5)
d.body("The page that opens is the Customer Hub with contract accounts, premises, cases and timeline. Its layout is set in the Agent Desktop and utilities configuration, not in CTI.", "Content of the screen.")
table(["Field", "Content", "Example"], [
    ("ANI", "Calling number", "+17575550123"),
    ("CustomerID", "Business partner, if the IVR found it", "1000123456"),
    ("Custom_1", "Contract account typed in the IVR", "210000045678"),
    ("Custom_2", "Reason for the call", "BILLING"),
    ("Custom_3", "Identity checked in the IVR", "Y or N"),
    ("Custom_4", "Language or queue", "ES"),
], [1.4, 3.6, 2.05], size=8.5, keep=True)
d.body("This is the layout of the Configuration Guide v1.4. BPD-03 and CDD-03 use Custom_2 to Custom_4 in another order. Agree on one layout before the IVR is built.", "Fields from the IVR.")

d.h("9. Tests")
d.body("Use fictitious customers and test numbers.")
table(["ID", "Test", "Expected result"], TESTS, [0.5, 3.2, 3.35], size=8.5)

d.h("10. Open points")
table(["Open point", "Who answers"], [
    ("Which adapter, and is D8 agreed as a change?", "City IT, project management"),
    ("Is the Smart Embed module licensed (ZQ17)? Is a Zoom adapter planned (ZQ01)?", "City IT, Zoom"),
    ("How does the Synqed connector find the caller? Which events, IVR data and recording links does it support in Service Cloud V2? Is there a reference customer?", "Synqed"),
    ("Can Call Attached Data find the customer, and with which value? SAP's CTI guide says that these values are only displayed and that other use needs an extension. The settings screen offers a field for customer identification.", "Test T08, SAP"),
    ("Are phone and mobile numbers both searched?", "Tests T01 and T03"),
    ("XML or JSON, and does ACCEPT work?", "Tests T01 and T16"),
    ("Does the sound work inside the SAP screen?", "Adapter test on agent computers"),
    ("The recording link may arrive after the call has ended. Can it still be added?", "Adapter test"),
    ("Identity check rule and retention of recordings", "Customer Service, City records officer"),
], [5.0, 2.05], size=8.5)

d.h("11. If something does not work")
table(["Problem", "What to check"], [
    ("Widget is empty or does not load", "Content Security Policy (D6), adapter URL, and third-party cookies in the browser"),
    ("Widget is missing for some agents", "Business role (D2). KBA 3833469 links missing CTI rights to errors in Agent Desktop"),
    ("Customer is not found, but the number exists", "Number has + and country code (part A). KBA 3705829. Channel is active and Identify Customer By is Phone (D5)"),
    ("Wrong customer opens", "Same number on several customers (A5)"),
    ("Event is ignored", "Send XML instead of JSON. Check the reference ID"),
    ("No phone call on the timeline", "General Settings (D7), Timeline (D10), and ACCEPT event"),
    ("Agent Desktop does not open", "Open Agent Desktop in General Settings (D7)"),
    ("Message 'You can have a maximum of 5 CTI widgets'", "Delete a provider that is not used. KBA 3356763"),
    ("Message 'Invalid phone number'", "Number has too few digits. KBA 3842890"),
    ("No sound", "Microphone permission in the browser, headset, and network rules for Zoom"),
], [2.6, 4.45], size=8.5)

d.h("12. Checklist")
d.body("The same list is in the Excel file NNWW_SCv2_CTI_Phone_Integration_Checklist_v1.0.xlsx, with columns for status, date and comment.")
rows = []
for k, (grp, items) in enumerate(CHECKLIST, 1):
    rows += [(f"{k}.{i}", grp[2:], t, o, "☐") for i, (t, o) in enumerate(items, 1)]
table(["No.", "Area", "Check", "Owner (proposal)", "Done"], rows, [0.45, 1.15, 3.45, 1.5, 0.5], size=8.5)

d.h("13. Older documents to correct")
for x in ("TDD SC-I01 v1.0 (decision D2) says that Service Cloud V2 finds the customer by the contract account first. This is not confirmed. Plan with the phone number and test the rest (T08).",
          "Configuration Reference v1.21 (S187) describes a search sequence in Caller Identification Configuration. The screen has only a list of record types to switch on or off.",
          "FS and TDD SC-I01 name only JSON. Keep XML as an option until T16 is done."):
    d.bullet(x)

d.h("14. Sources")
for a, b in (
        ("SAP, Service Cloud V2 integration with Third-Party CTI Providers (19 August 2026)", "help.sap.com/doc/930235431e6148048c0da9c111390a37/CSS_SHIP/en-US/3ptyCT_IIntegEN_1.pdf"),
        ("SAP, Solution Guide for Service Cloud V2 (25 November 2026)", "sections 19.1 to 19.6 and 53.1"),
        ("SAP KBAs (short public text, full text needs a sign-in)", "3705829, 3833469, 3356763, 3842890, 3720982"),
        ("Zoom, Contact Center Smart Embed", "developers.zoom.us/docs/contact-center/smart-embed"),
        ("Synqed", "marketplace.zoom.us/apps/4OOnU9z6Q3mbHXglOW5kRQ and aws.amazon.com/marketplace/pp/prodview-vdts55shuhhzq"),
        ("Reports from other companies, not SAP", "Spadoom (spadoom.com), Expertflow (docs.expertflow.com), Sinch (docs.cc.sinch.com)"),
        ("Project documents", "Application Architecture v1.4, Configuration Guide v1.4, FS and TDD SC-I01, BPD-03 v0.2, Development Build Tracker v1.3")):
    d.bullet(b, a + ":")
d.save(OUT)
print(OUT)


# ---- Excel checklist
def workbook():
    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    side = Side(style="thin", color="BFD8C8"); box = Border(left=side, right=side, top=side, bottom=side)
    wb = Workbook(); wb.remove(wb.active)

    def sheet(name, title, heads, data, widths, choices, col):
        ws = wb.create_sheet(name); ws.sheet_view.showGridLines = False
        ws["A1"] = title; ws["A1"].font = Font(name="Segoe UI", size=14, bold=True, color="0F5132")
        ws["A2"] = f"Newport News Waterworks  |  Version 1.0  |  {DATE}  |  Details: Phone (CTI) Integration Setup Guide v1.0"
        ws["A2"].font = Font(name="Segoe UI", size=9)
        last = 5 + len(data); L = chr(64 + col)
        ws["A3"] = "Finished:"; ws["A3"].font = Font(name="Segoe UI", size=10, bold=True)
        ws["C3"] = f'=COUNTIF({L}6:{L}{last},"{choices[-1]}")&" of "&COUNTA(A6:A{last})'; ws["C3"].font = Font(name="Segoe UI", size=10, bold=True)
        for r, row in enumerate([heads] + data, 5):
            for c, v in enumerate(row, 1):
                x = ws.cell(r, c, v); x.border = box; x.alignment = Alignment(wrap_text=True, vertical="top")
                x.font = Font(name="Segoe UI", size=10, bold=r == 5, color="FFFFFF" if r == 5 else "000000")
                if r == 5:
                    x.fill = PatternFill("solid", fgColor="0F5132")
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + c)].width = w
        dv = DataValidation(type="list", formula1='"' + ",".join(choices) + '"', allow_blank=False); ws.add_data_validation(dv)
        rng = f"{L}6:{L}{last}"; dv.add(rng)
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{choices[-1]}"'], fill=PatternFill("solid", bgColor="C6EFCE")))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{choices[-2]}"'], fill=PatternFill("solid", bgColor="FFC7CE")))
        ws.freeze_panes = "A6"; ws.auto_filter.ref = f"A5:{chr(64 + len(heads))}{last}"
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.print_title_rows = "5:5"

    sheet("Checklist", "Phone (CTI) integration: checklist", ["No.", "Area", "Check", "Owner (proposal)", "Status", "Date", "Comment"],
          [[r[0], r[1], r[2], r[3], "Open", None, None] for r in rows], [11, 20, 62, 28, 14, 13, 40], ["Open", "In work", "Not needed", "Problem", "Done"], 5)
    sheet("Tests", "Phone (CTI) integration: tests", ["ID", "Test", "Expected result", "Result", "Date", "Tester", "Comment"],
          [[a, b, c, "Open", None, None, None] for a, b, c in TESTS], [11, 50, 58, 14, 13, 20, 40], ["Open", "Failed", "Passed"], 4)
    wb.save(XLS); print(XLS)


workbook()
