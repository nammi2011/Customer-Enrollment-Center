# -*- coding: utf-8 -*-
"""Word paper: options if Zoom Contact Center is replaced (pros, cons, architecture, integration steps).
Usage: python tools/build_nnww_contact_centre_options.py
"""
import os
import tempfile
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "NNWW_Contact_Centre_Platform_Options_v1.0.docx")
DATE = "17 December 2026"

# ---- cost example: list prices in USD; agents and minutes are assumptions
AGENTS, CALLS, MIN = 40, 9571, 5
year_min = CALLS * MIN * 12


def usd(v):
    return f"{round(v, -2):,.0f}"


zoom = [p * AGENTS * 12 for p in (69, 149)]
gen = [p * AGENTS * 12 for p in (75, 155)]
amz = year_min * (0.038 + 0.0022)
syn_z, syn_g, amc = 179.88 * AGENTS, 239.88 * AGENTS, 25.5 * 12 * AGENTS


def figure():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    plt.rcParams["font.family"] = "Segoe UI"
    fig, ax = plt.subplots(figsize=(10, 6.3), dpi=200)
    ax.set_xlim(0, 100); ax.set_ylim(0, 63); ax.axis("off")
    NEW, KEEP, EXT = "#B45309", "#0F5132", "#EEF6F0"

    def box(x, y, w, h, head, text, fill):
        ink = "black" if fill == EXT else "white"
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.2", fc=fill, ec="#0F5132", lw=1.2))
        ax.text(x + w / 2, y + h - 2.7, head, ha="center", va="center", fontsize=10.5, fontweight="bold", color=ink)
        ax.text(x + w / 2, y + (h - 4.2) / 2, text, ha="center", va="center", fontsize=8.6, color=ink, linespacing=1.35)

    def arrow(a, b, label=None, at=None, both=False, ha="center"):
        ax.annotate("", xy=b, xytext=a, arrowprops=dict(arrowstyle="<|-|>" if both else "-|>", color="#0F5132", lw=1.6, mutation_scale=13))
        if label:
            ax.text(*at, label, ha=ha, va="center", fontsize=8.4, color="black", linespacing=1.3)

    box(0.5, 42, 15, 14, "Customer", "Calls the\nsame number", EXT)
    box(25, 42, 24, 14, "Contact centre platform", "IVR, queues, agents,\nrecording, reports", NEW)
    box(58, 42, 14, 14, "CTI adapter", "For this\nplatform", NEW)
    box(80.5, 42, 19, 14, "Service Cloud V2", "Finds the customer,\nopens Agent Desktop", KEEP)
    arrow((15.8, 49), (24.7, 49), "Call", (20.2, 51))
    arrow((49.3, 49), (57.7, 49), "Events", (53.5, 51))
    arrow((72.3, 49), (80.2, 49), "Number,\nIVR data", (76.2, 52.3), both=True)
    box(0.5, 18, 15, 14, "SEW", "Payment IVR\nfor cards", EXT)
    box(25, 18, 24, 14, "SAP Integration Suite", "API Management and\nCloud Integration (SC-I02)", KEEP)
    box(58, 18, 41.5, 14, "SAP S/4HANA", "Accounts, balance, payment plans.\nSends customers and phone numbers to Service Cloud V2", KEEP)
    arrow((29, 41.7), (12, 32.3), "Transfer to pay", (13.4, 38), ha="center")
    arrow((39, 41.7), (39, 32.3), "IVR asks for\nbalance and so on", (40.2, 37), both=True, ha="left")
    arrow((49.3, 25), (57.7, 25), both=True)
    arrow((90, 32.3), (90, 41.7), "Customer\nreplication", (88.8, 37), ha="right")
    box(0.5, 2, 48.5, 9, "City sign-in (single sign-on)", "Contact centre platform and Service Cloud V2", EXT)
    ax.add_patch(FancyBboxPatch((58, 6.8), 3, 2.4, boxstyle="round,pad=0,rounding_size=0.4", fc=NEW, ec="none")); ax.text(62, 8, "Changes if Zoom is replaced", fontsize=9, va="center")
    ax.add_patch(FancyBboxPatch((58, 3), 3, 2.4, boxstyle="round,pad=0,rounding_size=0.4", fc=KEEP, ec="none")); ax.text(62, 4.2, "SAP part: design stays the same", fontsize=9, va="center")
    p = os.path.join(tempfile.gettempdir(), "cc_options.png")
    fig.savefig(p, bbox_inches="tight", pad_inches=0.05); plt.close(fig)
    return p


d = BrandedDoc("NNWW – Contact Centre Platform Options", f"Version 1.0  |  {DATE}")


def table(*a, keep=False, **k):
    t = d.table(*a, **k)
    if keep:
        for r in t.rows[:-1]:
            for c in r.cells:
                c.paragraphs[0].paragraph_format.keep_with_next = True
    for r in t.rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    return t


def option(name, what, pros, cons, fit):
    d.h(name, 2)
    d.body(what)
    d.doc.paragraphs[-1].paragraph_format.keep_with_next = True
    n = max(len(pros), len(cons))
    table(["Pros", "Cons"], [(pros[i] if i < len(pros) else "", cons[i] if i < len(cons) else "") for i in range(n)], [3.5, 3.55], size=8.5, keep=True)
    d.body(fit, "Choose it if:")


d.title("Contact Centre Platform Options", "What to propose if Zoom Contact Center is replaced, with pros and cons, architecture and integration steps",
        f"Newport News Waterworks  |  Version 1.0  |  {DATE}  |  Draft for discussion")

d.h("1. Short answer")
d.body("Keep Zoom unless the City has a clear reason to leave it. Zoom is named in the SOW, and a connector for Service Cloud V2 is on the market. "
       "If Zoom must go, propose Genesys Cloud first and Sinch Contact Pro second. Let both show the caller screen in the City's Service Cloud V2 test tenant before the City signs anything.", "Recommendation.")
table(["Question", "Answer"], [
    ("What changes?", "The contact centre platform, its IVR flows and the CTI adapter."),
    ("What stays?", "The Service Cloud V2 design, the customer replication, the IVR services on S/4HANA and the SEW payment IVR."),
    ("Is a new adapter needed?", "Yes, always. Service Cloud V2 has no phone system of its own. Each platform needs its own adapter."),
    ("Does the SOW change?", "The SOW names 'Zoom IVR' as an interface. Another platform needs a written change."),
    ("What decides the choice?", "A working demonstration. Vendor pages are not enough proof for Service Cloud V2."),
], [2.0, 5.05], size=8.5)

d.h("2. First question for the client: why replace Zoom?")
d.body("The reason decides the answer. Some reasons do not need a new platform.")
table(["Reason", "What to propose"], [
    ("No SAP adapter from Zoom", "Keep Zoom. Test the Synqed connector, or build the own adapter (D8)"),
    ("The connector fails the demonstration", "Build D8, or change to a platform whose adapter passes"),
    ("Cost", "Compare with Amazon Connect, which is paid by the minute. See section 6"),
    ("City wants to keep Mitel", "Ask Mitel for an adapter for Service Cloud V2. We found none. Zoom and Mitel have a partnership for phone systems, so ask about a combined solution"),
    ("City wants one supplier for platform and SAP connection", "Sinch Contact Pro"),
    ("Functions, quality or contract problems with Zoom", "Genesys Cloud first, Sinch Contact Pro second"),
], [2.6, 4.45], size=8.5)

d.h("3. Options in one view")
table(["Option", "Connection to Service Cloud V2", "Public list price", "Our view"], [
    ("Zoom Contact Center (today)", "Synqed connector, which lists V2, or own adapter D8", "69 to 149 USD per agent and month (from third-party sites)", "Keep if the demonstration passes"),
    ("Genesys Cloud", "Connectors from Synqed and Expertflow. Both name V2", "75 to 240 USD per user and month", "First choice"),
    ("Sinch Contact Pro", "Sinch describes the V2 setup in its own manual", "None. Sinch makes an offer", "Second choice"),
    ("Amazon Connect", "AMC DaVinci. The AWS example is not for production", "0.038 USD per minute plus phone charges", "If the City already works with AWS"),
    ("NICE CXone", "Synqed connector, which lists V2", "Not found", "Reserve"),
    ("Webex Contact Center", "Expertflow connector with V2 steps", "Not checked", "Only if the City already uses Webex"),
    ("Five9, Talkdesk, Mitel MiContact Center", "No V2 adapter found", "Not checked", "Do not propose without an adapter"),
], [1.65, 2.4, 1.65, 1.35], size=8.5)
d.body("SAP names Sinch, Genesys, ComBox and Amazon Connect as providers (KBA 3720982). This is not a certificate for a certain connector.", "Note.")

d.h("4. Pros and cons")
option("4.1 Keep Zoom Contact Center", "The platform in the SOW, with the Synqed connector or the own adapter D8.",
       ["No change of the SOW for the platform", "Project documents and questions are already prepared for Zoom", "Connector with a public price: 179.88 USD per named user and year", "Zoom and Mitel work together on phone systems"],
       ["No adapter made by Zoom or SAP was found", "The connector comes from a small third party. We found no reference customer for V2", "The Smart Embed module is needed, and only Chrome and Edge are supported", "D8 takes 8 to 15 days and must be agreed as a change"],
       "the Synqed demonstration passes and the City has no other problem with Zoom.")
option("4.2 Genesys Cloud (first choice if Zoom is replaced)", "Cloud contact centre for voice and digital channels. The SAP connection comes from a partner.",
       ["Two partners offer a V2 connector, so the City can compare", "Public prices for the platform and the Synqed connector", "Platform is listed as FedRAMP Moderate", "IVR can call web services. Time limit in a call flow is 1 to 60 seconds"],
       ["The connector is a second contract, next to Genesys", "The higher price levels cost more than Zoom", "The Expertflow manual lists limits: click to call only for leads, no automatic customer record", "Genesys has announced the end of one way to connect local phone systems (BYOC Premises). The link to Mitel must be checked"],
       "the City wants a complete contact centre and accepts a partner product for SAP.")
option("4.3 Sinch Contact Pro (second choice)", "Cloud contact centre. Sinch calls it an SAP Endorsed App.",
       ["The vendor itself describes the V2 setup, including click to call and finding the customer by IVR data", "One supplier is responsible for the platform and the SAP connection", "Data centre in the USA (Oregon) is available", "Contact Pro is ISO 27001 certified, as its manual says"],
       ["No public price", "We found no SOC 2 or FedRAMP statement for this product", "It is not clear how its IVR calls S/4HANA services", "We found no US utility as a reference"],
       "the City prefers one responsible supplier, and Sinch answers the open questions on security, IVR and price.")
option("4.4 Amazon Connect", "Contact centre service in the Amazon cloud, paid by use.",
       ["Paid by the minute, no agent licence. Good for seasonal peaks", "FedRAMP: listed by AWS at the Moderate level in the US regions and at the High level in GovCloud", "IVR can call S/4HANA services through a Lambda function", "Can transfer calls to a local phone system"],
       ["The free SAP example from AWS is not for production and uses the old C4C address", "AMC DaVinci names 'Sales Service Cloud Version 2'. V2 support must be confirmed", "More building work, and AWS knowledge is needed", "Costs change with the number of calls, for example during an outage. A Lambda call in the IVR may take 8 seconds at most"],
       "the City has an AWS team and wants to pay by use.")
option("4.5 NICE CXone (reserve)", "Large cloud contact centre. The SAP connection comes from Synqed.",
       ["Synqed lists V2. Same price as for Genesys", "Platform is listed as FedRAMP Moderate"],
       ["We found no public platform price", "Only one connector for V2 found, and it needs the MPower Agent module"],
       "Genesys and Sinch both fail, or the City has a contract for NICE.")

d.h("5. Architecture")
d.figure(figure(), "Target architecture. It is the same for every platform", 6.7)
table(["Part", "Task", "If Zoom is replaced"], [
    ("Contact centre platform", "IVR, queues, agents, recording, telephone reports", "New"),
    ("CTI adapter", "Sends number, IVR data and call events to Service Cloud V2 in the browser", "New. Comes with the platform or from a partner"),
    ("Service Cloud V2", "Finds the customer, opens the Agent Desktop, records the phone call", "Same design. New provider address, ID and security entry"),
    ("Integration Suite (SC-I02)", "Gives the IVR the balance, last payment and payment plan", "Same services. New access for the new IVR"),
    ("S/4HANA", "Leading system for accounts and phone numbers", "No change"),
    ("SEW payment IVR", "Takes card payments", "Same. New transfer from the IVR"),
    ("City sign-in", "One sign-in for agents", "New entry for the platform"),
    ("Mitel phones in the City", "Calls between agents and other departments", "New link, agreed with the vendor"),
], [1.75, 3.1, 2.2], size=8.5)

d.h("6. Cost example")
d.body(f"Yearly list prices in USD for {AGENTS} agents and {CALLS:,} calls a month with {MIN} minutes each. The number of agents and the minutes are assumptions. "
       "Set-up, training, taxes and number transfer are not included.")
table(["", "Platform", "SAP connector", "Total"], [
    ("Zoom Contact Center", f"{usd(zoom[0])} to {usd(zoom[1])}", f"{usd(syn_z)} (Synqed)", f"{usd(zoom[0] + syn_z)} to {usd(zoom[1] + syn_z)}, plus phone charges"),
    ("Genesys Cloud, levels 1 to 3", f"{usd(gen[0])} to {usd(gen[1])}", f"{usd(syn_g)} (Synqed)", f"{usd(gen[0] + syn_g)} to {usd(gen[1] + syn_g)}, plus phone charges"),
    ("Amazon Connect", f"{usd(amz)}", f"{usd(amc)} (AMC DaVinci)", f"{usd(amz + amc)}. Includes charges for incoming calls to a local number"),
    ("Sinch Contact Pro", "Offer needed", "Part of the offer", "Offer needed"),
], [1.8, 1.5, 1.65, 2.1], size=8.5, keep=True)
d.body("Amazon Connect also charges the time in the IVR and in the queue. With 10 minutes for each call, its platform cost doubles. Use offers, not this table, for the decision.", "Attention.")

d.h("7. How to integrate, step by step")
table(["Step", "What to do", "Who", "Result"], [
    ("1", "Agree on the reason, the must-have functions and the budget", "City, project team", "Short list of two platforms"),
    ("2", "Demonstration with the Service Cloud V2 test tenant (section 8)", "Vendors, integration team", "One platform passes"),
    ("3", "Sign the change of the SOW and the contracts for platform and adapter", "City", "Start is approved"),
    ("4", "Set up the platform: numbers, queues, skills, hours, recording, City sign-in", "Vendor, City IT", "Test call reaches an agent"),
    ("5", "Build the IVR flows. Connect them to the S/4HANA services in API Management (SC-I02), with own access keys", "Vendor, integration team", "Test caller hears the balance"),
    ("6", "Set the transfer to the SEW payment IVR. No recording while card data is given", "Vendor, SEW", "Test payment, no card data in SAP"),
    ("7", "Install the adapter. It must send the number with + and country code, for example +17575550123", "Vendor, integration team", "Events arrive"),
    ("8", "Service Cloud V2: add provider, address, phone channel and security entry. See part D of the Phone (CTI) Integration Setup Guide", "Service Cloud admin", "Customer opens on the screen"),
    ("9", "Run tests T01 to T16 of the same guide", "Customer Service", "All tests passed"),
    ("10", "Train agents and go live with a small group, then with all", "City, project team", "Old platform is switched off later"),
], [0.45, 3.5, 1.5, 1.6], size=8.5)
d.body("Service Cloud V2 allows up to 5 providers, so old and new can be set up side by side. Move the phone number last. Until then, going back is easy. Number transfer needs time at the phone company, so ask for the date early.", "Change-over.")

d.h("8. What the vendor must show")
for x in ("A call from a known number opens the right customer in the City's Service Cloud V2 test tenant. Not a video, and not the old C4C.",
          "Several customers with the same number, an unknown number and a hidden number.",
          "IVR data on the agent's screen. Show if the contract account can find the customer.",
          "Start time, end time and recording link on the phone call record.",
          "Transfer to a second agent with the same data, and click to call from a customer.",
          "IVR reads a balance from a test service within the time limit.",
          "A reference customer with Service Cloud V2, if possible a utility in the USA."):
    d.bullet(x)

d.h("9. Text for the client")
d.body("\"Our design does not depend on one phone system. The SAP part stays the same. If the City replaces Zoom, we propose to compare Genesys Cloud and Sinch Contact Pro. "
       "Each vendor shows the caller screen in your test tenant. The City then decides with real results and real offers. "
       "The change affects the contact centre platform, the IVR flows and the adapter, and needs a change of the SOW.\"")

d.h("10. Risks and open questions")
table(["Risk or question", "What to do", "Who"], [
    ("Connector works for the old C4C but not for V2", "Demonstration before the contract", "Vendor"),
    ("Does the City have a Zoom contract, and until when?", "Check before any step", "City IT"),
    ("Is a new tender needed, or can the City use a shared government contract?", "Ask early, it can take months", "City Purchasing"),
    ("Security proof: the RFP asks the SAP partner for a yearly SOC 2 report", "Agree which proof the City wants from the platform and from the connector maker", "City IT"),
    ("Retention and storage place of recordings", "Agree with the records officer", "City"),
    ("Number of agents, supervisors and peak calls", "Needed for real offers", "Customer Service"),
    ("Go-live date of the platform and of Service Cloud V2", "Avoid both on the same day if possible", "Project management"),
    ("Link to Mitel phones", "Ask each vendor for a drawing", "City IT, vendor"),
], [3.0, 2.75, 1.3], size=8.5)

d.h("11. Sources and limits")
d.body("Checked on 17 December 2026. Nothing was tested in a tenant. Prices are list prices and can change. The recommendation is our judgement, not a vendor rating.")
for a, b in (
        ("SAP", "KBA 3720982 (short text), guide for third-party CTI providers of 19 August 2026, Solution Guide of 25 November 2026"),
        ("Genesys", "genesys.com/pricing, help.genesys.cloud (time limits), help.mypurecloud.com (BYOC Premises)"),
        ("Synqed on AWS Marketplace", "prodview-yfvgq3imy7yjm (Genesys), prodview-evq56k2gyfl42 (NICE), prodview-vdts55shuhhzq (Zoom)"),
        ("Expertflow", "docs.expertflow.com (Genesys and Webex with SAP)"),
        ("Sinch", "docs.cc.sinch.com (V2 integration, security guide, service description), sinch.com/pricing/contact-pro"),
        ("Amazon", "aws.amazon.com/connect/pricing, FedRAMP list of 14 December 2026, AWS sample on GitHub, AMC DaVinci prodview-wjctbddqr54he, guides for Lambda and external voice transfer"),
        ("From third-party sites, please confirm", "Zoom prices (g2.com, toolradar.com), Amazon phone charge of 0.0022 USD per minute, FedRAMP status of Genesys and NICE (contactcenterguide.com)"),
        ("Zoom and Mitel", "investors.zoom.us, releases of September 2024 and February 2025"),
        ("Project documents", "SOW, RFP and IT Standards, Application Architecture v1.4, Phone (CTI) Integration Setup Guide v1.0")):
    d.bullet(b, a + ":")
d.save(OUT)
print(OUT)
