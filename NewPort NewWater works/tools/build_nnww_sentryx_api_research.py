# -*- coding: utf-8 -*-
"""Word report: what is public about the Mueller Sentryx API and what it means for the SAP integration.
Usage: python tools/build_nnww_sentryx_api_research.py
"""
import os, tempfile
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design", "AMi Solution", "AMI Delivery",
                   "NNWW_Sentryx_API_Research_CIS_Integration_v1.0.docx")
DATE = "16 December 2026"
d = BrandedDoc("NNWW – Mueller Sentryx API Research", f"Version 1.0  |  {DATE}")


def table(h, rows, w, size=8.5, keep=False):
    t = d.table(h, rows, w, size=size)
    for i, r in enumerate(t.rows):
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if keep and i < len(t.rows) - 1:
            for c in r.cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = True
    return t


def figure():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    plt.rcParams["font.family"] = "Segoe UI"
    fig, ax = plt.subplots(figsize=(10, 4.1), dpi=200)
    ax.set_xlim(0, 100); ax.set_ylim(0, 41); ax.axis("off")

    def box(x, y, w, h, head, text, fill, ink="white", ls="-"):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.2", fc=fill, ec="#0F5132", lw=1.2, ls=ls))
        ax.text(x + w / 2, y + h - 2.8, head, ha="center", va="center", fontsize=11, fontweight="bold", color=ink)
        ax.text(x + w / 2, y + (h - 4) / 2, text, ha="center", va="center", fontsize=8.8, color=ink, linespacing=1.4)

    def arrow(a, b, label, at):
        ax.annotate("", xy=b, xytext=a, arrowprops=dict(arrowstyle="<|-|>", color="#0F5132", lw=1.6, mutation_scale=14))
        ax.text(*at, label, ha="center", va="center", fontsize=8.6, color="black", linespacing=1.3)

    box(1, 8, 23, 26, "SAP S/4HANA", "Read orders and results\nDisconnection documents\nMeter events\nDevice master data", "#1B8A4C")
    box(37, 8, 24, 26, "Integration Suite", "One neutral message\nper function\n\nCommand ID, status check,\nretry, read checks", "#0F5132")
    box(75, 23, 24, 14, "Sentryx (Mueller)", "Adapter 1: today", "#1B8A4C")
    box(75, 3, 24, 14, "ZENNER platform", "Adapter 2: after the move.\nAPI not known yet", "#EEF6F0", "black", "--")
    arrow((24.4, 21), (36.6, 21), "SAP standard\nAMI services", (30.5, 25)); arrow((61.4, 27), (74.6, 30), "Sentryx API\nand files", (67, 33))
    arrow((61.4, 15), (74.6, 10), "To be agreed", (67.5, 9))
    p = os.path.join(tempfile.gettempdir(), "sentryx_neutral.png")
    fig.savefig(p, bbox_inches="tight", pad_inches=0.05); plt.close(fig)
    return p


d.title("Mueller Sentryx API for the CIS Integration", "Meter readings, interval data, events, remote disconnection and reconnection",
        f"Newport News Waterworks  |  Version 1.0  |  {DATE}")
d.body("This report collects what is public about the interfaces of Mueller Sentryx, and what it means for the SAP integration. "
       "It does not replace Mueller's own API guide, which we still need.")

d.h("1. In short")
for a, b in (
        ("Mueller is leaving the metering business.", "On 4 November 2026 it agreed to move metering to ZENNER USA. Sentryx customers are to move to the ZENNER software. "
         "This affects the integration more than any API detail."),
        ("A Sentryx API exists for all the functions asked about.", "It covers reads, consumption, alerts, disconnection, reconnection, installation and billing data."),
        ("The public API reference was switched off.", "Search results still show the list of functions and a few addresses. Request fields, response fields and status codes are not public."),
        ("Remote commands are tasks.", "Disconnection, reconnection, on-demand read and valve status check are each scheduled as a task for one or more meters. How the result comes back is not described."),
        ("We found no callback or webhook.", "Our design expects one in some flows. Plan to ask Sentryx for the result until Mueller confirms otherwise."),
        ("Recommendation:", "build the SAP side on SAP's standard AMI services, and keep everything specific to Sentryx in one small replaceable adapter.")):
    d.bullet(b, a)

d.h("2. The move to ZENNER")
table(["Topic", "What is published", "Source"], [
    ("Agreement", "Announced on 4 November 2026. Mueller expects the move to be mostly complete in its fiscal year 2027 (we read this as October 2026 to September 2027). Some work can take longer.", "S1"),
    ("Sentryx", "Mueller supports Sentryx until customers are moved, and says it will maintain support 'over the next year'. There are no immediate plans to disable the login. There is no end date.", "S2"),
    ("Billing interface", "Mueller is 'making every effort possible' not to affect the billing / CIS file. It says nothing about the API.", "S2"),
    ("Data", "Customer data can be downloaded, and is to be moved to the ZENNER platform.", "S2"),
    ("Contracts and warranty", "Mueller keeps the hardware contracts and warranties. Software customers are expected to move to ZENNER.", "S1, S2"),
    ("Radios", "Mueller and ZENNER are developing equipment together that reads Mueller's radios.", "S2"),
    ("Last orders", "A consultant's site gives 31 December 2026 for last orders and 31 March 2027 for the end of production. Mueller's pages confirm a last-order program, but no dates.", "S2, S3"),
], [1.25, 5.1, 0.7])
d.body("The project plan starts on 19 October 2026 and goes live in month 13, so around October or November 2027. That is after the period in which Mueller expects to finish most of the move. "
       "An interface built only for Sentryx could therefore be replaced soon after go-live, or even before it.", "Why it matters for us.")
d.body("The ZENNER API, its remote-valve support for the Mueller 420 meter, and its CIS interface are not described in any source we found.", "Not known.")

d.h("3. How the Sentryx API works")
table(["Topic", "What we found", "Certainty"], [
    ("Address", "https://api.sentryx.io. Water meters use /v1-wm, pressure and water quality use /v1-wq. Every address contains the site: /sites/{siteName}/…", "Seen in the API reference (S4)"),
    ("Sign-in", "API key, created in the user profile. It is shown only once.", "Seen (S5)"),
    ("Rights", "The key has the same roles as its user.", "Seen (S5)"),
    ("Key change", "A user can have only one active key. A new key switches the old one off.", "Seen (S5)"),
    ("Meter identity", "Device ID. A meter can also be found by socket ID. The remote-disconnect check uses the serial number.", "Seen (S4)"),
    ("How the key is sent, limits, paging, error codes", "Not found. The page 'Getting started' contained mostly template text.", "Open"),
], [1.45, 4.1, 1.5])
d.body("Create a separate Sentryx user for the new integration. If the team creates a new key under the user of today's interface, today's interface stops working. "
       "The same happens at every key change, so plan it like a certificate change.", "Important for the project.")

d.h("4. Functions for each subject")
d.body("The names below come from the menu of the API reference (S4). Where an address is not given, it was not visible. The SAP services are those of our integration guide of September 2026.")
W = [2.75, 0.6, 3.7]
d.h("4.1 Meter readings", 2)
table(["Sentryx function", "Method", "Use"], [
    ("Get Site Meters Consumption and Reading Data", "GET", "Reads of all meters of the site. Candidate for the daily load"),
    ("Get Meter Details by Device ID / by Socket ID; Get Meters", "GET", "Meter list and details"),
    ("Schedules an On Demand Read Task for a Meter(s)", "POST", "Read now: move-in, move-out, customer question"),
    ("Get / Update Meter Billing Information; Get Billing Cycles; Get Billing Types", "GET, PUT", "Billing data kept in Sentryx"),
    ("Billing Request file and Billing Response file", "File", "SAP sends the list of meters due, Sentryx returns the reads. Runs by itself or from the screen (S6)"),
], W, keep=True)
d.body("SmartMeterMeterReadingDocumentERPCreateRequest_Out sends the order. MeterReadingDocumentERPResultBulkCreateRequest_In loads the reads.", "SAP standard:")
d.body("A dealer proposal states under 20 seconds for an on-demand read (S6). This is a sales figure. Measure it in our network.", "Speed:")
d.h("4.2 Interval data", 2)
table(["Sentryx function", "Method", "Use"], [
    ("Get Meter Consumption Data", "GET", "One meter, for example for a high-bill question"),
    ("Get Site Devices Consumption Data", "GET", "All meters of the site"),
    ("Get DMA Consumption: /v1-wm/sites/{siteName}/dma/{dmaId}/consumption", "GET", "One district metered area. There are also functions for groups and for all areas"),
    ("Get / Update Meter Logging Configurations", "GET, PUT", "Logging settings of the meter. Probably the interval; to confirm"),
], W, keep=True)
for a, b in (("Interval:", "hourly by default. It can be set to 30, 15 or 5 minutes for single meters or groups (S6)."),
             ("Storage:", "the radio keeps up to 511 days of hourly data (S6). A 2026 brochure for the drive-by version of Sentryx states up to 36 months in the platform (S7). The value for our contract is open."),
             ("Our design stays:", "hourly data remains in the AMI platform. SAP receives only the register reads for billing. Because of the move to ZENNER, the City should now decide how it keeps its history.")):
    d.bullet(b, a)
d.h("4.3 Events and alerts", 2)
table(["Sentryx function", "Method", "Use"], [
    ("Get All Meter Device Alerts; Get Meter's Alerts", "GET", "Alerts of all meters, or of one meter"),
    ("Get All Meter Alert Types; Get All Meter Alert Ids", "GET", "List of alert types. Use it for the mapping table to SAP"),
    ("Get List of Alert Configurations; Update Configuration Settings for (type)", "GET, PUT", "Limits for each alert type, also for single meters"),
    ("Get / Update Alert Notification Settings", "GET, PUT", "Who is informed. E-mail and text are documented (S6)"),
    ("Update Alert Note", "PUT", "Write a note back, for example the SAP order number"),
    ("Get Recent Network Device Alerts; Acknowledge Selected Network Device Alerts", "GET, PUT", "Collectors and repeaters. Not for SAP"),
], W, keep=True)
table(["Alert type in the API", "Proposed use in SAP"], [
    ("SmallLeak, LargeLeak, HighFlowRate", "Customer alert. Case only after the agreed waiting time"),
    ("ReverseFlow", "Possible backflow: case for the water-quality team"),
    ("Tamper, WheelLocationError", "Check for tampering or a defect, then field order"),
    ("NoFlow, DeviceReadFailure, UnableToReadDevice, BatteryHealthAlert", "Work list of the metering team. Field order only if it continues"),
    ("ProvisionedConsumptionThreshold", "Use over a set limit. Proposal: not in the first release"),
    ("'Flow after disconnect' and 'High flow following a connect' (S8, for the older Mi.Host software)", "Important after valve commands. Ask for their names in Sentryx"),
], [3.7, 3.35], keep=True)
d.body("UtilitiesSmartMeterEventERPBulkCreateRequest_In. The API list may contain more alert types than we could see.", "SAP standard:")
d.h("4.4 Remote disconnection and reconnection", 2)
table(["Sentryx function", "Method", "Use"], [
    ("Define if a device is remote disconnectable (rdm) by its serial number", "GET", "Check before the command is sent"),
    ("Schedules a Disconnect Task for a Meter(s)", "POST", "Close the valve"),
    ("Schedule a Reconnect Task for a Meter(s)", "POST", "Open the valve"),
    ("Schedule a Get Disconnected Status Task for a Meter(s)", "POST", "Ask the meter for its valve position"),
    ("Get Meter Status", "GET", "Status kept in Sentryx. Whether it contains the valve position is open"),
    ("Get / Update Meter Soft Disconnect Configuration", "GET, PUT", "Meaning not described. Do not use before Mueller explains it"),
], W, keep=True)
for a, b in (("The valve", "is fully open or fully closed. Mueller dropped the small-flow option. Service can be switched on for set hours instead (S8)."),
             ("Speed:", "a dealer proposal states under 20 seconds (S6). Our time limit of 30 minutes stays."),
             ("Cancel:", "we saw no function that cancels a task. Until this is clear, treat a sent command as final and send the opposite command."),
             ("SAP standard:", "SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out, with category 1 for disconnection and 2 for reconnection. The confirmation service returns the result.")):
    d.bullet(b, a)
d.body("Proposed sequence for both commands:")
table(["Step", "Where", "What happens"], [
    ("1", "SAP", "Checks the rules: medical hold, weather, payment received, third-party notice. Then sends the order"),
    ("2", "Integration Suite", "Checks that the meter has a remote valve. If not, the order goes to field work"),
    ("3", "Integration Suite", "Sends one task and stores the SAP order number with the Sentryx task. It never sends a second task for the same open order"),
    ("4", "Integration Suite", "Asks for the valve position until it is known or the time limit is reached"),
    ("5", "Integration Suite", "Known result: confirms to SAP with time and read. Unknown: reports 'unknown' to the work list. It is never reported as done or failed"),
    ("6", "SAP", "Closes or repeats the order, or creates field work. After a reconnection it watches for high flow; after a disconnection, for any flow"),
], [0.5, 1.35, 5.2], keep=True)
d.h("4.5 Master data", 2)
table(["Sentryx function", "Method", "Use"], [
    ("Install Generic Water Meters", "POST", "Register a meter. Whether it also updates an existing meter is open"),
    ("Decommission Device", "DELETE", "Remove a meter"),
    ("Get Meter CIS Details", "GET", "Customer and premise data that Sentryx holds. Useful for the daily comparison"),
    ("CIS file and meter swap file", "File", "First load from the CIS, and meter exchanges back to the CIS (S6)"),
], W, keep=True)
d.body("The dealer proposal names flat file, FTP, XML, API and MultiSpeak as possible methods, and 60 to 90 days for building the billing files (S6).")

d.h("5. Proposed structure")
d.figure(figure(), "SAP stays the same when the AMI platform changes", 6.3)
d.body("Our design already uses SAP's standard services on the SAP side. Two additions are needed: no Sentryx names or codes outside the adapter, and a second adapter in the plan.")

d.h("6. What changes in our documents")
table(["Our documents say", "What we found", "Proposed change"], [
    ("Mueller's schemas are not public", "The function list was public. Fields still are not", "Use the function names of section 4. Keep the request for the full guide"),
    ("Sentryx sends a webhook when a meter is registered", "No webhook found", "Plan regular queries. Ask Mueller"),
    ("Device Control API with command states", "Four task functions. States not visible", "Use the sequence in 4.4"),
    ("Sentryx is the long-term AMI platform", "Customers are to move to ZENNER", "Add a risk, a decision and the second adapter"),
    ("64 questions to Mueller", "Sign-in is partly answered: API key (question B-06)", "Add the questions in section 7"),
], [2.2, 2.2, 2.65], keep=True)

d.h("7. Questions to ask now")
table(["No.", "Question", "To"], [
    ("1", "When does our utility move to the ZENNER platform, and until which date does Sentryx run for us? Please confirm in writing.", "Mueller, ZENNER"),
    ("2", "Does the ZENNER platform support remote disconnection, reconnection, valve status and on-demand read for the 420 meter over the installed radio network?", "ZENNER"),
    ("3", "Will the ZENNER platform offer the same API and files, or new ones? When is the guide and a test system available?", "ZENNER"),
    ("4", "Please send the current Sentryx API guide and the OpenAPI file. The public site docs.sentryx.io is off.", "Mueller"),
    ("5", "How does a caller get the result of a task: task ID, status query or callback? Which end states exist? Can a task be cancelled?", "Mueller"),
    ("6", "How can we load all 133,500 reads each day: API or file? What are the limits?", "Mueller"),
    ("7", "How can we export the full hourly history and the alert and command history before the move, and in which format?", "Mueller"),
    ("8", "What does 'soft disconnect' mean, and is it switched on for any of our meters?", "Mueller"),
    ("9", "Can we have a second API user, so that the new and the current integration run side by side?", "Mueller"),
], [0.4, 5.35, 1.3], keep=True)
d.body("Mueller names meteringsupport@muellerwp.com for software and billing-interface questions. For ZENNER, use the customer contact on Mueller's FAQ page (S2).", "Contacts.")

d.h("8. Next steps")
for a, b in (("City:", "ask Mueller and ZENNER questions 1 to 3 before the AMI design starts. Without these answers, do not start the Sentryx adapter."),
             ("City:", "check the Mueller contract for the rights to the data, the API and support."),
             ("Project:", "continue with the SAP side. It does not depend on the answer."),
             ("Project:", "add the ZENNER move to the risk list and to the AMI design.")):
    d.bullet(b, a)

d.h("Sources")
d.body("All read on 16 December 2026. The API reference (S4, S5) could not be opened: its address no longer exists, and its host reports the project as inactive. "
       "We used the text that a search engine still holds. It can be incomplete or out of date.")
table(["No.", "Source", "Kind"], [
    ("S1", "Mueller Water Products, Form 8-K of 4 November 2026: sec.gov/Archives/edgar/data/0001350593/000135059326000043/mwa-20261104.htm", "Official"),
    ("S2", "Mueller Systems, FAQ on the ZENNER move: muellersystems.com/faq", "Official"),
    ("S3", "MeterSYS, Mi.Net Transition Desk: amitransition.com", "Consultant that sells services"),
    ("S4", "Sentryx API reference: docs.sentryx.io/reference (search engine copy)", "Official, offline"),
    ("S5", "Sentryx API, Getting Started: docs.sentryx.io/docs/getting-started (search engine copy)", "Official, offline"),
    ("S6", "Ferguson Waterworks, AMI proposal to Federalsburg, MD, pages 3, 6, 7, 9, 10, 16 and 17 (cms8.revize.com/revize/federalsburg)", "Dealer proposal"),
    ("S7", "Mueller, Sentryx AMR brochure, pages 1 and 3 (muellersystems.com, March 2026)", "Official, marketing"),
    ("S8", "Mueller, Remote Disconnect for Water, January 2019, pages 3 and 4 (muellersystems.com)", "Official, older software"),
    ("–", "SAP services: NNWW Sentryx SAP Integration Flows and Data Structures v1.0. Current flows: NNWW Sentryx Integration Flows Current State v1.0", "Project documents"),
], [0.4, 5.2, 1.45], size=8, keep=True)
d.save(OUT)
print(OUT)
