# -*- coding: utf-8 -*-
"""Word setup guide: see what agents did, and count customer contacts (contact reasons and report design).
Usage: python tools/build_nnww_contact_reporting_guide.py
"""
import os
import tempfile
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs", "NNWW_SCv2_Contact_Reporting_and_Agent_Activity_Setup_Guide_v1.0.docx")
DATE = "17 December 2026"


def figure():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    plt.rcParams["font.family"] = "Segoe UI"
    fig, axes = plt.subplots(1, 2, figsize=(10, 4), dpi=200, gridspec_kw={"width_ratios": [1, 1.25], "wspace": 0.62})
    panels = [("Contacts by channel", ["Phone", "Email", "Walk-in", "Chat", "SMS"], [620, 180, 95, 70, 35]),
              ("Contacts by reason, top 6", ["Bill question", "High bill", "Payment or payment plan", "Start, stop or transfer service", "Leak or no water", "No reason selected"], [240, 190, 170, 140, 80, 60])]
    for ax, (title, names, values) in zip(axes, panels):
        ax.barh(names[::-1], values[::-1], height=0.5, color="#1B8A4C")
        for i, v in enumerate(values[::-1]):
            ax.text(v + max(values) * 0.02, i, str(v), va="center", fontsize=9.5, color="black")
        ax.set_title(title, loc="left", fontsize=11.5, fontweight="bold", color="black")
        ax.set_xlim(0, max(values) * 1.12); ax.xaxis.set_visible(False)
        ax.tick_params(axis="y", length=0, labelsize=9.5)
        for s in ("top", "right", "bottom"):
            ax.spines[s].set_visible(False)
        ax.spines["left"].set_color("#9AA8A0")
    fig.text(0.01, -0.02, "Example with invented numbers: 1,000 contacts in one week", fontsize=9, color="black")
    path = os.path.join(tempfile.mkdtemp(), "report.png")
    fig.savefig(path, bbox_inches="tight", pad_inches=0.08); plt.close(fig)
    return path


d = BrandedDoc("Contact Reporting and Agent Activity – Setup Guide", f"NNWW  |  Version 1.0  |  {DATE}")


def table(*a, **k):
    for r in d.table(*a, **k).rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def steps(p, rows):
    table(["Step", "What to do", "Check"], [(f"{p}{i}", a, b) for i, (a, b) in enumerate(rows, 1)], [0.45, 4.5, 2.05], size=8.5)


d.title("Contact Reporting and Agent Activity", "Count customer contacts and see what agents did in SAP Service Cloud V2", f"Newport News Waterworks  |  Version 1.0  |  {DATE}")

d.h("1. Summary")
d.body("The client has two questions. Service Cloud V2 can answer both with standard functions. They need two different sources.")
table(["Question", "Source", "Is it automatic?"], [
    ("How many customer contacts do we have, and why?", "Interactions: phone call, chat, SMS, email, in-person", "Yes, if the contact comes through the contact centre widget. If not, the agent enters it in the Interaction Log"),
    ("What did the agents do?", "Change History (Logs and Changes > Changes) and the timeline", "Yes. SAP saves every change with user and time"),
], [2.2, 2.6, 2.2], size=8.5)
for lead, x in (("Do not create an interaction each time a customer is opened.", "Agents also open customers to search or by mistake. The number of contacts would be wrong. There is also no standard setting for it."),
                ("Count interactions, not cases.", "One call can have no case or three cases."),
                ("Change History shows only changes.", "If an agent only looks at a customer, there is no entry. If this is needed, it is a data protection topic and not part of this guide.")):
    d.bullet(x, lead)

d.h("2. What counts as a contact")
d.body("Agree these rules before the first report. Then every report shows the same number.")
table(["Situation", "Counts as"], [
    ("Agent accepts a call, a chat or an SMS conversation", "1 contact"),
    ("Agent calls the customer", "1 contact, shown separately as outbound"),
    ("Customer sends an email", "1 contact for each inbound email"),
    ("Customer comes to the counter", "1 contact, entered as in-person interaction"),
    ("Call that nobody answers", "0. Service Cloud V2 has no record. Take lost calls from the phone system"),
    ("Call is transferred to a second agent", "1. Check in the test if SAP creates a second interaction (test K06)"),
    ("Agent works on a case without the customer", "0. This is agent activity, see section 6"),
    ("SMS that creates a case automatically (design SC-I07)", "1 contact, without an agent"),
], [3.6, 3.4], size=8.5)

d.h("3. Contact reasons").paragraph_format.page_break_before = True
d.body("One short list for all channels. The agent selects one reason: the main reason of the customer. The names on level 1 follow the case catalogs of the Configuration Guide (5.0.0G), so contacts and cases can be compared.")
table(["ID", "Reason", "Use it for", "Case catalog"], [
    ("CR_BILL", "Bill question", "Explain a bill, copy of a bill, due date", "BP_BILL"),
    ("CR_HBL", "High bill", "The bill is higher than expected", "BP_HBL"),
    ("CR_PAY", "Payment or payment plan", "Payment received?, ways to pay, more time", "BP_PAY, BP_ARR"),
    ("CR_COL", "Disconnection or reconnection", "Notice, water is off because of an unpaid bill", "BP_COL"),
    ("CR_ADJ", "Adjustment or refund", "Leak adjustment, fee, credit", "BP_ADJ"),
    ("CR_MOV", "Start, stop or transfer service", "Move in, move out, transfer", "CA_MOV"),
    ("CR_ACC", "Change of customer data", "Name, phone, email, address, authorized person", "CA_ACC"),
    ("CR_INC", "Leak, main break or no water", "Street leak, burst pipe, no water", "MF_INC"),
    ("CR_FLD", "Field visit", "Appointment, pressure, turn on, status of a visit", "MF_FLD"),
    ("CR_MTR", "Meter or usage data", "Meter reading, AMI alert, meter test", "MF_MTR"),
    ("CR_WQL", "Water quality", "Color, taste, smell, lead, illness", "RG_WQL, RG_LCR"),
    ("CR_NSV", "New service or backflow", "New connection, backflow test", "MF_NSV, RG_BKF"),
    ("CR_POR", "Customer portal", "Login, registration, problem in the portal", "New, no match"),
    ("CR_CMP", "Complaint", "Complaint about service or staff", "CA_CMP"),
    ("CR_OTH", "Other", "Nothing else fits. Write a short note", "CA_INF"),
], [0.8, 1.85, 3.1, 1.25], size=8.5)
for x in ("This is a proposal. NNWW confirms it in the BPD-03 workshop. 10 to 15 reasons is the target of the Configuration Guide (4.2).",
          "An ID cannot be changed after it is saved, and a deactivated category cannot be activated again. Agree the IDs first.",
          "'Other' above 5 % means that a reason is missing. Check it every three months.",
          "Select the reason in one place only: in Service Cloud V2, not also in the phone system. Otherwise two reports show different numbers.",
          "Vendor calls, wrong numbers and silent calls: the list has no reason for them. Decide with NNWW if they are 'Other' or need an own reason."):
    d.bullet(x)

d.h("4. Set up the contact records")
d.body("All paths start at User Menu > System Settings. Do this in the test tenant first.")
steps("S", [
    ("Agent Desktop > General Settings. Select Create Activity from Interaction for Inbound and for Outbound. Save.", "Boxes are selected"),
    ("Users and Control > Roles. The agent role needs write access to: sap.crm.service.phoneService, sap.crm.service.chatService (with both apps chatInteraction and messageInteraction), sap.crm.service.emailService and the in-person interaction service. Users sign out and in.", "A test call and a test chat are saved without an error"),
    ("All Settings > Service Catalogs > Catalog Definition. Create the catalog 'Contact Reasons' with the IDs of section 3. One level is enough.", "15 categories"),
    ("In the catalog, select the entities phone call, chat and email. Check if in-person interaction is also offered.", "Entities are saved"),
    ("Check the names again, then activate the catalog.", "Status is active"),
    ("Accept a test call. On the right side of the Agent Desktop, select the category in the interaction.", "Reason can be selected and is saved"),
    ("All Settings > In-Person Interaction > In-Person Interaction Types. Use ZWLK Walk-in counter (Configuration Guide 4.2.4).", "Type is active"),
    ("Adapt the Interaction Log: show In-Person, hide fields that nobody uses.", "Form is short"),
])
d.body("SAP says that changes to the Interaction Log form do not apply to interactions from the widget (KBA 3573613). So it is not sure that the reason can be a mandatory field for calls. Test it (K05). If it is not possible, use training and the report 'Contacts without a reason'.", "Mandatory reason.")
d.body("The service chatService is for chat and for SMS. If it is missing, the customer opens, but SAP shows 'Failed to create interaction, please contact your administrator'. Then the contact is not counted.", "Common error.")

d.h("5. Report design")
d.h("5.1 Reports", 2)
table(["ID", "Report", "Rows and columns", "Filter", "User and use"], [
    ("R1", "Contacts per day", "Day by channel, number of contacts", "Last 30 days, inbound", "Supervisor: plan the staff"),
    ("R2", "Contact reasons (AN19)", "Reason by channel, number and share", "Month", "Management: what can move to the portal?"),
    ("R3", "Contacts per agent", "Agent by channel, number of contacts", "Week, only own team", "Supervisor: share the work fairly"),
    ("R4", "Contacts without a reason", "Agent, number and share", "Week", "Supervisor: data quality. Target below 5 % (proposal)"),
    ("R5", "Repeat contacts (AN04)", "Customer with 3 or more contacts in 30 days, last reason", "Last 30 days", "Supervisor: call the customer back"),
    ("R6", "Cases per agent (AN05)", "Standard story Agents Performance Metrics: open and closed cases by priority", "Week", "Supervisor: work without customer contact"),
], [0.4, 1.4, 2.2, 1.2, 1.8], size=8)
d.figure(figure(), "Layout of R1 and R2", 6.4)
d.h("5.2 Fields", 2)
table(["Field", "From", "Use"], [
    ("Counter", "Interaction", "Number of contacts. SAP recommends Counter, not Count"),
    ("Type: phone call, chat, email, in-person", "Interaction", "Channel. SMS and chat use the same object. The field Channel separates them"),
    ("Direction", "Interaction", "Inbound or outbound"),
    ("Start date and time", "Interaction", "Day, week, month, hour"),
    ("Owner", "Interaction", "Agent"),
    ("Category level 1", "Interaction", "Contact reason"),
    ("Customer", "Account or individual customer", "Repeat contacts"),
], [2.4, 1.8, 2.8], size=8.5)
d.body("The Solution Guide describes standard stories only for cases and emails. Check first that phone calls, chats and in-person interactions, with the fields above, are offered in the Query Designer (K09). If one is missing, use the list of that interaction with export to Excel until SAP offers the data.", "Check first.")
d.h("5.3 Build a report", 2)
steps("B", [
    ("The designer needs the service sap.crm.service.analyticsUserStoriesService with the app Design Stories. The Configuration Guide (10.12) names another service for designers, sap.crm.service.analyticsBusinessUserStoriesService. Test which one works in the tenant. SAP Analytics Cloud must be connected.", "Design Stories is visible"),
    ("All Settings > Analytics > Design Stories > New. Allow pop-ups in the browser.", "Query Designer opens"),
    ("Drag the analytical model of the interaction into the query. Select the fields of 5.2, with Counter.", "Preview shows data"),
    ("Finish, enter a name, and add charts and tables for R1 to R5. Use bar charts and one table with all numbers.", "Numbers are visible"),
    ("Save in Optimized View. For R6 copy the standard story. Never change the original that starts with SAP_.", "Own story is saved"),
    ("Design Stories > Assign/Unassign Roles. Assign the story to the supervisor role only.", "Supervisor sees it under Analytical Stories"),
    ("Build the stories again in production. They are not transported.", "Same numbers as a manual count of one day"),
])
d.body("If phone, chat and email are separate models, build one page for each channel and add the totals. Do not join the models with each other: a join can count the same contact more than once.", "Important.")

d.h("6. See what agents did")
table(["Need", "Where", "What you see"], [
    ("All changes of one agent", "All Settings > Logs and Changes > Changes. Select the entity, then filter Changed By and Changed On", "Who, when, which field. Export is possible"),
    ("All changes of one case or customer", "Open the record > Administrative Data", "The same for one record"),
    ("What happened with a customer", "Timeline in the Customer Hub", "Contacts, cases and events in order of time"),
    ("Sign in, sign out, access to personal data", "All Settings > Logs and Changes > Audit Logs", "Security events. For administrators and data protection only"),
], [1.7, 3.2, 2.1], size=8.5)
d.body("All Settings > Timeline > Timeline Configuration. Select Account and Individual Customer. Switch on Show on Timeline for the interactions and cases.", "Set up the timeline.")
table(["Data", "How long SAP keeps it"], [
    ("Change History", "First 6 months with all filters. Then as older data without the attribute filter, deleted after 3 years"),
    ("Timeline", "Up to 2 years in production, up to 3 months in a test tenant"),
    ("Audit log", "7 to 14 months, your setting. Standard is 7"),
], [1.7, 5.3], size=8.5)
for x in ("One entity at a time: for a full picture of one agent, check cases, customers, phone calls and tasks one after the other.",
          "If a record is deleted, its change history is deleted too.",
          "If NNWW must keep this data longer, export it. Check the public records rules (Configuration Guide 4.7)."):
    d.bullet(x)
d.body("Agree with HR and Legal who may see data about single agents and for what purpose. The number of contacts alone does not show good or bad work: a move-in takes longer than a bill copy.", "Employees.")

d.h("7. Tests")
table(["ID", "Test", "Expected", "Result"], [
    ("K01", "Accept a call in the widget, then end it", "1 phone call with start, end and agent", ""),
    ("K02", "Accept a chat and an SMS", "1 interaction each, channel is correct", ""),
    ("K03", "Enter a walk-in customer in the Interaction Log", "1 in-person interaction", ""),
    ("K04", "Open a customer and close it again", "No interaction", ""),
    ("K05", "End a call without a reason", "Write down if SAP stops the agent", ""),
    ("K06", "Transfer a call to a second agent", "Write down if SAP creates 1 or 2 interactions", ""),
    ("K07", "Change the subject of a case. Open Changes, entity Cases, filter by your user", "The change is listed with user and time", ""),
    ("K08", "Changes, entity Phone Calls, filter by your user", "The call of K01 is listed", ""),
    ("K09", "Query Designer: look for phone call, chat and in-person models", "All fields of 5.2 are there", ""),
    ("K10", "Count all contacts of one day by hand and compare with R1", "Same number", ""),
    ("K11", "Sign in as agent", "Reports and change lists are not visible", ""),
], [0.45, 2.9, 2.6, 1.05], size=8.5)
d.body("On 17 December 2026 phone calls from the dummy adapter were saved in the demo tenant, inbound and outbound (first part of K01). Chat and SMS were not saved yet: the customer was found, then the error of section 4 came. All other tests are open.", "Status.")

d.h("8. Decisions")
table(["No.", "Question", "Proposal", "Who"], [
    ("1", "List of contact reasons", "Section 3", "BPD-03"),
    ("2", "Rules for counting", "Section 2", "CS management"),
    ("3", "Where is the reason selected?", "Service Cloud V2 only", "BPD-03"),
    ("4", "Who sees reports about single agents?", "Own supervisor only", "HR, Legal"),
    ("5", "How long must activity data be kept?", "To be decided", "Records management"),
], [0.4, 2.8, 2.3, 1.5], size=8.5)

d.h("9. Sources")
for x in ("SAP Solution Guide for Service Cloud Version 2, 25 November 2026: 17.1 Timeline, 19.1.1 General Settings, 19.6 Session Information, 22.1 Service Catalogs, 47.1 Audit Logs, 47.2 Changes, 49.3 Stories.",
          "SAP KBA 3573613 (Interaction Log and CTI), 3665215 (outbound calls).",
          "NNWW SCv2 Configuration Guide: 4.2, 4.2.4, 5.0.0G, 10.12."):
    d.bullet(x)
d.save(OUT); print(OUT)
