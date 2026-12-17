# -*- coding: utf-8 -*-
"""Word design SC-I08: automatic interaction when an agent saves a case without a recorded contact.
Usage: python tools/build_nnww_auto_interaction_design.py
"""
import os
import tempfile
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Gap Designs FDD-TDD", "FS SC-I08 Automatic Interaction from Case v0.1.docx")
DATE = "17 December 2026"


def figure():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    plt.rcParams["font.family"] = "Segoe UI"
    fig, ax = plt.subplots(figsize=(10, 2.5), dpi=200)
    ax.set_xlim(0, 100); ax.set_ylim(0, 25); ax.axis("off")

    def box(x, w, head, text, fill):
        ink = "black" if fill == "#EEF6F0" else "white"
        ax.add_patch(FancyBboxPatch((x, 4), w, 17, boxstyle="round,pad=0,rounding_size=1.2", fc=fill, ec="#0F5132", lw=1.2))
        ax.text(x + w / 2, 17.8, head, ha="center", va="center", fontsize=10.5, fontweight="bold", color=ink)
        ax.text(x + w / 2, 10.2, text, ha="center", va="center", fontsize=8.8, color=ink, linespacing=1.4)

    def arrow(a, b, label):
        ax.annotate("", xy=(b, 12.5), xytext=(a, 12.5), arrowprops=dict(arrowstyle="-|>", color="#0F5132", lw=1.6, mutation_scale=13))
        ax.text((a + b) / 2, 14.2, label, ha="center", va="bottom", fontsize=8.6, color="black", linespacing=1.3)

    box(0.5, 16, "Agent", "Saves a case with\nsource Phone\nor Walk-in", "#EEF6F0")
    box(26, 17, "Service Cloud V2", "Case with\ncustomer", "#0F5132")
    box(53, 20, "Interaction job", "Cloud Integration,\nevery 15 minutes:\nis a contact missing?", "#B45309")
    box(83, 16.5, "Service Cloud V2", "Interaction,\nlinked to the case,\non the timeline", "#0F5132")
    arrow(16.8, 25.7, "Save"); arrow(43.3, 52.7, "New\ncases"); arrow(73.3, 82.7, "Create\nor link")
    path = os.path.join(tempfile.mkdtemp(), "auto.png")
    fig.savefig(path, bbox_inches="tight", pad_inches=0.05); plt.close(fig)
    return path


d = BrandedDoc("Functional and Technical Design – SC-I08 Automatic Interaction from Case", f"NNWW  |  Version 0.1  |  {DATE}")


def table(*a, **k):
    for r in d.table(*a, **k).rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


d.title("SC-I08 Automatic Interaction from Case", "The system creates a missing customer contact when an agent saves a case", f"Newport News Waterworks  |  Functional and technical design  |  Version 0.1, draft  |  {DATE}")

d.h("1. Summary")
d.body("Calls that an agent accepts in the contact centre widget create an interaction automatically. This is standard. Contacts outside the widget are missing if the agent forgets the Interaction Log: a customer at the counter, or a call while the widget is not available. Then the number of contacts is too low.")
d.body("A small job checks the new cases every 15 minutes. If the agent selected the source Phone or Walk-in, and no contact is recorded, the job creates the interaction and links it to the case. The agent does nothing extra.", "Solution.")
d.body("First use the standard functions and measure the gap for 4 weeks with the report in section 8. Build this job only if more than 5 % of these cases have no interaction (proposal).", "Recommendation.")
table(["Item", "Value"], [
    ("ID and type", "SC-I08, interface. New ID, not yet in the Integration Register"),
    ("Process area", "BPD-03 Customer Interaction and Case Management"),
    ("Platform", "SAP Integration Suite, Cloud Integration, as for SC-I04 and SC-I07"),
    ("Related", "SC-I01 contact centre adapter, Contact Reporting and Agent Activity Setup Guide v1.0"),
    ("Status", "Draft for review. Nothing is built or tested"),
], [1.4, 5.6], size=8.5)

d.h("2. How it works")
d.figure(figure(), "Orange: new development. Dark green: Service Cloud V2. Light: agent", 6.8)
table(["Step", "What happens"], [
    ("1", "The agent creates a case, selects the customer and the source, and saves."),
    ("2", "The job reads the cases that were created by agents and are at least 30 minutes old."),
    ("3", "For each case it reads the interactions of this customer from the same day."),
    ("4", "It applies the rules of section 3: do nothing, link an existing interaction, or create a new one."),
    ("5", "The interaction is on the timeline of the customer, and it is counted in the reports."),
], [0.5, 6.5], size=8.5)
d.body("The agent may fill in the Interaction Log after the case. Without the waiting time there would be two records for one contact. The interaction is there at most about 45 minutes after the case.", "Why 30 minutes.")

d.h("3. Rules")
d.body("The rules are checked in this order. The first one that fits is used.")
table(["No.", "Situation", "Result"], [
    ("R1", "The case was not created by an agent, or the source is not Phone or Walk-in", "Nothing. Email, chat, SMS and portal have their own record. Back-office work is not a contact"),
    ("R2", "The case has no customer", "Nothing now. The case is in the report of section 8"),
    ("R3", "An interaction of any channel is already linked to the case", "Nothing"),
    ("R4", "The customer already has an interaction of the same channel on this day", "No new one. If there is exactly one and it has no case, link it to this case"),
    ("R5", "Source Phone", "Create a phone call and link it"),
    ("R6", "Source Walk-in, individual customer", "Create an in-person interaction, type ZWLK, and link it"),
    ("R7", "Source Walk-in, business account", "Nothing. SAP allows in-person interactions only for individual customers. The report counts the case (Configuration Guide 4.2.4)"),
], [0.45, 3.05, 3.5], size=8.5)
for lead, x in (("Opening a customer creates nothing.", "Agents also open customers to search or by mistake."),
                ("Several cases in one call:", "only the first case creates the interaction. The others fit R4."),
                ("Two visits on one day:", "they count as one contact if the agent does not use the Interaction Log. We accept this. Too few is better than double."),
                ("The source must be correct.", "Make the source a mandatory field for agents, without a default value. A case for internal work must not have the source Phone.")):
    d.bullet(x, lead)

d.h("4. Content of the interaction")
table(["Field", "Phone call (R5)", "In-person (R6)"], [
    ("subject", "'Auto: ' and the subject of the case", "The same"),
    ("Customer", "individualCustomer.id or account.id", "individualCustomer.id"),
    ("owner.id", "Agent who created the case", "The same"),
    ("categoryLevel1.id", "Contact reason, see below", "The same, if the catalog is available for in-person"),
    ("relatedObjects (objectId, type)", "ID of the case, type 2886", "The same"),
    ("direction", "INBOUND", "Not available"),
    ("startDateTime, endDateTime", "Time when the case was created, for both", "Not available. The time is the time of the job"),
    ("phoneNumber", "Empty. We do not know which number was used", "Empty"),
    ("externalId.displayId", "'AUTO-' and the case ID", "Not available"),
    ("personInteractionType", "Not available", "ZWLK Walk-in counter"),
], [2.0, 2.7, 2.3], size=8.5)
d.body("The job does not invent data. The length of the call is not known. Do not use these records for call time.", "Honest data.")
d.body("The technical user is 'Created By'. The agent is the owner. So every report can separate automatic and normal records.", "How to see that it is automatic.")
d.body("The job changes the case category into a contact reason, for example BP_HBL to CR_HBL (Setup Guide, section 3). No match: the reason stays empty.", "Contact reason.")

d.h("5. Other activities of the agent")
d.body("This version works for new cases only. For a change of an existing case we cannot know if the customer is on the phone or if it is back-office work.")
table(["Activity", "What we have today"], [
    ("Agent changes a case, customer data or a premise", "Change History shows user, time and field. No development"),
    ("Customer calls again about an open case", "Widget: automatic. Outside the widget: Interaction Log, linked to the case"),
    ("Agent answers a question and creates no case", "The same. Without a case the job cannot see the contact"),
], [3.0, 4.0], size=8.5)

d.h("6. Technical design")
d.body("Paths and fields are from the SAP Business Accelerator Hub, read on 17 December 2026. All paths start with https://<tenant>/sap/c4c/api/v1/.")
table(["Step", "Interface"], [
    ("New cases", "GET case-service/cases, filter on creation time and origin (source)"),
    ("Interactions of the customer", "GET phone-service/phoneCalls, person-interaction-service/personInteractions, chat-service/chats, and emails"),
    ("Create", "POST phone-service/phoneCalls or person-interaction-service/personInteractions"),
    ("Link to the case (R4)", "PATCH on the same path with the ID. Field relatedObjects. Keep the links that exist"),
], [2.0, 5.0], size=8.5)
table(["Part", "Design"], [
    ("Job", "One flow in Cloud Integration, every 15 minutes. One run at a time, one case after the other"),
    ("Time window", "From the last successful run minus 1 hour, until 30 minutes ago. After a stop the job reads all missing cases"),
    ("No double records", "R3 and R4 see what the job created before. For phone calls it also checks externalId 'AUTO-' and case ID"),
    ("Same day", "Time zone of Newport News (America/New_York), not UTC"),
    ("Settings without programming", "Sources, waiting time, type ZWLK, table of reasons, on/off switch"),
    ("User", "Own technical user. Read cases, customers, emails and chats. Read, create and change phone calls and in-person interactions. Nothing else"),
    ("Error", "3 attempts, then an alert. The next run tries again. Cases are never changed"),
], [1.7, 5.3], size=8.5)
d.body("Autoflow can send an event when a case is saved. But an event needs a queue for the 30 minutes, and a lost event is a lost contact. The job is simpler and repairs itself.", "Why not Autoflow.")
d.body("Autoflow alone cannot create an interaction. SAP's guide names email, event, notification, task and some actions for other objects, but not this one.", "Why not only standard.")

d.h("7. Tests")
table(["ID", "Test", "Expected"], [
    ("B01", "Case with source Phone, no call recorded", "1 phone call, linked, owner is the agent"),
    ("B02", "Accept a call in the widget, then create a case", "No second phone call. The call is linked to the case"),
    ("B03", "Case with source Walk-in, individual customer", "1 in-person interaction ZWLK"),
    ("B04", "Case with source Walk-in, business account", "No interaction. Case is in the report"),
    ("B05", "Case first, then the Interaction Log within 30 minutes", "Only the record of the agent"),
    ("B06", "Three cases in one call, outside the widget", "1 phone call"),
    ("B07", "Case from email, SMS, portal or S/4HANA", "Nothing"),
    ("B08", "Case without a customer", "Nothing. Case is in the report"),
    ("B09", "Open a customer and close it", "Nothing"),
    ("B10", "Start the job twice for the same time", "No double records"),
    ("B11", "Stop the job for 2 hours, then start it", "All missing interactions are created"),
    ("B12", "Case at 11:50 PM", "Phone call: date of the case. In-person: write down the date"),
    ("B13", "Existing link on an interaction, then R4", "The old link is still there"),
    ("B14", "Import of old cases", "Nothing"),
], [0.5, 3.4, 3.1], size=8.5)

d.h("8. Report to measure the gap")
d.body("List all cases of one week that were created by agents with the source Phone or Walk-in. Count how many have no linked interaction.")
table(["Result", "Meaning"], [
    ("Below 5 %", "The standard is good enough. Do not build this job"),
    ("5 % or more, only at the counter", "Train the counter staff first. Use the Interaction Log"),
    ("5 % or more, in all teams", "Build SC-I08"),
], [2.4, 4.6], size=8.5)

d.h("9. Steps to build")
table(["No.", "Step", "Who"], [
    ("1", "Switch on the standard (Setup Guide, section 4) and measure for 4 weeks", "Nammiai and NNWW"),
    ("2", "Decide if the job is needed. Confirm the rules", "NNWW Customer Service"),
    ("3", "Source mandatory for agents, values Phone and Walk-in, technical user", "Nammiai, Service Cloud V2"),
    ("4", "Build the job", "Nammiai, integration"),
    ("5", "Run B01 to B14 in the test tenant", "Nammiai and NNWW"),
    ("6", "Pilot with one team for 2 weeks (proposal). Check every automatic record", "NNWW"),
], [0.4, 4.6, 2.0], size=8.5)

d.h("10. Open points")
table(["No.", "Question", "For"], [
    ("1", "Are the limit of 5 %, the 30 minutes and 'one contact for each day and channel' correct?", "NNWW"),
    ("2", "Is the source Walk-in in the list of case sources? What are the codes for Phone and Walk-in?", "Nammiai"),
    ("3", "Can the interfaces filter by customer, time and source? If not, the job filters", "Nammiai"),
    ("4", "How do we get the employee ID of the owner from 'Created By' of the case?", "Nammiai"),
    ("5", "Does a change of relatedObjects replace the old links? (B13)", "Nammiai"),
    ("6", "May the names of agents be used in these reports?", "HR, Legal"),
], [0.4, 5.1, 1.5], size=8.5)

d.h("11. Sources")
for x in ("SAP Business Accelerator Hub: Interaction Phone Service, In-Person Interaction Service, Interaction Chat Service, Case Service (version 1.0.0, read on 17 December 2026).",
          "SAP Solution Guide for Service Cloud Version 2, 25 November 2026: 19.1.1, 19.3.6, 21.2, 39.1.1.3, 47.2. NNWW SCv2 Configuration Guide, 4.2.4 and 5.0.0G."):
    d.bullet(x)
d.save(OUT); print(OUT)
