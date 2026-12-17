# -*- coding: utf-8 -*-
"""Word design SC-I07: inbound SMS creates an interaction and a case in Service Cloud V2 without an agent.
Usage: python tools/build_nnww_sms_to_case_design.py <screenshot of sms.html>
"""
import os
import sys
import tempfile
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Solution Design", "Service Cloud", "Gap Designs FDD-TDD", "FS SC-I07 Inbound SMS to Case v0.1.docx")
DATE = "17 December 2026"


def figure():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    plt.rcParams["font.family"] = "Segoe UI"
    fig, ax = plt.subplots(figsize=(10, 4.3), dpi=200)
    ax.set_xlim(0, 100); ax.set_ylim(0, 43); ax.axis("off")

    def box(x, y, w, h, head, text, fill):
        ink = "black" if fill == "#EEF6F0" else "white"
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.2", fc=fill, ec="#0F5132", lw=1.2))
        ax.text(x + w / 2, y + h - 2.6, head, ha="center", va="center", fontsize=10.5, fontweight="bold", color=ink)
        ax.text(x + w / 2, y + (h - 4) / 2, text, ha="center", va="center", fontsize=8.8, color=ink, linespacing=1.4)

    def arrow(a, b, label, at, both=False, ha="center"):
        ax.annotate("", xy=b, xytext=a, arrowprops=dict(arrowstyle="<|-|>" if both else "-|>", color="#0F5132", lw=1.6, mutation_scale=13))
        ax.text(*at, label, ha=ha, va="center", fontsize=8.6, color="black", linespacing=1.3)

    EXT, NEW, SAP = "#EEF6F0", "#B45309", "#0F5132"
    box(0.5, 24, 13, 15, "Customer", "Mobile\nphone", EXT)
    box(22, 24, 16, 15, "SMS provider", "Utility number,\nSTOP and HELP", EXT)
    box(47, 24, 22, 15, "SMS service", "Cloud Integration:\nqueue, rules,\nno double cases", NEW)
    box(80, 24, 19.5, 15, "Service Cloud V2", "Interaction and case,\nrouting to the team", SAP)
    box(47, 3, 22, 13, "Monitoring", "Errors go to the\nsupport team", EXT)
    box(80, 3, 19.5, 13, "Team", "Works on the case,\nselects the customer\nif it is not clear", EXT)
    arrow((13.8, 31.5), (21.7, 31.5), "SMS,\nreply", (17.7, 35.6), both=True)
    arrow((38.3, 31.5), (46.7, 31.5), "Message,\nreply", (42.5, 35.6), both=True)
    arrow((69.3, 31.5), (79.7, 31.5), "Customer,\ncase, note", (74.5, 35.6), both=True)
    arrow((58, 23.7), (58, 16.3), "Error", (59.2, 20), ha="left")
    arrow((89.7, 23.7), (89.7, 16.3), "Case", (90.9, 20), ha="left")
    path = os.path.join(tempfile.mkdtemp(), "sms.png")
    fig.savefig(path, bbox_inches="tight", pad_inches=0.05); plt.close(fig)
    return path


d = BrandedDoc("Functional and Technical Design – SC-I07 Inbound SMS to Case", f"NNWW  |  Version 0.1  |  {DATE}")


def table(*a, **k):
    for r in d.table(*a, **k).rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


d.title("SC-I07 Inbound SMS to Case", "A customer sends an SMS. Service Cloud V2 gets the interaction and the case, without an agent", f"Newport News Waterworks  |  Functional and technical design  |  Version 0.1, draft  |  {DATE}")

d.h("1. Summary")
d.body("A customer sends an SMS to the utility, for example 'There is a water leak in front of my house'. Within a short time the case is in Service Cloud V2, with the customer, the text and the correct team. The customer gets the case number by SMS. No agent is needed for this, so it also works at night.")
d.body("SAP's guide describes automatic case creation for email only. For SMS a small integration is needed. It uses the standard interfaces of Service Cloud V2, which can save both the case and the SMS interaction.", "What has to be built.")
d.body("The Configuration Guide (4.2.2) says: no SMS at go-live, and two-way SMS with agents in Phase 2. This design is new scope. NNWW must decide if it becomes part of go-live or of Phase 2.", "Decision needed.")
table(["Item", "Value"], [
    ("ID and type", "SC-I07, interface. New ID, not yet in the Integration Register"),
    ("Process area", "BPD-03 Customer Interaction and Case Management"),
    ("Direction", "SMS provider to Service Cloud V2, and a reply to the customer"),
    ("Platform", "SAP Integration Suite, Cloud Integration, as for SC-I04"),
    ("Related", "SC-I01 contact centre adapter, SC-I04 cases from S/4HANA, Configuration Guide 4.2.2 and 5.0.0"),
    ("Status", "Draft for review. Nothing is built in SAP. A test page shows the rules (section 9)"),
], [1.4, 5.6], size=8.5)

d.h("2. How it works")
d.figure(figure(), "Orange: new development. Dark green: Service Cloud V2. Light: existing systems and people", 6.8)
table(["Step", "What happens"], [
    ("1", "The customer sends an SMS to the number of the utility."),
    ("2", "The SMS provider sends the message to the SMS service: sender, text, time and message ID."),
    ("3", "The service checks that the message really comes from the provider, saves it in a queue and confirms it."),
    ("4", "The service checks: message ID already known? STOP or HELP? Is a case from this number still open?"),
    ("5", "It searches the customer in Service Cloud V2 by phone number, and it finds the topic by words in the text."),
    ("6", "It creates the case with the text as description, and the SMS as an interaction that is linked to the case. If a case is open, it only adds the SMS."),
    ("7", "Service Cloud V2 sets the service level and the team with the rules that exist for all cases."),
    ("8", "The customer gets one reply with the case number."),
], [0.5, 6.5], size=8.5)

d.h("3. Rules")
d.h("3.1 New case, existing case or no case", 2)
d.body("The rules are checked in this order. The first one that fits is used.")
table(["No.", "Situation", "Result", "Reply"], [
    ("R1", "The message ID is already known", "Ignore", "No"),
    ("R2", "STOP, UNSUBSCRIBE, CANCEL, END, QUIT", "No case. No more messages to this number", "By the provider"),
    ("R3", "START", "No case. Messages are allowed again", "By the provider"),
    ("R4", "HELP, INFO", "No case", "Standard help text"),
    ("R5", "Empty message without a picture", "No case", "No"),
    ("R6", "The SMS is urgent, and the open case from this number has another case type", "New case", "Yes, with case number"),
    ("R7", "A case from this number is open, and the last SMS is not older than 7 days", "Add the SMS to this case", "No"),
    ("R8", "Short answer such as 'OK' or 'Thanks', and no open case", "No case", "No"),
    ("R9", "Everything else", "New case", "Yes, with case number"),
], [0.45, 3.35, 2.0, 1.2], size=8.5)
d.body("7 days is our proposal. If a customer sent STOP and later reports a leak, the case is still created. Only the reply is not sent.", "Notes.")
d.h("3.2 Customer", 2)
table(["Customers with this phone number", "Result"], [
    ("One", "The case gets this customer. The agent still verifies the person before talking about the account"),
    ("Several", "The case has no customer. The agent selects the correct one"),
    ("None", "The case has no customer. The agent searches or asks for the address"),
], [2.4, 4.6], size=8.5)
d.body("The service never selects a customer by chance. The reply never contains a name, an address, a balance or other account data, because a phone number can belong to another person today.", "Privacy.")
d.page_break(); d.h("3.3 Topic, case type and priority", 2)
d.body("First match wins. Case types, priorities and teams are those of the Configuration Guide (5.0.0, 5.0.0A, 5.0.0Q). The words are a first proposal, in English with a few Spanish words.")
table(["No.", "Topic", "Example words", "Case type", "Priority", "Team"], [
    ("1", "Water quality, illness", "sick, ill, vomiting, rash", "ZWQL", "Immediate", "Water Quality"),
    ("2", "Leak, main break, no water", "leak, burst, flood, no water, fuga, sin agua", "ZINC", "Immediate", "Field Services Dispatch"),
    ("3", "Water quality", "brown, cloudy, smell, taste, rust", "ZWQL", "Normal", "Water Quality"),
    ("4", "High bill", "high bill, bill doubled", "ZHBL", "Normal", "Customer Service Center"),
    ("5", "Payment", "payment plan, cannot pay, extension", "ZPAY", "Normal", "Credit & Collections"),
    ("6", "Billing", "bill, charge, payment, factura", "ZBIL", "Normal", "Customer Service Center"),
    ("7", "Moving", "moving out, new address", "ZMOV", "Normal", "Customer Service Center"),
    ("8", "Meter", "meter", "ZMTR", "Normal", "Metering & AMI"),
    ("9", "Other question", "no word matches", "ZACC (to be confirmed)", "Normal", "Customer Service Center"),
], [0.4, 1.35, 2.05, 1.05, 0.8, 1.35], size=8)
for x in ("If a text can be urgent, it is treated as urgent. 'I have not seen a leak' also creates an urgent case. This is safer than a missed leak. The agent changes the type.",
          "'My water is off' can also mean a disconnection for an unpaid bill. The agent checks this first.",
          "For water quality with illness, set the category 'Health / illness reported'. Otherwise the service level is SL-REG and not SL-URG.",
          "The team comes from the routing rules in Service Cloud V2. The service does not set it. Two routing points need a decision: ZHBL goes to Billing only after the hand-off, and ZMTR goes to Metering & AMI only with a meter or AMI category.",
          "Artificial intelligence can replace the word list later. Start with the words, because everyone can read and test them."):
    d.bullet(x)
d.h("3.4 Replies", 2)
table(["When", "Text (proposal)"], [
    ("New case", "Thank you. We received your message. Your case number is [number]."),
    ("New urgent case", "Thank you. We received your message. Your case number is [number]. If it is dangerous, call [phone number] now."),
    ("HELP", "Newport News Waterworks. Write your question, or call [phone number]. Reply STOP for no more messages."),
], [1.4, 5.6], size=8.5)
d.body("The service sends only one reply for each new case. This also stops an endless exchange with an automatic answer on the other side. The texts need the approval of NNWW, also in Spanish.", "Why not more.")
d.h("3.5 Content of the message", 2)
for x in ("Card numbers and social security numbers are removed before anything is saved in SAP. The provider still has the original text, so its storage time must be short.",
          "A picture stays at the provider. The case shows that there is a picture. Copying it into the case is a later step.",
          "Messages and cases are public records. The storage time follows the Configuration Guide, 4.7."):
    d.bullet(x)

d.h("4. Where the SMS comes from")
d.body("The service needs a provider that sends each message to us at once, with its text.")
table(["Option", "Can it send the SMS to us?", "Good", "Not good"], [
    ("A. Zoom Contact Center (planned)", "Not confirmed. Zoom describes an event for a new SMS contact, but without the text. We could not read all pages", "One system for phone and SMS", "May not work. Ask Zoom before any build"),
    ("B. SMS provider such as Twilio", "Yes. Documented: sender, text and message ID go to our web address", "Works today, easy to change later", "One more contract and one more phone number"),
    ("C. AWS End User Messaging", "Yes, through its message topic", "Good if Amazon Connect replaces Zoom", "One more step between SMS and service. Messages can come in the wrong order"),
    ("D. Forward the SMS as an email", "Depends on the provider", "Almost no development. SAP creates cases from email as standard", "The customer is not found by phone number. Every 'Thanks' can create a case. The interaction is an email. No reply by SMS"),
], [1.5, 1.95, 1.65, 1.9], size=8)
d.body("Ask Zoom the question in section 10 first. If the answer is no, use option B with its own number only for this purpose. Option D is a fallback for a pilot.", "Recommendation.")
d.body("One phone number must have one way only. If the same SMS goes to a Zoom agent and to this service, there are two records for one message.", "Important.")
d.body("In the United States, messages from an application over a normal 10-digit number need a registration of the company and the purpose (A2P 10DLC). This takes time. Start early.", "Registration.")

d.h("5. Data in Service Cloud V2")
d.body("Paths and field names are from the SAP Business Accelerator Hub, read on 17 December 2026. All paths start with https://<tenant>/sap/c4c/api/v1/.")
table(["Step", "Interface", "Use"], [
    ("Find customer", "GET individual-customer-service/individualCustomers and account-service/accounts", "Phone and mobile number in defaultCommunication"),
    ("Text of the case", "POST note-service/notes", "htmlContent = phone number and text. Returns the note ID"),
    ("Create case", "POST case-service/cases", "See the next table"),
    ("Save the SMS", "POST chat-service/chats", "SAP names SMS as one of the channels of this interface"),
    ("Status of the case", "GET case-service/cases/{id}", "Is the case still open? (R6, R7)"),
], [1.2, 3.3, 2.5], size=8.5)
table(["Object", "Field", "Value"], [
    ("Case", "subject", "'SMS: ' and the first 60 characters of the text"),
    ("Case", "caseType, priority", "From rule 3.3. The priority is a code. Read the codes from case-service/priorities"),
    ("Case", "origin", "Source SMS. Check if the code exists in the tenant, as for 'Social media' (4.2.3)"),
    ("Case", "description.noteId", "ID of the note with the text"),
    ("Case", "individualCustomer.id or account.id", "Only if exactly one customer was found"),
    ("Case", "Extension fields (new)", "SMS phone number, time of the last SMS. Needed for R6, R7 and for cases without a customer"),
    ("Interaction", "direction, phoneNumber, startDateTime, transcript", "INBOUND, number of the customer, time, text"),
    ("Interaction", "channel", "Channel ID for SMS. Check in the tenant"),
    ("Interaction", "externalId.displayId", "Message ID of the provider, at most 35 characters"),
    ("Interaction", "relatedObjects (objectId, type)", "ID of the case. Type of a case is probably 2886. Check in the tenant"),
], [0.9, 2.6, 3.5], size=8.5)
d.body("The interface does not ask for the SMS channel in the widget. So this design works without the contact centre widget and without its licence.", "Good to know.")

d.h("6. Technical design")
table(["Part", "Design"], [
    ("Inbound flow", "HTTPS address in Cloud Integration. Checks the signature of the provider, writes the message into a queue, answers at once. It does not wait for Service Cloud V2"),
    ("Processing flow", "Reads the queue and applies rules R1 to R9 and 3.2 to 3.5. Works on messages of the same phone number one after the other"),
    ("Reply flow", "Sends the reply through the provider. An error here never creates a second case"),
    ("No double cases", "Message IDs are kept for 30 days (proposal) in the Idempotent Process Call of Cloud Integration"),
    ("Word list, replies, 7 days", "Configuration of the flow, not program code. NNWW can change them with a transport"),
    ("User for Service Cloud V2", "Own technical user. Rights: read customers and accounts, create and read cases, notes and chat interactions. Nothing else"),
    ("Secrets", "In the secure store of Integration Suite, never in the flow"),
    ("Retry", "Service Cloud V2 does not answer: 3 attempts, then an alert, as for SC-I04. The message stays in the queue and is not lost"),
    ("Case saved, interaction failed", "Retry only the interaction, never the case"),
    ("Monitoring", "Cloud Integration monitor, alert to the support team. Daily check: number of SMS at the provider = new cases + added + no case"),
], [1.7, 5.3], size=8.5)
d.body("Queues in Cloud Integration depend on the edition of Integration Suite. Check the contract. A small application on SAP BTP is the other way, but it is one more component to operate.", "Check.")
d.body("An SMS at night with priority Immediate must reach a person. The case alone does not wake up anybody. Use the after-hours process of the operations desk for ZINC and ZWQL (Configuration Guide 4.2).", "Outside business hours.")

d.h("7. Tests")
d.body("A01 to A08 have the same IDs as in the test page (section 9).")
table(["ID", "Test", "Expected"], [
    ("A01", "Leak, one customer", "Case ZINC, Immediate, with customer and interaction. Reply with case number"),
    ("A02", "Second SMS to the same case", "No new case. SMS is added. No reply"),
    ("A03", "High bill, two customers with this number", "Case ZHBL without customer. The agent selects one"),
    ("A04", "Brown water, unknown number", "Case ZWQL without customer"),
    ("A05", "'Thanks' without an open case", "No case"),
    ("A06", "STOP, then 'leak'", "STOP: no case. Leak: case, but no reply"),
    ("A07", "HELP", "Help text, no case"),
    ("A08", "Text with a card number", "Number is not visible anywhere in SAP"),
    ("A09", "The same message is delivered twice", "One case"),
    ("A10", "Two messages of one number in the same second", "One case with two messages"),
    ("A11", "Service Cloud V2 is not available", "Message waits. After recovery one case, nothing is lost"),
    ("A12", "Case is closed, then a new SMS", "New case"),
    ("A13", "Open bill question, then a leak from the same number", "Second case with priority Immediate"),
    ("A14", "Wrong signature", "Message is refused, entry in the monitor"),
    ("A15", "Interaction cannot be saved", "One case, the interaction is sent again later"),
    ("A16", "Leak at 2 AM", "On-call person is informed within the agreed time"),
], [0.5, 3.0, 3.5], size=8.5)

d.h("8. Steps to build")
table(["No.", "Step", "Who"], [
    ("1", "Decide scope (go-live or Phase 2) and SMS provider", "NNWW"),
    ("2", "Number, registration, STOP and HELP at the provider", "NNWW and provider"),
    ("3", "Review rules, words and reply texts, also in Spanish", "NNWW Customer Service, Legal"),
    ("4", "Case source SMS, two extension fields, technical user", "Nammiai, Service Cloud V2"),
    ("5", "Build the three flows", "Nammiai, integration"),
    ("6", "Run A01 to A16 in the test tenant", "Nammiai and NNWW"),
    ("7", "Pilot with one topic, for example leaks. Check every case for 2 weeks (proposal)", "NNWW"),
], [0.4, 4.6, 2.0], size=8.5)

d.h("9. Try it now")
d.body("The dummy adapter has a new page, 'SMS creates a case'. It shows the rules of section 3 without SAP and without a real SMS. The same page can also create real cases in a test tenant from your computer. The guide of the dummy adapter explains both.")
d.figure(sys.argv[1], "Test page after A01 and A02. All customers are fictitious", 6.6)
d.body("On 17 December 2026 the rules and the connection passed 20 automatic tests, with a pretend SAP system. Nothing was tested in a real tenant yet.", "Tested.")

d.h("10. Open points")
table(["No.", "Question", "For"], [
    ("1", "Can Zoom Contact Center send an inbound SMS with its text to our web address, before an agent answers? With which licence?", "Zoom"),
    ("2", "Is this part of go-live or of Phase 2?", "NNWW"),
    ("3", "How many SMS per month are expected? This decides the price", "NNWW"),
    ("4", "Who is informed at night, and how fast?", "NNWW operations"),
    ("5", "Which customers agreed to get SMS? Is a reply to their own SMS allowed without more consent?", "NNWW Legal"),
    ("6", "Case type for other questions: ZACC, or a new type?", "BPD-03"),
    ("7", "Values in the tenant: source code for SMS, channel ID, object type of the case", "Nammiai"),
    ("8", "Does the edition of Integration Suite contain queues?", "Nammiai"),
], [0.4, 5.1, 1.5], size=8.5)

d.h("11. Sources")
for x in ("SAP Business Accelerator Hub: Case Service, Interaction Chat Service, Hyper Notes Service, Individual Customer Service, Account Service (version 1.0.0, read on 17 December 2026).",
          "SAP Solution Guide for Service Cloud Version 2, 25 November 2026: 19.1.9, 19.3, 21.2, 39.1.",
          "Twilio: Webhook request, Security, A2P 10DLC. AWS End User Messaging: Two-way SMS. Zoom: Contact Center webhooks (only partly read).",
          "NNWW SCv2 Configuration Guide, 4.2.2, 5.0.0, 5.0.0A, 5.0.0Q. FS SC-I04 v0.1."):
    d.bullet(x)
d.save(OUT); print(OUT)
