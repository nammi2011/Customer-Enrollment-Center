# -*- coding: utf-8 -*-
"""Word guide for the dummy contact center adapter (phone, chat, SMS, messaging apps, email).
Usage: python tools/build_cti_dummy_adapter_guide.py <screenshot of the simulator during a chat> <screenshot of sms.html>
"""
import os
import sys
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Developments", "CTI Dummy Adapter", "CTI_Dummy_Adapter_Guide_v1.1.docx")
DATE = "17 December 2026"
d = BrandedDoc("Dummy Contact Center Adapter – Guide", f"Version 1.1  |  {DATE}")


def table(*a, **k):
    for r in d.table(*a, **k).rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def steps(p, rows):
    table(["Step", "What to do", "Check"], [(f"{p}{i}", a, b) for i, (a, b) in enumerate(rows, 1)], [0.5, 4.4, 2.15], size=8.5)


d.title("Dummy Contact Center Adapter", "Test phone, chat, SMS, messaging apps and email in SAP Service Cloud V2", f"Version 1.1  |  {DATE}")
d.h("1. What it is")
d.body("A small web page that plays the role of the contact center system. You select a channel and play the customer and the agent. The page sends the messages that SAP describes for a real adapter. "
       "No real call is made, no real message is sent, and no licence is needed. All channels use one widget and one address.")
d.figure(sys.argv[1], "A chat in the simulator, with the adapter on the right. All customers are fictitious", 6.7)
table(["Channel", "Customer is found by", "What is saved in Service Cloud V2"], [
    ("Phone", "Phone number", "Phone call with start, end and recording ID"),
    ("Chat", "Email", "Chat with transcript"),
    ("SMS", "Phone number", "Message with transcript"),
    ("WhatsApp, Facebook Messenger, Instagram", "Phone number", "Message with transcript"),
    ("Email", "Email", "Email activity"),
], [2.6, 1.6, 2.85], size=8.5)
d.body("Sound, queues, routing, a real bot, several contacts at the same time, and real delivery of messages. These need the real contact center product.", "You cannot test:")

d.h("2. Try it on your computer first")
d.body("You need Node.js 20 or newer. It is already on the computer where the adapter was built.")
steps("A", [
    ("Open a command window in the folder 'CTI Dummy Adapter' and enter: node server.js", "The address is shown"),
    ("Open http://localhost:8080/simulator.html in Chrome or Edge.", "The text says 'Connected to'"),
    ("Select the channel Phone, then Ring, Answer and Hang up. Then select Chat, Customer writes, Accept, Send as agent and End chat.", "The customer opens. Call and chat are on the timeline"),
    ("Change the test case and try again.", "Result as described below the test case"),
])
d.body("The simulator is not SAP. It shows what we expect from Service Cloud V2. The real result comes from the tenant.", "Attention.")

d.h("3. Put it on a web address")
d.body("Service Cloud V2 needs an address that the agent's browser can open. Use SAP BTP, Cloud Foundry. A trial account is enough if your company allows it.")
steps("B", [
    ("Sign in to the SAP BTP cockpit. Open your subaccount > Cloud Foundry > Spaces > your space > Applications.", "List of applications is shown"),
    ("Select Deploy Application. Upload cti-dummy-adapter.zip as file and manifest.yml as manifest. With the command line tool: cf push", "State is 'Started'"),
    ("Open the application and copy its route. Open https://<route>/simulator.html", "Simulator works"),
    ("Write down https://<route>/index.html. This is the provider address.", "Address is ready for part C"),
])
d.body("Service Cloud V2 does not accept a localhost address. For a quick test, double-click start-test.cmd. It starts the adapter and a Cloudflare tunnel, and shows a temporary https address. The address can need 10 to 20 minutes before it works. It is public while the window is open. It changes after each start, so enter the new address in SAP (C2).", "Short cut.")
d.body("On 17 December 2026 test T01 worked in a demo tenant through such a tunnel: the customer was found by phone number, and the call was on the timeline with number, duration and recording. Chat: the customer was found by email, but the chat was not saved. A missing right is the most likely reason (section 9). Email: no reaction in the tenant. The other channels were tested only in the simulator.", "Tested.")
d.body("The adapter only works inside pages of cloud.sap. If your tenant has another address, change FRAME_ANCESTORS in server.js and the function 'trusted' in events.js.", "Tenant address.")

d.h("4. Connect it to the test tenant")
d.body("Use a test tenant, never production, and only fictitious customers. All paths start at User Menu > System Settings.")
steps("C", [
    ("Test agent: the role has the service sap.crm.service.ctiService with the app sap.crm.ctiservice.uiapp.cti, the Agent Desktop service, and the service of each channel that you test (see the table below).", "Agent sees the CTI widget"),
    ("All Settings > CTI > CTI Configuration. Add a provider: Provider Name 'Dummy Phone', Provider ID 'DUMMY_CC', Provider URL 'https://<route>/index.html'. Switch on Activate Outbound Telephony. Call Attached Data: None.", "Provider is switched on"),
    ("Same screen, Channels: add one row for each channel that you test. See the table below.", "Channels are active"),
    ("All Settings > General > Content Security Policy Settings. Add the domain only, without https:// and without /index.html, as Script Source and as Frame Source.", "Widget is not empty"),
    ("Agent Desktop > General Settings. Select Open Agent Desktop and Create Activity from Interaction, Inbound and Outbound.", "Saved"),
    ("Create or select fictitious test customers: one with its own number and email, and two with the same number and email. Numbers need +1. Use emails that end in example.com.", "Customers can be found by search"),
    ("Sign out and in. Open the widget, then Settings, and enter the numbers and emails of your test customers.", "The text says 'Connected to' with your tenant address"),
])

d.body("Values for steps C1 and C3. Switch Active on in each row.", "Channels.")
table(["Channel type", "ID", "Identify Customer By", "Service and app for the role (C1)"], [
    ("Phone", "PHONE", "Phone", "sap.crm.service.phoneService, app sap.crm.phoneservice.uiapp.phone"),
    ("Chat", "CHAT", "Email", "sap.crm.service.chatService, app sap.crm.chatservice.uiapp.chatInteraction"),
    ("SMS", "SMS", "Phone", "sap.crm.service.chatService, app sap.crm.chatservice.uiapp.messageInteraction"),
    ("Social media or messaging", "whatsapp, messenger, instagram (one row each)", "WhatsApp: Phone. Messenger: Email. Instagram: try both", "Same as SMS"),
    ("Email", "EMAIL", "Email", "sap.crm.service.emailService, app sap.crm.emailservice.uiapp.emailInteraction"),
], [1.1, 1.45, 1.3, 3.2], size=8.5)
d.body("The IDs PHONE, CHAT, SMS and EMAIL are our choice. The three IDs in small letters are SAP standard. The names of the types can be different on your screen. Skip a channel that your tenant does not offer.", "Note.")

d.h("5. Run the phone tests")
d.body("The IDs are those of the Phone (CTI) Integration Setup Guide v1.0, section 9. Write the results into its Excel checklist.")
table(["ID", "What to do in the adapter", "Expected in Service Cloud V2"], [
    ("T01, T02", "Test case T01. Ring, Answer, Hang up", "Notice, then the customer opens. Phone call with start and end time"),
    ("T03", "Enter the mobile number of the customer. Ring, Answer", "Same customer opens"),
    ("T04", "Test case T04", "The agent can choose the customer"),
    ("T05, T06", "Test cases T05 and T06", "No customer. The agent searches"),
    ("T07", "Test case T07. The number is sent without +1", "Write down the result"),
    ("T08", "Test case T08. Before, set Call Attached Data to Custom 1 in SAP. Repeat with the business partner in Custom_1", "Write down if, and with which value, the customer is found"),
    ("T09", "Open a wrong customer, then Session Information > Wrong Customer?", "The correct customer can be selected"),
    ("T10", "Answer, then Transfer", "Message is accepted. A second agent needs a real phone system"),
    ("T11", "Select a phone number of a customer in SAP", "Adapter shows 'Outbound call is active'"),
    ("T12", "Ring, then 'Caller hangs up'", "No phone call record"),
    ("T13", "Make two calls, one after the other", "No old notice stays"),
    ("T15", "Stop the application in the BTP cockpit", "Service Cloud V2 still works"),
    ("T16", "Settings > Message format. Repeat T01 with each format", "Write down which formats work"),
], [0.75, 3.35, 2.95], size=8.5)

d.h("6. Run the tests for the other channels")
d.body("The letter shows the channel: C chat, S SMS, W WhatsApp, F Facebook Messenger, I Instagram, E email. Example: C01 is the first chat test.")
table(["Test", "What to do in the adapter", "Expected in Service Cloud V2"], [
    ("01", "One customer. Customer writes (or Email arrives), then Accept", "Notice, then the customer opens"),
    ("02", "Several customers have the number or email", "The agent can choose the customer"),
    ("03", "Unknown number or email", "No customer. The agent searches"),
    ("04, not E", "No number or email is known", "No wrong customer is shown"),
    ("05, not E", "Bot asked for the account. Before, set Call Attached Data to Custom 1 in SAP", "Write down if the customer is found"),
    ("06, not E", "As 01. Send two messages as agent and as customer, then End", "The activity has the end time and the full transcript"),
    ("07, only C", "During the chat, select Update transcript", "The transcript is already visible before the chat ends"),
    ("08, not E", "Customer writes, then Customer leaves", "No activity is created"),
    ("09, S W F I", "Agent writes first", "Write down the result. SAP gives no example"),
    ("10", "Accept, then Transfer", "Message is accepted. A second agent needs a real system"),
], [0.95, 3.35, 2.75], size=8.5)
d.body("Tests 01 to 05 are in the list Test case of the adapter. For 06 to 10 use test case 01 and the buttons.", "Where to find them.")

d.h("7. SMS creates a case without an agent")
d.body("In the tests above, an agent accepts the SMS and creates the case. The page 'SMS creates a case' shows the other way: the case is created at once. The rules are in the design FS SC-I07 Inbound SMS to Case v0.1.")
d.figure(sys.argv[2], "SMS page after tests A01 and A02. All customers are fictitious", 6.4)
d.body("Start the adapter (A1) and open http://localhost:8080/sms.html. Nothing is sent to SAP.", "Without SAP.")
steps("D", [
    ("Select test case A01, then Send SMS.", "New case with customer and priority Immediate. The customer gets the case number"),
    ("Select A02, then Send SMS.", "No new case. The text is added"),
    ("Select 'Send the last SMS twice'.", "The second delivery is ignored"),
    ("Run A03 to A08.", "Result as described below the test case"),
    ("Switch on 'Service Cloud V2 does not answer' and send an SMS. Switch it off.", "The SMS waits. Then one case is created"),
])
d.body("This creates cases in a test tenant that stay there. Do this only in a test tenant, with fictitious customers.", "With real cases.")
steps("E", [
    ("You need a user that can sign in with name and password, and that may read customers and create cases, notes and chats.", "User is ready"),
    ("Double-click start-sms-live.cmd. Enter the tenant address, the user and the password yourself. The password is not shown and not saved.", "The page opens and shows your tenant in red"),
    ("Select the case type in SAP. If your tenant has ZINC, ZWQL and so on, these are used instead.", "List of case types is shown"),
    ("Enter the phone number of your test customer and a text. Select Send SMS.", "Step 3 shows the real case number"),
    ("Open this case in Service Cloud V2. Check customer, priority, description and timeline.", "SMS is linked to the case"),
    ("Close the window when you finish. Close the test cases in SAP.", "Page does not work any more"),
])
d.body("This page works only on your computer, on port 8090. Never open this port with a tunnel: everybody with the address could create cases. After a restart the service does not remember older cases.", "Important.")
d.body("The case part uses the interface that SAP publishes. It passed the automatic tests with a pretend SAP system, but it has not run in a tenant yet. Two values are assumptions: the channel 'SMS' and the object type 2886 for a case. If they are wrong, the case is still created, and the page says that the interaction was not saved or the link is missing in SAP.", "Not tested yet.")

d.h("8. Things SAP does not describe")
for x in ("SAP's guide gives no example for Transfer, for a customer who leaves before the agent answers, or for a contact that the agent starts. The adapter sends a sensible message: TRANSFER, END, and ACCEPT with EventType OUTBOUND. A different result in the tenant is a finding, not always an error.",
          "Email has no END message in SAP's guide. Done closes the email only in the adapter. The text of the email is not part of the message.",
          "SAP finds a messaging customer by phone number in its examples. Facebook and Instagram normally do not give the phone number of the user to a company. Test 04 and test 05 are important for these two channels.",
          "SAP shows messages as XML in the sample code and as JSON in the text. One sample uses the tag ACTION. If nothing happens, change the message format first.",
          "Every message is listed under Messages with time and content. Use Copy to add it to a test report or an SAP case."):
    d.bullet(x)

d.h("9. If something does not work")
table(["Problem", "What to check"], [
    ("Widget is empty", "Content Security Policy (C4) and the address (B4)"),
    ("'Invalid policy URL'", "Enter the domain only (C4)"),
    ("Widget shows an old page", "Provider URL is saved, other providers are off. Sign out and in again"),
    ("Text 'Not connected. This address is not allowed'", "Tenant address is not in cloud.sap. See section 3"),
    ("Message says 'Sent', but nothing happens in SAP", "Other message format. Provider and channel are active (C2, C3)"),
    ("Phone works, another channel does not", "The channel row exists and is active, and the ID is correct (C3). The role has the service of the channel (C1)"),
    ("'Failed to create interaction, please contact your administrator'", "The role needs the service of the channel with write access (C1). Then sign out and in. If it stays: press F12, open Network, and read the error code. chat.10006 means: missing right"),
    ("Email: no reaction in SAP", "Email row is active (C3). Perhaps SAP needs the real email first, and the adapter sends only the message. Then test email with SAP's own email channel"),
    ("SMS page: error 401 or 403", "401: user or password. 403: the user has no right for cases, notes or chats"),
    ("Customer is not found", "Identify Customer By is correct (C3). Number of the customer in SAP has +1. 'Send number with + and country code' is selected"),
    ("Click to call does nothing", "Activate Outbound Telephony (C2). The widget is open"),
], [2.9, 4.15], size=8.5)

d.h("10. After the test")
for x in ("Remove the provider and the security entry from the tenant. SAP allows 5 providers at most.",
          "Delete the app in the BTP cockpit."):
    d.bullet(x)
d.body("SAP guide for Third-Party CTI Providers (19 August 2026), Solution Guide for Service Cloud V2 (25 November 2026), SAP Business Accelerator Hub (17 December 2026), SAP KBA 3705829, 3566558 (older product) and 3799401.", "Sources.")
d.save(OUT); print(OUT)
