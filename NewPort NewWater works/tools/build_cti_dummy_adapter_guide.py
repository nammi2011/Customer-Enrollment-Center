# -*- coding: utf-8 -*-
"""Word guide for the dummy phone adapter.
Usage: python tools/build_cti_dummy_adapter_guide.py <screenshot of the simulator during a call>
"""
import os
import sys
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Developments", "CTI Dummy Adapter", "CTI_Dummy_Adapter_Guide_v1.0.docx")
DATE = "17 December 2026"
d = BrandedDoc("Dummy Phone Adapter – Guide", f"Version 1.0  |  {DATE}")


def table(*a, **k):
    for r in d.table(*a, **k).rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def steps(p, rows):
    table(["Step", "What to do", "Check"], [(f"{p}{i}", a, b) for i, (a, b) in enumerate(rows, 1)], [0.5, 4.4, 2.15], size=8.5)


d.title("Dummy Phone Adapter", "Test the caller screen in SAP Service Cloud V2 without a phone system", f"Version 1.0  |  {DATE}")
d.h("1. What it is")
d.body("A small web page that plays the role of the phone system. You press Ring, Answer and Hang up. The page sends the same messages to Service Cloud V2 as a real adapter. "
       "No real call is made, and no phone licence is needed.")
d.figure(sys.argv[1], "The simulator with the adapter on the right. All customers are fictitious", 6.7)
table(["You can test", "You cannot test"], [
    ("Find the customer by phone number", "Sound, microphone and headset"),
    ("One customer, several customers, no customer, hidden number", "Zoom, queues and the real IVR"),
    ("Number with and without +1", "The real adapter product"),
    ("IVR data on the agent's screen", "Speed of the real phone system"),
    ("Phone call record with start time, end time and recording ID", "Real recordings. Play gives only a test tone"),
    ("Click to call, transfer and caller who hangs up", "Transfer between two agents with a real phone system"),
    ("XML and JSON messages", ""),
], [3.6, 3.45], size=8.5)

d.h("2. Try it on your computer first")
d.body("You need Node.js 20 or newer. It is already on the computer where the adapter was built.")
steps("A", [
    ("Open a command window in the folder 'CTI Dummy Adapter' and enter: node server.js", "The address is shown"),
    ("Open http://localhost:8080/simulator.html in Chrome or Edge.", "The text says 'Connected to'"),
    ("Select Ring, then Answer, then Hang up.", "The customer opens and the call is on the timeline"),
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
d.body("Service Cloud V2 does not accept a localhost address. For a quick test, start the adapter (A1) and, in a second window, a tunnel: cloudflared tunnel --url http://localhost:8080. It shows a temporary https address. The address can need several minutes before it works. It is public while the tunnel runs, and it changes after each start.", "Short cut.")
d.body("On 17 December 2026 test T01 worked in a demo tenant through such a tunnel: the customer was found by phone number, and the call was on the timeline with number, duration and recording. The other tests are open.", "Tested.")
d.body("The adapter only works inside pages of cloud.sap. If your tenant has another address, change FRAME_ANCESTORS in server.js and the function 'trusted' in events.js.", "Tenant address.")

d.h("4. Connect it to the test tenant")
d.body("Use a test tenant, never production, and only fictitious customers. All paths start at User Menu > System Settings.")
steps("C", [
    ("Test agent: the role has the service sap.crm.service.ctiService with the app sap.crm.ctiservice.uiapp.cti, the Phone Call service and the Agent Desktop service.", "Agent sees the CTI widget"),
    ("All Settings > CTI > CTI Configuration. Add a provider: Provider Name 'Dummy Phone', Provider ID 'DUMMY_CC', Provider URL 'https://<route>/index.html'. Switch on Activate Outbound Telephony. Call Attached Data: None.", "Provider is switched on"),
    ("Same screen, Channels: type Phone, ID 'PHONE', Identify Customer By 'Phone', Active on.", "Channel is active"),
    ("All Settings > General > Content Security Policy Settings. Add the domain only, without https:// and without /index.html, as Script Source and as Frame Source.", "Widget is not empty"),
    ("Agent Desktop > General Settings. Select Open Agent Desktop and Create Activity from Interaction, Inbound and Outbound.", "Saved"),
    ("Create or select fictitious test customers: one with its own number, and two with the same number. Numbers need +1.", "Customers can be found by search"),
    ("Sign out and in. Open the widget, then Settings, and enter the numbers of your test customers.", "The text says 'Connected to' with your tenant address"),
])

d.h("5. Run the tests")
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

d.h("6. Things SAP does not describe")
for x in ("SAP's guide gives no example for Transfer, for a caller who hangs up, or for the answer to an outbound call. The adapter sends a sensible message: TRANSFER, END, and ACCEPT with EventType OUTBOUND. A different result in the tenant is a finding, not always an error.",
          "SAP shows messages as XML in the sample code and as JSON in the text. One sample uses the tag ACTION. If nothing happens, change the message format first.",
          "Every message is listed under Messages with time and content. Use Copy to add it to a test report or an SAP case."):
    d.bullet(x)

d.h("7. If something does not work")
table(["Problem", "What to check"], [
    ("Widget is empty", "Content Security Policy (C4) and the address (B4)"),
    ("'Invalid policy URL'", "Enter the domain only (C4)"),
    ("Widget shows an old page", "Provider URL is saved, other providers are off. Sign out and in again"),
    ("Text 'Not connected. This address is not allowed'", "Tenant address is not in cloud.sap. See section 3"),
    ("Message says 'Sent', but nothing happens in SAP", "Other message format. Provider and channel are active (C2, C3)"),
    ("Customer is not found", "Number of the customer in SAP has +1. 'Send number with + and country code' is selected"),
    ("Click to call does nothing", "Activate Outbound Telephony (C2). The widget is open"),
], [2.9, 4.15], size=8.5)

d.h("8. After the test")
for x in ("Remove the provider and the security entry from the tenant. SAP allows 5 providers at most.",
          "Delete the app in the BTP cockpit."):
    d.bullet(x)
d.body("SAP guide for Third-Party CTI Providers (19 August 2026), SAP KBA 3705829.", "Sources.")
d.save(OUT); print(OUT)
