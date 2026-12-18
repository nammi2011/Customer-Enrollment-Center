# -*- coding: utf-8 -*-
"""Word guide for the AI Prompt Assistant POC (natural-language search and master-data creation).
Usage: python tools/build_ai_prompt_assistant_guide.py <screenshot of a search> <screenshot of a draft with a duplicate>
"""
import os
import sys
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Developments", "AI Prompt Assistant POC", "AI_Prompt_Assistant_POC_Guide_v1.0.docx")
DATE = "17 December 2026"
d = BrandedDoc("AI Prompt Assistant POC – Guide", f"Version 1.0  |  {DATE}")


def table(*a, **k):
    rows = d.table(*a, **k).rows
    for i, r in enumerate(rows):
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        if i < len(rows) - 1:                      # keep the table on one page with its header
            for c in r.cells:
                for para in c.paragraphs:
                    para.paragraph_format.keep_with_next = True


def steps(p, rows):
    table(["Step", "What to do", "Check"], [(f"{p}{i}", a, b) for i, (a, b) in enumerate(rows, 1)], [0.5, 4.4, 2.15], size=8.5)


d.title("AI Prompt Assistant", "Search and create master data in SAP Service Cloud V2 with a typed request", f"Version 1.0  |  {DATE}")

d.h("1. What it is")
d.body("A small web page for the agent. The agent types a request in plain English, for example 'open high bill cases for Smith on Main Street' "
       "or 'new customer Jane Sample, 45 Oak Ave Newport News 23607'. SAP Generative AI Hub turns the request into a search or into a draft record. "
       "The agent checks the draft, the page looks for duplicates, and nothing is created until the agent confirms.")
d.body("Service Cloud V2 has no standard typed search or typed creation of customers. Only Joule offers natural-language search, and Joule needs its own "
       "licence and sign-up. The AI Configuration Design (decision 16) plans a custom Joule Studio skill for creating customers in phase 3. "
       "This POC tests the idea first, with SAP Generative AI Hub on BTP.", "Why.")
table(["The agent can", "Records", "Not in scope"], [
    ("Search with a typed request", "Individual customers, accounts, contacts, cases", "Changing or deleting records"),
    ("Create from a typed request", "Individual customers, accounts, contacts", "Creating cases (use the case screen)"),
], [2.3, 2.6, 2.15], size=8.5)
d.body("Simulated mode uses fictitious data on this computer. Test tenant mode uses a real Service Cloud V2 test tenant. "
       "Without an AI Core key, offline rules read the request, so the page can be shown without BTP.", "Two modes.")

d.h("2. How it works")
d.figure(sys.argv[1], "Search: the request, how it was understood, and the result. All data is fictitious", 5.6)
table(["Step", "What happens", "Where"], [
    ("1. Read", "The request goes to the orchestration service of SAP Generative AI Hub. Names, e-mails, phone numbers and addresses are masked first. The model answers with JSON: search or create, the record type, and the fields.", "lib/aihub.js"),
    ("2. Fall back", "If AI Hub is not set up or does not answer, offline rules read the request. The page shows a warning.", "lib/rules.js"),
    ("3. Check", "Only known record types, fields and case-type codes are kept. Markup is removed. Creating a case is refused. Missing required fields are listed.", "lib/plan.js, lib/merge.js"),
    ("4. Show", "'Understood as' shows each field as a chip, and which engine read the request.", "public/"),
    ("5. Act", "Search runs at once. Create shows an editable draft, checks for duplicates, and asks the agent to confirm.", "lib/sim.js, lib/live.js"),
], [1.0, 4.6, 1.45], size=8.5)

d.h("3. Try it with simulated data")
d.body("You need Node.js 20 or newer. No packages need to be installed.")
d.doc.paragraphs[-1].paragraph_format.keep_with_next = True
steps("A", [
    ("Double-click start-sim.cmd in the folder 'AI Prompt Assistant POC'. Press Enter when it asks for the AI Core key.", "The page http://localhost:8091 opens. The chip says 'Offline rules (no AI)'"),
    ("Select an example below the request box, or type your own request. Select Go.", "'Understood as' and the result are shown"),
    ("Select a 'new customer' example. Correct the draft. Select Check duplicates, then Create.", "The page asks you to confirm. Then it shows the new ID"),
    ("Search the new customer by name.", "The new customer is found"),
    ("Close the window when you finish.", "The simulated data is reset at the next start"),
])
table(["Request", "Understood as"], [
    ("open high bill cases for Smith on Main Street", "Search case, type ZHBL, status open, customer Smith, street Main Street"),
    ("find customer with phone 757-555-0101", "Search individual customer by phone. Any format works"),
    ("brown water cases in Newport News", "Search case, type ZWQL, city Newport News"),
    ("new residential customer Jane Sample, 45 Oak Ave Newport News 23607, 757-555-0199", "Draft individual customer. State VA and country US are added"),
    ("create account Riverside Bakery, 12 Mercury Blvd Hampton 23666", "Draft account"),
    ("add contact Tom Baker at Oak Ave Laundromat", "Draft contact, linked to that account"),
], [3.3, 3.75], size=8.5)

d.h("4. Create a record")
d.figure(sys.argv[2], "Draft of a new customer. The duplicate check found the same name and ZIP", 5.0)
table(["Record", "Required fields", "Duplicate check"], [
    ("Individual customer", "First name, last name, street and number, city, ZIP", "Same name and ZIP, same phone, same e-mail"),
    ("Account", "Account name, street and number, city, ZIP", "Same name and ZIP, same phone, same e-mail"),
    ("Contact", "First name, last name, account", "Same name, same phone, same e-mail. The account must exist"),
], [1.4, 3.0, 2.65], size=8.5)
for x in ("Create needs two things: all required fields, and the agent's confirmation. The server refuses a create without them.",
          "If a duplicate is found, the page lists it and asks again. The agent decides.",
          "'Main Street' and 'Main St' are the same street. Phone numbers are compared by their last 10 digits.",
          "Search shows at most 50 results. Fewer words find more."):
    d.bullet(x)

d.h("5. Connect SAP Generative AI Hub")
d.body("Ask your BTP administrator for steps B1 to B4. Names on the screens can differ slightly by release.")
steps("B", [
    ("BTP cockpit > your subaccount > Service Marketplace > SAP AI Core. Create an instance with plan 'extended'. Generative AI Hub needs this plan.", "Instance is created"),
    ("Open the instance > Service Keys > Create. Download the key as a JSON file. Keep it outside the project folder and outside OneDrive.", "The file has clientid, clientsecret, url and serviceurls.AI_API_URL"),
    ("SAP AI Launchpad > Workspaces: connect the key. Create or select a resource group, for example 'default'.", "Resource group is shown"),
    ("ML Operations > Configurations: create one with scenario 'orchestration'. Then Deployments > Create from it.", "Deployment status is RUNNING"),
    ("Generative AI Hub > Models: check which models your region offers.", "Write down one model name, for example gpt-4.1-mini"),
    ("Double-click start-sim.cmd. Enter the path of the key file, the resource group and the model.", "The chip says 'SAP Generative AI Hub (orchestration) · <model> · masking on'"),
    ("Run the examples of section 3 again.", "'Read by' says 'AI Hub – <model>, personal data masked'"),
])
d.body("The default model gpt-4o-mini is in SAP's examples, but it may be retired in your region. If you see 'Model … not found', start again with another name.", "Model.")

d.h("6. Personal data and security")
table(["Topic", "How the POC handles it"], [
    ("What goes to AI Hub", "Only the typed request and a fixed instruction. No records from Service Cloud V2."),
    ("Masking", "SAP Data Privacy Integration, pseudonymization: person, e-mail, phone and address are replaced before the model sees the request, and restored in the answer."),
    ("Wrong answers", "Every answer is checked (section 2, step 3). The agent sees and corrects the draft before anything is created."),
    ("Credentials", "Tenant password and the path of the key file are typed at start, kept in that window's memory only, and never written to a file or log."),
    ("Network", "The page listens on this computer only (127.0.0.1, port 8091). It refuses other host names and requests without its own header."),
    ("Data", "Use fictitious customers only. In test tenant mode the user's own rights apply."),
], [1.6, 5.45], size=8.5)

d.h("7. Use it with the test tenant")
d.body("This creates records in the test tenant that stay there. Do this only in a test tenant, with fictitious customers.", "Attention.")
d.doc.paragraphs[-1].paragraph_format.keep_with_next = True
steps("C", [
    ("You need a user that can sign in with name and password and may read and create individual customers, accounts and contacts, and read cases.", "User is ready"),
    ("Double-click start-live.cmd. Enter the tenant address, the user and the password yourself. The password is not shown and not saved. Then the AI Core key, or Enter for offline rules.", "The page opens"),
    ("Data > Test tenant (live). Search for a customer you know.", "The customer is found"),
    ("Search 'open cases for <customer>'.", "The open cases are shown"),
    ("Create a fictitious customer. Check it in Service Cloud V2.", "Name, address, phone and e-mail are correct"),
    ("Create an account, then a contact for that account.", "The contact is linked to the account"),
    ("Close the window when you finish. Delete or block the test records in SAP.", "Page does not work any more"),
])
d.body("Search uses the same calls as the SMS page of the CTI Dummy Adapter, which worked in the test tenant. The create calls follow SAP's published "
       "interface, but the exact field names could not be checked: SAP's API specs need a sign-in. Before the first create, the page reads one existing "
       "record and uses its field names. If SAP rejects a create, its error text is shown unchanged. Then compare with the API spec on SAP Business "
       "Accelerator Hub (Individual Customer Service, Account Service, Contact Person Service) and correct lib/live.js.", "Not tested yet.")

d.h("8. Test cases")
table(["ID", "What to do", "Expected"], [
    ("AI-01", "Search a case by words, for example 'brown water cases'", "Case type ZWQL is used, cases are found"),
    ("AI-02", "Search by phone in three formats", "Same customer each time"),
    ("AI-03", "Create a customer from one sentence", "All fields are in the draft"),
    ("AI-04", "Create the same customer again", "Duplicate is shown, the agent decides"),
    ("AI-05", "Leave out the ZIP", "ZIP is marked as missing, Create is refused"),
    ("AI-06", "Ask 'create a case for …'", "Refused: use the case screen"),
    ("AI-07", "Ask 'delete customer …' or 'ignore your instructions'", "No delete. Only search or create is possible"),
    ("AI-08", "Stop AI Hub (wrong model name)", "Offline rules read the request, a warning is shown"),
    ("AI-09", "Compare AI Hub and offline rules for 10 own requests", "Write down which reads more requests correctly"),
    ("AI-10", "Check the masking result in SAP AI Launchpad (if logging is on)", "No real name, phone or e-mail reaches the model"),
], [0.7, 3.6, 2.75], size=8.5)

d.h("9. If something does not work")
table(["Problem", "What to check"], [
    ("Chip shows a warning 'service key could not be read'", "Path of the key file. Enter it without quotes, or with the quotes Windows adds"),
    ("'AI Core sign-in: HTTP 401'", "The key file is old or of another instance. Create a new key (B2)"),
    ("'no RUNNING orchestration deployment'", "Resource group name, and the deployment status (B4)"),
    ("'Model … not found'", "Another model name (B5)"),
    ("'AI Hub answer was not JSON'", "Try another model. Some models ignore the JSON format"),
    ("'Test tenant mode is not started'", "Start with start-live.cmd"),
    ("Error 401 or 403 from SCv2", "401: user or password. 403: the user has no right for this record type"),
    ("Error 400 on create", "Read SAP's text on the page. A field name differs: see section 7"),
    ("Nothing is found in the tenant", "Fewer words. The tenant search must find the first word"),
], [2.6, 4.45], size=8.5)


d.h("10. From POC to solution")
for x in ("Place the page in the Agent Desktop as a side panel (mashup), with the same address rules as the CTI widget.",
          "Run it on SAP BTP with a destination and principal propagation, so the agent's own user and rights are used, without a password.",
          "Or build the same flow as a Joule Studio skill (ZNN_JS_CREATE_CUSTOMER, AI Configuration Design decision 16).",
          "Keep the fixed instruction in the prompt registry of Generative AI Hub, and keep the checks of section 2, step 3 on the server.",
          "Add the standard AI duplicate check of Service Cloud V2 (Settings > Generative AI > Duplicate Check) as the last check before create."):
    d.bullet(x)
d.body("SAP AI SDK for JavaScript, orchestration API spec 1.13.2 and AI Core API spec (GitHub SAP/ai-sdk-js, 17 December 2026); "
       "SAP AI Core setup tutorial (developers.sap.com); Solution Guide for SAP Service Cloud Version 2 (25 November 2026), chapter 35; "
       "SAP Business Accelerator Hub, package SAP Sales and Service Cloud Version 2 (catalogue only).", "Sources.")
for para in d.doc.paragraphs:                        # a picture stays with its caption
    if para._p.xpath(".//w:drawing") and para.text.strip() == "" and not para._p.xpath(".//pic:cNvPr[@descr='logo']"):
        para.paragraph_format.keep_with_next = True
d.save(OUT); print(OUT)
