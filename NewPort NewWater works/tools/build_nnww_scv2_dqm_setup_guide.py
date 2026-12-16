# -*- coding: utf-8 -*-
"""Word guide: activate SAP DQM and connect it to SAP Service Cloud V2 for address validation.
Usage: python tools/build_nnww_scv2_dqm_setup_guide.py
"""
import os
from docx.oxml import OxmlElement
from nnww_docx_style import BrandedDoc
import dqm_address_content as C

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Solution Design", "Service Cloud", "Latest Docs",
                   "NNWW_SCv2_DQM_Address_Validation_Setup_Guide_v1.0.docx")
DATE = "16 December 2026"
d = BrandedDoc("NNWW – SAP DQM Address Validation Setup Guide", f"Version 1.0  |  {DATE}")


def table(*a, **k):
    t = d.table(*a, **k)
    for r in t.rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    return t


def steps(prefix, rows):
    table(["Step", "What to do", "Check"], [(f"{prefix}{i}", a, b) for i, (a, b) in enumerate(rows, 1)], [0.5, 4.5, 2.05], size=8.5)


d.title("SAP DQM Address Validation", "How to activate SAP Data Quality Management and connect it to SAP Service Cloud V2",
        f"Newport News Waterworks  |  Version 1.0  |  {DATE}")
d.body("SAP Data Quality Management (DQM) checks and corrects addresses while the agent works. SAP delivers the integration with "
       "Service Cloud V2 as a ready-made package, so no custom development is needed. The steps follow SAP's guides. They were not tested in a tenant yet.")
d.h("1. How it works")
d.figure(C.figure(), "Address check with DQM", 6.8)
table(["Where the address comes from", "Checked by DQM?"], [
    ("Account or individual customer: agent selects Validate Address", "Yes"),
    ("Agent selects a suggestion while typing", "Yes"),
    ("Move-in step 3, new mailing address: agent selects Next", "Yes, by itself. There is no button in this step"),
    ("Customer created through the portal or another interface", "No"),
    ("Migrated addresses", "No"),
    ("Premise addresses", "No. They come from S/4HANA"),
    ("PO box, and forwarding address in move-out", "Not described by SAP. Test it"),
], [4.2, 2.85], size=8.5)

d.h("2. Before you start")
for a, b in (
        ("Decide.", "Design G10, open point IN-09, must choose DQM. This guide is option B of that design."),
        ("Licence.", "DQM is not on the Bill of Materials. A trial can use the free plan: 1,000 transactions or 30 days, and no productive use."),
        ("Privacy.", "Customer addresses leave Service Cloud V2 and go to SAP DQM. Get the City's approval first."),
        ("Exception rule.", "Agree what an agent does when DQM does not know a correct address, for example new construction."),
        ("People.", "Administrators for SAP BTP, Integration Suite and Service Cloud V2."),
        ("Cost.", "Test systems call the same live, paid service as production. Plan the number of test addresses.")):
    d.bullet(b, a)
d.body("Write these values down while you work. Keep the secret in the City's password store, never in a document or an e-mail.", "Values you need.")
table(["Value", "From step", "Used in step"], [
    ("DQM address (uri), token URL, client ID, client secret", "A7", "B2, B3"),
    ("Cloud Integration runtime URL and sign-in for Service Cloud V2", "B5", "C1"),
    ("Endpoint paths of both integration flows", "B5", "C4"),
    ("Service Cloud V2 address and technical user for the integration", "Existing integration setup", "B2, B3"),
], [4.0, 1.6, 1.45], size=8.5)

d.h("3. Part A: activate DQM in SAP BTP")
steps("A", [
    ("Global account > Subaccounts. Use an existing subaccount or create one. SAP's guide names the AWS regions US East (VA) cf-us10 and Frankfurt cf-eu10. Use US East.", "Region shows cf-us10"),
    ("In the subaccount, select Enable Cloud Foundry and create a space.", "Space is listed"),
    ("Global account > Entitlements > Entity Assignments. Select the subaccount, then Configure Entitlements > Add Service Plans. Search for 'Data Quality Services'.", "Data Quality Services and Data Quality Services UI are listed"),
    ("Select both, add the plans, and save.", "Both are assigned to the subaccount"),
    ("Subaccount > Services > Service Marketplace > Data Quality Services > Create. Plan: free for a trial, professional for production. Do not use standard; SAP plans to end it.", "Right plan selected"),
    ("Select the space and enter an instance name. For sign-in with OAuth, leave the parameters empty. Select Create Instance.", "Status: Created"),
    ("Services > Instances. Open the menu (…) of the instance and select Create Service Key. Enter a name and create it. Open the key.", "Client ID, client secret, token URL and uri are shown"),
    ("Optional: Service Marketplace > Data Quality Services UI > Create. This opens SAP's screen for DQM settings.", "Application opens"),
])
d.body("The DQM address is https:// + uri + /dq. If the uri already starts with https://, do not add it again.", "Address.")
d.body("Create a new instance with the professional plan for production. A change from free to professional needs an extra parameter (xsappname). Without it, the old plan stays active.", "Trial and production.")

d.h("4. Part B: set up Cloud Integration")
steps("B", [
    (f"Integration Suite > Discover. Find the package '{C.PKG}' (version 1.0.2 or later) and copy it to the Design workspace.", "Package is in Design"),
    ("Monitor > Manage Security Material. Create an OAuth2 client credentials entry for DQM with the values from A7. Create the credentials for Service Cloud V2.", "Both entries are deployed"),
    (f"Configure the flow '{C.FLOW_CLEANSE}' and the flow '{C.FLOW_REGION}'. Enter the addresses and the names of the credentials.", "No required value is empty"),
    ("Deploy both flows.", "Both show Started"),
    ("Monitor > Manage Integration Content. Write down the runtime URL and the endpoint path of each flow.", "Two endpoint paths"),
])
d.body("The parameter names inside the flows are visible only after sign-in. They were not read for this guide. The OAuth2 entry in B2 is our conclusion from the DQM service key. Follow the package if it asks for something else.", "To confirm.")

d.h("5. Part C: configure Service Cloud V2")
d.body("All paths start at User Menu > System Settings > All Settings.")
steps("C", [
    ("Integration > Communication Systems > Create. Create the system that represents DQM. Host name: the Cloud Integration runtime URL from B5, not the DQM address. Enter the sign-in and activate it.", "System is active"),
    (f"Integration > Communication Configurations. Show the SAP-delivered configurations, open the template '{C.TEMPLATE}' and select Copy.", "The copy opens"),
    ("In the copy, select the communication system from C1.", "System is filled"),
    ("Compare the target API paths with the endpoint paths from B5 and correct them. Save and activate the configuration.", "Configuration is active"),
    (f"In the scheduled outbound configurations, open '{C.SCHEDULE}' and select Immediate Run. Since 1 October 2026 a recurring run is possible only for employee replication.", "Run is finished"),
    (f"Integration > Message Monitoring. Open the inbound message '{C.MESSAGE}' and look at the section 'unmappedRegion' in the payload.", "List of regions that were not matched"),
    (f"Integration > Value Mapping. Open the group '{C.GROUP}'. Add each missing US state by hand. A state that is not mapped stays empty in the address.", "All US states are mapped, VA first"),
    (f"Open the copied configuration again and select the value mapping group '{C.GROUP}'. Save.", "Group is filled"),
])

d.h("6. Part D: roles and address check")
steps("D", [
    ("Spatial Services > General. The switch Address Validation turns on the check with HERE Maps. DQM replaces HERE Maps as soon as it is connected, and it works even when the switch is off.", "Setting agreed and written down"),
    ("Business roles. Add the business service spatialService (sap.crm.spatialservice.uiapp.spatial) and the app spatialAdmin to the administrator role.", "Administrator can open Spatial Services"),
    ("Optional: limit DQM to some business partner types with dynamic property rules, for example to save cost. SAP Note 3730680.", "Rule works for the selected types"),
    ("Keep the standard address fields visible. SAP does not support hiding them.", "Fields are visible"),
])

d.h("7. Tests")
d.body("Use fictitious customers. Write the result and the number of DQM calls into the test record.")
table(["ID", "Test", "Expected result"], C.TESTS, [0.5, 3.5, 3.05], size=8.5)

d.h("8. If something does not work")
table(["Problem", "What to check"], [
    ("Validate Address is greyed out", "Communication system and configuration, country or region code, and expired certificates. See SAP Note 3745754; the full text needs an SAP sign-in."),
    ("The validation screen does not open in move-in step 3", "DQM is not fully set up. Repeat the checks in part C. SAP Note 3748654."),
    ("The state is empty after the check", "The state is not mapped. Repeat C6 and C7."),
    ("Sign-in error between Cloud Integration and DQM", "Client ID, secret and token URL from A7. With client certificates: they end after 7 days unless you set a longer time."),
    ("No message arrives in Cloud Integration", "Host name in C1 and API paths in C4."),
    ("S/4HANA rejects an address that DQM accepted", "The two systems use different address data. Compare both and agree which one decides."),
    ("The cause is not clear", "Open an SAP incident with component CEC-CRM-INT."),
], [2.5, 4.55], size=8.5)

d.h("9. Move to QA and production")
for x in ("Repeat parts A to D for each system. Use a separate service key for each one.",
          "Production needs the professional plan and a signed licence.",
          "Run the region mapping again in each system, and after SAP adds regions.",
          "After go-live, compare the DQM usage in SAP BTP with the plan every month.",
          "DQM usually counts one transaction for each address it checks. A type-ahead suggestion counts when the agent selects it."):
    d.bullet(x)

d.h("10. Open points")
table(["Open point", "Who answers"], [
    ("Price and contract for the professional plan", "SAP account team"),
    ("Is the US address data certified by the postal service (USPS)? SAP lists US coverage down to apartment level. The DQM pages we read do not mention a certification.", "SAP"),
    ("Can an agent save an address that DQM does not accept?", "Tests T05 and T13"),
    ("PO box and forwarding address", "Tests T07 and T11"),
    ("How to check addresses from the portal. DQM does not check them.", "BPD-01 workshop, design G10"),
], [5.0, 2.05], size=8.5)
d.body("The Configuration Reference v1.20, section SP3, says that Service Cloud V2 calls DQM directly and without Cloud Integration. "
       "SAP's integration guide of 27 October 2026 says that the call goes through Cloud Integration. This guide follows SAP. Correct the reference in its next version.", "Difference to an older document.")

d.h("11. Sources")
for a, b in C.SOURCES:
    d.bullet(b, a + ":")
d.save(OUT)
print(OUT)
