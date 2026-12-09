# ZNN_DC_01 Duplicate Check (Individual Customer) – prototype and test record

Tenant: my1003358.de1.demo.crm.cloud.sap (demo) · Date: 8 Dec 2026 · User: John Smith-0019

## Configuration
| Step | Result | Screenshot |
|---|---|---|
| Generative AI › Duplicate Check › Individual Customer | Activate, Configure, Test Console disabled | 03 |
| Accept AI Acknowledgement (info icon next to Activate) | Accepted; controls stay disabled → Generative AI not activated on tenant (needs CEC-CRM-ML case + AI Units). Case Summary switch also disabled | 04, 07 |
| Fallback: All Settings › Duplicate Check › Check Configuration › Individual Customers › Activate | Active | 08 |
| Field weights (Minimum Match % / Weightage) | Name 70/3, Email 100/5, Normalized Phone 90/5, Normalized Mobile 90/5; address fields left at default 30/1; BP and Customer ID 100/1 | 09 |
| Save | "Settings saved." | 09 |

Behaviour: the check runs when the CSR clicks Save. If candidates are found, the quick-create switches to a full page with "Duplicate Check Results" (name, ID, confidence, address) and no record is created. After any field change, Save is disabled until "Check for Duplicates" is run again ("Since you changed the data there might be other duplicates…").

## Test data (fictitious)
Base record saved: Jonathan Testwater, 12 Main Street, Newport News 23601, US, jonathan.testwater@example.com, +1 757-555-0101 → ID 1001465 (check before save: "Duplicate data not found").

## Tests (not saved – Check for Duplicates only)
| Test | Entered | Top result | Confidence | Verdict |
|---|---|---|---|---|
| DC-01 | Jon Testwatr, same phone, postal 23601 | Jonathan Testwater 1001465 | 54 | Pass – typo name + phone caught |
| DC-02 | Maria Quintanilla, same phone and same address | Jonathan Testwater 1001465 | 66 | Finding – different first/last name scored higher than DC-01: the non-AI check cannot tell a different person sharing phone and address |
| DC-03 | Maria Quintanilla, same address, different phone | Jonathan Testwater 1001465 | 31 | Pass (ranked low) – address-only match listed but well below real duplicates |
| DC-04 | DC-03 + same e-mail | Jonathan Testwater 1001465 | 48 | Pass – e-mail match lifts score (+17) |
| DC-06 | Zelda Quartzfield, 880 Main Street, new phone and e-mail | Jonathan Testwater 1001465 | 17 | Pass – lowest score; same street and postal code only |
| Existing demo data | Ava Davis-0026 appears at confidence 1–5 on unrelated entries | — | — | Noise from low default address weights |

Confidence is unbounded (not a percentage) – Solution Guide 57 limitation.

## Findings for the design
1. Generative AI Duplicate Check needs Gen AI activation per tenant; accepting the acknowledgement is not enough.
2. Non-AI check works as the go-live fallback. Suggested CSR rule: review any result ≥ 40; treat 15–40 as "same address – confirm"; below 15 ignore.
3. Different people at one address with a shared household phone score as duplicates (DC-02) – exactly the case the Gen AI custom instructions (ZNN_DC_01) address. Keep the CSR decision step.
4. Raise address field Minimum Match (Street, House Number 80 %, Postal Code 100 %) to remove noise like Ava Davis-0026.

## Tenant state left
Non-AI Duplicate Check for Individual Customers: Active (other entities unchanged). Test customer 1001465 Jonathan Testwater exists. AI Acknowledgement accepted.
