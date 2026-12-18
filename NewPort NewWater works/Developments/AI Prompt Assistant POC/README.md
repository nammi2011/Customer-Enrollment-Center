# AI Prompt Assistant – POC

Type a request in plain English. SAP Generative AI Hub turns it into a **search** or a **draft record**
(individual customer, account or contact) for SAP Service Cloud V2. The agent checks the draft,
the app looks for duplicates, and nothing is created until the agent confirms.

Test tenants and fictitious data only. The app listens on this computer only (127.0.0.1, port 8091).

## Start

| File | What it does |
|---|---|
| `start-sim.cmd` | Simulated, fictitious data. Asks for the AI Core key file (Enter = offline rules, no AI). |
| `start-live.cmd` | A real SCv2 **test** tenant. Asks for tenant address, user and password (hidden), then the AI Core key file. |

Nothing you type at start is saved. It lives only in that window's memory.
Then open http://localhost:8091/. Needs Node.js 20 or later. No packages to install.

## Example requests

- `open high bill cases for Smith on Main Street` → search, case type ZHBL, status open
- `find customer with phone 757-555-0101` → search by phone in any format
- `brown water cases in Newport News` → search, case type ZWQL
- `new residential customer Jane Sample, 45 Oak Ave Newport News 23607, 757-555-0199` → draft individual customer
- `create account Riverside Bakery, 12 Mercury Blvd Hampton 23666` → draft account
- `add contact Tom Baker at Oak Ave Laundromat` → draft contact, linked to that account

## How it works

1. **Interpret** (`lib/aihub.js`): SAP AI Core orchestration service, API v2:
   - OAuth token from the service key
   - finds the RUNNING `orchestration` deployment in the resource group
   - `POST {deploymentUrl}/v2/completion` with a fixed system prompt and JSON output
   - **Data masking**: SAP Data Privacy Integration, pseudonymization of person, e-mail, phone and address. The model never sees the real values; they are restored in the answer.
   - If AI Hub is not set up or fails, `lib/rules.js` (offline rules) reads the request, and the page shows a warning.
2. **Check** (`lib/plan.js`): every AI answer is validated:
   - only known entities, fields and case-type codes are kept, and markup is removed
   - creating a case is refused
   - missing required fields are listed
   - `lib/merge.js` splits masked names and addresses and fills gaps from the rules
3. **Act**:
   - `lib/sim.js`: fictitious data
   - `lib/live.js`: the SCv2 REST API `/sap/c4c/api/v1/`
   - Create always needs the confirmation flag and a duplicate check.

## What is verified and what is not

| Part | Status |
|---|---|
| AI Hub orchestration v2 request and response, masking module | Verified against SAP's published OpenAPI spec (SAP/ai-sdk-js, orchestration v1.13.2, AI Core API). Not yet run against a real AI Core tenant. |
| SCv2 search (`$search` on individual customers, accounts; case-service) | Same calls as the SMS live POC, which ran against the test tenant. |
| SCv2 contact path `contact-person-service/contactPersons` | **Not verified.** The API exists (API Hub: Contact Person Service), but the path is assumed. |
| SCv2 create payloads | **Not verified.** The API Hub specs need a sign-in. Before the first create, the app reads one existing record and uses its field names. SAP's error text is shown unchanged so the mapping can be corrected. Check with `GET /sap/c4c/api/v1/<service>/$metadata` or the API Hub spec. |

## BTP prerequisites for AI Hub

- SAP AI Core service instance (plan *extended* for Generative AI Hub) and a **service key** (JSON). Keep the file outside this folder.
- A deployment of scenario **orchestration** in your resource group (SAP AI Launchpad > ML Operations > Deployments).
- A model your region offers (default `gpt-4o-mini`; give another name at start, e.g. `gpt-4.1-mini`).

## Tests

`npm test` runs 15 tests. The AI Hub and SCv2 calls run against a fake network.

## Safeguards

- Listens on 127.0.0.1 only and checks the Host header.
- POST requests need the `X-POC` header.
- Request body limit of 20 KB; a prompt can be at most 500 characters.
- No credentials in files or logs.
- Do not open port 8091 to the internet.
