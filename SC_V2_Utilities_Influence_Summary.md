# SAP Service Cloud V2 for Utilities – Continuous Influence requests

**Source:** https://cis.influence.sap.com, session *SAP Sales and Service Cloud Version 2 & SAP Enterprise Service Management*, category **Service - Utilities** (direct link: https://cis.influence.sap.com/ideas?sort=recent&category=7685779651199156913).
**Extracted:** 17 Nov 2026. **Requests found:** 150 (88 raised in 2026, 53 in 2025, 9 in 2024).
**Full detail:** `SAP_Service_Cloud_V2_Utilities_Influence_Requests.xlsx` (sheets: Summary, Open gaps, Delivered-NotPlanned, All requests).

## 1. Answer in one paragraph

Yes. Utility customers are actively filing improvement requests for the **SAP Service Cloud V2 Utilities add-on** (the Utilities content of SAP Sales and Service Cloud V2 integrated with SAP S/4HANA Utilities / IS-U via SAP Integration Suite). 150 requests sit in the dedicated "Service - Utilities" category, and new ones are still arriving (latest on 16 Nov 2026). The dominant message is **feature parity with the S/4HANA Utilities back end**: agents can see utility data in V2 but still have to jump to S/4HANA (or a mashup) for many transactions, and customers cannot adapt or extend the delivered Utilities screens as much as they need.

## 2. Status snapshot

| Status | Count |
|---|---|
| Acknowledged (open, waiting for votes/review) | 76 |
| Under review (reached voting threshold) | 9 |
| Accepted (in development planning) | 4 |
| Planned long-term | 1 |
| Submitted / Clarification required | 3 |
| Delivered | 16 |
| Already available | 16 |
| Not planned | 25 |

93 requests are still open, 57 are closed.

## 3. Which SAP offering the requests target

Every request in this category is against **SAP Service Cloud V2 (Sales and Service Cloud Version 2) with the Utilities add-on**, used as the agent front office on top of **SAP S/4HANA Utilities (IS-U / FI-CA)**. Several requests name the exact integration artefacts involved:

- S/4HANA services `ISU_C4C_V2_*` (move, bank, invoice PDF, rate category, installation) consumed by V2 screens.
- SAP Integration Suite package *SAP Service Cloud V2 for Utilities Contract Account Integration with SAP S/4HANA* (iFlows, replication of BP / Contract Account / Premise).
- Core V2 capabilities the Utilities objects depend on: Agent Desktop, Customer Hub, timeline, UI adaptation, dynamic properties, code list restriction, validation and determination rules, stories (analytics), APIs.

A handful of requests in the category are not utilities-specific (e.g. Customer Returns replication, side-panel toggles, phone-format validation). They are flagged "Utilities-specific = No" in the workbook.

## 4. The gaps, by theme

Counts below are requests per theme; votes are summed across the theme.

### 4.1 Move-in / Move-out / Transfer guided flows (36 requests, 165 votes)
The biggest cluster. What customers want:
- **Extensibility of the guided flow:** add custom steps with parameter binding (CIS3766-I-2792), custom fields at installation level (3279), step/page identifier so S/4 logic knows which page is calling (2190), change/cancel process identifier in `ISU_C4C_V2_MOVE_GET` (2870), control over the Submit button when validations fail (2236).
- **UI adaptation of standard screens:** hide one of the two Save buttons (3318), hide/split the four mailing-address radio options (2987, 2465, 3114 delivered), show validation errors expanded (3319), change defaults for Joint Invoicing (2045), hide Submit vs Submit via MDT (236 already available), visibility rules on moves screens (1464 under review).
- **S/4 parity in process logic:** forced move-out should behave like EC50E (2530, 461 not planned), insert contract like EC60 (2566), future-dated move-out for a future-dated move-in (2488), reject move-out on disconnected installation (2332), meter registers not refreshed after rate category change (2276), service order created in parallel to move-in as in V1 (2924), workday-calendar override by business role (2660), configurable backdated move-in cancellation (1248 not planned).
- **Address handling in moves:** select among existing BP addresses as mailing address (2661), phone/email captured during move-in not saved at premise address (2258), mailing address change for future move-in (1728 not planned), DQM address validation in moves (1742 delivered).
- **Transfer specifics:** show the current rate of the move-out premise in the transfer flow (1866 under review).

### 4.2 Contract Account financials / FI-CA (28 requests, 139 votes)
- **Missing FI-CA actions in V2:** create correspondence letters at contract account level (2551, 13 votes, SAP asked for clarification), print bill (2461), make or reverse write-offs (1603, 1886 both not planned), set locks at open-item level (2107), change payment method/terms (1514), edit contract account name (2001).
- **Usability of financial views:** payments broken out by sub-transaction (1533 under review), default sort by net due date and default "Posted: All" (1769, 1687), export to Excel for payments and open items (2780, 1864 both not planned for lack of votes), print date column in invoice list (2999), invoice filters (711 delivered).
- **Locks:** optional/hidden start and end dates, default lock type, hide unused lock actions (2659 delivered, 2322, 3356, 1882 not planned with pointer to S/4 exits).
- **Bank data:** maintain at business partner level rather than per contract account (2487, 11 votes; 105 not planned, 18 votes).
- **Navigation from contract account:** to consumption point for inactive contracts (3035), contract number on contract account (1951), inactive contracts visible (1757, 1595 delivered via premise/contract history).

### 4.3 Payment arrangements: installment plans and budget billing (13 requests, 75 votes)
- **Budget billing:** BBP procedure 2 (partial bill) not supported in V2 (2611, 12 votes; 1544 and 1833 earlier variants not planned), recalculate budget billing like EA61EX (3270, 18 votes), view/change budget billing cycle (1559 not planned), level-payment-plan documents merged unintuitively in Financial Documents (2193).
- **Installment plans:** plans shared across several contracts of one contract account (3415, submitted Nov 2026), more open-item detail when creating a plan (2851), recalculate during creation (1343 delivered), hide action buttons in detail view (1840 delivered), print trigger on create/change/deactivate of payment arrangements (1634 accepted).

### 4.4 Technical master data: premise, device, meter, connection object (20 requests, 114 votes)
- **360° view of connection objects / equipment** including functional locations, device locations and their characteristics (2638, 26 votes acknowledged; 471 and 1428 not planned; 460 ISU equipment).
- **Meter reading maintenance:** restrict meter reading reasons for CSRs (3309), change default reason/type (2375), remove a meter reading note (2560 delivered), actual meter reading date (2597 delivered), duplicate meter rows from time slices in quick view (2844), code plus description display (741 not planned, 16 votes, waits on platform).
- **Premise environment / history:** prior customers, contract accounts, service orders per premise as in ECNC (2273), premise type IDs longer than 4 digits (1437 delivered), device number column in premise list (450 not planned), device location notes creation (2108).
- **Lighting:** standard installation fact for outdoor lighting (1090 under review).

### 4.5 Interactions, timeline and Agent Desktop (12 requests, 96 votes)
- Retrieve S/4 business contacts (BCONT) into V2 as in C4C V1 (1952, 20 votes, under review) and replicate interaction logs back to S/4 (2189, 1394).
- Timeline on contract account and premise, not only cases (1534 under review), more move events in the Customer Hub timeline (911 accepted), filter interactions by contract account/premise (1121 under review), catalog visible without expanding (1832).
- Agent Desktop: email linked only to the confirmed BP (1792), 3-year retention of phone calls (2397), alerts on utilities objects (730 already available).

### 4.6 Search and navigation (9 requests, 67 votes)
- Fuzzy / semantic premise address search (2469 under review), device or meter serial number search (2388; 1124 already available via extensibility), PoD/EAN search (564 delivered), premise search results sorted by address and active customer first (2966, 498), external-ID deep links for BP/CA/premise (1924, 13 votes), favourites for utilities objects (1102).

### 4.7 Key-user extensibility and adaptation (8 requests, 43 votes)
- Code list restriction for utilities objects (488, 12 votes under review) and for Division/Distribution Channel/Sales Org (2668), field query properties (searchable) for premise and contract account services (1815, 1861, 2275), validations on child collections such as identification numbers (2721), extension fields as mashup parameters (2033 already available).

### 4.8 Enhancement spots in ISU_C4C_V2 function modules (4 requests, 17 votes)
A recurring North-American pattern (one utility filed most of these): customers want standard pre/post enhancement points in the S/4 services called by V2 so they can keep a clean core. Delivered: invoice PDF (2790) and post-processing/BCONT creation (2707). Open: bank create/change/delete/assign (3249), legacy invoice merge (1276).

### 4.9 Business partner and address master data (6 requests, 97 votes)
- **Address-independent communication data** in V2 (169) is the single most-voted request in the category with 43 votes and is **Not planned** (SAP points to extension fields and a BAdI-based mapping). Related: address time slices and usages (144 not planned, 16 votes), multiple phone numbers and email addresses per customer for recognition and preferences (1081, 1123).

### 4.10 Integration, replication, reporting, APIs (5 requests, 22 votes)
- Replication reconciliation between S/4 and V2 for 1.5–2 million BP/CA/premise records (2208), contract account and premise data sources in stories plus related entities on cases and phone calls (1387 accepted), externalised scheduler for the iFlow deployment configurator (3071 accepted), multiple business partners per contract account through the iFlow (1453 not planned), certificate-based authentication for APIs (1910).

### 4.11 Service orders, cases, authorizations (7 requests, 35 votes)
- Create/change/display utility service orders natively (393, 17 votes, planned long-term; 222 reconnect order delivered Q2/2026), create disconnection documents (1906 not planned), PM/CS order from a case (379 not planned, SAP points to commercial service order integration), more than 30 linked utilities entities per case (2738).
- Company code / authorization group restrictions as in S/4 (2541), territory-based access on cases and service orders (3026).

## 5. Most-voted requests (top 15)

| Votes | ID | Title | Status |
|---|---|---|---|
| 43 | CIS3766-I-169 | Address-independent communication data in V2 | Not planned |
| 26 | CIS3766-I-2638 | 360° view on connection objects | Acknowledged |
| 26 | CIS3766-I-148 | Case flow with utilities input fields (CA & premise) | Already available |
| 22 | CIS3766-I-3269 | Show meter reading results directly during move-out | Acknowledged |
| 20 | CIS3766-I-1952 | Retrieve business contacts (BCONT) for a customer | Under review |
| 18 | CIS3766-I-3270 | Integrate EA61EX budget billing recalculation | Acknowledged |
| 18 | CIS3766-I-34 | Link premise and CA to interaction log | Already available |
| 18 | CIS3766-I-105 | Bank details on customer / individual customer | Not planned |
| 17 | CIS3766-I-393 | Create/change/display utility service orders | Planned long-term |
| 16 | CIS3766-I-741 | Display code and description together | Not planned |
| 16 | CIS3766-I-144 | Address time slices and address usage | Not planned |
| 14 | CIS3766-I-564 | Search by EAN / PoD | Delivered |
| 13 | CIS3766-I-2551 | Create customer letters at contract account level | Clarification required |
| 13 | CIS3766-I-1924 | External-ID deep links for BP, premise, CA | Acknowledged |
| 13 | CIS3766-I-498 | Active customer first in premise search (Agent Desktop) | Acknowledged |

## 6. What SAP has delivered or confirmed (2025–2026)

Delivered: PoD/EAN search, invoice filters, actual meter reading date, meter reading note removal, premise type IDs > 4 digits, installation status text, installment plan recalculation, hide installment plan action buttons, DQM in move processes, hide mailing address options in moves, auto-populate move-out address, inactive contracts via premise/contract history, enhancement spots for invoice PDF and post-processing, reconnect-non-pay service order, extension fields as mashup parameters, utilities fields in case input flow, alerts on utilities objects.
Accepted / planned: print process for payment arrangements (1634), CA and premise data sources in stories (1387), more move events in timeline (911), externalised iFlow scheduler (3071), utility service orders long-term (393).

## 7. Where SAP said no and why

Decision reasons given on the 25 "Not planned" items are mostly **Lack of votes** (exports, BBP procedure 2 variants, budget billing cycle, disconnection documents, 360° view), **Other / workaround exists** (dunning lock defaults via S/4 exits, write-offs created by collections process, code+description waits on platform team, device number column because premise-to-device is 1:n), **Prioritization** (address time slices, bank details on customer, address-independent communication data) and **Product strategy** (PM/CS orders from cases: V2 will integrate the S/4 service management order, not PM orders).

## 8. Observations

- Customers filing most requests: Geke Martens (24), Ravi Sah (24), Denise Arebalo (16), Kristel Robyn (9), Azhar Ifthikhar (8). Several describe large deployments (6 million meters, 1.5–2 million BP/CA/premise records, a 100-object housing association).
- Many closed requests resurface in new form once votes are available again (budget billing procedure 2 was filed three times; bank data at BP level twice; 360° connection object view twice).
- The clean-core angle is explicit: customers ask for enhancement spots and adaptation options precisely so they can avoid mashups and custom S/4 code.
