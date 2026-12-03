**Newport News Waterworks — Mueller Sentryx AMI / SAP S/4HANA Utilities**

# SAP AMI Enablement Guide — Integrating a Live AMI with an SAP That Has No AMI Features Enabled

Version 1.2 | 14 September 2026

*v1.1 — aligned to the SMDS design (business function `ISU_AMI_5`,
E2E Design v1.3) and to the shared enhancement numbering EN-01…EN-10
(detail catalogue: E2E §16.1; master-data share: SMDS Addendum §4c).*

*v1.2 — Phase-0 decision D-6 added: master-data activity handling per
the §4d decision tree (SMDS settled; stamp gated on Mueller).*

Audience: SAP Basis, IS-U Functional Team, Integration Architects, Project Management

*The starting point this guide is written for: **the AMI side is deployed and working** — 133,500 meters reading hourly, valves in the field, Sentryx operating — while **SAP has no AMI capability switched on**: no AMI business functions, no advanced metering system defined, no AMI enterprise services active. This guide is the ordered path from that state to the target architecture, ending with remote valve commands flowing from SAP dunning. It sequences the other documents in this folder; the flow-level detail lives in the Flows & Data Structures guide, the process detail in the E2E Design v1.1.*

---

## 1. Target Architecture

![NNWW target architecture — Sentryx AMI integrated with SAP S/4HANA Utilities](NNWW_Target_Architecture.png)

Reading the colors: **green** is deployed and working today (the entire
field network, the Mueller cloud, and IS-U core billing/dunning);
**amber** is what this enablement project switches on (the SAP AMI
services and configuration, and the BTP integration layer); **grey** is
optional or adjacent (the cockpit, analytics, portals).

The three claims at the foot of the diagram govern every later decision:
one command path through SAP; interval data stays in Sentryx; timeout
maps to UNKNOWN, never to an invented outcome.

## 2. What "No AMI Features Enabled" Means Concretely

An honest inventory of the gap, so nothing surprises the project later:

| # | Missing today in SAP | Enabled by |
|---|---|---|
| 1 | Business functions: `ISU_UTIL_1` set, `ISU_AMI_1`, `ISU_AMI_2`, **`ISU_AMI_5` (Simplified Master Data Synchronization)** | Phase 1, SFW5 |
| 2 | Advanced metering system (AMS) definition | Phase 1, IMG |
| 3 | AMI enterprise services (inactive inbound proxies, no outbound triggers) | Phase 1–2 |
| 4 | Devices not AMI-flagged; no PoD external IDs; register groups not aligned to Sentryx channels | Phase 2 |
| 5 | No disconnection-order AMI path (EC85/86 exist but route to field work only) | Phase 4 |
| 6 | No middleware between SAP and Sentryx | Phase 3, BTP |

What is **not** missing — and must not be rebuilt: device master data
(the meters exist in SAP as devices today), billing on register reads,
FI-CA dunning, move-in/move-out. The project *connects* these to the AMI;
it does not replace them.

## 3. Phase 0 — Decisions Before Any Configuration (2–3 weeks)

| # | Decision | Recommendation | Why |
|---|---|---|---|
| D-1 | Interval-data storage (SAP options 1/2/3) | **Option 3** — intervals stay in Sentryx; SAP receives register reads only | Water bills on register reads; 1.17 B rows/yr do not belong in S/4 |
| D-2 | AMS identity | One AMS, e.g. `SENTRYX` | One head-end platform; the AMS ID travels in every message |
| D-3 | Identifier crosswalk ownership | Build in BTP Data Store from a joint extract | The join key is the **meter serial**; SAP device number and Sentryx meter/endpoint IDs pivot on it (RDM ≠ Mi.Net node — keep meter and endpoint identities separate) |
| D-4 | Mueller API contract | Formal request to Mueller now | Longest lead time of the project; the canonical model isolates everything else from its arrival date |
| D-5 | Read identification variant | Order-less by device/PoD for daily reads; order-driven for bill-cycle | Matches the standard bulk-upload service's identification rules |
| D-6 | Master-data activity handling | **SMDS transport: settled.** Activity stamp (EN-01): build the skeleton; final scope decided by Mueller's answer to "is the Installation API upsert-capable?" — upsert-capable → stamp unnecessary; endpoint-per-activity → stamp + BTP verification (decision tree: SMDS Addendum §4d) | Keeps Mueller's contract off the critical path; BTP verifies the activity in every branch |

## 4. Phase 1 — SAP Foundation (3–4 weeks, parallel with Phase 3 start)

1. **SFW5**: activate business function set `ISU_UTIL_1`; switch on
   `ISU_AMI_1` (meter reading document services), `ISU_AMI_2` (meter
   reading result services) and **`ISU_AMI_5` with switch
   `ISU_AMI_5_SMDS`** (Simplified Master Data Synchronization — the
   selected master-data design, SMDS Addendum). Irreversible switches —
   do it in sandbox first, regression-test billing, then DEV→QA→PRD by
   transport discipline. Then the SMDS IMG switch (*AMI → Basic
   Settings → Define Simplified Master Data Synchronization*),
   authorization `E_AMI_SMDS`, and schedule `REAMI_SIMPLEMDSYNC`.
2. **IMG — Advanced Metering**: define AMS `SENTRYX`; assign to the
   water division; maintain the AMI basic settings (communication
   profile, default processing variants).
3. **Enterprise service activation**: SOAMANAGER/SPROXY — activate the
   inbound proxies the flows need (`ISU_MRDRESULTCRTBLKRQ`,
   `ISU_CONNSTSREQSMCRTCO`, `ISU_DEVICESMREGEDNO`, register/device
   confirmations) and configure logical ports for the outbound services
   toward BTP. Endpoint = the BTP Integration Suite, secured per §6 of
   the E2E Design.
4. **FEH (EN-02)**: implement `ISU_SE_FEH_EXCEPTION` for the
   high-volume inbound flows (reads: MRDOC002; device notifications and
   replication confirmations: UDEV002/004/008) — post-processing beats
   message rejection at 133,500 reads/day.
   **Enhancements overall:** the project's complete S/4 enhancement
   footprint is **EN-01…EN-10** (2 mandatory, 8 recommended/optional,
   12–20 days, zero standard-code modifications) — detail catalogue in
   E2E Design v1.3 §16.1. Phase 1 builds EN-01 (SMDS activity stamping)
   and EN-02; the read/valve/event enhancements (EN-05…EN-10) land with
   their waves.
5. **Authorizations**: `E_MR_DOC*` roles for the read flows; device
   install/removal authorization for the sync flows.

**Exit:** a test device round-trips a create request and confirmation
against a BTP stub; one read uploads through the bulk service in dev.

## 5. Phase 2 — Master-Data Readiness (4–6 weeks, the real work)

The meters already exist on **both** sides — SAP devices and Sentryx
meters — but have never been formally introduced. This phase is data
work, not configuration:

1. **AMI-enable the device categories**: flag the RDM device category
   as AMS-capable; align **register groups** to the Sentryx channel
   model (GAL unit, dial count = `DecimalValuePrecision`).
2. **PoD external IDs**: generate and load PoD external IDs for all
   service points; these must reach Sentryx via the PoD-assigned
   notification before order-less read identification can work.
3. **Build the identifier crosswalk**: joint extract — SAP
   (device number, serial, installation, PoD) × Sentryx (meter ID,
   serial, endpoint ID, service point). Join on serial; every non-match
   is a **finding to fix now**, not at cutover. Expect real mismatches;
   budget for them.
4. **Initial load**: `UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out`
   in rollout waves (5–10k devices per wave), confirmations reconciled
   per wave. This formally introduces the 133,500 existing devices to
   the integration — nothing is physically installed; SAP and Sentryx
   are agreeing on what already exists.

## 6. Phase 3 — BTP Integration Layer (4–6 weeks, parallel)

Per E2E Design §6 and the Flows guide: subaccount, Integration Suite,
API Management (Sentryx credentials), Event Mesh topics, Data Store.
Build order for the iFlows follows the enablement sequence — F1/F2/F3
(device sync) first, F4 (reads) second, F5 (on-demand) third, F6
(valve commands) **last**. Stub Sentryx until the Mueller contract
(D-4) arrives; the canonical model means only the adapter mappings wait.

## 7. Phase 4 — Flow Cutover, In This Order (6–10 weeks)

| Wave | Flows | Proof before the next wave |
|---|---|---|
| 1 | F1–F3 device sync + initial load | Crosswalk complete; daily reconciliation (AMI-15) shows drift ≈ 0 |
| 2 | **F4 daily reads in parallel run** | 30 days: SAP register reads via the standard service match the legacy billing-read path; billing results identical |
| 3 | F4 bill-cycle + F8 events | Bill-cycle orders round-trip; storm-mode filter proven |
| 4 | F5 on-demand read | CSR-triggered read lands on the open order |
| 5 | **F6 valve close/open** | First manual (EC85/86) commands on pilot meters; then dunning-created orders via `EAMIDISCSEND01`, capped low; command-capable readiness verified before any mass release |
| 6 | Retire the legacy read path | Only after two clean billing cycles on wave 2/3 |

Valve commands come **last** deliberately: they are the only flow that
changes the physical world, and every guard they depend on (correlation,
status query, UNKNOWN discipline, moratorium calendar if the cockpit is
adopted) is proven by the earlier waves.

## 8. Effort and Duration (planning frame)

| Workstream | Effort |
|---|---|
| SAP enablement + config (Phases 1–2 config side) | 25–35 d |
| Master-data readiness + crosswalk + initial load | 30–45 d (dominated by data quality) |
| BTP layer + iFlows + canonical mappings | 40–55 d |
| Test + parallel run + cutover support | 25–35 d |
| **Total** | **120–170 developer/consultant-days over ~6–8 months elapsed** (parallel-run calendar dominates elapsed time) |

Add the AMI Message Cockpit per its adoption guide (+6–11 d) at wave 2+
— its monitor is most valuable *during* the cutover waves.

## 9. Risks Specific to This Starting Point

1. **The crosswalk is the project.** Two systems that never spoke hold
   133,500 devices each; serial-number mismatches, dead meters still in
   SAP, and endpoint swaps not reflected commercially will all surface.
   Treat crosswalk findings as the main Phase 2 deliverable.
2. **Business-function activation is one-way.** `ISU_AMI_*` cannot be
   switched off; sandbox first, and regression-test billing before the
   transport moves.
3. **Mueller contract lead time** (D-4). Everything Sentryx-facing is
   stubbed until it arrives; escalate early, in writing.
4. **Parallel-run discipline.** The temptation is to cut reads over
   fast; two clean billing cycles is the standard the utility's
   auditors will thank you for.
5. **Valve-command governance.** Before wave 5, the shutoff restriction
   calendar, the second-approver rule and the retry discipline must be
   agreed with compliance — a technical go-live without that governance
   is how a valve closes on the wrong day.

## 10. Companion Documents

| Document (this folder) | Provides |
|---|---|
| E2E Integration Design v1.1 | Processes P1–P11, interfaces AMI-01…18, ops design |
| Flows & Data Structures v1.0 | Per-flow SAP services, message trees, mappings, citations |
| Cockpit Adoption Guide v1.0 | The operations layer, wave 2+ |
| Data Model v1.0 | Identifier and entity model |
| `NNWW_Target_Architecture.svg` | This guide's diagram — editable, Visio-importable |

---

*End of document.*
