**Newport News Waterworks — Mueller Sentryx AMI / SAP S/4HANA Utilities**

# AMI Message Cockpit — Sentryx Landscape Adoption Guide

Version 1.0 | 13 September 2026

Audience: NNWW IT, Solution Architecture, SAP Basis/BTP Team, AMI Operations

*Companion to the **Sentryx–SAP End-to-End Integration Design v1.1** — this guide does not restate that design. v1.1 defines the integration (processes P1–P11, interfaces AMI-01…18, the canonical model, Event Mesh topics, error handling). This guide answers one question: **how the AMI Message Cockpit runs on top of that integration** — what is reused unchanged, what is configured, and the small development delta. Interface and process IDs below are v1.1's.*

---

## 1. Why the Cockpit Fits This Landscape

The cockpit was built for exactly the operational gap v1.1 leaves open by
design: v1.1 moves the messages; nobody yet *watches* them. 133,500 meters
producing 3.2 M reads/day, ~250 valve commands/day peaking at 1,000 on
cycle days, storm-mode event bursts — the day-2 questions ("which commands
are late?", "what failed and is a retry worth it?", "how many shutoffs may
go out today?") are the cockpit's whole purpose.

Three properties of v1.1 make adoption unusually clean:

1. **Correlation id = the SAP document number**, held in the BTP Data
   Store with the Sentryx command id. The cockpit's message registry keys
   on the same id — no new correlation scheme.
2. **Timeout maps to UNKNOWN, never to success or failure** (v1.1 §10).
   The cockpit enforces the same rule end-to-end (unknown is displayed as
   unknown, never fabricated) — the two designs agree on the hardest
   discipline without modification.
3. **Standard SAP AMI disconnection objects** (order statuses 26/27,
   `EAMIDISC*` mass activities, dunning-created orders). The cockpit's
   S/4 gateway views read those standard objects — they apply to NNWW
   without change.

## 2. Where the Cockpit Sits

```
                        SAP BTP
  ┌────────────────────────────────────────────────────────┐
  │  Integration Suite (v1.1): iFlows AMI-01..18,          │
  │  API Mgmt, Data Store, dead-letter, replay             │
  │        │ publishes (already designed in v1.1)          │
  │        ▼                                               │
  │  Event Mesh topics nnww/ami/*  ──────────┐             │
  │                                          ▼             │
  │  AMI Message Cockpit (CAP + Fiori)  ◄── subscribes     │
  │    monitor · documents · valve-command volume ·        │
  │    moratorium · reconciliation · dispatch advisor      │
  │        │ reads (OData, principal propagation)          │
  └────────┼───────────────────────────────────────────────┘
           ▼
  S/4HANA Utilities gateway (reads) + standard AMI objects
```

Two boundary rules, unchanged from the cockpit's founding constraint:

- **The cockpit never calls Sentryx.** Every command it triggers goes
  through S/4's standard AMI services into the v1.1 iFlows (AMI-08/10),
  exactly as a dunning-created command would. One command path, one
  correlation discipline, one audit.
- **Nothing in v1.1 is modified.** The cockpit subscribes to topics v1.1
  already publishes and reads stores v1.1 already fills. The one addition
  is §5.1's registration enrichment — additive, not a change.

## 3. Process-Area Mapping — Cockpit Concept → NNWW Reality

| Cockpit area | NNWW equivalent | v1.1 reference | Fit |
|---|---|---|---|
| Live message monitor | All AMI-01…16 traffic, keyed by SAP document / correlation id | §8, §10 | **Reuse** — registry + Event Mesh subscription |
| Disconnection | **Remote valve close** (non-payment shutoff) | P4, AMI-08/09 | **Reuse** — same standard objects, same user-status ladder 00–29 |
| Reconnection + safety gate | **Remote valve open** after payment/clearance | P5, AMI-08/09 | **Reuse** — the safety acceptance is *more* pertinent for water: reopening a valve on a vacant premise floods it; the server-enforced acceptance + agreed date/time carries over verbatim |
| Dunning volume control | Shutoff cycle-day management: ~250/day baseline, **1,000 peak on cycle days** | P4 | **Reuse** — day limit / batch derivation / oldest-first priority; source the limits from NNWW's chosen configuration (TVARVC pattern or equivalent) |
| Moratorium | Shutoff restriction calendar (freeze events, declared emergencies, jurisdictional restrictions) | P4 gate | **Reuse** — date + area declaration, day types, same-day paging; NNWW's compliance team owns the calendar |
| Retrigger with reset | Command recovery for FAILED / UNKNOWN valve commands | §10 retry rules | **Reuse with alignment** — see §4.3: v1.1's "no automatic technical retry, status query first" is exactly the cockpit's reset-then-retrigger discipline |
| Three-way reconciliation | **Two-way**: SAP vs Sentryx (Sentryx is MDMS *and* head end in one) | P10, AMI-15 | **Configure** — the third leg is disabled; MISSING vs NOT-CHECKED logic unchanged and still the point |
| Field dispatch advisor | **Clevest fallback** (P9): retry remotely vs create field order | P9, AMI-18 | **Reuse** — the advisor's truck-roll action maps to the existing SAP↔Clevest order flow; failure-code policy re-seeded with Sentryx codes |
| Provisioning (client variant) | **P1 endpoint commissioning**: device create → Installation API → endpoint registered → first read | P1, AMI-01/02/03 | **Reuse** — the lifecycle (seed → sent → registered → verified) maps 1:1; "command-capable" gate = valve-capable + endpoint registered + communicating |
| Test harness | Sentryx-shaped mocks (ServiceCommandResult, MeterReadResult) | §9 canonical model | **Configure** — mock shapes follow the canonical model, so the harness exercises the same contracts the iFlows map |
| Weather hold | Optional: freeze-event hold on shutoffs | — | **Optional** — same mechanism, different feed; decide in blueprint |

Out of cockpit scope, deliberately: pressure, DMA and water-loss analytics
(AMI-17 → Datasphere — operations/analytics domain), SEW portal flows, and
the leak-alert business process (AMI-12 — though monitor visibility of
those events is a cheap later add).

## 4. Configuration Delta (no code)

### 4.1 Target system and service catalog

- `TargetSystems`: one row — `SENTRYX` (replaces the MDMS/HES pair; one
  platform is both).
- `ServiceCatalog`: one row per commanded/observed service, mapped to the
  v1.1 interfaces — device create/change (AMI-01), installation sync
  (AMI-02), on-demand read (AMI-07), **valve close / valve open**
  (AMI-08, CategoryCode 1/2 on the standard connection-status service),
  command cancel (AMI-10), corrected reads (AMI-11). Direction, process
  area and SLA per row.

### 4.2 Status mapping — ServiceCommandResult.state → cockpit status

| Sentryx/canonical state | Cockpit status | Severity | Note |
|---|---|---|---|
| QUEUED / SENT | SENT | INFO | |
| ACK | SENT | INFO | device acknowledged, not complete |
| COMPLETED | SUCCESS | INFO | + `actualValveState` recorded |
| FAILED | FAILED | ERROR | `failureCode` carried verbatim |
| TIMEOUT / UNKNOWN | **stays INFLIGHT, SLA clock running** | WARN at breach | never mapped to success *or* failure — matches v1.1 §10 |

### 4.3 SLA thresholds and the retry discipline

Take the ladder directly from v1.1 §10: acceptance 30 s, device completion
30 min (valves) / 15 min (reads), business 24 h before field work. Cockpit
SLA rows: valve commands 30 min, on-demand reads 15 min, master data 60
min. The retrigger guard is configured to v1.1's rule: on FAILED with a
retryable code, **one** business retry after 15 min; on UNKNOWN, a status
query (AMI-14) before any retrigger — the cockpit's reset-then-retrigger
flow performs the query and abandons if the command in fact completed.
This is the same "already executed → abandon" branch the cockpit ships
with; only the query transport differs.

### 4.4 BRFplus / policy rows

Re-seed the failure-code policy with Sentryx codes once Mueller's
documentation provides them (v1.1 marks these MUELLER). Two rows are
predictable now: a **stuck/obstructed valve** class (retry futile — a
person with a key goes) and a **comms-dead endpoint** class (retry after
the network heals, advisor watches `lastCommTs`). Approval thresholds:
align the mass-action threshold to the 1,000-command cycle-day peak.

## 5. Development Delta (small, additive)

| # | Item | Effort |
|---|---|---|
| 5.1 | **Registration enrichment in the v1.1 iFlows**: AMI-08's iFlow additionally POSTs the outbound command to the cockpit inbound `register` API; AMI-09's posts the result to `notify`. This is the cockpit's standard middleware pattern (one extra HTTP call in the same chain — at-least-once, idempotent on correlation id, a cockpit outage never fails the business flow: fire-and-log) | 2–3 d |
| 5.2 | Same enrichment on AMI-01/02/03 (provisioning visibility) and AMI-07 (on-demand reads) | 1–2 d |
| 5.3 | Two-leg reconciliation source: point the cockpit's compare at the v1.1 daily reconciliation extracts (AMI-15) instead of separate MDMS/HES pulls; disable the third leg | 1–2 d |
| 5.4 | Harness mock set for the canonical shapes (ServiceCommandResult, MeterReadResult incl. quality codes) | 1–2 d |
| 5.5 | S/4 gateway: the standard read views apply as-is (standard AMI objects per v1.1 §5.2); verify the dunning-limit source NNWW chooses and wire the two config views to it | 1–2 d |

**Total delta: roughly 6–11 developer-days** on top of the cockpit's own
deployment (BTP subaccount, XSUAA, HANA — per the cockpit's configuration
guide), because the heavy lifting — every Sentryx-facing map, retry,
dead-letter and store — is v1.1's and already planned.

## 6. What the Cockpit Must NOT Do Here

Stated once, because each is tempting:

1. Never call Sentryx APIs directly — even reads. One integration surface
   (v1.1's), one place Mueller's rate limits and auth are honoured.
2. Never re-map Sentryx schemas — the canonical model in Integration
   Advisor is the single mapping; the cockpit consumes canonical shapes.
3. Never auto-retry a valve command on technical failure — v1.1 §10
   forbids it; the cockpit's guard is configured to match (§4.3).
4. Never mirror interval data — 1.17 B reads/year stay in Sentryx; the
   cockpit registers message *outcomes*, not payload history.

## 7. Rollout Order

| Wave | Content | Value proven |
|---|---|---|
| 1 | Monitor + registration enrichment (5.1/5.2), read-only | Every command and read visible with SLA — before any cockpit-initiated action |
| 2 | Valve-command recovery: retrigger with the §4.3 discipline, dispatch advisor wired to Clevest fallback | FAILED/UNKNOWN handling stops being SE38-and-spreadsheet |
| 3 | Shutoff volume control + moratorium calendar | Cycle-day peaks shaped; compliance calendar binds the release |
| 4 | Provisioning worklist (P1 visibility), two-leg reconciliation | Rollout-wave commissioning tracked; SAP↔Sentryx drift surfaced daily |

Wave 1 is deliberately read-only: it builds trust in the numbers before
the cockpit is allowed to act on them — the same sequencing that de-risked
the electric deployment.

---

*End of document.*
