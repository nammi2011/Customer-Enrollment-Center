**Newport News Waterworks — Mueller Sentryx AMI / SAP S/4HANA Utilities**

# Master Data Synchronization on the Simplified Framework (SMDS) — Design Addendum

Version 1.5 | 13 September 2026

*v1.1 — adds §4a: the complete activity-derivation logic (provision /
install / remove / replace / retire) for the BTP layer, with the Data
Store design, the classification algorithm, a CPI implementation
skeleton, edge cases, and the role of AI tooling.*

*v1.2 — adds §4b: S/4-side activity stamping via the outbound BAdI
(BusinessScope carrier, change-document derivation, precedence rules,
verification checklist) as the recommended complement to §4a.*

*v1.3 — adds §4c: the complete enhancement inventory (one mandatory BAdI
implementation + one Z-table; zero standard-code modifications).*

*v1.4 — §4c aligned to the shared EN-01…EN-10 numbering (E2E v1.3 §16.1,
client deck appendix): full-solution summary table + master-data detail
for EN-01/02/03, incl. the trigger-timestamp read-window refinement.*

*v1.5 — adds §4d: the decision tree — Decision 1 (SMDS transport)
settled and unconditional; Decision 2 (activity stamp, EN-01) designed,
final scope gated on the Mueller upsert-capability answer.*

Audience: Integration Architects, SAP IS-U/AMI Consultants, BTP Developers

*Design addendum to the E2E Integration Design v1.1 and the Flows & Data Structures guide v1.0. It replaces the classic per-event master-data synchronization (flows F1–F2, interfaces AMI-01/02) with SAP's **Simplified Master Data Synchronization (SMDS)** — one delta-triggered replication service instead of many single-object services. Verified against SAP Help (2025 FPS01), `Integration Scenarios.pdf` p.4–5, `SAP S4 HANA Utilities Business Functions.pdf` p.14–15, and `AMI Services.pdf` p.195–198.*

---

## 1. Why This Change Is Right

SAP's own words on the problem (Business Functions doc, p.14): *"To
synchronize device master data … a large number of enterprise services
are sent between the systems in numerous device and profile
transactions. This requires a significant administrative effort."* SMDS
exists precisely to remove that — and NNWW is the ideal candidate:

1. **The consolidated message carries everything Sentryx needs in one
   payload.** Per the service definition [AMI Services p.198], the
   replication bulk request sends: *device information, device
   allocations, measurement task assignments, installation point
   assignments, and external point-of-delivery assignments* — the full
   meter picture that flows F1+F2 previously assembled from five
   separate services.
2. **One mapping serves both initial load and delta.** The 133,500-meter
   initial load (EAMISYNC) and the ongoing delta (EAMISMDS) emit the
   **same service**, so the Sentryx-facing mapping in BTP is built once
   and proven during the crosswalk load — the riskiest data exercise in
   the project now rehearses the production interface.
3. **Delta is summarized, not chatty.** Trigger-table entries are
   summarized per AMS at device level: a meter touched five times
   between runs is sent **once, with its latest state** [Business
   Functions p.15]. That is upsert semantics — exactly matching the
   Mueller canonical `AMI_DEVICE_INSTALL` with `operation:
   UPSERT_DEVICE`.
4. **No new services, no custom framework.** SMDS drives *existing*
   standard enterprise services on a scheduled delta job. Everything in
   the Flows guide about transport, confirmation and FEH still applies.

## 2. The Mechanism (verified)

```
Device / installation / PoD change in S/4
        │  (automatic — no event wiring per transaction)
        ▼
TEAMI_SMDSTRIGG  ·  trigger table, summarized per AMS at device level
        │
        ▼  report REAMI_SIMPLEMDSYNC (transaction EAMISMDS),
        │  scheduled every few minutes
        ▼
UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out
  (device + allocations + measurement tasks + installation points
   + external PoD assignments, as bulk)          [IS-UT 605, A2A async]
        │
        ▼
SAP BTP iFlow: one mapping → Sentryx Installation API (upsert)
        │
        ▼
UtilitiesDeviceERPSmartMeterReplicationBulkConfirmation_In
  (proxy ISU_DEVICESMREPLBLKCO · FEH process UDEV002)
```

- **Initial load:** transaction **EAMISYNC** (AMI Device
  Synchronization, mass activity — interval selection, simulation run,
  BAdI `ISU_AMI_DEVICE_MDE`) emits the same replication service. EDM
  profile initial load would use EAMIPROFSYNC — **not needed at NNWW**
  (no EDM profiles; interval data stays in Sentryx).
- **Monitoring:** transaction **EAMIMON01** (AMI communication
  monitoring) on the S/4 side; the BTP layer's message tracking on the
  integration side.
- **Outbound mapping BAdI** where field-level adjustment is needed:
  `ISU_SE_DEVICESMREPLBLKRCO_ASYN` (spot `ISU_SPOT_SE_DEVICE`).

## 3. Interface Catalogue — Before and After

| | Classic (v1.1 as designed) | **SMDS (this addendum)** |
|---|---|---|
| Device create | `…SmartMeterCreateRequest_Out` + conf | — folded into replication |
| Device change | `…SmartMeterChangeRequest_Out` + conf | — folded |
| Register create/change | `…RegisterCreateRequest_Out` (+change) + confs | — folded (measurement tasks ride the replication) |
| Location | `…LocationNotification_Out` | — folded (installation point assignments) |
| PoD external ID | `…PoDAssignedNotification_Out` | — folded (external PoD assignments) |
| Device relationship | `…RelationshipNotification_Out` | — folded (device allocations) |
| **Replication** | (initial load only) | **`UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out` + `…Confirmation_In` — THE master-data interface, initial load and delta** |
| Device retire | `…CancellationBulkRequest_Out` + conf | **kept** (apply SAP Note 2470694 — see §6) |
| Endpoint registered (inbound) | `…RegisteredNotification_In` | **kept** — SMDS is outbound-only; Sentryx's registration confirmation still needs its own inbound path (flow F3) |

**Net effect: ~10 configured master-data interfaces become 4** (replication
out + confirmation in + cancellation pair), plus the unchanged inbound
registered-notification. BTP master-data iFlows: from five mappings to
**two** (outbound replication mapping, inbound confirmation/registered
handling).

**Untouched by this addendum:** reads (F4/F5), valve commands (F6),
status query (F7), events (F8) — SMDS is a master-data mechanism only.

## 4. BTP-Side Design Changes

1. **iFlow AMI-01/02 merge** into one flow: receive the replication bulk
   message, split per device, map each to the canonical
   `AMI_DEVICE_INSTALL` (`operation: UPSERT_DEVICE`), call the Sentryx
   Installation API, collate per-device outcomes into the bulk
   confirmation with the `Log` structure. Sentryx rejects carry the
   vendor reason verbatim in `Log/Item/Note`.
2. **Upsert discipline on the Sentryx adapter:** the replication message
   states current truth, not a delta of fields. The adapter must treat
   every arrival as authoritative upsert — never "create-only" (the same
   meter arrives again after every later change).
3. **Identity handling unchanged:** serial number remains the join key;
   the endpoint (Mi.Net node) id still never travels in the SAP message
   and is enriched Sentryx-side (RDM ≠ MIU, per the data-elements doc).
4. **Batch sizing:** EAMISYNC interval variants size the initial-load
   bulks; agree the per-message device count with Mueller once their
   rate limits are known (MUELLER-to-supply).

## 4a. Activity Derivation — the Complete BTP Implementation Logic

The replication message transfers **state, not events**: every arrival
says "this is the current complete truth about device X." Which business
activity happened (provision, install, remove, replace, retire) is
**derived by comparing that state to the last state known** — a
deterministic diff, implemented once in the BTP iFlow.

### 4a.1 Where the truth lives — the Data Store record

One Data Store entry per device, keyed on `SerialID` (the stable join
key; SAP device number and Sentryx meter id both map to it):

```json
{
  "serialId":        "93847562",
  "sapDeviceId":     "7000456789",
  "sentryxMeterId":  "MTR-93847562",       // filled after provision
  "servicePointRef": "SP-847263",          // current installation point
  "installedFrom":   "2026-06-01",
  "installedTo":     null,                 // null = currently installed
  "podExternalId":   "NNWW-SP-00012345",
  "stateHash":       "sha256-of-normalized-payload",
  "lastAction":      "INSTALL",
  "lastMessageUuid": "…", "lastProcessedAt": "…"
}
```

`stateHash` is computed over the **normalized** device state (sorted
fields, dates ISO-formatted, empty-vs-null unified) — it makes "nothing
relevant changed" a one-comparison decision and gives idempotency for
redelivered bulks.

### 4a.2 The classification algorithm (evaluate top-down, first match wins)

For each `UtilitiesDevice` item in the bulk, extract:
`serial`, `installAssignment` (the installation-point assignment row
valid **today or in the future**: `InstallationPointID`, `StartDate`,
`EndDate`), `podAssignment`, and the normalized `stateHash`. Then:

```
0  DUPLICATE   messageUuid already processed  ................. skip (idempotent)
1  RETIRE      device EndDate in the past, or arrival via the
               separate CancellationBulkRequest interface ..... Sentryx: decommission
2  PROVISION   serial NOT in Data Store ....................... Sentryx: create meter
               (+ fall through to 3 if an installAssignment is
                present in the same payload - create AND install)
3  INSTALL     known device, stored installedTo != null (or no
               prior service point), payload has an active
               installAssignment .............................. Sentryx: associate to
                                                                service point
4  REMOVE      known device, stored servicePointRef set, payload
               assignment carries EndDate <= today OR the
               assignment list is complete-transmission and the
               stored service point is absent ................. Sentryx: dissociate
5  REPLACE?    after 3/4: correlation check - did another device
               in a REMOVE state reference the SAME
               InstallationPointID within the correlation
               window (this bulk + the last N hours)? ......... pair them: emit
                                                                METER_EXCHANGE if the
                                                                Sentryx API has one;
                                                                otherwise REMOVE(old)
                                                                then INSTALL(new), in
                                                                that order
6  MODIFY      known device, same service point, stateHash
               differs ........................................ Sentryx: update
7  NO-OP       stateHash identical ............................ update lastProcessedAt,
                                                                send positive confirm,
                                                                call nothing
```

**Replacement needs no special SAP signal** — it *is* rule 5: SAP's EG30
full replacement writes both devices to the trigger table, so both
arrive (usually in the same bulk). The shared `InstallationPointID` with
one assignment ending and one starting is the replacement, recognized by
correlation, not by message type. The correlation window (recommend
**24 h**, Data Store-backed) covers the case where the two deltas land
in different runs.

**Ordering rule:** within one bulk, process REMOVE-classified items
before INSTALL-classified items per installation point — Sentryx must
never see two meters active at one service point.

### 4a.3 CPI iFlow structure

```
[SOAP sender: ReplicationBulkRequest]
  → General Splitter (per UtilitiesDevice item, keep bulk UUID in header)
  → Groovy: normalize + stateHash
  → Data Store GET (key = serialId)
  → Groovy: CLASSIFIER (the §4a.2 rules → header "activity")
  → Router on "activity":
      PROVISION  → map → POST Sentryx create-meter          ┐
      INSTALL    → map → POST Sentryx associate/install     │ each: outcome
      REMOVE     → map → POST Sentryx dissociate            │ + vendor text
      MODIFY     → map → PATCH/PUT Sentryx update           │ captured
      RETIRE     → map → POST Sentryx decommission          ┘
      NO-OP      → skip call
      UNCLASSIFIABLE → quarantine (BPEM case, never guessed)
  → Data Store PUT (new state, action, hash)
  → Gather → map outcomes → ReplicationBulkConfirmation_In
             (per-item Log/Item, Sentryx reason verbatim in Note)
```

Classifier skeleton (Groovy, the shape — field names final after the
Mueller contract arrives):

```groovy
def activity(prev, cur) {
    if (processed(cur.messageUuid))                    return 'DUPLICATE'
    if (cur.deviceEndDate?.before(today))              return 'RETIRE'
    if (prev == null)
        return cur.installAssignment ? 'PROVISION_AND_INSTALL' : 'PROVISION'
    if (cur.installAssignment && (prev.installedTo != null
            || prev.servicePointRef == null))          return 'INSTALL'
    if (prev.servicePointRef != null && assignmentEnded(cur))
                                                       return 'REMOVE'
    if (cur.stateHash != prev.stateHash)               return 'MODIFY'
    return 'NOOP'
}
// REPLACE is resolved after classification, by installation-point
// correlation across the gathered items + the 24h window (§4a.2 rule 5)
```

### 4a.4 Edge cases the implementation must survive

| Case | Rule |
|---|---|
| Bootstrap (initial load) | Everything classifies PROVISION(+INSTALL) — correct. Load the Data Store **from** this run; do not pre-seed it |
| Redelivered bulk (S/4 resend, CPI retry) | `messageUuid` dedupe → DUPLICATE; stateHash makes a genuine re-send a NO-OP — safe either way |
| Out-of-order deltas | Cannot normally occur (SMDS summarizes to latest state per run) — but if two runs overlap, compare `CreationDateTime`; older-than-stored → NO-OP + warn |
| Move within premises (same device, new installation point) | Classifies REMOVE then INSTALL for one device — handle as a two-step to Sentryx in that order |
| Unknown model / Sentryx reject | Not a classification problem: forward, capture reject verbatim into the confirmation `Log`, BPEM case `MD_AMI_CREATE` |
| Payload lacks the assignment block entirely | **Do not infer removal** unless complete-transmission semantics are confirmed for this structure (VERIFY against the real WSDL at build) — otherwise treat as MODIFY-scope only and flag |
| Anything not matching rules 0–7 | UNCLASSIFIABLE → quarantine + BPEM. **The classifier never guesses** |

### 4a.5 Where AI belongs in this — and where it must not

**Not in the runtime decision.** The activity classification is seven
deterministic rules over four fields. An AI/LLM classifier here would
add probabilistic error to master-data commands, cannot be
regression-tested exhaustively, and turns an auditable diff into an
unexplainable one. The rule above — *the classifier never guesses* — is
the design; a model guesses by construction. This mirrors the valve-
command principle: physical-world consequences demand determinism.

**Where AI genuinely helps:**

| Use | Tool | Mode |
|---|---|---|
| Generating the field mappings SAP↔canonical↔Sentryx once Mueller's schemas arrive | SAP Integration Advisor (its mapping proposals are ML-based); Joule in Integration Suite | Development-time, human-reviewed |
| Writing + reviewing the Groovy classifier and its **unit test set** (every rule × every edge case above) | Any code assistant | Development-time |
| Triaging the quarantine queue (clustering UNCLASSIFIABLE and reject reasons, drafting the BPEM case summary) | LLM over the quarantine table | Advisory — a person disposes each case |
| Reconciliation anomaly spotting (drift patterns between SAP, Data Store and Sentryx counts) | Analytics/ML on the recon results | Advisory |

Rule of thumb: **AI writes and reviews the deterministic logic and
explains its exceptions; it never sits inside the per-message decision
path.**

### 4a.6 Addition to the MUELLER-to-supply list

- Is the Installation API **upsert-capable** (accepts current-state and
  reconciles), or endpoint-per-activity (create / install / exchange /
  dissociate / decommission as separate calls)? The classifier above is
  needed in full only in the second case; in the first, rules 0/1/7 and
  the confirmation mapping still apply, and Sentryx absorbs 2–6.
- Does a **meter-exchange** operation exist (one call), or is a
  replacement always dissociate + associate?
- Semantics of a missing assignment block in their inbound model
  (explicit-delete vs not-mentioned).

## 4b. S/4-Side Activity Stamping — the BAdI Alternative

§4a derives the activity on the receiving side. This section documents
the alternative (and recommended complement): **S/4 stamps the activity
into the outbound payload itself**, so BTP routes on an explicit event
instead of computing one. Feasible with standard means; one constraint
decides the design.

### 4b.1 Where the stamp travels

The outbound mapping BAdI **`ISU_SE_DEVICESMREPLBLKRCO_ASYN`**
(enhancement spot `ISU_SPOT_SE_DEVICE`) receives the assembled
replication message before send and may modify it. Two schema-safe
carriers for the activity:

| Carrier | Assessment |
|---|---|
| **`MessageHeader/BusinessScope`** (`TypeCode`/`InstanceID`/`ID`) | **Recommended** — the header structure exists for business-context qualifiers; no WSDL change; readable by any middleware |
| Customer extension segment on the message data type | Supported per SAP's ES enhancement concept (see *"How To Enhance Utilities Enterprise Services"* in the standard material set); use only if a per-item event is required rather than per-message |

### 4b.2 The constraint: SMDS decouples the send from the transaction

The classic per-event services fire *inside* the business transaction —
`sy-tcode` is available. **SMDS does not:** EG31 at 10:00 writes only
the device ID to `TEAMI_SMDSTRIGG`; `REAMI_SIMPLEMDSYNC` sends at 10:15
from batch context, and a device touched by several transactions is one
summarized trigger row with no memory of any of them. **Transaction-code
detection in the send BAdI is therefore impossible by design.** Two
correct alternatives:

- **Option A — capture at change time.** Custom side-table
  (`ZAMI_SMDS_EVENT`: device, activity, timestamp) written at the
  device-management event/user-exit points; the send BAdI consolidates,
  stamps, clears. Works, but re-wires per-transaction touchpoints —
  partially recreating the effort SMDS removed.
- **Option B — derive from change documents at send time
  (RECOMMENDED).** The send BAdI reads the device's change documents
  (`CDHDR`/`CDPOS` on the equipment/installation objects, plus the
  install/removal date records of the device–installation relationship)
  since `lastSentAt`, and classifies from *what changed*, not *which
  screen was used*.

### 4b.3 Why change documents beat transaction detection

The dialog transactions (IQ01/IQ02 serial maintenance; EG31/EG33/EG34
installs; EG30 full replacement; EG32/EG35/EG36 removals; the further
EG* codes) are only **one entry point**. The same business activities
also arrive via mass activities, BAPIs, migration loads, Fiori apps and
EAMISYNC — none of which pass through those transaction codes. Change
documents record the activity **regardless of entry point**; a
tcode-keyed design silently mis-stamps everything non-dialog.

### 4b.4 Evidence → activity classification (Option B)

| Evidence in change documents / device data since last send | Stamp |
|---|---|
| Equipment / serial record newly created | `CREATION` |
| Device–installation relationship created (installation date set) | `INSTALL` |
| Device–installation relationship ended (removal date set) | `REMOVE` |
| Removal **and** installation at the same installation point within the window (the EG30 pattern) | `REPLACE` |
| Device deactivation / end of life | `RETIRE` |
| Any other attribute/register/PoD change | `MODIFICATION` |

**Precedence when a summarized delta contains several** (one message,
one stamp): `RETIRE` > `REPLACE` > `INSTALL` / `REMOVE` > `CREATION` >
`MODIFICATION` — or stamp a composite (`CREATION+INSTALL`) where the
receiver benefits. Whichever is chosen, it must equal the §4a
precedence, or stamp and verifier will disagree on legitimate messages.

### 4b.5 BAdI implementation skeleton

```
METHOD if_ex_...~outbound_processing.
  " 1. per UtilitiesDevice item in the bulk:
  "    read Data: last successful send timestamp (own ZAMI_SMDS_SENT
  "    table, or derive from EAMIMON01 persistence)
  " 2. read change documents for the device objects since that time
  " 3. classify per the Section 4b.4 table + precedence
  " 4. write to MessageHeader/BusinessScope:
  "       TypeCode   = 'ZAMI_ACTIVITY'
  "       InstanceID = 'INSTALL' | 'CREATION+INSTALL' | ...
  " 5. update ZAMI_SMDS_SENT on successful hand-off
ENDMETHOD.
```

Effort: ~3–5 days ABAP including the unit tests (every evidence row ×
every precedence combination).

### 4b.6 Division of labour once the stamp exists

BTP's router switches on `BusinessScope` directly; the **§4a Data Store
diff downgrades from decision-maker to verifier** — it checks the stamp
against the observed state delta and quarantines on disagreement.
Never-guess is preserved; idempotency (§4a hash/UUID) unchanged; the
receiver's upsert discipline stays mandatory (the payload is still full
current state).

### 4b.7 Verification checklist before build

1. Confirm each transaction on the client's list in **SE93** and by
   observing which change-document object classes it writes (EG28,
   EG41/42/44/47, EG50–53, EG72 vary by release and configuration — map
   them in-system, not from documentation).
2. Confirm change-document activation on the relevant object classes.
3. Decide single-stamp vs composite stamps with the BTP team **jointly**
   (§4b.4 precedence = §4a precedence, one decision).
4. If Mueller confirms the Installation API is upsert-capable, revisit
   whether the stamp is still worth its 3–5 days — Sentryx would not
   consume it, and §4a rules 0/1/7 alone may suffice.

## 4c. Enhancement Inventory — Standard-Code Footprint (EN-01…EN-10)

The enhancement IDs are shared across the document set: **EN-01…EN-10**
here, in E2E Design v1.3 §16.1 (which carries the complete per-item
detail tables for all ten) and on the client deck's appendix. Headline
for all of them: **zero modifications to SAP standard code** — released
BAdI implementations, one workflow, and customer Z-objects only; no
repairs, implicit enhancements, user exits or access keys; all
upgrade-safe under the released extension contract.

### 4c.1 The full solution inventory (summary)

| ID | Extension | Need | Effort |
|---|---|---|---|
| **EN-01** | **Master data activity stamping** — `ISU_SE_DEVICESMREPLBLKRCO_ASYN` + `ZAMI_SMDS_SENT` | **Mandatory** | 3–5 d |
| EN-02 | FEH activation for high-volume inbound — `ISU_SE_FEH_EXCEPTION` | Recommended | 0.5–1 d |
| EN-03 | Initial-load field control — `ISU_AMI_DEVICE_MDE` | Only if needed | 0–1 d |
| EN-04 | AMI attribute defaults on create/replace — `ISU_AMI_DM` | Optional | 1–2 d |
| EN-05 | On-demand read authorization/throttling — `ISU_AMI_ATTR_MR` | Recommended | 1 d |
| EN-06 | MR order + result hooks — `ISU_AMI_MR` / `ISU_AMI_MR_2` | Recommended | 2–3 d |
| EN-07 | Corrected-read outbound trigger — `ISU_AMI_SEND_MR` | **Mandatory** where corrected reads flow | 1–2 d |
| EN-08 | Manual-vs-remote disconnection eligibility — `ISU_AMI_MANUAL_DISCONNECT` | Recommended | 1–2 d |
| EN-09 | Meter event processing — `ISU_AMI_EM_CORE` | Recommended | 2–3 d |
| EN-10 | Shutoff dual-approval workflow + command hold + auto field order | Recommended | 5–8 d |

**Totals: 2 mandatory, 8 recommended/optional — 12–20 days across the
whole solution.** EN-04…EN-10 belong to the read, valve and event flows;
their complete detail tables (spot, call moment, implementation content)
live in **E2E Design v1.3 §16.1** — the single source, not duplicated
here.

### 4c.2 The master-data share, in detail (this addendum's scope)

**EN-01 — `ISU_SE_DEVICESMREPLBLKRCO_ASYN`** (spot
`ISU_SPOT_SE_DEVICE`), *the one enhancement this addendum requires.*
Called when `REAMI_SIMPLEMDSYNC` / `EAMISYNC` assembles the replication
bulk message, before send. Implementation: read change documents
(`CDHDR`/`CDPOS` on equipment/installation objects, install/removal date
records) per device since the `ZAMI_SMDS_SENT` watermark — **narrowed by
the trigger row's `SMDS_DATE`/`SMDS_TIME` where present** (performance
refinement; the trigger table itself is never enhanced, §4b.7 note) —
classify per §4b.4 with the agreed precedence, stamp
`MessageHeader/BusinessScope` (`TypeCode ZAMI_ACTIVITY`), update the
watermark on hand-off. Unit-test matrix: every evidence type × every
precedence combination. Includes the `ZAMI_SMDS_SENT` table. 3–5 d.

**EN-02 — `ISU_SE_FEH_EXCEPTION`**, recommended. Set
`XY_IS_FEH_PROCESSING = 'X'` in `CHECK_FEH_USAGE` for the replication
confirmation (PPO process UDEV002) and registered notification
(UDEV008); failed items land in PPO for guided reprocessing instead of
failing the bulk. 0.5–1 d (shared with the MR-upload filter MRDOC002 —
EN-02 is one implementation serving all three).

**EN-03 — `ISU_AMI_DEVICE_MDE`**, only if the EAMISYNC initial load
needs field filtering/defaulting beyond standard. 0–1 d.

**Master-data bottom line: EN-01 alone (plus optionally EN-02/03).**
For contrast, the classic per-event design carried 6–8 BAdI
implementations across three enhancement spots for the same scope. Per
§4b.7: if Mueller confirms an upsert-capable Installation API, EN-01
shrinks to watermark + stamp plumbing or is dropped — an effectively
configuration-only master-data integration.

## 4d. The Decision, Stated Once — SMDS and the Activity Stamp

The design is two decisions, not one, and they have different states:

**Decision 1 — SMDS as the master-data transport: SETTLED,
unconditional.** One replication interface instead of ~10, one mapping
proven by the initial load, summarized delta, zero standard-code
modifications. Nothing Mueller answers changes this.

**Decision 2 — event/activity details in the payload (EN-01): DESIGNED,
final scope gated on one Mueller fact:**

```
Is the Sentryx Installation API upsert-capable
(accepts current state, reconciles internally)?
│
├─ YES ──→ Activity details NOT needed in the payload.
│          Sentryx absorbs the create/install/modify/remove decision.
│          EN-01 shrinks to plumbing or is dropped; SMDS alone suffices.
│
├─ NO ───→ (endpoint-per-activity: create / install / exchange /
│          dissociate as separate calls) Activity details ARE needed.
│          EN-01 stamps the activity at source (change-document
│          derivation, §4b); BTP verifies (§4a diff) and routes to the
│          right endpoint.
│
└─ UNKNOWN (today) ──→ Design for the stamp, build EN-01's skeleton,
           hold final scope until the Mueller contract arrives
           (§4b.7 / §4a.6 — top of the MUELLER-to-supply list).
```

**Two constants across every branch:**

1. **The stamp is never the only safeguard.** BTP independently derives
   the activity from the state diff and quarantines on disagreement —
   stamp as statement of intent, diff as verification, never-guess as
   the rule.
2. **Nothing is lost by deferring the final call.** Transport, BTP
   mapping, Data Store and classifier skeleton are identical in all
   three branches; only the last routing step and EN-01's depth change.
   Mueller's response stays off the critical path.

*One-sentence version for the project glossary: master data goes over
SMDS, full stop; the payload carries the business activity stamped from
change documents unless Mueller's API makes it unnecessary — and the
integration verifies the activity independently in either case.*

## 5. S/4 Configuration (replaces the F1/F2 wiring effort)

| # | Step | Where |
|---|---|---|
| 1 | Activate business function **`ISU_AMI_5`** (requires `ISU_AMI_1` active) — switch `ISU_AMI_5_SMDS` | SFW5 |
| 2 | Switch on SMDS: *SAP Utilities → Advanced Metering Infrastructure → Basic Settings → **Define Simplified Master Data Synchronization*** | IMG |
| 3 | Authorization **`E_AMI_SMDS`** for the sync user | PFCG |
| 4 | Schedule **`REAMI_SIMPLEMDSYNC`** periodically ("every few minutes" per SAP Help) — NNWW proposal: **every 15 minutes** business hours, hourly overnight | SM36 |
| 5 | Initial load via **EAMISYNC** in interval batches, simulation run first | mass activity |
| 6 | Monitor in **EAMIMON01**; wire its error states into the ops runbook | — |

## 6. SAP Notes to Apply First (from the DER integration guide's corrections list)

| Note | Subject |
|---|---|
| 2347977 | Simplified master data synchronization — problem with device info records |
| 2470694 | `…CancellationBulkRequest_Out` issued incorrectly |
| 2431672 | EAMISYNC: side effects of Note 2376249 (PoD) |
| 2455319 | EAMISYNC: replication gap with point-of-delivery ID |

Two of the four touch the **PoD id inside the replication message** —
review them before the crosswalk load, since PoD identity is part of it.

## 7. Trade-offs, Stated Honestly

| Aspect | Classic per-event | SMDS |
|---|---|---|
| Latency of master-data sync | Seconds (per transaction) | **Minutes** (job cadence) — irrelevant for meter master data; a meter installed at 10:00 is in Sentryx by 10:15 |
| Interfaces to build/maintain | ~10 | **4** |
| Initial load vs delta | Different paths | **Same service, same mapping** |
| Failure surface | Per-service, scattered | One service + EAMIMON01 + FEH UDEV002 |
| Granularity to Sentryx | Field-level events | Whole-device upsert — requires upsert-capable adapter (§4.2) |
| SAP support posture | Classic services still fully supported | SMDS is additive, not a migration mandate — both can coexist during transition |

## 8. Impact on Plan and Effort

- **Wave 1 (device sync + crosswalk)** gets simpler and safer: the
  crosswalk load *is* the interface test. Sequence: apply Notes →
  activate/configure SMDS → build the one BTP mapping → EAMISYNC
  simulation → interval loads → daily reconciliation → enable the
  scheduled delta job.
- **Effort delta:** BTP integration workstream reduces by roughly
  **8–12 days** (five master-data mappings → two; one test surface).
  S/4 enablement adds ~1 day (business function + IMG + notes) —
  net saving **7–11 days** against the 120–170-day estimate.
- The E2E Design v1.1 interface catalogue rows AMI-01/02 are superseded
  as described in §3; a v1.2 of that document should absorb this
  addendum after client review.

---

*End of document.*
