**Newport News Waterworks — Mueller Sentryx AMI / SAP S/4HANA Utilities**

# Complete Integration and Solution Guide — Flows and Data Structures on the SAP Standard AMI Solution

Version 1.2 | 13 September 2026

*v1.2 — enhancement references aligned to the shared EN-01…EN-10
numbering (E2E Design v1.3 §16.1 carries the detail catalogue; SMDS
Addendum §4c the master-data share).*

*v1.1 — cross-references added: master data now rides the Simplified
Master Data Synchronization (SMDS) per the SMDS Design Addendum and E2E
Design v1.2; flows F1/F2 below are retained as the classic path
(structure reference + fallback).*

Audience: Integration Architects, SAP IS-U/AMI Consultants, BTP Developers, Mueller Integration Counterparts

*This guide documents, flow by flow, how the Sentryx integration rides the **SAP standard AMI solution** (SAP AMI Integration for Utilities / MDUS service bundle): for each flow, the exact SAP standard enterprise service, its message structure, the Sentryx-side canonical structure, the field-level mapping, and the error/confirmation pattern. It is the data-structure layer beneath the **E2E Integration Design v1.2** (which owns processes P1–P11, the interface catalogue AMI-01…18, volumes and operations) and the **Mueller Mi.Net & Sentryx Standard Message/Interface Guide** (which owns the canonical Mueller-facing model).*

*Every SAP service name and structure below was verified against the SAP standard material set: `AMI Services.pdf` (SAP Utilities Enterprise Services Documentation, cited as **[AMI]** with page), `MDM_SAP_MDUS_Implementation_Guide.pdf` (**[ORA]** — its Appendix A prints the full element trees), the register-create service datasheet (**[SO]**), and the interval-data whitepaper (**[INT]**). Sentryx-side structures are the canonical model from the Mueller interface guide — Mueller's production schemas are not public and remain **MUELLER-to-supply** items (§11).*

---

## 1. Reading This Guide

### 1.0 Source citation key

Square-bracket citations throughout this guide — e.g. **[AMI p184]** —
mean: *verified on that page of that source document*, so any claim can
be checked against the original. The sources (all in the SAP Standard
Material folder unless noted):

| Key | Source document | Authority for |
|---|---|---|
| **[AMI]** | `AMI Services.pdf` — SAP Utilities Enterprise Services Documentation (269 pp.) | Exact service technical names, direction, mandatory fields, BAdIs, triggers |
| **[ORA]** | `MDM_SAP_MDUS_Implementation_Guide.pdf` — Oracle Utilities MDM ↔ SAP MDUS | Full message element trees (its Appendix A), CategoryCode routing rule |
| **[SO]** | `SO_Req and Conf for Util Device Smart Meter Register Creat.pdf` | Register-create cardinality tree with data types |
| **[INT]** | `Storage and Billing of Interval Data (Time Series).pdf` | Interval-storage options 1/2/3 |
| **[v1.1]** | E2E Integration Design — now `NNWW_Sentryx_SAP_E2E_Integration_Design_v1.4.docx` (this folder; citations were made against v1.1, unchanged in the cited sections) | Processes, interfaces AMI-01…18, error/timeout rules |

Example: **[AMI p184]** = page 184 of `AMI Services.pdf`, which is the
SAP datasheet "Request Utilities Device Smart Meter Creation" — technical
name `UtilitiesDeviceERPSmartMeterCreateRequest_Out` and its mandatory
field list.

**The pattern behind every flow.** The SAP AMI bundle is uniformly
asynchronous A2A (namespace `http://sap.com/xi/IS-U/Global2`, a few older
operations `…/Global`), with four operation shapes:

| Shape | Meaning |
|---|---|
| `…Request_Out` ⇄ `…Confirmation_In` | SAP initiates; the external side confirms |
| `…Request_In` ⇄ `…Confirmation_Out` | External side initiates; SAP confirms |
| `…Notification_Out` / `…Notification_In` | One-way, no answer expected |
| `…QueryResponse_In` | Synchronous read (A2X) |

**Correlation** is by `MessageHeader/UUID` on the request echoed as
`MessageHeader/ReferenceUUID` on the confirmation [ORA p88, p100]. The
business outcome of every confirmation travels in a `Log` node:
`BusinessDocumentProcessingResultCode`, `MaximumLogItemSeverityCode`, and
`Item` entries (`TypeID`, `CategoryCode`, `SeverityCode`, `Note`…) [ORA
p88–90]. BTP maps that onto v1.1's ServiceCommandResult / error model.

**Bulk envelopes** wrap 1..n single messages under one bulk
`MessageHeader` whose UUID identifies the bulk request; items keep their
own headers for per-item correlation [SO p6].

**MessageHeader (common to all flows):** `ID`, `UUID`, `ReferenceID`,
`ReferenceUUID`, `CreationDateTime`, `TestDataIndicator`,
`ReconciliationIndicator`, `SenderBusinessSystemID`,
`RecipientBusinessSystemID`, `SenderParty`, `RecipientParty`,
`BusinessScope` [ORA p85–88]. For NNWW: `SenderBusinessSystemID` =
the S/4 business system; BTP sets/validates it per direction; Sentryx
never sees SAP header internals (the canonical layer strips them).

## 2. Flow F1 — Device Create / Change + Registers (v1.1: AMI-01, P1)

> **SMDS NOTE (v1.1 of this guide / E2E Design v1.2):** the selected
> design no longer wires F1's per-event services individually. Master
> data rides **SMDS**: trigger table `TEAMI_SMDSTRIGG` → scheduled
> `REAMI_SIMPLEMDSYNC` → `UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out`,
> one message carrying device + allocations + measurement tasks +
> installation points + PoD assignments; the BTP layer derives the
> activity (provision/install/remove/replace/retire) per the SMDS
> Addendum §4a, with S/4-side stamping via **EN-01** (§4b). **This section stays authoritative for the message
> structures** — the replication payload reuses these element trees —
> and as the fallback if `ISU_AMI_5` cannot be activated. The
> cancellation pair below remains in the active design.

**Business moment:** a 420 RDM meter is created/changed in S/4 device
management; Sentryx must know the meter and its register/channel model
before the endpoint can report.

**SAP standard services:**

| Service | Dir | Trigger | Cite |
|---|---|---|---|
| `UtilitiesDeviceERPSmartMeterCreateRequest_Out` (+`Bulk`) | SAP→ | Device creation | [AMI p184] |
| `UtilitiesDeviceERPSmartMeterCreateConfirmation_In` (+`Bulk`) | →SAP | Sentryx accept/reject | [AMI p171] |
| `UtilitiesDeviceERPSmartMeterChangeRequest_Out` / `…Confirmation_In` | both | Device change | [AMI p181/168] |
| `UtilitiesDeviceERPSmartMeterRegisterCreateRequest_Out` (+`Bulk`) / `…Confirmation_In` | both | EG31/EG33/EG34/EG30 install & replace | [SO p2–8; AMI p191] |
| `UtilitiesDeviceERPSmartMeterCancellationBulkRequest_Out` / `…Confirmation_In` | both | Device retire | [AMI p179/166] |
| `UtilitiesDeviceERPSmartMeterReplicationBulkRequest_Out` / `…Confirmation_In` | both | Initial load / re-sync (rollout waves) | [AMI p197/194] |

**SAP request structure (create; change is the same tree)** [ORA p85–88]:

```
UtilitiesDeviceERPSmartMeterCreateRequest
├── MessageHeader { §1 }
└── UtilitiesDevice
    ├── ID · StartDate · EndDate · SerialID · MaterialID
    ├── ProductUniqueItemID
    ├── IndividualMaterialManufacturerInformation
    │     { PartyInternalID · PartNumberID · SerialID }
    └── SmartMeter { UtilitiesAdvancedMeteringSystemID }
```
Mandatory: `UtilitiesDeviceID`, `StartDate`, `EndDate`, `SerialID`,
`MaterialID`, header `UUID` [AMI p184].

**Register request structure** (the channel model Sentryx needs) [SO p2–3]:

```
UtilitiesDeviceERPSmartMeterRegisterCreateRequestMessage
├── MessageHeader (1)
└── UtilitiesDevice (1)
    ├── ID (1)
    ├── RegisterGroup (0..n) { StartDate · EndDate · RegisterGroupID }
    ├── Register (1..n)
    │   ├── StartDate · EndDate · UtilitiesMeasurementTaskID (1)
    │   ├── UtilitiesMeasurementRecurrenceCode · TimeZoneCode (0..1)
    │   └── Specifications (1)
    │       { UtilitiesTimeOfUseCode 0..1 · MeasureUnitCode 1 ·
    │         DecimalValuePrecision { TotalDigitNumberValue,
    │         FractionDigitNumberValue } 1 ·
    │         MeterReadingResultAdjustmentFactorValue 0..1 ·
    │         UtilitiesMeasurementTaskValidationProfileCode 0..1 }
    └── SmartMeter { UtilitiesAdvancedMeteringSystemID (1) }
```

**Mapping to the Sentryx canonical `AMI_DEVICE_INSTALL`:**

| SAP element | Canonical field | Note |
|---|---|---|
| `UtilitiesDevice/ID` | `meter.sapDeviceNumber` | S/4 device number |
| `SerialID` | `meter.meterSerialNumber` | Physical serial — the join key to Sentryx `MTR-…` |
| `MaterialID` | (device model mapping) | value-map SAP material ↔ "420 RDM" model |
| `Register/UtilitiesMeasurementTaskID` | `registers[].sapRegisterNumber` | |
| `Specifications/MeasureUnitCode` | `registers[].unitOfMeasure` | **GAL/CF value map** — water UoM, not kWh |
| `DecimalValuePrecision` | (dial count / register format) | matches RDM encoder dials |
| `UtilitiesAdvancedMeteringSystemID` | — (routing) | = the Sentryx AMS ID configured in S/4 |
| — | `endpointId` (Mi.Net MIU) | **Not in the SAP message** — the endpoint↔meter pairing is Sentryx-side master data (RDM ≠ Mi.Net Node); BTP enriches from the Data Store when known |

**Confirmation:** `UtilitiesDevice/ID` + `Log` [ORA p88–90]. BTP maps
Sentryx Installation-API acceptance to `BusinessDocumentProcessingResultCode`;
rejects carry `Item/Note` with the Sentryx reason verbatim.

## 3. Flow F2 — Location, PoD and Measurement-Task Sync (AMI-02)

> **SMDS NOTE:** folded into the SMDS replication message (installation
> point + external PoD assignments travel with the device). Structures
> below remain the field-level reference; the standalone notifications
> are fallback-only. The measurement-task **change** service
> (`SmartMeterUtilitiesMeasurementTaskERPChangeRequest_Out`) is also
> superseded by SMDS delta for NNWW.

**SAP standard services:**

| Service | Purpose | Cite |
|---|---|---|
| `UtilitiesDeviceERPSmartMeterLocationNotification_Out` (+`Bulk`) | Physical address / installation point to the AMS on install, removal, replacement | [AMI p152] |
| `SmartMeterUtilitiesMeasurementTaskERPPointOfDeliveryAssignedNotification_Out` (+`Bulk`) | PoD external ID to the AMS (old + new IDs on the bulk) | [AMI p109/106] |
| `SmartMeterUtilitiesMeasurementTaskERPDeviceAssignmentNotification_Out` | Device↔measurement-task assignment incl. `UtilitiesQuantityAdjustmentFactorValue` (installation constant) | [AMI p108] |
| `SmartMeterUtilitiesMeasurementTaskERPChangeRequest_Out` / `…Confirmation_In` | Measurement-task basic-data change (recurrence, TOU) | [AMI p117/115] |

**Location structure** [ORA p108–111] — mandatory `UUID`,
`UtilitiesDeviceID`, `LocationListCompleteTransmissionIndicator`,
`UtilitiesAdvancedMeteringSystemID` [AMI p153]:

```
UtilitiesDevice
├── ID
├── Location (0..n)
│   ├── StartDate · EndDate · InstallationPointID
│   ├── InstallationPointAddressInformation
│   │   { HouseID · StreetPostalCode · CityName · StreetName ·
│   │     CountryCode · RegionCode · TimeZoneCode }
│   └── InstallationPointHierarchyRelationship { ParentInstallationPointID }
└── SmartMeter { UtilitiesAdvancedMeteringSystemID }
```

Maps to the canonical `servicePoint` block (`sentryxServicePointId`,
`deviceLocationId`). **Complete-transmission semantics matter:** if the
assignment list node is omitted while the CompleteTransmissionIndicator
is set, all existing entries count as deleted [AMI p106–107] — the BTP
mapping must never send the indicator with a partial list.

## 4. Flow F3 — Endpoint Registered (AMI-03)

> **SMDS NOTE:** unchanged — SMDS is outbound-only; this inbound
> notification remains in the active design exactly as specified.

**SAP standard service:** `UtilitiesDeviceERPSmartMeterRegisteredNotification_In`
(+`Bulk`) — "notification about registered utilities device smart
meters", i.e. Sentryx confirms the device is correctly assigned to the
AMS. Back-end WS `ISU_DEVICESMREGEDNO`; FEH process UDEV008 (**EN-02**) [AMI p148–151].

**Structure** [ORA p112–113]:
`MessageHeader { ID, ReferenceUUID, BusinessScope/ID }` +
`UtilitiesDevice { ID, SmartMeter { StartDate, UtilitiesAdvancedMeteringSystemID } }`.

**Source on the Sentryx side:** the Installation-API / webhook "endpoint
registered" event (canonical `AMI_DEVICE_STATUS` with operational state),
idempotent on endpoint id per v1.1 AMI-03. This notification is what
advances the commissioning lifecycle (and the cockpit's provisioning
state ladder, where adopted) to REGISTERED.

## 5. Flow F4 — Scheduled and Billing Reads (AMI-04/05/06, P2)

**Design decision restated from v1.1 + [INT p3–5]:** NNWW bills water on
**register reads**, and the 1.17 B/year hourly interval history stays in
Sentryx. Of SAP's three interval-storage options, this is **option 3**
(interval data only in the external MDUS) — with the simplification that
water billing does not need the TOU-interface operand request at all:
what SAP receives is midnight/billing **register reads**, not intervals.
The time-series calculation services (§10) therefore stay out of scope
unless a TOU water tariff ever appears.

**SAP standard services:**

| Service | Dir | Role | Cite |
|---|---|---|---|
| `SmartMeterMeterReadingDocumentERPCreateRequest_Out` (+`Bulk`) | SAP→ | MR **orders** to Sentryx (bill-cycle scheduling, AMI-05) | [AMI p82/84] |
| `SmartMeterMeterReadingDocumentERPCancellationRequest_Out` (+`Bulk`) | SAP→ | Order cancellations | [AMI p85] |
| `MeterReadingDocumentERPResultBulkCreateRequest_In` | →SAP | **The workhorse: mass upload of reading results** (daily 133,500 + bill-cycle ~6,000). WS `ISU_MRDRESULTCRTBLKRQ`; equivalent of `BAPI_MTRREADDOC_UPLOAD` | [AMI p70] |
| `MeterReadingDocumentERPResultBulkCreateConfirmation_Out` | SAP→ | SAP's answer per bulk | [AMI p79] |
| `SmartMeterMeterReadingDocumentERPResultCreateRequest_Out` (+`Bulk`) | SAP→ | **Corrected reads back to Sentryx** (AMI-11) — *not automatic*: requires BAdI `ISU_AMI_SEND_MR` (**EN-07**) | [AMI p88–93] |

**Order request carries** [AMI p82]: `MeterReadingDocumentID`,
`MeterReadingReasonCode`, `ScheduledMeterReadingDate`,
`UtilitiesMeasurementTaskID`, `UtilitiesDeviceID`,
`UtilitiesAdvancedMeteringSystemID`, `UtilitiesPointOfDeliveryPartyID`.

**Result item carries** [AMI p91–93]: `MeterReadingDocumentID`,
`MeterReadingReasonCode`, `UtilitiesMeasurementTaskID`,
`UtilitiesDeviceID`, `UtilitiesAdvancedMeteringSystemID`,
`MeterReadingDate`, `MeterReadingTime`, `ActualMeterReadingDate/Time`
(opt), `MeterReadingTypeCode`, `MeterReadingResultValue`.

**Identification rule on the inbound upload** [AMI p70–71] — each item
must use **exactly one** variant:
1. `MeterReadingDocumentID` (order-driven — bill-cycle results), or
2. `UtilitiesMeasurementTaskID` + `UtilitiesObjectIdentificationSystemCodeText`, or
3. `UtilitiesDeviceID` + `…CodeText`, or
4. `UtilitiesPointOfDeliveryPartyID` + `…CodeText` (order-less — the daily midnight reads).

**Mapping from canonical `AMI_BILLING_READ` / `MeterReadResult`:**

| Canonical | SAP element | Note |
|---|---|---|
| `reading.value` (totalized register) | `MeterReadingResultValue` | RDM produces totalized values; interval consumption is derived upstream and **not** sent |
| `reading.timestamp` | `ActualMeterReadingDate` + `…Time` | explicit timezone → S/4 local |
| `reading.quality` VALID/ESTIMATED | `MeterReadingTypeCode` | value map; REJECTED/CORRUPT reads **stop in BTP** (business rejection queue, v1.1 §10) and never enter S/4 |
| `reading.reason` BILLING/PERIODIC/FINAL | `MeterReadingReasonCode` | value map |
| `meter.sapDeviceNumber` / `sapRegisterNumber` | `UtilitiesDeviceID` / `UtilitiesMeasurementTaskID` | BTP cross-reference (Data Store), keyed on serial ↔ device |
| `messageId` | item `MessageHeader/UUID` | per-item correlation |

**Error handling:** FEH via BAdI `ISU_SE_FEH_EXCEPTION` (**EN-02**)
(`X_SERV_BO_NAME='MRDOC'`, `X_SERV_OPERATION='MRDRESULTCRTBLKRQ'`, PPO
process MRDOC002) [AMI p71] — S/4-side post-processing for items that
pass BTP but fail IS-U validation; plus the standard duplicate detection
on meter/register/timestamp (v1.1 §10).

## 6. Flow F5 — On-Demand Read (AMI-07, P3)

Same service pair as F4, order-driven: a single
`SmartMeterMeterReadingDocumentERPCreateRequest_Out` with
`MeterReadingReasonCode` = on-demand raises the order; BTP calls the
Sentryx Consumption API (canonical `AMI_ON_DEMAND_READ_REQUEST`,
`requestId` = the `MeterReadingDocumentID`); the result returns through
`MeterReadingDocumentERPResultCreateRequest_In` (single, WS
`ISU_MRDRESULTCRTRQ` [AMI p68]) using identification variant 1.
Idempotency per open order (v1.1 AMI-07); device timeout 15 min → the
order stays open and the business timeout drives field follow-up, never a
fabricated result.

## 7. Flow F6 — Remote Valve Close / Open (AMI-08/09/10, P4/P5)

The business-critical write flow. **One SAP service family carries both
directions; `CategoryCode` is the routing key: 1 = disconnect (valve
close), 2 = reconnect (valve open)** [ORA p20–22, verbatim rule].

**SAP standard services:**

| Service | Dir | Role | Cite |
|---|---|---|---|
| `SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest_Out` (+`Bulk`) | SAP→ | The disconnect/reconnect order. Triggered by EC85/EC86 or mass activity `EAMIDISCSEND01` (dunning-created orders) | [AMI p131–134] |
| `SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateConfirmation_In` (+`Bulk`) | →SAP | The result. WS `ISU_CONNSTSREQSMCRTCO`. Sets order status Remote Disconnection/Reconnection **Confirmed/Executed** or **Failed** | [AMI p126–128] |
| `…CancellationRequest_Out` / `…CancellationConfirmation_In` | both | Reverse a sent order (EC86 reverse action) — v1.1 AMI-10 | [AMI p129/124] |
| `…BulkNotification_Out` | SAP→ | Sync a **manually executed** action (EC85/EC86 entry; report `REAMI_MANUAL_DISC_SEND`) — v1.1 AMI-16 | [AMI p135–136] |
| `UtilitiesDeviceERPSmartMeterOperationalStateByIDQuery_Out` / `…Response_In` | both | Status query on timeout/UNKNOWN — v1.1 AMI-14 | [AMI p163/159] |

**Request structure** [ORA p133–139]:

```
SmartMeterUtilitiesConnectionStatusChangeRequestERPCreateRequest
├── MessageHeader { UUID → requesterTransactionId · SenderBusinessSystemID · … }
└── UtilitiesConnectionStatusChangeRequest
    ├── ID                                  ← the SAP disconnection document/order = v1.1 correlation id
    ├── CategoryCode                        ← 1 close · 2 open
    ├── UtilitiesServiceDisconnectionReasonCode
    ├── PlannedProcessingDateTime
    ├── ImmediateStatusChangeIndicator
    └── DeviceConnectionStatus (1..n)
        { UtilitiesDeviceID · SmartMeter { UtilitiesAdvancedMeteringSystemID } }
```

**Confirmation structure** [ORA p135–136]:

```
…ERPCreateConfirmation
├── MessageHeader { ReferenceUUID ← echoes request UUID }
└── UtilitiesConnectionStatusChangeRequest
    ├── ID · CategoryCode
    └── DeviceConnectionStatus (1..n)
        { ProcessingDateTime ·
          UtilitiesDeviceConnectionStatusProcessingResultCode }
```

**Mapping to canonical `AMI_DISCONNECT_REQUEST` / `ServiceCommandResult`:**

| SAP | Canonical | Note |
|---|---|---|
| `UtilitiesConnectionStatusChangeRequest/ID` | `correlationId` | Data Store pairs it with `sentryxCommandId` for 90 days (v1.1 §10) |
| `CategoryCode` 1 / 2 | `command.type` DISCONNECT / RECONNECT, `requestedState` CLOSED / OPEN | |
| `UtilitiesServiceDisconnectionReasonCode` | `reason` (e.g. NON_PAYMENT) | value map |
| `PlannedProcessingDateTime` | scheduling window | Sentryx executes immediately on submission; BTP holds until the planned time |
| `UtilitiesDeviceID` | `meterId`/`endpointId` | cross-reference; the **endpoint** addresses the Mi.Net node, the meter id the RDM |
| Sentryx state QUEUED/SENT/ACK | (no SAP message yet) | tracked in BTP only — SAP hears **completion**, not chatter |
| COMPLETED + `actualValveState` | `…ProcessingResultCode` positive + `ProcessingDateTime` | order → Confirmed/Executed |
| FAILED + `failureCode` | `…ProcessingResultCode` negative; text via `Log/Item/Note` verbatim | order → Failed |
| TIMEOUT/UNKNOWN | **no confirmation sent** | AMI-14 status query first; confirmation only on a determined outcome — a timeout is never reported as failure [v1.1 §10] |

**The acceptance-vs-completion split** the Mueller guide mandates maps
cleanly: Sentryx API acceptance (30 s) is a BTP-internal state; the SAP
confirmation is sent only on device outcome (30 min budget), matching
SAP's own status model ("Confirmed/Executed", "Failed") [AMI p127].

## 8. Flow F7 — Device Status Query (AMI-14)

`UtilitiesDeviceERPSmartMeterOperationalStateByIDQuery_Out` →
`…Response_In`. The response repeats `OperationalState` **three times —
functional state, communication state, connection state** — each with
`UtilitiesAdvancedMeteringDataOriginTypeCode`, `PriorityCode`,
`DateTime`, `AdditionalInformationText` [ORA p127–132]. Sentryx sources:
Networking API (`lastCommTs`, endpoint availability) for communication
state; Device Control state / `actualValveState` for connection state.
This is the transport of v1.1's "on UNKNOWN, query, never guess."

## 9. Flow F8 — Meter and Network Events (AMI-12/13, P7/P8)

**SAP standard service:** `UtilitiesSmartMeterEventERPBulkCreateRequest_In`
+ `UtilitiesSmartMeterEventERPBulkCreateConfirmation_Out` [AMI p200–203].

Canonical `MeterEvent` (`eventId`, `category` LEAK/HIGHUSE/COMM/TAMPER/
HEALTH/VALVE/NETWORK/DATAQ, `vendorCode`, `severity`, `eventTs`,
`clearedTs`) maps onto the bulk event items; the **filter lives in BTP**:
of ~2,000 events/day (storm: 100k), only business-impacting categories
per the v1.1 storm-mode rules reach S/4 — network chatter stays in
Sentryx/NOC. Leak/high-usage additionally fan out to SEW via Event Mesh
(`nnww/ami/alert/usage/v1`), not through S/4.

## 10. Deliberately Not Used (and why)

| Service family | Why out |
|---|---|
| `UtilitiesTimeSeriesCalculationERPBulkCreateRequest/Confirmation` (+ profile allocation `UtilitiesTimeSeriesERPMeasurementTaskAssignmentChangeRequest`) [ORA p120–127, p113] | Only needed when billing computes operands from MDUS interval data (TOU). NNWW bills on register reads; revisit only if a TOU water tariff appears |
| `MeasurementReadingERPBulkCreateRequest_In` [AMI p29] | **PM measuring points, not AMI** — a known confusion trap; namespace `PLM/Global2` |
| `UtilitiesDeviceERPSmartMeterTextBulkNotification_Out` | In-home display messaging — no water equivalent |
| Grid usage / deregulation services [AMI p207–239] | Regulated municipal water; no market communication |

## 11. SAP Configuration Prerequisites (verified set)

| # | Prerequisite | Cite |
|---|---|---|
| 1 | Business function set **`ISU_UTIL_1`** active | [AMI p36 et al.] |
| 2 | **`ISU_AMI_1`** (MR document create/cancel services) and **`ISU_AMI_2`** (MR result services) switched on | [AMI p83, p90] |
| 3 | Advanced metering system defined; devices/PoDs AMI-enabled; **PoD external ID sent** via the PoDAssignedNotification before reads can identify by PoD | [AMI p106–110] |
| 4 | Inbound proxies configured: `ISU_MRDRESULTCRTBLKRQ`, `ISU_CONNSTSREQSMCRTCO`, `ISU_DEVICESMREGEDNO`, `ISU_DEVICESMREGCRTCO`… | [AMI/SO per flow] |
| 5 | Outbound mapping BAdIs (spots `ISU_SPOT_SE_DEVICE`, `ISU_SPOT_SE_CONNSTSREQ`, `ISU_SPOT_SE_MRD`) where field mapping is customer-specific — in the selected design the device-spot implementation is **EN-01** (SMDS activity stamping, Addendum §4b) | [AMI per service] |
| 6 | **BAdI `ISU_AMI_SEND_MR` implemented** (**EN-07**) — without it corrected reads (AMI-11) never leave S/4 | [AMI p88] |
| 7 | **FEH active** (`ISU_SE_FEH_EXCEPTION`, **EN-02**; PPO processes MRDOC002, UDEV004/008) for the high-volume inbound flows | [AMI p69–71, p149] |
| 8 | Authorizations: `E_MR_DOC*` for reading documents; install/removal auth for device flows | [AMI p38, p85] |
| 9 | Trigger config: mass activity `EAMIDISCSEND01` for dunning-created valve orders; `REAMI_MANUAL_DISC_SEND` scheduled for manual-action sync; EC85/86/87 in the CSR toolkit | [AMI p130–135] |
| 10 | SAP Note **1359215** (ES technical prerequisites); field-level authority = the **Utilities Data Type Catalog** on help.sap.com | [AMI p2] |

## 12. Open Items — MUELLER To Supply

Everything Sentryx-facing above is the canonical model; before build,
Mueller must supply (per the interface guide §15 and v1.1's scope note):
production REST paths + JSON schemas per domain, authentication spec,
rate limits, webhook/callback contract for command status and endpoint
registration, the failure-code catalog (feeds the result-code and
advisor mappings), and the Newport News tenant configuration. Each maps
to a marked seam in this guide — the SAP side and the canonical layer do
not change when they arrive; only the Sentryx-facing adapter mappings do.

## 13. Document Set Position

```
E2E Integration Design v1.1      — processes, interfaces AMI-01..18, ops
THIS GUIDE                       — SAP standard services + structures per flow
Mueller Message/Interface Guide  — canonical Sentryx-facing model
RDM / Mi.Net Data Elements       — device-side data dictionary
Cockpit Adoption Guide v1.0      — operations layer on top
```

---

*End of document.*
