# -*- coding: utf-8 -*-
"""NNWW AMI – remote disconnection operating model and reconciliation categories.

Design patterns taken from earlier AMI remote-disconnect programmes (reference only; nothing client-specific) and
adapted to water: valve instead of switch, freeze / heat rules, table-driven slots and limits.
Applied by nnww_ami_sap_alignment.apply().
"""
RCD_MODEL = [  # (topic, NNWW design, configurable object)
    ("Two-part eligibility gate", "Remote only when the device is valve-capable (capability group W10 (WATER_RDM) and activation group W1S – capabilities 1 / 2 operational) AND the disconnection reason is on the remote-eligible list; "
     "a remote reconnect only when the disconnect was remote – field or tamper cut-offs reconnect in the field; protected customers use activation group W1C (no remote disconnection)", "ZAMI_RCD_REASON (eligible reasons), activation groups"),
    ("Dispatch by agreed date / time", "Orders are sent only when their agreed date / time is reached: same-day orders = creation time, future orders = 08:00; remote non-payment orders use a 1-day lead on a dedicated factory calendar",
     "Processing variant DUNN offsets; factory calendar NW_RCD"),
    ("Daily limit and cut-off time", "A daily disconnection limit (0 = no disconnections, e.g. freeze or heat advisory) and a cut-off time (e.g. 14:00) protect the contact centre and give customers time to pay the same day; "
     "orders over the limit or after the cut-off move to the next working day", "ZAMI_RCD_LIMIT, ZAMI_RCD_CUTOFF"),
    ("Time slots", "A slotting step spreads eligible orders evenly over table-driven 30-minute slots (all objects of one document together); each slot has its own EAMIDISCSEND01 variant and a final retry slot; "
     "the slot count is table-driven, never hard-coded", "ZAMI_RCD_SLOT"),
    ("Weather and holiday protection", "Before 07:00 a weather check (freeze / heat thresholds per service area) and the holiday / moratorium calendar re-date matching orders to the next eligible business day; "
     "no disconnections on the day before a holiday; exceptions logged and reported to Collections", "ZAMI_RCD_WEATHER (thresholds), moratorium calendar, weather feed [source to confirm]"),
    ("Payment during the process", "A payment that clears the disconnection amount cancels a pending or in-flight disconnection (cancellation request) or creates a reconnection order for today; "
     "reconnection runs 24 × 7 every 15 minutes; failures are logged for next-morning review", "Dunning / payment integration; EAMIDISCSEND01 reconnection variant"),
    ("Cancellation", "Separate cancellation request / confirmation (cancellation requested, cancellation failed) for payments, move-date changes and reversals; paired turn-off / turn-on on the same premise are not sent",
     "Connection status cancellation services"),
    ("Completion reads", "Every remote disconnection and reconnection requests a meter read from Sentryx; completion waits for the read with an hourly retry and a limit (1 day disconnect / move-in, 2 days move-out), "
     "then a work item; read times per reason are staggered so two reads never share a timestamp (e.g. 23:56 disconnect, 23:57 reconnect, 23:58 move-out)", "Processing variant MR request; read-time rules"),
    ("Monitoring and retry", "A monitor runs 15 minutes after each slot: in-flight orders older than the age limit and failed orders; below the volume threshold (e.g. 100) orders are reset to 'to be requested' for the retry slot, "
     "above it AMI operations is alerted (system problem – no automatic retry); after the final retry a Clevest order carries the failure reason", "ZAMI_RCD_MONITOR (age limit, threshold)"),
    ("Retrigger and lookup tools", "A retrigger function resets in-flight / failed orders in bulk (non-payment: failed only; all types: in-flight); lookup by correlation id traces an order across S/4, "
     "Integration Suite and Sentryx", "AMI cockpit (AM-X02)"),
    ("Exceptions report", "Daily report: failed (last 3 weeks), in-flight, completed, pending (document + 5 days not triggered, disconnect pending, reconnect not triggered); a customer contact is logged for each remote failure",
     "AM-R01 / AM-X02"),
    ("Fees", "Remote disconnection / reconnection fees configured separately from field fees and posted on completion", "Charges configuration"),
    ("Pitfalls designed out", "Immediate orders wait until linked to the document before the eligibility check; open disconnection documents block device removal / exchange – reverse or complete them first; "
     "stuck documents (reconnected but not completed, cancelled disconnect with pending reconnect) are found by the exceptions report and worked from a pending-disconnection worklist", "AM-E07, AM-R01"),
]
RECON_CATEGORIES = [
    ("00", "No mismatch", "—"), ("11", "Register / measurement task differs", "Register change → SMDS resend"),
    ("22", "Register ids differ after an unlike meter exchange", "Realign registers; always a new measurement task on an unlike exchange"),
    ("55", "Invalid register-group / rate combination", "Master data correction"), ("77", "Serial number mismatch", "Crosswalk correction"),
    ("88", "Location / installation not matching", "Trigger replication (EAMISYNC for the device)"), ("99", "Device in Sentryx not in S/4", "Investigate; retire in Sentryx or create in S/4"),
    ("VS", "Valve state mismatch (S/4 disconnected vs Sentryx open or vice versa)", "Priority-1 case; command hold"), ("RA", "Retired in S/4 but active in Sentryx", "Cancellation request"),
]
RCD_CONFIG = [
    ("Remote-eligible disconnection reasons", "Custom table ZAMI_RCD_REASON", "DUNN, MOVE, CUST eligible; EMRG field only [confirm]", "Design pattern"),
    ("Daily limit, cut-off time, slots, monitor thresholds", "Custom tables ZAMI_RCD_LIMIT / _CUTOFF / _SLOT / _MONITOR",
     "Limit per day (0 = none), cut-off 14:00, 12 slots of 30 min 08:00–14:00 with a final retry slot, in-flight age limit 60 min, retry threshold 100", "Design pattern"),
    ("Weather thresholds and service-area mapping", "Custom table ZAMI_RCD_WEATHER", "Freeze ≤ 32 °F forecast, heat advisory; service-area mapping for all premises; feed source [confirm]", "Design pattern"),
    ("Factory calendar", "SCAL", "NW_RCD – working days for remote disconnection (no weekends, holidays or days before holidays)", "Design pattern"),
    ("Fees", "Charges / charge schedule", "Remote reconnection fee separate from field reconnection fee [NNWW tariff to confirm]", "Design pattern"),
]


def apply_rcd(M, CONFIG):
    C = {c[0]: c for c in CONFIG}
    for a in RCD_CONFIG:
        if a not in C["CDD-A04"][4]:
            C["CDD-A04"][4].append(a)
    rt = ("Read times per MR reason", "MR reason settings / MR order creation", "Staggered times so disconnect, reconnect and move-out reads on the same day never share a timestamp (e.g. 23:56 / 23:57 / 23:58)",
          "SAP standard behaviour (one read per timestamp)")
    if rt not in C["CDD-A03"][4]:
        C["CDD-A03"][4].append(rt)
    P, F, S, D = M.PROC, M.FLOWS, M.SPEC, M.DEVS
    p = P["A3.1"]
    P["A3.1"] = (p[0], p[1], p[2], p[3] + "; eligibility gate, daily limit, cut-off time, weather / holiday re-dating and 30-minute send slots (AM-E07)", p[4], p[5])
    F["A3.1"] = [("S", "Dunning activity: document DUNN, order, work item"), ("A", "Notification specialist informs customer; work item closed"), ("S", "Eligibility, limit, cut-off, weather / holiday (AM-E07)"),
                 ("S", "Slotting; approval / hold check (AM-W01)"), ("S", "EAMIDISCSEND01 per slot (status 26)"), ("I", "Command → Sentryx Device Control (idempotent)"), ("P", "Valve closed; result + read"),
                 ("S", "Confirmation: status 27; fee; monitor + retry slot")]
    for pid, text in (("A3.3", "Payment clearing the amount cancels a pending disconnection or creates a reconnection order for today; remote reconnection only when the disconnect was remote; "
                               "reconnection send every 15 minutes 24 × 7; remote reconnection fee; document completed"),
                      ("A3.5", "EAMIDISCRESCH01 and the weather / holiday / cut-off re-dating; cancellation request and confirmation for payments, move-date changes and reversals; "
                               "cancellation race handled by an immediate reconnect"),
                      ("A3.6", "Monitor 15 minutes after each slot; failures below the threshold reset for the retry slot, above it alert AMI operations; after the final retry an automatic Clevest "
                               "service order carries the failure reason; completion updates the document and Sentryx is notified (manual notification service)")):
        q = P[pid]
        P[pid] = (q[0], q[1], q[2], text, q[4], q[5])
    e7 = S["AM-E07"]
    e7["logic"] = ["Eligibility gate: valve-capable device (capability + activation group) AND remote-eligible reason; remote reconnect only after a remote disconnect",
                   "Protected customer, open arrangement, notice complete, command hold", "Daily limit and cut-off time; orders over the limit / after cut-off re-dated to the next working day",
                   "Weather (freeze / heat) and holiday / moratorium re-dating before 07:00", "Slotting into table-driven 30-minute slots with a final retry slot", "Route non-eligible orders to Clevest"]
    e7["open"] = ["Protected-customer flags and moratorium calendar", "Weather feed and thresholds", "Daily limit, cut-off time and slot count"]
    d = D["AM-E07"]
    D["AM-E07"] = ("AM-E07", "E", "Remote disconnection eligibility, volume control and weather protection", d[3] + "; daily limit, cut-off time, send slots, weather / holiday re-dating",
                   d[4] + " + custom tables ZAMI_RCD_*", "High", d[6], d[7])
    w1 = S["AM-W01"]
    w1["logic"] = w1["logic"] + ["Monitor 15 minutes after each slot: in-flight beyond the age limit and failed orders; reset below the threshold, alert above it", "Retrigger function and lookup by correlation id"]
    S["AM-X01"]["logic"] = ["Expose SAP inventory via OData", "Assign mismatch categories 00, 11, 22, 55, 77, 88, 99 plus valve state (VS) and retired-active (RA)",
                            "Post BPEM cases and trigger corrective services (register change, replication, cancellation)"]
    S["AM-R01"]["logic"] = S["AM-R01"]["logic"] + ["Daily remote-disconnection exceptions report: failed, in-flight, completed, pending (document + 5 days)"]
    M.PLAN["AM-E07"] = (6, 8, "AMI S/4 team", (2, 6, 0, 0, 2, 2), False)
    for k, (a, e) in {"AM-R01": (9, 9), "AM-X02": (8, 9), "AM-E08": (6, 7), "AM-W01": (6, 8)}.items():   # levelling after the AM-E07 increase
        b = M.PLAN[k]; M.PLAN[k] = (a, e, b[2], b[3], b[4])
    M.RCD_MODEL, M.RECON_CATEGORIES = RCD_MODEL, RECON_CATEGORIES
    M.E2E += [("AE2E-15", "Daily limit, cut-off and weather re-dating", "AMI-BPD-03", "S/4", "Freeze forecast → orders re-dated; limit reached → next day; after cut-off → next day", "High"),
              ("AE2E-16", "Payment during an in-flight disconnection", "AMI-BPD-03", "S/4, Integration Suite, Sentryx", "Order requested → payment → cancellation request, or immediate reconnect if already executed", "Critical")]
