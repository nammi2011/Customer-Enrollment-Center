# -*- coding: utf-8 -*-
"""NNWW AMI – basic configuration model (CDD-A01, plus status sets for CDD-A03 / CDD-A04).

Built on the SAP standard AMI configuration model as documented with SAP screens in a reference AMI solution design
specification (release-2 AMI legacy integration) and SAP Help S/4HANA 2023 AMI. Reference used for the model only –
no client values. Applied by nnww_ami_sap_alignment.apply().
"""
SRC_SDS = "Reference AMI solution design specification (SAP AMI screens: device category, device AMI data, capabilities, disconnection order, MR document)"
SRC_S4 = "SAP Help: SAP S/4HANA 2023 – Advanced Metering Infrastructure"

CAPABILITIES = [  # SAP standard capability, NNWW use
    ("1", "Remote disconnection", "Used – valve close (AMI-BPD-03)"),
    ("2", "Remote reconnection", "Used – valve open (AMI-BPD-03)"),
    ("3", "Remote meter reading", "Used – midnight and bill-cycle reads (AMI-BPD-02)"),
    ("4", "Manual meter reading with AMS", "Not used – SAP treats it like capability 3 and still sends a read request to the MDUS; field-read meters must not carry it"),
    ("5", "On-demand meter reading", "Used – CSR and move reads (A2.4)"),
    ("6", "On-demand status request", "Used – operational state / ping (A5.6)"),
    ("7", "Receive messages", "Not used – water endpoints have no display"),
]
AMS = [  # AMS, description, capabilities relevant for the AMS
    ("SENTRYX", "Mueller Sentryx via SAP Integration Suite (all AMI meters)", "1, 2, 3, 5, 6"),
    ("MANUAL", "Non-communicating / legacy meters – no MDUS messages [confirm need]", "none"),
]
AMCG = [  # capability group, description, capabilities, device categories
    ("W10", "WATER_RDM – water meter with remote-disconnect valve", "1, 2, 3, 5, 6", "Mueller meters with integrated valve and node"),
    ("W20", "WATER_RD – water meter without valve", "3, 5, 6", "Mueller encoder meters with node, no valve"),
    ("W30", "WATER_CELL – cellular endpoint", "3, 5, 6 [+1, 2 if the valve model is cellular – confirm]", "Cellular-node meters"),
]
ACT_GROUPS = [  # activation group, active capabilities, used for
    ("W1N", "3, 5, 6 (reads and status only)", "NNWW_NEW – newly installed or exchanged meter until the endpoint is registered and the valve commissioned, no valve commands"),
    ("W1S", "1, 2, 3, 5, 6", "NNWW_STD – commissioned AMI meter (default after commissioning)"),
    ("W1C", "2, 3, 5, 6 (no remote disconnection)", "NNWW_NOCUT – protected / medical-need customers, valve failed or under investigation, disputed accounts"),
]
DEVICE_STATUS = [("CONN", "Not disconnected"), ("DISR", "Disconnection requested"), ("DISC", "Disconnected"), ("RECR", "Reconnection requested")]
DISC_ORDER_STATUS = [  # SAP standard status of disconnection / reconnection order (confirm values in the target release)
    ("00", "To be confirmed"), ("01", "Remote disconnection cancellation to be requested"), ("02", "Remote disconnection cancellation requested"),
    ("03", "Remote disconnection cancellation executed"), ("04", "Remote disconnection cancellation failed"), ("05", "Remote reconnection cancellation to be requested"),
    ("06", "Remote reconnection cancellation requested"), ("07", "Remote reconnection cancellation executed"), ("08", "Remote reconnection cancellation failed"),
    ("10", "Confirmed: disconnection completed"), ("11", "Remote disconnection confirmed"), ("12", "Remote disconnection failed"), ("13", "Remote disconnection to be requested"),
    ("15", "Confirmed: nobody reached"), ("16", "Confirmed: technical access not possible"), ("17", "Confirmed: access denied"), ("18", "Confirmed: disconnection interrupted"),
    ("20", "Confirmed: reconnection completed"), ("21", "Remote reconnection confirmed"), ("22", "Remote reconnection failed"), ("23", "Remote reconnection to be requested"),
    ("25", "Confirmed: reconnection not completed"), ("26", "Remote disconnection requested"), ("27", "Remote disconnection executed"), ("28", "Remote reconnection requested"),
    ("29", "Remote reconnection executed"),
]
MR_TRANSFER_STATUS = [  # AMI transfer status on the MR document (texts as shown on SAP screens; confirm codes in the target release)
    ("MRRC", "Meter reading request created"), ("MRRS", "Meter reading request sent"), ("SMRC", "Send MR request confirmed"), ("RMRC", "Receipt of MR confirmed"),
    ("MRRE", "MR received / request sent with errors"), ("REVS", "Reversal of MR request sent"), ("RMRE", "Reversal of MR request sent with errors"),
    ("MRBC", "Meter reading by customer"), ("MRBE", "Meter reading by entry"), ("—", "MR request suppressed"),
]


def cdd_a01(REF_S4, R):
    caps = "; ".join(f"Capability {c[0]} {c[1]} – {c[2]}" for c in CAPABILITIES)
    return [
        ("Activate AMI business functions", "SFW5",
         "ISU_UTIL_1 (Utilities business function set); ISU_AMI_1 remote MR; ISU_AMI_2 monitoring, operational state, automatic disconnect / reconnect; ISU_AMI_4A send MR results; "
         "ISU_AMI_4B activation groups; ISU_AMI_5 with switch ISU_AMI_5_SMDS; switch ISU_AMI_4_DIS (manual disconnect notification); ISU_AMI_3 not activated (no interval data, D3)", REF_S4),
        ("How AMI capabilities work (design rule)", "Device → AMI Data tab",
         "Every AMI device carries an AMS and a capability group (AMCG); SAP shows each capability with an AMS-relevant and an AMCG-relevant flag; "
         "a capability is operational (shown green) only if it is relevant for BOTH the AMS and the AMCG – and active in the device's activation group; "
         "the AMS says what the head-end can do, the AMCG what the meter can do, the activation group what NNWW allows", SRC_SDS),
        ("SAP standard AMI capabilities", "SPRO › SAP Utilities › Advanced Metering Infrastructure › Basic Settings › Define Advanced Meter Capabilities", caps, SRC_SDS),
        ("Define advanced metering systems (AMS) and AMS capabilities", "SPRO › … › Basic Settings (advanced metering systems)",
         "; ".join(f"AMS {a[0]} – {a[1]} – capabilities {a[2]}" for a in AMS) + "; the AMS is the routing key sent in every service (UtilitiesAdvancedMeteringSystemID)", REF_S4),
        ("AMS determination group", "SPRO › … › Basic Settings (AMS determination)",
         "Determination group SX → AMS SENTRYX (default for all Mueller AMI device categories); determination group MN → AMS MANUAL [confirm]", SRC_SDS),
        ("Define capability groups (AMCG) and AMCG determination groups", "SPRO › … › Basic Settings › Define Advanced Meter Capabilities",
         "; ".join(f"AMCG {g[0]} – {g[1]} – capabilities {g[2]} – for {g[3]}" for g in AMCG) + "; one AMCG determination group per AMCG, assigned on the device category", SRC_SDS),
        ("Resulting operational capabilities (AMS ∩ AMCG)", "Check on the device AMI Data tab",
         "SENTRYX + W10 → 1, 2, 3, 5, 6 operational (valve commands, reads, on-demand, status); SENTRYX + W20 → 3, 5, 6 (no valve); SENTRYX + W30 → 3, 5, 6; MANUAL + any → none (no MDUS messages)", SRC_SDS),
        ("Device category AMI Data tab", "Device category maintenance (Device Management › Technical Data › Device Category)",
         "Advanced Meter = '2 Advanced Meter' (must be set before the determination groups can be entered); AMS determination group SX; AMCG determination group W10 / W20 / W30 by meter model; "
         "message attribute determination group blank (capability 7 not used); maintained for every Mueller water meter category", SRC_SDS),
        ("Define activation groups for AMI capabilities", "SPRO › … › Basic Settings › Define Activation Groups for AMI Capabilities",
         "; ".join(f"Activation group {a[0]} ({a[2].split(' – ')[0]}) – active capabilities {a[1]} – {a[2].split(' – ', 1)[1]}" for a in ACT_GROUPS) +
         "; lifecycle: install or exchange sets W1N; commissioning (registration received and valve test passed) promotes to W1S; an exchange at a location already commissioned keeps W1S; "
         "protected premises get W1C; the activation group is SAP-internal and never sent to Sentryx", SRC_SDS),
        ("Activation group assignment", "BAdI ISU_AMI_DM (AM-E03); transaction EAMICAG",
         "Default W1N on create / install / replace, W1S on exchange at a commissioned location, W1C for protected premises; promotion to W1S after commissioning by EAMICAG "
         "(report REAMI_FILL_AMICAG_IN_DEV, ISU_AMI_4B) – log in SLG1 IUAMI_SYNC / SYNC_AMICAG; single change by Z_AMI_SUPERVISOR", REF_S4),
        ("Device AMI status and active flag", "Device (IS data / AMI Data)",
         "AMI device status: " + "; ".join(f"{s[0]} {s[1]}" for s in DEVICE_STATUS) + "; 'Advanced meter active' is set when the device is installed; both are standard – no configuration beyond the activation group", SRC_SDS),
        ("Equipment, info record, master data templates, installation", "IQ01 / EG01, info record, MDT DEVICE_TECH_INSTALL / DEVICE_INFO, EG31 / EG34",
         "AMS and AMCG default from the device category and can be overwritten at creation, installation or replacement (restricted to Z_MD_AMI); master data templates carry AMS, AMCG and activation group", SRC_SDS),
        ("Define status codes (operational state)", "SPRO › … › Basic Settings › Define Status Codes", "Operational state codes Unknown / Inactive / Active mapped from Sentryx endpoint states", REF_S4),
        ("Selection criteria for AMI monitoring", "SPRO › … › Utilities › Define Selection Criteria for Monitoring; EAMIMON01",
         "Object types device, device location, measurement task, disconnection document, MR document; AMI Monitoring reachable from the device (Extras › AMI Monitoring) showing every message with action and processing status", SRC_SDS),
        ("Implement SAP notes", "SNOTE", "SAP Note 1754249 (FAQ AMI integration with MDUS) reviewed; AMI notes per target release [confirm list with Basis]", "SAP notes"),
    ]


def apply_basic(M, CONFIG, R):
    C = {c[0]: c for c in CONFIG}
    keep = [a for a in C["CDD-A01"][4] if a[0] in ("AMI register groups", "Define external VEE codes", "Number ranges")]
    C["CDD-A01"][4][:] = cdd_a01(R.SRC_S4, R) + keep
    a04 = C["CDD-A04"][4]
    extra04 = [
        ("Remote options on the disconnection order", "EC85 / EC86 (disconnection document)",
         "Request immediate remote disconnection; request future remote disconnection (agreed date / time); queue the request (save – sent by EAMIDISCSEND01); "
         "'Remotely disconnectable' flag on the object is set from the meter and AMS capabilities (capability 1 / 2 operational); 'Notification required' flag controlled by the processing variant", SRC_SDS),
        ("Status of disconnection / reconnection order", "Standard status values (confirm in target release)", "; ".join(f"{s[0]} {s[1]}" for s in DISC_ORDER_STATUS), SRC_SDS),
    ]
    for a in extra04:
        if a not in a04:
            a04.insert(0, a)
    a03 = C["CDD-A03"][4]
    extra03 = [
        ("AMI fields on the MR document", "MR document (EL20 / EL28 display)", "AMS system, transfer date, transfer time and transfer status per MR document; statuses: "
         + "; ".join(f"{s[0]} {s[1]}" for s in MR_TRANSFER_STATUS), SRC_SDS),
        ("MR monitoring selections for AMI", "EL31 Monitoring of Meter Reading Data", "Additional selections AMS system, transfer status, transfer date and time for AMI MR documents", SRC_SDS),
        ("Mass download of MR orders", "EL35 / EL16 (mass MR order download)", "Triggers the MR document bulk create request to Sentryx for the billing process; the bulk service is also used when a meter has more than one register", SRC_SDS),
    ]
    for a in extra03:
        if a not in a03:
            a03.insert(0, a)
    # device and disconnection facts in the SAP reference data
    R.DEVICE_FACTS.extend([
        ("Operational capability", "A capability is operational only if relevant for both the AMS and the AMCG (green on the AMI Data tab) and active in the activation group", SRC_SDS),
        ("Capability 4", "Manual meter reading with AMS is treated like remote meter reading and still requests a read from the MDUS – not for field-read meters", SRC_SDS),
        ("AMI device status", "CONN not disconnected, DISR disconnection requested, DISC disconnected, RECR reconnection requested; advanced meter becomes active at installation", SRC_SDS),
    ])
    R.DISC_FACTS.append(("Order status values", "Standard remote statuses include 13 to be requested, 26 requested, 27 executed, 12 failed, 23 / 28 / 29 reconnection, 01–08 cancellation – full list in CDD-A04", SRC_SDS))
    R.MR_FACTS.append(("Transfer status", "MR documents carry AMS, transfer date / time and transfer status (e.g. request created, sent, confirmed, received with errors); EL31 selects by them", SRC_SDS))
    R.SAP_REFS.append(("Reference AMI solution design specification – SAP AMI screens", "Capability model, device AMI data, disconnection order and MR document statuses"))
    S = M.SPEC["AM-E03"]
    S["logic"] = ["AMS SENTRYX and capability group W10 / W20 / W30 from the device-category determination groups (configuration, no code)",
                  "ISU_AMI_DM: activation group W1N on create / install / replace; W1S on exchange at a commissioned location; W1C for protected premises",
                  "Commissioning job: registration received + valve test passed → EAMICAG promotes W1N to W1S",
                  "ISU_AMI_DEVICE_MDE: NNWW rules on which services are called on each trigger (SMDS replaces most)"]
    S["open"] = ["Commissioning criteria (registration + valve test)", "Protected-premise flag source"]
    M.AMI_BASIC = dict(CAPABILITIES=CAPABILITIES, AMS=AMS, AMCG=AMCG, ACT_GROUPS=ACT_GROUPS, DEVICE_STATUS=DEVICE_STATUS, DISC_ORDER_STATUS=DISC_ORDER_STATUS, MR_TRANSFER_STATUS=MR_TRANSFER_STATUS)
