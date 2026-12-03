# -*- coding: utf-8 -*-
"""Figures for the NNWW SCv2 CRM-replacement + standard AMI solution document (matplotlib, no external deps)."""
import os, sys
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

OUT = sys.argv[1] if len(sys.argv) > 1 else "."
os.makedirs(OUT, exist_ok=True)

C_NEW = "#1F6FD0"; C_EXIST = "#2E8B57"; C_RETIRE = "#B03A2E"; C_EXT = "#7F8C8D"; C_BTP = "#F39C12"; C_TXT = "#1B2631"
FILL = {"new": "#EAF2FC", "exist": "#EAF6EE", "retire": "#FBECEA", "ext": "#F2F3F4", "btp": "#FEF5E7"}
EDGE = {"new": C_NEW, "exist": C_EXIST, "retire": C_RETIRE, "ext": C_EXT, "btp": C_BTP}


def box(ax, x, y, w, h, title, body="", kind="new", fs=8.5, tfs=9.5, lw=1.6, dashed=False):
    p = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.12",
                       fc=FILL[kind], ec=EDGE[kind], lw=lw, ls="--" if dashed else "-")
    ax.add_patch(p)
    ax.text(x + w / 2, y + h - 0.16, title, ha="center", va="top", fontsize=tfs, fontweight="bold", color=C_TXT, wrap=True)
    if body:
        ax.text(x + 0.12, y + h - 0.48, body, ha="left", va="top", fontsize=fs, color=C_TXT, linespacing=1.25)


def arrow(ax, x1, y1, x2, y2, color="#34495E", both=False, lw=1.3, ls="-", label=None, lx=None, ly=None, lfs=7):
    a = FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="<->" if both else "->", mutation_scale=11,
                        color=color, lw=lw, ls=ls, shrinkA=2, shrinkB=2)
    ax.add_patch(a)
    if label:
        ax.text(lx if lx is not None else (x1 + x2) / 2, ly if ly is not None else (y1 + y2) / 2 + 0.08,
                label, ha="center", va="bottom", fontsize=lfs, color=color,
                bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.9))


def legend(ax, x, y):
    items = [("new", "New in this program"), ("exist", "Existing, retained"), ("retire", "Retired / replaced"),
             ("btp", "SAP BTP (new)"), ("ext", "External / third party")]
    for i, (k, t) in enumerate(items):
        ax.add_patch(FancyBboxPatch((x + i * 2.55, y), 0.35, 0.22, boxstyle="round,pad=0.01", fc=FILL[k], ec=EDGE[k], lw=1.4))
        ax.text(x + i * 2.55 + 0.45, y + 0.11, t, va="center", fontsize=7.5, color=C_TXT)


# ---------------------------------------------------------------- Figure 1: target solution architecture
fig, ax = plt.subplots(figsize=(13.5, 8.2), dpi=180)
ax.set_xlim(0, 13.5); ax.set_ylim(0, 8.2); ax.axis("off")
ax.text(0.15, 8.0, "Figure 1 – Target solution architecture: SAP Service Cloud Version 2 front office, S/4HANA Utilities core, "
        "SAP Integration Suite, Mueller Sentryx AMI", fontsize=11, fontweight="bold", color=C_TXT, va="top")

# Channels row
box(ax, 0.2, 6.35, 2.2, 1.1, "Customers", "Phone / new IVR · SEW portal\n& mobile app · e-mail · chat ·\nwalk-in counter", "ext", fs=7.8)
box(ax, 2.6, 6.35, 2.3, 1.1, "Contact Center", "CSRs · billing · collections ·\nmetering · dispatch · finance", "exist", fs=7.8)
box(ax, 5.1, 6.35, 2.4, 1.1, "SAP Build Work Zone", "Single launchpad: SCv2, S/4 Fiori,\nBuild Process Automation,\nWalkMe in-app guidance", "btp", fs=7.8)
box(ax, 7.7, 6.35, 2.4, 1.1, "SAP CRM 7.0 (retired)", "IC WebClient, interaction\nrecords, CRM middleware\nqueues, CRM dashboards", "retire", fs=7.8)
box(ax, 10.3, 6.35, 3.0, 1.1, "Print & payments (external)", "Datamatx (bills, letters) · SEW\npayments gateway · Bank of\nAmerica Paymode · PromisePay", "ext", fs=7.8)

# Front office
box(ax, 0.2, 3.85, 4.7, 2.2, "SAP Service Cloud Version 2 + Utilities add-on",
    "• Agent Desktop, CTI widget, e-mail / chat channels\n"
    "• Customer Hub: BP, contract account, premise, contracts,\n   devices, reads, bills, payments, dunning, locks, alerts, BPEM\n"
    "• Cases (NNWW case types), routing, SLA, knowledge base\n"
    "• Move-in / move-out / transfer, service requests\n"
    "• AMI actions: meter status, on-demand read, disconnect,\n   reconnect (through the S/4 disconnection document)", "new", fs=7.8)

# Core
box(ax, 5.1, 3.85, 5.0, 2.2, "SAP S/4HANA Cloud Private Edition – Utilities",
    "• IS-U CCS: BP, contract account, contract, billing & invoicing,\n   FI-CA, dunning & disconnection documents, move-in/out, EDM\n"
    "• Standard AMI framework: AMS SENTRYX, ISU_AMI_1/2/5, SMDS,\n   meter reading services, connection status change, events\n"
    "• VEE (BRFplus ZEDM_VEE), BPEM, service orders (PM/CS), MM\n"
    "• Fiori launchpad: back-office apps and CSR fallback apps", "new", fs=7.8)

# Field & AMI
box(ax, 10.3, 4.95, 3.0, 1.1, "Clevest field mobile", "Service orders, water quality\nnotifications (RFC today →\nIntegration Suite later)", "exist", fs=7.6)
box(ax, 10.3, 3.85, 3.0, 1.0, "Cityworks · AME · GIS", "Work orders, NSI, inventory,\nTMD sync (existing interfaces)", "exist", fs=7.8)

# BTP integration
box(ax, 0.2, 1.75, 9.9, 1.55, "SAP Integration Suite (3 tenants: DEV / QA / PRD)",
    "Cloud Integration: SAP prepackaged SCv2-for-Utilities content (master data, contract account, premise) ·\n"
    "Sentryx AMI iFlows (device sync, reads, on-demand, valve commands, events) · Clevest, SEW, HRSD, JCSA,\n"
    "Datamatx, PromisePay, BoA, MUNIS flows (replace PI 7.5 and SFTP) · API Management: Sentryx-facing APIs,\n"
    "certificate & key rotation, throttling, emergency stop · Cloud Connector: principal propagation to S/4", "btp", fs=7.8)
box(ax, 10.3, 1.75, 3.0, 1.55, "SAP PI 7.5 · SFTP file drops", "Retired after cutover of\neach interface wave\n(dual-run per wave)", "retire", fs=7.8)

# AMI
box(ax, 0.2, 0.25, 4.7, 1.15, "Mueller Sentryx (AWS) + Mi.Net", "Head-end & MDM: 133,500 meters, 24 hourly reads/day,\n>120,000 remote valves, 34 collectors, ~100 repeaters,\n900 MHz LoRaWAN, NOC, interval history & analytics", "exist", fs=7.8)
box(ax, 5.1, 0.25, 5.0, 1.15, "Other counterparties", "HRSD, James City County (JCSA), York County (cutoffs, reads,\nBP data) · City Finance / MUNIS (refunds, debt set-off) · USPS ·\nUS Weather Service · new phone system / IVR · Confluence KPIs", "ext", fs=7.8)
box(ax, 10.3, 0.25, 3.0, 1.15, "SAP Datasphere / analytics", "Deferred (D17). Meanwhile Sentryx\nreports + S/4 CDS analytics +\nConfluence KPI extracts", "ext", fs=7.8, dashed=True)

# arrows
arrow(ax, 1.3, 6.35, 1.3, 6.05, C_EXT, label="portal / IVR", lx=1.3, ly=6.12)
arrow(ax, 3.7, 6.35, 3.7, 6.05, C_EXIST, label="agent desktop", lx=3.7, ly=6.12)
arrow(ax, 6.3, 6.35, 6.3, 6.05, C_BTP, label="Fiori / SSO", lx=6.3, ly=6.12)
arrow(ax, 4.9, 4.95, 5.1, 4.95, C_NEW, both=True)
ax.text(5.0, 3.62, "federated reads (isu_c4c_v2_*) + replicated BP / contract account / premise", ha="center", fontsize=6.8, color=C_NEW)
arrow(ax, 2.5, 3.85, 2.5, 3.3, C_BTP, both=True, label="SOAP / OData via Cloud Integration", lx=2.5, ly=3.45, lfs=6.8)
arrow(ax, 7.6, 3.85, 7.6, 3.3, C_BTP, both=True, label="AMI enterprise services (SOAP), Cloud Connector", lx=7.6, ly=3.45, lfs=6.8)
arrow(ax, 10.1, 5.5, 10.3, 5.5, C_EXIST, both=True)
arrow(ax, 10.1, 4.35, 10.3, 4.35, C_EXIST, both=True)
arrow(ax, 2.5, 1.75, 2.5, 1.4, C_BTP, both=True, label="Sentryx APIs (REST) · SFTP retired", lx=2.5, ly=1.5, lfs=6.8)
arrow(ax, 7.6, 1.75, 7.6, 1.4, C_BTP, both=True, label="APIs / files", lx=7.6, ly=1.5, lfs=6.8)
arrow(ax, 11.8, 6.35, 11.8, 6.05, C_EXT, both=True, label="bill / letter files, payments", lx=11.8, ly=6.12, lfs=6.8)
arrow(ax, 8.9, 6.35, 8.9, 6.05, C_RETIRE, ls="--")
legend(ax, 0.3, 7.55)
fig.savefig(os.path.join(OUT, "fig_target_architecture.png"), bbox_inches="tight", facecolor="white")
plt.close(fig)

# ---------------------------------------------------------------- Figure 2: SCv2 <-> S/4 integration pattern
fig, ax = plt.subplots(figsize=(13.0, 6.3), dpi=180)
ax.set_xlim(0, 13); ax.set_ylim(0, 6.3); ax.axis("off")
ax.text(0.15, 6.1, "Figure 2 – Service Cloud Version 2 ↔ S/4HANA Utilities: replicate the identifying objects, federate everything else",
        fontsize=11, fontweight="bold", color=C_TXT, va="top")
box(ax, 0.2, 1.0, 3.6, 4.6, "SAP Service Cloud Version 2", "", "new", tfs=9)
ax.text(0.35, 5.05, "Replicated (persisted in SCv2)", fontsize=8.5, fontweight="bold", color=C_NEW)
ax.text(0.35, 4.85, "• Individual customer / account (BP)\n• Contacts & BP relationships\n• Contract account (business agreement)\n• Connection object & premise\n• Point of delivery (PoD)\n• Extension fields (Z_ …)", fontsize=8, va="top", color=C_TXT, linespacing=1.3)
ax.text(0.35, 3.05, "Federated (read live from S/4)", fontsize=8.5, fontweight="bold", color=C_NEW)
ax.text(0.35, 2.85, "• Contracts, installations, devices, meter reads\n• Consumption, bills, invoices, open items\n• Dunning, locks, disconnection documents\n• Payments, installment / payment plans\n• Budget billing, security deposits\n• BPEM cases, alerts, correspondence history\n• AMI ping / device status", fontsize=8, va="top", color=C_TXT, linespacing=1.3)
ax.text(0.35, 1.15, "Owned by SCv2: interactions, cases, activities,\nknowledge, routing, SLA, channel history", fontsize=7.8, va="bottom", color=C_TXT, style="italic")

box(ax, 4.7, 1.0, 3.6, 4.6, "Integration Suite – Cloud Integration", "", "btp", tfs=9)
ax.text(4.85, 5.05, "Prepackaged content (copy & configure only)", fontsize=8, fontweight="bold", color=C_BTP)
ax.text(4.85, 4.85, "• SAP Service Cloud V2 for Utilities –\n   Master Data Integration with S/4HANA\n• … Contract Account Integration\n• … Premise Integration\n• Business Partner replication (MDI / SOAP)\n• Communication configurations: Premise, Move,\n   Common, Financials, Collections, Contract\n   Account, Master Data", fontsize=8, va="top", color=C_TXT, linespacing=1.3)
ax.text(4.85, 2.35, "Custom exits only (customExit = true):\n• NNWW extension-field mapping\n• Sewer / solid-waste (HRSD, Hampton) attributes\n• Hydrant meter, backflow, LCRR flags", fontsize=8, va="top", color=C_TXT, linespacing=1.3)
ax.text(4.85, 1.15, "Cloud Connector + principal propagation:\nthe agent's identity reaches S/4 (audit, SoD)", fontsize=7.8, va="bottom", color=C_TXT, style="italic")

box(ax, 9.2, 1.0, 3.6, 4.6, "SAP S/4HANA 2025 Utilities", "", "new", tfs=9)
ax.text(9.35, 5.05, "Outbound replication (SOAMANAGER)", fontsize=8, fontweight="bold", color=C_NEW)
ax.text(9.35, 4.85, "• UtilitiesPremiseConnectionObjectReplicateRequest_Out\n• ContractAccountBulkReplicateRequest_Out\n• UtilitiesPointOfDeliveryReplicateRequest_Out\n• UtilitiesPremisePointOfDeliveryRelationship\n   ReplicateRequest_Out\n• BP replication (bidirectional)", fontsize=7.6, va="top", color=C_TXT, linespacing=1.3)
ax.text(9.35, 3.05, "Inbound sync services (isu_c4c_v2_*)", fontsize=8, fontweight="bold", color=C_NEW)
ax.text(9.35, 2.85, "move_in · move_out · move · transfer_sec ·\nmeter_read · consumption · invoices · open_items ·\nmanual_posting · promise_to_pay · installment_plan ·\npayment_plan · budget_bill_plan · write_off · dunning ·\nreturns · locks · disconn_doc · alerts · bpem ·\ncorresp_hist_get · device · ami_ping · bp_security_dep", fontsize=7.4, va="top", color=C_TXT, linespacing=1.3)
ax.text(9.35, 1.15, "SAP Note 3253818 (service ↔ iFlow ↔ comm. config\ncrosswalk) · Note 3502558 (IS-UT 808 FPS1 features)", fontsize=7.6, va="bottom", color=C_TXT, style="italic")

arrow(ax, 3.8, 4.6, 4.7, 4.6, C_NEW, both=True, label="replication (async, WS-RM)", lfs=7.5)
arrow(ax, 3.8, 2.5, 4.7, 2.5, C_NEW, both=True, label="synchronous calls (HTTP)", lfs=7.5)
arrow(ax, 8.3, 4.6, 9.2, 4.6, C_NEW, both=True, label="SOAP / WS-RM", lfs=7.5)
arrow(ax, 8.3, 2.5, 9.2, 2.5, C_NEW, both=True, label="SOAP via Cloud Connector", lfs=7.5)
ax.text(6.5, 0.45, "Rule: one system of record per object. S/4HANA Utilities owns all utilities master and transactional data; SCv2 owns the interaction and the case.",
        ha="center", fontsize=8.5, color=C_TXT, style="italic")
fig.savefig(os.path.join(OUT, "fig_scv2_integration.png"), bbox_inches="tight", facecolor="white")
plt.close(fig)

# ---------------------------------------------------------------- Figure 3: AMI standard solution flows
fig, ax = plt.subplots(figsize=(13.0, 7.0), dpi=180)
ax.set_xlim(0, 13); ax.set_ylim(0, 7.0); ax.axis("off")
ax.text(0.15, 6.8, "Figure 3 – SAP standard AMI solution at NNWW: the six flows that replace the AMI-BR3 custom tools and file interfaces",
        fontsize=11, fontweight="bold", color=C_TXT, va="top")
box(ax, 0.2, 0.4, 3.3, 5.9, "SAP S/4HANA Utilities", "", "new")
box(ax, 5.0, 0.4, 3.0, 5.9, "SAP Integration Suite", "", "btp")
box(ax, 9.7, 0.4, 3.1, 5.9, "Mueller Sentryx / Mi.Net", "", "exist")
flows = [
    (5.0, "F1 Master data sync (SMDS)", "EAMISMDS / EAMISYNC →\nReplicationBulkRequest_Out", "device sync iFlow\n(upsert, crosswalk)", "Installation API\n(meter, endpoint, SP)", True),
    (4.15, "F4 Daily reads 06:00 & bill-cycle", "MeterReadingDocumentERP\nResultBulkCreateRequest_In", "reads iFlow, FEH,\nsplit & idempotency", "Reads export / API\n(MNRR, hourly stays)", False),
    (3.3, "F5 On-demand read (CSR from SCv2)", "SmartMeterMeterReadingDocument\nERPBulkCreateRequest_Out", "on-demand iFlow\n(correlation, timeout)", "On-demand read\ncommand", True),
    (2.45, "F6 Remote disconnect / reconnect", "Disconnection doc EC85/86, dunning,\nmove-in/out → ConnectionStatus\nChangeRequestERPCreateRequest_Out", "valve command iFlow\n(guards, UNKNOWN,\nstatus query)", "Valve close / open\n(category 1 / 2)", True),
    (1.6, "F7 Device status query", "Device status request", "status iFlow", "Meter / valve status", True),
    (0.75, "F8 Meter events & alerts", "UtilitiesSmartMeterEventERP\nBulkCreateRequest_In → ZEDM_VEE_EVENT\n→ BRFplus → BPEM / SCv2 case", "events iFlow\n(06:00 batch, storm filter)", "Alarms / events\n(leak, tamper, no-flow)", False),
]
for y, name, s4, btp, sx, out in flows:
    ax.text(1.85, y + 0.62, name, ha="center", fontsize=8.3, fontweight="bold", color=C_TXT)
    ax.text(1.85, y + 0.48, s4, ha="center", va="top", fontsize=6.9, color=C_TXT, linespacing=1.2)
    ax.text(6.5, y + 0.45, btp, ha="center", va="top", fontsize=7.2, color=C_TXT, linespacing=1.2)
    ax.text(11.25, y + 0.45, sx, ha="center", va="top", fontsize=7.2, color=C_TXT, linespacing=1.2)
    if out:
        arrow(ax, 3.5, y + 0.3, 5.0, y + 0.3, C_NEW, both=True)
        arrow(ax, 8.0, y + 0.3, 9.7, y + 0.3, C_BTP, both=True)
    else:
        arrow(ax, 9.7, y + 0.3, 8.0, y + 0.3, C_BTP)
        arrow(ax, 5.0, y + 0.3, 3.5, y + 0.3, C_NEW)
ax.text(6.5, 0.15, "Interval data (24 hourly reads/day, 1.17 billion rows/yr) stays in Sentryx (decision D-1 / D3). SAP receives register reads, events and command results only.",
        ha="center", fontsize=8.3, color=C_TXT, style="italic")
fig.savefig(os.path.join(OUT, "fig_ami_flows.png"), bbox_inches="tight", facecolor="white")
plt.close(fig)

# ---------------------------------------------------------------- Figure 4: roadmap
fig, ax = plt.subplots(figsize=(13.0, 5.6), dpi=180)
ax.set_xlim(0, 13); ax.set_ylim(0, 5.6); ax.axis("off")
ax.text(0.15, 5.4, "Figure 4 – Program roadmap (15 months to go-live, then up to 6 months hypercare per RFP §8)", fontsize=11, fontweight="bold", color=C_TXT, va="top")
months = 15
x0, x1 = 2.9, 12.7
mw = (x1 - x0) / months
for m in range(months):
    ax.add_patch(FancyBboxPatch((x0 + m * mw, 4.55), mw, 0.35, boxstyle="square,pad=0", fc="#F8F9F9" if m % 2 else "#EAECEE", ec="#BDC3C7", lw=0.6))
    ax.text(x0 + m * mw + mw / 2, 4.72, f"M{m+1}", ha="center", va="center", fontsize=7.2, color=C_TXT)
rows = [
    ("Program mobilisation, governance, transition from incumbent", 0, 2, "ext"),
    ("Phase 0: fit-to-standard, RICEFW disposition, data-quality pre-project, Mueller API contract", 0, 3, "new"),
    ("S/4HANA Cloud Private Edition build: conversion / selective transition, MM, IS-U regression", 2, 9, "new"),
    ("SCv2 foundation: tenant, IdP, roles, Customer Hub, prepackaged integration, case model", 2, 7, "new"),
    ("SCv2 waves: cases & interactions → move-in/out → financials & collections → AMI actions", 6, 11, "new"),
    ("AMI foundation: ISU_AMI_1/2/5, AMS SENTRYX, crosswalk, SMDS initial load (waves 1)", 3, 8, "btp"),
    ("AMI waves 2–5: reads parallel run (2 billing cycles) → events → on-demand → valve commands", 8, 13, "btp"),
    ("Integration Suite build: SCv2 content, Sentryx, Clevest, SEW, HRSD/JCSA, Datamatx, payments", 3, 11, "btp"),
    ("Testing: SIT cycles, UAT, performance, regression, mock cutovers; blue-green CRM parallel run", 9, 14, "exist"),
    ("Cutover & go-live (M15); CRM 7.0 / PI 7.5 decommission after two clean billing cycles", 13, 15, "retire"),
]
for i, (t, a, b, k) in enumerate(rows):
    y = 4.1 - i * 0.4
    ax.text(2.8, y + 0.13, t, ha="right", va="center", fontsize=7.2, color=C_TXT)
    ax.add_patch(FancyBboxPatch((x0 + a * mw, y), (b - a) * mw, 0.26, boxstyle="round,pad=0.01,rounding_size=0.05", fc=FILL[k], ec=EDGE[k], lw=1.2))
ax.text(x0 + 15 * mw, 0.08, "Hypercare up to 6 months →", ha="right", fontsize=7.5, color=C_RETIRE)
fig.savefig(os.path.join(OUT, "fig_roadmap.png"), bbox_inches="tight", facecolor="white")
plt.close(fig)
print("figures written to", OUT)
