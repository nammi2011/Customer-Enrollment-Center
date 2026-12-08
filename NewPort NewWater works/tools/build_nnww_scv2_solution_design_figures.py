# -*- coding: utf-8 -*-
"""Figures for the NNWW Service Cloud V2 Solution Design (business processes, developments, integration).

Usage: python build_nnww_scv2_solution_design_figures.py [out_dir]
"""
import os, sys
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, ("Solution Design" if os.path.isdir(os.path.join(ROOT, "Solution Design")) else "1-solution-design"), "Service Cloud", "figures_scv2")
os.makedirs(OUT, exist_ok=True)

TXT = "#1C1F1D"
KIND = {  # fill, edge
    "scv2": ("#E8F4EC", "#1B8A4C"),
    "s4": ("#E6EEF7", "#2F5F8F"),
    "btp": ("#FDF3E3", "#C07A12"),
    "ext": ("#F1F2F1", "#6B716D"),
    "retire": ("#FBECEA", "#B03A2E"),
    "new": ("#F3F8E8", "#6E9F2A"),
}


def box(ax, x, y, w, h, title, body="", kind="ext", fs=8, tfs=9.5, dashed=False):
    fc, ec = KIND[kind]
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.1",
                                fc=fc, ec=ec, lw=1.6, ls="--" if dashed else "-"))
    ax.text(x + w / 2, y + h - 0.12, title, ha="center", va="top", fontsize=tfs, fontweight="bold", color=TXT)
    if body:
        ax.text(x + 0.12, y + h - 0.45, body, ha="left", va="top", fontsize=fs, color=TXT, linespacing=1.3)


def arrow(ax, x1, y1, x2, y2, color="#3D4A42", both=False, lw=1.3, ls="-", label=None, lx=None, ly=None, lfs=7):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="<->" if both else "->", mutation_scale=11,
                                 color=color, lw=lw, ls=ls, shrinkA=2, shrinkB=2))
    if label:
        ax.text(lx if lx is not None else (x1 + x2) / 2, ly if ly is not None else (y1 + y2) / 2, label,
                ha="center", va="center", fontsize=lfs, color=color,
                bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.95))


def legend(ax, x, y, items, step=2.6):
    for i, (k, t) in enumerate(items):
        fc, ec = KIND[k]
        ax.add_patch(FancyBboxPatch((x + i * step, y), 0.32, 0.2, boxstyle="round,pad=0.01", fc=fc, ec=ec, lw=1.4,
                                    ls="--" if k == "retire" else "-"))
        ax.text(x + i * step + 0.42, y + 0.1, t, va="center", fontsize=7.5, color=TXT)


for NOAMI, SUF in ((False, ""), (True, "_svc")):      # _svc = Service Cloud V2 scope only (no AMI / MDUS)
    T = (lambda a, b: b) if NOAMI else (lambda a, b: a)
    # ---------------------------------------------------------------- Figure 1: end-to-end landscape
    fig, ax = plt.subplots(figsize=(16, 9.0), dpi=170)
    ax.set_xlim(0, 16); ax.set_ylim(1.4, 10.4); ax.axis("off")
    ax.text(0.2, 10.25, "Figure 1 – NNWW target landscape: SAP Service Cloud Version 2 front office, S/4HANA Utilities core, "
            "SAP Integration Suite hub and external systems", fontsize=11.5, fontweight="bold", color=TXT, va="top")
    legend(ax, 0.3, 9.62, [("scv2", "SAP Service Cloud V2 (new)"), ("s4", "S/4HANA Utilities (converted)"),
                           ("btp", "SAP BTP (new)"), ("ext", "External / City systems"), ("retire", "Retired")], step=3.0)

    box(ax, 0.2, 7.85, 3.3, 1.45, T("Customers (≈133,500 meters)", "Customers and channels"),
        "Phone · new IVR · SEW portal & app\n(≈111,000 registered) · e-mail · chat ·\nwalk-in counter · 9,571 calls / month", "ext")
    box(ax, 3.7, 7.85, 3.3, 1.45, "Zoom Contact Center + IVR",
        "Named in the SOW (Zoom IVR)\nSoftphone embedded in SCv2 via CTI\nwidget · IVR self-service via APIs", "new")
    box(ax, 7.2, 7.85, 3.9, 1.45, "Users & identity",
        "CSRs, billing, collections, metering ·\nSAP Build Work Zone launchpad · SAP IAS\nfederated to City AD / Entra ID · WalkMe", "btp")
    box(ax, 11.3, 7.85, 4.5, 1.45, "Retired at go-live",
        "SAP CRM 7.0 IC WebClient + CRM middleware / BDocs\n(42 custom objects) · SAP PI 7.5 · SFTP drops ·\nECC↔CRM replication and queue tools", "retire", dashed=True)

    box(ax, 0.2, 4.55, 4.9, 2.95, "SAP Service Cloud V2 + Utilities add-on",
        "• Agent Desktop, live activity (CTI, e-mail, chat)\n• Customer Hub: contract account, premise,\n   financials, payment arrangements, locks,\n   bank data, BPEM exceptions, meter reads\n"
        "• Guided move-in / move-out / transfer\n• Cases: NNWW case types, routing, SLA,\n   approvals, knowledge, autoflow\n" + T("• AMI ping & remote reconnect · alerts", "• Alerts · notes · correspondence") + "\n• Service orders → S/4HANA Service → PM\n• 50 users (BoM) · AI units", "scv2", fs=7.8)
    box(ax, 5.5, 4.55, 5.0, 2.95, "SAP Integration Suite (3 tenants, BTP credits)",
        "Cloud Integration\n• SAP packages: SCv2 Utilities Master Data,\n   Premise, Contract Account (copy, never edit)\n• NNWW custom iFlows (alerts, letters, service\n   orders, events, " + T("Sentryx, ", "") + "SEW, payments, 3rd party)\n"
        "API Management: IVR, SEW" + T(", Sentryx", "") + " APIs\nCloud Connector → S/4 (SOAP, OData, RFC)\nConsumed from BTP Enterprise Agreement credits", "btp", fs=7.8)
    box(ax, 10.9, 4.55, 4.9, 2.95, "SAP S/4HANA Utilities (Cloud PE)",
        "• IS-U / FI-CA: BP, CA, contracts, move-in/out,\n   billing, dunning, disconnection docs, BPEM\n• isu_c4c_v2_* SOAP services" + T(" (47)", "") + " + replication\n• BRFplus: move service-order determination\n"
        + T("• AMI framework (Sentryx), EDM", "• Device management, meter reading") + "\n• S/4HANA Service maintenance orders → PM\n• Output management (letters, bills)\n• Fiori apps in Work Zone (back office,\n   owner allocation, BPEM processing)", "s4", fs=7.8)

    arrow(ax, 1.85, 7.85, 1.85, 7.5, "#6B716D", label="self-service", lfs=6.8)
    arrow(ax, 3.5, 8.55, 3.7, 8.55, "#6B716D")
    arrow(ax, 4.2, 7.85, 3.6, 7.5, "#6E9F2A", label="CTI widget: ANI, account", lfs=6.8, lx=3.5, ly=7.67)
    arrow(ax, 6.2, 7.85, 7.2, 7.5, "#6E9F2A", label="IVR APIs", lfs=6.8, lx=6.55, ly=7.67)
    arrow(ax, 8.6, 7.85, 4.9, 7.5, "#C07A12", lfs=6.8)
    arrow(ax, 9.9, 7.85, 12.0, 7.5, "#C07A12", label="SSO (Fiori)", lfs=6.8, lx=10.9, ly=7.67)
    arrow(ax, 5.1, 6.4, 5.5, 6.4, "#1B8A4C", both=True)
    ax.text(5.3, 6.6, "CNS JSON", fontsize=6.5, ha="center", color="#1B8A4C")
    arrow(ax, 10.5, 6.4, 10.9, 6.4, "#2F5F8F", both=True)
    ax.text(10.7, 6.6, "SOAP", fontsize=6.5, ha="center", color="#2F5F8F")
    ax.text(0.25, 4.3, "SCv2 ↔ S/4: replicate BP, CA, premise, PoD · federate everything else (" + T("104", "101") + " service operations)",
            fontsize=7, ha="left", color="#1B8A4C")

    ext = ([] if NOAMI else [("Mueller Sentryx AMI", "13 interfaces → standard AMI\nservices (SMDS, reads, valve,\nevents); usage mashup")]) + [
        ("Clevest field mobile", "4 RFC → Integration Suite on\nstandard service order &\nnotification APIs"),
        ("Cityworks · GIS · AME", "12 + 3 + 2 interfaces → APIs\n(repair / NSI orders, TMD,\nparts, new service)"),
        ("SEW portal · IVR · pay", "13 interfaces → REST APIs\n(moves, budget bill, card /\nACH / IVR payments, PDFs)"),
        ("PromisePay · BoA · MUNIS", "4 + 2 + 2 → APIs / SFTP\n(plans & locks, ACH files,\nrefunds, debt set-off)"),
        ("Print · 3rd parties · other", "Datamatx (3) · HRSD / JCSA (10)\n· York · USPS address service\n· Confluence KPI extract"),
    ]
    w = 2.5; gap = 0.14
    bus_y = 4.05
    ax.plot([0.2 + w / 2, 0.2 + (len(ext) - 1) * (w + gap) + w / 2], [bus_y, bus_y], color="#C07A12", lw=1.4)
    arrow(ax, 8.0, bus_y, 8.0, 4.55, "#C07A12", both=True, lw=1.6)
    for i, (t, b) in enumerate(ext):
        x = 0.2 + i * (w + gap)
        box(ax, x, 1.95, w, 1.55, t, b, "ext", fs=7.4, tfs=8.3)
        ax.plot([x + w / 2, x + w / 2], [3.5, bus_y], color="#C07A12", lw=1.2)
    ax.text(8.0, 1.62, T("All 69 legacy interfaces (RFP Attachment A §1.7) move from PI 7.5 / SFTP / point-to-point RFC to SAP Integration Suite; "
            "SCv2 never calls external systems directly except the CTI widget and read-only mashups.",
            "Interfaces move from PI 7.5 / SFTP / point-to-point RFC to SAP Integration Suite; SCv2 never calls external systems directly except the CTI widget. "
            "AMI / MDM integration (SAP MDUS, Sentryx) is outside the Service Cloud V2 scope."), ha="center", fontsize=7.6,
            color=TXT, style="italic")
    fig.savefig(os.path.join(OUT, f"fig1_landscape{SUF}.png"), bbox_inches="tight", facecolor="white")
    plt.close(fig)

    # ---------------------------------------------------------------- Figure 2: SCv2 <-> S/4 integration detail
    fig, ax = plt.subplots(figsize=(15, 7.6), dpi=170)
    ax.set_xlim(0, 15); ax.set_ylim(0, 7.6); ax.axis("off")
    ax.text(0.15, 7.45, "Figure 2 – Service Cloud V2 ↔ S/4HANA Utilities: SAP-delivered integration plus NNWW extensions",
            fontsize=11.5, fontweight="bold", color=TXT, va="top")
    box(ax, 0.2, 0.9, 4.3, 6.1, "SAP Service Cloud V2", "", "scv2")
    ax.text(0.35, 6.45, "Replicated and stored in SCv2", fontsize=8.5, fontweight="bold", color="#1B8A4C")
    ax.text(0.35, 6.2, "• Accounts / individual customers + contacts\n   (BP, bidirectional, DRF 986_3)\n• Contract accounts\n• Premises / connection objects\n• Points of delivery + premise-PoD links\n• Extension fields (Z_…) via custom exits",
            fontsize=7.8, va="top", color=TXT, linespacing=1.3)
    ax.text(0.35, 3.95, "Read / written live in S/4 (not stored)", fontsize=8.5, fontweight="bold", color="#1B8A4C")
    ax.text(0.35, 3.7, "• Contracts, services, consumption, meter reads\n• Invoices, open items, payments, dunning\n• Payment arrangements, budget billing\n• Locks, billing blocks, bank data, deposits\n" + T("• Disconnection documents, AMI ping / reconnect", "• Disconnection documents (view)") + "\n• BPEM exceptions, correspondence history",
            fontsize=7.8, va="top", color=TXT, linespacing=1.3)
    ax.text(0.35, 1.05, "SCv2 owns: interactions, cases, activities,\nknowledge, routing, SLA, channel history", fontsize=7.6,
            va="bottom", color=TXT, style="italic")

    box(ax, 5.35, 0.9, 4.3, 6.1, "SAP Cloud Integration", "", "btp")
    ax.text(5.5, 6.45, "SAP packages (copy, configure, never edit)", fontsize=8.2, fontweight="bold", color="#C07A12")
    ax.text(5.5, 6.2, "• SCv2 for Utilities Master Data Integration\n• SCv2 for Utilities Premise Integration\n• SCv2 for Utilities Contract Account Integration\n• SCv2 ↔ S/4HANA master data (BP) integration\n• Automated iFlow Deployment Configurator",
            fontsize=7.8, va="top", color=TXT, linespacing=1.3)
    ax.text(5.5, 4.35, "SCv2 communication configurations", fontsize=8.2, fontweight="bold", color="#C07A12")
    ax.text(5.5, 4.1, "Financials 45 · Premise " + T("14", "11") + " · Move 14 · Common 14\nContract Account 9 · Collections 7 · Alerts 1\n= " + T("104", "101") + " service operations (April 2026 list)",
            fontsize=7.8, va="top", color=TXT, linespacing=1.3)
    ax.text(5.5, 3.05, "NNWW extensions (local iFlows via ProcessDirect)", fontsize=8.2, fontweight="bold", color="#6E9F2A")
    ax.text(5.5, 2.8, "• Custom / request / response exits: Z fields\n• Alerts iFlow (from SAP sample)\n• Letter request, service-order utilities\n   extension, S/4 events → cases" + T(", Sentryx", ""),
            fontsize=7.8, va="top", color=TXT, linespacing=1.3)
    ax.text(5.5, 1.05, "Cloud Connector /sap/bc/srt/ · X.509 to S/4", fontsize=7.6, va="bottom", color=TXT, style="italic")

    box(ax, 10.5, 0.9, 4.3, 6.1, "SAP S/4HANA Utilities", "", "s4")
    ax.text(10.65, 6.45, "Outbound replication (DRF / events)", fontsize=8.2, fontweight="bold", color="#2F5F8F")
    ax.text(10.65, 6.2, "• ContractAccountBulkReplicateRequest_Out\n   (DRF_0036, FQEVENT 1031)\n• UtilitiesPremiseConnectionObject\n   ReplicateRequest_Out (ISU_C4C_V2_TECH_\n   OBJECTS_REPL initial, SWE2 delta)\n• UtilitiesPointOfDelivery… / Premise-PoD…",
            fontsize=7.6, va="top", color=TXT, linespacing=1.3)
    ax.text(10.65, 3.95, T("Inbound SOAP services isu_c4c_v2_* (47)", "Inbound SOAP services isu_c4c_v2_*"), fontsize=8.2, fontweight="bold", color="#2F5F8F")
    ax.text(10.65, 3.7, "move · move_in · move_out · transfer_sec ·\nmeter_read · consumption · invoices · open_items\n· promise_to_pay · installment_plan · payment_plan\n· budget_bill_plan · locks · bank_data · dunning ·\ndisconn_doc · " + T("ami · ami_ping · ", "") + "bpem · alerts …",
            fontsize=7.4, va="top", color=TXT, linespacing=1.3)
    ax.text(10.65, 1.05, "S/4HANA 2025 (≥ IS-UT 808 FPS1) · Notes 3502558, 3253818\nAudit: ISU_C4C_V2_AUDIT (no principal propagation)", fontsize=7.4,
            va="bottom", color=TXT, style="italic")

    arrow(ax, 9.65, 5.5, 10.5, 5.5, "#2F5F8F", label="async SOAP", lfs=7)
    arrow(ax, 4.5, 5.5, 5.35, 5.5, "#1B8A4C", label="CNS inbound", lfs=7)
    arrow(ax, 4.5, 3.3, 5.35, 3.3, "#1B8A4C", both=True, label="sync HTTPS", lfs=7)
    arrow(ax, 9.65, 3.3, 10.5, 3.3, "#2F5F8F", both=True, label="sync SOAP", lfs=7)
    ax.text(7.5, 0.4, "Rule: one system of record per object — S/4HANA owns all utilities master and transactional data; SCv2 owns the interaction and the case.",
            ha="center", fontsize=8.2, color=TXT, style="italic")
    fig.savefig(os.path.join(OUT, f"fig2_scv2_s4{SUF}.png"), bbox_inches="tight", facecolor="white")
    plt.close(fig)

    # ---------------------------------------------------------------- Figure 3: move-in scenario swimlane
    fig, ax = plt.subplots(figsize=(15, 6.4), dpi=170)
    ax.set_xlim(0, 15); ax.set_ylim(0, 6.4); ax.axis("off")
    ax.text(0.15, 6.3, T("Figure 3 – End-to-end scenario: move-in with automatic service order and AMI valve open", "Figure 3 – End-to-end scenario: move-in with automatic service order"),
            fontsize=11.5, fontweight="bold", color=TXT, va="top")
    lanes = [("CSR · SCv2", "scv2"), ("Integration Suite", "btp"), ("S/4HANA Utilities", "s4"), (T("Sentryx · Clevest", "Clevest (field)"), "ext")]
    lh = 1.3
    for i, (name, k) in enumerate(lanes):
        y = 5.55 - (i + 1) * lh
        fc, ec = KIND[k]
        ax.add_patch(FancyBboxPatch((0.15, y), 14.7, lh - 0.08, boxstyle="round,pad=0.0,rounding_size=0.05", fc=fc, ec=ec, lw=1.0, alpha=0.55))
        ax.text(0.3, y + lh / 2 - 0.04, name, fontsize=8.8, fontweight="bold", color=TXT, va="center")


    def step(n, lane, x, text, w=1.95):
        y = 5.55 - (lane + 1) * lh + 0.14
        ax.add_patch(FancyBboxPatch((x, y), w, lh - 0.36, boxstyle="round,pad=0.02,rounding_size=0.08", fc="white", ec="#3D4A42", lw=1.1))
        ax.text(x + 0.08, y + lh - 0.44, f"{n}", fontsize=8, fontweight="bold", color="#1B8A4C", va="top")
        ax.text(x + 0.3, y + lh - 0.44, text, fontsize=7.1, color=TXT, va="top", linespacing=1.25)
        return x, y, w


    s1 = step(1, 0, 1.9, "Identify caller (CTI\nANI) · guided move-in:\nwho, where, when")
    s2 = step(2, 0, 4.0, "Services per division,\nrate category, deposit,\nCA, T&C · dry-run")
    s3 = step(3, 1, 6.1, "Move / Create Move\niFlow (+ NNWW\nrequest exit)")
    s4 = step(4, 2, 8.2, "Move-in doc, contract,\ndeposit · BRFplus\nZ_CS_MOVE_SO_DET")
    s5 = step(5, 2, 10.3, T("Turn-on / install-meter\norder or AMI connection\nstatus change", "Turn-on / install-meter\nservice order"))
    s6 = step(6, 3, 12.4, T("Sentryx opens valve +\nstart read  |  Clevest\nfield order", "Clevest field order:\nturn-on / install,\nstart read"))
    s7 = step(7, 0, 12.75, "Case / timeline\nupdated; customer\nletter / e-mail", w=2.0)
    def mid(s, side):
        x, y, w = s
        return (x + w, y + (lh - 0.36) / 2) if side == "r" else (x, y + (lh - 0.36) / 2)
    for a, b in ((s1, s2), (s2, s3), (s3, s4), (s4, s5), (s5, s6)):
        (x1, y1), (x2, y2) = mid(a, "r"), mid(b, "l")
        arrow(ax, x1, y1, x2, y2)
    x6, y6, w6 = s6
    arrow(ax, x6 + w6 / 2, y6 + lh - 0.36, x6 + w6 / 2, 4.39, "#3D4A42", label=T("confirmation via AMI services\n/ order status", "order status"), lfs=6.6, lx=x6 + w6 / 2, ly=3.35)
    ax.text(7.5, 0.18, "Standard: steps 1–3 (SCv2 add-on, SAP iFlow). NNWW development: request exit (Z fields), BRFplus determination and move enhancement in S/4 (SC-E01/E02), "
            "status event back to the case (SC-I04)." + T(" AMI valve and read use the S/4 standard AMI framework.", ""), ha="center", fontsize=7.4, color=TXT, style="italic")
    fig.savefig(os.path.join(OUT, f"fig3_move_in{SUF}.png"), bbox_inches="tight", facecolor="white")
    plt.close(fig)
print(OUT)
