# -*- coding: utf-8 -*-
"""Figures for the NNWW AMI document set: swimlane flow per process, two-tier architecture, interface map."""
import os, textwrap
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import nnww_ami_master as M

GREEN_DARK, GREEN = "#0F5132", "#1B8A4C"
LANE_FILL = {"C": "#F1F2F1", "A": "#E8F4EC", "S": "#E6EEF7", "I": "#FDF3E3", "P": "#F4ECF7", "F": "#FBEDEA", "E": "#EEEEEE", "X": "#FFF4D6"}
LANE_EDGE = {"C": "#6B716D", "A": "#1B8A4C", "S": "#2F5F8F", "I": "#C07A12", "P": "#8E44AD", "F": "#B03A2E", "E": "#555555", "X": "#9A6B00"}
ORDER = ["C", "A", "E", "X", "S", "I", "P", "F"]
os.makedirs(M.FIGS, exist_ok=True)


def flow_png(pid, force=False):
    path = os.path.join(M.FIGS, f"flow_{pid.replace('.', '_')}.png")
    if os.path.exists(path) and not force:
        return path
    return steps_png(path, f"{pid} {M.PROC[pid][1]}", M.FLOWS[pid])


def impact_png(area_id, side, force=False):
    a = M.IMPACT_BY_ID[area_id]
    path = os.path.join(M.FIGS, f"impact_{area_id}_{side}.png")
    if os.path.exists(path) and not force:
        return path
    lab = "ECC today (without SAP AMI)" if side == "asis" else "S/4HANA with SAP AMI integration"
    return steps_png(path, f"{a['name']} – {lab}", a[side], {"A": "NNWW user (ECC GUI today)"} if side == "asis" else None)


def steps_png(path, title, steps, labels=None):
    labels = {**M.LANES, **(labels or {})}
    lanes = [l for l in ORDER if any(s[0] == l for s in steps)]
    n = len(steps)
    lw, bw, gap = 1.9, 1.75, 0.35
    W = lw + n * (bw + gap) + 0.2
    lh = 0.95
    H = lh * len(lanes) + 0.55
    fig, ax = plt.subplots(figsize=(max(W, 7.5), H))
    ax.set_xlim(0, max(W, 7.5)); ax.set_ylim(0, H); ax.axis("off")
    ax.text(0.05, H - 0.25, title, fontsize=10, fontweight="bold", color=GREEN_DARK, fontname="Segoe UI", va="center")
    ypos = {}
    for i, l in enumerate(lanes):
        y0 = H - 0.5 - (i + 1) * lh
        ax.add_patch(FancyBboxPatch((0.05, y0 + 0.03), max(W, 7.5) - 0.1, lh - 0.06, boxstyle="round,pad=0,rounding_size=0.04", fc=LANE_FILL[l], ec=LANE_EDGE[l], lw=0.8))
        ax.text(0.15, y0 + lh / 2, textwrap.fill(labels[l], 16), fontsize=7.5, fontweight="bold", color=LANE_EDGE[l], va="center", fontname="Segoe UI")
        ypos[l] = y0 + lh / 2
    prev = None
    for k, (l, txt) in enumerate(steps):
        x = lw + k * (bw + gap)
        y = ypos[l]
        ax.add_patch(FancyBboxPatch((x, y - 0.33), bw, 0.66, boxstyle="round,pad=0.02,rounding_size=0.06", fc="white", ec=LANE_EDGE[l], lw=1.1))
        ax.text(x + bw / 2, y, textwrap.fill(f"{k + 1}. {txt}", 26), fontsize=6.3, ha="center", va="center", fontname="Segoe UI")
        if prev:
            px, py = prev
            ax.annotate("", xy=(x - 0.02, y), xytext=(px + bw + 0.02, py), arrowprops=dict(arrowstyle="-|>", color="#444444", lw=0.9, connectionstyle="arc3,rad=0" if py == y else "angle3,angleA=0,angleB=90"))
        prev = (x, y)
    fig.savefig(path, dpi=170, bbox_inches="tight")
    plt.close(fig)
    return path


def architecture_png(force=False):
    path = os.path.join(M.FIGS, "fig_ami_two_tier_architecture.png")
    if os.path.exists(path) and not force:
        return path
    fig, ax = plt.subplots(figsize=(11, 5.6)); ax.set_xlim(0, 11); ax.set_ylim(0, 5.6); ax.axis("off")

    def box(x, y, w, h, title, lines, ec, fc):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.08", fc=fc, ec=ec, lw=1.4))
        ax.text(x + w / 2, y + h - 0.15, textwrap.fill(title, 30), ha="center", va="top", fontsize=9, fontweight="bold", color=ec, fontname="Segoe UI")
        ax.text(x + 0.15, y + h - 0.75, "\n".join("• " + l for l in lines), ha="left", va="top", fontsize=7.3, fontname="Segoe UI", linespacing=1.45)

    box(0.2, 0.9, 3.3, 4.2, "Commercial tier – SAP S/4HANA Utilities", ["Device, installation, POD (system of record)", "AMI framework: AMS SENTRYX, capability groups", "SMDS replication (REAMI_SIMPLEMDSYNC)", "MR orders, results, validation, estimation", "Disconnection documents, EAMIDISCSEND01", "AMI Event Management, BPEM", "Billing, FI-CA dunning, Clevest orders", "ZAMI_RECON, AMI cockpit, KPI CDS"], LANE_EDGE["S"], LANE_FILL["S"])
    box(3.85, 1.5, 3.3, 3.0, "SAP Integration Suite (only BTP service, D17)", ["Cloud Integration iFlows AMI-01…16", "JMS queues (no Event Mesh)", "Data Store idempotency, correlation id", "API Management: OAuth, quotas", "Emergency-stop flag, storm mode", "Monitoring and alerting"], LANE_EDGE["I"], LANE_FILL["I"])
    box(7.5, 0.9, 3.3, 4.2, "Operational tier – Mueller Sentryx (MDUS)", ["133,500 meters, Mi.Net LoRaWAN, 34 collectors", "> 120,000 remote disconnect (RDM) valves", "Hourly interval data stays here (D3)", "Midnight register reads export 05:30", "Device Control: valve commands", "Leak / high-usage analytics, events", "Installation, Billing, Consumption APIs", "Consumption feed to SEW portal"], LANE_EDGE["P"], LANE_FILL["P"])
    for y, lab, d in [(3.9, "device replication, MR orders, commands", 1), (3.1, "confirmations, reads, results", -1), (2.3, "events, alerts, registration", -1)]:
        if d == 1:
            ax.annotate("", xy=(3.85, y), xytext=(3.5, y), arrowprops=dict(arrowstyle="-|>", color="#444", lw=1.2))
            ax.annotate("", xy=(7.5, y), xytext=(7.15, y), arrowprops=dict(arrowstyle="-|>", color="#444", lw=1.2))
        else:
            ax.annotate("", xy=(3.5, y), xytext=(3.85, y), arrowprops=dict(arrowstyle="-|>", color="#444", lw=1.2))
            ax.annotate("", xy=(7.15, y), xytext=(7.5, y), arrowprops=dict(arrowstyle="-|>", color="#444", lw=1.2))
    for x, t in [(0.2, "SCv2 (on-demand read, usage mashup)"), (3.85, "Clevest (field fallback, installs)"), (7.5, "SEW portal (alerts, usage)")]:
        ax.add_patch(FancyBboxPatch((x, 0.1), 3.3, 0.5, boxstyle="round,pad=0.02,rounding_size=0.06", fc=LANE_FILL["C"], ec=LANE_EDGE["C"], lw=1))
        ax.text(x + 1.65, 0.35, t, ha="center", va="center", fontsize=7.8, fontname="Segoe UI")
    ax.text(5.5, 5.4, "NNWW AMI – two-tier target architecture (reduced scope)", ha="center", fontsize=11, fontweight="bold", color=GREEN_DARK, fontname="Segoe UI")
    fig.savefig(path, dpi=170, bbox_inches="tight"); plt.close(fig)
    return path


def interface_map_png(force=False):
    path = os.path.join(M.FIGS, "fig_ami_interface_map.png")
    if os.path.exists(path) and not force:
        return path
    rows = [(d, M.DEVS[d][2], M.DEVS[d][3].split("(")[-1].rstrip(")") if "(AMI" in M.DEVS[d][3] else "") for d in M.DEVS if M.DEVS[d][1] == "I"]
    fig, ax = plt.subplots(figsize=(11, 0.55 * len(rows) + 0.8)); ax.axis("off")
    H = 0.55 * len(rows) + 0.8
    ax.set_xlim(0, 11); ax.set_ylim(0, H)
    ax.text(1.2, H - 0.3, "S/4HANA", ha="center", fontweight="bold", color=LANE_EDGE["S"], fontname="Segoe UI")
    ax.text(5.5, H - 0.3, "Integration Suite", ha="center", fontweight="bold", color=LANE_EDGE["I"], fontname="Segoe UI")
    ax.text(9.8, H - 0.3, "Sentryx", ha="center", fontweight="bold", color=LANE_EDGE["P"], fontname="Segoe UI")
    for i, (d, t, a) in enumerate(rows):
        y = H - 0.9 - i * 0.55
        ax.add_patch(FancyBboxPatch((3.3, y - 0.2), 4.4, 0.4, boxstyle="round,pad=0.01,rounding_size=0.05", fc=LANE_FILL["I"], ec=LANE_EDGE["I"]))
        ax.text(5.5, y, f"{d}  {t}  ({a})", ha="center", va="center", fontsize=7.2, fontname="Segoe UI")
        ax.annotate("", xy=(3.3, y), xytext=(1.9, y), arrowprops=dict(arrowstyle="<|-|>", color="#555"))
        ax.annotate("", xy=(9.1, y), xytext=(7.7, y), arrowprops=dict(arrowstyle="<|-|>", color="#555"))
    ax.add_patch(FancyBboxPatch((0.4, 0.2), 1.5, H - 0.8, boxstyle="round,pad=0.01", fc=LANE_FILL["S"], ec=LANE_EDGE["S"]))
    ax.add_patch(FancyBboxPatch((9.1, 0.2), 1.5, H - 0.8, boxstyle="round,pad=0.01", fc=LANE_FILL["P"], ec=LANE_EDGE["P"]))
    fig.savefig(path, dpi=170, bbox_inches="tight"); plt.close(fig)
    return path


def heatmap_png(force=False):
    path = os.path.join(M.FIGS, "fig_ami_impact_heatmap.png")
    if os.path.exists(path) and not force:
        return path
    col = {"H": "#C0392B", "M": "#E6A23C", "L": "#7FB77E"}
    fig, ax = plt.subplots(figsize=(9, 3.4)); ax.axis("off")
    ax.set_xlim(0, 9); ax.set_ylim(0, 3.4)
    for j, d in enumerate(M.IMPACT_DIM):
        ax.text(3.6 + j * 1.35 + 0.65, 3.15, d, ha="center", fontsize=8.5, fontweight="bold", color=GREEN_DARK, fontname="Segoe UI")
    for i, a in enumerate(M.IMPACT_AREAS):
        y = 2.6 - i * 0.55
        ax.text(0.05, y + 0.22, f"{a['id']} {a['name']}", fontsize=8, va="center", fontname="Segoe UI")
        for j, v in enumerate(M.IMPACT_HEAT[a["id"]]):
            ax.add_patch(FancyBboxPatch((3.6 + j * 1.35, y), 1.25, 0.44, boxstyle="round,pad=0,rounding_size=0.05", fc=col[v], ec="white"))
            ax.text(3.6 + j * 1.35 + 0.62, y + 0.22, M.LEVEL[v], ha="center", va="center", fontsize=8, color="white" if v != "M" else "#1C1F1D", fontweight="bold", fontname="Segoe UI")
    fig.savefig(path, dpi=170, bbox_inches="tight"); plt.close(fig)
    return path


if __name__ == "__main__":
    for p in M.PROC:
        flow_png(p, True)
    architecture_png(True); interface_map_png(True); heatmap_png(True)
    for a in M.IMPACT_AREAS:
        impact_png(a["id"], "asis", True); impact_png(a["id"], "tobe", True)
    print("figures in", M.FIGS)
