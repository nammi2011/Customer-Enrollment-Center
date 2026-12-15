# -*- coding: utf-8 -*-
"""AS-IS and TO-BE application architecture figures, in the layout of the RFP interface diagram (Attachment A, page 2).

AS-IS : RFP Attachment A - page 1 (system landscape), page 2 (client strategy, interface diagram), sections 1.1-1.7.
TO-BE : the RFP holds no TO-BE diagram. Boxes carry their source: R = RFP, S = statement of work, B = Bill of Materials, D = design.
Client name is neutral ("Utility Client"); system names stay. Drawn at print size (9.6 x 6.6 inch), so font sizes are real.
Text that does not fit its box raises an error.
"""
import textwrap
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

INK, GREY, LINE = "#1C1F1D", "#5A5F5C", "#555555"
C = {"sap": ("#2F5F8F", "#EAF1F8"), "ring": ("#6F93B5", "#D5E3F0"), "core": ("#2F5F8F", "#C9DCEE"), "ext": ("#777777", "#F6F6F6"),
     "new": ("#1B8A4C", "#E3F3E9"), "hub": ("#1B8A4C", "#F1F8F3"), "keep": ("#2F5F8F", "#EEF4FA"), "open": ("#C77700", "#FFF1D9"), "end": ("#B03A2E", "#FBE9E7")}
plt.rcParams["font.family"] = ["Segoe UI", "DejaVu Sans"]


class Canvas:
    def __init__(self, w=9.6, h=6.6):
        self.w, self.h = w * 10, h * 10
        self.fig = plt.figure(figsize=(w, h), dpi=220)
        self.ax = self.fig.add_axes([0, 0, 1, 1]); self.ax.set_xlim(-0.8, self.w + 0.8); self.ax.set_ylim(0, self.h); self.ax.axis("off")
        self.checks = []

    def text(self, x, y, s, fs=6.6, bold=False, col=INK, ha="left", va="top", box=None, rot=0, z=5):
        t = self.ax.text(x, y, s, fontsize=fs, fontweight="bold" if bold else "normal", color=col, ha=ha, va=va, rotation=rot, zorder=z, linespacing=1.18)
        if box:
            self.checks.append((t, box, s))
        return t

    def box(self, x, y, w, h, title, lines=(), kind="ext", fs=7.3, tag="", dashed=False, tfs=8.5, z=3):
        ec, fc = C[kind]
        self.ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.6", lw=1.1, ec=ec, fc=fc, ls=(0, (4, 2)) if dashed else "-", zorder=z))
        b = (x, y, w, h)
        self.text(x + 0.8, y + h - 0.6, title, tfs, True, box=b, z=z + 2)
        if tag:
            self.text(x + w - 0.6, y + h - 0.65, tag, 6.0, True, GREY, ha="right", box=b, z=z + 2)
        if lines:
            self.text(x + 0.8, y + h - 2.5, "\n".join(lines), fs, box=b, z=z + 2)

    def link(self, x1, y1, x2, y2, style="<|-|>", col=LINE):
        self.ax.annotate("", xy=(x2, y2), xytext=(x1, y1), zorder=4, arrowprops=dict(arrowstyle=style, color=col, lw=1.2, shrinkA=0, shrinkB=0, mutation_scale=8))

    def elbow(self, pts, start=False, end=True):
        """Line through several points with optional arrow heads."""
        self.ax.plot([p[0] for p in pts], [p[1] for p in pts], color=LINE, lw=1.2, zorder=2)
        if start:
            self.link(*pts[1], *pts[0], "-|>")
        if end:
            self.link(*pts[-2], *pts[-1], "-|>")

    def legend_line(self, x, dashed=False):
        self.ax.plot([x, x + 4], [1.6, 1.6], color=LINE, lw=1.1, ls=(0, (4, 2)) if dashed else "-")

    def swatch(self, x, kind):
        self.ax.add_patch(FancyBboxPatch((x, 1.1), 2, 1.1, boxstyle="round,pad=0,rounding_size=0.2", lw=1, ec=C[kind][0], fc=C[kind][1]))

    def save(self, path):
        self.fig.canvas.draw()
        r, inv, bad = self.fig.canvas.get_renderer(), self.ax.transData.inverted(), []
        for t, (x, y, w, h), s in self.checks:
            e = t.get_window_extent(r); (a, b), (c, d) = inv.transform((e.x0, e.y0)), inv.transform((e.x1, e.y1))
            if a < x - .05 or b < y - .05 or c > x + w + .05 or d > y + h + .05:
                bad.append((s.split("\n")[0], round(a - x, 1), round(b - y, 1), round(x + w - c, 1), round(y + h - d, 1)))
        self.fig.savefig(path, facecolor="white"); plt.close(self.fig)
        if bad:
            raise SystemExit(f"text outside its box in {path}: {bad}")


# ------------------------------------------------ interfaces per system, counted from RFP Attachment A section 1.7 (69)
COUNT = {"HRSD": 8, "JCSA": 2, "PWC": 2, "GIS": 3, "Cityworks": 9, "CDFC": 1, "CFA": 1, "DSO": 1, "Sentryx": 13, "Clevest": 4, "AME": 2,
         "Datamatx": 3, "SEW": 13, "PromisePay": 4, "BOA": 2, "Confluence": 1}
assert sum(COUNT.values()) == 69


def frame(c, title, sub):
    if hasattr(c, "heading"):
        return c.heading(title, sub)
    c.text(0.5, 65.6, title, 12, True); c.text(0.5, 63.0, sub, 7.2, col=GREY)


def rows(y0, y1, n, gap=0.8):
    h = (y1 - y0 - gap * (n - 1)) / n
    return [(y1 - h * (i + 1) - gap * i, h) for i in range(n)]


RX, RW, RY, RH = 26, 44, 15.5, 33.5  # ring (middleware)
TX = [(0, 17.5), (18.4, 25.2), (44.5, 14.2), (59.6, 19.2), (79.7, 16.3)]  # top row: x, width


def asis(path, c=None):
    c = c or Canvas()
    frame(c, "AS-IS application architecture", "Redrawn from the RFP interface diagram (Attachment A, page 2) and completed from sections 1.1 to 1.7. Number in brackets: interfaces listed in section 1.7 (69 in total).")
    n = COUNT
    top = [(f"Datamatx ({n['Datamatx']})", ["Out: invoice print file,", "dunning notices, letters"], "-|>"),
           (f"SEW portal, app, payment IVR ({n['SEW']})", ["In: card, ACH and IVR payments, refunds,", "move, transfer and budget bill requests", "Out: PDF bills, customer and payment data"], "<|-|>"),
           (f"JCSA ({n['JCSA']})", ["Out: water usage,", "meter details"], "-|>"),
           (f"PromisePay ({n['PromisePay']})", ["Out: customer, past-due balance", "In: payments, plan details"], "<|-|>"),
           (f"Bank of America ({n['BOA']})", ["Out: ACH / direct debit", "In: returned payments", "ACH upload is manual"], "<|-|>")]
    for (x, w), (t, l, s) in zip(TX, top):
        c.box(x, 52, w, 8.6, t, l); m = x + w / 2
        if x + w / 2 < RX or x + w / 2 > RX + RW:  # outside the ring: step down, then across
            m = RX + 2 if x < RX else RX + RW - 2
            c.elbow([(m, RY + RH), (m, 50.6), (x + w / 2, 50.6), (x + w / 2, 52)], start=s == "<|-|>")
        else:
            c.link(m, RY + RH, m, 52, s)
    left = [(f"HRSD ({n['HRSD']})", ["Out: business partner, demographics,", "submeter, consumption adjustment", "Both: disconnections, reconnections"], "<|-|>"),
            (f"Public Works, PWC ({n['PWC']})", ["Out: customer info", "In: billing info"], "<|-|>"),
            (f"GIS ({n['GIS']})", ["Out: nightly sync, new service (NSI)", "In: technical master data update"], "<|-|>"),
            (f"Cityworks CMMS ({n['Cityworks']})", ["Out: NSI and service orders, order check,", "BOM assets, meter inventory, reads", "In: repair / NSI closing. Both: service"], "<|-|>")]
    for (y, h), (t, l, s) in zip(rows(RY, RY + RH, 4), left):
        c.box(0, y, 23, h, t, l); c.link(23, y + h / 2, RX, y + h / 2, s)
    right = [(f"CDFC, solid waste ({n['CDFC']})", ["Out: solid waste info"], "<|-", False), (f"City Finance, CFA / MUNIS ({n['CFA']})", ["Out: customer refunds"], "<|-", False),
             (f"Debt set-off, DSO ({n['DSO']})", ["Out: set-off details (MUNIS HUB)"], "<|-", False), (f"Confluence ({n['Confluence']})", ["Out: customer metrics reports"], "<|-", True),
             ("USPS address tool", ["In: new and validated addresses"], "-|>", True), ("US Weather Service", ["In: weather data for dunning"], "-|>", True)]
    for (y, h), (t, l, s, d) in zip(rows(RY, RY + RH, 6, 0.7), right):
        c.box(73, y, 23, h, t, l, dashed=d); c.link(73, y + h / 2, RX + RW, y + h / 2, s)
    bottom = [(0, 22, "Phone system and IVR", ["Account information, payment arrangements", "Being replaced; new SAP interface needed"], True, "<|-|>"),
              (23, 19.5, f"AME fleet storeroom ({n['AME']})", ["Out: work order validation,", "pick ticket and material data"], False, "<|-|>"),
              (43.5, 20, f"Clevest field mobility ({n['Clevest']})", ["Out: service orders, water quality", "In: closed orders (direct RFC)"], False, "<|-|>"),
              (64.5, 31.5, f"Mueller Sentryx AMI ({n['Sentryx']})", ["Out: disconnect, reconnect and move orders, billing", "request, customer sync", "In: confirmations, reads, alerts, sync file (API, files)"], False, "<|-|>")]
    for x, w, t, l, d, s in bottom:
        c.box(x, 4, w, 8.3, t, l, dashed=d); m = min(max(x + w / 2, RX + 2), RX + RW - 2)
        if x == 0:
            c.elbow([(x + w / 2, 12.3), (x + w / 2, 13.9), (RX + 2, 13.9), (RX + 2, RY)], start=True)
        else:
            m = RX + RW - 2 if x > 60 else m; c.link(m, RY, m, 12.3, s)
    # middleware ring with the SAP systems
    c.box(RX, RY, RW, RH, "", kind="ring", z=1)
    c.text(RX + RW / 2, RY + RH - 0.7, "SAP PI 7.5 (NetWeaver), FTP / RFC", 8, True, ha="center", box=(RX, RY, RW, RH))
    for x, t, l in ((28, "SAP CRM 7.0", ["EHP7 SP10", "Interaction Center"]), (41.7, "SAP BW 7.4", ["NetWeaver SP14", "Reporting"]), (55.4, "Solution Manager", ["7.2 SP19", "Change, monitoring"])):
        c.box(x, 39, 12.7, 6.6, t, l, "sap"); c.link(x + 6.3, 39, x + 6.3, 36.8)
    c.box(28, 17.5, 40.1, 19.3, "SAP ERP 6.0 EHP7 SP10 (ECC)", kind="core", tfs=8.6)
    for y, t, l in ((28.6, "Device Management / PM", "Meters, readings, energy data (EDM), service orders"), (23.2, "Billing / Invoicing", "IS-U / CCS contract billing, non-energy billing"),
                    (17.9, "Contract Accounting", "FI-CA, credit and collections")):
        c.box(29.2, y, 25.6 if y else 0, 4.9, "", kind="sap", z=4); c.text(30, y + 4.5, t, 7.6, True, box=(29.2, y, 25.6, 4.9), z=8)
        c.text(30, y + 2.9, "\n".join(textwrap.wrap(l, 40)), 6.7, box=(29.2, y, 25.6, 4.9), z=8)
    c.box(55.6, 17.9, 11.7, 15.6, "Also in ECC", ["Materials (MM)", "Quality (QM)", "Finance and", "controlling", "Project and", "order mgmt."], "sap", z=4)
    c.legend_line(0.5); c.text(5.2, 2.2, "shown on the RFP diagram", 6.4, col=GREY)
    c.legend_line(25, True); c.text(29.7, 2.2, "named in the RFP text only", 6.4, col=GREY)
    c.text(52, 2.2, "Out: from SAP    In: to SAP    On-premise, Windows Server 2012 R2, SQL Server 2012", 6.4, col=GREY)
    c.save(path)


def environments(path, c=None):
    c = c or Canvas(7.0, 3.5)
    title, sub = "AS-IS SAP environments", "Redrawn from the RFP system landscape (Attachment A, page 1) and client strategy (page 2)"
    if hasattr(c, "heading"):
        c.heading(title, sub)
    else:
        c.text(0.3, 34.6, title, 10.5, True); c.text(0.3, 32.2, sub, 6.8, col=GREY)
    cols = [("Training", 13), ("Development", 27.5), ("Quality", 42), ("Production", 56.5)]
    for t, x in cols:
        c.text(x + 6, 29.6, t, 7.6, True, ha="center")
    sysrow = [("CRM 7.0", ["TC1", "DC1", "QC1", "PC1"]), ("ECC 6.0", ["TU1", "DU1", "QU1", "PU1"]), ("BW (BI) 7.4", [None, "DB1", "QB1", "PB1"]), ("PI / PO 7.5", [None, "POD", "POQ", "POP"])]
    for r, (n, ids) in enumerate(sysrow):
        y = 23.6 - r * 5.2
        c.text(0.3, y + 2.6, n, 7.4, True)
        for (t, x), i in zip(cols, ids):
            if i:
                c.box(x, y, 12, 3.6, "", kind="sap"); c.text(x + 6, y + 2.5, i, 7.6, True, ha="center", box=(x, y, 12, 3.6))
        for x in (39.5, 54):
            c.link(x, y + 1.8, x + 2.5, y + 1.8, "-|>")
    c.box(13, 3, 41, 3.4, "Solution Manager 7.2: SDA (training, development, quality)", kind="ring", tfs=6.8); c.box(56.5, 3, 12, 3.4, "SolMan 7.2: SPA", kind="ring", tfs=6.8)
    c.text(0.3, 1.9, "Arrows: transport path. Clients: ECC and CRM 100, with 110, 120 and 130 in development and a sandbox client 100; BW 100; PI / PO without client (AS Java).", 6.0, col=GREY)
    c.save(path)


def tobe(path, c=None):
    c = c or Canvas()
    frame(c, "TO-BE application architecture", "Same layout as the AS-IS figure. The RFP has no TO-BE diagram; letters show the source of each box: R = RFP, S = statement of work, B = Bill of Materials, D = design proposal.")
    top = [("Datamatx", ["Bills, notices and letters", "from S/4HANA, managed files"], "keep", "S", "-|>"),
           ("SEW portal, app, payment IVR", ["APIs on S/4HANA standard services:", "payments, moves, budget billing, bills", "Hourly usage shown in the portal"], "keep", "R S", "<|-|>"),
           ("JCSA", ["Water usage,", "meter details"], "keep", "S", "-|>"),
           ("PromisePay", ["Payments, plans, balances", "Both balances on the bill"], "keep", "R S", "<|-|>"),
           ("Bank of America", ["ACH / direct debit,", "returns; automated", "instead of manual"], "keep", "S D", "<|-|>")]
    for (x, w), (t, l, k, g, s) in zip(TX, top):
        c.box(x, 52, w, 8.6, t, l, k, tag=g); m = x + w / 2
        if m < RX or m > RX + RW:
            e = RX + 2 if x < RX else RX + RW - 2
            c.elbow([(e, RY + RH), (e, 50.6), (m, 50.6), (m, 52)], start=s == "<|-|>")
        else:
            c.link(m, RY + RH, m, 52, s)
    left = [("HRSD", ["Customer, meter and usage data", "Disconnection and reconnection requests"], "keep", "S"), ("Public Works, PWC", ["Customer and billing info"], "keep", "D"),
            ("GIS", ["Network and device master data sync"], "keep", "R S"), ("Cityworks CMMS", ["Work orders, materials, meter inventory", "Work-order number on the case (D5)"], "keep", "R S")]
    for (y, h), (t, l, k, g) in zip(rows(RY, RY + RH, 4), left):
        c.box(0, y, 23, h, t, l, k, tag=g); c.link(23, y + h / 2, RX, y + h / 2)
    right = [("CDFC, solid waste", ["Solid waste info"], "keep", "S", "<|-"), ("City Finance, CFA / MUNIS", ["Customer refunds"], "keep", "R S", "<|-"), ("Debt set-off, DSO", ["Debt set-off details"], "keep", "D", "<|-"),
             ("Confluence", ["Customer metrics"], "keep", "S", "<|-"), ("USPS address data", ["Address check in S/4HANA"], "keep", "S D", "-|>"), ("US Weather Service", ["Weather rule in dunning"], "keep", "D", "-|>")]
    for (y, h), (t, l, k, g, s) in zip(rows(RY, RY + RH, 6, 0.7), right):
        c.box(73, y, 23, h, t, l, k, tag=g); c.link(73, y + h / 2, RX + RW, y + h / 2, s)
    bottom = [(0, 22, "Zoom Contact Center and IVR", ["Voice and routing; softphone in Service Cloud", "IVR self-service on S/4HANA APIs"], "new", "R S"),
              (23, 19.5, "AME fleet storeroom", ["Work order validation,", "material data"], "keep", "D"),
              (43.5, 20, "Clevest field mobility", ["Orders out, completion back", "(or successor, City decision)"], "keep", "S"),
              (64.5, 31.5, "Mueller Sentryx AMI", ["Standard SAP AMI services replace custom programs", "Reads, connect / disconnect, events, master data", "Validation of reads (VEE) stays in Sentryx"], "keep", "R S")]
    for x, w, t, l, k, g in bottom:
        c.box(x, 4, w, 8.3, t, l, k, tag=g)
        if x == 0:
            c.elbow([(11, 12.3), (11, 13.9), (RX + 2, 13.9), (RX + 2, RY)], start=True)
        else:
            m = RX + RW - 2 if x > 60 else min(max(x + w / 2, RX + 2), RX + RW - 2); c.link(m, RY, m, 12.3)
    c.box(RX, RY, RW, RH, "SAP Integration Suite: one hub for all interfaces", kind="hub", tag="S B", z=1)
    c.text(RX + 0.8, RY + RH - 2.4, "Cloud Integration, API Management, Cloud Connector, central monitoring", 6.2, col=GREY, box=(RX, RY, RW, RH))
    c.box(27.2, 36.2, 20.3, 8.6, "SAP Service Cloud V2", ["with Add-On for Utilities", "Agent desktop, cases, guided moves,", "billing and payment view, e-mail"], "new", tag="S B")
    c.box(48.5, 36.2, 20.3, 8.6, "SAP BTP services", ["Single sign-on (Identity Services)", "SAP Build for extensions, approvals", "AI Units"], "new", tag="R B")
    c.link(37.3, 36.2, 37.3, 34.0); c.text(38.2, 35.7, "SAP-delivered flows", 6, col=GREY); c.link(52, 36.2, 52, 34.0)
    c.box(27.2, 16.5, 27.8, 17.5, "SAP S/4HANA 2025 Utilities", kind="new", tag="R S B", tfs=8.4)
    c.text(28, 31.9, "RISE private cloud, converted from ECC, Fiori, embedded analytics", 6, col=GREY, box=(27.2, 16.5, 27.8, 17.5))
    for x, y, t, l in ((28, 23.8, "Devices and AMI", "Standard AMI framework,\nservice orders (PM)"), (41.4, 23.8, "Billing / Invoicing", "IS-U contract billing"),
                       (28, 17.1, "Contract Accounting", "FI-CA, credit and\ncollections"), (41.4, 17.1, "Supply and finance", "Materials, quality,\nbackflow, finance")):
        b = (x, y, 12.8, 6.2)
        c.box(*b, "", kind="sap", z=4); c.text(x + 0.6, y + 5.7, t, 7.3, True, box=b, z=8); c.text(x + 0.6, y + 3.9, l, 6.5, box=b, z=8)
    c.box(56, 27.0, 12.8, 7.0, "SAP MDM / MDUS", ["Split with Sentryx", "to confirm (L5)"], "open", tfs=7.2); c.text(68.2, 28.2, "R S", 6, True, GREY, ha="right", z=8, box=(56, 27.0, 12.8, 7.0))
    c.link(55, 30.5, 56, 30.5, "-")
    c.box(56, 21.6, 12.8, 4.8, "SAP Cloud ALM", ["Monitoring"], "new", tfs=7.2); c.text(68.2, 22.8, "S", 6, True, GREY, ha="right", z=8, box=(56, 21.6, 12.8, 4.8))
    c.box(56, 16.5, 12.8, 4.5, "Reporting platform", ["After BW: open (L1)"], "open", tfs=7.2)
    for x, k, t in ((0.5, "new", "new"), (9.5, "keep", "kept, connection rebuilt"), (30, "open", "decision open"), (44.5, "end", "ends: CRM 7.0, PI 7.5, Solution Manager 7.2, custom AMI programs, point-to-point links")):
        c.swatch(x, k); c.text(x + 2.7, 2.25, t, 6.4, col=GREY)
    c.save(path)


if __name__ == "__main__":
    import sys, os
    o = sys.argv[1]
    asis(os.path.join(o, "asis_application_architecture.png")); environments(os.path.join(o, "asis_environments.png")); tobe(os.path.join(o, "tobe_application_architecture.png"))
