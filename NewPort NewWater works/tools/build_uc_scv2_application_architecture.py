# -*- coding: utf-8 -*-
"""Utility Client – SAP Service Cloud V2 Application Architecture (Nammiai template).

Structure follows the application-architecture template the user supplied (section layout only, no content):
Introduction · Risks, Issues, Assumptions, Dependencies and Constraints · Functional View (scope, application
view, component listing, integration) · Solution Frameworks · Interim / Transition Architecture · Appendices ·
Document Control. Content comes from the project's own sources: Solution Design v1.1 (tables and text read at
run time), the business process architecture, the CDDs and the SCv2 System Settings workbook. The client name
is replaced by "Utility Client" (name only), like the SCv2 CDDs.

Usage: python build_uc_scv2_application_architecture.py
"""
import os, sys, datetime, collections
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docx
from nnww_docx_style import BrandedDoc
import nnww_signavio_bpmn as B
import nnww_scv2_sysref as SR
import nnww_client_alias as CA
import nnww_enrich as EN

ROOT = os.path.dirname(HERE)
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
SRC = os.path.join(SC, "NNWW_SCv2_Solution_Design_Processes_Developments_Integration_v1.1.docx")
FIG = os.path.join(SC, "figures_aa")
OUT = os.path.join(SC, "Utility_Client_SCv2_Application_Architecture_v1.0.docx")
VER, DATE = "v1.0", datetime.date.today().strftime("%d %B %Y")
os.makedirs(FIG, exist_ok=True)

# ---------------------------------------------------------------- read the solution design (tables + bullets by heading)
_sd = docx.Document(SRC)
TABLES, TEXT = collections.defaultdict(list), collections.defaultdict(list)
_cur = ""
for el in _sd.element.body.iterchildren():
    tag = el.tag.split("}")[1]
    if tag == "p":
        p = docx.text.paragraph.Paragraph(el, _sd)
        if p.style.name.startswith("Heading"):
            _cur = p.text.strip()
        elif p.text.strip():
            TEXT[_cur].append(p.text.strip())
    elif tag == "tbl":
        t = docx.table.Table(el, _sd)
        TABLES[_cur].append([[c.text.strip() for c in r.cells] for r in t.rows])


def tab(key, i=0):
    """First (or i-th) table under the heading that starts with key -> (header, rows)."""
    for h, ts in TABLES.items():
        if h.startswith(key) and len(ts) > i:
            return ts[i][0], ts[i][1:]
    raise KeyError(key)


def txt(key):
    for h, ps in TEXT.items():
        if h.startswith(key):
            return ps
    return []


def bullets(D, items):
    for t in items:
        lead, _, rest = t.partition(". ") if ". " in t[:60] else ("", "", t)
        D.bullet(rest, lead + ".") if lead and len(lead) < 60 else D.bullet(t)


# ---------------------------------------------------------------- figure: application landscape (no client name)
def landscape(path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    G, B_, O, K, GR = "#1F8A4C", "#2F5F8F", "#B7791F", "#555555", "#F3F7F2"
    fig, ax = plt.subplots(figsize=(13, 7.4), dpi=170)
    ax.set_xlim(0, 130); ax.set_ylim(0, 76); ax.axis("off")

    def box(x, y, w, h, title, lines, col, fill="white", fs=8.6):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.25,rounding_size=1.2", lw=1.6, ec=col, fc=fill))
        ax.text(x + 1.2, y + h - 2.0, title, fontsize=fs + 1.4, fontweight="bold", color="#1C1F1D", va="top")
        for i, l in enumerate(lines):
            ax.text(x + 1.2, y + h - 5.4 - i * 2.75, l, fontsize=fs, color="#1C1F1D", va="top")

    def arrow(x1, y1, x2, y2, label="", col=K):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1), arrowprops=dict(arrowstyle="<|-|>", color=col, lw=1.3))
        if label:
            ax.text((x1 + x2) / 2 + 0.6, (y1 + y2) / 2 + 0.6, label, fontsize=7.6, color=col)

    ax.text(1, 75.5, "Utility Client – target application landscape for customer service", fontsize=14, fontweight="bold", color="#1C1F1D", va="top")
    box(1, 56, 28, 14, "Customer channels", ["Phone with IVR self-service", "Customer portal and app", "E-mail, chat, walk-in"], K, fs=8.2)
    box(33, 56, 30, 14, "Zoom Contact Center / IVR", ["Telephony, ACD, recording", "CTI softphone in SCv2"], K, fs=8.2)
    box(91, 56, 38, 14, "Identity and access", ["SAP Identity Authentication", "Federated to the client directory", "SAP Build Work Zone launchpad"], O)
    box(1, 22, 38, 27, "SAP Service Cloud V2", ["+ Add-On for Utilities", "Agent desktop, Customer Hub", "Interactions, cases, routing, SLA", "Knowledge, e-mail, chat", "Guided move-in / move-out", "Financials, collections, deposits", "Business roles, extensibility"], G, fill=GR)
    box(46, 22, 38, 27, "SAP Integration Suite", ["Cloud Integration", "  SAP SCv2 Utilities packages", "  (master data, premise,", "  contract account)", "API Management", "Cloud Connector to S/4HANA", "Monitoring and alerting"], O)
    box(91, 22, 38, 27, "SAP S/4HANA Utilities", ["System of record:", "BP, contract account, contract", "Premise, installation, device", "Billing, invoicing, FI-CA", "Payments, collections, deposits", "Move-in / move-out, BRFplus rules", "S/4HANA Service, PM, BPEM"], B_)
    box(1, 2, 128, 12, "External and retained systems (through SAP Integration Suite)", [
        "AMI head-end · Field mobility · Asset / work management (CMMS) · GIS · Customer portal, IVR and payment gateway",
        "Payment plan provider · Bank (ACH) · City finance · Print provider · Third-party jurisdictions · Fleet · KPI reporting"], K)

    def link(x1, y1, x2, y2, label="", lx=None, ly=None, col=K, style="<|-|>"):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1), arrowprops=dict(arrowstyle=style, color=col, lw=1.3, shrinkA=0, shrinkB=0, mutation_scale=12))
        if label:
            ax.text(lx, ly, label, fontsize=7.8, color=col, ha="center")
    link(39.6, 36, 45.4, 36, "JSON", 42.5, 37.6)
    link(84.6, 36, 90.4, 36, "SOAP", 87.5, 37.6)
    link(65, 21.3, 65, 14.7, "REST / SFTP / RFC", 72, 17.4)
    link(15, 55.4, 15, 49.6)
    link(29.4, 63, 32.6, 63)
    link(36, 55.4, 36, 49.6, "CTI", 38.6, 52)
    link(110, 55.4, 110, 49.6, "SSO", 112.4, 52, col=O, style="-|>")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


LAND = os.path.join(FIG, "aa_landscape.png")
landscape(LAND)

# ---------------------------------------------------------------- the document
D = BrandedDoc("Utility Client  |  SAP Service Cloud V2 – Application Architecture", f"Nammiai  |  Application Architecture {VER}")
D.title("Application Architecture", "SAP Service Cloud V2 with the Add-On for Utilities, SAP Integration Suite and SAP S/4HANA Utilities",
        f"Utility Client  |  {VER}  |  {DATE}")
D.h("Document control", 2)
D.table(["Version", "Date", "Change", "Author"], [(VER, DATE, "First issue for Utility Client review", "Nammiai Solution Team")], [0.8, 1.2, 3.5, 1.5])

# 1 Introduction
D.h("1. Introduction")
D.h("1.1 Purpose", 2)
D.body("This document describes the application architecture for the Utility Client's customer service and contact-centre solution: the applications, their roles "
       "and system-of-record boundaries, how they integrate, the frameworks that run across them (exceptions, integration, security, extensions) and how the "
       "architecture moves from today's landscape to the target. It is the reference for the configuration design documents (CDDs), the functional and "
       "technical specifications, and the test and cutover plans.")
D.h("1.2 References", 2)
D.table(["Document", "Use in this architecture"], [
    ("Solution Design – Processes, Developments and Integration v1.1", "Source of the target architecture, developments, interface inventory and risks"),
    ("SCv2 Configuration Guide v1.2 and CDD-01 to CDD-09 v0.1", "Configuration of each architecture component"),
    ("Business Process Documents BPD-01 to BPD-08 and BPD Catalogue v1.4", "Business processes and requirements in scope"),
    ("Security and Roles Design v1.0", "Identity, business roles and access"),
    ("Data Migration Design and Cutover Plan", "Transition from the current landscape"),
    (f"SCv2 System Settings Configuration Workbook {SR.WB_VER} / Reference {SR.REF_VER}", "Service Cloud V2 settings and SAP-delivered utilities services"),
    ("SAP Solution Guide for Service Cloud Version 2; Add-On for Utilities guide; SCv2 Utilities Integration with SAP S/4HANA", "SAP standard capability and limits"),
], [3.3, 3.7], size=8)
D.h("1.3 Key architectural and design principles", 2)
bullets(D, txt("3.2 Design principles"))
D.bullet("SAP Clean Core: extensions use released APIs, Service Cloud V2 extensibility and, where needed, SAP BTP – no modification of SAP code or SAP integration content.", "Clean Core.")
D.h("1.4 Key business requirements", 2)
h, rows = tab("2.2 Requirements traceability")
D.table(h, rows, [1.2, 2.6, 3.2], size=7.6)
D.body("Section references (§) and Appendices B and C in the right-hand column point to the Solution Design v1.1; RFP and Attachment references point to the Utility Client's RFP.")
D.h("1.5 Current landscape", 2)
for t in txt("2.1 Current state"):
    D.bullet(t)
D.h("1.6 Glossary", 2)
D.table(["Term", "Meaning"], [
    ("SCv2", "SAP Service Cloud Version 2 (SAP Sales and Service Cloud V2)"), ("Add-On for Utilities", "SAP's utilities extension of Service Cloud V2: Customer Hub, moves, financials, premise"),
    ("S/4HANA Utilities", "SAP's utilities core (IS-U, FI-CA, device management, billing)"), ("BP / CA", "Business partner / contract account"),
    ("PoD", "Point of delivery"), ("BPEM", "Business Process Exception Management (S/4 clarification cases)"), ("FEH / PPO", "Forward Error Handling / Post-Processing Office for failed messages"),
    ("iFlow", "Integration flow in SAP Cloud Integration"), ("BRFplus", "S/4 rule engine used for move, deposit and order rules"),
    ("CDD", "Configuration Design Document"), ("FRICE-W", "Forms, reports, interfaces, conversions, enhancements, workflows"),
    ("Clean Core", "SAP principle: keep the standard unmodified; extend only through released interfaces"),
], [1.5, 5.5], size=8)

# 2 RAID
D.h("2. Key Risks, Issues, Assumptions, Dependencies and Constraints")
D.h("2.1 Risks and open decisions", 2)
h, rows = tab("11. Risks")
D.table(h, rows, [0.3, 1.6, 1.6, 2.5, 1.0], size=7.4)
D.h("2.2 Assumptions", 2)
for t in ["SAP S/4HANA Utilities is the system of record for all utilities data; Service Cloud V2 stores identity data, interactions and cases.",
          "SAP Integration Suite is the only integration hub (three tenants: development, quality, production).",
          "SAP-delivered SCv2 Utilities integration packages are used as delivered (copied and configured, never edited).",
          "Contact-centre telephony is provided by a platform still to be selected and integrated through the SCv2 CTI widget.",
          "Configuration values in the CDDs are proposals until confirmed in the business process workshops."]:
    D.bullet(t)
D.h("2.3 Dependencies", 2)
D.table(["Dependency", "Needed for"], [
    ("Tenant provisioning: SCv2, Integration Suite, Identity Authentication", "All configuration (CDD-01)"),
    ("S/4HANA Utilities release with the SCv2 utilities notes and CVI complete", "Utilities add-on services and replication (CDD-06, CDD-08)"),
    ("Cloud Connector, certificates and SOA Manager endpoints", "Every SCv2 → S/4HANA call (CDD-08)"),
    ("S/4HANA Service licence and maintenance service configuration", "Service orders from cases (CDD-07)"),
    ("Zoom Contact Center / IVR (named in the SOW): CTI connector and test tenant", "CTI, screen-pop, IVR hand-off (CDD-03)"),
    ("Partner test and production endpoints (AMI, field, portal, payments)", "System integration test and go-live"),
], [3.6, 3.4], size=8)
D.h("2.4 Constraints", 2)
h, rows = tab("4. What SCv2 Utilities Delivers")
D.body("SAP-stated limits of the Add-On for Utilities shape the design:")
D.table([h[0], h[2]], [(r[0], r[2]) for r in rows if r[2] and r[2] not in ("—", "-")], [1.8, 5.2], size=7.6)
for t in txt("8.7 Monitoring"):
    if "budget" in t.lower():
        D.bullet(t, "Message volume.")

# 3 Functional view
D.h("3. Functional View")
D.h("3.1 Functional scope", 2)
D.body(txt("1. Executive")[0] if txt("1. Executive") else "")
D.h("Scope boundaries", 3)
h, rows = tab("3.1 Component roles")
D.table(h, rows, [1.8, 2.8, 2.4], size=7.6)
D.h("Initial gap analysis", 3)
h, rows = tab("5. Service Cloud V2 Business Process Catalogue")
D.body("Every in-scope process is classified by how it is fulfilled; only the gaps become developments (section 4.4).")
D.table(h, rows, [0.6, 1.4, 3.2, 1.8], size=7.6)
D.h("3.2 Application view by capability", 2)
D.body("Each capability lists its processes and the application that delivers them. 'Fulfil.' is the fulfilment code from the gap analysis above.")
for key in [k for k in TABLES if k[:4] in {f"5.{i} " for i in range(1, 10)} | {"5.10", "5.11"}]:
    D.h(key.split(" ", 1)[1], 3)
    h, rows = TABLES[key][0][0], TABLES[key][0][1:]
    D.table(h[:5], [r[:5] for r in rows], [0.5, 1.7, 0.6, 3.6, 0.6], size=7.2)
D.h("3.3 Component listing", 2)
D.h("SAP applications and components", 3)
D.figure(LAND, "Figure 1 – Utility Client target application landscape", width=7.0)
h, rows = tab("4. What SCv2 Utilities Delivers")
D.body("SAP Service Cloud V2 Add-On for Utilities – capability used as standard:")
D.table(h[:2], [r[:2] for r in rows], [1.8, 5.2], size=7.6)
D.h("Non-SAP components", 3)
h, rows = tab("8.4 SCv2")
D.table(h, rows, [1.9, 1.9, 2.4, 0.8], size=7.4)
D.h("Impact on retained and retired applications", 3)
h, rows = tab("7.2 What happens to CRM")
D.table(h, rows, [2.0, 0.8, 4.2], size=7.6)
D.h("3.4 Application integration and interfaces", 2)
for t in txt("8.1 Integration principles"):
    D.bullet(t)
D.h("Service Cloud V2 ↔ S/4HANA Utilities: replication", 3)
h, rows = tab("Replication (S/4")
D.table(h, rows, [1.5, 2.0, 1.7, 1.8], size=7.4)
D.h("Service Cloud V2 ↔ S/4HANA Utilities: synchronous services", 3)
h, rows = tab("Synchronous services")
D.table(h, rows, [2.0, 2.6, 2.4], size=7.4)
D.h("Service orders", 3)
h, rows = tab("Service orders (SCv2")
D.table(h, rows, [0.5, 2.2, 4.3], size=7.4)
D.h("Custom integration flows", 3)
h, rows = tab("8.3 SCv2")
D.table(h, rows, [0.7, 2.6, 1.0, 1.5, 1.2], size=7.4)
D.h("S/4HANA ↔ external systems", 3)
h, rows = tab("8.5 S/4HANA")
D.table(h, rows, [1.8, 0.4, 1.3, 2.5, 1.0], size=7.2)
D.h("End-to-end scenarios", 3)
h, rows = tab("8.6 End-to-end")
D.table(h, rows, [1.8, 5.2], size=7.4)

# 4 Solution frameworks
D.h("4. Solution Frameworks")
D.h("4.1 Exception management framework", 2)
D.body("Exceptions are caught where they occur and surfaced to the team that owns the fix; no exception is left only in a technical log.")
D.table(["Layer", "Where exceptions are caught", "How they are handled", "Owner"], [
    ("Service Cloud V2", "Dry-run validation in guided moves; service call errors on the Customer Hub", "Errors block submission, warnings need agent acknowledgement; agent raises a case", "Customer service"),
    ("Integration Suite", "Failed messages in Cloud Integration; certificate expiry", "Message monitoring with alerting to the 24/7 support team; restart after the fix", "Integration support"),
    ("S/4HANA web services", "SOA Manager / SRT logs; FEH / PPO for asynchronous replication", "Post-processing office: correct and reprocess", "S/4HANA support"),
    ("S/4HANA business", "BPEM clarification cases (payments, billing outsorts, implausible reads)", "Worked in S/4 Fiori; visible to agents on the SCv2 Exceptions tab", "Back office"),
    ("Cross-system events", "S/4, AMI and field events that need customer follow-up", "System-generated SCv2 cases routed to the owning team", "Customer service / field"),
    ("Audit", "Every SCv2-initiated S/4 change", "Logged with the agent's identity in ISU_C4C_V2_AUDIT and retained for audits", "Security / audit"),
], [1.2, 2.0, 2.6, 1.2], size=7.6)
D.h("4.2 Integration framework", 2)
D.table(["Pattern", "Used for", "Technology"], [
    ("Replicate identity", "BP, contract account, premise / connection object, point of delivery", "S/4 outbound → Cloud Integration → SCv2 (asynchronous, initial load + delta)"),
    ("Federate everything else", "Financials, contracts, meter reads, moves, deposits, payment plans", "SCv2 → Cloud Integration → S/4 SOAP services (synchronous)"),
    ("Extend SAP flows", "Client-specific rules on standard flows", "Custom Exit / Request-Response Exit → local iFlow via ProcessDirect"),
    ("Events to cases", "S/4 and partner events needing follow-up", "S/4 outbound message → Cloud Integration → SCv2 case API"),
    ("Partner APIs and files", "Portal, IVR, AMI, payments, print, finance", "API Management (REST, OAuth 2.0) or SFTP"),
], [1.5, 2.6, 2.9], size=7.6)
n_flows = sum(1 for _ in tab("Appendix A")[1])
D.body(f"The SAP SCv2 Utilities integration service list holds {n_flows} integration flows (Appendix A); the client's current landscape has 69 interfaces, all moved to SAP Integration Suite (Appendix B).")
D.h("4.3 Security and identity framework", 2)
for t in txt("9. Security"):
    D.bullet(t)
roles = next((b["values"] for b in EN.get("CDD-01").get("blocks", []) if b["title"] == "Business roles"), [])
if roles:
    D.table(["Business role", "Name", "Access"], [tuple(map(str, r[:3])) for r in roles], [1.3, 2.0, 3.7], size=7.4)
D.h("4.4 Extension framework (Clean Core)", 2)
D.body("Standard first; configuration and adaptation second; extensions only for a documented gap, built in Service Cloud V2 extensibility, released S/4 extension points or SAP BTP.")
h, rows = tab("6. Required Developments")
D.table(h, rows, [0.6, 0.8, 1.6, 1.8, 1.2, 0.5, 0.5], size=7.0)

# 5 Interim / transition architecture
D.h("5. Interim and Transition Architecture")
D.body("The architecture moves from the current CRM 7.0 front office to Service Cloud V2 in phases, with a parallel run and a planned cutover; the retired CRM remains available read-only as a fallback reference after go-live.")
h, rows = tab("10. Data Migration", 1)
D.table(h, rows, [1.4, 3.8, 1.8], size=7.6)
D.h("Data migration approach", 3)
h, rows = tab("10. Data Migration", 0)
D.table(h, rows, [1.8, 5.2], size=7.6)

# Appendices
D.h("Appendices")
D.h("Appendix 1 – Business processes in scope", 2)
A = B.architecture()
D.table(["BPD", "Process area", "Processes"], [(g["bpd"] + " " + g["title"], a["id"] + " " + a["name"], "; ".join(f"{p['id']} {B.short(p['name'])}" for p in a["procs"]))
                                               for g in A if g["track"] == "SCv2" for a in g["areas"]], [1.6, 1.8, 3.6], size=7.0)
D.h("Appendix 2 – SAP usage overview", 2)
D.table(["SAP product", "Used for"], [
    ("SAP Service Cloud V2 + Add-On for Utilities", "Agent desktop, interactions, cases, knowledge, e-mail and chat, guided moves, utilities customer views"),
    ("SAP S/4HANA Utilities", "Customer, contract and device master data; billing, FI-CA, collections, deposits, moves; BRFplus rules; BPEM"),
    ("SAP S/4HANA Service / PM", "Maintenance service orders created from cases and executed in the field"),
    ("SAP Integration Suite", "Cloud Integration, API Management, Cloud Connector, monitoring"),
    ("SAP Identity Authentication, SAP Build Work Zone", "Single sign-on and launchpad"),
    ("SAP AI Units (Joule, generative AI)", "Case summaries, e-mail drafts, consumption summary"),
], [2.4, 4.6], size=8)
D.h("Appendix 3 – Process to application mapping", 2)
rows = []
for g in A:
    if g["track"] != "SCv2":
        continue
    for a in g["areas"]:
        for p in a["procs"]:
            sysset = list(dict.fromkeys(B.SYSNAME.get(s.get("system"), s.get("system")) for s in p["steps"] if s.get("system")))
            order = {n: i for i, n in enumerate(B.SYS_ORDER)}
            rows.append((p["id"], B.short(p["name"]), ", ".join(sorted(sysset, key=lambda n: order.get(n, 99)))))
D.table(["ID", "Process", "Applications used"], rows, [0.5, 3.0, 3.5], size=7.0)
D.h("Appendix 4 – SAP SCv2 Utilities integration service list", 2)
h, rows = tab("Appendix A")
D.table(h, rows, [2.4, 2.4, 2.2], size=6.6)
D.h("Appendix 5 – Interface inventory", 2)
h, rows = tab("Appendix B")
D.table(h, rows, [0.3, 2.6, 0.5, 1.0, 1.0, 1.6], size=6.6)

D.h("Document Control")
D.table(["Item", "Detail"], [("Document", "Utility Client – SAP Service Cloud V2 Application Architecture"), ("Version", VER), ("Date", DATE),
                             ("Status", "For Utility Client review"), ("Prepared by", "Nammiai Solution Team"), ("Approver", "[Utility Client architecture lead]")], [1.5, 5.5], size=8)
try:
    D.save(OUT)
except PermissionError:
    sys.exit("SKIPPED (open in Word): " + OUT)
left = CA.alias_docx(OUT)
print(OUT, "| client name left:", left)
