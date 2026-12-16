# -*- coding: utf-8 -*-
"""NNWW – consolidated CRM 7.0 to SAP Service Cloud V2 migration document (11 December 2026).

Consolidates the CRM 7 Functional Guide and the CRM 7 Migration Assessment (two versions) with the current project
documents: Data Migration Design v1.3, Step-by-Step Guide v1.4, Cutover Plan v1.4.
Output: Latest Docs/Data Migration/NNWW_CRM7_to_SCv2_Consolidated_Migration_Document_v1.4.docx
"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches
from nnww_docx_style import BrandedDoc
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ROOT = os.path.dirname(HERE)
SC = os.path.join(ROOT, "Solution Design", "Service Cloud")
OUT = os.path.join(SC, "Latest Docs", "Data Migration", "NNWW_CRM7_to_SCv2_Consolidated_Migration_Document_v1.4.docx")
DATE = "15 December 2026"

# ---------------------------------------------------------------- figure
FIG = os.path.join(ROOT, "Solution Design", "Service Cloud", "figures_scv2", "fig_crm7_migration_routes.png")


def figure():
    plt.rcParams["font.family"] = "Segoe UI"
    f, ax = plt.subplots(figsize=(9.6, 4.3), dpi=200)
    ax.set_xlim(0, 96); ax.set_ylim(0, 43); ax.axis("off")

    def box(x, y, w, h, head, txt, fill, fg):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.8", fc=fill, ec="#0F5132", lw=1.1))
        ax.text(x + w / 2, y + h - 1.7, head, ha="center", va="center", fontsize=9, fontweight="bold", color=fg)
        ax.text(x + w / 2, y + (h - 2.6) / 2, txt, ha="center", va="center", fontsize=7.4, color=fg, linespacing=1.35)

    def arrow(a, b, t="", dy=0.9, dx=0):
        ax.annotate("", b, a, arrowprops=dict(arrowstyle="-|>", color="#1B8A4C", lw=1.5))
        if t:
            ax.text((a[0] + b[0]) / 2 + dx, (a[1] + b[1]) / 2 + dy, t, ha="center", va="bottom", fontsize=7.2, color="#0F5132")

    box(1, 26, 21, 14, "SAP CRM 7.0", "Interaction records, requests,\ntasks, notes, attachments,\nquotes, screens, Z fields", "#EEF6F0", "black")
    box(1, 3, 21, 14, "ECC IS-U", "Customers, contract accounts,\npremises, devices, contracts,\nbills, payments", "#EEF6F0", "black")
    box(37, 26, 22, 14, "Staging area", "Map, remove duplicates,\nresolve customer IDs,\nhold rejected rows", "white", "black")
    box(37, 3, 22, 14, "S/4HANA Utilities", "System of record after\nconversion and CVI", "white", "black")
    box(74, 17, 21, 14, "Service Cloud V2", "24-month history, open cases,\nreplicated customers, accounts\nand premises", "#0F5132", "white")
    box(74, 35.5, 21, 6.5, "City archive (Laserfiche)", "Older history, attachments", "#EEF6F0", "black")
    arrow((22, 33), (37, 33), "Extract + delta")
    arrow((22, 10), (37, 10), "S/4 conversion")
    arrow((59, 31), (74, 27), "Data Import", 0.6, 1.5)
    arrow((59, 36.5), (74, 38.5), "Archive extract", 1.0, -1)
    arrow((59, 12), (74, 20), "Replication", 1.4, -2.5)
    arrow((84.5, 17), (59, 5.5), "", 0)
    ax.text(79, 8.3, "Live read of bills, payments,\nreads, contracts, dunning", ha="center", va="center", fontsize=7.2, color="#0F5132")
    f.savefig(FIG, bbox_inches="tight", pad_inches=0.05); plt.close(f)


import textwrap
import nnww_crm7_use_cases as U
FD = os.path.dirname(FIG)
KIND = {"": ("#EEF6F0", "#0F5132", "black"), "*": ("#FFF4DC", "#B7791F", "black"), "~": ("#EDEDED", "#6B7280", "black")}


def lanes(path, rows, n=6):
    """Two-lane flow: rows = [(lane title, colour, steps)]"""
    f, ax = plt.subplots(figsize=(9.6, 0.98 * len(rows)), dpi=170)
    ax.set_xlim(0, 120); ax.set_ylim(0, 12 * len(rows)); ax.axis("off")
    for k, (title, col, steps) in enumerate(rows):
        y = 12 * (len(rows) - 1 - k)
        ax.add_patch(FancyBboxPatch((0.4, y + 0.9), 11.2, 10.2, boxstyle="round,pad=0,rounding_size=0.7", fc=col, ec=col))
        ax.text(6, y + 6, title, ha="center", va="center", fontsize=7.6, fontweight="bold", color="white")
        w = min(21.5, (106 - 3 * (len(steps) - 1)) / len(steps))
        for i, st in enumerate(steps):
            kind = st[0] if st[0] in "*~" else ""
            fc, ec, tc = KIND[kind]
            x = 13.6 + i * (w + 3)
            ax.add_patch(FancyBboxPatch((x, y + 0.9), w, 10.2, boxstyle="round,pad=0,rounding_size=0.7", fc=fc, ec=ec, lw=1))
            txt = textwrap.fill(st.lstrip("*~").replace(", ~", ", ").replace("*", ""), int(w * 0.98), break_long_words=False)
            ax.text(x + w / 2, y + 6, txt, ha="center", va="center", fontsize=7.0, color=tc, linespacing=1.15)
            if i:
                ax.annotate("", (x - 0.1, y + 6), (x - 3, y + 6), arrowprops=dict(arrowstyle="-|>", color="#0F5132", lw=1.2, shrinkA=0, shrinkB=0))
    f.savefig(path, bbox_inches="tight", pad_inches=0.03); plt.close(f)


figure()
for u in U.UC:
    lanes(os.path.join(FD, f"fig_crm7_{u['id'].lower()}.png"), [("CRM 7.0\ntoday", "#4B5563", u["crm"]), ("Service\nCloud V2", "#0F5132", u["svc"])])
lanes(os.path.join(FD, "fig_crm7_screens.png"), [
    ("CRM 7.0\ntoday", "#4B5563", ["Screens: WebClient views, business role, navigation bar", "Business objects: BOL and GenIL", "CRM database with Z fields", "Actions (PPF) and workflow", "*Launcher to ECC and web"]),
    ("Service\nCloud V2", "#0F5132", ["Screens: standard views, adapted by role", "Cases, accounts, extension fields", "*S/4HANA data read live", "Routing, autoflow, approval", "~Links and embedded pages"])])
lanes(os.path.join(FD, "fig_crm7_contract_model.png"), [
    ("CRM 7.0\ntoday", "#4B5563", ["Business partner", "Business agreement", "CRM contract with product", "Point of delivery", "Installed base: premise, device"]),
    ("IS-U /\nS/4HANA", "#B7791F", ["*Business partner", "*Contract account (FI-CA)", "*Supply contract (or supply and distribution)", "*Point of delivery and installation", "*Premise, connection object, device"]),
    ("Service\nCloud V2", "#0F5132", ["Account or Individual Customer (copy)", "Contract Account (copy)", "*Contract read live", "Point of delivery (copy)", "Premise (copy); *device read live"])])

D = BrandedDoc("Newport News Waterworks  |  CRM 7.0 to SCv2 Migration", f"v1.4  |  {DATE}")


FIGN = 0


def pic(path, caption, width=5.6):
    D.doc.add_picture(path, width=Inches(width))
    D.doc.paragraphs[-1].paragraph_format.keep_with_next = True
    D.doc.paragraphs[-1].paragraph_format.space_after = Pt(2)
    global FIGN
    FIGN += 1
    caption = f"Figure {FIGN} – " + caption.split(" – ", 1)[1]
    r = D.doc.add_paragraph().add_run(caption)
    r.italic = True; r.font.size = Pt(8.5)


def guide(name, caption):
    pic(os.path.join(os.path.dirname(FIG), f"fig_crm7_guide_{name}.png"), caption)


def link(text, url):
    p = D.doc.add_paragraph(style="List Bullet")
    r_id = D.doc.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), r_id)
    r = p.add_run(text); r.font.size = Pt(8.5); r.font.underline = True
    from docx.shared import RGBColor
    r.font.color.rgb = RGBColor(0x1B, 0x8A, 0x4C)
    h.append(r._r); p._p.append(h)
    p.paragraph_format.space_after = Pt(1)


D.title("CRM 7.0 to Service Cloud V2 – Consolidated Migration Document",
        "What CRM holds, where each item goes, how it is moved, checked and cut over", "Newport News Waterworks – CRM 7.0 Replacement (RFP #26-2778-1108)")
D.table(["Item", "Detail"], [
    ["Version / date", f"v1.4 – {DATE} – draft for review"],
    ["Readers", "NNWW data owner, Customer Service, records management, S/4HANA programme, migration and integration teams"],
    ["Change in v1.4", "Compared with the Data Migration Design v1.3 and the Step-by-Step Guide v1.4. The cutover table (section 10) has the missing preparation and check steps, and the delta extract moves from Friday to Saturday. Customer links are resolved again with the production ID mapping (8.2). Repeated e-mail files need a check (8.3). New risk for the import on Saturday (9, 11). New limits for the rehearsal in production (9) and for decision C-D1 (15). Three other documents still show the old timing (section 2)"],
    ["Change in v1.3", "Development numbers follow the CRM Developments Inventory v2.2: 101 developments instead of 97. UC-11 adds numbers 98 and 99, UC-26 adds 100, 101 and 102. Number 61 was a duplicate and is not used. Migration scope, rules and dates do not change"],
    ["Change in v1.2", "Adds the CRM Extensibility Overview: 28 use cases with diagrams (annex B), technical inventory (7.2), screen architecture (3.4) and contract model (3.3). v1.1 used the updated Functional Guide: six process diagrams; CRM functions with their SvC replacement (sections 3.1–3.5); workshop questions (15.1)"],
    ["Consolidates", "SAP CRM 7.0 Functional Guide (updated 11 December 2026); SAP CRM Service, Utilities Sales and WebClient Extensibility Overview; CRM Migration Assessment (two versions, see section 2)"],
    ["Aligned with", "Data Migration Design v1.3, Data Migration Step-by-Step Guide v1.4, Cutover Plan v1.4, CRM Developments Inventory v2.2"],
    ["Detailed steps", "Programs, rules and run sheets stay in the Step-by-Step Guide and the Run Sheet v1.4"],
], [1.4, 5.6], size=8)

# ---------------------------------------------------------------- 1
D.h("1. Summary")
D.body("CRM 7.0 is not converted as a system. Each kind of information goes to the place that will own it after go-live.")
D.table(["Destination", "What goes there"], [
    ["Replicate from S/4HANA", "Customers, relationships, contract accounts, premises, points of delivery, service products. CRM copies are not imported."],
    ["Import into Service Cloud V2", "24 months of interaction history with notes; open requests and follow-ups as cases; organisation data and service catalogs"],
    ["Read live in S/4HANA", "Contracts, meter reads, bills, payments, dunning, back-office exceptions"],
    ["Archive (Laserfiche)", "Interaction history older than 24 months; all attachments, opened by link"],
    ["Rebuild or retire", "Screens, launcher links, Z fields, actions, workflows, alerts, middleware"],
], [1.9, 5.1], size=8)
pic(FIG, "Figure 1 – Migration routes from CRM 7.0", 5.5)
D.body("Points that need attention now:")
for lead, t in (
    ("Customer ID check.", "No interaction or case is imported until its CRM customer resolves to one S/4HANA business partner and one SvC customer."),
    ("Timing of the bulk history.", "The plan is to stage it four weeks before go-live and import it on the cutover weekend. Importing it earlier is possible only if customers are replicated early (decision C-D1), and S/4HANA production does not exist before the cutover Friday. A slow import on Saturday puts checkpoint CP3 at risk, so mocks 2 and 3 must measure it."),
    ("Gaps.", "Closed service requests and CRM quotes and sales contracts have no agreed target. Work waiting for approval needs a check against double posting (section 7)."),
    ("History on the timeline.", "SvC production keeps timeline events for 2 years. With a 24-month load, the oldest records may disappear soon after go-live. Confirm this with SAP."),
):
    D.bullet(t, lead)

# ---------------------------------------------------------------- 2
D.h("2. Sources and differences resolved")
D.body("Five files were supplied. Files “-1” and “-2” of the assessment are identical. The third assessment file is a shorter version without the cutover checklist and recovery steps. "
       "The assessments and the Functional Guide use the Data Migration Design v1.0; the current version is v1.3. The Extensibility Overview describes SAP CRM in general, not the NNWW system.")
D.table(["Topic", "What the documents say", "Used in this document"], [
    ["Bulk history, T-4 weeks", "Design v1.3 §10, Step-by-Step Guide v1.4 part G, Cutover Plan v1.4, longer assessment and Functional Guide: stage at T-4, import after the ID check. Short assessment: import at T-4 only if the ID mappings are available by then", "Stage at T-4 weeks, import on the cutover weekend (Cutover Plan C008, C035). Decision C-D1 stays open"],
    ["Old timing still shown", "Conversion Technical Design v1.1: import into production at T-4 weeks. Step-by-Step Guide v1.4, part D: bulk history “is loaded four weeks before go-live”, against its own part G. Cutover Plan v1.4, section 5: names the Guide and Run Sheet v1.3 and calls the early import the guide's preferred timing", "Not used. These texts need a correction (section 16)"],
    ["Load order of master data", "Assessment body: reconcile business partners first. Design and assessment project section: contract accounts, premises and points of delivery, then business partners", "Contract accounts → premises → points of delivery → business partners → products"],
    ["Attachments", "Assessment general section: SvC Document Service as an option. Design: SvC Data Import cannot load attachments", "Archive in Laserfiche and link (link type ZLFC)"],
    ["Open requests", "Assessment and guide: to cases, no case types named", "One of 15 case types by mapping (section 6.2)"],
    ["Back-office exceptions", "Assessment: keep in the responsible system", "Open BPEM cases stay in S/4HANA. New ones reach SvC through the event interface D4 after go-live, if D4 is agreed"],
    ["AMI meters (133,500)", "Used for sizing in the assessment", "Not used: AMI is outside SvC"],
    ["CRM sales functions", "Overview: quotations, proposals, commercial contracts. Project documents: only Interaction Center use is visible; Marketing and Sales are outside phase 1 (S-2)", "Treated as not used until a count in CRM shows otherwise"],
    ["Move process", "Overview: guided procedures in CRM. NNWW: CRM workflows and own programs (developments 22–41)", "The NNWW way is described (UC-11, UC-12)"],
    ["Attachments in CRM", "Overview: technical details not covered", "Storage location is checked in discovery (7.2)"],
    ["T-0", "Assessment: cutover weekend. Cutover Plan: offsets count back from go-live Monday", "Cutover Plan convention"],
], [1.3, 3.2, 2.5], size=7.6)

# ---------------------------------------------------------------- 3
D.h("3. What CRM 7.0 holds today")
D.body("A typical case: a customer calls three times about one high bill. The agent must see all three contacts, who owns the investigation, the evidence, and the result. Each part sits in a different CRM object.")
D.table(["CRM object", "Question it answers", "Target after go-live"], [
    ["Interaction record", "What happened during a contact?", "Phone Call, Email or Task on the customer timeline"],
    ["Service request", "Which issue is still open?", "Case, if open. Closed requests: section 7"],
    ["Notes", "What did the team learn?", "Note with note type ZMIG"],
    ["Attachment or link", "What is the evidence?", "Laserfiche, opened by link"],
    ["Task or follow-up", "Who does what next?", "Case, or part of the parent case, if open"],
    ["Quote and sales contract", "What was offered or agreed?", "To be decided (section 7)"],
    ["Supply contract, contract account", "Who is supplied and who pays?", "S/4HANA; contract accounts are replicated, contracts are read live"],
    ["WebClient screens and launcher", "Where does the agent act?", "SvC customer view, live S/4HANA data, links"],
    ["Z fields, actions, workflows", "What guides the next step?", "S/4HANA fields, SvC extension fields, routing, autoflow, approvals"],
], [1.9, 2.2, 2.9], size=7.8)

D.h("3.1 From contact to resolution", 2)
guide("contact_to_resolution", "Figure 2 – From customer contact to resolution in CRM (source: Functional Guide)")
D.body("The process stays the same in SvC. Only the records and the tools change.")
D.table(["Step in CRM", "In SvC after go-live"], [
    ["Record the contact", "Phone Call with the customer already identified by the Zoom screen-pop. A routine question ends here: no case"],
    ["Find or create the service request", "Check the open cases of the customer first. Then create a case with case type and category"],
    ["Assign team and investigate", "Routing by case type and category to the team queue"],
    ["Site visit: create order, review findings", "Service order from the case. Status changes to Z2 Field Order Created, then Z5 Field Work Completed"],
    ["Record the resolution", "Resolution note on the case. No interface completes a case; the agent does"],
    ["Notify the customer, close", "E-mail from the case or letter from S/4HANA, then complete the case"],
], [2.5, 4.5], size=7.8)
D.body("What a migrated open request must carry: customer, contract account, premise, billing period, category, priority, responsible team, opening date, the date promised to the customer, and the result so far. "
       "Keep the date promised to the customer separate from the system deadline.")

D.h("3.2 Notes and evidence", 2)
D.table(["Type in CRM", "What to preserve", "Target"], [
    ["Internal note", "Parent record, text type, author, time, internal visibility", "Note ZMIG; must stay internal"],
    ["Message sent to the customer", "Exact text, recipient, channel, time", "Email on the timeline, or note if CRM kept only the text"],
    ["File", "Content, name, type, version, source key", "Laserfiche with link ZLFC"],
    ["Link between records", "Both object types, both numbers, direction", "Reference on the case; S/4HANA order number in the note"],
    ["External web link", "Document number, access rights, target", "New link after a test; old addresses may stop working"],
], [1.7, 2.9, 2.4], size=7.8)

D.h("3.3 Products, quotes and contracts", 2)
guide("offer_to_contract", "Figure 3 – From offer to supply contract in CRM (source: Functional Guide)")
D.body("A regulated water move-in normally goes straight to the supply contract. The quote steps apply only if NNWW uses them today.")
D.table(["Object", "What to check in CRM", "After go-live"], [
    ["Product", "ID, division, validity, allowed customer types", "Service products replicate from S/4HANA (M06)"],
    ["Product configuration", "Options, rules, source of each value. A meter size may be a fact of the device, not a customer choice", "S/4HANA device and installation data"],
    ["Quotation", "Items, price basis, expiry, acceptance, follow-on document", "No agreed target (section 7)"],
    ["CRM sales contract", "Parties, items, effective dates, linked supply contract", "No agreed target (section 7)"],
    ["IS-U supply contract", "Supply dates, division, installation", "S/4HANA; read live. Created by the move process"],
    ["Contract account", "Account holder, payment arrangements, contracts", "Replicated from S/4HANA (M03)"],
], [1.4, 3.2, 2.4], size=7.8)

pic(os.path.join(FD, "fig_crm7_contract_model.png"), "x – The same object in CRM, S/4HANA and SvC", 6.9)
D.body("Compare the CRM business agreement with the FI-CA contract account one by one. Check whether CRM uses the model with one contract or with two (supply and distribution); a water utility normally needs only one.")

D.h("3.4 Agent screens and launcher links", 2)
pic(os.path.join(FD, "fig_crm7_screens.png"), "x – Screen architecture: what replaces each CRM layer", 6.9)
D.body("CRM screens, components and own classes cannot be moved. Only the function behind them is rebuilt, if agents still need it.")
D.table(["CRM screen", "SvC replacement", "Test"], [
    ["Identification", "Screen-pop and customer search", "Search by name, account and address; two customers with similar names"],
    ["Account overview", "Customer view with contract accounts and premises", "Change between two premises: every panel must refresh"],
    ["History", "Timeline", "Right order, original agent and date, archive link opens"],
    ["Service request", "Case", "Mandatory fields, status changes, owner"],
    ["Agent inbox", "Case queues of the nine teams", "Queue access, reassignment, overdue cases"],
    ["Billing details", "Live S/4HANA data", "Right account opens; amounts agree with S/4HANA"],
], [1.5, 2.6, 2.9], size=7.8)
guide("transaction_launcher", "Figure 4 – How the Transaction Launcher passes the customer context (source: Functional Guide)")
D.table(["Launcher target (example)", "Passed value", "Replacement"], [
    ["Account balance, transaction FPL9", "Contract account", "Live balance in SvC; link to S/4HANA only if more detail is needed"],
    ["GIS property view", "Premise reference", "External link from the premise. Keep leading zeros"],
    ["Document archive", "Document ID", "Archive link ZLFC"],
], [2.4, 1.5, 3.1], size=7.8)
D.body("Record for every launcher link: button, business role, system, target, passed values, sign-on and what happens on return.")
D.body("Required test: open account A, start the link, change to account B, start it again. The second view must show B. With an account that has no mapping, the agent gets a clear message and never the previous balance. "
       "The target system must check the user's rights itself.")

D.h("3.5 Approval example: leak adjustment", 2)
guide("leak_adjustment", "Figure 5 – Leak adjustment in CRM (source: Functional Guide; the $250 limit is an example, not NNWW policy)")
D.table(["Step in CRM", "In SvC after go-live"], [
    ["Collect the invoice, check eligibility", "High-bill case ZHBL with an adjustment sub-case ZADJ; invoice as evidence"],
    ["Calculate the credit, approval above a limit", "Approval step on ZADJ with the amount bands of BPD-04. The case is locked in Z3 Awaiting approval"],
    ["Post the credit once, save the reference", "Posting in S/4HANA after approval; keep the document number on the case. If the result is unclear, look for the posting in S/4HANA before trying again"],
    ["Rejection", "Reason on the case; inform the customer; no posting"],
], [2.5, 4.5], size=7.8)
D.body("An action in CRM has a schedule condition (is it planned?) and a start condition (may it run?). Record both for every active action, otherwise the new rule may run at the wrong time.")

D.h("3.6 Use cases", 2)
D.body(f"Annex B describes {len(U.UC)} use cases, each with a diagram, what is migrated and what is tested. Together they cover all {len(U.DEVS)} CRM-dependent developments of the inventory v2.2 and all 16 case types.")
D.table(["ID", "Use case", "BPD", "Case type", "Developments", "Build"], [[u["id"], u["title"], u["bpd"], u["types"], U.devs(u), u["builds"]] for u in U.UC], [0.55, 2.2, 0.85, 1.35, 1.1, 0.95], size=7)

# ---------------------------------------------------------------- 4
D.h("4. Migration approach")
D.table(["Option", "Advantages", "Disadvantages"], [
    ["A. Open work and recent history, rest in the archive (chosen)", "Agents work with current cases in SvC. Less conversion effort. Original evidence is kept.", "Archive search, access rights and links must work before CRM is switched off."],
    ["B. Convert the full history", "More records directly in SvC and its reports", "Much more mapping and checking. Dates, relationships and status history lose detail."],
    ["C. Keep CRM read-only during a phased rollout", "Original screens remain available", "Two systems to run. Ownership of open work must be defined. CRM is switched off later."],
], [2.2, 2.3, 2.5], size=7.8)
D.body("Option A is used, with CRM read-only for 60 days after go-live as a reference.")
D.h("4.1 Principles", 2)
for lead, t in (("S/4HANA is the system of record.", "Errors in customer, account or premise data are corrected there, not in the load files."),
                ("No direct converter.", "The SAP sources reviewed for the assessment show no tool that converts CRM 7.0 Utilities to SvC. The SAP transition tools cover Service Cloud V1 to V2. Extraction and transformation are project work."),
                ("Original data stays visible.", "SvC sets created-by and created-on to the import user and time. Original date, original agent and CRM reference go into extension fields."),
                ("Every record can be traced.", "The CRM object ID is the external key. A repeated load must not create duplicates."),
                ("No side effects.", "Test and production loads must not send messages to customers or change S/4HANA.")):
    D.bullet(t, lead)
D.h("4.2 Landscape dependency", 2)
D.body("The delivered utilities integration connects SvC to S/4HANA. If ECC IS-U had to stay after the front-office cutover, SAP would first have to confirm support for that release.")

# ---------------------------------------------------------------- 5
D.h("5. Migration objects")
D.body("IDs M01–M19 are those of the Data Migration Design v1.3.")
D.table(["ID", "Object", "Target", "Method", "Volume known today"], [
    ["M01–M02", "Customers, contacts and relationships", "Account, Individual Customer, Contact", "Replication, after CVI", "357,078 customers to convert, including inactive"],
    ["M03", "Contract accounts", "Contract Account", "Replication", "[x]"],
    ["M04–M05", "Premises, connection objects, points of delivery", "Premise, point of delivery", "Replication", "About 130,000 points of delivery"],
    ["M06", "Service products", "Product", "Replication", "Tens"],
    ["M07", "Organisation, employees, users", "Org unit, Employee, User", "Data Import", "Up to 50 SvC users plus back office"],
    ["M08", "Service catalogs and categories", "Catalog, category", "Data Import", "4 catalogs"],
    ["M09", "Interaction history, 24 months", "Phone Call, Email, Task", "Data Import", "In the order of 230,000 records (114,852 account-inquiry calls a year)"],
    ["M10", "Open follow-ups and service requests", "Case", "Data Import", "[x]; close as many as possible first"],
    ["M11", "Notes", "Note type ZMIG", "Data Import", "With M09 and M10"],
    ["M12", "Attachments", "Archive link ZLFC", "Archive", "[x]"],
    ["M13", "Z-field values such as bankruptcy, critical need, jurisdiction", "Extension fields", "Replication; maintained in S/4HANA", "With M01–M05"],
    ["M14", "Code lists and value mappings", "Code list, value mapping", "Configuration", "–"],
    ["M15", "Knowledge articles and scripts", "Knowledge base", "Written again", "[x]"],
    ["M16", "Consent and marketing permissions", "Consent", "Data Import, if used", "[x]"],
    ["M17", "History older than 24 months", "City archive", "Archive", "[x]"],
    ["M18", "CRM alerts, Interaction Center setup, middleware tables", "None", "Retired with CRM", "–"],
    ["M19", "Contracts, reads, bills, payments, dunning, BPEM", "None: read live", "Not migrated", "–"],
], [0.75, 2.0, 1.5, 1.25, 1.5], size=7.4)
D.body("[x] = measured in discovery by counting CRM transactions by process type, status, age and channel.")

# ---------------------------------------------------------------- 6
D.h("6. Mapping rules")
D.h("6.1 Interaction history", 2)
D.table(["CRM source", "SvC target", "Rule"], [
    ["Customer", "Account or Individual Customer", "CRM customer → S/4HANA business partner → SvC ID mapping. Exactly one match, otherwise hold"],
    ["Channel", "Phone Call, Email or Task", "Calls → Phone Call; e-mails → Email; walk-in, letter, other → Task"],
    ["Class / action", "Service category", "Mapping table; default “Migrated – other”"],
    ["Description", "Subject", "Shortened to the field length"],
    ["Notes", "Note, type ZMIG", "One HTML note with a header per CRM text type"],
    ["Created on / by", "Original Date, Original Agent", "Extension fields; times converted to UTC and checked on samples"],
    ["Contract account, premise", "Extension fields", "S/4HANA numbers with leading zeros, where CRM has the reference"],
    ["Status", "Completed", "Open items follow 6.2"],
    ["CRM number", "External key, CRM Reference", "Mandatory on every record"],
], [1.5, 2.0, 3.5], size=7.8)

D.h("6.2 Open requests and follow-ups to cases", 2)
D.body("Open items are selected by status, not by age. An open request older than 24 months is also migrated, with the context the next agent needs.")
D.table(["Open CRM work", "Case type", "First queue", "BPD"], [
    ["Billing question; high bill; adjustment", "ZBIL; ZHBL; ZADJ", "Customer Service Center; Customer Service Center → Billing; Billing", "BPD-04"],
    ["Payment or arrangement; collections or disconnection", "ZPAY; ZCOL", "Credit & Collections", "BPD-05"],
    ["Third-party request (HRSD and others)", "ZTPJ", "Credit & Collections (confirm)", "BPD-05"],
    ["Move that failed; account maintenance", "ZMOV; ZACC", "Customer Service Center", "BPD-02; BPD-01"],
    ["Meter; field visit; new service; main break", "ZMTR; ZFLD; ZNSV; ZINC", "Metering & AMI; Field Services Dispatch; Engineering / New Service; Field Services Dispatch", "BPD-06"],
    ["Water quality; backflow", "ZWQL; ZBKF", "Water Quality; Cross-Connection", "BPD-07"],
    ["Complaint or compliment", "ZCMP", "Supervisors", "BPD-03"],
], [2.5, 1.4, 2.4, 0.7], size=7.6)
D.body("ZBPM is not a migration target: it is created by S/4HANA events after go-live.")
D.table(["CRM status or priority", "SvC value"], [
    ["Open / in process", "Open / In Process"],
    ["Waiting for approval", "Z3 Awaiting approval"],
    ["Waiting for a third party", "Z7 Awaiting third party"],
    ["Waiting for the customer", "In Process with a note (confirm in BPD-03)"],
    ["Completed or cancelled", "Not migrated as a case. Interactions stay as history; for the request itself see section 7"],
    ["Priority very high / high", "Immediate / Urgent (confirm; SvC has no High)"],
    ["Priority normal / low", "Normal / Low"],
    ["Main break", "Always Immediate"],
    ["Critical need or disconnection pending", "Always Urgent"],
], [3.2, 3.8], size=7.8)
D.body("Imports do not trigger the rules that run when a case is saved. Priority and status must therefore be correct in the load file.")

D.h("6.3 Several tasks for one issue", 2)
for t in ("Group tasks by their parent request. Create one case per issue, not one case per task.",
          "Keep the owner, due date and result of every task. Finished tasks become notes on the case; open tasks are listed in the case with their due date.",
          "Put work of employees who have left in the team queue. The original employee stays visible as Original Agent.",
          "Each supervisor compares the team's open work before and after the migration."):
    D.bullet(t)

D.h("6.4 Attachments and links", 2)
for lead, t in (("Record at extraction:", "file name, type, version, CRM document ID, parent record. After archiving, add the Laserfiche ID."),
                ("Evidence:", "death certificates use attachment type ZDTH and bankruptcy notices ZBNK. Medical certificates are linked to the ZCOL case."),
                ("CRM web links:", "CRM stores some web addresses as attachments. Check the content type before archiving."),
                ("Access:", "the archive checks the user's rights. A restricted user must not open the file, even with the direct link.")):
    D.bullet(t, lead)

D.h("6.5 Customer relationships", 2)
D.body("Landlord or property owner → Z01 property manager / landlord. Authorised contact or power of attorney → Z02 authorised party. Relationships are maintained in S/4HANA and reach SvC only by replication. No automatic e-mails go to Z02.")

# ---------------------------------------------------------------- 7
D.h("7. CRM content without an agreed target")
D.body("The Functional Guide and the assessment describe these items, but the Data Migration Design v1.3 does not assign a full target. The recommendation is a proposal for the workshops.")
D.table(["Item", "Why it matters", "Recommendation", "Decide in"], [
    ["Closed service requests", "The contact is migrated, but the final result sits on the request. A later caller asks “what was decided?”", "Add the resolution and closing date to the note of the linked interaction; archive the full request. Import closed requests as cases only if Customer Service shows a need", "BPD-03"],
    ["CRM quotes and sales contracts", "Active agreements may exist only in CRM", "Count by type and sort into open, active and expired. Give every active one an owner in S/4HANA or archive it with the signed terms", "BPD-02 / BPD-06"],
    ["Work waiting for approval", "A credit could be posted twice or lost", "List at freeze and compare with S/4HANA postings. Already posted: close in CRM. Not posted: ZADJ in Z3, approval runs again in SvC", "BPD-04"],
    ["Future-dated and incomplete moves", "The move may be in S/4HANA, in CRM, or half in each", "Finish or cancel before the freeze. The rest is entered again in S/4HANA after go-live; failed ones become ZMOV", "BPD-02"],
    ["Z fields that exist only in CRM", "The value is lost or has two owners", "Decide per field (see 7.1)", "BPD-01 / BPD-04"],
    ["Sewer and solid waste in moves", "They are on the same contract account as water and must start and stop with it. The SvC move wizard does not show all divisions", "Ask SAP to confirm. If it is not supported, decide between a build (G13) and a step in S/4HANA. Test before mock 2", "BPD-02"],
    ["Customer contacts kept in ECC", "ECC holds its own contacts, some already archived. The 24 months of CRM history may not show them", "Compare a sample of customers. If ECC contacts are needed, archive them with the CRM history", "BPD-03"],
    ["Service notifications still open", "They belong to the back office, but a customer may be waiting", "They stay in S/4HANA. If the customer expects an answer, create one case with the notification number", "BPD-06"],
    ["Launcher links", "Agents lose a daily function", "List by role with target, parameters and sign-on, then replace by live data, a link or a guided step", "All BPDs"],
], [1.35, 1.7, 3.1, 0.85], size=7.4)
D.h("7.1 Z fields, actions and workflows", 2)
D.table(["CRM element", "Example", "Treatment"], [
    ["Value about a customer, account or premise", "Bankruptcy, critical need, GIS reference", "Maintain in S/4HANA before conversion; it replicates (M13)"],
    ["Value about a device", "AMI flag", "Not migrated: read from the device in S/4HANA"],
    ["Value about one issue", "Leak evidence on a complaint", "Case extension field or note. Keep “unknown” different from “no”"],
    ["Contact preference", "Preferred channel", "Check permitted use. Consent is separate (M16)"],
    ["Action (Post Processing Framework)", "Acknowledgement after a complaint", "Autoflow or e-mail template, if BPD-08 wants it"],
    ["Workflow", "Approval of a leak credit", "SvC approval step on ZADJ with the amount bands of BPD-04"],
    ["CRM alert", "Cash only, critical need", "Not migrated: calculated from S/4HANA values. The values must be complete before the load"],
], [2.0, 2.0, 3.0], size=7.8)
D.body("Field names in the Functional Guide (for example Z_LEAK_IND) are examples. The real list comes from the CRM system.")

D.h("7.2 Where to find the settings in CRM", 2)
D.body("Use this list for the discovery extract. The technical names come from the Extensibility Overview and describe SAP standard. They have not been checked in the NNWW system.")
D.table(["Subject", "Look in", "Record", "Afterwards"], [
    ["Screens and roles", "BSP_WD_CMPWB; UI configuration with role keys", "Views in use per role, mandatory fields, own views", "Adapt the SvC views by role"],
    ["Navigation and links", "CRMC_UI_NBLINKS", "Logical links and direct link groups used", "SvC links, or drop"],
    ["Launcher: web addresses", "SM30, view CRMV_IC_LTX_URL", "URL and passed values", "Section 3.4"],
    ["Launcher: transactions", "CRMC_UI_ACTIONWZ; CRMS_IC_CROSS_SYS; own classes from CL_CRM_IC_ABOX_ABSTRACT", "Transaction, system, own logic in the class", "Live view, link or retire"],
    ["Z fields", "Easy Enhancement Workbench (EEWB); Application Enhancement Tool (AET)", "Object, type, length, value list, filled in how many records", "Section 7.1"],
    ["Actions (PPF)", "Action profiles and definitions", "Schedule and start condition, result, last run", "Autoflow, template or retire"],
    ["Workflows", "Workflows started by actions; move, Post Credit and Post Refund workflows", "Open items at the freeze, approvers, limits", "UC-07, UC-11"],
    ["Products", "Master data templates; BRFplus rules; ISU_PROD_COND_GEN", "Products linked to water, sewer and solid waste", "Maintained in S/4HANA"],
    ["Product functions", "Business function CRM_UT_ER_1", "Active or not. Project documents name only ISU_CRM_1 and ISU_CRM_2", "If not active, simplified products are not used"],
    ["Transactions", "CRMD_ORDERADM_H by PROCESS_TYPE", "Count by type, age, status; quotes, contracts, requests, tasks", "Fills the [x] values"],
], [1.15, 2.35, 2.2, 1.3], size=7.2)
D.body(f"The CRM custom code has not been scanned: the Readiness Check covered ECC only. The {len(U.DEVS)} developments are therefore the known list, not a proven complete one. Run a custom-code scan on CRM before the mapping is signed.")

# ---------------------------------------------------------------- 8
D.h("8. Data cleansing and loads")
D.h("8.1 Cleanse before the load", 2)
D.table(["Problem", "Action", "Owner"], [
    ["Duplicate customers", "Merge in S/4HANA before the initial load", "Customer Service"],
    ["Addresses not in USPS format", "Correct in S/4HANA", "Customer Service"],
    ["Address, lock or technical data differs between ECC and CRM", "Run the check reports; S/4HANA is right", "Integrator"],
    ["Interaction without a valid customer", "Link to the right customer or archive only", "Data owner"],
    ["Open CRM activities", "Close or complete; only real open work is migrated", "Supervisors"],
    ["Values that drive alerts (critical need, bankruptcy, cash only, lead service line, backflow)", "Complete in S/4HANA", "Customer Service, Billing, Water Quality"],
], [2.9, 2.7, 1.4], size=7.8)
D.h("8.2 Load order", 2)
D.table(["#", "Step", "Needs"], [
    ["1", "S/4HANA conversion complete; CVI complete", "–"],
    ["2", "SvC configuration, code lists, catalogs, organisation and users", "–"],
    ["3", "Contract accounts → premises and connection objects → points of delivery → customers and relationships → products", "1, 2"],
    ["4", "Export the SvC External ID Mapping, check it, switch on delta replication", "3"],
    ["5", "Resolve the customer links of the staged history again with the production ID mapping (rule T01). Rows without a match are held (10.1)", "4"],
    ["6", "Phone calls → tasks → e-mails → notes, one file per month", "5"],
    ["7", "Open cases with notes and archive links", "4, 6"],
    ["8", "Reconcile and sign off", "6, 7"],
], [0.4, 5.4, 1.2], size=7.8)
D.h("8.3 Limits of SvC Data Import", 2)
for t in ("Up to 50,000 records per CSV file or 25,000 per XLSX file, UTF-8.", "Created-by and created-on cannot be set. Attachments cannot be imported.", "E-mails can be created but not updated. A repeated e-mail file creates duplicates, so check first which rows already exist. For all other records the CRM ID prevents duplicates.",
          "Task logs are kept for 30 days: export them after every load.",
          "Initial Load switch: Design v1.3 lists it for Chat and Phone Call only. The Step-by-Step Guide v1.4 switches it on for all migration files, and the Impex mapping workbook also shows it for Email, to keep the sent date. Check in the tenant in mock 1.",
          "The first replication uses a large number of Integration Suite messages. Agree the one-off volume with SAP."):
    D.bullet(t)

# ---------------------------------------------------------------- 9
D.h("9. Rehearsals")
D.table(["Mock", "When", "Scope", "Passed when"], [
    ["1", "Build phase", "Master data loads; one month of history; the billing example of section 12", "Loads run end to end; mapping rules work"],
    ["2", "Before UAT", "Full initial load, 24 months of history, open cases by case type", "Counts reconcile 100 %; field sample at least [99] %; import time of the history measured"],
    ["3", "T-4 weeks", "Timed dress rehearsal in SvC production with a rehearsal copy of S/4HANA, production volumes and the runbook; SvC production is reset afterwards. The reset must keep, or load again, the organisation and users of T-38 and T-35 (C005, C006)", "Fits the cutover window; timings recorded; go / no-go CP1"],
], [0.5, 1.0, 3.2, 2.3], size=7.8)

# ---------------------------------------------------------------- 10
D.h("10. Cutover")
guide("history_load", "Figure 6 – When the 24 months of history are loaded (source: Functional Guide)")
D.body("The figure shows the final changes before replication. In the Cutover Plan the delta is extracted on Saturday, after replication (C035). Offsets count back from go-live Monday. C-numbers are tasks of the Cutover Plan v1.4, which leads if two documents differ. The 24 months count back from the CRM freeze on Friday 18:00.")
D.table(["When", "Activity", "Owner", "Done when"], [
    ["T-28 (C007, C008)", "Mock 3 signed off. Extract history up to cut-off D1, load to staging, transform. Nothing goes to SvC yet", "Data migration lead", "Extracted = transformed + rejected"],
    ["T-21 (C009)", "Decide every rejected row: link to a customer or archive only", "Customer Service", "No row without a decision"],
    ["T-9 (C017)", "Check code lists, value mappings, catalogs, the 16 case types and the migration fields in production", "SvC functional lead", "Checklist complete"],
    ["T-7 (C021, CP2)", "UAT signed, mappings verified in production, archive access tested, owners and latest decision time confirmed", "Steering committee", "CP2 approved"],
    ["T-7 (C022)", "Close open CRM activities, or mark them for migration with a case type", "Supervisors", "Open-item list agreed"],
    ["T-5 (C023)", "Last run of the cleansing checks in S/4HANA", "Data migration lead", "No open mandatory findings"],
    ["T-4 17:00 (C025)", "No new customers or moves in CRM; urgent ones are logged by hand", "Customer Service", "Freeze notice sent"],
    ["Fri 18:00 (C026)", "CRM read-only. After that no record can be added or missed. S/4HANA conversion runs", "Cutover manager", "Read-only confirmed"],
    ["Sat (C029–C034)", "Replicate master data in the order of 8.2; export and check the ID mapping; switch on delta replication", "Data migration lead", "100 % mapped, no duplicates"],
    ["Sat (C035)", "Extract the delta from D1 to the freeze, including changed records; merge by CRM ID. Resolve the customer links again with the production ID mapping. Then a pilot batch, then bulk and delta history", "Data migration lead, CRM lead", "Final counts by month and channel agreed; every batch finished"],
    ["Sat (C036)", "Open cases with notes and archive links", "Data migration lead", "Every open case in the right queue"],
    ["Sat (C037, C038)", "Compare live S/4HANA data for 10 customers; reconcile the ID mapping per object", "Test lead, data migration lead", "Data agrees; nothing unmapped, double or without S/4HANA record"],
    ["Sat 20:00 (CP3)", "Technical reconciliation", "Cutover manager", "Report signed"],
    ["Sun (C041, C042)", "Smoke tests; 50 customers compared between CRM and SvC", "Test lead, data owner", "Signed verification"],
    ["Sun 16:00 (CP4)", "Go-live decision: point of no return", "Steering committee", "Decision recorded"],
    ["Sun 17:00 (C044)", "Switch Zoom and shared mailboxes to SvC", "Integration lead, City IT", "Test call and test e-mails arrive"],
    ["Mon 08:00 (C047)", "Go-live", "Customer Service", "First calls handled"],
    ["T+60 (C056)", "Archive complete and tested; CRM switched off; staging data deleted", "NNWW IT", "Sign-off"],
], [1.2, 3.2, 1.2, 1.4], size=7.4)
D.h("10.1 Rules for the go / no-go", 2)
for t in ("Only records with one valid customer match are imported. Rejected rows need a written decision from the data owner.",
          "Balanced counts are not enough. Open cases, customer links and archive access must also be tested.",
          "History can be loaded later only if NNWW approves it in writing, current work is complete in SvC, agents can read the old history, and every late batch has an owner and a date.",
          "Rollback is possible only before CP4. Afterwards problems are fixed in SvC."):
    D.bullet(t)

# ---------------------------------------------------------------- 11
D.h("11. When something fails")
D.table(["Failure", "First action", "Recovery"], [
    ["Customer ID missing, double or in conflict", "Stop the affected batches; keep the rows and the mapping export. Never use a substitute customer", "Find the cause: CRM reference, CVI, replication or double match. The owner corrects S/4HANA or repeats the message. Export the mapping again and repeat all checks"],
    ["Import batch fails or times out", "Stop dependent loads; save job ID, log and counts. Check what SvC already contains", "Correct the data or setting. Load only the missing rows, using the CRM ID. If only notes failed, repeat only the notes"],
    ["Record linked to the wrong customer", "Stop related loads", "Correct through the approved SvC process before release"],
    ["Archive link does not open", "Log document ID and parent record", "Repair the link. CRM stays available until access is proven"],
    ["History import slower than planned", "Compare with the times of mock 3; run more import tasks in parallel. If time runs short, load open cases before the rest of the history", "If CP3 is at risk, use the rule for a later history load (10.1). Decision C-D1 is the way to avoid the risk"],
    ["Window at risk", "Cutover manager calls the data owner, Customer Service, S/4HANA and integration leads before the latest decision time", "No-go for the channel switch if customer links or open work are not reliable. Zoom and e-mail stay on the old route"],
    ["Rollback before CP4", "Steering committee decides together with the S/4HANA programme", "Cutover Plan section 10. CRM writes are reopened only by decision, so that no transaction is entered twice"],
], [1.6, 2.5, 2.9], size=7.6)

# ---------------------------------------------------------------- 12
D.h("12. Reconciliation and acceptance")
D.table(["Check", "Target"], [
    ["Counts per object, month, channel and status: loaded + held + approved exclusions = extracted", "100 %, every difference explained"],
    ["200 records per object, field by field", "At least [99] %; mandatory fields 100 %"],
    ["Every interaction and case has a customer; every S/4HANA ID is mapped once", "100 %"],
    ["Open cases per case type, status, priority and queue against the agreed list", "100 %"],
    ["Z01 and Z02 relationships; alerts on 20 sample customers", "100 % of the sample"],
    ["Failed replication messages", "0"],
    ["50 customers compared by NNWW users", "Signed by the data owner"],
    ["Same file loaded twice", "No duplicates, no messages, no postings. E-mails: only new rows are loaded (8.3)"],
], [5.0, 2.0], size=7.8)
D.h("12.1 Worked example: disputed water bill", 2)
guide("sr4102_records", "Figure 7 – Contacts, tasks and evidence of request SR-4102 (source: Functional Guide)")
D.body("Test data is fictitious. The customer has two premises; the dispute concerns only premise P-19. The example is run in mock 1 as Billing specialist and as a user with restricted archive access.")
D.table(["CRM record", "Expected in SvC"], [
    ["Call C-01: agent opens request SR-4102 for the November bill", "Phone Call on the timeline with the original date and agent; one open ZHBL case with CRM reference SR-4102, contract account and premise P-19"],
    ["E-mail E-02 with invoice F-9; internal note N-1", "Email on the timeline; invoice opens from Laserfiche for authorised users only; note stays internal"],
    ["Call C-03: customer asks for an update", "Third contact in the right order; no second case"],
    ["Task T-11 meter check, finished", "Note on the case with the result"],
    ["Task T-12 billing review, open", "Open work on the case with owner and due date"],
    ["The same files are loaded again", "Nothing changes; no message is sent and no credit is posted"],
], [3.0, 4.0], size=7.8)
D.body("Source: 3 contacts, 1 request, 2 tasks, 1 note, 1 file. Target: 2 phone calls, 1 e-mail, 1 case with 2 notes (N-1 and the T-11 result), 1 archive link.")

# ---------------------------------------------------------------- 13
D.h("13. Archive, security and retention")
for t in ("Agents search the archive by customer, contract account, premise and document number.",
          "Extract and staging files are encrypted. Only named migration staff have access. Staging data is deleted at most 90 days after go-live.",
          "Tests use anonymised data. No card data is migrated.",
          "Loads run under technical users. Load files, logs and sign-offs are kept as evidence.",
          "Retention in SvC and in the archive follows the City records policy."):
    D.bullet(t)
D.h("14. Responsibilities")
D.table(["Work", "Responsible", "Accountable"], [
    ["Mapping rules and loads", "Integrator (data migration lead)", "Integrator"],
    ["CRM extracts", "Integrator", "NNWW"],
    ["Cleansing decisions", "NNWW Customer Service", "NNWW data owner"],
    ["S/4HANA conversion and CVI", "S/4HANA programme", "S/4HANA programme"],
    ["Reconciliation", "Integrator", "NNWW data owner"],
    ["Business check and sign-off", "NNWW key users", "NNWW data owner"],
    ["Archive and retention", "Integrator", "NNWW records management"],
], [2.8, 2.2, 2.0], size=7.8)

# ---------------------------------------------------------------- 15
D.h("15. Open decisions")
D.table(["#", "Decision", "Owner", "Needed"], [
    ["1", "Confirm 24 months of history and the archive format (S-3), considering that SvC production keeps timeline events for 2 years", "Customer Service, Records, SAP", "Design"],
    ["2", "Import the bulk history on the weekend, or replicate customers about T-5 weeks and import at T-4 (C-D1). S/4HANA production is converted only on the cutover Friday, so the early option needs a confirmed source system with the same customer numbers", "Data migration lead, S/4HANA programme", "Before mock 3"],
    ["3", "Closed service requests: resolution in a note, or import as closed cases", "Customer Service (BPD-03)", "Before mapping sign-off"],
    ["4", "Active CRM quotes and sales contracts: future owner", "Customer Service, Engineering", "Discovery"],
    ["5", "Which attachments agents need by link, and which stay in the archive only", "Customer Service", "Design"],
    ["6", "Consent: migrate or ask customers again", "Customer Service, Legal", "Design"],
    ["7", "Interactions without a valid customer: link or archive only", "Data owner", "Before mock 2"],
    ["8", "CRM priority High: Urgent or Normal", "Customer Service (BPD-03)", "Before mock 1"],
    ["9", "Status for cases waiting for the customer", "Customer Service (BPD-03)", "Before mock 1"],
    ["10", "Relationship categories that map to Z01 and Z02", "Customer Service (BPD-01)", "Before mock 1"],
    ["11", "One-off message volume for the first replication", "Integrator, SAP", "Before mock 2"],
    ["12", "Z fields, launcher links and workflows still in use, with one real example each", "Customer Service, CRM lead", "Discovery"],
    ["13", "Sewer and solid waste in the SvC move wizard: SAP confirmation, build G13 or step in S/4HANA", "S/4HANA programme, SAP (BPD-02)", "Before mock 2"],
    ["14", "Contacts kept in ECC: archive with the CRM history or leave out", "Customer Service, Records", "Design"],
    ["15", "Custom-code scan of the CRM system", "CRM lead", "Discovery"],
], [0.35, 3.75, 1.8, 1.1], size=7.6)
D.h("15.1 Questions for the discovery workshop", 2)
D.table(["Team", "Question"], [
    ["Customer Service", "Which details of closed requests must be visible next to recent contacts?"],
    ["Customer Service", "Which older cases still need work, and which team takes each one?"],
    ["Records management", "Which history period, archive format and access rights are approved?"],
    ["Records management", "How do agents find a file when its parent record is only in the archive?"],
    ["Application owners", "Which quotes, Z fields, launcher links and approval workflows are used today? Show one real transaction for each and name the future owner."],
    ["Application owners", "Does NNWW use separate quotations or CRM sales contracts at all? Bring counts and one complete example per type."],
], [1.5, 5.5], size=7.8)
D.h("16. Next steps")
for t in ("Count CRM transactions by type, status, age and channel, and fill the [x] values.", "Settle decisions 3, 4, 12, 13 and 14 in the BPD workshops.", "Walk through the use cases of annex B with the agents of each team.",
          "Build the first proof with the billing example of section 12.1.", "Correct the old timing in the Conversion Technical Design v1.1, in part D of the Step-by-Step Guide v1.4 and in section 5 of the Cutover Plan v1.4 (section 2)."):
    D.doc.add_paragraph(t, style="List Number").paragraph_format.space_after = Pt(2)

D.h("Annex A. SAP references")
D.body("Carried over from the source documents. They were not opened again for this version.")
D.h("Service Cloud V2 and S/4HANA", 3)
H = "https://help.sap.com/docs/"
CRM = H + "SAP_CUSTOMER_RELATIONSHIP_MANAGEMENT/"
for t, u in (("Supported import entities", H + "CX_NG_SVC/56436b4e8fa84dc8b4408c7795a012c4/1151b591316f4c0b94beadb78073c705.html?version=CSS_SHIP"),
             ("Set Up Guide: Data Import and Export", "https://help.sap.com/doc/bb21803280f843918fe491917113dfb0/CSS_SHIP/en-US/Setup_Guide4Service.pdf#page=91"),
             ("Transition tools, Cloud for Customer", H + "SAP_CLOUD_FOR_CUSTOMER/2d3331cc82f043f198ef4b42104a2fe4/3ed4ea024c7e4c5ab00061d480bc42be.html"),
             ("V1 to V2: contract accounts and premises", H + "help/23ec04ee830846958605622f27ff5c3d/16f0a0613fbd4fd6ab8a38c974f5fdfc.html"),
             ("KBA 3521580 – Case API", "https://userapps.support.sap.com/sap/support/knowledge/en/3521580"),
             ("KBA 3466345 – time zones in imported phone calls", "https://userapps.support.sap.com/sap/support/knowledge/en/3466345"),
             ("KBA 3720982 – cases and Document Service", "https://userapps.support.sap.com/sap/support/knowledge/en/3720982"),
             ("KBA 3475822 – case notes", "https://userapps.support.sap.com/sap/support/knowledge/en/3475822"),
             ("Utilities integration with SAP S/4HANA", H + "CX_NG_SVC/4d75f7ce63cc4e0a8ddacb060b8f8b54"),
             ("Utilities add-on: financials", H + "CX_NG_SVC/4d818a7e04e940b68e31945171db1239/673d36ea4dce4ee6a097092b04e563e2.html"),
             ("Utilities add-on: service orders", H + "CX_NG_SVC/4d818a7e04e940b68e31945171db1239/8d2c9a3f210246e78981566170068cb8.html"),
             ("S/4HANA Utilities for Customer Engagement", "https://learning.sap.com/courses/discovering-business-processes-in-sap-s-4hana-utilities/applying-sap-s-4hana-utilities-for-customer-engagement-architecture-and-integration-1")):
    link(t, u)
D.h("CRM 7.0", 3)
for t, u in (("Service request", H + "SUPPORT_CONTENT/crm/3354675499.html"),
             ("Follow-up in the Interaction Center", CRM + "fb13f2581d6943ae9ef25fdfa93c4a45/4623eab7c17b5872e10000000a11466f.html"),
             ("Attachments in the Interaction Center", CRM + "03ef1d63a76d45dcb09f1f0262ab5075/45f65f0b9c6f06f7e10000000a155369.html"),
             ("Functions for the utilities industry", CRM + "c243386999d94a07a7ab079d8a387cd2/5302da984e0f492ca733ca0db8b5b775.html"),
             ("Utilities package", CRM + "4aa273cf7f3a4ecea4a7cc3195e6164e/337546de3f304ec8900d6781bb4f0b31.html"),
             ("Business roles", CRM + "14e6b555810a47a0a4d0284e048cb3e0/6eaab73e83764b4c897efce7020d562f.html"),
             ("Transaction Launcher", CRM + "69056840d03048df95a6a7e8be444275/46231befc17b5872e10000000a11466f.html"),
             ("Application Enhancement Tool", CRM + "14e6b555810a47a0a4d0284e048cb3e0/a4ec5f5be99246b49c0655ee7971c465.html"),
             ("Actions in SAP CRM", CRM + "cb77bf16eae9401fb7c569c5ac3b4bb6/65bacdcb2e164428adde4137a39685cf.html")):
    link(t, u)
D.page_break()
D.h("Annex B. Use cases with diagrams")
D.body("Each diagram shows the process in CRM today and in SvC after go-live. Green = front office, yellow = ECC or S/4HANA, grey = another system. "
       "The CRM steps come from the source documents and the developments inventory. Confirm them with the agents in the BPD workshops.")
for g, name in enumerate(U.GROUPS):
    D.h(f"B.{g + 1} {name}", 2)
    for u in [x for x in U.UC if x["group"] == g]:
        h = D.h(f"{u['id']} {u['title']}", 3); h.paragraph_format.keep_with_next = True
        D.doc.add_picture(os.path.join(FD, f"fig_crm7_{u['id'].lower()}.png"), width=Inches(6.85))
        D.doc.paragraphs[-1].paragraph_format.space_after = Pt(3); D.doc.paragraphs[-1].paragraph_format.keep_with_next = True
        rows = [["Migration", u["moves"]], ["Test", u["test"]]] + ([["Note", u["note"]]] if u["note"] else [])
        rows.append(["Reference", f"{u['bpd']} · case type: {u['types']} · developments: {U.devs(u)} · build: {u['builds']}"])
        D.table(["Item", "Detail"], rows, [0.9, 6.1], size=7.6)
        for r_ in D.doc.tables[-1].rows[:-1]:
            for c_ in r_.cells:
                for p_ in c_.paragraphs:
                    p_.paragraph_format.keep_with_next = True
for t in D.doc.tables:  # keep table rows on one page
    for r in t.rows:
        r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
D.save(OUT); print(OUT)
