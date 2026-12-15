# -*- coding: utf-8 -*-
"""PowerPoint version of 'CRM 7.0 Developments in Detail' v1.0 (Word). Data: nnww_crm_developments_rfp_data.py.
Theme, layouts and helpers: build_uc_application_architecture_pptx.py. Usage: python build_nnww_crm_developments_rfp_pptx.py"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt
import build_uc_application_architecture_pptx as PB
from uc_application_architecture_figures import C
from nnww_crm_developments_rfp_data import DEV, GROUPS

OUT = os.path.join(PB.ROOT, "Solution Design", "Service Cloud", "Latest Docs", "NNWW_CRM_7.0_Developments_in_Detail_from_RFP_v1.0.pptx")
TITLE = "CRM 7.0 Developments in Detail"
INK = "#1C1F1D"
# short name and short text for the slides
S = {
 "A01": ("Billing dashboard", "Opens four billing processes: monitor, enter or reverse a reading, create an invoice"),
 "A02": ("FI Dashboard", "Shows the finance options. The RFP does not list them"),
 "A03": ("Customer Letter Dashboard", "Agent picks a letter, then prints or exports it"),
 "A04": ("Correct implausible read", "Corrects an implausible meter reading"),
 "A05": ("Call EL27", "Opens the meter readings of one device"),
 "A06": ("Billed consumption history", "Starts report ZCSMCONS_NNWW for the contract"),
 "A07": ("Data Environment Program", "Shows related objects of a premise or device location"),
 "A08": ("Hydrant Meter Full Install", "Starts the full installation of a hydrant meter"),
 "A09": ("Mailing address check", "Corrects the customer's mailing address"),
 "A10": ("Set Priority for Alert", "Adds a priority field to the alerts (SAP Note 2388153)"),
 "A11": ("Customer Alert Count *", "Lists accounts by number of alerts"),
 "B01": ("Move-In Service Order", "Creates the order and interaction record, updates the reading"),
 "B02": ("Move-In Service (page 44)", "Creates orders and contacts, changes dates, handles vacant premises"),
 "B03": ("Mass Move-In Service Order", "Same as B01 for many moves, also for hydrants"),
 "B04": ("Move-Out Service", "Creates the order, or removes the hydrant meter"),
 "B05": ("Move-Out Service (page 44)", "Creates orders for all contracts of an account after a check"),
 "B06": ("Mass Move-Out Service", "Creates orders and interaction records for many move-outs"),
 "B07": ("Service orders, install meter", "Creates a turn-on order, or install-meter if there is no meter"),
 "B08": ("Contact for move date change", "Creates a business partner contact"),
 "B09": ("Count of moves by channel", "Counts moves from CRM and from the SEW portal"),
 "C01": ("Instalment plan deactivation", "Creates an interaction record when a plan is deactivated"),
 "C02": ("Interaction records in mass", "Creates interaction records for a list of accounts"),
 "C03": ("Interaction records, CRM version", "Same as C02, but in CRM and with more input fields"),
 "C04": ("Cityworks update", "Writes the work order number into the interaction record"),
 "C05": ("Status change", "Sets interaction records to Completed"),
 "C06": ("Archived contracts to Completed", "Completes interaction records so that they can be archived"),
 "C07": ("Upload files to server", "Loads interaction record or account files"),
 "C08": ("Contacts for bankruptcy move *", "Creates a contact for a bankruptcy move-in or move-out"),
 "D01": ("Business partner replication", "Copies business partners from ECC to CRM"),
 "D02": ("Technical master data sync", "Finds and corrects differences"),
 "D03": ("Address usage sync", "Lists customers whose address usage differs"),
 "D04": ("Account lock flag update", "Corrects lock flags in CRM to match ECC"),
 "D05": ("Contract replication log", "Checks that contract changes reached CRM"),
 "D06": ("Restart replication errors", "Restarts failed entries, mainly lock errors"),
 "D07": ("Remove contract error status", "Corrects error statuses on contracts in CRM"),
 "D08": ("Remove 'To be distributed'", "Makes contracts changeable again in CRM"),
 "D09": ("Queue monitoring: alert", "Sends an alert when a queue is stuck"),
 "D10": ("Queue monitoring: reprocessing", "Processes stuck queue entries again"),
 "D11": ("BDoc tool: request load", "Loads business partners again that are stuck"),
 "D12": ("BDoc tool: monitor", "Processes failed documents again, informs users"),
 "D13": ("Generate request loads", "Creates request loads when needed"),
 "D14": ("Request objects for download *", "Makes fields longer. Name and description differ"),
 "D15": ("Delete CRMMLSGUID entries", "Cleans the table after a client copy"),
 "D16": ("ZZ_DELETE_CRMPRLS", "Deletes a control record after a system change"),
 "D17": ("Delete from ZCS_ECC_CRM_BP", "Deletes business partner records from the custom table"),
 "D18": ("Archive business agreement", "Deletes archived contract accounts in CRM"),
 "D19": ("Create products in mass", "Reads rate categories to create CRM products"),
 "D20": ("Assign products to template", "Links CRM products to a master data template"),
 "E01": ("USPS files, first load", "Loads the full city and ZIP data"),
 "E02": ("USPS files, monthly load", "Loads the monthly changes"),
 "E03": ("Remove leading space", "Cleans street names in the ZIP table"),
}
assert set(S) == {d["id"] for d in DEV}


def run(p, t, size, bold=False, col=INK): PB.PptCanvas.run(p, t, size, bold, col)
def card(s, x, y, w, h, title, lines, kind, size=16):
    b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)); b.name = title
    b.adjustments[0] = 0.04; b.shadow.inherit = False; b.fill.solid(); b.fill.fore_color.rgb = PB.rgb(C[kind][1]); b.line.color.rgb = PB.rgb(C[kind][0]); b.line.width = Pt(1.5)
    PB.PptCanvas.frame(b.text_frame, MSO_ANCHOR.TOP, 0.2, 0.15)
    for i, t in enumerate([title] + lines):
        p = b.text_frame.paragraphs[0] if i == 0 else b.text_frame.add_paragraph()
        p.alignment = PB.PP_ALIGN.LEFT; p.space_after = Pt(8); run(p, t, size + 4 if i == 0 else size, i == 0)
def line(s, y, text, size=16, bold=False, x=0.6, w=12.1):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(0.5)); tb.name = "Text: " + text[:25]
    PB.PptCanvas.frame(tb.text_frame, MSO_ANCHOR.TOP); run(tb.text_frame.paragraphs[0], text, size, bold)


PB.TITLE = TITLE
prs = PB.base(keep=(0,))
for l in prs.slide_layouts:
    for x in l.shapes:
        if x.has_text_frame and x.text_frame.text == "Utility Client  |  " + TITLE:
            x.text_frame.paragraphs[0].runs[0].text = "NNWW  |  " + TITLE
prs.core_properties.subject = "Presentation version of the document v1.0"
s = prs.slides[0]
for x, t in zip([x for x in s.shapes if x.has_text_frame and x.text_frame.text.strip()],
                (TITLE, "The 51 CRM developments named in the RFP attachment, and what happens to them in SAP Service Cloud V2", "NNWW  |  Draft  |  " + PB.DATE)):
    x.text_frame.paragraphs[0].runs[0].text = t
PB.notes(s, "Presentation version of the document 'CRM 7.0 Developments in Detail' v1.0. The document has one detail table for each development, with input, result, systems named and questions.")
new = lambda t: PB.new_slide(prs, t, True)
ids = lambda g, a=0, b=99: [d for d in DEV if d["g"] == g][a:b]


def devtable(s, ds, rowh, size=13):
    PB.table(s, ["Development", "What it does", "RFP page", "Complexity", "Service Cloud V2"],
             [[f"{d['id']}  {S[d['id']][0]}", S[d["id"]][1], ", ".join(str(p) for p in (d["p9"], d["p10"]) if p), d["cx"], d["cat"]] for d in ds],
             [3.4, 4.6, 0.85, 1.25, 2.0], top=1.1, size=size, rowh=rowh)


# 2 overview chart
s = new("24 of the 51 CRM developments retire; most of those only serve replication")
cd = CategoryChartData(); short = {"A": "A. Agent screens and tools", "B": "B. Move-in and move-out", "C": "C. Interaction records", "D": "D. Replication, middleware", "E": "E. Address tables"}
cd.categories = [short[g] for g, _, _ in GROUPS]
SER = (("Retire", "#9AA5A0", INK), ("Standard", "#1B8A4C", "#FFFFFF"), ("Configuration", "#A5D6B7", INK), ("S/4HANA back office", "#2F5F8F", "#FFFFFF"), ("S/4HANA by link", "#A9C5E0", INK))
for n, _, _ in SER:
    cd.add_series(n, [sum(1 for d in DEV if d["g"] == g and d["cat"] == n) or None for g, _, _ in GROUPS])
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, Inches(0.6), Inches(1.1), Inches(7.9), Inches(5.6), cd); gf.name = "Chart: developments by group and position"
ch = gf.chart; ch.font.size = Pt(14); ch.font.color.rgb = PB.rgb(INK); ch.has_title = True
ch.chart_title.text_frame.text = "Developments by group and position in Service Cloud V2"
r = ch.chart_title.text_frame.paragraphs[0].runs[0]; r.font.size = Pt(14); r.font.bold = True; r.font.name = "+mn-lt"
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(12)
ch.category_axis.reverse_order = True; ch.category_axis.format.line.color.rgb = PB.rgb("#9AA5A0"); ch.category_axis.has_major_gridlines = False
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
pl = ch.plots[0]; pl.gap_width = 45; pl.overlap = 100
for se, (n, col, tc) in zip(pl.series, SER):
    se.format.fill.solid(); se.format.fill.fore_color.rgb = PB.rgb(col)
    dl = se.data_labels; dl.show_value = True; dl.font.size = Pt(14); dl.font.bold = True; dl.font.color.rgb = PB.rgb(tc)
card(s, 8.8, 1.1, 3.9, 2.6, "Complexity in the RFP", ["1 High: FI Dashboard", "25 Medium", "25 Low"], "keep", 16)
card(s, 8.8, 3.95, 3.9, 2.75, "What matters most", ["The move programs (group B) hold rules that must be kept.", "Group D is the largest with 20, and all of it retires."], "new", 16)
PB.notes(s, "Group totals: A 11, B 9, C 8, D 20, E 3. Totals by position: Retire 24, Standard 12, Configuration 8, S/4HANA back office 5, S/4HANA by link 2. Positions come from inventory v2.1; for B02, B05, D13 and D14 they are a proposal. The RFP names no CRM interface, workflow or form.")

# 3 rule
s = new("48 developments are CRM by the RFP text, three more by function")
card(s, 0.6, 1.2, 3.9, 3.5, "48 by RFP text", ["It runs in CRM or starts from a CRM screen.", "It creates or changes interaction records.", "It moves or repairs data between ECC and CRM.", "It changes a CRM table."], "new")
card(s, 4.7, 1.2, 3.9, 3.5, "3 by function (*)", ["The RFP text does not name CRM, but the RICEFW register lists them as CRM.", "A11 Customer Alert Count", "C08 Contacts for bankruptcy move", "D14 Request objects for download"], "open")
card(s, 8.8, 1.2, 3.9, 3.5, "Not included", ["Developments that the RFP does not connect to CRM.", "Examples: billing, meter data, letters, portal and payment interfaces."], "ext")
line(s, 5.1, "The RFP lists most developments twice, with a business name and a technical name. We count each one once.", 16)
PB.notes(s, "Source: RFP #26-2778-1108, Attachment A, sections 1.7 to 1.11. Business names are in section 1.9, technical names in section 1.10. The three developments by function have a star on the next slides.")

# 4-9 groups
s = new("A. Agent tools: standard screens replace 7 of 11"); devtable(s, ids("A"), 0.455)
PB.notes(s, "Standard means Service Cloud V2 with the Add-On for Utilities. The FI Dashboard is the only development rated High. Its finance options are not in the RFP, so we need the list. * By function, not by RFP text.")
s = new("B. Moves: seven of the nine programs create service orders"); devtable(s, ids("B"), 0.54)
PB.notes(s, "B02 and B05 are on page 44. They have the same names as B01 and B04, but other descriptions. NNWW IT must confirm whether they are separate programs. Mass programs stay in S/4HANA without the CRM step.")
s = new("The rules inside the move programs must be kept")
for i, (t, l) in enumerate((("No meter at the premise", ["Today: B07 creates an install\u2011meter order instead of a turn\u2011on order.", "Later: a rule in S/4HANA chooses the order type (D1)."]),
                            ("Hydrant meter", ["Today: a move\u2011out removes the meter from the device location. No service order.", "Later: the meter is removed in S/4HANA."]),
                            ("Record of the move", ["Today: most programs create an interaction record or a contact.", "Later: date changes appear on the timeline through an S/4HANA event (D4)."]))):
    card(s, 0.6 + i * 4.1, 1.2, 3.9, 2.75, t, l, "new")
line(s, 4.35, "The RFP does not describe the program logic.", 18, True)
line(s, 4.9, "We need it from NNWW IT before the BPD 02 workshop, mainly for B01 to B07.")
PB.notes(s, "D1 and D4 are builds on the master development list. D1 holds the move rules, D4 sends S/4HANA events to the timeline and to cases.")
s = new("C. Interaction records: cases and the timeline take over"); devtable(s, ids("C"), 0.6)
PB.notes(s, "Configuration means setup in Service Cloud V2, in some cases with an event from S/4HANA (D4) or the optional Cityworks update (D5). C06: the RFP name says contracts, the description says contacts. * By function, not by RFP text.")
s = new("D. Replication (1 of 2): tools that keep CRM and ECC data equal"); devtable(s, ids("D", 0, 10), 0.5)
PB.notes(s, "None of these is needed when Service Cloud V2 reads its data from S/4HANA. D08 has two names in the RFP: 'To be distributed' and I1054. Open differences should be cleaned before migration.")
s = new("D. Replication (2 of 2): middleware tools, clean\u2011up and products"); devtable(s, ids("D", 10), 0.5)
PB.notes(s, "BDoc is the document type of the CRM middleware. D20 links water, sewer and solid waste products. The program retires, but the new move process must give the same result. * By function, not by RFP text.")
s = new("E. Address tables: the USPS data moves to S/4HANA"); devtable(s, ids("E"), 0.6)
card(s, 0.6, 3.95, 5.95, 1.6, "Today in CRM", ["Two custom tables: zcrm_city_state and zcrm_zip_plus_4.", "Monthly USPS files keep them up to date."], "ext")
card(s, 6.75, 3.95, 5.95, 1.6, "Later in S/4HANA", ["The CRM tables retire.", "USPS data goes to the regional structure (G10)."], "new")
PB.notes(s, "Section 1.9 rates the monthly load Low. Section 1.10 has one entry for both loads and rates it Medium. The table shows the rating of section 1.9.")

# 11-13
s = new("The earlier lists differ because they use a different scope")
PB.table(s, ["List", "Count", "Compared with the 51"], [
    ["Criticality assessment v1.0", "42", "All 42 are included. Nine were added: B02, B05, B09, C04, D17, D18, E01, E02, E03"],
    ["Disposition, 9 November 2026", "About 75", "Wider scope, and the count is an estimate"],
    ["Inventory and disposition v2.1", "97", "Wider scope: 47 of its lines are CRM, 50 are not"]], [3.6, 1.2, 7.3], top=1.15, size=15, rowh=0.7)
card(s, 0.6, 4.25, 12.1, 1.6, "Corrections needed in inventory v2.1", ["Missing: B02, B05, D13 and D14. Counted twice: D08.", "Complexity: the address check (A09) is Low, not Medium. The second queue monitoring tool (D10) is Medium, not Low."], "open")
PB.notes(s, "In inventory v2.1 the two queue monitoring tools D09 and D10 share one line, rated Low.")
s = new("50 lines of inventory v2.1 are close to CRM, but not CRM developments")
PB.table(s, ["Area", "Lines", "Developments"], [
    ["Agent tools in ECC", "11", "Service order, mobility, owner allocation, AMI exception and backflow dashboards; charge and credit posting"],
    ["Moves in ECC", "14", "Nine workflows, mass move reports, portal move reports, account update at move\u2011out"],
    ["Customer letters", "6", "Cross meter, unauthorized use, high bill, deceased, closed account, flow test"],
    ["Address check", "1", "Report to check customer and service addresses"],
    ["Portal, payment, reporting", "18", "SEW portal and IVR, PromisePay, customer metrics for Confluence"]], [3.2, 0.9, 8.0], top=1.15, size=15, rowh=0.68)
line(s, 5.6, "They still matter for the project. Agents may open some of them from CRM today.", 16, True)
line(s, 6.05, "The Transaction Launcher setup in CRM would show which ones.")
PB.notes(s, "The 11 agent tools also include the general, meter and test service order programs and the hydrant move-in tool.")
s = new("Six points to confirm before we rely on the list")
PB.table(s, ["No.", "Question or action", "Who"], [
    ["1", "Analyze the custom code and enhancements in CRM 7.0. The RFP lists programs only", "NNWW IT"],
    ["2", "Which of the 51 are still used? Take the usage data of the last 12 months", "NNWW IT"],
    ["3", "Are B02 and B05 separate programs?", "NNWW IT"],
    ["4", "Do other USPS, city and street programs in the RFP also run in CRM?", "NNWW IT"],
    ["5", "Get the logic of the move programs B01 to B07 before the BPD 02 workshop", "NNWW IT, Customer Service"],
    ["6", "Confirm that CRM Marketing and Sales are not used", "Customer Service"]], [0.7, 8.3, 3.1], top=1.15, size=15, rowh=0.72)
PB.notes(s, "Point 1: CRM usually has more than programs, for example Web UI enhancements, Transaction Launcher entries, business roles, custom fields and tables. Point 6: the RFP lists both modules but names no development for them. Questions on single developments are in the document, section 4.")
prs.save(OUT); print(OUT, len(prs.slides))
