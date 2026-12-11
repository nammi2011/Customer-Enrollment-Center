# -*- coding: utf-8 -*-
"""NNWW - PI planning deck (Slides artifact files) for PI 1 or PI 2, generated from the Sprint Plan, Build Plan and backlog.

Writes project/deck.json and project/slides/*.html under <out_root>.
Usage: python build_nnww_scv2_pi_deck.py <pi 1|2|3|4> <out_root>   (4 = Deploy increment)
"""
import os, sys, json, html, datetime, collections

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_scv2_alignment as _AL; _AL.hook_saves()  # SC IDs → master list D1–D9, G10–G12 in every saved file
PI = int(sys.argv[1])
ROOT_OUT = sys.argv[2]


def load(fname, stop):
    src = open(os.path.join(HERE, fname), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, fname)}
    exec(compile(src[:src.index(stop)], fname, "exec"), ns)
    return ns


SP = load("build_nnww_scv2_sprint_plan.py", "# ------------------------------------------------------------------ figures")
BP = SP["BP"]
ITEMS, LOAD, VEL, TEAMS = SP["ITEMS"], SP["LOAD"], SP["VELOCITY"], SP["TEAMS"]
BACKLOG, PROC, PLAN, CONS = SP["BACKLOG"], SP["PROC"], SP["PLAN"], SP["CONS"]
ROWS = BP["ROWS"]
sweeks = SP["sweeks"]

# ------------------------------------------------------------------ PI-specific content
CFG = {
1: dict(
    logo="/_blob/df7d0c836d4174c3700fa4f334eaf669", e2e="/_blob/44adc41e11fe177d1ed9506d28f4de0a",
    sprints=[6, 7, 8, 9, 10], build=[6, 7, 8, 9], weeks="W12–W21", months="months 3.5–6", wave="Build wave 1",
    roadmap_title="PI 1 is the first of two build increments",
    roadmap_notes="PI 0 closed with the eight BPD sign-offs and the design package (M2). PI 1 builds wave 1; PI 2 builds wave 2; then test, parallel run and cutover to go-live at M8.",
    scope_text="Wave-1 BPDs: <b>BPD-01</b> customer and account, <b>BPD-02</b> moves, <b>BPD-03</b> contact centre and cases, <b>BPD-04</b> billing inquiries, <b>BPD-05</b> payments and collections. Teams: A, B, C, D, Integration, Platform.",
    flow_title="PI 1 builds the front half of the customer lifecycle",
    flow_notes="Wave 1 covers contact and identification, customer and account, moves, billing inquiries and payments. Metering and field orders, regulatory cases and self-service channels follow in PI 2.",
    obj=[("1", "Customers and contract accounts maintained in SCv2, replicated with S/4", "BPD-01", "ST-01.001–008"),
         ("2", "Callers identified with alerts, timeline and knowledge; cases routed with SLA", "BPD-03", "ST-03.002–011"),
         ("3", "Move determination and validation rules built and unit-tested in S/4", "BPD-02", "SC-E06, E01, E02"),
         ("4", "Guided move-in, move-out, transfer and move changes working end to end", "BPD-02", "ST-02.001–008"),
         ("5", "Billing inquiries: invoice copy, rebill, budget billing, BPEM exceptions", "BPD-04", "ST-04.001–006"),
         ("6", "Payment, arrangement, deposit, dunning and third-party inquiries", "BPD-05", "ST-05.001–008"),
         ("7", "Architecture runway: Integration Suite, pipeline, foundation config", "All", "RW-04 … RW-07")],
    unc=[("U1", "CTI screen-pop with the new contact-centre platform (SC-I01, ST-03.001)", "Vendor selection and widget availability"),
         ("U2", "Custom case logic and hooks (SC-X04) on case, service order, contract account", "SAP enablement ticket for custom logic"),
         ("U3", "Move mailing / forwarding address logic (SC-E07)", "Contingent – build only if standard defaults don't fit"),
         ("U4", "Customer Hub mashups and deep links to S/4 Fiori and Sentryx usage (SC-X02)", "Fiori intents and Sentryx API access")],
    goals={6: "Foundation: extension fields, address validation, AMI indicator; customer master; case basics",
           7: "Customer master complete; identification, timeline and case capture; move validations start",
           8: "Alerts and mashups done; routing and SLA; billing and payment inquiries; custom logic",
           9: "Moves end to end; CTI; payments and collections; wave-1 builds complete"},
    ip=("Sprint 10 · W20–W21 – innovation and planning",
        [("Integrated system demo (M3)", ["Wave-1 stories demonstrated end to end in SCv2 test tenant", "Business Owners score PI objectives (actual BV)"]),
         ("Hardening", ["Defect fixes, regression, transport of wave-1 to QAS", "Documentation: CDDs and TDD updates"]),
         ("Plan PI 2", ["Inspect & adapt workshop", "PI 2 planning: wave 2, partner integrations, mock 1"])],
        "No new stories are planned in Sprint 10. Letter-form clean-up (RW-08) may start early if capacity allows."),
    deps=[("SC-X03 extension fields", "SC-E02, SC-E03, SC-X04, BPD-01 stories", "S6–S7 → S7+"),
          ("SC-E06 AMI indicator", "SC-E01 move determination", "S6 → S6–S9"),
          ("SC-E01 / SC-E02 move rules", "Move stories ST-02.001, 004–006", "S9"),
          ("SC-I05 address validation", "ST-01.002 addresses; SC-E07", "S6–S7"),
          ("S/4 programme – DEV with IS-UT level and notes", "All S/4 enhancements", "Before S6"),
          ("Contact-centre vendor – SCv2 widget", "SC-I01, ST-03.001", "S8"),
          ("SAP – custom-logic enablement ticket", "SC-X04", "S8")],
    blocking=("1.1", "1.2", "1.3"),
    risks=[("S/4 move hook not available in target release", "SC-E01 / SC-E02 re-designed (async fallback)"),
           ("Contact-centre vendor late", "SC-I01 slips – stub for demo"),
           ("Key-user availability for reviews", "Stories not accepted in sprint"),
           ("S/4 DEV not at target IS-UT level by W12", "Enhancements blocked"),
           ("Team A at velocity in S7", "No slack for move enablers")],
    cal=[("W12", "Sprint 6 planning; build starts"), ("Every 2 weeks", "Sprint review and retrospective per team"), ("Weekly", "Scrum of scrums, design authority, RAID"),
         ("W19", "Wave-1 builds complete (DoD); FUT in DEV / QAS"), ("W20–W21", "IP sprint: system demo (M3), inspect & adapt, PI 2 planning")],
    next="Next: finalise objectives and business value · publish program board · Sprint 6 planning on day 1 of W12.",
),
2: dict(
    logo="/_blob/877d9d4a8e36d66a944476cc0264cbe6", e2e="/_blob/48b20c053a68f6a30515a4ab04f076a1",
    sprints=[11, 12, 13, 14, 15], build=[11, 12, 13, 14], weeks="W22–W31", months="months 6–8.5", wave="Build wave 2",
    roadmap_title="PI 2 completes the build",
    roadmap_notes="PI 1 delivered wave 1 and its system demo (M3). PI 2 builds wave 2, the partner integrations and the conversions, and ends with mock 1 and build complete (M4) before system integration testing in PI 3.",
    scope_text="Wave-2 BPDs: <b>BPD-06</b> metering, AMI and field orders, <b>BPD-07</b> regulatory cases, <b>BPD-08</b> communications and self-service – plus wave-1 stories that waited for PI 2 enablers. Teams: A, B, C, D, Integration, Data migration, Platform.",
    flow_title="PI 2 completes the customer lifecycle",
    flow_notes="PI 2 adds metering and field service, regulatory cases, letters, portal and IVR channels, approvals, card payment and analytics, and migrates the data for mock 1.",
    obj=[("1", "Meter reads, usage, AMI ping and alert follow-up from the Premise workspace", "BPD-06", "ST-06.001–006"),
         ("2", "Service orders from cases to S/4HANA Service, PM and Clevest, status back", "BPD-06", "ST-06.007–011; SC-I03"),
         ("3", "Water-quality and backflow regulatory cases with evidence", "BPD-07", "ST-07.001–002"),
         ("4", "S/4 events create cases; complaints approved; letters requested from cases", "BPD-03/08", "SC-I04, SC-X01"),
         ("5", "Credit and refund approvals and guided high-bill investigation", "BPD-04", "SC-W01; ST-04.002, 005"),
         ("6", "Initial load and 24-month history migrated and reconciled in mock 1", "All", "SC-C02, SC-C01"),
         ("7", "Supervisor dashboards and move / portal statistics", "BPD-03", "SC-R01; ST-03.012–013")],
    unc=[("U1", "IVR self-service APIs live against the IVR vendor (SC-I02, ST-08.003)", "IVR vendor selection and function list"),
         ("U2", "SEW portal moves and budget billing end to end (SC-I06, ST-08.002)", "SEW API contract and test environment"),
         ("U3", "Agent card payment on the SEW hosted page (SC-F01, ST-05.002)", "SEW payment session / hosted page"),
         ("U4", "Sewer and solid-waste services in the move wizard (SC-E04, ST-02.002)", "Contingent – SAP confirmation of divisions")],
    goals={11: "Meter reads, usage and AMI; event interface, service orders, IVR, letters and initial load start",
           12: "Field dispatch and status; system-generated cases; SEW APIs and history migration start",
           13: "Service orders from cases; regulatory cases; complaints and letters; approvals",
           14: "Card payment, analytics, portal and IVR self-service; wave-2 builds complete"},
    ip=("Sprint 15 · W30–W31 – mock 1 and planning",
        [("Mock 1 and build complete (M4)", ["Initial load and history migration end to end, reconciled", "All 22 developments in QAS; FUT passed"]),
         ("Integrated system demo", ["Full customer lifecycle demonstrated in SCv2 test tenant", "Business Owners score PI objectives (actual BV)"]),
         ("Plan PI 3", ["Inspect & adapt workshop", "PI 3 planning: SIT 1 / SIT 2 scope, partner test slots, defect process"])],
        "No new stories are planned in Sprint 15. Mock 1 results set the data for SIT 1."),
    deps=[("SC-I04 event interface", "SC-I06 portal exceptions; ST-03.009", "S11–S12 → S12+"),
          ("SC-X01 letters + RW-08 forms", "ST-08.001, ST-03.010; SC-W01", "S11–S13"),
          ("SC-C02 initial load", "SC-C01 history migration; mock 1", "S11–S12 → S15"),
          ("SC-I03 + S/4HANA Service configuration", "ST-06.007 orders from cases", "S13"),
          ("IVR vendor – function list and test API", "SC-I02, ST-08.003", "S11"),
          ("SEW – API contract, payment session", "SC-I06, SC-F01", "S12–S13"),
          ("Partner test environments (Sentryx, Clevest, SEW, IVR)", "SIT 2 readiness in PI 3", "Booked by S13"),
          ("S/4 programme – CVI progress, QAS refresh", "SC-C02 mock 1", "S14")],
    blocking=("2.1", "2.2", "2.3"),
    risks=[("IVR or SEW partner late", "SC-I02 / SC-I06 / SC-F01 slip – build against stubs"),
           ("ABAP capacity peak (W01, C01, C02, letter forms)", "Sprints 12–13 overloaded"),
           ("S/4HANA Service licence or configuration late", "SC-I03 and service-order stories blocked"),
           ("CVI or S/4 conversion slips", "Mock 1 incomplete; SIT data at risk"),
           ("Initial-load message volume vs. licence", "Mock 1 throttled – plan volume with SAP")],
    cal=[("W22", "Sprint 11 planning; wave-2 build starts"), ("Every 2 weeks", "Sprint review and retrospective per team"), ("Weekly", "Scrum of scrums, design authority, RAID, CAB"),
         ("W29", "Wave-2 builds complete (DoD); FUT in QAS"), ("W30–W31", "IP sprint: mock 1, build complete (M4), system demo, PI 3 planning")],
    next="Next: finalise objectives and business value · publish program board · Sprint 11 planning on day 1 of W22.",
),
}
CFG[3] = dict(logo="/_blob/e9b0071bb1a6a250ff05272e36b95695", e2e="/_blob/9d6743261840efeee9caf5800e335fcc",
              sprints=[16, 17, 18, 19, 20, 21], build=[], weeks="W32–W43", months="months 8.5–11", wave="Test and harden")
CFG[4] = dict(logo="/_blob/e69d316856e9890019160a5843609111", e2e="", sprints=[22, 23, 24, 25, 26], build=[], weeks="W44–W53", months="months 11–13", wave="Parallel run and cutover")
C = CFG[PI]
LOGO, E2E, PIS, BUILD = C["logo"], C["e2e"], C["sprints"], C["build"]
TAG = "Deploy Increment Planning" if PI == 4 else f"PI {PI} Planning"

# ------------------------------------------------------------------ look
F = "'Public Sans', Arial, sans-serif"
BG1, BG2, DARK = "#F7F8F5", "#EDF2EC", "#0F3D2A"
HEAD, ACC, BODY, MUTED, LIGHT = "#0F5132", "#177A42", "#1C1F1D", "#4A5550", "#F3F7F2"
SLIDES = []


def esc(t):
    return html.escape(str(t), quote=False)


def slide(sid, body, bg=BG1, notes="", title=None, eyebrow=None):
    head = ""
    if eyebrow:
        head += f'<p style="font-size:24px; font-weight:700; letter-spacing:2px; text-transform:uppercase; color:{ACC}">{esc(eyebrow)}</p>'
    if title:
        head += f'<h2 style="font-size:60px; font-weight:700; line-height:1.1; color:{HEAD}">{esc(title)}</h2>'
    n = len(SLIDES) + 1
    foot = (f'<p style="position:absolute; left:128px; bottom:56px; width:1200px; font-size:24px; color:{MUTED}">Newport News Waterworks · SAP Service Cloud V2 · {TAG}</p>'
            f'<p style="position:absolute; right:128px; bottom:56px; width:200px; text-align:right; font-size:24px; color:{MUTED}">{n}</p>')
    aside = f"<aside>{esc(notes)}</aside>" if notes else ""
    SLIDES.append((sid, f'<section id="{sid}" data-transition="fade" style="background:{bg}; color:{BODY}; font-family:{F}; '
                        f'padding:112px 128px 150px; display:flex; flex-direction:column; gap:28px">{head}{body}{foot}{aside}</section>'))


def table(headers, rows, widths, size=24):
    out = [f'<table style="font-size:{size}px; color:{BODY}; font-family:{F}">']
    out.append(f'<tr style="background:{HEAD}">' + "".join(f'<th style="width:{w}%; color:{LIGHT}; font-weight:700; text-align:left">{esc(h)}</th>' for h, w in zip(headers, widths)) + "</tr>")
    for i, r in enumerate(rows):
        bgc = f' style="background:{BG2}"' if i % 2 else ""
        out.append(f"<tr{bgc}>" + "".join(f"<td>{esc(c)}</td>" for c in r) + "</tr>")
    out.append("</table>")
    return "".join(out)


def card(title, lines, accent=ACC, size=26):
    li = "".join(f'<p style="font-size:{size}px; line-height:1.35; color:{BODY}">{esc(l)}</p>' for l in lines)
    return (f'<div style="flex:1; display:flex; flex-direction:column; gap:10px; background:#FFFFFF; padding:28px 32px; '
            f'border:1px solid #D5DED6; border-top:6px solid {accent}; border-radius:12px">'
            f'<h3 style="font-size:32px; font-weight:700; color:{HEAD}; line-height:1.2">{esc(title)}</h3>{li}</div>')


def short(ref, n=34):
    name = PROC[ref][1].split(" (")[0].split(" –")[0]
    return (name[:n - 1] + "…") if len(name) > n else name


# ------------------------------------------------------------------ slides (build PIs vs. test PI)
_mod = {1: "nnww_scv2_pi_slides_build.py", 2: "nnww_scv2_pi_slides_build.py", 3: "nnww_scv2_pi_slides_test.py", 4: "nnww_scv2_pi_slides_deploy.py"}[PI]
exec(compile(open(os.path.join(HERE, _mod), encoding="utf-8").read(), _mod, "exec"))

# ------------------------------------------------------------------ write files
os.makedirs(os.path.join(ROOT_OUT, "project", "slides"), exist_ok=True)
for sid, h in SLIDES:
    open(os.path.join(ROOT_OUT, "project", "slides", f"{sid}.html"), "w", encoding="utf-8").write(_AL.relabel(h))
order = [s for s, _ in SLIDES]
secs = globals().get("SECS") or {"s1": {"description": f"Context: where PI {PI} sits and what it delivers", "start": "cover"},
        "s2": {"description": f"PI {PI} objectives, features and developments", "start": "objectives"},
        "s3": {"description": "Capacity and sprint-by-sprint backlog", "start": "capacity"},
        "s4": {"description": "Dependencies, readiness, risks and commitment", "start": "deps"}}
deck = {"v": 4, "createdOnFiles": {"v": 1, "at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")},
        "title": f"NNWW SCv2 {TAG}", "order": order, "sections": secs, "cover": "cover",
        "faces": {"public-sans": {"family": "Public Sans", "href": "https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&display=swap"}},
        "designSystems": []}
json.dump(deck, open(os.path.join(ROOT_OUT, "project", "deck.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(len(order), "slides:", order)
