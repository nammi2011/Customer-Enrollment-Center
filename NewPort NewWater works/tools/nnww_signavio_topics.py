# -*- coding: utf-8 -*-
"""NNWW – SAP Signavio BPM topics: content for the topic guide (Word, web page, workbook), the DMN decision tables
and the customer journeys, plus the per-process relevance matrix.

Topics follow the SAP Signavio learning areas: business process management, Process Collaboration Hub, Process
Manager, process modeling and design, Process Governance, administration, decision modeling (DMN), customer
journey modeling and the business process model connector. Menu names that depend on the tenant release are
marked [verify]; NNWW decisions [confirm].
"""
import os, sys, collections
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_signavio_bpmn as B
import nnww_enrich as EN

A = B.architecture()
PROCS = {p["id"]: (g, a, p) for g in A for a in g["areas"] for p in a["procs"]}
REGULATORY = {"BPD-05", "BPD-07", "AMI-BPD-03"}  # shut-off rules, water quality / backflow, remote disconnection

# ================================================================== DMN decision tables
# inputs: (label, variable, typeRef); outputs: (label, name, typeRef); rules: ([input entries as FEEL], [output values as FEEL])
DMN = [
    dict(id="D01", name="Move field-order determination", hit="FIRST",
         inputs=[("Move event", "moveEvent", "string"), ("Water on at premise", "waterOn", "boolean"), ("Days vacant", "daysVacant", "number"),
                 ("AMI read available", "amiReadAvailable", "boolean"), ("Meter removal requested", "meterRemoval", "boolean"), ("Lock required by policy", "lockRequired", "boolean")],
         outputs=[("Field order type", "fieldOrderType", "string"), ("Reason", "reason", "string")],
         rules=[(['"Move-in"', "false", "-", "-", "-", "-"], ['"NWON"', '"Turn on with leak check"']),
                (['"Move-in"', "-", "> 30", "-", "-", "-"], ['"NWON"', '"Vacant beyond threshold (30 days, to confirm)"']),
                (['"Move-out"', "-", "-", "-", "true", "-"], ['"NWRM"', '"Meter removal: demolition or hydrant meter return"']),
                (['"Move-out"', "-", "-", "-", "-", "true"], ['"NWOF"', '"Turn off or lock where NNWW policy requires"']),
                (["-", "-", "-", "false", "-", "-"], ['"NWRD"', '"AMI read missing: field read"']),
                (["-", "-", "-", "-", "-", "-"], ['"None"', '"AMI read and remote valve; no field visit"'])],
         processes=["4.1", "4.2", "4.3", "4.4", "A3.4"], implemented="S/4HANA BRFplus move rules (rule R08) and move field-order determination", source="CDD-06"),
    dict(id="D02", name="Security deposit and exemption", hit="FIRST",
         inputs=[("Customer class", "customerClass", "string"), ("Transfer of service", "transfer", "boolean"), ("Owner or landlord account", "ownerAccount", "boolean"),
                 ("Good payment history (24 months)", "goodHistory", "boolean"), ("Letter of credit on file", "letterOfCredit", "boolean"),
                 ("Non-cash security pending", "nonCashPending", "boolean"), ("Supervisor waiver", "supervisorWaiver", "boolean"), ("Hardship waiver", "hardshipWaiver", "boolean")],
         outputs=[("Deposit required", "depositRequired", "boolean"), ("Exemption reason", "exemptionReason", "string")],
         rules=[(['"Government"', "-", "-", "-", "-", "-", "-", "-"], ["false", '"03 Government / municipal account"']),
                (["-", "true", "-", "-", "-", "-", "-", "-"], ["false", '"04 Transfer: existing deposit moved"']),
                (["-", "-", "true", "-", "-", "-", "-", "-"], ["false", '"05 Owner allocation / landlord account"']),
                (["-", "-", "-", "true", "-", "-", "-", "-"], ["false", '"01 Good payment history (24 months)"']),
                (["-", "-", "-", "-", "true", "-", "-", "-"], ["false", '"02 Letter of credit from prior utility"']),
                (["-", "-", "-", "-", "-", "true", "-", "-"], ["false", '"06 Non-cash security pending"']),
                (["-", "-", "-", "-", "-", "-", "true", "-"], ["false", '"07 Supervisor-approved waiver"']),
                (["-", "-", "-", "-", "-", "-", "-", "true"], ["false", '"08 Medical / hardship waiver (policy to confirm)"']),
                (["-", "-", "-", "-", "-", "-", "-", "-"], ["true", '"No exemption"'])],
         processes=["4.1", "4.3", "7.5"], implemented="S/4HANA move-in security deposit and exemption reasons", source="CDD-06"),
    dict(id="D03", name="Remote disconnection routing", hit="FIRST",
         inputs=[("Disconnection reason", "reason", "string"), ("Supply guarantee set", "supplyGuarantee", "boolean"), ("Installation type", "installationType", "string"),
                 ("Premise type", "premiseType", "string"), ("Valve capability", "valveCapability", "boolean"), ("Command hold on device", "commandHold", "boolean"),
                 ("Open Clevest order", "openFieldOrder", "boolean"), ("Weather block active", "weatherBlock", "boolean")],
         outputs=[("Route", "route", "string"), ("Note", "note", "string")],
         rules=[(['"04","05","06"', "-", "-", "-", "-", "-", "-", "-"], ['"Field"', '"Tamper, safety or backflow: field only"']),
                (["-", "true", "-", "-", "-", "-", "-", "-"], ['"Field review"', '"Supply guarantee reason set"']),
                (["-", "-", '"FIR","HYD"', "-", "-", "-", "-", "-"], ['"Excluded"', '"Fire line or hydrant"']),
                (["-", "-", "-", '"MFM"', "-", "-", "-", "-"], ['"Excluded"', '"Master-metered premise: tenant protection"']),
                (["-", "-", "-", "-", "false", "-", "-", "-"], ['"Field"', '"Device has no valve capability"']),
                (["-", "-", "-", "-", "-", "true", "-", "-"], ['"Skip and re-date"', '"Command hold on device"']),
                (["-", "-", "-", "-", "-", "-", "true", "-"], ['"Skip"', '"Open field order on installation"']),
                (['"01"', "-", "-", "-", "-", "-", "-", "true"], ['"Re-date"', '"Freeze (32 °F or below) or heat advisory, to confirm"']),
                (["-", "-", "-", "-", "-", "-", "-", "-"], ['"Remote"', '"Send remote disconnect command"'])],
         processes=["A3.1", "A3.2", "A3.5", "A3.6", "A3.7", "7.6"], implemented="S/4HANA AMI disconnection eligibility checks and remote-eligible reasons", source="CDD-A04"),
    dict(id="D04", name="Case service level determination", hit="FIRST",
         inputs=[("Case type", "caseType", "string"), ("Priority", "priority", "number")],
         outputs=[("Service level", "serviceLevel", "string"), ("Targets", "targets", "string")],
         rules=[(['"ZCMP"', "-"], ['"SL_CMP"', '"Acknowledge 1 business day, resolve 10 business days"']),
                (['"ZBFL"', "-"], ['"SL_BFL"', '"Resolve 15 business days"']),
                (["-", "1"], ['"SL_P1"', '"First response 1 h, resolution 1 business day"']),
                (["-", "2"], ['"SL_P2"', '"First response 4 business hours, resolution 2 business days"']),
                (["-", "3"], ['"SL_P3"', '"First response 1 business day, resolution 5 business days"']),
                (["-", "4"], ['"SL_P4"', '"First response 2 business days, resolution 10 business days"'])],
         processes=["2.1", "2.2", "2.4", "8.3", "8.4"], implemented="SAP Service Cloud V2 service level determination", source="CDD-04"),
    dict(id="D05", name="Case routing to team", hit="FIRST",
         inputs=[("Case type", "caseType", "string"), ("Category", "category", "string"), ("Severity", "severity", "string"), ("System event", "systemEvent", "string")],
         outputs=[("Team", "team", "string")],
         rules=[(['"ZBIL","ZHBL"', "-", "-", "-"], ['"CS_BILLING"']), (['"ZPAY"', "-", "-", "-"], ['"CS_COLL"']), (['"ZMOV"', "-", "-", "-"], ['"CS_MOVES"']),
                (['"ZFSR"', "-", "-", "-"], ['"FIELD_DISP"']), (['"ZWQC"', "-", "-", "-"], ['"WQ_LAB"']), (['"ZBFL"', "-", "-", "-"], ['"XCONN"']),
                (['"ZMTR"', "-", "-", "-"], ['"METER_SVC"']), (['"ZCMP"', '"Claim"', "-", "-"], ['"RISK_MGMT"']), (['"ZCMP"', "-", '"L2","L3"', "-"], ['"CS_MGMT"']),
                (['"ZCMP"', "-", "-", "-"], ['"CS_GENERAL"']), (['"ZSYS"', "-", "-", '"AMI leak"'], ['"METER_SVC"']),
                (['"ZSYS"', "-", "-", '"Instalment plan","Bankruptcy"'], ['"CS_COLL"']), (['"ZSYS"', "-", "-", '"Cityworks repair"'], ['"FIELD_DISP"']),
                (["-", "-", "-", "-"], ['"CS_GENERAL"'])],
         processes=["2.1", "2.2", "2.4", "2.5", "8.3", "8.4"], implemented="SAP Service Cloud V2 routing rules", source="CDD-04"),
    dict(id="D06", name="Service order determination", hit="UNIQUE",
         inputs=[("Order code", "orderCode", "string")],
         outputs=[("Order type", "orderType", "string"), ("Material", "material", "string"), ("Work center", "workCenter", "string"), ("Priority", "priority", "number")],
         rules=[(['"LC-CUST"'], ['"ZW01"', '"101"', '"FS-METER"', "2"]), (['"LP-PRESS"'], ['"ZW01"', '"102"', '"FS-SVC"', "2"]),
                (['"NW-NOWATER"'], ['"ZW03"', '"301"', '"FS-SVC"', "1"]), (['"MB-BREAK"'], ['"ZW03"', '"302"', '"Cityworks crew"', "1"]),
                (['"HY-DAMAGE"'], ['"ZW03"', '"303"', '"Cityworks crew"', "2"]), (['"TO-ON"'], ['"ZW01"', '"110"', '"FS-SVC"', "2"]),
                (['"TO-OFF"'], ['"ZW01"', '"111"', '"FS-SVC"', "3"]), (['"TO-RECON"'], ['"ZW01"', '"112"', '"FS-SVC"', "1"]),
                (['"MR-REREAD"'], ['"ZW02"', '"201"', '"FS-METER"', "3"]), (['"MT-INVEST"'], ['"ZW02"', '"202"', '"FS-METER"', "3"]),
                (['"MT-TEST"'], ['"ZW02"', '"203"', '"METER-SHOP"', "4"]), (['"MX-EXCH"'], ['"ZW02"', '"204"', '"FS-METER"', "3"]),
                (['"NS-TAP"'], ['"ZW04"', '"401"', '"Cityworks"', "4"]), (['"NS-MSET"'], ['"ZW04"', '"402"', '"FS-METER"', "4"])],
         processes=["8.1", "8.2", "5.4", "5.5", "5.6", "10.2", "10.3", "A3.6"], implemented="SAP Service Cloud V2 order codes and S/4HANA service order determination", source="CDD-07"),
    dict(id="D07", name="Meter-read validation tolerance", hit="FIRST",
         inputs=[("Validation class", "validationClass", "string"), ("Period consumption (CCF)", "consumption", "number")],
         outputs=[("Upper limit", "upperLimit", "string"), ("Lower limit", "lowerLimit", "string")],
         rules=[(['"WRES"', "< 10"], ['"+400 %"', '"-100 %"']), (['"WRES"', "[10..30]"], ['"+200 %"', '"-80 %"']), (['"WRES"', "> 30"], ['"+100 %"', '"-70 %"']),
                (['"WCOM"', "-"], ['"+100 %"', '"-60 %"']), (['"WIRR"', "-"], ['"+500 %"', '"none"']), (['"WFIR"', "-"], ['"fixed value 1 CCF"', '"none"']),
                (['"WMFU","WMUN"', "-"], ['"to confirm"', '"to confirm"']), (['"WHYD"', "-"], ['"minimal checks"', '"none"'])],
         processes=["A2.1", "A2.2", "A2.3", "A2.6", "5.6"], implemented="S/4HANA meter reading validation classes and tolerance limits", source="CDD-A03"),
]
DMN_BY_PROC = collections.defaultdict(list)
for d in DMN:
    for p in d["processes"]:
        DMN_BY_PROC[p].append(d["id"])


def dmn_xml(d):
    from xml.sax.saxutils import escape, quoteattr
    E = ['<?xml version="1.0" encoding="UTF-8"?>',
         f'<definitions xmlns="https://www.omg.org/spec/DMN/20191111/MODEL/" id="defs_{d["id"]}" name={quoteattr(d["id"] + " " + d["name"])} namespace="urn:nnww:dmn" exporter="Nammiai NNWW model generator" exporterVersion="1.0">',
         f'  <decision id="{d["id"]}" name={quoteattr(d["name"])}>',
         f'    <description>{escape("NNWW – " + d["name"] + ". Implemented in: " + d["implemented"] + ". Source: " + d["source"] + ". Used by processes " + ", ".join(d["processes"]) + ". Values marked to confirm are NNWW proposals.")}</description>',
         f'    <decisionTable id="{d["id"]}_dt" hitPolicy="{d["hit"]}">']
    for i, (lab, var, t) in enumerate(d["inputs"]):
        E.append(f'      <input id="{d["id"]}_in{i}" label={quoteattr(lab)}><inputExpression id="{d["id"]}_ie{i}" typeRef="{t}"><text>{var}</text></inputExpression></input>')
    for i, (lab, name, t) in enumerate(d["outputs"]):
        E.append(f'      <output id="{d["id"]}_out{i}" label={quoteattr(lab)} name="{name}" typeRef="{t}"/>')
    for r, (ins, outs) in enumerate(d["rules"], start=1):
        E.append(f'      <rule id="{d["id"]}_r{r}">')
        for i, v in enumerate(ins):
            E.append(f'        <inputEntry id="{d["id"]}_r{r}_i{i}"><text>{escape(v)}</text></inputEntry>')
        for i, v in enumerate(outs):
            E.append(f'        <outputEntry id="{d["id"]}_r{r}_o{i}"><text>{escape(v)}</text></outputEntry>')
        E.append('      </rule>')
    E += ['    </decisionTable>', '  </decision>', '</definitions>']
    return "\n".join(E)


def dmn_rows(d):
    """Readable rule rows for documents: Rule, inputs…, outputs…"""
    clean = lambda v: v.replace('"', "") if v != "-" else "any"
    return [[str(i)] + [clean(x) for x in ins] + [clean(x) for x in outs] for i, (ins, outs) in enumerate(d["rules"], start=1)]


# ================================================================== customer journeys
JOURNEYS = [  # id, name, persona, stages: (stage, customer goal, touchpoints, processes, moment that matters [hypothesis], signal)
    ("J1", "Start water service", "New resident or business",
     [("Find out how", "Know what is needed and how long it takes", "Website, SEW portal, IVR", ["9.2", "9.3", "1.7"], "Unclear documents and fees", "Portal start-service completion rate"),
      ("Apply", "Request service for a move-in date", "SEW portal, phone (CSR), lobby", ["4.1", "3.1", "3.2"], "Repeating details across channels", "Move-in cycle time"),
      ("Verify and set up account", "Prove identity, choose billing and payment options", "CSR, portal", ["1.2", "3.3", "3.4", "3.7"], "Identity checks by phone take long", "First-contact resolution"),
      ("Deposit and fees", "Understand and pay any deposit or fee", "CSR, portal, payment page", ["4.1", "7.5", "7.2"], "Surprise deposit", "Share of move-ins with deposit exemption (D02)"),
      ("Water on", "Have water on the move-in date", "AMI valve, field technician", ["A3.4", "8.1", "8.2"], "Waiting at home for a technician", "Move-ins needing a field visit (D01)"),
      ("Welcome and first bill", "Receive confirmation and an understandable first bill", "E-mail, letter, e-bill", ["9.1", "9.4"], "Prorated first bill confuses", "Bill-explanation contacts within 60 days")]),
    ("J2", "Move out or transfer service", "Resident moving within or out of the service area",
     [("Request stop or transfer", "Stop or move service on a chosen date", "SEW portal, phone", ["9.2", "4.2", "4.3"], "Unsure whether the old and new addresses are linked", "Transfer requests completed in one contact"),
      ("Change the date", "Move the date or cancel", "Phone, portal", ["4.4"], "Date change not reaching the field crew", "Field orders re-dated on time"),
      ("Final read", "Pay only for own usage", "AMI final read, field read", ["A3.4", "A2.4"], "Estimated final read", "Final bills with actual reads"),
      ("Final bill and refund", "Get the final bill and any deposit back quickly", "E-mail, letter, refund", ["4.2", "7.7"], "Slow deposit refund", "Days from move-out to refund")]),
    ("J3", "Understand and pay my bill", "Residential customer",
     [("Receive the bill", "Get the bill on time in the chosen channel", "E-bill, paper bill", ["9.4", "9.1"], "Paper and e-bill both arrive", "E-bill enrolment rate"),
      ("Question the bill", "Understand a charge", "Phone, chat, portal", ["6.1", "1.1", "1.4", "2.1"], "Transfers between agents", "First-contact resolution"),
      ("Correction", "Get a wrong bill fixed", "CSR, back office", ["6.3", "6.5", "2.3"], "Long wait for rebill", "Bill exception ageing"),
      ("Pay", "Pay easily", "Portal, IVR, agent, autopay", ["7.1", "7.2", "9.3"], "Card payment only by phone", "Self-service payment share"),
      ("Plan ahead", "Spread costs or automate", "Budget billing, ACH", ["6.4", "3.4"], "Budget amount surprises", "Budget-billing enrolment and true-up contacts")]),
    ("J4", "Behind on payments and restoring service", "Customer in payment difficulty",
     [("Reminder", "Know the amount due and the deadline", "Bill, letter, SMS", ["7.6", "9.1"], "Notice not understood", "Payments after first reminder"),
      ("Arrangement", "Agree a plan that is affordable", "Phone, portal, PromisePay", ["7.3", "7.4"], "Plan options unclear", "Arrangements kept"),
      ("Notice before shut-off", "Get a fair warning and protections applied", "Letter, phone, door hanger", ["A3.2", "1.6"], "Protected customers not flagged", "Shut-offs with complete notice trail"),
      ("Disconnection", "Shut-off only when rules allow", "AMI valve, field crew", ["A3.1", "A3.7", "7.6", "10.1"], "Shut-off in extreme weather", "Disconnections blocked by D03 rules"),
      ("Pay and restore", "Water back on fast after payment", "Payment channels, AMI valve, field crew", ["7.2", "5.4", "A3.3", "A3.6"], "Waiting overnight for reconnection", "Reconnections within 24 h")]),
    ("J5", "High bill or leak", "Residential customer with unusual usage",
     [("Alert", "Learn about a leak early", "SMS, e-mail, portal", ["A4.1", "A4.2", "5.5"], "Alert arrives after the bill", "Alerts sent before bill issue"),
      ("Investigate", "See usage and find the cause", "Portal usage view, CSR", ["6.2", "5.2", "5.3", "A2.4", "A5.3"], "Usage data not visible to the customer", "High-bill cases resolved without a field visit"),
      ("Field check", "Have the meter or leak checked", "Field technician", ["8.1", "8.2", "5.6"], "Several visits", "Service order cycle time (D06)"),
      ("Adjustment", "Get a fair leak adjustment", "CSR, back office", ["6.3", "6.5"], "Unclear leak policy", "Leak adjustments within policy"),
      ("Prevent repeat", "Avoid the next surprise", "Alert preferences, portal", ["3.7", "A5.3"], "Alerts switched off", "Repeat high-bill cases")]),
    ("J6", "Water quality or service interruption", "Resident or business affected",
     [("Report", "Report the problem quickly", "Phone, IVR, portal", ["1.1", "10.3", "8.3"], "Busy lines during main breaks", "Calls handled during interruption events"),
      ("Case and priority", "Be taken seriously and get a reference", "CSR, case", ["2.1", "2.2", "8.3"], "No reference number", "Case SLA met (D04, D05)"),
      ("Field response", "Have the issue fixed", "Field crew, Cityworks", ["8.1", "8.2", "10.3"], "No arrival time", "Priority-1 response within 1 h"),
      ("Updates", "Know what is happening", "SMS, e-mail, portal status", ["8.5", "9.1"], "Silence after reporting", "Customers updated per event"),
      ("Resolution and follow-up", "Confirmation the water is safe", "Letter, case closure", ["8.3", "8.4", "2.4"], "Regulatory follow-up missed", "Water quality cases closed within SLA")]),
]
JOURNEY_BY_PROC = collections.defaultdict(list)
for j in JOURNEYS:
    for st in j[3]:
        for p in st[3]:
            if j[0] not in JOURNEY_BY_PROC[p]:
                JOURNEY_BY_PROC[p].append(j[0])


# ================================================================== per-process relevance
def kpi_of(pid):
    if pid.startswith("4."):
        return "Move-in cycle time; move-ins needing a field visit"
    if pid.startswith(("1.", "2.")) and pid not in ("2.3",):
        return "First-contact resolution; case SLA met"
    if pid.startswith("6.") or pid == "2.3":
        return "Bill exception ageing"
    if pid.startswith("7.") or pid == "10.1":
        return "Dunning-to-disconnection lead time"
    if pid in ("5.4", "A3.3"):
        return "Reconnection within 24 h"
    if pid.startswith("A2"):
        return "AMI read completeness; estimated reads"
    if pid.startswith("A3"):
        return "Command success"
    if pid.startswith("A1"):
        return "Device sync errors"
    if pid in ("8.1", "8.2", "8.5", "10.2", "10.3"):
        return "Service order cycle time"
    return "—"


def readers(p):
    return [ln for ln in dict.fromkeys(B.lane_of(s)[0] for s in p["steps"] if not B.lane_of(s)[1])]


def design_notes(g, p):
    n = []
    if len(p["steps"]) > 12:
        n.append("split into linked sub-processes (more than 12 steps)")
    if p["id"] in DMN_BY_PROC:
        n.append("business rule task linked to " + ", ".join(DMN_BY_PROC[p["id"]]))
    if any(B.lane_of(s)[0] == "Customer" for s in p["steps"]):
        n.append("customer lane: link the journey stage")
    sys_share = sum(1 for s in p["steps"] if B.lane_of(s)[1]) / max(1, len(p["steps"]))
    if sys_share >= 0.6:
        n.append("system-heavy: model error boundary events to BPEM / FEH")
    n.append("add decision gateways and exception paths from the BPD")
    return "; ".join(n)


def review_cycle(g):
    return "Every 6 months (regulatory)" if g["bpd"] in REGULATORY else "Annual"


MATRIX = []
for pid, (g, a, p) in PROCS.items():
    MATRIX.append(dict(pid=pid, name=p["name"], bpd=g["bpd"], owner=g["owner"], co=g["coowner"], readers=", ".join(readers(p)) or "System only",
                       design=design_notes(g, p), dmn=", ".join(DMN_BY_PROC.get(pid, [])) or "—", journey=", ".join(JOURNEY_BY_PROC.get(pid, [])) or "—",
                       kpi=kpi_of(pid), review=review_cycle(g), alm=f"NNWW-{pid}"))

# BPD-level views
BPD_ROWS = []
for g in A:
    ps = [p for a in g["areas"] for p in a["procs"]]
    hum = collections.Counter(B.lane_of(s)[0] for p in ps for s in p["steps"] if not B.lane_of(s)[1])
    sysc = collections.Counter(B.lane_of(s)[0] for p in ps for s in p["steps"] if B.lane_of(s)[1])
    exc = len(EN.get(g["bpd"]).get("exceptions", []))
    BPD_ROWS.append(dict(g=g, n=len(ps), steps=sum(len(p["steps"]) for p in ps), readers=[r for r, _ in hum.most_common(4)], systems=[s for s, _ in sysc.most_common(3)],
                         big=sum(1 for p in ps if len(p["steps"]) > 12), cust=sum(1 for p in ps if any(B.lane_of(s)[0] == "Customer" for s in p["steps"])),
                         exc=exc, dmn=sorted({d for p in ps for d in DMN_BY_PROC.get(p["id"], [])}), jrn=sorted({j for p in ps for j in JOURNEY_BY_PROC.get(p["id"], [])}),
                         stage={1: "Design in PI 0, build in PI 1, run after go-live", 2: "Design in PI 0, build in PI 2, run after go-live"}.get(g["wave"], "Design in PI 0")))
FOLDER = {"SCv2": "01 Customer Service and Engagement", "AMI": "02 Meter to Cash – AMI"}


def bpd_folder(g):
    return f"{FOLDER[g['track']]} / {g['bpd']}"


# ================================================================== topics
def T(id, title, intro, caps, use, steps, rel_head, rel_rows, deliver, verify):
    return dict(id=id, title=title, intro=intro, caps=caps, use=use, steps=steps, rel_head=rel_head, rel_rows=rel_rows, deliver=deliver, verify=verify)


TOPICS = [
    T("T1", "Business Process Management",
      ["Business process management (BPM) is the discipline of designing, running, measuring and improving an organisation's processes as a managed asset, with named owners, "
       "agreed standards and a regular improvement cycle. SAP Signavio is the tool set; BPM is the way of working that makes the tool useful.",
       "For NNWW, BPM turns the 14 business process documents into living processes: each has an owner, a model in Signavio, KPIs from process mining and a review cycle, "
       "so the design signed in PI 0 stays true after go-live."],
      ["Process architecture: value chain → BPD → process area → process (L1–L4)", "Process ownership and governance roles", "BPM lifecycle: design, implement, run, monitor, improve",
       "Standards: modeling conventions, attributes, dictionary", "Measurement: KPIs and process mining", "Continuous improvement backlog"],
      ["The 14 BPD approvers become NNWW process owners for their L2 area", "A small BPM centre of excellence (process architect, Signavio admin, modelers) runs the standards",
       "Every change after go-live follows the model-first change process", "Monthly KPI review per BPD feeds the improvement backlog"],
      [("1.1", "Confirm the BPM operating model: process owners per BPD, process architect, Signavio admin, modelers, reviewers", "—", "NNWW PMO + Nammiai", "S1"),
       ("1.2", "Approve the process architecture L1–L4 (14 BPDs, 26 areas, 89 processes + 2 proposals)", "Process landscape in Process Manager", "Process architect + owners", "S1"),
       ("1.3", "Agree BPM standards: conventions, attributes, dictionary, review cycles", "Workspace setup", "Process architect", "S1–S2"),
       ("1.4", "Set up the BPM calendar: BPD workshops (PI 0), model approval at M2, monthly KPI review after go-live, annual model review", "Process Governance", "PMO", "S2"),
       ("1.5", "Define the improvement backlog and how findings become changes (configuration, development, training, model update)", "Process Governance / Cloud ALM", "Process owners", "S5"),
       ("1.6", "Train process owners in their role (2-hour session) and modelers (2 days)", "—", "Change and training", "S2")],
      ["BPD", "Process owner", "Processes", "Lifecycle", "Improvement focus (KPI)"],
      lambda: [(r["g"]["bpd"], r["g"]["owner"], r["n"], r["stage"], "; ".join(dict.fromkeys(kpi_of(p["id"]) for a in r["g"]["areas"] for p in a["procs"] if kpi_of(p["id"]) != "—")) or "—") for r in BPD_ROWS],
      ["BPM operating model and RACI (implementation guide, section 8)", "Process architecture workbook (hierarchy L1–L4)"],
      ["Names of NNWW process owners and the long-term process architect [confirm]"]),
    T("T2", "SAP Signavio Process Collaboration Hub",
      ["The Collaboration Hub is the read-only portal where everyone at NNWW sees the approved processes: navigate from the value chain to a model, search, open task "
       "documentation and work instructions, and comment. Only approved, published revisions appear there.",
       "It is where a CSR checks the move-in steps, a supervisor reviews the case-routing rules, or an auditor follows the shut-off process – without a modeler licence."],
      ["Published process landscape and models", "Search across models, dictionary and documents", "Comments and feedback to the model owner",
       "Attribute and documentation display per element", "Personal views and favourites [verify]", "Multilingual content [verify]"],
      ["Entry page opens on the NNWW L1 value chain", "Readers are grouped by department; each sees all processes but finds 'their' BPD first",
       "User tasks carry work-instruction links for end-user training", "Comments go to the model owner and are reviewed monthly"],
      [("2.1", "Enable the Collaboration Hub and the reader user group (single sign-on)", "Setup › Collaboration Hub [verify]", "Signavio admin", "S2"),
       ("2.2", "Configure what readers see: attributes per element (process ID, owner, SAP object, work instruction link), hidden technical attributes", "Hub settings [verify]", "Process architect", "S3"),
       ("2.3", "Set the entry page to the L1 value chain and add quick links per department", "Hub settings / landing page [verify]", "Process architect", "S3"),
       ("2.4", "Publish the approved models of each BPD at sign-off (M2)", "Publish › Collaboration Hub", "Process architect", "S5"),
       ("2.5", "Enable comments and notifications to model owners; agree the monthly comment review", "Hub settings [verify]", "Process architect", "S5"),
       ("2.6", "Run 30-minute reader sessions per department; add the Hub link to the end-user training", "—", "Change and training", "S20–S23")],
      ["BPD", "Hub folder", "Main readers (roles in the models)", "Systems shown"],
      lambda: [(r["g"]["bpd"], bpd_folder(r["g"]), ", ".join(r["readers"]) or "—", ", ".join(r["systems"])) for r in BPD_ROWS],
      ["Published landscape (91 models)", "Reader guide in end-user training"],
      ["Hub settings names in the tenant release [verify]", "Reader licence count [confirm]"]),
    T("T3", "SAP Signavio Process Manager",
      ["Process Manager is the web modeler and repository: the Explorer holds folders and models, the Editor draws BPMN, value chains and DMN, the Dictionary holds shared "
       "objects (roles, systems, SAP objects), and every save creates a revision that can be compared and restored.",
       "All 91 NNWW models (89 processes + 2 proposals) are imported here, linked to the dictionary and enriched with attributes before review."],
      ["Explorer: folders, access rights, import / export (BPMN 2.0, DMN, Excel, Visio [verify])", "Editor: BPMN 2.0, value chain, DMN, journey [verify edition]",
       "Dictionary with categories and 'where used'", "Attributes on diagrams and elements", "Revisions, comparison and restore", "Modeling convention checks", "Simulation of time and cost [verify edition]"],
      ["Folder per L1 / BPD as in the package", "Dictionary: 19 roles, 8 IT systems, 692 SAP objects from the models", "19 attributes from the architecture workbook",
       "Revision comment 'Imported from NNWW BPD v0.1' as the baseline"],
      [("3.1", "Create the folder structure and access rights per BPD", "Explorer", "Process architect", "S2"),
       ("3.2", "Create attributes and dictionary categories; load the dictionary from the workbook", "Setup › attributes; Dictionary › import [verify]", "Signavio admin + modeler lead", "S2"),
       ("3.3", "Import the 91 BPMN models and 7 DMN decisions into their folders", "Explorer › Import", "Modelers", "S2"),
       ("3.4", "Link lanes and tasks to dictionary entries; fill attributes", "Editor", "Modelers", "S2–S3"),
       ("3.5", "Run the convention check; fix findings; save a baseline revision", "Editor › check [verify]", "Modelers", "S4"),
       ("3.6", "Use revision comparison in each BPD workshop to show what changed since the baseline", "Editor › revisions", "Modelers", "S2–S5")],
      ["BPD", "Folder", "Models", "Steps", "Roles / systems in models"],
      lambda: [(r["g"]["bpd"], bpd_folder(r["g"]), r["n"], r["steps"], f"{len(r['readers'])}+ / {len(r['systems'])}+") for r in BPD_ROWS],
      ["91 BPMN files, 7 DMN files", "Dictionary and attribute sheets"],
      ["Import formats and editor menus for the edition [verify]"]),
    T("T4", "Process Modeling and Design",
      ["Process modeling records how work flows – who does what, in which system, in which order, with which decisions and exceptions. Design is the step from the current "
       "way (as-is) to the target way on SAP standard (to-be). NNWW's BPDs already describe the to-be; the models make it precise and reusable.",
       "Good models are readable by the business: one start, named end states, verb–object task names, a lane per role, and decisions shown as gateways or linked DMN tables."],
      ["BPMN 2.0: pools, lanes, tasks, events, gateways, data objects", "Levels and linked sub-processes", "Business rule tasks linked to DMN decisions",
       "Exception handling with boundary events", "Reuse through the dictionary", "Value chains and process landscapes for navigation"],
      ["Generated models are the main path; decisions and exceptions are added in the BPD workshops", "Models over 12 steps are split into linked sub-processes",
       "Rule-driven steps (field orders, deposits, routing, eligibility, tolerances) link to the 7 DMN decisions", "Customer-lane steps link to the journey stages"],
      [("4.1", "Agree the modeling conventions (workbook sheet 'Conventions')", "—", "Process architect", "S1"),
       ("4.2", "In each BPD workshop walk the model with key users; confirm steps, lanes and SAP objects", "Editor", "Modelers + BPD leads", "S2–S5"),
       ("4.3", "Add gateways for business decisions and the exception paths from the BPD exception table", "Editor", "Modelers", "S2–S5"),
       ("4.4", "Replace rule logic in tasks with business rule tasks linked to the DMN decisions", "Editor › link decision [verify]", "Modelers", "S3–S4"),
       ("4.5", "Split long models into linked sub-processes; build L3 landscapes and L1/L2 value chains", "Editor", "Process architect", "S3"),
       ("4.6", "Mark automation opportunities and pain points as attributes for the improvement backlog", "Editor › attributes", "Modelers", "S4")],
      ["BPD", "Models > 12 steps", "Models with customer lane", "BPD exceptions to model", "DMN decisions", "Journeys"],
      lambda: [(r["g"]["bpd"], r["big"], r["cust"], r["exc"], ", ".join(r["dmn"]) or "—", ", ".join(r["jrn"]) or "—") for r in BPD_ROWS],
      ["Process-by-process design notes (appendix A)", "Modeling conventions"],
      []),
    T("T5", "SAP Signavio Process Governance",
      ["Process Governance runs workflows around the models: request a review, collect comments, approve, publish, and later handle change requests and periodic reviews. "
       "Each step is a task for a named person, with reminders and an audit trail.",
       "For NNWW it ties model approval to BPD sign-off and keeps regulatory processes – shut-off, water quality, backflow, remote disconnection – under a tighter review cycle."],
      ["Workflow editor with tasks, forms, conditions and notifications", "Approval workflow triggered from Process Manager", "Change-request workflow",
       "Scheduled periodic-review workflow [verify]", "Audit trail of decisions"],
      ["Approval: Draft → Review (key users) → Approval (process owner, co-owner) → Publish", "Change request after go-live: request → impact (configuration, development, training) → model update → approval → publish → Cloud ALM update",
       "Periodic review: annual; every 6 months for BPD-05, BPD-07 and AMI-BPD-03"],
      [("5.1", "Build the approval workflow with roles from the RACI", "Process Governance › workflow editor [verify edition]", "Signavio admin + architect", "S3"),
       ("5.2", "Map approvers per BPD (process owner, co-owner) and reviewers (key users)", "Workflow roles / user groups", "Process architect", "S3"),
       ("5.3", "Run approval per BPD with the BPD playback; publish at M2", "Process Governance tasks", "Process owners", "S4–S5"),
       ("5.4", "Build the change-request workflow with impact categories and Cloud ALM link", "Workflow editor", "Signavio admin", "S6"),
       ("5.5", "Schedule periodic reviews: annual, 6-monthly for regulatory BPDs", "Workflow trigger [verify]", "Signavio admin", "Before go-live"),
       ("5.6", "Report open tasks and overdue reviews monthly", "Process Governance reports [verify]", "Process architect", "Monthly")],
      ["BPD", "Approver", "Co-approver", "Reviewers (key-user roles)", "Review cycle"],
      lambda: [(r["g"]["bpd"], r["g"]["owner"], r["g"]["coowner"], ", ".join(r["readers"][:3]) or "—", review_cycle(r["g"])) for r in BPD_ROWS],
      ["Three workflows: approval, change request, periodic review"],
      ["Process Governance edition and scheduled triggers [verify]"]),
    T("T6", "Administrating SAP Signavio Solutions",
      ["Administration covers the tenant and workspace: users and groups, licences, single sign-on, folder access rights, attributes, dictionary categories, modeling "
       "conventions, Collaboration Hub settings, language, and housekeeping such as exports and audit history.",
       "At NNWW it is a part-time role for the Signavio admin with NNWW IT, sized for about 10 modelers, 20 approvers and all employees as readers [confirm]."],
      ["User and group management; licence assignment", "Single sign-on (SAML 2.0) with SAP Cloud Identity Services", "Folder access rights", "Attributes, dictionary categories, conventions",
       "Collaboration Hub configuration", "Export, audit history and workspace settings [verify]"],
      ["Groups: Admins, Process architects, Modelers, Reviewers / approvers, Readers", "Edit rights per BPD folder for its modelers; read for all", "Joiner / mover / leaver through the City directory"],
      [("6.1", "Set up SSO with SAP Cloud Identity Services – Identity Authentication; test with pilot users", "Setup › SSO [verify]; IAS admin console", "Signavio admin + NNWW IT", "S1"),
       ("6.2", "Create groups and assign licences", "Setup › User management [verify]", "Signavio admin", "S2"),
       ("6.3", "Set folder access rights per BPD (table below)", "Explorer › access rights", "Signavio admin", "S2"),
       ("6.4", "Configure attributes, dictionary categories, conventions, Hub settings", "Setup [verify]", "Signavio admin", "S2–S3"),
       ("6.5", "Agree joiner / mover / leaver handling and a quarterly access review", "IAS / City directory", "NNWW IT", "S3"),
       ("6.6", "Document the admin runbook: licences, exports, audit history, support contacts", "—", "Signavio admin", "Before go-live")],
      ["BPD", "Folder", "Edit (modelers)", "Approve", "Read"],
      lambda: [(r["g"]["bpd"], bpd_folder(r["g"]), f"Modelers – {r['g']['bpd']}", f"{r['g']['owner']}" + (f"; {r['g']['coowner']}" if r['g']['coowner'] != '—' else ""), "All readers") for r in BPD_ROWS],
      ["Admin runbook", "Group and access matrix"],
      ["SSO and provisioning approach with the City directory [confirm]", "Licence numbers [confirm]"]),
    T("T7", "Business Decision Modeling with DMN",
      ["DMN (Decision Model and Notation) describes business decisions as decision tables: inputs, outputs and rules, with a hit policy that says which rule applies. "
       "A BPMN business rule task links to the decision, so the process shows where a decision is made and the table shows how.",
       "NNWW's rules already live in S/4HANA (BRFplus, configuration) and Service Cloud (routing, service levels). DMN in Signavio is the business-readable master: "
       "owners approve the table, and configuration follows it. Seven decisions are prepared from the CDDs."],
      ["Decision tables with hit policies (UNIQUE, FIRST …)", "FEEL expressions for conditions", "Decision requirements diagrams [verify]",
       "Link from BPMN business rule tasks", "Import / export as DMN XML [verify]"],
      ["Seven decisions from the CDDs: field orders, deposits, remote-disconnection routing, case SLA, case routing, service orders, read tolerances",
       "Each decision names where it is implemented (BRFplus, configuration, SCv2 rule) so changes stay in step", "Values marked to confirm are decided in the BPD workshops"],
      [("7.1", "Import the 7 DMN files into a 'Decisions' folder per BPD", "Explorer › Import [verify DMN import]", "Modelers", "S2"),
       ("7.2", "Review each table with the process owner; confirm thresholds and codes", "Editor", "Process owners", "S3–S5"),
       ("7.3", "Link business rule tasks in the BPMN models to the decisions", "Editor", "Modelers", "S3–S4"),
       ("7.4", "Approve decisions in the same workflow as the models", "Process Governance", "Process owners", "S4–S5"),
       ("7.5", "Trace each decision to its implementation (BRFplus rule, configuration table) in the CDD and Cloud ALM", "Cloud ALM / CDD", "Functional leads", "S6–S10"),
       ("7.6", "Change a rule only through the change-request workflow: table first, then configuration", "Process Governance", "Process owners", "After go-live")],
      ["Decision", "Processes", "Implemented in", "Source", "Rules"],
      lambda: [(f"{d['id']} {d['name']}", ", ".join(d["processes"]), d["implemented"], d["source"], len(d["rules"])) for d in DMN],
      ["7 DMN files (03 DMN Decisions)", "Decision tables in appendix B"],
      ["DMN import and FEEL support in the tenant [verify]"]),
    T("T8", "SAP Signavio Customer Journey Modeling",
      ["Customer journey modeling (SAP Signavio Journey Modeler) describes what a customer experiences: stages, goals, touchpoints and moments that matter, with the "
       "internal processes that serve each stage linked underneath. It joins the outside-in view to the process models.",
       "For NNWW six journeys cover the main customer moments – start service, move out, understand and pay a bill, payment difficulty, high bill or leak, and water "
       "quality or interruptions – each stage linked to the BPD processes and a measurable signal."],
      ["Journey models with stages, touchpoints and personas", "Links from journey steps to BPMN processes", "Experience data (survey) and operational KPIs on stages [verify]",
       "Emotion or effort curve per stage [verify]"],
      ["Six journeys, 30 stages, each linked to NNWW processes", "Moments that matter are hypotheses to validate with customer research", "Signals feed the KPI dashboards and future surveys"],
      [("8.1", "Confirm Journey Modeler licence and edition", "SAP order form", "NNWW IT", "S1"),
       ("8.2", "Create the six journeys with personas and stages from the workbook", "Journey Modeler [verify]", "Process architect + Customer Service", "S3"),
       ("8.3", "Link each stage to the BPMN processes listed", "Journey Modeler › link process [verify]", "Modelers", "S3"),
       ("8.4", "Validate moments that matter with CSR feedback and customer data", "Workshop", "Customer Service", "S4–S5"),
       ("8.5", "Attach signals: process-mining KPIs after go-live; customer surveys if NNWW adopts them", "Journey Modeler / Process Intelligence [verify]", "Process owners", "Hypercare + 2 months"),
       ("8.6", "Use journeys to prioritise improvements in the monthly review", "—", "Process owners", "Monthly")],
      ["Journey", "Persona", "Stages", "Processes linked"],
      lambda: [(f"{j[0]} {j[1]}", j[2], len(j[3]), ", ".join(dict.fromkeys(p for st in j[3] for p in st[3]))) for j in JOURNEYS],
      ["Six journey definitions (appendix C, workbook sheet 'Journeys')"],
      ["Journey Modeler availability and experience-data options [verify]"]),
    T("T9", "Configuring the Business Process Model Connector",
      ["The process model connector links SAP Signavio Process Manager with SAP's application lifecycle management, so the process hierarchy and BPMN models are "
       "available in SAP Cloud ALM (or SAP Solution Manager 7.2) where requirements, user stories, tests and defects are managed [verify connector scope and name for the release].",
       "For NNWW this makes the NNWW process ID the common key: a requirement, a user story, a UAT script and a defect all point to the same model."],
      ["Technical connection (OAuth client / technical user) between Signavio and the ALM tenant [verify]", "Selection of the process hierarchy and models to synchronise",
       "Direction: Signavio is the master for models; ALM consumes them", "Re-synchronisation after model changes"],
      ["Signavio is master for L1–L4; Cloud ALM consumes the hierarchy", "Key 'NNWW-<process ID>' in Cloud ALM matches the model attribute", "Test cases and UAT scripts reference the same key"],
      [("9.1", "Confirm the ALM tool (SAP Cloud ALM assumed) and the connector option for the releases [verify]", "SAP Help / Cloud ALM", "IT / Cloud ALM admin", "S5"),
       ("9.2", "Create the technical connection: OAuth client or technical user in Signavio, destination or communication arrangement in Cloud ALM [verify]", "Signavio Setup; Cloud ALM administration", "IT / Cloud ALM admin", "S6"),
       ("9.3", "Select the root (NNWW Process Landscape) and synchronise L1–L4", "Cloud ALM process management [verify]", "Process architect", "S6–S7"),
       ("9.4", "Map Cloud ALM solution processes to NNWW process IDs; check counts (89 processes; 2 proposals only if agreed)", "Cloud ALM", "Process architect", "S7"),
       ("9.5", "Link requirements, user stories, test cases and UAT scripts to the solution processes", "Cloud ALM", "Test lead + PO", "S8–S16"),
       ("9.6", "Re-synchronise after each approved model change (change-request workflow step)", "Cloud ALM", "Process architect", "After go-live")],
      ["BPD", "Models to synchronise", "Cloud ALM keys", "Direction"],
      lambda: [(r["g"]["bpd"], r["n"], f"NNWW-{r['g']['areas'][0]['procs'][0]['id']} … ", "Signavio → Cloud ALM") for r in BPD_ROWS],
      ["Cloud ALM key per process (appendix A)"],
      ["Connector name, scope and setup steps for the tenant releases [verify]", "Cloud ALM as the programme ALM tool [confirm]"]),
]
for t in TOPICS:
    t["rel_rows"] = t["rel_rows"]()


# ================================================================== PI deck views (decisions and journeys per programme increment)
def _bpd_of(pid):
    return PROCS[pid][0]["bpd"]


def pi_dmn(bpds):
    """Build PIs: decisions with processes in the given BPDs."""
    out = []
    for d in DMN:
        ps = [p for p in d["processes"] if _bpd_of(p) in bpds]
        if ps:
            out.append((f"{d['id']} {d['name']}", ", ".join(ps), d["implemented"], len(d["rules"])))
    return out


def pi_journeys(bpds):
    """Build PIs: journey stages served by processes of the given BPDs."""
    out = []
    for j in JOURNEYS:
        st = [s for s in j[3] if any(_bpd_of(p) in bpds for p in s[3])]
        if st:
            ps = list(dict.fromkeys(p for s in st for p in s[3] if _bpd_of(p) in bpds))
            out.append((f"{j[0]} {j[1]}", ", ".join(s[0] for s in st), ", ".join(ps), "; ".join(s[5] for s in st[:2]) + (" …" if len(st) > 2 else "")))
    return out


def test_dmn(bpds):
    """PI 3: one test case per rule at least; system level by implementation."""
    out = []
    for d in DMN:
        ps = [p for p in d["processes"] if _bpd_of(p) in bpds]
        if ps:
            lvl = "SIT (S/4HANA)" if d["implemented"].startswith("S/4") else "SIT (Service Cloud)"
            out.append((f"{d['id']} {d['name']}", f"{len(d['rules'])} (one per rule)", ", ".join(ps), f"{lvl}; UAT sign-off by owner"))
    return out


def test_journeys(bpds):
    out = []
    for j in JOURNEYS:
        st = [s for s in j[3] if any(_bpd_of(p) in bpds for p in s[3])]
        if st:
            out.append((f"{j[0]} {j[1]}", len(st), len({p for s in st for p in s[3] if _bpd_of(p) in bpds}), "UAT walkthrough end to end with Customer Service as the persona"))
    return out


def deploy_dmn(bpds):
    return [(f"{d['id']} {d['name']}", d["implemented"], "[ ]") for d in DMN if any(_bpd_of(p) in bpds for p in d["processes"])]


def deploy_journeys(bpds):
    out = []
    for j in JOURNEYS:
        st = [s for s in j[3] if any(_bpd_of(p) in bpds for p in s[3])]
        if st:
            out.append((f"{j[0]} {j[1]}", "; ".join(s[5] for s in st[:3]) + (" …" if len(st) > 3 else "")))
    return out


SCV2_BPDS = [g["bpd"] for g in A if g["track"] == "SCv2"]
AMI_BPDS = [g["bpd"] for g in A if g["track"] == "AMI"]
