# -*- coding: utf-8 -*-
"""Single source of truth for the SCv2 solution alignment of 11 December 2026.

Baseline (decided 11 Dec 2026):
  * CRM Developments Inventory and Disposition v2.0 (8 Dec 2026) - builds D1-D9, G10, G11 are the master
    development list; the 9 Nov 2026 inventory is the object list behind it
  * Configuration Guide v1.4 - the 16 case types and the configuration decisions (sections 5.0.0A-5.0.0SA)
  * Old development IDs SC-C01 ... SC-X04 are kept only as cross-references (SC_TO_DG)

Every builder that names case types, development IDs or the Configuration Guide decisions imports this module,
so the BPDs, developments, Signavio models and solution documents tell the same story.
"""
from collections import OrderedDict

ALIGN_DATE = "11 December 2026"
ALIGN_NOTE = ("Aligned on 11 December 2026 with the CRM Developments Inventory and Disposition v2.0 (builds D1–D9, G10–G12 "
              "are the master development list) and Configuration Guide v1.4 (16 case types and configuration decisions).")
CONFIG_GUIDE = "Configuration Guide v1.4"

# ---------------------------------------------------------------- 16 case types (Configuration Guide 5.0.0H / 5.0.0Q)
# code: (name, status schema, service level, team, catalog, form, approval, BPD)
CASE_TYPES = OrderedDict([
    ("ZBIL", ("Billing inquiry", "ZA", "SL-STD (Urgent → SL-STD-H)", "CSC (Billing on hand-off)", "Billing & Payments", "–", "–", "BPD-04")),
    ("ZHBL", ("High bill / usage", "ZF", "SL-STD", "CSC → Billing", "Billing & Payments", "–", "–", "BPD-04")),
    ("ZADJ", ("Adjustment / credit", "ZA", "SL-FIN", "Billing", "Billing & Payments", "FRM_ADJ", "Yes – amount bands", "BPD-04")),
    ("ZPAY", ("Payment / arrangement", "ZA", "SL-STD", "Credit & Collections", "Billing & Payments", "FRM_PAY", "–", "BPD-05")),
    ("ZCOL", ("Collections / disconnection", "ZA", "SL-URG (reconnect) / SL-STD", "Credit & Collections", "Billing & Payments", "FRM_COL", "Yes – medical hold", "BPD-05")),
    ("ZMOV", ("Move exception", "ZA", "SL-STD", "CSC", "Customer & Account", "FRM_MOV", "–", "BPD-02")),
    ("ZACC", ("Account maintenance", "ZA", "SL-STD", "CSC", "Customer & Account", "–", "–", "BPD-01")),
    ("ZBPM", ("Back-office exception", "ZA", "SL-STD", "Billing", "Billing & Payments", "–", "–", "BPD-03")),
    ("ZMTR", ("Meter / AMI", "ZF", "SL-FLD", "Metering & AMI", "Metering & Field", "–", "–", "BPD-06")),
    ("ZFLD", ("Field service", "ZF", "SL-FLD / SL-URG", "Field Services Dispatch", "Metering & Field", "–", "–", "BPD-06")),
    ("ZNSV", ("New service", "ZF", "SL-FLD", "Engineering / New Service", "Metering & Field", "–", "–", "BPD-06")),
    ("ZINC", ("Main break / incident", "ZF", "SL-URG", "Field Services Dispatch", "Metering & Field", "FRM_INC", "–", "BPD-06")),
    ("ZWQL", ("Water quality", "ZR", "SL-URG (health) / SL-REG", "Water Quality", "Regulatory", "FRM_WQ", "–", "BPD-07")),
    ("ZBKF", ("Backflow", "ZR", "SL-REG", "Cross-Connection", "Regulatory", "FRM_BKF", "–", "BPD-07")),
    ("ZCMP", ("Complaint / compliment", "ZR", "SL-REG", "Supervisors", "Regulatory + Customer & Account", "–", "Yes – response", "BPD-03")),
    ("ZTPJ", ("Third-party jurisdiction", "ZR", "SL-STD", "Credit & Collections (confirm)", "Billing & Payments", "–", "–", "BPD-05")),
])

def case_type_label(code):
    return f"{code} {CASE_TYPES[code][0]}"

# Codes in earlier documents that look like case types but are note or attachment types (Configuration Guide 4.4 / 4.7)
NOT_CASE_TYPES = {
    "ZCST": "note type (customer statement)", "ZINT": "note type (internal)", "ZRES": "note type (resolution)",
    "ZREG": "note type (regulatory)", "ZMIG": "note type (migrated CRM history)",
    "ZOWN": "attachment type (ownership / lease proof)", "ZDTH": "attachment type (death certificate)",
    "ZBNK": "attachment type (bankruptcy order)", "ZPHO": "attachment type (photo)", "ZWQR": "attachment type (water-quality result)",
    "ZINV": "attachment type (invoice evidence)", "ZLEG": "attachment type (legal document)", "ZLAB": "attachment type (lab result)",
}

# ---------------------------------------------------------------- master development list (v2.0 + G12)
# id: (title, platform, status, effort days, SOW position, old SC IDs, CRM objects replaced)
SOW_S4 = "S/4HANA workstream (Track 1 / 2) – needed with any front office; not SvC scope"
SOW_T3 = "Track 3 custom integration – out of scope unless explicitly agreed (WRICEF inventory, change control §4.5.1)"
DEVS = OrderedDict([
    ("D1", ("Move-in / move-out defaults and order-type rule", "S/4HANA (BRFplus, released enhancement spots)", "Required", "8–15", SOW_S4, "SC-E01, SC-E02",
            "Install-meter scenario report; contract-account update at move-out; validation parts of the six move workflows")),
    ("D2", ("Mass, portal and hydrant move programs without the CRM leg", "S/4HANA (custom-code remediation)", "Required", "15–25", SOW_S4, "–",
            "Mass move-in / move-out order creation; SEW move-out mass run; MCF move-in requests; hydrant full install and move-in tool; owner-allocation mass tool")),
    ("D3", ("Letter programs and 11 forms in S/4HANA correspondence", "S/4HANA (print workbench, Adobe forms)", "Required", "20–30", SOW_S4 + "; forms are WRICEF objects", "SC-X01 (forms)",
            "Adjustment No Basis, Cross Meter, Unauthorized Use, High Bill follow-up, Deceased, Flow Test, Payment on Closed Account and 11 forms")),
    ("D4", ("S/4HANA events to the SvC timeline (and case where mapped)", "Integration Suite (custom flow)", "Required to keep today's automation", "8–12", SOW_T3, "SC-I04",
            "IR on instalment-plan deactivation; contacts for move date change and bankruptcy; BP contact on charge / credit; ZBPM back-office exceptions")),
    ("D5", ("Cityworks work-order number to the case", "Integration Suite (custom flow)", "Required to keep today's automation", "3–5", SOW_T3 + "; Cityworks interface is named in the SOW", "SC-I04 (part)",
            "Cityworks interaction-record update")),
    ("D6", ("PromisePay plan status on the contract account", "Integration Suite (post-exit script)", "Optional", "5–8", SOW_T3, "–",
            "PromisePay interfaces (visibility part)")),
    ("D7", ("One-click letter from a case", "SvC external hook + Integration Suite", "Optional", "8–12", SOW_T3, "SC-X01 (request)",
            "Customer Letter Dashboard (request part)")),
    ("D8", ("Zoom Contact Center adapter for SvC", "Vendor widget + Integration Suite", "Required only if Zoom has no delivered SvC V2 adapter", "8–15", SOW_T3, "SC-I01",
            "SEW IVR / phone-system hand-off (agent side)")),
    ("D9", ("Credit and refund approval started from a case", "SAP Build Process Automation", "Optional (standard FI-CA dual control first)", "10–15", SOW_T3, "SC-W01",
            "Post Credit / Post Refund workflows")),
    ("G10", ("USPS address validation and postal reference data", "S/4HANA regional structure (A), SAP Data Quality Management (B) or HERE Maps (C)", "Required (option A) / optional (options B, C)", "3–5 (A) / 5–7 (B) / 1–2 (C)",
             "Option A is an S/4HANA data task; option B (DQM) is an SAP standard integration; its licence is not on the Bill of Materials and it needs agreement (Track 3); option C (HERE Maps) is configuration", "SC-I05",
             "USPS loads into zcrm_* tables; address check reports; CRM UI address validation")),
    ("G11", ("Embedded secure card-payment page for agents", "Payment-gateway hosted page as SvC mashup + gateway → S/4HANA payment interface", "Optional", "8–12", SOW_T3, "SC-F01",
             "– (new; card payments today in SEW / IVR)")),
    ("G12", ("S/4HANA logic for external business alerts (catalogue A01–A08)", "S/4HANA (alert function module per Note 3618340, ISU_C4C_V2_ALERTS_GET pattern) + delivered iFlow", "Required (S/4 side of the alert catalogue)", "5–8",
             SOW_S4, "SC-E03", "Set Priority for IC Alerts; Customer Alert Count report")),
])

# SC ID -> (master item or disposition, note)  - extends v1.1 RECON with G12 and the Configuration Guide v1.4 decisions
SC_TO_DG = OrderedDict([
    ("SC-E01", ("D1", "Move service-order determination rule")),
    ("SC-E02", ("D1", "Move validations and final-account defaults")),
    ("SC-E03", ("G12", "S/4 alert logic for the external alert catalogue A01–A08; SvC side is configuration (Configuration Guide 5.0.0J / 5.0.0JA)")),
    ("SC-E04", ("Contingent", "Sewer / solid-waste services in the move wizard – SAP confirmation; build only if confirmed (becomes G13)")),
    ("SC-E05", ("No development", "Other reading reasons entered in S/4HANA by link")),
    ("SC-E06", ("Removed", "AMI / MDM integration with S/4HANA is outside the SvC scope")),
    ("SC-E07", ("Contingent", "Move mailing / forwarding address – decision in BPD-02; build only if confirmed (becomes G14)")),
    ("SC-F01", ("G11", "Optional – PCI payment page by link first")),
    ("SC-I01", ("D8", "Only if Zoom has no delivered SvC V2 adapter")),
    ("SC-I02", ("Outside SvC", "Zoom IVR integrates with S/4HANA, not with SvC")),
    ("SC-I03", ("No development", "SAP-delivered service-order content; mapping by configuration (Configuration Guide 8.1, 5.0.0AH)")),
    ("SC-I04", ("D4 + D5", "S/4 events to timeline / ZBPM; Cityworks split out as D5")),
    ("SC-I05", ("G10", "Postal reference data in the S/4HANA regional structure (A); address check with DQM (B) or HERE Maps (C)")),
    ("SC-I06", ("Outside SvC", "MiPortal (replaces the SEW portal) integrates with S/4HANA through Integration Suite; requests that need a person reach SvC through G15; exceptions reach SvC via D4 (failed moves as ZMOV, others as ZBPM)")),
    ("SC-R01", ("No development", "SvC standard analytics; SAP Analytics Cloud not on the Bill of Materials")),
    ("SC-W01", ("D9", "Optional – Configuration Guide uses the SvC case approval step for ZADJ / ZCOL / ZCMP (5.0.0D, 5.0.0QA)")),
    ("SC-X01", ("D3 + D7", "Forms are S/4 scope (D3); request from the case optional (D7)")),
    ("SC-X02", ("No development", "URL mashups and deep links are configuration (Configuration Guide 6)")),
    ("SC-X03", ("No development", "Extension fields are configuration (Configuration Guide 6.1)")),
    ("SC-X04", ("No development", "Workflow rules, autoflow and dynamic properties instead of custom logic (5.0.0E)")),
    ("SC-C01", ("Data migration", "Interaction history – 24 months as closed cases with note type ZMIG / Legacy case ID (5.0.0R); data workstream")),
    ("SC-C02", ("Data migration", "Standard initial load; cleansing in the data workstream")),
])

def dg_for(sc):
    """'SC-E03' -> 'G12'; unknown -> the input."""
    return SC_TO_DG.get(sc, (sc, ""))[0]

def dg_refs(text):
    """Rewrite a comma-separated list of SC IDs to master IDs, de-duplicated, keeping order ('SC-E01, SC-E02' -> 'D1')."""
    import re
    out = []
    for tok in re.split(r"\s*[,;/]\s*", text or ""):
        tok = tok.strip()
        if not tok:
            continue
        m = re.match(r"(SC-[A-Z]\d\d)", tok)
        v = dg_for(m.group(1)) if m else tok
        for part in v.split(" + "):
            if part not in out:
                out.append(part)
    return ", ".join(out) if out else "–"

# ---------------------------------------------------------------- Configuration Guide v1.4 decisions per BPD
# BPD -> list of (topic, decision, Configuration Guide section)
BPD_DECISIONS = OrderedDict([
    ("BPD-01", [
        ("Case type", "ZACC account maintenance; deceased and bankruptcy evidence as attachment types ZDTH / ZBNK, not separate case types", "5.0.0H, 4.7"),
        ("Number ranges", "S/4 owns BP, contract account and premise numbers; SvC contract account / premise range unset or aligned with a reserved S/4 interval", "5.0.0R, 5.0.0RA"),
        ("Party roles", "Property manager / landlord (Z01) and authorised party (Z02) as relationship and party role; no automatic e-mails to Z02", "5.0.0O, 5.0.0OA"),
        ("Address", "USPS validation by G10 option A (S/4 regional structure)", "G10"),
        ("Alerts", "A11 invalid e-mail, A12 authorised party on file", "5.0.0JA"),
    ]),
    ("BPD-02", [
        ("Case type", "ZMOV move exception only – standard move wizard for normal moves", "5.0.0H"),
        ("Move defaults", "Order type, final-account payment method and dunning procedure by S/4 rule (D1); mass / portal / hydrant runs remediated (D2)", "D1, D2"),
        ("Owner allocation", "S/4 by link with the premise; landlord request logged as ZMOV / ZACC", "6 (mashups)"),
        ("Alerts", "Move wizard alerts expanded by default; A01 critical need, A07 lead service line", "5.0.0JA"),
        ("Contingent", "Sewer / solid-waste in the move wizard and forwarding address (earlier SC-E04 / SC-E07) only after SAP confirmation / decision", "Solution Design v1.2 §6.0"),
    ]),
    ("BPD-03", [
        ("Interactions vs cases", "Routine inquiry is a timeline entry; a case only for work that needs tracking", "Inventory v2.0 §3"),
        ("Routing", "Rule tables by case type and category to the nine service-unit queues; secondary org units for cross-trained staff", "5.0.0M, 5.0.0MA, 5.0.0SA"),
        ("Statuses", "Schemas ZA / ZF / ZR with Z3 awaiting approval, Z7 awaiting third party, Z8 cancelled", "5.0.0N, 5.0.0NA"),
        ("Priorities", "Immediate / Urgent / Normal / Low – no High; ZINC Immediate; critical need and disconnection pending Urgent", "5.0.0P, 5.0.0PA"),
        ("Default case type by role", "CSR ZBIL, Billing ZADJ, Collections ZCOL, Water Quality ZWQL …", "5.0.0QA"),
        ("Back-office exceptions", "ZBPM created by S/4 events (D4)", "D4"),
        ("Complaints", "ZCMP primary catalog Regulatory + additional Customer & Account; response approval, manual submit", "5.0.0QA"),
        ("CTI", "Zoom adapter D8 only if no delivered adapter", "D8"),
    ]),
    ("BPD-04", [
        ("Case types", "ZBIL inquiry, ZHBL high bill with ZADJ sub-case, ZADJ adjustment with FRM_ADJ form", "5.0.0H, 5.0.1"),
        ("Approval", "ZADJ approval by amount bands in the SvC approval step; auto-submit and lock while awaiting approval; D9 only if a BPA flow is still wanted", "5.0.0D, 5.0.0QA, D9"),
        ("Letters", "S/4 correspondence (D3); request from case optional (D7)", "D3, D7"),
        ("Alerts", "A06 estimated reads", "5.0.0JA"),
    ]),
    ("BPD-05", [
        ("Case types", "ZPAY arrangement, ZCOL collections / disconnection, ZTPJ third-party jurisdiction", "5.0.0H"),
        ("Approval", "ZCOL medical hold approval; locked while awaiting approval", "5.0.0QA"),
        ("Priority", "Disconnection pending → Urgent (FRM_PAY rule)", "5.0.0PA, Intake Forms Design v1.2"),
        ("Alerts", "A01 critical need, A02 disconnection pending, A03 bankruptcy, A04 arrangement, A05 cash only", "5.0.0JA, G12"),
        ("Mailbox", "collections@ restricted to Credit & Collections by channel organization", "4.3, 5.0.0SA"),
        ("PromisePay", "Plan status on the contract account optional (D6)", "D6"),
        ("Card payment", "PCI payment page by link; embedded page optional (G11)", "G11"),
    ]),
    ("BPD-06", [
        ("Case types", "ZMTR meter / AMI, ZFLD field service, ZNSV new service, ZINC main break (parent / child, Immediate)", "5.0.0H"),
        ("Service orders", "SAP-delivered service-order content; no SC-I03 build", "8.1, 5.0.0AH"),
        ("Cityworks", "Work-order number to the case (D5)", "D5"),
        ("Sub-cases", "ZINC copy sub-case keeps the parent link; attachments not copied", "5.0.0QA"),
        ("AMI", "AMI / MDM integration with S/4 outside SvC scope; Sentryx by link", "Solution Design v1.2 §6.0"),
    ]),
    ("BPD-07", [
        ("Case types", "ZWQL water quality (FRM_WQ), ZBKF backflow (FRM_BKF); regulatory schema ZR", "5.0.0H"),
        ("Service levels", "SL-URG for health risk, SL-REG regulatory register", "5.0.0L, 5.0.0LA"),
        ("Mailboxes", "waterquality@ and backflow@ to their teams", "4.3"),
        ("Alerts", "A07 lead service line, A08 backflow overdue, A09 open regulatory complaint", "5.0.0JA"),
    ]),
    ("BPD-08", [
        ("Letters", "S/4 correspondence (D3) with Datamatx; request from case optional (D7)", "D3, D7"),
        ("E-mail", "Mailboxes, templates and channel-organization restrictions", "4.3"),
        ("Surveys", "Post-case surveys with critical-need exclusion", "4.8.2"),
        ("Self-service", "MiPortal and Zoom IVR integrate with S/4, outside SvC", "Solution Design v1.2 §6.0"),
    ]),
])

# ---------------------------------------------------------------- text helpers for builders
import re as _re
_LABEL = {"No development": "configuration", "Outside SvC": "outside SvC", "Contingent": "contingent – SAP confirmation",
          "Removed": "removed – AMI outside SvC scope", "Data migration": "data migration"}
_SC = _re.compile(r"SC-[A-Z]\d\d")

def is_master(x):
    return x in DEVS

def dev_ids(text):
    """Only master build IDs for a list of SC / master IDs ('SC-E01, SC-X03' -> 'D1'); '—' if none."""
    out = []
    for part in dg_refs(text).split(", "):
        if is_master(part) and part not in out:
            out.append(part)
    return ", ".join(out) if out else "—"

def realign(text):
    """Replace every SC-XNN token in free text by its master ID or disposition label; collapse repeats."""
    if not isinstance(text, str) or "SC-" not in text:
        return text
    def sub(m):
        v = dg_for(m.group(0))
        return v if (is_master(v) or " + " in v) else _LABEL.get(v, v)
    t = _SC.sub(sub, text)
    t = _re.sub(r"\b([DG]\d{1,2})(?:\s*[,/]\s*\1\b)+", r"\1", t)  # 'D1, D1' -> 'D1'
    for lab in _LABEL.values():
        e = _re.escape(lab)
        t = _re.sub(rf"({e})(?:\s*[,/;]\s*{e})+", r"\1", t)
    return t

def complexity(effort):
    hi = max(int(n) for n in _re.findall(r"\d+", effort)) if _re.findall(r"\d+", effort) else 0
    return "Low" if hi <= 8 else ("Medium" if hi <= 15 else "High")

TYPE = {"D1": "E", "D2": "E", "D3": "F", "D4": "I", "D5": "I", "D6": "I", "D7": "X", "D8": "I", "D9": "W", "G10": "E/I", "G11": "F", "G12": "E/I"}

def sd_tuples(sc_devs):
    """Master list in the Solution Design DEVS shape (id, type, title, description, platform, complexity, legacy refs).
    Legacy RICEFW refs are the union of the mapped SC items' refs."""
    refs = {}
    for d in sc_devs:
        for m in dg_refs(d[0]).split(", "):
            if is_master(m):
                for r in _re.findall(r"#\d+", d[6] or ""):
                    refs.setdefault(m, [])
                    if r not in refs[m]:
                        refs[m].append(r)
    out = []
    for k, v in DEVS.items():
        title, platform, status, effort, sow, sc, crm = v
        desc = f"{crm}. Status: {status}. Effort {effort} days. Replaces {sc}." if sc not in ("–", "") else f"{crm}. Status: {status}. Effort {effort} days."
        out.append((k, TYPE[k], title, desc, platform, complexity(effort), ", ".join(refs.get(k, [])) or "—"))
    return out

# purpose of each build ("so that ..." in enabler stories)
PURPOSE = {
    "D1": "every move gets the right field order and the final and new accounts get the agreed payment-method and dunning defaults without CRM workflows",
    "D2": "mass, portal and hydrant moves keep running in S/4HANA after the CRM leg is removed",
    "D3": "customer letters are produced by S/4HANA correspondence with the City's 11 forms and printed through Datamatx",
    "D4": "S/4HANA events (instalment-plan deactivation, move changes, bankruptcy, postings, BPEM exceptions) appear on the customer timeline or as ZBPM cases",
    "D5": "the Cityworks work-order number is visible on the case",
    "D6": "agents see the PromisePay plan status on the contract account",
    "D7": "an agent can request a letter from the case in one click",
    "D8": "Zoom calls screen-pop the customer in the agent desktop and are logged as phone-call interactions",
    "D9": "credits and refunds above the threshold are approved in a Build Process Automation flow started from the case",
    "G10": "addresses are validated against USPS postal reference data",
    "G11": "agents can take card payments without card data entering SvC",
    "G12": "the external alert catalogue A01–A08 is evaluated in S/4HANA and shown to agents with the agreed colour and message",
}

def title_lc(t):
    """Lower-case the first letter only when it is not an acronym ('USPS address…' stays)."""
    first = t.split(" ")[0]
    keep = (len(t) > 1 and t[1].isupper()) or first in ("Zoom", "PromisePay", "Cityworks", "USPS", "S/4HANA", "SvC", "SEW", "Sentryx", "Clevest")
    return t if keep else t[0].lower() + t[1:]

# owning BPD per build (enabler stories and FRICE-W 'owned here')
OWNER = {"D1": "BPD-02", "D2": "BPD-02", "D3": "BPD-08", "D4": "BPD-03", "D5": "BPD-06", "D6": "BPD-05", "D7": "BPD-08",
         "D8": "BPD-03", "D9": "BPD-04", "G10": "BPD-01", "G11": "BPD-05", "G12": "BPD-03"}


# ---------------------------------------------------------------- context labels (downstream documents)
# Readable replacement for each earlier SC ID in running text: the master build, or what the item is now.
RELABEL = {
    "SC-E01": "D1", "SC-E02": "D1", "SC-E03": "G12", "SC-E04": "G13 (contingent)", "SC-E05": "reason-code configuration",
    "SC-E06": "AMI indicator – removed, AMI outside SvC", "SC-E07": "G14 (contingent)", "SC-F01": "G11", "SC-I01": "D8",
    "SC-I02": "IVR APIs (outside SvC)", "SC-I03": "standard service-order integration", "SC-I04": "D4", "SC-I05": "G10",
    "SC-I06": "MiPortal self-service APIs (outside SvC)", "SC-R01": "standard analytics", "SC-W01": "D9", "SC-X01": "D3 / D7",
    "SC-X02": "mashups (configuration)", "SC-X03": "extension fields (configuration)", "SC-X04": "custom logic (configuration)",
    "SC-C01": "interaction-history migration", "SC-C02": "initial load (data migration)",
}


def relabel(text):
    """Context-readable replacement of SC IDs (incl. 'SC-E01/E02', 'SC-X01…X04' shorthands); collapses repeats."""
    if not isinstance(text, str) or "SC-" not in text:
        return text
    t = _re.sub(r"SC-[A-Z]\d\d\s*(?:…|\.\.\.)(?:\s*(?:SC-)?[A-Z]?\d\d)?", "D1–D9, G10–G12", text)
    t = _re.sub(r"(D1–D9, G10–G12)(?:\s*,\s*D1–D9, G10–G12)+", r"\1", t)
    t = _re.sub(r"SC-([A-Z]\d\d)((?:\s*[,/]\s*(?:SC-)?[A-Z]\d\d)+)",
                lambda m: " / ".join(dict.fromkeys(RELABEL.get("SC-" + x, "SC-" + x)
                                                   for x in [m.group(1)] + _re.findall(r"[A-Z]\d\d", m.group(2)))), t)
    t = _re.sub(r"SC-[A-Z]\d\d", lambda m: RELABEL.get(m.group(0), m.group(0)), t)
    t = _re.sub(r"\b([DG]\d{1,2})(?:\s*[,/]\s*\1\b)+", r"\1", t)
    t = _re.sub(r"(G1[34]) \(contingent\) / (G1[34]) \(contingent\)", r"\1 / \2 (contingent)", t)
    t = _re.sub(r"\(earlier (G1[34](?: / G1[34])?) \(contingent\)\)", r"(\1, contingent)", t)
    return t


def _relabel_par(p):
    if "SC-" not in p.text:
        return 0
    new = relabel(p.text)
    if new == p.text:
        return 0
    hit = None
    for r in p.runs:  # keep formatting when the ID sits inside one run
        if "SC-" in r.text and relabel(r.text) != r.text:
            hit = r
    if hit is not None and relabel("".join(r.text for r in p.runs)) == "".join(relabel(r.text) for r in p.runs):
        for r in p.runs:
            r.text = relabel(r.text)
    elif p.runs:
        p.runs[0].text = new
        for r in p.runs[1:]:
            r.text = ""
    return 1


def relabel_docx(path):
    import docx as _docx
    doc = _docx.Document(path)
    n = 0
    def walk(container):
        nonlocal n
        for p in container.paragraphs:
            n += _relabel_par(p)
        for t in container.tables:
            for row in t.rows:
                for c in dict.fromkeys(row.cells):
                    walk(c)
    walk(doc)
    for s in doc.sections:
        walk(s.header); walk(s.footer)
    doc.save(path)
    return n


def relabel_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path)
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and "SC-" in c.value and not c.value.startswith("="):
                    v = relabel(c.value)
                    if v != c.value:
                        c.value = v; n += 1
    wb.save(path)
    return n


def relabel_pptx(path):
    from pptx import Presentation
    pr = Presentation(path)
    n = 0
    def frames(shapes):
        for sh in shapes:
            if sh.shape_type == 6:  # group
                yield from frames(sh.shapes)
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                yield sh.text_frame
            if getattr(sh, "has_table", False) and sh.has_table:
                for r in sh.table.rows:
                    for c in r.cells:
                        yield c.text_frame
    for sl in pr.slides:
        for tf in frames(sl.shapes):
            for p in tf.paragraphs:
                n += _relabel_par(p)
        if sl.has_notes_slide:
            for p in sl.notes_slide.notes_text_frame.paragraphs:
                n += _relabel_par(p)
    pr.save(path)
    return n


def relabel_file(path):
    ext = path.lower().rsplit(".", 1)[-1]
    return {"docx": relabel_docx, "xlsx": relabel_xlsx, "pptx": relabel_pptx}[ext](path)


_HOOKED = {"on": False, "busy": False, "files": []}


def legacy():
    """True inside the SC-era planning chain (development specs, TDD index, build / sprint / workshop / cutover plans):
    their effort and sprint data are kept per earlier work item; output text is relabelled on save."""
    import os as _os
    return _os.environ.get("NNWW_SC_LEGACY") == "1"


def hook_saves(legacy_data=False):
    if legacy_data:
        import os as _os
        _os.environ["NNWW_SC_LEGACY"] = "1"
    """Call at the top of a builder: every .docx / .xlsx / .pptx it saves is relabelled (SC IDs → master list) after saving."""
    if _HOOKED["on"]:
        return
    _HOOKED["on"] = True
    targets = []
    try:
        import docx.document as _dd; targets.append((_dd.Document, "save"))
    except ImportError:
        pass
    try:
        import openpyxl.workbook.workbook as _ow; targets.append((_ow.Workbook, "save"))
    except ImportError:
        pass
    try:
        import pptx.presentation as _pp; targets.append((_pp.Presentation, "save"))
    except ImportError:
        pass
    for cls, name in targets:
        orig = getattr(cls, name)
        def patched(self, path, *a, _orig=orig, **k):
            r = _orig(self, path, *a, **k)
            if isinstance(path, str) and not _HOOKED["busy"]:
                _HOOKED["busy"] = True
                try:
                    if relabel_file(path):
                        _HOOKED["files"].append(path)
                finally:
                    _HOOKED["busy"] = False
            return r
        setattr(cls, name, patched)
