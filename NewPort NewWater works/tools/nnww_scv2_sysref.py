# -*- coding: utf-8 -*-
"""NNWW – SAP Service Cloud V2 System Settings reference for the CDDs.

Reads the latest 'Service Cloud V2 System Settings - Configuration Workbook vX.Y.xlsx' (and notes the latest
'Configuration Reference vX.Y.docx', whose chapters the workbook sheets mirror) from the project folder and
returns, per NNWW CDD, the settings and guide sections that belong to it – adapted to NNWW: the workbook's
illustrative case types, statuses, schemas, roles and service levels are replaced by the NNWW codes of the CDDs.
"""
import os, re, glob, collections
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)


def _latest(pattern):
    # inputs normally sit in the project root; SCV2_SYSREF_DIR points elsewhere when they are kept outside the repo
    fs = glob.glob(os.path.join(os.environ.get("SCV2_SYSREF_DIR", ROOT), pattern))
    ver = lambda f: tuple(int(x) for x in re.search(r"v(\d+)\.(\d+)", os.path.basename(f)).groups())
    return max(fs, key=ver) if fs else None


WB_PATH = _latest("Service Cloud V2 System Settings - Configuration Workbook v*.xlsx")
REF_PATH = _latest("Service Cloud V2 System Settings - Configuration Reference v*.docx")
WB_VER = re.search(r"v\d+\.\d+", os.path.basename(WB_PATH)).group(0) if WB_PATH else ""
REF_VER = re.search(r"v\d+\.\d+", os.path.basename(REF_PATH)).group(0) if REF_PATH else ""

# ---------------------------------------------------------------- adapt to NNWW
PHRASES = [  # longest first; the workbook's examples -> the NNWW design in the CDDs
    ("Z4 Waiting for Back Office/Field", "Z4 Pending Field / Z5 Pending Back Office"),
    ("Z3 Waiting for Customer", "Z3 Pending Customer"), ("Z2 In Progress", "Z2 In Process"), ("Z1 New", "Z1 Open"),
    ("Z5 Escalated", "escalation (priority raised by Autoflow AF03)"), ("Z6 Resolved", "Z7 Resolved"),
    ("Life Support flag, Medical Baseline, Outage ID", "critical-need flag (medical certificate), main-break / interruption ID"),
    ("Medical Baseline", "critical-need (medical certificate)"), ("California Contact Center", "NNWW Customer Service (Newport News)"),
    ("ZHBC High Bill Complaint", "ZHBL High Bill / Leak"), ("ZOUT Outage/Service Issue", "ZFSR Field Service Request (incl. main break / interruption)"),
    ("ZREG Regulatory Complaint", "ZCMP Complaint / Claim / Compliment (regulatory category)"),
    ("ZPRV Privacy Request", "ZCMP Complaint / Claim / Compliment (privacy category)"),
    ("ZUTIL_AGENT", "NW_CSR"), ("ZUTIL_SUPERVISOR", "NW_CSR_SUP"), ("ZUTIL_BACKOFFICE", "NW_BACKOFF"), ("ZUTIL_ADMIN", "NW_ADMIN"),
    ("ZUTIL_CAT", "the NNWW service catalogue"), ("SL_OUT_24x7", "SL_P1"), ("SL_REG_10D", "SL_CMP"),
]
TOKENS = {"ZHBC": "ZHBL", "ZOUT": "ZFSR", "ZREG": "ZCMP", "ZPRV": "ZCMP",  # case types
          "ZI": "ZSTD", "ZC": "ZAPR", "ZM": "ZSTD", "ZO": "ZSTD",  # status schemas
          "Z6": "Z7", "Z5": "Z6"}  # statuses: workbook Z5 escalated has no NNWW status; Z6 resolved = NNWW Z7


def adapt(t):
    if t is None:
        return ""
    t = str(t).strip()
    for a, b in PHRASES:
        t = t.replace(a, b)
    t = re.sub(r"(?i)life support\s*(?:/|,)\s*medical baseline", "critical-need (medical certificate)", t)
    t = re.sub(r"(?i)medical baseline", "critical-need (medical certificate)", t)
    t = re.sub(r"(?i)\blife support\b", "critical-need (medical certificate)", t)
    t = re.sub(r"\b(ZHBC|ZOUT|ZREG|ZPRV|ZI|ZC|ZM|ZO|Z6|Z5)\b", lambda m: TOKENS[m.group(1)], t)
    t = re.sub(r"(Z[1-9](?:, Z[1-9])+), Closed", r"\1, Z8 Closed", t)
    # target release per the SOW: S/4HANA 2025 (the workbook states the SAP minimum IS-UT levels)
    t = re.sub(r"(IS-UT 808 (?:SP0|FPS1)(?:\s*(?:\+|and|with) (?:SAP )?Note \d{7})?)(?! \(minimum)", r"\1 (minimum; met by the S/4HANA 2025 target – re-validate notes)", t)
    return t


# ---------------------------------------------------------------- mapping to the NNWW CDDs
CARD_CDD = {
    "Company": "CDD-01", "Users and Control": "CDD-01", "System Preferences": "CDD-01", "Change Project": "CDD-01", "Tenant Configuration": "CDD-01",
    "Data Administration": "CDD-01", "Data Import and Export": "CDD-01", "Data Protection & Privacy": "CDD-01", "Usage and Statistics": "CDD-01",
    "Logs and Changes": "CDD-01", "Mobile Administration": "CDD-01",
    "Customers": "CDD-02", "Contacts": "CDD-02", "Territories": "CDD-02", "Business Partners": "CDD-02", "Party Processing": "CDD-02", "Duplicate Check": "CDD-02",
    "CTI": "CDD-03", "Communication & Information Exchange": "CDD-03", "Global Search": "CDD-03", "Output Management": "CDD-03", "Business Alerts": "CDD-03",
    "Library": "CDD-03", "Emails": "CDD-03", "Agent Desktop": "CDD-03", "Timeline": "CDD-03", "Knowledge Base": "CDD-03",
    "Tasks": "CDD-03", "Appointments": "CDD-03", "Calendar": "CDD-03", "Phone Calls": "CDD-03", "Chat": "CDD-03", "In-Person Interaction": "CDD-03",
    "Visits": "CDD-03", "Call Lists Planning": "CDD-03",
    "Cases": "CDD-04", "Surveys": "CDD-04", "Service Catalogs": "CDD-04", "Business Document": "CDD-04", "Forms": "CDD-04",
    "Business Flow": "CDD-05", "Extensibility": "CDD-05",
    "Products": "CDD-07", "Product List": "CDD-07", "Registered Products": "CDD-07", "Installed Bases": "CDD-07", "Functional Locations": "CDD-07",
    "Product Installation Points": "CDD-07", "Pricing": "CDD-07", "Service Order": "CDD-07", "Service Quotes": "CDD-07", "Customer Returns": "CDD-07",
    "Spatial Service": "CDD-07",
    "Integration": "CDD-08",
    "Analytics": "CDD-09", "AI Configuration": "CDD-09", "Customer Insights": "CDD-09",
}
DOMAIN_CDD = {"H": "CDD-06"}  # Utilities Industry card -> Utilities Add-On
SHEET_CDD = {  # guide / detail sheets in workbook order
    "Utilities Config Guide": "CDD-06", "Utilities Card Detail": "CDD-06", "Premise Config Guide": "CDD-06", "Contract Account Guide": "CDD-06",
    "Contract Guide": "CDD-06", "Financials Guide": "CDD-06", "Collections Config Guide": "CDD-06", "Payment Arrangement Guide": "CDD-06",
    "Security Deposit Guide": "CDD-06", "Move Config Guide": "CDD-06", "Move Processes Detail": "CDD-06", "Move Extended Reference": "CDD-06",
    "Activation Checklist": "CDD-06",
    "Case Config Guide": "CDD-04", "Case Management Detail": "CDD-04", "Case Type Blueprint": "CDD-04", "Case Extended Reference": "CDD-04",
    "Integration Config Guide": "CDD-08", "Utilities Services": "CDD-08",
    "AI Config Guide": "CDD-09",
}
TRACK = {"Client Decision / Value", "Status", "Owner Name", "Comments", "Done?", "In Scope?", "#", "Typical Owner", "Utility Relevance"}

_wb = None


def _book():
    global _wb
    if _wb is None:
        _wb = openpyxl.load_workbook(WB_PATH, read_only=True, data_only=True)
    return _wb


def settings(cid):
    """All Settings rows for one CDD, grouped by card: {card: [setting dict]} (Sales domain and N/A relevance left out)."""
    rows = list(_book()["All Settings"].iter_rows(values_only=True))
    hd = [str(h) for h in rows[0]]
    out = collections.OrderedDict()
    for r in rows[1:]:
        d = dict(zip(hd, r))
        if not d.get("ID") or str(d.get("Domain", "")).startswith("G") or d.get("Utility Relevance") == "N/A":
            continue
        tgt = CARD_CDD.get(d.get("Card")) or DOMAIN_CDD.get(str(d.get("Domain", ""))[:1])
        if tgt == cid:
            out.setdefault(d["Card"], []).append({k: adapt(v) for k, v in d.items()})
    return out


def steps(text):
    """'1) a. 2) b.' -> ['a.', 'b.']"""
    parts = [p.strip(" ;") for p in re.split(r"(?:^|\s)\d{1,2}\)\s", " " + text) if p.strip(" ;")]
    return parts or [text]


def sheets(cid):
    """Guide / detail sheets for one CDD: [(sheet, [(group title, header pair, rows)])], rows = (label, text)."""
    out = []
    for name, tgt in SHEET_CDD.items():
        if tgt != cid or name not in _book().sheetnames:
            continue
        rows = [r for r in _book()[name].iter_rows(values_only=True) if any(c not in (None, "") for c in r)]
        groups = collections.OrderedDict()
        if name.endswith("Extended Reference"):  # several small tables, each under a one-cell title row
            title, hd = None, None
            for r in rows:
                vals = [c for c in r if c not in (None, "")]
                if len(vals) == 1 and r[0]:
                    title, hd = adapt(r[0]), None
                elif hd is None:
                    hd = [str(c) if c else "" for c in r]
                else:
                    cells = [(h, adapt(v)) for h, v in zip(hd, r) if h and v not in (None, "") and h not in TRACK]
                    if cells:
                        groups.setdefault(title, []).append((cells[0][1], " | ".join(f"{h}: {v}" for h, v in cells[1:]) or "-"))
            out.append((name, [(g, (hdr_of(name), "Detail"), v) for g, v in groups.items()]))
            continue
        hd = [str(c) if c else "" for c in rows[0]]
        guide = "Element" in hd and "Detail" in hd
        gi = 1  # grouping column: Section / Utilities Setting / Integration Package / Area / Type
        for r in rows[1:]:
            d = dict(zip(hd, r))
            if guide:
                el = adapt(d.get("Element"))
                seq = d.get("Seq")
                det = adapt(d.get("Detail"))
                rec = adapt(d.get("What It Does / Recommended Value") or d.get("What It Does / Utility Recommendation"))
                label = el + (f" {seq}" if seq not in (None, "", "-") and str(seq).isdigit() else "")
                text = det + (f" — Recommended: {rec}" if rec and rec != "-" else "")
                if not det and seq and not str(seq).isdigit():
                    text = adapt(seq) + (f" — Recommended: {rec}" if rec and rec != "-" else "")
                groups.setdefault(adapt(r[gi]), []).append((label, text))
            elif name == "Case Type Blueprint":
                cells = [(h, adapt(v)) for h, v in zip(hd, r) if h and v not in (None, "") and h not in TRACK]
                groups.setdefault("Case types (NNWW codes)", []).append((cells[0][1], " | ".join(f"{h}: {v}" for h, v in cells[1:])))
            else:
                cells = [(h, adapt(v)) for h, v in zip(hd, r) if h and v not in (None, "") and h not in TRACK]
                if len(cells) < 2:
                    continue
                key = cells[0][1]
                rest = cells[1:]
                groups.setdefault(key, []).append((rest[0][1], " | ".join(f"{h}: {v}" for h, v in rest[1:]) or "-"))
        out.append((name, [(g, ("Element", "Configuration detail / recommendation") if guide else (hd[2] if len(hd) > 2 else "Item", "Detail"), v)
                           for g, v in groups.items()]))
    return out


def hdr_of(name):
    return "Field / item"


if __name__ == "__main__":
    print(WB_PATH, REF_PATH)
    for c in ["CDD-0" + str(i) for i in range(1, 10)]:
        s = settings(c)
        sh = sheets(c)
        print(c, sum(len(v) for v in s.values()), "settings in", len(s), "cards;", [(n, len(g), sum(len(x[2]) for x in g)) for n, g in sh])
