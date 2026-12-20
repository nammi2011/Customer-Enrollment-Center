# -*- coding: utf-8 -*-
"""NNWW - reference-adapted enrichment content for the BPD / CDD drafts.

The JSON files in tools\\enrich\\ (one per BPD / CDD id) hold detailed process steps, business rules,
exceptions, controls, reports and configuration blocks, adapted for NNWW water from reference
documents of other utility projects. No other client's names, programs or objects may appear in them;
`scan()` enforces that before any generator prints the content.
"""
import os, re, json

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.join(HERE, "enrich")

BANNED = [r"\bSCE\b", r"Edison", r"Entergy", r"\bSMUD\b", r"Sacramento", r"\bHCL\b", r"\bCARE\b", r"\bFERA\b", r"iEnergy", r"\bOASIS\b",
          r"uPrefer", r"\bCSRP\b", r"Medical Baseline", r"Idaho", r"\bCMS Energy\b", r"Consumers Energy", r"Southern California", r"Rosemead",
          r"\bPSPS\b", r"Chesapeake", r"Delmarva", r"\bLouisiana\b", r"\bArkansas\b", r"\bMississippi\b", r"New Orleans"]
CASE = [r"\bSCE\b", r"\bSMUD\b", r"\bHCL\b", r"\bCARE\b", r"\bFERA\b", r"\bOASIS\b", r"\bCSRP\b", r"\bPSPS\b"]
_RX = re.compile("|".join(b for b in BANNED if b not in CASE), re.I)
_RXC = re.compile("|".join(CASE))
_Z = re.compile(r"\bZ[A-Z0-9_]{3,}\b")
ALLOWED_Z = {"Z_ADMIN", "Z_INTEGRATION_ADMIN",
             # NNWW proposed customer-namespace codes (checked: not taken from any reference document)
             "ZAMF", "ZFEE", "ZFSR", "ZMTR", "ZNSV", "ZSRV", "ZTRB", "ZW01", "ZW02", "ZW03", "ZW04", "ZWQV", "ZWSTAT01",
             "ZAPR", "ZBFL", "ZBIL", "ZCMP", "ZFCR", "ZHBL", "ZJUR", "ZMOV", "ZPAY", "ZSTD", "ZSYS", "ZWQC",
             "ZWMT", "ZWNEW_IRR", "ZWNEW_MULTI", "ZWNEW_SINGLE"}

_cache = {}


import nnww_scv2_alignment as _AL
ALLOWED_Z = set(ALLOWED_Z) | set(_AL.CASE_TYPES) | {  # this project's own integration objects (nnww_scv2_integration.py)
    "ZCS_S4_EVENTS_TO_SVC", "ZCS_CITYWORKS_TO_CASE", "ZCS_CASE_LETTER_REQUEST", "ZCS_ZOOM_TRANSCRIPT", "ZCS_EVENT_ACTION",
    # BPD-10: NNWW's own legacy objects named in its New Services SOP, and this project's proposed intake form
    "ZFPE1M", "Z_NEW_SERVICE", "ZNN_FRM_NSV"}


def _walk(o):
    if isinstance(o, str):
        yield o
    elif isinstance(o, dict):
        for k, v in o.items():
            if k != "sources_used":
                yield from _walk(v)
    elif isinstance(o, list):
        for v in o:
            yield from _walk(v)


def scan(data, cid=""):
    """Return list of (id, offending text) for banned names / foreign Z-objects."""
    hits = []
    for s in _walk(data):
        m = _RX.search(s) or _RXC.search(s)
        if m:
            hits.append((cid, m.group(0), s[:120]))
        for z in _Z.findall(s):
            if z not in ALLOWED_Z and set(z) != {"Z"} and not z.startswith(("ZNNW", "Z_NNW", "ZNW")):
                hits.append((cid, z, s[:120]))
    return hits


def get(cid):
    """Enrichment dict for a BPD / CDD id, or {} when none exists."""
    if cid in _cache:
        return _cache[cid]
    path = os.path.join(DIR, f"{cid}.json")
    data = {}
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        bad = scan(data, cid)
        if bad:
            raise SystemExit(f"Enrichment {cid} contains non-NNWW content: {bad[:5]}")
    _cache[cid] = data
    return data


def steps(cid, pid):
    for p in get(cid).get("process_steps", []):
        if str(p.get("process")) == str(pid):
            return p.get("steps", [])
    return []


def flow_rows(cid, pid):
    """Rows for the template's flow table: Step | Description | Transaction | Role."""
    rows = []
    for s in steps(cid, pid):
        desc = s.get("step", "")
        extra = "; ".join(x for x in (s.get("system", ""), s.get("notes", "")) if x)
        if extra:
            desc += f"\n[{extra}]"
        rows.append((str(s.get("no", "")), desc, s.get("object", "") or "N/A", s.get("role", "")))
    return rows


def _norm(t):
    t = re.sub(r"[^a-z0-9 ]", " ", t.lower())
    stop = {"and", "the", "of", "for", "to", "a", "in", "on", "define", "maintain", "configure", "set", "up", "create", "nnww"}
    return {w for w in t.split() if w not in stop and len(w) > 1}


def match_block(cid, title, used):
    """Best enrichment block matching an existing activity title (token Jaccard >= 0.5)."""
    tt = _norm(title)
    best, score = None, 0.0
    for i, b in enumerate(get(cid).get("blocks", [])):
        if i in used:
            continue
        bt = _norm(b.get("title", ""))
        if not tt or not bt:
            continue
        j = len(tt & bt) / len(tt | bt)
        if j > score:
            best, score = i, j
    if best is not None and score >= 0.5:
        used.add(best)
        return get(cid)["blocks"][best]
    return None


def value_rows(block):
    rows = []
    for v in block.get("values", []):
        v = list(v) + ["", "", ""]
        rows.append((str(v[0]), str(v[1]) + (f" – {v[2]}" if v[2] else "")))
    return rows
