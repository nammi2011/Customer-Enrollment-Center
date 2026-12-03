# -*- coding: utf-8 -*-
"""NNWW AMI and SCv2 – "what each BPD workshop confirms" content for the kickoff decks (Slides artifacts and PPTX).

Selects proposed rules, exceptions, open questions, [confirm] configuration values and IS-U configuration topics
from the reference-adapted BPD / CDD enrichment files (tools/enrich) so both decks show the same content.
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import re
import nnww_enrich as EN
BPD_CDD = {"AMI-BPD-01": ["CDD-A01", "CDD-A02"], "AMI-BPD-02": ["CDD-A03"], "AMI-BPD-03": ["CDD-A04"], "AMI-BPD-04": ["CDD-A05"], "AMI-BPD-05": ["CDD-A06", "CDD-A07"]}
# SCv2: CDD, include pattern, exclude pattern (matched on "block title: key"); number ranges are left to the CDD review
_NR = r"number range"
BPD_CDD.update({
    "BPD-01": [("CDD-02", None, _NR), ("CDD-01", None, _NR)],
    "BPD-02": [("CDD-06", r"move|owner|field-order|settings|validation|adaptation", _NR + r"|fee|deposit|sewer|dunning|payment")],
    "BPD-03": [("CDD-03", None, _NR)],
    "BPD-04": [("CDD-04", None, _NR)],
    "BPD-05": [("CDD-06", r"deposit|fee|dunning|payment|sewer|solid", _NR)],
    "BPD-06": [("CDD-07", None, _NR)],
    "BPD-07": [("CDD-05", None, _NR)],
    "BPD-08": [("CDD-09", None, _NR)],
})


def clip(t, n):
    t = re.sub(r"\s*\[confirm\]", "", t).strip()
    if len(t) <= n:
        return t
    for sep in (". ", "; ", " – "):
        k = t.rfind(sep, 0, n)
        if k > n // 2:
            t = t[:k].rstrip(".;,")
            break
    else:
        t = t[:t.rfind(" ", 0, n)] + " …"
    if t.count("(") > t.count(")"):
        t = t[:t.rfind("(")].rstrip() + (" …" if not t.endswith("…") else "")
    return t


def label(title, key, kn=34):
    title = re.sub(r"^(Define|Maintain|Allocate|Generate)\s+", "", title)
    title = title[0].upper() + title[1:]
    return f"{clip(title, 52)}: {clip(key, kn)}"


def pick(items, k, n):
    short = [i for i in items if len(re.sub(r"\s*\[confirm\]", "", i)) <= n]
    return [clip(i, n) for i in (short + [i for i in items if i not in short])[:k]]


def rules_exc(bid):
    e = EN.get(bid)
    rules = pick(e.get("business_rules", []), 4, 120)
    exc = [f"{x['exception']} → {clip(x.get('handling', ''), 70)}" for x in e.get("exceptions", [])[:3]]
    return rules, exc


def confirm_values(bid):
    """All [confirm] configuration values in the CDDs mapped to a BPD: (label, proposed value, CDD, key)."""
    vals = []
    for ent in BPD_CDD[bid]:
        cid, inc, exc = (ent, None, None) if isinstance(ent, str) else ent
        for blk in EN.get(cid).get("blocks", []):
            for v in blk.get("values", []):
                v = [str(x) for x in v] + ["", ""]
                hay = f"{blk['title']}: {v[0]}"
                if (inc and not re.search(inc, hay, re.I)) or (exc and re.search(exc, hay, re.I)):
                    continue
                if "[confirm]" in " ".join(v[:3]):
                    n2 = clip(v[2], 60)
                    prop = clip(v[1] if "[confirm]" in v[1] or not n2 else f"{v[1]} – {n2}", 60)
                    if prop.strip() in ("$", "", "TBD"):
                        prop = "Amount to confirm" if "$" in prop else "Yes"
                    lab = label(blk["title"], v[0])
                    if any(x[0] == lab for x in vals):
                        lab = label(blk["title"], v[0], 60)
                        vals = [(label(blk["title"], x[3], 60), x[1], x[2], x[3]) if x[0] == label(blk["title"], x[3]) else x for x in vals]
                    vals.append((lab, prop, cid, v[0]))
    return vals


def decisions(bid):
    e = EN.get(bid)
    vals = confirm_values(bid)
    qs = e.get("open_questions", [])[:3 if vals else 6]
    return [(clip(q, 130), "Answer in workshop", bid) for q in qs] + [x[:3] for x in vals[:8 - len(qs)]]


def topics():
    out = []
    for cid in ("CDD-A01", "CDD-A02", "CDD-A03"):
        for blk in EN.get(cid).get("blocks", []):
            keys = [clip(str(v[0]), 24) for v in blk.get("values", [])[:3]]
            if keys:
                out.append((cid, clip(re.sub(r"^(Define|Maintain|Allocate|Generate)\s+(\w)", lambda m: m.group(2).upper(), blk["title"]), 55), ", ".join(keys)))
    return out


def cdd_overview(cids, titles):
    """One row per CDD: blocks in the reference-adapted rewrite and the main topics."""
    out = []
    for cid in cids:
        bl = EN.get(cid).get("blocks", [])
        n = sum("[confirm]" in " ".join(map(str, v)) for b in bl for v in b.get("values", []))
        names = [re.sub(r"^(Define|Specify|Maintain|Create)\s+(\w)", lambda m: m.group(2).upper(), bb["title"]) for bb in bl]
        short = [t for t in names if len(t) <= 38][:6]
        out.append((cid, titles.get(cid, ""), f"{len(bl)} / {n}", ", ".join(short) + (" …" if len(bl) > len(short) else "")))
    return out


def decision_counts(bid):
    """(open questions, [confirm] values, CDDs) for a BPD."""
    cids = sorted({(ent if isinstance(ent, str) else ent[0]) for ent in BPD_CDD[bid]})
    return len(EN.get(bid).get("open_questions", [])), len(confirm_values(bid)), ", ".join(cids)


def cdd_confirm_count(cid):
    return sum("[confirm]" in " ".join(map(str, v)) for b in EN.get(cid).get("blocks", []) for v in b.get("values", []))


AMI_WAVE = {"PI 1": ["AMI-BPD-01", "AMI-BPD-02"], "PI 2": ["AMI-BPD-03", "AMI-BPD-04", "AMI-BPD-05"]}
AMI_VEH = {"CDD-A06": "Integration Suite package; S/4 transport"}
AMI_DECIDE_NOTE = ("Stories that depend on these decisions are not ready (Definition of Ready) until the decision is logged; "
                   "the full list is in the AMI BPD and CDD v0.1.")


def ami_test_rows(cons):
    """PI 3: design decisions carried into test, one row per AMI BPD."""
    out = []
    for b in cons:
        q, v, cids = decision_counts(b[0])
        out.append((b[0], b[1], q, v, cids, "[ ]"))
    return out


def ami_config_rows(config):
    """Deploy: production configuration check, one row per AMI CDD."""
    return [(c[0], c[1], cdd_confirm_count(c[0]), AMI_VEH.get(c[0], "S/4 transport"), "[ ]") for c in config]


def pi_decisions(bid, minimum=5):
    """decisions() topped up with proposed business rules when a BPD has few open items (PI decks)."""
    rows = decisions(bid)
    if len(rows) < minimum:
        rules = pick(EN.get(bid).get("business_rules", []), 8 - len(rows), 110)
        rows += [(f"Rule: {r}", "Confirm or change", bid) for r in rules]
    return rows


SCV2_WAVE = {1: ["BPD-01", "BPD-02", "BPD-03", "BPD-04", "BPD-05"], 2: ["BPD-06", "BPD-07", "BPD-08"]}
SCV2_CDD_VEH = {"CDD-01": "SCv2 change project", "CDD-02": "SCv2 change project; S/4 transport", "CDD-03": "SCv2 change project", "CDD-04": "SCv2 change project",
                "CDD-05": "SCv2 change project", "CDD-06": "SCv2 change project; S/4 transport; Integration Suite", "CDD-07": "S/4 transport; SCv2 change project",
                "CDD-08": "Integration Suite package; S/4 transport", "CDD-09": "SCv2 change project; SAC content"}
SCV2_CDD_AREA = {"CDD-01": "Tenant, organisation, security", "CDD-02": "Customer model and master data", "CDD-03": "Agent desktop and channels", "CDD-04": "Case management",
                 "CDD-05": "Extensibility", "CDD-06": "Utilities add-on and moves", "CDD-07": "Service orders and products", "CDD-08": "Integration", "CDD-09": "AI and analytics"}


def scv2_config_rows():
    """Deploy: production configuration check, one row per SCv2 CDD."""
    return [[c, SCV2_CDD_AREA[c], cdd_confirm_count(c), SCV2_CDD_VEH[c], "[ ]"] for c in SCV2_CDD_AREA]


def scv2_test_rows(cons):
    """PI 3: design decisions carried into test, one row per SCv2 BPD (cons: {bid: (bid, title, ...)})."""
    out = []
    for b in cons:
        q, v, cids = decision_counts(b)
        out.append([b, cons[b][1], q, v, cids, "[ ]"])
    return out
