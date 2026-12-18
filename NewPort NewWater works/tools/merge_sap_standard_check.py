# -*- coding: utf-8 -*-
"""Merge the SAP-standard check (workflow result JSON) into tools/client_process_validation.json.
Each entry gets sap_check {verdict, references, changes}; field changes and BPD-correction changes are applied;
cross-cutting notes go to the area observations. Usage: python tools/merge_sap_standard_check.py <workflow output.json>"""
import json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
P = os.path.join(HERE, "client_process_validation.json")
V = json.load(open(P, encoding="utf-8"))
raw = json.load(open(sys.argv[1], encoding="utf-8"))
res = raw.get("result", raw) if isinstance(raw, dict) else raw
log, miss = [], []


def apply(e, ch):
    f, old, new = ch["field"], ch.get("old", ""), ch.get("new", "")
    if f not in e:
        miss.append(f"{e['title'][:40]}: field {f} not in entry"); return
    v = e[f]
    if isinstance(v, list):
        if v and isinstance(v[0], dict):                      # alternatives_rejected, client_procedure_changes
            keys = list(v[0].keys())
            if old:
                for i, x in enumerate(v):
                    if old in json.dumps(x, ensure_ascii=False) or old in " ".join(map(str, x.values())):
                        if new:
                            v[i] = dict(zip(keys, [new] + [""] * (len(keys) - 1))) if not new.startswith("{") else json.loads(new)
                            if len(keys) == 2 and " – " in new and not new.startswith("{"):
                                a, b = new.split(" – ", 1); v[i] = {keys[0]: a, keys[1]: b}
                        else:
                            v.pop(i)
                        return
                miss.append(f"{e['title'][:40]}: {f} item '{old[:50]}' not found"); return
            if " – " in new and len(keys) == 2:
                a, b = new.split(" – ", 1); v.append({keys[0]: a, keys[1]: b})
            else:
                v.append({keys[0]: new, **{k: "" for k in keys[1:]}})
            return
        if old:
            for i, x in enumerate(v):
                if old == x or old in x:
                    if new:
                        v[i] = new if old == x else x.replace(old, new)
                    else:
                        v.pop(i)
                    return
            if new:
                v.append(new); log.append(f"{e['title'][:40]}: {f} old not found, new item appended")
            else:
                miss.append(f"{e['title'][:40]}: {f} item '{old[:50]}' not found")
        elif new:
            v.append(new)
    else:
        v = v or ""
        if old and old in v:
            e[f] = v.replace(old, new)
        elif not old:
            e[f] = (v + " " + new).strip() if f in ("rationale", "core_change_avoided", "solution_where") else new
        else:
            e[f] = new; log.append(f"{e['title'][:40]}: {f} replaced whole (old text not found)")


n_e = n_c = n_b = 0
for r in res:
    if not r or r.get("error"):
        miss.append(f"area {r and r.get('area')}: {r and r.get('error')}"); continue
    area = next(a for a in V["areas"] if a["area"] == r["area"])
    byt = {e["title"]: e for e in area["entries"]}
    for x in r["entries"]:
        e = byt.get(x["title"]) or next((v for t, v in byt.items() if t[:40] == x["title"][:40]), None)
        if e is None:
            miss.append(f"{r['area']}: entry '{x['title'][:50]}' not found"); continue
        n_e += 1
        e["sap_check"] = dict(verdict=x["verdict"], references=x["sap_references"],
                              changes=[f"{c['field']}: {c['why']}" for c in x["changes"]])
        for c in x["changes"]:
            if c["field"] == "bpd_corrections":
                continue
            apply(e, c); n_c += 1
        for b in x["bpd_correction_changes"]:
            hit = [c for c in e["bpd_corrections"] if c["unit_id"] == b["unit_id"] and c["bpd_file"][:6] == b["bpd_file"][:6]
                   and c["proposed_text"][:30] == b["old_proposed_text_start"][:30]]
            hit = hit or [c for c in e["bpd_corrections"] if c["unit_id"] == b["unit_id"] and c["bpd_file"][:6] == b["bpd_file"][:6]]
            if len(hit) != 1:
                miss.append(f"{e['title'][:40]}: BPD correction {b['bpd_file'][:6]} {b['unit_id']} matched {len(hit)}"); continue
            hit[0]["proposed_text"] = b["new_proposed_text"]
            hit[0]["reason"] = (hit[0].get("reason", "") + " SAP check: " + b["why"]).strip(); n_b += 1
    area.setdefault("area_observations", [])
    area["area_observations"] += [f"SAP standard check: {n}" for n in r.get("notes", [])]

json.dump(V, open(P, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
print(f"entries checked {n_e}, field changes {n_c}, BPD correction changes {n_b}")
for x in log:
    print("  note", x)
for x in miss:
    print("  MISS", x)
