# -*- coding: utf-8 -*-
"""Training-tenant screenshots of SCv2 System Settings screens (captured view-only by nnww_capture_screens.py).

Only card-verified captures (status 'ok' in each CDD folder's _capture_log.json) are used. Each is cropped (SAP shell
bar, tab strip and side gutters removed) and saved as JPEG under <CDD>/_cropped/ for embedding in documents.
"""
import os, re, json
import nnww_scv2_sysref as SR

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SHOTS = os.path.join(ROOT, "Solution Design", "Service Cloud", "CDD Drafts", "Screenshots")
CIDS = [f"CDD-0{i}" for i in range(1, 10)]
CAPTION = "configuration screen (SAP training tenant, illustrative data; not the client's values)"
_ok = {}
ALL = [(c, card, it) for c in CIDS for card, its in SR.settings(c).items() for it in its]


def _verified(cid):
    if cid not in _ok:
        lp = os.path.join(SHOTS, cid, "_capture_log.json")
        _ok[cid] = {r[0] for r in (json.load(open(lp)) if os.path.exists(lp) else []) if r[2] == "ok"}
    return _ok[cid]


def shot(cid, it):
    """Cropped JPEG of one setting's screen, or None when no verified capture exists."""
    name = f"{cid}_{it['ID']}_{re.sub(r'[^A-Za-z0-9]+', '_', it['Setting']).strip('_')}"
    png = os.path.join(SHOTS, cid, name + ".png")
    if it["ID"] not in _verified(cid) or not os.path.exists(png):
        return None
    jpg = os.path.join(SHOTS, cid, "_cropped", name + ".jpg")
    if not os.path.exists(jpg) or os.path.getmtime(jpg) < os.path.getmtime(png):
        from PIL import Image
        os.makedirs(os.path.dirname(jpg), exist_ok=True)
        im = Image.open(png)
        im.crop((44, 108, im.width - 28, im.height)).convert("RGB").save(jpg, "JPEG", quality=82, optimize=True)
    return jpg


def for_path(where, prefer=None):
    """Match a configuration path ('Settings › Service › Case Types') to a captured screen -> (jpg, cid, setting) or None."""
    segs = [re.sub(r"\(.*?\)", "", x).strip().lower() for x in re.split(r"›|>|→", where) if x.strip()]
    if not segs:
        return None
    best = None
    for c, card, it in ALL:
        if it["Setting"].lower() == segs[-1]:
            score = (card.lower() in segs) * 2 + (c == prefer)
            if best is None or score > best[0]:
                best = (score, c, it)
    if best:
        f = shot(best[1], best[2])
        return (f, best[1], best[2]) if f else None
    return None
