# -*- coding: utf-8 -*-
"""Capture SAP Service Cloud V2 System Settings screens for the CDDs (view only, nothing is saved in the tenant).

Connects to the Chrome window started with --remote-debugging-port=9333 in which the user signed in.
  python nnww_capture_screens.py status            -> is the session signed in?
  python nnww_capture_screens.py capture CDD-04    -> one PNG per setting of that CDD
  python nnww_capture_screens.py capture CDD-04 S161 S162   -> only these setting IDs
Files: Solution Design/Service Cloud/CDD Drafts/Screenshots/<CDD>/<CDD>_<ID>_<Setting>.png
"""
import os, re, sys, json, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from playwright.sync_api import sync_playwright
import nnww_scv2_sysref as SR

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUTROOT = os.path.join(ROOT, "Solution Design", "Service Cloud", "CDD Drafts", "Screenshots")
CDP = "http://127.0.0.1:9333"


def page_of(br):
    pages = [p for c in br.contexts for p in c.pages if "crm.cloud.sap" in p.url]
    if not pages:
        raise SystemExit("No tenant tab found in the Chrome window.")
    return pages[0]


def open_all_settings(pg):
    pg.goto(pg.url.split("#")[0].split("/auth")[0].rstrip("/") + "/", wait_until="domcontentloaded")
    pg.wait_for_timeout(4000)
    if not pg.locator("sap-crm-label:text-is('System Settings')").first.is_visible():
        pg.locator("crm-md-employee-avatar").first.click(timeout=15000)  # user menu
        pg.wait_for_timeout(1500)
    pg.locator("sap-crm-label:text-is('System Settings')").first.click(timeout=15000)
    pg.wait_for_timeout(3000)
    pg.locator(":text-is('All Settings')").first.click(timeout=15000)
    pg.wait_for_timeout(4000)


def _title_card(pg):
    m = re.search(r"\(([^)]*)\) - System Settings", pg.title())
    return m.group(1) if m else ""


def capture(pg, cid, ids):
    out = os.path.join(OUTROOT, cid)
    os.makedirs(out, exist_ok=True)
    items = [it for card, its in SR.settings(cid).items() for it in its if not ids or it["ID"] in ids]
    lp = os.path.join(out, "_capture_log.json")
    log = {r[0]: r for r in (json.load(open(lp)) if os.path.exists(lp) else [])}  # keep earlier results; re-runs overwrite
    for it in items:
        setting, card = it["Setting"], it["Card"]
        fn = f"{cid}_{it['ID']}_{re.sub(r'[^A-Za-z0-9]+', '_', setting).strip('_')}.png"
        try:
            open_all_settings(pg)
            box = pg.locator("input[placeholder='Search']:visible").first
            box.click(timeout=15000)
            box.fill(setting)
            pg.wait_for_timeout(4000)
            hits = pg.locator(f"sap-crm-label:text-is('{setting}'):visible")
            n, done = hits.count(), False
            for k in range(n):  # try each match until the opened screen belongs to the right card
                hits.nth(k).click(timeout=15000)
                pg.wait_for_timeout(5000)
                if _title_card(pg) == card:
                    done = True
                    break
                open_all_settings(pg)
                box = pg.locator("input[placeholder='Search']:visible").first
                box.click(timeout=15000)
                box.fill(setting)
                pg.wait_for_timeout(4000)
                hits = pg.locator(f"sap-crm-label:text-is('{setting}'):visible")
            if not done:
                raise RuntimeError(f"no '{setting}' screen on card '{card}' ({n} matches; title '{pg.title()}')")
            pg.mouse.move(5, 890)  # no hover highlight on the capture
            pg.wait_for_timeout(800)
            pg.screenshot(path=os.path.join(out, fn), timeout=60000, animations="disabled")
            log[it["ID"]] = [it["ID"], setting, "ok", fn]
            print("ok  ", it["ID"], setting, flush=True)
        except Exception as e:
            log[it["ID"]] = [it["ID"], setting, "failed", str(e).splitlines()[0][:200]]
            print("FAIL", it["ID"], setting, str(e).splitlines()[0][:200], flush=True)
        json.dump(sorted(log.values()), open(lp, "w"), indent=1)


if __name__ == "__main__":
    with sync_playwright() as p:
        br = p.chromium.connect_over_cdp(CDP)
        pg = page_of(br)
        pg.set_viewport_size({"width": 1600, "height": 900})
        if sys.argv[1] == "status":
            print(pg.url, "|", pg.title())
        elif sys.argv[1] == "debug":  # screenshot + clickable header elements, to tune the locators
            pg.screenshot(path=os.path.join(OUTROOT, "_debug.png"))
            print(pg.evaluate("""() => { const out = [];
              const walk = (root) => root.querySelectorAll('*').forEach(e => {
                const r = e.getBoundingClientRect(); const lab = e.getAttribute('aria-label') || e.getAttribute('title') || '';
                if (r.top < 60 && r.width > 0 && lab) out.push(e.tagName + ' | ' + lab + ' | ' + Math.round(r.left) + ',' + Math.round(r.top));
                if (e.shadowRoot) walk(e.shadowRoot); });
              walk(document); return out.slice(0, 60).join('\\n'); }"""))
        elif sys.argv[1] == "capture":
            capture(pg, sys.argv[2], set(sys.argv[3:]))
