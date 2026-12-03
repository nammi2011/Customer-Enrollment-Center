# -*- coding: utf-8 -*-
"""CDD-04 configuration test in the SAP training tenant – Status Dictionary Entries (batch 1, approved by the user).

Adds new entries only (never edits or deletes existing ones) and skips any code that already exists.
  python nnww_configure_cdd04.py inspect   -> open the Add form, list its fields, cancel (nothing saved)
  python nnww_configure_cdd04.py apply     -> add the batch-1 entries, read back, screenshot
"""
import os, sys, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from playwright.sync_api import sync_playwright
import nnww_capture_screens as C

BATCH1 = [  # code, description, lifecycle status, assignment status
    ("YA", "UC Open", "Open", "Processor action"),
    ("YB", "UC In Process", "In Process", "Processor action"),
    ("YC", "UC Pending Customer", "In Process", "Requestor action"),
    ("YD", "UC Pending Field", "In Process", "Processor action"),
    ("YE", "UC Pending Back Office", "In Process", "Processor action"),
    ("YF", "UC Pending Approval", "In Process", "Processor action"),
    ("YG", "UC Resolved", "Completed", "Requestor action"),
    ("YH", "UC Closed", "Closed", "Not assigned"),
    ("YI", "UC Cancelled", "Closed", "Not assigned"),
]
OUT = os.path.join(C.OUTROOT, "CDD-04", "_config_test")

FIELDS_JS = """() => { const out=[]; const walk=(root)=>{ root.querySelectorAll('input, select, textarea, [role=combobox], button, sap-crm-label').forEach(e=>{
  const r=e.getBoundingClientRect(); if(r.width<=0||r.height<=0) return;
  const t=(e.innerText||e.value||'').trim().slice(0,40); out.push(e.tagName+' | aria='+(e.getAttribute('aria-label')||'')+' | ph='+(e.getAttribute('placeholder')||'')+' | '+t+' | '+Math.round(r.left)+','+Math.round(r.top)); });
  root.querySelectorAll('*').forEach(e=>{ if(e.shadowRoot) walk(e.shadowRoot); }); }; walk(document); return out; }"""


def open_status_dictionary(pg):
    C.open_all_settings(pg)
    box = pg.locator("input[placeholder='Search']:visible").first
    box.click(timeout=15000)
    box.fill("Status Dictionary Entries")
    pg.wait_for_timeout(4000)
    pg.locator("sap-crm-label:text-is('Status Dictionary Entries'):visible").first.click(timeout=15000)
    pg.wait_for_timeout(6000)
    assert "Status Dictionary Entries (Cases)" in pg.title(), pg.title()


def existing_codes(pg):
    rows = pg.evaluate("""() => { const out=[]; const walk=(root)=>{ root.querySelectorAll('tr, [role=row]').forEach(r=>{
        const t=(r.innerText||'').trim(); if(t) out.push(t.split(/\\s+/)[0]); }); root.querySelectorAll('*').forEach(e=>{ if(e.shadowRoot) walk(e.shadowRoot); }); };
        walk(document); return out; }""")
    return set(rows)


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    with sync_playwright() as p:
        pg = C.page_of(p.chromium.connect_over_cdp(C.CDP))
        pg.set_viewport_size({"width": 1600, "height": 900})
        open_status_dictionary(pg)
        if sys.argv[1] == "inspect":
            before = existing_codes(pg)
            print("existing:", sorted(before))
            pg.screenshot(path=os.path.join(OUT, "00_before.png"))
            add = pg.locator("[aria-label*='Add' i]:visible, [title*='Add' i]:visible").first
            print("add button:", add.get_attribute("aria-label"), add.get_attribute("title"))
            add.click(timeout=15000)
            pg.wait_for_timeout(3000)
            pg.screenshot(path=os.path.join(OUT, "01_add_form.png"))
            for l in pg.evaluate(FIELDS_JS):
                print(l)
            pg.keyboard.press("Escape")  # leave the form without saving
