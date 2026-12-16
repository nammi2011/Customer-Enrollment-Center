# -*- coding: utf-8 -*-
"""SAP Service Cloud V2 release watch: pulls SAP's public What's New list and rebuilds the project workbook.

  python tools/sap_release_watch.py              refresh the list and the workbook, print what is new
  python tools/sap_release_watch.py --build D4   print the entries to read before one development (saved list)
  python tools/sap_release_watch.py --doc        also build the Word document (never overwrites an existing one)

No sign-in is needed and nothing about the project is sent to SAP. Text typed in the workbook column 'Our note'
is kept. The assessments (release_watch_content.py) are manual: review them when the list shows new entries.
"""
import argparse, datetime as dt, html, json, os, re, sys, time, urllib.parse, urllib.request
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from release_watch_content import BUILDS, COMING, KEYS, NOTES, REVIEWED

ROOT = os.path.dirname(HERE)
LATEST = os.path.join(ROOT, "Solution Design", "Service Cloud", "Latest Docs")
XLSX = os.path.join(LATEST, "NNWW_SCv2_Release_Watch_v1.0.xlsx")
SNAP = os.path.join(HERE, "data", "sap_release_watch_snapshot.json")
TODAY = dt.date.today().isoformat()
LO = "23ec04ee830846958605622f27ff5c3d"
VIEWER = "https://help.sap.com/whats-new/19050980c758425da3080e88f2d0505f?locale=en-US"
HDR = {"User-Agent": "Mozilla/5.0", "Accept": "application/json"}
SHORT = {"General Availability": "available", "Restricted Availability": "restricted", "Beta": "beta", "Deprecated": "deprecated"}


# ------------------------------------------------------------------ SAP list
def clean(s):
    s = re.sub(r'<p class="p more.*?</p>', "", s or "", flags=re.S)
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", s)).replace("​", "")).strip()


def get(url, body=None):
    h = dict(HDR)
    if body is not None:
        h["Content-Type"] = "application/json"
    for n in range(3):
        try:
            req = urllib.request.Request(url, json.dumps(body).encode() if body is not None else None, h)
            return json.load(urllib.request.urlopen(req, timeout=60))
        except Exception:
            if n == 2:
                raise
            time.sleep(3)


def query(start, a, b, unscheduled=False):
    def col(n, q):
        return {"name": n, "tableSearch": 0, "query": q}
    c = [col("Product", ["SAP Service Cloud Version 2", "SAP Utilities Cloud Version 2"]), {"name": "Area", "query": []},
         {"name": "Title", "query": []}, {"name": "Description", "query": []}, col("Link_to_Demo", []), col("Software_Lifecycle", []), col("Action", []),
         {"name": "Valid_as_Of", "tableSearch": 0, "unscheduledItems": unscheduled, "dateFrom": a, "dateTo": b},
         col("outputloio", [LO]), col("deliverable.version", ["CSS_SHIP"]),
         {"name": "Latest_Revision", "tableSearch": 0, "dateFrom": "", "dateTo": "", "unscheduledItems": False}]
    body = {"from": start, "size": 100, "state": "PRODUCTION", "columns": c, "locale": "en-US",
            "sort": [{"name": "Valid_as_Of", "direction": "DESC"}, {"name": "Area", "direction": "ASC"}, {"name": "Action", "direction": "ASC"}]}
    return get("https://help.sap.com/http.svc/whatsnew", body)["data"]["results"]


def fetch():
    end, raw, f = f"{dt.date.today().year + 2}-12-31", [], 0
    while True:
        r = query(f, "2023-01-01", end)
        raw += r
        f += 100
        if len(r) < 100:
            break
        time.sleep(.4)
    raw += [x for x in query(0, TODAY, end, True) if not x["Valid_as_Of"]]
    out = {}
    for x in raw:
        m = re.search(r'href="([0-9a-f]{32}\.html)"', x["Description"])
        e = dict(title=clean(x["Title"]) or "(no title) " + clean(x["Description"])[:60], text=clean(x["Description"]), date=x["Valid_as_Of"] or "", status=", ".join(x["Software_Lifecycle"]),
                 action=", ".join(x["Action"]), area=", ".join(x["Area"]), utilities="SAP Utilities Cloud Version 2" in x["Product"], file=m.group(1) if m else "")
        out[(e["file"] or e["title"]) + "|" + e["area"]] = e
    if len(out) < 500:
        raise SystemExit(f"Only {len(out)} entries came back from SAP. Nothing was changed.")
    return out


_id = None


def activation(file):
    """Date on which SAP switches the feature on by itself, read from the detail page."""
    global _id
    if _id is None:
        p = dict(product_url="PRODUCTS", topic_url=file, version="CSS_SHIP", locale="en-US", state="PRODUCTION", deliverable_url=LO, deliverableInfo=1, toc=0)
        _id = get("https://help.sap.com/http.svc/deliverableMetadata?" + urllib.parse.urlencode(p))["data"]["deliverable"]["id"]
    p = dict(deliverableInfo=1, deliverable_id=_id, file_path=file)
    b = get("https://help.sap.com/http.svc/pagecontent?" + urllib.parse.urlencode(p))["data"].get("body", "")
    m = re.search(r"Activated by Default\W+(20\d\d-\d\d-\d\d)", clean(re.sub(r"</(p|li|td|h\d|tr)>", " ", b)))
    return m.group(1) if m else ""


def refresh():
    old = json.load(open(SNAP, encoding="utf-8")) if os.path.exists(SNAP) else None
    prev = old["entries"] if old else {}
    new, failed = fetch(), 0
    since = (dt.date.today() - dt.timedelta(days=300)).isoformat()
    recent = (dt.date.today() - dt.timedelta(days=90)).isoformat()
    for k, e in new.items():
        p = prev.get(k)
        e["first_seen"] = p["first_seen"] if p else TODAY
        e["changed"] = p["changed"] if p else ""
        if p and (p["status"], p["date"]) != (e["status"], e["date"]):
            e["changed"] = f"{TODAY}: {p['status']}, {p['date'] or 'no date'} → {e['status']}, {e['date'] or 'no date'}"
        e["auto"] = p["auto"] if p else ""
        past = e["auto"] and e["auto"] < TODAY
        if e["file"] and not past and (not e["date"] or e["date"] >= recent or ("Restricted" in e["status"] and e["date"] >= since)):
            try:
                e["auto"] = activation(e["file"])
                time.sleep(.2)
            except Exception:
                failed += 1
    gone = [p for k, p in prev.items() if k not in new]
    run = dict(date=TODAY, entries=len(new), new=sum(k not in prev for k in new) if old else 0, gone=len(gone))
    s = dict(last=TODAY, baseline=old["baseline"] if old else TODAY, runs=(old["runs"] if old else []) + [run], entries=new)
    os.makedirs(os.path.dirname(SNAP), exist_ok=True)
    json.dump(s, open(SNAP, "w", encoding="utf-8"), ensure_ascii=False, indent=0)
    if failed:
        print(f"{failed} detail pages could not be read: their automatic activation date may be missing.")
    return s, gone


# ------------------------------------------------------------------ helpers
def link(e):
    return f"https://help.sap.com/docs/PRODUCTS/{LO}/{e['file']}?version=CSS_SHIP&locale=en-US" if e["file"] else VIEWER


def tags(e):
    return [b for b, r in KEYS.items() if re.search(r, e["title"] + " " + e["text"], re.I)]


def is_new(s, e):
    return e["first_seen"] == s["last"] != s["baseline"]


def is_changed(s, e):
    return e["changed"].startswith(s["last"])


def find(s, title):
    """Entry for a title: generally available first, then the latest date."""
    v = list(s["entries"].values())
    c = [e for e in v if e["title"] == title] or [e for e in v if e["title"].startswith(title)]
    if not c:
        raise SystemExit(f"Title not found in SAP's list any more: {title}")
    return sorted(c, key=lambda e: (e["status"].startswith("General"), e["date"]))[-1]


def status(e):
    return f"{e['date']}, {SHORT.get(e['status'], e['status'])}" if e["date"] else "announced, no date"


def evidence(s, titles):
    return [f"{e['title'].replace('Entites', 'Entities')} ({status(e)})" for e in (find(s, t) for t in titles)]


def coming(s):
    """Entries with a date ahead of today, or with no date, one line per title: (date, what happens, entry, our text)."""
    o = {}
    for e in s["entries"].values():
        if e["auto"] >= TODAY:
            d, w = e["auto"], "Switched on by SAP"
        elif e["date"] > TODAY:
            d, w = e["date"], "Change starts"
        elif not e["date"]:
            d, w = "No date", "Announced"
        else:
            continue
        o[(d, e["title"])] = (d, w, e, next((v for k, v in COMING.items() if e["title"].startswith(k)), "Not assessed yet"))
    return [o[k] for k in sorted(o)]


# ------------------------------------------------------------------ workbook
def workbook(s):
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as col
    kept = {}
    if os.path.exists(XLSX):
        ws = load_workbook(XLSX)["All releases"]
        h = [c.value for c in ws[1]]
        a, b = h.index("Key"), h.index("Our note")
        kept = {r[a]: r[b] for r in ws.iter_rows(min_row=2, values_only=True) if r[b]}
    wb = Workbook()
    wb.remove(wb.active)
    line = Border(bottom=Side(style="thin", color="C9D8CF"))
    dark, yellow = PatternFill("solid", fgColor="0F5132"), PatternFill("solid", fgColor="FFF2CC")

    def sheet(title, heads, rows, widths, links=None, mark=None):
        ws = wb.create_sheet(title)
        ws.append(heads)
        for c in ws[1]:
            c.fill = dark; c.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF"); c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, r in enumerate(rows):
            ws.append(r)
            for c in ws[i + 2]:
                c.font = Font(name="Segoe UI", size=9); c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left"); c.border = line
                if isinstance(c.value, str) and c.value[:1] == "=":
                    c.data_type = "s"
                if mark and mark(i):
                    c.fill = yellow
            if links:
                c = ws.cell(i + 2, links[i][0]); c.hyperlink = links[i][1]; c.font = Font(name="Segoe UI", size=9, color="1B6E3C", underline="single")
        for i, w in enumerate(widths):
            ws.column_dimensions[col(i + 1)].width = w
        ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:{col(len(heads))}{len(rows) + 1}"
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
        return ws

    n, first = s["entries"], s["last"] == s["baseline"]
    ws = sheet("Read me", ["Item", "Explanation"], [
        ("What this is", "SAP's public What's New list for SAP Service Cloud Version 2 and SAP Utilities Cloud Version 2, with our assessment per development."),
        ("List read on", s["last"]), ("Entries", len(n)),
        ("New since the check before", "First check: all entries are the starting point" if first else s["runs"][-1]["new"]),
        ("Assessment per build made on", REVIEWED),
        ("Sheet 'Builds'", "Read first. One line per development: what SAP released, what it means, what to do."),
        ("Sheet 'Coming'", "Dates ahead: features that SAP switches on by itself, changes that start later, entries without a date."),
        ("Sheet 'Required'", "Entries that SAP marks Required, Recommended or Deprecated since June 2025, and the SAP Notes for S/4HANA."),
        ("Sheet 'All releases'", "Filter 'Possible builds' for your development. New or changed entries are yellow. Type your decision in 'Our note': a refresh keeps it."),
        ("Available from", "Date on which the feature reaches the test tenant. SAP calls it 'Valid as Of'."),
        ("Possible builds", "Found by keyword only. An entry may be listed without being relevant, and a relevant entry may be missing."),
        ("Refresh", "Close this workbook, then run: python tools/sap_release_watch.py"), ("Source", VIEWER)], [32, 110])
    ws.auto_filter.ref = None
    sheet("Builds", ["Build", "Name", "Result", "What SAP released (available from, status)", "What it means for us", "What to do"],
          [(b, nm, res, "\n".join(evidence(s, t)), m, a) for b, nm, t, res, m, a in BUILDS], [11, 26, 22, 58, 62, 58])
    cm = coming(s)
    sheet("Coming", ["Date", "What happens", "SAP title", "Status", "Area", "What it means for us"],
          [(d, w, e["title"], e["status"], e["area"], x) for d, w, e, x in cm], [13, 20, 52, 24, 32, 70], [(3, link(e)) for _, _, e, _ in cm])
    req = sorted((e for e in n.values() if (e["action"] in ("Required", "Recommended") or "Deprecated" in e["status"]) and e["date"] >= "2025-06"),
                 key=lambda e: e["date"], reverse=True)
    rows = [(e["date"], "Deprecated" if "Deprecated" in e["status"] else e["action"], e["title"], e["text"], e["area"]) for e in req]
    rows += [(m, "SAP Note", f"SAP Note {x}", "Utilities add-on, S/4HANA side. Implement from the oldest to the newest.", "S/4HANA") for m, x in reversed(NOTES)]
    sheet("Required", ["Date", "Action", "Title", "Text from SAP", "Area"], rows, [13, 16, 55, 90, 32],
          [(3, link(e)) for e in req] + [(3, f"https://me.sap.com/notes/{x}") for _, x in reversed(NOTES)])
    al = sorted(n.items(), key=lambda k: k[1]["date"] or "9999", reverse=True)
    ws = sheet("All releases", ["Available from", "Switched on by SAP", "Status", "Action", "Area", "Title", "Text from SAP", "Utilities", "Possible builds", "Our note", "First seen", "Changed", "Key"],
               [(e["date"] or "No date", e["auto"], e["status"], e["action"], e["area"], e["title"], e["text"], "Yes" if e["utilities"] else "", ", ".join(tags(e)),
                 kept.get(k), e["first_seen"], e["changed"], k) for k, e in al],
               [13, 13, 18, 13, 24, 44, 70, 10, 18, 34, 12, 30, 14], [(6, link(e)) for _, e in al],
               lambda i: is_new(s, al[i][1]) or is_changed(s, al[i][1]))
    ws.column_dimensions["M"].hidden = True
    lost = [v for k, v in kept.items() if k not in n]
    if lost:
        print(f"{len(lost)} notes belong to entries that SAP removed:", *lost, sep="\n  ")
    wb.save(XLSX)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--build", help="print the entries for one build, for example D4 or Migration")
    ap.add_argument("--doc", action="store_true", help="also build the Word document")
    ap.add_argument("--offline", action="store_true", help="use the saved list")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    if a.build:
        b = next((k for k in KEYS if k.lower() == a.build.lower()), None) or sys.exit("Unknown build. Use one of: " + ", ".join(KEYS))
        s = json.load(open(SNAP, encoding="utf-8"))
        print(f"{b}: entries since 2026 found by keyword, list of {s['last']}")
        hits = [e for e in s["entries"].values() if b in tags(e) and (e["date"] >= "2026-01" or not e["date"])]
        for e in sorted(hits, key=lambda e: e["date"] or "9999", reverse=True):
            print(f"{e['date'] or 'No date':10}  {SHORT.get(e['status'], e['status']):10}  {'NEW  ' if is_new(s, e) else ''}{e['title']}\n            {e['text'][:170]}")
        return
    s, gone = (json.load(open(SNAP, encoding="utf-8")), []) if a.offline else refresh()
    workbook(s)
    if a.doc:
        from release_watch_document import document
        document(s)
    v = list(s["entries"].values())
    new, ch = [e for e in v if is_new(s, e)], [e for e in v if is_changed(s, e)]
    print(f"{len(v)} entries, {len(new)} new, {len(ch)} changed, {len(gone)} removed by SAP, {len(coming(s))} with a date ahead or no date")
    for e in new + ch:
        print(f"  {e['date'] or 'No date'}  {e['title']}  [{', '.join(tags(e))}]  {e['changed']}")


if __name__ == "__main__":
    main()
