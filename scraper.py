#!/usr/bin/env python3
"""
Pluto Center catalog scraper.

Pulls every product from each shop category on plutocenter.com (a Squarespace
store) using the built-in `?format=json` endpoint, then writes one worksheet
(tab) per category into a Google Sheet with: Product Name, Product Link, Price,
Availability.

Run modes:
    python scraper.py            # write to Google Sheets (needs creds + sheet id)
    python scraper.py --preview  # write a local pluto_preview.xlsx instead

Environment variables (Google Sheets mode):
    SPREADSHEET_ID      The Google Sheet ID (from its URL).
    GOOGLE_CREDENTIALS  Service-account JSON, either as a raw string or a path
                        to a .json file. Share the sheet with the service
                        account's client_email (Editor).
"""

import os
import sys
import time
import json
import datetime as dt
from zoneinfo import ZoneInfo

import requests

BASE = "https://www.plutocenter.com"
TZ = ZoneInfo("Asia/Dubai")
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) PlutoScraper/1.0"}

# Tab name -> shop URL slug. Order here = tab order in the sheet.
# Add/remove lines to control which categories are scraped.
CATEGORIES = {
    "Cameras": "cameras",
    "Lenses": "lenses",
    "Tripods": "tripod",
    "Bags": "bag",
    "Pro Audio": "pro-audio",
    "Lighting & Studio": "lighting-studio",
    "Mobile": "mobile",
    "Accessories": "accessories",
}

COLUMNS = ["Product Name", "Product Link", "Price", "Availability"]
CURRENCY_SYMBOLS = {"USD": "$", "EUR": "\u20ac", "GBP": "\u00a3", "AED": "AED ", "SAR": "SAR "}


def get_json(slug, tries=5, pause=2.0):
    """Fetch a category's JSON. Squarespace occasionally serves the HTML page
    instead of JSON under load, so retry until we get a JSON content-type."""
    url = f"{BASE}/shop/{slug}?format=json"
    last = ""
    for attempt in range(tries):
        try:
            r = requests.get(url, headers=HEADERS, timeout=30)
            if "json" in r.headers.get("content-type", ""):
                return r.json()
            last = f"content-type={r.headers.get('content-type')}"
        except requests.RequestException as e:
            last = str(e)
        time.sleep(pause * (attempt + 1))
    raise RuntimeError(f"Could not fetch JSON for '{slug}': {last}")


def money(m):
    """Render a Squarespace money object as a string, e.g. {'currency':'USD','value':'570.00'} -> '$570.00'."""
    if not m:
        return ""
    sym = CURRENCY_SYMBOLS.get(m.get("currency", "USD"), m.get("currency", "") + " ")
    try:
        val = float(m.get("value", "0"))
    except (TypeError, ValueError):
        return ""
    return f"{sym}{val:,.2f}"


def variants_of(item):
    return item.get("variants") or item.get("structuredContent", {}).get("variants", []) or []


def price_string(item):
    """Build a human-readable price, handling sales and multi-variant price ranges."""
    variants = variants_of(item)
    eff, orig, on_sale = [], [], False
    for v in variants:
        vm, sm = v.get("priceMoney"), v.get("salePriceMoney")
        sale_active = v.get("onSale") and sm and float(sm.get("value", "0")) > 0
        if sale_active:
            on_sale = True
            eff.append(sm)
            orig.append(vm)
        elif vm:
            eff.append(vm)
            orig.append(vm)

    if not eff:  # fall back to item-level pricing
        im, sm = item.get("priceMoney"), item.get("salePriceMoney")
        if item.get("onSale") and sm and float(sm.get("value", "0")) > 0:
            return f"{money(sm)} (was {money(im)})"
        return money(im)

    vals = [float(m["value"]) for m in eff]
    lo, hi = min(vals), max(vals)
    lo_m = min(eff, key=lambda m: float(m["value"]))
    hi_m = max(eff, key=lambda m: float(m["value"]))
    base = money(lo_m) if lo == hi else f"{money(lo_m)} \u2013 {money(hi_m)}"

    if on_sale and lo == hi:
        orig_vals = [float(m["value"]) for m in orig]
        if max(orig_vals) > lo:
            return f"{base} (was {money(max(orig, key=lambda m: float(m['value'])))})"
    return base


def availability(item):
    variants = variants_of(item)
    in_stock = any(v.get("unlimited") or (v.get("qtyInStock") or 0) > 0 for v in variants)
    return "In Stock" if in_stock else "Sold Out"


def scrape_all():
    """Return {category_name: [ [name, link, price, availability], ... ]} plus a summary list."""
    results, summary = {}, []
    for name, slug in CATEGORIES.items():
        data = get_json(slug)
        rows, seen = [], set()
        for it in data.get("items", []):
            if it.get("recordType") != 11 and not variants_of(it):
                continue  # skip non-product records
            pid = it.get("id")
            if pid in seen:
                continue
            seen.add(pid)
            link = it.get("fullUrl", "")
            if link.startswith("/"):
                link = BASE + link
            rows.append([it.get("title", "").strip(), link, price_string(it), availability(it)])
        results[name] = rows
        in_stock = sum(1 for r in rows if r[3] == "In Stock")
        summary.append([name, len(rows), in_stock, len(rows) - in_stock])
        print(f"  {name:20s} {len(rows):3d} products ({in_stock} in stock)")
        time.sleep(1)
    return results, summary


# --------------------------- Google Sheets output ---------------------------

def _load_credentials():
    raw = os.environ.get("GOOGLE_CREDENTIALS", "").strip()
    if not raw:
        sys.exit("ERROR: GOOGLE_CREDENTIALS is not set.")
    if os.path.isfile(raw):
        with open(raw) as f:
            info = json.load(f)
    else:
        info = json.loads(raw)
    from google.oauth2.service_account import Credentials
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    return Credentials.from_service_account_info(info, scopes=scopes)


def write_to_sheets(results, summary):
    import gspread
    sheet_id = os.environ.get("SPREADSHEET_ID", "").strip()
    if not sheet_id:
        sys.exit("ERROR: SPREADSHEET_ID is not set.")
    gc = gspread.authorize(_load_credentials())
    ss = gc.open_by_key(sheet_id)
    stamp = dt.datetime.now(TZ).strftime("%Y-%m-%d %H:%M %Z")

    def upsert(title, header, rows, widths=None):
        n_rows = max(len(rows) + 1, 2)
        n_cols = max(len(header), 1)
        try:
            ws = ss.worksheet(title)
            ws.clear()
            ws.resize(rows=n_rows, cols=n_cols)
        except gspread.WorksheetNotFound:
            ws = ss.add_worksheet(title=title, rows=n_rows, cols=n_cols)
        ws.update([header] + rows, value_input_option="USER_ENTERED")
        ws.freeze(rows=1)
        ws.format(f"A1:{chr(64 + n_cols)}1", {"textFormat": {"bold": True}})
        return ws

    # Summary tab first
    upsert(
        "Summary",
        ["Category", "Products", "In Stock", "Sold Out"],
        [[c, p, s, o] for c, p, s, o in summary]
        + [[], ["Last updated", stamp], ["Source", BASE]],
    )

    for name, rows in results.items():
        upsert(name, COLUMNS, rows)
        time.sleep(1)  # stay under Sheets write quota

    # Drop tabs from removed categories (keep Summary + current categories)
    keep = {"Summary", *results.keys()}
    for ws in ss.worksheets():
        if ws.title not in keep:
            try:
                ss.del_worksheet(ws)
            except Exception:
                pass

    print(f"\nDone. Updated {len(results)} category tabs + Summary at {stamp}.")
    print(f"Sheet: https://docs.google.com/spreadsheets/d/{sheet_id}")


# ------------------------------ XLSX preview --------------------------------

def write_preview(results, summary, path="pluto_preview.xlsx"):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF", name="Arial")
    head_fill = PatternFill("solid", start_color="C0392B")  # Pluto red
    body_font = Font(name="Arial")
    stamp = dt.datetime.now(TZ).strftime("%Y-%m-%d %H:%M %Z")

    ws = wb.active
    ws.title = "Summary"
    for j, h in enumerate(["Category", "Products", "In Stock", "Sold Out"], 1):
        c = ws.cell(1, j, h); c.font = head_font; c.fill = head_fill
    for i, (cat, p, s, o) in enumerate(summary, 2):
        ws.cell(i, 1, cat).font = body_font
        ws.cell(i, 2, p).font = body_font
        ws.cell(i, 3, s).font = body_font
        ws.cell(i, 4, o).font = body_font
    note = len(summary) + 3
    ws.cell(note, 1, "Last updated").font = Font(bold=True, name="Arial")
    ws.cell(note, 2, stamp).font = body_font
    for col, w in zip("ABCD", (22, 12, 12, 12)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    for name, rows in results.items():
        sh = wb.create_sheet(title=name[:31])
        for j, h in enumerate(COLUMNS, 1):
            c = sh.cell(1, j, h); c.font = head_font; c.fill = head_fill
        for i, row in enumerate(rows, 2):
            for j, val in enumerate(row, 1):
                cell = sh.cell(i, j, val)
                cell.font = body_font
                cell.alignment = Alignment(vertical="top", wrap_text=(j == 1))
        for col, w in zip("ABCD", (52, 60, 22, 14)):
            sh.column_dimensions[col].width = w
        sh.freeze_panes = "A2"

    wb.save(path)
    print(f"\nPreview written: {path}")
    return path


def main():
    preview = "--preview" in sys.argv
    print(f"Scraping {len(CATEGORIES)} categories from {BASE} ...")
    results, summary = scrape_all()
    total = sum(len(r) for r in results.values())
    print(f"\nTotal rows across tabs: {total}")
    if preview:
        write_preview(results, summary)
    else:
        write_to_sheets(results, summary)


if __name__ == "__main__":
    main()
