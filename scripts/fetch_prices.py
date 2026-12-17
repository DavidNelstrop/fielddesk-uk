#!/usr/bin/env python3
"""
FieldDesk UK — Automated Free Futures, FX & Weekly AHDB Corn Returns Fetcher (v3)
Runs inside GitHub Actions on a schedule and updates data/prices.json.

Sources:
  1. Barchart.com delayed/EOD futures for all 4 UK arable benchmarks:
       - LW*0  -> UK (ICE) Feed Wheat (£/t)
       - ML*0  -> Paris (Euronext) Milling Wheat (€/t)
       - XR*0  -> Paris (Euronext) Rapeseed (€/t)
       - SW*0  -> ICE White Sugar #5 ($/t)
     Uses requests.Session + XSRF-TOKEN first, then Playwright network intercept.
  2. AHDB Futures (ahdb.org.uk/futuresPrices) automatic fallback for Wheat & OSR.
  3. AHDB Weekly Corn Returns Excel (ahdb.org.uk/cereals-oilseeds/ex-farm-prices-summary)
     Downloads "Latest weekly corn returns ex-farm price and tonnage volumes" (.xlsx)
     and extracts real traded UK ex-farm prices & volumes for:
       - Feed & Other Wheat
       - Bread Milling Wheat
       - Feed & Other Barley
       - Premium / Other Malting Barley
       - Regional ex-farm breakdowns (where published)
  4. Frankfurter API for live GBP/EUR & GBP/USD reference rates.
  5. Yahoo Finance public chart endpoint for Brent Crude (BZ=F), CBOT Wheat (ZW=F),
     and Raw Sugar (SB=F) backup.

Personal farm use only.
"""

from __future__ import annotations

import io
import json
import re
import sys
import time
from datetime import date, datetime, timezone
from pathlib import Path
from urllib.parse import unquote, urljoin

try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    requests = None
    BeautifulSoup = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

DATA_FILE = Path(__file__).resolve().parent.parent / "data" / "prices.json"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-GB,en;q=0.9",
}

BARCHART_MARKETS = [
    {"key": "iceWheat",   "root": "LW", "label": "UK (ICE) Feed Wheat",            "currency": "GBP", "bounds": (90.0, 450.0)},
    {"key": "matifWheat", "root": "ML", "label": "Paris (Euronext) Milling Wheat", "currency": "EUR", "bounds": (110.0, 500.0)},
    {"key": "matifOsr",   "root": "XR", "label": "Paris (Euronext) Rapeseed",      "currency": "EUR", "bounds": (250.0, 950.0)},
    {"key": "iceSugar",   "root": "SW", "label": "ICE White Sugar #5",             "currency": "USD", "bounds": (220.0, 1200.0)},
]

FUTURES_MONTH_CODE = {
    "F": "Jan", "G": "Feb", "H": "Mar", "J": "Apr",
    "K": "May", "M": "Jun", "N": "Jul", "Q": "Aug",
    "U": "Sep", "V": "Oct", "X": "Nov", "Z": "Dec",
}

AHDB_FUTURES_URLS = [
    "https://ahdb.org.uk/futuresPrices",
    "https://ahdb.org.uk/cereals-oilseeds-markets",
]

AHDB_CORN_RETURNS_URL = "https://ahdb.org.uk/cereals-oilseeds/ex-farm-prices-summary"

AHDB_SECTIONS = [
    ("iceWheat", "UK (ICE) Feed Wheat", "GBP", (90.0, 450.0)),
    ("matifWheat", "Paris (Euronext) Milling Wheat", "EUR", (110.0, 500.0)),
    ("matifOsr", "Paris (Euronext) Rapeseed", "EUR", (250.0, 950.0)),
]

STOP_MARKERS = [
    "UK (ICE) Feed Wheat",
    "Paris (Euronext) Milling Wheat",
    "Paris (Euronext) Rapeseed",
    "Paris (Euronext) Maize",
    "Chicago (CME) Milling Wheat",
    "Chicago (CME) Maize",
    "Chicago (CME) Soyabeans",
    "Copyright",
    "Download dataset",
]

CONTRACT_RE = re.compile(
    r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\s']?(\d{2})\b"
    r"[^\d]{1,30}"
    r"(\d{2,4}(?:\.\d{1,2})?)"
    r"(?:\s*\(([+\-−]?\d+(?:\.\d{1,2})?|unch|0\.00)\))?",
    re.IGNORECASE,
)

# Canonical region mapping for AHDB Corn Returns
REGION_CANONICAL = {
    "united kingdom": "UK",
    "uk": "UK",
    "gb": "UK",
    "great britain": "UK",
    "east midlands": "East Midlands",
    "eastern": "Eastern",
    "east of england": "Eastern",
    "east anglia": "Eastern",
    "yorkshire": "Yorkshire & Humber",
    "yorkshire & humber": "Yorkshire & Humber",
    "yorkshire and the humber": "Yorkshire & Humber",
    "yorkshire and humber": "Yorkshire & Humber",
    "south east": "South East",
    "south west": "South West",
    "west midlands": "West Midlands",
    "north east": "North East & North West",
    "north west": "North East & North West",
    "north east & north west": "North East & North West",
    "north": "North East & North West",
    "scotland": "Scotland",
}


def parse_float_clean(val):
    if val is None:
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().lower()
    if s in ("", "n/a", "na", "-", "--", "none", "null", "c", "*", "suppressed"):
        return None
    if s == "unch":
        return 0.0
    s = s.replace(",", "").replace("−", "-").replace("£", "").replace("€", "").replace("$", "")
    s = re.sub(r"[a-z]+$", "", s).strip()
    try:
        return float(s)
    except ValueError:
        return None


def parse_date_cell(val) -> date | None:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y", "%m/%d/%Y", "%Y/%m/%d", "%d/%m/%y"):
        try:
            return datetime.strptime(s[:20], fmt).date()
        except ValueError:
            pass
    # Try regex extraction e.g. "Week ending 09/12/2026" or "09 Dec 2026"
    m = re.search(r"(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})", s)
    if m:
        d1, d2, yr = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if yr < 100:
            yr += 2000
        try:
            # UK format DD/MM/YYYY unless first > 12 or second > 12
            if d2 <= 12 and d1 <= 31:
                return date(yr, d2, d1)
            elif d1 <= 12 and d2 <= 31:
                return date(yr, d1, d2)
        except ValueError:
            pass
    m2 = re.search(r"(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+(\d{4})", s, re.I)
    if m2:
        try:
            return datetime.strptime(f"{m2.group(1)} {m2.group(2)[:3]} {m2.group(3)}", "%d %b %Y").date()
        except ValueError:
            pass
    return None


def decode_contract_month(symbol: str, contract_name: str = "") -> str | None:
    sym = (symbol or "").strip().upper()
    name = (contract_name or "").strip()
    if "*" in sym or sym.endswith("Y00") or "cash" in name.lower():
        return None
    m_sym = re.match(r"^[A-Z]{1,4}([FGHJKMNQUVXZ])(\d{2})$", sym)
    if m_sym:
        mon = FUTURES_MONTH_CODE.get(m_sym.group(1))
        if mon:
            return f"{mon}-{m_sym.group(2)}"
    m_name = re.search(
        r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[\s\-']+?(\d{2})\b",
        name,
        re.IGNORECASE,
    )
    if m_name:
        return f"{m_name.group(1).capitalize()[:3]}-{m_name.group(2)}"
    return None


def classify_corn_returns_commodity(name: str) -> tuple[str | None, int]:
    """
    Map AHDB Corn Returns commodity descriptions to FieldDesk keys + priority
    (higher priority wins if multiple sub-grades exist, e.g. Premium Malting > Other Malting).
    """
    s = re.sub(r"\s+", " ", (name or "").strip().lower())
    if not s or "oat" in s or "total" in s:
        return None, 0
    if "wheat" in s:
        if "bread" in s or "group 1" in s or "g1" in s:
            return "millingWheat", 3
        if "milling" in s and "other" not in s:
            return "millingWheat", 2
        if "feed" in s:
            return "feedWheat", 3
        if "other milling" in s:
            return "millingWheat", 1
        return None, 0
    if "barley" in s:
        if "premium" in s and "malting" in s:
            return "maltingBarley", 3
        if "malting" in s and "other" not in s:
            return "maltingBarley", 2
        if "other malting" in s:
            return "maltingBarley", 1
        if "feed" in s:
            return "feedBarley", 3
        return None, 0
    return None, 0


def canonical_region(name: str) -> str | None:
    s = re.sub(r"\s+", " ", (name or "").strip().lower())
    if s in REGION_CANONICAL:
        return REGION_CANONICAL[s]
    for k, v in REGION_CANONICAL.items():
        if len(k) > 3 and k in s:
            return v
    return None


# ================= AHDB WEEKLY CORN RETURNS EXCEL PARSER =================
def parse_corn_returns_xlsx(xlsx_bytes: bytes) -> dict:
    """
    Parse AHDB's "Latest weekly corn returns ex-farm price and tonnage volumes" (.xlsx).
    Automatically handles both:
      - Tidy / database-style sheets (Week Ending | Region | Delivery | Commodity | Price | Volume)
      - Crosstab / summary report sheets (Commodity rows x Price/Volume or Delivery columns)
    Returns dict with weekEnding, ukSpot, regional.
    """
    if openpyxl is None:
        print("[corn-returns] openpyxl not installed; cannot parse Excel.")
        return {}

    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True, read_only=True)
    tidy_records = []     # (week_date, region_canon, is_spot, crop_key, prio, price, tonnes)
    matrix_records = []   # fallback from summary/crosstab sheets
    detected_dates = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = []
        for idx, r in enumerate(ws.iter_rows(values_only=True)):
            if idx >= 4000:
                break
            if any(c is not None and str(c).strip() != "" for c in r):
                rows.append(list(r))
        if not rows:
            continue

        # Scan top 12 rows for any embedded date (e.g. "Week ending: 09 December 2026")
        sheet_date = None
        for r in rows[:12]:
            for cell in r:
                d = parse_date_cell(cell)
                if d and 2020 <= d.year <= 2035:
                    if sheet_date is None or d > sheet_date:
                        sheet_date = d
                    detected_dates.append(d)

        # ---- Strategy A: Detect Tidy Table Header ----
        header_idx = None
        col_map = {}
        for i, r in enumerate(rows[:25]):
            cells_l = [re.sub(r"\s+", " ", str(c or "").strip().lower()) for c in r]
            joined = " | ".join(cells_l)
            has_comm = any(any(k in c for k in ("commodity", "crop", "grain", "product", "cereal", "category")) for c in cells_l)
            has_price = any(any(k in c for k in ("price", "£/t", "£/tonne", "average")) for c in cells_l)
            if has_comm and has_price:
                header_idx = i
                for j, c in enumerate(cells_l):
                    if "week" in c or "date" in c:
                        col_map.setdefault("date", j)
                    elif any(k in c for k in ("region", "area", "country", "location")):
                        col_map.setdefault("region", j)
                    elif any(k in c for k in ("delivery", "period", "month", "spot", "forward")):
                        col_map.setdefault("delivery", j)
                    elif any(k in c for k in ("commodity", "crop", "grain", "product", "cereal", "category", "description")):
                        col_map.setdefault("commodity", j)
                    elif any(k in c for k in ("volume", "tonnage", "tonnes", "quantity")):
                        col_map.setdefault("volume", j)
                    elif any(k in c for k in ("price", "£/t", "£/tonne", "average")) and "change" not in c and "diff" not in c:
                        col_map.setdefault("price", j)
                break

        if header_idx is not None and "commodity" in col_map and "price" in col_map:
            for r in rows[header_idx + 1:]:
                if len(r) <= max(col_map["commodity"], col_map["price"]):
                    continue
                crop_key, prio = classify_corn_returns_commodity(str(r[col_map["commodity"]] or ""))
                if not crop_key:
                    continue
                price = parse_float_clean(r[col_map["price"]])
                if price is None or not (80.0 <= price <= 500.0):
                    continue

                w_date = sheet_date
                if "date" in col_map and col_map["date"] < len(r):
                    d = parse_date_cell(r[col_map["date"]])
                    if d and 2020 <= d.year <= 2035:
                        w_date = d
                        detected_dates.append(d)

                reg = "UK"
                if "region" in col_map and col_map["region"] < len(r):
                    raw_reg = str(r[col_map["region"]] or "").strip()
                    if raw_reg:
                        reg = canonical_region(raw_reg) or raw_reg

                is_spot = True
                if "delivery" in col_map and col_map["delivery"] < len(r):
                    deliv = str(r[col_map["delivery"]] or "").strip().lower()
                    if deliv:
                        is_spot = any(k in deliv for k in ("spot", "current", "prompt", "immediate"))
                        if not is_spot and w_date:
                            # Also treat delivery matching the current calendar month as spot
                            cur_mon = w_date.strftime("%b").lower()
                            cur_mon_full = w_date.strftime("%B").lower()
                            if cur_mon in deliv or cur_mon_full in deliv:
                                is_spot = True

                tonnes = None
                if "volume" in col_map and col_map["volume"] < len(r):
                    tonnes = parse_float_clean(r[col_map["volume"]])

                tidy_records.append((w_date, reg, is_spot, crop_key, prio, round(price, 2), tonnes))
            continue

        # ---- Strategy B: Crosstab / Summary Sheet (Commodity in col 0/1, spot/current price in numeric cols) ----
        # Detect if there is a "Current" / "Spot" / "Price" column header
        spot_col = None
        vol_col = None
        for i, r in enumerate(rows[:20]):
            cells_l = [re.sub(r"\s+", " ", str(c or "").strip().lower()) for c in r]
            for j, c in enumerate(cells_l):
                if spot_col is None and any(k in c for k in ("spot", "current", "average price", "price (£/t)", "£/tonne", "£/t")):
                    spot_col = j
                elif vol_col is None and any(k in c for k in ("volume", "tonnes", "tonnage")):
                    vol_col = j

        active_region = "UK"
        for r in rows:
            first_cells = [str(c or "").strip() for c in r[:3]]
            # Track region subheaders if present
            for fc in first_cells:
                cr = canonical_region(fc)
                if cr and not classify_corn_returns_commodity(fc)[0]:
                    active_region = cr

            crop_key, prio = None, 0
            crop_col = -1
            for j, fc in enumerate(first_cells):
                ck, pr = classify_corn_returns_commodity(fc)
                if ck:
                    crop_key, prio, crop_col = ck, pr, j
                    break
            if not crop_key:
                continue

            # Extract price from spot_col if valid, else first realistic £/t number after crop_col
            price = None
            if spot_col is not None and spot_col < len(r) and spot_col > crop_col:
                cand = parse_float_clean(r[spot_col])
                if cand is not None and 80.0 <= cand <= 500.0:
                    price = cand
            if price is None:
                for val in r[crop_col + 1:]:
                    cand = parse_float_clean(val)
                    if cand is not None and 80.0 <= cand <= 500.0:
                        price = cand
                        break
            if price is None:
                continue

            tonnes = None
            if vol_col is not None and vol_col < len(r):
                t_cand = parse_float_clean(r[vol_col])
                if t_cand is not None and t_cand >= 0:
                    tonnes = t_cand

            matrix_records.append((sheet_date, active_region, True, crop_key, prio, round(price, 2), tonnes))

    wb.close()

    all_records = tidy_records if tidy_records else matrix_records
    if not all_records:
        return {}

    # Pick the latest week_date across records
    valid_dates = sorted({r[0] for r in all_records if r[0] is not None})
    latest_date = valid_dates[-1] if valid_dates else (max(detected_dates) if detected_dates else None)
    prev_date = valid_dates[-2] if len(valid_dates) >= 2 else None

    def pick_best(records, target_date, target_region):
        """Select highest-priority spot record per crop for a given date & region."""
        chosen = {}  # crop_key -> (is_spot, prio, price, tonnes)
        for w_date, reg, is_spot, crop_key, prio, price, tonnes in records:
            if target_date is not None and w_date != target_date:
                continue
            if reg != target_region:
                continue
            rank = (1 if is_spot else 0, prio)
            if crop_key not in chosen or rank > (chosen[crop_key][0], chosen[crop_key][1]):
                chosen[crop_key] = (1 if is_spot else 0, prio, price, tonnes)
        return {k: {"price": v[2], "tonnes": int(round(v[3])) if v[3] is not None else None} for k, v in chosen.items()}

    uk_latest = pick_best(all_records, latest_date, "UK")
    if not uk_latest:
        # If no explicit "UK" region row exists, average across available regions for latest_date
        reg_buckets = {}
        for w_date, reg, is_spot, crop_key, prio, price, tonnes in all_records:
            if latest_date is not None and w_date != latest_date:
                continue
            if not is_spot:
                continue
            reg_buckets.setdefault(crop_key, []).append((price, tonnes or 1.0))
        for k, vals in reg_buckets.items():
            tot_w = sum(w for _, w in vals) or 1.0
            avg_p = sum(p * w for p, w in vals) / tot_w
            uk_latest[k] = {"price": round(avg_p, 2), "tonnes": None}

    if not uk_latest:
        return {}

    uk_prev = pick_best(all_records, prev_date, "UK") if prev_date else {}

    uk_spot = {}
    for k, info in uk_latest.items():
        chg = 0.0
        if k in uk_prev:
            chg = round(info["price"] - uk_prev[k]["price"], 2)
        uk_spot[k] = {
            "price": info["price"],
            "chg": chg,
            "tonnes": info["tonnes"],
        }

    # Regional spot breakdown if present in workbook
    regional = {}
    regions_found = sorted({r[1] for r in all_records if r[1] != "UK" and r[1] in REGION_CANONICAL.values()})
    for reg in regions_found:
        reg_data = pick_best(all_records, latest_date, reg)
        if reg_data:
            regional[reg] = {k: v["price"] for k, v in reg_data.items()}

    we_str = latest_date.isoformat() if latest_date else datetime.now(timezone.utc).strftime("%Y-%m-%d")
    we_pretty = latest_date.strftime("%d %b %Y") if latest_date else datetime.now(timezone.utc).strftime("%d %b %Y")

    return {
        "weekEnding": we_str,
        "sourceLabel": f"AHDB Corn Returns (w/e {we_pretty})",
        "autoSynced": True,
        "ukSpot": uk_spot,
        "regional": regional,
    }


def find_corn_returns_excel_url(html: str, base_url: str) -> str | None:
    """Locate the 'Latest weekly corn returns' Excel download link on the AHDB page."""
    if BeautifulSoup is None:
        return None
    soup = BeautifulSoup(html, "html.parser")
    candidates = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        txt = re.sub(r"\s+", " ", a.get_text(" ", strip=True)).lower()
        href_l = href.lower()
        score = 0
        if "latest weekly" in txt and "corn" in txt:
            score += 100
        elif "weekly" in txt and ("corn return" in txt or "ex-farm" in txt):
            score += 75
        elif "corn" in txt and "excel" in txt and "1990" not in txt and "monthly" not in txt:
            score += 50
        if ".xlsx" in href_l or ".xls" in href_l:
            score += 30
        if "1990" in txt or "historical" in txt or "monthly" in txt:
            score -= 60
        if score >= 50:
            candidates.append((score, urljoin(base_url, href), txt))

    if not candidates:
        return None
    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1]


def fetch_ahdb_corn_returns() -> dict:
    """Download and parse AHDB's weekly Corn Returns Excel workbook."""
    if requests is None or openpyxl is None:
        print("[corn-returns] Missing requests or openpyxl; skipping.")
        return {}

    excel_url = None
    try:
        r = requests.get(AHDB_CORN_RETURNS_URL, headers=HEADERS, timeout=25)
        r.raise_for_status()
        excel_url = find_corn_returns_excel_url(r.text, AHDB_CORN_RETURNS_URL)
    except Exception as e:
        print(f"[corn-returns] Requests page fetch warning: {e}")

    # Playwright fallback if the download link wasn't in static HTML
    if not excel_url:
        try:
            from playwright.sync_api import sync_playwright
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                page = browser.new_page(user_agent=HEADERS["User-Agent"], locale="en-GB")
                page.goto(AHDB_CORN_RETURNS_URL, wait_until="domcontentloaded", timeout=35000)
                page.wait_for_timeout(3000)
                excel_url = find_corn_returns_excel_url(page.content(), AHDB_CORN_RETURNS_URL)
                browser.close()
        except Exception as e:
            print(f"[corn-returns] Playwright discovery warning: {e}")

    if not excel_url:
        print("[corn-returns] Could not find weekly Excel download URL on AHDB page.")
        return {}

    try:
        print(f"[corn-returns] Downloading {excel_url}")
        rx = requests.get(excel_url, headers=HEADERS, timeout=30)
        rx.raise_for_status()
        parsed = parse_corn_returns_xlsx(rx.content)
        if parsed and parsed.get("ukSpot"):
            print(f"[corn-returns] OK ({parsed['sourceLabel']}): {parsed['ukSpot']}")
            return parsed
        print("[corn-returns] Downloaded Excel but extracted 0 spot rows.")
    except Exception as e:
        print(f"[corn-returns] Excel download/parse error: {e}")
    return {}


# ================= BARCHART PARSERS & FETCHERS =================
def parse_barchart_api_payload(payload: dict, bounds: tuple[float, float]) -> list[dict]:
    rows = payload.get("data") if isinstance(payload, dict) else None
    if not isinstance(rows, list):
        return []
    lo, hi = bounds
    contracts, seen = [], set()
    for item in rows:
        if not isinstance(item, dict):
            continue
        raw = item.get("raw") if isinstance(item.get("raw"), dict) else {}
        symbol = raw.get("symbol") or item.get("symbol") or ""
        name = item.get("contractName") or item.get("symbolName") or ""
        month_lbl = decode_contract_month(symbol, name)
        if not month_lbl or month_lbl in seen:
            continue
        price = parse_float_clean(raw.get("lastPrice"))
        if price is None:
            price = parse_float_clean(item.get("lastPrice"))
        if price is None:
            price = parse_float_clean(raw.get("previousPrice") or item.get("previousPrice"))
        if price is None or not (lo <= price <= hi):
            continue
        chg = parse_float_clean(raw.get("priceChange"))
        if chg is None:
            chg = parse_float_clean(item.get("priceChange"))
        seen.add(month_lbl)
        contracts.append({"m": month_lbl, "p": round(price, 2), "chg": round(chg or 0.0, 2)})
    return contracts[:8]


def parse_barchart_rendered_text(text: str, root: str, bounds: tuple[float, float]) -> list[dict]:
    lo, hi = bounds
    contracts, seen = [], set()
    row_re = re.compile(
        rf"\b({re.escape(root)}[FGHJKMNQUVXZ]\d{{2}})\b"
        r"(?:\s*\(?(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[\s\-']*\d{2}\)?)?"
        r"[^\d]{1,25}"
        r"(\d{2,4}(?:\.\d{1,2})?)s?"
        r"\s+([+\-−]?\d+(?:\.\d{1,2})?|unch)",
        re.IGNORECASE,
    )
    for m in row_re.finditer(text):
        lbl = decode_contract_month(m.group(1))
        price = parse_float_clean(m.group(2))
        chg = parse_float_clean(m.group(3)) or 0.0
        if lbl and lbl not in seen and price is not None and lo <= price <= hi:
            seen.add(lbl)
            contracts.append({"m": lbl, "p": round(price, 2), "chg": round(chg, 2)})
    return contracts[:8]


def fetch_barchart_via_xsrf(markets: list[dict]) -> dict:
    if requests is None:
        return {}
    results = {}
    session = requests.Session()
    session.headers.update(HEADERS)
    for mkt in markets:
        root = mkt["root"]
        page_url = f"https://www.barchart.com/futures/quotes/{root}*0/futures-prices"
        api_url = "https://www.barchart.com/proxies/core-api/v1/quotes/get"
        try:
            r_page = session.get(page_url, timeout=20)
            if r_page.status_code == 403:
                print(f"[barchart-xsrf] 403 on {root}*0 (will try Playwright)")
                break
            r_page.raise_for_status()
            xsrf = session.cookies.get("XSRF-TOKEN")
            if not xsrf:
                continue
            api_headers = {
                "Accept": "application/json",
                "Referer": page_url,
                "X-XSRF-TOKEN": unquote(xsrf),
                "User-Agent": HEADERS["User-Agent"],
            }
            params = {
                "fields": "symbol,contractName,lastPrice,priceChange,percentChange,previousPrice,tradeTime",
                "list": "futures.contractInRoot",
                "root": root,
                "meta": "field.shortName,field.type,field.description",
                "hasOptions": "true",
                "raw": "1",
            }
            r_api = session.get(api_url, params=params, headers=api_headers, timeout=20)
            if r_api.status_code == 200:
                contracts = parse_barchart_api_payload(r_api.json(), mkt["bounds"])
                if len(contracts) >= 2:
                    results[mkt["key"]] = contracts
                    print(f"[barchart-xsrf] {root} OK -> {len(contracts)} contracts (front {contracts[0]['m']}: {contracts[0]['p']})")
            time.sleep(1.0)
        except Exception as e:
            print(f"[barchart-xsrf] Warning on {root}: {e}")
    return results


def fetch_barchart_via_playwright(markets: list[dict]) -> dict:
    results = {}
    if not markets:
        return results
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return results
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--disable-blink-features=AutomationControlled"])
            context = browser.new_context(user_agent=HEADERS["User-Agent"], locale="en-GB", viewport={"width": 1366, "height": 900})
            page = context.new_page()
            for mkt in markets:
                root = mkt["root"]
                page_url = f"https://www.barchart.com/futures/quotes/{root}*0/futures-prices"
                captured = []

                def on_response(resp):
                    try:
                        if "proxies/core-api/v1/quotes/get" in resp.url and resp.status == 200:
                            captured.append(resp.json())
                    except Exception:
                        pass

                page.on("response", on_response)
                try:
                    page.goto(page_url, wait_until="domcontentloaded", timeout=40000)
                    page.wait_for_timeout(5000)
                    best = []
                    for payload in captured:
                        parsed = parse_barchart_api_payload(payload, mkt["bounds"])
                        if len(parsed) > len(best):
                            best = parsed
                    if len(best) < 2:
                        rendered = page.evaluate("""() => {
                            function walk(n){let o='';if(!n)return o;if(n.shadowRoot)o+=' '+walk(n.shadowRoot);if(n.nodeType===3)o+=' '+n.textContent;for(const c of(n.childNodes||[]))o+=' '+walk(c);return o;}
                            return walk(document.body);
                        }""")
                        best = parse_barchart_rendered_text(re.sub(r"\s+", " ", rendered), root, mkt["bounds"])
                    if len(best) >= 2:
                        results[mkt["key"]] = best
                        print(f"[barchart-pw] {root} OK -> {len(best)} contracts (front {best[0]['m']}: {best[0]['p']})")
                except Exception as e:
                    print(f"[barchart-pw] Warning on {root}: {e}")
                finally:
                    page.remove_listener("response", on_response)
                time.sleep(1.5)
            browser.close()
    except Exception as e:
        print(f"[barchart-pw] Browser error: {e}")
    return results


# ================= AHDB FUTURES FALLBACK =================
def clean_text_from_html(html: str) -> str:
    if BeautifulSoup is not None:
        soup = BeautifulSoup(html, "html.parser")
        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()
        text = soup.get_text(separator=" ", strip=True)
    else:
        text = re.sub(r"<[^>]+>", " ", html)
    return re.sub(r"\s+", " ", text)


def parse_ahdb_text(text: str) -> dict:
    parsed = {}
    lu = re.search(
        r"Last updated:\s*([0-9]{1,2}:[0-9]{2}\s*[AP]M,\s*[A-Za-z]+\s+\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+\s+\d{4})",
        text, re.IGNORECASE,
    )
    if lu:
        parsed["_ahdbUpdated"] = lu.group(1).strip()

    lower_text = text.lower()
    marker_positions = []
    for m in STOP_MARKERS:
        idx, ml = 0, m.lower()
        while True:
            pos = lower_text.find(ml, idx)
            if pos == -1:
                break
            marker_positions.append((pos, m))
            idx = pos + len(ml)
    marker_positions.sort(key=lambda x: x[0])

    for key, heading, _currency, (lo, hi) in AHDB_SECTIONS:
        hl, best_contracts = heading.lower(), []
        for pos, marker in marker_positions:
            if marker.lower() != hl:
                continue
            start = pos + len(heading)
            end = min(len(text), start + 1800)
            for nxt_pos, nxt_marker in marker_positions:
                if nxt_pos > start and nxt_marker.lower() != hl:
                    end = min(end, nxt_pos)
                    break
            contracts, seen = [], set()
            for match in CONTRACT_RE.finditer(text[start:end]):
                label = f"{match.group(1).capitalize()[:3]}-{match.group(2)}"
                price = float(match.group(3))
                if not (lo <= price <= hi) or label in seen:
                    continue
                seen.add(label)
                contracts.append({"m": label, "p": round(price, 2), "chg": round(parse_float_clean(match.group(4)) or 0.0, 2)})
            if len(contracts) > len(best_contracts):
                best_contracts = contracts[:8]
        if best_contracts:
            parsed[key] = best_contracts

    cme_idx = lower_text.find("chicago (cme) milling wheat")
    if cme_idx != -1:
        m = CONTRACT_RE.search(text[cme_idx : cme_idx + 500])
        if m and 300 <= float(m.group(3)) <= 1400:
            parsed["_cbotWheatCents"] = round(float(m.group(3)), 2)
    return parsed


def fetch_ahdb_fallback(missing_keys: set[str]) -> dict:
    if not missing_keys or requests is None:
        return {}
    best = {}
    for url in AHDB_FUTURES_URLS:
        try:
            r = requests.get(url, headers=HEADERS, timeout=25)
            r.raise_for_status()
            res = parse_ahdb_text(clean_text_from_html(r.text))
            for k, v in res.items():
                if k.startswith("_") or k in missing_keys:
                    if k not in best or (isinstance(v, list) and len(v) > len(best.get(k, []))):
                        best[k] = v
            if missing_keys.issubset(best.keys()):
                return best
        except Exception as e:
            print(f"[ahdb-requests] Warning on {url}: {e}")
    still = missing_keys - set(best.keys())
    if still:
        try:
            from playwright.sync_api import sync_playwright
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                page = browser.new_page(user_agent=HEADERS["User-Agent"], locale="en-GB")
                for url in AHDB_FUTURES_URLS:
                    try:
                        page.goto(url, wait_until="networkidle", timeout=40000)
                        page.wait_for_timeout(3000)
                        res = parse_ahdb_text(clean_text_from_html(page.content()))
                        for k, v in res.items():
                            if k.startswith("_") or k in still:
                                if k not in best or (isinstance(v, list) and len(v) > len(best.get(k, []))):
                                    best[k] = v
                    except Exception as e:
                        print(f"[ahdb-pw] Warning on {url}: {e}")
                browser.close()
        except Exception as e:
            print(f"[ahdb-pw] Skipped: {e}")
    return best


def fetch_frankfurter_fx() -> dict:
    if requests is None:
        return {}
    try:
        r = requests.get("https://api.frankfurter.dev/v2/rates?base=GBP&quotes=EUR,USD", timeout=15)
        r.raise_for_status()
        data = r.json()
        out = {}
        if isinstance(data, list):
            for row in data:
                if row.get("quote") == "EUR":
                    out["gbpEur"] = round(float(row["rate"]), 4)
                    out["date"] = row.get("date", "")
                elif row.get("quote") == "USD":
                    out["gbpUsd"] = round(float(row["rate"]), 4)
        if "gbpEur" in out and "gbpUsd" in out:
            print(f"[fx] Frankfurter live: GBP/EUR={out['gbpEur']}, GBP/USD={out['gbpUsd']}")
            return out
    except Exception as e:
        print(f"[fx] Warning: {e}")
    return {}


def fetch_yahoo_quote(symbol: str):
    if requests is None:
        return None, None
    try:
        url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?interval=1d&range=5d"
        r = requests.get(url, headers=HEADERS, timeout=15)
        r.raise_for_status()
        meta = r.json()["chart"]["result"][0]["meta"]
        price = float(meta["regularMarketPrice"])
        prev = float(meta.get("chartPreviousClose", price))
        return round(price, 2), round(price - prev, 2)
    except Exception as e:
        print(f"[yahoo] {symbol} warning: {e}")
        return None, None


# ================= MAIN ORCHESTRATOR =================
def run_update():
    if DATA_FILE.exists():
        data = json.loads(DATA_FILE.read_text(encoding="utf-8"))
    else:
        data = {"futures": {}, "fx": {}, "macro": {}, "dailyHistory": [], "curveSources": {}, "cornReturns": {}}

    now_utc = datetime.now(timezone.utc)
    curve_sources = data.setdefault("curveSources", {})
    updated_keys = []

    # 1. Barchart Futures (XSRF -> Playwright)
    bc_results = fetch_barchart_via_xsrf(BARCHART_MARKETS)
    for k in bc_results:
        curve_sources[k] = "Barchart"

    missing_pw = [m for m in BARCHART_MARKETS if m["key"] not in bc_results]
    if missing_pw:
        pw_results = fetch_barchart_via_playwright(missing_pw)
        for k, v in pw_results.items():
            bc_results[k] = v
            curve_sources[k] = "Barchart"

    for mkt in BARCHART_MARKETS:
        k = mkt["key"]
        if k in bc_results and len(bc_results[k]) >= 2:
            data["futures"][k] = {
                "label": mkt["label"],
                "currency": mkt["currency"],
                "barchartRoot": mkt["root"],
                "contracts": bc_results[k],
            }
            updated_keys.append(k)

    # 2. AHDB Futures Fallback
    ahdb_needed = {"iceWheat", "matifWheat", "matifOsr"} - set(updated_keys)
    ahdb = {}
    if ahdb_needed:
        print(f"[fallback] Trying AHDB futures for: {sorted(ahdb_needed)}")
        ahdb = fetch_ahdb_fallback(ahdb_needed)
        for key, label, currency, _bounds in AHDB_SECTIONS:
            if key in ahdb_needed and key in ahdb and len(ahdb[key]) >= 2:
                data["futures"][key] = {"label": label, "currency": currency, "contracts": ahdb[key]}
                curve_sources[key] = "AHDB Fallback"
                updated_keys.append(key)

    # 3. Sugar Yahoo fallback
    if "iceSugar" not in updated_keys:
        raw_sugar, raw_chg = fetch_yahoo_quote("SB=F")
        if raw_sugar and 10 <= raw_sugar <= 45:
            white_eq = round(raw_sugar * 22.0462 + 95.0, 2)
            white_chg = round((raw_chg or 0.0) * 22.0462, 2)
            existing_sugar = data["futures"].get("iceSugar", {}).get("contracts", [])
            if existing_sugar:
                delta = white_eq - existing_sugar[0]["p"]
                for idx, c in enumerate(existing_sugar):
                    c["p"] = round(c["p"] + delta * (1.0 - idx * 0.1), 2)
                    if idx == 0:
                        c["chg"] = white_chg
                curve_sources["iceSugar"] = "Yahoo SB=F Est."
                updated_keys.append("iceSugar")

    # 4. AHDB Weekly Corn Returns (Real UK Ex-Farm Wheat & Barley)
    cr = fetch_ahdb_corn_returns()
    cr_updated = False
    if cr and cr.get("ukSpot"):
        data["cornReturns"] = cr
        cr_updated = True

    # 5. FX & Macro
    fx = fetch_frankfurter_fx()
    if fx:
        data["fx"] = fx
    brent_p, _ = fetch_yahoo_quote("BZ=F")
    if brent_p:
        data.setdefault("macro", {})["brentUsd"] = brent_p
    cbot_p = ahdb.get("_cbotWheatCents") or fetch_yahoo_quote("ZW=F")[0]
    if cbot_p:
        data.setdefault("macro", {})["cbotWheatCents"] = cbot_p

    # 6. Persist & append daily history
    if updated_keys or cr_updated:
        data["updatedAt"] = now_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        data["autoSynced"] = True
        used_sources = sorted({curve_sources.get(k, "Auto") for k in updated_keys})
        if cr_updated and "AHDB Corn Returns" not in used_sources:
            used_sources.append("Corn Returns")
        src_tag = " + ".join(used_sources) if used_sources else "Auto Sync"
        data["sourceLabel"] = f"{src_tag} • {now_utc.strftime('%d %b %H:%M')} UTC"

        day_label = now_utc.strftime("%d %b")
        cr_spot = data.get("cornReturns", {}).get("ukSpot", {})
        fw_near = data["futures"]["iceWheat"]["contracts"][0]["p"] - 6.0
        osr_eur = data["futures"]["matifOsr"]["contracts"][0]["p"]
        gbp_eur = data.get("fx", {}).get("gbpEur", 1.1965)

        fw_val = cr_spot.get("feedWheat", {}).get("price") or round(fw_near, 1)
        mw_val = cr_spot.get("millingWheat", {}).get("price") or round(fw_near + 34.0, 1)
        fb_val = cr_spot.get("feedBarley", {}).get("price") or round(fw_near - 24.0, 1)
        mb_val = cr_spot.get("maltingBarley", {}).get("price") or round(fb_val + 28.0, 1)
        osr_val = round(osr_eur / gbp_eur - 12.0, 1)

        hist = data.setdefault("dailyHistory", [])
        entry = {"d": day_label, "fw": round(fw_val, 1), "mw": round(mw_val, 1), "fb": round(fb_val, 1), "mb": round(mb_val, 1), "osr": osr_val}
        if hist and hist[-1].get("d") == day_label:
            hist[-1] = entry
        else:
            hist.append(entry)
        data["dailyHistory"] = hist[-90:]

        DATA_FILE.write_text(json.dumps(data, indent=2) + "\n", encoding="utf-8")
        print(f"[OK] Updated futures={updated_keys}, cornReturns={cr_updated} at {data['updatedAt']}")
    else:
        print("[WARN] No fresh data fetched; kept existing data/prices.json intact.")


def run_self_test():
    # Test 1: Barchart JSON payload
    sample_bc = {
        "data": [
            {"symbol": "LWY00", "contractName": "Cash", "lastPrice": "195.00", "priceChange": "0.00"},
            {"symbol": "LWK27", "contractName": "May '27", "lastPrice": "207.75", "priceChange": "+0.25", "raw": {"symbol": "LWK27", "lastPrice": 207.75, "priceChange": 0.25}},
            {"symbol": "LWN27", "contractName": "Jul '27", "lastPrice": "210.25s", "priceChange": "unch"},
        ]
    }
    lw = parse_barchart_api_payload(sample_bc, (90, 450))
    assert lw == [{"m": "May-27", "p": 207.75, "chg": 0.25}, {"m": "Jul-27", "p": 210.25, "chg": 0.0}]

    # Test 2: Barchart Sugar DOM fallback
    sw = parse_barchart_rendered_text("SWH27 (Mar '27) 509.00s +4.10 SWK27 (May '27) 503.80s unch", "SW", (220, 1200))
    assert len(sw) == 2 and sw[0]["p"] == 509.0

    # Test 3: AHDB Futures HTML fallback
    ah = parse_ahdb_text(clean_text_from_html("<h3>UK (ICE) Feed Wheat</h3><table><tr><td>Jan-27</td><td>202.00 (+0.50)</td></tr><tr><td>May-27</td><td>207.50 (+0.50)</td></tr></table>"))
    assert len(ah["iceWheat"]) == 2 and ah["iceWheat"][0]["p"] == 202.0

    # Test 4: AHDB Corn Returns Excel — Tidy Format (with 2 weeks + regions)
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "Weekly Data"
    ws1.append(["Week End Date", "Region", "Delivery Period", "Commodity", "Average Price (£/t)", "Volume (tonnes)"])
    ws1.append(["02/12/2026", "United Kingdom", "Current", "Feed & Other Wheat", 199.70, 14500])
    ws1.append(["02/12/2026", "United Kingdom", "Current", "Bread Milling Wheat", 231.00, 5200])
    ws1.append(["02/12/2026", "United Kingdom", "Current", "Feed & Other Barley", 177.50, 8100])
    ws1.append(["02/12/2026", "United Kingdom", "Current", "Premium Malting Barley", 200.50, 2900])
    ws1.append(["09/12/2026", "United Kingdom", "Current", "Feed & Other Wheat", 198.50, 16200])
    ws1.append(["09/12/2026", "United Kingdom", "Current", "Bread Milling Wheat", 230.20, 6100])
    ws1.append(["09/12/2026", "United Kingdom", "Current", "Feed & Other Barley", 178.00, 9400])
    ws1.append(["09/12/2026", "United Kingdom", "Current", "Premium Malting Barley", 199.50, 3150])
    ws1.append(["09/12/2026", "United Kingdom", "Current", "Other Malting Barley", 186.00, 1100])
    ws1.append(["09/12/2026", "East Midlands",  "Current", "Feed & Other Barley", 177.20, 1800])
    ws1.append(["09/12/2026", "Scotland",       "Current", "Feed & Other Barley", 175.00, 2100])
    buf1 = io.BytesIO()
    wb1.save(buf1)
    cr1 = parse_corn_returns_xlsx(buf1.getvalue())
    assert cr1["weekEnding"] == "2026-12-09"
    assert cr1["ukSpot"]["feedBarley"] == {"price": 178.0, "chg": 0.5, "tonnes": 9400}
    assert cr1["ukSpot"]["maltingBarley"] == {"price": 199.5, "chg": -1.0, "tonnes": 3150}
    assert cr1["ukSpot"]["millingWheat"]["price"] == 230.2
    assert cr1["regional"]["Scotland"]["feedBarley"] == 175.0

    # Test 5: AHDB Corn Returns Excel — Summary Matrix Format
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.append(["AHDB Corn Returns Summary — Week ending 09/12/2026"])
    ws2.append(["", "Spot (£/t)", "Jan-27 (£/t)", "Volume (t)"])
    ws2.append(["Bread Milling Wheat", 229.80, 232.00, 4800])
    ws2.append(["Feed & Other Wheat", 197.40, 200.10, 15200])
    ws2.append(["Premium Malting Barley", 201.00, 203.00, 2500])
    ws2.append(["Feed & Other Barley", 176.90, 179.00, 7900])
    buf2 = io.BytesIO()
    wb2.save(buf2)
    cr2 = parse_corn_returns_xlsx(buf2.getvalue())
    assert cr2["weekEnding"] == "2026-12-09"
    assert cr2["ukSpot"]["feedBarley"]["price"] == 176.9
    assert cr2["ukSpot"]["maltingBarley"]["price"] == 201.0

    print("ALL 5 PARSER SELF-TESTS PASSED!")


if __name__ == "__main__":
    if "--test" in sys.argv:
        run_self_test()
    else:
        run_update()
