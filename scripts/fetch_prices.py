#!/usr/bin/env python3
"""
FieldDesk UK — Automated Free Daily Futures & FX Fetcher (v2: Barchart + AHDB Fallback)
Runs inside GitHub Actions on a schedule and updates data/prices.json.

Sources (in priority order):
  1. Barchart.com delayed/EOD futures for all 4 UK arable benchmarks:
       - LW*0  -> UK (ICE) Feed Wheat (£/t)
       - ML*0  -> Paris (Euronext) Milling Wheat (€/t)
       - XR*0  -> Paris (Euronext) Rapeseed (€/t)
       - SW*0  -> ICE White Sugar #5 ($/t)
     Uses lightweight requests.Session + XSRF-TOKEN first, then Playwright
     network response interception + DOM fallback if blocked by JS challenge.
  2. AHDB (ahdb.org.uk/futuresPrices) automatic fallback for Wheat & OSR if
     Barchart returns 403/rate-limits a cloud IP.
  3. Frankfurter API for live GBP/EUR & GBP/USD reference rates.
  4. Yahoo Finance public chart endpoint for Brent Crude (BZ=F), CBOT Wheat (ZW=F),
     and Raw Sugar (SB=F) backup.

Personal farm use only.
"""

from __future__ import annotations

import json
import re
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import unquote

try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    requests = None
    BeautifulSoup = None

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
    {
        "key": "iceWheat",
        "root": "LW",
        "label": "UK (ICE) Feed Wheat",
        "currency": "GBP",
        "bounds": (90.0, 450.0),
    },
    {
        "key": "matifWheat",
        "root": "ML",
        "label": "Paris (Euronext) Milling Wheat",
        "currency": "EUR",
        "bounds": (110.0, 500.0),
    },
    {
        "key": "matifOsr",
        "root": "XR",
        "label": "Paris (Euronext) Rapeseed",
        "currency": "EUR",
        "bounds": (250.0, 950.0),
    },
    {
        "key": "iceSugar",
        "root": "SW",
        "label": "ICE White Sugar #5",
        "currency": "USD",
        "bounds": (220.0, 1200.0),
    },
]

# Standard futures month letter codes
FUTURES_MONTH_CODE = {
    "F": "Jan", "G": "Feb", "H": "Mar", "J": "Apr",
    "K": "May", "M": "Jun", "N": "Jul", "Q": "Aug",
    "U": "Sep", "V": "Oct", "X": "Nov", "Z": "Dec",
}

AHDB_URLS = [
    "https://ahdb.org.uk/futuresPrices",
    "https://ahdb.org.uk/cereals-oilseeds-markets",
]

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


def parse_float_clean(val):
    """Parse Barchart numeric strings like '514.40s', '+4.10', 'unch', 'N/A', 207.75."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().lower()
    if s in ("", "n/a", "na", "-", "--"):
        return None
    if s == "unch":
        return 0.0
    # Strip settlement 's', commas, currency symbols, unicode minus
    s = s.replace(",", "").replace("−", "-").replace("£", "").replace("€", "").replace("$", "")
    s = re.sub(r"[a-z]+$", "", s).strip()
    try:
        return float(s)
    except ValueError:
        return None


def decode_contract_month(symbol: str, contract_name: str = "") -> str | None:
    """
    Convert Barchart symbol (e.g. 'LWK27', 'SWH27') or contractName ("May '27")
    into standardised 'May-27' label. Returns None for Cash ('Y00') or continuous ('*0').
    """
    sym = (symbol or "").strip().upper()
    name = (contract_name or "").strip()

    if "*" in sym or sym.endswith("Y00") or "cash" in name.lower():
        return None

    # First try symbol pattern: <ROOT><MONTH_LETTER><2-DIGIT-YEAR>
    m_sym = re.match(r"^[A-Z]{1,4}([FGHJKMNQUVXZ])(\d{2})$", sym)
    if m_sym:
        mon = FUTURES_MONTH_CODE.get(m_sym.group(1))
        yr = m_sym.group(2)
        if mon:
            return f"{mon}-{yr}"

    # Fallback: parse contractName like "Feed Wheat May '27" or "May 27"
    m_name = re.search(
        r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[\s\-']+?(\d{2})\b",
        name,
        re.IGNORECASE,
    )
    if m_name:
        return f"{m_name.group(1).capitalize()[:3]}-{m_name.group(2)}"

    return None


def parse_barchart_api_payload(payload: dict, bounds: tuple[float, float]) -> list[dict]:
    """Parse Barchart /proxies/core-api/v1/quotes/get JSON into clean contract list."""
    rows = payload.get("data") if isinstance(payload, dict) else None
    if not isinstance(rows, list):
        return []

    lo, hi = bounds
    contracts = []
    seen = set()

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
        if chg is None:
            chg = 0.0

        seen.add(month_lbl)
        contracts.append({
            "m": month_lbl,
            "p": round(price, 2),
            "chg": round(chg, 2),
        })

    return contracts[:8]


def parse_barchart_rendered_text(text: str, root: str, bounds: tuple[float, float]) -> list[dict]:
    """Fallback parser for rendered Barchart table text if API interception misses."""
    lo, hi = bounds
    contracts = []
    seen = set()

    # Match rows containing symbols like LWK27 (May '27) followed by Last Price & Change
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


# ================= BARCHART TIER 1: LIGHTWEIGHT XSRF SESSION =================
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
                print(f"[barchart-xsrf] No XSRF-TOKEN cookie for {root}")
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
                else:
                    print(f"[barchart-xsrf] {root} returned <2 contracts")
            else:
                print(f"[barchart-xsrf] API HTTP {r_api.status_code} for {root}")
            time.sleep(1.0)
        except Exception as e:
            print(f"[barchart-xsrf] Warning on {root}: {e}")

    return results


# ================= BARCHART TIER 2: PLAYWRIGHT INTERCEPT + DOM =================
def fetch_barchart_via_playwright(markets: list[dict]) -> dict:
    results = {}
    if not markets:
        return results
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("[barchart-pw] Playwright not installed; skipping.")
        return results

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(
                headless=True,
                args=["--disable-blink-features=AutomationControlled"],
            )
            context = browser.new_context(
                user_agent=HEADERS["User-Agent"],
                locale="en-GB",
                viewport={"width": 1366, "height": 900},
            )
            page = context.new_page()

            for mkt in markets:
                root = mkt["root"]
                page_url = f"https://www.barchart.com/futures/quotes/{root}*0/futures-prices"
                captured_payloads = []

                def on_response(resp):
                    try:
                        if "proxies/core-api/v1/quotes/get" in resp.url and resp.status == 200:
                            captured_payloads.append(resp.json())
                    except Exception:
                        pass

                page.on("response", on_response)
                try:
                    page.goto(page_url, wait_until="domcontentloaded", timeout=40000)
                    page.wait_for_timeout(5000)

                    # 1) Check intercepted JSON API payloads first
                    best = []
                    for payload in captured_payloads:
                        parsed = parse_barchart_api_payload(payload, mkt["bounds"])
                        if len(parsed) > len(best):
                            best = parsed

                    # 2) Fallback: extract rendered text (including open shadow roots)
                    if len(best) < 2:
                        rendered_text = page.evaluate("""() => {
                            function collectText(node) {
                                let out = '';
                                if (!node) return out;
                                if (node.shadowRoot) out += ' ' + collectText(node.shadowRoot);
                                if (node.nodeType === Node.TEXT_NODE) out += ' ' + node.textContent;
                                for (const ch of (node.childNodes || [])) out += ' ' + collectText(ch);
                                return out;
                            }
                            return collectText(document.body);
                        }""")
                        best = parse_barchart_rendered_text(
                            re.sub(r"\s+", " ", rendered_text),
                            root,
                            mkt["bounds"],
                        )

                    if len(best) >= 2:
                        results[mkt["key"]] = best
                        print(f"[barchart-pw] {root} OK -> {len(best)} contracts (front {best[0]['m']}: {best[0]['p']})")
                    else:
                        print(f"[barchart-pw] {root} yielded <2 contracts")
                except Exception as e:
                    print(f"[barchart-pw] Warning on {root}: {e}")
                finally:
                    page.remove_listener("response", on_response)
                time.sleep(1.5)

            browser.close()
    except Exception as e:
        print(f"[barchart-pw] Browser error: {e}")

    return results


# ================= AHDB TIER 3: AUTOMATIC FALLBACK =================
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
        text,
        re.IGNORECASE,
    )
    if lu:
        parsed["_ahdbUpdated"] = lu.group(1).strip()

    lower_text = text.lower()
    marker_positions = []
    for m in STOP_MARKERS:
        idx = 0
        ml = m.lower()
        while True:
            pos = lower_text.find(ml, idx)
            if pos == -1:
                break
            marker_positions.append((pos, m))
            idx = pos + len(ml)
    marker_positions.sort(key=lambda x: x[0])

    for key, heading, _currency, (lo, hi) in AHDB_SECTIONS:
        hl = heading.lower()
        best_contracts = []
        for pos, marker in marker_positions:
            if marker.lower() != hl:
                continue
            start = pos + len(heading)
            end = min(len(text), start + 1800)
            for nxt_pos, nxt_marker in marker_positions:
                if nxt_pos > start and nxt_marker.lower() != hl:
                    end = min(end, nxt_pos)
                    break
            chunk = text[start:end]

            contracts = []
            seen_months = set()
            for match in CONTRACT_RE.finditer(chunk):
                mon = match.group(1).capitalize()[:3]
                yr = match.group(2)
                label = f"{mon}-{yr}"
                price = float(match.group(3))
                if not (lo <= price <= hi) or label in seen_months:
                    continue
                seen_months.add(label)
                raw_chg = match.group(4)
                chg = parse_float_clean(raw_chg) or 0.0
                contracts.append({"m": label, "p": round(price, 2), "chg": round(chg, 2)})

            if len(contracts) > len(best_contracts):
                best_contracts = contracts[:8]

        if best_contracts:
            parsed[key] = best_contracts

    cme_idx = lower_text.find("chicago (cme) milling wheat")
    if cme_idx != -1:
        m = CONTRACT_RE.search(text[cme_idx : cme_idx + 500])
        if m:
            val = float(m.group(3))
            if 300 <= val <= 1400:
                parsed["_cbotWheatCents"] = round(val, 2)

    return parsed


def fetch_ahdb_fallback(missing_keys: set[str]) -> dict:
    if not missing_keys or requests is None:
        return {}
    best = {}
    for url in AHDB_URLS:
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

    # Playwright fallback on AHDB if still missing
    still = missing_keys - set(best.keys())
    if still:
        try:
            from playwright.sync_api import sync_playwright
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                page = browser.new_page(user_agent=HEADERS["User-Agent"], locale="en-GB")
                for url in AHDB_URLS:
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


# ================= FX & MACRO QUOTES =================
def fetch_frankfurter_fx() -> dict:
    if requests is None:
        return {}
    try:
        r = requests.get(
            "https://api.frankfurter.dev/v2/rates?base=GBP&quotes=EUR,USD",
            timeout=15,
        )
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
        data = {"futures": {}, "fx": {}, "macro": {}, "dailyHistory": [], "curveSources": {}}

    now_utc = datetime.now(timezone.utc)
    curve_sources = data.setdefault("curveSources", {})
    updated_keys = []

    # Step 1: Barchart Tier 1 (fast XSRF API)
    bc_results = fetch_barchart_via_xsrf(BARCHART_MARKETS)
    for k in bc_results:
        curve_sources[k] = "Barchart"

    # Step 2: Barchart Tier 2 (Playwright for any missing markets)
    missing_for_pw = [m for m in BARCHART_MARKETS if m["key"] not in bc_results]
    if missing_for_pw:
        pw_results = fetch_barchart_via_playwright(missing_for_pw)
        for k, v in pw_results.items():
            bc_results[k] = v
            curve_sources[k] = "Barchart"

    # Apply Barchart curves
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

    # Step 3: AHDB Automatic Fallback for any missing Wheat/OSR curves
    ahdb_needed = {"iceWheat", "matifWheat", "matifOsr"} - set(updated_keys)
    ahdb = {}
    if ahdb_needed:
        print(f"[fallback] Trying AHDB for missing curves: {sorted(ahdb_needed)}")
        ahdb = fetch_ahdb_fallback(ahdb_needed)
        for key, label, currency, _bounds in AHDB_SECTIONS:
            if key in ahdb_needed and key in ahdb and len(ahdb[key]) >= 2:
                data["futures"][key] = {
                    "label": label,
                    "currency": currency,
                    "contracts": ahdb[key],
                }
                curve_sources[key] = "AHDB Fallback"
                updated_keys.append(key)

    # Step 4: Sugar Yahoo fallback if Barchart SW*0 was blocked
    if "iceSugar" not in updated_keys:
        raw_sugar_cents, raw_sugar_chg = fetch_yahoo_quote("SB=F")
        if raw_sugar_cents and 10 <= raw_sugar_cents <= 45:
            white_eq = round(raw_sugar_cents * 22.0462 + 95.0, 2)
            white_chg = round((raw_sugar_chg or 0.0) * 22.0462, 2)
            existing_sugar = data["futures"].get("iceSugar", {}).get("contracts", [])
            if existing_sugar:
                delta = white_eq - existing_sugar[0]["p"]
                for idx, c in enumerate(existing_sugar):
                    c["p"] = round(c["p"] + delta * (1.0 - idx * 0.1), 2)
                    if idx == 0:
                        c["chg"] = white_chg
                curve_sources["iceSugar"] = "Yahoo SB=F Est."
                updated_keys.append("iceSugar")

    # Step 5: FX & Macro Quotes
    fx = fetch_frankfurter_fx()
    if fx:
        data["fx"] = fx

    brent_p, _ = fetch_yahoo_quote("BZ=F")
    if brent_p:
        data.setdefault("macro", {})["brentUsd"] = brent_p

    cbot_p = ahdb.get("_cbotWheatCents")
    if not cbot_p:
        cbot_p, _ = fetch_yahoo_quote("ZW=F")
    if cbot_p:
        data.setdefault("macro", {})["cbotWheatCents"] = cbot_p

    # Step 6: Save if any futures curve updated
    if updated_keys:
        data["updatedAt"] = now_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        data["autoSynced"] = True

        used_sources = sorted({curve_sources.get(k, "Auto") for k in updated_keys})
        src_tag = " + ".join(used_sources)
        data["sourceLabel"] = f"{src_tag} • {now_utc.strftime('%d %b %H:%M')} UTC"

        day_label = now_utc.strftime("%d %b")
        fw_near = data["futures"]["iceWheat"]["contracts"][0]["p"] - 6.0
        osr_eur = data["futures"]["matifOsr"]["contracts"][0]["p"]
        gbp_eur = data.get("fx", {}).get("gbpEur", 1.1965)
        osr_gbp = round(osr_eur / gbp_eur - 12.0, 1)

        hist = data.setdefault("dailyHistory", [])
        entry = {
            "d": day_label,
            "fw": round(fw_near, 1),
            "mw": round(fw_near + 34.0, 1),
            "osr": osr_gbp,
            "mb": round(fw_near + 4.0, 1),
        }
        if hist and hist[-1].get("d") == day_label:
            hist[-1] = entry
        else:
            hist.append(entry)
        data["dailyHistory"] = hist[-90:]

        DATA_FILE.write_text(json.dumps(data, indent=2) + "\n", encoding="utf-8")
        print(f"[OK] Updated {updated_keys} via [{src_tag}] at {data['updatedAt']}")
    else:
        print("[WARN] Neither Barchart nor AHDB returned fresh curves; kept existing data/prices.json intact.")


def run_self_test():
    # Test 1: Barchart core-api JSON payload parsing (raw + formatted settlement 's' + cash filtering)
    sample_bc_json = {
        "data": [
            {"symbol": "LWY00", "contractName": "Cash", "lastPrice": "195.00", "priceChange": "0.00"},
            {"symbol": "LWK27", "contractName": "May '27", "lastPrice": "207.75", "priceChange": "+0.25", "raw": {"symbol": "LWK27", "lastPrice": 207.75, "priceChange": 0.25}},
            {"symbol": "LWN27", "contractName": "Jul '27", "lastPrice": "210.25s", "priceChange": "unch"},
            {"symbol": "LWX27", "contractName": "Nov '27", "lastPrice": "212.50s", "priceChange": "-0.75"},
        ]
    }
    lw = parse_barchart_api_payload(sample_bc_json, (90, 450))
    assert len(lw) == 3
    assert lw[0] == {"m": "May-27", "p": 207.75, "chg": 0.25}
    assert lw[1] == {"m": "Jul-27", "p": 210.25, "chg": 0.0}
    assert lw[2] == {"m": "Nov-27", "p": 212.5, "chg": -0.75}

    # Test 2: Barchart Sugar #5 DOM text fallback
    sample_dom = "SWH27 (Mar '27) 509.00s +4.10 SWK27 (May '27) 503.80s +3.40 SWQ27 (Aug '27) 498.50s unch"
    sw = parse_barchart_rendered_text(sample_dom, "SW", (220, 1200))
    assert len(sw) == 3
    assert sw[0] == {"m": "Mar-27", "p": 509.0, "chg": 4.1}
    assert sw[2] == {"m": "Aug-27", "p": 498.5, "chg": 0.0}

    # Test 3: AHDB HTML fallback parsing
    sample_ahdb = """
    <html><body>
      <p>Last updated: 07:40 AM, Thursday 17th December 2026</p>
      <h3>UK (ICE) Feed Wheat</h3>
      <table><tr><td>Jan-27</td><td>201.50 (-1.00)</td></tr><tr><td>May-27</td><td>207.00 (-1.00)</td></tr></table>
      <h3>Paris (Euronext) Rapeseed</h3>
      <table><tr><td>Feb-27</td><td>508.25 (+11.50)</td></tr><tr><td>May-27</td><td>513.00 (+10.25)</td></tr></table>
    </body></html>
    """
    ah = parse_ahdb_text(clean_text_from_html(sample_ahdb))
    assert len(ah["iceWheat"]) == 2 and ah["iceWheat"][1]["p"] == 207.0
    assert len(ah["matifOsr"]) == 2 and ah["matifOsr"][0]["chg"] == 11.5
    print("ALL 3 PARSER SELF-TESTS PASSED!")


if __name__ == "__main__":
    if "--test" in sys.argv:
        run_self_test()
    else:
        run_update()
