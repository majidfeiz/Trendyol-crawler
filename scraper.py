"""
Trendyol Brand Scraper - v2
===========================
Improvements over trendyol_scraper.py:
  - Parallel detail fetching (ThreadPoolExecutor)
  - Resume support: re-running picks up where it left off
  - Incremental save: products.jsonl appended per product; Excel rebuilt per brand
  - Exponential backoff on 429/403/5xx
  - Auto Selenium fallback for brands that Cloudflare blocks (Milla, Man)

Install:
    pip install requests beautifulsoup4 openpyxl
    # Optional, only for Milla/Man:
    pip install selenium webdriver-manager

Run:
    python scraper.py               # scrape everything (resumes if state.json exists)
    python scraper.py --reset       # ignore previous state and start fresh
    python scraper.py --brand Nike  # just one brand
    python scraper.py --limit 5     # cap products per brand (testing)
"""

import argparse
import ast
import json
import logging
import os
import random
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
logger = logging.getLogger("scraper")


# NOTE on Trendyol Milla (b101476) and Trendyol Man (b103500):
# These brand IDs still exist in Trendyol's database but the brands themselves are
# effectively discontinued. Their pages have 0 matching products, so Trendyol applies
# its "RECOMMENDED_BRAND" search strategy and returns ~49k products from OTHER brands
# (DeFacto, Lovelyİstanbul, Tudors, ...). They're not on Trendyol's homepage nav,
# trendyolmilla.com is a parked domain, and search for "trendyolmilla" yields no brand
# hits. There is no successor brand ID to point at — those brands are gone.
#
# Both are disabled below. Uncomment them if you want Trendyol's recommendation results
# from those pages (and run with Selenium installed).
BRANDS = [
    # {"name": "Trendyol Milla", "url": "https://www.trendyol.com/trendyolmilla-x-b101476", "needs_selenium": True},
    # {"name": "Trendyol Man",   "url": "https://www.trendyol.com/trendyol-man-x-b103500",   "needs_selenium": True},
    {"name": "Nike",           "url": "https://www.trendyol.com/nike-x-b44"},
    {"name": "Koton",          "url": "https://www.trendyol.com/koton-x-b38"},
    {"name": "Bershka",        "url": "https://www.trendyol.com/bershka-x-b486"},
    {"name": "Mango",          "url": "https://www.trendyol.com/mango-x-b41"},
    {"name": "Slazenger",      "url": "https://www.trendyol.com/slazenger-x-b310"},
    {"name": "Kinetix",        "url": "https://www.trendyol.com/kinetix-x-b454"},
]

CONCURRENCY = 5             # parallel detail fetches per brand
PAGE_DELAY = 0.4            # seconds between listing pages
RETRY_MAX = 3               # per-request retries on 403/429/5xx
RETRY_BACKOFF = 1.5         # base seconds (doubles each attempt + jitter)
LISTING_RETRY_BACKOFF = 4.0 # listing pages get longer waits (they're rarer)
REQUEST_TIMEOUT = 20
EXCEL_REBUILD_EVERY_N_PAGES = 10  # also rebuild Excel mid-brand so partial results are visible

OUT_DIR = Path(os.environ.get("OUT_DIR", Path(__file__).resolve().parent))
EXCEL_FILE = OUT_DIR / "trendyol_products.xlsx"
STATE_FILE = OUT_DIR / "state.json"
JSONL_FILE = OUT_DIR / "products.jsonl"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Referer": "https://www.trendyol.com/",
    "Cookie": "countryCode=TR; language=tr; storefrontId=1; platform=web",
}


# ----------------------------- state / persistence -----------------------------

def load_state() -> dict:
    if STATE_FILE.exists():
        try:
            return json.loads(STATE_FILE.read_text())
        except json.JSONDecodeError:
            logger.warning("state.json is corrupt, starting fresh")
    return {"completed_brands": [], "current_brand": None, "next_page": 1}


def save_state(state: dict) -> None:
    tmp = STATE_FILE.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(state, indent=2, ensure_ascii=False))
    tmp.replace(STATE_FILE)


def load_existing_product_ids() -> set[str]:
    """Return product IDs already saved (so we can skip them on resume)."""
    seen: set[str] = set()
    if not JSONL_FILE.exists():
        return seen
    with JSONL_FILE.open("r", encoding="utf-8") as f:
        for line in f:
            try:
                pid = json.loads(line).get("product_id")
                if pid:
                    seen.add(str(pid))
            except json.JSONDecodeError:
                continue
    return seen


def append_product(p: dict) -> None:
    with JSONL_FILE.open("a", encoding="utf-8") as f:
        f.write(json.dumps(p, ensure_ascii=False) + "\n")


def reset_state() -> None:
    for f in (STATE_FILE, JSONL_FILE, EXCEL_FILE):
        if f.exists():
            f.unlink()
            logger.info("removed %s", f.name)


# ----------------------------- HTTP helpers -----------------------------

class BlockedError(Exception):
    """Raised when Trendyol returns 403 in a way that indicates the URL needs Selenium."""


def fetch_with_backoff(session: requests.Session, url: str,
                       max_retries: int = RETRY_MAX,
                       base_delay: float = RETRY_BACKOFF) -> requests.Response | None:
    """GET with exponential backoff. Returns None if all retries fail."""
    for attempt in range(max_retries):
        try:
            r = session.get(url, timeout=REQUEST_TIMEOUT)
        except requests.RequestException as e:
            logger.warning("net error %s (attempt %d): %s", url[:80], attempt + 1, e)
            time.sleep(base_delay * (2 ** attempt) + random.random())
            continue
        if r.status_code == 200:
            return r
        if r.status_code == 403:
            # 403 means Cloudflare blocked us. Retrying won't usually help, but try once with a small delay.
            if attempt == 0:
                time.sleep(base_delay + random.random())
                continue
            raise BlockedError(f"403 for {url}")
        if r.status_code in (404, 410):
            return r
        if r.status_code in (429, 500, 502, 503, 504):
            wait = base_delay * (2 ** attempt) + random.random() * 2
            logger.info("status %d, retrying in %.1fs (%s)", r.status_code, wait, url[:80])
            time.sleep(wait)
            continue
        logger.warning("unexpected status %d for %s", r.status_code, url[:80])
        return r
    return None


# ----------------------------- URL + parsing -----------------------------

def build_page_url(base_url: str, page: int) -> str:
    parts = urlsplit(base_url)
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query["pi"] = str(page)
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(query), parts.fragment))


def absolute_trendyol_url(url: str) -> str:
    if not url:
        return ""
    return f"https://www.trendyol.com{url}" if url.startswith("/") else url


def normalize_image_url(url: str) -> str:
    if not url:
        return ""
    if url.startswith("//"):
        return f"https:{url}"
    if url.startswith("http"):
        return url
    return f"https://cdn.dsmcdn.com{url}"


def extract_product_id(url: str) -> str:
    m = re.search(r"-p-(\d+)", url)
    return m.group(1) if m else ""


def normalize_sizes(value) -> str:
    """Trendyol returns sizes as lists, stringified lists, or pipe-joined strings.
    Always emit a clean ' | '-joined unique string."""
    if not value:
        return ""
    items = value if isinstance(value, list) else [value]
    flat: list[str] = []
    for raw in items:
        s = str(raw).strip()
        if not s:
            continue
        # Listing API often embeds a stringified python list like "['XS', 'S']"
        if s.startswith("[") and s.endswith("]"):
            try:
                inner = ast.literal_eval(s)
                if isinstance(inner, (list, tuple)):
                    for x in inner:
                        x = str(x).strip()
                        if x:
                            flat.append(x)
                    continue
            except (ValueError, SyntaxError):
                pass
        # split pipe-joined strings
        for piece in s.split("|"):
            piece = piece.strip()
            if piece:
                flat.append(piece)
    return " | ".join(dict.fromkeys(flat))


def get_price_text(price) -> str:
    if not isinstance(price, dict):
        return ""
    for key in ("salePrice", "discountedPriceText", "currentText", "originalPriceText", "sellingPrice"):
        v = price.get(key)
        if isinstance(v, str) and v:
            return v if "TL" in v else f"{v} TL"
        if isinstance(v, dict) and v.get("text"):
            return v["text"]
    return ""


def extract_window_json(html: str, prop: str) -> dict | None:
    pat = rf'window\["{re.escape(prop)}"\]\s*=\s*(\{{.*?\}})\s*</script>'
    m = re.search(pat, html, re.DOTALL)
    if not m:
        return None
    try:
        return json.loads(m.group(1))
    except json.JSONDecodeError:
        return None


def product_from_listing(item: dict, brand_name: str) -> dict:
    product_url = absolute_trendyol_url(item.get("url", ""))
    price = item.get("singlePrice") or item.get("recommendedRetailPrice") or item.get("price") or {}
    images = [normalize_image_url(i) for i in item.get("images", []) if i]
    image_url = normalize_image_url(item.get("image", "")) or (images[0] if images else "")
    return {
        "brand": item.get("brand") or brand_name,
        "name": item.get("name") or item.get("title") or "",
        "product_id": str(item.get("contentId") or item.get("id") or extract_product_id(product_url)),
        "product_url": product_url,
        "price": get_price_text(price),
        "image_url": image_url,
        "all_images": "\n".join(dict.fromkeys(images[:8])),
        "sizes": normalize_sizes(item.get("variantValue", "")),
        "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def parse_listing(html: str, brand_name: str) -> list[dict]:
    data = extract_window_json(html, "__single-search-result__PROPS")
    if not data:
        return []
    products = data.get("data", {}).get("products", [])
    if not isinstance(products, list):
        return []
    return [product_from_listing(p, brand_name) for p in products if isinstance(p, dict)]


def extract_detail(html: str) -> tuple[list[str], list[str]]:
    sizes, images = [], []

    for script in BeautifulSoup(html, "html.parser").find_all("script", attrs={"type": "application/ld+json"}):
        try:
            data = json.loads(script.get_text(strip=True))
        except json.JSONDecodeError:
            continue
        if data.get("@type") not in ("Product", "ProductGroup"):
            continue
        img_data = data.get("image", {})
        raw = img_data.get("contentUrl", []) if isinstance(img_data, dict) else img_data
        if isinstance(raw, str):
            raw = [raw]
        for img in raw or []:
            u = normalize_image_url(img)
            if u:
                images.append(u)
        variants = data.get("hasVariant", [])
        if isinstance(variants, dict):
            variants = [variants]
        for v in variants or []:
            avail = str(v.get("offers", {}).get("availability", ""))
            size = v.get("size")
            if size and "OutOfStock" not in avail:
                sizes.append(str(size))

    for m in re.finditer(r'"variants"\s*:\s*(\[[\s\S]*?\])\s*,\s*"?', html):
        try:
            variants = json.loads(m.group(1))
        except json.JSONDecodeError:
            continue
        for v in variants:
            if not v.get("sellable", True) or not v.get("inStock", True):
                continue
            for attr in v.get("attributes", []):
                if attr.get("attributeType") == "Size" or attr.get("attributeName") in ("Beden", "Size"):
                    val = attr.get("attributeValue") or attr.get("attributeBeautifiedValue")
                    if val:
                        sizes.append(val)

    for val in re.findall(r'"attributeType"\s*:\s*"Size"\s*,\s*"attributeValue"\s*:\s*"([^"]+)"', html):
        sizes.append(val)

    return list(dict.fromkeys(sizes)), list(dict.fromkeys(images))


def fetch_detail(session: requests.Session, product_url: str) -> dict:
    """Fetch sizes + full image list for a product. Always returns a dict (never raises)."""
    try:
        r = fetch_with_backoff(session, product_url)
    except BlockedError:
        return {"sizes": "", "images": ""}
    if r is None or r.status_code != 200:
        return {"sizes": "", "images": ""}
    sizes, images = extract_detail(r.text)
    return {
        "sizes": normalize_sizes(sizes),
        "images": "\n".join(dict.fromkeys(images[:8])),
    }


# ----------------------------- per-brand scrape -----------------------------

def scrape_brand_requests(brand: dict, state: dict, seen_ids: set[str], limit: int = 0) -> int:
    """Scrape one brand using requests + parallel detail fetches. Returns # new products saved."""
    name = brand["name"]
    session = requests.Session()
    session.headers.update(HEADERS)
    try:
        session.get("https://www.trendyol.com/", timeout=REQUEST_TIMEOUT)  # warm cookies
    except requests.RequestException:
        pass

    saved = 0
    page = state.get("next_page", 1)
    state["current_brand"] = name

    with ThreadPoolExecutor(max_workers=CONCURRENCY) as pool:
        while True:
            if limit and saved >= limit:
                break

            url = build_page_url(brand["url"], page)
            try:
                r = fetch_with_backoff(session, url, base_delay=LISTING_RETRY_BACKOFF)
            except BlockedError:
                if page == 1:
                    raise  # bubble up so caller can fall back to Selenium
                logger.warning("[%s] page %d blocked, stopping brand", name, page)
                break

            if r is None or r.status_code != 200:
                logger.info("[%s] page %d: end (status=%s)", name, page,
                            r.status_code if r is not None else "no-response")
                break

            listing = parse_listing(r.text, name)
            if not listing:
                logger.info("[%s] page %d: no products, end of catalog", name, page)
                break

            new_items = [p for p in listing if p["product_id"] and p["product_id"] not in seen_ids]
            if limit:
                remaining = limit - saved
                new_items = new_items[:remaining]
            logger.info("[%s] page %d: %d products (%d new)", name, page, len(listing), len(new_items))

            if new_items:
                futures = {pool.submit(fetch_detail, session, p["product_url"]): p for p in new_items}
                for fut in as_completed(futures):
                    p = futures[fut]
                    try:
                        det = fut.result()
                    except Exception as e:
                        logger.debug("detail failed for %s: %s", p["product_url"], e)
                        det = {"sizes": "", "images": ""}
                    if det["sizes"]:
                        p["sizes"] = det["sizes"]
                    if det["images"]:
                        p["all_images"] = det["images"]
                        if not p["image_url"]:
                            p["image_url"] = det["images"].split("\n")[0]
                    append_product(p)
                    seen_ids.add(p["product_id"])
                    saved += 1

            page += 1
            state["next_page"] = page
            save_state(state)
            if page % EXCEL_REBUILD_EVERY_N_PAGES == 0:
                rebuild_excel()
            time.sleep(PAGE_DELAY)

    return saved


def scrape_brand_selenium(brand: dict, state: dict, seen_ids: set[str], limit: int = 0) -> int:
    """Selenium fallback for brands that 403 over HTTP. Lazy-imports selenium."""
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.common.exceptions import TimeoutException, JavascriptException
        from webdriver_manager.chrome import ChromeDriverManager
    except ImportError:
        logger.error("[%s] selenium not installed; skipping. Run: pip install selenium webdriver-manager",
                     brand["name"])
        return 0

    name = brand["name"]
    opts = Options()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("user-agent=" + HEADERS["User-Agent"])
    opts.add_experimental_option("prefs", {"intl.accept_languages": "tr-TR,tr,en-US,en"})
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opts)
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

    # Also use requests for detail pages (they don't 403). Cookies don't need to match.
    session = requests.Session()
    session.headers.update(HEADERS)

    def read_listing_via_js() -> list[dict]:
        """Trendyol sets window['__single-search-result__PROPS'] via JS after page load
        on the /sr/ search pages, so we can't regex the static HTML. Pull it from JS."""
        try:
            data = driver.execute_script(
                "return window['__single-search-result__PROPS'] || null"
            )
        except JavascriptException:
            return []
        if not data:
            return []
        products = data.get("data", {}).get("products", [])
        if not isinstance(products, list):
            return []
        return [product_from_listing(p, name) for p in products if isinstance(p, dict)]

    saved = 0
    page = state.get("next_page", 1)
    state["current_brand"] = name

    try:
        driver.get("https://www.trendyol.com/")
        time.sleep(2)

        with ThreadPoolExecutor(max_workers=CONCURRENCY) as pool:
            while True:
                if limit and saved >= limit:
                    break
                url = build_page_url(brand["url"], page)
                driver.get(url)
                # Wait until the JS-injected props are set OR product cards render.
                try:
                    WebDriverWait(driver, 20).until(
                        lambda d: d.execute_script(
                            "return !!(window['__single-search-result__PROPS'] && "
                            "window['__single-search-result__PROPS'].data && "
                            "window['__single-search-result__PROPS'].data.products)"
                        )
                    )
                except TimeoutException:
                    logger.info("[%s] page %d: timeout waiting for product data", name, page)
                    break

                listing = read_listing_via_js()
                if not listing:
                    logger.info("[%s] page %d: no products, end", name, page)
                    break

                new_items = [p for p in listing if p["product_id"] and p["product_id"] not in seen_ids]
                if limit:
                    new_items = new_items[: limit - saved]
                logger.info("[%s] page %d: %d products (%d new)", name, page, len(listing), len(new_items))

                if new_items:
                    futures = {pool.submit(fetch_detail, session, p["product_url"]): p for p in new_items}
                    for fut in as_completed(futures):
                        p = futures[fut]
                        try:
                            det = fut.result()
                        except Exception:
                            det = {"sizes": "", "images": ""}
                        if det["sizes"]:
                            p["sizes"] = det["sizes"]
                        if det["images"]:
                            p["all_images"] = det["images"]
                            if not p["image_url"]:
                                p["image_url"] = det["images"].split("\n")[0]
                        append_product(p)
                        seen_ids.add(p["product_id"])
                        saved += 1

                page += 1
                state["next_page"] = page
                save_state(state)
                if page % EXCEL_REBUILD_EVERY_N_PAGES == 0:
                    rebuild_excel()
                time.sleep(PAGE_DELAY)
    finally:
        driver.quit()

    return saved


# ----------------------------- Excel rebuild -----------------------------

def rebuild_excel() -> None:
    """Read products.jsonl and write a formatted Excel file."""
    if not JSONL_FILE.exists():
        logger.warning("no products.jsonl yet, nothing to write")
        return

    products: list[dict] = []
    seen: set[str] = set()
    with JSONL_FILE.open("r", encoding="utf-8") as f:
        for line in f:
            try:
                p = json.loads(line)
            except json.JSONDecodeError:
                continue
            pid = str(p.get("product_id", ""))
            if pid and pid in seen:
                continue
            if pid:
                seen.add(pid)
            products.append(p)

    wb = Workbook()
    ws = wb.active
    ws.title = "Products"

    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", start_color="1A3C5E")
    cell_font = Font(name="Arial", size=10)
    alt_fill = PatternFill("solid", start_color="EBF3FC")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["Brand", "Product Name", "Product ID", "Price", "Available Sizes",
               "Product URL", "Main Image URL", "All Images", "Last Updated"]
    widths = [15, 40, 15, 15, 30, 60, 60, 80, 20]

    ws.row_dimensions[1].height = 30
    for c, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font, cell.fill, cell.alignment, cell.border = header_font, header_fill, center, border
        ws.column_dimensions[get_column_letter(c)].width = w

    for r, p in enumerate(products, 2):
        row = [p.get("brand", ""), p.get("name", ""), p.get("product_id", ""),
               p.get("price", ""), p.get("sizes", ""), p.get("product_url", ""),
               p.get("image_url", ""), p.get("all_images", ""), p.get("last_updated", "")]
        ws.row_dimensions[r].height = 20
        fill = alt_fill if r % 2 == 0 else None
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border = cell_font, border
            if fill:
                cell.fill = fill
            cell.alignment = left if c in (6, 7, 8) else center

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "Update Summary"
    ws2["A1"].font = Font(name="Arial", bold=True, size=14, color="1A3C5E")
    ws2["A2"] = f"Run date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws2["A3"] = f"Total products: {len(products)}"
    ws2["A5"], ws2["B5"] = "Brand", "Product Count"
    ws2["A5"].font = ws2["B5"].font = Font(bold=True)
    counts: dict[str, int] = {}
    for p in products:
        counts[p.get("brand", "")] = counts.get(p.get("brand", ""), 0) + 1
    for i, (b, n) in enumerate(sorted(counts.items()), 6):
        ws2[f"A{i}"], ws2[f"B{i}"] = b, n
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 15

    wb.save(EXCEL_FILE)
    logger.info("wrote %s (%d products)", EXCEL_FILE.name, len(products))


# ----------------------------- main -----------------------------

def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--reset", action="store_true", help="ignore state.json and start fresh")
    ap.add_argument("--brand", help="only scrape one brand by name")
    ap.add_argument("--limit", type=int, default=0, help="max products per brand (0 = no limit)")
    ap.add_argument("--no-selenium", action="store_true", help="skip Selenium fallback brands")
    args = ap.parse_args()

    if args.reset:
        reset_state()

    state = load_state()
    seen_ids = load_existing_product_ids()

    brands = BRANDS
    if args.brand:
        brands = [b for b in BRANDS if b["name"].lower() == args.brand.lower()]
        if not brands:
            logger.error("no brand named %r", args.brand)
            return 2

    logger.info("=" * 60)
    logger.info("Trendyol scraper starting (already have %d products)", len(seen_ids))
    logger.info("=" * 60)

    for brand in brands:
        if brand["name"] in state.get("completed_brands", []):
            logger.info("[%s] already completed, skipping", brand["name"])
            continue

        # If switching to a new brand, reset page counter
        if state.get("current_brand") != brand["name"]:
            state["current_brand"] = brand["name"]
            state["next_page"] = 1
            save_state(state)

        logger.info(">>> brand: %s (starting page %d)", brand["name"], state.get("next_page", 1))
        try:
            if brand.get("needs_selenium"):
                if args.no_selenium:
                    logger.info("[%s] skipped (--no-selenium)", brand["name"])
                    continue
                saved = scrape_brand_selenium(brand, state, seen_ids, args.limit)
            else:
                try:
                    saved = scrape_brand_requests(brand, state, seen_ids, args.limit)
                except BlockedError:
                    logger.warning("[%s] HTTP blocked, falling back to Selenium", brand["name"])
                    if args.no_selenium:
                        continue
                    state["next_page"] = 1
                    save_state(state)
                    saved = scrape_brand_selenium(brand, state, seen_ids, args.limit)
        except KeyboardInterrupt:
            logger.warning("interrupted, saving and exiting")
            rebuild_excel()
            return 130
        except Exception:
            logger.exception("[%s] unexpected error, moving on", brand["name"])
            continue

        logger.info("[%s] DONE: %d new products this run", brand["name"], saved)
        state.setdefault("completed_brands", []).append(brand["name"])
        state["current_brand"] = None
        state["next_page"] = 1
        save_state(state)
        rebuild_excel()  # refresh Excel after every brand

    rebuild_excel()
    logger.info("ALL DONE. %d total products in %s", len(load_existing_product_ids()), EXCEL_FILE.name)
    return 0


if __name__ == "__main__":
    sys.exit(main())
