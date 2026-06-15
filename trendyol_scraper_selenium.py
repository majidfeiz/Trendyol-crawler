"""
Trendyol Brand Scraper - Selenium version
=========================================
Uses a real browser for cases where Trendyol blocks simple HTTP requests.

Install:
    pip install selenium webdriver-manager openpyxl

Run:
    python trendyol_scraper_selenium.py
"""

import time
import json
import re
import os
import logging
from datetime import datetime
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
logger = logging.getLogger(__name__)

# Brand page URLs.
BRANDS = [
    {"name": "Trendyol Milla", "url": "https://www.trendyol.com/trendyolmilla-x-b101476"},
    {"name": "Trendyol Man",   "url": "https://www.trendyol.com/trendyol-man-x-b103500"},
    {"name": "Nike",           "url": "https://www.trendyol.com/nike-x-b44"},
    {"name": "Koton",          "url": "https://www.trendyol.com/koton-x-b38"},
    {"name": "Bershka",        "url": "https://www.trendyol.com/bershka-x-b486"},
    {"name": "Mango",          "url": "https://www.trendyol.com/mango-x-b41"},
    {"name": "Slazenger",      "url": "https://www.trendyol.com/slazenger-x-b310"},
    {"name": "Kinetix",        "url": "https://www.trendyol.com/kinetix-x-b454"},
]

MAX_PRODUCTS_PER_BRAND = 0    # 0 = no limit
OUTPUT_FILE = "trendyol_products.xlsx"
HEADLESS = True   # Set to False to see the browser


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


def get_price_text(price: dict | None) -> str:
    if not isinstance(price, dict):
        return ""
    for key in ("salePrice", "discountedPriceText", "currentText", "originalPriceText", "sellingPrice"):
        value = price.get(key)
        if isinstance(value, str) and value:
            return value if "TL" in value else f"{value} TL"
        if isinstance(value, dict):
            text = value.get("text")
            if text:
                return text
    return ""


def extract_window_json(html: str, prop_name: str) -> dict | None:
    pattern = rf'window\["{re.escape(prop_name)}"\]\s*=\s*(\{{.*?\}})\s*</script>'
    match = re.search(pattern, html, re.DOTALL)
    if not match:
        return None
    try:
        return json.loads(match.group(1))
    except json.JSONDecodeError as exc:
        logger.debug("Could not parse %s JSON: %s", prop_name, exc)
        return None


def product_from_listing_json(item: dict, brand_name: str) -> dict:
    product_url = absolute_trendyol_url(item.get("url", ""))
    price = item.get("singlePrice") or item.get("recommendedRetailPrice") or item.get("price") or {}
    images = [normalize_image_url(img) for img in item.get("images", []) if img]
    image_url = normalize_image_url(item.get("image", "")) or (images[0] if images else "")

    return {
        "brand": item.get("brand") or brand_name,
        "name": item.get("name") or item.get("title") or "",
        "product_id": str(item.get("contentId") or item.get("id") or extract_product_id(product_url)),
        "product_url": product_url,
        "price": get_price_text(price),
        "image_url": image_url,
        "all_images": "\n".join(dict.fromkeys(images[:8])),
        "sizes": item.get("variantValue", ""),
        "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def parse_listing_json(html: str, brand_name: str) -> list[dict]:
    data = extract_window_json(html, "__single-search-result__PROPS")
    if not data:
        return []
    products = data.get("data", {}).get("products", [])
    if not isinstance(products, list):
        return []
    return [product_from_listing_json(item, brand_name) for item in products if isinstance(item, dict)]


def extract_detail_json(html: str) -> tuple[list[str], list[str]]:
    sizes = []
    images = []

    for match in re.finditer(r'<script[^>]*type=["\']application/ld\+json["\'][^>]*>(.*?)</script>', html, re.S | re.I):
        try:
            data = json.loads(match.group(1).strip())
        except json.JSONDecodeError:
            continue
        if data.get("@type") not in ("Product", "ProductGroup"):
            continue

        image_data = data.get("image", {})
        raw_images = image_data.get("contentUrl", []) if isinstance(image_data, dict) else image_data
        if isinstance(raw_images, str):
            raw_images = [raw_images]
        for img in raw_images or []:
            image_url = normalize_image_url(img)
            if image_url:
                images.append(image_url)

        variants = data.get("hasVariant", [])
        if isinstance(variants, dict):
            variants = [variants]
        for variant in variants or []:
            availability = str(variant.get("offers", {}).get("availability", ""))
            size = variant.get("size")
            if size and "OutOfStock" not in availability:
                sizes.append(str(size))

    for match in re.finditer(r'"variants"\s*:\s*(\[[\s\S]*?\])\s*,\s*"?', html):
        try:
            variants = json.loads(match.group(1))
        except json.JSONDecodeError:
            continue
        for variant in variants:
            if not variant.get("sellable", True) or not variant.get("inStock", True):
                continue
            for attr in variant.get("attributes", []):
                if attr.get("attributeType") == "Size" or attr.get("attributeName") in ("Beden", "Size"):
                    value = attr.get("attributeValue") or attr.get("attributeBeautifiedValue")
                    if value:
                        sizes.append(value)

    for value in re.findall(r'"attributeType"\s*:\s*"Size"\s*,\s*"attributeValue"\s*:\s*"([^"]+)"', html):
        sizes.append(value)

    return list(dict.fromkeys(sizes)), list(dict.fromkeys(images))


def create_driver() -> webdriver.Chrome:
    options = Options()
    if HEADLESS:
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    options.add_experimental_option("prefs", {"intl.accept_languages": "tr-TR,tr,en-US,en"})
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
    driver.get("https://www.trendyol.com/")
    for name, value in {
        "countryCode": "TR",
        "language": "tr",
        "storefrontId": "1",
        "platform": "web",
    }.items():
        driver.add_cookie({"name": name, "value": value, "domain": ".trendyol.com", "path": "/"})
    return driver


def extract_product_id(url: str) -> str:
    match = re.search(r"-p-(\d+)", url)
    return match.group(1) if match else ""


def scroll_and_load(driver: webdriver.Chrome, scroll_times: int = 5):
    """Scroll the page so lazy-loaded products render."""
    for _ in range(scroll_times):
        driver.execute_script("window.scrollBy(0, 800);")
        time.sleep(0.8)
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(0.5)


def scrape_listing_page(driver: webdriver.Chrome, url: str, brand_name: str) -> list[dict]:
    """Scrape one listing page."""
    driver.get(url)
    try:
        WebDriverWait(driver, 15).until(
            lambda d: "__single-search-result__PROPS" in d.page_source
            or len(d.find_elements(By.CSS_SELECTOR, "div.p-card-wrppr, div[class*='product-card']")) > 0
        )
    except TimeoutException:
        logger.warning("   Timeout while loading page: %s", url)
        return []

    scroll_and_load(driver)

    products = parse_listing_json(driver.page_source, brand_name)
    if products:
        return products

    products = []
    cards = driver.find_elements(By.CSS_SELECTOR, "div.p-card-wrppr")

    for card in cards:
        try:
            link = card.find_element(By.CSS_SELECTOR, "a[href*='-p-']")
            href = link.get_attribute("href") or ""
            product_url = absolute_trendyol_url(href)
            product_id = extract_product_id(product_url)

            try:
                name = card.find_element(By.CSS_SELECTOR, "span.prdct-desc-cntnr-name").text.strip()
            except NoSuchElementException:
                name = ""

            try:
                price = card.find_element(By.CSS_SELECTOR, "div.prc-box-dscntd, div.prc-box-sllng").text.strip()
            except NoSuchElementException:
                price = ""

            try:
                img = card.find_element(By.CSS_SELECTOR, "img.p-card-img")
                image_url = normalize_image_url(img.get_attribute("src") or img.get_attribute("data-src") or "")
            except NoSuchElementException:
                image_url = ""

            if product_id:
                products.append({
                    "brand": brand_name,
                    "name": name,
                    "product_id": product_id,
                    "product_url": product_url,
                    "price": price,
                    "image_url": image_url,
                    "all_images": "",
                    "sizes": "",
                    "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M"),
                })
        except Exception:
            continue

    return products


def scrape_product_detail(driver: webdriver.Chrome, product_url: str) -> dict:
    """Fetch available sizes and full image list from the product detail page."""
    driver.get(product_url)
    try:
        WebDriverWait(driver, 12).until(
            lambda d: "application/ld+json" in d.page_source
            or len(d.find_elements(By.CSS_SELECTOR, "div.product-detail-container, div[class*='product-detail']")) > 0
        )
    except TimeoutException:
        return {"sizes": "", "images": ""}

    time.sleep(1.5)

    sizes, images = extract_detail_json(driver.page_source)

    size_selectors = [
        "div.size-variant-wrapper button:not([disabled])",
        "div.sp-itm:not(.so)",       # so = out of stock
        "button[class*='size']:not([disabled])",
        "div[class*='variant'] button:not([disabled])",
    ]
    for sel in size_selectors:
        els = driver.find_elements(By.CSS_SELECTOR, sel)
        if els:
            for el in els:
                t = el.text.strip()
                if t:
                    sizes.append(t)
            break

    try:
        state_json = driver.execute_script(
            "return JSON.stringify(window.__PRODUCT_DETAIL_APP_INITIAL_STATE__ || {})"
        )
        if state_json:
            data = json.loads(state_json)
            product = data.get("product", {})
            raw_images = product.get("images", [])
            for img in raw_images:
                url = img if isinstance(img, str) else img.get("url", "")
                if url:
                    if not url.startswith("http"):
                        url = f"https://cdn.dsmcdn.com{url}"
                    images.append(url)

            if not sizes:
                for v in product.get("allVariants", []):
                    for attr in v.get("attributeList", []):
                        if attr.get("typeId") == 2 and v.get("stock", 0) > 0:
                            val = attr.get("value", "")
                            if val:
                                sizes.append(val)
    except Exception:
        pass

    if not images:
        img_els = driver.find_elements(By.CSS_SELECTOR, "div.product-slide img, div.gallery-modal img")
        for img_el in img_els:
            src = img_el.get_attribute("src") or ""
            if "cdn.dsmcdn.com" in src and src not in images:
                images.append(src)

    return {
        "sizes": " | ".join(dict.fromkeys(sizes)),
        "images": "\n".join(images[:8]),
    }


def save_to_excel(all_products: list[dict], filename: str):
    if os.path.exists(filename):
        wb = load_workbook(filename)
        if "Products" in wb.sheetnames:
            del wb["Products"]
        ws = wb.create_sheet("Products", 0)
    else:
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

    headers = [
        "Brand", "Product Name", "Product ID",
        "Price", "Available Sizes",
        "Product URL", "Main Image URL",
        "All Images", "Last Updated"
    ]
    col_widths = [15, 40, 15, 15, 35, 60, 60, 80, 20]

    ws.row_dimensions[1].height = 30
    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for row_idx, p in enumerate(all_products, start=2):
        row_data = [
            p.get("brand", ""), p.get("name", ""), p.get("product_id", ""),
            p.get("price", ""), p.get("sizes", ""), p.get("product_url", ""),
            p.get("image_url", ""), p.get("all_images", ""), p.get("last_updated", ""),
        ]
        ws.row_dimensions[row_idx].height = 20
        fill = alt_fill if row_idx % 2 == 0 else None
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = cell_font
            cell.border = border
            if fill:
                cell.fill = fill
            cell.alignment = left if col_idx in (6, 7, 8) else center

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "Update Summary"
    ws2["A1"].font = Font(name="Arial", bold=True, size=14, color="1A3C5E")
    ws2["A2"] = f"Run date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws2["A3"] = f"Total products: {len(all_products)}"
    ws2["A5"] = "Brand"
    ws2["B5"] = "Product Count"
    ws2["A5"].font = Font(bold=True)
    ws2["B5"].font = Font(bold=True)

    brands_summary = {}
    for p in all_products:
        brands_summary[p["brand"]] = brands_summary.get(p["brand"], 0) + 1
    for i, (brand, count) in enumerate(brands_summary.items(), start=6):
        ws2[f"A{i}"] = brand
        ws2[f"B{i}"] = count

    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 15

    wb.save(filename)
    logger.info("Excel file saved: %s", filename)


def main():
    logger.info("=" * 60)
    logger.info("Trendyol Selenium Scraper started")
    logger.info("Run date: %s", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    logger.info("=" * 60)

    driver = create_driver()
    all_products = []

    try:
        for brand in BRANDS:
            logger.info("Brand: %s", brand["name"])
            brand_products = []
            page = 1

            while MAX_PRODUCTS_PER_BRAND == 0 or len(brand_products) < MAX_PRODUCTS_PER_BRAND:
                url = build_page_url(brand["url"], page)
                products = scrape_listing_page(driver, url, brand["name"])
                if not products:
                    break

                logger.info("   Page %s: %s products", page, len(products))
                for p in products:
                    if MAX_PRODUCTS_PER_BRAND != 0 and len(brand_products) >= MAX_PRODUCTS_PER_BRAND:
                        break
                    logger.info("   Details: %s...", p["name"][:35])
                    details = scrape_product_detail(driver, p["product_url"])
                    if details["sizes"]:
                        p["sizes"] = details["sizes"]
                    if details["images"]:
                        p["all_images"] = details["images"]
                        if not p["image_url"]:
                            p["image_url"] = details["images"].split("\n")[0]
                    brand_products.append(p)
                    time.sleep(1.5)

                page += 1
                time.sleep(2)

            logger.info("   %s: %s products", brand["name"], len(brand_products))
            all_products.extend(brand_products)
            time.sleep(3)

    finally:
        driver.quit()

    if all_products:
        save_to_excel(all_products, OUTPUT_FILE)
        logger.info("Done. Saved %s products to %s", len(all_products), OUTPUT_FILE)
    else:
        logger.warning("No products found.")


if __name__ == "__main__":
    main()
