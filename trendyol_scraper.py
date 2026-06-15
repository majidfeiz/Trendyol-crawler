"""
Trendyol Brand Product Scraper
================================
Collects product data from selected Trendyol brands and saves it to Excel.

Install:
    pip install selenium openpyxl requests beautifulsoup4 webdriver-manager

Run:
    python trendyol_scraper.py
"""

import time
import json
import re
import os
import logging
from datetime import datetime
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
logger = logging.getLogger(__name__)

# Brand page URLs.
BRANDS = [
    {
        "name": "Trendyol Milla",
        "url": "https://www.trendyol.com/trendyolmilla-x-b101476",
    },
    {
        "name": "Trendyol Man",
        "url": "https://www.trendyol.com/trendyol-man-x-b103500",
    },
    {
        "name": "Nike",
        "url": "https://www.trendyol.com/nike-x-b44",
    },
    {
        "name": "Koton",
        "url": "https://www.trendyol.com/koton-x-b38",
    },
    {
        "name": "Bershka",
        "url": "https://www.trendyol.com/bershka-x-b486",
    },
    {
        "name": "Mango",
        "url": "https://www.trendyol.com/mango-x-b41",
    },
    {
        "name": "Slazenger",
        "url": "https://www.trendyol.com/slazenger-x-b310",
    },
    {
        "name": "Kinetix",
        "url": "https://www.trendyol.com/kinetix-x-b454",
    },
]

MAX_PRODUCTS_PER_BRAND = 0    # 0 = no limit
OUTPUT_FILE = "trendyol_products.xlsx"
DELAY_BETWEEN_REQUESTS = 2    # seconds


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Referer": "https://www.trendyol.com/",
    "Cookie": "countryCode=TR; language=tr; storefrontId=1; platform=web",
}


def extract_product_id(url: str) -> str:
    """Extract the product id from a Trendyol URL."""
    match = re.search(r"-p-(\d+)", url)
    return match.group(1) if match else ""


def build_page_url(base_url: str, page: int) -> str:
    """Set the pi query parameter without breaking URLs that have no query string."""
    parts = urlsplit(base_url)
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query["pi"] = str(page)
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(query), parts.fragment))


def absolute_trendyol_url(url: str) -> str:
    if not url:
        return ""
    return f"https://www.trendyol.com{url}" if url.startswith("/") else url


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


def normalize_image_url(url: str) -> str:
    if not url:
        return ""
    if url.startswith("//"):
        return f"https:{url}"
    if url.startswith("http"):
        return url
    return f"https://cdn.dsmcdn.com{url}"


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
    name = item.get("name") or item.get("title") or ""
    brand = item.get("brand") or brand_name

    return {
        "brand": brand,
        "name": name,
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


def fetch_page(url: str, session: requests.Session) -> BeautifulSoup | None:
    """Download and parse a page."""
    try:
        resp = session.get(url, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        soup._raw_html = resp.text
        return soup
    except requests.RequestException as e:
        logger.warning("Failed to fetch %s: %s", url, e)
        return None


def parse_product_listing(soup: BeautifulSoup, brand_name: str) -> list[dict]:
    """Extract products from a brand listing page."""
    html = getattr(soup, "_raw_html", str(soup))
    json_products = parse_listing_json(html, brand_name)
    if json_products:
        return json_products

    products = []
    product_cards = soup.select("div.p-card-wrppr, div[data-id]")
    
    for card in product_cards:
        try:
            link_tag = card.select_one("a[href*='-p-']")
            if not link_tag:
                continue
            href = link_tag.get("href", "")
            product_url = absolute_trendyol_url(href)
            product_id = extract_product_id(product_url)

            name_tag = card.select_one("span.prdct-desc-cntnr-name, h3.prdct-name, .product-description-name")
            name = name_tag.get_text(strip=True) if name_tag else ""

            price_tag = card.select_one("div.prc-box-dscntd, span.prc-dsc, .discounted-price, .prc-slg")
            if not price_tag:
                price_tag = card.select_one("div.prc-box-sllng, .selling-price")
            price = price_tag.get_text(strip=True) if price_tag else ""

            img_tag = card.select_one("img.p-card-img, img[src*='cdn.dsmcdn']")
            image_url = ""
            if img_tag:
                image_url = normalize_image_url(img_tag.get("src") or img_tag.get("data-src") or "")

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
        except Exception as e:
            logger.debug("Failed to parse product card: %s", e)
            continue

    return products


def extract_detail_json(html: str) -> tuple[list[str], list[str]]:
    sizes = []
    images = []

    for script in BeautifulSoup(html, "html.parser").find_all("script", attrs={"type": "application/ld+json"}):
        try:
            data = json.loads(script.get_text(strip=True))
        except json.JSONDecodeError:
            continue

        if data.get("@type") not in ("Product", "ProductGroup"):
            continue

        image_data = data.get("image", {})
        if isinstance(image_data, dict):
            raw_images = image_data.get("contentUrl", [])
        else:
            raw_images = image_data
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


def fetch_product_details(product_url: str, session: requests.Session) -> dict:
    """Fetch available sizes and full image list from the product detail page."""
    soup = fetch_page(product_url, session)
    if not soup:
        return {"sizes": "", "images": ""}

    html = getattr(soup, "_raw_html", str(soup))
    sizes, images = extract_detail_json(html)

    size_elements = soup.select(
        "div.size-variant-wrapper button, "
        "li.size-item, "
        "div.sp-itm, "
        "button[class*='size'], "
        "div[class*='size-variant'] div[class*='selected'], "
        "div.variants button"
    )
    for el in size_elements:
        size_text = el.get_text(strip=True)
        is_disabled = (
            "disabled" in el.get("class", []) or
            el.get("disabled") is not None or
            "disabled" in str(el.get("class", ""))
        )
        if size_text and not is_disabled:
            sizes.append(size_text)

    scripts = soup.find_all("script", string=re.compile(r"window\.__PRODUCT_DETAIL_APP_INITIAL_STATE__"))
    for script in scripts:
        try:
            text = script.string
            json_str = re.search(r"window\.__PRODUCT_DETAIL_APP_INITIAL_STATE__\s*=\s*(\{.*\});?\s*$", text, re.DOTALL)
            if json_str:
                data = json.loads(json_str.group(1))
                product = data.get("product", {})
                
                variants = product.get("allVariants", []) or product.get("variants", [])
                for v in variants:
                    attrs = v.get("attributeList", [])
                    for attr in attrs:
                        if attr.get("typeId") == 2:
                            val = attr.get("value", "")
                            in_stock = v.get("stock", 0)
                            if val and in_stock:
                                sizes.append(val)
                
                for img in product.get("images", []):
                    img_url = img if isinstance(img, str) else img.get("url", "")
                    if img_url:
                        images.append(normalize_image_url(img_url))
        except Exception:
            pass

    if not images:
        for img in soup.select("div.product-slide img, img[src*='cdn.dsmcdn'], div.gallery img"):
            src = normalize_image_url(img.get("src") or img.get("data-src") or "")
            if src and src not in images:
                images.append(src)

    return {
        "sizes": " | ".join(dict.fromkeys(sizes)),
        "images": "\n".join(dict.fromkeys(images[:8])),
    }


def scrape_brand(brand: dict, session: requests.Session) -> list[dict]:
    """Scrape all products for a brand."""
    logger.info("Fetching brand: %s", brand["name"])
    all_products = []
    page = 1

    while MAX_PRODUCTS_PER_BRAND == 0 or len(all_products) < MAX_PRODUCTS_PER_BRAND:
        url = build_page_url(brand["url"], page)
        soup = fetch_page(url, session)
        if not soup:
            break

        products = parse_product_listing(soup, brand["name"])
        if not products:
            logger.info("   Page %s has no products or reached the end.", page)
            break

        logger.info("   Page %s: found %s products", page, len(products))

        for p in products:
            if MAX_PRODUCTS_PER_BRAND != 0 and len(all_products) >= MAX_PRODUCTS_PER_BRAND:
                break
            if p["product_url"] and p["product_id"]:
                logger.info("   Details: %s...", p["name"][:40])
                details = fetch_product_details(p["product_url"], session)
                if details["sizes"]:
                    p["sizes"] = details["sizes"]
                if details["images"] and not p["image_url"]:
                    p["image_url"] = details["images"].split("\n")[0]
                if details["images"]:
                    p["all_images"] = details["images"]
                all_products.append(p)
                time.sleep(DELAY_BETWEEN_REQUESTS)

        page += 1
        time.sleep(DELAY_BETWEEN_REQUESTS)

    logger.info("   %s: collected %s products", brand["name"], len(all_products))
    return all_products


def save_to_excel(all_products: list[dict], filename: str):
    """Save data to a formatted Excel file."""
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
    col_widths = [15, 40, 15, 15, 30, 60, 60, 80, 20]

    ws.row_dimensions[1].height = 30
    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for row_idx, p in enumerate(all_products, start=2):
        is_alt = row_idx % 2 == 0
        fill = alt_fill if is_alt else None

        row_data = [
            p.get("brand", ""),
            p.get("name", ""),
            p.get("product_id", ""),
            p.get("price", ""),
            p.get("sizes", ""),
            p.get("product_url", ""),
            p.get("image_url", ""),
            p.get("all_images", ""),
            p.get("last_updated", ""),
        ]

        ws.row_dimensions[row_idx].height = 20
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = cell_font
            cell.border = border
            if fill:
                cell.fill = fill
            if col_idx in (6, 7, 8):
                cell.alignment = left
            else:
                cell.alignment = center

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    ws2 = wb.create_sheet("Summary")
    ws2.title = "Summary"
    ws2["A1"] = "Update Summary"
    ws2["A1"].font = Font(name="Arial", bold=True, size=14, color="1A3C5E")
    ws2["A2"] = f"Run date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws2["A3"] = f"Total products: {len(all_products)}"

    brands_summary = {}
    for p in all_products:
        brands_summary[p["brand"]] = brands_summary.get(p["brand"], 0) + 1

    ws2["A5"] = "Brand"
    ws2["B5"] = "Product Count"
    ws2["A5"].font = Font(bold=True)
    ws2["B5"].font = Font(bold=True)

    for i, (brand, count) in enumerate(brands_summary.items(), start=6):
        ws2[f"A{i}"] = brand
        ws2[f"B{i}"] = count

    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 15

    wb.save(filename)
    logger.info("Excel file saved: %s", filename)


def main():
    logger.info("=" * 60)
    logger.info("Trendyol Brand Scraper started")
    logger.info("Run date: %s", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    logger.info("=" * 60)

    session = requests.Session()
    session.headers.update(HEADERS)

    all_products = []

    for brand in BRANDS:
        try:
            products = scrape_brand(brand, session)
            all_products.extend(products)
        except Exception as e:
            logger.error("Failed to scrape brand %s: %s", brand["name"], e)
        time.sleep(3)

    if all_products:
        save_to_excel(all_products, OUTPUT_FILE)
        logger.info("Done. Saved %s products from %s brands.", len(all_products), len(BRANDS))
        logger.info("File: %s", OUTPUT_FILE)
    else:
        logger.warning("No products found. Trendyol may have blocked the request.")
        logger.warning("Try the Selenium version with a real browser.")


if __name__ == "__main__":
    main()
