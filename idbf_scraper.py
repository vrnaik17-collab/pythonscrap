"""
Scraper for bangalore.idbf.in
Extracts: Business Name, Address, Phone Number
Saves to: idbf_businesses.csv and idbf_businesses.xlsx

USAGE:
  pip install requests beautifulsoup4 pandas openpyxl
  python idbf_scraper.py

CONFIGURATION:
  - Set CATEGORY_SLUGS to the category pages you want to scrape
  - Adjust MAX_PAGES per category as needed
  - DELAY controls pause between requests (be polite to the server)
"""

import time
import random
import csv
import re
import requests
from bs4 import BeautifulSoup
import pandas as pd
from datetime import datetime

# ─── CONFIGURATION ────────────────────────────────────────────────────────────

BASE_URL = "https://bangalore.idbf.in"

# Add or remove category slugs as needed
# Find these from the site's category listing URLs e.g. /restaurants, /hotels
CATEGORY_SLUGS = [
    "restaurants",
    "hotels",
    "hospitals",
    "schools",
    "computer-shops",
    "electrical-shops",
    "plumber",
    "tailors",
    "gym",
    "beauty-parlour",
    # Add more categories here...
]

MAX_PAGES = 10          # Max pages to scrape per category (each page ~20 listings)
DELAY_MIN = 2.0         # Min seconds between requests
DELAY_MAX = 4.5         # Max seconds between requests
OUTPUT_CSV   = "idbf_businesses.csv"
OUTPUT_EXCEL = "idbf_businesses.xlsx"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Referer": "https://bangalore.idbf.in/",
}

# ─── HELPERS ──────────────────────────────────────────────────────────────────

def get_page(url: str, retries: int = 3) -> BeautifulSoup | None:
    """Fetch a URL and return parsed BeautifulSoup, or None on failure."""
    for attempt in range(retries):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=15)
            if resp.status_code == 200:
                return BeautifulSoup(resp.text, "html.parser")
            elif resp.status_code == 404:
                return None          # Page doesn't exist
            else:
                print(f"  [!] HTTP {resp.status_code} for {url}")
        except requests.RequestException as e:
            print(f"  [!] Request error ({attempt+1}/{retries}): {e}")
        time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))
    return None


def clean(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


# ─── LISTING PAGE PARSER ──────────────────────────────────────────────────────

def get_business_links_from_listing(soup: BeautifulSoup) -> list[str]:
    """
    Extract individual business page URLs from a category listing page.
    Adjust selectors if site structure differs.
    """
    links = []
    # Try common patterns for directory listing links
    for a in soup.select("a[href]"):
        href = a["href"]
        # Business pages typically look like /bangalore/XXXXXX/business-name
        # or /XXXXXXX/business-name
        if re.search(r"/\d{5,}/", href):
            full = href if href.startswith("http") else BASE_URL + href
            if full not in links:
                links.append(full)
    return links


def has_next_page(soup: BeautifulSoup, current_page: int) -> bool:
    """Check if a next page link exists on the listing page."""
    next_links = soup.select("a.next, a[rel='next'], .pagination a")
    for a in next_links:
        if "next" in (a.get("rel") or "") or "next" in (a.get("class") or []):
            return True
        if a.get_text(strip=True).lower() in ("next", "»", ">"):
            return True
    return False


# ─── DETAIL PAGE PARSER ───────────────────────────────────────────────────────

def parse_business_page(soup: BeautifulSoup, url: str, category: str) -> dict:
    """
    Extract name, address, and phone from a single business detail page.
    Tries multiple selector strategies to handle layout variations.
    """
    data = {
        "name": "",
        "address": "",
        "phone": "",
        "category": category,
        "url": url,
    }

    # ── Business Name ──────────────────────────────────────────────────────────
    for sel in ["h1", ".biz-name", ".business-name", "#business-name"]:
        el = soup.select_one(sel)
        if el:
            data["name"] = clean(el.get_text())
            break

    # ── Address ───────────────────────────────────────────────────────────────
    # Method 1: structured address tag
    for sel in [".address", ".biz-address", "[itemprop='address']",
                ".location", ".biz-location"]:
        el = soup.select_one(sel)
        if el:
            data["address"] = clean(el.get_text())
            break

    # Method 2: look for "Location -" label in page text
    if not data["address"]:
        full_text = soup.get_text()
        match = re.search(r"Location\s*[-–]\s*(.+?)(?:\n|$)", full_text, re.IGNORECASE)
        if match:
            data["address"] = clean(match.group(1))

    # ── Phone ─────────────────────────────────────────────────────────────────
    # Method 1: tel: links
    tel = soup.select_one("a[href^='tel:']")
    if tel:
        data["phone"] = clean(tel["href"].replace("tel:", ""))

    # Method 2: structured phone element
    if not data["phone"]:
        for sel in [".phone", ".biz-phone", "[itemprop='telephone']",
                    ".contact", ".mobile"]:
            el = soup.select_one(sel)
            if el:
                text = clean(el.get_text())
                nums = re.findall(r"[\d\s\-\+]{7,}", text)
                if nums:
                    data["phone"] = nums[0].strip()
                    break

    # Method 3: regex scan across whole page
    if not data["phone"]:
        full_text = soup.get_text()
        matches = re.findall(
            r"(?:(?:\+91|0)?[\s\-]?)?[6-9]\d{9}|0\d{2,4}[\s\-]\d{6,8}",
            full_text
        )
        if matches:
            data["phone"] = matches[0].strip()

    return data


# ─── MAIN SCRAPER ─────────────────────────────────────────────────────────────

def scrape_category(slug: str) -> list[dict]:
    results = []
    print(f"\n{'='*60}")
    print(f"  Category: {slug}")
    print(f"{'='*60}")

    for page_num in range(1, MAX_PAGES + 1):
        # Build listing URL (common patterns: ?page=N or /page/N)
        if page_num == 1:
            listing_url = f"{BASE_URL}/{slug}"
        else:
            listing_url = f"{BASE_URL}/{slug}?page={page_num}"

        print(f"\n  [Page {page_num}] {listing_url}")
        soup = get_page(listing_url)
        if not soup:
            print("  → Could not fetch, stopping this category.")
            break

        links = get_business_links_from_listing(soup)
        print(f"  → Found {len(links)} business links")

        if not links:
            print("  → No listings found, stopping pagination.")
            break

        for i, biz_url in enumerate(links, 1):
            print(f"     [{i}/{len(links)}] {biz_url}", end=" ... ")
            biz_soup = get_page(biz_url)
            if biz_soup:
                record = parse_business_page(biz_soup, biz_url, slug)
                results.append(record)
                print(f"✓ {record['name'] or '(no name)'}")
            else:
                print("✗ skipped")
            time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))

        if not has_next_page(soup, page_num):
            print(f"  → No next page after page {page_num}.")
            break

        time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))

    print(f"\n  ✅ Total scraped from '{slug}': {len(results)}")
    return results


def main():
    all_records = []
    start = datetime.now()

    for slug in CATEGORY_SLUGS:
        records = scrape_category(slug)
        all_records.extend(records)

    print(f"\n{'='*60}")
    print(f"  TOTAL RECORDS: {len(all_records)}")
    print(f"  Time taken: {datetime.now() - start}")
    print(f"{'='*60}")

    if not all_records:
        print("\n⚠ No data collected. The site may require Selenium (see note below).")
        return

    df = pd.DataFrame(all_records)[["name", "address", "phone", "category", "url"]]
    df.columns = ["Business Name", "Address", "Phone", "Category", "URL"]
    df.drop_duplicates(subset=["Business Name", "Phone"], inplace=True)

    # Save CSV
    df.to_csv(OUTPUT_CSV, index=False, encoding="utf-8-sig")
    print(f"\n📄 CSV saved:   {OUTPUT_CSV}")

    # Save Excel
    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Businesses")
        ws = writer.sheets["Businesses"]
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)
    print(f"📊 Excel saved: {OUTPUT_EXCEL}")


if __name__ == "__main__":
    main()


# ─── NOTE ON BOT DETECTION ────────────────────────────────────────────────────
# If this scraper gets blocked (returns empty results or HTTP 403), the site
# may be using JavaScript rendering or advanced bot protection.
# In that case, switch to Selenium:
#
#   pip install selenium webdriver-manager
#
# Then replace get_page() with:
#
#   from selenium import webdriver
#   from selenium.webdriver.chrome.service import Service
#   from webdriver_manager.chrome import ChromeDriverManager
#
#   driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()))
#
#   def get_page_selenium(url):
#       driver.get(url)
#       time.sleep(3)
#       return BeautifulSoup(driver.page_source, "html.parser")
