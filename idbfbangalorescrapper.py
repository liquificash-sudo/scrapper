"""
idbf.in Bangalore Business Directory Scraper
=============================================
Scrapes all business listings from bangalore.idbf.in
Extracts: Business Name, Category, Address, Phone Number, Website

SETUP (run once in terminal):
    pip install cloudscraper beautifulsoup4 pandas openpyxl requests

RUN:
    python idbf_bangalore_scraper.py

OUTPUT:
    bangalore_businesses.xlsx  — all businesses in Excel
    bangalore_businesses.csv   — same data as CSV
"""

import cloudscraper
from bs4 import BeautifulSoup
import pandas as pd
import time
import random
import json
import re
import os
from datetime import datetime

# ─── CONFIG ───────────────────────────────────────────────────────────────────
BASE_URL       = "https://bangalore.idbf.in"
DELAY_MIN      = 1.5   # seconds between requests (be polite)
DELAY_MAX      = 3.5
OUTPUT_EXCEL   = "bangalore_businesses.xlsx"
OUTPUT_CSV     = "bangalore_businesses.csv"
CHECKPOINT     = "scraper_checkpoint.json"  # saves progress so you can resume
# ──────────────────────────────────────────────────────────────────────────────

scraper = cloudscraper.create_scraper(
    browser={"browser": "chrome", "platform": "windows", "mobile": False}
)

def get_page(url, retries=3):
    """Fetch a URL with retries and polite delays."""
    for attempt in range(retries):
        try:
            time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))
            resp = scraper.get(url, timeout=20)
            if resp.status_code == 200:
                return resp.text
            elif resp.status_code == 403:
                print(f"  [403 Blocked] {url}")
                time.sleep(10)  # wait longer on block
            elif resp.status_code == 404:
                return None
            else:
                print(f"  [HTTP {resp.status_code}] {url}, attempt {attempt+1}")
        except Exception as e:
            print(f"  [Error] {url}: {e}, attempt {attempt+1}")
            time.sleep(5)
    return None


def get_all_categories():
    """Scrape the homepage to get all category links."""
    print("📂 Fetching categories from homepage...")
    html = get_page(BASE_URL)
    if not html:
        print("❌ Could not load homepage. Check your internet connection.")
        return []

    soup = BeautifulSoup(html, "html.parser")
    categories = []

    # Category links follow pattern: /in/{id}/{Category-Name}
    for a in soup.find_all("a", href=True):
        href = a["href"]
        match = re.search(r"/in/(\d+)/([^/\"]+)", href)
        if match:
            cat_id   = match.group(1)
            cat_slug = match.group(2)
            cat_name = cat_slug.replace("-", " ").title()
            full_url = f"{BASE_URL}/in/{cat_id}/{cat_slug}"
            if full_url not in [c["url"] for c in categories]:
                categories.append({
                    "id":   cat_id,
                    "name": cat_name,
                    "slug": cat_slug,
                    "url":  full_url
                })

    print(f"  ✅ Found {len(categories)} categories")
    return categories


def parse_business_card(card, category_name):
    """Extract business info from a single listing card."""
    data = {
        "Business Name": "",
        "Category":      category_name,
        "Address":       "",
        "Phone":         "",
        "Website":       "",
        "Listing URL":   ""
    }

    # Business name
    name_tag = card.find(["h2", "h3", "h4", "a"], class_=re.compile(r"name|title|business", re.I))
    if not name_tag:
        name_tag = card.find(["h2", "h3", "h4"])
    if name_tag:
        data["Business Name"] = name_tag.get_text(strip=True)

    # Listing URL
    link = card.find("a", href=True)
    if link:
        href = link["href"]
        data["Listing URL"] = href if href.startswith("http") else BASE_URL + href

    # Address
    addr_tag = card.find(class_=re.compile(r"address|addr|location", re.I))
    if addr_tag:
        data["Address"] = addr_tag.get_text(" ", strip=True)

    # Phone — look for tel: links or phone patterns
    phone_tag = card.find("a", href=re.compile(r"^tel:"))
    if phone_tag:
        data["Phone"] = phone_tag["href"].replace("tel:", "").strip()
    else:
        phone_span = card.find(class_=re.compile(r"phone|mobile|contact|tel", re.I))
        if phone_span:
            text = phone_span.get_text(strip=True)
            phones = re.findall(r"[\+\d][\d\s\-]{8,14}", text)
            if phones:
                data["Phone"] = phones[0].strip()

    # Website
    web_tag = card.find("a", href=re.compile(r"^https?://(?!bangalore\.idbf)"))
    if web_tag:
        data["Website"] = web_tag["href"]

    return data


def scrape_category_page(url, category_name, page=1):
    """Scrape one page of a category listing."""
    page_url = url if page == 1 else f"{url}?page={page}"
    html = get_page(page_url)
    if not html:
        return [], False

    soup = BeautifulSoup(html, "html.parser")

    # Find business cards — try common container patterns
    cards = (
        soup.find_all(class_=re.compile(r"listing|business[-_]?card|result[-_]?item|company", re.I)) or
        soup.find_all("li", class_=re.compile(r"item|listing", re.I)) or
        soup.find_all("div", class_=re.compile(r"col.*listing|listing.*col", re.I))
    )

    businesses = []
    for card in cards:
        biz = parse_business_card(card, category_name)
        if biz["Business Name"]:
            businesses.append(biz)

    # Check for next page
    next_page = soup.find("a", string=re.compile(r"next|›|»", re.I))
    if not next_page:
        next_page = soup.find("a", rel="next")
    has_next = next_page is not None

    return businesses, has_next


def scrape_business_detail(url):
    """Visit individual business page to get full details."""
    html = get_page(url)
    if not html:
        return {}

    soup = BeautifulSoup(html, "html.parser")
    details = {}

    # Full address
    addr = soup.find(class_=re.compile(r"address|addr|location", re.I))
    if addr:
        details["Address"] = addr.get_text(" ", strip=True)

    # Phone numbers (all)
    phones = []
    for a in soup.find_all("a", href=re.compile(r"^tel:")):
        phones.append(a["href"].replace("tel:", "").strip())
    if not phones:
        for span in soup.find_all(class_=re.compile(r"phone|mobile|contact", re.I)):
            nums = re.findall(r"[\+\d][\d\s\-]{8,14}", span.get_text())
            phones.extend([n.strip() for n in nums])
    if phones:
        details["Phone"] = ", ".join(set(phones))

    # Website
    for a in soup.find_all("a", href=re.compile(r"^https?://(?!bangalore\.idbf)")):
        details["Website"] = a["href"]
        break

    return details


def load_checkpoint():
    if os.path.exists(CHECKPOINT):
        with open(CHECKPOINT) as f:
            return json.load(f)
    return {"done_categories": [], "businesses": []}


def save_checkpoint(state):
    with open(CHECKPOINT, "w") as f:
        json.dump(state, f)


def save_output(businesses):
    df = pd.DataFrame(businesses)
    df.drop_duplicates(subset=["Business Name", "Phone", "Address"], inplace=True)
    df.to_excel(OUTPUT_EXCEL, index=False)
    df.to_csv(OUTPUT_CSV, index=False)
    print(f"\n💾 Saved {len(df)} businesses → {OUTPUT_EXCEL} & {OUTPUT_CSV}")
    return df


def main():
    print("=" * 60)
    print("  idbf.in Bangalore Business Scraper")
    print(f"  Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)

    # Load checkpoint (resume support)
    state = load_checkpoint()
    all_businesses = state["businesses"]
    done_categories = set(state["done_categories"])

    if done_categories:
        print(f"🔄 Resuming — {len(done_categories)} categories already done, "
              f"{len(all_businesses)} businesses collected so far.")

    # Step 1: Get all categories
    categories = get_all_categories()
    if not categories:
        print("❌ No categories found. Exiting.")
        return

    total = len(categories)
    for i, cat in enumerate(categories, 1):
        if cat["url"] in done_categories:
            continue

        print(f"\n[{i}/{total}] 📁 {cat['name']}")
        cat_businesses = []
        page = 1

        while True:
            businesses, has_next = scrape_category_page(cat["url"], cat["name"], page)
            print(f"  Page {page}: {len(businesses)} listings found")
            cat_businesses.extend(businesses)

            if not has_next or not businesses:
                break
            page += 1

        # Optionally enrich with detail pages (slower but more complete)
        # Uncomment the block below if you want full address+phone from each listing page:
        # for biz in cat_businesses:
        #     if biz.get("Listing URL"):
        #         print(f"    🔍 Detail: {biz['Business Name']}")
        #         details = scrape_business_detail(biz["Listing URL"])
        #         biz.update({k: v for k, v in details.items() if not biz.get(k)})

        all_businesses.extend(cat_businesses)
        done_categories.add(cat["url"])

        # Save checkpoint after each category
        state = {"done_categories": list(done_categories), "businesses": all_businesses}
        save_checkpoint(state)

        print(f"  ✅ {len(cat_businesses)} businesses | Total so far: {len(all_businesses)}")

    # Step 2: Export
    df = save_output(all_businesses)

    # Clean up checkpoint
    if os.path.exists(CHECKPOINT):
        os.remove(CHECKPOINT)

    print("\n✅ Done! Summary:")
    print(f"   Total businesses : {len(df)}")
    print(f"   Categories       : {df['Category'].nunique()}")
    print(f"   With phone       : {df['Phone'].astype(bool).sum()}")
    print(f"   With address     : {df['Address'].astype(bool).sum()}")
    print(f"\n   Output files:")
    print(f"   📊 {OUTPUT_EXCEL}")
    print(f"   📄 {OUTPUT_CSV}")


if __name__ == "__main__":
    main()
