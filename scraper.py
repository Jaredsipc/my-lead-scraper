import os
import re
import time
import random
import urllib.parse

import pandas as pd
from playwright.sync_api import sync_playwright

EXCEL_FILE = "leads.xlsx"

COUNTIES = [
    "Denver",
    "Adams",
    "Arapahoe",
    "Jefferson",
    "Douglas",
    "Broomfield",
]


# -----------------------------
# Excel helpers
# -----------------------------
def append_to_excel(data):
    if not data:
        return

    df_new = pd.DataFrame(data)

    if os.path.exists(EXCEL_FILE):
        df_existing = pd.read_excel(EXCEL_FILE)
        df_combined = pd.concat([df_existing, df_new], ignore_index=True)
        df_combined.to_excel(EXCEL_FILE, index=False)
    else:
        df_new.to_excel(EXCEL_FILE, index=False)


# -----------------------------
# Google rating + review lookup
# -----------------------------
def get_google_rating(page, business_name, city_or_county="Denver, CO"):
    query = f"{business_name} {city_or_county} reviews"
    encoded_query = urllib.parse.quote_plus(query)
    url = f"https://www.google.com/search?q={encoded_query}"

    page.goto(url)

    rating = None
    review_count = None

    # Rating (e.g., "4.3")
    try:
        page.wait_for_selector("span.Aq14fc", timeout=4000)
        rating_text = page.query_selector("span.Aq14fc")
        if rating_text:
            rating = rating_text.inner_text().strip()
    except Exception:
        pass

    # Review count (e.g., "23 Google reviews")
    try:
        page.wait_for_selector("span span[aria-label*='reviews']", timeout=4000)
        review_el = page.query_selector("span span[aria-label*='reviews']")
        if review_el:
            review_text = review_el.inner_text()
            review_count = int(re.sub(r"[^\d]", "", review_text))
    except Exception:
        pass

    return rating, review_count


# -----------------------------
# Directory scraper for one county
# -----------------------------
def scrape_directory_for_county(p, county_name):
    browser = p.chromium.launch(headless=False)
    directory_page = browser.new_page()
    google_page = browser.new_page()

    print(f"Scraping county: {county_name}")

    # Build YellowPages URL for contractors in this county
    geo = f"{county_name}, CO"
    geo_encoded = urllib.parse.quote_plus(geo)
    url = f"https://www.yellowpages.com/search?search_terms=contractors&geo_location_terms={geo_encoded}"

    directory_page.goto(url)
    directory_page.wait_for_selector(".result")

    cards = directory_page.query_selector_all(".result")
    qualified = []

    for card in cards:
        name_el = card.query_selector("a.business-name")
        phone_el = card.query_selector(".phones")
        website_el = card.query_selector("a.track-visit-website")

        name = name_el.inner_text().strip() if name_el else None
        phone = phone_el.inner_text().strip() if phone_el else None
        website = website_el.get_attribute("href") if website_el else None

        html = card.inner_html()
        emails = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", html)
        email = emails[0] if emails else None

        if not name:
            continue

        # Random delay between Google lookups (2–5 seconds)
        time.sleep(random.uniform(2, 5))

        rating, review_count = get_google_rating(
            google_page, name, f"{county_name}, CO"
        )

        # Convert rating to float if possible
        try:
            rating_val = float(rating) if rating is not None else None
        except Exception:
            rating_val = None

        # -----------------------------
        # Filter logic:
        # 1. If rating_val is None → PASS
        # 2. OR review_count < 20 → PASS
        # 3. OR rating_val < 4.0 → PASS
        # -----------------------------
        passes_filter = False

        if rating_val is None:
            passes_filter = True
        elif review_count is not None and review_count < 20:
            passes_filter = True
        elif rating_val is not None and rating_val < 4.0:
            passes_filter = True

        if not passes_filter:
            continue

        website_flag = "No Website" if not website else "Has Website"

        qualified.append(
            {
                "county": county_name,
                "name": name,
                "phone": phone,
                "email": email,
                "google_rating": rating_val,
                "google_reviews": review_count,
                "website": website if website else None,
                "website_flag": website_flag,
            }
        )

    append_to_excel(qualified)
    print(f"Saved {len(qualified)} qualified leads from {county_name} to {EXCEL_FILE}")

    browser.close()


# -----------------------------
# Main entry
# -----------------------------
def main():
    with sync_playwright() as p:
        for county in COUNTIES:
            scrape_directory_for_county(p, county)


if __name__ == "__main__":
    main()
