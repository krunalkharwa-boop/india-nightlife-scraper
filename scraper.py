import os
import re
import time
import urllib.parse
import pandas as pd
from playwright.sync_api import sync_playwright

VENUE_TYPES = [
    "nightclub",
    "live music bar",
    "pub",
    "lounge",
    "sports bar",
]

MUSIC_KEYWORDS = [
    "live music",
    "live performances",
    "dj",
    "dancing",
    "dance floor",
    "karaoke",
    "nightclub",
    "live band",
    "bollywood night",
    "techno",
]

MAX_SCROLLS = 15           # Controls how far down the Maps list scrolls
MAX_VENUES_PER_QUERY = 40  # Safety cap per search query
LOCATIONS_FILE = "locations.csv"
OUTPUT_FILE = "data/indian_nightlife_venues.xlsx"


def get_text_safe(page, selector, timeout=2000):
    try:
        loc = page.locator(selector).first
        if loc.count() > 0:
            return loc.inner_text(timeout=timeout).strip()
    except Exception:
        pass
    return ""


def load_locations():
    df_loc = pd.read_csv(LOCATIONS_FILE)
    return df_loc.to_dict(orient="records")


def scrape_google_maps():
    os.makedirs("data", exist_ok=True)
    locations = load_locations()

    proxy_url = os.environ.get("PROXY_URL", "").strip()
    launch_args = {"headless": True}
    if proxy_url:
        launch_args["proxy"] = {"server": proxy_url}

    all_records = []
    seen_urls = set()

    with sync_playwright() as p:
        browser = p.chromium.launch(**launch_args)
        context = browser.new_context(
            locale="en-IN",
            viewport={"width": 1280, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
        )
        page = context.new_page()

        for loc in locations:
            city = str(loc["city"]).strip()
            locality = str(loc["locality"]).strip()

            for vtype in VENUE_TYPES:
                query = f"{vtype} in {locality}, {city}, India"
                encoded_query = urllib.parse.quote_plus(query)
                search_url = f"https://www.google.com/maps/search/{encoded_query}?hl=en&gl=in"
                print(f"\n[SEARCH] {query}")

                try:
                    page.goto(search_url, timeout=60000, wait_until="domcontentloaded")
                    page.wait_for_selector('div[role="feed"]', timeout=15000)
                except Exception as e:
                    print(f"  -> Feed did not load for '{query}': {e}")
                    continue

                # Scroll the left-hand results panel
                feed = page.locator('div[role="feed"]')
                for _ in range(MAX_SCROLLS):
                    feed.evaluate("el => el.scrollTop = el.scrollHeight")
                    time.sleep(1.5)
                    if page.locator("text=You've reached the end of the list").count() > 0:
                        break

                # Collect unique Google Maps listing URLs
                links = page.locator('div[role="feed"] a.hfpxzc')
                count = min(links.count(), MAX_VENUES_PER_QUERY)
                place_urls = []
                for i in range(count):
                    href = links.nth(i).get_attribute("href")
                    if href and href not in seen_urls:
                        seen_urls.add(href)
                        place_urls.append(href)

                print(f"  -> Found {len(place_urls)} new venues")

                # Extract details from each venue page
                for idx, url in enumerate(place_urls, start=1):
                    try:
                        page.goto(url, timeout=30000, wait_until="domcontentloaded")
                        page.wait_for_selector("h1.DUwDvf", timeout=10000)
                        time.sleep(1)

                        name = get_text_safe(page, "h1.DUwDvf")
                        category = get_text_safe(page, 'button[jsaction*="category"]')
                        rating = get_text_safe(page, 'div.F7nice span[aria-hidden="true"]')

                        reviews_raw = get_text_safe(page, 'div.F7nice span[aria-label*="reviews"]')
                        reviews = re.sub(r"[^\d]", "", reviews_raw)

                        address = get_text_safe(page, 'button[data-item-id="address"]')
                        phone = get_text_safe(page, 'button[data-item-id^="phone:tel:"]')

                        website = ""
                        web_loc = page.locator('a[data-item-id="authority"]').first
                        if web_loc.count() > 0:
                            website = web_loc.get_attribute("href") or ""

                        body_text = page.locator("body").inner_text().lower()
                        matched_tags = [kw for kw in MUSIC_KEYWORDS if kw in body_text]

                        all_records.append({
                            "City": city,
                            "Locality": locality,
                            "Venue Name": name,
                            "Search Type": vtype,
                            "Category": category,
                            "Rating": rating,
                            "Review Count": reviews,
                            "Phone": phone,
                            "Website": website,
                            "Address": address,
                            "Music Indicators": ", ".join(matched_tags),
                            "Has Music Signal": "Yes" if matched_tags else "No",
                            "Google Maps URL": url,
                        })
                        print(f"    [{idx}/{len(place_urls)}] {name}")
                    except Exception as e:
                        print(f"    -> Skipped listing: {e}")
                        continue

        browser.close()

    if not all_records:
        print("No data scraped. Exiting without overwriting Excel file.")
        return

    df = pd.DataFrame(all_records)
    df.drop_duplicates(subset=["Venue Name", "Address"], inplace=True)
    df.to_excel(OUTPUT_FILE, index=False, engine="openpyxl")
    print(f"\nSaved {len(df)} unique venues to {OUTPUT_FILE}")


if __name__ == "__main__":
    scrape_google_maps()
