import json
import time
from pathlib import Path
from typing import Dict, List
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from tqdm import tqdm
import pandas as pd

# ────────────────────────────────────────────────────────────────────────────── #
# Configuration
# ────────────────────────────────────────────────────────────────────────────── #

BASE_LIST_URL = "https://qatarsale.com/en/products/cars_for_sale"
BASE_DOMAIN = "https://qatarsale.com"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0 Safari/537.36"
    )
}

SESSION = requests.Session()
SESSION.headers.update(HEADERS)


# ────────────────────────────────────────────────────────────────────────────── #
# Helper: fetch and parse HTML
# ────────────────────────────────────────────────────────────────────────────── #


def fetch(url: str, **kwargs) -> BeautifulSoup:
    resp = SESSION.get(url, timeout=20, **kwargs)
    resp.raise_for_status()
    return BeautifulSoup(resp.text, "lxml")


# ────────────────────────────────────────────────────────────────────────────── #
# 1) Pagination: iterate result pages until none left
# ────────────────────────────────────────────────────────────────────────────── #


def iter_result_pages():
    page = 1
    while page < 100:
        url = f"{BASE_LIST_URL}?page={page}"
        soup = fetch(url)
        cards = soup.select("div.classic-card-wrapper")
        if not cards:
            break
        yield page, cards
        page += 1
        time.sleep(1.0)


# ────────────────────────────────────────────────────────────────────────────── #
# 2) Collect car-detail links from one result page
# ────────────────────────────────────────────────────────────────────────────── #


def collect_links(cards) -> List[str]:
    links = []
    for card in cards:
        a = card.find("a", href=True)
        if a and "/en/product/" in a["href"]:
            links.append(urljoin(BASE_DOMAIN, a["href"]))
    return links


# ────────────────────────────────────────────────────────────────────────────── #
# 3) Parse a single car page → dict of all Definitions + metadata
# ────────────────────────────────────────────────────────────────────────────── #


def parse_car(url: str) -> Dict[str, str]:
    soup = fetch(url)

    # Title (h1) and price in QAR (first standalone digit-string)
    title = soup.select_one("h1").get_text(strip=True)
    price_tag = soup.find(string=lambda s: s and s.strip().replace(",", "").isdigit())
    price_qr = price_tag.strip() if price_tag else None

    data: Dict[str, str] = {}

    # There are multiple <ul> blocks inside div.details – we want them all
    for ul in soup.select("div.details ul"):
        for li in ul.find_all("li"):
            p_key = li.find("p", {"class": "p4", "title": True})
            p_val = li.find("p", {"class": "p4 bold"})
            if not (p_key and p_val):
                continue

            # field name from title attr (exactly "Make", "Mileage", etc.)
            key = p_key["title"].strip()

            # pull all text pieces (including <span class="unit">) with spaces
            val = " ".join(p_val.stripped_strings)

            # avoid overwriting if duplicate across layouts
            if key not in data:
                data[key] = val

    # inject URL / title / price
    data.update(
        {
            "url": url,
            "title": title,
            "price_qr": price_qr,
        }
    )
    return data


# ────────────────────────────────────────────────────────────────────────────── #
# Main driver
# ────────────────────────────────────────────────────────────────────────────── #


def main():
    all_links: List[str] = []

    print("🔍 Discovering listing pages …")
    for page, cards in iter_result_pages():
        links = collect_links(cards)
        all_links.extend(links)
        tqdm.write(f"Page {page:3d}: {len(links)} links")

    # dedupe
    all_links = list(dict.fromkeys(all_links))
    print(f"\nFound {len(all_links)} unique cars\n")

    cars: List[Dict[str, str]] = []
    print("🚗 Fetching details …")
    for url in tqdm(all_links, unit="car"):
        try:
            cars.append(parse_car(url))
        except Exception as e:
            tqdm.write(f"[warn] {url} → {e}")
        time.sleep(0.5)

    # save
    outfile = Path("qatarsale_cars.json")
    outfile.write_text(json.dumps(cars, indent=2, ensure_ascii=False))
    print(f"\n✅ Saved {len(cars)} cars to {outfile.resolve()}")

      # convert to DataFrame
    df = pd.DataFrame(cars)

    # save to CSV
    csv_outfile = Path("qatarsale_cars.csv")
    df.to_csv(csv_outfile, index=False)
    print(f"📊 Saved DataFrame to {csv_outfile.resolve()}")

    # Save to Excel with formatting
    excel_outfile = Path("qatarsale_cars.xlsx")
    with pd.ExcelWriter(excel_outfile, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name="Cars", index=False)

        # Access workbook and worksheet for formatting
        workbook  = writer.book
        worksheet = writer.sheets["Cars"]

        # Set column width for better readability
        for i, col in enumerate(df.columns):
            column_width = max(df[col].astype(str).map(len).max(), len(col)) + 2
            worksheet.set_column(i, i, column_width)

    print(f"📁 Excel file saved at {excel_outfile.resolve()}")


if __name__ == "__main__":
    main()
