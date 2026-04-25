import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
import re
from openpyxl.workbook import Workbook

headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
                  'AppleWebKit/537.36 (KHTML, like Gecko) '
                  'Chrome/120.0.0.0 Safari/537.36',
    'Accept-Language': 'en-US,en;q=0.9',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
}

urls = [
    'https://groww.in/us-stocks/nke',
    'https://groww.in/us-stocks/ko',
    'https://groww.in/us-stocks/msft',
    'https://groww.in/stocks/m-india-ltd',
    'https://groww.in/us-stocks/axp',
    'https://groww.in/us-stocks/amgn',
    'https://groww.in/us-stocks/aapl',
    'https://groww.in/us-stocks/ba',
    'https://groww.in/us-stocks/csco',
    'https://groww.in/us-stocks/gs',
    'https://groww.in/us-stocks/ibm',
    'https://groww.in/us-stocks/intc',
    'https://groww.in/us-stocks/jpm',
    'https://groww.in/us-stocks/mcd',
    'https://groww.in/us-stocks/crm',
    'https://groww.in/us-stocks/vz',
    'https://groww.in/us-stocks/v',
    'https://groww.in/us-stocks/wmt',
    'https://groww.in/us-stocks/dis',
]


def find_element_by_partial_class(soup, tag, *partial_classes):
    """Find element whose class contains ALL the given partial strings."""
    for el in soup.find_all(tag):
        classes = ' '.join(el.get('class', []))
        if all(pc in classes for pc in partial_classes):
            return el
    return None


def scrape_stock(url, session):
    page = session.get(url, headers=headers, timeout=15)
    page.raise_for_status()
    soup = BeautifulSoup(page.text, 'html.parser')

    # ── Company name ──────────────────────────────────────────────
    company = None
    # Try h1 with any class containing known keywords
    for kw in ['Head', 'Name', 'Title', 'title', 'name', 'head']:
        el = find_element_by_partial_class(soup, 'h1', kw)
        if el and el.text.strip():
            company = el.text.strip()
            break
    # Last resort: just grab the first h1
    if not company:
        h1 = soup.find('h1')
        company = h1.text.strip() if h1 else 'N/A'

    # ── Price ─────────────────────────────────────────────────────
    price = None
    # Look for span/div whose class hints at price
    for tag in ('span', 'div'):
        for kw in ('Pri', 'price', 'Price', 'ltp', 'LTP', 'currentPrice'):
            el = find_element_by_partial_class(soup, tag, kw)
            if el:
                txt = el.text.strip()
                # Must look like a number (may have ₹ / $ / commas)
                if re.search(r'\d', txt):
                    price = txt
                    break
        if price:
            break
    if not price:
        price = 'N/A'

    # ── Day change ────────────────────────────────────────────────
    change = None
    for tag in ('div', 'span'):
        for kw in ('Day', 'Change', 'change', 'Negative', 'Positive',
                   'gain', 'Gain', 'percent'):
            el = find_element_by_partial_class(soup, tag, kw)
            if el:
                txt = el.text.strip()
                if re.search(r'[\d.]+%', txt) or re.search(r'[+-]?\d', txt):
                    change = txt
                    break
        if change:
            break
    if not change:
        change = 'N/A'
        # ── Volume ────────────────────────────────────────────────────
    volume = None
    # Strategy 1: look for a table row/cell labelled "Volume"
    for label_tag in soup.find_all(['td', 'th', 'span', 'div', 'p']):
        if label_tag.text.strip().lower() == 'volume':
            # Grab the next sibling or parent's next sibling cell
            sibling = label_tag.find_next_sibling()
            if not sibling:
                parent = label_tag.parent
                if parent:
                    sibling = parent.find_next_sibling()
                    if sibling:
                        sibling = sibling.find(['td', 'span', 'div'])
            if sibling and re.search(r'\d', sibling.text):
                volume = sibling.text.strip()
                break
    # Strategy 2: any table cell after a "Volume" header
    if not volume:
        tables = soup.find_all('table')
        for table in tables:
            cells = table.find_all('td')
            for i, cell in enumerate(cells):
                if 'volume' in cell.text.strip().lower() and i + 1 < len(cells):
                    volume = cells[i + 1].text.strip()
                    break
            if volume:
                break
    if not volume:
        volume = 'N/A'

    return [company, price, change, volume]


# ── Main loop ─────────────────────────────────────────────────────
session = requests.Session()
all_data = []

for url in urls:
    print(f"Scraping: {url}")
    try:
        row = scrape_stock(url, session)
        all_data.append(row)
        print(f"  → {row}")
    except Exception as e:
        print(f"  ✗ Error: {e}")
        all_data.append([url, 'ERROR', 'ERROR', 'ERROR'])
    time.sleep(5)   # polite delay

# ── Build DataFrame ───────────────────────────────────────────────
df = pd.DataFrame(all_data, columns=["Company", "Price", "Change", "Volume"])
print("\n", df)
df.to_excel('stocks.xlsx', index=False)
print("\nSaved to stocks.xlsx")