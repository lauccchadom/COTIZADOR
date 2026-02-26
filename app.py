import re
import time
from dataclasses import dataclass
from typing import List, Dict, Optional, Set
from urllib.parse import urljoin, urlparse, parse_qs, urlencode, urlunparse

import pandas as pd
from bs4 import BeautifulSoup

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


# ----------------------------
# Helpers
# ----------------------------

def clean_price(text: str) -> str:
    if not text:
        return ""
    t = " ".join(text.split())
    # Normalize spaces and keep currency formatting as-is
    return t

def first_non_empty(*vals: Optional[str]) -> str:
    for v in vals:
        if v and v.strip():
            return v.strip()
    return ""

def absolutize(base_url: str, maybe_url: str) -> str:
    if not maybe_url:
        return ""
    return urljoin(base_url, maybe_url)

def set_query_param(url: str, key: str, value: str) -> str:
    parts = list(urlparse(url))
    qs = parse_qs(parts[4])
    qs[key] = [value]
    parts[4] = urlencode(qs, doseq=True)
    return urlunparse(parts)

def safe_get(driver: webdriver.Chrome, url: str, timeout: int = 25) -> bool:
    try:
        driver.get(url)
        WebDriverWait(driver, timeout).until(
            lambda d: d.execute_script("return document.readyState") == "complete"
        )
        return True
    except (TimeoutException, WebDriverException):
        return False


@dataclass
class Product:
    url: str
    title: str
    price: str
    image: str


# ----------------------------
# Selenium setup
# ----------------------------

def make_driver(headless: bool = True) -> webdriver.Chrome:
    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1400,900")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--log-level=3")

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    driver.set_page_load_timeout(45)
    return driver


# ----------------------------
# Base scraper
# ----------------------------

class BaseScraper:
    name: str

    def __init__(self, driver: webdriver.Chrome, max_pages: int = 500):
        self.driver = driver
        self.max_pages = max_pages

    def scrape(self) -> List[Product]:
        raise NotImplementedError

    def export_excel(self, products: List[Product], filename: str) -> None:
        rows = []
        for p in products:
            rows.append({
                "title": p.title,
                "price": p.price,
                "image": p.image,
                "url": p.url
            })
        df = pd.DataFrame(rows)
        df.to_excel(filename, index=False)
        print(f"[{self.name}] Wrote {len(df)} rows -> {filename}")


# ----------------------------
# FERREMIX (Shopify-like)
# Listing: https://ferremix.com.do/collections/all?page=N
# Product:  https://ferremix.com.do/products/...
# ----------------------------

class FerremixScraper(BaseScraper):
    name = "ferremix"

    def __init__(self, driver: webdriver.Chrome, start_page: int = 1, max_pages: int = 500):
        super().__init__(driver, max_pages=max_pages)
        self.start_page = start_page
        self.base = "https://ferremix.com.do"
        self.listing_template = "https://ferremix.com.do/collections/all?page={page}"

    def _collect_product_urls_from_listing(self, listing_url: str) -> List[str]:
        html = self.driver.page_source
        soup = BeautifulSoup(html, "html.parser")

        urls = set()
        # Shopify-ish: product links include /products/
        for a in soup.select("a[href*='/products/']"):
            href = a.get("href", "")
            if "/products/" in href:
                full = absolutize(self.base, href)
                # De-dup variants/tracking
                full = full.split("?")[0]
                urls.add(full)

        return sorted(urls)

    def _parse_product_page(self, url: str) -> Optional[Product]:
        if not safe_get(self.driver, url):
            return None

        html = self.driver.page_source
        soup = BeautifulSoup(html, "html.parser")

        # Title: often in h1
        title = ""
        h1 = soup.select_one("h1")
        if h1:
            title = h1.get_text(strip=True)

        # Price: look for RD$ and typical price containers
        price = ""
        # common Shopify price patterns
        candidates = []
        for sel in [
            "[class*='price']",
            "[class*='Price']",
            "span.money",
            "div.price",
            "span.price",
        ]:
            for el in soup.select(sel):
                t = el.get_text(" ", strip=True)
                if "RD$" in t or re.search(r"\d", t):
                    candidates.append(t)
        # pick the shortest plausible with RD$ if available
        rd_candidates = [c for c in candidates if "RD$" in c]
        price = clean_price(min(rd_candidates, key=len)) if rd_candidates else clean_price(min(candidates, key=len)) if candidates else ""

        # Image: try main product image first
        image = ""
        # priority: img with alt similar to title, then any product image
        imgs = soup.select("img")
        # try og:image if present
        og = soup.select_one("meta[property='og:image']")
        if og and og.get("content"):
            image = absolutize(self.base, og["content"])

        if not image:
            # try images that have 'product' hints
            for img in imgs:
                src = img.get("src") or ""
                if not src:
                    continue
                if "cdn" in src or "products" in src or "files" in src:
                    image = absolutize(self.base, src)
                    break

        return Product(url=url, title=title, price=price, image=image)

    def scrape(self) -> List[Product]:
        products: List[Product] = []
        seen_urls: Set[str] = set()

        for page in range(self.start_page, self.start_page + self.max_pages):
            listing_url = self.listing_template.format(page=page)
            print(f"[{self.name}] Listing page {page}: {listing_url}")

            ok = safe_get(self.driver, listing_url)
            if not ok:
                print(f"[{self.name}] Failed to load listing page {page}. Stopping.")
                break

            urls = self._collect_product_urls_from_listing(listing_url)
            # stop condition: empty page
            new_urls = [u for u in urls if u not in seen_urls]
            if not new_urls:
                print(f"[{self.name}] No new products found on page {page}. Stopping.")
                break

            for u in new_urls:
                seen_urls.add(u)

            # Visit product pages
            for u in new_urls:
                p = self._parse_product_page(u)
                if p and (p.title or p.price or p.image):
                    products.append(p)

            # small polite delay
            time.sleep(0.6)

        return products


# ----------------------------
# INNOVACENTRO
# Many catalog/list pages are under innovacentro.com.do/<category>/... or /all/...
# We scrape from a START URL and paginate by ?page=N if it works; if not, we stop when no new products appear.
# ----------------------------

class InnovaCentroScraper(BaseScraper):
    name = "innovacentro"

    def __init__(self, driver: webdriver.Chrome, start_url: str, max_pages: int = 500):
        super().__init__(driver, max_pages=max_pages)
        self.start_url = start_url
        self.base = "https://innovacentro.com.do"

    def _collect_product_urls_from_listing(self) -> List[str]:
        html = self.driver.page_source
        soup = BeautifulSoup(html, "html.parser")

        urls = set()
        # Their product pages typically contain "/p/" or are direct product endpoints,
        # but listing pages definitely contain many anchors; we keep only same-domain and exclude obvious nav links.
        for a in soup.select("a[href]"):
            href = a.get("href", "")
            if not href:
                continue
            full = absolutize(self.base, href)
            if "innovacentro.com.do" not in full:
                continue
            full = full.split("#")[0]
            # heuristic: product links often have an item number nearby; but we can also target links containing "articulo" or not.
            # We'll exclude common non-product paths.
            bad = any(x in full for x in ["/mi-cuenta", "/localidades", "/marcas", "/ayuda", "/guia", "/preguntas"])
            if bad:
                continue
            urls.add(full)

        # Keep only links that look "product-ish": we’ll filter more on the product page parse step.
        return sorted(urls)

    def _parse_product_page(self, url: str) -> Optional[Product]:
        if not safe_get(self.driver, url):
            return None

        html = self.driver.page_source
        soup = BeautifulSoup(html, "html.parser")

        # Title: prefer h1, then first h2
        title = ""
        h1 = soup.select_one("h1")
        if h1:
            title = h1.get_text(strip=True)
        if not title:
            h2 = soup.select_one("h2")
            if h2:
                title = h2.get_text(strip=True)

        # Price: often appears as "Precio RD$..."
        text = soup.get_text(" ", strip=True)
        price = ""
        m = re.search(r"(Precio\s*RD\$\s*[\d,]+(?:\.\d{1,2})?)", text)
        if m:
            price = clean_price(m.group(1).replace("Precio", "").strip())
        if not price:
            # fallback: find any RD$ number in page
            m2 = re.search(r"(RD\$\s*[\d,]+(?:\.\d{1,2})?)", text)
            if m2:
                price = clean_price(m2.group(1))

        # Image
        image = ""
        og = soup.select_one("meta[property='og:image']")
        if og and og.get("content"):
            image = absolutize(self.base, og["content"])
        if not image:
            img = soup.select_one("img")
            if img and (img.get("src") or img.get("data-src")):
                image = absolutize(self.base, img.get("src") or img.get("data-src"))

        # Heuristic to avoid exporting non-product pages:
        # If there's no price and title is too generic, drop it.
        if not price and len(title) < 5:
            return None

        return Product(url=url, title=title, price=price, image=image)

    def scrape(self) -> List[Product]:
        products: List[Product] = []
        seen_listing_urls: Set[str] = set()
        seen_product_urls: Set[str] = set()

        current = self.start_url

        for page in range(1, self.max_pages + 1):
            if current in seen_listing_urls:
                break
            seen_listing_urls.add(current)

            print(f"[{self.name}] Listing page {page}: {current}")
            ok = safe_get(self.driver, current)
            if not ok:
                print(f"[{self.name}] Failed to load listing. Stopping.")
                break

            urls = self._collect_product_urls_from_listing()
            # only new
            candidate_urls = [u for u in urls if u not in seen_product_urls]
            if not candidate_urls:
                print(f"[{self.name}] No new links found. Stopping.")
                break

            # Visit candidates, parse only true products
            added_this_page = 0
            for u in candidate_urls:
                seen_product_urls.add(u)
                p = self._parse_product_page(u)
                if p and (p.title and p.price):
                    products.append(p)
                    added_this_page += 1

            print(f"[{self.name}] Added {added_this_page} products from this pass.")

            # Try simple pagination by adding/updating ?page=
            next_url = set_query_param(self.start_url, "page", str(page + 1))
            if next_url == current:
                break

            # Stop if pagination doesn't actually change results (common when site ignores param)
            current = next_url
            time.sleep(0.6)

        # Deduplicate by URL
        unique = {}
        for p in products:
            unique[p.url] = p
        return list(unique.values())


# ----------------------------
# OCHOA
# Category pages look like: https://ochoa.com.do/productos/electrodomesticos-14
# Pagination unknown; we attempt ?page=N and stop when no new products appear.
# ----------------------------

class OchoaScraper(BaseScraper):
    name = "ochoa"

    def __init__(self, driver: webdriver.Chrome, start_url: str, max_pages: int = 500):
        super().__init__(driver, max_pages=max_pages)
        self.start_url = start_url
        self.base = "https://ochoa.com.do"

    def _collect_product_urls_from_listing(self) -> List[str]:
        html = self.driver.page_source
        soup = BeautifulSoup(html, "html.parser")

        urls = set()
        # Product detail links are typically the h2 anchors in listings
        for a in soup.select("h2 a[href], a[href*='/producto/'], a[href*='/productos/']"):
            href = a.get("href", "")
            if not href:
                continue
            full = absolutize(self.base, href).split("#")[0]
            # Avoid staying on category page itself
            if full.rstrip("/") == self.start_url.rstrip("/"):
                continue
            urls.add(full.split("?")[0])

        return sorted(urls)

    def _parse_product_page(self, url: str) -> Optional[Product]:
        if not safe_get(self.driver, url):
            return None

        html = self.driver.page_source
        soup = BeautifulSoup(html, "html.parser")

        title = ""
        h1 = soup.select_one("h1")
        if h1:
            title = h1.get_text(strip=True)
        if not title:
            # some pages might render as h2
            h2 = soup.select_one("h2")
            if h2:
                title = h2.get_text(strip=True)

        # price: often contains RD$ and digits
        text = soup.get_text(" ", strip=True)
        price = ""
        m = re.search(r"(RD\$\s*[\d,]+(?:\.\d{1,2})?)", text)
        if m:
            price = clean_price(m.group(1))

        image = ""
        og = soup.select_one("meta[property='og:image']")
        if og and og.get("content"):
            image = absolutize(self.base, og["content"])
        if not image:
            # fallback: first meaningful img
            for img in soup.select("img[src]"):
                src = img.get("src", "")
                if src and any(k in src for k in ["product", "producto", "uploads", "media", "cdn"]):
                    image = absolutize(self.base, src)
                    break

        # If it looks like we landed on a category page (no h1/price), discard.
        if not title or not price:
            return None

        return Product(url=url, title=title, price=price, image=image)

    def scrape(self) -> List[Product]:
        products: List[Product] = []
        seen_product_urls: Set[str] = set()

        for page in range(1, self.max_pages + 1):
            listing_url = set_query_param(self.start_url, "page", str(page))
            print(f"[{self.name}] Listing page {page}: {listing_url}")

            ok = safe_get(self.driver, listing_url)
            if not ok:
                print(f"[{self.name}] Failed to load listing. Stopping.")
                break

            urls = self._collect_product_urls_from_listing()
            new_urls = [u for u in urls if u not in seen_product_urls]
            if not new_urls:
                print(f"[{self.name}] No new products found. Stopping.")
                break

            for u in new_urls:
                seen_product_urls.add(u)

            added = 0
            for u in new_urls:
                p = self._parse_product_page(u)
                if p:
                    products.append(p)
                    added += 1

            print(f"[{self.name}] Added {added} products from page {page}.")
            time.sleep(0.6)

        # Dedup
        unique = {}
        for p in products:
            unique[p.url] = p
        return list(unique.values())


# ----------------------------
# Run all
# ----------------------------

def main():
    # ====== CONFIG ======
    # Ferremix: full catalog via collections/all?page=N
    ferremix_max_pages = 250  # adjust if needed

    # InnovaCentro: pick ONE start URL representing the catalog slice you want.
    # Example options you can use:
    # - A broad "all" filtered page (example found via search)
    # - A specific category listing URL you care about
    innovacentro_start_url = "https://innovacentro.com.do/all/"  # change if you want a different slice
    innovacentro_max_pages = 250

    # Ochoa: pick a category start URL (examples: /productos/electrodomesticos-14, /productos/banos-10)
    ochoa_start_url = "https://ochoa.com.do/productos/electrodomesticos-14"
    ochoa_max_pages = 250
    # ====================

    driver = make_driver(headless=True)

    try:
        ferremix = FerremixScraper(driver, start_page=1, max_pages=ferremix_max_pages)
        f_products = ferremix.scrape()
        ferremix.export_excel(f_products, "ferremix.xlsx")

        innov = InnovaCentroScraper(driver, start_url=innovacentro_start_url, max_pages=innovacentro_max_pages)
        i_products = innov.scrape()
        innov.export_excel(i_products, "innovacentro.xlsx")

        ochoa = OchoaScraper(driver, start_url=ochoa_start_url, max_pages=ochoa_max_pages)
        o_products = ochoa.scrape()
        ochoa.export_excel(o_products, "ochoa.xlsx")

    finally:
        driver.quit()


if __name__ == "__main__":
    main()