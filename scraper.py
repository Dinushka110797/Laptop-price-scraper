import re
import time
import requests
from bs4 import BeautifulSoup
import pandas as pd
from datetime import datetime

# ── Selenium imports (for laplink which needs JS rendering) ──
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}


# ══════════════════════════════════════════════════════
# CLEAN PRICE
# ══════════════════════════════════════════════════════
def clean_price(price_text):
    if not price_text or price_text == "N/A":
        return "N/A"
    cleaned = re.sub(r"[^\d.]", "", price_text)
    return cleaned.strip() if cleaned.strip() else "N/A"


# ══════════════════════════════════════════════════════
# SCRAPER 1 — laplink.lk
# Uses Selenium because products are loaded by JavaScript
# ══════════════════════════════════════════════════════
def scrape_laplink():
    print("Scraping laplink.lk (using Selenium — browser will open)...")
    products = []

    # Setup Chrome in headless mode (no visible window)
    options = Options()
    options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument(f"user-agent={HEADERS['User-Agent']}")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options
    )

    page = 1
    try:
        while True:
            if page == 1:
                url = "https://laplink.lk/product-category/laptops/laptop/"
            else:
                url = f"https://laplink.lk/product-category/laptops/laptop/page/{page}/"

            driver.get(url)

            # Wait until at least one product card appears
            try:
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "li.product-col"))
                )
            except:
                # If timeout — try alternative or stop
                pass

            time.sleep(2)  # Extra wait for JS to settle

            soup = BeautifulSoup(driver.page_source, "html.parser")

            # Try multiple selectors since laplink uses custom WooCommerce theme
            items = (
                soup.select("li.product-col") or
                soup.select("li.type-product") or
                soup.select("div.product-wrapper") or
                soup.select("li[class*='product']")
            )

            if not items:
                print(f"  Page {page}: no products found. Stopping.")
                break

            for item in items:
                # Name
                name = (
                    item.select_one("h2.wd-entities-title") or
                    item.select_one("h2") or
                    item.select_one("h3")
                )
                # Price — get the first bdi (main price, not installment)
                price = item.select_one("span.woocommerce-Price-amount bdi")

                # Stock
                stock_tag = item.select_one("p.stock")
                if stock_tag:
                    availability = "In Stock" if "in-stock" in stock_tag.get("class", []) else "Out of Stock"
                else:
                    btn = item.select_one("a.add_to_cart_button")
                    availability = "In Stock" if btn else "Out of Stock"

                products.append({
                    "Site":         "laplink.lk",
                    "Product Name": name.text.strip()       if name  else "N/A",
                    "Price (LKR)":  clean_price(price.text) if price else "N/A",
                    "Availability": availability,
                    "Scraped At":   datetime.now().strftime("%Y-%m-%d %H:%M"),
                })

            print(f"  Page {page}: {len(items)} products scraped")

            # Check if next page exists
            next_btn = soup.select_one("a.next.page-numbers")
            if not next_btn:
                print(f"  No more pages. Stopping.")
                break

            page += 1

    finally:
        driver.quit()

    print(f"  ✅ Total from laplink.lk: {len(products)} products\n")
    return products


# ══════════════════════════════════════════════════════
# SCRAPER 2 — nanotek.lk
# Uses requests — confirmed working
# Selector: li.ty-catPage-productListItem
# Name: h1, Price: h2, Stock: text in card
# ══════════════════════════════════════════════════════
def scrape_nanotek():
    print("Scraping nanotek.lk ...")
    products = []
    page = 1

    while True:
        url = f"https://www.nanotek.lk/category/laptop?page={page}"

        try:
            response = requests.get(url, headers=HEADERS, timeout=15)
        except requests.exceptions.ConnectTimeout:
            print(f"  ⚠️  Page {page}: connection timed out. Retrying once...")
            try:
                response = requests.get(url, headers=HEADERS, timeout=30)
            except Exception:
                print(f"  ⚠️  Page {page}: failed again. Saving what we have.")
                break
        except requests.exceptions.ConnectionError:
            print(f"  ⚠️  Connection lost. Saving what we have.")
            break

        soup = BeautifulSoup(response.text, "html.parser")
        items = soup.select("li.ty-catPage-productListItem")

        if not items:
            print(f"  Page {page}: no products found. Stopping.")
            break

        for item in items:
            name  = item.select_one("h1")
            price = item.select_one("h2")
            full_text = item.get_text(" ", strip=True)

            if re.search(r"in\s*stock", full_text, re.IGNORECASE):
                availability = "In Stock"
            elif re.search(r"out of stock|coming soon|pre order", full_text, re.IGNORECASE):
                availability = "Out of Stock"
            else:
                availability = "N/A"

            products.append({
                "Site":         "nanotek.lk",
                "Product Name": name.text.strip()       if name  else "N/A",
                "Price (LKR)":  clean_price(price.text) if price else "N/A",
                "Availability": availability,
                "Scraped At":   datetime.now().strftime("%Y-%m-%d %H:%M"),
            })

        print(f"  Page {page}: {len(items)} products scraped")
        page += 1

    print(f"  ✅ Total from nanotek.lk: {len(products)} products\n")
    return products
# ══════════════════════════════════════════════════════
# SAVE TO EXCEL
# ══════════════════════════════════════════════════════
def save_to_excel(all_products):
    from openpyxl.styles import Font, PatternFill, Alignment

    df = pd.DataFrame(all_products)
    df["Price (LKR)"] = pd.to_numeric(df["Price (LKR)"], errors="coerce")
    df = df.sort_values("Price (LKR)").reset_index(drop=True)

    filename = f"laptop_prices_{datetime.now().strftime('%Y-%m-%d')}.xlsx"

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Laptop Prices")
        ws = writer.sheets["Laptop Prices"]

        for cell in ws[1]:
            cell.font      = Font(bold=True, color="FFFFFF")
            cell.fill      = PatternFill("solid", fgColor="2F5496")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = max_len + 4

        ws.freeze_panes = "A2"

    print(f"\n✅ Done! Saved {len(all_products)} products → {filename}")


# ══════════════════════════════════════════════════════
# RUN
# ══════════════════════════════════════════════════════
if __name__ == "__main__":
    import os, sys

    os.system("cls")
    print("=" * 50)
    print("   LAPTOP PRICE SCRAPER")
    print("   Rajan Electronics — Daily Price Tracker")
    print("=" * 50)
    print()
    print("Starting... please don't close this window.")
    print()

    all_products = []

    try:
        all_products += scrape_nanotek()
    except Exception as e:
        print(f"  ⚠️  nanotek failed: {e}")

    try:
        all_products += scrape_laplink()
    except Exception as e:
        print(f"  ⚠️  laplink failed: {e}")

    if all_products:
        save_to_excel(all_products)
        print()
        print("=" * 50)
        print(f"  SUCCESS! {len(all_products)} products saved.")
        print("  Check the Excel file in this folder.")
        print("=" * 50)
    else:
        print("⚠️  No products scraped. Check your internet.")

    print()
    input("Press ENTER to close...")