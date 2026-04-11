
# 🖥️ Laptop Price Scraper

A Python automation tool that visits Sri Lankan electronics websites daily, extracts laptop pricing data, and delivers a clean, formatted Excel report — automatically.

Built as a real freelance project for a laptop and electronics retailer in Sri Lanka.

---

## 🎯 What It Does

- Scrapes laptop **name, price, and availability** from multiple competitor sites
- Handles both server-rendered and JavaScript-rendered websites
- Cleans and formats all price data (removes currency symbols, converts to numbers)
- Exports a sorted, styled **Excel file** ready for business use
- Packaged as a **standalone .exe** — no technical knowledge required to run

---

## 🌐 Sites Covered

| Site | Method | Products |
|---|---|---|
| nanotek.lk | requests + BeautifulSoup | 160+ laptops |
| laplink.lk | Selenium (JS-rendered) | 60+ laptops |
| tulipcom.lk | ❌ Blocked by site | — |
| sense.lk | ❌ Blocked by site | — |

---

## 📊 Sample Output

| Product Name | Price (LKR) | Availability | Site | Scraped At |
|---|---|---|---|---|
| Asus Vivobook Go 15 Ryzen 3 | 147,000 | In Stock | nanotek.lk | 2026-04-11 08:00 |
| ASUS TUF Gaming F16 i7 RTX 4050 | 399,000 | In Stock | nanotek.lk | 2026-04-11 08:00 |
| Acer Aspire Lite AL16 i3 13th Gen | 138,000 | Out of Stock | laplink.lk | 2026-04-11 08:00 |

---

## 🛠️ Tech Stack

| Tool | Purpose |
|---|---|
| Python 3 | Core language |
| requests | Fetches HTML from server-rendered sites |
| BeautifulSoup4 | Parses and extracts data from HTML |
| Selenium | Controls Chrome browser for JS-rendered sites |
| webdriver-manager | Auto-manages ChromeDriver versions |
| pandas | Organizes data into tables |
| openpyxl | Creates formatted Excel output |
| PyInstaller | Packages script into standalone .exe |
| re | Cleans currency symbols from price text |

---

## 🚀 How to Run (Developers)

**1. Clone the repo**
```bash
git clone https://github.com/yourusername/laptop-price-scraper.git
cd laptop-price-scraper
```

**2. Create and activate virtual environment**
```bash
python -m venv venv
venv\Scripts\activate      # Windows
source venv/bin/activate   # Mac/Linux
```

**3. Install dependencies**
```bash
pip install -r requirements.txt
```

**4. Run the scraper**
```bash
python scraper.py
```

The Excel file will appear in the same folder with today's date as the filename.

---

## 📦 Build the .EXE (for client delivery)

```bash
pyinstaller --onefile --console `
  --hidden-import=selenium.webdriver.chrome.webdriver `
  --hidden-import=selenium.webdriver.chrome.service `
  --hidden-import=selenium.webdriver.chrome.options `
  --hidden-import=selenium.webdriver.remote.webdriver `
  --hidden-import=selenium.webdriver.common.service `
  --hidden-import=webdriver_manager.chrome `
  --hidden-import=webdriver_manager.core.driver_cache `
  --name "LaptopScraper" scraper.py
```

Output: `dist/LaptopScraper.exe`

---

## 📁 Project Structure

```
laptop-price-scraper/
├── scraper.py          # Main scraper — all logic lives here
├── requirements.txt    # Python dependencies
├── README.md           # This file
└── .gitignore          # Excludes venv/, dist/, Excel files
```

---

## 🔧 How to Add a New Site

1. Fetch the site with `requests` and check the status code
2. Scan the page tags to find the product card class
3. Print the first product's full text to confirm data is there
4. If products show 0 despite status 200 — switch to Selenium (JS-rendered)
5. Write a new `scrape_sitename()` function following the same pattern
6. Add it to the `if __name__ == "__main__"` block

---

## ⚠️ Known Limitations

- **tulipcom.lk and sense.lk** block automated requests — would require rotating proxies or stealth Selenium to bypass
- **Network timeouts** are handled gracefully — script retries once then saves whatever data it already collected
- ChromeDriver is downloaded automatically on first run (requires internet)

---

## 👨‍💻 Author

Built by **[S.D.L.W.Silva]** — Python Developer & Freelancer
- Upwork: [https://www.upwork.com/freelancers/~0142322f5f5efe6e41] @Dinushka L.
- Fiverr: [https://www.fiverr.com/silvadi]@silvadi
- GitHub: [https://github.com/Dinushka110797]

---

## 📄 License

MIT License — free to use and modify.