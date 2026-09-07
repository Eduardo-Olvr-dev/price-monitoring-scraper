# Price Monitoring Scraper

Automated competitor price monitoring using Python and Playwright.

##  Description

This project automates the process of tracking competitor pricing for a retail business (liquor store). It scrapes product prices from multiple competitor websites and consolidates the data into a single Excel report, replacing what was previously a manual, time-consuming process.

The tool checks prices across major retailers — **Walmart, Sam's Club, Soriana, and Bodegas Alianza** — covering close to 300 products, and outputs a ready-to-use spreadsheet for pricing decisions.

##  Tech Stack

- **Python 3.11**
- **Playwright** — browser automation for dynamic, JavaScript-rendered pages
- **Pandas** — data processing and Excel export

##  How It Works

1. Playwright launches a headless browser and navigates to each competitor's product pages
2. Product names, prices, and metadata are extracted from the rendered page
3. Data is cleaned and structured with Pandas
4. Results are consolidated into `concentrado.xlsx`, ready for business review

##  Setup & Usage

```bash
# Clone the repository
git clone https://github.com/Eduardo-Olvr-dev/price-monitoring-scraper.git
cd price-monitoring-scraper

# Create and activate a virtual environment
python -m venv .venv
.venv\Scripts\activate      # Windows
source .venv/bin/activate   # macOS/Linux

# Install dependencies
pip install -r requirements.txt
playwright install

# Run the script
python actualizar_precios.py
```

##  Impact

This automation is in active use to support real-time pricing decisions for a retail business, eliminating hours of manual price-checking per week.

##  Possible Improvements

- Schedule automatic runs (cron / Task Scheduler)
- Add a simple dashboard to visualize price trends over time
- Expose results through a small API instead of a static Excel file
