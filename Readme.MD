# 1. Install dependencies
pip install selenium webdriver-manager beautifulsoup4 lxml openpyxl requests

# 2. Run by category
python3 indiamart_scraper.py --category "home decor"
python3 indiamart_scraper.py --category "apparel"

# 3. Run multiple categories at once
python3 indiamart_scraper.py --multi --categories "home decor,apparel" --output contacts

# 4. Run with more data
python3 indiamart_scraper.py --category "home decor" --pages 5 --max-details 50

# 5. Run by direct URL
python3 indiamart_scraper.py --url "https://dir.indiamart.com/impcat/home-decor-items.html"




# 6. for solar panel

python3 indiamart_scraper.py --url "https://dir.indiamart.com/impcat/solar-panels.html"