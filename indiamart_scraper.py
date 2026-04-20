"""
IndiaMART Business Contact Scraper  v8.0
==========================================
What's new vs v7:
  • companyDetails nested object fully unpacked (phone/email were hidden there)
  • Multi-category support: scrape Home Decor, Apparel, or any list of categories
  • CATEGORY_URLS dict — just pass --category "home decor" or --category "apparel"
  • All categories run in one shot with a single --multi flag
  • Better Apify field coverage (companyDetails.phone, companyDetails.email, etc.)

Requirements:
    pip install requests selenium webdriver-manager beautifulsoup4 lxml openpyxl

Usage:
    # Single category URL (as before):
    python indiamart_scraper.py --url "https://dir.indiamart.com/impcat/solar-panels.html"

    # By category name:
    python indiamart_scraper.py --category "home decor"
    python indiamart_scraper.py --category "apparel"
    python indiamart_scraper.py --category "solar panels"

    # All categories at once:
    python indiamart_scraper.py --multi

    # Custom category list:
    python indiamart_scraper.py --multi --categories "home decor,apparel,solar panels"
"""

import argparse, csv, hashlib, json, logging, random, re, sys, time, urllib.parse
from dataclasses import dataclass
from datetime import datetime
from typing import Optional
from urllib.parse import urlparse, urlencode, parse_qs, urlunparse

import requests as _req
from bs4 import BeautifulSoup

# ──────────────────────────────────────────────────────────────────────────────
logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s [%(levelname)s] %(message)s",
                    datefmt="%H:%M:%S")
log = logging.getLogger(__name__)

# ──────────────────────────────────────────────────────────────────────────────
# ★  CATEGORY DIRECTORY  — add more as needed
# ──────────────────────────────────────────────────────────────────────────────
CATEGORY_URLS = {
    # Home & Decor
    "home decor":          "https://dir.indiamart.com/impcat/home-decor-items.html",
    "home furnishing":     "https://dir.indiamart.com/impcat/home-furnishing.html",
    "furniture":           "https://dir.indiamart.com/impcat/furniture.html",
    "curtains":            "https://dir.indiamart.com/impcat/curtains.html",
    "bed linen":           "https://dir.indiamart.com/impcat/bed-linen.html",
    "handicrafts":         "https://dir.indiamart.com/impcat/handicraft-items.html",
    "candles":             "https://dir.indiamart.com/impcat/candles.html",
    "wall art":            "https://dir.indiamart.com/impcat/wall-painting.html",
    "rugs":                "https://dir.indiamart.com/impcat/rugs.html",

    # Apparel & Garments
    "apparel":             "https://dir.indiamart.com/impcat/readymade-garments.html",
    "garments":            "https://dir.indiamart.com/impcat/readymade-garments.html",
    "readymade garments":  "https://dir.indiamart.com/impcat/readymade-garments.html",
    "ethnic wear":         "https://dir.indiamart.com/impcat/ethnic-wear.html",
    "sarees":              "https://dir.indiamart.com/impcat/sarees.html",
    "kurtis":              "https://dir.indiamart.com/impcat/kurtis.html",
    "t-shirts":            "https://dir.indiamart.com/impcat/t-shirts.html",
    "shirts":              "https://dir.indiamart.com/impcat/shirts.html",
    "women clothing":      "https://dir.indiamart.com/impcat/womens-clothing.html",
    "kids clothing":       "https://dir.indiamart.com/impcat/kids-wear.html",
    "fabric":              "https://dir.indiamart.com/impcat/fabric.html",
    "cotton yarn":         "https://dir.indiamart.com/impcat/cotton-yarn.html",

    # Industrial / Other
    "solar panels":        "https://dir.indiamart.com/impcat/solar-panels.html",
    "industrial valves":   "https://dir.indiamart.com/impcat/industrial-valves.html",
    "pumps":               "https://dir.indiamart.com/impcat/pumps-motors.html",
    "led lights":          "https://dir.indiamart.com/impcat/led-lights.html",
}

# Default multi-run categories (edit to suit your needs)
DEFAULT_MULTI_CATEGORIES = [
    "home decor",
    "apparel",
    "home furnishing",
    "handicrafts",
    "fabric",
    "ethnic wear",
]

APIFY_KEY  = "YOUR_APIFY_API_KEY_HERE"
APIFY_BASE = "https://api.apify.com/v2"
APIFY_ACTORS = [
    "natanielsantos/indiamart-scraper",
    "codingfrontend/indiamart-search-scraper",
    "aadyantha/indiamart-search-scrapper",
    "thirdwatch/indiamart-supplier-scraper",
]
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:124.0) Gecko/20100101 Firefox/124.0",
]

# ──────────────────────────────────────────────────────────────────────────────
# Data model
# ──────────────────────────────────────────────────────────────────────────────
@dataclass
class Contact:
    name: str = ""; company: str = ""; email: str = ""; phone: str = ""
    location: str = ""; category: str = ""; gst: str = ""; address: str = ""
    products: str = ""; profile_url: str = ""; company_url: str = ""; source: str = ""

    def dedup_key(self):
        return hashlib.md5(
            f"{self.company.lower().strip()}|{self.phone}|{self.email}".encode()
        ).hexdigest()

    def company_key(self):
        return re.sub(r"[^a-z0-9]", "", self.company.lower())[:40]

    def is_empty(self):
        return not any([self.name, self.company, self.email, self.phone])

# ──────────────────────────────────────────────────────────────────────────────
# Text helpers
# ──────────────────────────────────────────────────────────────────────────────
def clean(v) -> str:
    return re.sub(r"\s+", " ", str(v or "")).strip()

def norm_phone(raw: str) -> str:
    d = re.sub(r"[^\d]", "", str(raw or ""))
    if d.startswith("91") and len(d) == 12: d = d[2:]
    d = d.lstrip("0")
    return d if 7 <= len(d) <= 10 else ""

def norm_email(raw: str) -> str:
    raw = clean(raw).lower()
    if not raw or any(x in raw for x in ["indiamart","apify","example","test@"]): return ""
    return raw if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]{2,}", raw) else ""

def phones_in(text: str) -> list:
    found = []
    for pat in [r"\+91[\s\-]?\d{5}[\s\-]?\d{5}", r"\b[6-9]\d{9}\b"]:
        for m in re.finditer(pat, text):
            n = norm_phone(m.group())
            if n and n not in found: found.append(n)
    return found

def emails_in(text: str) -> list:
    return [e.lower() for e in re.findall(
        r"[a-zA-Z0-9_.+\-]+@[a-zA-Z0-9\-]+\.[a-zA-Z0-9.\-]{2,}", text)
        if not any(x in e.lower() for x in ["indiamart","apify","example","noreply","test@"])]

def pick(d: dict, *keys) -> str:
    for k in keys:
        v = d.get(k)
        if v and str(v).strip(): return str(v).strip()
    return ""

def pick_nested(d: dict, nested_key: str, *keys) -> str:
    """Pick from a nested dict: d[nested_key][key]"""
    sub = d.get(nested_key)
    if isinstance(sub, dict):
        return pick(sub, *keys)
    return ""

# ──────────────────────────────────────────────────────────────────────────────
# URL helpers
# ──────────────────────────────────────────────────────────────────────────────
def norm_url(url: str) -> str:
    p = urlparse(url)
    if p.netloc in ("m.indiamart.com","www.indiamart.com"):
        p = p._replace(netloc="dir.indiamart.com")
    return urlunparse(p._replace(scheme="https"))

def build_page_url(base: str, n: int) -> str:
    p = urlparse(base)
    q = parse_qs(p.query, keep_blank_values=True)
    q["page"] = [str(n)]
    return urlunparse(p._replace(query=urlencode(q, doseq=True)))

def slug_to_query(url: str) -> str:
    parts = [x for x in urlparse(url).path.split("/") if x]
    return (parts[-1].replace(".html","").replace("-"," ") if parts else "suppliers")

# ──────────────────────────────────────────────────────────────────────────────
# __INITIAL_STATE__ helpers
# ──────────────────────────────────────────────────────────────────────────────
def get_state(html: str) -> Optional[dict]:
    m = re.search(r'window\.__INITIAL_STATE__\s*=\s*(\{)', html)
    if not m: return None
    s, depth = m.start(1), 0
    for i in range(s, min(s + 3_000_000, len(html))):
        if html[i] == '{':   depth += 1
        elif html[i] == '}':
            depth -= 1
            if depth == 0:
                raw = html[s:i+1]
                try: return json.loads(raw)
                except:
                    try: return json.loads(re.sub(r'\bundefined\b','null',raw))
                    except: return None
    return None

def deep_get(obj, key, depth=0):
    if depth > 8: return None
    if isinstance(obj, dict):
        if key in obj: return obj[key]
        for v in obj.values():
            r = deep_get(v, key, depth+1)
            if r is not None: return r
    elif isinstance(obj, list):
        for item in obj[:5]:
            r = deep_get(item, key, depth+1)
            if r is not None: return r
    return None

def find_listing_arrays(obj, result, depth=0):
    if depth > 8: return
    if isinstance(obj, list) and len(obj) >= 3:
        sample = [x for x in obj[:5] if isinstance(x, dict)]
        if sample:
            keys = set()
            for s in sample: keys.update(s.keys())
            if keys & {"companyName","lcname","dtlpgurl","gcd","glid",
                        "productName","prdtname","sellerName","mcat","cityName","cmpyNm"}:
                result.append(obj)
    if isinstance(obj, dict):
        for v in obj.values(): find_listing_arrays(v, result, depth+1)
    elif isinstance(obj, list):
        for item in obj[:5]: find_listing_arrays(item, result, depth+1)

def fill_from_state(obj, c: Contact, depth=0):
    if depth > 10 or not isinstance(obj, dict): return
    for k, v in obj.items():
        if not c.phone  and k in ("mobile","mobileNumber","mob","mno","phone","phoneNo","contactMobile"):
            n = norm_phone(str(v or ""))
            if n: c.phone = n
        if not c.email  and k in ("email","emailId","email_id","emailAddress","seller_email"):
            e = norm_email(str(v or ""))
            if e: c.email = e
        if not c.company and k in ("companyName","lcname","cmpyNm","company","sellerName","name"):
            c.company = clean(v or "")
        if not c.name   and k in ("contactPerson","cp","cper","personName","cpName","ownerName","contactName"):
            c.name = clean(v or "")
        if not c.location and k in ("cityName","city","cty","location","state","stateName"):
            c.location = clean(v or "")
        if not c.gst    and k in ("gst","gstin","gstNumber","gstNo"):
            c.gst = clean(v or "")
        if not c.address and k in ("address","fullAddress","companyAddress"):
            c.address = clean(v or "")
        if isinstance(v, dict): fill_from_state(v, c, depth+1)
        elif isinstance(v, list):
            for item in v[:5]:
                if isinstance(item, dict): fill_from_state(item, c, depth+1)

# ──────────────────────────────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════
#  ENGINE 1 — SELENIUM
# ══════════════════════════════════════════════════════════════════════════════
# ──────────────────────────────────────────────────────────────────────────────
def make_driver(headless=True):
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    try:
        from webdriver_manager.chrome import ChromeDriverManager
        svc = Service(ChromeDriverManager().install())
    except: svc = Service()
    opts = Options()
    if headless: opts.add_argument("--headless=new")
    for a in ["--no-sandbox","--disable-dev-shm-usage","--window-size=1280,900",
              "--disable-gpu","--disable-blink-features=AutomationControlled",
              f"--user-agent={random.choice(USER_AGENTS)}","--lang=en-IN"]:
        opts.add_argument(a)
    opts.add_experimental_option("excludeSwitches",["enable-automation"])
    opts.add_experimental_option("useAutomationExtension",False)
    d = webdriver.Chrome(service=svc, options=opts)
    d.execute_script("Object.defineProperty(navigator,'webdriver',{get:()=>undefined})")
    d.execute_cdp_cmd("Network.setUserAgentOverride",{"userAgent":random.choice(USER_AGENTS)})
    return d

def get_html(driver, url, css="body", scroll=True, pause=2.0) -> str:
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.common.by import By
    driver.get(url)
    try: WebDriverWait(driver,15).until(EC.presence_of_element_located((By.CSS_SELECTOR,css)))
    except: pass
    if scroll:
        driver.execute_script("window.scrollTo(0,document.body.scrollHeight*0.5);")
        time.sleep(0.7)
        driver.execute_script("window.scrollTo(0,document.body.scrollHeight);")
        time.sleep(0.5)
        driver.execute_script("window.scrollTo(0,0);")
    time.sleep(pause)
    return driver.page_source

def detect_category(html, url) -> str:
    state = get_state(html)
    if state:
        for crumb in (state.get("breadcrumb") or []):
            if isinstance(crumb, dict):
                for v in crumb.values():
                    if isinstance(v, dict) and "mcatName" in v: return v["mcatName"]
    m = re.search(r'<h1[^>]*>(.*?)</h1>', html, re.DOTALL)
    if m: return re.sub(r'<[^>]+>','',m.group(1)).strip()
    parts = [p for p in urlparse(url).path.split("/") if p]
    return (parts[-1].replace(".html","").replace("-"," ").title()) if parts else ""

def parse_category_html(html, category) -> tuple:
    contacts, detail_urls, company_urls, seen = [], [], [], set()
    total_pages = 1
    soup = BeautifulSoup(html,"lxml")

    state = get_state(html)
    if state:
        log.info("  ✅ __INITIAL_STATE__ found")
        cands = []
        find_listing_arrays(state, cands)
        best = max(cands, key=len, default=[])
        log.info("  Listing array: %d items", len(best))
        for item in best:
            if not isinstance(item, dict): continue
            c = Contact(category=category, source="selenium")
            c.company  = clean(pick(item,"companyName","lcname","cmpyNm","sellerName"))
            c.name     = clean(pick(item,"contactPerson","cp","cper","cpName"))
            c.phone    = norm_phone(pick(item,"mobile","mobileNumber","mob","phone","mno"))
            c.email    = norm_email(pick(item,"email","emailId","email_id"))
            c.location = clean(pick(item,"cityName","city","cty","location"))
            c.gst      = clean(pick(item,"gst","gstin","gstNumber"))
            raw_d = pick(item,"dtlpgurl","detail_page_url","url","prodUrl","prdurl")
            if raw_d:
                if raw_d.startswith("//"): raw_d = "https:"+raw_d
                elif raw_d.startswith("/"): raw_d = "https://www.indiamart.com"+raw_d
                c.profile_url = raw_d
                if raw_d not in detail_urls: detail_urls.append(raw_d)
            raw_co = pick(item,"companyUrl","catalogUrl","desktopCatalogUrl","profileUrl")
            if raw_co:
                if raw_co.startswith("//"): raw_co = "https:"+raw_co
                c.company_url = raw_co
                if raw_co not in company_urls: company_urls.append(raw_co)
            if not c.is_empty():
                key = c.dedup_key()
                if key not in seen: seen.add(key); contacts.append(c)
        for k in ["totalPages","total_pages","pageCount"]:
            v = deep_get(state, k)
            if v:
                try: total_pages = int(v); break
                except: pass
        if total_pages == 1:
            for k in ["totalCount","total_count","count","totalResults"]:
                v = deep_get(state, k)
                if v:
                    try: total_pages = max(1,(int(v)+27)//28); break
                    except: pass
    else:
        log.warning("  No __INITIAL_STATE__")

    cards = soup.select(".template7-product-card")
    log.info("  HTML cards: %d", len(cards))
    for card in cards:
        c = Contact(category=category, source="selenium")
        el = card.select_one(".template7-seller-name")
        if el: c.company = clean(el.get_text())
        el = card.select_one(".cityPointD")
        if el: c.location = clean(el.get_text())
        el = card.select_one(".cp")
        if el: c.name = clean(el.get_text())
        bo = card.select_one(".bo")
        if bo:
            for attr in ["data-mobile","data-mob","data-phone","data-contact","data-num","data-value"]:
                n = norm_phone(bo.get(attr,""))
                if n: c.phone = n; break
            if not c.phone:
                m = re.search(r"[6-9]\d{9}", bo.get("onclick",""))
                if m: c.phone = m.group()
        for a in card.select("a[href*='proddetail']"):
            from urllib.parse import urljoin
            full = urljoin("https://www.indiamart.com", a["href"])
            if full not in detail_urls: detail_urls.append(full)
            c.profile_url = c.profile_url or full
        if not c.is_empty():
            key = c.dedup_key()
            if key not in seen: seen.add(key); contacts.append(c)
            else:
                for ex in contacts:
                    if ex.dedup_key() == key:
                        if not ex.phone and c.phone: ex.phone = c.phone
                        break

    for a in soup.find_all("a", href=True):
        from urllib.parse import urljoin
        full = urljoin("https://www.indiamart.com", a["href"])
        if "/proddetail/" in full and full not in detail_urls: detail_urls.append(full)
        if re.search(r"indiamart\.com/[a-z0-9][a-z0-9\-]+/?$", full):
            if full not in company_urls: company_urls.append(full)

    log.info("  Contacts:%d | Detail:%d | Company URLs:%d | Pages:%d",
             len(contacts), len(detail_urls), len(company_urls), total_pages)
    return contacts, detail_urls, company_urls, total_pages

def parse_detail_page(html, category) -> Optional[Contact]:
    c = Contact(category=category, source="selenium")
    state = get_state(html)
    if state: fill_from_state(state, c)
    soup = BeautifulSoup(html,"lxml")
    if not c.phone:
        for a in soup.select("a[href^='tel:']"):
            n = norm_phone(a["href"].replace("tel:",""))
            if n: c.phone = n; break
        if not c.phone:
            bo = soup.select_one(".bo")
            if bo:
                for attr in ["data-mobile","data-mob","data-phone","data-contact","data-num"]:
                    n = norm_phone(bo.get(attr,""))
                    if n: c.phone = n; break
        if not c.phone:
            ps = phones_in(html)
            if ps: c.phone = ps[0]
    if not c.email:
        for a in soup.select("a[href^='mailto:']"):
            e = norm_email(a["href"].replace("mailto:",""))
            if e: c.email = e; break
        if not c.email:
            es = emails_in(html)
            if es: c.email = es[0]
    if not c.company:
        el = soup.select_one(".template7-seller-name,.lcname,.company-name,h1")
        if el: c.company = clean(el.get_text())
    if not c.location:
        el = soup.select_one(".cityPointD,.cty-t,.location,.city")
        if el: c.location = clean(el.get_text())
    if not c.name:
        el = soup.select_one(".cp,.csn,.cper,.contact-person")
        if el: c.name = clean(el.get_text())
    return c if not c.is_empty() else None

def extract_email_from_company_page(html: str) -> str:
    state = get_state(html)
    if state:
        c = Contact()
        fill_from_state(state, c)
        if c.email: return c.email
    soup = BeautifulSoup(html,"lxml")
    for a in soup.select("a[href^='mailto:']"):
        e = norm_email(a["href"].replace("mailto:",""))
        if e: return e
    for e in emails_in(html):
        return e
    return ""

def run_selenium(url, max_pages, delay, max_details, headless, category_name="") -> list:
    log.info("═"*56)
    log.info("  SELENIUM: %s", category_name or url)
    log.info("═"*56)
    try:
        driver = make_driver(headless)
    except Exception as e:
        log.error("Chrome start failed: %s", e); return []

    contacts, seen, all_detail, all_company = [], set(), [], []
    try:
        html = get_html(driver, url, ".template7-product-card,.template7-products-grid", pause=2.5)
        log.info("Page 1: %d chars", len(html))
        category = detect_category(html, url) or category_name
        log.info("Category: %s", category)

        pc, du, cu, total = parse_category_html(html, category)
        total = min(total, max_pages)
        log.info("Pages: %d", total)
        for c in pc:
            k = c.dedup_key()
            if k not in seen: seen.add(k); contacts.append(c)
        for u in du:
            if u not in all_detail: all_detail.append(u)
        for u in cu:
            if u not in all_company: all_company.append(u)

        for pn in range(2, total+1):
            log.info("Page %d/%d …", pn, total)
            time.sleep(delay + random.uniform(0.5,1.5))
            ph = get_html(driver, build_page_url(url,pn), ".template7-product-card", pause=2.0)
            pc2,du2,cu2,_ = parse_category_html(ph, category)
            for c in pc2:
                k = c.dedup_key()
                if k not in seen: seen.add(k); contacts.append(c)
            for u in du2:
                if u not in all_detail: all_detail.append(u)
            for u in cu2:
                if u not in all_company: all_company.append(u)
            log.info("  Total: %d contacts", len(contacts))

        # Detail pages → phones
        cap = min(len(all_detail), max_details)
        log.info("Detail pages: %d/%d", cap, len(all_detail))
        for i, durl in enumerate(all_detail[:cap]):
            log.info("  [%d/%d] %s", i+1, cap, durl.split("/proddetail/")[-1][:40])
            time.sleep(delay*0.5 + random.uniform(0.2,0.8))
            dhtml = get_html(driver, durl, "body", scroll=False, pause=1.5)
            dc = parse_detail_page(dhtml, category)
            if not dc: continue
            k = dc.dedup_key()
            if k in seen:
                for ex in contacts:
                    if ex.dedup_key() == k:
                        if not ex.phone and dc.phone:
                            ex.phone = dc.phone
                            log.info("    📞 %s → %s", dc.phone, ex.company[:28])
                        if not ex.email and dc.email:
                            ex.email = dc.email
                            log.info("    📧 %s → %s", dc.email, ex.company[:28])
                        if not ex.name    and dc.name:    ex.name    = dc.name
                        if not ex.location and dc.location: ex.location = dc.location
                        if not ex.company_url and dc.company_url: ex.company_url = dc.company_url
                        break
            else:
                seen.add(k); contacts.append(dc)
                if dc.phone or dc.email:
                    log.info("    ✅ %s | 📞%s | 📧%s", dc.company[:26], dc.phone, dc.email[:20])

        # Company pages → emails
        for c in contacts:
            if c.company_url and c.company_url not in all_company:
                all_company.append(c.company_url)
        ecap = min(len(all_company), max_details)
        log.info("Company pages for emails: %d/%d", ecap, len(all_company))
        email_cache = {}
        for i, curl in enumerate(all_company[:ecap]):
            if curl in email_cache: continue
            log.info("  [%d/%d] %s", i+1, ecap, curl[:55])
            time.sleep(delay*0.4 + random.uniform(0.1,0.5))
            chtml = get_html(driver, curl, "body", scroll=False, pause=1.2)
            email = extract_email_from_company_page(chtml)
            email_cache[curl] = email
            if email: log.info("    📧 %s", email)

        for c in contacts:
            if not c.email:
                if c.company_url:
                    e = email_cache.get(c.company_url,"")
                    if e: c.email = e
                if not c.email:
                    co_key = re.sub(r"[^a-z0-9]","",c.company.lower())[:20]
                    for url_, email in email_cache.items():
                        if email and co_key and len(co_key)>5 and co_key in url_.lower():
                            c.email = email; break

    finally:
        driver.quit()
        log.info("Selenium done: %d contacts", len(contacts))
    return contacts

# ──────────────────────────────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════
#  ENGINE 2 — APIFY  (★ v8: unpacks companyDetails nested object)
# ══════════════════════════════════════════════════════════════════════════════
# ──────────────────────────────────────────────────────────────────────────────
def _apify_post(path, data):
    try:
        r = _req.post(f"{APIFY_BASE}{path}", params={"token":APIFY_KEY},
                      json=data, timeout=60)
        if r.status_code in (200,201): return r.json().get("data",{})
        log.debug("Apify POST %s → %d: %s", path, r.status_code, r.text[:200])
    except Exception as e: log.debug("Apify POST: %s",e)
    return None

def _apify_get(path, params=None):
    try:
        p = {"token":APIFY_KEY}
        if params: p.update(params)
        r = _req.get(f"{APIFY_BASE}{path}", params=p, timeout=60)
        if r.status_code == 200: return r.json()
    except Exception as e: log.debug("Apify GET: %s",e)
    return None

def apify_verify() -> bool:
    r = _apify_get("/users/me")
    if r and "data" in r:
        u = r["data"]
        log.info("  Apify: %s | plan: %s", u.get("username","?"),
                 u.get("plan",{}).get("id","?"))
        return True
    log.warning("  Apify key invalid"); return False

def apify_wait(run_id, timeout=300) -> bool:
    start = time.time()
    while time.time()-start < timeout:
        r = _apify_get(f"/actor-runs/{run_id}")
        if r:
            status = r.get("data",{}).get("status","")
            elapsed = int(time.time()-start)
            if status == "SUCCEEDED": log.info("  ✅ Done in %ds", elapsed); return True
            if status in ("FAILED","ABORTED","TIMED-OUT"):
                log.warning("  ❌ %s", status); return False
            log.info("  ⏳ [%ds] %s …", elapsed, status)
        time.sleep(6)
    log.warning("  Timeout"); return False

def apify_results(run_id) -> list:
    r = _apify_get(f"/actor-runs/{run_id}/dataset/items")
    if isinstance(r,list): log.info("  📦 %d items", len(r)); return r
    if isinstance(r,dict):
        items = r.get("data",{}).get("items", r.get("items",[]))
        log.info("  📦 %d items", len(items)); return items
    return []

def apify_run(actor_slug, input_data) -> Optional[str]:
    result = _apify_post(f"/acts/{actor_slug.replace('/','~')}/runs", input_data)
    if result and result.get("id"):
        log.info("  ✅ Started %s (run %s)", actor_slug, result["id"])
        return result["id"]
    return None

def apify_inputs(query, max_r, base_url) -> list:
    su = f"https://dir.indiamart.com/search.mp?ss={urllib.parse.quote_plus(query)}"
    return [
        {"startUrls":[{"url": su}],       "maxItems": max_r},
        {"startUrls":[{"url": base_url}], "maxItems": max_r},
        {"search":       query,           "maxItems": max_r},
        {"searchQuery":  query,           "maxResults": max_r},
        {"keyword":      query,           "maxItems": max_r},
        {"queries":      [query],         "maxItems": max_r},
        {"url":          su,              "limit":    max_r},
        {"searchTerms":  [query],         "maxResults": max_r},
    ]

def apify_normalise(item: dict, category: str) -> Contact:
    """
    ★ KEY FIX in v8: Unpack the nested 'companyDetails' object.
    
    natanielsantos actor returns:
      {
        "url": "...",
        "title": "600W Solar Power Panel",
        "description": "...",
        "mcatName": "Solar Panels",
        "companyDetails": {
          "name":    "Servokon Systems Limited",
          "address": "Noida, Uttar Pradesh",
          "phone":   "9876543210",          ← HERE
          "email":   "info@servokon.com",   ← HERE
          "contactPerson": "Raj Kumar",     ← HERE
          "gst":     "09ABCDE1234F1Z5",     ← HERE
          "city":    "Noida",
          "state":   "Uttar Pradesh",
        }
      }
    """
    c = Contact(category=category, source="apify")

    # ── companyDetails (nested) — primary source ───────────────────────
    cd = item.get("companyDetails", {})
    if not isinstance(cd, dict): cd = {}

    c.company = clean(
        pick(cd, "name","companyName","company") or
        pick(item,"company","companyName","company_name","name","seller_name",
                  "supplierName","title","businessName","firm_name","lcname")
    )
    c.name = clean(
        pick(cd, "contactPerson","contact","person","ownerName","cp") or
        pick(item,"contact","contactPerson","contact_person","person","ownerName")
    )
    c.phone = norm_phone(
        pick(cd, "phone","mobile","mobileNumber","phoneNumber","mob","contactMobile") or
        pick(item,"phone","phoneNumber","phone_number","mobile","mobileNumber",
                  "seller_phone","contact_phone","tel","Mobile","contactNumber","mob")
    )
    c.email = norm_email(
        pick(cd, "email","emailAddress","emailId","email_id","mail") or
        pick(item,"email","emailAddress","email_address","mail","seller_email",
                  "emailId","e_mail","Email","contact_email")
    )
    # Location: prefer city+state combo
    city  = pick(cd,"city","cityName") or pick(item,"city","cityName","location","lcity","City")
    state = pick(cd,"state","stateName") or pick(item,"state","seller_state","State","region")
    addr  = pick(cd,"address","fullAddress") or pick(item,"address","fullAddress","companyAddress")
    if city and state and state.lower() not in city.lower():
        c.location = f"{city}, {state}"
    elif city:
        c.location = city
    elif addr:
        c.location = addr.strip(", ")

    c.address     = addr or c.location
    c.gst         = pick(cd,"gst","gstin","gstNumber","gstNo") or \
                    pick(item,"gst","gstNumber","gstin","GST","gstNo")
    c.products    = pick(item,"title","productName","productTitle","description",
                              "products","product","services")
    c.profile_url = pick(item,"url","profileUrl","link","seller_url","indiamart_url","pageUrl")
    c.company_url = pick(item,"companyUrl","catalogUrl","desktopCatalogUrl",
                              "mobileCatalogUrl","profileUrl","company_url")
    if not c.company_url and c.profile_url:
        # Derive company URL from product URL: indiamart.com/company-slug/product.html
        # Exclude known non-company path segments
        m = re.match(r"(https://www\.indiamart\.com/([^/]+)/)", c.profile_url)
        if m and m.group(2) not in ("proddetail","impcat","search","dir","city"):
            c.company_url = m.group(1)

    # Log first item fields at INFO so user always sees what came back
    return c

def run_apify(base_url, category, max_r=100) -> list:
    log.info("═"*56)
    log.info("  APIFY: %s", category)
    log.info("═"*56)
    if not apify_verify(): return []

    query = category or slug_to_query(base_url) or "suppliers"
    log.info("  Query: '%s' | max: %d", query, max_r)

    for actor in APIFY_ACTORS:
        log.info("  Trying: %s", actor)
        for inp in apify_inputs(query, max_r, base_url):
            run_id = apify_run(actor, inp)
            if not run_id: continue
            if apify_wait(run_id):
                raw = apify_results(run_id)
                if raw:
                    # Always show first item's structure
                    log.info("  ── Raw fields from first Apify item ──")
                    for k, v in list(raw[0].items())[:20]:
                        log.info("     %-22s : %s", k, str(v)[:70])
                    log.info("  ── end ──")
                    contacts = [apify_normalise(x, category) for x in raw
                                if isinstance(x,dict)]
                    contacts = [c for c in contacts if not c.is_empty()]
                    log.info("  Apify contacts: %d (phone:%d email:%d)",
                             len(contacts),
                             sum(1 for c in contacts if c.phone),
                             sum(1 for c in contacts if c.email))
                    return contacts
                log.info("  0 items — next format")
            else:
                log.warning("  Run failed — next format")
    log.warning("  All Apify actors returned 0"); return []

# ──────────────────────────────────────────────────────────────────────────────
# MERGE
# ──────────────────────────────────────────────────────────────────────────────
def merge(sel: list, api: list) -> list:
    log.info("Merging %d Selenium + %d Apify", len(sel), len(api))
    api_by_ckey  = {c.company_key(): c for c in api if c.company_key()}
    api_by_purl  = {c.profile_url:   c for c in api if c.profile_url}
    api_by_curl  = {c.company_url:   c for c in api if c.company_url}

    def find_match(sc: Contact) -> Optional[Contact]:
        ac = api_by_ckey.get(sc.company_key())
        if ac: return ac
        if sc.profile_url:
            ac = api_by_purl.get(sc.profile_url)
            if ac: return ac
        if sc.company_url:
            ac = api_by_curl.get(sc.company_url)
            if ac: return ac
        ck = sc.company_key()[:12]
        if len(ck) >= 6:
            for k, ac in api_by_ckey.items():
                if k.startswith(ck) or ck in k: return ac
        return None

    merged, seen, matched_api_keys = [], set(), set()
    for sc in sel:
        k = sc.dedup_key()
        if k in seen: continue
        seen.add(k)
        ac = find_match(sc)
        if ac:
            matched_api_keys.add(ac.company_key())
            if not sc.email    and ac.email:    sc.email    = ac.email
            if not sc.phone    and ac.phone:    sc.phone    = ac.phone
            if not sc.gst      and ac.gst:      sc.gst      = ac.gst
            if not sc.address  and ac.address:  sc.address  = ac.address
            if not sc.products and ac.products: sc.products = ac.products
            if not sc.company_url and ac.company_url: sc.company_url = ac.company_url
            if not sc.profile_url and ac.profile_url: sc.profile_url = ac.profile_url
            if not sc.name     and ac.name:     sc.name     = ac.name
            if not sc.location and ac.location: sc.location = ac.location
            sc.source = "both"
        merged.append(sc)

    for ac in api:
        if ac.company_key() not in matched_api_keys:
            k = ac.dedup_key()
            if k not in seen: seen.add(k); merged.append(ac)

    final, fseen = [], set()
    for c in merged:
        k = c.dedup_key()
        if k not in fseen: fseen.add(k); final.append(c)

    log.info("Merged: %d contacts", len(final))
    return final

# ──────────────────────────────────────────────────────────────────────────────
# OUTPUT — CSV + Excel
# ──────────────────────────────────────────────────────────────────────────────
CSV_COLS = ["Name","Company","Email ID","Phone Number","Location","Category",
            "GST Number","Products","Profile URL","Company URL","Address","Source"]

def save_csv(contacts, path):
    with open(path,"w",newline="",encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(CSV_COLS)
        for c in contacts:
            w.writerow([c.name,c.company,c.email,c.phone,c.location,c.category,
                        c.gst,c.products,c.profile_url,c.company_url,c.address,c.source])
    log.info("CSV: %s (%d rows)", path, len(contacts))

def save_excel(contacts, path, title="IndiaMART Contacts"):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active; ws.title = "Contacts"
    headers = ["S.No.","Name","Company","Email ID","Phone Number","Location",
               "Category","GST Number","Products / Services","Profile URL",
               "Company URL","Full Address","Source"]
    widths  = [6,22,32,36,14,22,18,18,40,50,42,36,9]
    hf = Font(name="Calibri",bold=True,color="FFFFFF",size=11)
    hfl= PatternFill("solid",fgColor="1F4E79")
    ha = Alignment(horizontal="center",vertical="center",wrap_text=True)
    th = Side(style="thin",color="BFBFBF")
    bdr= Border(left=th,right=th,top=th,bottom=th)
    ws.row_dimensions[1].height = 28
    for i,(h,w) in enumerate(zip(headers,widths),1):
        c = ws.cell(row=1,column=i,value=h)
        c.font=hf; c.fill=hfl; c.alignment=ha; c.border=bdr
        ws.column_dimensions[get_column_letter(i)].width=w

    # Category colour map for multi-category runs
    cat_colours = {
        "home decor":       "FCE4EC", "home furnishing":  "F3E5F5",
        "handicrafts":      "E8EAF6", "apparel":          "E3F2FD",
        "garments":         "E3F2FD", "readymade garments":"E3F2FD",
        "ethnic wear":      "FFF3E0", "fabric":           "F1F8E9",
        "cotton yarn":      "F9FBE7", "solar panels":     "E8F5E9",
        "furniture":        "FFF8E1", "curtains":         "FBE9E7",
    }
    fills = {
        "both":     PatternFill("solid",fgColor="C8E6C9"),
        "selenium": PatternFill("solid",fgColor="DEEAF1"),
        "apify":    PatternFill("solid",fgColor="FFF9C4"),
    }
    df = Font(name="Calibri",size=10)
    da = Alignment(vertical="center",wrap_text=True)

    for idx,c in enumerate(contacts,1):
        row = idx+1
        cat_hex = cat_colours.get(c.category.lower().strip())
        if cat_hex:
            fill = PatternFill("solid", fgColor=cat_hex)
        else:
            fill = fills.get(c.source, PatternFill("solid",fgColor="FFFFFF"))
        if c.source == "both":
            fill = PatternFill("solid",fgColor="C8E6C9")
        vals = [idx,c.name,c.company,c.email,c.phone,c.location,c.category,
                c.gst,c.products,c.profile_url,c.company_url,c.address,c.source]
        ws.row_dimensions[row].height = 16
        for col,val in enumerate(vals,1):
            cell = ws.cell(row=row,column=col,value=val)
            cell.font=df; cell.alignment=da; cell.border=bdr; cell.fill=fill

    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions

    # Summary sheet
    ws2 = wb.create_sheet("Summary")
    for i,h in enumerate(["Metric","Count"],1):
        c = ws2.cell(row=1,column=i,value=h); c.font=hf; c.fill=hfl; c.alignment=ha; c.border=bdr
    ws2.column_dimensions["A"].width=32; ws2.column_dimensions["B"].width=14
    rows = [
        ("Total Contacts",          len(contacts)),
        ("With Phone Number",       sum(1 for c in contacts if c.phone)),
        ("With Email ID",           sum(1 for c in contacts if c.email)),
        ("With Phone + Email",      sum(1 for c in contacts if c.phone and c.email)),
        ("From Both Engines",       sum(1 for c in contacts if c.source=="both")),
        ("Selenium (phone)",        sum(1 for c in contacts if c.source=="selenium")),
        ("Apify",                   sum(1 for c in contacts if c.source=="apify")),
        ("With GST",                sum(1 for c in contacts if c.gst)),
        ("With Profile URL",        sum(1 for c in contacts if c.profile_url)),
        ("",""),
        ("Categories",              len(set(c.category for c in contacts))),
        ("Scraped On",              datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    for i,(k,v) in enumerate(rows,2):
        ws2.cell(row=i,column=1,value=k).border=bdr
        ws2.cell(row=i,column=2,value=v).border=bdr

    # Per-category breakdown
    ws3 = wb.create_sheet("By Category")
    for i,h in enumerate(["Category","Total","Phone","Email","Phone+Email"],1):
        c=ws3.cell(row=1,column=i,value=h); c.font=hf; c.fill=hfl; c.alignment=ha; c.border=bdr
    for w,col in zip([28,10,10,10,14],["A","B","C","D","E"]):
        ws3.column_dimensions[col].width=w
    cats = sorted(set(c.category for c in contacts))
    for i,cat in enumerate(cats,2):
        cv=[c for c in contacts if c.category==cat]
        vals=[cat,len(cv),sum(1 for c in cv if c.phone),
              sum(1 for c in cv if c.email),sum(1 for c in cv if c.phone and c.email)]
        for j,v in enumerate(vals,1):
            ws3.cell(row=i,column=j,value=v).border=bdr

    wb.save(path)
    log.info("Excel: %s (%d contacts, %d categories)",
             path, len(contacts), len(set(c.category for c in contacts)))

# ──────────────────────────────────────────────────────────────────────────────
# PER-CATEGORY SCRAPE
# ──────────────────────────────────────────────────────────────────────────────
def scrape_one(url, category_name, max_pages, delay, max_details,
               headless, use_apify, apify_max) -> list:
    url = norm_url(url)
    sel = run_selenium(url, max_pages, delay, max_details, headless, category_name)
    cat = sel[0].category if sel else category_name
    api = []
    if use_apify and APIFY_KEY:
        api = run_apify(url, cat or category_name, apify_max)
    return merge(sel, api) if api else sel

# ──────────────────────────────────────────────────────────────────────────────
# MAIN ORCHESTRATOR
# ──────────────────────────────────────────────────────────────────────────────
def scrape(url=None, category_name=None, multi_categories=None,
           max_pages=5, delay=2.5, output="indiamart_contacts",
           max_details=30, headless=True, use_apify=True, apify_max=100) -> list:

    # Build job list
    jobs = []  # list of (url, category_name)

    if multi_categories:
        for cat in multi_categories:
            cat = cat.strip().lower()
            cat_url = CATEGORY_URLS.get(cat)
            if cat_url:
                jobs.append((cat_url, cat.title()))
            else:
                log.warning("Unknown category '%s' — skipping. Add it to CATEGORY_URLS.", cat)
    elif category_name:
        cat_url = CATEGORY_URLS.get(category_name.lower().strip())
        if cat_url:
            jobs.append((cat_url, category_name.title()))
        else:
            log.error("Category '%s' not found. Known: %s",
                      category_name, ", ".join(CATEGORY_URLS.keys()))
            return []
    elif url:
        jobs.append((url, ""))
    else:
        log.error("Provide --url, --category, or --multi"); return []

    all_contacts = []
    for i, (job_url, job_cat) in enumerate(jobs):
        log.info("")
        log.info("▶ Job %d/%d: %s → %s", i+1, len(jobs), job_cat or job_url, job_url)
        contacts = scrape_one(job_url, job_cat, max_pages, delay, max_details,
                              headless, use_apify, apify_max)
        all_contacts.extend(contacts)
        log.info("  Job done: %d contacts (running total: %d)", len(contacts), len(all_contacts))
        if i < len(jobs)-1:
            log.info("  Sleeping 5s before next category …")
            time.sleep(5)

    if not all_contacts:
        log.warning("No contacts found"); return []

    base  = output.replace(".xlsx","").replace(".csv","")
    title = multi_categories[0].title() if multi_categories else (category_name or "")
    save_csv(all_contacts, base+".csv")
    save_excel(all_contacts, base+".xlsx", title)
    return all_contacts

# ──────────────────────────────────────────────────────────────────────────────
# CLI
# ──────────────────────────────────────────────────────────────────────────────
def main():
    p = argparse.ArgumentParser(
        description="IndiaMART Scraper v8.0 — Multi-category + companyDetails fix",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=f"""
Install:  pip install selenium webdriver-manager beautifulsoup4 lxml openpyxl requests

By URL:
  python indiamart_scraper.py --url "https://dir.indiamart.com/impcat/solar-panels.html"

By category name:
  python indiamart_scraper.py --category "home decor"
  python indiamart_scraper.py --category "apparel"
  python indiamart_scraper.py --category "home furnishing"

Multiple categories at once (saves one combined Excel):
  python indiamart_scraper.py --multi
  python indiamart_scraper.py --multi --categories "home decor,apparel,fabric,ethnic wear"

Known categories:
  {chr(10)+"  ".join(sorted(CATEGORY_URLS.keys()))}
        """)
    p.add_argument("--url",        help="Direct IndiaMART category URL")
    p.add_argument("--category",   help="Category name (e.g. 'home decor', 'apparel')")
    p.add_argument("--multi",      action="store_true",
                   help="Scrape multiple categories (default list or --categories)")
    p.add_argument("--categories", help="Comma-separated list of categories (with --multi)")
    p.add_argument("--pages",      type=int,   default=5)
    p.add_argument("--output",     default="indiamart_contacts")
    p.add_argument("--delay",      type=float, default=2.5)
    p.add_argument("--max-details",type=int,   default=30)
    p.add_argument("--apify-max",  type=int,   default=100)
    p.add_argument("--no-apify",   action="store_true")
    p.add_argument("--no-headless",action="store_true")
    p.add_argument("--verbose",    action="store_true")
    args = p.parse_args()

    if args.verbose: logging.getLogger().setLevel(logging.DEBUG)

    multi_cats = None
    if args.multi:
        if args.categories:
            multi_cats = [c.strip() for c in args.categories.split(",")]
        else:
            multi_cats = DEFAULT_MULTI_CATEGORIES

    contacts = scrape(
        url=args.url, category_name=args.category,
        multi_categories=multi_cats,
        max_pages=args.pages, delay=args.delay, output=args.output,
        max_details=args.max_details, headless=not args.no_headless,
        use_apify=not args.no_apify, apify_max=args.apify_max,
    )

    if contacts:
        hp = sum(1 for c in contacts if c.phone)
        he = sum(1 for c in contacts if c.email)
        hb = sum(1 for c in contacts if c.phone and c.email)
        be = sum(1 for c in contacts if c.source=="both")
        cats = sorted(set(c.category for c in contacts))
        base = args.output.replace(".xlsx","").replace(".csv","")
        print(f"\n✅  {len(contacts)} contacts saved → '{base}.xlsx' + '{base}.csv'")
        print(f"   📞 Phone        : {hp}")
        print(f"   📧 Email        : {he}")
        print(f"   ✅ Phone+Email  : {hb}")
        print(f"   🔗 Both engines : {be}")
        print(f"   📂 Categories   : {', '.join(cats)}")
        print(f"\n{'─'*82}")
        print(f"{'Name':<18} {'Company':<26} {'Phone':<13} {'Email':<28} {'Category'}")
        print(f"{'─'*82}")
        for c in contacts[:20]:
            print(f"{c.name[:17]:<18} {c.company[:25]:<26} "
                  f"{c.phone:<13} {c.email[:27]:<28} {c.category[:16]}")
        if len(contacts)>20:
            print(f"  … and {len(contacts)-20} more rows")
        print(f"{'─'*82}\n")
    else:
        print("\n⚠️  No contacts found.")
        sys.exit(1)

if __name__=="__main__":
    main()