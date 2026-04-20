"""
IndiaMART HTML Diagnostic Tool
================================
Run this FIRST to discover the actual CSS class names IndiaMART uses on your machine.

Usage:
  Option A (recommended): python diagnose.py --url "https://dir.indiamart.com/impcat/solar-panels.html"
  Option B (saved HTML):  python diagnose.py --file solar.html

The script prints every class name it finds, the real listing container,
and phone/email patterns — so we can build the correct selectors.
"""

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    print("Run: pip install requests beautifulsoup4 lxml")
    sys.exit(1)

# ── Fetch ─────────────────────────────────────────────────────────────────────

def get_soup(url=None, filepath=None):
    if filepath:
        html = Path(filepath).read_text(encoding="utf-8", errors="replace")
        print(f"✅ Loaded from file: {filepath}  ({len(html):,} chars)")
    else:
        import random
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                          "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en-IN,en;q=0.9",
            "Referer": "https://www.google.com/",
        }
        print(f"Fetching: {url}")
        r = requests.get(url, headers=headers, timeout=20, allow_redirects=True)
        print(f"Status: {r.status_code}  Final URL: {r.url}  Length: {len(r.text):,}")
        if r.status_code != 200:
            print(f"❌ Got {r.status_code} — save the page manually from your browser instead")
            print("   File → Save As → solar.html  then run:  python diagnose.py --file solar.html")
            sys.exit(1)
        html = r.text

    return BeautifulSoup(html, "lxml"), html

# ── Analysis ──────────────────────────────────────────────────────────────────

def section(title):
    print(f"\n{'═'*60}")
    print(f"  {title}")
    print('═'*60)

def analyse(soup, html):

    # ── 1. Page overview ──────────────────────────────────────────────────
    section("1. PAGE OVERVIEW")
    h1 = soup.find("h1")
    print("H1:", h1.get_text().strip() if h1 else "(none)")
    print("Total tags:", len(soup.find_all(True)))
    print("Total <li>:", len(soup.find_all("li")))
    print("Total <div>:", len(soup.find_all("div")))
    print("Total <a>:", len(soup.find_all("a", href=True)))

    # ── 2. Phone numbers in raw HTML ─────────────────────────────────────
    section("2. PHONE PATTERNS IN RAW HTML")
    phones = re.findall(r'\+91[\s\-]?\d{5}[\s\-]?\d{5}', html)
    tel_hrefs = re.findall(r'tel:[+\d\s\-]+', html)
    wa_links = re.findall(r'wa\.me/\d+', html)
    print(f"  +91 XXXXXXXXXX matches : {len(phones)}")
    for p in phones[:5]:
        print(f"    {p!r}")
    print(f"  tel: hrefs             : {len(tel_hrefs)}")
    for t in tel_hrefs[:5]:
        print(f"    {t!r}")
    print(f"  wa.me/ links           : {len(wa_links)}")
    for w in wa_links[:3]:
        print(f"    {w!r}")

    # ── 3. Email patterns ─────────────────────────────────────────────────
    section("3. EMAIL PATTERNS")
    emails = re.findall(r'[a-zA-Z0-9_.+\-]+@[a-zA-Z0-9\-]+\.[a-zA-Z0-9.\-]+', html)
    # filter out indiamart's own emails
    user_emails = [e for e in emails if 'indiamart' not in e.lower()]
    print(f"  User emails found: {len(user_emails)}")
    for e in user_emails[:5]:
        print(f"    {e}")

    # ── 4. All CSS classes (top 60) ───────────────────────────────────────
    section("4. TOP CSS CLASSES ON THE PAGE")
    all_classes = []
    for tag in soup.find_all(True):
        for cls in tag.get("class", []):
            all_classes.append(cls)
    counter = Counter(all_classes)
    print(f"  Total unique classes: {len(counter)}")
    print(f"  Top 60:")
    for cls, count in counter.most_common(60):
        print(f"    {count:>4}x  .{cls}")

    # ── 5. <li> analysis ──────────────────────────────────────────────────
    section("5. <li> ELEMENT ANALYSIS")
    lis = soup.find_all("li")
    # Find <li> that contain a phone pattern
    phone_lis = [li for li in lis if re.search(r'\+91[\s\-]?\d{5}[\s\-]?\d{5}|tel:', li.decode())]
    print(f"  <li> with phone data: {len(phone_lis)}")
    if phone_lis:
        li = phone_lis[0]
        print(f"\n  FIRST PHONE <li> classes: {li.get('class')}")
        print(f"  Parent: <{li.parent.name} class={li.parent.get('class')}>")
        print(f"  Text preview: {li.get_text(' ', strip=True)[:200]}")
        # Show child elements and their classes
        print("\n  Child elements:")
        for child in li.find_all(True)[:15]:
            print(f"    <{child.name} class={child.get('class')}> → {child.get_text(strip=True)[:60]!r}")

    # ── 6. <ul>/<ol> containers with ≥3 <li> ─────────────────────────────
    section("6. LIST CONTAINERS (ul/ol with 3+ li children)")
    for ul in soup.find_all(["ul", "ol"]):
        children = ul.find_all("li", recursive=False)
        if len(children) >= 3:
            print(f"\n  <{ul.name} class={ul.get('class')}> — {len(children)} children")
            # Sample first child
            first = children[0]
            print(f"    First <li> classes: {first.get('class')}")
            txt = first.get_text(" ", strip=True)
            print(f"    First <li> text: {txt[:150]!r}")
            # Check if it has phones
            has_phone = bool(re.search(r'\+91|\btel:', first.decode()))
            has_company = bool(first.find("h2") or first.find("h3"))
            print(f"    has_phone={has_phone}  has_company_heading={has_company}")

    # ── 7. proddetail links ───────────────────────────────────────────────
    section("7. PRODDETAIL LINKS")
    pd_links = [a["href"] for a in soup.find_all("a", href=True) if "/proddetail/" in a.get("href","")]
    print(f"  Found {len(pd_links)} /proddetail/ links")
    for l in pd_links[:5]:
        print(f"    {l}")

    # ── 8. JSON/data blobs in <script> ────────────────────────────────────
    section("8. EMBEDDED JSON IN <script> TAGS")
    scripts = soup.find_all("script")
    print(f"  Total <script> tags: {len(scripts)}")
    for s in scripts:
        txt = (s.string or "").strip()
        # Look for JSON arrays with supplier/contact data
        if any(kw in txt for kw in ["companyName","supplier","mobile","phone","contact"]):
            print(f"\n  ⭐ DATA SCRIPT (first 400 chars):")
            print(f"    {txt[:400]}")
            break

    # ── 9. Pagination ─────────────────────────────────────────────────────
    section("9. PAGINATION")
    page_links = [a for a in soup.find_all("a", href=True)
                  if re.search(r'[?&]page=\d+', a.get("href",""))]
    print(f"  Links with ?page=N: {len(page_links)}")
    for a in page_links[:5]:
        print(f"    {a['href']}  text={a.get_text(strip=True)!r}")

    # ── 10. Recommended selectors ─────────────────────────────────────────
    section("10. RECOMMENDED SELECTORS BASED ON ANALYSIS")
    if phone_lis:
        li = phone_lis[0]
        li_cls = " ".join(li.get("class", []))
        parent_cls = " ".join(li.parent.get("class", []))
        print(f"  Listing <li> class : '{li_cls}'")
        print(f"  Parent container   : '{parent_cls}'")
        print(f"\n  Suggested soup.select() call:")
        if li_cls:
            first_cls = li.get("class", [""])[0]
            print(f"    soup.select('li.{first_cls}')")
        elif parent_cls:
            first_parent_cls = li.parent.get("class", [""])[0]
            print(f"    soup.select('.{first_parent_cls} > li')")
    else:
        print("  ⚠️  No phone-bearing <li> found — content may be JS-rendered")
        print("  → The page requires Selenium/Playwright to load listings")
        print("  → Run:  python indiamart_scraper.py --use-selenium --url <URL>")

    print("\n" + "═"*60)
    print("  DIAGNOSIS COMPLETE")
    print("═"*60 + "\n")


def main():
    parser = argparse.ArgumentParser(description="IndiaMART HTML structure diagnostic")
    parser.add_argument("--url",  help="IndiaMART category URL to fetch live")
    parser.add_argument("--file", help="Path to a saved .html file from your browser")
    args = parser.parse_args()

    if not args.url and not args.file:
        print("Usage:")
        print("  python diagnose.py --url 'https://dir.indiamart.com/impcat/solar-panels.html'")
        print("  python diagnose.py --file solar.html")
        sys.exit(1)

    soup, html = get_soup(url=args.url, filepath=args.file)
    analyse(soup, html)


if __name__ == "__main__":
    main()