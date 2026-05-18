#!/usr/bin/env python3
"""
Great Place to Work UK — Sales Roles Scraper
============================================
Scrapes the GPTW UK Small Companies list, visits each company's careers page
and LinkedIn Jobs tab, then exports all UK-based sales-relevant roles to Excel.

Usage:  python gptw_scraper.py
Schedule: Run weekly via Windows Task Scheduler or cron.

Dependencies: playwright, beautifulsoup4, openpyxl
              pip install -r requirements.txt
              playwright install chromium
"""

import asyncio
import random
import re
import sys
import time
from datetime import datetime

# Fix Windows console encoding for Unicode characters
if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from playwright.async_api import async_playwright
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG  —  edit these before running
# ─────────────────────────────────────────────────────────────────────────────

LINKEDIN_EMAIL    = "YOUR_EMAIL_HERE"
LINKEDIN_PASSWORD = "YOUR_PASSWORD_HERE"

TEST_MODE   = False  # True  → only scrape first 10 companies; False → all
HEADLESS    = False  # False → browser is visible (recommended for LinkedIn)
OUTPUT_FILE = f"sales_roles_{datetime.now().strftime('%Y%m%d')}.xlsx"

GPTW_BASE_URL = "https://www.greatplacetowork.co.uk"
GPTW_LIST_URL = "https://www.greatplacetowork.co.uk/best-workplaces/2025?size=small"

# Role title keywords (case-insensitive, substring match)
SALES_KEYWORDS = [
    "business development",
    "customer success",
    "account executive",
    "account manager",
    "sales development",
    "sdr",
    "bdr",
    "sales engineer",
    "inside sales",
    "field sales",
    "enterprise sales",
    "commercial",
    "revenue",
    "growth",
    "partnerships",
    "partner manager",
    "partner success",
    "sales manager",
    "head of sales",
    "vp of sales",
    "vp sales",
    "director of sales",
    "director, sales",
]

# Location keywords — role is included if ANY of these appear in location text.
UK_KEYWORDS = [
    "uk", "united kingdom", "england", "scotland", "wales",
    "london", "manchester", "birmingham", "leeds", "bristol",
    "edinburgh", "glasgow", "liverpool", "sheffield", "cambridge",
    "oxford", "reading", "remote", "hybrid",
]

# Paths tried when looking for a company's careers page
CAREER_PATHS = [
    "/careers", "/jobs", "/work-with-us", "/join-us", "/join-the-team",
    "/about/careers", "/about/jobs", "/company/careers", "/en/careers",
    "/we-are-hiring", "/vacancies", "/opportunities", "/open-roles",
    "/hiring", "/current-openings",
]

# ─────────────────────────────────────────────────────────────────────────────
# RATE-LIMITING HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _sleep(lo: float, hi: float) -> None:
    time.sleep(random.uniform(lo, hi))

def page_delay()          : _sleep(2.0,  5.0)
def company_delay()       : _sleep(8.0, 15.0)
def linkedin_visit_delay(): _sleep(15.0, 30.0)
def scroll_delay()        : _sleep(3.0,  7.0)

# ─────────────────────────────────────────────────────────────────────────────
# FILTER HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def is_sales_role(title: str) -> bool:
    t = title.lower()
    return any(kw in t for kw in SALES_KEYWORDS)

def is_uk_role(location: str) -> bool:
    if not location.strip():
        return True
    loc = location.lower()
    return any(kw in loc for kw in UK_KEYWORDS)

# ─────────────────────────────────────────────────────────────────────────────
# EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

def save_to_excel(results: list[dict], filename: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales Roles"

    headers = ["Company", "Role Title", "Location", "Source", "URL", "Scraped Date"]
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)

    for col, hdr in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=hdr)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 20

    for row_idx, item in enumerate(results, 2):
        ws.cell(row=row_idx, column=1, value=item.get("company", ""))
        ws.cell(row=row_idx, column=2, value=item.get("role", ""))
        ws.cell(row=row_idx, column=3, value=item.get("location", ""))
        ws.cell(row=row_idx, column=4, value=item.get("source", ""))
        url = item.get("url", "")
        url_cell = ws.cell(row=row_idx, column=5, value=url)
        if url:
            url_cell.hyperlink = url
            url_cell.font = Font(color="0563C1", underline="single")
        ws.cell(row=row_idx, column=6, value=item.get("date", ""))

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=0)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 80)

    wb.save(filename)
    print(f"\n✓ Saved {len(results)} roles → {filename}")

# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — Scrape GPTW small-companies list
# ─────────────────────────────────────────────────────────────────────────────

async def get_small_companies(page) -> list[dict]:
    print(f"\n{'='*60}")
    print("STEP 1 — Loading GPTW UK Best Workplaces 2025 (Small)")
    print(f"{'='*60}")

    await page.goto(GPTW_LIST_URL, wait_until="networkidle", timeout=30000)
    page_delay()
    print(f"  Page URL: {page.url}")

    # Scroll to trigger lazy-loaded company cards
    for _ in range(6):
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        scroll_delay()

    html = await page.content()
    soup = BeautifulSoup(html, "html.parser")

    companies: list[dict] = []
    seen: set[str] = set()

    # Company name links are inside <h4 class="mt-3 mb-2"> on the list page
    candidate_links = soup.select('h4.mt-3.mb-2 a[href*="/certified-company/"]')

    for link in candidate_links:
        href = link.get("href", "")
        if not href:
            continue
        full_url = urljoin(GPTW_BASE_URL, href) if href.startswith("/") else href
        if full_url in seen:
            continue
        seen.add(full_url)
        name = link.get_text(strip=True)
        if name:
            companies.append({"name": name, "gptw_url": full_url})

    limit = 10 if TEST_MODE else len(companies)
    print(f"  Found {len(companies)} companies — processing first {limit}")
    return companies[:limit]

# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — Extract company website + LinkedIn from GPTW profile
# ─────────────────────────────────────────────────────────────────────────────

async def enrich_company(page, company: dict) -> dict:
    try:
        await page.goto(company["gptw_url"], wait_until="domcontentloaded", timeout=30000)
        page_delay()
    except Exception as e:
        print(f"  ✗ Could not load GPTW profile: {e}")
        company.setdefault("website", None)
        company.setdefault("linkedin", None)
        return company

    html = await page.content()
    soup = BeautifulSoup(html, "html.parser")

    website  = None
    linkedin = None

    # Company name from h1 (more reliable than link text on list page)
    h1 = soup.select_one("h1")
    if h1:
        company["name"] = h1.get_text(strip=True)

    # Website: "Visit Their Website" anchor
    for a in soup.find_all("a", href=True):
        text = a.get_text(strip=True).lower()
        if "visit their website" in text and not website:
            website = a["href"].strip()

    # LinkedIn: company's own page (exclude GPTW's account and non-company links)
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if (
            "linkedin.com/company" in href
            and "great-place-to-work" not in href
            and not linkedin
        ):
            linkedin = href

    company["website"]  = website
    company["linkedin"] = linkedin
    print(f"  [{company['name']}]  Web: {website or '—'}  |  LinkedIn: {linkedin or '—'}")
    return company

# ─────────────────────────────────────────────────────────────────────────────
# STEP 3 — Careers page discovery + scraping
# ─────────────────────────────────────────────────────────────────────────────

async def find_careers_url(page, base_url: str) -> str | None:
    try:
        await page.goto(base_url, wait_until="domcontentloaded", timeout=20000)
        page_delay()
    except Exception:
        return None

    try:
        html = await page.content()
    except Exception:
        _sleep(2, 3)
        try:
            html = await page.content()
        except Exception:
            return None
    soup = BeautifulSoup(html, "html.parser")

    career_words = re.compile(
        r"\b(careers?|jobs?|work with us|join us|join the team|we.?re hiring|vacancies)\b",
        re.I,
    )

    for a in soup.find_all("a", href=True):
        text = a.get_text(strip=True)
        href = a["href"]
        if career_words.search(text):
            return urljoin(base_url, href)

    for path in CAREER_PATHS:
        url = urljoin(base_url, path)
        try:
            resp = await page.goto(url, wait_until="domcontentloaded", timeout=10000)
            if resp and resp.status == 200 and page.url != base_url:
                return page.url
        except Exception:
            pass

    return None


async def scrape_careers_page(page, company_name: str, careers_url: str) -> list[dict]:
    roles: list[dict] = []

    try:
        await page.goto(careers_url, wait_until="domcontentloaded", timeout=25000)
        page_delay()
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        scroll_delay()
    except Exception as e:
        print(f"  ✗ Careers page load failed: {e}")
        return roles

    html = await page.content()
    soup = BeautifulSoup(html, "html.parser")
    today = datetime.now().strftime("%Y-%m-%d")

    job_nodes = soup.select(
        ".job-listing, .job-item, .job-card, .position, .vacancy, "
        ".open-role, .opening, li.job, "
        ".greenhouse-job, .lever-job-listing, "
        "[class*='job-'], [class*='role-'], [class*='position-']"
    )

    if not job_nodes:
        job_nodes = [
            tag for tag in soup.find_all(["li", "div"])
            if tag.find("a") and len(tag.get_text(strip=True)) < 300
        ]

    for node in job_nodes:
        link_tag = node.find("a", href=True) if node.name != "a" else node
        if not link_tag:
            continue

        title_text = node.get_text(" ", strip=True)
        if not is_sales_role(title_text):
            continue

        loc_tag = node.find(class_=re.compile(r"location|city|region|where|geo", re.I))
        location = loc_tag.get_text(strip=True) if loc_tag else ""

        if not is_uk_role(location):
            continue

        href = link_tag.get("href", "")
        url  = urljoin(careers_url, href) if href else careers_url
        title = link_tag.get_text(strip=True) or title_text
        title = title[:200]

        roles.append({
            "company" : company_name,
            "role"    : title,
            "location": location,
            "source"  : "Careers Page",
            "url"     : url,
            "date"    : today,
        })

    seen = set()
    unique_roles = []
    for r in roles:
        key = (r["role"], r["url"])
        if key not in seen:
            seen.add(key)
            unique_roles.append(r)

    print(f"  ✓ Careers page → {len(unique_roles)} sales roles")
    return unique_roles

# ─────────────────────────────────────────────────────────────────────────────
# STEP 4 — LinkedIn login + jobs scraping
# ─────────────────────────────────────────────────────────────────────────────

async def linkedin_login(page) -> bool:
    print(f"\n{'='*60}")
    print("Logging into LinkedIn...")
    print(f"{'='*60}")

    try:
        await page.goto("https://www.linkedin.com/login", wait_until="domcontentloaded", timeout=45000)
    except Exception as e:
        print(f"  ✗ Could not load LinkedIn login page: {e}")
        return False

    _sleep(3, 5)

    # Already logged in (redirected to feed)
    if "feed" in page.url or "mynetwork" in page.url:
        print("  ✓ Already logged in")
        return True

    # Try to fill credentials automatically
    try:
        await page.wait_for_selector("#username", timeout=10000)
        await page.fill("#username", LINKEDIN_EMAIL)
        _sleep(0.5, 1)
        await page.fill("#password", LINKEDIN_PASSWORD)
        _sleep(0.5, 1)
        await page.click('button[type="submit"]')
        _sleep(3, 5)
        print("  Credentials submitted — waiting for feed...")
    except Exception:
        pass

    # Whether auto-login worked or not, wait up to 3 min for the feed.
    # If there's a CAPTCHA or verification, the user can complete it manually.
    if "feed" in page.url or "mynetwork" in page.url:
        print("  ✓ LinkedIn login successful")
        return True

    print("  >>> If a CAPTCHA or verification appears, please complete it in the browser.")
    print("  >>> Script will resume automatically once you reach the LinkedIn feed.")
    try:
        await page.wait_for_url(
            lambda url: "feed" in url or "mynetwork" in url,
            timeout=180000,
        )
        print("  ✓ LinkedIn login confirmed — continuing")
        return True
    except Exception:
        print(f"  ✗ LinkedIn login timed out (current URL: {page.url})")
        print("  Skipping LinkedIn and continuing with careers pages only.")
        return False


async def scrape_linkedin_jobs(page, company_name: str, linkedin_url: str) -> list[dict]:
    roles: list[dict] = []

    linkedin_visit_delay()

    jobs_url = linkedin_url.rstrip("/") + "/jobs/"
    try:
        await page.goto(jobs_url, wait_until="domcontentloaded", timeout=45000)
        page_delay()
    except Exception as e:
        print(f"  ✗ LinkedIn jobs page error: {e}")
        return roles

    for _ in range(3):
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        scroll_delay()

    html   = await page.content()
    soup   = BeautifulSoup(html, "html.parser")
    today  = datetime.now().strftime("%Y-%m-%d")

    job_cards = soup.select(
        "li.jobs-job-card, "
        ".job-card-container, "
        "li[class*='job-result'], "
        ".jobs-search-results__list-item, "
        "div[data-job-id]"
    )

    for card in job_cards:
        title_el = card.select_one(
            ".job-card-list__title, "
            ".job-card-container__link strong, "
            "[class*='title'], "
            "h3, h4"
        )
        title = title_el.get_text(strip=True) if title_el else ""
        if not title or not is_sales_role(title):
            continue

        loc_el = card.select_one(
            ".job-card-container__metadata-item, "
            "[class*='location'], "
            "li[class*='metadata']"
        )
        location = loc_el.get_text(strip=True) if loc_el else ""
        if not is_uk_role(location):
            continue

        link_el = card.select_one("a[href*='/jobs/view/']")
        url = (
            urljoin("https://www.linkedin.com", link_el["href"])
            if link_el else jobs_url
        )

        roles.append({
            "company" : company_name,
            "role"    : title[:200],
            "location": location,
            "source"  : "LinkedIn",
            "url"     : url,
            "date"    : today,
        })

    print(f"  ✓ LinkedIn → {len(roles)} sales roles")
    return roles

# ─────────────────────────────────────────────────────────────────────────────
# MAIN ORCHESTRATOR
# ─────────────────────────────────────────────────────────────────────────────

async def main() -> None:
    all_results: list[dict] = []

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=HEADLESS,
            executable_path=r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
            ],
        )
        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1280, "height": 800},
            locale="en-GB",
        )
        page = await context.new_page()

        companies = await get_small_companies(page)

        if not companies:
            print("\n⚠ No companies found — the GPTW page structure may have changed.")
            await browser.close()
            return

        linkedin_ok = await linkedin_login(page)

        for idx, company in enumerate(companies, 1):
            print(f"\n[{idx}/{len(companies)}] ── {company['name']}")

            company = await enrich_company(page, company)

            if company.get("website"):
                careers_url = await find_careers_url(page, company["website"])
                if careers_url:
                    print(f"  Careers URL: {careers_url}")
                    roles = await scrape_careers_page(page, company["name"], careers_url)
                    all_results.extend(roles)
                else:
                    print("  ✗ No careers page detected")
            else:
                print("  ✗ No company website found on GPTW profile")

            if linkedin_ok and company.get("linkedin"):
                roles = await scrape_linkedin_jobs(page, company["name"], company["linkedin"])
                all_results.extend(roles)
            elif not company.get("linkedin"):
                print("  ✗ No LinkedIn URL found on GPTW profile")

            company_delay()

        await browser.close()

    print(f"\n{'='*60}")
    print(f"DONE — {len(all_results)} total sales roles found")
    print(f"{'='*60}")

    if all_results:
        save_to_excel(all_results, OUTPUT_FILE)
    else:
        print("\n⚠ No matching roles found.")
        print("  Possible reasons:")
        print("  • GPTW page structure changed (check Step 1 selectors)")
        print("  • Companies have no open sales roles right now")
        print("  • Careers pages use JS frameworks that need extra scroll/wait logic")


if __name__ == "__main__":
    asyncio.run(main())