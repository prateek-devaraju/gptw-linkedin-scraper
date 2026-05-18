#!/usr/bin/env python3
"""
Step 2 — LinkedIn Jobs Scraper (Large Companies)
=================================================
Reads the latest  linkedin_links_large_*.xlsx  file produced by Step 1,
logs into LinkedIn ONCE with a single browser tab, then visits each
company's LinkedIn Jobs page one-by-one with human-like delays.

Jobs whose title contains any of the SALES_KEYWORDS AND whose location is
in the United Kingdom are saved to:
    jobs_large_YYYYMMDD.xlsx

Safe-use rules built in:
  • Single browser tab — no parallel requests
  • Long random waits between every company (30–60 s)
  • Random scroll / mouse moves to mimic human behaviour
  • Skips companies with no LinkedIn URL
  • Pauses if LinkedIn shows a rate-limit / CAPTCHA page

Run weekly (next day after medium):  py -3 step2_linkedin_jobs_large.py

Dependencies: playwright, openpyxl, beautifulsoup4
              pip install playwright openpyxl beautifulsoup4
              playwright install chromium
"""

import asyncio
import glob
import os
import random
import re
import sys
import time
from datetime import datetime
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup
from playwright.async_api import async_playwright, TimeoutError as PWTimeout
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG  — edit if needed
# ─────────────────────────────────────────────────────────────────────────────

if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

LINKEDIN_EMAIL    = "YOUR_EMAIL_HERE"
LINKEDIN_PASSWORD = "YOUR_PASSWORD_HERE"

SCRAPER_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_FILE = os.path.join(
    SCRAPER_DIR,
    f"jobs_large_{datetime.now().strftime('%Y%m%d')}.xlsx"
)

HEADLESS = False   # keep False — visible browser is harder to fingerprint

# Job title keywords to match (case-insensitive substring)
SALES_KEYWORDS = [
    "sales",
    "account manager",
    "account executive",
    "business development",
    "bdr",
    "sdr",
    "account director",
    "commercial",
    "revenue",
    "growth",
    "partnerships",
]

# ─────────────────────────────────────────────────────────────────────────────
# DELAY HELPERS  — deliberately generous to stay under LinkedIn's radar
# ─────────────────────────────────────────────────────────────────────────────

def _s(lo: float, hi: float) -> None:
    time.sleep(random.uniform(lo, hi))

def between_companies():        _s(30, 60)  # 30–60 s — used when jobs were found
def between_companies_empty():  _s(8, 15)   # 8–15 s  — used when no jobs found
def after_page_load():          _s(3, 6)    # after navigating to a page
def after_scroll():             _s(1, 2)    # between scroll steps
def short_pause():              _s(1, 2)


# UK location keywords — job must match one of these (or have no location)
UK_KEYWORDS = [
    "united kingdom", "uk", "england", "scotland", "wales", "northern ireland",
    "london", "manchester", "birmingham", "leeds", "bristol", "edinburgh",
    "glasgow", "liverpool", "sheffield", "cambridge", "oxford", "reading",
    "remote", "hybrid",
]


def is_sales_job(title: str) -> bool:
    t = title.lower()
    return any(kw in t for kw in SALES_KEYWORDS)


def is_uk_location(location: str) -> bool:
    """Returns True if location is blank (unknown) or contains a UK place name."""
    loc = location.strip()
    if not loc:
        return True   # no location shown — keep rather than discard valid UK jobs
    return any(kw in loc.lower() for kw in UK_KEYWORDS)


# ─────────────────────────────────────────────────────────────────────────────
# READ INPUT EXCEL — pick the latest linkedin_links_large_*.xlsx
# ─────────────────────────────────────────────────────────────────────────────

def load_large_companies() -> list[dict]:
    pattern = os.path.join(SCRAPER_DIR, "linkedin_links_large_*.xlsx")
    files   = sorted(glob.glob(pattern), reverse=True)   # newest first
    if not files:
        sys.exit("❌  No linkedin_links_large_*.xlsx file found in scraper folder.\n"
                 "    Run step1_linkedin_links.py first.")

    source = files[0]
    print(f"  Reading companies from: {os.path.basename(source)}", flush=True)

    wb = openpyxl.load_workbook(source, data_only=True)
    ws = wb.active

    headers = [str(c.value).strip().lower() if c.value else "" for c in ws[1]]
    try:
        name_col = headers.index("company name") + 1
        li_col   = headers.index("linkedin url")  + 1
    except ValueError:
        sys.exit("❌  Could not find 'Company Name' / 'LinkedIn URL' columns in the Excel file.")

    companies = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = str(row[name_col - 1] or "").strip()
        li   = str(row[li_col   - 1] or "").strip()
        if name and li and li.lower() != "none":
            companies.append({"name": name, "linkedin": li})

    print(f"  ✓ Loaded {len(companies)} companies with LinkedIn URLs", flush=True)
    return companies


# ─────────────────────────────────────────────────────────────────────────────
# LINKEDIN LOGIN
# ─────────────────────────────────────────────────────────────────────────────

async def linkedin_login(page) -> bool:
    print("\n" + "="*60, flush=True)
    print("  Logging into LinkedIn...", flush=True)
    print("="*60, flush=True)

    try:
        await page.goto("https://www.linkedin.com/login",
                        wait_until="domcontentloaded", timeout=45000)
    except Exception as e:
        print(f"  ✗ Could not load LinkedIn login page: {e}", flush=True)
        return False

    after_page_load()

    # Already logged in?
    if any(x in page.url for x in ("feed", "mynetwork", "jobs")):
        print("  ✓ Already logged in", flush=True)
        return True

    try:
        await page.wait_for_selector("#username", timeout=10000)
        for ch in LINKEDIN_EMAIL:
            await page.type("#username", ch, delay=random.randint(60, 140))
        _s(0.4, 0.8)
        for ch in LINKEDIN_PASSWORD:
            await page.type("#password", ch, delay=random.randint(60, 140))
        _s(0.5, 1.0)
        await page.click('button[type="submit"]')
        print("  Credentials submitted — waiting for LinkedIn feed...", flush=True)
    except Exception as e:
        print(f"  ⚠  Auto-login failed ({e}). Please log in manually in the browser.", flush=True)

    # Wait up to 3 min — handles CAPTCHA / email-verify you solve manually
    try:
        await page.wait_for_url(
            lambda url: any(x in url for x in ("feed", "mynetwork", "jobs", "/in/")),
            timeout=180_000,
        )
        print("  ✓ LinkedIn login confirmed", flush=True)
        return True
    except Exception:
        print(f"  ✗ Login timed out (current URL: {page.url})", flush=True)
        return False


# ─────────────────────────────────────────────────────────────────────────────
# HUMAN-LIKE SCROLL
# ─────────────────────────────────────────────────────────────────────────────

async def human_scroll(page, steps: int = 4) -> None:
    for _ in range(steps):
        distance = random.randint(300, 700)
        await page.mouse.wheel(0, distance)
        after_scroll()


# ─────────────────────────────────────────────────────────────────────────────
# BUILD LINKEDIN JOBS URL FROM COMPANY PAGE URL
# ─────────────────────────────────────────────────────────────────────────────

def make_jobs_url(linkedin_url: str) -> str:
    parsed = urlparse(linkedin_url.strip())
    parts  = [p for p in parsed.path.split("/") if p]
    try:
        idx  = parts.index("company")
        slug = parts[idx + 1]
    except (ValueError, IndexError):
        base = linkedin_url.rstrip("/")
        return base + "/jobs/"
    return f"https://www.linkedin.com/company/{slug}/jobs/"


# ─────────────────────────────────────────────────────────────────────────────
# PARSE JOBS FROM PAGE HTML
# ─────────────────────────────────────────────────────────────────────────────

def parse_jobs_from_html(html: str, company_name: str, source_url: str, today: str) -> list[dict]:
    """Extract matching sales + UK jobs from a LinkedIn jobs search results page."""
    soup    = BeautifulSoup(html, "html.parser")
    results = []

    # Primary selectors for job cards on the full search results page
    job_cards = soup.select(
        "li.jobs-search-results__list-item, "
        ".job-card-container, "
        "li.jobs-job-card, "
        "div[data-job-id], "
        ".job-card-list"
    )

    # Fallback: any link to /jobs/view/
    if not job_cards:
        for a in soup.select("a[href*='/jobs/view/']"):
            title = a.get_text(strip=True)
            if not title or not is_sales_job(title):
                continue
            location = ""
            parent = a.parent
            if parent:
                loc_el = parent.find(class_=re.compile(r"location|city|geo|region", re.I))
                if loc_el:
                    location = loc_el.get_text(strip=True)
            if not is_uk_location(location):
                continue
            href = a.get("href", "")
            url  = urljoin("https://www.linkedin.com", href).split("?")[0] if href else source_url
            results.append({
                "company"   : company_name,
                "job_title" : title[:200],
                "location"  : location,
                "job_url"   : url,
                "li_page"   : source_url,
                "date_found": today,
            })
        return results

    for card in job_cards:
        title_el = card.select_one(
            ".job-card-list__title, "
            ".job-card-container__link strong, "
            "[class*='title'], h3, h4"
        )
        title = title_el.get_text(strip=True) if title_el else card.get_text(" ", strip=True)[:120]
        if not title or not is_sales_job(title):
            continue

        loc_el = card.select_one(
            ".job-card-container__metadata-item, "
            "[class*='location'], "
            "li[class*='metadata']"
        )
        location = loc_el.get_text(strip=True) if loc_el else ""
        if not is_uk_location(location):
            continue

        link_el = card.select_one("a[href*='/jobs/view/']")
        if link_el:
            href = link_el.get("href", "")
            url  = urljoin("https://www.linkedin.com", href).split("?")[0]
        else:
            url = source_url

        results.append({
            "company"   : company_name,
            "job_title" : title[:200],
            "location"  : location,
            "job_url"   : url,
            "li_page"   : source_url,
            "date_found": today,
        })

    return results


# ─────────────────────────────────────────────────────────────────────────────
# SCRAPE ONE COMPANY — click "Show all jobs" then paginate
# ─────────────────────────────────────────────────────────────────────────────

async def scrape_company_jobs(page, company: dict) -> list[dict]:
    jobs_url = make_jobs_url(company["linkedin"])
    all_results: list[dict] = []
    today = datetime.now().strftime("%Y-%m-%d")

    # ── 1. Land on /company/<slug>/jobs/ preview page ─────────────────────────
    try:
        await page.goto(jobs_url, wait_until="domcontentloaded", timeout=40000)
    except PWTimeout:
        print(f"    ✗ Timed out loading {jobs_url}", flush=True)
        return all_results
    except Exception as e:
        print(f"    ✗ Navigation error: {e}", flush=True)
        return all_results

    after_page_load()

    if any(x in page.url for x in ("authwall", "login", "checkpoint")):
        print("    ⚠  Auth-wall hit — pausing 90s", flush=True)
        _s(90, 120)
        return all_results

    await human_scroll(page, steps=2)

    # ── 2. Click "Show all jobs" to get the full search results URL ───────────
    full_search_url = None
    try:
        # The button text varies: "Show all jobs", "See all jobs", "Show all X jobs"
        btn = page.get_by_role("link", name=re.compile(r"show all|see all", re.I))
        if await btn.count() == 0:
            # Try button element as well
            btn = page.get_by_role("button", name=re.compile(r"show all|see all", re.I))
        if await btn.count() > 0:
            await btn.first.click()
            await page.wait_for_load_state("domcontentloaded", timeout=15000)
            _s(2, 4)
            full_search_url = page.url
            print(f"    → Clicked 'Show all jobs' → {full_search_url[:80]}...", flush=True)
    except Exception:
        pass   # button not found — fall through to preview scrape

    # ── 3. If we landed on the full search, paginate through all pages ────────
    if full_search_url and "/jobs/search/" in full_search_url:
        # Strip to base search URL (remove page offset)
        base_search = full_search_url.split("&start=")[0].split("?start=")[0]
        # Also strip any keyword filter LinkedIn may auto-add — keep company filter
        page_num = 0
        while True:
            offset = page_num * 25
            paginated_url = f"{base_search}&start={offset}" if "?" in base_search \
                            else f"{base_search}?start={offset}"

            if page_num > 0:
                try:
                    await page.goto(paginated_url, wait_until="domcontentloaded", timeout=30000)
                    _s(2, 4)
                    await human_scroll(page, steps=2)
                except Exception:
                    break

            html      = await page.content()
            page_jobs = parse_jobs_from_html(html, company["name"], page.url, today)

            if not page_jobs and page_num > 0:
                break   # no more results

            all_results.extend(page_jobs)

            # Check if there's a "Next" button — if not, we're on the last page
            soup = BeautifulSoup(html, "html.parser")
            next_btn = soup.select_one(
                "button[aria-label*='Next'], "
                "li.artdeco-pagination__indicator--number.active + li a, "
                "[data-test-pagination-page-btn]"
            )
            if not next_btn or page_num >= 9:   # safety cap: max 10 pages (250 jobs)
                break

            page_num += 1
            _s(3, 6)   # polite pause between pagination

    else:
        # ── 4. Fallback: just scrape the preview page ─────────────────────────
        html = await page.content()
        all_results = parse_jobs_from_html(html, company["name"], jobs_url, today)

    # De-duplicate by URL
    seen, unique = set(), []
    for r in all_results:
        if r["job_url"] not in seen:
            seen.add(r["job_url"])
            unique.append(r)

    return unique


# ─────────────────────────────────────────────────────────────────────────────
# SAVE TO EXCEL
# ─────────────────────────────────────────────────────────────────────────────

def save_jobs_excel(jobs: list[dict], filename: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales Jobs — Large"

    hdr_fill = PatternFill("solid", fgColor="843C0C")   # dark orange (Large colour)
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    headers  = ["#", "Company", "Job Title", "Location", "Job URL", "LinkedIn Jobs Page", "Date Found"]

    for col, hdr in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=hdr)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 22
    link_font = Font(color="0563C1", underline="single")

    for i, job in enumerate(jobs, 1):
        r = i + 1
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=job.get("company", ""))
        ws.cell(row=r, column=3, value=job.get("job_title", ""))
        ws.cell(row=r, column=4, value=job.get("location", ""))

        job_url = job.get("job_url", "")
        jc = ws.cell(row=r, column=5, value=job_url)
        if job_url:
            jc.hyperlink = job_url
            jc.font = link_font

        li_page = job.get("li_page", "")
        lc = ws.cell(row=r, column=6, value=li_page)
        if li_page:
            lc.hyperlink = li_page
            lc.font = link_font

        ws.cell(row=r, column=7, value=job.get("date_found", ""))

    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=0)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 80)

    wb.save(filename)
    print(f"\n{'='*60}", flush=True)
    print(f"  ✓ Saved  →  {os.path.basename(filename)}", flush=True)
    print(f"  Total matching jobs : {len(jobs)}", flush=True)
    print(f"{'='*60}\n", flush=True)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

async def main() -> None:
    print("\n" + "="*60, flush=True)
    print("  STEP 2 — LinkedIn Jobs Scraper (Large Companies)", flush=True)
    print("="*60, flush=True)

    companies = load_large_companies()
    all_jobs: list[dict] = []

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=HEADLESS,
            executable_path=r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
                "--disable-infobars",
            ],
        )
        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1280, "height": 900},
            locale="en-GB",
        )

        # ── Single tab — open once, reuse throughout ──────────────────────────
        page = await context.new_page()

        # ── Login ─────────────────────────────────────────────────────────────
        logged_in = await linkedin_login(page)
        if not logged_in:
            print("\n❌  Could not log in to LinkedIn. Exiting.", flush=True)
            await browser.close()
            return

        after_page_load()

        # ── Visit each company jobs page ──────────────────────────────────────
        total = len(companies)
        for idx, company in enumerate(companies, 1):
            print(f"\n[{idx:>3}/{total}]  {company['name']}", flush=True)
            print(f"         LinkedIn: {company['linkedin']}", flush=True)

            jobs = await scrape_company_jobs(page, company)

            if jobs:
                print(f"         ✓ Found {len(jobs)} matching job(s):", flush=True)
                for j in jobs:
                    print(f"           • {j['job_title']}  |  {j['location'] or 'location n/a'}", flush=True)
                all_jobs.extend(jobs)
                # Full delay after a match — give LinkedIn a proper breather
                if idx < total:
                    wait = random.uniform(30, 60)
                    print(f"         ⏳ Waiting {wait:.0f}s (jobs found)...", flush=True)
                    time.sleep(wait)
            else:
                print("         — No jobs found", flush=True)
                # Short delay — no need to linger, just respect rate limits
                if idx < total:
                    wait = random.uniform(8, 15)
                    print(f"         ⏳ Waiting {wait:.0f}s (skipping ahead)...", flush=True)
                    time.sleep(wait)

        await browser.close()

    # ── Save results ──────────────────────────────────────────────────────────
    if all_jobs:
        save_jobs_excel(all_jobs, OUTPUT_FILE)
    else:
        print("\n⚠  No matching jobs found across all companies.", flush=True)
        print("  Possible reasons:", flush=True)
        print("  • Companies have no open sales roles right now", flush=True)
        print("  • LinkedIn rendered jobs client-side — try scrolling longer", flush=True)
        print("  • Account was briefly rate-limited", flush=True)


if __name__ == "__main__":
    asyncio.run(main())
