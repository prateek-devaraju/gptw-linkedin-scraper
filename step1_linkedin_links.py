#!/usr/bin/env python3
"""
GPTW UK Best Workplaces 2026 — LinkedIn Link Collector (Medium & Large)
========================================================================
Navigates to https://www.greatplacetowork.co.uk/best-workplaces/2026,
clicks the Medium / Large filter tab, scrapes all ~100 company profile
links, visits each profile, extracts the LinkedIn URL, then saves:
    linkedin_links_medium_YYYYMMDD.xlsx
    linkedin_links_large_YYYYMMDD.xlsx

Usage:   python step1_linkedin_links.py
Dependencies: playwright, openpyxl, beautifulsoup4
"""

import asyncio
import sys
import time
import random
from datetime import datetime
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from playwright.async_api import async_playwright
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

GPTW_BASE_URL  = "https://www.greatplacetowork.co.uk"
GPTW_LIST_2026 = "https://www.greatplacetowork.co.uk/best-workplaces/2026"
HEADLESS       = False
TODAY          = datetime.now().strftime("%Y%m%d")

# Each entry: (display label, filter tab text, output Excel filename)
CATEGORIES = [
    ("Medium", "Medium", f"linkedin_links_medium_{TODAY}.xlsx"),
    ("Large",  "Large",  f"linkedin_links_large_{TODAY}.xlsx"),
]

TAB_COLOURS = {"Medium": "375623", "Large": "843C0C"}

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _sleep(lo: float, hi: float) -> None:
    time.sleep(random.uniform(lo, hi))

def short_delay():  _sleep(1.5, 3.0)
def scroll_delay(): _sleep(0.8, 1.8)


# ─────────────────────────────────────────────────────────────────────────────
# STEP A — Load list page, click category filter, collect profile URLs
# ─────────────────────────────────────────────────────────────────────────────

async def get_company_profile_urls(page, label: str) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"  Loading GPTW UK Best Workplaces 2026 — {label}")
    print(f"{'='*60}")

    await page.goto(GPTW_LIST_2026, wait_until="networkidle", timeout=60000)
    short_delay()

    # ── Click the size filter tab (Medium / Large) ────────────────────────────
    # Tabs are <a> links in the filter bar; match by visible text
    clicked = False
    try:
        # Try exact text match first
        tab = page.get_by_role("link", name=label, exact=True)
        if await tab.count() > 0:
            await tab.first.click()
            clicked = True
    except Exception:
        pass

    if not clicked:
        # Fallback: find any <a> whose text equals the label
        try:
            links = await page.query_selector_all("a")
            for link in links:
                txt = (await link.inner_text()).strip()
                if txt == label:
                    await link.click()
                    clicked = True
                    break
        except Exception:
            pass

    if not clicked:
        print(f"  ⚠  Could not click '{label}' filter tab — scraping whatever is loaded")
    else:
        print(f"  ✓ Clicked '{label}' filter tab")

    await page.wait_for_load_state("networkidle", timeout=15000)
    short_delay()

    # ── Scroll to trigger all lazy-loaded cards ────────────────────────────────
    for _ in range(10):
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        scroll_delay()

    html = await page.content()
    soup = BeautifulSoup(html, "html.parser")

    companies: list[dict] = []
    seen: set[str] = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if "/certified-company/" not in href:
            continue
        full_url = urljoin(GPTW_BASE_URL, href) if href.startswith("/") else href
        if full_url in seen:
            continue
        seen.add(full_url)

        # Try to pull name from surrounding card
        name = ""
        parent = a.find_parent(
            class_=lambda c: c and "bestwotkplace-single" in " ".join(c) if c else False
        )
        if parent:
            title_div = parent.select_one('[class*="title"]')
            if title_div:
                name = title_div.get_text(strip=True)
        if not name:
            name = a.get_text(strip=True)
        if not name:
            name = "(unknown)"

        companies.append({
            "name"            : name,
            "gptw_profile_url": full_url,
            "size_category"   : label,
        })

    print(f"  ✓ Found {len(companies)} {label} company profiles")
    return companies


# ─────────────────────────────────────────────────────────────────────────────
# STEP B — Visit each profile page and extract LinkedIn + website
# ─────────────────────────────────────────────────────────────────────────────

async def extract_linkedin_from_profile(page, company: dict) -> dict:
    try:
        await page.goto(company["gptw_profile_url"], wait_until="domcontentloaded", timeout=30000)
        short_delay()
    except Exception as e:
        print(f"    ✗ Could not load profile: {e}")
        company["linkedin"] = None
        company["website"]  = None
        return company

    # Dismiss cookie banners / modals
    try:
        await page.evaluate("""
            document.querySelectorAll(
                '.om-modal-container, .pum-overlay, [class*="modal"], [id*="modal"]'
            ).forEach(m => m.remove());
        """)
    except Exception:
        pass

    html = await page.content()
    soup = BeautifulSoup(html, "html.parser")

    # Confirmed name from <h1>
    h1 = soup.select_one("h1")
    if h1:
        company["name"] = h1.get_text(strip=True)

    linkedin = None
    website  = None

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()

        if (
            "linkedin.com/company" in href
            and "great-place-to-work" not in href.lower()
            and linkedin is None
        ):
            linkedin = href

        if "visit their website" in a.get_text(strip=True).lower() and website is None:
            website = href

    company["linkedin"] = linkedin
    company["website"]  = website

    icon = "✓" if linkedin else "✗"
    print(f"    [{icon}] {company['name']:<45} LinkedIn: {linkedin or '—'}")
    return company


# ─────────────────────────────────────────────────────────────────────────────
# SAVE TO EXCEL
# ─────────────────────────────────────────────────────────────────────────────

def save_to_excel(companies: list[dict], filename: str, label: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{label} LinkedIn Links"
    ws.sheet_properties.tabColor = TAB_COLOURS.get(label, "1F4E79")

    headers  = ["#", "Company Name", "LinkedIn URL", "Company Website", "GPTW Profile URL", "Scraped Date"]
    hdr_fill = PatternFill("solid", fgColor=TAB_COLOURS.get(label, "1F4E79"))
    hdr_font = Font(bold=True, color="FFFFFF", size=11)

    for col, hdr in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=hdr)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 22
    today     = datetime.now().strftime("%Y-%m-%d")
    link_font = Font(color="0563C1", underline="single")

    for i, co in enumerate(companies, 1):
        r = i + 1
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=co.get("name", ""))

        li_url = co.get("linkedin") or ""
        li_cell = ws.cell(row=r, column=3, value=li_url)
        if li_url:
            li_cell.hyperlink = li_url
            li_cell.font = link_font

        web_url = co.get("website") or ""
        web_cell = ws.cell(row=r, column=4, value=web_url)
        if web_url:
            web_cell.hyperlink = web_url
            web_cell.font = link_font

        gptw_url = co.get("gptw_profile_url") or ""
        gptw_cell = ws.cell(row=r, column=5, value=gptw_url)
        if gptw_url:
            gptw_cell.hyperlink = gptw_url
            gptw_cell.font = link_font

        ws.cell(row=r, column=6, value=today)

    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=0)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 80)

    wb.save(filename)

    found     = sum(1 for c in companies if c.get("linkedin"))
    not_found = len(companies) - found
    print(f"\n{'='*60}")
    print(f"  ✓ Saved  →  {filename}")
    print(f"  Total companies  : {len(companies)}")
    print(f"  With LinkedIn    : {found}")
    print(f"  Without LinkedIn : {not_found}")
    print(f"{'='*60}\n")


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

async def main() -> None:
    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=HEADLESS,
            executable_path=r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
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
        page = await context.new_page()

        for label, filter_text, output_file in CATEGORIES:
            # ── A: load list page, click filter, collect URLs ─────────────────
            companies = await get_company_profile_urls(page, label)

            if not companies:
                print(f"\n⚠  No companies found for {label} — skipping.")
                continue

            # ── B: visit each profile and grab LinkedIn ───────────────────────
            print(f"\n  Visiting {len(companies)} {label} company profiles...\n")

            for idx, company in enumerate(companies, 1):
                print(f"  [{idx:>3}/{len(companies)}] {company['name']}")
                companies[idx - 1] = await extract_linkedin_from_profile(page, company)

            # ── Save to its own Excel file ────────────────────────────────────
            save_to_excel(companies, output_file, label)

        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())
