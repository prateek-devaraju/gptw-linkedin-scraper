#!/usr/bin/env python3
"""
GPTW UK Best Workplaces 2026 — LinkedIn Link Collector (Super Large)
=====================================================================
Navigates to https://www.greatplacetowork.co.uk/best-workplaces/2026,
clicks the "SUPER LARGE" filter tab, scrapes all company profile links,
visits each profile, extracts the LinkedIn URL, then saves:
    linkedin_links_superlarge_YYYYMMDD.xlsx

Usage:   py -3 step1_linkedin_links_superlarge.py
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

LABEL       = "Super Large"
FILTER_TEXT = "SUPER LARGE"          # exact text on the tab button
OUTPUT_FILE = f"linkedin_links_superlarge_{TODAY}.xlsx"
TAB_COLOUR  = "1F4E79"               # deep navy blue for Super Large

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _sleep(lo: float, hi: float) -> None:
    time.sleep(random.uniform(lo, hi))

def short_delay():  _sleep(1.5, 3.0)
def scroll_delay(): _sleep(0.8, 1.8)


# ─────────────────────────────────────────────────────────────────────────────
# STEP A — Load list page, click Super Large filter, collect profile URLs
# ─────────────────────────────────────────────────────────────────────────────

async def get_company_profile_urls(page) -> list[dict]:
    print(f"\n{'='*60}", flush=True)
    print(f"  Loading GPTW UK Best Workplaces 2026 — {LABEL}", flush=True)
    print(f"{'='*60}", flush=True)

    await page.goto(GPTW_LIST_2026, wait_until="networkidle", timeout=60000)
    short_delay()

    # ── Strategy 1: navigate directly to ?size=superlarge URL ────────────────
    # The page defaults to Super Large but the URL param makes it explicit
    superlarge_url = f"{GPTW_LIST_2026}?size=superlarge"
    print(f"  Navigating to: {superlarge_url}", flush=True)
    await page.goto(superlarge_url, wait_until="networkidle", timeout=60000)
    short_delay()

    # ── Strategy 2: also try clicking the tab in case the URL alone isn't enough
    clicked = False
    try:
        # Tab text is all-caps "SUPER LARGE" on the site
        for try_text in ["SUPER LARGE", "Super Large", "super large"]:
            tab = page.get_by_role("link", name=try_text, exact=True)
            if await tab.count() > 0:
                await tab.first.click()
                clicked = True
                break
    except Exception:
        pass

    if not clicked:
        # Fallback: scan all <a> tags for matching text
        try:
            links = await page.query_selector_all("a")
            for link in links:
                txt = (await link.inner_text()).strip().upper()
                if "SUPER" in txt and "LARGE" in txt:
                    await link.click()
                    clicked = True
                    break
        except Exception:
            pass

    if clicked:
        print("  ✓ Clicked 'Super Large' filter tab", flush=True)
    else:
        print("  ⚠  Tab click skipped (URL navigation should be sufficient)", flush=True)

    await page.wait_for_load_state("networkidle", timeout=15000)
    short_delay()

    # ── Click "View all 2026 winners" to expand the full list ─────────────────
    # The page initially shows only ~10 companies; this button loads all of them
    try:
        for btn_text in [
            "View all 2026 winners",
            "view all 2026 winners",
            "View All 2026 Winners",
            "View all winners",
            "Show all",
        ]:
            btn = page.get_by_role("button", name=btn_text, exact=False)
            if await btn.count() == 0:
                btn = page.get_by_role("link", name=btn_text, exact=False)
            if await btn.count() > 0:
                await btn.first.click()
                print(f"  ✓ Clicked '{btn_text}' — waiting for all companies to load...", flush=True)
                await page.wait_for_load_state("networkidle", timeout=20000)
                short_delay()
                break
    except Exception as e:
        print(f"  ⚠  Could not click 'View all' button ({e}) — will try scrolling instead", flush=True)

    # ── Scroll to trigger all lazy-loaded cards ────────────────────────────────
    print("  Scrolling to load all company cards...", flush=True)
    for _ in range(15):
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
            "size_category"   : LABEL,
        })

    print(f"  ✓ Found {len(companies)} {LABEL} company profiles", flush=True)
    return companies


# ─────────────────────────────────────────────────────────────────────────────
# STEP B — Visit each profile page and extract LinkedIn + website
# ─────────────────────────────────────────────────────────────────────────────

async def extract_linkedin_from_profile(page, company: dict) -> dict:
    try:
        await page.goto(company["gptw_profile_url"], wait_until="domcontentloaded", timeout=30000)
        short_delay()
    except Exception as e:
        print(f"    ✗ Could not load profile: {e}", flush=True)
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
    print(f"    [{icon}] {company['name']:<45} LinkedIn: {linkedin or '—'}", flush=True)
    return company


# ─────────────────────────────────────────────────────────────────────────────
# SAVE TO EXCEL
# ─────────────────────────────────────────────────────────────────────────────

def save_to_excel(companies: list[dict]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{LABEL} LinkedIn Links"
    ws.sheet_properties.tabColor = TAB_COLOUR

    headers  = ["#", "Company Name", "LinkedIn URL", "Company Website", "GPTW Profile URL", "Scraped Date"]
    hdr_fill = PatternFill("solid", fgColor=TAB_COLOUR)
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

    wb.save(OUTPUT_FILE)

    found     = sum(1 for c in companies if c.get("linkedin"))
    not_found = len(companies) - found
    print(f"\n{'='*60}", flush=True)
    print(f"  ✓ Saved  →  {OUTPUT_FILE}", flush=True)
    print(f"  Total companies  : {len(companies)}", flush=True)
    print(f"  With LinkedIn    : {found}", flush=True)
    print(f"  Without LinkedIn : {not_found}", flush=True)
    print(f"{'='*60}\n", flush=True)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

async def main() -> None:
    print("\n" + "="*60, flush=True)
    print("  STEP 1 — GPTW Super Large LinkedIn Collector", flush=True)
    print("="*60, flush=True)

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

        # ── A: navigate to Super Large, collect GPTW profile URLs ─────────────
        companies = await get_company_profile_urls(page)

        if not companies:
            print("\n❌  No companies found. Check if the filter tab text has changed.", flush=True)
            await browser.close()
            return

        # ── B: visit each profile, extract LinkedIn URL ───────────────────────
        print(f"\n  Visiting {len(companies)} Super Large company profiles...\n", flush=True)

        for idx, company in enumerate(companies, 1):
            print(f"  [{idx:>3}/{len(companies)}] {company['name']}", flush=True)
            companies[idx - 1] = await extract_linkedin_from_profile(page, company)

        # ── Save ──────────────────────────────────────────────────────────────
        save_to_excel(companies)

        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())
