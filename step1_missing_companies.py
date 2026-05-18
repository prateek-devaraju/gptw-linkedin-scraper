#!/usr/bin/env python3
"""
Step 1: Missing Companies (2024/2025 vs 2026)
Finds companies that won in 2024 or 2025 but NOT in 2026.
Extracts their LinkedIn URLs and saves them to separate Excel files per category.
"""

import asyncio
import sys
import time
import random
from datetime import datetime
from urllib.parse import urljoin
import os

from bs4 import BeautifulSoup
from playwright.async_api import async_playwright
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

GPTW_BASE_URL  = "https://www.greatplacetowork.co.uk"
HEADLESS       = False
TODAY          = datetime.now().strftime("%Y%m%d")

SIZES = [
    ("Small", "small", "4472C4"),
    ("Medium", "medium", "375623"),
    ("Large", "large", "843C0C"),
    ("Super Large", "superlarge", "1F4E79")
]

def _sleep(lo: float, hi: float):
    time.sleep(random.uniform(lo, hi))

async def scrape_list(page, year: int, size_param: str, label: str) -> dict:
    url = f"https://www.greatplacetowork.co.uk/best-workplaces/{year}?size={size_param}"
    print(f"    Fetching {year} {label}...", flush=True)
    
    try:
        await page.goto(url, wait_until="networkidle", timeout=40000)
    except Exception as e:
        print(f"      ✗ Error loading {url}: {e}", flush=True)
        return {}
    
    _sleep(2, 4)
    
    # Try clicking the size tab just in case the query param isn't enough on older pages
    try:
        for try_text in [label, label.upper()]:
            tab = page.get_by_role("link", name=try_text, exact=True)
            if await tab.count() > 0:
                await tab.first.click()
                break
    except:
        pass
    
    _sleep(2, 4)

    # Click "View all" button
    try:
        for btn_text in [
            f"View all {year} winners",
            f"view all {year} winners",
            f"View All {year} Winners",
            "View all winners",
            "Show all",
        ]:
            btn = page.get_by_role("button", name=btn_text, exact=False)
            if await btn.count() == 0:
                btn = page.get_by_role("link", name=btn_text, exact=False)
            if await btn.count() > 0:
                await btn.first.click()
                await page.wait_for_load_state("networkidle", timeout=15000)
                _sleep(1.5, 3)
                break
    except:
        pass

    # Scroll
    for _ in range(15):
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        _sleep(0.8, 1.5)

    html = await page.content()
    soup = BeautifulSoup(html, "html.parser")

    companies = {} # normalized_name -> {name, url}
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if "/certified-company/" not in href:
            continue
        
        full_url = urljoin(GPTW_BASE_URL, href) if href.startswith("/") else href
        
        name = ""
        parent = a.find_parent(class_=lambda c: c and "bestwotkplace-single" in " ".join(c) if c else False)
        if parent:
            title_div = parent.select_one('[class*="title"]')
            if title_div:
                name = title_div.get_text(strip=True)
        if not name:
            name = a.get_text(strip=True)
        
        if name:
            normalized = name.lower().strip()
            companies[normalized] = {"name": name, "url": full_url}
            
    print(f"      ✓ Found {len(companies)} companies for {year} {label}", flush=True)
    return companies


async def extract_profile_details(page, url: str, name: str) -> dict:
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=30000)
        _sleep(1.5, 3)
    except:
        return {"linkedin": None, "website": None}

    try:
        await page.evaluate("document.querySelectorAll('.om-modal-container, .pum-overlay, [class*=\"modal\"], [id*=\"modal\"]').forEach(m => m.remove());")
    except:
        pass

    html = await page.content()
    soup = BeautifulSoup(html, "html.parser")

    linkedin = None
    website = None

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if "linkedin.com/company" in href and "great-place-to-work" not in href.lower() and not linkedin:
            linkedin = href
        if "visit their website" in a.get_text(strip=True).lower() and not website:
            website = href

    return {"linkedin": linkedin, "website": website}


def save_missing_companies(companies: list, size_label: str, colour: str):
    if not companies:
        return
        
    filename = f"missing_companies_{size_label.lower().replace(' ', '')}_{TODAY}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Missing {size_label}"
    ws.sheet_properties.tabColor = colour

    headers = ["#", "Company Name", "Missing Year(s)", "LinkedIn URL", "Company Website", "GPTW Profile URL"]
    hdr_fill = PatternFill("solid", fgColor=colour)
    hdr_font = Font(bold=True, color="FFFFFF", size=11)

    for col, hdr in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=hdr)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 22
    link_font = Font(color="0563C1", underline="single")

    for i, co in enumerate(companies, 1):
        r = i + 1
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=co["name"])
        ws.cell(row=r, column=3, value=", ".join(sorted(list(co["years"]), reverse=True)))

        li_cell = ws.cell(row=r, column=4, value=co["linkedin"] or "")
        if co["linkedin"]:
            li_cell.hyperlink = co["linkedin"]
            li_cell.font = link_font

        web_cell = ws.cell(row=r, column=5, value=co["website"] or "")
        if co["website"]:
            web_cell.hyperlink = co["website"]
            web_cell.font = link_font

        gptw_cell = ws.cell(row=r, column=6, value=co["url"])
        if co["url"]:
            gptw_cell.hyperlink = co["url"]
            gptw_cell.font = link_font

    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=0)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 80)

    wb.save(filename)
    print(f"\n  ✓ Saved missing {size_label} companies → {filename}", flush=True)


async def main():
    print("\n" + "="*60, flush=True)
    print("  STEP 1 — Missing Companies (2024/2025 vs 2026)", flush=True)
    print("="*60, flush=True)

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=HEADLESS,
            executable_path=r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
        )
        context = await browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            viewport={"width": 1280, "height": 900},
            locale="en-GB"
        )
        page = await context.new_page()

        for label, size_param, colour in SIZES:
            print(f"\n[{label}] Processing category...", flush=True)
            
            comp_2026 = await scrape_list(page, 2026, size_param, label)
            comp_2025 = await scrape_list(page, 2025, size_param, label)
            comp_2024 = await scrape_list(page, 2024, size_param, label)

            missing_dict = {} # normalized_name -> dict

            # Check 2025
            for norm_name, data in comp_2025.items():
                if norm_name not in comp_2026:
                    if norm_name not in missing_dict:
                        missing_dict[norm_name] = {"name": data["name"], "url": data["url"], "years": set()}
                    missing_dict[norm_name]["years"].add("2025")

            # Check 2024
            for norm_name, data in comp_2024.items():
                if norm_name not in comp_2026:
                    if norm_name not in missing_dict:
                        missing_dict[norm_name] = {"name": data["name"], "url": data["url"], "years": set()}
                    missing_dict[norm_name]["years"].add("2024")

            missing_list = list(missing_dict.values())
            print(f"\n  Found {len(missing_list)} missing companies in {label} category.", flush=True)

            if not missing_list:
                continue

            print(f"  Extracting LinkedIn URLs for {len(missing_list)} companies...", flush=True)
            for idx, co in enumerate(missing_list, 1):
                print(f"    [{idx:>3}/{len(missing_list)}] {co['name']}", end="", flush=True)
                details = await extract_profile_details(page, co["url"], co["name"])
                co["linkedin"] = details["linkedin"]
                co["website"] = details["website"]
                print(f"  → LinkedIn: {'✓' if details['linkedin'] else '✗'}", flush=True)

            save_missing_companies(missing_list, label, colour)

        await browser.close()

if __name__ == "__main__":
    asyncio.run(main())
