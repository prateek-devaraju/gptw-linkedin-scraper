#!/usr/bin/env python3
"""Diagnostic: inspect a GPTW certified-company profile page structure."""
import asyncio, sys
if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from playwright.async_api import async_playwright
from bs4 import BeautifulSoup

# A known company from the list
TEST_URL = "https://www.greatplacetowork.co.uk/certified-company/1573192"

async def main():
    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=False,
            executable_path=r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            args=["--no-sandbox"],
        )
        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
        )
        page = await context.new_page()
        print(f"Loading: {TEST_URL}")
        await page.goto(TEST_URL, wait_until="networkidle", timeout=30000)
        await asyncio.sleep(3)

        html = await page.content()
        soup = BeautifulSoup(html, "html.parser")

        print(f"\nPage title: {soup.title.string if soup.title else 'N/A'}")
        print(f"Page URL:   {page.url}")

        # Print all external links
        print("\n=== All external <a> links ===")
        for a in soup.find_all("a", href=True):
            href = a["href"]
            text = a.get_text(strip=True)[:60]
            if href.startswith("http") and "greatplacetowork" not in href:
                print(f"  [{text}] -> {href}")

        # Print h1/h2 headings (likely company name)
        print("\n=== Headings ===")
        for tag in soup.find_all(["h1", "h2", "h3"]):
            print(f"  <{tag.name}> {tag.get_text(strip=True)[:100]}")

        # Print all unique class names on divs/sections
        print("\n=== Div/section classes (unique, first 40) ===")
        classes = set()
        for el in soup.find_all(["div", "section", "article"]):
            for c in el.get("class", []):
                classes.add(c)
        for c in sorted(classes)[:40]:
            print(f"  .{c}")

        with open("gptw_profile.html", "w", encoding="utf-8") as f:
            f.write(html)
        print("\nFull HTML saved to gptw_profile.html")

        await browser.close()

asyncio.run(main())
