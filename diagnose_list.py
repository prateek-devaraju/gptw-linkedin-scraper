#!/usr/bin/env python3
"""Diagnostic: inspect the GPTW 2025 small companies list page structure."""
import asyncio, sys
if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from playwright.async_api import async_playwright
from bs4 import BeautifulSoup

LIST_URL = "https://www.greatplacetowork.co.uk/best-workplaces/2025?size=small"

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
        print(f"Loading: {LIST_URL}")
        await page.goto(LIST_URL, wait_until="networkidle", timeout=30000)
        await asyncio.sleep(3)

        # Scroll to load lazy content
        for _ in range(4):
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            await asyncio.sleep(2)

        html = await page.content()
        soup = BeautifulSoup(html, "html.parser")

        # Find all certified-company links and show surrounding context
        print("\n=== certified-company links (first 15) ===")
        links = soup.select('a[href*="/certified-company/"]')
        print(f"Total found: {len(links)}")
        for a in links[:15]:
            href = a.get("href", "")
            text = a.get_text(" ", strip=True)[:80]
            # Show parent element classes
            parent = a.parent
            parent_class = parent.get("class", []) if parent else []
            print(f"\n  href : {href}")
            print(f"  text : {text!r}")
            print(f"  parent tag/class: <{parent.name}> {parent_class}")
            # Show sibling text nodes that might contain company name
            grandparent = parent.parent if parent else None
            if grandparent:
                gp_text = grandparent.get_text(" ", strip=True)[:120]
                print(f"  grandparent text: {gp_text!r}")

        with open("gptw_list.html", "w", encoding="utf-8") as f:
            f.write(html)
        print("\nFull HTML saved to gptw_list.html")

        await browser.close()

asyncio.run(main())
