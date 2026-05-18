#!/usr/bin/env python3
"""Diagnostic: dump GPTW small companies page HTML to find correct selectors."""
import asyncio
import sys
if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from playwright.async_api import async_playwright
from bs4 import BeautifulSoup

GPTW_SMALL_URL = "https://www.greatplacetowork.co.uk/best-workplaces/uk/small/"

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
            locale="en-GB",
        )
        page = await context.new_page()
        print(f"Navigating to {GPTW_SMALL_URL}...")
        await page.goto(GPTW_SMALL_URL, wait_until="networkidle", timeout=30000)
        await asyncio.sleep(3)

        # Scroll to load lazy content
        for _ in range(3):
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            await asyncio.sleep(2)

        html = await page.content()
        soup = BeautifulSoup(html, "html.parser")

        # Find all <a> tags and print unique href patterns
        hrefs = set()
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if href and href.startswith("/") or "greatplacetowork" in href:
                hrefs.add(href[:80])

        print("\n=== All internal links (first 50) ===")
        for h in sorted(hrefs)[:50]:
            print(" ", h)

        # Print all class names to find company card classes
        print("\n=== Unique classes on <a> tags ===")
        classes = set()
        for a in soup.find_all("a", href=True):
            for cls in a.get("class", []):
                classes.add(cls)
        for c in sorted(classes)[:40]:
            print(" ", c)

        # Save HTML for inspection
        with open("gptw_page.html", "w", encoding="utf-8") as f:
            f.write(html)
        print("\nFull HTML saved to gptw_page.html")

        await browser.close()

asyncio.run(main())
