#!/usr/bin/env python3
"""Diagnostic: show what page LinkedIn actually loads."""
import asyncio, sys
if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from playwright.async_api import async_playwright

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

        print("Navigating to LinkedIn login...")
        try:
            await page.goto("https://www.linkedin.com/login", wait_until="domcontentloaded", timeout=45000)
        except Exception as e:
            print(f"goto error: {e}")

        await asyncio.sleep(5)
        print(f"Final URL: {page.url}")
        print(f"Page title: {await page.title()}")

        # Check what input fields exist
        inputs = await page.query_selector_all("input")
        print(f"\nInput fields found: {len(inputs)}")
        for inp in inputs:
            id_ = await inp.get_attribute("id")
            name = await inp.get_attribute("name")
            type_ = await inp.get_attribute("type")
            print(f"  id={id_!r}  name={name!r}  type={type_!r}")

        # Save the page HTML
        html = await page.content()
        with open("linkedin_page.html", "w", encoding="utf-8") as f:
            f.write(html)
        print("\nHTML saved to linkedin_page.html")

        input("\nPress Enter to close browser...")
        await browser.close()

asyncio.run(main())
