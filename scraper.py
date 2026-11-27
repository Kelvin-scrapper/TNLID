"""
TNLID Scraper — Taiwan Non-Life Insurance Industry Capital Utilization (Table 16-1)

Source: https://www.tii.org.tw/tii/english/rd/importantIndices/
Usage : fetch_data(downloads_dir) -> local path to the downloaded .xls, or None
"""

import os


PAGE_URL = "https://www.tii.org.tw/tii/english/rd/importantIndices/"
SECTION_HEADER_TEXT = "Non-Life Insurance Industry"


def fetch_data(downloads_dir: str = "downloads") -> str | None:
    """
    Download the Table 16-1 (Non-Life Insurance) .xls file. Download only —
    no parsing or data extraction here; mapper.py opens the file and extracts data.
    """
    from playwright.sync_api import sync_playwright

    os.makedirs(downloads_dir, exist_ok=True)

    _STEALTH = """
        Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
        Object.defineProperty(navigator, 'plugins',   {get: () => [1, 2, 3, 4, 5]});
        Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
        window.chrome = {runtime: {}};
    """

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            channel="chrome",  # system Chrome — never bundled Chromium
            headless=True,
            args=["--disable-blink-features=AutomationControlled"],
        )
        ctx = browser.new_context(
            accept_downloads=True,
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1920, "height": 1080},
        )
        ctx.add_init_script(_STEALTH)
        page = ctx.new_page()

        print(f"[scraper] Loading {PAGE_URL} ...")
        page.goto(PAGE_URL, wait_until="domcontentloaded", timeout=60_000)

        print(f"[scraper] Expanding '{SECTION_HEADER_TEXT}' section...")
        section_header = page.locator("div.card-header", has_text=SECTION_HEADER_TEXT).first
        section_header.wait_for(state="visible", timeout=20_000)
        section_header.scroll_into_view_if_needed()
        section_header.click()
        page.wait_for_timeout(3_000)  # let the accordion finish expanding

        print("[scraper] Looking for the 16-1 XLS download link...")
        link = page.locator("a[href*='16-1_']").first
        try:
            href = link.get_attribute("href", timeout=10_000)
        except Exception:
            href = None

        if not href:
            print("[scraper] WARNING: could not find the 16-1 download link")
            page.screenshot(path=os.path.join(downloads_dir, "debug_no_link_found.png"), full_page=True)
            with open(os.path.join(downloads_dir, "debug_page.html"), "w", encoding="utf-8") as f:
                f.write(page.content())
            browser.close()
            return None

        filename = href.rstrip("/").split("/")[-1]
        print(f"[scraper] Found link: {href}")

        with page.expect_download(timeout=60_000) as dl_info:
            link.click()
        download = dl_info.value

        out_path = os.path.join(downloads_dir, filename)
        download.save_as(out_path)
        browser.close()

    file_size = os.path.getsize(out_path)
    print(f"[scraper] Downloaded: {out_path} ({file_size:,} bytes)")
    if file_size < 1_000:
        print(f"[scraper] WARNING: downloaded file is suspiciously small ({file_size} bytes)")
        return None

    return out_path
