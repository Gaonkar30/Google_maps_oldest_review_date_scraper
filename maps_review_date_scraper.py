"""
Google Maps Oldest Review Scraper
==================================
- Reads business addresses from Excel (cols G, H, I, J, K)
- Finds each branch on Google Maps
- Scrapes the OLDEST review date (approximates branch opening date)
- Writes Maps URL → col U, Oldest Review Date → col V
- 3 async workers (round-robin), writer queue flushes every WRITER_FLUSH_INTERVAL seconds
"""

import asyncio
import re
import openpyxl
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout
from datetime import datetime, timedelta
from dateutil.relativedelta import relativedelta
import logging

# ─────────────────────────────────────────────
# CONFIG — edit these to match your file
# ─────────────────────────────────────────────
EXCEL_FILE          = "carwashes.xlsx"          # Path to your Excel file
SHEET_INDEX         = 0                          # 0 = first sheet, or use sheet name string
HEADER_ROWS         = 1                          # Rows to skip (header rows)

# Column numbers (1-based, A=1, B=2, ...)
BUSINESS_NAME_COL   = 2    # B  — business/brand name
ADDRESS_COL         = 7    # G  — street address
CITY_COL            = 8    # H  — city
STATE_COL           = 9    # I  — state
COUNTY_COL          = 10   # J  — county
ZIP_COL             = 11   # K  — zip code
MAPS_URL_COL        = 21   # U  — output: Google Maps link
DATE_COL            = 22   # V  — output: oldest review date

NUM_WORKERS         = 3    # parallel browser workers
WRITER_FLUSH_INTERVAL = 15  # seconds between Excel saves
MAX_SCROLL_ATTEMPTS = 80    # max scroll iterations to find oldest review
SCROLL_PAUSE_MS     = 800   # ms pause between scrolls

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────
# DATE PARSING  (converts relative → absolute)
# ─────────────────────────────────────────────
def parse_relative_date(text: str) -> str:
    """
    Converts Google's relative dates to approximate absolute dates.
    Examples:  '3 years ago' → '2022'
               '5 months ago' → 'Oct 2024'
               'a year ago' → '2024'
               '2 weeks ago' → 'Feb 2025'
    """
    now = datetime.now()
    text = text.lower().strip()

    try:
        if "just now" in text or "moment" in text:
            return now.strftime("%b %Y")

        # Replace 'a/an' with '1'
        text = re.sub(r'\ba\b|\ban\b', '1', text)

        m = re.search(r'(\d+)\s+(year|month|week|day)', text)
        if not m:
            return text  # return as-is if unparseable

        value = int(m.group(1))
        unit  = m.group(2)

        if unit == "year":
            dt = now - relativedelta(years=value)
            return str(dt.year)
        elif unit == "month":
            dt = now - relativedelta(months=value)
            return dt.strftime("%b %Y")
        elif unit == "week":
            dt = now - timedelta(weeks=value)
            return dt.strftime("%b %Y")
        elif unit == "day":
            dt = now - timedelta(days=value)
            return dt.strftime("%b %Y")
    except Exception:
        pass

    return text


# ─────────────────────────────────────────────
# SINGLE ROW SCRAPER
# ─────────────────────────────────────────────
async def scrape_row(page, row_data: dict) -> dict:
    """
    Given a page and row info, search Google Maps and return
    {'maps_url': ..., 'oldest_date': ...}
    """
    name    = row_data.get("name", "")
    address = row_data.get("address", "")
    city    = row_data.get("city", "")
    state   = row_data.get("state", "")
    zip_    = row_data.get("zip", "")

    search_query = f"{name} {address} {city} {state} {zip_}".strip()
    search_url   = f"https://www.google.com/maps/search/{search_query.replace(' ', '+')}"

    result = {"maps_url": "NOT FOUND", "oldest_date": "NOT FOUND"}

    try:
        await page.goto(search_url, wait_until="domcontentloaded", timeout=30000)
        await page.wait_for_timeout(2000)

        # ── Step 1: click first result if on a search list ────────────────
        # If Google shows a list of results, click the first one
        first_result = page.locator('a[href*="/maps/place/"]').first
        if await first_result.count() > 0:
            await first_result.click()
            await page.wait_for_timeout(2500)

        # ── Step 2: capture the Maps URL ──────────────────────────────────
        result["maps_url"] = page.url

        # ── Step 3: click the Reviews tab ────────────────────────────────
        review_tab = page.get_by_role("tab", name=re.compile(r"review", re.I))
        if await review_tab.count() == 0:
            # try aria-label button approach
            review_tab = page.locator('button[aria-label*="review" i]')
        if await review_tab.count() > 0:
            await review_tab.first.click()
            await page.wait_for_timeout(1500)
        else:
            log.warning(f"[{name}] Reviews tab not found")
            return result

        # ── Step 4: sort by Newest ────────────────────────────────────────
        sort_btn = page.locator('button[aria-label*="Sort reviews" i], button[data-value*="Sort" i]')
        if await sort_btn.count() == 0:
            sort_btn = page.get_by_text("Most relevant")
        if await sort_btn.count() > 0:
            await sort_btn.first.click()
            await page.wait_for_timeout(1000)
            newest_opt = page.get_by_text("Newest", exact=True)
            if await newest_opt.count() > 0:
                await newest_opt.first.click()
                await page.wait_for_timeout(1500)

        # ── Step 5: scroll to the very bottom to load oldest reviews ─────
        review_panel = page.locator('div[role="main"]').first
        last_count   = 0
        same_count_streak = 0

        for _ in range(MAX_SCROLL_ATTEMPTS):
            await review_panel.evaluate("el => el.scrollTo(0, el.scrollHeight)")
            await page.wait_for_timeout(SCROLL_PAUSE_MS)

            current_reviews = await page.locator('div[data-review-id], [jslog*="review"]').count()
            if current_reviews == last_count:
                same_count_streak += 1
                if same_count_streak >= 3:
                    break  # no new reviews loading — we're at the bottom
            else:
                same_count_streak = 0
                last_count = current_reviews

        # ── Step 6: grab the last (oldest) review date ───────────────────
        # Google renders dates in <span class="rsqaWe"> or aria-label on time-like spans
        date_spans = page.locator('span.rsqaWe, [class*="dehysf"], span[jsan*="3.date"]')
        count = await date_spans.count()
        if count > 0:
            oldest_raw = await date_spans.nth(count - 1).inner_text()
            result["oldest_date"] = parse_relative_date(oldest_raw)
            log.info(f"[{name}] oldest review: '{oldest_raw}' → {result['oldest_date']}")
        else:
            # fallback: grab all text matching date patterns
            all_text = await page.content()
            matches = re.findall(r'\d+\s+(?:year|month|week|day)s?\s+ago', all_text, re.I)
            if matches:
                # pick the one with the largest number (= oldest)
                def date_weight(d):
                    m2 = re.search(r'(\d+)\s+(year|month|week|day)', d, re.I)
                    if not m2:
                        return 0
                    v, u = int(m2.group(1)), m2.group(2)
                    return v * (365 if "year" in u else 30 if "month" in u else 7 if "week" in u else 1)
                oldest_raw = max(matches, key=date_weight)
                result["oldest_date"] = parse_relative_date(oldest_raw)
                log.info(f"[{name}] oldest review (fallback): '{oldest_raw}' → {result['oldest_date']}")

    except PlaywrightTimeout:
        log.warning(f"[{name}] Timeout on {search_query}")
    except Exception as e:
        log.error(f"[{name}] Error: {e}")

    return result


# ─────────────────────────────────────────────
# WORKER
# ─────────────────────────────────────────────
async def worker(worker_id: int, task_queue: asyncio.Queue, write_queue: asyncio.Queue, playwright):
    browser = await playwright.chromium.launch(
        headless=True,
        args=[
            "--no-sandbox",
            "--disable-blink-features=AutomationControlled",
            "--disable-dev-shm-usage",
        ]
    )
    context = await browser.new_context(
        user_agent=(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/121.0.0.0 Safari/537.36"
        ),
        locale="en-US",
        viewport={"width": 1280, "height": 900},
    )
    page = await context.new_page()

    # Dismiss cookies/consent once at startup
    await page.goto("https://www.google.com/maps", wait_until="domcontentloaded", timeout=20000)
    await page.wait_for_timeout(1000)
    accept_btn = page.get_by_text("Accept all")
    if await accept_btn.count() > 0:
        await accept_btn.first.click()
        await page.wait_for_timeout(500)

    log.info(f"Worker {worker_id} ready")

    while True:
        try:
            item = task_queue.get_nowait()
        except asyncio.QueueEmpty:
            break

        row_num, row_data = item
        log.info(f"Worker {worker_id} → row {row_num}: {row_data.get('name')} | {row_data.get('address')}")

        outcome = await scrape_row(page, row_data)
        await write_queue.put((row_num, outcome["maps_url"], outcome["oldest_date"]))
        task_queue.task_done()

    await browser.close()
    log.info(f"Worker {worker_id} done")


# ─────────────────────────────────────────────
# WRITER  (periodically flushes to Excel)
# ─────────────────────────────────────────────
async def writer(write_queue: asyncio.Queue, wb: openpyxl.Workbook, ws, stop_event: asyncio.Event):
    pending = {}
    last_flush = asyncio.get_event_loop().time()

    async def flush():
        if not pending:
            return
        for row_num, (maps_url, oldest_date) in pending.items():
            ws.cell(row=row_num, column=MAPS_URL_COL).value = maps_url
            ws.cell(row=row_num, column=DATE_COL).value     = oldest_date
        wb.save(EXCEL_FILE)
        log.info(f"[writer] Flushed {len(pending)} rows → saved {EXCEL_FILE}")
        pending.clear()

    while not (stop_event.is_set() and write_queue.empty()):
        try:
            row_num, maps_url, oldest_date = await asyncio.wait_for(
                write_queue.get(), timeout=1.0
            )
            pending[row_num] = (maps_url, oldest_date)
            write_queue.task_done()
        except asyncio.TimeoutError:
            pass

        now = asyncio.get_event_loop().time()
        if pending and (now - last_flush >= WRITER_FLUSH_INTERVAL):
            await flush()
            last_flush = now

    await flush()  # final flush
    log.info("[writer] Final flush done")


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
async def main():
    # ── Load workbook ─────────────────────────────────────────────────────
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.worksheets[SHEET_INDEX] if isinstance(SHEET_INDEX, int) else wb[SHEET_INDEX]

    # ── Build task queue (round-robin naturally handled by asyncio.Queue) ─
    task_queue  = asyncio.Queue()
    write_queue = asyncio.Queue()

    rows_added = 0
    for row_num in range(HEADER_ROWS + 1, ws.max_row + 1):
        name    = ws.cell(row=row_num, column=BUSINESS_NAME_COL).value
        address = ws.cell(row=row_num, column=ADDRESS_COL).value
        city    = ws.cell(row=row_num, column=CITY_COL).value
        state   = ws.cell(row=row_num, column=STATE_COL).value
        county  = ws.cell(row=row_num, column=COUNTY_COL).value
        zip_    = ws.cell(row=row_num, column=ZIP_COL).value

        # Skip already-processed rows
        if ws.cell(row=row_num, column=DATE_COL).value:
            log.info(f"Skipping row {row_num} (already has data)")
            continue

        if not address and not name:
            continue  # blank row

        row_data = {
            "name":    str(name    or "").strip(),
            "address": str(address or "").strip(),
            "city":    str(city    or "").strip(),
            "state":   str(state   or "").strip(),
            "county":  str(county  or "").strip(),
            "zip":     str(zip_    or "").strip(),
        }
        await task_queue.put((row_num, row_data))
        rows_added += 1

    log.info(f"Loaded {rows_added} rows to process with {NUM_WORKERS} workers")

    if rows_added == 0:
        log.info("Nothing to process — all rows already filled or file is empty.")
        return

    # ── Start writer + workers ─────────────────────────────────────────────
    stop_event = asyncio.Event()

    async with async_playwright() as playwright:
        writer_task = asyncio.create_task(
            writer(write_queue, wb, ws, stop_event)
        )

        worker_tasks = [
            asyncio.create_task(worker(i + 1, task_queue, write_queue, playwright))
            for i in range(min(NUM_WORKERS, rows_added))
        ]

        await task_queue.join()         # wait for all rows to be scraped
        stop_event.set()                # signal writer to stop after draining
        await asyncio.gather(*worker_tasks)
        await writer_task               # wait for final flush

    log.info("All done! ✅")


if __name__ == "__main__":
    asyncio.run(main())