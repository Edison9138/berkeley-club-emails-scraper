#!/usr/bin/env python3
"""
UC Berkeley CalLink Club Email Scraper
=======================================
Scrapes the email of every student organization listed at
  https://callink.berkeley.edu/Organizations

API used (no auth required, public JSON):
  List  – GET /api/discovery/search/organizations?top=100&skip=N
  Detail– GET /api/discovery/organization/{id}

Output: berkeley_clubs_emails.xlsx  (Name | Email | Scrape Date)
"""

import asyncio
import logging
import sys
import time
from datetime import date

import aiohttp
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from tqdm.asyncio import tqdm

# ── Configuration ──────────────────────────────────────────────────────────────

BASE_URL        = "https://callink.berkeley.edu"
SEARCH_URL      = f"{BASE_URL}/api/discovery/search/organizations"
ORG_DETAIL_URL  = f"{BASE_URL}/api/discovery/organization"

PAGE_SIZE        = 100   # organisations per search page (API maximum)
MAX_CONCURRENT   = 10    # simultaneous detail-page requests
RETRY_ATTEMPTS   = 3
RETRY_BASE_DELAY = 1.5   # seconds (doubles on each retry)
REQUEST_TIMEOUT  = aiohttp.ClientTimeout(total=30)
OUTPUT_FILE      = "berkeley_clubs_emails.xlsx"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; UCB-club-scraper/1.0)",
    "Accept":     "application/json, text/plain, */*",
}

# ── Logging ────────────────────────────────────────────────────────────────────

log = logging.getLogger(__name__)


def _configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s  %(levelname)-8s  %(message)s",
        datefmt="%H:%M:%S",
        handlers=[
            logging.FileHandler("scraper.log", encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )

# ── HTTP helper ────────────────────────────────────────────────────────────────

async def get_json(
    session: aiohttp.ClientSession,
    url: str,
    params: dict | None = None,
) -> dict | None:
    """GET JSON with exponential-backoff retry on transient failures."""
    for attempt in range(RETRY_ATTEMPTS):
        try:
            async with session.get(
                url,
                params=params,
                timeout=REQUEST_TIMEOUT,
            ) as resp:
                if resp.status == 200:
                    return await resp.json(content_type=None)
                if resp.status == 429:
                    wait = RETRY_BASE_DELAY * 2 ** attempt
                    log.warning("Rate-limited – waiting %.1f s …", wait)
                    await asyncio.sleep(wait)
                    continue
                if 400 <= resp.status < 500:
                    # Permanent client error (404, 403, …) – no point retrying.
                    log.debug("HTTP %d for %s", resp.status, url)
                    return None
                # 5xx – transient server error; fall through to retry sleep.
                log.debug("HTTP %d for %s (attempt %d)", resp.status, url, attempt + 1)
        except asyncio.TimeoutError:
            log.debug("Timeout on %s (attempt %d)", url, attempt + 1)
        except aiohttp.ClientError as exc:
            log.debug("Network error on %s: %s (attempt %d)", url, exc, attempt + 1)

        if attempt < RETRY_ATTEMPTS - 1:
            await asyncio.sleep(RETRY_BASE_DELAY * 2 ** attempt)

    log.warning("Giving up on %s after %d attempts", url, RETRY_ATTEMPTS)
    return None

# ── Organisation list ──────────────────────────────────────────────────────────

async def fetch_org_list(session: aiohttp.ClientSession) -> list[dict]:
    """
    Paginate through the discovery search API and return every organisation
    as a dict with at least {Id, Name, WebsiteKey}.
    """
    orgs: list[dict] = []
    skip = 0

    # First page also tells us the total count.
    data = await get_json(session, SEARCH_URL, {"top": PAGE_SIZE, "skip": skip})
    if not data:
        log.error("Failed to fetch the first page of organisations – aborting.")
        return orgs

    total: int = data.get("@odata.count", 0)
    orgs.extend(data.get("value", []))
    skip += PAGE_SIZE
    log.info("Total organisations reported by API: %d", total)

    while skip < total:
        data = await get_json(session, SEARCH_URL, {"top": PAGE_SIZE, "skip": skip})
        if not data:
            log.error("Pagination failed at skip=%d – stopping early.", skip)
            break
        page = data.get("value", [])
        if not page:
            break
        orgs.extend(page)
        skip += PAGE_SIZE
        await asyncio.sleep(0.05)   # be polite between pages

    log.info("Collected %d organisation entries from %d pages.", len(orgs), (skip // PAGE_SIZE))
    return orgs

# ── Email extraction ───────────────────────────────────────────────────────────

def _extract_email(detail: dict) -> str:
    """
    Extract the organisation's email from the detail API response.

    Verified field: detail["email"]  (top-level, public org email)
    Fallback:       detail["primaryContact"]["primaryEmailAddress"]
                    (present in payload but hidden by privacy settings for
                    most orgs — kept as a safety net in case that changes)
    """
    val = detail.get("email")
    if val and val.strip():
        return val.strip()

    pc = detail.get("primaryContact") or {}
    val = pc.get("primaryEmailAddress")
    if val and val.strip():
        return val.strip()

    return ""


async def fetch_email(
    session: aiohttp.ClientSession,
    org_id: int | str,
    semaphore: asyncio.Semaphore,
) -> str:
    """Fetch the detail page for one org and extract its email."""
    async with semaphore:
        detail = await get_json(session, f"{ORG_DETAIL_URL}/{org_id}")
        return _extract_email(detail) if detail else ""

# ── Excel export ───────────────────────────────────────────────────────────────

def _apply_header_style(ws, num_cols: int) -> None:
    dark_blue  = PatternFill("solid", fgColor="1F4E79")
    white_bold = Font(bold=True, color="FFFFFF", size=11)
    centered   = Alignment(horizontal="center", vertical="center")
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill      = dark_blue
        cell.font      = white_bold
        cell.alignment = centered


def save_xlsx(records: list[dict], path: str) -> None:
    """Write the scraped data to an Excel workbook with light formatting."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Berkeley Clubs"
    ws.row_dimensions[1].height = 20

    # Header row
    ws.append(["Name", "Email", "Scrape Date"])
    _apply_header_style(ws, num_cols=3)

    today_str    = date.today().strftime("%Y-%m-%d")
    alt_fill     = PatternFill("solid", fgColor="DCE6F1")   # pale blue zebra
    link_font    = Font(color="0563C1", underline="single")
    default_font = Font(size=10)
    center_align = Alignment(horizontal="center")

    for row_idx, rec in enumerate(records, start=2):
        ws.cell(row_idx, 1, rec["name"]).font = default_font

        date_cell           = ws.cell(row_idx, 3, today_str)
        date_cell.font      = default_font
        date_cell.alignment = center_align

        email = rec["email"]
        email_cell = ws.cell(row_idx, 2, email)
        if email:
            email_cell.hyperlink = f"mailto:{email}"
            email_cell.font      = link_font
        else:
            email_cell.font = default_font

        # Zebra striping on even rows
        if row_idx % 2 == 0:
            for col in range(1, 4):
                ws.cell(row_idx, col).fill = alt_fill

    # Column widths & freeze / auto-filter
    for col, width in zip([1, 2, 3], [52, 42, 14]):
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:C{len(records) + 1}"

    wb.save(path)
    log.info("Saved %d rows → %s", len(records), path)

# ── Main ───────────────────────────────────────────────────────────────────────

async def main() -> None:
    _configure_logging()
    t0 = time.perf_counter()

    async with aiohttp.ClientSession(headers=HEADERS) as session:

        # ── Step 1: collect all org stubs ──────────────────────────────────
        log.info("Step 1 / 2  –  Fetching organisation list …")
        orgs = await fetch_org_list(session)
        if not orgs:
            log.error("No organisations fetched – aborting.")
            return

        # ── Step 2: fetch emails concurrently ──────────────────────────────
        log.info(
            "Step 2 / 2  –  Fetching detail for %d organisations"
            " (%d concurrent requests) …",
            len(orgs), MAX_CONCURRENT,
        )
        semaphore = asyncio.Semaphore(MAX_CONCURRENT)

        # tqdm wraps gather so we get a live progress bar
        tasks  = [fetch_email(session, org["Id"], semaphore) for org in orgs]
        emails = await tqdm.gather(*tasks, desc="Fetching emails", unit="org")

    # ── Step 3: assemble & sort records ─────────────────────────────────────
    records = sorted(
        [{"name": org["Name"], "email": email} for org, email in zip(orgs, emails)],
        key=lambda r: r["name"].lower(),
    )

    with_email = sum(1 for r in records if r["email"])
    total      = len(records)
    log.info(
        "Result: %d / %d orgs have an email (%.1f %%).",
        with_email, total, 100 * with_email / total if total else 0,
    )

    # ── Step 4: write Excel ──────────────────────────────────────────────────
    save_xlsx(records, OUTPUT_FILE)
    log.info("All done in %.1f s.", time.perf_counter() - t0)


if __name__ == "__main__":
    asyncio.run(main())
