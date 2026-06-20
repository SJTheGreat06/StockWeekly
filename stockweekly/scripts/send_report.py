#!/usr/bin/env python3
"""
StockWeekly NSE - Send Report Script
Sends the weekly Excel report to Telegram.
Runs every Friday at 4:00 PM IST.
Supports proxy for regions where Telegram is blocked.

Hardening:
- Retry with backoff (3 attempts: 0s / 60s / 180s) per recipient.
- Single asyncio.run + asyncio.gather for all recipients.
- On total failure: writes reports/last_send_failed.sentinel + loud ERROR log.
- Saturday retry cron: `python scripts/send_report.py --retry-failed`
  re-sends the file named in the sentinel, then deletes it on success.
"""

import argparse
import asyncio
import logging
import os
import sys
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import httpx
import openpyxl
from dotenv import load_dotenv
from telegram import Bot
from telegram.error import TelegramError
from telegram.request import HTTPXRequest

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

REPORTS_DIR = Path(__file__).parent.parent / 'reports'
SENTINEL_PATH = REPORTS_DIR / 'last_send_failed.sentinel'

RETRY_DELAYS = [0, 60, 180]


def get_week_range(date: datetime) -> tuple[datetime, datetime]:
    monday = date - timedelta(days=date.weekday())
    friday = monday + timedelta(days=4)
    return monday, friday


def get_excel_path(week_start: datetime) -> Path:
    week_end = week_start + timedelta(days=4)
    filename = f"stockweekly_{week_start.strftime('%Y-%m-%d')}_to_{week_end.strftime('%Y-%m-%d')}.xlsx"
    return REPORTS_DIR / filename


def verify_report_exists() -> tuple[Path, bool]:
    today_ist = datetime.now(ZoneInfo('Asia/Kolkata'))
    week_start, week_end = get_week_range(today_ist)
    excel_path = get_excel_path(week_start)

    logger.info(f"Looking for report: {excel_path}")

    if not excel_path.exists():
        reports = list(REPORTS_DIR.glob("stockweekly_*.xlsx"))
        if reports:
            reports.sort(key=lambda x: x.stat().st_mtime, reverse=True)
            excel_path = reports[0]
            logger.info(f"Current week report not found, using: {excel_path.name}")
        else:
            logger.error("No reports found in reports folder")
            return Path(""), False

    try:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        row_count = ws.max_row - 1
        logger.info(f"Report contains {row_count} data rows")
        return excel_path, True
    except Exception as e:
        logger.error(f"Error reading Excel file: {e}")
        return excel_path, False


def create_bot(bot_token: str, proxy_url: str | None = None) -> Bot:
    if proxy_url:
        masked = proxy_url.split('@')[-1] if '@' in proxy_url else proxy_url
        logger.info(f"Using proxy: {masked}")
        request = HTTPXRequest(proxy=proxy_url, connect_timeout=30, read_timeout=60)
        return Bot(token=bot_token, request=request)
    return Bot(token=bot_token)


async def send_one(bot: Bot, chat_id: str, file_path: Path, caption: str) -> bool:
    """Send to one recipient with retry/backoff. Returns True on success."""
    for attempt, delay in enumerate(RETRY_DELAYS, 1):
        if delay:
            logger.info(f"[{chat_id}] attempt {attempt}/{len(RETRY_DELAYS)}: waiting {delay}s before retry...")
            await asyncio.sleep(delay)
        try:
            with open(file_path, 'rb') as f:
                await bot.send_document(
                    chat_id=chat_id,
                    document=f,
                    filename=file_path.name,
                    caption=caption,
                )
            logger.info(f"[{chat_id}] sent successfully on attempt {attempt}")
            return True
        except (TelegramError, asyncio.TimeoutError, httpx.HTTPError) as e:
            logger.error(f"[{chat_id}] attempt {attempt}/{len(RETRY_DELAYS)} failed: {type(e).__name__}: {e}")
    return False


async def send_all(bot_token: str, chat_ids: list[str], file_path: Path, proxy_url: str | None) -> list[bool]:
    bot = create_bot(bot_token, proxy_url)
    week_start, week_end = get_week_range(datetime.now())
    caption = (
        "StockWeekly - Weekly Report\n"
        f"Week: {week_start.strftime('%d %b')} - {week_end.strftime('%d %b %Y')}\n"
        "NIFTY 50 Top 5 Gainers & Losers"
    )
    results = await asyncio.gather(
        *[send_one(bot, cid, file_path, caption) for cid in chat_ids],
        return_exceptions=False,
    )
    return list(results)


def write_failure_sentinel(file_path: Path) -> None:
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    SENTINEL_PATH.write_text(
        f"{file_path.name}\n{datetime.now(ZoneInfo('Asia/Kolkata')).isoformat()}\n",
        encoding='utf-8',
    )
    logger.error(f"!!! DELIVERY FAILED for all recipients. Sentinel written: {SENTINEL_PATH}")
    logger.error(f"!!! Saturday retry cron will resend via: python scripts/send_report.py --retry-failed")


def clear_failure_sentinel() -> None:
    if SENTINEL_PATH.exists():
        SENTINEL_PATH.unlink()
        logger.info(f"Cleared failure sentinel: {SENTINEL_PATH}")


def resolve_target_file(specific_file: str | None, retry_failed: bool) -> Path | None:
    if retry_failed:
        if not SENTINEL_PATH.exists():
            logger.info("No failure sentinel found. Nothing to retry.")
            return None
        name = SENTINEL_PATH.read_text(encoding='utf-8').splitlines()[0].strip()
        target = REPORTS_DIR / name
        if not target.exists():
            logger.error(f"Sentinel points to missing file: {target}")
            return None
        logger.info(f"--retry-failed: resending {target}")
        return target

    if specific_file:
        target = REPORTS_DIR / specific_file
        if not target.exists():
            logger.error(f"Specified file not found: {target}")
            return None
        logger.info(f"Using file: {target}")
        return target

    target, exists = verify_report_exists()
    return target if exists else None


def main() -> None:
    parser = argparse.ArgumentParser(description="StockWeekly Telegram sender")
    parser.add_argument('specific_file', nargs='?', default=None,
                        help='Excel filename in reports/ to send (overrides week lookup)')
    parser.add_argument('--retry-failed', action='store_true',
                        help='Resend the file named in reports/last_send_failed.sentinel, then clear it')
    args = parser.parse_args()

    logger.info("=" * 50)
    logger.info("StockWeekly - Send Report Script started")
    logger.info("=" * 50)

    env_path = Path(__file__).parent.parent / 'bse.env'
    if env_path.exists():
        load_dotenv(env_path)
        logger.info("Loaded configuration from bse.env")
    else:
        logger.error("bse.env file not found!")
        sys.exit(1)

    bot_token = os.getenv('TELEGRAM_BOT_TOKEN')
    chat_ids_str = os.getenv('TELEGRAM_CHAT_IDS')
    proxy_url = os.getenv('TELEGRAM_PROXY') or os.getenv('HTTPS_PROXY')

    if not bot_token or not chat_ids_str:
        logger.error("TELEGRAM_BOT_TOKEN or TELEGRAM_CHAT_IDS not set in bse.env")
        sys.exit(1)

    chat_ids = [cid.strip() for cid in chat_ids_str.split(',') if cid.strip()]
    logger.info(f"Sending report to {len(chat_ids)} recipient(s): {chat_ids}")
    if proxy_url:
        masked = proxy_url.split('@')[-1] if '@' in proxy_url else proxy_url
        logger.info(f"Proxy configured: {masked}")

    ist = ZoneInfo('Asia/Kolkata')
    today_ist = datetime.now(ist)
    weekday = today_ist.weekday()
    force_send = os.getenv('FORCE_SEND', 'false').lower() == 'true'

    if args.retry_failed:
        logger.info("--retry-failed mode: bypassing Friday check")
    elif weekday != 4 and not force_send:
        logger.info(f"Not Friday (IST weekday: {weekday}), skipping send...")
        sys.exit(0)
    elif force_send:
        logger.info(f"FORCE_SEND enabled - bypassing Friday check (current IST weekday: {weekday})")

    try:
        file_path = resolve_target_file(args.specific_file, args.retry_failed)
        if file_path is None:
            sys.exit(1)

        results = asyncio.run(send_all(bot_token, chat_ids, file_path, proxy_url))
        success_count = sum(1 for r in results if r)

        if success_count == 0:
            logger.error("Failed to send report to any recipient")
            write_failure_sentinel(file_path)
            sys.exit(1)

        if success_count < len(chat_ids):
            logger.warning(f"Partial failure: {success_count}/{len(chat_ids)} recipients succeeded")
            write_failure_sentinel(file_path)
        else:
            logger.info(f"StockWeekly - Report sent successfully to {success_count}/{len(chat_ids)} recipient(s)!")
            if args.retry_failed:
                clear_failure_sentinel()

        logger.info("=" * 50)

    except Exception as e:
        logger.error(f"Script failed: {e}", exc_info=True)
        sys.exit(1)


if __name__ == '__main__':
    main()
