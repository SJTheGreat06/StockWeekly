#!/usr/bin/env python3
"""
StockWeekly NSE - Fetch Data Script
Fetches NIFTY 50 top gainers and losers from NSE via nsetools.
Runs daily at 3:50 PM IST (Mon-Fri)

Business Tiers:
- FREE: NIFTY 50 Top 20 (gainers + losers)
- PAID: NIFTY 100, NIFTY 200, Sector-wise
"""

import os
import sys
import time
import logging
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from dotenv import load_dotenv
from nsetools import Nse

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

REPORTS_DIR = Path(__file__).parent.parent / 'reports'
REPORTS_DIR.mkdir(exist_ok=True)

DB_PATH = Path(__file__).parent.parent / 'stockweekly.db'

# How many stocks to save to DB (not just display in Excel)
DB_STOCKS_PER_TYPE = 20  # Save top 20 gainers + top 20 losers = 40/day per index
EXCEL_STOCKS_PER_TYPE = 5  # Excel shows top 5 for free tier

# NSE fetch retry: 3 attempts at 5s / 15s / 30s.
# NSE actively rate-limits scrapers and nsetools is lightly maintained;
# without retry, a single flaky response loses a whole day for an index
# (this has caused missing NIFTY 50 / NIFTY BANK days in production).
NSE_RETRY_DELAYS = [5, 15, 30]

# nsetools get_top_gainers() ONLY works for these indices - API limitation
# We tested all 139 indices, only these return data
WORKING_INDICES = [
    ('NIFTY 50', 'free'),
    ('NIFTY BANK', 'paid'),
    ('NIFTY NEXT 50', 'paid'),
    ('SecGtr20', 'paid'),      # Sector Greater Than 20
    ('SecLwr20', 'paid'),      # Sector Lower Than 20  
    ('FNO', 'paid'),           # Futures & Options
    ('ALL', 'paid'),           # All stocks
]


def init_database():
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    
    # Create table if not exists (don't drop - preserve data!)
    try:
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS daily_data (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fetched_date TEXT NOT NULL,
                fetched_time TEXT NOT NULL,
                index_name TEXT NOT NULL,
                stock_type TEXT NOT NULL,
                rank INTEGER NOT NULL,
                symbol TEXT NOT NULL,
                series TEXT,
                open_price REAL,
                high_price REAL,
                low_price REAL,
                close_price REAL,
                prev_close REAL,
                ltp REAL,
                change_rs REAL,
                change_pct REAL,
                volume INTEGER,
                value_cr REAL,
                week_52_high REAL,
                week_52_low REAL,
                ca_ex_date TEXT,
                ca_ex_prev DATE,
                ca_purpose TEXT,
                delivery_percent REAL,
                trade_count INTEGER,
                market_cap TEXT,
                close_source TEXT
            )
        ''')
    except sqlite3.OperationalError as e:
        logger.error(f"Error creating table: {e}")
    
    # Migration: add close_source column to pre-existing databases (idempotent).
    # The column was added in the hardening pass; older DBs lack it.
    try:
        cursor.execute('ALTER TABLE daily_data ADD COLUMN close_source TEXT')
        logger.info("Added close_source column to daily_data")
    except sqlite3.OperationalError:
        pass  # Column already exists
    
    # Create indexes if not exists (don't fail if already there)
    try:
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_fetched_date ON daily_data(fetched_date)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_symbol ON daily_data(symbol)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_index_name ON daily_data(index_name)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_stock_type ON daily_data(stock_type)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_symbol_date ON daily_data(symbol, fetched_date)')
        # Unique index enables upsert (ON CONFLICT) and prevents duplicate rows
        # on re-runs (e.g. FORCE_DATE or manual retries). Safe to add: verified
        # no duplicate (fetched_date, index_name, stock_type, rank, symbol) tuples
        # exist in the production DB as of 2026-06-20.
        cursor.execute('''
            CREATE UNIQUE INDEX IF NOT EXISTS idx_unique_daily
            ON daily_data(fetched_date, index_name, stock_type, rank, symbol)
        ''')
    except sqlite3.OperationalError as e:
        logger.error(f"Error creating indexes: {e}")
    
    conn.commit()
    conn.close()
    logger.info(f"Database initialized: {DB_PATH}")


def save_to_database(gainers: list[dict], losers: list[dict], date: str, index_name: str = 'NIFTY 50'):
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    
    fetched_time = datetime.now().strftime('%H:%M:%S')
    
    def save_stocks(stocks: list[dict], stock_type: str):
        for rank, stock in enumerate(stocks, 1):
            ltp = float(stock.get('ltp', 0) or 0)
            prev_close = float(stock.get('prev_price', 0) or 0)
            change_rs = round(ltp - prev_close, 2) if prev_close else 0
            
            try:
                # Upsert: on conflict over (fetched_date, index_name, stock_type, rank, symbol)
                # update the row instead of silently skipping. This makes re-runs
                # (FORCE_DATE, manual retries) safe and idempotent — no duplicate rows.
                cursor.execute('''
                    INSERT INTO daily_data 
                    (fetched_date, fetched_time, index_name, stock_type, rank, symbol,
                     series, open_price, high_price, low_price, close_price, prev_close,
                     ltp, change_rs, change_pct, volume, value_cr,
                     week_52_high, week_52_low, ca_ex_date, ca_ex_prev, ca_purpose,
                     delivery_percent, trade_count, market_cap, close_source)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(fetched_date, index_name, stock_type, rank, symbol) DO UPDATE SET
                     fetched_time = excluded.fetched_time,
                     series = excluded.series,
                     open_price = excluded.open_price,
                     high_price = excluded.high_price,
                     low_price = excluded.low_price,
                     close_price = excluded.close_price,
                     prev_close = excluded.prev_close,
                     ltp = excluded.ltp,
                     change_rs = excluded.change_rs,
                     change_pct = excluded.change_pct,
                     volume = excluded.volume,
                     value_cr = excluded.value_cr,
                     week_52_high = excluded.week_52_high,
                     week_52_low = excluded.week_52_low,
                     ca_ex_date = excluded.ca_ex_date,
                     ca_ex_prev = excluded.ca_ex_prev,
                     ca_purpose = excluded.ca_purpose,
                     delivery_percent = excluded.delivery_percent,
                     trade_count = excluded.trade_count,
                     market_cap = excluded.market_cap,
                     close_source = excluded.close_source
                ''', (
                    date, fetched_time, index_name, stock_type, rank,
                    stock.get('symbol', ''),
                    stock.get('series', ''),
                    float(stock.get('open_price', 0) or 0),
                    float(stock.get('high_price', 0) or 0),
                    float(stock.get('low_price', 0) or 0),
                    ltp,  # Using LTP as close for now (tagged via close_source below)
                    prev_close,
                    ltp,
                    change_rs,
                    float(stock.get('perChange', 0) or 0),
                    int(stock.get('trade_quantity', 0) or 0),
                    float(stock.get('turnover', 0) or 0),
                    float(stock.get('highPrice', 0) or 0),  # 52-week high if available
                    float(stock.get('lowPrice', 0) or 0),    # 52-week low if available
                    stock.get('ca_ex_dt', ''),
                    stock.get('ca_prev_dt', ''),
                    stock.get('ca_purpose', ''),
                    float(stock.get('delivery', 0) or 0),
                    int(stock.get('no_of_trades', 0) or 0),
                    stock.get('market_cap', ''),
                    'LTP_15:50',  # close_price is the 3:50 PM LTP, not the official close
                ))
            except Exception as e:
                logger.warning(f"Error saving {stock_type} {stock.get('symbol')}: {e}")
    
    save_stocks(gainers, 'GAINER')
    save_stocks(losers, 'LOSER')
    
    conn.commit()
    conn.close()
    logger.info(f"DB saved: {date} [{index_name}] - {len(gainers)} gainers, {len(losers)} losers")


def get_week_range(date: datetime) -> tuple[datetime, datetime]:
    monday = date - timedelta(days=date.weekday())
    friday = monday + timedelta(days=4)
    return monday, friday


def get_excel_path(week_start: datetime) -> Path:
    week_end = week_start + timedelta(days=4)
    filename = f"stockweekly_{week_start.strftime('%Y-%m-%d')}_to_{week_end.strftime('%Y-%m-%d')}.xlsx"
    return REPORTS_DIR / filename


def fetch_with_retry(nse: Nse, method_name: str, index_name: str) -> list[dict]:
    """Call nse.get_top_gainers / get_top_losers with retry/backoff.
    Returns an empty list if all attempts fail (caller treats as 'no data')."""
    method = getattr(nse, method_name)
    last_err: Exception | None = None
    for attempt, delay in enumerate([0] + NSE_RETRY_DELAYS, 1):
        if delay:
            logger.info(f"[{index_name}] {method_name}: retry {attempt} after {delay}s...")
            time.sleep(delay)
        try:
            result = method(index=index_name)
            if result:
                return result
            # Empty result is not necessarily an error, but try once more before giving up
            logger.info(f"[{index_name}] {method_name}: empty result on attempt {attempt}")
        except Exception as e:
            last_err = e
            logger.warning(f"[{index_name}] {method_name}: attempt {attempt} failed: {type(e).__name__}: {e}")
    if last_err:
        logger.error(f"[{index_name}] {method_name}: all attempts failed (last error: {last_err})")
    return []


def fetch_index_data(index_name: str = 'NIFTY') -> tuple[list[dict], list[dict]]:
    logger.info(f"Fetching {index_name} data from NSE...")
    
    gainers: list[dict] = []
    losers: list[dict] = []
    
    try:
        nse = Nse()
        
        logger.info(f"Fetching {index_name} top gainers...")
        gainers = fetch_with_retry(nse, 'get_top_gainers', index_name)
        logger.info(f"Fetched {len(gainers)} gainers")
        
        logger.info(f"Fetching {index_name} top losers...")
        losers = fetch_with_retry(nse, 'get_top_losers', index_name)
        logger.info(f"Fetched {len(losers)} losers")
        
        # Show top 5 for logging
        top5_gainers = gainers[:5] if gainers else []
        top5_losers = losers[:5] if losers else []
        
        logger.info(f"Top Gainers: " + ", ".join([f"{g.get('symbol','')}({g.get('perChange',0):.2f}%)" for g in top5_gainers]))
        logger.info(f"Top Losers: " + ", ".join([f"{l.get('symbol','')}({l.get('perChange',0):.2f}%)" for l in top5_losers]))
        
    except Exception as e:
        logger.error(f"Error fetching {index_name} data: {e}")
    
    return gainers, losers


def clean_stock_data(stock: dict, date: str) -> dict:
    ltp = float(stock.get('ltp', 0) or 0)
    prev_price = float(stock.get('prev_price', 0) or 0)
    change_rs = round(ltp - prev_price, 2) if prev_price else 0
    
    return {
        'Date': date,
        'Symbol': stock.get('symbol', ''),
        'Series': stock.get('series', ''),
        'Open': float(stock.get('open_price', 0) or 0),
        'High': float(stock.get('high_price', 0) or 0),
        'Low': float(stock.get('low_price', 0) or 0),
        'LTP': ltp,
        'Prev Price': prev_price,
        'Change (₹)': change_rs,
        'Change (%)': float(stock.get('perChange', 0) or 0),
        'Turnover (₹ L)': float(stock.get('turnover', 0) or 0),
        'Volume': int(stock.get('trade_quantity', 0) or 0),
        'Delivery %': float(stock.get('delivery', 0) or 0),
        'Market Type': stock.get('market_type', ''),
        'CA Ex Date': stock.get('ca_ex_dt', ''),
        'CA Purpose': stock.get('ca_purpose', ''),
    }


def style_worksheet(ws):
    header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF', size=11, name='Calibri')
    section_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    gainer_fill = PatternFill(start_color='E8F5E9', end_color='E8F5E9', fill_type='solid')
    loser_fill = PatternFill(start_color='FFEBEE', end_color='FFEBEE', fill_type='solid')
    no_change_fill = PatternFill(start_color='FFF9C4', end_color='FFF9C4', fill_type='solid')

    border = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0')
    )

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        first = str(row[0].value or '')

        if first.startswith('▲') or first.startswith('▼'):
            is_gainer = first.startswith('▲')
            for cell in row:
                cell.fill = section_fill
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = Font(bold=True, size=11, color='1B7A1B' if is_gainer else 'CC3333', name='Calibri')
            continue

        change_pct = row[9].value if len(row) > 9 and isinstance(row[9].value, (int, float)) else None

        if change_pct is not None:
            if change_pct > 0:
                fill = gainer_fill
                c = '1B7A1B'
            elif change_pct < 0:
                fill = loser_fill
                c = 'CC3333'
            else:
                fill = no_change_fill
                c = '666666'
        else:
            fill = PatternFill()
            c = '000000'

        for i, cell in enumerate(row):
            cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.font = Font(name='Calibri', size=10)

            if cell.value is None:
                continue

            if i in (3, 4, 5, 6, 7):
                cell.number_format = '#,##0.00'
            elif i == 8:
                cell.number_format = '+#,##0.00;-#,##0.00'
                cell.font = Font(name='Calibri', size=10, color=c, bold=True)
            elif i == 9:
                cell.number_format = '0.00"%"'
                cell.font = Font(name='Calibri', size=10, color=c, bold=True)
            elif i == 10:
                cell.number_format = '#,##0.00'
            elif i == 11:
                cell.number_format = '#,##0'
            elif i == 12:
                cell.number_format = '0.00"%"'

    col_widths = {'A': 14, 'B': 10, 'C': 7, 'D': 11, 'E': 11, 'F': 11, 'G': 11, 'H': 12, 'I': 13, 'J': 11, 'K': 14, 'L': 13, 'M': 11, 'N': 10, 'O': 13, 'P': 28}
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w


def update_weekly_excel(gainers: list[dict], losers: list[dict], date: str) -> Path:
    fetch_date = datetime.strptime(date, '%Y-%m-%d')
    week_start, week_end = get_week_range(fetch_date)
    excel_path = get_excel_path(week_start)

    logger.info(f"Updating Excel file: {excel_path}")

    if excel_path.exists():
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
            if row[0] == date:
                logger.info(f"Date {date} already exists in Excel, skipping duplicate...")
                return excel_path
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "NIFTY 50 Gainers & Losers"

        headers = [
            'Date', 'Symbol', 'Series', 'Open', 'High', 'Low',
            'LTP', 'Prev Price', 'Change (₹)', 'Change (%)',
            'Turnover (₹ L)', 'Volume', 'Delivery %', 'Market Type', 'CA Ex Date', 'CA Purpose'
        ]
        ws.append(headers)

    excel_gainers = gainers[:EXCEL_STOCKS_PER_TYPE]
    excel_losers = losers[:EXCEL_STOCKS_PER_TYPE]

    display_date = fetch_date.strftime('%a, %d %b %Y')

    gainer_header_row = ws.max_row + 1
    ws.cell(row=gainer_header_row, column=1, value=f"▲ TOP {EXCEL_STOCKS_PER_TYPE} GAINERS — {display_date}")
    ws.merge_cells(start_row=gainer_header_row, start_column=1, end_row=gainer_header_row, end_column=16)

    for stock in excel_gainers:
        ws.append(list(clean_stock_data(stock, date).values()))

    loser_header_row = ws.max_row + 1
    ws.cell(row=loser_header_row, column=1, value=f"▼ TOP {EXCEL_STOCKS_PER_TYPE} LOSERS — {display_date}")
    ws.merge_cells(start_row=loser_header_row, start_column=1, end_row=loser_header_row, end_column=16)

    for stock in excel_losers:
        ws.append(list(clean_stock_data(stock, date).values()))

    style_worksheet(ws)
    ws.freeze_panes = 'A2'

    wb.save(excel_path)
    logger.info(f"Excel file saved: {excel_path}")

    return excel_path


def main():
    logger.info("=" * 50)
    logger.info("StockWeekly - Fetch Data Script started")
    logger.info("=" * 50)

    env_path = Path(__file__).parent.parent / 'bse.env'
    if env_path.exists():
        load_dotenv(env_path)
        logger.info("Loaded configuration from bse.env")
    else:
        logger.error("bse.env file not found!")
        sys.exit(1)

    init_database()

    ist = ZoneInfo('Asia/Kolkata')
    force_date = os.getenv('FORCE_DATE')

    if force_date:
        date_str = force_date
        logger.info(f"FORCE_DATE set: {date_str}")
    else:
        today_ist = datetime.now(ist)
        weekday = today_ist.weekday()

        if weekday >= 5:
            logger.info("It's weekend (IST), skipping fetch operation...")
            sys.exit(0)

        date_str = today_ist.strftime('%Y-%m-%d')

    try:
        excel_path = None
        
        logger.info(f"Fetching {len(WORKING_INDICES)} working indices from NSE...")
        
        success_count = 0
        for index_name, tier in WORKING_INDICES:
            logger.info(f"")
            logger.info(f"=== Processing {index_name} ({tier}) ===")
            
            gainers, losers = fetch_index_data(index_name)
            
            if gainers or losers:
                # Save to database
                db_gainers = gainers[:DB_STOCKS_PER_TYPE]
                db_losers = losers[:DB_STOCKS_PER_TYPE]
                save_to_database(db_gainers, db_losers, date_str, index_name)
                success_count += 1
                
                # Update Excel only for FREE tier (NIFTY 50)
                if tier == 'free' and not excel_path:
                    excel_path = update_weekly_excel(gainers, losers, date_str)
            else:
                logger.warning(f"No data for {index_name}")

        if success_count == 0:
            logger.error("No data fetched for any index")
            sys.exit(1)

        logger.info(f"")
        logger.info(f"=== SUMMARY ===")
        logger.info(f"Successfully saved {success_count} indices to database")
        if excel_path:
            logger.info(f"Excel report: {excel_path}")

        logger.info("=" * 50)
        logger.info("StockWeekly - Fetch completed successfully")
        logger.info("=" * 50)

    except Exception as e:
        logger.error(f"Script failed: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()