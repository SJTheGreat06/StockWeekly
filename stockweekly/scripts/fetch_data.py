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
from openpyxl.formatting.rule import DataBarRule
from openpyxl.utils import get_column_letter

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
    """Map a raw nsetools stock dict to the Excel row dict (14 columns, high-value first).
    Series and Market Type dropped (zero information). Turnover converted from Lakhs to Crores.
    """
    ltp = float(stock.get('ltp', 0) or 0)
    prev_price = float(stock.get('prev_price', 0) or 0)
    change_rs = round(ltp - prev_price, 2) if prev_price else 0
    turnover_l = float(stock.get('turnover', 0) or 0)

    return {
        'Date': date,
        'Symbol': stock.get('symbol', ''),
        'LTP': ltp,
        'Prev Price': prev_price,
        'Change (₹)': change_rs,
        'Change (%)': float(stock.get('perChange', 0) or 0),
        'Open': float(stock.get('open_price', 0) or 0),
        'High': float(stock.get('high_price', 0) or 0),
        'Low': float(stock.get('low_price', 0) or 0),
        'Turnover (₹ Cr)': round(turnover_l / 100.0, 2),
        'Volume': int(stock.get('trade_quantity', 0) or 0),
        'Delivery %': float(stock.get('delivery', 0) or 0),
        'CA Ex Date': stock.get('ca_ex_dt', ''),
        'CA Purpose': stock.get('ca_purpose', ''),
    }


# Excel column layout (14 columns, A–N). Index = 0-based position in a data row.
EXCEL_HEADERS = [
    'Date', 'Symbol', 'LTP', 'Prev Price', 'Change (₹)', 'Change (%)',
    'Open', 'High', 'Low', 'Turnover (₹ Cr)', 'Volume', 'Delivery %',
    'CA Ex Date', 'CA Purpose',
]
EXCEL_NUM_COLS = len(EXCEL_HEADERS)  # 14 (A..N)

# Column widths tuned for breathing room (content + padding so text doesn't
# touch cell borders). Text columns get extra room; numbers are tight but airy.
EXCEL_COL_WIDTHS = [14, 14, 12, 12, 13, 12, 12, 12, 12, 15, 16, 12, 15, 48]

# Row heights — generous vertical spacing so data doesn't feel cramped.
DATA_ROW_HEIGHT = 22      # data rows (default ~15pt is too tight)
SECTION_ROW_HEIGHT = 26   # ▲/▼ section headers

# Fonts — trader/analyst aesthetic:
# - Data cells use Consolas (monospace) so numbers align perfectly in columns,
#   matching the Bloomberg/terminal look. Falls back to system monospace on
#   Linux/LibreOffice if Consolas isn't installed.
# - Headers/title keep Calibri (clean sans-serif) for visual contrast.
DATA_FONT = 'Consolas'
HEADER_FONT = 'Calibri'


def style_worksheet(ws, week_start: datetime):
    """Apply all styling: title banner, header, section headers, zebra striping,
    data bars, number formats, freeze panes, zoom, print setup."""
    num_cols = EXCEL_NUM_COLS
    last_col_letter = get_column_letter(num_cols)  # 'N'
    max_row = ws.max_row

    # --- palette ---
    title_fill   = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    header_fill  = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    section_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    zebra_fill   = PatternFill(start_color='F8F9FA', end_color='F8F9FA', fill_type='solid')
    white_fill   = PatternFill(fill_type=None)

    header_font  = Font(bold=True, color='FFFFFF', size=11, name=HEADER_FONT)
    title_font   = Font(bold=True, color='FFFFFF', size=16, name=HEADER_FONT)
    border = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0'),
    )

    # --- column widths ---
    for i, w in enumerate(EXCEL_COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # --- row 1: title banner (merged A1:N1) ---
    week_end = week_start + timedelta(days=4)
    title_text = f"StockWeekly — NIFTY 50 — {week_start.strftime('%d %b')} to {week_end.strftime('%d %b %Y')}"
    ws.cell(row=1, column=1, value=title_text)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    for cell in ws[1]:
        cell.fill = title_fill
        cell.font = title_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 36

    # --- row 2: headers ---
    for col_idx, header in enumerate(EXCEL_HEADERS, 1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
    ws.row_dimensions[2].height = 28

    # --- data rows + section headers (row 3+) ---
    zebra_on = False
    prev_date = None

    for row in ws.iter_rows(min_row=3, max_row=max_row, max_col=num_cols):
        first_val = str(row[0].value or '')

        # Section header row (▲ / ▼)
        if first_val.startswith('▲') or first_val.startswith('▼'):
            is_gainer = first_val.startswith('▲')
            # Merge across all columns
            ws.merge_cells(start_row=row[0].row, start_column=1,
                           end_row=row[0].row, end_column=num_cols)
            for cell in row:
                cell.fill = section_fill
                cell.border = border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = Font(bold=True, size=11,
                                 color='1B7A1B' if is_gainer else 'CC3333',
                                 name=HEADER_FONT)
            ws.row_dimensions[row[0].row].height = SECTION_ROW_HEIGHT
            continue

        # Data row — zebra striping by day (flip when Date changes)
        current_date = row[0].value
        if current_date != prev_date:
            zebra_on = not zebra_on
            prev_date = current_date
        row_fill = zebra_fill if zebra_on else white_fill

        # Determine sign color for Change cells
        change_pct = row[5].value if len(row) > 5 and isinstance(row[5].value, (int, float)) else 0
        if change_pct > 0:
            sign_color = '1B7A1B'
        elif change_pct < 0:
            sign_color = 'CC3333'
        else:
            sign_color = '666666'

        for i, cell in enumerate(row):
            cell.fill = row_fill
            cell.border = border
            cell.font = Font(name=DATA_FONT, size=10)

            # Text columns — left-aligned with indent (internal padding so text
            # doesn't touch the left border). Numbers stay centered.
            if i in (0, 1, 12):  # Date, Symbol, CA Ex Date
                cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
                continue
            if i == 13:  # CA Purpose — wrap text, left-aligned with indent
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True, indent=1)
                continue

            # Number columns — centered (wider columns now give breathing room)
            cell.alignment = Alignment(horizontal='center', vertical='center')

            if cell.value is None:
                continue

            # Number formats by column index
            if i in (2, 3, 6, 7, 8):  # LTP, Prev Price, Open, High, Low
                cell.number_format = '#,##0.00'
            elif i == 4:  # Change (₹)
                cell.number_format = '+#,##0.00;-#,##0.00'
                cell.font = Font(name=DATA_FONT, size=10, color=sign_color, bold=True)
            elif i == 5:  # Change (%)
                cell.number_format = '+0.00"%";-0.00"%"'
                cell.font = Font(name=DATA_FONT, size=10, color=sign_color, bold=True)
            elif i == 9:  # Turnover (₹ Cr) — Indian grouping
                cell.number_format = '#,##,##0.00'
            elif i == 10:  # Volume — Indian grouping
                cell.number_format = '#,##,##0'
            elif i == 11:  # Delivery %
                cell.number_format = '0.00"%"'

        # Set explicit data row height for vertical breathing room.
        # (Excel would auto-grow for wrapped CA Purpose text if needed, but
        # setting a base height ensures non-wrapping rows aren't cramped.)
        ws.row_dimensions[row[0].row].height = DATA_ROW_HEIGHT

    # --- data bars on Change (%) column (F), data rows only ---
    # Build a range string covering all data rows in column F (index 6 = 'F').
    # Section header rows have merged cells (F is None) so data bars skip them.
    change_pct_col = get_column_letter(6)  # 'F'
    data_bar_range = f"{change_pct_col}3:{change_pct_col}{max_row}"
    data_bar = DataBarRule(
        start_type='min', end_type='max',
        color='63C384', showValue=True,
    )
    ws.conditional_formatting.add(data_bar_range, data_bar)

    # --- view settings ---
    ws.freeze_panes = 'C3'        # keep title + headers (rows 1-2) and Date + Symbol (cols A-B) visible
    ws.sheet_view.zoomScale = 110  # comfortable default; fixes "compact by default"

    # --- print setup ---
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '1:2'   # repeat title + header on every printed page
    ws.print_area = f'A1:{last_col_letter}{max_row}'


def update_weekly_excel(date_str: str) -> Path | None:
    """Regenerate the weekly Excel file from the DB (NIFTY 50 only, free tier).
    Reads all trading days in the week containing date_str, rebuilds the file fresh."""
    fetch_date = datetime.strptime(date_str, '%Y-%m-%d')
    week_start, week_end = get_week_range(fetch_date)
    excel_path = get_excel_path(week_start)

    logger.info(f"Regenerating Excel file from DB: {excel_path}")

    # Query the week's NIFTY 50 data from the DB
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    rows = cursor.execute('''
        SELECT fetched_date, stock_type, symbol, ltp, prev_close, change_rs, change_pct,
               open_price, high_price, low_price, value_cr, volume, delivery_percent,
               ca_ex_date, ca_purpose
        FROM daily_data
        WHERE index_name = 'NIFTY 50'
          AND fetched_date BETWEEN ? AND ?
          AND rank <= ?
        ORDER BY fetched_date, stock_type, rank
    ''', (
        week_start.strftime('%Y-%m-%d'),
        week_end.strftime('%Y-%m-%d'),
        EXCEL_STOCKS_PER_TYPE,
    )).fetchall()
    conn.close()

    if not rows:
        logger.warning("No NIFTY 50 data in DB for this week, skipping Excel generation")
        return None

    # Group rows by date → {GAINER: [...], LOSER: [...]}
    from collections import defaultdict
    by_date: dict[str, dict[str, list]] = defaultdict(lambda: {'GAINER': [], 'LOSER': []})
    for r in rows:
        date, stock_type = r[0], r[1]
        by_date[date][stock_type].append(r)

    # Build a fresh workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NIFTY 50 Gainers & Losers"

    # Row 1: title banner (set by style_worksheet)
    ws.cell(row=1, column=1, value="")

    # Row 2: headers
    for col_idx, header in enumerate(EXCEL_HEADERS, 1):
        ws.cell(row=2, column=col_idx, value=header)

    # Row 3+: section headers + data, one day at a time
    current_row = 3
    for date in sorted(by_date.keys()):
        day_data = by_date[date]
        fetch_dt = datetime.strptime(date, '%Y-%m-%d')
        display_date = fetch_dt.strftime('%a, %d %b %Y')

        for stock_type, arrow, label in [
            ('GAINER', '▲', 'GAINERS'),
            ('LOSER', '▼', 'LOSERS'),
        ]:
            stocks = day_data[stock_type]
            if not stocks:
                continue

            # Section header row
            ws.cell(row=current_row, column=1,
                    value=f"{arrow} TOP {EXCEL_STOCKS_PER_TYPE} {label} — {display_date}")
            current_row += 1

            # Data rows — map DB row tuple to Excel columns
            # DB row: (fetched_date, stock_type, symbol, ltp, prev_close, change_rs, change_pct,
            #          open_price, high_price, low_price, value_cr, volume, delivery_percent,
            #          ca_ex_date, ca_purpose)
            for r in stocks:
                _, _, symbol, ltp, prev_close, change_rs, change_pct, \
                    open_p, high_p, low_p, value_cr, volume, delivery_pct, \
                    ca_ex_date, ca_purpose = r

                turnover_cr = round((value_cr or 0) / 100.0, 2)  # DB stores Lakhs → convert to Cr

                ws.cell(row=current_row, column=1, value=date)
                ws.cell(row=current_row, column=2, value=symbol)
                ws.cell(row=current_row, column=3, value=ltp)
                ws.cell(row=current_row, column=4, value=prev_close)
                ws.cell(row=current_row, column=5, value=change_rs)
                ws.cell(row=current_row, column=6, value=change_pct)
                ws.cell(row=current_row, column=7, value=open_p)
                ws.cell(row=current_row, column=8, value=high_p)
                ws.cell(row=current_row, column=9, value=low_p)
                ws.cell(row=current_row, column=10, value=turnover_cr)
                ws.cell(row=current_row, column=11, value=volume)
                ws.cell(row=current_row, column=12, value=delivery_pct)
                ws.cell(row=current_row, column=13, value=ca_ex_date or '')
                ws.cell(row=current_row, column=14, value=ca_purpose or '')
                current_row += 1

    # Apply all styling
    style_worksheet(ws, week_start)

    # Overwrite any existing file (clean regenerate)
    if excel_path.exists():
        excel_path.unlink()
    wb.save(excel_path)
    logger.info(f"Excel file saved: {excel_path} ({current_row - 3} rows)")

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
            else:
                logger.warning(f"No data for {index_name}")

        if success_count == 0:
            logger.error("No data fetched for any index")
            sys.exit(1)

        # Regenerate the weekly Excel from DB (NIFTY 50 / free tier only)
        excel_path = update_weekly_excel(date_str)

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