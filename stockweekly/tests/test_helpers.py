"""Tests for StockWeekly helpers.

Covers:
- get_week_range / get_excel_path (pure date math)
- clean_stock_data (numeric coercion + missing keys)
- init_database (schema + UNIQUE index + close_source column)
- save_to_database (insert -> re-run updates, no duplicate rows)
- send_report failure sentinel (write/clear/retry-failed resolution)

Run:  venv/bin/python -m pytest stockweekly/tests/ -v
"""

import sys
from datetime import datetime
from pathlib import Path

import pytest

# Make scripts/ importable
SCRIPTS_DIR = Path(__file__).resolve().parent.parent / 'scripts'
sys.path.insert(0, str(SCRIPTS_DIR))


# ---- pure function tests ----------------------------------------------------

def test_get_week_range_monday():
    # Wednesday June 17 2026 -> Mon June 15 .. Fri June 19
    wed = datetime(2026, 6, 17)
    import fetch_data
    mon, fri = fetch_data.get_week_range(wed)
    assert mon.weekday() == 0
    assert fri.weekday() == 4
    assert mon.date().isoformat() == '2026-06-15'
    assert fri.date().isoformat() == '2026-06-19'


def test_get_week_range_monday_input():
    # Monday itself maps to Monday..Friday same week
    import fetch_data
    mon, fri = fetch_data.get_week_range(datetime(2026, 6, 15))
    assert mon.date().isoformat() == '2026-06-15'
    assert fri.date().isoformat() == '2026-06-19'


def test_get_excel_path_naming(monkeypatch, tmp_path):
    import fetch_data
    monkeypatch.setattr(fetch_data, 'REPORTS_DIR', tmp_path)
    p = fetch_data.get_excel_path(datetime(2026, 6, 15))
    assert p == tmp_path / 'stockweekly_2026-06-15_to_2026-06-19.xlsx'


def test_clean_stock_data_basic():
    import fetch_data
    stock = {
        'symbol': 'RELIANCE', 'series': 'EQ',
        'open_price': '100.50', 'high_price': '102.00', 'low_price': '99.00',
        'ltp': '101.20', 'prev_price': '100.00',
        'perChange': '1.20', 'turnover': '5000', 'trade_quantity': '100000',
        'delivery': '45.5', 'ca_ex_dt': '2026-06-18', 'ca_purpose': 'Dividend',
    }
    out = fetch_data.clean_stock_data(stock, '2026-06-17')
    assert out['Date'] == '2026-06-17'
    assert out['Symbol'] == 'RELIANCE'
    assert out['LTP'] == 101.20
    assert out['Prev Price'] == 100.00
    assert out['Change (₹)'] == 1.20
    assert out['Change (%)'] == 1.20
    assert out['Open'] == 100.50
    assert out['High'] == 102.00
    assert out['Low'] == 99.00
    assert out['Volume'] == 100000
    assert out['Delivery %'] == 45.5
    assert out['CA Ex Date'] == '2026-06-18'
    assert out['CA Purpose'] == 'Dividend'
    # Turnover: 5000 Lakhs → 50.00 Crores
    assert out['Turnover (₹ Cr)'] == 50.00


def test_clean_stock_data_dropped_columns():
    """Series and Market Type must be dropped in the new layout."""
    import fetch_data
    out = fetch_data.clean_stock_data({'symbol': 'X'}, '2026-06-17')
    assert 'Series' not in out
    assert 'Market Type' not in out
    assert 'Turnover (₹ L)' not in out
    assert 'Turnover (₹ Cr)' in out


def test_clean_stock_data_column_order():
    """Keys must be in the high-value-first order."""
    import fetch_data
    out = fetch_data.clean_stock_data({'symbol': 'X'}, '2026-06-17')
    keys = list(out.keys())
    assert keys == [
        'Date', 'Symbol', 'LTP', 'Prev Price', 'Change (₹)', 'Change (%)',
        'Open', 'High', 'Low', 'Turnover (₹ Cr)', 'Volume', 'Delivery %',
        'CA Ex Date', 'CA Purpose',
    ]


def test_clean_stock_data_turnover_conversion():
    """Turnover in Lakhes → Crores (divide by 100)."""
    import fetch_data
    out = fetch_data.clean_stock_data({'turnover': '32982.62'}, '2026-06-17')
    assert out['Turnover (₹ Cr)'] == 329.83


def test_clean_stock_data_missing_keys():
    """Missing keys should coerce to 0 / empty string, not raise."""
    import fetch_data
    out = fetch_data.clean_stock_data({}, '2026-06-17')
    assert out['Symbol'] == ''
    assert out['Open'] == 0
    assert out['LTP'] == 0
    assert out['Change (₹)'] == 0
    assert out['Volume'] == 0


def test_clean_stock_data_none_values():
    """None values (nsetools sometimes returns None) should coerce to 0."""
    import fetch_data
    stock = {'symbol': 'X', 'ltp': None, 'prev_price': None, 'perChange': None}
    out = fetch_data.clean_stock_data(stock, '2026-06-17')
    assert out['LTP'] == 0
    assert out['Prev Price'] == 0
    assert out['Change (₹)'] == 0


# ---- database tests ---------------------------------------------------------

@pytest.fixture
def fresh_db(monkeypatch, tmp_path):
    """Point fetch_data at a temp DB and initialize it."""
    import fetch_data
    db_path = tmp_path / 'test.db'
    monkeypatch.setattr(fetch_data, 'DB_PATH', db_path)
    fetch_data.init_database()
    return db_path


def _sample_stock(symbol='RELIANCE', ltp=101.20, prev=100.00):
    return {
        'symbol': symbol, 'series': 'EQ',
        'open_price': 100.50, 'high_price': 102.00, 'low_price': 99.00,
        'ltp': ltp, 'prev_price': prev, 'perChange': 1.20,
        'turnover': 5000, 'trade_quantity': 100000, 'delivery': 45.5,
        'ca_ex_dt': '', 'ca_purpose': '', 'highPrice': 120, 'lowPrice': 80,
        'no_of_trades': 500, 'market_cap': 'Large',
    }


def test_init_database_creates_unique_index(fresh_db):
    import sqlite3
    conn = sqlite3.connect(fresh_db)
    indexes = {row[1] for row in conn.execute("PRAGMA index_list(daily_data)")}
    conn.close()
    assert 'idx_unique_daily' in indexes


def test_init_database_has_close_source_column(fresh_db):
    import sqlite3
    conn = sqlite3.connect(fresh_db)
    cols = {row[1] for row in conn.execute("PRAGMA table_info(daily_data)")}
    conn.close()
    assert 'close_source' in cols


def test_init_database_idempotent(fresh_db):
    """Calling init_database again must not error (IF NOT EXISTS / ALTER guarded)."""
    import fetch_data
    fetch_data.init_database()  # second call
    fetch_data.init_database()  # third call


def test_save_then_rerun_updates_not_duplicates(fresh_db):
    """The core upsert guarantee: re-running for the same (date, index, type, rank, symbol)
    updates the row instead of creating a duplicate."""
    import sqlite3
    import fetch_data
    gainers = [_sample_stock('RELIANCE', ltp=101.20)]
    losers = [_sample_stock('TCS', ltp=3500.00, prev=3600.00)]
    fetch_data.save_to_database(gainers, losers, '2026-06-17', 'NIFTY 50')

    # Save again with updated LTP
    gainers2 = [_sample_stock('RELIANCE', ltp=105.00)]
    losers2 = [_sample_stock('TCS', ltp=3450.00, prev=3600.00)]
    fetch_data.save_to_database(gainers2, losers2, '2026-06-17', 'NIFTY 50')

    conn = sqlite3.connect(fresh_db)
    rows = list(conn.execute(
        "SELECT symbol, ltp, close_source FROM daily_data WHERE fetched_date='2026-06-17' ORDER BY symbol"
    ))
    conn.close()

    # Exactly 2 rows (not 4) — upsert worked
    assert len(rows) == 2
    reliance = [r for r in rows if r[0] == 'RELIANCE'][0]
    tcs = [r for r in rows if r[0] == 'TCS'][0]
    assert reliance[1] == 105.00  # updated LTP
    assert tcs[1] == 3450.00  # updated LTP
    assert reliance[2] == 'LTP_15:50'  # close_source tagged


def test_save_different_dates_creates_separate_rows(fresh_db):
    """Sanity: different dates must produce separate rows (no false upsert collision)."""
    import sqlite3
    import fetch_data
    g = [_sample_stock('RELIANCE')]
    l = [_sample_stock('TCS', ltp=3500, prev=3600)]
    fetch_data.save_to_database(g, l, '2026-06-17', 'NIFTY 50')
    fetch_data.save_to_database(g, l, '2026-06-18', 'NIFTY 50')

    conn = sqlite3.connect(fresh_db)
    count = conn.execute("SELECT COUNT(*) FROM daily_data WHERE symbol='RELIANCE'").fetchone()[0]
    conn.close()
    assert count == 2


def test_save_different_indices_same_date_separate_rows(fresh_db):
    """Same symbol + date but different index must not collide."""
    import sqlite3
    import fetch_data
    g = [_sample_stock('RELIANCE')]
    l = [_sample_stock('TCS', ltp=3500, prev=3600)]
    fetch_data.save_to_database(g, l, '2026-06-17', 'NIFTY 50')
    fetch_data.save_to_database(g, l, '2026-06-17', 'NIFTY BANK')

    conn = sqlite3.connect(fresh_db)
    count = conn.execute(
        "SELECT COUNT(*) FROM daily_data WHERE fetched_date='2026-06-17' AND symbol='RELIANCE'"
    ).fetchone()[0]
    conn.close()
    assert count == 2


# ---- Excel generation tests -------------------------------------------------

def test_update_weekly_excel_regenerates(monkeypatch, tmp_path):
    """Regenerate-from-DB: seed 2 days of NIFTY 50, call update_weekly_excel,
    load the xlsx, assert structure (14 cols, title row, headers, freeze, zoom)."""
    import sqlite3
    import fetch_data
    import openpyxl

    db_path = tmp_path / 'test.db'
    monkeypatch.setattr(fetch_data, 'DB_PATH', db_path)
    monkeypatch.setattr(fetch_data, 'REPORTS_DIR', tmp_path)
    fetch_data.init_database()

    # Seed 2 days of NIFTY 50 data (Mon Jun 15, Tue Jun 16 2026)
    gainers = [_sample_stock('RELIANCE', ltp=101.20)]
    losers = [_sample_stock('TCS', ltp=3500.00, prev=3600.00)]
    fetch_data.save_to_database(gainers, losers, '2026-06-15', 'NIFTY 50')
    fetch_data.save_to_database(gainers, losers, '2026-06-16', 'NIFTY 50')

    # Regenerate Excel for the week containing Jun 17 (Mon Jun 15 - Fri Jun 19)
    result = fetch_data.update_weekly_excel('2026-06-17')
    assert result is not None
    assert result.exists()

    wb = openpyxl.load_workbook(result)
    ws = wb.active

    # 14 columns (A..N), no Series / Market Type
    assert ws.max_column == 14
    headers = [ws.cell(2, c).value for c in range(1, 15)]
    assert 'Series' not in headers
    assert 'Market Type' not in headers
    assert headers == fetch_data.EXCEL_HEADERS

    # Title banner in row 1 (merged A1:N1)
    title = ws.cell(1, 1).value
    assert title is not None
    assert 'StockWeekly' in title
    assert 'NIFTY 50' in title

    # Freeze panes = C3 (rows 1-2 + cols A-B frozen)
    assert ws.freeze_panes == 'C3'

    # Zoom = 110
    assert ws.sheet_view.zoomScale == 110

    # At least 2 day-sections (▲ gainers + ▼ losers per day = 4 section headers)
    section_count = sum(
        1 for r in range(3, ws.max_row + 1)
        if str(ws.cell(r, 1).value or '').startswith(('▲', '▼'))
    )
    assert section_count == 4  # 2 days × (gainers + losers)

    # Print setup
    assert ws.page_setup.orientation == 'landscape'
    assert ws.print_title_rows == '$1:$2'  # openpyxl uses absolute ref format


def test_update_weekly_excel_no_data(monkeypatch, tmp_path):
    """If no NIFTY 50 data in DB for the week, returns None and creates no file."""
    import fetch_data
    db_path = tmp_path / 'test.db'
    monkeypatch.setattr(fetch_data, 'DB_PATH', db_path)
    monkeypatch.setattr(fetch_data, 'REPORTS_DIR', tmp_path)
    fetch_data.init_database()

    result = fetch_data.update_weekly_excel('2026-06-17')
    assert result is None


# ---- send_report sentinel tests ---------------------------------------------

def test_sentinel_write_and_clear(monkeypatch, tmp_path):
    import send_report
    monkeypatch.setattr(send_report, 'REPORTS_DIR', tmp_path)
    monkeypatch.setattr(send_report, 'SENTINEL_PATH', tmp_path / 'last_send_failed.sentinel')
    target = tmp_path / 'stockweekly_2026-06-15_to_2026-06-19.xlsx'
    target.write_text('dummy')

    send_report.write_failure_sentinel(target)
    assert send_report.SENTINEL_PATH.exists()
    content = send_report.SENTINEL_PATH.read_text()
    assert 'stockweekly_2026-06-15_to_2026-06-19.xlsx' in content

    send_report.clear_failure_sentinel()
    assert not send_report.SENTINEL_PATH.exists()


def test_resolve_target_file_retry_failed(monkeypatch, tmp_path):
    """--retry-failed reads the filename from the sentinel."""
    import send_report
    monkeypatch.setattr(send_report, 'REPORTS_DIR', tmp_path)
    monkeypatch.setattr(send_report, 'SENTINEL_PATH', tmp_path / 'last_send_failed.sentinel')
    target = tmp_path / 'stockweekly_2026-06-15_to_2026-06-19.xlsx'
    target.write_text('dummy')
    send_report.write_failure_sentinel(target)

    resolved = send_report.resolve_target_file(specific_file=None, retry_failed=True)
    assert resolved == target


def test_resolve_target_file_retry_failed_no_sentinel(monkeypatch, tmp_path):
    """--retry-failed with no sentinel returns None (no-op)."""
    import send_report
    monkeypatch.setattr(send_report, 'REPORTS_DIR', tmp_path)
    monkeypatch.setattr(send_report, 'SENTINEL_PATH', tmp_path / 'last_send_failed.sentinel')
    assert send_report.resolve_target_file(None, retry_failed=True) is None
