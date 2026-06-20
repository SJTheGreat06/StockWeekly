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
    assert out['Open'] == 100.50
    assert out['LTP'] == 101.20
    assert out['Change (₹)'] == 1.20
    assert out['Change (%)'] == 1.20
    assert out['Volume'] == 100000
    assert out['Delivery %'] == 45.5
    assert out['CA Ex Date'] == '2026-06-18'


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
