# StockWeekly

Automated NSE NIFTY 50 gainers & losers tracking, delivered weekly via Telegram.

## Features

- Fetches NIFTY 50 top 5 gainers and losers from NSE via `nsetools`
- Stores historical data in SQLite with **upsert** (safe re-runs, no duplicates)
- Generates a polished weekly Excel report (trader-friendly layout, Consolas font, data bars, zebra striping)
- Sends the report to one or more Telegram recipients every Friday
- **Retry with backoff** on delivery failure + **Saturday retry cron** as a safety net
- Proxy support for regions where Telegram is blocked
- Docker-based for easy deployment

## Quick Start (Local)

### 1. Install dependencies

```bash
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt
```

### 2. Configure Telegram

Create `bse.env` in the project root:

```env
TELEGRAM_BOT_TOKEN=your_bot_token
TELEGRAM_CHAT_IDS=your_chat_id,another_chat_id
# Optional — only if Telegram is blocked from your network:
# TELEGRAM_PROXY=http://user:pass@host:port
```

- Get a bot token from [@BotFather](https://t.me/BotFather)
- Get your chat ID from [@userinfobot](https://t.me/userinfobot)

### 3. Fetch today's data

```bash
python scripts/fetch_data.py
```

- Runs Mon-Fri (skips weekends automatically, IST-aware)
- Saves top 20 gainers + losers across 7 NSE indices to `stockweekly.db`
- Regenerates the current week's Excel file from the database

### 4. Send the report (Friday only)

```bash
python scripts/send_report.py
```

- Sends only on Fridays (IST-aware) unless `FORCE_SEND=true`
- Supports retry and proxy

### 5. Run tests

```bash
pip install -r requirements-dev.txt
pytest tests/ -v
```

## Project Structure

```
.
├── scripts/
│   ├── fetch_data.py      # Fetch from NSE → DB → regenerate Excel
│   └── send_report.py     # Send Excel to Telegram (retry/backoff/proxy)
├── tests/
│   └── test_helpers.py     # pytest suite (20 tests)
├── reports/                # Generated .xlsx files (gitignored)
├── bse.env                 # Telegram config (gitignored — create your own)
├── stockweekly.db          # SQLite historical data (gitignored)
├── Dockerfile
├── docker-compose.yml
├── requirements.txt
└── requirements-dev.txt
```

## Excel Output

File: `reports/stockweekly_YYYY-MM-DD_to_YYYY-MM-DD.xlsx`

| Column | Description |
|--------|-------------|
| Date | Trading date |
| Symbol | NSE stock symbol |
| LTP | Last traded price |
| Prev Price | Previous day close |
| Change (₹) | Price change in rupees |
| Change (%) | Percentage change (with in-cell data bars) |
| Open, High, Low | OHLC prices |
| Turnover (₹ Cr) | Turnover in Crores (Indian number format) |
| Volume | Shares traded (Indian number format) |
| Delivery % | Delivery percentage |
| CA Ex Date | Corporate Action Ex-Date |
| CA Purpose | Dividend, Bonus, Split, etc. |

**Visual design:**
- Title banner row with week range
- Consolas monospace font for data (tabular figures, terminal aesthetic)
- Zebra striping per trading day
- Green/red data bars on Change (%) column
- Frozen panes (title + headers + Date + Symbol always visible)
- 110% zoom, landscape print with repeating headers

## Database

SQLite at `stockweekly.db`. Schema: `daily_data` table with a **unique index** on `(fetched_date, index_name, stock_type, rank, symbol)` enabling safe upsert — re-running for the same day **updates** rows instead of creating duplicates.

A `close_source` column tags the provenance of `close_price` (currently `LTP_15:50` — the 3:50 PM IST last traded price, not the official close).

## Manual / Test Commands

```bash
# Force a fetch for a specific date (bypasses weekend check)
FORCE_DATE=2026-06-19 python scripts/fetch_data.py

# Force a send on any day (bypasses Friday check)
FORCE_SEND=true python scripts/send_report.py

# Send a specific Excel file
python scripts/send_report.py stockweekly_2026-06-15_to_2026-06-19.xlsx

# Retry the last failed send (reads from sentinel file)
python scripts/send_report.py --retry-failed
```

## Deployment (Docker + Cron)

### 1. Build the image

```bash
docker build -t stockweekly .
```

### 2. Set up cron jobs

```bash
crontab -e
```

Add these lines (adjust paths to your deployment directory):

```cron
# Fetch data at 3:50 PM IST (Mon-Fri) — 10:20 UTC
20 10 * * 1-5 docker run --rm -v /path/to/stockweekly:/app -v /path/to/stockweekly/bse.env:/app/bse.env:ro stockweekly python scripts/fetch_data.py >> /var/log/stockweekly.log 2>&1

# Send report at 4:00 PM IST (Friday only) — 10:30 UTC
30 10 * * 5 docker run --rm -v /path/to/stockweekly:/app -v /path/to/stockweekly/bse.env:/app/bse.env:ro stockweekly python scripts/send_report.py >> /var/log/stockweekly.log 2>&1

# Saturday retry at 10:30 UTC — resends if Friday failed (sentinel-driven, no-op otherwise)
30 10 * * 6 docker run --rm -v /path/to/stockweekly:/app -v /path/to/stockweekly/bse.env:/app/bse.env:ro stockweekly python scripts/send_report.py --retry-failed >> /var/log/stockweekly.log 2>&1
```

> **Important**: Mount the **entire project directory** (`-v /path/to/stockweekly:/app`), not just `reports/`. This ensures `stockweekly.db` persists across container runs — omitting it silently wipes the historical database.

> IST = UTC + 5:30 (3:50 PM IST = 10:20 UTC, 4:00 PM IST = 10:30 UTC)

### 3. Manual send via Docker

```bash
# Force send
docker run --rm -v /path/to/stockweekly:/app -v /path/to/stockweekly/bse.env:/app/bse.env:ro \
  -e FORCE_SEND=true stockweekly python scripts/send_report.py

# Retry failed
docker run --rm -v /path/to/stockweekly:/app -v /path/to/stockweekly/bse.env:/app/bse.env:ro \
  stockweekly python scripts/send_report.py --retry-failed
```

## Configuration

Edit `bse.env`:

```env
TELEGRAM_BOT_TOKEN=your_bot_token
TELEGRAM_CHAT_IDS=your_chat_id,another_chat_id
# Optional proxy (if Telegram is blocked from your network):
# TELEGRAM_PROXY=http://user:pass@host:port
```

## How It Works

```
NSE API ──► fetch_data.py ──► stockweekly.db (SQLite, upsert)
                              └──► reports/*.xlsx (regenerated from DB each run)

Friday 4PM ──► send_report.py ──► Telegram (retry ×3, proxy-aware)
                                   └── on failure: sentinel file → Saturday retry
```

## License

MIT
