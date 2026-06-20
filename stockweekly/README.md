# StockWeekly

Automated NSE NIFTY 50 gainers & losers tracking, delivered weekly via Telegram.

## Features

- Fetches NIFTY 50 top 5 gainers and losers from NSE via nsetools
- Creates weekly Excel files with all OHLC data points + Corporate Actions
- Conditional formatting: Green for gainers, Red for losers
- Clean two-job approach: Fetch at 3:50 PM, Send at 4:00 PM (Friday only)
- Docker-based for easy deployment
- Accumulates historical data for long-term analysis
- Sends reports to multiple recipients (you + your father)

## Quick Start

```bash
# Install dependencies
pip install -r requirements.txt

# Fetch today's data (Mon-Fri)
python scripts/fetch_data.py

# Send report to Telegram (Friday only)
python scripts/send_report.py
```

## Project Structure

```
stockweekly/
├── bse.env              # Telegram config (reused)
├── requirements.txt     # Dependencies
├── Dockerfile           # Docker image
├── docker-compose.yml   # Docker compose
├── README.md            # This file
└── scripts/
    ├── fetch_data.py    # Job 1: Fetch data (3:50 PM Mon-Fri)
    └── send_report.py   # Job 2: Send Telegram (4:00 PM Friday)
```

## Excel Output

File: `stockweekly_YYYY-MM-DD_to_YYYY-MM-DD.xlsx`

| Column | Description |
|--------|-------------|
| Date | Trading date |
| Symbol | NSE stock symbol |
| Open, High, Low | OHLC prices |
| LTP | Last traded price |
| Prev Price | Previous day close |
| Change (₹) | Price change in rupees |
| Change (%) | Percentage change |
| Turnover (₹ L) | Turnover in Lakhs |
| Volume | Shares traded |
| CA Ex Date | Corporate Action Ex-Date |
| CA Purpose | Dividend, Bonus, etc. |

## Deployment on VM

### 1. Upload files

```bash
scp -r stockweekly/ sam-vps:/opt/stockweekly/
```

### 2. Build Docker image

```bash
ssh sam-vps
cd /opt/stockweekly
docker build -t stockweekly .
```

### 3. Set up cron jobs

```bash
crontab -e
```

Add these lines:
```
# Fetch data at 3:50 PM IST (Mon-Fri) — 10:20 UTC
20 10 * * 1-5 docker run --rm -v /opt/stockweekly:/app -v /opt/stockweekly/bse.env:/app/bse.env:ro stockweekly python scripts/fetch_data.py >> /var/log/stockweekly.log 2>&1

# Send report at 4:00 PM IST (Friday only) — 10:30 UTC
30 10 * * 5 docker run --rm -v /opt/stockweekly:/app -v /opt/stockweekly/bse.env:/app/bse.env:ro stockweekly python scripts/send_report.py >> /var/log/stockweekly.log 2>&1

# Saturday retry at 10:30 UTC — resends if Friday failed (sentinel-driven, no-op otherwise)
30 10 * * 6 docker run --rm -v /opt/stockweekly:/app -v /opt/stockweekly/bse.env:/app/bse.env:ro stockweekly python scripts/send_report.py --retry-failed >> /var/log/stockweekly.log 2>&1
```

> **Note**: The `-v /opt/stockweekly:/app` mount (instead of just `reports/`) is
> **required** so that `stockweekly.db` persists across the ephemeral container.
> Omitting it silently wipes the historical-data database on every run.

> **Note**: IST = UTC + 5:30
> - 3:50 PM IST = 10:20 UTC
> - 4:00 PM IST = 10:30 UTC

### 4. Manual / test send

```bash
# Force a send on any day (bypasses Friday check)
docker run --rm -v /opt/stockweekly:/app -v /opt/stockweekly/bse.env:/app/bse.env:ro \
  -e FORCE_SEND=true stockweekly python scripts/send_report.py

# Send a specific Excel file from reports/
docker run --rm -v /opt/stockweekly:/app -v /opt/stockweekly/bse.env:/app/bse.env:ro \
  stockweekly python scripts/send_report.py stockweekly_2026-06-15_to_2026-06-19.xlsx

# Retry the last failed send (sentinel-driven)
docker run --rm -v /opt/stockweekly:/app -v /opt/stockweekly/bse.env:/app/bse.env:ro \
  stockweekly python scripts/send_report.py --retry-failed
```

## Configuration

Edit `bse.env`:
```
TELEGRAM_BOT_TOKEN=your_bot_token
TELEGRAM_CHAT_IDS=your_chat_id,father_chat_id
# Optional — required only where Telegram is blocked (e.g. some VPS regions):
# TELEGRAM_PROXY=http://user:pass@host:port   # or socks5://host:port
```

## Uninstall

```bash
# Stop cron
crontab -e
# Remove the two cron lines

# Remove files
sudo rm -rf /opt/stockweekly
sudo rm /var/log/stockweekly.log
```