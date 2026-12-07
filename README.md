# Oman Daily Tender Tracker

Scrapes newly announced tenders from the [Oman Tender Board](https://etendering.tenderboard.gov.om/product/publicDash?viewFlag=NewTenders&switchLangFlag=1) and keeps a JSON history in `seen_tenders.json`.

## Run locally

```sh
python -m pip install -r requirements.txt
python -m playwright install chromium
python scrape_tenders.py
```

The script fetches all listing pages, preserves each tender's first-seen date, updates details when they change, and prints newly found tenders. It also exports new tenders and their detail-page deadlines to a dated Excel workbook. When both `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID` are configured, it sends new tenders to Telegram. If either secret is missing, notifications are skipped; a delivery failure stops the run before the tender history is updated.

## Daily run

GitHub Actions runs the scraper daily at 04:00 UTC (08:00 Oman time). You can also start it manually from the Actions tab. Add `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID` as repository Actions secrets to enable notifications. New-tender Excel reports are available as workflow artifacts for 30 days. When the tender history changes, the workflow commits the updated `seen_tenders.json` to the repository.
