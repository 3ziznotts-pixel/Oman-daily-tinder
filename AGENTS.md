# Agent instructions

## Project overview

This repository is a small Python 3.11 application that scrapes public tender
listings from the Oman Tender Board. `scrape_tenders.py` handles browser
navigation, Arabic listing and detail-page parsing, JSON history, dated Excel
exports, and optional Telegram notifications. `.github/workflows/` contains the
daily scheduled and manually triggered GitHub Actions workflow.

Read `README.md` for the supported local setup and user-visible behavior before
changing the scraper or workflow.

## Development and testing

- Install dependencies with `python -m pip install -r requirements.txt`.
- Install Chromium for local scraper runs with
  `python -m playwright install chromium`.
- Run the unit suite with `python -m unittest discover -s tests`.
- Keep tests deterministic and offline: mock browser/network access and use
  temporary directories for file outputs. Do not make unit tests contact the
  Tender Board or Telegram.
- Add or update focused tests in `tests/test_scrape_tenders.py` when changing
  parsing, pagination, history, exports, or notification behavior.
- The scheduled workflow uses Python 3.11; preserve compatibility with that
  runtime and the dependency versions/ranges declared in `requirements.txt`.

## Behavior and data constraints

- Tender numbers identify records. Preserve each record's original `first_seen`
  date when refreshing its fields, and keep history serialized as a JSON array
  in `seen_tenders.json`.
- Treat Tender Board markup as variable input. Keep parsing resilient to
  localized labels and malformed responses, but surface invalid or failed
  requests rather than silently treating them as empty results.
- Do not save updated history after a notification failure. Telegram is
  optional only when both `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID` are
  absent; a partially configured pair is an error.
- Generate Excel reports only for new tenders. Continue protecting
  spreadsheet cells from formula injection when writing externally sourced
  values.
- Never add real credentials, tokens, or chat identifiers to source, tests, or
  workflow configuration. Use GitHub Actions secrets for notification
  credentials.
- Keep the workflow's daily 04:00 UTC schedule, manual dispatch, artifact
  retention, and history commit behavior in mind when changing automation.

## Change conventions

- Keep changes focused and follow the existing standard-library,
  `unittest`, and Playwright sync API patterns; avoid adding dependencies
  without a clear need.
- Preserve tender fields and existing JSON history compatibility unless a
  requested change explicitly requires a migration.
- Update `README.md` when local setup, configuration, or observable scraper
  behavior changes.
