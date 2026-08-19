# Shopee Pricing Tracker — NPD Price Automation

An internal **Google Apps Script** tool built for **Skintific** to automate **New Product Development (NPD) price tracking** across online and offline channels. It snapshots daily prices per SKU/channel, tracks products against their target SRP, and renders a dashboard so the commercial team can spot pricing gaps without manual data entry.

> This repository is a **sanitized showcase** of the original internal project. Live spreadsheet data has been removed, and the bundled CSVs under `sample_data/` are synthetic. Brand and channel names are kept for context.

---

## What it does

- **Daily price snapshot** — captures each SKU's price per channel (Shopee, Watsons, Guardian, Sociolla, GT) into a historical store every day.
- **NPD daily board** — pivots the historical data into a per-SKU × per-date price matrix so trends and drops are visible at a glance.
- **Multi-channel comparison** — surfaces online (Shopee) vs. offline (Watsons / Guardian / Sociolla) prices and computes offline averages vs. target SRP.
- **Product tracking** — keeps a registry of tracked products with brand, category, launch date, and target SRP, flagging status.
- **Web dashboard** — an Apps Script `HtmlService` UI (styled SPA) to browse the latest pricing without opening the spreadsheet.

---

## Files

| File | Role |
|------|------|
| `NPD Snapshot Daily.js` | Daily trigger: snapshot prices into the historical store |
| `NPD Daily.js` | Builds the per-SKU × per-date price matrix board |
| `NPD Recover.js` | Backfill / repair utilities for missing snapshots |
| `NPD Utils.js` | Shared helpers (number parsing, averaging, mapping) |
| `Index.html` | App shell served by Apps Script |
| `JavaScript.html` | Front-end logic (included via `HtmlService`) |
| `Stylesheet.html` | Design tokens & styles |
| `appsscript.json` | Apps Script manifest |

---

## Tech stack

- **Platform:** Google Apps Script (V8), `SpreadsheetApp`, `HtmlService`
- **Store:** Google Sheets (historical price store + tracking registry)
- **Frontend:** vanilla JS SPA with custom design tokens

---

## Running it yourself

1. Install [clasp](https://github.com/google/clasp) and `clasp login`.
2. Create a container-bound or standalone Apps Script project, then add a local `.clasp.json`:
   ```json
   { "scriptId": "YOUR_SCRIPT_ID", "rootDir": "." }
   ```
3. Push: `clasp push --force`
4. Create the spreadsheet tabs the scripts expect (a historical store + a tracking registry). Use the sample CSVs in `sample_data/` as the schema:
   - `npd_daily_sample.csv` — per-SKU × per-date price board (`Channel, SKU, NPD Name, Segment, Isi (Ml/G), status_sku, <dates...>`)
   - `tracking_product_sample.csv` — product registry (`SKU, Product Name, Brand, Category, Launch Date, Target SRP, <channel prices>, Status`)
5. Set up a daily time-driven trigger for the snapshot function.

### Sample data

`sample_data/` contains synthetic CSVs that mirror the expected sheet schema, so the automation can be exercised without live data.

---

## Documentation

- [`docs/PRD.md`](docs/PRD.md) — original product requirements
- [`docs/PRD_detailed.md`](docs/PRD_detailed.md) — detailed requirements

## License

[MIT](LICENSE) — shared as a portfolio piece.
