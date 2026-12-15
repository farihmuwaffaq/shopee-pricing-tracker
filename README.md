# Shopee Pricing Tracker — NPD Price Automation

An internal **Google Apps Script** tool built for **Skintific** to automate **New Product Development (NPD) price tracking** across online and offline channels. It snapshots daily prices per SKU/channel, tracks products against their target SRP, and renders a dashboard so the commercial team can spot pricing gaps without manual data entry.

> This repository is a **sanitized showcase** of the original internal project. Live spreadsheet data has been removed, and the bundled CSVs under `sample_data/` and `data/` are synthetic. Brand and channel names are kept for context.

---

## What it does

- **Daily price snapshot** — captures each SKU's price per channel (Shopee, Watsons, Guardian, Sociolla, GT) into a historical store every day.
- **NPD daily board** — pivots the historical data into a per-SKU × per-date price matrix so trends and drops are visible at a glance.
- **Multi-channel comparison** — surfaces online (Shopee) vs. offline (Watsons / Guardian / Sociolla) prices and computes offline averages vs. target SRP.
- **Product tracking** — keeps a registry of tracked products with brand, category, launch date, and target SRP, flagging status.
- **Web dashboard** — an Apps Script `HtmlService` UI (styled SPA) to browse the latest pricing without opening the spreadsheet.
- **Offline pricing analytics (Python)** — the same business rules (price gap vs Shopee, SRP compliance, anomaly detection, missing SKUs) run locally over the CSV schemas, with tests and a Streamlit dashboard.

---

## Files

| Path | Role |
|------|------|
| `NPD Snapshot Daily.js` | Daily trigger: snapshot prices, build summaries, webhook endpoint |
| `NPD Daily.js` | Builds the per-SKU × per-date price matrix board |
| `NPD Recover.js` | Backfill / repair utilities for missing snapshots |
| `NPD Utils.js` | Shared helpers (number parsing, averaging, mapping) |
| `Index.html` / `JavaScript.html` / `Stylesheet.html` | Apps Script SPA shell, logic, design tokens |
| `appsscript.json` | Apps Script manifest |
| `docs/SECURITY.md` | Webhook key setup + rotation procedure |
| `analytics/pricing_analytics.py` | Offline pricing rules (gap, SRP, anomalies, missing SKU) |
| `analytics/generate_demo_dataset.py` | Deterministic synthetic demo dataset (24 SKUs × 5 channels × 60 days) |
| `dashboard/app.py` | Streamlit dashboard over the analytics module |
| `data/npd_daily_demo.csv`, `data/tracking_product_demo.csv` | Generated synthetic demo data |
| `tests/test-ingestion-security.js` | Mocked-Apps-Script auth tests for `doPost` |
| `analytics/test_pricing_analytics.py` | pytest suite for pricing rules |

---

## Tech stack

- **Platform:** Google Apps Script (V8), `SpreadsheetApp`, `HtmlService`
- **Store:** Google Sheets (historical price store + tracking registry)
- **Frontend:** vanilla JS SPA with custom design tokens
- **Local analytics:** Python 3.11+, pandas, Streamlit, Plotly, pytest; Node.js for the webhook tests

---

## Running it yourself

### Apps Script deployment

1. Install [clasp](https://github.com/google/clasp) and `clasp login`.
2. Create a container-bound or standalone Apps Script project, then add a local `.clasp.json`:
   ```json
   { "scriptId": "YOUR_SCRIPT_ID", "rootDir": "." }
   ```
3. Push: `clasp push --force`
4. Create the spreadsheet tabs the scripts expect (a historical store + a tracking registry). Use the sample CSVs in `sample_data/` as the schema:
   - `npd_daily_sample.csv` — per-SKU × per-date price board (`Channel, SKU, NPD Name, Segment, Isi (Ml/G), status_sku, <dates...>`)
   - `tracking_product_sample.csv` — product registry (`SKU, Product Name, Brand, Category, Launch Date, Target SRP, <channel prices>, Status`)
5. **Configure the webhook key** in Project Settings → Script Properties → `INGESTION_API_KEY` (see [`docs/SECURITY.md`](docs/SECURITY.md)). The webhook fails closed when it is missing.
6. Set up a daily time-driven trigger for the snapshot function.

### Local analytics + dashboard (synthetic demo)

```bash
python analytics/generate_demo_dataset.py
streamlit run dashboard/app.py
```

### Tests

```bash
node tests/test-ingestion-security.js
python -m pytest analytics/test_pricing_analytics.py -q
```

---

## Definitions and thresholds

- **Latest snapshot**: most recent valid date per channel + SKU (duplicate rows collapse to the latest; invalid dates are dropped).
- **Price gap vs Shopee**: offline channel price - Shopee price, absolute and as % of Shopee price.
- **SRP deviation**: `(price - Target SRP) / Target SRP`. Status is an *observed price comparison* (`within` when |deviation| <= 2%, else `below`/`above`), not a regulatory or contractual compliance judgment.
- **Anomaly rules** (`ANOMALY_RULES` in `analytics/pricing_analytics.py`): negative price; missing/non-positive Shopee benchmark; channel price 0 or missing; extreme low vs Shopee (`gap_pct <= -0.70`); potential missing zero (`price < 30,000` while Shopee `>= 75,000`).
- **Data freshness**: latest valid snapshot date and age in days (`data_freshness`).

The pytest suite covers missing config/invalid auth (via the Node mock harness), duplicate observations, invalid timestamps, missing/negative/zero prices, anomaly threshold boundaries, snapshot rerun idempotency, and dashboard data loading.

## Security notes

- The ingestion webhook (`doPost`) no longer contains hardcoded keys. It reads `INGESTION_API_KEY` from Apps Script Script Properties and rejects all requests when the key is not configured. If any key value from an earlier revision was ever deployed, rotate it (steps in `docs/SECURITY.md`).
- `.gitignore` excludes `*_live.csv`, `[BU1]*.csv`, and `.clasp.json`.

---

## Documentation

- [`docs/PRD.md`](docs/PRD.md) — original product requirements
- [`docs/PRD_detailed.md`](docs/PRD_detailed.md) — detailed requirements
- [`docs/SECURITY.md`](docs/SECURITY.md) — ingestion key setup, rotation, tests

## License

[MIT](LICENSE) — shared as a portfolio piece.
