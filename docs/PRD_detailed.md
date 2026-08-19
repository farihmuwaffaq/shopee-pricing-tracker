# Product Requirement Document (PRD)
## Project: Skintific Shopee Pricing Tracker & Movement Analytics Dashboard

---

## 1. Product Overview & Objectives

### 1.1 Context
In e-commerce and retail operations, maintaining pricing competitiveness requires continuous monitoring. For the Skintific category, price changes on Shopee need to be tracked and compared dynamically against retail shelf prices across Modern Trade (MT) channels—namely Watsons, Guardian, and Sociolla.

### 1.2 Objectives
The **Skintific Shopee Pricing Tracker** is a web-based portal integrated directly with Google Sheets. It aims to:
*   Minimize manual data-entry overhead for daily pricing updates.
*   Provide real-time visibility into Shopee price differences relative to our established retail channel prices.
*   Generate interactive historical price trend charts for individual SKUs.
*   Track aggregate price movements (increases, decreases, and average delta) across update cycles.
*   Automate daily data archiving and scorecard calculations with single-click operations.

---

## 2. System Architecture & Database Schema

The system is built on a lightweight, serverless Google Workspace architecture:
*   **Database Layer**: Google Sheets (storing raw catalogs, active trackers, and historical archives).
*   **Backend Application Layer**: Google Apps Script (handling API execution, write-backs, daily archiving pipelines, and spreadsheet schema adjustments).
*   **Frontend User Interface**: HTML5, Vanilla CSS (sleek dark mode design), and Vanilla JavaScript (with Chart.js loaded from CDN).

```mermaid
graph TD
    UI[HTML/JS Web App UI] <-->|google.script.run| GAS[Apps Script Backend]
    GAS <-->|Reads/Writes| Sheet[Google Sheets Database]
    Sheet1[(dim_product)] -->|VLOOKUP Formulas| Sheet3[(NPD Working)]
    Sheet2[(tracking_product)] -->|VLOOKUP Formulas| Sheet3
    Sheet3 -->|Daily Archiving Flow| Sheet4[(NPD Historical)]
    Sheet4 -->|Scorecard Generation| Sheet5[(NPD Summary Today)]
```

### 2.1 Database Sheet Schema Definitions

#### A. Sheet: `tracking_product`
The master catalog of SKUs designated for active tracking.
| Column | Header | Data Type | Formula / Origin | Notes |
| :--- | :--- | :--- | :--- | :--- |
| A | `Type` | String | Input | E.g., "Top 15 SKT SKU", "NPD" |
| B | `SKU` | String | Input | Primary key (E.g., `SKINTIFIC-426001`) |
| C | `link_shopee` | String | Input | URL link to the product on Shopee |
| D | `pricing_shopee` | Number | Input / Written | Current verified price on Shopee |
| E | `last_updated` | Date / String | Written | Format: `yyyy-MM-dd` (set upon edit/verify) |
| F | `track_status` | String | Input | E.g., `"yes"`, `"no"` (used in movement filter) |

#### B. Sheet: `NPD Working`
The active workspace calculating real-time comparisons.
*   **Columns A to J**: Cell-level formulas referencing `tracking_product` and `dim_product`.
*   **Columns K to X**: Spilled array formulas starting in Row 2 using `MAP` and `LAMBDA`.

| Column | Header | Formula (Row 2) | Purpose |
| :--- | :--- | :--- | :--- |
| A | `Date` | `=IF(D2="","",TODAY())` | Auto date tag |
| B | `Type` | `=IFERROR(INDEX(tracking_product!$A:$A, ROW()), "")` | Reference group |
| C | `NPD SKU-GROUP` | `=IF(D2="","",IFERROR(VLOOKUP(D2, dim_product!B:Q, 16, FALSE), ""))` | Brand group |
| D | `NPD SKU` | `=IFERROR(INDEX(tracking_product!$B:$B, ROW()), "")` | SKU code key |
| E | `NPD Name` | `=IF(D2="","",IFERROR(VLOOKUP(D2, dim_product!B:C, 2, FALSE), ""))` | Product name |
| F | `Segment` | `=IF(D2="","",IFERROR(VLOOKUP(D2, dim_product!B:G, 6, FALSE), ""))` | Product category |
| G | `Isi (Ml/G)` | `=IF(D2="","",IFERROR(VLOOKUP(D2, dim_product!B:P, 15, FALSE), ""))` | Weight/volume |
| H | `status_sku` | `=IF(D2="","",IFERROR(VLOOKUP(D2, dim_product!B:H, 7, FALSE), ""))` | Active/discontinued status |
| I | `link_shopee` | `=IFERROR(INDEX(tracking_product!$C:$C, ROW()), "")` | Shopee link |
| J | `pricing_shopee` | `=IFERROR(INDEX(tracking_product!$D:$D, ROW()), "")` | Current Shopee price |
| K | `price_watson` | Spilled `MAP` fetching prices from `pricing_mt` | Watsons price point |
| L | `price_watson_source` | Spilled `MAP` fetching status text from `pricing_mt` | Data source tag |
| M | `price_guardian` | Spilled `MAP` fetching prices from `pricing_mt` | Guardian price point |
| N | `price_guardian_source` | Spilled `MAP` fetching status text from `pricing_mt` | Data source tag |
| O | `price_sociolla` | Spilled `MAP` fetching prices from `pricing_mt` | Sociolla price point |
| P | `price_sociolla_source` | Spilled `MAP` fetching status text from `pricing_mt` | Data source tag |
| Q-V| Gap & % Deltas | Spilled `MAP` formulas comparing `pricing_shopee` vs. MT | Delta calculations |
| W | `Image URL` | `=MAP(D2:D1000, LAMBDA(sku, IF(sku="", "", IFERROR(VLOOKUP(sku, dim_product!B:S, 18, FALSE), ""))))` | Product image URL |
| X | `last_updated` | `=MAP(D2:D1000, LAMBDA(sku, IF(sku="", "", IFERROR(VLOOKUP(sku, tracking_product!B:E, 4, FALSE), ""))))` | Date updated from tracker |

#### C. Sheet: `NPD Historical`
Stores daily archival snapshots of the `NPD Working` data. Row structure mimics `NPD Working` headers (Date, Type, ..., Image URL, last_updated) but stores values only.

#### D. Sheet: `NPD Summary Today`
Aggregates general KPI blocks (Total active SKUs, coverage) and retail channel price position breakdown. Updated via daily archiving macro.

---

## 3. Product & Feature Requirements

### 3.1 Portal View Mode Selection
Users must be able to switch dynamically between the two core pages without reloading the window:
*   **Daily Pricing Tracker**: Focused on verifying, updating, and saving Shopee prices for today.
*   **Movement Analytics Dashboard**: Focused on tracking historical price differentials, increases/decreases, and trend charts.

---

### 3.2 Daily Pricing Tracker Features

#### 3.2.1 Core Product Cards
The list renders cards representing each active SKU.
*   **SKU Display**: The SKU Code (e.g. `SKINTIFIC-426001`) must be styled clearly above the product name.
*   **Badges**: Segment tags (e.g., `Face Cream`), product size (e.g., `50g`), group, and a progress indicator badge (`✅ Terupdate` or `⏳ Belum Diupdate`).
*   **Verified Status Style**: Cards that have been updated/verified today display a green-tinted border (`.card-updated`) and a completed badge, while unverified cards display a neutral pending border (`.card-pending`).

#### 3.2.2 Live MT Retail Pricing Grid
Directly on each card, display the prices of the product in our retail channels side-by-side:
*   Columns: **Watson**, **Guardian**, and **Sociolla**.
*   **Color Highlighting**: The cheapest price among the three channels must automatically highlight in green (`.comp-price.cheapest`). The most expensive must highlight in red (`.comp-price.most-expensive`). If no price exists, display `-` (`.comp-price.not-available`).

#### 3.2.3 Inline Pricing Update & Verification
*   **Price Input**: Number input field allowing direct pricing entries.
*   **Auto-Update on Change**: Tab-out or input focus loss triggers the backend `updateShopeePriceForGroup()` API to save the price to Google Sheets.
*   **Group Synchronization**: If a product belongs to a SKU-GROUP (e.g., `SKINTIFIC-426XXX`), entering a price on one card will dynamically update the Shopee price and verified status across all other cards in the same group.
*   **One-Click Verify Button (✓)**: Located beside the input. If the Shopee price has not changed, the user clicks the checkmark button to mark the item as verified today, setting its update date to today.

#### 3.2.4 Real-time Progress Tracking Indicator
*   A dedicated progress widget must sit directly below the filter tabs.
*   Displays a horizontal progress bar with gradient color transitions.
*   Outputs dynamic stats text: `X dari Y SKU Terupdate` along with a status icon (`⏳ Berjalan` or `✅ Lengkap` at 100% completion).
*   Updates instantly upon inline changes or verification clicks.

#### 3.2.5 Instant Clear & Match Highlighting
*   **Search Input**: Dynamic filter for SKU, product name, or SKU-GROUP.
*   **Clear Button (✖)**: Renders inside the search bar when text is present. Clicking clears the search term.
*   **Highlight Match**: Substrings matching the search query inside the SKU or product name must be wrapped dynamically in `.highlight-match` spans (soft amber background) for rapid visual scanning.

---

### 3.3 Details Modal & Price Trend Analysis

*   **Modal Activation**: Clicking on the product name, SKU, or image container triggers the detail modal.
*   **Competitor Breakdown**: Displays Watsons, Guardian, and Sociolla prices alongside their corresponding source tags from `pricing_mt`.
*   **Historical Trend Chart (Chart.js)**:
    *   Calls the backend endpoint `getProductPriceHistory(sku)`.
    *   Extracts Shopee price logs for that SKU from the `NPD Historical` database.
    *   Renders a smooth animated line chart (tension 0.3, green stroke, semi-transparent fill) showcasing the last 7 update points.
*   **Date Normalization (checkIsUpdatedToday)**: Supports standard `YYYY-MM-DD` strings, full ISO strings, and Google Sheets date serial codes (such as `46221`), translating them seamlessly.

---

### 3.4 Movement Analytics Dashboard (Page Movement)

*   **KPI Summary Grid**:
    *   **Price Up Count**: Number of SKUs whose Shopee price increased compared to the previous update point.
    *   **Price Down Count**: Number of SKUs whose Shopee price decreased compared to the previous update point.
    *   **Average Delta (%)**: The weighted average difference percentage between Shopee and the MT channels.
*   **Aggregate Trend Chart**: Shows the historical average Shopee price versus the overall coverage index across daily snap points.
*   **Product Movement Table**:
    *   Columns: SKU, Product Name, Groups, Segment, Previous Price, Latest Price, Latest Delta (Rp/%), and 7-Point Sparklines.
    *   **Delta Formatting**: Formatted with sign prefixes (e.g. `+Rp 5.000 (+4.2%)` in red for price increases, `-Rp 3.000 (-2.5%)` in green for price drops).
    *   **Sorting Controls**: Interactive dropdown to sort product rows by "Largest Delta (Up)", "Largest Delta (Down)", "Latest Price (High-to-Low)", etc.
    *   **Search**: Independent search filter filtering the movement rows by name or SKU.

---

### 3.5 Daily Flow Automation

*   **Footer Action Button**: Prominent sticky button at the bottom of the page: `"Jalankan Daily Flow"`.
*   **Disabled State**: The button remains disabled until at least one product price has been loaded or verified.
*   **Confirmation Flow**: Clicking prompts a confirmation modal detailing the archiving steps:
    1.  Snapshots current `NPD Working` data values to `NPD Historical`.
    2.  Calculates and updates scorecards and channel positions inside the `NPD Summary Today` sheet.
    3.  Refreshes the live dashboard layout.
*   **Loading state**: Displays a fullscreen loader with state text (`"Menjalankan Daily Flow..."`) and spinner, transitioning to a green success checkmark upon completion.

---

## 4. Backend Operations (Apps Script Controller)

The Apps Script code handles sheet reading, updates, and configuration checks.

```javascript
/**
 * Fetches the historical Shopee price points for a specific SKU from NPD Historical.
 */
function getProductPriceHistory(sku) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const histSheet = ss.getSheetByName("NPD Historical");
  if (!histSheet) return [];
  
  const lastRow = histSheet.getLastRow();
  if (lastRow < 2) return [];
  
  const dates = histSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const skus = histSheet.getRange(2, 4, lastRow - 1, 1).getValues();
  const prices = histSheet.getRange(2, 10, lastRow - 1, 1).getValues();
  
  const normSku = normalizeSkuKey_(sku);
  const history = [];
  
  for (let i = 0; i < skus.length; i++) {
    if (normalizeSkuKey_(skus[i][0]) === normSku) {
      let dateVal = dates[i][0];
      let dateStr = "";
      if (dateVal instanceof Date) {
        dateStr = Utilities.formatDate(dateVal, "Asia/Jakarta", "dd MMM");
      } else {
        dateStr = String(dateVal).trim();
      }
      const priceVal = Number(prices[i][0]);
      if (!isNaN(priceVal) && priceVal > 0) {
        history.push({ date: dateStr, price: priceVal });
      }
    }
  }
  return history.slice(-7);
}
```

---

## 5. Non-Functional Requirements

### 5.1 Performance (Instant Loads)
*   **No Multi-Sheet Scanning**: The backend must never load heavy raw databases (like `dim_product` with 3,600+ rows or `pricing_mt`) into Google Apps Script memory during page load.
*   **VLOOKUP Offloading**: All relational data matching (image URLs, competitor prices, update dates) must be performed at the spreadsheet level using array formulas. The Web App must only query the `NPD Working` sheet, completing executions in under 500 milliseconds.

### 5.2 Timezone Accuracy
*   All dates and log timestamps written to the database or processed by the frontend must use the **Asia/Jakarta** (WIB) timezone, aligning to `YYYY-MM-DD` formatting.

### 5.3 High Availability & Fallback
*   If a competitor retail price is missing or not listed, the calculations must handle `NaN`, empty values, or strings (like `NOT LISTED` or `ON CHECK`) gracefully without crashing the UI list renderers.
