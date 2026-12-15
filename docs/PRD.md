# Product Requirement Document (PRD)
## Project: End-to-End Automated Shopee App & MT Daily Pricing Tracker System

**Version:** 3.1 (Live Hybrid Operating Edition)  
**Date:** 2026-08-12  
**Target Category:** Skintific Pricing & Competitor Intelligence  
**Primary Goal:** Automate nightly historical archiving (23:30 WIB) & dynamic gap filling, deliver real-time multi-channel price editing and Group SKU synchronization via Web App Portal, and provide Ingestion Webhook endpoints.

---

## 1. Executive Summary & Core Objectives

### 1.1 Context & Problem Statement
To maintain competitive pricing for Skintific products, the pricing team tracks Shopee prices daily against Modern Trade (MT) channels—Watsons, Guardian, Sociolla, and Suggested Retail Price (SRP).

However, two major bottlenecks exist in the legacy workflow:
1. **Desktop vs App Price Discrepancy (Platform Subsidies):** Desktop web scraping or unauthenticated requests only capture base seller prices, missing crucial **Shopee Platform Subsidies** (Voucher Diskon Live, Shopee Video, Flash Sale App, and logged-in user subsidies).
2. **Operational Overhead & Data Continuity Risks:** Manual price checking and manual "Daily Flow" archiving result in high human labor overhead, missing weekend data snapshots, slow spreadsheet performance, and bot-detection blocks when scraping Shopee directly from cloud data centers.

### 1.2 Core Objectives
* **Automated Shopee App Price Capture:** Capture mobile app-level net prices (including platform subsidies and mobile vouchers) automatically using an authenticated Chrome Extension Helper + Mobile API.
* **100% Data Continuity via Nightly Cron Trigger:** Eliminate human dependency by setting a server-side Time-driven Trigger (23:30 WIB) in Google Apps Script to archive daily snapshots automatically.
* **Instant Dashboard & Unique SKU Analytics:** Fix KPI card inflation (Unique SKU undercut calculation) and optimize spreadsheet processing to keep dashboard loading under 2 seconds.
* **Zero-Intervention Daily Operation:** Transition the pricing team's daily role from *manual data entry* to *exception monitoring and one-click approvals*.

### 1.3 Architecture Continuity & Database Strategy
> [!IMPORTANT]
> **Existing Spreadsheet Integration:** This End-to-End System is designed to build directly on top of the **existing active Google Spreadsheet architecture** (`NPD Working`, `NPD Daily`, `NPD Historical`, `NPD Recover`, `NPD Summary Today`, `tracking_product`, `pricing_mt`). 
> 
> * **Zero Migration Cost:** Retains all 38 active SKUs, product segmentations, and historical records (1 Jul 2026 – present) without requiring a new spreadsheet.
> * **Instant Web App Compatibility:** Guarantees 100% seamless compatibility with the existing deployed Web App Portal and Apps Script pipelines.

---

## 2. End-to-End System Architecture

The architecture consists of four tightly integrated layers:
1. **Ingestion Layer (Chrome Extension Helper & Mobile API)**
2. **Storage Layer (Google Sheets Database Engine)**
3. **Backend Controller Layer (Google Apps Script Engine)**
4. **Presentation Layer (Web App Dark Mode Portal)**

```mermaid
graph TD
    subgraph 1. Ingestion Layer (07:00 WIB)
        Ext[Chrome Extension Helper] -->|Mobile UA + Session Cookie| ShopeeAPI[Shopee Mobile PDP API]
        ShopeeAPI -->|Returns App Price + Subsidies| Ext
        Ext -->|POST Batch JSON| GAS_API[Apps Script Webhook Endpoint]
    end

    subgraph 2. Database & Storage Layer
        GAS_API -->|Writes Raw Prices & Timestamp| SheetTrack[(tracking_product)]
        SheetDim[(dim_product)] -->|VLOOKUP Formulas| SheetWork[(NPD Working)]
        SheetMT[(pricing_mt)] -->|Spilled MAP Formulas| SheetWork
        SheetTrack -->|Source Data| SheetWork
    end

    subgraph 3. Backend & Cron Layer (23:30 WIB)
        Cron[Time-driven Cron Trigger] -->|Triggers Nightly Flow| GAS_Core[Apps Script Core Engine]
        GAS_Core -->|Snapshots Values| SheetHist[(NPD Historical)]
        GAS_Core -->|Updates Scorecards| SheetSum[(NPD Summary Today)]
    end

    subgraph 4. Presentation & Analytics Layer
        UI[Web App Dark Mode Portal] <-->|google.script.run| GAS_Core
        UI -->|Update List| CardView[Product Cards & MT Grid]
        UI -->|Movement Tab| MovementView[Delta Sparklines & Trend Charts]
        UI -->|QA Tab| HealthView[Coverage & Data Integrity Checks]
    end
```

---

## 3. End-to-End System Workflows

### 3.1 Workflow A: Morning Shopee App Price Ingestion (07:00 WIB)
```mermaid
sequenceDiagram
    autonumber
    participant Cron as Local Chrome Timer
    participant Ext as Chrome Extension Helper
    participant Shopee as Shopee Mobile API
    participant GAS as Apps Script Webhook
    participant Sheet as tracking_product Sheet

    Cron->>Ext: Trigger morning fetch job (07:00 WIB)
    Ext->>Sheet: Request active SKU list & Shopee URLs
    Sheet-->>Ext: Return list of 38 active SKUs
    loop For each SKU (2s delay to prevent rate limit)
        Ext->>Shopee: GET /api/v4/pdp/get (Mobile UA + Logged-in Session Cookie)
        Shopee-->>Ext: JSON response (item_id, min_price, platform_subsidy, net_price)
    end
    Ext->>GAS: POST /exec (Batch payload with net_app_price, subsidy_amount, timestamp)
    GAS->>Sheet: Batch write prices to pricing_shopee & update last_updated
    GAS-->>Ext: Return success status (200 OK)
```

### 3.2 Workflow B: Nightly Automated Archiving (23:30 WIB)
```mermaid
sequenceDiagram
    autonumber
    participant Trigger as Apps Script Time-Driven Trigger
    participant GAS as NPD Snapshot Engine
    participant Working as NPD Working Sheet
    participant Hist as NPD Historical Sheet
    participant Summary as NPD Summary Today Sheet

    Trigger->>GAS: Execute runNpdDailyFlow_() (23:30 WIB)
    GAS->>Working: Read complete matrix data
    GAS->>Hist: Append row snapshot (Date, SKU, Shopee Price, MT Prices, SRP)
    GAS->>Summary: Recalculate Coverage Scorecards & Channel Positions
    GAS-->>Trigger: Execution completed cleanly
```

---

## 4. Component Requirements & Specifications

### 4.1 Ingestion Component: Chrome Extension Helper

* **Manifest Specification:** Manifest V3 background service worker.
* **Authentication Context:** Uses the browser's active `shopee.co.id` session cookies (`SPC_EC`, `SPC_ST`, `shopee_token`).
* **Header Emulation:**
  * `User-Agent`: `Mozilla/5.0 (Linux; Android 13; SM-G998B) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Mobile Safari/537.36`
  * `X-Shopee-Client-Timezone`: `Asia/Jakarta`
  * `X-Requested-With`: `com.shopee.id`
* **Target Endpoint:** `https://shopee.co.id/api/v4/item/get?itemid={ITEM_ID}&shopid={SHOP_ID}`
* **Net Price Extraction Formula:**
  $$\text{Net App Price} = \text{price\_min} - \text{platform\_subsidy\_amount}$$
* **Payload Structure Sent to Apps Script:**
```json
{
  "action": "batchUpdateShopeePrices",
  "apiKey": "<configured in Script Properties: INGESTION_API_KEY>",
  "data": [
    {
      "sku": "SKINTIFIC-426001",
      "priceShopee": 139000,
      "basePrice": 169000,
      "subsidyAmount": 30000,
      "hasPlatformSubsidy": true,
      "modelId": 99887766,
      "variantName": "30g",
      "lastUpdated": "2026-08-10 07:01:15"
    }
  ]
}
```

#### 4.1.1 Multi-Variant Listing & `model_id` Disambiguation Strategy
When 1 Shopee product listing (PDP) contains multiple size/shade variants (e.g. 30g vs 50g vs Refill), the Extension disambiguates the exact variant price using a 3-tier matching protocol:

1. **`model_id` Direct Matching (Primary Protocol - 100% Precision)**:
   - Shopee PDP API returns an array `item.models[]`. Each variant possesses a unique `model_id`.
   - The system stores `model_id` (or parses `model_id={ID}` from the URL parameter) in `dim_product` / `tracking_product`.
   - Extension filters `item.models` strictly where `model.model_id == targetModelId` to extract the exact variant's `price_min` and `platform_subsidy`.

2. **`variant_keyword` / `Isi` Text Matching (Fallback Protocol)**:
   - If `model_id` is blank, Extension searches `item.models[]` where `model.name` contains the volume/weight keyword (e.g. `"30g"`, `"50g"`, `"30ml"`) from the `Isi (Ml/G)` column.

3. **Single-Pass Multi-SKU Parsing (Performance Optimization)**:
   - When 1 Shopee link hosts $N$ active tracked SKUs, Extension fetches the PDP API **once**, parses all $N$ models from `item.models[]`, and maps prices for all $N$ SKUs in a single payload—reducing API calls by up to 80%.

---

### 4.2 Storage & Database Layer (Google Sheets Schema)

#### A. Sheet: `tracking_product`
Stores master tracking flags and current live Shopee prices.
| Column | Header | Type | Description |
| :--- | :--- | :--- | :--- |
| A | `Type` | String | SKU Grouping (e.g. "Top 15 SKT SKU", "NPD") |
| B | `SKU` | String | Primary Key (e.g. `SKINTIFIC-426001`) |
| C | `link_shopee` | String | Shopee product URL |
| D | `pricing_shopee` | Number | Active net Shopee app price |
| E | `last_updated` | Date/String | Timestamp (`yyyy-MM-dd HH:mm:ss`) |
| F | `track_status` | String | `"yes"`, `"no"`, or status flag |
| G | `price_srp` | Number | Suggested Retail Price (SRP) |
| H | `subsidy_amount` | Number | Platform subsidy discount value |

#### B. Sheet: `NPD Working`
Live workspace joining product catalog, Shopee prices, and MT competitor prices.
* **Columns A–J**: Cell formulas referencing `tracking_product` and `dim_product`.
* **Columns K–P**: Spilled `MAP/LAMBDA` formulas pulling from `pricing_mt` (Watsons, Guardian, Sociolla).
* **Columns Q–V**: Gap and percentage delta calculations.
* **Column W**: Product Image URL from `dim_product`.
* **Column X**: `last_updated` date string.

#### C. Sheet: `NPD Historical`
Permanent historical snapshot ledger. Every row represents a daily snapshot for a SKU.
| Col A | Col B | Col C | Col D | Col E | Col F-J | Col K-P | Col Q-V | Col W | Col X |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `Date` | `Type` | `Group` | `SKU` | `Name` | `Segment, Isi, Status, Link, Shopee Price` | `MT Prices & Sources` | `Gaps & Deltas` | `Image URL` | `Last Updated` |

---

### 4.3 Backend Controller Layer (Google Apps Script)

#### 1. Webhook Endpoint (`doPost`)
Receives ingestion payloads from the Chrome Extension Helper and writes updates in a single batch operation.
```javascript
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    if (payload.apiKey !== INGESTION_API_KEY) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Unauthorized" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    if (payload.action === "batchUpdateShopeePrices") {
      const result = batchUpdateShopeePrices_(payload.data);
      return ContentService.createTextOutput(JSON.stringify({ status: "success", updatedCount: result }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
```

#### 2. Clean Regex Date Parser (`getNpdSummaryStats`)
Extracts full update dates from `NPD Summary Today` row 2 without truncation:
```javascript
let updateDate = "";
if (values[1] && values[1][0]) {
  const match = String(values[1][0]).match(/Update Date:\s*([^|]+)/);
  if (match) updateDate = match[1].trim();
  else updateDate = String(values[1][0]).trim();
}
```

#### 3. Automated Time-Driven Trigger Registration
```javascript
function setupDailyCronTrigger() {
  // Clear existing triggers to avoid duplicates
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === "runDailyFlowFromCron") ScriptApp.deleteTrigger(t);
  });
  
  // Register 23:30 WIB daily trigger
  ScriptApp.newTrigger("runDailyFlowFromCron")
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .nearMinute(30)
    .inTimezone("Asia/Jakarta")
    .create();
}
```

---

### 4.4 Presentation Layer (Web App Dark Mode Portal)

#### 1. Page Views
* **Update List View**: Active pricing operational dashboard. Features search with match highlighting, benchmark toggle (Shopee, Watsons, Guardian, Sociolla, SRP), live MT comparison grid, and group price editing.
* **Movement Analytics Dashboard View**: Historical trend analytics. Features KPI summary cards (Price Up, Price Down, Avg Delta), multi-channel trend line charts (Chart.js), and product movement table with 7-point sparklines.
* **Backend / Data Health View**: System QA tab. Features SKU status filters, missing price alerts, coverage breakdown, and anomaly detection logs.

#### 2. Scorecard #2 Logic (Unique SKU Undercut Calculation)
To prevent KPI card inflation where undercut counts across channels exceed `Total SKU`:
$$\text{Unique Undercut SKUs} = \text{Count of products where } \exists \, c \in \text{TargetChannels} : P_c < P_{\text{Benchmark}}$$

```javascript
const targetChannels = PRICE_BENCHMARKS.filter(ch => ch.key !== benchmark.key);
const uniqueUndercutSkus = allProducts.filter(product => {
  const bPrice = getPriceNumber(product[benchmark.priceField]);
  if (bPrice === "" || bPrice <= 0) return false;
  return targetChannels.some(ch => {
    const tPrice = getPriceNumber(product[ch.priceField]);
    return tPrice !== "" && tPrice > 0 && tPrice < bPrice;
  });
}).length;

document.getElementById("kpi-undercut").innerText = uniqueUndercutSkus;
document.getElementById("kpi-sub-undercut").innerText = `Lebih murah dari benchmark (${totalUndercutCases} kasus)`;
```

---

## 5. Non-Functional Requirements & Safeguards

### 5.1 Performance & Scalability
* **Spreadsheet Execution Limit:** Web App initial load time must remain **< 2.0 seconds** for 100 SKUs.
* **Daily Flow Archiving Time:** Must complete in **< 5.0 seconds** by using batch array operations instead of cell-by-cell loops.
* **Chart.js Render Responsiveness:** Trend modal and sparkline rendering must execute asynchronously without blocking main thread interactions.

### 5.2 Resilience & Anti-Bot Shielding
* **Fallback Session Handling:** If the Chrome Extension session cookie expires, the Extension displays a soft amber status badge in the browser toolbar: `"Shopee Session Expired - Click to Refresh Cookie"`.
* **Rate Limiting:** Ingestion requests insert a random jitter delay (1.5s – 3.0s) between individual SKU fetches to prevent Shopee API rate limit blocks.
* **Spill Formula Healing:** Backend includes `ensureNpdWorkingFormulas_()` to verify and restore array formulas in `NPD Working` if overwritten.

---

## 6. Implementation Roadmap & Verification Plan

### Phase 1: High-Priority Fixes (Completed & Verified)
- [x] Fix regex parsing for `Update Date` in `getNpdSummaryStats()`.
- [x] Fix Undercut KPI scorecard calculation to count Unique SKUs (`uniqueUndercutSkus`).
- [x] Deploy clasp update to production version `@61`.

### Phase 2: Ingestion & Cron Automation (Next Sprint)
- [ ] Implement `setupDailyCronTrigger()` in `NPD Snapshot Daily.js` for 23:30 WIB automated snapshot.
- [ ] Build Chrome Extension Helper (Manifest V3 + background service worker).
- [ ] Add `doPost` webhook endpoint to `NPD Snapshot Daily.js` with secret API key validation.

### Phase 3: Verification & Acceptance Testing
- [ ] **Ingestion Test:** Verify that Chrome Extension fetches Shopee App prices with platform subsidies and updates `tracking_product`.
- [ ] **Cron Archiving Test:** Verify that `runDailyFlowFromCron` runs successfully at 23:30 WIB without manual UI interaction.
- [ ] **Dashboard KPI Test:** Verify that `Undercut SKU` KPI value never exceeds `Total SKU` across all benchmark selections.
