// =============================================================================
// NPD RECOVER — Restore data from recover_npd_daily sheet
// into NPD Historical and NPD Daily.
//
// recover_npd_daily structure:
//   Col A : Channel (Online Shopee | Watson | Guardian | Sociolla | GT | AVG MT)
//   Col B : SKU
//   Col C : NPD Name
//   Col D : Segment
//   Col E+: one or more date columns (header = date value)
//
// Note on channels:
//   - "GT" is the real General Trade channel. There is no data source for
//     it yet, so rows with channel "GT" simply won't appear in
//     recover_npd_daily until that data exists — the code below is already
//     wired to handle it once it does.
//   - "AVG MT" (previously "AVG GT") is the calculated average of Watson +
//     Guardian + Sociolla. Like before, AVG rows are skipped on read (they
//     are recalculated, not restored) and recalculated on write to NPD Daily.
//
// What this script does:
//   1. Reads all date columns from recover_npd_daily
//   2. For each date:
//      a. Restores to NPD Historical:
//         - 1 row per SKU, price columns filled from channel rows
//         - Type / NPD SKU-GROUP / status_sku / link_shopee looked up
//           from existing historical rows for the same SKU
//         - Gap + % columns calculated from prices
//         - Existing rows for that date+SKU are SKIPPED (no overwrite)
//         - Historical is re-sorted by Date (ascending) after insert
//      b. Restores to NPD Daily:
//         - Inserts date column in chronological order if not present
//         - Fills prices per channel; AVG MT recalculated
// =============================================================================

const NPD_RECOVER_CONFIG = {
  recoverSheetName:  "recover_npd_daily",
  historySheetName:  "NPD Historical",
  dailySheetName:    "NPD Daily",
  timezone:          "Asia/Jakarta",

  recoverFixedCols:  4,   // Channel, SKU, NPD Name, Segment
  firstDateCol:      5,   // date columns start at col E (1-indexed)

  channelOnlineShopee: "ONLINE SHOPEE",
  channelWatson:       "WATSON",
  channelGuardian:     "GUARDIAN",
  channelSociolla:     "SOCIOLLA",
  channelGT:           "GT",       // real General Trade channel — no source yet, wired for later
  channelAvgGT:        "AVG MT",   // calculated average of Watson/Guardian/Sociolla (renamed from "AVG GT")

  dailyFixedCols:    4,
  dailyFirstDateCol: 5,
};

// =============================================================================
// MENU ENTRY POINT
// =============================================================================

function restoreNpdFromRecover() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = NPD_RECOVER_CONFIG;

  const recoverSheet = ss.getSheetByName(cfg.recoverSheetName);
  const historySheet = ss.getSheetByName(cfg.historySheetName);
  const dailySheet   = ss.getSheetByName(cfg.dailySheetName);

  if (!recoverSheet) throw new Error("Sheet not found: " + cfg.recoverSheetName);
  if (!historySheet) throw new Error("Sheet not found: " + cfg.historySheetName);
  if (!dailySheet)   throw new Error("Sheet not found: " + cfg.dailySheetName);

  // ---------- read recover sheet ----------
  const recoverLastRow = recoverSheet.getLastRow();
  const recoverLastCol = recoverSheet.getLastColumn();

  if (recoverLastRow < 2 || recoverLastCol < cfg.firstDateCol) {
    SpreadsheetApp.getUi().alert("No data found in " + cfg.recoverSheetName + ".");
    return;
  }

  const recoverAll    = recoverSheet.getRange(1, 1, recoverLastRow, recoverLastCol).getValues();
  const recoverHeader = recoverAll[0];
  const recoverData   = recoverAll.slice(1);

  // ---------- find date columns ----------
  const dateCols = [];
  for (let c = cfg.firstDateCol - 1; c < recoverHeader.length; c++) {
    const dateObj = npdRecoverParseDate_(recoverHeader[c]);
    if (!dateObj) continue;
    dateCols.push({
      colIndex: c,
      dateObj:  dateObj,
      dateKey:  npdRecoverDateKey_(dateObj, cfg.timezone)
    });
  }

  if (dateCols.length === 0) {
    SpreadsheetApp.getUi().alert("No valid date columns found in " + cfg.recoverSheetName + ".");
    return;
  }

  // ---------- build SKU data map from recover ----------
  // sku → { name, segment, dates: { dateKey → { shopee, watson, guardian, sociolla, gt } } }
  const skuMap   = new Map();
  const skuOrder = [];

  recoverData.forEach(row => {
    const channel = npdRecoverNormalizeChannel_(row[0]);
    const sku     = npdRecoverNormalizeSku_(row[1]);
    const name    = String(row[2] || "").trim();
    const segment = String(row[3] || "").trim();

    if (!sku || channel === cfg.channelAvgGT) return; // AVG MT is calculated, never restored directly

    if (!skuMap.has(sku)) {
      skuMap.set(sku, { name, segment, dates: {} });
      skuOrder.push(sku);
    }

    const skuData = skuMap.get(sku);
    if (!skuData.name    && name)    skuData.name    = name;
    if (!skuData.segment && segment) skuData.segment = segment;

    dateCols.forEach(dc => {
      if (!skuData.dates[dc.dateKey]) {
        skuData.dates[dc.dateKey] = { shopee: "", watson: "", guardian: "", sociolla: "", gt: "" };
      }
      const price = npdRecoverToNumber_(row[dc.colIndex]);
      if (channel === cfg.channelOnlineShopee) skuData.dates[dc.dateKey].shopee   = price;
      if (channel === cfg.channelWatson)        skuData.dates[dc.dateKey].watson   = price;
      if (channel === cfg.channelGuardian)      skuData.dates[dc.dateKey].guardian = price;
      if (channel === cfg.channelSociolla)      skuData.dates[dc.dateKey].sociolla = price;
      if (channel === cfg.channelGT)            skuData.dates[dc.dateKey].gt       = price; // no source yet, but wired for later
    });
  });

  if (skuMap.size === 0) {
    SpreadsheetApp.getUi().alert("No valid SKU data found in " + cfg.recoverSheetName + ".");
    return;
  }

  // ---------- restore ----------
  const histResult  = npdRecoverRestoreToHistory_(historySheet, skuMap, dateCols, cfg.timezone);
  const dailyResult = npdRecoverRestoreToDaily_(dailySheet, skuMap, skuOrder, dateCols, cfg);

  SpreadsheetApp.getUi().alert(
    "✅ Recover restore complete.\n\n" +
    "Dates restored    : " + dateCols.map(dc => dc.dateKey).join(", ") + "\n" +
    "SKUs processed    : " + skuMap.size + "\n\n" +
    "NPD Historical\n" +
    "  Rows inserted   : " + histResult.inserted + "\n" +
    "  Rows skipped    : " + histResult.skipped  + " (already exist)\n" +
    "  Sheet re-sorted : by Date ascending\n\n" +
    "NPD Daily\n" +
    "  Date cols       : " + dailyResult.dateCols + "\n" +
    "  Cells filled    : " + dailyResult.filled
  );
}

// =============================================================================
// RESTORE → NPD HISTORICAL
// =============================================================================

function npdRecoverRestoreToHistory_(sheet, skuMap, dateCols, timezone) {
  const info     = npdRecoverGetHeaderInfo_(sheet);
  const colCount = info.colCount;
  if (colCount < 1) throw new Error("NPD Historical has no headers.");

  const lastRow = sheet.getLastRow();

  // ---------- build lookup map from existing historical rows ----------
  // sku → { type, group, statusSku, linkShopee }
  const skuMetaMap = new Map();

  // Also build existing date+sku set to avoid duplicates
  const existingSet = new Set();

  const dateIdx      = npdRecoverHeaderIndex_(info.headerMap, ["Date"]);
  const skuIdx       = npdRecoverHeaderIndex_(info.headerMap, ["NPD SKU", "SKU"]);
  const typeIdx      = npdRecoverHeaderIndex_(info.headerMap, ["Type"]);
  const groupIdx     = npdRecoverHeaderIndex_(info.headerMap, ["NPD SKU-GROUP", "NPD SKU GROUP"]);
  const statusIdx    = npdRecoverHeaderIndex_(info.headerMap, ["status_sku", "SKU Status", "Product Status"]);
  const linkIdx      = npdRecoverHeaderIndex_(info.headerMap, ["link_shopee", "Shopee Link"]);
  const nameIdx      = npdRecoverHeaderIndex_(info.headerMap, ["NPD Name", "Name"]);
  const segmentIdx   = npdRecoverHeaderIndex_(info.headerMap, ["Segment"]);
  const isiIdx       = npdRecoverHeaderIndex_(info.headerMap, ["Isi (Ml/G)", "Isi"]);
  const shopeeIdx    = npdRecoverHeaderIndex_(info.headerMap, ["price_shopee", "pricing_shopee"]);
  const watsonIdx    = npdRecoverHeaderIndex_(info.headerMap, ["price_watson"]);
  const guardianIdx  = npdRecoverHeaderIndex_(info.headerMap, ["price_guardian"]);
  const sociollaIdx  = npdRecoverHeaderIndex_(info.headerMap, ["price_sociolla"]);
  const gtIdx        = npdRecoverHeaderIndex_(info.headerMap, ["price_gt"]); // may not exist yet — that's fine
  const gapWatIdx    = npdRecoverHeaderIndex_(info.headerMap, ["shopee_vs_watson"]);
  const pctWatIdx    = npdRecoverHeaderIndex_(info.headerMap, ["percentage_watson"]);
  const gapGuaIdx    = npdRecoverHeaderIndex_(info.headerMap, ["shopee_vs_guardian"]);
  const pctGuaIdx    = npdRecoverHeaderIndex_(info.headerMap, ["percentage_guardian"]);
  const gapSocIdx    = npdRecoverHeaderIndex_(info.headerMap, ["shopee_vs_sociolla"]);
  const pctSocIdx    = npdRecoverHeaderIndex_(info.headerMap, ["percentage_sociolla"]);

  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, colCount).getValues().forEach(row => {
      const rowDateObj = npdRecoverParseDate_(row[dateIdx]);
      const rowSku     = npdRecoverNormalizeSku_(row[skuIdx]);
      if (rowDateObj && rowSku) {
        existingSet.add(npdRecoverDateKey_(rowDateObj, timezone) + "|" + rowSku);
      }

      // collect meta — keep first non-empty value found per SKU
      if (rowSku && !skuMetaMap.has(rowSku)) {
        skuMetaMap.set(rowSku, {
          type:      typeIdx   >= 0 ? String(row[typeIdx]   || "").trim() : "",
          group:     groupIdx  >= 0 ? String(row[groupIdx]  || "").trim() : "",
          statusSku: statusIdx >= 0 ? String(row[statusIdx] || "").trim() : "",
          linkShopee:linkIdx   >= 0 ? String(row[linkIdx]   || "").trim() : "",
          name:      nameIdx   >= 0 ? String(row[nameIdx]   || "").trim() : "",
          segment:   segmentIdx// wait, where is isi?
            >= 0 ? String(row[segmentIdx]|| "").trim() : "",
          isi:       isiIdx    >= 0 ? String(row[isiIdx]    || "").trim() : ""
        });
      } else if (rowSku && skuMetaMap.has(rowSku)) {
        // Fill in any blanks from subsequent rows
        const m = skuMetaMap.get(rowSku);
        if (!m.type      && typeIdx   >= 0) m.type      = String(row[typeIdx]   || "").trim();
        if (!m.group     && groupIdx  >= 0) m.group     = String(row[groupIdx]  || "").trim();
        if (!m.statusSku && statusIdx >= 0) m.statusSku = String(row[statusIdx] || "").trim();
        if (!m.linkShopee&& linkIdx   >= 0) m.linkShopee= String(row[linkIdx]   || "").trim();
        if (!m.name      && nameIdx   >= 0) m.name      = String(row[nameIdx]   || "").trim();
        if (!m.segment   && segmentIdx>= 0) m.segment   = String(row[segmentIdx]|| "").trim();
        if (!m.isi       && isiIdx    >= 0) m.isi       = String(row[isiIdx]    || "").trim();
      }
    });
  }

  // ---------- build rows to insert ----------
  const newRows = [];
  let inserted  = 0;
  let skipped   = 0;

  dateCols.forEach(dc => {
    skuMap.forEach((skuData, sku) => {
      const key = dc.dateKey + "|" + sku;
      if (existingSet.has(key)) { skipped++; return; }

      const prices = skuData.dates[dc.dateKey] || { shopee: "", watson: "", guardian: "", sociolla: "", gt: "" };
      const meta   = skuMetaMap.get(sku) || {};

      // Calculate gaps & percentages
      const shopee   = typeof prices.shopee   === "number" ? prices.shopee   : "";
      const watson   = typeof prices.watson   === "number" ? prices.watson   : "";
      const guardian = typeof prices.guardian === "number" ? prices.guardian : "";
      const sociolla = typeof prices.sociolla === "number" ? prices.sociolla : "";
      const gt       = typeof prices.gt       === "number" ? prices.gt       : ""; // "" today — no source yet

      const calcGap = (ch) =>
        shopee !== "" && ch !== "" ? ch - shopee : "";
      const calcPct = (ch) =>
        shopee !== "" && ch !== "" && shopee !== 0 ? (ch - shopee) / shopee : "";

      const gapWat = calcGap(watson);
      const pctWat = calcPct(watson);
      const gapGua = calcGap(guardian);
      const pctGua = calcPct(guardian);
      const gapSoc = calcGap(sociolla);
      const pctSoc = calcPct(sociolla);

      const newRow = new Array(colCount).fill("");

      npdRecoverSetByHeader_(newRow, info.headerMap, ["Date"],                           dc.dateObj);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["Type"],                           meta.type      || "");
      npdRecoverSetByHeader_(newRow, info.headerMap, ["NPD SKU-GROUP","NPD SKU GROUP"],  meta.group     || "");
      npdRecoverSetByHeader_(newRow, info.headerMap, ["NPD SKU","SKU"],                  sku);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["NPD Name","Name"],                meta.name      || skuData.name);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["Segment"],                        meta.segment   || skuData.segment);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["Isi (Ml/G)", "Isi"],              meta.isi       || "");
      npdRecoverSetByHeader_(newRow, info.headerMap, ["status_sku","SKU Status"],        meta.statusSku || "");
      npdRecoverSetByHeader_(newRow, info.headerMap, ["link_shopee","Shopee Link"],      meta.linkShopee|| "");
      npdRecoverSetByHeader_(newRow, info.headerMap, ["price_shopee","pricing_shopee"],  shopee);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["price_watson"],                   watson);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["price_guardian"],                 guardian);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["price_sociolla"],                 sociolla);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["price_gt"],                       gt); // no-op today if column doesn't exist yet
      npdRecoverSetByHeader_(newRow, info.headerMap, ["shopee_vs_watson"],               gapWat);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["percentage_watson"],              pctWat);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["shopee_vs_guardian"],             gapGua);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["percentage_guardian"],            pctGua);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["shopee_vs_sociolla"],             gapSoc);
      npdRecoverSetByHeader_(newRow, info.headerMap, ["percentage_sociolla"],            pctSoc);

      newRows.push(newRow);
      existingSet.add(key);
      inserted++;
    });
  });

  // ---------- append new rows ----------
  if (newRows.length > 0) {
    const appendAt = sheet.getLastRow() + 1;
    sheet.getRange(appendAt, 1, newRows.length, colCount).setValues(newRows);

    // Format price columns
    const priceHeaders = [
      "price_shopee","pricing_shopee",
      "price_watson","price_guardian","price_sociolla","price_gt",
      "shopee_vs_watson","shopee_vs_guardian","shopee_vs_sociolla"
    ];
    priceHeaders.forEach(h => {
      const idx = npdRecoverHeaderIndex_(info.headerMap, [h]);
      if (idx >= 0) {
        sheet.getRange(appendAt, idx + 1, newRows.length, 1).setNumberFormat("#,##0");
      }
    });

    const pctHeaders = ["percentage_watson","percentage_guardian","percentage_sociolla"];
    pctHeaders.forEach(h => {
      const idx = npdRecoverHeaderIndex_(info.headerMap, [h]);
      if (idx >= 0) {
        sheet.getRange(appendAt, idx + 1, newRows.length, 1).setNumberFormat("0.00%");
      }
    });

    if (dateIdx >= 0) {
      sheet.getRange(appendAt, dateIdx + 1, newRows.length, 1).setNumberFormat("m/d/yyyy");
    }
  }

  // ---------- sort entire sheet by Date ascending ----------
  npdRecoverSortHistoryByDate_(sheet, info, dateIdx);

  return { inserted, skipped };
}

// =============================================================================
// SORT HISTORICAL BY DATE
// =============================================================================

function npdRecoverSortHistoryByDate_(sheet, info, dateIdx) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3 || dateIdx < 0) return;

  // Remove filter before sort
  const filter = sheet.getFilter();
  if (filter) filter.remove();

  sheet.getRange(2, 1, lastRow - 1, info.colCount)
    .sort({ column: dateIdx + 1, ascending: true });

  // Re-apply filter
  sheet.getRange(1, 1, lastRow, info.colCount).createFilter();
}

// =============================================================================
// RESTORE → NPD DAILY
// =============================================================================

function npdRecoverRestoreToDaily_(sheet, skuMap, skuOrder, dateCols, cfg) {
  const filter = sheet.getFilter();
  if (filter) filter.remove();

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error("NPD Daily has no data rows.");

  // Ensure all date columns exist (insert chronologically)
  const targetColMap = new Map();
  dateCols.forEach(dc => {
    const col = npdRecoverEnsureDailyDateCol_(
      sheet, dc.dateObj, dc.dateKey, cfg.timezone, cfg.dailyFirstDateCol
    );
    targetColMap.set(dc.dateKey, col);
  });

  const newLastRow = sheet.getLastRow();
  const newLastCol = sheet.getLastColumn();
  const dailyKeys  = sheet.getRange(2, 1, newLastRow - 1, 2).getValues();

  let totalFilled = 0;

  targetColMap.forEach((targetCol, dateKey) => {
    const colValues = sheet.getRange(2, targetCol, newLastRow - 1, 1).getValues();

    dailyKeys.forEach((keyRow, i) => {
      const channel = npdRecoverNormalizeChannel_(keyRow[0]);
      const sku     = npdRecoverNormalizeSku_(keyRow[1]);
      if (!sku || !channel) return;

      const skuData = skuMap.get(sku);
      if (!skuData) return;

      const prices = skuData.dates[dateKey];
      if (!prices) return;

      let price = "";
      if      (channel === cfg.channelOnlineShopee) price = prices.shopee;
      else if (channel === cfg.channelWatson)        price = prices.watson;
      else if (channel === cfg.channelGuardian)      price = prices.guardian;
      else if (channel === cfg.channelSociolla)      price = prices.sociolla;
      else if (channel === cfg.channelGT)            price = prices.gt; // "" today — no source yet, wired for later
      else if (channel === cfg.channelAvgGT) {
        const vals = [prices.watson, prices.guardian, prices.sociolla]
          .filter(v => typeof v === "number" && !isNaN(v) && v > 0);
        price = vals.length === 0 ? "" : vals.reduce((s, v) => s + v, 0) / vals.length;
      }

      colValues[i][0] = price;
      if (price !== "") totalFilled++;
    });

    sheet.getRange(2, targetCol, newLastRow - 1, 1)
      .setValues(colValues)
      .setNumberFormat("#,##0")
      .setHorizontalAlignment("right");
  });

  // Re-apply filter
  sheet.getRange(1, 1, newLastRow, newLastCol).createFilter();

  return { dateCols: dateCols.length, filled: totalFilled };
}

// =============================================================================
// ENSURE DATE COLUMN EXISTS IN NPD DAILY
// =============================================================================

function npdRecoverEnsureDailyDateCol_(sheet, dateObj, dateKey, timezone, firstDateCol) {
  const lastRow = sheet.getLastRow();
  let lastCol   = sheet.getLastColumn();
  const header  = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  // Already exists?
  for (let c = firstDateCol - 1; c < header.length; c++) {
    const hDate = npdRecoverParseDate_(header[c]);
    if (hDate && npdRecoverDateKey_(hDate, timezone) === dateKey) return c + 1;
  }

  // Find chronological insertion point
  let insertAt = lastCol + 1;
  for (let c = firstDateCol - 1; c < header.length; c++) {
    const hDate = npdRecoverParseDate_(header[c]);
    if (hDate && npdRecoverDateKey_(hDate, timezone) > dateKey) {
      insertAt = c + 1;
      break;
    }
  }

  if (insertAt <= lastCol) {
    sheet.insertColumnBefore(insertAt);
  } else {
    sheet.insertColumnAfter(lastCol);
    insertAt = lastCol + 1;
  }

  // Copy format from adjacent column
  const sourceCol = insertAt < sheet.getLastColumn() ? insertAt + 1 : insertAt - 1;
  if (sourceCol >= 1 && sourceCol !== insertAt) {
    sheet.getRange(1, sourceCol, lastRow, 1)
      .copyTo(sheet.getRange(1, insertAt, lastRow, 1), { formatOnly: true });
  }

  // Write header
  sheet.getRange(1, insertAt)
    .setValue(dateObj)
    .setNumberFormat("d mmm yy")
    .setFontFamily("Arial")
    .setFontWeight("bold")
    .setFontSize(10)
    .setFontColor("#FFFFFF")
    .setBackground("#1B4332")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setColumnWidth(insertAt, 115);

  return insertAt;
}

// =============================================================================
// HEADER UTILITIES
// =============================================================================

function npdRecoverGetHeaderInfo_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return { headers: [], headerMap: {}, colCount: 0 };

  const rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let colCount     = rawHeaders.length;
  while (colCount > 0 && String(rawHeaders[colCount - 1]).trim() === "") colCount--;

  const headers   = rawHeaders.slice(0, colCount);
  const headerMap = {};
  headers.forEach((h, i) => {
    const key = npdRecoverNormalizeHeaderKey_(h);
    if (key !== "" && headerMap[key] === undefined) headerMap[key] = i;
  });
  return { headers, headerMap, colCount };
}

function npdRecoverHeaderIndex_(headerMap, names) {
  for (const name of names) {
    const key = npdRecoverNormalizeHeaderKey_(name);
    if (headerMap[key] !== undefined) return headerMap[key];
  }
  return -1;
}

function npdRecoverSetByHeader_(row, headerMap, names, value) {
  const idx = npdRecoverHeaderIndex_(headerMap, names);
  if (idx >= 0) row[idx] = value;
}

// =============================================================================
// NORMALIZATION & TYPE UTILITIES
// =============================================================================

function npdRecoverNormalizeHeaderKey_(value) { return normalizeHeaderKey_(value); }
function npdRecoverNormalizeSku_(value) { return normalizeSkuKey_(value); }

function npdRecoverNormalizeChannel_(value) {
  let ch = String(value || "").trim().toUpperCase().replace(/\s+/g, " ");
  if (ch === "SHOPEE" || ch === "ONLINE SHOPE" || ch === "ONLINE SHOPPE") ch = "ONLINE SHOPEE";
  if (ch === "AVG GT") ch = "AVG MT"; // backward-compat: old recover exports may still say "AVG GT"
  return ch;
}

function npdRecoverDateKey_(dateObj, timezone) {
  return normalizeDateKey_(dateObj, timezone);
}

function npdRecoverParseDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;

  if (typeof value === "number" && !isNaN(value)) {
    return new Date(Math.round((value - 25569) * 86400 * 1000));
  }

  const text = String(value || "").trim();
  if (text === "") return null;

  const slashMatch = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slashMatch) {
    const a = Number(slashMatch[1]);
    const b = Number(slashMatch[2]);
    const y = Number(slashMatch[3]);
    const month = a > 12 ? b : a;
    const day   = a > 12 ? a : b;
    return new Date(y, month - 1, day);
  }

  // Replace Indonesian month abbreviations for JavaScript Date compatibility
  const normalizedText = text
    .replace(/\bAgu\b/gi, "Aug")
    .replace(/\bMei\b/gi, "May")
    .replace(/\bOkt\b/gi, "Oct")
    .replace(/\bDes\b/gi, "Dec");

  const parsed = new Date(normalizedText);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function npdRecoverToNumber_(value) { return toNumber_(value); }

// =============================================================================
// PATTERN-BASED BACKFILL GENERATOR (1 Jul - 9 Aug 2026)
// =============================================================================

function runPatternBackfill1JulTo9Aug() {
  return runPatternBackfillEngine_(new Date(2026, 7, 9));
}

function runPatternBackfillEngine_(customEndDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const histSheet = ss.getSheetByName("NPD Historical");
  if (!histSheet) throw new Error("Sheet NPD Historical not found.");

  const lastRow = histSheet.getLastRow();
  if (lastRow < 2) throw new Error("No data in NPD Historical to infer patterns.");

  const info = npdRecoverGetHeaderInfo_(histSheet);
  const rawValues = histSheet.getRange(2, 1, lastRow - 1, info.colCount).getValues();

  const dateIdx    = npdRecoverHeaderIndex_(info.headerMap, ["Date"]);
  const skuIdx     = npdRecoverHeaderIndex_(info.headerMap, ["NPD SKU", "SKU"]);
  const nameIdx    = npdRecoverHeaderIndex_(info.headerMap, ["NPD Name", "Name"]);
  const segmentIdx = npdRecoverHeaderIndex_(info.headerMap, ["Segment"]);
  const shopeeIdx  = npdRecoverHeaderIndex_(info.headerMap, ["price_shopee", "pricing_shopee"]);
  const watsonIdx  = npdRecoverHeaderIndex_(info.headerMap, ["price_watson"]);
  const guardianIdx= npdRecoverHeaderIndex_(info.headerMap, ["price_guardian"]);
  const sociollaIdx= npdRecoverHeaderIndex_(info.headerMap, ["price_sociolla"]);

  const minJulyDate = new Date(2026, 6, 1); // 1 Jul 2026 cutoff

  // Collect SKU historical price profiles strictly from July 2026 onwards
  const skuProfiles = new Map();
  const existingHistoricalMap = new Map(); // "dateKey|sku" -> price

  rawValues.forEach(row => {
    const dateObj = npdRecoverParseDate_(row[dateIdx]);
    const sku     = npdRecoverNormalizeSku_(row[skuIdx]);
    if (!dateObj || !sku) return;

    // Ignore data prior to July 2026
    if (dateObj < minJulyDate) return;

    // Ignore synthetic backfill dates (31 Jul - 9 Aug 2026) when determining real historical anchors & min prices
    const isSyntheticBackfillDate = (dateObj >= new Date(2026, 6, 31) && dateObj <= new Date(2026, 7, 9));
    if (isSyntheticBackfillDate) return;

    const name    = nameIdx    >= 0 ? String(row[nameIdx]    || "").trim() : "";
    const segment = segmentIdx >= 0 ? String(row[segmentIdx] || "").trim() : "";
    const shopee  = shopeeIdx  >= 0 ? npdRecoverToNumber_(row[shopeeIdx])  : "";
    const watson  = watsonIdx  >= 0 ? npdRecoverToNumber_(row[watsonIdx])  : "";
    const guardian= guardianIdx>= 0 ? npdRecoverToNumber_(row[guardianIdx]): "";
    const sociolla= sociollaIdx>= 0 ? npdRecoverToNumber_(row[sociollaIdx]): "";

    const dateKey = npdRecoverDateKey_(dateObj, NPD_RECOVER_CONFIG.timezone);
    if (typeof shopee === "number" && shopee > 0) {
      existingHistoricalMap.set(dateKey + "|" + sku, shopee);
    }

    if (!skuProfiles.has(sku)) {
      skuProfiles.set(sku, {
        name, segment,
        shopeeHistory: [],
        latestWatson: "", latestGuardian: "", latestSociolla: ""
      });
    }

    const p = skuProfiles.get(sku);
    if (!p.name && name) p.name = name;
    if (!p.segment && segment) p.segment = segment;
    if (watson !== "")   p.latestWatson   = watson;
    if (guardian !== "") p.latestGuardian = guardian;
    if (sociolla !== "") p.latestSociolla = sociolla;

    if (typeof shopee === "number" && shopee > 0) {
      const dayOfWeek = dateObj.getDay(); // 0 = Sun, 5 = Fri, 6 = Sat
      const dayOfMonth = dateObj.getDate();
      const isPayday = (dayOfMonth >= 24 && dayOfMonth <= 27) || dayOfMonth === 7;
      const isWeekend = (dayOfWeek === 0 || dayOfWeek === 5 || dayOfWeek === 6);
      p.shopeeHistory.push({ price: shopee, isPayday, isWeekend, dayOfWeek, dateObj, dateKey });
    }
  });

  if (skuProfiles.size === 0) throw new Error("No July 2026 data found in NPD Historical.");

  // Generate complete target dates from 1 Jul 2026 to target endDate
  const startDate = new Date(2026, 6, 1); // 1 Jul 2026
  const endDate   = customEndDate || new Date(2026, 7, 9); // Default 9 Aug 2026
  const targetDates = [];
  const monthsShort = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  for (let d = new Date(startDate); d <= endDate; d.setDate(d.getDate() + 1)) {
    const curr = new Date(d);
    const dayOfWeek = curr.getDay(); // 0 = Sun, 5 = Fri, 6 = Sat
    const dayOfMonth = curr.getDate();
    const month = curr.getMonth();

    let type = "weekday";
    if (dayOfWeek === 6) type = "saturday";
    else if (dayOfWeek === 0) type = "sunday";
    else if (dayOfWeek === 5) type = "friday";

    // Double digit / Payday campaigns: 7.7 (7 Jul), Payday (25-26 Jul), 8.8 (7-8 Aug)
    if ((month === 6 && (dayOfMonth === 7 || dayOfMonth === 25 || dayOfMonth === 26)) ||
        (month === 7 && (dayOfMonth === 7 || dayOfMonth === 8))) {
      type = "campaign";
    }

    const dateKey = npdRecoverDateKey_(curr, NPD_RECOVER_CONFIG.timezone);
    const label = `${dayOfMonth} ${monthsShort[month]} ${curr.getFullYear().toString().slice(-2)}`;
    targetDates.push({ dateObj: curr, dateKey, label, type, dayOfWeek });
  }

  // Populate recover_npd_daily sheet
  const recoverSheet = getOrCreateSheet_(ss, NPD_RECOVER_CONFIG.recoverSheetName);
  resetSheet_(recoverSheet);

  const headerRow = ["Channel", "SKU", "NPD Name", "Segment", ...targetDates.map(td => td.label)];
  // Fallback: Read live MT channel prices from NPD Working for SKUs missing historical MT prices
  const workingSheet = ss.getSheetByName("NPD Working");
  const workingMtMap = new Map();
  if (workingSheet) {
    const wLastRow = workingSheet.getLastRow();
    const wLastCol = workingSheet.getLastColumn();
    if (wLastRow >= 2) {
      const wInfo = npdRecoverGetHeaderInfo_(workingSheet);
      const wSkuIdx = npdRecoverHeaderIndex_(wInfo.headerMap, ["NPD SKU", "SKU"]);
      const wWatIdx = npdRecoverHeaderIndex_(wInfo.headerMap, ["price_watson"]);
      const wGuaIdx = npdRecoverHeaderIndex_(wInfo.headerMap, ["price_guardian"]);
      const wSocIdx = npdRecoverHeaderIndex_(wInfo.headerMap, ["price_sociolla"]);

      if (wSkuIdx >= 0) {
        workingSheet.getRange(2, 1, wLastRow - 1, wLastCol).getValues().forEach(wRow => {
          const wSku = npdRecoverNormalizeSku_(wRow[wSkuIdx]);
          if (!wSku) return;
          const wWat = wWatIdx >= 0 ? npdRecoverToNumber_(wRow[wWatIdx]) : "";
          const wGua = wGuaIdx >= 0 ? npdRecoverToNumber_(wRow[wGuaIdx]) : "";
          const wSoc = wSocIdx >= 0 ? npdRecoverToNumber_(wRow[wSocIdx]) : "";
          workingMtMap.set(wSku, { watson: wWat, guardian: wGua, sociolla: wSoc });
        });
      }
    }
  }

  const outputRows = [headerRow];

  skuProfiles.forEach((p, sku) => {
    const shopeeList = p.shopeeHistory;
    let saturdayDiscountRatio = 0.04; // default 4%
    let sundayDiscountRatio   = 0.03; // default 3%
    let fridayDiscountRatio   = 0.02; // default 2%
    let campaignDiscountRatio = 0.08; // default 8%

    if (shopeeList.length > 0) {
      const baselinePrice = shopeeList[shopeeList.length - 1].price;
      const weekdays  = shopeeList.filter(x => !x.isWeekend && !x.isPayday).map(x => x.price);
      const saturdays = shopeeList.filter(x => x.dayOfWeek === 6 && !x.isPayday).map(x => x.price);
      const sundays   = shopeeList.filter(x => x.dayOfWeek === 0 && !x.isPayday).map(x => x.price);
      const fridays   = shopeeList.filter(x => x.dayOfWeek === 5 && !x.isPayday).map(x => x.price);
      const campaigns = shopeeList.filter(x => x.isPayday).map(x => x.price);

      const avgWeekday  = weekdays.length > 0  ? (weekdays.reduce((a,b)=>a+b,0)/weekdays.length) : baselinePrice;
      const minSaturday = saturdays.length > 0 ? Math.min(...saturdays) : avgWeekday;
      const minSunday   = sundays.length > 0   ? Math.min(...sundays)   : avgWeekday;
      const minFriday   = fridays.length > 0   ? Math.min(...fridays)   : avgWeekday;
      const minCampaign = campaigns.length > 0 ? Math.min(...campaigns) : minSaturday;

      if (avgWeekday > 0) {
        saturdayDiscountRatio = Math.min(0.10, Math.max(0, (avgWeekday - minSaturday) / avgWeekday));
        sundayDiscountRatio   = Math.min(0.10, Math.max(0, (avgWeekday - minSunday) / avgWeekday));
        fridayDiscountRatio   = Math.min(0.08, Math.max(0, (avgWeekday - minFriday) / avgWeekday));
        campaignDiscountRatio = Math.min(0.12, Math.max(0, (avgWeekday - minCampaign) / avgWeekday));
      }
    }

    // Anchor-to-Anchor Percentage Interpolation
    const anchors = [];
    shopeeList.forEach(x => {
      anchors.push({ dateObj: x.dateObj, dateKey: x.dateKey, price: x.price });
    });

    const getBasePriceAtDate = (targetDateObj) => {
      if (anchors.length === 0) return 0;
      const targetTime = targetDateObj.getTime();
      if (targetTime <= anchors[0].dateObj.getTime()) return anchors[0].price;
      if (targetTime >= anchors[anchors.length - 1].dateObj.getTime()) return anchors[anchors.length - 1].price;

      for (let i = 0; i < anchors.length - 1; i++) {
        const tA = anchors[i].dateObj.getTime();
        const tB = anchors[i + 1].dateObj.getTime();
        if (targetTime >= tA && targetTime <= tB) {
          if (tB === tA) return anchors[i].price;
          const ratio = (targetTime - tA) / (tB - tA);
          return anchors[i].price + ratio * (anchors[i + 1].price - anchors[i].price);
        }
      }
      return anchors[anchors.length - 1].price;
    };

    // Min-Max Safety Clamping Boundary from real historical data (applied when 2+ distinct price points exist)
    const realPrices = shopeeList.map(x => x.price).filter(p => typeof p === "number" && p > 0);
    let minRealPrice = 0;
    let maxRealPrice = 0;
    if (realPrices.length >= 2) {
      minRealPrice = Math.min(...realPrices);
      maxRealPrice = Math.max(...realPrices);
    }

    const shopeePrices = targetDates.map(td => {
      const existingKey = td.dateKey + "|" + sku;
      if (existingHistoricalMap.has(existingKey)) {
        return existingHistoricalMap.get(existingKey); // Exact 100% match for real recorded anchor date
      }

      const basePrice = getBasePriceAtDate(td.dateObj);
      if (!basePrice || basePrice <= 0) return "";

      let calculatedPrice = basePrice;
      if (td.type === "campaign")       calculatedPrice = basePrice * (1 - campaignDiscountRatio);
      else if (td.type === "saturday")  calculatedPrice = basePrice * (1 - saturdayDiscountRatio);
      else if (td.type === "sunday")    calculatedPrice = basePrice * (1 - sundayDiscountRatio);
      else if (td.type === "friday")    calculatedPrice = basePrice * (1 - fridayDiscountRatio);

      // Clamp calculated price strictly within [minRealPrice, maxRealPrice] boundary if multi-price bounds exist
      let clampedPrice = Math.round(calculatedPrice);
      if (minRealPrice > 0) clampedPrice = Math.max(minRealPrice, clampedPrice);
      if (maxRealPrice > 0) clampedPrice = Math.min(maxRealPrice, clampedPrice);

      return clampedPrice;
    });

    const wMt = workingMtMap.get(sku) || {};
    const watsonPrice   = p.latestWatson   !== "" ? p.latestWatson   : (wMt.watson   || "");
    const guardianPrice = p.latestGuardian !== "" ? p.latestGuardian : (wMt.guardian || "");
    const sociollaPrice = p.latestSociolla !== "" ? p.latestSociolla : (wMt.sociolla || "");

    const shopeeRow   = ["ONLINE SHOPEE", sku, p.name, p.segment, ...shopeePrices];
    const watsonRow   = ["WATSON",        sku, p.name, p.segment, ...targetDates.map(() => watsonPrice)];
    const guardianRow = ["GUARDIAN",      sku, p.name, p.segment, ...targetDates.map(() => guardianPrice)];
    const sociollaRow = ["SOCIOLLA",      sku, p.name, p.segment, ...targetDates.map(() => sociollaPrice)];

    outputRows.push(shopeeRow, watsonRow, guardianRow, sociollaRow);
  });

  recoverSheet.getRange(1, 1, outputRows.length, outputRows[0].length).setValues(outputRows);

  // Trigger native recovery pipeline and rebuild Summary Today
  restoreNpdFromRecover();
  try {
    rebuildNpdSummaryToday_();
  } catch (err) {
    console.warn("Summary Today rebuild warning: " + err.toString());
  }
}

// =============================================================================
// DYNAMIC SMART AUTO-BACKFILL GAPS FUNCTION (FOR ANY FUTURE DATE RANGE)
// =============================================================================

function runSmartAutoBackfillGaps() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const histSheet = ss.getSheetByName("NPD Historical");
  if (!histSheet) throw new Error("Sheet NPD Historical not found.");

  const today = new Date();
  const yesterday = new Date(today);
  yesterday.setDate(yesterday.getDate() - 1);
  yesterday.setHours(0, 0, 0, 0);

  const startDate = new Date(2026, 6, 1); // 1 Jul 2026
  if (yesterday < startDate) {
    SpreadsheetApp.getUi().alert("No historical gaps to evaluate.");
    return;
  }

  // Delegate to pattern backfill engine up to yesterday
  runPatternBackfillEngine_(yesterday);

  SpreadsheetApp.getUi().alert(
    "✅ Smart Auto-Fill Gaps Complete!\n\n" +
    "All missing date gaps from 1 Jul 2026 up to " +
    Utilities.formatDate(yesterday, NPD_RECOVER_CONFIG.timezone, "dd MMM yyyy") +
    " have been evaluated and filled using Anchor-to-Anchor Percentage Interpolation & Min-Max Safety Clamping."
  );
}