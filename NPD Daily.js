// =============================================================================
// NPD DAILY — ENGLISH VERSION
// Standalone file. If NPD_Snapshot_EN.gs is in the same project,
// THEME and NPD_SNAPSHOT_CONFIG are already defined there.
// The npdDaily_ helpers below are self-contained so this file also
// works independently if needed.
// =============================================================================

// ---------------------------------------------------------------------------
// LOCAL CONFIG — NPD Daily only
// ---------------------------------------------------------------------------
const NPD_DAILY_CONFIG = {
  historySheetName:  "NPD Historical",
  dailySheetName:    "NPD Daily",
  categorySheetName: "category_bible",
  timezone:          "Asia/Jakarta",

  // Statuses allowed into NPD Daily.
  // Empty string = legacy rows without status_sku column → still included.
  validStatus: ["AVAILABLE", "NPD", "NORMAL", "CONTROL"],

  // Row colors per channel (kept in sync with THEME in the main file).
  //
  // "GT" is a placeholder row for the real General Trade channel. There is
  // no data source for it yet — it always renders blank until a price_gt
  // column (or equivalent source) is wired up in NPD Working / Historical.
  // It intentionally has its own row (not merged into the average) so it's
  // ready to receive real data later without another restructure.
  //
  // "AVG MT" (previously labeled "AVG GT") is the calculated average of the
  // three Modern Trade channels — Watsons, Guardian, Sociolla. Renamed to
  // avoid clashing with the real "GT" (General Trade) channel above.
  channelColors: {
    "Online Shopee": "#EDE7F6",
    "Watsons":       "#E3F2FD",
    "Guardian":      "#E8F5E9",
    "Sociolla":      "#FFF3E0",
    "GT":            "#FCE4EC",
    "AVG MT":        "#FFFDE7"
  },

  // Column widths
  colWidths: {
    channel:   150,
    sku:       160,
    name:      420,
    segment:   160,
    statusSku: 120,
    dateCol:   115
  }
};

// =============================================================================
// ENTRY POINT
// =============================================================================
// showAlert (default true) controls whether a UI alert is shown at the end.
// Pass showAlert=false when calling this from an automated trigger context
// (e.g. from runNpdDailyFlow_ in "NPD Snapshot Daily.gs") — SpreadsheetApp.getUi()
// throws an error outside a user session, which would otherwise abort the run.

function createNpdDailySheet(showAlert) {
  showAlert = showAlert === undefined ? true : !!showAlert;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const historySheet = ss.getSheetByName(NPD_DAILY_CONFIG.historySheetName);
  if (!historySheet) {
    throw new Error("Sheet not found: " + NPD_DAILY_CONFIG.historySheetName);
  }

  const dailySheet = getOrCreateSheet_(ss, NPD_DAILY_CONFIG.dailySheetName);
  npdDailyResetSheet_(dailySheet);

  const headerInfo = npdDailyGetHeaderInfo_(historySheet);
  const lastRow    = historySheet.getLastRow();

  if (lastRow < 2 || headerInfo.colCount === 0) {
    dailySheet.getRange("A1").setValue("No historical data available.");
    return;
  }

  // ---------- read data ----------
  const segmentMap = npdDailyBuildSegmentMap_(ss, NPD_DAILY_CONFIG.categorySheetName);

  const rawValues = historySheet
    .getRange(2, 1, lastRow - 1, headerInfo.colCount)
    .getValues();

  const rows = rawValues
    .map(row => npdDailyRowToObject_(row, headerInfo.headerMap, NPD_DAILY_CONFIG.timezone))
    .filter(row =>
      row.dateKey   !== "" &&
      row.sku       !== "" &&
      npdDailyShouldInclude_(row.statusSku)
    );

  if (rows.length === 0) {
    dailySheet.getRange("A1").setValue("No valid data available.");
    return;
  }

  // ---------- build indexes ----------
  const dateMap    = new Map();   // dateKey → Date object
  const skuSet     = new Set();
  const skuInfoMap = new Map();   // sku → { name, segment, statusSku }
  const dailyMap   = new Map();   // "dateKey|sku" → { shopee, watson, guardian, sociolla, gt }

  rows.forEach(row => {
    if (!dateMap.has(row.dateKey)) dateMap.set(row.dateKey, row.dateObj);

    skuSet.add(row.sku);

    // Merge SKU info — keep the first non-empty value found
    if (!skuInfoMap.has(row.sku)) {
      skuInfoMap.set(row.sku, { name: row.name, segment: row.segment, statusSku: row.statusSku, isi: row.isi });
    } else {
      const ex = skuInfoMap.get(row.sku);
      if (ex.name      === "" && row.name      !== "") ex.name      = row.name;
      if (ex.segment   === "" && row.segment   !== "") ex.segment   = row.segment;
      if (ex.isi       === "" && row.isi       !== "") ex.isi       = row.isi;
      if (ex.statusSku === "" && row.statusSku !== "") ex.statusSku = row.statusSku;
    }

    // If duplicate SKU on the same date, the last row wins
    dailyMap.set(row.dateKey + "|" + row.sku, {
      shopee:   row.shopee,
      watson:   row.watson,
      guardian: row.guardian,
      sociolla: row.sociolla,
      gt:       row.gt   // always "" today — no source column yet in NPD Working/Historical
    });
  });

  // ---------- sort ----------
  const sortedDateKeys = Array.from(dateMap.keys()).sort((a, b) =>
    dateMap.get(a) - dateMap.get(b)
  );

  const sortedSkus = Array.from(skuSet).sort((a, b) => {
    const segA = String((skuInfoMap.get(a) || {}).segment || "");
    const segB = String((skuInfoMap.get(b) || {}).segment || "");
    const cmp  = segA.localeCompare(segB);
    return cmp !== 0 ? cmp : String(a).localeCompare(String(b));
  });

  // ---------- build output ----------
  // Row order per SKU: Online Shopee, Watsons, Guardian, Sociolla, GT (empty
  // placeholder for now), AVG MT (average of Watsons/Guardian/Sociolla only —
  // does NOT include GT, since GT is a distinct channel, not part of the MT
  // average).
  const channelDefs = [
    { label: "Online Shopee", getPrice: d => (d ? d.shopee   : "") },
    { label: "Watsons",       getPrice: d => (d ? d.watson   : "") },
    { label: "Guardian",      getPrice: d => (d ? d.guardian : "") },
    { label: "Sociolla",      getPrice: d => (d ? d.sociolla : "") },
    { label: "GT",            getPrice: d => (d ? d.gt       : "") }, // placeholder — no data source yet
    {
      label: "AVG MT",
      getPrice: d => {
        if (!d) return "";
        const prices = [d.watson, d.guardian, d.sociolla].filter(npdDailyIsValidNumber_);
        return prices.length === 0 ? "" : npdDailyAverage_(prices);
      }
    }
  ];

  const header = ["Channel", "SKU", "NPD Name", "Segment", "Isi (Ml/G)", "status_sku"]
    .concat(sortedDateKeys.map(dk => dateMap.get(dk)));

  const output = [header];

  sortedSkus.forEach(sku => {
    const info      = skuInfoMap.get(sku) || {};
    const name      = info.name      || "";
    const segment   = info.segment   || npdDailyGetFromMap_(segmentMap, sku) || "";
    const isi       = info.isi       || "";
    const statusSku = info.statusSku || "";

    channelDefs.forEach(ch => {
      const outputRow = [ch.label, sku, name, segment, isi, statusSku];
      sortedDateKeys.forEach(dk => {
        outputRow.push(ch.getPrice(dailyMap.get(dk + "|" + sku)));
      });
      output.push(outputRow);
    });
  });

  // ---------- write to sheet ----------
  dailySheet
    .getRange(1, 1, output.length, output[0].length)
    .setValues(output);

  npdDailyFormatSheet_(dailySheet, output.length, output[0].length);

  if (showAlert) {
    SpreadsheetApp.getUi().alert(
      "✅ NPD Daily created / updated successfully.\n\n" +
      "Total SKUs  : " + sortedSkus.length    + "\n" +
      "Total Dates : " + sortedDateKeys.length + "\n" +
      "Total Rows  : " + (output.length - 1) + "\n\n" +
      "Note: the \"GT\" row is a placeholder — it will stay blank until a real General Trade price source is added."
    );
  }
}

// =============================================================================
// FORMATTING
// =============================================================================

function npdDailyFormatSheet_(sheet, numRows, numCols) {
  const cfg = NPD_DAILY_CONFIG;

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(6);
  sheet.setHiddenGridlines(true);

  // ---------- header row ----------
  sheet.getRange(1, 1, 1, numCols)
    .setFontFamily("Arial")
    .setFontWeight("bold")
    .setFontSize(10)
    .setFontColor("#FFFFFF")
    .setBackground("#1B4332")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);
  sheet.setRowHeight(1, 44);

  // Date column headers — compact date format
  if (numCols > 6) {
    sheet.getRange(1, 7, 1, numCols - 6).setNumberFormat("d mmm yy");
  }

  // ---------- fixed text columns (1–6) ----------
  if (numRows > 1) {
    sheet.getRange(2, 1, numRows - 1, 6)
      .setFontFamily("Arial")
      .setFontSize(10)
      .setHorizontalAlignment("left")
      .setVerticalAlignment("middle")
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  }

  // ---------- date / price columns (7+) ----------
  if (numCols > 6 && numRows > 1) {
    sheet.getRange(2, 7, numRows - 1, numCols - 6)
      .setFontFamily("Arial")
      .setFontSize(10)
      .setNumberFormat("#,##0")
      .setHorizontalAlignment("right")
      .setVerticalAlignment("middle");
  }

  // ---------- borders ----------
  sheet.getRange(1, 1, numRows, numCols)
    .setBorder(true, true, true, true, true, true, "#ADB5BD", SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(1, 1, 1, numCols)
    .setBorder(true, true, true, true, null, null, "#1B4332", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // ---------- column widths ----------
  sheet.setColumnWidth(1, cfg.colWidths.channel);
  sheet.setColumnWidth(2, cfg.colWidths.sku);
  sheet.setColumnWidth(3, cfg.colWidths.name);
  sheet.setColumnWidth(4, cfg.colWidths.segment);
  sheet.setColumnWidth(5, 100); // For Isi (Ml/G)
  sheet.setColumnWidth(6, cfg.colWidths.statusSku);
  for (let col = 7; col <= numCols; col++) sheet.setColumnWidth(col, cfg.colWidths.dateCol);

  // ---------- filter ----------
  const existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();
  sheet.getRange(1, 1, numRows, numCols).createFilter();

  // ---------- row colors ----------
  npdDailyApplyRowColors_(sheet, numRows, numCols);
}

function npdDailyApplyRowColors_(sheet, numRows, numCols) {
  if (numRows <= 1) return;

  const dataRange = sheet.getRange(2, 1, numRows - 1, numCols);
  const values    = dataRange.getValues();
  const colorMap  = NPD_DAILY_CONFIG.channelColors;

  // Background
  dataRange.setBackgrounds(values.map(row => {
    const color = colorMap[String(row[0]).trim()] || "#FFFFFF";
    return Array(numCols).fill(color);
  }));

  // Bold for Online Shopee (acts as a visual SKU separator)
  sheet.getRange(2, 1, numRows - 1, 1).setFontWeights(
    values.map(row => [String(row[0]).trim() === "Online Shopee" ? "bold" : "normal"])
  );

  // Thick top border on every Online Shopee row to separate SKU groups
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === "Online Shopee") {
      sheet.getRange(i + 2, 1, 1, numCols)
        .setBorder(true, null, null, null, null, null, "#1B4332", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    }
  }
}

// =============================================================================
// DATA HELPERS
// =============================================================================

function npdDailyRowToObject_(row, headerMap, timezone) {
  const rawDate = npdDailyGetByHeaders_(row, headerMap, ["Date"]);
  const dateObj = npdDailyParseDate_(rawDate);

  if (!dateObj) {
    return {
      dateKey: "", dateObj: null,
      sku: "", name: "", segment: "", statusSku: "",
      shopee: "", watson: "", guardian: "", sociolla: "", gt: "",
      isi: ""
    };
  }

  return {
    dateKey:   Utilities.formatDate(dateObj, timezone, "yyyy-MM-dd"),
    dateObj:   dateObj,
    sku:       npdDailyCleanText_(npdDailyGetByHeaders_(row, headerMap, ["NPD SKU", "SKU", "Product Code"])),
    name:      npdDailyCleanText_(npdDailyGetByHeaders_(row, headerMap, ["NPD Name", "Name", "Description Product"])),
    segment:   npdDailyCleanText_(npdDailyGetByHeaders_(row, headerMap, ["Segment"])),
    isi:       npdDailyCleanText_(npdDailyGetByHeaders_(row, headerMap, ["Isi (Ml/G)", "Isi"])),
    statusSku: npdDailyCleanText_(npdDailyGetByHeaders_(row, headerMap, ["status_sku", "SKU Status", "Product Status"])),
    shopee:    npdDailyToNumber_(npdDailyGetByHeaders_(row, headerMap, ["price_shopee", "pricing_shopee"])),
    watson:    npdDailyToNumber_(npdDailyGetByHeaders_(row, headerMap, ["price_watson"])),
    guardian:  npdDailyToNumber_(npdDailyGetByHeaders_(row, headerMap, ["price_guardian"])),
    sociolla:  npdDailyToNumber_(npdDailyGetByHeaders_(row, headerMap, ["price_sociolla"])),
    // Placeholder for the future General Trade price source. Looks for a
    // "price_gt" column if/when one is added to NPD Working / Historical;
    // until then this always resolves to "" (no matching header found).
    gt:        npdDailyToNumber_(npdDailyGetByHeaders_(row, headerMap, ["price_gt"]))
  };
}

/**
 * Empty status = legacy historical row without status_sku column → include.
 */
function npdDailyShouldInclude_(statusSku) {
  return true;
}

function npdDailyBuildSegmentMap_(spreadsheet, categorySheetName) {
  const sheet = spreadsheet.getSheetByName(categorySheetName);
  const map   = new Map();
  if (!sheet) return map;

  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return map;

  // Columns B:N (B = SKU at offset 0, N = Segment at offset 12)
  sheet.getRange(1, 2, lastRow, 13).getValues().forEach(row => {
    const sku     = npdDailyNormalizeSkuKey_(row[0]);
    const segment = npdDailyCleanText_(row[12]);
    if (sku !== "" && segment !== "") map.set(sku, segment);
  });

  return map;
}

function npdDailyGetFromMap_(map, sku) {
  return map.get(npdDailyNormalizeSkuKey_(sku)) || "";
}

// =============================================================================
// SHEET UTILITIES
// =============================================================================

function npdDailyResetSheet_(sheet) {
  const filter = sheet.getFilter();
  if (filter) filter.remove();

  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
    .getMergedRanges()
    .forEach(r => r.breakApart());

  sheet.clear();
  sheet.clearConditionalFormatRules();
}

function npdDailyGetHeaderInfo_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return { headers: [], headerMap: {}, colCount: 0 };

  const rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let colCount     = rawHeaders.length;
  while (colCount > 0 && String(rawHeaders[colCount - 1]).trim() === "") colCount--;

  const headers   = rawHeaders.slice(0, colCount);
  const headerMap = {};
  headers.forEach((h, i) => {
    const key = npdDailyNormalizeHeaderKey_(h);
    if (key !== "" && headerMap[key] === undefined) headerMap[key] = i;
  });

  return { headers, headerMap, colCount };
}

function npdDailyGetByHeaders_(row, headerMap, names) {
  for (const name of names) {
    const key = npdDailyNormalizeHeaderKey_(name);
    if (headerMap[key] !== undefined) return row[headerMap[key]];
  }
  return "";
}

/**
 * Defined here so this file can stand alone.
 * Apps Script resolves duplicate function names within the same project —
 * the definition is identical to the one in "NPD Snapshot Daily.gs".
 */
function getOrCreateSheet_(spreadsheet, sheetName) {
  return spreadsheet.getSheetByName(sheetName) || spreadsheet.insertSheet(sheetName);
}

// =============================================================================
// NORMALIZATION & TYPE UTILITIES
// =============================================================================

function npdDailyNormalizeHeaderKey_(value) { return normalizeHeaderKey_(value); }
function npdDailyNormalizeSkuKey_(value) { return normalizeSkuKey_(value); }
function npdDailyParseDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  if (typeof value === "number" && !isNaN(value)) {
    return new Date(Math.round((value - 25569) * 86400 * 1000));
  }
  const cleaned = cleanCellText_(value);
  if (cleaned === "") return null;
  const date = new Date(cleaned);
  return isNaN(date.getTime()) ? null : date;
}
function npdDailyCleanText_(value) { return cleanCellText_(value); }
function npdDailyIsErrorValue_(value) { return isSheetErrorValue_(value); }
function npdDailyToNumber_(value) { return toNumber_(value); }
function npdDailyIsValidNumber_(value) { return isValidNumber_(value); }
function npdDailyAverage_(numbers) { return average_(numbers); }