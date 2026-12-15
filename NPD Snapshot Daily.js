// =============================================================================
// NPD SNAPSHOT — ENGLISH VERSION
// =============================================================================

const NPD_SNAPSHOT_CONFIG = {
  inputSheetName:   "NPD Working",
  historySheetName: "NPD Historical",
  summarySheetName: "NPD Summary Today",
  dailySheetName:   "NPD Daily",
  categorySheetName:"category_bible",
  timezone:         "Asia/Jakarta",

  headerRow:    1,
  firstDataRow: 2,

  validSkuStatus: ["AVAILABLE", "NPD", "NORMAL", "CONTROL"],

  channels: [
    { key: "watson",   name: "Watsons",  priceKey: "watson",   sourceKey: "watsonSource",   gapKey: "gapWatson",   pctKey: "pctWatson"   },
    { key: "guardian", name: "Guardian", priceKey: "guardian", sourceKey: "guardianSource", gapKey: "gapGuardian", pctKey: "pctGuardian" },
    { key: "sociolla", name: "Sociolla", priceKey: "sociolla", sourceKey: "sociollaSource", gapKey: "gapSociolla", pctKey: "pctSociolla" }
  ],

  anomaly: {
    lowPriceThreshold:      30000,
    shopeeMinBenchmark:     75000,
    extremeLowPctThreshold: -0.7,
    missingZeroMultiplier:  10,
    correctedMinRatio:      0.5,
    correctedMaxRatio:      1.5
  }
};

const PRICE_COMPARISON_CHANNELS = [
  { key: "shopee",  name: "Shopee",  priceKey: "shopee" },
  { key: "watson",  name: "Watsons", priceKey: "watson",   sourceKey: "watsonSource" },
  { key: "guardian",name: "Guardian",priceKey: "guardian", sourceKey: "guardianSource" },
  { key: "sociolla",name: "Sociolla",priceKey: "sociolla", sourceKey: "sociollaSource" },
  { key: "srp",     name: "SRP",     priceKey: "srp" }
];

// ---------------------------------------------------------------------------
// DESIGN TOKENS — edit here to change the global color theme
// ---------------------------------------------------------------------------
const THEME = {
  // Brand / main header
  headerBg:       "#1B4332",
  headerFg:       "#FFFFFF",
  subHeaderBg:    "#D8F3DC",
  subHeaderFg:    "#1B4332",

  // Section title bars
  sectionBgGreen: "#52B788",
  sectionBgBlue:  "#4895EF",
  sectionBgAmber: "#F4A261",
  sectionBgRed:   "#E63946",
  sectionFg:      "#FFFFFF",

  // Table header row
  tableHeaderBg:  "#B7E4C7",
  tableHeaderFg:  "#1B4332",

  // KPI status colors
  kpiBgGood:      "#D8F3DC",
  kpiBgWarn:      "#FFF3CD",
  kpiBgBad:       "#FFE0E0",
  kpiFgGood:      "#1B4332",
  kpiFgWarn:      "#856404",
  kpiFgBad:       "#842029",

  // Alternating row colors
  rowAlt1:        "#FFFFFF",
  rowAlt2:        "#F0FDF4",

  // Conditional formatting
  cfPositiveBg:   "#FFE0E0",   // channel > shopee → red
  cfNegativeBg:   "#D8F3DC",   // channel < shopee → green
  cfNeutralBg:    "#F5F5F5",

  // Border
  borderColor:    "#ADB5BD",

  // NPD Daily row colors
  dailyShopee:    "#EDE7F6",
  dailyWatson:    "#E3F2FD",
  dailyGuardian:  "#E8F5E9",
  dailySociolla:  "#FFF3E0",
  dailyGT:        "#FCE4EC",
  dailyAvgMT:     "#FFFDE7",

  // Font
  fontFamily:     "Arial"
};

// =============================================================================
// MENU
// =============================================================================

function onOpen() {
  ensureTrackingProductColumns_();
  SpreadsheetApp.getUi()
    .createMenu("NPD Snapshot")
    .addItem("▶️ Run Full NPD Flow Now", "runNpdFullFlowFromMenu")
    .addSeparator()
    .addItem("🪄 Auto-Fill Missing Date Gaps", "runSmartAutoBackfillGaps")
    .addItem("🪄 Auto Backfill (1 Jul - 9 Aug)", "runPatternBackfill1JulTo9Aug")
    .addItem("💾 Save Snapshot Today",   "saveNpdDailySnapshot")
    .addItem("📊 Create Summary Today",  "createNpdSummaryToday")
    .addItem("📅 Create NPD Daily",      "createNpdDailySheet")
    .addItem("♻️ Restore from Recover",  "restoreNpdFromRecover")
    .addSeparator()
    .addItem("🎨 Format NPD Working",    "formatNpdWorkingSheet")
    .addItem("🎨 Format NPD Historical", "formatNpdHistoricalSheet")
    .addItem("🎨 Format Both Sheets",    "formatBothNpdSheets")
    .addSeparator()
    .addItem("⏰ Aktifkan Otomatisasi Malam (23:30 WIB)", "setupDailyCronTrigger")
    .addItem("🛠️ Tambahkan Kolom Tracking (subsidy, model_id)", "ensureTrackingProductColumns_")
    .addToUi();
}

// =============================================================================
// NPD WORKING FRESHNESS CHECK
// =============================================================================
// Purpose: before writing NPD Working data into NPD Historical / Summary /
// Daily, make sure the Working sheet has actually been touched today.
// This only matters for INTERACTIVE runs (menu clicks) — the whole point of
// the automated 18:00 trigger is to run unattended, so it must NEVER show a
// dialog or wait for input; it always proceeds straight through.
//
// Freshness is tracked via a lightweight onEdit() simple trigger (below)
// that stamps today's date into Script Properties whenever a human edits
// the "NPD Working" sheet. Programmatic edits (setValues from a script) do
// NOT fire onEdit, which is fine — we specifically want to know if a person
// touched the sheet today.
//
// Caveat: if the onEdit trigger has never fired yet (e.g. right after this
// script is deployed, before anyone has edited NPD Working), there will be
// no stored date and the check will always ask for confirmation. That is
// expected/safe behavior — better to ask than to silently push stale data.

const NPD_WORKING_LAST_EDIT_PROP = "NPD_WORKING_LAST_EDIT_DATE";

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    if (sheet.getName() !== NPD_SNAPSHOT_CONFIG.inputSheetName) return;

    const todayKey = Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd");
    PropertiesService.getScriptProperties().setProperty(NPD_WORKING_LAST_EDIT_PROP, todayKey);
  } catch (err) {
    Logger.log("onEdit error: " + err);
  }
}

function npdWorkingWasEditedToday_() {
  const todayKey  = Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd");
  const lastEdit  = PropertiesService.getScriptProperties().getProperty(NPD_WORKING_LAST_EDIT_PROP);
  return lastEdit === todayKey;
}

/**
 * Returns true  → safe to proceed (either already fresh, or user confirmed YES)
 * Returns false → do NOT write to other sheets (user answered NO)
 *
 * Only call this from interactive (menu) code paths. Never call this from
 * the time-based trigger path — SpreadsheetApp.getUi() throws outside a
 * user session, which would break the automated run.
 */
function confirmProceedIfWorkingStale_() {
  if (npdWorkingWasEditedToday_()) return true;

  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    "⚠️ NPD Working belum terupdate hari ini",
    "Sepertinya belum ada perubahan data di sheet \"" + NPD_SNAPSHOT_CONFIG.inputSheetName +
    "\" hari ini.\n\nTetap lanjutkan proses menyimpan ke NPD Historical / Summary / Daily?",
    ui.ButtonSet.YES_NO
  );
  return response === ui.Button.YES;
}

// =============================================================================
// COMBINED DAILY FLOW
// =============================================================================
// Runs, in order: 1) Save Snapshot Today  2) Create Summary Today
// 3) Create NPD Daily (implemented in "NPD Daily.gs").
//
// showAlert=false (default) is used for the automatic time-based trigger,
// since UI alerts are not available outside a user session and would throw
// an error that stops the whole chain. Each step is wrapped in try/catch so
// one failure doesn't silently block the rest of the flow; errors are logged
// via Logger.log and, if running with alerts on, surfaced individually too.
//
// NOTE: createNpdDailySheet() lives in "NPD Daily.gs", not in this file.
// Do NOT redefine it here — Apps Script shares one global namespace across
// all .gs files in a project, so a duplicate top-level function name here
// would silently override (or be overridden by) the one in NPD Daily.gs.
//
// NOTE: this function itself does NOT do the freshness confirmation — that
// happens once, up front, in runNpdFullFlowFromMenu() for menu runs. The
// time-based trigger calls this function directly (bypassing the menu
// wrapper), so it never sees any confirmation dialog, exactly as intended.

function runNpdDailyFlow_(showAlert) {
  showAlert = !!showAlert;
  const errors = [];

  try {
    saveNpdDailySnapshot(showAlert);
  } catch (e) {
    Logger.log("runNpdDailyFlow_: saveNpdDailySnapshot failed — " + e);
    errors.push("Save Snapshot Today: " + e.message);
  }

  try {
    createNpdSummaryToday(showAlert);
  } catch (e) {
    Logger.log("runNpdDailyFlow_: createNpdSummaryToday failed — " + e);
    errors.push("Create Summary Today: " + e.message);
  }

  try {
    createNpdDailySheet(showAlert); // defined in NPD Daily.gs
  } catch (e) {
    Logger.log("runNpdDailyFlow_: createNpdDailySheet failed — " + e);
    errors.push("Create NPD Daily: " + e.message);
  }

  if (errors.length > 0) {
    Logger.log("runNpdDailyFlow_ completed with errors:\n" + errors.join("\n"));
  } else {
    Logger.log("runNpdDailyFlow_ completed successfully.");
  }

  return errors;
}

// Menu entry point — always shows a final confirmation in the UI.
// Also the ONLY place that asks the "is NPD Working stale?" question for the
// full flow — asked once here, not once per sub-step.
function runNpdFullFlowFromMenu() {
  if (!confirmProceedIfWorkingStale_()) {
    SpreadsheetApp.getUi().alert(
      "⏸️ Proses dibatalkan.\n\nNPD Historical, NPD Summary Today, dan NPD Daily tidak diubah."
    );
    return;
  }

  const errors = runNpdDailyFlow_(false); // suppress per-step alerts, show one summary alert instead

  if (errors.length > 0) {
    SpreadsheetApp.getUi().alert(
      "⚠️ NPD Flow finished with errors:\n\n" + errors.join("\n")
    );
  } else {
    SpreadsheetApp.getUi().alert(
      "✅ Full NPD flow completed successfully:\n\n1. Save Snapshot Today\n2. Create Summary Today\n3. Create NPD Daily"
    );
  }
}

// =============================================================================
// CORE FUNCTIONS
// =============================================================================

function saveNpdDailySnapshot(showAlert) {
  showAlert = showAlert === undefined ? true : !!showAlert;

  // Interactive, direct menu click ("💾 Save Snapshot Today") — ask if stale.
  // When called from runNpdDailyFlow_ (showAlert=false, either from the menu
  // full-flow wrapper which already asked once, or from the trigger which
  // must never ask), this check is skipped entirely.
  if (showAlert) {
    if (!confirmProceedIfWorkingStale_()) {
      SpreadsheetApp.getUi().alert("⏸️ Dibatalkan. Snapshot tidak disimpan.");
      return;
    }
  }

  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.inputSheetName);

  if (!inputSheet) throw new Error("Working sheet not found: " + NPD_SNAPSHOT_CONFIG.inputSheetName);

  const historySheet = getOrCreateSheet_(ss, NPD_SNAPSHOT_CONFIG.historySheetName);
  const inputInfo    = getHeaderInfo_(inputSheet);
  const lastRow      = inputSheet.getLastRow();

  if (lastRow < NPD_SNAPSHOT_CONFIG.firstDataRow) {
    if (showAlert) SpreadsheetApp.getUi().alert("No data to save.");
    return;
  }

  const todayDate = new Date();
  const todayText = Utilities.formatDate(todayDate, NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd");

  setupHistoryHeader_(historySheet, inputInfo.headers);
  deleteRowsByDate_(historySheet, todayText);

  const values       = inputSheet
    .getRange(NPD_SNAPSHOT_CONFIG.firstDataRow, 1, lastRow - NPD_SNAPSHOT_CONFIG.firstDataRow + 1, inputInfo.colCount)
    .getValues();

  const dateColIndex = getHeaderIndex_(inputInfo.headerMap, ["Date"]);
  const dateIndex    = dateColIndex >= 0 ? dateColIndex : 0;

  const output = values
    .map(row => ({ row, obj: rowToObject_(row, inputInfo.headerMap) }))
    .filter(item => item.obj.sku !== "" && shouldIncludeSkuByStatus_(item.obj))
    .map(item => {
      const newRow      = item.row.slice(0, inputInfo.colCount).map(cleanCellValue_);
      newRow[dateIndex] = todayDate;
      return newRow;
    });

  if (output.length === 0) {
    if (showAlert) SpreadsheetApp.getUi().alert("No valid NPD SKUs with status Available / NPD found to save.");
    return;
  }

  historySheet
    .getRange(historySheet.getLastRow() + 1, 1, output.length, inputInfo.colCount)
    .setValues(output);

  formatNpdSheet_(inputSheet);
  formatNpdSheet_(historySheet);

  if (showAlert) {
    SpreadsheetApp.getUi().alert(
      "✅ Snapshot saved successfully\n\nDate      : " + todayText + "\nTotal SKUs: " + output.length
    );
  }
}

// =============================================================================
// SUMMARY TODAY
// =============================================================================

function createNpdSummaryToday(showAlert) {
  showAlert = showAlert === undefined ? true : !!showAlert;

  // Same freshness gate as saveNpdDailySnapshot — only fires on a direct,
  // interactive menu click ("📊 Create Summary Today").
  if (showAlert) {
    if (!confirmProceedIfWorkingStale_()) {
      SpreadsheetApp.getUi().alert("⏸️ Dibatalkan. NPD Summary Today tidak diubah.");
      return;
    }
  }

  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.inputSheetName);

  if (!inputSheet) throw new Error("Working sheet not found: " + NPD_SNAPSHOT_CONFIG.inputSheetName);

  const summarySheet = getOrCreateSheet_(ss, NPD_SNAPSHOT_CONFIG.summarySheetName);
  resetSheet_(summarySheet);

  const todayText = Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "dd MMM yyyy");
  const inputInfo = getHeaderInfo_(inputSheet);
  const lastRow   = inputSheet.getLastRow();

  if (lastRow < NPD_SNAPSHOT_CONFIG.firstDataRow) {
    summarySheet.getRange("A1").setValue("No data available.");
    return;
  }

  const data = inputSheet
    .getRange(NPD_SNAPSHOT_CONFIG.firstDataRow, 1, lastRow - NPD_SNAPSHOT_CONFIG.firstDataRow + 1, inputInfo.colCount)
    .getValues();

  const rows = data
    .map(row => rowToObject_(row, inputInfo.headerMap))
    .filter(row => row.sku !== "" && shouldIncludeSkuByStatus_(row));

  // ---------- pre-compute metrics ----------
  const totalSku       = rows.length;
  const shopeeFilled   = rows.filter(r => r.shopee   !== "").length;
  const watsonFilled   = rows.filter(r => r.watson   !== "").length;
  const guardianFilled = rows.filter(r => r.guardian !== "").length;
  const sociollaFilled = rows.filter(r => r.sociolla !== "").length;

  const checkingData  = buildPricingMtCheckingTable_(rows);
  const checkingCount = (checkingData.length > 1 && checkingData[1][2] !== "No BA/MD checking needed")
    ? checkingData.length - 1 : 0;

  const unavailableData  = buildUnavailableChannelTable_(rows);
  const unavailableCount = (unavailableData.length > 1 && unavailableData[1][2] !== "No missing / unavailable price data")
    ? unavailableData.length - 1 : 0;

  const anomalyData  = buildAnomalyTable_(rows);
  const anomalyCount = (anomalyData.length > 1 && anomalyData[1][1] !== "No anomaly detected")
    ? anomalyData.length - 1 : 0;

  // ---------- column widths ----------
  [200, 160, 380, 130, 130, 160, 400, 320].forEach((w, i) => summarySheet.setColumnWidth(i + 1, w));

  let rc = 1;

  // ==========================================================================
  // MASTER HEADER
  // ==========================================================================
  rc = writeMasterHeader_(summarySheet, rc, todayText, totalSku);

  // ==========================================================================
  // SECTION 1 — KPI SCORECARD
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "1", "Overall Coverage Scorecard", THEME.sectionBgGreen);

  const kpiRows = [
    ["📦 Total Active NPD SKUs",        totalSku,        "100%",                            "SKUs with status Available / NPD",               "neutral"],
    ["🛒 Shopee Price Available",        shopeeFilled,    pctText_(shopeeFilled,   totalSku), "Primary price benchmark",                        shopeeFilled   === totalSku ? "good" : shopeeFilled   >= totalSku * 0.8 ? "warn" : "bad"],
    ["🏪 Watsons Price Available",       watsonFilled,    pctText_(watsonFilled,   totalSku), "Modern Trade channel",                           watsonFilled   >= totalSku * 0.8 ? "good" : watsonFilled   >= totalSku * 0.5 ? "warn" : "bad"],
    ["💊 Guardian Price Available",      guardianFilled,  pctText_(guardianFilled, totalSku), "Modern Trade channel",                           guardianFilled >= totalSku * 0.8 ? "good" : guardianFilled >= totalSku * 0.5 ? "warn" : "bad"],
    ["💄 Sociolla Price Available",      sociollaFilled,  pctText_(sociollaFilled, totalSku), "Online Beauty channel",                          sociollaFilled >= totalSku * 0.8 ? "good" : sociollaFilled >= totalSku * 0.5 ? "warn" : "bad"],
    ["🔍 Needs BA/MD Pricing Check",    checkingCount,   "",                                 "Verify tracking_product channel pricing",        checkingCount   === 0 ? "good" : checkingCount   <= 3 ? "warn" : "bad"],
    ["⚠️ Price Anomalies Detected",     anomalyCount,    "",                                 "Extreme price / possible data entry error",      anomalyCount    === 0 ? "good" : "bad"],
    ["❌ Product Not Yet Available",     unavailableCount,"",                                 "Not found in channel / source unavailable",      unavailableCount === 0 ? "good" : unavailableCount <= 5 ? "warn" : "bad"]
  ];

  rc = writeKpiScorecard_(summarySheet, rc, kpiRows);

  // ==========================================================================
  // SECTION 2 — CHANNEL PRICE COMPARISON
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "2", "Channel Price Position vs Shopee", THEME.sectionBgBlue);

  const channelSummaryStartRow = rc;
  const channelSummary = [
    ["Channel", "Valid SKUs\n(compared)", "Shopee Cheaper", "Shopee More\nExpensive", "Same Price", "Avg Gap (IDR)", "Weighted\n% Gap", "Position"]
  ];

  NPD_SNAPSHOT_CONFIG.channels.forEach(ch => {
    channelSummary.push(buildChannelSummaryRow_(ch.name, rows, ch.gapKey, ch.priceKey, ch.sourceKey));
  });
  
  rc = writeStyledTable_(summarySheet, rc, channelSummary, [false, true, true, true, true, true, true, false]);

  if (channelSummary.length > 1) {
    summarySheet.getRange(channelSummaryStartRow + 1, 6, channelSummary.length - 1, 1).setNumberFormat("#,##0");
    summarySheet.getRange(channelSummaryStartRow + 1, 7, channelSummary.length - 1, 1).setNumberFormat("0.00%");
  }

  applyChannelSummaryConditionalFormat_(summarySheet, channelSummaryStartRow, channelSummary.length);
  rc++;

  // ==========================================================================
  // SECTION 3 — PRICE SOURCE USAGE
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "3", "Price Source Usage", THEME.sectionBgGreen);
  rc = writeStyledTable_(summarySheet, rc, buildSourceUsageTable_(rows), [false, false, false, true]);
  rc++;

  // ==========================================================================
  // SECTION 4 — TOP MORE EXPENSIVE THAN SHOPEE
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "4", "Top SKUs More Expensive than Shopee (per Channel)", THEME.sectionBgRed);

  const higherStartRow = rc;
  const higherData     = buildTopComparisonTable_(rows, "higher");
  rc = writeStyledTable_(summarySheet, rc, higherData, [false, false, false, true, true, true, true]);
  formatPriceComparisonTable_(summarySheet, higherStartRow, higherData.length);
  applyComparisonPctConditionalFormat_(summarySheet, higherStartRow, higherData.length, "higher");
  rc++;

  // ==========================================================================
  // SECTION 5 — TOP CHEAPER THAN SHOPEE
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "5", "Top SKUs Cheaper than Shopee (per Channel)", THEME.sectionBgGreen);

  const lowerStartRow = rc;
  const lowerData     = buildTopComparisonTable_(rows, "lower");
  rc = writeStyledTable_(summarySheet, rc, lowerData, [false, false, false, true, true, true, true]);
  formatPriceComparisonTable_(summarySheet, lowerStartRow, lowerData.length);
  applyComparisonPctConditionalFormat_(summarySheet, lowerStartRow, lowerData.length, "lower");
  rc++;

  // ==========================================================================
  // SECTION 6 — BA/MD CHECKING
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "6", "BA / MD Pricing Check Needed", THEME.sectionBgAmber);

  const checkingStartRow = rc;
  rc = writeStyledTable_(summarySheet, rc, checkingData, [false, false, false, false, true, false, false]);
  formatActionTable_(summarySheet, checkingStartRow, checkingData.length, "#FFF3CD");
  rc++;

  // ==========================================================================
  // SECTION 7 — ANOMALY
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "7", "Price Anomalies Detected", THEME.sectionBgRed);
  rc = writeStyledTable_(summarySheet, rc, anomalyData, [false, false, false, true, true, false]);
  rc++;

  // ==========================================================================
  // SECTION 8 — UNAVAILABLE / MISSING
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "8", "Products Not Yet Available / Missing Price", THEME.sectionBgAmber);
  rc = writeStyledTable_(summarySheet, rc, unavailableData, [false, false, false, false, false, false]);
  rc++;

  // ==========================================================================
  // SECTION 9 — KEY INSIGHTS
  // ==========================================================================
  rc = writeSectionTitle_(summarySheet, rc, "9", "Key Insights & Action Summary", THEME.sectionBgBlue);

  const insights    = buildKeyInsights_(rows, checkingCount, unavailableCount, anomalyCount);
  const insightData = insights.map((item, i) => ["  " + (i + 1) + ".  " + item]);
  rc = writeInsightBlock_(summarySheet, rc, insightData);

  applyGlobalSummaryFormat_(summarySheet);

  if (showAlert) SpreadsheetApp.getUi().alert("✅ NPD Summary Today created / updated successfully.");
}

// =============================================================================
// SUMMARY WRITING HELPERS
// =============================================================================

function writeMasterHeader_(sheet, startRow, todayText, totalSku) {
  sheet.getRange(startRow, 1, 1, 8).merge()
    .setValue("NPD PRICING MT — UPDATE SUMMARY")
    .setFontFamily(THEME.fontFamily)
    .setFontWeight("bold")
    .setFontSize(18)
    .setFontColor(THEME.headerFg)
    .setBackground(THEME.headerBg)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(startRow, 48);

  sheet.getRange(startRow + 1, 1, 1, 8).merge()
    .setValue("📅  Update Date: " + todayText + "     |     SKU Filter: Available & NPD     |     Total Active SKUs: " + totalSku)
    .setFontFamily(THEME.fontFamily)
    .setFontWeight("bold")
    .setFontSize(11)
    .setFontColor(THEME.subHeaderFg)
    .setBackground(THEME.subHeaderBg)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(startRow + 1, 30);

  sheet.setRowHeight(startRow + 2, 10);
  return startRow + 3;
}

function writeSectionTitle_(sheet, startRow, number, title, bgColor) {
  sheet.getRange(startRow, 1, 1, 8).merge()
    .setValue("  " + number + "   " + title.toUpperCase())
    .setFontFamily(THEME.fontFamily)
    .setFontWeight("bold")
    .setFontSize(11)
    .setFontColor(THEME.sectionFg)
    .setBackground(bgColor)
    .setHorizontalAlignment("left")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(startRow, 28);
  return startRow + 1;
}

function writeKpiScorecard_(sheet, startRow, kpiRows) {
  sheet.getRange(startRow, 1, 1, 4)
    .setValues([["Metric", "Value", "Coverage %", "Notes"]])
    .setFontFamily(THEME.fontFamily)
    .setFontWeight("bold")
    .setFontSize(10)
    .setFontColor(THEME.tableHeaderFg)
    .setBackground(THEME.tableHeaderBg)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setBorder(true, true, true, true, true, true, THEME.borderColor, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(startRow, 24);

  const bgMap = { good: THEME.kpiBgGood, warn: THEME.kpiBgWarn, bad: THEME.kpiBgBad, neutral: "#FFFFFF" };
  const fgMap = { good: THEME.kpiFgGood, warn: THEME.kpiFgWarn, bad: THEME.kpiFgBad, neutral: "#333333" };

  kpiRows.forEach((item, i) => {
    const [label, value, pct, note, status] = item;
    const row = startRow + 1 + i;
    const bg  = bgMap[status] || "#FFFFFF";
    const fg  = fgMap[status] || "#333333";

    sheet.getRange(row, 1, 1, 4)
      .setValues([[label, value, pct, note]])
      .setBackground(bg)
      .setFontColor(fg)
      .setFontFamily(THEME.fontFamily)
      .setFontSize(10)
      .setVerticalAlignment("middle")
      .setBorder(true, true, true, true, true, true, THEME.borderColor, SpreadsheetApp.BorderStyle.SOLID);

    sheet.getRange(row, 1).setHorizontalAlignment("left").setFontWeight("bold");
    sheet.getRange(row, 2).setHorizontalAlignment("center").setFontWeight("bold").setFontSize(12);
    sheet.getRange(row, 3).setHorizontalAlignment("center");
    sheet.getRange(row, 4).setHorizontalAlignment("left").setFontColor("#555555");
    sheet.setRowHeight(row, 28);
  });

  sheet.getRange(startRow, 1, kpiRows.length + 1, 4)
    .setBorder(true, true, true, true, null, null, THEME.borderColor, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  return startRow + kpiRows.length + 2;
}

function writeStyledTable_(sheet, startRow, values, centerCols) {
  const numRows = values.length;
  const numCols = values[0].length;

  sheet.getRange(startRow, 1, numRows, numCols).setValues(values);

  sheet.getRange(startRow, 1, 1, numCols)
    .setFontFamily(THEME.fontFamily)
    .setFontWeight("bold")
    .setFontSize(10)
    .setFontColor(THEME.tableHeaderFg)
    .setBackground(THEME.tableHeaderBg)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);
  sheet.setRowHeight(startRow, 36);

  for (let r = 1; r < numRows; r++) {
    sheet.getRange(startRow + r, 1, 1, numCols)
      .setFontFamily(THEME.fontFamily)
      .setFontSize(10)
      .setBackground(r % 2 === 0 ? THEME.rowAlt2 : THEME.rowAlt1)
      .setVerticalAlignment("middle")
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    sheet.setRowHeight(startRow + r, 24);

    for (let c = 0; c < numCols; c++) {
      sheet.getRange(startRow + r, c + 1)
        .setHorizontalAlignment((centerCols && centerCols[c]) ? "center" : "left");
    }
  }

  sheet.getRange(startRow, 1, numRows, numCols)
    .setBorder(true, true, true, true, true, true, THEME.borderColor, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(startRow, 1, numRows, numCols)
    .setBorder(true, true, true, true, null, null, THEME.borderColor, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  return startRow + numRows + 1;
}

function writeInsightBlock_(sheet, startRow, insightData) {
  const numRows   = insightData.length;
  const textLines = insightData.map(row => row[0]).join("\n\n");

  sheet.getRange(startRow, 1, numRows, 8).merge();
  sheet.getRange(startRow, 1)
    .setValue(textLines)
    .setFontFamily(THEME.fontFamily)
    .setFontSize(10)
    .setFontColor("#1B4332")
    .setBackground("#F0FDF4")
    .setHorizontalAlignment("left")
    .setVerticalAlignment("top")
    .setWrap(true)
    .setBorder(true, true, true, true, null, null, THEME.borderColor, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sheet.setRowHeight(startRow, Math.max(numRows * 52, 80));
  return startRow + 2;
}

function applyGlobalSummaryFormat_(sheet) {
  sheet.setFrozenRows(3);
  sheet.setHiddenGridlines(true);
  sheet.getDataRange().setFontFamily(THEME.fontFamily).setFontSize(10);
}

// =============================================================================
// CONDITIONAL FORMATTING — SUMMARY
// =============================================================================

function applyChannelSummaryConditionalFormat_(sheet, headerRow, numRows) {
  if (numRows <= 1) return;
  const pctRange = sheet.getRange(headerRow + 1, 7, numRows - 1, 1);
  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0.05).setBackground(THEME.cfPositiveBg).setRanges([pctRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(-0.05, 0.05).setBackground("#FFF3CD").setRanges([pctRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(-0.05).setBackground(THEME.cfNegativeBg).setRanges([pctRange]).build()
  ];
  sheet.setConditionalFormatRules(sheet.getConditionalFormatRules().concat(rules));
}

function applyComparisonPctConditionalFormat_(sheet, headerRow, numRows, mode) {
  if (numRows <= 1) return;
  const pctRange = sheet.getRange(headerRow + 1, 7, numRows - 1, 1);
  const rules = mode === "higher"
    ? [SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground(THEME.cfPositiveBg).setRanges([pctRange]).build()]
    : [SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setBackground(THEME.cfNegativeBg).setRanges([pctRange]).build()];
  sheet.setConditionalFormatRules(sheet.getConditionalFormatRules().concat(rules));
}

// =============================================================================
// DATA BUILDERS
// =============================================================================

function buildChannelSummaryRow_(channelName, rows, gapKey, priceKey, sourceKey) {
  const validRows = rows.filter(r =>
    r[gapKey]   !== "" &&
    r.shopee    !== "" &&
    r[priceKey] !== "" &&
    isPricingMtComparisonEligible_(r[sourceKey]) &&
    !isPriceAnomaly_(r.shopee, r[priceKey])
  );

  const higher  = validRows.filter(r => r[gapKey] > 0).length;
  const lower   = validRows.filter(r => r[gapKey] < 0).length;
  const same    = validRows.filter(r => r[gapKey] === 0).length;
  const avgGap  = average_(validRows.map(r => r[gapKey]));

  const totalGap    = validRows.reduce((s, r) => s + r[gapKey], 0);
  const totalShopee = validRows.reduce((s, r) => s + r.shopee,  0);
  const weightedPct = totalShopee === 0 ? "" : totalGap / totalShopee;

  let position = "Relatively Same";
  if (weightedPct !== "" && weightedPct >  0.05) position = "Shopee cheaper";
  if (weightedPct !== "" && weightedPct < -0.05) position = "LOWER than Shopee on average"; // The original code had a typo here, it should be "Shopee more expensive"
  if (weightedPct !== "" && weightedPct < -0.05) position = "Shopee more expensive";

  return [channelName, validRows.length, higher, lower, same, avgGap, weightedPct, position];
}

function buildSourceUsageTable_(rows) {
  const output = [["Channel", "Source Category", "Source Detail", "SKU Count"]];

  NPD_SNAPSHOT_CONFIG.channels.forEach(channel => {
    const countMap = new Map();
    rows.forEach(r => {
      const source   = r[channel.sourceKey] || "No Source";
      const category = getSourceCategory_(source);
      const key      = category + "||" + source;
      countMap.set(key, (countMap.get(key) || 0) + 1);
    });
    Array.from(countMap.keys()).sort().forEach(key => {
      const parts = key.split("||");
      output.push([channel.name, parts[0], parts[1], countMap.get(key)]);
    });
  });

  if (output.length === 1) output.push(["-", "-", "No source data", ""]);
  return output;
}

function buildPricingMtCheckingTable_(rows) {
  const output = [["Channel", "NPD SKU", "NPD Name", "SKU Status", "Current Price", "Source Note", "Recommended Action"]];

  NPD_SNAPSHOT_CONFIG.channels.forEach(channel => {
    rows.forEach(r => {
      const source    = r[channel.sourceKey] || "";
      const price     = r[channel.priceKey];
      const needCheck = isSourceChecking_(source) || (price === "" && !isSourceUnavailable_(source));

      if (needCheck) {
        output.push([
          channel.name, r.sku, r.name, r.statusSku, price,
          source || "No Source",
          "BA/MD should verify whether this SKU is available in channel. If available, input / update pricing_guardian / pricing_watsons / pricing_sociolla in tracking_product."
        ]);
      }
    });
  });

  if (output.length === 1) output.push(["-", "-", "No BA/MD checking needed", "-", "", "-", "-"]);
  return output;
}

function buildUnavailableChannelTable_(rows) {
  const output = [["Channel", "NPD SKU", "NPD Name", "SKU Status", "Source Note", "Recommended Action"]];

  NPD_SNAPSHOT_CONFIG.channels.forEach(channel => {
    rows.forEach(r => {
      const source = r[channel.sourceKey] || "";
      const price  = r[channel.priceKey];

      if (isSourceUnavailable_(source) || price === "") {
        output.push([
          channel.name, r.sku, r.name, r.statusSku,
          source || "No Source",
          isSourceUnavailable_(source)
            ? "Product not yet available in this channel. No price input needed until the product is listed."
            : "Price is still empty. Check tracking_product channel pricing columns and ensure the source formula is pulling the correct channel price."
        ]);
      }
    });
  });

  if (output.length === 1) output.push(["-", "-", "No missing / unavailable price data", "-", "-", "-"]);
  return output;
}

function buildAnomalyTable_(rows) {
  const output = [["Channel", "NPD SKU", "NPD Name", "Shopee Price", "Channel Price", "Anomaly Reason"]];

  NPD_SNAPSHOT_CONFIG.channels.forEach(channel => {
    rows.forEach(r => {
      const price  = r[channel.priceKey];
      const reason = getPriceAnomalyReason_(r.shopee, price);
      if (reason !== "") output.push([channel.name, r.sku, r.name, r.shopee, price, reason]);
    });
  });

  if (output.length === 1) output.push(["-", "No anomaly detected", "-", "", "", "-"]);
  return output;
}

function buildTopComparisonTable_(rows, mode) {
  const output = [["Channel", "NPD SKU", "NPD Name", "Shopee Price", "Channel Price", "Gap (IDR)", "Gap %"]];

  NPD_SNAPSHOT_CONFIG.channels.forEach(channel => {
    let filtered = rows.filter(r =>
      r[channel.gapKey]  !== "" &&
      r[channel.pctKey]  !== "" &&
      r.shopee            !== "" &&
      r[channel.priceKey] !== "" &&
      isPricingMtComparisonEligible_(r[channel.sourceKey]) &&
      !isPriceAnomaly_(r.shopee, r[channel.priceKey])
    );

    if (mode === "higher") {
      filtered = filtered.filter(r => r[channel.gapKey] > 0).sort((a, b) => b[channel.pctKey] - a[channel.pctKey]);
    } else {
      filtered = filtered.filter(r => r[channel.gapKey] < 0).sort((a, b) => a[channel.pctKey] - b[channel.pctKey]);
    }

    filtered.slice(0, 10).forEach(r => {
      output.push([channel.name, r.sku, r.name, r.shopee, r[channel.priceKey], r[channel.gapKey], r[channel.pctKey]]);
    });
  });

  if (output.length === 1) output.push(["-", "-", "No valid data available", "", "", "", ""]);
  return output;
}

function buildKeyInsights_(rows, checkingCount, unavailableCount, anomalyCount) {
  const insights = [];

  insights.push(
    "This summary only includes SKUs with status_sku Available / NPD. Channel pricing is routed through tracking_product pricing columns."
  );

  if (anomalyCount > 0) {
    insights.push(
      "‼ " + anomalyCount + " price anomal" + (anomalyCount === 1 ? "y" : "ies") + " detected (possible data entry error / missing zero). Please verify in Section 7."
    );
  }

  if (checkingCount > 0) {
    insights.push(
      "🔍 " + checkingCount + " SKU-channel combination" + (checkingCount === 1 ? "" : "s") + " flagged for BA/MD check. Please confirm availability in channel; if available, update tracking_product channel pricing."
    );
  }

  if (unavailableCount > 0) {
    insights.push(
      "❌ " + unavailableCount + " SKU-channel combination" + (unavailableCount === 1 ? "" : "s") + " not yet available or missing price. Items with an 'unavailable' source do not need to be treated as active missing prices."
    );
  }

  NPD_SNAPSHOT_CONFIG.channels.forEach(channel => {
    const validRows = rows.filter(r =>
      r[channel.gapKey]  !== "" &&
      r.shopee            !== "" &&
      r[channel.priceKey] !== "" &&
      isPricingMtComparisonEligible_(r[channel.sourceKey]) &&
      !isPriceAnomaly_(r.shopee, r[channel.priceKey])
    );

    if (validRows.length === 0) {
      insights.push(channel.name + ": no valid price data available for comparison against Shopee.");
      return;
    }

    const higher      = validRows.filter(r => r[channel.gapKey] > 0).length;
    const lower       = validRows.filter(r => r[channel.gapKey] < 0).length;
    const totalGap    = validRows.reduce((s, r) => s + r[channel.gapKey], 0);
    const totalShopee = validRows.reduce((s, r) => s + r.shopee, 0);
    const wPct        = totalShopee === 0 ? 0 : totalGap / totalShopee;

    let pos = "roughly in line with Shopee";
    if (wPct >  0.05) pos = "HIGHER than Shopee on average";
    if (wPct < -0.05) pos = "LOWER than Shopee on average";

    insights.push(
      channel.name + ": prices are " + pos + " (weighted gap " + formatPercentText_(wPct) +
      "). Higher SKUs: " + higher + " | Lower SKUs: " + lower + " out of " + validRows.length + " valid SKUs."
    );
  });

  return insights;
}

// =============================================================================
// TABLE FORMATTING HELPERS
// =============================================================================

function formatPriceComparisonTable_(sheet, headerRow, numRows) {
  if (numRows <= 1) return;
  sheet.getRange(headerRow + 1, 4, numRows - 1, 3).setNumberFormat("#,##0");
  sheet.getRange(headerRow + 1, 7, numRows - 1, 1).setNumberFormat("0.00%");
}

function formatActionTable_(sheet, headerRow, numRows, bgColor) {
  if (numRows <= 1) return;
  sheet.getRange(headerRow + 1, 1, numRows - 1, 7)
    .setBackground(bgColor || "#FFF3CD")
    .setWrap(true);
  sheet.getRange(headerRow + 1, 5, numRows - 1, 1).setNumberFormat("#,##0");
}

// =============================================================================
// NOTE: NPD DAILY SHEET
// =============================================================================
// createNpdDailySheet() is intentionally NOT defined in this file.
// It lives in "NPD Daily.gs", which already has a more complete
// implementation (includes status_sku column, sorts SKUs by segment,
// draws a separator border between SKU groups). Keeping only one
// definition avoids Apps Script's duplicate-function-name conflict.

// =============================================================================
// NPD WORKING / HISTORICAL FORMATTING
// =============================================================================

function formatNpdWorkingSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.inputSheetName);
  if (!sheet) throw new Error("Sheet not found: " + NPD_SNAPSHOT_CONFIG.inputSheetName);
  formatNpdSheet_(sheet);
}

function formatNpdHistoricalSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet_(ss, NPD_SNAPSHOT_CONFIG.historySheetName);
  formatNpdSheet_(sheet);
}

function formatBothNpdSheets() {
  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet  = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.inputSheetName);
  const historySheet= ss.getSheetByName(NPD_SNAPSHOT_CONFIG.historySheetName);
  if (inputSheet)   formatNpdSheet_(inputSheet);
  if (historySheet) formatNpdSheet_(historySheet);
  SpreadsheetApp.getUi().alert("✅ NPD Working and NPD Historical formatting applied successfully.");
}

function formatNpdSheet_(sheet) {
  const info     = getHeaderInfo_(sheet);
  const colCount = info.colCount;
  if (colCount < 1) return;

  const lastRow = Math.max(sheet.getLastRow(), 2);
  const maxRows = sheet.getMaxRows();

  sheet.showColumns(1, colCount);
  sheet.setFrozenRows(1);
  sheet.setHiddenGridlines(true);

  sheet.getRange(1, 1, 1, colCount)
    .setFontFamily(THEME.fontFamily)
    .setFontWeight("bold")
    .setFontSize(10)
    .setBackground(THEME.headerBg)
    .setFontColor(THEME.headerFg)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);
  sheet.setRowHeight(1, 44);

  sheet.getRange(2, 1, Math.max(maxRows - 1, 1), colCount)
    .setFontFamily(THEME.fontFamily)
    .setFontSize(10)
    .setVerticalAlignment("middle");

  for (let r = 2; r <= lastRow; r++) {
    sheet.getRange(r, 1, 1, colCount).setBackground(r % 2 === 0 ? THEME.rowAlt2 : THEME.rowAlt1);
  }

  formatColumnByHeaders_(sheet, info.headerMap, ["Date"], "m/d/yyyy", "center");

  ["price_shopee","pricing_shopee","price_watson","price_guardian","price_sociolla","srp","price_srp","shopee_vs_watson","shopee_vs_guardian","shopee_vs_sociolla"]
    .forEach(h => formatColumnByHeaders_(sheet, info.headerMap, [h], "#,##0", "right"));

  ["percentage_watson","percentage_guardian","percentage_sociolla"]
    .forEach(h => formatColumnByHeaders_(sheet, info.headerMap, [h], "0.00%", "right"));

  ["price_watson_source","price_guardian_source","price_sociolla_source","NPD Name","link_shopee","status_sku","Segment"]
    .forEach(h => formatColumnByHeaders_(sheet, info.headerMap, [h], null, "left"));

  sheet.getRange(1, 1, lastRow, colCount)
    .setBorder(true, true, true, true, true, true, THEME.borderColor, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(1, 1, 1, colCount)
    .setBorder(true, true, true, true, null, null, "#1B4332", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  const existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();
  sheet.getRange(1, 1, lastRow, colCount).createFilter();

  setColumnWidthByHeaders_(sheet, info.headerMap, ["Date"],          105);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["Type"],          185);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["NPD SKU-GROUP"], 180);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["NPD SKU"],       160);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["NPD Name"],      420);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["Segment"],       160);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["Isi (Ml/G)", "Isi"], 100);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["status_sku"],    130);
  setColumnWidthByHeaders_(sheet, info.headerMap, ["link_shopee"],   320);

  ["price_shopee","pricing_shopee","price_watson","price_guardian","price_sociolla","srp","price_srp"]
    .forEach(h => setColumnWidthByHeaders_(sheet, info.headerMap, [h], 125));

  ["price_watson_source","price_guardian_source","price_sociolla_source"]
    .forEach(h => setColumnWidthByHeaders_(sheet, info.headerMap, [h], 240));

  ["shopee_vs_watson","percentage_watson","shopee_vs_guardian","percentage_guardian","shopee_vs_sociolla","percentage_sociolla"]
    .forEach(h => setColumnWidthByHeaders_(sheet, info.headerMap, [h], 150));

  applyNpdConditionalFormatting_(sheet, info.headerMap);
}

function applyNpdConditionalFormatting_(sheet, headerMap) {
  const maxRows = sheet.getMaxRows();
  const rules   = [];

  ["shopee_vs_watson","percentage_watson","shopee_vs_guardian","percentage_guardian","shopee_vs_sociolla","percentage_sociolla"]
    .forEach(header => {
      const colIndex = getHeaderIndex_(headerMap, [header]);
      if (colIndex < 0) return;
      const range = sheet.getRange(2, colIndex + 1, Math.max(maxRows - 1, 1), 1);
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground(THEME.cfPositiveBg).setFontColor("#000000").setRanges([range]).build());
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setBackground(THEME.cfNegativeBg).setFontColor("#000000").setRanges([range]).build());
      rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(0).setBackground(THEME.cfNeutralBg).setFontColor("#000000").setRanges([range]).build());
    });

  sheet.setConditionalFormatRules(rules);
}

// =============================================================================
// TRIGGER
// =============================================================================
// This is the ONLY entry point the time-based trigger calls. It intentionally
// bypasses runNpdFullFlowFromMenu()'s confirmation dialog — showAlert is
// left undefined/false here, so runNpdDailyFlow_ never touches
// confirmProceedIfWorkingStale_() and just runs straight through at 18:00,
// no matter whether NPD Working was updated today or not.

function createDailyNpdSnapshotTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "saveNpdDailySnapshot" || t.getHandlerFunction() === "runNpdDailyFlow_")
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger("runNpdDailyFlow_")
    .timeBased()
    .everyDays(1)
    .atHour(18)
    .nearMinute(0)
    .inTimezone(NPD_SNAPSHOT_CONFIG.timezone)
    .create();

  SpreadsheetApp.getUi().alert(
    "⏰ Daily trigger created successfully.\n\nEvery day at approximately 18:00 WIB, the trigger will run:\n1. Save Snapshot Today\n2. Create Summary Today\n3. Create NPD Daily\n\nNote: the automated trigger always runs straight through — it never asks for confirmation, even if NPD Working hasn't been touched that day."
  );
}

function getLastArchivedShopeePricesBulk_(ss, skuKeys) {
  const histSheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.historySheetName);
  if (!histSheet) return {};

  const histInfo = getHeaderInfo_(histSheet);
  const lastRow = histSheet.getLastRow();
  if (lastRow < 3) return {};

  const rows = histSheet.getRange(2, 1, lastRow - 1, histInfo.colCount).getValues();
  const todayKey = Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd");
  
  const lastPrices = {};
  const skuSet = new Set(skuKeys);

  // Rows are sorted by Date (ascending), so iterate backwards to find the most recent
  for (let i = rows.length - 1; i >= 0; i--) {
    const obj = rowToObject_(rows[i], histInfo.headerMap);
    const skuKey = normalizeSkuKey_(obj.sku);
    
    if (skuSet.has(skuKey) && !lastPrices[skuKey]) {
      const dateKey = Utilities.formatDate(new Date(obj.date), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd");
      if (dateKey !== todayKey) {
        lastPrices[skuKey] = toNumber_(obj.shopee);
      }
    }
  }
  return lastPrices;
}

function rowToObject_(row, headerMap) {
  return {
    date:          cleanCellValue_(getByHeaders_(row, headerMap, ["Date"])),
    type:          cleanCellText_(getByHeaders_(row, headerMap, ["Type"])),
    group:         cleanCellText_(getByHeaders_(row, headerMap, ["NPD SKU-GROUP", "NPD SKU GROUP"])),
    sku:           cleanCellText_(getByHeaders_(row, headerMap, ["NPD SKU", "SKU"])),
    name:          cleanCellText_(getByHeaders_(row, headerMap, ["NPD Name", "Name"])),
    category:      cleanCellText_(getByHeaders_(row, headerMap, ["Category"])),
    segment:       cleanCellText_(getByHeaders_(row, headerMap, ["Segment"])),
    subsegment:    cleanCellText_(getByHeaders_(row, headerMap, ["Subsegment", "Sub Segment", "Sub-Segment"])),
    isi:           cleanCellText_(getByHeaders_(row, headerMap, ["Isi (Ml/G)", "Isi"])),
    statusSku:     cleanCellText_(getByHeaders_(row, headerMap, ["status_sku", "SKU Status", "Product Status"])),
    linkShopee:    cleanCellValue_(getByHeaders_(row, headerMap, ["link_shopee", "Shopee Link"])),
    shopee:        toNumber_(getByHeaders_(row, headerMap, ["price_shopee", "pricing_shopee"])),
    watson:        toNumber_(getByHeaders_(row, headerMap, ["price_watson"])),
    watsonSource:  cleanCellText_(getByHeaders_(row, headerMap, ["price_watson_source"])),
    guardian:      toNumber_(getByHeaders_(row, headerMap, ["price_guardian"])),
    guardianSource:cleanCellText_(getByHeaders_(row, headerMap, ["price_guardian_source"])),
    sociolla:      toNumber_(getByHeaders_(row, headerMap, ["price_sociolla"])),
    sociollaSource:cleanCellText_(getByHeaders_(row, headerMap, ["price_sociolla_source"])),
    srp:           toNumber_(getByHeaders_(row, headerMap, ["srp", "SRP", "price_srp", "pricing_srp"])),
    gapWatson:     toNumber_(getByHeaders_(row, headerMap, ["shopee_vs_watson"])),
    pctWatson:     toNumber_(getByHeaders_(row, headerMap, ["percentage_watson"])),
    gapGuardian:   toNumber_(getByHeaders_(row, headerMap, ["shopee_vs_guardian"])),
    pctGuardian:   toNumber_(getByHeaders_(row, headerMap, ["percentage_guardian"])),
    gapSociolla:   toNumber_(getByHeaders_(row, headerMap, ["shopee_vs_sociolla"])),
    pctSociolla:   toNumber_(getByHeaders_(row, headerMap, ["percentage_sociolla"])),
    imageUrl:      cleanCellText_(getByHeaders_(row, headerMap, ["Image URL", "image_url"])),
    lastUpdated:   cleanCellValue_(getByHeaders_(row, headerMap, ["last_updated", "lastUpdated"]))
  };
}

function shouldIncludeSkuByStatus_(row) {
  return isUsableSku_(row.sku);
}

function getTrackStatusBySku_(ss) {
  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) return null;

  const trackInfo = getHeaderInfo_(trackSheet);
  const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const statusIdx = getHeaderIndex_(trackInfo.headerMap, ["track_status", "Track Status", "tracking_status"]);
  const lastRow = trackSheet.getLastRow();

  if (skuIdx < 0 || statusIdx < 0 || lastRow < 2) return null;

  const trackValues = trackSheet.getRange(2, 1, lastRow - 1, trackInfo.colCount).getValues();
  const statusBySku = new Map();
  trackValues.forEach(row => {
    const skuKey = normalizeSkuKey_(row[skuIdx]);
    if (skuKey !== "") {
      const rawVal = row[statusIdx];
      const valStr = String(rawVal).trim().toLowerCase();
      const isNo = valStr === "no" || valStr === "false" || rawVal === false;
      statusBySku.set(skuKey, isNo ? "no" : "yes");
    }
  });

  return statusBySku;
}

function shouldIncludeSkuByTrackStatus_(sku, statusBySku) {
  if (!statusBySku) return true;
  return statusBySku.get(normalizeSkuKey_(sku)) === "yes";
}

// =============================================================================
// PRICE / SOURCE HELPERS
// =============================================================================

/**
 * A row is eligible for price comparison if:
 * - Source is not "unavailable" (product genuinely not in channel)
 * - Source is not empty / "No Source" (origin of price unknown)
 * - "checking" / "price check" sources ARE allowed if the caller has already
 *   confirmed price !== "". These SKUs also appear in the BA/MD checking table.
 */
function isPricingMtComparisonEligible_(source) {
  if (isSourceUnavailable_(source)) return false;
  const text = cleanCellText_(source);
  return text !== "" && text !== "No Source";
}

function getSourceCategory_(source) {
  const text = cleanCellText_(source);
  const lower = text.toLowerCase();

  if (isSourceUnavailable_(source))       return "Not Available / Not Listed";
  if (isSourceChecking_(source))          return "Needs BA/MD Check / On Check";
  if (text === "")                       return "No Source";
  if (lower.includes("tracking_product")) return "tracking_product";
  if (lower.includes("pricing_mt"))       return "pricing_mt";
  return "Other";
}

function isSourceChecking_(source) {
  const text = cleanCellText_(source).toLowerCase();
  return (
    text.includes("checking")     ||
    text.includes("price check")  ||
    text.includes("on check")     ||
    text.includes("perlu check")  ||
    text.includes("perlu dicek")
  );
}

function isSourceUnavailable_(source) {
  const text = cleanCellText_(source).toLowerCase();
  return (
    text.includes("product belum tersedia")      ||
    text.includes("belum tersedia di channel")   ||
    text.includes("tidak ditemukan")             ||
    text.includes("not found")                   ||
    text.includes("not available")               ||
    text.includes("unavailable")                 ||
    text.includes("not listed")
  );
}

function isPriceAnomaly_(shopeePrice, channelPrice) {
  return getPriceAnomalyReason_(shopeePrice, channelPrice) !== "";
}

function getPriceAnomalyReason_(shopeePrice, channelPrice) {
  if (!isValidNumber_(shopeePrice) || shopeePrice <= 0) return "";
  if (channelPrice === "") return "";
  if (!isValidNumber_(channelPrice)) return "Channel price is not numeric";
  if (channelPrice === 0) return "Channel price is 0 — likely a missing price or lookup issue";
  if (channelPrice < 0)  return "Channel price is negative";

  const config  = NPD_SNAPSHOT_CONFIG.anomaly;
  const gapPct  = (channelPrice - shopeePrice) / shopeePrice;
  const corrected = channelPrice * config.missingZeroMultiplier;
  const looksReasonable =
    corrected >= shopeePrice * config.correctedMinRatio &&
    corrected <= shopeePrice * config.correctedMaxRatio;

  if (channelPrice < config.lowPriceThreshold && shopeePrice >= config.shopeeMinBenchmark && looksReasonable) {
    return "Potential missing zero — channel price × 10 is closer to Shopee price";
  }
  if (gapPct <= config.extremeLowPctThreshold) {
    return "Extreme low price vs Shopee — please verify source input";
  }
  return "";
}

// =============================================================================
// SHEET / HEADER UTILITIES
// =============================================================================

function getHeaderInfo_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return { headers: [], headerMap: {}, colCount: 0 };

  const rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let colCount     = rawHeaders.length;
  while (colCount > 0 && String(rawHeaders[colCount - 1]).trim() === "") colCount--;

  const headers   = rawHeaders.slice(0, colCount);
  const headerMap = {};
  headers.forEach((h, i) => {
    const key = normalizeHeaderKey_(h);
    if (key !== "" && headerMap[key] === undefined) headerMap[key] = i;
  });
  return { headers, headerMap, colCount };
}

function getByHeaders_(row, headerMap, names) {
  const index = getHeaderIndex_(headerMap, names);
  return index >= 0 ? row[index] : "";
}

function getHeaderIndex_(headerMap, names) {
  for (const name of names) {
    const key = normalizeHeaderKey_(name);
    if (headerMap[key] !== undefined) return headerMap[key];
  }
  return -1;
}

function setupHistoryHeader_(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight("bold")
    .setBackground(THEME.headerBg)
    .setFontColor(THEME.headerFg);
}

function deleteRowsByDate_(sheet, dateText) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  const info      = getHeaderInfo_(sheet);
  const dateIndex = getHeaderIndex_(info.headerMap, ["Date"]);
  if (dateIndex < 0) return;

  const dates = sheet.getRange(2, dateIndex + 1, lastRow - 1, 1).getValues();
  
  // Find ranges of contiguous rows to delete
  const deleteRanges = [];
  let currentStart = -1;
  let currentCount = 0;

  for (let i = dates.length - 1; i >= 0; i--) {
    const value      = dates[i][0];
    const normalized = value instanceof Date
      ? Utilities.formatDate(value, NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd")
      : String(value).trim();
    
    if (normalized === dateText) {
      const rowNum = i + 2;
      if (currentStart === -1) {
        currentStart = rowNum;
        currentCount = 1;
      } else if (rowNum === currentStart - 1) {
        currentStart = rowNum;
        currentCount++;
      } else {
        deleteRanges.push({ start: currentStart, count: currentCount });
        currentStart = rowNum;
        currentCount = 1;
      }
    } else {
      if (currentStart !== -1) {
        deleteRanges.push({ start: currentStart, count: currentCount });
        currentStart = -1;
        currentCount = 0;
      }
    }
  }
  if (currentStart !== -1) {
    deleteRanges.push({ start: currentStart, count: currentCount });
  }

  // Delete ranges. Since we process backwards (bottom to top),
  // deleting from the bottom keeps top row indices unchanged!
  deleteRanges.forEach(range => {
    sheet.deleteRows(range.start, range.count);
  });
}

function resetSheet_(sheet) {
  const existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
    .getMergedRanges().forEach(r => r.breakApart());
  sheet.clear();
  sheet.clearConditionalFormatRules();
}

function getOrCreateSheet_(spreadsheet, sheetName) {
  return spreadsheet.getSheetByName(sheetName) || spreadsheet.insertSheet(sheetName);
}

function buildCategorySegmentMap_(spreadsheet, categorySheetName) {
  const sheet = spreadsheet.getSheetByName(categorySheetName);
  const map   = new Map();
  if (!sheet) return map;

  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return map;

  sheet.getRange(1, 2, lastRow, 13).getValues().forEach(row => {
    const sku     = normalizeSkuKey_(row[0]);
    const segment = cleanCellText_(row[12]);
    if (sku !== "" && segment !== "") map.set(sku, segment);
  });
  return map;
}

function formatColumnByHeaders_(sheet, headerMap, names, numberFormat, alignment) {
  const index = getHeaderIndex_(headerMap, names);
  if (index < 0) return;
  const range = sheet.getRange(2, index + 1, Math.max(sheet.getMaxRows() - 1, 1), 1);
  if (numberFormat) range.setNumberFormat(numberFormat);
  if (alignment)    range.setHorizontalAlignment(alignment);
  range.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
}

function setColumnWidthByHeaders_(sheet, headerMap, names, width) {
  const index = getHeaderIndex_(headerMap, names);
  if (index < 0) return;
  sheet.setColumnWidth(index + 1, width);
}

// =============================================================================
// NORMALIZATION & TYPE UTILITIES
// =============================================================================

function normalizeHeaderKey_(value) {
  return String(value || "").trim().toLowerCase().replace(/[\s\-]+/g, "_").replace(/[^\w]/g, "");
}

function normalizeTextKey_(value) {
  return String(value || "").trim().toUpperCase().replace(/\s+/g, " ");
}

function normalizeSkuKey_(value) {
  return String(value || "").trim().toUpperCase().replace(/\s+/g, "");
}

function normalizeDateKey_(value, timezone) {
  const date = value instanceof Date ? value : new Date(value);
  return Utilities.formatDate(date, timezone, "yyyy-MM-dd");
}

function normalizeDateObject_(value) {
  return value instanceof Date ? value : new Date(value);
}

function cleanCellValue_(value) {
  if (value === null || value === undefined) return "";
  if (isSheetErrorValue_(value)) return "";
  return value;
}

function cleanCellText_(value) {
  if (value === null || value === undefined) return "";
  const text = String(value).trim();
  return isSheetErrorValue_(text) ? "" : text;
}

function isUsableSku_(value) {
  const text = cleanCellText_(value);
  return text !== "" && !isSheetErrorValue_(text);
}

function isSheetErrorValue_(value) {
  return ["#N/A","#REF!","#VALUE!","#DIV/0!","#ERROR!","#NAME?","#NUM!","#NULL!"]
    .includes(String(value || "").trim().toUpperCase());
}

function toNumber_(value) {
  if (value === null || value === undefined || value === "") return "";
  if (isSheetErrorValue_(value)) return "";
  if (typeof value === "number") return value;

  // Explicit text sentinels from channel pricing formulas — treat as no price
  const upperVal = String(value).trim().toUpperCase();
  if (upperVal === "ON CHECK" || upperVal === "NOT LISTED" || upperVal === "TIDAK DITEMUKAN") return "";

  const raw = String(value).trim();
  if (isSheetErrorValue_(raw)) return "";

  const isPercent = raw.includes("%");
  let cleaned     = raw.replace(/[^0-9,.-]/g, "");

  if (cleaned === "" || cleaned === "-" || cleaned === "." || cleaned === ",") return "";

  const hasComma = cleaned.includes(",");
  const hasDot   = cleaned.includes(".");

  if (hasComma && hasDot) {
    cleaned = cleaned.lastIndexOf(",") > cleaned.lastIndexOf(".")
      ? cleaned.replace(/\./g, "").replace(",", ".")
      : cleaned.replace(/,/g, "");
  } else if (hasComma) {
    cleaned = /,\d{1,2}$/.test(cleaned) ? cleaned.replace(",", ".") : cleaned.replace(/,/g, "");
  } else if (hasDot && !isPercent && /\.\d{3}$/.test(cleaned)) {
    cleaned = cleaned.replace(/\./g, "");
  }

  const number = Number(cleaned);
  if (isNaN(number)) return "";
  return isPercent ? number / 100 : number;
}

function isValidNumber_(value) {
  return typeof value === "number" && !isNaN(value);
}

function average_(numbers) {
  const valid = numbers.filter(isValidNumber_);
  if (valid.length === 0) return "";
  return valid.reduce((s, v) => s + v, 0) / valid.length;
}

function pctText_(value, total) {
  if (!total) return "0%";
  return Utilities.formatString("%.1f%%", (value / total) * 100);
}

function formatPercentText_(value) {
  if (value === "" || value === null || value === undefined || isNaN(value)) return "0.00%";
  return Utilities.formatString("%.2f%%", value * 100);
}

// =============================================================================
// INGESTION WEBHOOK ENDPOINT (doPost for Chrome Extension & Mobile API)
// =============================================================================
// Security note: API key must be configured via Google Apps Script Properties
// (Script Properties > INGESTION_API_KEY). Never commit the real key. The
// placeholder fallback below only allows local/test requests and is intentionally
// invalid for production use.

function getIngestionApiKey_() {
  return PropertiesService.getScriptProperties().getProperty('INGESTION_API_KEY') || '';
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Empty post body" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const payload = JSON.parse(e.postData.contents);
    const providedApiKey = payload.apiKey || payload.api_key || "";

    // Validate API Key (fail closed when not configured)
    const configuredKey = getIngestionApiKey_();
    if (!configuredKey) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Unauthorized: ingestion key not configured" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (providedApiKey !== configuredKey) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Unauthorized: Invalid API Key" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === "batchUpdateShopeePrices") {
      const result = batchUpdateShopeePrices_(payload.data || []);
      return ContentService.createTextOutput(JSON.stringify({
        status: "success",
        updatedCount: result.updatedCount,
        skippedCount: result.skippedCount,
        timestamp: Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss")
      })).setMimeType(ContentService.MimeType.JSON);
    } else {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Unknown action: " + payload.action }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function batchUpdateShopeePrices_(items) {
  if (!Array.isArray(items) || items.length === 0) return { updatedCount: 0, skippedCount: 0 };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTrackingProductColumns_();

  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) throw new Error("tracking_product sheet not found");

  const trackInfo = getHeaderInfo_(trackSheet);
  const skuIdx        = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU", "npd_sku", "sku_code", "code"]);
  const shopeeIdx     = getHeaderIndex_(trackInfo.headerMap, ["pricing_shopee", "price_shopee", "shopee"]);
  const subsidyIdx    = getHeaderIndex_(trackInfo.headerMap, ["subsidy_amount", "subsidy"]);
  const modelIdIdx    = getHeaderIndex_(trackInfo.headerMap, ["model_id", "modelid"]);
  const variantNameIdx= getHeaderIndex_(trackInfo.headerMap, ["variant_name", "variant"]);
  const lastUpdIdx    = getHeaderIndex_(trackInfo.headerMap, ["last_updated", "lastUpdated"]);

  const trackLastRow = trackSheet.getLastRow();
  if (skuIdx < 0 || trackLastRow < 2) return { updatedCount: 0, skippedCount: items.length };

  const trackValues = trackSheet.getRange(2, 1, trackLastRow - 1, trackInfo.colCount).getValues();
  const todayStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");

  // Map item payload by normalized SKU
  const itemBySku = new Map();
  items.forEach(item => {
    const normSku = normalizeSkuKey_(item.sku);
    if (normSku) itemBySku.set(normSku, item);
  });

  let updatedCount = 0;
  let skippedCount = 0;

  for (let i = 0; i < trackValues.length; i++) {
    const rowSku = normalizeSkuKey_(trackValues[i][skuIdx]);
    if (itemBySku.has(rowSku)) {
      const item = itemBySku.get(rowSku);
      const rowNum = i + 2;

      const priceShopee = toNumber_(item.priceShopee !== undefined ? item.priceShopee : item.price);
      const subsidy = toNumber_(item.subsidyAmount !== undefined ? item.subsidyAmount : item.subsidy);
      const modelId = item.modelId || item.model_id || "";
      const variantName = item.variantName || item.variant_name || "";

      if (priceShopee !== "" && shopeeIdx >= 0) {
        trackSheet.getRange(rowNum, shopeeIdx + 1).setValue(priceShopee);
      }
      if (subsidy !== "" && subsidyIdx >= 0) {
        trackSheet.getRange(rowNum, subsidyIdx + 1).setValue(subsidy);
      }
      if (modelId !== "" && modelIdIdx >= 0) {
        trackSheet.getRange(rowNum, modelIdIdx + 1).setValue(modelId);
      }
      if (variantName !== "" && variantNameIdx >= 0) {
        trackSheet.getRange(rowNum, variantNameIdx + 1).setValue(variantName);
      }
      if (lastUpdIdx >= 0) {
        trackSheet.getRange(rowNum, lastUpdIdx + 1).setValue(todayStr);
      }
      updatedCount++;
    } else {
      skippedCount++;
    }
  }

  try {
    ensureNpdWorkingFormulas_(ss);
  } catch (e) {
    console.warn("ensureNpdWorkingFormulas_ warning: " + e.toString());
  }

  return { updatedCount, skippedCount };
}

function ensureTrackingProductColumns_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) return;

  const lastCol = trackSheet.getLastColumn();
  if (lastCol === 0) return;

  const rawHeaders = trackSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const headerMap = {};
  rawHeaders.forEach((h, idx) => {
    const key = normalizeHeaderKey_(h);
    if (key) headerMap[key] = idx;
  });

  const columnsToAdd = ["subsidy_amount", "model_id", "variant_name"];
  columnsToAdd.forEach(colName => {
    const key = normalizeHeaderKey_(colName);
    if (headerMap[key] === undefined) {
      const newColIdx = trackSheet.getLastColumn() + 1;
      trackSheet.getRange(1, newColIdx).setValue(colName);
      headerMap[key] = newColIdx - 1;
    }
  });
}

// =============================================================================
// AUTOMATED TIME-DRIVEN NIGHTLY ARCHIVING CRON TRIGGER (23:30 WIB)
// =============================================================================

function setupDailyCronTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === "runDailyFlowFromCron" || t.getHandlerFunction() === "runNpdDailyFlow_") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("runDailyFlowFromCron")
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .nearMinute(30)
    .inTimezone("Asia/Jakarta")
    .create();

  SpreadsheetApp.getUi().alert(
    "✅ Otomatisasi Malam Berhasil Dipasang!\n\n" +
    "Trigger server-side telah diset untuk mengeksekusi 'runNpdDailyFlow_' secara otomatis setiap hari pukul 23:30 WIB."
  );
}

function runDailyFlowFromCron() {
  console.log("Starting Nightly Automated Archiving Cron Job (23:30 WIB)...");
  try {
    // 1. Auto-fill any missing date gaps dynamically up to yesterday
    try {
      runSmartAutoBackfillGaps();
    } catch (e) {
      console.warn("runSmartAutoBackfillGaps warning in cron: " + e.toString());
    }
    // 2. Save today's snapshot and update summary/daily sheets
    runNpdDailyFlow_(false);
    console.log("Nightly Automated Archiving & Auto Gap Filling completed cleanly.");
  } catch (err) {
    console.error("Nightly Automated Archiving failed: " + err.toString());
  }
}

// =============================================================================
// WEB APP ENDPOINTS & SHEET MIGRATION
// =============================================================================

function doGet(e) {
  if (e && e.parameter && e.parameter.json === "true") {
    try {
      const products = getNpdWorkingProducts();
      const stats = getNpdSummaryStats();
      const movement = getMovementDashboardData({ limitPoints: 7 });
      return ContentService.createTextOutput(JSON.stringify({ products, stats, movement }, null, 2))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ error: err.toString() }, null, 2))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }
  if (e && e.parameter && e.parameter.init === "true") {
    try {
      adjustSpreadsheetForIsi();
      return HtmlService.createHtmlOutput("<h1>✅ Spreadsheet adjusted successfully!</h1><p>Image URL column added to category_bible, and Isi (Ml/G) column with VLOOKUP formulas inserted in NPD Working / NPD Historical.</p>");
    } catch (err) {
      return HtmlService.createHtmlOutput("<h1>❌ Spreadsheet adjustment failed</h1><p>" + err.toString() + "</p>");
    }
  }
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Skintific Pricing Tracker")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function ensureNpdWorkingFormulas_(ss) {
  const workingSheet = ss.getSheetByName("NPD Working");
  const trackSheet = ss.getSheetByName("tracking_product");
  if (!workingSheet || !trackSheet) return;

  const trackLastRow = trackSheet.getLastRow();
  const workingLastRow = workingSheet.getLastRow();

  // If workingSheet has fewer rows than tracking_product, or if it has no formulas, we re-apply them!
  if (workingLastRow < trackLastRow || workingLastRow < 2) {
    const targetRow = Math.max(200, trackLastRow + 50);
    const headers = [
      "Date", "Type", "NPD SKU-GROUP", "NPD SKU", "NPD Name", "Category", "Segment", "Subsegment", "Isi (Ml/G)", "status_sku", "link_shopee", "pricing_shopee",
      "price_watson", "price_watson_source", "price_guardian", "price_guardian_source", "price_sociolla", "price_sociolla_source",
      "shopee_vs_watson", "percentage_watson", "shopee_vs_guardian", "percentage_guardian", "shopee_vs_sociolla", "percentage_sociolla",
      "srp", "Image URL", "last_updated"
    ];
    workingSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // Write row-based formulas for Columns A to L (Row 2 to targetRow)
    const workingFormulas = [];
    for (let r = 2; r <= targetRow; r++) {
      workingFormulas.push([
        `=IF(D${r}="","",TODAY())`, // A: Date
        `=IFERROR(INDEX(tracking_product!$A:$A, ROW()), "")`, // B: Type
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:Q, 16, FALSE), ""))`, // C: NPD SKU-GROUP
        `=IFERROR(INDEX(tracking_product!$B:$B, ROW()), "")`, // D: NPD SKU
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:C, 2, FALSE), ""))`, // E: NPD Name
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:T, 19, FALSE), ""))`, // F: Category
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:G, 6, FALSE), ""))`, // G: Segment
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:U, 20, FALSE), ""))`, // H: Subsegment
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:P, 15, FALSE), ""))`, // I: Isi (Ml/G)
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:H, 7, FALSE), ""))`, // J: status_sku
        `=IFERROR(INDEX(tracking_product!$C:$C, ROW()), "")`, // K: link_shopee
        `=IFERROR(INDEX(tracking_product!$D:$D, ROW()), "")`  // L: pricing_shopee
      ]);
    }
    workingSheet.getRange(2, 1, workingFormulas.length, 12).setFormulas(workingFormulas);
    
    // Set corrected array formulas in Row 2 of Columns M to V and Y, Z, AA
    const arrayFormulas = {
      M: buildTrackingChannelPriceFormula_("pricing_watsons"),
      N: buildTrackingChannelSourceFormula_("pricing_watsons", "Watsons"),
      O: buildTrackingChannelPriceFormula_("pricing_guardian"),
      P: buildTrackingChannelSourceFormula_("pricing_guardian", "Guardian"),
      Q: buildTrackingChannelPriceFormula_("pricing_sociolla"),
      R: buildTrackingChannelSourceFormula_("pricing_sociolla", "Sociolla"),
      S: '=MAP(L2:L1000, M2:M1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num=""), "", mt_num - shopee_num)))))',
      T: '=MAP(L2:L1000, M2:M1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      U: '=MAP(L2:L1000, O2:O1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num=""), "", mt_num - shopee_num)))))',
      V: '=MAP(L2:L1000, O2:O1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      W: '=MAP(L2:L1000, Q2:Q1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      X: '=MAP(L2:L1000, Q2:Q1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      Y: buildTrackingChannelPriceFormula_("srp"),
      Z: '=MAP(D2:D1000, LAMBDA(sku, IF(sku="", "", IFERROR(VLOOKUP(sku, tracking_product!D:N, 11, FALSE), ""))))',
      AA: buildTrackingLastUpdatedFormula_()
    };
    
    // Set array formulas in row 2
    Object.keys(arrayFormulas).forEach(colLetter => {
      workingSheet.getRange(colLetter + "2").setFormula(arrayFormulas[colLetter]);
    });
    
    formatNpdSheet_(workingSheet);
  }
}

function getNpdWorkingProducts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureNpdWorkingFormulas_(ss);
  
  const workingSheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.inputSheetName);
  if (!workingSheet) return [];
  
  const workingInfo = getHeaderInfo_(workingSheet);
  const workingLastRow = workingSheet.getLastRow();
  if (workingLastRow < 2) return [];
  
  const workingData = workingSheet.getRange(2, 1, workingLastRow - 1, workingInfo.colCount).getValues();
  const trackStatusBySku = getTrackStatusBySku_(ss);
  
  // Pre-fetch last archived prices for all relevant SKUs to avoid N+1 queries
  const allSkusInWorking = new Set();
  workingData.forEach(row => {
    const obj = rowToObject_(row, workingInfo.headerMap);
    if (obj.sku !== "") {
      allSkusInWorking.add(normalizeSkuKey_(obj.sku));
    }
  });
  const lastArchivedPrices = getLastArchivedShopeePricesBulk_(ss, Array.from(allSkusInWorking));

  // Deduplicate products by SKU code to prevent duplicate product cards in the UI
  const seenSkus = new Set();
  const activeProducts = [];
  workingData.forEach(row => {
    const obj = rowToObject_(row, workingInfo.headerMap);
    if (obj.sku !== "" && shouldIncludeSkuByStatus_(obj) && shouldIncludeSkuByTrackStatus_(obj.sku, trackStatusBySku)) {
      const skuKey = normalizeSkuKey_(obj.sku);
      if (!seenSkus.has(skuKey)) {
        seenSkus.add(skuKey);
        obj.lastArchivedPrice = lastArchivedPrices[skuKey] || ""; // Add last archived price
        activeProducts.push(obj);
      }
    }
  });
  
  return activeProducts.map(p => {
    const normSku = normalizeSkuKey_(p.sku);
    
    // Format lastUpdated date if it's read as a Date object from Google Sheets
    let lastUpdatedStr = "";
    if (p.lastUpdated) {
      if (p.lastUpdated instanceof Date) {
        lastUpdatedStr = Utilities.formatDate(p.lastUpdated, "Asia/Jakarta", "yyyy-MM-dd");
      } else {
        lastUpdatedStr = String(p.lastUpdated).trim();
      }
    }
    
    return {
      sku: p.sku,
      group: p.group,
      name: p.name,
      category: p.category,
      segment: p.segment,
      subsegment: p.subsegment,
      isi: p.isi,
      linkShopee: p.linkShopee,
      priceShopee: p.shopee,
      priceWatson: p.watson,
      priceGuardian: p.guardian,
      priceSociolla: p.sociolla,
      priceSrp: p.srp,
      watsonSource: p.watsonSource,
      guardianSource: p.guardianSource,
      sociollaSource: p.sociollaSource,
      gapWatson: p.gapWatson,
      pctWatson: p.pctWatson,
      gapGuardian: p.gapGuardian,
      pctGuardian: p.pctGuardian,
      gapSociolla: p.gapSociolla,
      pctSociolla: p.pctSociolla,
      comparisons: buildProductComparisons_(p),
      imageUrl: p.imageUrl || "", // Directly read from the NPD Working sheet VLOOKUP column!
      lastUpdated: lastUpdatedStr,
      lastArchivedPrice: p.lastArchivedPrice
    };
  });
}
function buildProductComparisons_(product) {
  const comparisons = {};
  PRICE_COMPARISON_CHANNELS
    .filter(channel => channel.key !== "shopee")
    .forEach(channel => {
      comparisons[channel.key || channel.priceKey] = buildProductComparison_(product, channel, PRICE_COMPARISON_CHANNELS[0]);
  });
  return comparisons;
}

function buildProductComparison_(product, channel, benchmarkChannel) {
  benchmarkChannel = benchmarkChannel || PRICE_COMPARISON_CHANNELS[0];
  const benchmarkPrice = product[benchmarkChannel.priceKey];
  const channelPrice = product[channel.priceKey];
  const source = product[channel.sourceKey] || "";
  let gap = product[channel.gapKey];
  let pct = product[channel.pctKey];

  const benchmarkValid = isValidNumber_(benchmarkPrice) && benchmarkPrice > 0;
  const channelValid = isValidNumber_(channelPrice) && channelPrice > 0;

  if (!benchmarkValid) {
    return {
      key: channel.key || channel.priceKey,
      displayName: channel.name,
      price: channelValid ? channelPrice : "",
      source: source,
      gapRp: "",
      gapPct: "",
      status: "unavailable",
      statusLabel: "Data belum tersedia"
    };
  }

  if (!channelValid || !isComparisonSourceEligible_(channel, source)) {
    return {
      key: channel.key || channel.priceKey,
      displayName: channel.name,
      price: channelValid ? channelPrice : "",
      source: source,
      gapRp: "",
      gapPct: "",
      status: "unavailable",
      statusLabel: "Data belum tersedia"
    };
  }

  if (!isValidNumber_(gap)) gap = channelPrice - benchmarkPrice;
  if (!isValidNumber_(pct)) pct = benchmarkPrice === 0 ? "" : gap / benchmarkPrice;

  let status = "same";
  let statusLabel = "Harga sama";
  if (gap > 0) {
    status = "benchmark_cheaper";
    statusLabel = benchmarkChannel.name + " lebih murah";
  } else if (gap < 0) {
    status = "benchmark_more_expensive";
    statusLabel = benchmarkChannel.name + " lebih mahal";
  }

  return {
    key: channel.key || channel.priceKey,
    displayName: channel.name,
    price: channelPrice,
    source: source,
    gapRp: gap,
    gapPct: pct,
    status: status,
    statusLabel: statusLabel
  };
}

function isComparisonSourceEligible_(channel, source) {
  if (!channel || !channel.sourceKey) return true;
  return isPricingMtComparisonEligible_(source);
}

function getComparisonChannelByKey_(key) {
  const normalized = cleanCellText_(key || "shopee").toLowerCase();
  return PRICE_COMPARISON_CHANNELS.filter(channel => channel.key === normalized)[0] || PRICE_COMPARISON_CHANNELS[0];
}

function buildChannelComparisonStats_(channel, rows, benchmarkChannel) {
  benchmarkChannel = benchmarkChannel || PRICE_COMPARISON_CHANNELS[0];
  const validRows = rows.map(r => {
    const benchmarkPrice = r[benchmarkChannel.priceKey];
    const channelPrice = r[channel.priceKey];
    const source = r[channel.sourceKey] || "";
    const benchmarkSource = r[benchmarkChannel.sourceKey] || "";
    const valid =
      isValidNumber_(benchmarkPrice) &&
      benchmarkPrice > 0 &&
      isValidNumber_(channelPrice) &&
      channelPrice > 0 &&
      isComparisonSourceEligible_(channel, source) &&
      isComparisonSourceEligible_(benchmarkChannel, benchmarkSource) &&
      !isPriceAnomaly_(benchmarkPrice, channelPrice);

    if (!valid) return null;
    const gap = channelPrice - benchmarkPrice;
    return { row: r, gap: gap, pct: benchmarkPrice === 0 ? "" : gap / benchmarkPrice, benchmarkPrice: benchmarkPrice };
  }).filter(Boolean);

  const benchmarkCheaper       = validRows.filter(r => r.gap > 0).length;
  const benchmarkMoreExpensive = validRows.filter(r => r.gap < 0).length;
  const samePrice              = validRows.filter(r => r.gap === 0).length;
  const avgGap                 = average_(validRows.map(r => r.gap));
  const totalGap               = validRows.reduce((s, r) => s + r.gap, 0);
  const totalBenchmark         = validRows.reduce((s, r) => s + r.benchmarkPrice, 0);
  const weightedGap            = totalBenchmark === 0 ? "" : totalGap / totalBenchmark;

  let position = "Relatif Sama";
  if (weightedGap !== "" && weightedGap > 0.05) position = `Lebih mahal dari ` + benchmarkChannel.name;
  if (weightedGap !== "" && weightedGap < -0.05) position = `Lebih murah dari ` + benchmarkChannel.name;

  return {
    channelKey: channel.key || channel.priceKey,
    channel: channel.name,
    benchmarkKey: benchmarkChannel.key,
    benchmark: benchmarkChannel.name,
    totalSkus: rows.length,
    validSkus: validRows.length,
    benchmarkCheaper: benchmarkCheaper,
    benchmarkMoreExpensive: benchmarkMoreExpensive,
    shopeeCheaper: benchmarkCheaper,
    shopeeMoreExpensive: benchmarkMoreExpensive,
    samePrice: samePrice,
    unavailableSkus: Math.max(rows.length - validRows.length, 0),
    avgGap: avgGap,
    weightedGap: weightedGap,
    position: position
  };
}

function buildCurrentChannelComparisonDashboard_(ss, trackingMeta, comparisonBase) {
  const workingSheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.inputSheetName);
  if (!workingSheet || !trackingMeta || !trackingMeta.selectedSkuKeys) return [];

  const workingInfo = getHeaderInfo_(workingSheet);
  const lastRow = workingSheet.getLastRow();
  if (lastRow < 2) return [];

  const selectedSkuSet = new Set(trackingMeta.selectedSkuKeys);
  const rows = workingSheet.getRange(2, 1, lastRow - 1, workingInfo.colCount).getValues()
    .map(row => rowToObject_(row, workingInfo.headerMap))
    .filter(row => row.sku !== "" && selectedSkuSet.has(normalizeSkuKey_(row.sku)) && shouldIncludeSkuByStatus_(row));

  const benchmarkChannel = getComparisonChannelByKey_(comparisonBase);
  return PRICE_COMPARISON_CHANNELS
    .filter(channel => channel.key !== benchmarkChannel.key)
    .map(channel => buildChannelComparisonStats_(channel, rows, benchmarkChannel));
}

function resolveSkusInGroup_(ss, group, targetSku, explicitSkus) {
  const skusToUpdate = new Set();
  const normalizedInput = normalizeSkuKey_(targetSku);
  if (normalizedInput) skusToUpdate.add(normalizedInput);

  if (Array.isArray(explicitSkus)) {
    explicitSkus.forEach(s => {
      const norm = normalizeSkuKey_(s);
      if (norm) skusToUpdate.add(norm);
    });
  }

  if (group) {
    const targetGroup = String(group).trim().toUpperCase();

    // 1. Scan tracking_product sheet
    const trackSheet = ss.getSheetByName("tracking_product");
    if (trackSheet) {
      const trackInfo = getHeaderInfo_(trackSheet);
      const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
      const groupIdx = getHeaderIndex_(trackInfo.headerMap, ["Group", "group", "npd_sku_group", "NPD SKU Group", "Type", "Segment", "Subsegment"]);
      const trackLastRow = trackSheet.getLastRow();
      if (skuIdx >= 0 && trackLastRow >= 2) {
        const values = trackSheet.getRange(2, 1, trackLastRow - 1, trackInfo.colCount).getValues();
        values.forEach(row => {
          const rowSku = normalizeSkuKey_(row[skuIdx]);
          const rowGrp = groupIdx >= 0 ? String(row[groupIdx] || "").trim().toUpperCase() : "";
          if (rowSku && (rowGrp === targetGroup || (targetGroup.length > 3 && rowSku.includes(targetGroup.replace(/[^A-Z0-9]/g, ""))))) {
            skusToUpdate.add(rowSku);
          }
        });
      }
    }

    // 2. Scan dim_product sheet if present
    const dimSheet = ss.getSheetByName("dim_product");
    if (dimSheet) {
      const dimInfo = getHeaderInfo_(dimSheet);
      const dimSkuIdx = getHeaderIndex_(dimInfo.headerMap, ["sku_code", "sku", "npd_sku", "code"]);
      const dimGroupIdx = getHeaderIndex_(dimInfo.headerMap, ["npd_sku_group", "group", "npd_sku-group", "npd sku-group", "npd sku group"]);
      const dimLastRow = dimSheet.getLastRow();
      if (dimSkuIdx >= 0 && dimGroupIdx >= 0 && dimLastRow >= 2) {
        const dimValues = dimSheet.getRange(2, 1, dimLastRow - 1, dimInfo.colCount).getValues();
        dimValues.forEach(row => {
          const rowGroup = String(row[dimGroupIdx]).trim().toUpperCase();
          const rowSku = normalizeSkuKey_(row[dimSkuIdx]);
          if (rowSku && rowGroup === targetGroup) {
            skusToUpdate.add(rowSku);
          }
        });
      }
    }
  }

  return skusToUpdate;
}

function updateAllPricesForSku(group, sku, prices, explicitSkus) {
  let targetGroup = "";
  let targetSku = "";
  let targetPrices = {};

  if (typeof group === "object" && group !== null) {
    targetSku = String(group || "");
    targetPrices = sku || {};
  } else if (typeof sku === "object" && sku !== null) {
    targetGroup = String(group || "").trim().toUpperCase();
    targetSku = String(sku || "");
    targetPrices = prices || {};
  } else {
    targetGroup = String(group || "").trim().toUpperCase();
    targetSku = String(sku || "");
    targetPrices = prices || {};
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const skusToUpdate = resolveSkusInGroup_(ss, targetGroup, targetSku, explicitSkus);

  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) throw new Error("tracking_product sheet not found");

  const trackInfo = getHeaderInfo_(trackSheet);
  const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const priceMap = {
    shopee: getHeaderIndex_(trackInfo.headerMap, ["pricing_shopee", "price_shopee"]),
    watson: getHeaderIndex_(trackInfo.headerMap, ["pricing_watson", "pricing_watsons", "price_watson", "price_watsons"]),
    guardian: getHeaderIndex_(trackInfo.headerMap, ["pricing_guardian", "price_guardian"]),
    sociolla: getHeaderIndex_(trackInfo.headerMap, ["pricing_sociolla", "price_sociolla"]),
    srp: getHeaderIndex_(trackInfo.headerMap, ["srp", "SRP", "price_srp"])
  };
  const lastUpdatedIdx = getHeaderIndex_(trackInfo.headerMap, ["last_updated", "lastUpdated"]);

  const trackLastRow = trackSheet.getLastRow();
  if (skuIdx < 0 || lastUpdatedIdx < 0 || trackLastRow < 2) return false;

  const trackValues = trackSheet.getRange(2, 1, trackLastRow - 1, trackInfo.colCount).getValues();
  const todayStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd");
  let updated = false;

  for (let i = 0; i < trackValues.length; i++) {
    const rowSku = normalizeSkuKey_(trackValues[i][skuIdx]);
    if (skusToUpdate.has(rowSku)) {
      Object.keys(targetPrices).forEach(key => {
        if (priceMap[key] >= 0 && targetPrices[key] !== undefined) {
          trackSheet.getRange(i + 2, priceMap[key] + 1).setValue(toNumber_(targetPrices[key]));
        }
      });
      trackSheet.getRange(i + 2, lastUpdatedIdx + 1).setValue(todayStr);
      updated = true;
    }
  }
  return updated;
}

function updateShopeePriceForGroup(group, sku, price, explicitSkus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const skusToUpdate = resolveSkusInGroup_(ss, group, sku, explicitSkus);

  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) throw new Error("tracking_product sheet not found");

  const trackInfo = getHeaderInfo_(trackSheet);
  const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const shopeeIdx = getHeaderIndex_(trackInfo.headerMap, ["pricing_shopee", "price_shopee"]);
  const lastUpdatedIdx = getHeaderIndex_(trackInfo.headerMap, ["last_updated", "lastUpdated"]);
  const trackLastRow = trackSheet.getLastRow();

  if (skuIdx < 0 || shopeeIdx < 0 || lastUpdatedIdx < 0 || trackLastRow < 2) {
    return false;
  }

  const trackValues = trackSheet.getRange(2, 1, trackLastRow - 1, trackInfo.colCount).getValues();
  const todayStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd");
  let updated = false;

  for (let i = 0; i < trackValues.length; i++) {
    const rowSku = normalizeSkuKey_(trackValues[i][skuIdx]);
    if (skusToUpdate.has(rowSku)) {
      trackSheet.getRange(i + 2, shopeeIdx + 1).setValue(toNumber_(price));
      trackSheet.getRange(i + 2, lastUpdatedIdx + 1).setValue(todayStr);
      updated = true;
    }
  }
  
  return updated;
}

// =============================================================================
// DATE TYPE CLASSIFICATION & SMART DYNAMIC FALLBACK SYSTEM
// =============================================================================

function getDateTypeInfo_(dateInput) {
  let dt = null;
  if (dateInput instanceof Date) {
    dt = dateInput;
  } else if (typeof dateInput === "string" && dateInput.trim()) {
    const str = dateInput.trim();
    if (str.includes("-")) {
      const parts = str.split("-");
      if (parts.length === 3) dt = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
    } else if (str.includes("/")) {
      const parts = str.split("/");
      if (parts.length === 3) dt = new Date(parseInt(parts[2], 10), parseInt(parts[0], 10) - 1, parseInt(parts[1], 10));
    } else {
      dt = new Date(str);
    }
  }
  if (!dt || isNaN(dt.getTime())) dt = new Date();

  const dayOfWeek = dt.getDay(); // 0 = Sun, 6 = Sat
  const dayOfMonth = dt.getDate();
  const month = dt.getMonth() + 1; // 1 - 12

  const isWeekend = (dayOfWeek === 0 || dayOfWeek === 6);
  const isPayday = (dayOfMonth >= 25 && dayOfMonth <= 31) || (dayOfMonth >= 1 && dayOfMonth <= 2);
  const isDoubleDate = (dayOfMonth === month);

  let typeKey = "WEEKDAY";
  let label = "Weekday Normal";

  if (isDoubleDate) {
    typeKey = "DOUBLE_DATE";
    label = "Double Date Campaign (" + dayOfMonth + "." + month + ")";
  } else if (isPayday) {
    typeKey = "PAYDAY";
    label = "Payday Promo";
  } else if (isWeekend) {
    typeKey = "WEEKEND";
    label = "Weekend Promo";
  }

  return {
    dateStr: dt.toISOString().split("T")[0],
    isWeekend: isWeekend,
    isPayday: isPayday,
    isDoubleDate: isDoubleDate,
    typeKey: typeKey,
    label: label
  };
}

function runDailyFlowFromWebApp() {
  const errors = runNpdDailyFlow_(false);
  if (errors && errors.length > 0) {
    return { success: false, message: errors.join("\n") };
  }
  return { success: true, message: "Daily flow completed successfully." };
}

function getNpdMovementDashboard(options) {
  try {
    options = options || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const limitPoints = Math.max(2, Math.min(Number(options.limitPoints) || 7, 30));
    const selectedTypes = Array.isArray(options.types)
      ? options.types.map(t => cleanCellText_(t)).filter(t => t !== "")
      : [];
    const selectedSegments = Array.isArray(options.segments)
      ? options.segments.map(s => cleanCellText_(s)).filter(s => s !== "")
      : [];
    const comparisonBase = cleanCellText_(options.comparisonBase || "shopee").toLowerCase();

    const trackingMeta = getMovementTrackingMeta_(ss, selectedTypes, selectedSegments);
    if (!trackingMeta.success) return trackingMeta;

    const channelComparisons = buildCurrentChannelComparisonDashboard_(ss, trackingMeta, comparisonBase);

    const histSheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.historySheetName);
    if (!histSheet) return createEmptyMovementResponse_("NPD Historical sheet not found", trackingMeta);

    const histInfo = getHeaderInfo_(histSheet);
    const histLastRow = histSheet.getLastRow();
    const totalTrackedSkus = trackingMeta.selectedSkuKeys.length;
    if (histLastRow < 2 || totalTrackedSkus === 0) {
      return buildMovementResponse_(trackingMeta, [], [], {}, limitPoints, {}, channelComparisons);
    }

    const histValues = histSheet.getRange(2, 1, histLastRow - 1, histInfo.colCount).getValues();
    const selectedSkuSet = new Set(trackingMeta.selectedSkuKeys);
    const dateLabels = {};
    const rowBySkuDate = {};
    const productMetaBySku = {};

    histValues.forEach(row => {
      const obj = rowToObject_(row, histInfo.headerMap);
      const skuKey = normalizeSkuKey_(obj.sku);
      if (!selectedSkuSet.has(skuKey)) return;

      const price = toNumber_(obj.shopee);
      if (!isValidNumber_(price) || price <= 0) return;

      const dateObj = parseMovementDate_(obj.date);
      if (!dateObj) return;

      const dateKey = Utilities.formatDate(dateObj, NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd");
      dateLabels[dateKey] = Utilities.formatDate(dateObj, NPD_SNAPSHOT_CONFIG.timezone, "dd MMM");
      rowBySkuDate[skuKey + "|" + dateKey] = {
        row: obj,
        price: price,
        priceWatson: toNumber_(obj.watson),
        priceGuardian: toNumber_(obj.guardian),
        priceSociolla: toNumber_(obj.sociolla),
        priceSrp: toNumber_(obj.srp),
        dateKey: dateKey,
        label: dateLabels[dateKey]
      };
      productMetaBySku[skuKey] = {
        sku: obj.sku || trackingMeta.skuByKey[skuKey] || skuKey,
        name: obj.name || "",
        group: obj.group || "",
        segment: obj.segment || ""
      };
    });

    const allDateKeys = Object.keys(dateLabels).sort();
    const lastDateKeys = allDateKeys.slice(-limitPoints);

    return buildMovementResponse_(trackingMeta, lastDateKeys, dateLabels, rowBySkuDate, limitPoints, productMetaBySku, channelComparisons, comparisonBase);
  } catch (err) {
    return {
      success: false,
      message: err.toString(),
      filters: { availableTypes: [], selectedTypes: [], availableSegments: [], selectedSegments: [] },
      points: [],
      kpis: {},
      productMovements: [],
      channelComparisons: [],
      generatedAt: Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd HH:mm:ss")
    };
  }
}

function getMovementTrackingMeta_(ss, selectedTypes, selectedSegments) {
  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) {
    return {
      success: false,
      message: "tracking_product sheet not found",
      filters: { availableTypes: [], selectedTypes: selectedTypes || [], availableSegments: [], selectedSegments: selectedSegments || [] },
      points: [],
      kpis: {},
      productMovements: [],
      channelComparisons: [],
      generatedAt: Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd HH:mm:ss")
    };
  }

  const trackInfo = getHeaderInfo_(trackSheet);
  const typeIdx = getHeaderIndex_(trackInfo.headerMap, ["Type"]);
  const segmentIdx = getHeaderIndex_(trackInfo.headerMap, ["Segment"]);
  const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const statusIdx = getHeaderIndex_(trackInfo.headerMap, ["track_status", "Track Status", "tracking_status"]);
  const lastRow = trackSheet.getLastRow();
  if (typeIdx < 0 || skuIdx < 0 || lastRow < 2) {
    return {
      success: false,
      message: "tracking_product must contain Type and SKU columns",
      filters: { availableTypes: [], selectedTypes: selectedTypes || [], availableSegments: [], selectedSegments: selectedSegments || [] },
      points: [],
      kpis: {},
      productMovements: [],
      channelComparisons: [],
      generatedAt: Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd HH:mm:ss")
    };
  }

  const selectedTypeSet = new Set((selectedTypes || []).map(t => normalizeTextKey_(t)));
  const selectedSegmentSet = new Set((selectedSegments || []).map(s => normalizeTextKey_(s)));
  const allTypes = new Set();
  const allSegments = new Set();
  const selectedSkus = new Set();
  const typesBySku = {};
  const skuByKey = {};

  trackSheet.getRange(2, 1, lastRow - 1, trackInfo.colCount).getValues().forEach(row => {
    const sku = cleanCellText_(row[skuIdx]);
    const skuKey = normalizeSkuKey_(sku);
    const type = cleanCellText_(row[typeIdx]) || "Uncategorized";
    const segment = segmentIdx >= 0 ? cleanCellText_(row[segmentIdx]) || "Unassigned" : "Unassigned";
    if (skuKey === "") return;

    const isActive = statusIdx < 0 || cleanCellText_(row[statusIdx]).toLowerCase() === "yes";
    if (!isActive) return;

    allTypes.add(type);
    if (segment) allSegments.add(segment);
    skuByKey[skuKey] = sku;
    if (!typesBySku[skuKey]) typesBySku[skuKey] = new Set();
    typesBySku[skuKey].add(type);

    const matchType = selectedTypeSet.size === 0 || selectedTypeSet.has(normalizeTextKey_(type));
    const matchSegment = selectedSegmentSet.size === 0 || selectedSegmentSet.has(normalizeTextKey_(segment));

    if (matchType && matchSegment) {
      selectedSkus.add(skuKey);
    }
  });

  const availableTypes = Array.from(allTypes).sort();
  const normalizedAvailableTypes = new Map(availableTypes.map(type => [normalizeTextKey_(type), type]));
  const resolvedSelectedTypes = selectedTypeSet.size === 0
    ? []
    : Array.from(selectedTypeSet).map(typeKey => normalizedAvailableTypes.get(typeKey)).filter(Boolean);

  const availableSegments = Array.from(allSegments).sort();
  const normalizedAvailableSegments = new Map(availableSegments.map(seg => [normalizeTextKey_(seg), seg]));
  const resolvedSelectedSegments = selectedSegmentSet.size === 0
    ? []
    : Array.from(selectedSegmentSet).map(segKey => normalizedAvailableSegments.get(segKey)).filter(Boolean);

  const plainTypesBySku = {};
  Object.keys(typesBySku).forEach(skuKey => {
    plainTypesBySku[skuKey] = Array.from(typesBySku[skuKey]).sort();
  });

  return {
    success: true,
    filters: {
      availableTypes: availableTypes,
      selectedTypes: resolvedSelectedTypes,
      availableSegments: availableSegments,
      selectedSegments: resolvedSelectedSegments
    },
    selectedSkuKeys: Array.from(selectedSkus).sort(),
    typesBySku: plainTypesBySku,
    skuByKey: skuByKey
  };
}

function buildMovementResponse_(trackingMeta, dateKeys, dateLabels, rowBySkuDate, limitPoints, productMetaBySku, channelComparisons, comparisonBase) {
  productMetaBySku = productMetaBySku || {};
  rowBySkuDate = rowBySkuDate || {};
  channelComparisons = channelComparisons || [];
  comparisonBase = (comparisonBase || "shopee").toLowerCase();

  const skuKeys = trackingMeta.selectedSkuKeys || [];
  const totalTrackedSkus = skuKeys.length;
  const points = dateKeys.map((dateKey, idx) => {
    const prevDateKey = idx > 0 ? dateKeys[idx - 1] : "";
    const prices = [];
    const bmPrices = [];
    const deltas = [];
    const deltaPcts = [];
    let skuWithPrice = 0;
    let priceUp = 0;
    let priceDown = 0;
    let priceSame = 0;

    skuKeys.forEach(skuKey => {
      const current = rowBySkuDate[skuKey + "|" + dateKey];
      if (current) {
        skuWithPrice++;
        prices.push(current.price);

        let bmPrice = "";
        if (comparisonBase === "watson" || comparisonBase === "watsons") bmPrice = current.priceWatson;
        else if (comparisonBase === "guardian") bmPrice = current.priceGuardian;
        else if (comparisonBase === "sociolla") bmPrice = current.priceSociolla;
        else if (comparisonBase === "srp") bmPrice = current.priceSrp;

        if (isValidNumber_(bmPrice) && bmPrice > 0) {
          bmPrices.push(bmPrice);
        }
      }

      const previous = prevDateKey ? rowBySkuDate[skuKey + "|" + prevDateKey] : null;
      if (current && previous) {
        const delta = current.price - previous.price;
        deltas.push(delta);
        if (previous.price > 0) deltaPcts.push(delta / previous.price);
        if (delta > 0) priceUp++;
        else if (delta < 0) priceDown++;
        else priceSame++;
      }
    });

    return {
      date: dateKey,
      label: dateLabels[dateKey] || dateKey,
      skuWithPrice: skuWithPrice,
      totalTrackedSkus: totalTrackedSkus,
      coverage: totalTrackedSkus > 0 ? skuWithPrice / totalTrackedSkus : 0,
      priceUp: priceUp,
      priceDown: priceDown,
      priceSame: priceSame,
      changedSkus: priceUp + priceDown,
      avgPrice: average_(prices),
      avgBenchmarkPrice: average_(bmPrices),
      avgDeltaAbs: average_(deltas),
      avgDeltaPct: average_(deltaPcts),
      comparisonBase: comparisonBase
    };
  });

  const productMovements = skuKeys.map(skuKey => {
    const meta = productMetaBySku[skuKey] || { sku: trackingMeta.skuByKey[skuKey] || skuKey, name: "", group: "", segment: "" };
    const prices = dateKeys.map(dateKey => {
      const point = rowBySkuDate[skuKey + "|" + dateKey];
      return { date: dateKey, label: dateLabels[dateKey] || dateKey, price: point ? point.price : "" };
    });
    const validPrices = prices.filter(p => isValidNumber_(p.price) && p.price > 0);
    const first = validPrices.length > 0 ? validPrices[0] : null;
    const latest = validPrices.length > 0 ? validPrices[validPrices.length - 1] : null;
    const previous = validPrices.length > 1 ? validPrices[validPrices.length - 2] : null;
    const deltaAbs = latest && previous ? latest.price - previous.price : "";
    const deltaPct = latest && previous && previous.price > 0 ? deltaAbs / previous.price : "";
    const sevenPointDeltaAbs = latest && first && latest !== first ? latest.price - first.price : "";
    const sevenPointDeltaPct = latest && first && latest !== first && first.price > 0 ? sevenPointDeltaAbs / first.price : "";
    let direction = "insufficient";
    if (isValidNumber_(deltaAbs)) {
      if (deltaAbs > 0) direction = "up";
      else if (deltaAbs < 0) direction = "down";
      else direction = "same";
    }

    return {
      sku: meta.sku,
      name: meta.name,
      group: meta.group,
      segment: meta.segment,
      types: trackingMeta.typesBySku[skuKey] || [],
      prices: prices,
      firstPrice: first ? first.price : "",
      previousPrice: previous ? previous.price : "",
      latestPrice: latest ? latest.price : "",
      deltaAbs: deltaAbs,
      deltaPct: deltaPct,
      sevenPointDeltaAbs: sevenPointDeltaAbs,
      sevenPointDeltaPct: sevenPointDeltaPct,
      direction: direction,
      latestDate: latest ? latest.date : "",
      latestLabel: latest ? latest.label : ""
    };
  }).sort((a, b) => {
    const aMove = isValidNumber_(a.deltaPct) ? Math.abs(a.deltaPct) : -1;
    const bMove = isValidNumber_(b.deltaPct) ? Math.abs(b.deltaPct) : -1;
    return bMove - aMove;
  });

  const latestPoint = points.length > 0 ? points[points.length - 1] : null;
  const kpis = latestPoint ? {
    totalTrackedSkus: totalTrackedSkus,
    latestDate: latestPoint.date,
    latestLabel: latestPoint.label,
    latestSkuWithPrice: latestPoint.skuWithPrice,
    latestCoverage: latestPoint.coverage,
    latestPriceUp: latestPoint.priceUp,
    latestPriceDown: latestPoint.priceDown,
    latestPriceSame: latestPoint.priceSame,
    latestChangedSkus: latestPoint.changedSkus,
    latestAvgDeltaAbs: latestPoint.avgDeltaAbs,
    latestAvgDeltaPct: latestPoint.avgDeltaPct
  } : {
    totalTrackedSkus: totalTrackedSkus,
    latestDate: "",
    latestLabel: "",
    latestSkuWithPrice: 0,
    latestCoverage: 0,
    latestPriceUp: 0,
    latestPriceDown: 0,
    latestPriceSame: 0,
    latestChangedSkus: 0,
    latestAvgDeltaAbs: "",
    latestAvgDeltaPct: ""
  };

  return {
    success: true,
    filters: trackingMeta.filters,
    points: points,
    kpis: kpis,
    productMovements: productMovements,
    channelComparisons: channelComparisons,
    generatedAt: Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd HH:mm:ss")
  };
}

function createEmptyMovementResponse_(message, trackingMeta) {
  return {
    success: false,
    message: message,
    filters: trackingMeta && trackingMeta.filters ? trackingMeta.filters : { availableTypes: [], selectedTypes: [] },
    points: [],
    kpis: {},
    productMovements: [],
    channelComparisons: [],
    generatedAt: Utilities.formatDate(new Date(), NPD_SNAPSHOT_CONFIG.timezone, "yyyy-MM-dd HH:mm:ss")
  };
}

function parseMovementDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  if (typeof value === "number" && value > 25000 && value < 60000) {
    return new Date((value - 25569) * 86400 * 1000);
  }
  const text = cleanCellText_(value);
  if (text === "") return null;
  const parsed = new Date(text);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function buildTrackingChannelPriceFormula_(sourceHeader) {
  return '=MAP(D2:D1000, LAMBDA(sku, IF(sku="", "", LET(cleanSku, LAMBDA(x, UPPER(REGEXREPLACE(SUBSTITUTE(SUBSTITUTE(TRIM(CLEAN(TO_TEXT(x))), CHAR(160), ""), "–", "-"), "\\s+", ""))), headers, tracking_product!$1:$1, skuCol, INDEX(tracking_product!$A$2:$Z$1000,,MATCH("SKU", headers, 0)), priceCol, INDEX(tracking_product!$A$2:$Z$1000,,MATCH("' + sourceHeader + '", headers, 0)), key, cleanSku(sku), r, IFNA(MATCH(key, MAP(skuCol, LAMBDA(x, cleanSku(x))), 0), ""), raw, IF(r="", "", INDEX(priceCol, r)), txt, UPPER(TRIM(TO_TEXT(raw))), unavailable, OR(txt="", REGEXMATCH(txt, "^(NOT\\s*LISTED|TIDAK\\s*DITEMUKAN)$")), num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(raw), "[^0-9]", "")), ""), IF(unavailable, "", IF(AND(num<>"", num>0), num, ""))))))';
}

function buildTrackingChannelSourceFormula_(sourceHeader, channelName) {
  return '=MAP(D2:D1000, LAMBDA(sku, IF(sku="", "", LET(cleanSku, LAMBDA(x, UPPER(REGEXREPLACE(SUBSTITUTE(SUBSTITUTE(TRIM(CLEAN(TO_TEXT(x))), CHAR(160), ""), "–", "-"), "\\s+", ""))), headers, tracking_product!$1:$1, skuCol, INDEX(tracking_product!$A$2:$Z$1000,,MATCH("SKU", headers, 0)), priceCol, INDEX(tracking_product!$A$2:$Z$1000,,MATCH("' + sourceHeader + '", headers, 0)), key, cleanSku(sku), r, IFNA(MATCH(key, MAP(skuCol, LAMBDA(x, cleanSku(x))), 0), ""), raw, IF(r="", "", INDEX(priceCol, r)), txt, UPPER(TRIM(TO_TEXT(raw))), num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(raw), "[^0-9]", "")), ""), IF(r="", "Product price unavailable in ' + channelName + ' channel", IF(txt="", "Product price unavailable in ' + channelName + ' channel", IF(REGEXMATCH(txt, "^NOT\\s*LISTED$"), "Product not listed in ' + channelName + ' channel", IF(REGEXMATCH(txt, "^TIDAK\\s*DITEMUKAN$"), "Product not found in ' + channelName + ' channel", IF(AND(num<>"", num>0), "tracking_product - ' + channelName + '", "Product price unavailable in ' + channelName + ' channel")))))))))';
}

function buildTrackingLastUpdatedFormula_() {
  return '=MAP(D2:D1000, LAMBDA(sku, IF(sku="", "", LET(cleanSku, LAMBDA(x, UPPER(REGEXREPLACE(SUBSTITUTE(SUBSTITUTE(TRIM(CLEAN(TO_TEXT(x))), CHAR(160), ""), "–", "-"), "\\s+", ""))), headers, tracking_product!$1:$1, skuCol, INDEX(tracking_product!$A$2:$Z$1000,,MATCH("SKU", headers, 0)), dateCol, INDEX(tracking_product!$A$2:$Z$1000,,MATCH("last_updated", headers, 0)), key, cleanSku(sku), r, IFNA(MATCH(key, MAP(skuCol, LAMBDA(x, cleanSku(x))), 0), ""), IF(r="", "", INDEX(dateCol, r))))))';
}

function adjustSpreadsheetForIsi() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Adjust dim_product for Image URL
  const dimSheet = ss.getSheetByName("dim_product");
  if (dimSheet) {
    const lastCol = dimSheet.getLastColumn();
    const rawHeaders = dimSheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const hasImg = rawHeaders.some(h => String(h).trim().toLowerCase() === "image url");
    if (!hasImg) {
      dimSheet.getRange(1, lastCol + 1).setValue("Image URL");
      Logger.log("dim_product column Image URL added.");
    }
  }
  
  // 2. Setup tracking_product sheet
  let trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) {
    trackSheet = ss.insertSheet("tracking_product");
  }

  const trackingHeaders = [
    "Type", "SKU", "link_shopee", "pricing_shopee", "last_updated", "track_status",
    "pricing_guardian", "pricing_watsons", "pricing_sociolla", "srp"
  ];
  const preservedTrackingBySku = new Map();
  const existingTrackInfo = getHeaderInfo_(trackSheet);
  const existingTrackLastRow = trackSheet.getLastRow();
  const existingSkuIdx = getHeaderIndex_(existingTrackInfo.headerMap, ["SKU", "NPD SKU"]);

  if (existingSkuIdx >= 0 && existingTrackLastRow >= 2 && existingTrackInfo.colCount > 0) {
    const existingValues = trackSheet.getRange(2, 1, existingTrackLastRow - 1, existingTrackInfo.colCount).getValues();
    const existingFormulas = trackSheet.getRange(2, 1, existingTrackLastRow - 1, existingTrackInfo.colCount).getFormulas();

    existingValues.forEach((row, rowIndex) => {
      const skuKey = normalizeSkuKey_(row[existingSkuIdx]);
      if (skuKey === "") return;

      const preserved = {};
      trackingHeaders.forEach(header => {
        const idx = getHeaderIndex_(existingTrackInfo.headerMap, [header]);
        preserved[header] = idx >= 0 ? (existingFormulas[rowIndex][idx] || row[idx]) : "";
      });
      preservedTrackingBySku.set(skuKey, preserved);
    });
  }

  trackSheet.clear();
  trackSheet.getRange(1, 1, 1, trackingHeaders.length).setValues([trackingHeaders]);
  
  // Read existing links and prices from pricing_mt
  const mtSheet = ss.getSheetByName("pricing_mt");
  const linkPriceMap = new Map();
  if (mtSheet) {
    const mtLastRow = mtSheet.getLastRow();
    const mtLastCol = mtSheet.getLastColumn();
    if (mtLastRow >= 3) {
      const mtHeaders = mtSheet.getRange(3, 1, 1, mtLastCol).getValues()[0];
      const skuIdx = mtHeaders.findIndex(h => String(h).trim().toLowerCase() === "npd sku" || String(h).trim().toLowerCase() === "sku");
      const linkIdx = mtHeaders.findIndex(h => String(h).trim().toLowerCase() === "link_shopee" || String(h).trim().toLowerCase() === "shopee link");
      const priceIdx = mtHeaders.findIndex(h => String(h).trim().toLowerCase() === "pricing_shopee" || String(h).trim().toLowerCase() === "price_shopee");
      
      if (skuIdx >= 0) {
        mtSheet.getRange(4, 1, mtLastRow - 3, mtLastCol).getValues().forEach(row => {
          const sku = String(row[skuIdx]).trim().toUpperCase();
          const link = linkIdx >= 0 ? String(row[linkIdx] || "").trim() : "";
          const price = priceIdx >= 0 ? row[priceIdx] : "";
          if (sku !== "") {
            linkPriceMap.set(sku, { link, price });
          }
        });
      }
    }
  }
  
  // Populate tracking_product with initial products list
  const initialProducts = [
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-426001" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-79" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-40600" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4431" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4432" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4433" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4434" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4433A" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4540" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4541" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4542" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4543" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4544" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4543A" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4331" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4333" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4190NC" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4191NC" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4192NC" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4193NC" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4193QNW" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-4194WN" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-347" },
    { type: "NPD Tracking (<90 days)", sku: "SKINTIFIC-388" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-31001" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-23" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3431" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3432" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3433" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3434" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3260" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3261" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3262" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3263" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3263A" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-3264" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-170" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-389" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-351" },
    { type: "NPD Tracking (>90 days)", sku: "SKINTIFIC-157" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-05" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-92" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-10" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-191" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-329" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-195" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-1601" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-1602" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-1603" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-1603A" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-1604" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-1600" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-21" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-39" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-340" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-170" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-17100" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-17101" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-17102" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-17103" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-17103A" },
    { type: "Top 15 SKT SKU", sku: "SKINTIFIC-17104" }
  ];
  
  const trackValues = initialProducts.map(p => {
    const skuKey = normalizeSkuKey_(p.sku);
    const meta = linkPriceMap.get(p.sku.toUpperCase()) || { link: "", price: "" };
    const preserved = preservedTrackingBySku.get(skuKey) || {};
    const preservedOr = (header, fallback) => {
      const value = preserved[header];
      return value === "" || value === null || value === undefined ? fallback : value;
    };

    return [
      preservedOr("Type", p.type),
      p.sku,
      preservedOr("link_shopee", meta.link),
      preservedOr("pricing_shopee", meta.price),
      preservedOr("last_updated", ""),
      preservedOr("track_status", "yes"),
      preservedOr("pricing_guardian", ""),
      preservedOr("pricing_watsons", ""),
      preservedOr("pricing_sociolla", ""),
      preservedOr("srp", "")
    ];
  });

  // Append any existing SKUs that are NOT in the hardcoded initialProducts list.
  // This prevents user-added SKUs from being deleted when adjustSpreadsheetForIsi re-runs.
  const initialSkuKeys = new Set(initialProducts.map(p => normalizeSkuKey_(p.sku)));
  preservedTrackingBySku.forEach((preserved, skuKey) => {
    if (!initialSkuKeys.has(skuKey)) {
      const preservedOr = (header, fallback) => {
        const value = preserved[header];
        return value === "" || value === null || value === undefined ? fallback : value;
      };
      trackValues.push([
        preservedOr("Type", "NPD Tracking"),
        skuKey,
        preservedOr("link_shopee", ""),
        preservedOr("pricing_shopee", ""),
        preservedOr("last_updated", ""),
        preservedOr("track_status", "yes"),
        preservedOr("pricing_guardian", ""),
        preservedOr("pricing_watsons", ""),
        preservedOr("pricing_sociolla", ""),
        preservedOr("srp", "")
      ]);
    }
  });

  trackSheet.getRange(2, 1, trackValues.length, trackingHeaders.length).setValues(trackValues);
  Logger.log("tracking_product sheet initialized with " + trackValues.length + " SKUs and " + trackingHeaders.length + " columns.");
  
  // 3. Reset NPD Working structure and formulas
  const workingSheet = ss.getSheetByName("NPD Working");
  if (workingSheet) {
    workingSheet.clear();
    const headers = [
      "Date", "Type", "NPD SKU-GROUP", "NPD SKU", "NPD Name", "Category", "Segment", "Subsegment", "Isi (Ml/G)", "status_sku", "link_shopee", "pricing_shopee",
      "price_watson", "price_watson_source", "price_guardian", "price_guardian_source", "price_sociolla", "price_sociolla_source",
      "shopee_vs_watson", "percentage_watson", "shopee_vs_guardian", "percentage_guardian", "shopee_vs_sociolla", "percentage_sociolla",
      "srp", "Image URL", "last_updated"
    ];
    workingSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // Write row-based formulas for Columns A to J (Row 2 to 200)
    const workingFormulas = [];
    for (let r = 2; r <= 200; r++) {
      workingFormulas.push([
        `=IF(D${r}="","",TODAY())`, // A: Date
        `=IFERROR(INDEX(tracking_product!$A:$A, ROW()), "")`, // B: Type
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:Q, 16, FALSE), ""))`, // C: NPD SKU-GROUP
        `=IFERROR(INDEX(tracking_product!$B:$B, ROW()), "")`, // D: NPD SKU
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:C, 2, FALSE), ""))`, // E: NPD Name
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:T, 19, FALSE), ""))`, // F: Category
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:G, 6, FALSE), ""))`, // G: Segment
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:U, 20, FALSE), ""))`, // H: Subsegment
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:P, 15, FALSE), ""))`, // I: Isi (Ml/G)
        `=IF(D${r}="","",IFERROR(VLOOKUP(D${r}, dim_product!B:H, 7, FALSE), ""))`, // J: status_sku
        `=IFERROR(INDEX(tracking_product!$C:$C, ROW()), "")`, // K: link_shopee
        `=IFERROR(INDEX(tracking_product!$D:$D, ROW()), "")`  // L: pricing_shopee
      ]);
    }
    workingSheet.getRange(2, 1, workingFormulas.length, 12).setFormulas(workingFormulas);
    
    // Set corrected array formulas in Row 2 of Columns M to V
    const arrayFormulas = {
      M: buildTrackingChannelPriceFormula_("pricing_watsons"),
      N: buildTrackingChannelSourceFormula_("pricing_watsons", "Watsons"),
      O: buildTrackingChannelPriceFormula_("pricing_guardian"),
      P: buildTrackingChannelSourceFormula_("pricing_guardian", "Guardian"),
      Q: buildTrackingChannelPriceFormula_("pricing_sociolla"),
      R: buildTrackingChannelSourceFormula_("pricing_sociolla", "Sociolla"),
      S: '=MAP(L2:L1000, M2:M1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num=""), "", mt_num - shopee_num)))))',
      T: '=MAP(L2:L1000, M2:M1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      U: '=MAP(L2:L1000, O2:O1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num=""), "", mt_num - shopee_num)))))',
      V: '=MAP(L2:L1000, O2:O1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      W: '=MAP(L2:L1000, Q2:Q1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      X: '=MAP(L2:L1000, Q2:Q1000, LAMBDA(shopee_price, mt_price, IF(OR(shopee_price="", mt_price=""), "", LET(shopee_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(shopee_price), "[^0-9]", "")), ""), mt_num, IFERROR(VALUE(REGEXREPLACE(TO_TEXT(mt_price), "[^0-9]", "")), ""), IF(OR(shopee_num="", mt_num="", shopee_num=0), "", (mt_num - shopee_num)/shopee_num)))))',
      Y: buildTrackingChannelPriceFormula_("srp"),
      Z: '=MAP(D2:D1000, LAMBDA(sku, IF(sku="", "", IFERROR(VLOOKUP(sku, tracking_product!D:N, 11, FALSE), ""))))',
      AA: buildTrackingLastUpdatedFormula_()
    };
    
    // Set array formulas in row 2
    Object.keys(arrayFormulas).forEach(colLetter => {
      workingSheet.getRange(colLetter + "2").setFormula(arrayFormulas[colLetter]);
    });
    
    // Format sheet
    formatNpdSheet_(workingSheet);
    Logger.log("NPD Working sheet initialized with formulas.");
  }
  
  // 4. Synchronize NPD Historical headers
  const histSheet = ss.getSheetByName("NPD Historical");
  if (histSheet) {
    const headers = [
      "Date", "Type", "NPD SKU-GROUP", "NPD SKU", "NPD Name", "Category", "Segment", "Subsegment", "Isi (Ml/G)", "status_sku", "link_shopee", "pricing_shopee",
      "price_watson", "price_watson_source", "price_guardian", "price_guardian_source", "price_sociolla", "price_sociolla_source",
      "shopee_vs_watson", "percentage_watson", "shopee_vs_guardian", "percentage_guardian", "shopee_vs_sociolla", "percentage_sociolla",
      "srp", "Image URL", "last_updated"
    ];
    histSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    formatNpdSheet_(histSheet);
    Logger.log("NPD Historical headers synchronized with NPD Working.");
  }
}

function getNpdSummaryStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("NPD Summary Today");
  if (!sheet) return null;
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 19) return null;
  
  const values = sheet.getRange(1, 1, 20, 8).getValues();
  
  const scorecards = [];
  // Rows 6 to 13 (indices 5 to 12)
  for (let i = 5; i <= 12; i++) {
    const r = values[i];
    if (r && r[0]) {
      scorecards.push({
        metric: String(r[0]),
        value: r[1],
        coverage: r[2] !== "" ? r[2] : null,
        notes: String(r[3] || "")
      });
    }
  }
  
  const channelPositions = [];
  // Rows 17 to 19 (indices 16 to 18)
  for (let i = 16; i <= 18; i++) {
    const r = values[i];
    if (r && r[0]) {
      channelPositions.push({
        channel: String(r[0]),
        validSkus: r[1],
        moreExpensive: r[2],
        cheaper: r[3],
        samePrice: r[4],
        avgGap: r[5],
        weightedGap: r[6],
        position: String(r[7] || "")
      });
    }
  }
  
  // Extract update date from row 2
  let updateDate = "";
  if (values[1] && values[1][0]) {
    const match = String(values[1][0]).match(/Update Date:\s*([^|]+)/);
    if (match) updateDate = match[1].trim();
    else {
      updateDate = String(values[1][0]).trim();
    }
  }
  
  return {
    updateDate,
    scorecards,
    channelPositions
  };
}

/**
 * Fetches the historical Shopee price points for a specific SKU from NPD Historical.
 * Limited to the last 7 recorded entries.
 */
function getProductPriceHistory(sku) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const histSheet = ss.getSheetByName("NPD Historical");
  if (!histSheet) return [];

  const lastRow = histSheet.getLastRow();
  if (lastRow < 2) return [];

  const histInfo = getHeaderInfo_(histSheet);
  if (histInfo.colCount === 0) return [];

  const normSku = normalizeSkuKey_(sku);
  const history = [];
  const rows = histSheet.getRange(2, 1, lastRow - 1, histInfo.colCount).getValues();

  rows.forEach(row => {
    const obj = rowToObject_(row, histInfo.headerMap);
    if (normalizeSkuKey_(obj.sku) !== normSku) return;

    let dateStr = "";
    if (obj.date instanceof Date) {
      dateStr = Utilities.formatDate(obj.date, "Asia/Jakarta", "dd MMM");
    } else {
      dateStr = String(obj.date || "").trim();
    }
    if (dateStr === "") return;

    const point = {
      date: dateStr,
      shopee: isValidNumber_(obj.shopee) && obj.shopee > 0 ? obj.shopee : "",
      watson: isValidNumber_(obj.watson) && obj.watson > 0 ? obj.watson : "",
      guardian: isValidNumber_(obj.guardian) && obj.guardian > 0 ? obj.guardian : "",
      sociolla: isValidNumber_(obj.sociolla) && obj.sociolla > 0 ? obj.sociolla : "",
      srp: isValidNumber_(obj.srp) && obj.srp > 0 ? obj.srp : ""
    };

    if (point.shopee !== "" || point.watson !== "" || point.guardian !== "" || point.sociolla !== "" || point.srp !== "") {
      history.push(point);
    }
  });

  // Return the last 7 entries for trend analysis
  return history.slice(-7);
}

/**
 * Fetch SKU list with tracking status for SKU Management Panel (Item 7)
 * Connects to dim_product (matching sku_code -> description) and NPD Working for product names
 */
function getSkuManagementList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) return [];

  // 1. Map SKU -> Product Name from dim_product sheet
  const productNameBySku = new Map();
  const dimSheet = ss.getSheetByName("dim_product");
  if (dimSheet) {
    const dimInfo = getHeaderInfo_(dimSheet);
    const dimSkuIdx = getHeaderIndex_(dimInfo.headerMap, ["sku_code", "sku", "npd_sku", "code"]);
    const dimDescIdx = getHeaderIndex_(dimInfo.headerMap, ["description", "name", "product_name", "npd_name"]);
    const dimLastRow = dimSheet.getLastRow();

    if (dimSkuIdx >= 0 && dimDescIdx >= 0 && dimLastRow >= 2) {
      const dimValues = dimSheet.getRange(2, 1, dimLastRow - 1, dimInfo.colCount).getValues();
      dimValues.forEach(row => {
        const key = normalizeSkuKey_(row[dimSkuIdx]);
        const desc = cleanCellText_(row[dimDescIdx]);
        if (key !== "" && desc !== "") {
          productNameBySku.set(key, desc);
        }
      });
    }
  }

  // 2. Fallback / Supplement from NPD Working sheet
  const workingSheet = ss.getSheetByName(NPD_SNAPSHOT_CONFIG.inputSheetName || "NPD Working");
  if (workingSheet) {
    const workInfo = getHeaderInfo_(workingSheet);
    const workSkuIdx = getHeaderIndex_(workInfo.headerMap, ["SKU", "NPD SKU"]);
    const workNameIdx = getHeaderIndex_(workInfo.headerMap, ["Name", "NPD Name", "Description"]);
    const workLastRow = workingSheet.getLastRow();

    if (workSkuIdx >= 0 && workNameIdx >= 0 && workLastRow >= 2) {
      const workValues = workingSheet.getRange(2, 1, workLastRow - 1, workInfo.colCount).getValues();
      workValues.forEach(row => {
        const key = normalizeSkuKey_(row[workSkuIdx]);
        const name = cleanCellText_(row[workNameIdx]);
        if (key !== "" && name !== "" && !productNameBySku.has(key)) {
          productNameBySku.set(key, name);
        }
      });
    }
  }

  // 3. Build result list from tracking_product
  const trackInfo = getHeaderInfo_(trackSheet);
  const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const nameIdx = getHeaderIndex_(trackInfo.headerMap, ["Name", "NPD Name", "Description"]);
  const typeIdx = getHeaderIndex_(trackInfo.headerMap, ["Type"]);
  const statusIdx = getHeaderIndex_(trackInfo.headerMap, ["track_status", "Track Status", "tracking_status"]);
  const lastRow = trackSheet.getLastRow();

  if (skuIdx < 0 || lastRow < 2) return [];

  const values = trackSheet.getRange(2, 1, lastRow - 1, trackInfo.colCount).getValues();
  const list = [];
  values.forEach((row, i) => {
    const sku = cleanCellText_(row[skuIdx]);
    if (sku) {
      const normSku = normalizeSkuKey_(sku);
      let name = nameIdx >= 0 ? cleanCellText_(row[nameIdx]) : "";
      if (!name && productNameBySku.has(normSku)) {
        name = productNameBySku.get(normSku);
      }

      list.push({
        rowIndex: i + 2,
        sku: sku,
        name: name,
        type: typeIdx >= 0 ? cleanCellText_(row[typeIdx]) : "",
        trackStatus: statusIdx >= 0 ? (cleanCellText_(row[statusIdx]).toLowerCase() === "no" ? "no" : "yes") : "yes"
      });
    }
  });
  return list;
}

/**
 * Toggle SKU tracking status (yes/no) in tracking_product sheet
 */
function updateSkuTrackStatus(sku, status) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) return { success: false, message: "tracking_product sheet not found" };

  const trackInfo = getHeaderInfo_(trackSheet);
  const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const statusIdx = getHeaderIndex_(trackInfo.headerMap, ["track_status", "Track Status", "tracking_status"]);
  const lastRow = trackSheet.getLastRow();

  if (skuIdx < 0 || statusIdx < 0 || lastRow < 2) {
    return { success: false, message: "Required columns (SKU / track_status) not found" };
  }

  const targetSkuKey = normalizeSkuKey_(sku);
  const range = trackSheet.getRange(2, 1, lastRow - 1, trackInfo.colCount);
  const values = range.getValues();
  let updated = false;

  for (let i = 0; i < values.length; i++) {
    if (normalizeSkuKey_(values[i][skuIdx]) === targetSkuKey) {
      const newStatus = (status || "yes").toString().toLowerCase() === "yes" ? "yes" : "no";
      trackSheet.getRange(i + 2, statusIdx + 1).setValue(newStatus);
      updated = true;
    }
  }

  if (updated) {
    return { success: true, message: "SKU " + sku + " status updated to " + status };
  } else {
    return { success: false, message: "SKU " + sku + " not found in tracking_product" };
  }
}

/**
 * Append new SKU to tracking_product sheet
 */
function addNewSku(type, sku, linkShopee) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const trackSheet = ss.getSheetByName("tracking_product");
  if (!trackSheet) return { success: false, message: "tracking_product sheet not found" };

  const trackInfo = getHeaderInfo_(trackSheet);
  const skuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const typeIdx = getHeaderIndex_(trackInfo.headerMap, ["Type"]);
  const linkIdx = getHeaderIndex_(trackInfo.headerMap, ["Link Shopee", "Shopee Link"]);
  const statusIdx = getHeaderIndex_(trackInfo.headerMap, ["track_status", "Track Status", "tracking_status"]);

  if (skuIdx < 0) return { success: false, message: "SKU column not found in tracking_product" };

  const newRow = new Array(trackInfo.colCount).fill("");
  if (typeIdx >= 0) newRow[typeIdx] = type || "Uncategorized";
  newRow[skuIdx] = sku;
  if (linkIdx >= 0) newRow[linkIdx] = linkShopee || "";
  if (statusIdx >= 0) newRow[statusIdx] = "yes";

  trackSheet.appendRow(newRow);
  return { success: true, message: "SKU " + sku + " added successfully!" };
}

function debugMissingSkus() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const trackSheet = ss.getSheetByName("tracking_product");
  const workingSheet = ss.getSheetByName("NPD Working");
  
  if (!trackSheet) {
    Logger.log("ERROR: tracking_product sheet not found");
    return "ERROR: tracking_product sheet not found";
  }
  if (!workingSheet) {
    Logger.log("ERROR: NPD Working sheet not found");
    return "ERROR: NPD Working sheet not found";
  }
  
  const trackInfo = getHeaderInfo_(trackSheet);
  const trackSkuIdx = getHeaderIndex_(trackInfo.headerMap, ["SKU", "NPD SKU"]);
  const trackStatusIdx = getHeaderIndex_(trackInfo.headerMap, ["track_status", "Track Status", "tracking_status"]);
  const trackValues = trackSheet.getRange(2, 1, trackSheet.getLastRow() - 1, trackInfo.colCount).getValues();
  
  const yesSkus = [];
  trackValues.forEach(row => {
    const sku = cleanCellText_(row[trackSkuIdx]);
    const status = cleanCellText_(row[trackStatusIdx]).toLowerCase();
    if (sku && status === "yes") {
      yesSkus.push(normalizeSkuKey_(sku));
    }
  });
  
  const activeProducts = getNpdWorkingProducts();
  const activeSkuKeys = new Set(activeProducts.map(p => normalizeSkuKey_(p.sku)));
  
  const missing = [];
  const workingInfo = getHeaderInfo_(workingSheet);
  const workingValues = workingSheet.getRange(2, 1, workingSheet.getLastRow() - 1, workingInfo.colCount).getValues();
  
  yesSkus.forEach(sku => {
    if (!activeSkuKeys.has(sku)) {
      // Find this SKU in working sheet to see what its values are
      let workingRow = null;
      for (let i = 0; i < workingValues.length; i++) {
        const workingSku = normalizeSkuKey_(workingValues[i][getHeaderIndex_(workingInfo.headerMap, ["NPD SKU", "SKU"])]);
        if (workingSku === sku) {
          workingRow = rowToObject_(workingValues[i], workingInfo.headerMap);
          break;
        }
      }
      missing.push({
        sku: sku,
        inWorking: !!workingRow,
        statusSku: workingRow ? workingRow.statusSku : "N/A",
        name: workingRow ? workingRow.name : "N/A"
      });
    }
  });
  
  const result = {
    totalYesInTracking: yesSkus.length,
    activeInApp: activeSkuKeys.size,
    missingCount: missing.length,
    missingDetails: missing
  };
  
  Logger.log(JSON.stringify(result, null, 2));
  return JSON.stringify(result, null, 2);
}
