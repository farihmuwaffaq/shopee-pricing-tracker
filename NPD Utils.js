/**
 * NPD Utils.js
 * Shared utility functions for Skintific Pricing Tracker (Google Apps Script).
 */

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
  return Utilities.formatDate(date, timezone || "Asia/Jakarta", "yyyy-MM-dd");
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
  const valid = (numbers || []).filter(isValidNumber_);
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

function getHeaderInfo_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return { headers: [], headerMap: {}, colCount: 0 };
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const headerMap = {};
  headers.forEach((h, idx) => {
    const key = normalizeHeaderKey_(h);
    if (key && headerMap[key] === undefined) {
      headerMap[key] = idx;
    }
  });
  return { headers: headers, headerMap: headerMap, colCount: lastCol };
}

function getHeaderIndex_(headerMap, names) {
  for (let i = 0; i < names.length; i++) {
    const key = normalizeHeaderKey_(names[i]);
    if (headerMap[key] !== undefined) return headerMap[key];
  }
  return -1;
}

function getByHeaders_(row, headerMap, names) {
  const idx = getHeaderIndex_(headerMap, names);
  return idx >= 0 ? row[idx] : "";
}
