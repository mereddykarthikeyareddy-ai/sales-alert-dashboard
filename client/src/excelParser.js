import * as XLSX from "xlsx";

const HEADER_SCAN_LIMIT = 60;
const MIN_HEADER_SCORE = 3;

const CANONICAL_COLUMNS = {
  brandName: "Brand Name",
  clicks: "Clicks",
  sales: "Sales",
  revenue: "Revenue",
  gmv: "GMV",
  remarks: "Remarks",
  date: "Date"
};

const COLUMN_ALIASES = {
  brandName: [
    "brand",
    "brand name",
    "merchant",
    "merchant name",
    "merchant details name",
    "store",
    "store name",
    "shop",
    "shop name",
    "retailer",
    "retailer name",
    "publisher",
    "publisher name",
    "partner",
    "partner name",
    "advertiser",
    "advertiser name",
    "seller",
    "seller name",
    "vendor",
    "vendor name",
    "campaign",
    "campaign name"
  ],
  clicks: ["clicks", "click", "no of clicks", "number of clicks", "total clicks", "visits", "traffic", "sessions", "unique clicks", "gross clicks"],
  sales: ["sales", "sale", "no of sales", "number of sales", "orders", "order", "total sales", "transactions", "conversions", "conversion", "approved orders"],
  revenue: ["revenue", "earnings", "earning", "commission", "payout", "income", "net revenue", "total revenue", "amount", "net amount"],
  gmv: ["gmv", "gross merchandise value", "gross sales", "order value", "sales value", "aov value", "cart value", "basket value"],
  remarks: ["remarks", "remark", "notes", "note", "comments", "comment", "reason", "status reason"],
  date: ["date", "day", "report date", "transaction date", "order date"]
};

const REQUIRED_SIGNALS = ["brandName", "sales", "revenue", "clicks"];

export function parseWorkbookRows(workbook) {
  try {
    const candidates = workbook.SheetNames.map((sheetName) => inspectSheet(workbook.Sheets[sheetName], sheetName))
      .filter(Boolean)
      .sort((a, b) => b.score - a.score || b.dataRows - a.dataRows);

    if (!candidates.length || candidates[0].score < MIN_HEADER_SCORE) {
      throw new Error("Could not find a usable sales table. Please check that the file contains brand/merchant, sales/orders, revenue/earnings, or clicks columns.");
    }

    const brandSheetCandidates = candidates.filter(isBrandDetailCandidate);
    const selectedCandidates = brandSheetCandidates.length > 1 ? brandSheetCandidates : [candidates[0]];
    const rows = selectedCandidates.flatMap((candidate) => buildRows(candidate));
    const detectedColumns = [...new Set(selectedCandidates.flatMap((candidate) => candidate.columns.map((column) => column.outputName).filter(Boolean)))];
    const detectedSheets = selectedCandidates.map((candidate) => candidate.sheetName);

    console.info("[Excel Parser] Detected sheet:", detectedSheets.join(", "));
    console.info("[Excel Parser] Detected columns:", detectedColumns);
    console.info("[Excel Parser] Cleaned dataframe shape:", { rows: rows.length, columns: detectedColumns.length });

    if (!rows.length) {
      throw new Error("The detected table has headers but no usable data rows.");
    }

    if (!rows.some((row) => !isBlank(row[CANONICAL_COLUMNS.brandName]))) {
      throw new Error("Could not identify the brand. If each brand is a separate sheet, make sure the sheet tabs are named after the brands and contain sales metrics.");
    }

    return rows;
  } catch (error) {
    const message = error instanceof Error ? error.message : "Could not parse this Excel file.";
    throw new Error(message);
  }
}

function inspectSheet(sheet, sheetName) {
  if (!sheet?.["!ref"]) return null;

  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    raw: false,
    blankrows: true
  });

  fillMergedCells(rows, sheet["!merges"]);
  const trimmedRows = trimEmptyRowsAndColumns(rows);
  if (!trimmedRows.length) return null;

  const scanLimit = Math.min(trimmedRows.length, HEADER_SCAN_LIMIT);
  let best = null;

  for (let rowIndex = 0; rowIndex < scanLimit; rowIndex += 1) {
    const columns = makeHeaderColumns(trimmedRows, rowIndex);
    const seen = new Set(columns.map((column) => column.canonical).filter(Boolean));
    const hasBrand = seen.has("brandName") || isLikelyBrandSheetName(sheetName);
    const metricCount = ["sales", "revenue", "clicks", "gmv"].filter((signal) => seen.has(signal)).length;
    const signalCount = REQUIRED_SIGNALS.filter((signal) => seen.has(signal)).length;
    const dataRows = countDataRows(trimmedRows, rowIndex + 1, columns);
    const nonEmptyHeaders = columns.filter((column) => column.header).length;
    const score = signalCount * 3
      + seen.size
      + (hasBrand ? 6 : -8)
      + metricCount * 2
      + Math.min(dataRows, 10) * 0.2
      + Math.min(nonEmptyHeaders, 8) * 0.1;

    if (!best || score > best.score) {
      best = {
        sheetName,
        rows: trimmedRows,
        headerRowIndex: rowIndex,
        columns,
        inferredBrandName: seen.has("brandName") ? "" : inferBrandNameFromSheet(sheetName),
        score,
        dataRows
      };
    }
  }

  return best;
}

function buildRows(candidate) {
  const outputRows = [];

  candidate.rows.slice(candidate.headerRowIndex + 1).forEach((sourceRow) => {
    if (isEmptyRow(sourceRow)) return;

    const row = {};

    candidate.columns.forEach((column, index) => {
      if (!column.outputName) return;
      row[column.outputName] = sourceRow[index] ?? "";
    });

    if (candidate.inferredBrandName && isBlank(row[CANONICAL_COLUMNS.brandName])) {
      row[CANONICAL_COLUMNS.brandName] = candidate.inferredBrandName;
    }

    if (Object.values(row).every(isBlank)) return;
    outputRows.push(row);
  });

  return outputRows;
}

function isBrandDetailCandidate(candidate) {
  const detected = new Set(candidate.columns.map((column) => column.canonical).filter(Boolean));
  const hasMetricTable = ["sales", "revenue", "clicks", "gmv"].filter((column) => detected.has(column)).length >= 2;
  return candidate.score >= MIN_HEADER_SCORE
    && candidate.dataRows > 0
    && hasMetricTable
    && Boolean(candidate.inferredBrandName);
}

function makeHeaderColumns(rows, rowIndex) {
  const currentRow = rows[rowIndex] || [];
  const previousRow = rows[rowIndex - 1] || [];
  const secondPreviousRow = rows[rowIndex - 2] || [];
  const used = new Map();

  return currentRow.map((cell, columnIndex) => {
    const parts = [
      secondPreviousRow[columnIndex],
      previousRow[columnIndex],
      cell
    ].map(cleanCell).filter(Boolean);

    const header = compactHeader(parts);
    const canonical = findCanonicalColumn(header) || findCanonicalColumn(cell);
    const baseName = canonical ? CANONICAL_COLUMNS[canonical] : cleanCell(cell);
    const outputName = baseName ? uniqueName(baseName, used) : "";

    return { header, canonical, outputName };
  });
}

function compactHeader(parts) {
  const uniqueParts = parts.filter((part, index) => parts.indexOf(part) === index);
  return uniqueParts.join(" ");
}

function findCanonicalColumn(value) {
  const normalizedValue = normalizeHeader(value);
  if (!normalizedValue) return "";

  for (const [canonical, aliases] of Object.entries(COLUMN_ALIASES)) {
    if (aliases.some((alias) => normalizedValue === normalizeHeader(alias))) {
      return canonical;
    }
  }

  for (const [canonical, aliases] of Object.entries(COLUMN_ALIASES)) {
    if (aliases.some((alias) => headerMatches(normalizedValue, normalizeHeader(alias)))) {
      return canonical;
    }
  }

  return "";
}

function headerMatches(value, alias) {
  const cleanValue = value.trim();
  const cleanAlias = alias.trim();
  const aliasTokens = cleanAlias.split(" ").filter(Boolean);
  const valueTokens = new Set(cleanValue.split(" ").filter(Boolean));

  return cleanValue === cleanAlias
    || (aliasTokens.length > 1 && (cleanValue.includes(` ${cleanAlias} `) || aliasTokens.every((token) => valueTokens.has(token))));
}

function isLikelyBrandSheetName(sheetName) {
  const normalized = normalizeHeader(sheetName).trim();
  const genericSheetNames = new Set(["sheet1", "sheet2", "sheet3", "summary", "dashboard", "report", "data", "raw data"]);
  return Boolean(normalized) && !genericSheetNames.has(normalized);
}

function inferBrandNameFromSheet(sheetName) {
  return isLikelyBrandSheetName(sheetName) ? cleanCell(sheetName) : "";
}

function countDataRows(rows, startIndex, columns) {
  const usefulIndexes = columns
    .map((column, index) => (column.canonical ? index : -1))
    .filter((index) => index >= 0);

  return rows.slice(startIndex).filter((row) => usefulIndexes.some((index) => !isBlank(row[index]))).length;
}

function trimEmptyRowsAndColumns(rows) {
  const nonEmptyRows = rows.filter((row) => !isEmptyRow(row));
  if (!nonEmptyRows.length) return [];

  const maxColumns = Math.max(...nonEmptyRows.map((row) => row.length));
  const usefulColumns = [];

  for (let columnIndex = 0; columnIndex < maxColumns; columnIndex += 1) {
    if (nonEmptyRows.some((row) => !isBlank(row[columnIndex]))) {
      usefulColumns.push(columnIndex);
    }
  }

  return nonEmptyRows.map((row) => usefulColumns.map((columnIndex) => row[columnIndex] ?? ""));
}

function fillMergedCells(rows, merges = []) {
  merges.forEach((range) => {
    const value = rows[range.s.r]?.[range.s.c];
    if (isBlank(value)) return;

    for (let rowIndex = range.s.r; rowIndex <= range.e.r; rowIndex += 1) {
      rows[rowIndex] ||= [];
      for (let columnIndex = range.s.c; columnIndex <= range.e.c; columnIndex += 1) {
        if (isBlank(rows[rowIndex][columnIndex])) {
          rows[rowIndex][columnIndex] = value;
        }
      }
    }
  });
}

function uniqueName(name, used) {
  const count = used.get(name) || 0;
  used.set(name, count + 1);
  return count ? `${name} ${count + 1}` : name;
}

function cleanCell(value) {
  return String(value ?? "").replace(/\s+/g, " ").trim();
}

function normalizeHeader(value) {
  return ` ${cleanCell(value).toLowerCase().replace(/[^a-z0-9]+/g, " ").trim()} `;
}

function isEmptyRow(row) {
  return !row || row.every(isBlank);
}

function isBlank(value) {
  return cleanCell(value) === "";
}
