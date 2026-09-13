/*
 * signal-extractor.js
 * -------------------
 * MENTOR Phase 2, Step 1 — generalized signal extraction.
 *
 * Today MENTOR only understands a sheet if its name and column order
 * exactly match the Three Sisters Kitchen demo (see parseInvoiceRows,
 * parseBankRows etc. in "Mentor workbook index/mentor-workbook-index.js").
 * That breaks the moment a real client's workbook uses different sheet
 * names or column layouts.
 *
 * This module doesn't know what a "bank statement" or "invoice list" is.
 * It only answers one question, per column, for ANY sheet: what does the
 * data in this column actually look like? Classification (Step 2) is a
 * separate layer built on top of these numbers — kept separate so the
 * signals stay honest and reusable even if the classification rules change.
 *
 * Pure functions, no Office.js dependency — so this can be unit-tested
 * directly in Node against a real .xlsx file, not only inside Excel.
 * A thin Excel-aware wrapper (extractSheetSignalsFromRange) is included
 * at the bottom for when this gets wired into the live add-in.
 *
 * KNOWN GAP, not silently glossed over: this module assumes exactly ONE
 * header row. A real client workpaper can use a two-level merged-header
 * layout instead — a section label ("Difference", "Liability accounted as
 * per Books") merged across several columns on the row ABOVE the row this
 * module actually reads as "the header" (e.g. "CGST"/"SGST"/"IGST" repeated
 * once per section). Confirmed on a real file: the formula-driven-column
 * flag (isFormulaDriven, see extractColumnSignals) still correctly fires on
 * the right column in that case, but the candidate's displayed header text
 * is just "CGST" — the section name is invisible to every consumer of this
 * module, since it only ever sees one header row. Not fixed here — the
 * warning label alone is enough protection to not act on immediately, but
 * a future pass could thread the nearest merged-section label above the
 * header row into each column's signal for richer prompt context.
 */

// ---------------------------------------------------------------
// 1. HEADER ROW DETECTION
//    Generic replacement for the old keyword-list approach
//    (mentorFindHeaderRowIdx looked for "invoice"/"amount"/"category").
//    A header row is identified by SHAPE, not by knowing the vocabulary
//    of any particular client's column names: mostly text, at least two
//    filled cells, and real data actually follows it.
// ---------------------------------------------------------------
function isBlankCell(value) {
  return value === "" || value === null || value === undefined;
}

// Per-row shape test only — mostly text, at least two filled cells. Split
// out from findHeaderRowIndex() (which additionally requires real data to
// follow) so sheet-block-segmenter.js can reuse the exact same per-row
// definition of "looks like a header" for its own, different purpose:
// finding EVERY header-shaped row in a sheet, not just the first.
function isHeaderShapedRow(row) {
  const nonBlank = row.filter((c) => !isBlankCell(c));
  if (nonBlank.length < 2) return false; // a lone title cell isn't a header row

  const textCells = nonBlank.filter((c) => typeof c === "string" && isNaN(Number(c)));
  return textCells.length / nonBlank.length >= 0.6;
}

// Once at least one candidate is found, keep scanning up to this many MORE
// rows looking for a WIDER one before settling — bounded so a real header
// buried deep in a huge sheet is never mistaken for one sitting near the
// top, while still being generous enough for the real-world case this
// exists to fix (see below).
const HEADER_WIDER_CANDIDATE_SEARCH_WINDOW = 20;

// A real header row is virtually always the WIDEST header-shaped row near
// the top of a sheet — real hand-built practitioner workpapers routinely
// have narrow title/section-label/dropdown-legend rows ABOVE the actual
// table (e.g. a lone "Scope: FY 2024-25" cell, or a 2-cell "Yes"/"No"
// data-validation source list) that pass the same coarse "mostly text, 2+
// cells, something non-blank follows" shape test a real header does —
// confirmed on a real client workpaper where the genuine header (18-50
// non-blank cells, matching the data rows immediately below it) sat 2-5
// rows below a narrow false-positive candidate (2-4 non-blank cells,
// followed immediately by a sharp drop-off, not real tabular data).
// First-match-wins previously landed on the narrow decoy every time.
//
// But "widest wins" alone over-corrects: real transactional GST data is
// itself often majority-text (GSTINs held as strings, party names, period
// labels, Yes/No flags), so a genuine DATA row can pass the same >=60%
// text shape test as a header AND be as wide or wider than the real
// header — confirmed on the same real workpaper, where a data row one
// column wider than the true header outscored it on width alone and got
// wrongly selected.
//
// The reliable extra signal is that a real header is *purely* text — every
// non-blank cell is a label, never a value that parses as a number —
// whereas a data row mixes text fields with numeric ones (amounts, rates)
// even when it clears the 60% threshold. So: among header-shaped +
// data-below candidates within the window, prefer the WIDEST one that is
// 100% text; only fall back to the first candidate overall (the original,
// pre-width-fix behavior) if no candidate in the window is purely text —
// keeping that case exactly as reliable as it was before this fix.
function findHeaderRowIndex(values) {
  let firstCandidateIndex = -1;
  let bestPureTextIndex = -1;
  let bestPureTextWidth = -1;

  for (let i = 0; i < values.length; i++) {
    if (firstCandidateIndex !== -1 && i > firstCandidateIndex + HEADER_WIDER_CANDIDATE_SEARCH_WINDOW) break;
    if (!isHeaderShapedRow(values[i])) continue;

    const hasDataBelow = values.slice(i + 1, i + 6).some((r) => r.some((c) => !isBlankCell(c)));
    if (!hasDataBelow) continue;

    if (firstCandidateIndex === -1) firstCandidateIndex = i;

    const nonBlank = values[i].filter((c) => !isBlankCell(c));
    const isPureText = nonBlank.every((c) => typeof c === "string" && isNaN(Number(c)));

    if (isPureText && nonBlank.length > bestPureTextWidth) {
      bestPureTextWidth = nonBlank.length;
      bestPureTextIndex = i;
    }
  }

  return bestPureTextIndex !== -1 ? bestPureTextIndex : firstCandidateIndex;
}

// ---------------------------------------------------------------
// 2. PER-CELL TYPE DETECTION
// ---------------------------------------------------------------
const DATE_STRING_PATTERNS = [
  /^\d{4}-\d{1,2}-\d{1,2}$/, // 2026-06-05 (ISO)
  /^\d{1,2}[\/.\-]\d{1,2}[\/.\-]\d{2,4}$/, // 5/6/2026, 05.06.2026, 5-6-26
  /^[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}$/, // June 5, 2026 / June 5 2026
  /^\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}$/, // 5 June 2026
  /^[A-Za-z]{3,9}\s+\d{4}$/, // Jun 2026 (month-label columns, e.g. POS "Month")
];

const NUMERIC_STRING_PATTERN = /^\(?[-+]?[$£€¥]?\s?\d{1,3}(,\d{3})*(\.\d+)?%?\)?$/;

// Excel date format codes always use d/m/y letter tokens and never use
// '0' or '#' digit placeholders — that combination is what separates a
// date format from a plain number/currency format string.
function formatLooksLikeDate(numberFormat) {
  if (!numberFormat) return false;
  const stripped = numberFormat.replace(/\[[^\]]*\]/g, "");
  if (stripped.toLowerCase() === "general" || stripped === "@") return false;
  return /[dmy]/i.test(stripped) && !/[#0]/.test(stripped);
}

function formatLooksLikeNumeric(numberFormat) {
  if (!numberFormat) return false;
  const stripped = numberFormat.replace(/\[[^\]]*\]/g, "");
  return /[#0]/.test(stripped);
}

// Serial-date range roughly spanning 1990-01-01 to 2035-12-31. Only used
// as a FALLBACK when no number-format metadata is available (e.g. a plain
// values-only read) — Excel serials and plain currency amounts overlap in
// range, so this is a weak signal, not a confident one. Kept separate in
// the output (see `dateSerialFallbackCount`) so Step 2 can weigh it accordingly.
const PLAUSIBLE_DATE_SERIAL_MIN = 32874;
const PLAUSIBLE_DATE_SERIAL_MAX = 49674;

function classifyCell(value, numberFormat) {
  if (isBlankCell(value)) return { type: "blank" };
  if (value instanceof Date) return { type: "date" };

  if (numberFormat) {
    if (formatLooksLikeDate(numberFormat)) return { type: "date" };
    if (formatLooksLikeNumeric(numberFormat)) return { type: "numeric" };
  }

  if (typeof value === "number") {
    const isPlausibleDateSerial = value >= PLAUSIBLE_DATE_SERIAL_MIN && value <= PLAUSIBLE_DATE_SERIAL_MAX;
    if (!numberFormat && isPlausibleDateSerial) {
      return { type: "date", fromDateSerialFallback: true };
    }
    return { type: "numeric" };
  }

  if (typeof value === "string") {
    const trimmed = value.trim();
    if (trimmed === "") return { type: "blank" };
    if (DATE_STRING_PATTERNS.some((re) => re.test(trimmed))) return { type: "date" };
    if (NUMERIC_STRING_PATTERN.test(trimmed)) return { type: "numeric" };
    return { type: "text" };
  }

  return { type: "text" }; // booleans and anything else — rare, treat as categorical text
}

// ---------------------------------------------------------------
// 3. PER-COLUMN SIGNAL AGGREGATION
// ---------------------------------------------------------------
function normalizeForDistinctCount(value) {
  return typeof value === "string" ? value.trim() : String(value);
}

function computeMonotonicSignal(numericValuesInOrder) {
  if (numericValuesInOrder.length < 2) {
    return {
      numericSampleSize: numericValuesInOrder.length,
      increasingRatio: null,
      decreasingRatio: null,
      isMonotonicIncreasing: false,
      isMonotonicDecreasing: false,
    };
  }

  let increasingPairs = 0;
  let decreasingPairs = 0;
  const totalPairs = numericValuesInOrder.length - 1;

  for (let i = 1; i < numericValuesInOrder.length; i++) {
    if (numericValuesInOrder[i] >= numericValuesInOrder[i - 1]) increasingPairs++;
    if (numericValuesInOrder[i] <= numericValuesInOrder[i - 1]) decreasingPairs++;
  }

  const increasingRatio = increasingPairs / totalPairs;
  const decreasingRatio = decreasingPairs / totalPairs;

  return {
    numericSampleSize: numericValuesInOrder.length,
    increasingRatio,
    decreasingRatio,
    // Running-balance signature: every step moves the same direction (or holds).
    // Ratio-based rather than a strict "every single pair" check, so one bad
    // data-entry cell doesn't erase an otherwise-clear signal.
    isMonotonicIncreasing: increasingRatio === 1,
    isMonotonicDecreasing: decreasingRatio === 1,
  };
}

// Sign distribution of a numeric column — e.g. a bank statement's Amount
// column mixes positive and negative values (debits and credits in one
// column), while an invoice's Net Amount column is almost always all-positive.
function computeSignStats(numericValuesInOrder) {
  const n = numericValuesInOrder.length;
  if (n === 0) {
    return { positiveCount: 0, negativeCount: 0, zeroCount: 0, pctPositive: 0, pctNegative: 0, pctZero: 0, hasBothSigns: false };
  }

  let positiveCount = 0;
  let negativeCount = 0;
  let zeroCount = 0;
  for (const value of numericValuesInOrder) {
    if (value > 0) positiveCount++;
    else if (value < 0) negativeCount++;
    else zeroCount++;
  }

  return {
    positiveCount,
    negativeCount,
    zeroCount,
    pctPositive: positiveCount / n,
    pctNegative: negativeCount / n,
    pctZero: zeroCount / n,
    hasBothSigns: positiveCount > 0 && negativeCount > 0,
  };
}

// A cell counts as formula-driven when its formulas-grid entry is a string
// starting with "=" — the same convention Office.js's own range.formulas
// uses (a formula cell holds the formula text; a plain-value cell holds
// its literal value, never a leading "="), which xlsx-test-helper.js's
// SheetJS-backed reading normalizes to match for offline testing.
function isFormulaCell(value) {
  return typeof value === "string" && value.startsWith("=");
}

function extractColumnSignals(colIndex, header, dataRows, numberFormatRows, formulaRows) {
  const typeCounts = { blank: 0, date: 0, numeric: 0, text: 0 };
  const valueCounts = new Map();
  const numericValuesInOrder = [];
  const sampleValues = [];
  let dateSerialFallbackCount = 0;
  let formulaCount = 0;

  for (let r = 0; r < dataRows.length; r++) {
    const value = dataRows[r][colIndex];
    const numberFormat = numberFormatRows ? numberFormatRows[r][colIndex] : undefined;
    const { type, fromDateSerialFallback } = classifyCell(value, numberFormat);

    typeCounts[type]++;
    if (fromDateSerialFallback) dateSerialFallbackCount++;

    if (formulaRows && isFormulaCell(formulaRows[r][colIndex])) formulaCount++;

    if (type === "blank") continue;

    if (type === "numeric") {
      const numericValue = typeof value === "number" ? value : parseFloat(String(value).replace(/[,$£€¥%()]/g, ""));
      if (!isNaN(numericValue)) numericValuesInOrder.push(numericValue);
    }

    const key = normalizeForDistinctCount(value);
    valueCounts.set(key, (valueCounts.get(key) || 0) + 1);

    if (sampleValues.length < 5) sampleValues.push(value);
  }

  const nonBlankCount = dataRows.length - typeCounts.blank;
  const pct = (count) => (nonBlankCount === 0 ? 0 : count / nonBlankCount);

  const topValues = [...valueCounts.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5)
    .map(([value, count]) => ({ value, count }));

  return {
    index: colIndex,
    header: header === undefined ? null : header,
    nonBlankCount,
    blankCount: typeCounts.blank,
    pctBlank: dataRows.length === 0 ? 0 : typeCounts.blank / dataRows.length,
    pctDate: pct(typeCounts.date),
    pctNumeric: pct(typeCounts.numeric),
    pctText: pct(typeCounts.text),
    dateSerialFallbackCount,
    distinctCount: valueCounts.size,
    distinctRatio: nonBlankCount === 0 ? 0 : valueCounts.size / nonBlankCount,
    topValues,
    monotonic: computeMonotonicSignal(numericValuesInOrder),
    signStats: computeSignStats(numericValuesInOrder),
    sampleValues,
    formulaCount,
    // Majority, not "any" — a column with one incidental formula cell
    // among many raw values is still substantially raw data; a column
    // that's PREDOMINANTLY formulas (a computed "Difference"/"Variance"
    // section) is the case worth flagging as not-real-source-data. Ratio
    // is over NON-BLANK cells (same denominator as pctDate/pctNumeric/
    // pctText above), not the sheet's full data-row count — confirmed on
    // a real file where a small comparison section (e.g. 45 populated
    // rows) sits within a much taller sheet (450+ data rows); dividing by
    // the full row count diluted an ACTUAL 100%-formula column down to
    // ~10%, missing it entirely. formulaCount can in principle exceed
    // nonBlankCount (a formula evaluating to a blank result still counts
    // as a formula cell but not a non-blank one) — >= 1.0 still correctly
    // reads as "yes, driven by formulas," so this isn't clamped.
    isFormulaDriven: nonBlankCount > 0 && formulaCount / nonBlankCount >= 0.5,
  };
}

// ---------------------------------------------------------------
// 4. TOP-LEVEL: ONE SHEET, MANY SHEETS
// ---------------------------------------------------------------
function extractSheetSignals(sheetName, values, options) {
  const opts = options || {};
  const numberFormats = opts.numberFormats || null;
  const formulas = opts.formulas || null;

  if (!values || values.length === 0) {
    return { sheetName, headerRowIndex: -1, headerLabels: [], dataRowCount: 0, columnCount: 0, columns: [] };
  }

  const headerRowIndex = opts.headerRowIndex !== undefined ? opts.headerRowIndex : findHeaderRowIndex(values);
  const dataStartRow = headerRowIndex === -1 ? 0 : headerRowIndex + 1;
  const dataRows = values.slice(dataStartRow);
  const numberFormatRows = numberFormats ? numberFormats.slice(dataStartRow) : null;
  const formulaRows = formulas ? formulas.slice(dataStartRow) : null;

  const columnCount = values.reduce((max, row) => Math.max(max, row.length), 0);
  const headerLabels = headerRowIndex === -1 ? [] : values[headerRowIndex];

  const columns = [];
  for (let c = 0; c < columnCount; c++) {
    const header = headerLabels[c];
    const signals = extractColumnSignals(c, header, dataRows, numberFormatRows, formulaRows);
    columns.push(signals);
  }

  return {
    sheetName: sheetName === undefined ? null : sheetName,
    headerRowIndex,
    headerLabels,
    dataRowCount: dataRows.length,
    columnCount,
    columns,
  };
}

function extractWorkbookSignals(sheets) {
  // sheets: [{ name, values, numberFormats? }, ...]
  return sheets.map((sheet) => extractSheetSignals(sheet.name, sheet.values, { numberFormats: sheet.numberFormats }));
}

// ---------------------------------------------------------------
// 5. THIN OFFICE.JS BRIDGE — for when this gets wired into the live add-in.
//    Not used yet; kept here so Step 1's output shape is provable against
//    a real worksheet, not just arrays constructed by hand.
// ---------------------------------------------------------------
async function extractSheetSignalsFromWorksheet(context, sheet) {
  const range = sheet.getUsedRange();
  range.load("values, numberFormat");
  await context.sync();
  sheet.load("name");
  await context.sync();
  return extractSheetSignals(sheet.name, range.values, { numberFormats: range.numberFormat });
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    findHeaderRowIndex,
    isHeaderShapedRow,
    isBlankCell,
    classifyCell,
    extractSheetSignals,
    extractWorkbookSignals,
    extractSheetSignalsFromWorksheet,
  };
}
