/*
 * gst-period-column-extractor.js
 * -----------------------------------
 * Given a block already recognized by gst-period-block-recognizer.js,
 * extracts the actual month-by-month periods arrays (ready for
 * gst-period-rules.js's buildPeriodFindings()) — one per tax head both
 * sides actually report. Content-based column identification within each
 * side's own column range, reusing gst-column-identifier.js's HEADER_RULES
 * (the same real GST-vocabulary header matching the GSTR-2A-vs-Books
 * workflow already trusts) rather than re-deriving it, plus two small
 * local matchers (Month, Invoice Value) that module has no rule for since
 * they're specific to this month-aggregate comparison grain, not an
 * invoice-level sheet.
 *
 * A tax head only gets a periods array when BOTH sides have a column for
 * it — one side reporting Cess and the other not, say, means there's
 * nothing to compare for Cess on this block, not an error.
 *
 * CANONICAL_SIDE_ORDER fixes which recognized segment is "side A" vs
 * "side B" for each pairType, independent of which physical column order
 * the sheet actually uses — gst-period-rules.js's Rule 88C check
 * specifically assumes sideA is GSTR-1's own value when pairType is
 * gstr1_vs_gstr3b (Rule 88C is directional: only GSTR-1 exceeding
 * GSTR-3B matters), so getting this assignment right, not just "whichever
 * column happens to come first," is load-bearing.
 *
 * A totals row (most real files have one, immediately after the last real
 * month) is never explicitly detected here — it doesn't need to be. Its
 * own Month/tax-head cells are blank in each SIDE's own columns (the
 * real totals figures, where present, sit only in the sheet's own Diff
 * columns, which this module never reads), so it's naturally excluded by
 * the same "must have a real month and two real numbers" filter that
 * skips any other genuinely blank or malformed row.
 */

const { HEADER_RULES } = require("./gst-column-identifier.js");
const { normalizeHeaderText } = require("../sheet-classifier/structural-signature.js");
const { isBlankCell } = require("../sheet-classifier/signal-extractor.js");

const CANONICAL_SIDE_ORDER = {
  gstr1_vs_gstr3b: ["gstr1", "gstr3b"],
  gstr1_vs_books: ["gstr1", "books"],
  gstr3b_vs_books: ["gstr3b", "books"],
};

// key -> { rule: (normalizedHeader) => bool, label: "human-readable name for buildPeriodFindings()'s taxHead argument" }
const TAX_HEAD_RULES = {
  taxableValue: { rule: HEADER_RULES.taxableValue, label: "Taxable Value" },
  igst: { rule: HEADER_RULES.igst, label: "IGST" },
  cgst: { rule: HEADER_RULES.cgst, label: "CGST" },
  sgst: { rule: HEADER_RULES.sgst, label: "SGST" },
  invoiceValue: { rule: (h) => h.includes("invoice") && h.includes("value"), label: "Invoice Value" },
};

function isMonthHeader(normalizedHeader) {
  return normalizedHeader === "month" || normalizedHeader.includes("month") || normalizedHeader.includes("period");
}

function findColumnInRange(values, headerRowIndex, startCol, endCol, matcher) {
  const headerRow = values[headerRowIndex];
  for (let c = startCol; c <= endCol; c++) {
    if (matcher(normalizeHeaderText(headerRow[c]))) return c;
  }
  return null;
}

// recognized: recognizePeriodBlock()'s output for this block. Must be
// role === "comparison" -- RCM has no periods-array shape to extract (see
// gst-period-reconciliation.js's own rankRcmPeriodsByMateriality() for
// that block's own, different extraction — see
// extractRcmPeriodsFromBlock() below).
//
// -> { "Taxable Value": [{month, sideAValue, sideBValue}, ...], "IGST": [...], ... }
// -- only keys for tax heads BOTH sides actually report.
function extractPeriodsFromBlock(values, block, recognized) {
  if (recognized.role !== "comparison") return {};

  const canonicalOrder = CANONICAL_SIDE_ORDER[recognized.pairType];
  if (!canonicalOrder) return {};
  const segmentA = recognized.segments.find((s) => s.side === canonicalOrder[0]);
  const segmentB = recognized.segments.find((s) => s.side === canonicalOrder[1]);
  if (!segmentA || !segmentB) return {};

  const headerRowIndex = recognized.columnLabelRowIndex;
  const monthColA = findColumnInRange(values, headerRowIndex, segmentA.startCol, segmentA.endCol, isMonthHeader);
  const monthColB = findColumnInRange(values, headerRowIndex, segmentB.startCol, segmentB.endCol, isMonthHeader);
  // Real files vary: some repeat a Month column per side (INWARDS-style),
  // others share a single Month column that only lives within one side's
  // own column range (OUTWARDS-style, where it happens to sit at the
  // start of side A's columns). Fall back to whichever side actually has
  // one.
  const monthCol = monthColA !== null ? monthColA : monthColB;
  if (monthCol === null) return {}; // no usable month column anywhere in this block -- can't build periods at all

  const dataStartRow = headerRowIndex + 1;
  const result = {};

  for (const key of Object.keys(TAX_HEAD_RULES)) {
    const { rule, label } = TAX_HEAD_RULES[key];
    const colA = findColumnInRange(values, headerRowIndex, segmentA.startCol, segmentA.endCol, rule);
    const colB = findColumnInRange(values, headerRowIndex, segmentB.startCol, segmentB.endCol, rule);
    if (colA === null || colB === null) continue; // this tax head isn't present on both sides -- nothing to compare

    const periods = [];
    for (let r = dataStartRow; r <= block.endRow; r++) {
      const row = values[r];
      const month = row[monthCol];
      const sideAValue = row[colA];
      const sideBValue = row[colB];
      if (isBlankCell(month) || typeof sideAValue !== "number" || typeof sideBValue !== "number") continue; // a totals row, or any other non-data row -- skip, don't guess
      periods.push({ month, sideAValue, sideBValue });
    }
    if (periods.length > 0) result[label] = periods;
  }

  return result;
}

// recognized: recognizePeriodBlock()'s output, must be role === "rcm".
// RCM has no comparison pair, so this looks for exactly ONE tax-head
// column per type (not a per-side pair) -- CGST/SGST are the real file's
// own shape (IGST present but frequently blank; genuinely optional).
// -> [{ month, amount }, ...] using whichever of CGST/SGST/IGST is found
// first in that priority order (CGST/SGST are the dominant real-world
// case for domestic RCM; IGST only when neither of those is present).
function extractRcmPeriodsFromBlock(values, block, recognized) {
  if (recognized.role !== "rcm") return [];

  const headerRowIndex = recognized.columnLabelRowIndex;
  const monthCol = findColumnInRange(values, headerRowIndex, 0, values[headerRowIndex].length - 1, isMonthHeader);
  if (monthCol === null) return [];

  const fullRowRange = [0, values[headerRowIndex].length - 1];
  const cgstCol = findColumnInRange(values, headerRowIndex, fullRowRange[0], fullRowRange[1], HEADER_RULES.cgst);
  const sgstCol = findColumnInRange(values, headerRowIndex, fullRowRange[0], fullRowRange[1], HEADER_RULES.sgst);
  const igstCol = findColumnInRange(values, headerRowIndex, fullRowRange[0], fullRowRange[1], HEADER_RULES.igst);
  const amountCol = cgstCol !== null ? cgstCol : sgstCol !== null ? sgstCol : igstCol;
  if (amountCol === null) return [];

  const periods = [];
  for (let r = headerRowIndex + 1; r <= block.endRow; r++) {
    const row = values[r];
    const month = row[monthCol];
    const amount = row[amountCol];
    if (isBlankCell(month) || typeof amount !== "number") continue;
    periods.push({ month, amount });
  }
  return periods;
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { extractPeriodsFromBlock, extractRcmPeriodsFromBlock, CANONICAL_SIDE_ORDER, TAX_HEAD_RULES };
}
