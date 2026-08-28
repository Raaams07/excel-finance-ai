/*
 * gst-load-bearing-column-check.js
 * ------------------------------------
 * Third mid-process checkpoint, sibling to gst-mid-process-plausibility-
 * check.js but deliberately kept separate: that file asks "do the
 * RECONCILIATION RESULTS look plausible for the assumed role" (vendor
 * match rate, aggregate tax gap) — this one asks a narrower, earlier
 * question: "does MENTOR actually have real Taxable Value data to work
 * with for this sheet at all." That's a column-identification problem,
 * not a role problem — a missing/empty Taxable Value column makes every
 * number downstream meaningless regardless of which role is assumed, so
 * it's checked FIRST, before the plausibility signals even run (see
 * mentor-gst-reconciliation-ui.js / mentor-gst2b-reconciliation-ui.js).
 *
 * Confirmed on a real client workbook: a manual reconciliation working
 * paper ('2B vs Books') got matched as if it were raw GSTR-2A source data.
 * Its Taxable Value column had ZERO candidates at all — not "ambiguous,"
 * not "resolved but wrong" — genuinely nothing on the sheet looked like a
 * Taxable Value column. Reconciliation still proceeded (every other
 * required field WAS present), produced a superficially plausible vendor
 * match rate (67.8% — the working paper lists the same real vendors as
 * the real Books sheet, so GSTIN-level identity lined up even though the
 * amounts being compared were structurally meaningless), and only failed
 * downstream when the write step choked on the resulting bad numbers.
 * Neither of the other two signals would have caught this — this one does.
 */

function isBlankCell(value) {
  return value === "" || value === null || value === undefined;
}

// Below this ratio, a resolved-but-mostly-blank column is treated as
// genuinely unusable, not just "a lot of blank rows" (real data legitimately
// has some blank cells — a rare zero-rated line, a header note row that
// slipped into the data range, etc.).
const EMPTY_COLUMN_BLANK_RATIO_THRESHOLD = 0.95;

// columns: identifyGstColumns() result (post-resolution — whatever
// index MENTOR ended up using, however it got there: auto-match, memory,
// or a user pick). values/headerRowIndex: the sheet's own raw data.
//
// Checks Taxable Value specifically — the one field every role's scoring
// rules require (gst-role-recognizer.js: `cols.taxableValue !== null` is a
// shared positive rule for gstr2a/gstr2b/purchase_register alike) — so
// this check is role-agnostic by construction, not a 2A- or 2B-specific
// rule.
function checkLoadBearingColumnSignal(columns, values, headerRowIndex) {
  if (columns.taxableValue === null || columns.taxableValue === undefined) {
    return { signal: "missing_taxable_value_column", detail: "no column could be identified as Taxable Value" };
  }

  const dataRows = values.slice(headerRowIndex + 1);
  if (dataRows.length === 0) return null; // nothing to check yet, not this signal's concern

  const blankCount = dataRows.filter((row) => isBlankCell(row[columns.taxableValue])).length;
  const blankRatio = blankCount / dataRows.length;
  if (blankRatio < EMPTY_COLUMN_BLANK_RATIO_THRESHOLD) return null;

  return {
    signal: "empty_taxable_value_column",
    detail: `Taxable Value column is ${Math.round(blankRatio * 1000) / 10}% blank across ${dataRows.length} data row(s)`,
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { checkLoadBearingColumnSignal, EMPTY_COLUMN_BLANK_RATIO_THRESHOLD };
}
