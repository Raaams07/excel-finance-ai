/*
 * wrong-head-detector-2b.js
 * ----------------------------
 * Row-level Wrong Head for GSTR-2B — a thin guard around wrong-head-
 * detector.js's detectWrongHead(), not a reimplementation: that function
 * is already fully generic (a pure function of a sheet's own values/
 * columns, no 2A-specific behavior anywhere in it) and works unchanged
 * against a GSTR-2B sheet with split IGST/CGST/SGST.
 *
 * The one thing it CANNOT do safely on its own: a combined-tax GSTR-2B
 * sheet (the raw government export shape — see gstr2b-vs-books-
 * reconciler.js's own docstring) has columns.igst/cgst/sgst all null, so
 * detectWrongHead()'s actualTaxHead(0, 0, 0) would silently read as "none"
 * for EVERY row — returning applicable: true, flagged: [] as if every row
 * had been checked and found correct, when in truth nothing was actually
 * checked at all (there's no real per-head figure to look at). That's the
 * exact "silently degraded" outcome the phase plan requires NOT happen —
 * this file's only job is to catch that case up front and report it
 * honestly as not applicable, with a real reason, before ever calling
 * detectWrongHead() on a sheet it can't meaningfully judge.
 */

const { detectWrongHead } = require("./wrong-head-detector.js");
const { hasSplitTaxColumns } = require("./gstr2b-vs-books-reconciler.js");

// gstr2bInput: { values, headerRowIndex, columns } — same identifyGstColumns()
// shape used throughout the GST pipeline.
function detectWrongHeadGstr2b(gstr2bInput) {
  if (!hasSplitTaxColumns(gstr2bInput.columns)) {
    return {
      applicable: false,
      reason: "GSTR-2B sheet has only a combined Tax Amount column, not split IGST/CGST/SGST — Wrong Head cannot be determined without knowing which head was actually charged",
      flagged: [],
    };
  }
  return detectWrongHead(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns);
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { detectWrongHeadGstr2b };
}
