/*
 * gstr2b-vs-books-reconciler.js
 * -------------------------------
 * Workflow-specific reconciliation logic for GSTR-2B vs Books — Step 1,
 * the same per-GSTIN aggregate first pass gstr2a-vs-books-reconciler.js
 * does for 2A. Deliberately a SIBLING file, not a generalization of that
 * one: see this codebase's existing convention (that file's own docstring)
 * for why each workflow gets its own reconciler rather than one shared
 * "compare any two GST sheets" function.
 *
 * TWO comparison modes, chosen per input based on which tax columns the
 * recognized GSTR-2B sheet actually has (see gst-column-identifier.js):
 *
 *   SPLIT-TAX mode — the 2B sheet has at least one of IGST/CGST/SGST
 *   identified (the reconciliation-tool export shape, and any 2B source
 *   shaped like one). Compares per-head, byte-identical methodology to
 *   gstr2a-vs-books-reconciler.js: match criterion is IGST/CGST/SGST only,
 *   never Taxable Value, for the same CGST Act Section 16 reason that
 *   file's docstring documents.
 *
 *   COMBINED-TAX mode — the 2B sheet has NO split tax columns at all, only
 *   a single combined Tax Amount (the raw government portal detail-sheet
 *   shape — B2B, B2B-CDNR, etc. — confirmed against a real export: one
 *   "Tax Amount" column, never split by head). There is no per-head figure
 *   to compare, so this mode compares a SINGLE combined total instead:
 *   2B's Tax Amount against Books' own IGST+CGST+SGST summed. Coarser by
 *   necessity — it can tell you the total disagrees, never which head.
 *   Books is always assumed split (purchase-register role recognition
 *   already requires at least one of IGST/CGST/SGST), so Books' own total
 *   is always derivable regardless of which mode the 2B side is in.
 *
 * Wrong Head detection (a SEPARATE detector, not this file) needs an
 * ACTUAL per-head figure on the 2B side to compare against an EXPECTED
 * head — COMBINED-TAX mode sheets have no such figure, so Wrong Head is
 * not applicable to them at all. That's a property of Wrong Head, not
 * something this Step 1 reconciler tries to route around.
 */

const DEFAULT_TOLERANCE = 1; // ₹1 — rounding/paise-level noise, not a real discrepancy

function toNumber(value) {
  if (typeof value === "number") return value;
  if (value === "" || value === null || value === undefined) return 0;
  const parsed = parseFloat(String(value).replace(/[,$£€¥%()]/g, ""));
  return isNaN(parsed) ? 0 : parsed;
}

function roundTo2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

// true if ANY of IGST/CGST/SGST was identified on this sheet -- the bar
// for "use split-tax mode" is deliberately lower than gst-role-
// recognizer.js's own "at least two of three" (that threshold exists to
// confidently tell gstr2a apart from other roles; role recognition has
// already happened by the time this file runs, so even a single
// identified tax-head column — e.g. an interstate-only vendor list with
// only IGST populated — is real, usable split data, not a role-scoring
// decision).
function hasSplitTaxColumns(columns) {
  return columns.igst !== null || columns.cgst !== null || columns.sgst !== null;
}

// values: raw 2D sheet array. headerRowIndex: from signal-extractor.
// columns: the identifyGstColumns() result for this sheet. splitTax:
// whether to aggregate igst/cgst/sgst (true) or the combined taxAmount
// column (false) for this particular input.
function aggregateByGstin(values, headerRowIndex, columns, splitTax) {
  const dataRows = headerRowIndex === -1 ? values : values.slice(headerRowIndex + 1);
  const totals = new Map(); // normalized GSTIN -> { taxableValue, igst, cgst, sgst, combinedTax, rowCount }

  for (const row of dataRows) {
    const gstinRaw = columns.gstin !== null ? row[columns.gstin] : null;
    if (gstinRaw === null || gstinRaw === undefined || String(gstinRaw).trim() === "") continue;
    const gstin = String(gstinRaw).trim().toUpperCase();

    if (!totals.has(gstin)) {
      totals.set(gstin, { taxableValue: 0, igst: 0, cgst: 0, sgst: 0, combinedTax: 0, rowCount: 0 });
    }
    const bucket = totals.get(gstin);
    bucket.taxableValue += columns.taxableValue !== null ? toNumber(row[columns.taxableValue]) : 0;

    if (splitTax) {
      const igst = columns.igst !== null ? toNumber(row[columns.igst]) : 0;
      const cgst = columns.cgst !== null ? toNumber(row[columns.cgst]) : 0;
      const sgst = columns.sgst !== null ? toNumber(row[columns.sgst]) : 0;
      bucket.igst += igst;
      bucket.cgst += cgst;
      bucket.sgst += sgst;
      bucket.combinedTax += igst + cgst + sgst;
    } else {
      bucket.combinedTax += columns.taxAmount !== null ? toNumber(row[columns.taxAmount]) : 0;
    }
    bucket.rowCount += 1;
  }

  return totals;
}

function emptyTotal() {
  return { taxableValue: 0, igst: 0, cgst: 0, sgst: 0, combinedTax: 0, rowCount: 0 };
}

function compareSplitTax(gstr2bTotal, booksTotal, tolerance) {
  const differences = {
    taxableValue: roundTo2(gstr2bTotal.taxableValue - booksTotal.taxableValue),
    igst: roundTo2(gstr2bTotal.igst - booksTotal.igst),
    cgst: roundTo2(gstr2bTotal.cgst - booksTotal.cgst),
    sgst: roundTo2(gstr2bTotal.sgst - booksTotal.sgst),
  };
  const withinTolerance = Math.abs(differences.igst) <= tolerance && Math.abs(differences.cgst) <= tolerance && Math.abs(differences.sgst) <= tolerance;
  return { differences, withinTolerance };
}

function compareCombinedTax(gstr2bTotal, booksTotal, tolerance) {
  const differences = {
    taxableValue: roundTo2(gstr2bTotal.taxableValue - booksTotal.taxableValue),
    combinedTax: roundTo2(gstr2bTotal.combinedTax - booksTotal.combinedTax),
  };
  const withinTolerance = Math.abs(differences.combinedTax) <= tolerance;
  return { differences, withinTolerance };
}

function compareAggregates(gstr2bTotals, booksTotals, splitTax, options) {
  const tolerance = (options && options.tolerance) !== undefined ? options.tolerance : DEFAULT_TOLERANCE;
  const allGstins = new Set([...gstr2bTotals.keys(), ...booksTotals.keys()]);
  const results = [];

  for (const gstin of allGstins) {
    const inGstr2b = gstr2bTotals.has(gstin);
    const inBooks = booksTotals.has(gstin);
    const gstr2bTotal = inGstr2b ? gstr2bTotals.get(gstin) : emptyTotal();
    const booksTotal = inBooks ? booksTotals.get(gstin) : emptyTotal();

    const { differences, withinTolerance } = splitTax ? compareSplitTax(gstr2bTotal, booksTotal, tolerance) : compareCombinedTax(gstr2bTotal, booksTotal, tolerance);

    let status;
    if (!inGstr2b) status = "missing_in_gstr2b";
    else if (!inBooks) status = "missing_in_books";
    else status = withinTolerance ? "matched" : "discrepancy";

    results.push({
      gstin,
      status,
      gstr2b: { taxableValue: roundTo2(gstr2bTotal.taxableValue), igst: roundTo2(gstr2bTotal.igst), cgst: roundTo2(gstr2bTotal.cgst), sgst: roundTo2(gstr2bTotal.sgst), combinedTax: roundTo2(gstr2bTotal.combinedTax), rowCount: gstr2bTotal.rowCount },
      books: { taxableValue: roundTo2(booksTotal.taxableValue), igst: roundTo2(booksTotal.igst), cgst: roundTo2(booksTotal.cgst), sgst: roundTo2(booksTotal.sgst), combinedTax: roundTo2(booksTotal.combinedTax), rowCount: booksTotal.rowCount },
      differences,
    });
  }

  // Discrepancies first (most actionable), then missing-in-*, matched last
  // -- same ordering convention as gstr2a-vs-books-reconciler.js.
  const order = { discrepancy: 0, missing_in_books: 1, missing_in_gstr2b: 2, matched: 3 };
  results.sort((a, b) => order[a.status] - order[b.status] || a.gstin.localeCompare(b.gstin));

  return results;
}

function buildReconciliationSummary(comparisonResults, splitTax, options) {
  const tolerance = (options && options.tolerance) !== undefined ? options.tolerance : DEFAULT_TOLERANCE;
  const counts = { matched: 0, discrepancy: 0, missing_in_books: 0, missing_in_gstr2b: 0 };
  for (const r of comparisonResults) counts[r.status]++;

  return {
    workflow: "gstr2b_vs_books",
    proposedAction: "review", // MENTOR proposes this for review; nothing here writes to the workbook or is auto-applied
    taxComparisonMode: splitTax ? "split" : "combined", // which of the two modes this run used -- surfaced so callers/report-writer can explain a coarser combined-mode result rather than presenting it as if it were per-head
    tolerance,
    totalGstins: comparisonResults.length,
    counts,
    vendors: comparisonResults,
  };
}

function reconcileGstr2bVsBooks(gstr2bInput, booksInput, options) {
  const splitTax = hasSplitTaxColumns(gstr2bInput.columns);
  const gstr2bTotals = aggregateByGstin(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns, splitTax);
  // Books is always split-tax capable (purchase-register role recognition
  // already requires at least one of IGST/CGST/SGST) -- aggregate it in
  // split mode regardless, so its own igst/cgst/sgst breakdown is always
  // available even when the 2B side forces combined-mode comparison.
  const booksTotals = aggregateByGstin(booksInput.values, booksInput.headerRowIndex, booksInput.columns, true);
  const comparisonResults = compareAggregates(gstr2bTotals, booksTotals, splitTax, options);
  return buildReconciliationSummary(comparisonResults, splitTax, options);
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { hasSplitTaxColumns, aggregateByGstin, compareAggregates, buildReconciliationSummary, reconcileGstr2bVsBooks, DEFAULT_TOLERANCE };
}
