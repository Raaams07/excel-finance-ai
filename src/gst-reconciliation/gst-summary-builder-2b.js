/*
 * gst-summary-builder-2b.js
 * ----------------------------
 * Nets Step 1's vendor-level GSTR-2B vs Books comparison together with
 * Step 2's line-item categorization into one proposed "how much ITC does
 * this actually support" figure — the gstr2b_vs_books sibling of gst-
 * summary-builder.js, following the same per-workflow-file convention as
 * every other *-2b.js file in this build.
 *
 * Unlike most of those siblings, this one does NOT need to branch on
 * split-vs-combined tax mode at all: gstr2b-vs-books-reconciler.js's
 * compareAggregates() already guarantees every vendor result carries a
 * real `.combinedTax` field on BOTH the gstr2b and books sides, in EITHER
 * mode (split: igst+cgst+sgst summed; combined: the raw Tax Amount column
 * — see that file's own docstring). So this file works uniformly off
 * `.combinedTax` throughout, the same way extra-invoice-detector-2b.js's
 * extraIn2B/extraInBooks/possibleMatches rows already do. The one thing
 * that's DIFFERENT here, and material enough to warrant a sibling rather
 * than a parameterized reuse of the 2A version: GSTR-2B is the statement
 * that actually GATES current ITC eligibility (CGST Act Section
 * 16(2)(aa) / Rule 36(4)) — unlike 2A, which is only a live tracking
 * view — so an "Extra in Books" (not yet in 2B) line here is a direct,
 * currently-blocked-credit statement, not the softer "go check 2B before
 * relying on this" caveat the 2A version's equivalent line carries. That
 * framing lives in gst-report-writer-2b.js's explanation text, not here —
 * this file only computes the numbers.
 */

function roundTo2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

function emptyStepTwoTotals() {
  return {
    wrongHead: { rowCount: 0, crossSheetRowCount: 0 },
    rcm: { rowCount: 0, amount: 0 },
    ineligibleItc: { rowCount: 0, amount: 0 },
    duplicates: { clusterCount: 0, overclaimAmount: 0 },
    rateMismatch: { rowCount: 0, amount: 0 },
  };
}

function emptyInvoiceLevelExtras() {
  return { applicable: false, extraIn2B: [], extraInBooks: [], possibleMatches: [] };
}

// comparisonSummary: gstr2b-vs-books-reconciler.js's buildReconciliationSummary()
// return value, unmodified.
// stepTwoTotals: same pre-summed Step 2 bundle shape gst-report-writer.js's
// buildStepTwoTotals() already produces — reused as-is, since none of those
// four rules (Wrong Head/RCM/Ineligible ITC/Duplicate) needed 2B-specific
// summing logic (see their own Phase 4/5 docstrings).
// invoiceLevelExtras: extra-invoice-detector-2b.js's detectInvoiceLevelExtrasGstr2b()
// return value.
function buildGstSummaryGstr2b(comparisonSummary, stepTwoTotals, invoiceLevelExtras) {
  const totals = stepTwoTotals || emptyStepTwoTotals();
  const vendors = comparisonSummary.vendors || [];
  const extras = invoiceLevelExtras || emptyInvoiceLevelExtras();

  let totalTaxPer2B = 0;
  let totalTaxPerBooks = 0;
  let provisionallySupportable = 0;
  let mismatchCount = 0;
  let mismatchUnsupportedAmount = 0;

  for (const v of vendors) {
    const gTotal = v.gstr2b.combinedTax;
    const bTotal = v.books.combinedTax;
    totalTaxPer2B += gTotal;
    totalTaxPerBooks += bTotal;

    provisionallySupportable += Math.min(gTotal, bTotal);

    if (v.status === "discrepancy") {
      mismatchCount++;
      mismatchUnsupportedAmount += Math.abs(gTotal - bTotal);
    }
  }

  const extraIn2BCount = extras.extraIn2B.length;
  const extraIn2BAmount = extras.extraIn2B.reduce((sum, r) => sum + r.combinedTax, 0);
  const extraInBooksCount = extras.extraInBooks.length;
  const extraInBooksAmount = extras.extraInBooks.reduce((sum, r) => sum + r.combinedTax, 0);
  const possibleMatchesCount = (extras.possibleMatches || []).length;
  const possibleMatchesAmount = (extras.possibleMatches || []).reduce((sum, m) => sum + m.gstr2b.combinedTax, 0);

  const lessIneligibleItc = totals.ineligibleItc.amount;
  const lessDuplicateOverclaim = totals.duplicates.overclaimAmount;
  const netProvisionallyEligible = provisionallySupportable - lessIneligibleItc - lessDuplicateOverclaim;

  return {
    tolerance: comparisonSummary.tolerance,
    taxComparisonMode: comparisonSummary.taxComparisonMode,
    totalGstins: comparisonSummary.totalGstins,
    vendorCounts: comparisonSummary.counts,

    totalTaxPer2B: roundTo2(totalTaxPer2B),
    totalTaxPerBooks: roundTo2(totalTaxPerBooks),
    provisionallySupportable: roundTo2(provisionallySupportable),

    lessIneligibleItc: { rowCount: totals.ineligibleItc.rowCount, amount: roundTo2(lessIneligibleItc) },
    lessDuplicateOverclaim: { clusterCount: totals.duplicates.clusterCount, amount: roundTo2(lessDuplicateOverclaim) },
    netProvisionallyEligible: roundTo2(netProvisionallyEligible),

    extraIn2B: { count: extraIn2BCount, amount: roundTo2(extraIn2BAmount) },
    extraInBooks: { count: extraInBooksCount, amount: roundTo2(extraInBooksAmount) },
    mismatch: { count: mismatchCount, unsupportedAmount: roundTo2(mismatchUnsupportedAmount) },

    informational: {
      wrongHeadRowCount: totals.wrongHead.rowCount,
      wrongHeadCrossSheetRowCount: totals.wrongHead.crossSheetRowCount,
      rcmRowCount: totals.rcm.rowCount,
      rcmAmount: roundTo2(totals.rcm.amount),
      possibleMatchCount: possibleMatchesCount,
      possibleMatchAmount: roundTo2(possibleMatchesAmount),
      rateMismatchRowCount: (totals.rateMismatch || { rowCount: 0 }).rowCount,
      rateMismatchAmount: roundTo2((totals.rateMismatch || { amount: 0 }).amount),
    },
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { buildGstSummaryGstr2b, emptyStepTwoTotals, emptyInvoiceLevelExtras };
}
