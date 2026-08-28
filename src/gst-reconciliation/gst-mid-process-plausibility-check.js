/*
 * gst-mid-process-plausibility-check.js
 * ----------------------------------------
 * The ambiguous-role prompt (mentor-gst-role-interpretation-ui.js) catches
 * a bad role guess UPFRONT, before any reconciliation runs — but a sheet
 * can score confidently for a role and still be wrong; the only place that
 * shows up is in how implausible the actual reconciliation RESULTS look.
 * This module is that second checkpoint: pure signal checks over data
 * MENTOR already computes in the normal course of Step 1/Step 2, run once
 * the numbers exist, before they're shown to the user as a proposal.
 *
 * Two signals here route back to the SAME ambiguous-role prompt (a role
 * assumption looking wrong is a role question). A third, deliberately
 * NOT included here — a load-bearing column reading as empty — routes to
 * the existing column-disambiguation flow instead (mentor-column-memory-
 * ui.js's mentorResolveGstColumns): that's a column-identification
 * problem, not a role problem, and asking "is this 2A or 2B" wouldn't fix
 * a column pointed at the wrong index within the CORRECT role. See
 * mentor-gst-reconciliation-ui.js for where that third check is wired in
 * directly against the already-computed column signals.
 */

// Vendor match rate below zero threshold is meaningless noise on a small
// sample (1 mismatch out of 3 vendors is 67%) — this floor keeps the
// signal from firing on legitimately tiny workbooks.
const MIN_VENDORS_FOR_MATCH_RATE_SIGNAL = 10;

// Real reconciliations — even messy ones — normally have a real base of
// vendors that tie out cleanly, since a purchase register and its own
// 2A/2B for the same period describe the same underlying purchases. A
// match rate this low isn't "messy," it's "these two sheets probably
// aren't describing the same thing."
const IMPLAUSIBLE_MATCH_RATE_THRESHOLD = 0.1;

// Deliberately far above MATERIALITY_PERCENT (1%, gst-report-writer.js) —
// that constant gates individual FINDINGS; at the aggregate level a large
// gap is the normal, expected output of a real reconciliation (unfiled
// invoices, unbooked credit, timing), not a red flag. Only treated as
// corroborating evidence, never decisive alone — a genuinely troubled real
// reconciliation and a wrong-role comparison can both produce a huge gap.
const IMPLAUSIBLE_TAX_GAP_RATIO = 0.9;

function checkVendorMatchRateSignal(comparisonSummary) {
  if (!comparisonSummary || comparisonSummary.totalGstins < MIN_VENDORS_FOR_MATCH_RATE_SIGNAL) return null;
  const matchRate = comparisonSummary.counts.matched / comparisonSummary.totalGstins;
  if (matchRate >= IMPLAUSIBLE_MATCH_RATE_THRESHOLD) return null;
  return {
    signal: "low_vendor_match_rate",
    detail: `only ${Math.round(matchRate * 1000) / 10}% of ${comparisonSummary.totalGstins} vendors matched`,
  };
}

function checkAggregateTaxGapSignal(assumedRoleTotal, booksTotal) {
  const larger = Math.max(assumedRoleTotal, booksTotal);
  if (larger === 0) return null; // nothing to compare against
  const gapRatio = Math.abs(assumedRoleTotal - booksTotal) / larger;
  if (gapRatio <= IMPLAUSIBLE_TAX_GAP_RATIO) return null;
  return {
    signal: "large_aggregate_tax_gap",
    detail: `total tax figures differ by ${Math.round(gapRatio * 1000) / 10}%`,
  };
}

// comparisonSummary: Step 1 output ({counts:{matched,...}, totalGstins}).
// assumedRoleTotal/booksTotal: the two aggregate tax figures already built
// by gst-summary-builder.js / gst-summary-builder-2b.js (totalTaxPer2A or
// totalTaxPer2B, and totalTaxPerBooks) — generic parameter names here so
// the same function serves both workflows without a 2A/2B-specific copy.
function checkMidProcessRolePlausibility(comparisonSummary, assumedRoleTotal, booksTotal) {
  const signals = [checkVendorMatchRateSignal(comparisonSummary), checkAggregateTaxGapSignal(assumedRoleTotal, booksTotal)].filter(Boolean);
  return { implausible: signals.length > 0, signals };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    checkMidProcessRolePlausibility,
    checkVendorMatchRateSignal,
    checkAggregateTaxGapSignal,
    MIN_VENDORS_FOR_MATCH_RATE_SIGNAL,
    IMPLAUSIBLE_MATCH_RATE_THRESHOLD,
    IMPLAUSIBLE_TAX_GAP_RATIO,
  };
}
