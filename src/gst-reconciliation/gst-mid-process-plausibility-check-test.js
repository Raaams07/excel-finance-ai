/*
 * gst-mid-process-plausibility-check-test.js
 * ----------------------------------------------
 * Run with: node src/gst-reconciliation/gst-mid-process-plausibility-check-test.js
 */

const {
  checkMidProcessRolePlausibility,
  checkVendorMatchRateSignal,
  checkAggregateTaxGapSignal,
  MIN_VENDORS_FOR_MATCH_RATE_SIGNAL,
} = require("./gst-mid-process-plausibility-check.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function comparisonSummary(matched, discrepancy, missing, totalGstins) {
  return { counts: { matched, discrepancy, missing_in_books: missing, missing_in_gstr2a: 0 }, totalGstins };
}

function runVendorMatchRateSignal() {
  console.log("-- checkVendorMatchRateSignal --\n");

  assert(
    checkVendorMatchRateSignal(comparisonSummary(1, 9, 10, 20)) !== null,
    "5% match rate on 20 vendors fires (well below the 10% threshold, well above the 10-vendor floor)"
  );
  assert(
    checkVendorMatchRateSignal(comparisonSummary(12, 4, 4, 20)) === null,
    "60% match rate on 20 vendors does not fire — a genuinely messy but real reconciliation"
  );
  assert(
    checkVendorMatchRateSignal(comparisonSummary(0, 1, 2, 3)) === null,
    `below the ${MIN_VENDORS_FOR_MATCH_RATE_SIGNAL}-vendor floor (3 vendors, 0% match) — sample too small to be a reliable signal, doesn't fire`
  );
  assert(
    checkVendorMatchRateSignal(comparisonSummary(1, 0, 0, MIN_VENDORS_FOR_MATCH_RATE_SIGNAL - 1)) === null,
    "exactly one vendor short of the floor does not fire even with a 100% mismatch rate"
  );

  console.log("");
}

function runAggregateTaxGapSignal() {
  console.log("-- checkAggregateTaxGapSignal --\n");

  assert(checkAggregateTaxGapSignal(100000, 5000) !== null, "totals differing by 95% fires — barely related at all");
  assert(checkAggregateTaxGapSignal(100000, 60000) === null, "totals differing by 40% does not fire — a real, if troubled, reconciliation gap");
  assert(checkAggregateTaxGapSignal(0, 0) === null, "both totals zero does not fire (nothing to compare, not a divide-by-zero crash)");

  console.log("");
}

function runCombinedCheck() {
  console.log("-- checkMidProcessRolePlausibility: combines both signals --\n");

  const clean = checkMidProcessRolePlausibility(comparisonSummary(12, 4, 4, 20), 100000, 90000);
  assert(clean.implausible === false && clean.signals.length === 0, "a normal messy-but-real reconciliation is never flagged implausible");

  const badMatch = checkMidProcessRolePlausibility(comparisonSummary(1, 9, 10, 20), 100000, 90000);
  assert(badMatch.implausible === true && badMatch.signals.length === 1 && badMatch.signals[0].signal === "low_vendor_match_rate", "a bad match rate alone is enough to flag implausible");

  const badGap = checkMidProcessRolePlausibility(comparisonSummary(12, 4, 4, 20), 100000, 2000);
  assert(badGap.implausible === true && badGap.signals.length === 1 && badGap.signals[0].signal === "large_aggregate_tax_gap", "a bad aggregate gap alone is enough to flag implausible");

  const both = checkMidProcessRolePlausibility(comparisonSummary(1, 9, 10, 20), 100000, 2000);
  assert(both.implausible === true && both.signals.length === 2, "both signals firing together are both reported, not just the first one found");

  console.log("");
}

function run() {
  runVendorMatchRateSignal();
  runAggregateTaxGapSignal();
  runCombinedCheck();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-mid-process-plausibility-check checks passed.");
  }
}

run();
