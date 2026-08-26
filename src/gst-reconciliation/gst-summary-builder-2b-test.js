/*
 * gst-summary-builder-2b-test.js
 * ----------------------------------
 * Unit tests for gst-summary-builder-2b.js, using only fictional synthetic
 * GSTINs and made-up figures. No real vendor or invoice data.
 *
 * Run with: node src/gst-reconciliation/gst-summary-builder-2b-test.js
 */

const { buildGstSummaryGstr2b, emptyStepTwoTotals, emptyInvoiceLevelExtras } = require("./gst-summary-builder-2b.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function vendor(gstin, status, gstr2b, books) {
  return {
    gstin,
    status,
    gstr2b: { taxableValue: 0, igst: 0, cgst: 0, sgst: 0, combinedTax: 0, rowCount: 1, ...gstr2b },
    books: { taxableValue: 0, igst: 0, cgst: 0, sgst: 0, combinedTax: 0, rowCount: 1, ...books },
  };
}

function extraRow(gstin, identifier, combinedTax) {
  return { rowIndex: 0, gstin, identifier, taxableValue: 0, igst: 0, cgst: 0, sgst: 0, combinedTax };
}

function runSplitModeTests() {
  console.log("-- SPLIT-TAX mode: uniform .combinedTax usage, no branching needed --\n");

  const matchedOnly = {
    tolerance: 1,
    taxComparisonMode: "split",
    totalGstins: 1,
    counts: { matched: 1, discrepancy: 0, missing_in_books: 0, missing_in_gstr2b: 0 },
    vendors: [vendor("A", "matched", { igst: 1000, combinedTax: 1000 }, { igst: 1000, combinedTax: 1000 })],
  };
  const s1 = buildGstSummaryGstr2b(matchedOnly, emptyStepTwoTotals(), emptyInvoiceLevelExtras());
  assert(s1.totalTaxPer2B === 1000 && s1.totalTaxPerBooks === 1000, "totals reflect the single matched vendor's combinedTax on both sides");
  assert(s1.provisionallySupportable === 1000, "fully matched vendor -> the whole amount is supportable");
  assert(s1.netProvisionallyEligible === 1000, "no Step 2 findings -> net equals the supportable base");
  assert(s1.taxComparisonMode === "split", "taxComparisonMode is carried through from the reconciler's summary");

  console.log("\n-- Extra in 2B / Extra in Books use .combinedTax directly --\n");

  const someVendorSummary = {
    tolerance: 1,
    taxComparisonMode: "split",
    totalGstins: 1,
    counts: { matched: 0, discrepancy: 0, missing_in_books: 1, missing_in_gstr2b: 0 },
    vendors: [vendor("B", "missing_in_books", { igst: 500, combinedTax: 500 }, {})],
  };
  const invoiceExtras = { applicable: true, extraIn2B: [extraRow("B", "INV-1", 500)], extraInBooks: [], possibleMatches: [] };
  const s2 = buildGstSummaryGstr2b(someVendorSummary, emptyStepTwoTotals(), invoiceExtras);
  assert(s2.provisionallySupportable === 0, "vendor present only in 2B -> min(500, 0) = 0, correctly excluded from the supportable base");
  assert(s2.extraIn2B.count === 1 && s2.extraIn2B.amount === 500, "Extra in 2B count/amount come from the supplied invoice-level rows");

  console.log("");
}

function runCombinedModeTests() {
  console.log("-- COMBINED-TAX mode: identical arithmetic, since .combinedTax is always real regardless of mode --\n");

  const combinedSummary = {
    tolerance: 1,
    taxComparisonMode: "combined",
    totalGstins: 1,
    counts: { matched: 0, discrepancy: 1, missing_in_books: 0, missing_in_gstr2b: 0 },
    vendors: [vendor("C", "discrepancy", { combinedTax: 1800 }, { igst: 0, cgst: 900, sgst: 900, combinedTax: 1800 - 600 })], // Books total 1200, 2B combined 1800
  };
  const s = buildGstSummaryGstr2b(combinedSummary, emptyStepTwoTotals(), emptyInvoiceLevelExtras());
  assert(s.totalTaxPer2B === 1800 && s.totalTaxPerBooks === 1200, "totals correctly read combinedTax even though 2B has no real per-head split");
  assert(s.provisionallySupportable === 1200, "supportable base is min(1800, 1200) = 1200, using the combined figures");
  assert(s.mismatch.count === 1 && s.mismatch.unsupportedAmount === 600, "mismatch gap computed from combinedTax difference, not fabricated per-head diffs");
  assert(s.taxComparisonMode === "combined", "taxComparisonMode correctly reports combined");

  console.log("");
}

function run() {
  runSplitModeTests();
  runCombinedModeTests();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-summary-builder-2b checks passed.");
  }
}

run();
