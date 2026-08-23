/*
 * finding-verifier-test.js
 * ---------------------------
 * Proves finding-verifier.js's independent vendor-reconciliation check:
 *   1. Against the REAL reconciler's own genuine output, the verifier
 *      agrees on every vendor — zero false positives. This is the
 *      important negative case: a verifier that disagrees with correct
 *      output isn't independent, it's just noisy.
 *   2. Deliberately corrupting one field of a "proposed" finding (as if
 *      a bug had produced a wrong number) is caught — the verifier
 *      recomputes from raw rows, not from the proposed value itself, so
 *      it has no way to "agree" with a planted error.
 *   3. A corrupted status (e.g. claiming "matched" when the real totals
 *      differ beyond tolerance) is caught too.
 *   4. A GSTIN that exists in the raw sheets but was dropped entirely
 *      from the proposed comparison output is caught as
 *      "missing_from_summary" — not silently skipped.
 *
 * Also proves the Phase 2 duplicate-cluster check:
 *   5. Against the REAL detector's own genuine clusters, the verifier
 *      agrees -- zero false positives, same principle as (1).
 *   6. A cluster whose member list points at the WRONG rowIndex (a stale/
 *      mismatched row reference) is caught.
 *   7. A cluster whose claimed matchReason ("same_invoice_number") isn't
 *      actually supported by the raw data (members' real identifiers
 *      differ) is caught.
 *   8. A cluster's claimed dateSpreadDays disagreeing with the members'
 *      own independently-parsed dates is caught.
 *
 * Also proves the Phase 3 rate-mismatch check:
 *   9. Against the REAL detector's own genuine flagged rows, the verifier
 *      agrees -- zero false positives, same principle as (1) and (5).
 *   10. A corrupted proposed field (e.g. a wrong expectedTotalTax) on an
 *       already-flagged row is caught.
 *   11. A row that genuinely exceeds tolerance but was never flagged at
 *       all (a false negative -- the detector silently missed it) is
 *       caught as "missing_from_flagged".
 *
 * Also proves the Phase 4 Wrong Head checks (single-sheet + cross-sheet):
 *   12. Against the REAL single-sheet detector's own genuine flagged
 *       rows, the verifier agrees -- zero false positives.
 *   13. A single-sheet row that genuinely warrants a flag but was never
 *       flagged at all is caught as "missing_from_flagged".
 *   14. Against the REAL cross-sheet detector's own genuine paired
 *       finding, the verifier agrees -- zero false positives.
 *   15. A cross-sheet finding whose claimed rowIndex on one side points
 *       at the WRONG row (a different GSTIN entirely) is caught via the
 *       row-identity check.
 *   16. A corrupted claimed incorrectSide is caught.
 *
 * Also proves the Phase 5 RCM check:
 *   17. Against the REAL detector's own genuine flag-based finding, the
 *       verifier agrees -- zero false positives.
 *   18. A flag-based row that genuinely says "Y" but was never flagged
 *       at all is caught as "missing_from_flagged".
 *   19. Against the REAL detector's own genuine keyword-based finding
 *       (with keywordFallbackAvailable true), the verifier agrees --
 *       zero false positives.
 *   20. A corrupted claimed matchedCategory.id is caught.
 *   21. A genuine keyword match is correctly NOT flagged as a false
 *       negative when keywordFallbackAvailable is false for that sheet
 *       (the verifier respects the detector's own description-field
 *       genuineness precondition rather than re-deciding it).
 *
 * Also proves the Phase 6 period-reconciliation check:
 *   22. Against the REAL rules' own genuine period_difference finding,
 *       the verifier agrees -- zero false positives.
 *   23. A genuinely material month silently dropped from the claimed
 *       findings is caught as "missing_from_findings" (false negative).
 *   24. A claimed finding for a month that's actually within tolerance
 *       is caught as "should_not_be_flagged" (false positive).
 *   25. A corrupted field (diff) on an otherwise-real finding is caught.
 *   26. Rule 88C: agrees on a genuine trigger, and catches a corrupted
 *       rule88c.triggered claim.
 *   27. Timing spillover: agrees on a genuine pair, and catches a
 *       corrupted net.
 *   28. RCM tiering: agrees on genuine tiers, catches a corrupted tier,
 *       and catches months silently dropped entirely.
 *   29. Two DIFFERENT blocks sharing the same pairType/taxHead/month
 *       (the real motivating file's own INWARDS pattern) are verified
 *       independently -- one block's genuine finding and the other
 *       block's reconciled month for the SAME month label never cross-
 *       contaminate each other.
 *   30. Against the REAL client file's full pipeline output
 *       (computeGstPeriodReconciliation), the verifier agrees on every
 *       real finding across every block -- zero false positives at full
 *       workbook scale.
 *
 * All data is synthetic/fictional — made-up vendor names and GSTINs
 * constructed purely to satisfy the legal GSTIN format (see gstin.js),
 * not sourced from any real company or real file, EXCEPT test 30 above,
 * which runs against the real gitignored client file already used by
 * gst-period-workflow-test.js (skipped if not present).
 *
 * Run with: node src/gst-reconciliation/finding-verifier-test.js
 */

const fs = require("fs");
const path = require("path");
const { extractSheetSignals } = require("../sheet-classifier/signal-extractor.js");
const { recognizeGstRole } = require("./gst-role-recognizer.js");
const { reconcileGstr2aVsBooks } = require("./gstr2a-vs-books-reconciler.js");
const { findDuplicateInvoices } = require("./duplicate-invoice-detector.js");
const { detectRateMismatch } = require("./rate-mismatch-detector.js");
const { detectWrongHead } = require("./wrong-head-detector.js");
const { detectCrossSheetWrongHead } = require("./cross-sheet-wrong-head-detector.js");
const { detectRcmForSheet } = require("./rcm-detector.js");
const { buildPeriodFindings, buildRcmFindings } = require("./gst-period-rules.js");
const { computeGstPeriodReconciliation } = require("./gst-period-workflow.js");
const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");
const {
  verifyVendorReconciliation,
  independentlyAggregateByGstin,
  toNumberIndependent,
  normalizeGstinIndependent,
  verifyDuplicateClusters,
  verifyDuplicateClustersBySource,
  normalizeIdentifierIndependent,
  parseDateIndependent,
  verifyRateMismatchFindings,
  verifyRateMismatchBySource,
  normalizeRatePercentIndependent,
  verifyWrongHeadFindings,
  verifyCrossSheetWrongHeadFindings,
  actualTaxHeadIndependent,
  expectedTaxHeadIndependent,
  verifyRcmFindings,
  verifyRcmBySource,
  readReverseChargeFlagIndependent,
  matchRcmKeywordIndependent,
  verifyGstPeriodReconciliation,
  verifyPeriodFindings,
  verifyRcmPeriodFindings,
  comparePeriodIndependent,
  checkRule88CThresholdIndependent,
  rankRcmPeriodsByMaterialityIndependent,
} = require("./finding-verifier.js");

const REAL_PERIOD_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

const GSTIN_ALPHA = "29AAAPL2356Q1Z8"; // matches exactly
const GSTIN_BETA = "27AAACT2727Q1ZW"; // real discrepancy
const GSTIN_GAMMA = "07AABCU9603R1ZP"; // 2A only (missing in Books)
const GSTIN_DELTA = "33AAAAA0000A1Z9"; // deliberately dropped from the proposed summary in test 4

function buildGstr2aValues() {
  return [
    ["GSTIN of Supplier", "Trade/Legal Name", "Invoice Number", "Invoice Date", "Invoice Value", "Taxable Value", "Rate", "Integrated Tax", "Central Tax", "State/UT Tax", "Place of Supply"],
    [GSTIN_ALPHA, "Vendor Alpha Pvt Ltd", "INV-001", "2026-05-01", 11800, 10000, 18, 0, 900, 900, "Karnataka"],
    [GSTIN_BETA, "Vendor Beta Enterprises", "INV-002", "2026-05-03", 23600, 20000, 18, 3600, 0, 0, "Maharashtra"],
    [GSTIN_BETA, "Vendor Beta Enterprises", "INV-003", "2026-05-10", 5900, 5000, 18, 900, 0, 0, "Maharashtra"],
    [GSTIN_GAMMA, "Vendor Gamma Traders", "INV-004", "2026-05-15", 17700, 15000, 18, 2700, 0, 0, "Delhi"],
    [GSTIN_DELTA, "Vendor Delta Co", "INV-005", "2026-05-18", 9440, 8000, 18, 0, 720, 720, "Karnataka"],
  ];
}

function buildBooksValues() {
  return [
    ["Date", "Particulars", "Voucher Number", "GSTIN", "Taxable Value", "IGST", "CGST", "SGST"],
    ["2026-05-01", "Vendor Alpha Pvt Ltd", "PV-101", GSTIN_ALPHA, 10000, 0, 900, 900],
    ["2026-05-03", "Vendor Beta Enterprises", "PV-102", GSTIN_BETA, 20000, 3600, 0, 0],
    ["2026-05-10", "Vendor Beta Enterprises", "PV-103", GSTIN_BETA, 4500, 810, 0, 0], // deliberately understated vs 2A -- a REAL discrepancy
    ["2026-05-18", "Vendor Delta Co", "PV-104", GSTIN_DELTA, 8000, 0, 720, 720],
  ];
}

function buildInputs() {
  const gstr2aValues = buildGstr2aValues();
  const booksValues = buildBooksValues();
  const gstr2aSignals = extractSheetSignals("2A", gstr2aValues);
  const booksSignals = extractSheetSignals("Books", booksValues);
  const gstr2aRole = recognizeGstRole(gstr2aSignals, gstr2aValues, gstr2aSignals.headerRowIndex);
  const booksRole = recognizeGstRole(booksSignals, booksValues, booksSignals.headerRowIndex);

  return {
    gstr2aInput: { values: gstr2aValues, headerRowIndex: gstr2aSignals.headerRowIndex, columns: gstr2aRole.columns },
    booksInput: { values: booksValues, headerRowIndex: booksSignals.headerRowIndex, columns: booksRole.columns },
  };
}

function runNoFalsePositives() {
  console.log("-- No false positives: verifier agrees with the REAL reconciler's own genuine output --\n");

  const { gstr2aInput, booksInput } = buildInputs();
  const summary = reconcileGstr2aVsBooks(gstr2aInput, booksInput);
  const verification = verifyVendorReconciliation(gstr2aInput, booksInput, summary.vendors);

  assert(verification.totalChecked === summary.vendors.length, "every proposed vendor was checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the reconciler's own correct output");
  assert(verification.results.every((r) => r.status === "verified"), "every individual result reports 'verified'");

  console.log("");
}

function runCatchesCorruptedAmount() {
  console.log("-- Catches a planted amount bug: proposed value doesn't match what raw rows actually sum to --\n");

  const { gstr2aInput, booksInput } = buildInputs();
  const summary = reconcileGstr2aVsBooks(gstr2aInput, booksInput);

  // Simulate a bug in the ORIGINAL detector: Beta's proposed 2A IGST is
  // reported as 4600 instead of the real 4500 (3600 + 900 from the two
  // 2A rows above). The verifier must catch this from raw rows alone --
  // it is never told what the "real" answer should be.
  const corrupted = summary.vendors.map((v) => (v.gstin === GSTIN_BETA ? { ...v, gstr2a: { ...v.gstr2a, igst: 4600 } } : v));

  const verification = verifyVendorReconciliation(gstr2aInput, booksInput, corrupted);
  const betaResult = verification.results.find((r) => r.gstin === GSTIN_BETA);

  assert(betaResult.status === "disagreement", "Beta's corrupted entry is flagged as a disagreement");
  const igstDisagreement = betaResult.disagreements.find((d) => d.field === "gstr2a.igst");
  assert(!!igstDisagreement, "the specific field (gstr2a.igst) is identified");
  assert(igstDisagreement.proposed === 4600 && igstDisagreement.recomputed === 4500, "reports both the wrong proposed value and the correct independently recomputed value");

  const alphaResult = verification.results.find((r) => r.gstin === GSTIN_ALPHA);
  assert(alphaResult.status === "verified", "an untouched vendor (Alpha) is unaffected by Beta's corruption");

  console.log("");
}

function runCatchesCorruptedStatus() {
  console.log("-- Catches a planted status bug: claiming 'matched' when real totals differ beyond tolerance --\n");

  const { gstr2aInput, booksInput } = buildInputs();
  const summary = reconcileGstr2aVsBooks(gstr2aInput, booksInput);

  const corrupted = summary.vendors.map((v) => (v.gstin === GSTIN_BETA ? { ...v, status: "matched" } : v));
  const verification = verifyVendorReconciliation(gstr2aInput, booksInput, corrupted);
  const betaResult = verification.results.find((r) => r.gstin === GSTIN_BETA);

  assert(betaResult.status === "disagreement", "the mislabeled vendor is flagged");
  const statusDisagreement = betaResult.disagreements.find((d) => d.field === "status");
  assert(statusDisagreement.proposed === "matched" && statusDisagreement.recomputed === "discrepancy", "reports the wrong proposed status against the correctly recomputed status");

  console.log("");
}

function runCatchesMissingFromSummary() {
  console.log("-- Catches a vendor dropped entirely from the proposed summary --\n");

  const { gstr2aInput, booksInput } = buildInputs();
  const summary = reconcileGstr2aVsBooks(gstr2aInput, booksInput);

  // Simulate a bug that silently dropped Delta from the comparison
  // output entirely (e.g. an off-by-one in the GSTIN loop) -- Delta is
  // still genuinely present in both raw sheets.
  const withDeltaDropped = summary.vendors.filter((v) => v.gstin !== GSTIN_DELTA);
  const verification = verifyVendorReconciliation(gstr2aInput, booksInput, withDeltaDropped);

  assert(verification.totalChecked === withDeltaDropped.length + 1, "the dropped GSTIN is still checked -- verifier scans raw data independently of what the proposal remembered to include");
  const deltaResult = verification.results.find((r) => r.gstin === GSTIN_DELTA);
  assert(!!deltaResult, "Delta appears in the verification results even though it was absent from the proposed summary");
  assert(deltaResult.status === "disagreement", "a vendor missing from the summary is a disagreement, not silently skipped");
  assert(deltaResult.disagreements[0].field === "missing_from_summary", "flagged specifically as missing_from_summary, distinct from an amount/status mismatch");

  console.log("");
}

function runIndependentHelpers() {
  console.log("-- Independent helpers: own arithmetic, not shared with gstr2a-vs-books-reconciler.js --\n");

  assert(toNumberIndependent("1,000.50") === 1000.5, "toNumberIndependent parses comma-formatted numbers");
  assert(toNumberIndependent("") === 0, "toNumberIndependent treats blank as zero");
  assert(normalizeGstinIndependent("  29aaapl2356q1z8 ") === "29AAAPL2356Q1Z8", "normalizeGstinIndependent trims and uppercases");

  const { gstr2aInput } = buildInputs();
  const totals = independentlyAggregateByGstin(gstr2aInput.values, gstr2aInput.headerRowIndex, gstr2aInput.columns);
  assert(totals.get(GSTIN_BETA).igst === 4500, "independent aggregation sums Beta's two 2A rows correctly (3600 + 900)");
  assert(totals.get(GSTIN_BETA).rowCount === 2, "row count reflects the two 2A rows for Beta");

  console.log("");
}

const GSTIN_DUP = "27ZZAPL5432Q1Z9";
const DUP_COLUMNS = { gstin: 0, invoiceNumber: 2, voucherNumber: null, taxableValue: 3, igst: null, cgst: null, sgst: null, dateColumns: [1] };
const DUP_HEADER_ROW = ["GSTIN", "Date", "Invoice No", "Taxable Value"];

function buildDupSourceInput(rows) {
  return { values: [DUP_HEADER_ROW, ...rows], headerRowIndex: 0, columns: DUP_COLUMNS };
}

function runDuplicateNoFalsePositives() {
  console.log("-- Duplicate clusters: no false positives against the REAL detector's own genuine clusters --\n");

  const sourceInput = buildDupSourceInput([
    [GSTIN_DUP, "2026-05-01", "INV-100", 10000],
    [GSTIN_DUP, "2026-05-03", "INV-100", 10000],
    [GSTIN_DUP, "2026-06-10", "INV-200", 5000],
  ]);
  const detected = findDuplicateInvoices(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  assert(detected.clusters.length === 1, "sanity check: the real detector finds exactly one genuine cluster (INV-100 twice)");

  const verification = verifyDuplicateClusters(sourceInput, detected.clusters);
  assert(verification.totalChecked === 1, "one cluster checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the detector's own correct cluster");
  assert(verification.results[0].status === "verified", "the individual result reports 'verified'");

  console.log("");
}

function runDuplicateCatchesWrongRowIndex() {
  console.log("-- Duplicate clusters: catches a member pointing at the WRONG row --\n");

  const sourceInput = buildDupSourceInput([
    [GSTIN_DUP, "2026-05-01", "INV-100", 10000], // rowIndex 0
    [GSTIN_DUP, "2026-05-03", "INV-100", 10000], // rowIndex 1
    [GSTIN_DUP, "2026-06-10", "INV-200", 5000], // rowIndex 2 -- NOT part of the cluster
  ]);
  const detected = findDuplicateInvoices(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  const realCluster = detected.clusters[0];

  // Simulate a bug: the second member's rowIndex is corrupted to point at
  // row 2 (INV-200, a completely different invoice) instead of the real
  // row 1.
  const corrupted = { ...realCluster, members: [realCluster.members[0], { ...realCluster.members[1], rowIndex: 2 }] };

  const verification = verifyDuplicateClusters(sourceInput, [corrupted]);
  assert(verification.disagreementCount === 1, "the corrupted cluster is flagged");
  const identifierDisagreement = verification.results[0].disagreements.find((d) => d.field === "member[1].identifier");
  assert(!!identifierDisagreement, "flags that member[1]'s claimed identifier doesn't match what row 2 actually holds");
  assert(identifierDisagreement.proposed === "INV-100" && identifierDisagreement.recomputed === "INV-200", "reports both the wrongly-claimed identifier and what the row actually holds");

  console.log("");
}

function runDuplicateCatchesUnsupportedMatchReason() {
  console.log("-- Duplicate clusters: catches a matchReason claim the raw data doesn't actually support --\n");

  const sourceInput = buildDupSourceInput([
    [GSTIN_DUP, "2026-05-01", "INV-100", 10000], // rowIndex 0
    [GSTIN_DUP, "2026-05-03", "INV-999", 10000], // rowIndex 1 -- a DIFFERENT invoice number
  ]);

  // Simulate a bug: a cluster claims "same_invoice_number" for two rows
  // that don't actually share one -- INV-100 vs INV-999.
  const corrupted = {
    gstin: GSTIN_DUP,
    matchReason: "same_invoice_number",
    dateSpreadDays: 2,
    members: [
      { rowIndex: 0, identifier: "INV-100", amount: 10000, date: new Date(Date.UTC(2026, 4, 1)) },
      { rowIndex: 1, identifier: "INV-999", amount: 10000, date: new Date(Date.UTC(2026, 4, 3)) },
    ],
  };

  const verification = verifyDuplicateClusters(sourceInput, [corrupted]);
  assert(verification.disagreementCount === 1, "the cluster is flagged");
  const sharedIdentifierDisagreement = verification.results[0].disagreements.find((d) => d.field.startsWith("cluster.sharedIdentifier"));
  assert(!!sharedIdentifierDisagreement, "flags that the members don't actually share one identifier, contradicting the claimed matchReason");

  console.log("");
}

function runDuplicateCatchesWrongDateSpread() {
  console.log("-- Duplicate clusters: catches a claimed dateSpreadDays that doesn't match the members' real dates --\n");

  const sourceInput = buildDupSourceInput([
    [GSTIN_DUP, "2026-05-01", "INV-100", 10000],
    [GSTIN_DUP, "2026-05-03", "INV-100", 10000],
  ]);
  const detected = findDuplicateInvoices(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  const realCluster = detected.clusters[0];

  const corrupted = { ...realCluster, dateSpreadDays: 99 }; // real spread is 2 days

  const verification = verifyDuplicateClusters(sourceInput, [corrupted]);
  assert(verification.disagreementCount === 1, "the corrupted date spread is flagged");
  const spreadDisagreement = verification.results[0].disagreements.find((d) => d.field === "dateSpreadDays");
  assert(spreadDisagreement.proposed === 99 && spreadDisagreement.recomputed === 2, "reports both the wrongly-claimed spread and the real independently-recomputed spread");

  console.log("");
}

function runDuplicateClustersBySource() {
  console.log("-- Duplicate clusters: verifyDuplicateClustersBySource combines both sheets, tagging each result's source --\n");

  const gstr2aSource = buildDupSourceInput([
    [GSTIN_DUP, "2026-05-01", "INV-100", 10000],
    [GSTIN_DUP, "2026-05-03", "INV-100", 10000],
  ]);
  const booksSource = buildDupSourceInput([
    [GSTIN_DUP, "2026-07-01", "INV-500", 8000],
    [GSTIN_DUP, "2026-07-02", "INV-500", 8000],
  ]);

  const dupBySource = [
    { sheetName: "2A", role: "gstr2a", ...gstr2aSource, result: findDuplicateInvoices(gstr2aSource.values, gstr2aSource.headerRowIndex, gstr2aSource.columns) },
    { sheetName: "Books", role: "purchase_register", ...booksSource, result: findDuplicateInvoices(booksSource.values, booksSource.headerRowIndex, booksSource.columns) },
  ];

  const verification = verifyDuplicateClustersBySource(dupBySource);
  assert(verification.totalChecked === 2, "one genuine cluster from each of the two sheets, both checked");
  assert(verification.disagreementCount === 0, "both are correct, zero disagreements");
  assert(verification.results.every((r) => r.sheetName === "2A" || r.sheetName === "Books"), "every result is tagged with which sheet it came from");

  console.log("");
}

function runDuplicateHelpers() {
  console.log("-- Duplicate-cluster independent helpers --\n");

  assert(normalizeIdentifierIndependent("  006 ") === "6", "normalizeIdentifierIndependent strips leading zeros on a purely-numeric identifier, matching duplicate-invoice-detector.js's own rule");
  assert(normalizeIdentifierIndependent("OS0015AB") === "OS0015AB", "an alphanumeric identifier's leading zeros are left alone -- they're structural, not padding");
  assert(parseDateIndependent("2026-05-01").getUTCFullYear() === 2026, "parseDateIndependent parses an ISO date");
  assert(parseDateIndependent("01-05-2026").getUTCMonth() === 4, "parseDateIndependent parses DD-MM-YYYY (May is month index 4)");

  console.log("");
}

// columns object shape matches identifyGstColumns()'s post-resolution
// output — mirrors rate-mismatch-detector-test.js's own fixture exactly.
const RATE_COLUMNS = { gstin: 0, invoiceNumber: 1, taxableValue: 2, rate: 3, igst: null, cgst: 4, sgst: 5 };
const RATE_HEADER_ROW = ["GSTIN", "Inv No", "Taxable Value", "Rate", "CGST", "SGST"];

function buildRateSourceInput(rows) {
  return { values: [RATE_HEADER_ROW, ...rows], headerRowIndex: 0, columns: RATE_COLUMNS };
}

function runRateMismatchNoFalsePositives() {
  console.log("-- Rate mismatch: no false positives against the REAL detector's own genuine flagged rows --\n");

  const sourceInput = buildRateSourceInput([
    [GSTIN_DUP, "INV-1", 10000, 18, 900, 900], // correct: 10000*18%=1800, CGST+SGST=1800
    [GSTIN_DUP, "INV-2", 10000, 18, 400, 400], // wrong: CGST+SGST=800, expected 1800 -- a genuine mismatch
  ]);
  const detected = detectRateMismatch(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  assert(detected.flagged.length === 1, "sanity check: the real detector flags exactly the genuinely wrong row");

  const verification = verifyRateMismatchFindings(sourceInput, detected.flagged);
  assert(verification.totalChecked === 1, "one flagged row checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the detector's own correct flag");
  assert(verification.results[0].status === "verified", "the individual result reports 'verified'");

  console.log("");
}

function runRateMismatchCatchesCorruptedField() {
  console.log("-- Rate mismatch: catches a corrupted proposed field on an already-flagged row --\n");

  const sourceInput = buildRateSourceInput([[GSTIN_DUP, "INV-2", 10000, 18, 400, 400]]);
  const detected = detectRateMismatch(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  const realFlag = detected.flagged[0];

  // Simulate a bug: the proposed expectedTotalTax is reported as 1500
  // instead of the real 1800 (10000 x 18%).
  const corrupted = { ...realFlag, expectedTotalTax: 1500 };

  const verification = verifyRateMismatchFindings(sourceInput, [corrupted]);
  assert(verification.disagreementCount === 1, "the corrupted row is flagged");
  const disagreement = verification.results[0].disagreements.find((d) => d.field === "expectedTotalTax");
  assert(!!disagreement && disagreement.proposed === 1500 && disagreement.recomputed === 1800, "reports both the wrong proposed value and the correctly recomputed expected tax");

  console.log("");
}

function runRateMismatchCatchesFalseNegative() {
  console.log("-- Rate mismatch: catches a genuinely-wrong row that was never flagged at all --\n");

  const sourceInput = buildRateSourceInput([
    [GSTIN_DUP, "INV-1", 10000, 18, 900, 900], // correct
    [GSTIN_DUP, "INV-2", 10000, 18, 400, 400], // genuinely wrong, but simulate a bug that dropped it from `flagged`
  ]);

  // Simulate the detector silently missing row 1 (as if a bug in its own
  // loop skipped it) -- pass an EMPTY flagged list even though row 1 is
  // a real mismatch.
  const verification = verifyRateMismatchFindings(sourceInput, []);
  assert(verification.disagreementCount === 1, "the silently-missed row is caught");
  const missed = verification.results.find((r) => r.rowIndex === 1);
  assert(!!missed, "the missed row's rowIndex (1) is identified");
  assert(missed.disagreements[0].field === "missing_from_flagged", "flagged specifically as missing_from_flagged, distinct from a corrupted-value disagreement");
  assert(missed.gstin === GSTIN_DUP, "the missed row's GSTIN is carried through for the report layer");

  console.log("");
}

function runRateMismatchBySourceCombinesSheets() {
  console.log("-- Rate mismatch: verifyRateMismatchBySource combines both sheets, tagging each result's source --\n");

  const gstr2aSource = buildRateSourceInput([[GSTIN_DUP, "INV-1", 10000, 18, 400, 400]]);
  const booksSource = buildRateSourceInput([[GSTIN_DUP, "INV-9", 5000, 12, 100, 100]]);

  const rateMismatchBySource = [
    { sheetName: "2A", role: "gstr2a", ...gstr2aSource, result: detectRateMismatch(gstr2aSource.values, gstr2aSource.headerRowIndex, gstr2aSource.columns) },
    { sheetName: "Books", role: "purchase_register", ...booksSource, result: detectRateMismatch(booksSource.values, booksSource.headerRowIndex, booksSource.columns) },
  ];

  const verification = verifyRateMismatchBySource(rateMismatchBySource);
  assert(verification.totalChecked === 2, "one genuine flagged row from each of the two sheets, both checked");
  assert(verification.disagreementCount === 0, "both are correct, zero disagreements");
  assert(verification.results.every((r) => r.sheetName === "2A" || r.sheetName === "Books"), "every result is tagged with which sheet it came from");

  console.log("");
}

function runRateMismatchHelpers() {
  console.log("-- Rate-mismatch independent helpers --\n");

  assert(normalizeRatePercentIndependent(18) === 18, "a plain percent figure passes through unchanged");
  assert(normalizeRatePercentIndependent(0.18) === 18, "a value in (0,1) is treated as Excel's underlying fraction for a %-formatted cell, matching rate-mismatch-detector.js's own documented rule");
  assert(normalizeRatePercentIndependent(0) === 0, "zero stays zero (nil-rated), not misread as a fraction");

  console.log("");
}

// Fictional GSTINs for Wrong Head fixtures, mirroring wrong-head-
// detector-test.js's/cross-sheet-wrong-head-detector-test.js's own.
const GSTIN_WH_INTERSTATE = "37ZZAPL5432Q1Z9"; // Andhra Pradesh (37)
const GSTIN_WH_INTRASTATE = "36ZZAPL7788Q1ZO"; // Telangana (36)

const WRONG_HEAD_COLUMNS = { gstin: 0, invoiceNumber: 1, placeOfSupply: 2, igst: 3, cgst: 4, sgst: 5, taxableValue: null };
const WRONG_HEAD_HEADER_ROW = ["GSTIN", "Invoice No", "Place of Supply", "IGST", "CGST", "SGST"];

function buildWrongHeadSourceInput(rows) {
  return { values: [WRONG_HEAD_HEADER_ROW, ...rows], headerRowIndex: 0, columns: WRONG_HEAD_COLUMNS };
}

function runWrongHeadNoFalsePositives() {
  console.log("-- Wrong Head (single-sheet): no false positives against the REAL detector's own genuine flagged rows --\n");

  const sourceInput = buildWrongHeadSourceInput([
    [GSTIN_WH_INTRASTATE, "INV-1", "Telangana", 0, 900, 900], // correct: same state -> CGST+SGST
    [GSTIN_WH_INTRASTATE, "INV-2", "Telangana", 1800, 0, 0], // WRONG: same state but charged IGST
  ]);
  const detected = detectWrongHead(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  assert(detected.flagged.length === 1, "sanity check: the real detector flags exactly the genuinely wrong row");

  const verification = verifyWrongHeadFindings(sourceInput, detected.flagged);
  assert(verification.totalChecked === 1, "one flagged row checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the detector's own correct flag");
  assert(verification.results[0].status === "verified", "the individual result reports 'verified'");

  console.log("");
}

function runWrongHeadCatchesFalseNegative() {
  console.log("-- Wrong Head (single-sheet): catches a genuinely-wrong row that was never flagged at all --\n");

  const sourceInput = buildWrongHeadSourceInput([
    [GSTIN_WH_INTRASTATE, "INV-1", "Telangana", 0, 900, 900], // correct
    [GSTIN_WH_INTRASTATE, "INV-2", "Telangana", 1800, 0, 0], // genuinely wrong
  ]);

  // Simulate the detector silently missing row 1 -- pass an empty
  // flagged list even though row 1 is a real wrong-head case.
  const verification = verifyWrongHeadFindings(sourceInput, []);
  assert(verification.disagreementCount === 1, "the silently-missed row is caught");
  const missed = verification.results.find((r) => r.rowIndex === 1);
  assert(!!missed, "the missed row's rowIndex (1) is identified");
  assert(missed.disagreements[0].field === "missing_from_flagged", "flagged specifically as missing_from_flagged");
  assert(missed.disagreements[0].recomputed.issue === "wrong_head", "the recomputed issue type (wrong_head, not mixed_tax_heads) is reported");

  console.log("");
}

function runWrongHeadCatchesCorruptedField() {
  console.log("-- Wrong Head (single-sheet): catches a corrupted proposed field on an already-flagged row --\n");

  const sourceInput = buildWrongHeadSourceInput([[GSTIN_WH_INTRASTATE, "INV-2", "Telangana", 1800, 0, 0]]);
  const detected = detectWrongHead(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  const realFlag = detected.flagged[0];

  // Simulate a bug: the proposed expected head is reported as "igst"
  // instead of the real "cgst_sgst" (same-state supplier/POS).
  const corrupted = { ...realFlag, expected: "igst" };

  const verification = verifyWrongHeadFindings(sourceInput, [corrupted]);
  assert(verification.disagreementCount === 1, "the corrupted row is flagged");
  const disagreement = verification.results[0].disagreements.find((d) => d.field === "expected");
  assert(!!disagreement && disagreement.proposed === "igst" && disagreement.recomputed === "cgst_sgst", "reports both the wrong proposed expected head and the correctly recomputed one");

  console.log("");
}

const CROSS_WH_GSTR2A_HEADER = ["GSTIN", "Invoice Number", "IGST", "CGST", "SGST", "Taxable Value", "Place of Supply"];
const CROSS_WH_GSTR2A_COLUMNS = { gstin: 0, invoiceNumber: 1, voucherNumber: null, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, placeOfSupply: 6 };
const CROSS_WH_BOOKS_HEADER = ["GSTIN", "Voucher No.", "IGST", "CGST", "SGST", "Taxable Value"];
const CROSS_WH_BOOKS_COLUMNS = { gstin: 0, invoiceNumber: null, voucherNumber: 1, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, placeOfSupply: null };

function buildCrossWhGstr2aInput(rows) {
  return { values: [CROSS_WH_GSTR2A_HEADER, ...rows], headerRowIndex: 0, columns: CROSS_WH_GSTR2A_COLUMNS };
}
function buildCrossWhBooksInput(rows) {
  return { values: [CROSS_WH_BOOKS_HEADER, ...rows], headerRowIndex: 0, columns: CROSS_WH_BOOKS_COLUMNS };
}

function runCrossSheetWrongHeadNoFalsePositives() {
  console.log("-- Wrong Head (cross-sheet): no false positives against the REAL detector's own genuine finding --\n");

  // Interstate supplier, POS Telangana -> different states -> IGST
  // expected; 2A correctly charges IGST, Books WRONGLY charges CGST+SGST
  // for the same invoice.
  const gstr2aSourceInput = buildCrossWhGstr2aInput([[GSTIN_WH_INTERSTATE, "INV-001", 1000, 0, 0, 10000, "Telangana"]]);
  const booksSourceInput = buildCrossWhBooksInput([[GSTIN_WH_INTERSTATE, "INV-001", 0, 500, 500, 10000]]);

  const detected = detectCrossSheetWrongHead(gstr2aSourceInput, booksSourceInput);
  assert(detected.flagged.length === 1, "sanity check: the real detector flags exactly the genuine cross-sheet mismatch");

  const verification = verifyCrossSheetWrongHeadFindings(gstr2aSourceInput, booksSourceInput, detected.flagged);
  assert(verification.totalChecked === 1, "one finding checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the detector's own correct finding");
  assert(verification.results[0].status === "verified", "the individual result reports 'verified'");

  console.log("");
}

function runCrossSheetWrongHeadCatchesWrongRowIndex() {
  console.log("-- Wrong Head (cross-sheet): catches a claimed rowIndex pointing at the WRONG row --\n");

  const gstr2aSourceInput = buildCrossWhGstr2aInput([[GSTIN_WH_INTERSTATE, "INV-001", 1000, 0, 0, 10000, "Telangana"]]);
  const booksSourceInput = buildCrossWhBooksInput([
    [GSTIN_WH_INTERSTATE, "INV-001", 0, 500, 500, 10000], // rowIndex 0 -- the real match
    [GSTIN_WH_INTRASTATE, "INV-999", 0, 100, 100, 5000], // rowIndex 1 -- a completely different invoice/GSTIN
  ]);

  const detected = detectCrossSheetWrongHead(gstr2aSourceInput, booksSourceInput);
  const realFlag = detected.flagged[0];

  // Simulate a bug: booksRowIndex corrupted to point at row 1 (a
  // different GSTIN entirely) instead of the real row 0.
  const corrupted = { ...realFlag, booksRowIndex: 1 };

  const verification = verifyCrossSheetWrongHeadFindings(gstr2aSourceInput, booksSourceInput, [corrupted]);
  assert(verification.disagreementCount === 1, "the corrupted pairing is flagged");
  const gstinDisagreement = verification.results[0].disagreements.find((d) => d.field === "books.gstin");
  assert(!!gstinDisagreement && gstinDisagreement.proposed === GSTIN_WH_INTERSTATE && gstinDisagreement.recomputed === GSTIN_WH_INTRASTATE, "flags that the claimed Books row doesn't actually carry the claimed GSTIN");

  console.log("");
}

function runCrossSheetWrongHeadCatchesCorruptedIncorrectSide() {
  console.log("-- Wrong Head (cross-sheet): catches a corrupted claimed incorrectSide --\n");

  const gstr2aSourceInput = buildCrossWhGstr2aInput([[GSTIN_WH_INTERSTATE, "INV-001", 1000, 0, 0, 10000, "Telangana"]]);
  const booksSourceInput = buildCrossWhBooksInput([[GSTIN_WH_INTERSTATE, "INV-001", 0, 500, 500, 10000]]);

  const detected = detectCrossSheetWrongHead(gstr2aSourceInput, booksSourceInput);
  const realFlag = detected.flagged[0];
  assert(realFlag.incorrectSide === "books", "sanity check: 2A charged the correct head (IGST), Books is the incorrect side");

  const corrupted = { ...realFlag, incorrectSide: "gstr2a" };
  const verification = verifyCrossSheetWrongHeadFindings(gstr2aSourceInput, booksSourceInput, [corrupted]);
  assert(verification.disagreementCount === 1, "the corrupted claim is flagged");
  const disagreement = verification.results[0].disagreements.find((d) => d.field === "incorrectSide");
  assert(!!disagreement && disagreement.proposed === "gstr2a" && disagreement.recomputed === "books", "reports both the wrong proposed side and the correctly recomputed one");

  console.log("");
}

function runWrongHeadHelpers() {
  console.log("-- Wrong Head independent helpers --\n");

  assert(actualTaxHeadIndependent(1800, 0, 0) === "igst", "IGST-only row classifies as igst");
  assert(actualTaxHeadIndependent(0, 900, 900) === "cgst_sgst", "CGST+SGST row classifies as cgst_sgst");
  assert(actualTaxHeadIndependent(1800, 900, 900) === "mixed", "both IGST and CGST/SGST populated classifies as mixed");
  assert(actualTaxHeadIndependent(0, 0, 0) === "none", "nothing charged classifies as none");
  assert(expectedTaxHeadIndependent("27", "27") === "cgst_sgst", "same supplier/POS state code expects cgst_sgst");
  assert(expectedTaxHeadIndependent("27", "07") === "igst", "different supplier/POS state codes expect igst");
  assert(expectedTaxHeadIndependent(null, "07") === null, "can't judge without both state codes resolved");

  console.log("");
}

const GSTIN_RCM_VENDOR_1 = "27ZZRCM5432Q1Z9";
const GSTIN_RCM_VENDOR_2 = "07ZZRCM7788Q1ZO";

const RCM_FLAG_COLUMNS = { gstin: 0, particulars: 1, reverseCharge: 2, invoiceNumber: null, voucherNumber: null };
const RCM_FLAG_HEADER_ROW = ["GSTIN", "Particulars", "Reverse Charge"];
function buildRcmFlagSourceInput(rows) {
  return { values: [RCM_FLAG_HEADER_ROW, ...rows], headerRowIndex: 0, columns: RCM_FLAG_COLUMNS };
}

const RCM_KEYWORD_COLUMNS = { gstin: 0, particulars: 1, reverseCharge: null, invoiceNumber: null, voucherNumber: null };
const RCM_KEYWORD_HEADER_ROW = ["GSTIN", "Particulars"];
function buildRcmKeywordSourceInput(rows) {
  return { values: [RCM_KEYWORD_HEADER_ROW, ...rows], headerRowIndex: 0, columns: RCM_KEYWORD_COLUMNS };
}

function runRcmFlagNoFalsePositives() {
  console.log("-- RCM (flag-based): no false positives against the REAL detector's own genuine finding --\n");

  const sourceInput = buildRcmFlagSourceInput([
    [GSTIN_RCM_VENDOR_1, "Office stationery purchase", "Y"],
    [GSTIN_RCM_VENDOR_2, "Regular purchase", "N"],
  ]);
  const detected = detectRcmForSheet(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  assert(detected.flagged.length === 1, "sanity check: only the flag='Y' row is flagged");

  const verification = verifyRcmFindings(sourceInput, detected);
  assert(verification.totalChecked === 1, "one flagged row checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the detector's own correct flag");
  assert(verification.results[0].status === "verified", "the individual result reports 'verified'");

  console.log("");
}

function runRcmFlagCatchesFalseNegative() {
  console.log("-- RCM (flag-based): catches a genuinely 'Y'-flagged row that was never flagged at all --\n");

  const sourceInput = buildRcmFlagSourceInput([[GSTIN_RCM_VENDOR_1, "Office stationery purchase", "Y"]]);
  // Simulate the detector silently missing this row.
  const rcmResult = { flagged: [], keywordFallbackAvailable: false, flagSignalAvailable: true };

  const verification = verifyRcmFindings(sourceInput, rcmResult);
  assert(verification.disagreementCount === 1, "the silently-missed row is caught");
  const missed = verification.results.find((r) => r.rowIndex === 0);
  assert(!!missed, "the missed row's rowIndex (0) is identified");
  assert(missed.disagreements[0].field === "missing_from_flagged", "flagged specifically as missing_from_flagged");
  assert(missed.disagreements[0].recomputed.source === "reverse_charge_flag", "the recomputed source (reverse_charge_flag) is reported");

  console.log("");
}

function runRcmKeywordNoFalsePositives() {
  console.log("-- RCM (keyword-based): no false positives against the REAL detector's own genuine finding --\n");

  const sourceInput = buildRcmKeywordSourceInput([
    [GSTIN_RCM_VENDOR_1, "GTA Freight Charges - Inbound Material"],
    [GSTIN_RCM_VENDOR_2, "Office Stationery Purchase"],
  ]);
  const detected = detectRcmForSheet(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  assert(detected.keywordFallbackAvailable === true, "sanity check: too little repeat-transaction data to judge genuineness -> findDescriptionColumn trusts the header, keyword fallback is available");
  assert(detected.flagged.length === 1 && detected.flagged[0].matchedCategory.id === "gta_freight", "sanity check: the real detector correctly identifies the GTA freight row");

  const verification = verifyRcmFindings(sourceInput, detected);
  assert(verification.totalChecked === 1, "one flagged row checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the detector's own correct finding");

  console.log("");
}

function runRcmKeywordCatchesFalseNegative() {
  console.log("-- RCM (keyword-based): catches a genuine keyword match that was never flagged at all --\n");

  const sourceInput = buildRcmKeywordSourceInput([[GSTIN_RCM_VENDOR_1, "Legal Fees - Advocate Retainer"]]);
  const rcmResult = { flagged: [], keywordFallbackAvailable: true, flagSignalAvailable: false };

  const verification = verifyRcmFindings(sourceInput, rcmResult);
  assert(verification.disagreementCount === 1, "the silently-missed keyword match is caught");
  const missed = verification.results.find((r) => r.rowIndex === 0);
  assert(missed.disagreements[0].recomputed.source === "keyword_match" && missed.disagreements[0].recomputed.matchedCategoryId === "legal_services", "the recomputed source and category are reported");

  console.log("");
}

function runRcmCatchesCorruptedCategory() {
  console.log("-- RCM: catches a corrupted claimed matchedCategory --\n");

  const sourceInput = buildRcmKeywordSourceInput([[GSTIN_RCM_VENDOR_1, "GTA Freight Charges - Inbound Material"]]);
  const detected = detectRcmForSheet(sourceInput.values, sourceInput.headerRowIndex, sourceInput.columns);
  const realFlag = detected.flagged[0];

  // Simulate a bug: the proposed category is "legal_services" instead of
  // the real "gta_freight".
  const corrupted = { ...realFlag, matchedCategory: { ...realFlag.matchedCategory, id: "legal_services" } };

  const verification = verifyRcmFindings(sourceInput, { ...detected, flagged: [corrupted] });
  assert(verification.disagreementCount === 1, "the corrupted category claim is flagged");
  const disagreement = verification.results[0].disagreements.find((d) => d.field === "matchedCategory.id");
  assert(!!disagreement && disagreement.proposed === "legal_services" && disagreement.recomputed === "gta_freight", "reports both the wrong proposed category and the correctly recomputed one");

  console.log("");
}

function runRcmRespectsKeywordFallbackUnavailable() {
  console.log("-- RCM: does NOT flag a false negative when keywordFallbackAvailable is false, even with a real keyword present --\n");

  const sourceInput = buildRcmKeywordSourceInput([[GSTIN_RCM_VENDOR_1, "GTA Freight Charges - Inbound Material"]]);
  // Simulates a sheet where description-field.js's own genuineness
  // heuristic determined Particulars behaves like a vendor-name field,
  // not a real description -- the verifier must respect that
  // precondition rather than re-deciding it (see finding-verifier.js's
  // own docstring, Phase 5 section, for why).
  const rcmResult = { flagged: [], keywordFallbackAvailable: false, flagSignalAvailable: false };

  const verification = verifyRcmFindings(sourceInput, rcmResult);
  assert(verification.disagreementCount === 0, "no false-negative flag is raised, even though the raw text contains a genuine GTA keyword");

  console.log("");
}

function runRcmBySourceCombinesSheets() {
  console.log("-- RCM: verifyRcmBySource combines both sheets, tagging each result's source --\n");

  const gstr2aSource = buildRcmFlagSourceInput([[GSTIN_RCM_VENDOR_1, "Office stationery", "Y"]]);
  const booksSource = buildRcmKeywordSourceInput([[GSTIN_RCM_VENDOR_2, "Legal Fees - Advocate Retainer"]]);
  const gstr2aResult = detectRcmForSheet(gstr2aSource.values, gstr2aSource.headerRowIndex, gstr2aSource.columns);
  const booksResult = detectRcmForSheet(booksSource.values, booksSource.headerRowIndex, booksSource.columns);

  const rcmBySource = [
    { sheetName: "2A", role: "gstr2a", ...gstr2aSource, result: gstr2aResult },
    { sheetName: "Books", role: "purchase_register", ...booksSource, result: booksResult },
  ];

  const verification = verifyRcmBySource(rcmBySource);
  assert(verification.totalChecked === 2, "one genuine finding from each of the two sheets, both checked");
  assert(verification.disagreementCount === 0, "both are correct, zero disagreements");
  assert(verification.results.every((r) => r.sheetName === "2A" || r.sheetName === "Books"), "every result is tagged with which sheet it came from");

  console.log("");
}

function runRcmHelpers() {
  console.log("-- RCM independent helpers --\n");

  assert(readReverseChargeFlagIndependent(["x", "y", "Y"], { reverseCharge: 2 }) === true, "readReverseChargeFlagIndependent recognizes 'Y'");
  assert(readReverseChargeFlagIndependent(["x", "y", "N"], { reverseCharge: 2 }) === false, "recognizes 'N'");
  assert(readReverseChargeFlagIndependent(["x", "y", ""], { reverseCharge: 2 }) === null, "blank falls through to null (not a definitive flag)");
  assert(readReverseChargeFlagIndependent(["x", "y", "Y"], { reverseCharge: null }) === null, "no reverseCharge column at all -> null");

  assert(matchRcmKeywordIndependent("GTA Freight Charges", ["x"], { gstin: null }).id === "gta_freight", "matchRcmKeywordIndependent identifies a GTA freight keyword");
  assert(matchRcmKeywordIndependent("Office Stationery", ["x"], { gstin: null }) === null, "no keyword match -> null");
  assert(
    matchRcmKeywordIndependent("Metal Scrap Purchase", ["27ABCDE1234F1Z5"], { gstin: 0 }) === null,
    "metal_scrap requires an unregistered supplier -- a populated GSTIN blocks the match even though the keyword hits, matching rcm-config.js's own gating rule"
  );
  assert(
    matchRcmKeywordIndependent("Metal Scrap Purchase", [""], { gstin: 0 }).id === "metal_scrap",
    "a blank GSTIN (unregistered supplier) allows the metal_scrap match"
  );

  console.log("");
}

function tagFindings(findings, sheetName, blockIndex) {
  findings.forEach((f) => {
    f.sheetName = sheetName;
    f.blockIndex = blockIndex;
  });
  return findings;
}

function runPeriodDifferenceNoFalsePositives() {
  console.log("-- Period reconciliation: no false positives against the REAL rules' own genuine finding --\n");

  const periods = [
    { month: "Jan", sideAValue: 100000, sideBValue: 100000 }, // reconciled
    { month: "Feb", sideAValue: 105000, sideBValue: 100000 }, // material: diff=5000
    { month: "Mar", sideAValue: 100000, sideBValue: 100000 }, // reconciled
  ];
  const claimed = tagFindings(buildPeriodFindings("gstr3b_vs_books", "CGST", periods), "INWARDS", 0);
  assert(claimed.length === 1 && claimed[0].month === "Feb", "sanity check: only the genuinely material Feb month is flagged");

  const series = { sheetName: "INWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods };
  const verification = verifyPeriodFindings(claimed, [series]);
  assert(verification.totalChecked === 1, "one finding checked (Jan/Mar correctly produce no claim to check at all)");
  assert(verification.disagreementCount === 0, "zero disagreements against the rules' own correct finding");

  console.log("");
}

function runPeriodDifferenceCatchesFalseNegative() {
  console.log("-- Period reconciliation: catches a genuinely material month silently dropped from the findings --\n");

  const periods = [{ month: "Feb", sideAValue: 105000, sideBValue: 100000 }];
  const series = { sheetName: "INWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods };

  // Simulate the pipeline silently dropping Feb's real finding.
  const verification = verifyPeriodFindings([], [series]);
  assert(verification.disagreementCount === 1, "the silently-dropped month is caught");
  const missed = verification.results.find((r) => r.status === "disagreement");
  assert(missed.disagreements[0].field === "missing_from_findings", "flagged specifically as missing_from_findings");
  assert(missed.disagreements[0].recomputed.month === "Feb", "the recomputed finding's month is reported");

  console.log("");
}

function runPeriodDifferenceCatchesFalsePositive() {
  console.log("-- Period reconciliation: catches a claimed finding for a month that's actually reconciled --\n");

  const periods = [{ month: "Jan", sideAValue: 100000, sideBValue: 100000 }]; // genuinely reconciled
  const series = { sheetName: "INWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods };

  // Simulate a bug: a finding is claimed for Jan even though the real
  // series data shows it's reconciled.
  const bogusFinding = { kind: "period_difference", pairType: "gstr3b_vs_books", taxHead: "CGST", month: "Jan", sideAValue: 105000, sideBValue: 100000, diff: 5000, scale: 105000, sheetName: "INWARDS", blockIndex: 0 };

  const verification = verifyPeriodFindings([bogusFinding], [series]);
  assert(verification.disagreementCount === 1, "the unsupported finding is caught");
  const bad = verification.results.find((r) => r.status === "disagreement");
  assert(bad.disagreements[0].field === "should_not_be_flagged", "flagged specifically as should_not_be_flagged -- the raw series data doesn't support this claim");

  console.log("");
}

function runPeriodDifferenceCatchesCorruptedField() {
  console.log("-- Period reconciliation: catches a corrupted field on an otherwise-real finding --\n");

  const periods = [{ month: "Feb", sideAValue: 105000, sideBValue: 100000 }];
  const series = { sheetName: "INWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods };
  const real = tagFindings(buildPeriodFindings("gstr3b_vs_books", "CGST", periods), "INWARDS", 0)[0];

  const corrupted = { ...real, diff: 9999 };
  const verification = verifyPeriodFindings([corrupted], [series]);
  assert(verification.disagreementCount === 1, "the corrupted diff is flagged");
  const disagreement = verification.results[0].disagreements.find((d) => d.field === "diff");
  assert(!!disagreement && disagreement.proposed === 9999 && disagreement.recomputed === 5000, "reports both the wrong proposed diff and the correctly recomputed one");

  console.log("");
}

function runRule88C() {
  console.log("-- Period reconciliation: Rule 88C threshold --\n");

  // Excess = 50000, threshold = min(100000, 20% of 100000 = 20000) =
  // 20000 -- 50000 > 20000, so Rule 88C triggers.
  const periods = [{ month: "Apr", sideAValue: 150000, sideBValue: 100000 }];
  const real = tagFindings(buildPeriodFindings("gstr1_vs_gstr3b", "IGST", periods), "OUTWARDS", 0)[0];
  assert(real.rule88c && real.rule88c.triggered === true, "sanity check: the real rules correctly trigger Rule 88C");

  const series = { sheetName: "OUTWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr1_vs_gstr3b", taxHead: "IGST", periods };
  const verification = verifyPeriodFindings([real], [series]);
  assert(verification.disagreementCount === 0, "zero disagreements against the genuine Rule 88C trigger");

  const corrupted = { ...real, rule88c: undefined };
  const verificationBad = verifyPeriodFindings([corrupted], [series]);
  assert(verificationBad.disagreementCount === 1, "a suppressed Rule 88C claim is caught");
  const disagreement = verificationBad.results[0].disagreements.find((d) => d.field === "rule88c.triggered");
  assert(!!disagreement && disagreement.proposed === false && disagreement.recomputed === true, "reports both the wrongly-claimed (absent) trigger and the correctly recomputed (present) one");

  console.log("");
}

function runTimingSpillover() {
  console.log("-- Period reconciliation: timing spillover --\n");

  // Nov short by 5000, Dec over by 5003 -- opposite signs, net=3, well
  // within tolerance (scale ~1,000,000+ -> tolerance ~100).
  const periods = [
    { month: "Nov", sideAValue: 995000, sideBValue: 1000000 },
    { month: "Dec", sideAValue: 1005003, sideBValue: 1000000 },
  ];
  const real = tagFindings(buildPeriodFindings("gstr3b_vs_books", "CGST", periods), "INWARDS", 0);
  assert(real.length === 1 && real[0].kind === "timing_spillover", "sanity check: the real rules correctly detect one spillover pair, not two independent differences");

  const series = { sheetName: "INWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods };
  const verification = verifyPeriodFindings(real, [series]);
  assert(verification.disagreementCount === 0, "zero disagreements against the genuine spillover pair");

  const corrupted = { ...real[0], net: 9999 };
  const verificationBad = verifyPeriodFindings([corrupted], [series]);
  assert(verificationBad.disagreementCount === 1, "a corrupted net is caught");
  const disagreement = verificationBad.results[0].disagreements.find((d) => d.field === "net");
  assert(!!disagreement && disagreement.proposed === 9999, "reports the wrongly-claimed net");

  console.log("");
}

function runRcmPeriodTiering() {
  console.log("-- Period reconciliation: RCM materiality tiering --\n");

  // annualTotal = 50500, threshold = 1% = 505 -- Jan (500) is below,
  // tier 3; Feb (50000) is well above, tier 1.
  const periods = [
    { month: "Jan", amount: 500 },
    { month: "Feb", amount: 50000 },
  ];
  const real = tagFindings(buildRcmFindings(periods), "INWARDS", 1);
  const jan = real.find((f) => f.month === "Jan");
  const feb = real.find((f) => f.month === "Feb");
  assert(jan.tier === 3 && feb.tier === 1, "sanity check: the real rules correctly tier Jan (below threshold) and Feb (above) differently");

  const series = { sheetName: "INWARDS", blockIndex: 1, kind: "rcm", periods };
  const verification = verifyRcmPeriodFindings(real, [series]);
  assert(verification.totalChecked === 2, "both months checked");
  assert(verification.disagreementCount === 0, "zero disagreements against the genuinely correct tiers");

  const corruptedTier = real.map((f) => (f.month === "Jan" ? { ...f, tier: 1 } : f));
  const verificationBadTier = verifyRcmPeriodFindings(corruptedTier, [series]);
  assert(verificationBadTier.disagreementCount === 1, "a corrupted tier claim is caught");
  const tierDisagreement = verificationBadTier.results.find((r) => r.status === "disagreement").disagreements.find((d) => d.field === "tier");
  assert(!!tierDisagreement && tierDisagreement.proposed === 1 && tierDisagreement.recomputed === 3, "reports both the wrongly-claimed tier and the correctly recomputed one");

  const verificationMissing = verifyRcmPeriodFindings([], [series]);
  assert(verificationMissing.disagreementCount === 2, "both months silently dropped from the findings are caught");
  assert(verificationMissing.results.every((r) => r.disagreements[0].field === "missing_from_findings"), "both flagged specifically as missing_from_findings");

  console.log("");
}

function runPeriodTwoBlockDisambiguation() {
  console.log("-- Period reconciliation: two DIFFERENT blocks sharing pairType/taxHead/month don't cross-contaminate --\n");

  // Mirrors the real motivating file's own INWARDS pattern: two
  // coexisting GSTR-3B-vs-Books blocks. Same month label, DIFFERENT
  // underlying data -- block 0 has a real January difference, block 1's
  // January is reconciled.
  const periodsBlock0 = [{ month: "Jan", sideAValue: 105000, sideBValue: 100000 }];
  const periodsBlock1 = [{ month: "Jan", sideAValue: 100000, sideBValue: 100000 }];

  const findingsBlock0 = tagFindings(buildPeriodFindings("gstr3b_vs_books", "CGST", periodsBlock0), "INWARDS", 0);
  // Block 1 produces no findings at all (reconciled).

  const seriesByBlock = [
    { sheetName: "INWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods: periodsBlock0 },
    { sheetName: "INWARDS", blockIndex: 1, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods: periodsBlock1 },
  ];

  const verification = verifyPeriodFindings(findingsBlock0, seriesByBlock);
  assert(verification.disagreementCount === 0, "block 0's genuine finding verifies correctly, and block 1's reconciled January produces no phantom disagreement despite sharing the same pairType/taxHead/month as block 0");

  console.log("");
}

function runVerifyGstPeriodReconciliationCombines() {
  console.log("-- Period reconciliation: verifyGstPeriodReconciliation combines period + RCM verification --\n");

  const periods = [{ month: "Feb", sideAValue: 105000, sideBValue: 100000 }];
  const periodFindings = tagFindings(buildPeriodFindings("gstr3b_vs_books", "CGST", periods), "INWARDS", 0);

  const rcmPeriods = [{ month: "Jan", amount: 500 }];
  const rcmFindings = tagFindings(buildRcmFindings(rcmPeriods), "INWARDS", 1);

  const proposal = {
    periodFindings,
    rcmFindings,
    periodSeriesByBlock: [
      { sheetName: "INWARDS", blockIndex: 0, kind: "comparison", pairType: "gstr3b_vs_books", taxHead: "CGST", periods },
      { sheetName: "INWARDS", blockIndex: 1, kind: "rcm", periods: rcmPeriods },
    ],
  };

  const verification = verifyGstPeriodReconciliation(proposal);
  assert(verification.disagreementCount === 0, "zero disagreements combining both checks");
  assert(verification.totalChecked === verification.periodFindingsVerification.totalChecked + verification.rcmFindingsVerification.totalChecked, "totalChecked is the sum of both sub-verifications");

  console.log("");
}

function runPeriodHelpers() {
  console.log("-- Period reconciliation independent helpers --\n");

  const reconciled = comparePeriodIndependent("Jan", 100000, 100000);
  assert(reconciled.reconciled === true, "comparePeriodIndependent: identical sides are reconciled");
  const material = comparePeriodIndependent("Feb", 105000, 100000);
  assert(material.reconciled === false && material.diff === 5000, "comparePeriodIndependent: a real gap is not reconciled, diff computed correctly");

  assert(checkRule88CThresholdIndependent(150000, 100000).triggered === true, "checkRule88CThresholdIndependent: excess of 50000 exceeds the 20000 threshold");
  assert(checkRule88CThresholdIndependent(100000, 150000).triggered === false, "checkRule88CThresholdIndependent: directional -- GSTR-3B exceeding GSTR-1 never triggers");

  const tiers = rankRcmPeriodsByMaterialityIndependent([{ month: "Jan", amount: 500 }, { month: "Feb", amount: 50000 }]);
  assert(tiers.find((t) => t.month === "Jan").tier === 3 && tiers.find((t) => t.month === "Feb").tier === 1, "rankRcmPeriodsByMaterialityIndependent tiers correctly");

  console.log("");
}

function runRealPeriodWorkbook() {
  if (!fs.existsSync(REAL_PERIOD_FILE)) {
    console.log("-- Real period-reconciliation file not present in this environment -- skipping --\n");
    return;
  }

  console.log("-- Period reconciliation: REAL client file, full pipeline, zero false positives at workbook scale --\n");

  const sheets = readWorkbookSheets(REAL_PERIOD_FILE);
  const proposal = computeGstPeriodReconciliation(sheets);
  assert(proposal.hasContent === true, "sanity check: the real workbook produces real content");
  assert(proposal.periodFindings.length > 0 && proposal.rcmFindings.length > 0, "sanity check: real findings of both kinds exist");

  const verification = verifyGstPeriodReconciliation(proposal);
  assert(
    verification.totalChecked === proposal.periodFindings.length + proposal.rcmFindings.length,
    "every real finding (period + RCM) across every block was checked, including the two coexisting GSTR-3B-vs-Books blocks on INWARDS"
  );
  assert(verification.disagreementCount === 0, "zero disagreements against the real rules' own genuine output across the whole real workbook");

  console.log("");
}

function run() {
  runNoFalsePositives();
  runCatchesCorruptedAmount();
  runCatchesCorruptedStatus();
  runCatchesMissingFromSummary();
  runIndependentHelpers();
  runDuplicateNoFalsePositives();
  runDuplicateCatchesWrongRowIndex();
  runDuplicateCatchesUnsupportedMatchReason();
  runDuplicateCatchesWrongDateSpread();
  runDuplicateClustersBySource();
  runDuplicateHelpers();
  runRateMismatchNoFalsePositives();
  runRateMismatchCatchesCorruptedField();
  runRateMismatchCatchesFalseNegative();
  runRateMismatchBySourceCombinesSheets();
  runRateMismatchHelpers();
  runWrongHeadNoFalsePositives();
  runWrongHeadCatchesFalseNegative();
  runWrongHeadCatchesCorruptedField();
  runCrossSheetWrongHeadNoFalsePositives();
  runCrossSheetWrongHeadCatchesWrongRowIndex();
  runCrossSheetWrongHeadCatchesCorruptedIncorrectSide();
  runWrongHeadHelpers();
  runRcmFlagNoFalsePositives();
  runRcmFlagCatchesFalseNegative();
  runRcmKeywordNoFalsePositives();
  runRcmKeywordCatchesFalseNegative();
  runRcmCatchesCorruptedCategory();
  runRcmRespectsKeywordFallbackUnavailable();
  runRcmBySourceCombinesSheets();
  runRcmHelpers();
  runPeriodDifferenceNoFalsePositives();
  runPeriodDifferenceCatchesFalseNegative();
  runPeriodDifferenceCatchesFalsePositive();
  runPeriodDifferenceCatchesCorruptedField();
  runRule88C();
  runTimingSpillover();
  runRcmPeriodTiering();
  runPeriodTwoBlockDisambiguation();
  runVerifyGstPeriodReconciliationCombines();
  runPeriodHelpers();
  runRealPeriodWorkbook();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All finding-verifier checks passed.");
  }
}

run();
