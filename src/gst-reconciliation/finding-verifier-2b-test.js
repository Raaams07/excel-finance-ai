/*
 * finding-verifier-2b-test.js
 * -------------------------------
 * Proves finding-verifier-2b.js's two reimplemented checks (Step 1 vendor
 * reconciliation in both split/combined mode, and cross-sheet Wrong Head),
 * each against: (1) the REAL detector's own genuine output -- zero false
 * positives, the important negative case; (2) a deliberately corrupted
 * field is caught; (3) a genuine finding silently dropped is caught as a
 * false negative, where applicable.
 *
 * Also proves the four ALREADY-generic verifiers from finding-verifier.js
 * (verifyDuplicateClustersBySource, verifyRateMismatchBySource,
 * verifyWrongHeadFindings, verifyRcmBySource) work correctly called
 * directly against GSTR-2B source data, with zero new code -- including
 * the one genuinely new case: rate-mismatch verification in COMBINED-tax
 * mode, proving the fix made directly in finding-verifier.js.
 *
 * All data is synthetic/fictional. Run with:
 *   node src/gst-reconciliation/finding-verifier-2b-test.js
 */

const { verifyVendorReconciliationGstr2b, verifyCrossSheetWrongHeadFindingsGstr2b } = require("./finding-verifier-2b.js");
const { verifyDuplicateClustersBySource, verifyRateMismatchBySource, verifyWrongHeadFindings, verifyRcmBySource } = require("./finding-verifier.js");
const { compareAggregates } = require("./gstr2b-vs-books-reconciler.js");
const { detectCrossSheetWrongHeadGstr2b } = require("./cross-sheet-wrong-head-detector-2b.js");
const { findDuplicateInvoices } = require("./duplicate-invoice-detector.js");
const { detectRateMismatch } = require("./rate-mismatch-detector.js");
const { detectWrongHead } = require("./wrong-head-detector.js");
const { detectRcmForSheet } = require("./rcm-detector.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

const GSTIN_ALPHA = "27ZZAPL5432Q1Z9";
const GSTIN_BETA = "07ZZAPL7788Q1ZO";
const GSTIN_INTERSTATE = "37ZZAPL5432Q1Z9"; // Andhra Pradesh (37)

/* ---------------- Step 1: vendor reconciliation, split mode ---------------- */

function runVendorReconciliationSplitMode() {
  console.log("-- verifyVendorReconciliationGstr2b: SPLIT-TAX mode --\n");

  const gstr2bColumns = { gstin: 0, taxableValue: 1, igst: 2, cgst: 3, sgst: 4, taxAmount: null };
  const gstr2bValues = [
    ["GSTIN", "Taxable Value", "IGST", "CGST", "SGST"],
    [GSTIN_ALPHA, 10000, 0, 900, 900],
    [GSTIN_BETA, 20000, 3600, 0, 0],
  ];
  const booksColumns = { gstin: 0, taxableValue: 1, igst: 2, cgst: 3, sgst: 4, taxAmount: null };
  const booksValues = [
    ["GSTIN", "Taxable Value", "IGST", "CGST", "SGST"],
    [GSTIN_ALPHA, 10000, 0, 900, 900],
    [GSTIN_BETA, 20000, 3000, 0, 0], // genuine discrepancy vs 2B's 3600
  ];
  const gstr2bInput = { values: gstr2bValues, headerRowIndex: 0, columns: gstr2bColumns };
  const booksInput = { values: booksValues, headerRowIndex: 0, columns: booksColumns };

  // Build the REAL reconciler's genuine output first.
  const { aggregateByGstin } = require("./gstr2b-vs-books-reconciler.js");
  const gstr2bTotals = aggregateByGstin(gstr2bValues, 0, gstr2bColumns, true);
  const booksTotals = aggregateByGstin(booksValues, 0, booksColumns, true);
  const genuine = compareAggregates(gstr2bTotals, booksTotals, true);

  const agreement = verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, genuine);
  assert(agreement.disagreementCount === 0, "against the REAL reconciler's own genuine split-tax output, the verifier agrees on every vendor -- zero false positives");

  const corrupted = JSON.parse(JSON.stringify(genuine));
  corrupted.find((v) => v.gstin === GSTIN_BETA).status = "matched"; // planted lie -- Beta genuinely disagrees
  const corruptedResult = verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, corrupted);
  assert(corruptedResult.disagreementCount === 1 && corruptedResult.results.find((r) => r.gstin === GSTIN_BETA).status === "disagreement", "a corrupted 'matched' claim on a genuinely discrepant vendor is caught");

  const droppedVendor = genuine.filter((v) => v.gstin !== GSTIN_ALPHA);
  const droppedResult = verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, droppedVendor);
  const alphaDisagreement = droppedResult.results.find((r) => r.gstin === GSTIN_ALPHA);
  assert(alphaDisagreement && alphaDisagreement.disagreements[0].field === "missing_from_summary", "a GSTIN present in the raw sheets but dropped from the proposed output is caught as missing_from_summary");

  console.log("");
}

/* ---------------- Step 1: vendor reconciliation, combined mode ---------------- */

function runVendorReconciliationCombinedMode() {
  console.log("-- verifyVendorReconciliationGstr2b: COMBINED-TAX mode --\n");

  const gstr2bColumns = { gstin: 0, taxableValue: 1, igst: null, cgst: null, sgst: null, taxAmount: 2 };
  const gstr2bValues = [
    ["GSTIN", "Taxable Value", "Tax Amount"],
    [GSTIN_ALPHA, 10000, 1800],
  ];
  const booksColumns = { gstin: 0, taxableValue: 1, igst: 2, cgst: 3, sgst: 4, taxAmount: null };
  const booksValues = [
    ["GSTIN", "Taxable Value", "IGST", "CGST", "SGST"],
    [GSTIN_ALPHA, 10000, 0, 900, 900], // combined 1800 -- agrees with 2B
  ];
  const gstr2bInput = { values: gstr2bValues, headerRowIndex: 0, columns: gstr2bColumns };
  const booksInput = { values: booksValues, headerRowIndex: 0, columns: booksColumns };

  const { aggregateByGstin } = require("./gstr2b-vs-books-reconciler.js");
  const gstr2bTotals = aggregateByGstin(gstr2bValues, 0, gstr2bColumns, false);
  const booksTotals = aggregateByGstin(booksValues, 0, booksColumns, true);
  const genuine = compareAggregates(gstr2bTotals, booksTotals, false);

  const agreement = verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, genuine);
  assert(agreement.disagreementCount === 0, "against the REAL reconciler's own genuine combined-tax output, the verifier agrees -- zero false positives");

  const corrupted = JSON.parse(JSON.stringify(genuine));
  corrupted[0].gstr2b.combinedTax = 9999; // planted lie
  const corruptedResult = verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, corrupted);
  assert(corruptedResult.disagreementCount === 1 && corruptedResult.results[0].disagreements.some((d) => d.field === "gstr2b.combinedTax"), "a corrupted combinedTax figure is caught");
  assert(
    !corruptedResult.results[0].disagreements.some((d) => d.field.startsWith("gstr2b.igst") || d.field.startsWith("gstr2b.cgst") || d.field.startsWith("gstr2b.sgst")),
    "no per-head igst/cgst/sgst comparison is attempted in combined mode -- there's nothing real to compare against"
  );

  console.log("");
}

/* ---------------- Cross-sheet Wrong Head ---------------- */

function runCrossSheetWrongHead() {
  console.log("-- verifyCrossSheetWrongHeadFindingsGstr2b --\n");

  const gstr2bColumns = { gstin: 0, invoiceNumber: 1, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, taxAmount: null, placeOfSupply: 6 };
  const gstr2bValues = [
    ["GSTIN", "Invoice Number", "IGST", "CGST", "SGST", "Taxable Value", "Place of Supply"],
    [GSTIN_INTERSTATE, "INV-001", 1000, 0, 0, 10000, "Telangana"], // correct: interstate -> IGST
  ];
  const booksColumns = { gstin: 0, voucherNumber: 1, invoiceNumber: null, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, taxAmount: null, placeOfSupply: null };
  const booksValues = [
    ["GSTIN", "Voucher No.", "IGST", "CGST", "SGST", "Taxable Value"],
    [GSTIN_INTERSTATE, "INV-001", 0, 500, 500, 10000], // wrongly shows CGST+SGST
  ];
  const gstr2bInput = { values: gstr2bValues, headerRowIndex: 0, columns: gstr2bColumns };
  const booksInput = { values: booksValues, headerRowIndex: 0, columns: booksColumns };

  const genuine = detectCrossSheetWrongHeadGstr2b(gstr2bInput, booksInput);
  assert(genuine.flagged.length === 1, "sanity check: the real detector flags this pair");

  const agreement = verifyCrossSheetWrongHeadFindingsGstr2b(gstr2bInput, booksInput, genuine.flagged);
  assert(agreement.disagreementCount === 0, "against the REAL detector's own genuine paired finding, the verifier agrees -- zero false positives");

  const corrupted = JSON.parse(JSON.stringify(genuine.flagged));
  corrupted[0].incorrectSide = "gstr2b"; // planted lie -- it's actually Books that's wrong
  const corruptedResult = verifyCrossSheetWrongHeadFindingsGstr2b(gstr2bInput, booksInput, corrupted);
  assert(corruptedResult.disagreementCount === 1 && corruptedResult.results[0].disagreements.some((d) => d.field === "incorrectSide"), "a corrupted claimed incorrectSide is caught");

  const wrongRowIndex = JSON.parse(JSON.stringify(genuine.flagged));
  wrongRowIndex[0].booksRowIndex = 99; // points at a row that doesn't exist
  const wrongRowResult = verifyCrossSheetWrongHeadFindingsGstr2b(gstr2bInput, booksInput, wrongRowIndex);
  assert(wrongRowResult.disagreementCount === 1, "a claimed pairing pointing at a nonexistent row is caught via the row-identity check");

  console.log("");
}

/* ---------------- The four already-generic verifiers, called directly ---------------- */

function runGenericVerifiersReuse() {
  console.log("-- Already-generic verifiers (finding-verifier.js) called directly on GSTR-2B source data --\n");

  // Duplicate Invoice
  const dupColumns = { gstin: 0, invoiceNumber: 1, taxableValue: 2, igst: null, cgst: 3, sgst: 4, taxAmount: null, dateColumns: [5] };
  const dupValues = [
    ["GSTIN", "Invoice No", "Taxable Value", "CGST", "SGST", "Date"],
    [GSTIN_ALPHA, "DUP-1", 10000, 900, 900, "2026-05-01"],
    [GSTIN_ALPHA, "DUP-1", 10000, 900, 900, "2026-05-15"],
  ];
  const dupGenuine = findDuplicateInvoices(dupValues, 0, dupColumns);
  const dupSource = [{ sheetName: "2B", values: dupValues, headerRowIndex: 0, columns: dupColumns, result: dupGenuine }];
  const dupVerified = verifyDuplicateClustersBySource(dupSource);
  assert(dupVerified.disagreementCount === 0 && dupVerified.totalChecked === 1, "verifyDuplicateClustersBySource works unmodified against a 2B sheet");

  // Rate Mismatch -- COMBINED-tax mode specifically, the one genuinely new case
  const rateColumns = { gstin: 0, invoiceNumber: 1, taxableValue: 2, rate: 3, igst: null, cgst: null, sgst: null, taxAmount: 4 };
  const rateValues = [
    ["GSTIN", "Invoice No", "Taxable Value", "Rate", "Tax Amount"],
    [GSTIN_ALPHA, "INV-1", 10000, 18, 900], // expected 1800, actual 900 -- genuine mismatch
  ];
  const rateGenuine = detectRateMismatch(rateValues, 0, rateColumns);
  assert(rateGenuine.flagged.length === 1, "sanity check: the real detector flags this combined-tax-mode mismatch");
  const rateSource = [{ sheetName: "2B", values: rateValues, headerRowIndex: 0, columns: rateColumns, result: rateGenuine }];
  const rateVerified = verifyRateMismatchBySource(rateSource);
  assert(rateVerified.disagreementCount === 0, "verifyRateMismatchBySource correctly verifies a COMBINED-tax-mode finding -- proves the finding-verifier.js fix, not just the detector's own fix");

  // Row-level Wrong Head
  const wrongHeadColumns = { gstin: 0, invoiceNumber: 1, placeOfSupply: 2, igst: 3, cgst: 4, sgst: 5, taxableValue: null, taxAmount: null };
  const wrongHeadValues = [["GSTIN", "Invoice No", "Place of Supply", "IGST", "CGST", "SGST"], [GSTIN_ALPHA, "INV-1", "Maharashtra", 1800, 0, 0]]; // Alpha is state 27 = Maharashtra, but IGST charged -> wrong
  const wrongHeadGenuine = detectWrongHead(wrongHeadValues, 0, wrongHeadColumns);
  assert(wrongHeadGenuine.flagged.length === 1, "sanity check: the real detector flags this row");
  const wrongHeadVerified = verifyWrongHeadFindings({ values: wrongHeadValues, headerRowIndex: 0, columns: wrongHeadColumns }, wrongHeadGenuine.flagged);
  assert(wrongHeadVerified.disagreementCount === 0, "verifyWrongHeadFindings works unmodified against a 2B sheet");

  // RCM
  const rcmColumns = { gstin: 0, invoiceNumber: 1, taxableValue: 2, igst: null, cgst: null, sgst: null, taxAmount: null, reverseCharge: 3, particulars: null };
  const rcmValues = [["GSTIN", "Invoice No", "Taxable Value", "Supply Attract Reverse Charge"], [GSTIN_ALPHA, "INV-1", 10000, "Y"]];
  const rcmGenuine = detectRcmForSheet(rcmValues, 0, rcmColumns);
  assert(rcmGenuine.flagged.length === 1, "sanity check: the real detector flags this row");
  const rcmSource = [{ sheetName: "2B", values: rcmValues, headerRowIndex: 0, columns: rcmColumns, result: rcmGenuine }];
  const rcmVerified = verifyRcmBySource(rcmSource);
  assert(rcmVerified.disagreementCount === 0, "verifyRcmBySource works unmodified against a 2B sheet");

  console.log("");
}

/* ---------------- Real synthetic demo file, end-to-end ---------------- */

function runRealFileCheck() {
  console.log("-- Real synthetic demo file: verifyVendorReconciliationGstr2b against the real reconciler's own output --\n");
  let fileAvailable = true;
  let sheets;
  try {
    const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");
    sheets = readWorkbookSheets("./src/demo-data/MENTOR_Demo_GSTR2B_vs_Books.xlsx");
  } catch (error) {
    fileAvailable = false;
  }
  if (!fileAvailable) {
    console.log("(demo file not available in this environment — skipping; synthetic checks above already cover the logic)");
    return;
  }

  const { recognizeGstSheets } = require("./gst-reconciliation.js");
  const { identifyGstWorkflow } = require("./gst-workflows.js");
  const { reconcileGstr2bVsBooks } = require("./gstr2b-vs-books-reconciler.js");
  const roleResults = recognizeGstSheets(sheets);
  const workflow = identifyGstWorkflow(roleResults).find((w) => w.workflowId === "gstr2b_vs_books");
  assert(!!workflow, "the real demo file completes the gstr2b_vs_books workflow");
  if (!workflow) return;

  const gstr2bInput = { values: workflow.sheets.gstr2b.result.values, headerRowIndex: workflow.sheets.gstr2b.result.headerRowIndex, columns: workflow.sheets.gstr2b.result.columns };
  const booksInput = { values: workflow.sheets.purchaseRegister.result.values, headerRowIndex: workflow.sheets.purchaseRegister.result.headerRowIndex, columns: workflow.sheets.purchaseRegister.result.columns };

  const genuineSummary = reconcileGstr2bVsBooks(gstr2bInput, booksInput);
  const verified = verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, genuineSummary.vendors);

  console.log("  totalChecked:", verified.totalChecked, "| disagreementCount:", verified.disagreementCount);
  assert(verified.totalChecked > 0, "at least some vendors were checked against the real file");
  assert(verified.disagreementCount === 0, "zero disagreements against the real reconciler's own genuine output across the whole real workbook");

  console.log("");
}

function run() {
  runVendorReconciliationSplitMode();
  runVendorReconciliationCombinedMode();
  runCrossSheetWrongHead();
  runGenericVerifiersReuse();
  runRealFileCheck();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All finding-verifier-2b checks passed.");
  }
}

run();
