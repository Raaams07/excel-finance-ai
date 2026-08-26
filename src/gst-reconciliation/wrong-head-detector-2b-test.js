/*
 * wrong-head-detector-2b-test.js
 * ----------------------------------
 * Unit tests for wrong-head-detector-2b.js — a thin guard around wrong-
 * head-detector.js's already-generic detectWrongHead(), so this doesn't
 * re-prove that function's own correctness (see wrong-head-detector-
 * test.js for that). Covers: split-tax mode delegates through correctly,
 * and the one thing this file exists FOR — combined-tax mode is reported
 * as not applicable, with a real reason, rather than silently returning
 * flagged: [] as if every row had been checked and found correct.
 *
 * Run with: node src/gst-reconciliation/wrong-head-detector-2b-test.js
 */

const { detectWrongHeadGstr2b } = require("./wrong-head-detector-2b.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

const GSTIN_MAHARASHTRA = "27ZZAPL5432Q1Z9"; // state code 27

function runTests() {
  console.log("-- Split-tax mode: delegates to detectWrongHead() correctly --\n");

  const splitColumns = { gstin: 0, invoiceNumber: 1, placeOfSupply: 2, igst: 3, cgst: 4, sgst: 5, taxableValue: null, taxAmount: null };
  const splitHeader = ["GSTIN", "Invoice No", "Place of Supply", "IGST", "CGST", "SGST"];

  const correctCase = detectWrongHeadGstr2b({ values: [splitHeader, [GSTIN_MAHARASHTRA, "INV-1", "Maharashtra", 0, 900, 900]], headerRowIndex: 0, columns: splitColumns });
  assert(correctCase.applicable === true, "split-tax 2B sheet is applicable");
  assert(correctCase.flagged.length === 0, "correct intra-state CGST+SGST -> not flagged");

  const wrongHeadCase = detectWrongHeadGstr2b({ values: [splitHeader, [GSTIN_MAHARASHTRA, "INV-2", "Maharashtra", 1800, 0, 0]], headerRowIndex: 0, columns: splitColumns });
  assert(wrongHeadCase.applicable === true && wrongHeadCase.flagged.length === 1, "IGST charged for an intra-state supply -> genuinely flagged, same as the 2A version's own behavior");

  console.log("\n-- COMBINED-TAX mode: the one thing this file exists for --\n");

  const combinedColumns = { gstin: 0, invoiceNumber: 1, placeOfSupply: 2, igst: null, cgst: null, sgst: null, taxableValue: 4, taxAmount: 3 };
  const combinedHeader = ["GSTIN", "Invoice No", "Place of Supply", "Tax Amount", "Taxable Value"];

  // If this were naively run through detectWrongHead() directly, igst/cgst/
  // sgst would all read as 0 -> actualTaxHead(0,0,0) === "none" for every
  // row -> flagged: [] with NO indication anything was actually
  // unjudgeable. This file's whole job is to catch that before it happens.
  const combinedResult = detectWrongHeadGstr2b({ values: [combinedHeader, [GSTIN_MAHARASHTRA, "INV-3", "Maharashtra", 1800, 10000]], headerRowIndex: 0, columns: combinedColumns });
  assert(combinedResult.applicable === false, "combined-tax mode is explicitly reported as NOT applicable, not silently 'checked, nothing wrong'");
  assert(/combined Tax Amount|split IGST\/CGST\/SGST/.test(combinedResult.reason), "the reason explains WHY -- no split tax to judge a head from, not a generic error");
  assert(combinedResult.flagged.length === 0, "flagged stays empty either way, but applicable:false is what tells a caller not to trust that emptiness as a real finding");

  console.log("");
}

function run() {
  runTests();
  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All wrong-head-detector-2b checks passed.");
  }
}

run();
