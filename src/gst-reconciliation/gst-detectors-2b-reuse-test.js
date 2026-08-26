/*
 * gst-detectors-2b-reuse-test.js
 * -----------------------------------
 * Phase 5 of the GSTR-2B-vs-Books build: RCM (rcm-detector.js), Duplicate
 * Invoice (duplicate-invoice-detector.js), and Ineligible ITC (ineligible-
 * itc-detector.js) turned out to need ZERO new production code — all three
 * are already pure functions of a sheet's own (values, headerRowIndex,
 * columns), with no "2A"/"gstr2a" naming or assumptions baked in anywhere,
 * so they work correctly against a recognized GSTR-2B sheet exactly as
 * called today against 2A. This file proves that reuse directly (not by
 * re-deriving each detector's own logic — see their own dedicated test
 * files for that), plus an end-to-end real-file run of all four detectors
 * (RCM, Duplicate, Ineligible ITC, and rate-mismatch-detector.js, which DID
 * need a small combined-tax-mode extension — see rate-mismatch-detector-
 * test.js's own new coverage for that) against the real demo workbook.
 *
 * All synthetic data is fictional. Run with:
 *   node src/gst-reconciliation/gst-detectors-2b-reuse-test.js
 */

const { detectRcmForSheet } = require("./rcm-detector.js");
const { findDuplicateInvoices } = require("./duplicate-invoice-detector.js");
const { detectIneligibleItcForSheet } = require("./ineligible-itc-detector.js");
const { detectRateMismatch } = require("./rate-mismatch-detector.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

const GSTIN_A = "27ZZAPL5432Q1Z9";

function runRcmOnGstr2bSheet() {
  console.log("-- RCM: detectRcmForSheet() called directly on a GSTR-2B-shaped sheet --\n");

  const columns = { gstin: 0, invoiceNumber: 1, taxableValue: 2, igst: 3, cgst: null, sgst: null, taxAmount: null, reverseCharge: 4, particulars: null };
  const values = [
    ["GSTIN", "Invoice No", "Taxable Value", "IGST", "Supply Attract Reverse Charge"],
    [GSTIN_A, "INV-1", 10000, 1800, "Y"],
    [GSTIN_A, "INV-2", 5000, 900, "N"],
  ];
  const result = detectRcmForSheet(values, 0, columns);
  assert(result.flagSignalAvailable === true, "the government's own reverse-charge flag column is recognized on a 2B sheet, same as on 2A");
  assert(result.flagged.length === 1 && result.flagged[0].invoiceNumber === "INV-1", "the Y-flagged row is correctly identified as RCM, working unmodified against 2B input");

  console.log("");
}

function runDuplicateInvoiceOnGstr2bSheet() {
  console.log("-- Duplicate Invoice: findDuplicateInvoices() called directly on a GSTR-2B-shaped sheet --\n");

  const columns = { gstin: 0, invoiceNumber: 1, taxableValue: 2, igst: null, cgst: 3, sgst: 4, taxAmount: null, dateColumns: [5] };
  const values = [
    ["GSTIN", "Invoice No", "Taxable Value", "CGST", "SGST", "Date"],
    [GSTIN_A, "DUP-001", 10000, 900, 900, "2026-05-01"],
    [GSTIN_A, "DUP-001", 10000, 900, 900, "2026-05-15"], // same invoice number re-entered, within the identifier window
  ];
  const result = findDuplicateInvoices(values, 0, columns);
  assert(result.clusters.length === 1 && result.clusters[0].members.length === 2, "a same-number, same-amount pair on a GSTR-2B sheet is flagged as a duplicate cluster, working unmodified");

  console.log("");
}

function runIneligibleItcOnGstr2bSheet() {
  console.log("-- Ineligible ITC: detectIneligibleItcForSheet() called directly on a GSTR-2B-shaped sheet --\n");

  const columns = { gstin: 0, invoiceNumber: 1, particulars: 2, taxableValue: 3, igst: 4, cgst: null, sgst: null, taxAmount: null, tradeLegalName: null };
  const values = [["GSTIN", "Invoice No", "Particulars", "Taxable Value", "IGST"], [GSTIN_A, "INV-1", "Motor vehicle purchase", 500000, 90000]];
  const result = detectIneligibleItcForSheet(values, 0, columns);
  assert(result.applicable === true, "a genuine description field on a GSTR-2B sheet is found and used, working unmodified");
  assert(result.flagged.length === 1 && result.flagged[0].matchedCategory.id === "motor_vehicles", "the motor-vehicle keyword match works identically against 2B input as it does against 2A");

  console.log("");
}

function runRealFileCheck() {
  console.log("-- Real synthetic demo file: all four detectors run end-to-end on the real GSTR-2B sheet --\n");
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
  const roleResults = recognizeGstSheets(sheets);
  const workflow = identifyGstWorkflow(roleResults).find((w) => w.workflowId === "gstr2b_vs_books");
  assert(!!workflow, "the real demo file completes the gstr2b_vs_books workflow");
  if (!workflow) return;

  const { values, headerRowIndex, columns } = workflow.sheets.gstr2b.result;

  const rcmResult = detectRcmForSheet(values, headerRowIndex, columns);
  const dupResult = findDuplicateInvoices(values, headerRowIndex, columns);
  const itcResult = detectIneligibleItcForSheet(values, headerRowIndex, columns);
  const rateResult = detectRateMismatch(values, headerRowIndex, columns);

  console.log(
    "  RCM flagged:", rcmResult.flagged.length,
    "| Duplicate clusters:", dupResult.clusters.length,
    "| Ineligible ITC applicable:", itcResult.applicable, "flagged:", itcResult.flagged.length,
    "| Rate Mismatch applicable:", rateResult.applicable, "flagged:", rateResult.flagged.length
  );

  // None of these are asserted to find a specific count -- the demo file's
  // seeded issues are documented as Wrong Head/RCM/Duplicate/Mismatch/
  // Missing-in-2B/Missing-in-Books, not necessarily one of each in every
  // category on the GSTR-2B sheet specifically. The real assertion here is
  // simply that every detector RUNS without error against real (if
  // synthetic) data and returns a well-formed result -- proving the reuse
  // claim end-to-end, not just via hand-built fixtures above.
  assert(Array.isArray(rcmResult.flagged), "RCM returns a well-formed result against the real file");
  assert(Array.isArray(dupResult.clusters), "Duplicate Invoice returns a well-formed result against the real file");
  assert(typeof itcResult.applicable === "boolean", "Ineligible ITC returns a well-formed result against the real file");
  assert(typeof rateResult.applicable === "boolean", "Rate Mismatch returns a well-formed result against the real file");

  console.log("");
}

function run() {
  runRcmOnGstr2bSheet();
  runDuplicateInvoiceOnGstr2bSheet();
  runIneligibleItcOnGstr2bSheet();
  runRealFileCheck();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-detectors-2b-reuse checks passed.");
  }
}

run();
