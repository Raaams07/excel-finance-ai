/*
 * gst-role-recognizer-test.js
 * -----------------------------
 * Covers the new 'gstr2b' role: a raw GSTR-2B portal detail sheet (B2B,
 * B2B-CDNR, ECO, ISD, IMPG, Debit notes — combined Tax Amount, no split
 * IGST/CGST/SGST) and a 2B-reconciliation tool's own export (Get-in-period/
 * Reconcile-in-period columns) must both win 'gstr2b' over 'gstr2a', while
 * a genuine GSTR-2A sheet and a genuine purchase register must keep
 * recognizing exactly as before — confirmed by re-running the shapes those
 * roles were originally validated against (see gst-reconciliation-test.js).
 *
 * All data is synthetic/fictional — headers and figures constructed to
 * exercise the scoring rules, not sourced from any real company or file.
 *
 * Run with: node src/gst-reconciliation/gst-role-recognizer-test.js
 */

const { recognizeGstRole } = require("./gst-role-recognizer.js");
const { extractSheetSignals } = require("../sheet-classifier/signal-extractor.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function recognize(values) {
  const signals = extractSheetSignals("Sheet1", values);
  return recognizeGstRole(signals, values, signals.headerRowIndex);
}

function runRaw2bDetailSheetShape() {
  console.log("-- Raw GSTR-2B portal detail sheet shape (B2B/B2B-CDNR/ECO/ISD/IMPG/Debit-notes) --\n");

  const values = [
    ["GSTIN of supplier", "Trade/Legal name", "Invoice Details", "Place of supply", "Taxable Value (₹)", "Tax Amount", "GSTR-1/1A/IFF/GSTR-5 Period"],
    ["29AAAPL2356Q1Z8", "Fictional Vendor Pvt Ltd", "INV/0001", "29-Karnataka", 10000, 1800, "042024"],
  ];
  const result = recognize(values);

  assert(result.role === "gstr2b", `combined-Tax-Amount sheet recognized as 'gstr2b' (got '${result.role}', scores: ${JSON.stringify(result.scores)})`);
  assert(result.scores.gstr2b > result.scores.gstr2a, "gstr2b outscores gstr2a on this shape");

  console.log("");
}

function run2bReconciliationToolShape() {
  console.log("-- 2B-reconciliation-tool export shape (Get-in-period/Reconcile-in-period, split tax) --\n");

  const values = [
    ["Supplier Name", "GSTIN", "Get in period", "Reconcile in period", "Invoice No", "Taxable Value", "IGST", "CGST", "SGST"],
    ["Fictional Vendor Pvt Ltd", "29AAAPL2356Q1Z8", "Apr-24", "May-24", "INV/0001", 10000, 0, 900, 900],
  ];
  const result = recognize(values);

  assert(result.role === "gstr2b", `Get-in-period/Reconcile-in-period sheet recognized as 'gstr2b' (got '${result.role}', scores: ${JSON.stringify(result.scores)})`);
  assert(result.scores.gstr2b > result.scores.gstr2a, "gstr2b outscores gstr2a on this shape");

  console.log("");
}

function runGenuine2aShapeUnaffected() {
  console.log("-- Regression: a genuine GSTR-2A shape must still recognize as 'gstr2a', not 'gstr2b' --\n");

  const values = [
    ["GSTIN of supplier", "Trade/Legal name", "Invoice Details", "Place of supply", "Taxable Value (₹)", "IGST", "CGST", "SGST", "GSTR-1 Filing Period"],
    ["29AAAPL2356Q1Z8", "Fictional Vendor Pvt Ltd", "INV/0001", "29-Karnataka", 10000, 0, 900, 900, "042024"],
  ];
  const result = recognize(values);

  assert(result.role === "gstr2a", `split-tax, no 2B-only columns -> still 'gstr2a' (got '${result.role}', scores: ${JSON.stringify(result.scores)})`);
  // gstr2b legitimately shares base vocabulary with gstr2a (GSTIN, Taxable
  // Value, Invoice Number, Trade/Legal Name, government-return-only column)
  // — the correctness property isn't that gstr2b scores zero, it's that
  // gstr2a still wins by at least the required recognition margin.
  assert(result.scores.gstr2a - result.scores.gstr2b >= 2, `gstr2a beats gstr2b by at least the recognition margin (gstr2a=${result.scores.gstr2a}, gstr2b=${result.scores.gstr2b})`);

  console.log("");
}

function runPurchaseRegisterShapeUnaffected() {
  console.log("-- Regression: a genuine purchase register must still recognize as 'purchase_register', not 'gstr2b' --\n");

  const values = [
    ["Date", "Voucher No.", "Particulars", "GSTIN", "Taxable Value", "CGST", "SGST"],
    ["01-Apr-24", "PV/001", "Fictional Vendor Pvt Ltd", "29AAAPL2356Q1Z8", 10000, 900, 900],
  ];
  const result = recognize(values);

  assert(result.role === "purchase_register", `voucher/particulars sheet -> still 'purchase_register' (got '${result.role}', scores: ${JSON.stringify(result.scores)})`);
  assert(result.scores.gstr2b < result.scores.purchase_register, "gstr2b does not outscore purchase_register on this shape");

  console.log("");
}

function run() {
  runRaw2bDetailSheetShape();
  run2bReconciliationToolShape();
  runGenuine2aShapeUnaffected();
  runPurchaseRegisterShapeUnaffected();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-role-recognizer checks passed.");
  }
}

run();
