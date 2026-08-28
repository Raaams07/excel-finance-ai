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

const { recognizeGstRole, findContradictingRoleSignal } = require("./gst-role-recognizer.js");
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

// The ambiguous-role fallback (mentor-gst-role-interpretation-ui.js) relies
// on ambiguousBetween being set exactly when a gstr2a/gstr2b result isn't
// trustworthy enough to auto-classify without asking — confirmed here
// against the SAME fixture shapes above, real evidence a split-tax 2B
// reconciliation export with no other 2B marker scores identically to a
// genuine, unambiguous 2A file (both gstr2a:14/gstr2b:11, margin 3) yet one
// really is 2B — exactly the case the recognizer itself can't tell apart.
function runAmbiguousBetweenFlag() {
  console.log("-- ambiguousBetween: set only for medium-confidence gstr2a/gstr2b, never elsewhere --\n");

  const genuine2aShape = recognize([
    ["GSTIN of supplier", "Trade/Legal name", "Invoice Details", "Place of supply", "Taxable Value (₹)", "IGST", "CGST", "SGST", "GSTR-1 Filing Period"],
    ["29AAAPL2356Q1Z8", "Fictional Vendor Pvt Ltd", "INV/0001", "29-Karnataka", 10000, 0, 900, 900, "042024"],
  ]);
  assert(
    Array.isArray(genuine2aShape.ambiguousBetween) && genuine2aShape.ambiguousBetween.sort().join(",") === "gstr2a,gstr2b",
    `medium-confidence gstr2a result (margin ${genuine2aShape.scores.gstr2a - genuine2aShape.scores.gstr2b}) still flags ambiguousBetween (got ${JSON.stringify(genuine2aShape.ambiguousBetween)}) — same score pattern seen on a real client 2B export that was silently misclassified`
  );

  const highConfidence2bShape = recognize([
    ["Supplier Name", "GSTIN", "Get in period", "Reconcile in period", "Invoice No", "Taxable Value", "IGST", "CGST", "SGST"],
    ["Fictional Vendor Pvt Ltd", "29AAAPL2356Q1Z8", "Apr-24", "May-24", "INV/0001", 10000, 0, 900, 900],
  ]);
  assert(
    highConfidence2bShape.confidence === "high" && highConfidence2bShape.ambiguousBetween === null,
    `high-confidence gstr2b result (margin ${highConfidence2bShape.scores.gstr2b - highConfidence2bShape.scores.gstr2a}) leaves ambiguousBetween null — stays fully automatic`
  );

  const purchaseRegisterShape = recognize([
    ["Date", "Voucher No.", "Particulars", "GSTIN", "Taxable Value", "CGST", "SGST"],
    ["01-Apr-24", "PV/001", "Fictional Vendor Pvt Ltd", "29AAAPL2356Q1Z8", 10000, 900, 900],
  ]);
  assert(purchaseRegisterShape.ambiguousBetween === null, "purchase_register result never sets ambiguousBetween (not a gstr2a/gstr2b pair)");

  console.log("");
}

// findContradictingRoleSignal() is what the ambiguous-role prompt's
// post-answer sanity check calls — must fire on the exact structural
// evidence that argues against a role, and stay silent when a sheet
// genuinely has none of it.
function runContradictionSignal() {
  console.log("-- findContradictingRoleSignal: flags a role choice that contradicts the sheet's own columns --\n");

  const combinedTaxColumns = recognize([
    ["GSTIN of supplier", "Trade/Legal name", "Invoice Details", "Place of supply", "Taxable Value (₹)", "Tax Amount", "GSTR-1/1A/IFF/GSTR-5 Period"],
    ["29AAAPL2356Q1Z8", "Fictional Vendor Pvt Ltd", "INV/0001", "29-Karnataka", 10000, 1800, "042024"],
  ]).columns;
  const contradictionForGstr2a = findContradictingRoleSignal("gstr2a", combinedTaxColumns);
  assert(
    contradictionForGstr2a !== null && contradictionForGstr2a.weight <= -4,
    `choosing gstr2a for a sheet with a combined Tax Amount column surfaces a contradiction (got ${JSON.stringify(contradictionForGstr2a)})`
  );

  const cleanGstr2aColumns = recognize([
    ["GSTIN of supplier", "Trade/Legal name", "Invoice Details", "Place of supply", "Taxable Value (₹)", "IGST", "CGST", "SGST", "GSTR-1 Filing Period"],
    ["29AAAPL2356Q1Z8", "Fictional Vendor Pvt Ltd", "INV/0001", "29-Karnataka", 10000, 0, 900, 900, "042024"],
  ]).columns;
  assert(findContradictingRoleSignal("gstr2a", cleanGstr2aColumns) === null, "choosing gstr2a for a genuinely clean 2A shape (no 2B markers) surfaces no contradiction");

  const voucherColumns = recognize([
    ["Date", "Voucher No.", "Particulars", "GSTIN", "Taxable Value", "CGST", "SGST"],
    ["01-Apr-24", "PV/001", "Fictional Vendor Pvt Ltd", "29AAAPL2356Q1Z8", 10000, 900, 900],
  ]).columns;
  const contradictionForGstr2b = findContradictingRoleSignal("gstr2b", voucherColumns);
  assert(
    contradictionForGstr2b !== null && contradictionForGstr2b.weight <= -4,
    `choosing gstr2b for a sheet with Voucher No./Particulars columns surfaces a contradiction (got ${JSON.stringify(contradictionForGstr2b)})`
  );

  console.log("");
}

function run() {
  runRaw2bDetailSheetShape();
  run2bReconciliationToolShape();
  runGenuine2aShapeUnaffected();
  runPurchaseRegisterShapeUnaffected();
  runAmbiguousBetweenFlag();
  runContradictionSignal();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-role-recognizer checks passed.");
  }
}

run();
