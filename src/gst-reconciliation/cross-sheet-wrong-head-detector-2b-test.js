/*
 * cross-sheet-wrong-head-detector-2b-test.js
 * ------------------------------------------------
 * Unit tests for cross-sheet-wrong-head-detector-2b.js. The underlying
 * matching primitives (buildInvoiceIndex, digit-run fuzzy fallback,
 * actualTaxHead) are reused unchanged from already-tested files, so this
 * covers: representative smoke tests proving the orchestration wiring is
 * correct, 2B-flavored field naming, and — the one genuinely new
 * requirement — combined-tax mode being explicitly not-applicable.
 *
 * All data is synthetic/fictional. Run with:
 *   node src/gst-reconciliation/cross-sheet-wrong-head-detector-2b-test.js
 */

const { detectCrossSheetWrongHeadGstr2b } = require("./cross-sheet-wrong-head-detector-2b.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

// Supplier registered in Andhra Pradesh (37), Place of Supply "Telangana"
// (36) -> different states -> IGST is the legally correct head.
const GSTIN_INTERSTATE = "37ZZAPL5432Q1Z9";

const GSTR2B_SPLIT_HEADER = ["GSTIN", "Invoice Number", "IGST", "CGST", "SGST", "Taxable Value", "Place of Supply"];
const GSTR2B_SPLIT_COLUMNS = { gstin: 0, invoiceNumber: 1, voucherNumber: null, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, taxAmount: null, placeOfSupply: 6 };

const GSTR2B_COMBINED_HEADER = ["GSTIN", "Invoice Number", "Tax Amount", "Taxable Value", "Place of Supply"];
const GSTR2B_COMBINED_COLUMNS = { gstin: 0, invoiceNumber: 1, voucherNumber: null, igst: null, cgst: null, sgst: null, taxableValue: 3, taxAmount: 2, placeOfSupply: 4 };

const BOOKS_HEADER = ["GSTIN", "Voucher No.", "IGST", "CGST", "SGST", "Taxable Value"];
const BOOKS_COLUMNS = { gstin: 0, invoiceNumber: null, voucherNumber: 1, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, taxAmount: null, placeOfSupply: null };

function gstr2bSplitInput(rows) {
  return { values: [GSTR2B_SPLIT_HEADER, ...rows], headerRowIndex: 0, columns: GSTR2B_SPLIT_COLUMNS };
}
function gstr2bCombinedInput(rows) {
  return { values: [GSTR2B_COMBINED_HEADER, ...rows], headerRowIndex: 0, columns: GSTR2B_COMBINED_COLUMNS };
}
function booksInput(rows) {
  return { values: [BOOKS_HEADER, ...rows], headerRowIndex: 0, columns: BOOKS_COLUMNS };
}

function runTests() {
  console.log("-- Clean matched pair: correct head on both sides -> NOT flagged --\n");

  const clean = detectCrossSheetWrongHeadGstr2b(
    gstr2bSplitInput([[GSTIN_INTERSTATE, "INV-001", 1000, 0, 0, 10000, "Telangana"]]),
    booksInput([[GSTIN_INTERSTATE, "INV-001", 1000, 0, 0, 10000]])
  );
  assert(clean.applicable === true, "applicable when both sheets have GSTIN + identifier columns and 2B has split tax");
  assert(clean.matchedInvoiceCount === 1 && clean.flagged.length === 0, "same head (IGST) on both sides -> not flagged");

  console.log("\n-- The real-world case this rule targets: 2B right, Books wrong -- FLAGGED --\n");

  const booksWrong = detectCrossSheetWrongHeadGstr2b(
    gstr2bSplitInput([[GSTIN_INTERSTATE, "INV-002", 1000, 0, 0, 10000, "Telangana"]]), // 2B correctly shows IGST
    booksInput([[GSTIN_INTERSTATE, "INV-002", 0, 500, 500, 10000]]) // Books wrongly shows CGST+SGST
  );
  assert(booksWrong.flagged.length === 1, "same invoice, different head on each side -> flagged");
  assert(booksWrong.flagged[0].incorrectSide === "books", "2B matches the expected head (IGST, interstate) -> Books is identified as the incorrect side");
  assert(booksWrong.flagged[0].gstr2bHead === "igst" && booksWrong.flagged[0].booksHead === "cgst_sgst", "2B-flavored field names (gstr2bHead, not gstr2aHead) are used");
  assert(booksWrong.flagged[0].gstr2bRowIndex === 0 && booksWrong.flagged[0].gstr2b.igst === 1000, "2B-flavored row/data fields (gstr2bRowIndex, gstr2b: {...}) are used, not the 2A version's gstr2aRowIndex/gstr2a");

  console.log("\n-- Ambiguous pairing (more than one row shares the key) -- skipped, not guessed --\n");

  const ambiguous = detectCrossSheetWrongHeadGstr2b(
    gstr2bSplitInput([[GSTIN_INTERSTATE, "DUP", 1000, 0, 0, 10000, "Telangana"], [GSTIN_INTERSTATE, "DUP", 2000, 0, 0, 20000, "Telangana"]]),
    booksInput([[GSTIN_INTERSTATE, "DUP", 0, 500, 500, 10000]])
  );
  assert(ambiguous.flagged.length === 0 && ambiguous.ambiguousCount === 1, "duplicate (GSTIN, identifier) on the 2B side -> ambiguous, skipped rather than guessing which row pairs with Books");

  console.log("\n-- COMBINED-TAX mode: explicitly not applicable, no per-head figure to compare --\n");

  const combinedResult = detectCrossSheetWrongHeadGstr2b(
    gstr2bCombinedInput([[GSTIN_INTERSTATE, "INV-003", 1800, 10000, "Telangana"]]),
    booksInput([[GSTIN_INTERSTATE, "INV-003", 1800, 0, 0, 10000]])
  );
  assert(combinedResult.applicable === false, "combined-tax 2B sheet -> not applicable, not silently checked-and-clean");
  assert(/combined Tax Amount|split IGST\/CGST\/SGST/.test(combinedResult.reason), "the reason explains why -- no per-head figure on the 2B side to compare against Books");
  assert(combinedResult.flagged.length === 0, "flagged stays empty, but applicable:false is what actually matters here");

  console.log("");
}

function run() {
  runTests();
  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All cross-sheet-wrong-head-detector-2b checks passed.");
  }
}

run();
