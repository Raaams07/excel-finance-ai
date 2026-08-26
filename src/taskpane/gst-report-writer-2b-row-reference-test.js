/*
 * gst-report-writer-2b-row-reference-test.js
 * ------------------------------------------------
 * Same regression class as gst-report-writer-row-reference-test.js (2A):
 * every "Row"/"Row (in X)" column must show the row's real 1-based Excel
 * row number, not a detector's internal relative index. Builds each row
 * array with the REAL, exported row-builder functions from gst-report-
 * writer-2b.js — not a re-derived copy — and dereferences the printed
 * "Row" value against the raw source `values` array exactly as a human
 * checking a flagged row in Excel would.
 *
 * extraInvoiceRow (used by writeExtraInBooksSheetGstr2b/writeExtraIn2BSheet)
 * is reused UNCHANGED from gst-report-writer.js and already covered by
 * that file's own row-reference test — not re-tested here.
 *
 * Run with: node src/taskpane/gst-report-writer-2b-row-reference-test.js
 */

global.window = { localStorage: { getItem: () => null, setItem: () => {} } };

const { vendorRowSplit, vendorRowCombined, possibleMatchRowGstr2b, wrongHeadRowGstr2b, crossSheetWrongHeadRowGstr2b } = require("./gst-report-writer-2b.js");
const { toAbsoluteExcelRow } = require("./gst-report-writer.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function rowAt(sourceValues, reportedExcelRow) {
  return sourceValues[reportedExcelRow - 1];
}

function runVendorRowBuilders() {
  console.log("-- vendorRowSplit / vendorRowCombined: no Row column (GSTIN-aggregate, not row-referenced) --\n");

  const v = { gstin: "A", gstr2b: { taxableValue: 1, igst: 2, cgst: 3, sgst: 4, combinedTax: 9 }, books: { taxableValue: 5, igst: 6, cgst: 7, sgst: 8, combinedTax: 21 }, differences: { taxableValue: -4, igst: -4, cgst: -4, sgst: -4 } };
  assert(vendorRowSplit(v)[0] === "A" && vendorRowSplit(v)[2] === 2, "split-mode row carries GSTIN and 2B IGST correctly");
  assert(vendorRowCombined(v)[0] === "A" && vendorRowCombined(v)[2] === 9, "combined-mode row carries GSTIN and 2B combinedTax correctly");
  assert(vendorRowCombined(v)[8] === -12, "combined-mode row's diff column is 2B minus Books combinedTax (9 - 21 = -12)");

  console.log("");
}

function runPossibleMatchRow() {
  console.log("-- possibleMatchRowGstr2b: 2B Row / Books Row dereference correctly --\n");

  // Header at index 3 on both sides (deliberately non-zero, deliberately
  // different from each other) -- same real-incident shape the 2A test
  // guards against.
  const gstr2bHeaderRowIndex = 3;
  const booksHeaderRowIndex = 5;
  const gstr2bValues = [[], [], [], ["header"], ["padding"], ["27AAAPL2356Q1Z8", "GSTR2B-ID-77", 999]]; // relative row 1 -> absolute row 6
  const booksValues = [[], [], [], [], [], ["header"], ["27AAAPL2356Q1Z8", "BOOKS-ID-88", 888]]; // relative row 0 -> absolute row 7

  const m = {
    gstin: "27AAAPL2356Q1Z8",
    gstr2bIdentifier: "GSTR2B-ID-77",
    gstr2bRowIndex: 1,
    booksIdentifier: "BOOKS-ID-88",
    booksRowIndex: 0,
    gstr2b: { taxableValue: 10000, igst: 0, cgst: 900, sgst: 900 },
    books: { taxableValue: 10000, igst: 0, cgst: 900, sgst: 900 },
    reason: "test",
  };

  const row = possibleMatchRowGstr2b(m, gstr2bHeaderRowIndex, booksHeaderRowIndex);
  const reported2bRow = row[2];
  const reportedBooksRow = row[4];

  const dereferenced2b = rowAt(gstr2bValues, reported2bRow);
  const dereferencedBooks = rowAt(booksValues, reportedBooksRow);
  assert(dereferenced2b[1] === "GSTR2B-ID-77", "the reported 2B Row dereferences to the actual row this possible-match describes, not a nearby one");
  assert(dereferencedBooks[1] === "BOOKS-ID-88", "the reported Books Row dereferences to the actual row this possible-match describes");

  console.log("");
}

function runWrongHeadRows() {
  console.log("-- wrongHeadRowGstr2b / crossSheetWrongHeadRowGstr2b: Row dereference correctly --\n");

  const gstr2bHeaderRowIndex = 4;
  const booksHeaderRowIndex = 2;
  const gstr2bValues = [[], [], [], [], ["header"], ["padding"], ["27AAAPL2356Q1Z8", "INV-WH-1", "Karnataka"]]; // relative row 1 -> absolute row 7
  const booksValues = [[], [], ["header"], ["27AAAPL2356Q1Z8", "BOOKS-WH-1"]]; // relative row 0 -> absolute row 4

  const singleSheetFinding = { rowIndex: 1, gstin: "27AAAPL2356Q1Z8", invoiceNumber: "INV-WH-1", issue: "wrong_head", expected: "igst", actual: "cgst_sgst", supplierStateCode: "27", placeOfSupplyStateCode: "29", igst: 0, cgst: 900, sgst: 900 };
  const singleRow = wrongHeadRowGstr2b(singleSheetFinding, gstr2bHeaderRowIndex);
  const reportedSingleRow = singleRow[0];
  assert(rowAt(gstr2bValues, reportedSingleRow)[1] === "INV-WH-1", "wrongHeadRowGstr2b's Row dereferences to the actual flagged 2B row");

  const crossSheetFinding = {
    gstin: "27AAAPL2356Q1Z8",
    identifier: "INV-WH-1",
    gstr2bRowIndex: 1,
    booksRowIndex: 0,
    gstr2bHead: "cgst_sgst",
    booksHead: "igst",
    expectedHead: "igst",
    incorrectSide: "gstr2b",
    gstr2b: { igst: 0, cgst: 900, sgst: 900 },
    books: { igst: 1800, cgst: 0, sgst: 0 },
  };
  const crossRow = crossSheetWrongHeadRowGstr2b(crossSheetFinding, gstr2bHeaderRowIndex, booksHeaderRowIndex, { gstr2b: "2B", books: "Books" });
  const reportedCrossGstr2bRow = crossRow[2];
  const reportedCrossBooksRow = crossRow[3];
  assert(rowAt(gstr2bValues, reportedCrossGstr2bRow)[1] === "INV-WH-1", "crossSheetWrongHeadRowGstr2b's 2B Row dereferences correctly");
  assert(rowAt(booksValues, reportedCrossBooksRow)[1] === "BOOKS-WH-1", "crossSheetWrongHeadRowGstr2b's Books Row dereferences correctly");
  assert(crossRow[7] === "2B", "formatIncorrectSideGstr2b resolves 'gstr2b' to the actual sheet name, not a hardcoded label");

  console.log("");
}

function run() {
  runVendorRowBuilders();
  runPossibleMatchRow();
  runWrongHeadRows();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-report-writer-2b row-reference checks passed.");
  }
}

run();
