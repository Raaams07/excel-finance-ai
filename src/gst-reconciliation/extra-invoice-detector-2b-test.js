/*
 * extra-invoice-detector-2b-test.js
 * -----------------------------------------
 * Unit tests for extra-invoice-detector-2b.js. Since the deepest matching
 * primitives (buildInvoiceIndex, digit-run fuzzy fallback,
 * resolveMutuallyUniquePairs) are IMPORTED unchanged from
 * cross-sheet-wrong-head-detector.js / extra-invoice-detector.js — already
 * exhaustively covered by extra-invoice-detector-test.js — this file
 * doesn't re-prove every one of those tiers from scratch. It covers:
 * representative smoke tests for each tier (proving the orchestration
 * wiring is correct, not re-deriving the underlying algorithm), the RCM-
 * exclusion option under its renamed keys, 2B-specific field naming, and —
 * the one genuinely NEW behavior this file has that the 2A version never
 * needed — split-tax vs combined-tax mode corroboration.
 *
 * All data is synthetic/fictional. Run with:
 *   node src/gst-reconciliation/extra-invoice-detector-2b-test.js
 */

const { detectInvoiceLevelExtrasGstr2b } = require("./extra-invoice-detector-2b.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

const GSTIN_A = "27ZZAPL5432Q1Z9";
const GSTIN_B = "07ZZAPL7788Q1ZO";

// SPLIT-TAX 2B shape: [GSTIN, Invoice No, IGST, CGST, SGST, Taxable Value]
const GSTR2B_SPLIT_COLUMNS = { gstin: 0, invoiceNumber: 1, voucherNumber: null, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, taxAmount: null, placeOfSupply: null, dateColumns: [] };
const GSTR2B_SPLIT_HEADER = ["GSTIN", "Invoice No", "IGST", "CGST", "SGST", "Taxable Value"];

// COMBINED-TAX 2B shape (raw government export): [GSTIN, Invoice No, Tax Amount, Taxable Value]
const GSTR2B_COMBINED_COLUMNS = { gstin: 0, invoiceNumber: 1, voucherNumber: null, igst: null, cgst: null, sgst: null, taxableValue: 3, taxAmount: 2, placeOfSupply: null, dateColumns: [] };
const GSTR2B_COMBINED_HEADER = ["GSTIN", "Invoice No", "Tax Amount", "Taxable Value"];

const BOOKS_COLUMNS = { gstin: 0, invoiceNumber: null, voucherNumber: 1, igst: 2, cgst: 3, sgst: 4, taxableValue: 5, taxAmount: null, placeOfSupply: null, dateColumns: [] };
const BOOKS_HEADER = ["GSTIN", "Voucher No", "IGST", "CGST", "SGST", "Taxable Value"];

function runSplit(gstr2bRows, booksRows, options) {
  const gstr2bInput = { values: [GSTR2B_SPLIT_HEADER, ...gstr2bRows], headerRowIndex: 0, columns: GSTR2B_SPLIT_COLUMNS };
  const booksInput = { values: [BOOKS_HEADER, ...booksRows], headerRowIndex: 0, columns: BOOKS_COLUMNS };
  return detectInvoiceLevelExtrasGstr2b(gstr2bInput, booksInput, options);
}

function runCombined(gstr2bRows, booksRows, options) {
  const gstr2bInput = { values: [GSTR2B_COMBINED_HEADER, ...gstr2bRows], headerRowIndex: 0, columns: GSTR2B_COMBINED_COLUMNS };
  const booksInput = { values: [BOOKS_HEADER, ...booksRows], headerRowIndex: 0, columns: BOOKS_COLUMNS };
  return detectInvoiceLevelExtrasGstr2b(gstr2bInput, booksInput, options);
}

function runTests() {
  console.log("-- Core scenario (split-tax): a vendor with 5 Books invoices, only 1 matching 2B --\n");

  const partiallyMatched = runSplit(
    [[GSTIN_A, "INV-001", 0, 900, 900, 10000]],
    [
      [GSTIN_A, "INV-001", 0, 900, 900, 10000],
      [GSTIN_A, "INV-002", 0, 450, 450, 5000],
      [GSTIN_A, "INV-003", 0, 450, 450, 5000],
    ]
  );
  assert(partiallyMatched.applicable, "applicable when both sheets have GSTIN + identifier columns");
  assert(partiallyMatched.taxComparisonMode === "split", "split-tax mode correctly detected");
  assert(partiallyMatched.extraInBooks.length === 2, "2 of the vendor's 3 Books invoices have no match in 2B -> Extra in Books");
  assert(partiallyMatched.extraIn2B.length === 0, "the one 2B invoice for this vendor has a match in Books -> not Extra in 2B");

  console.log("\n-- Opposite direction: Extra in 2B --\n");

  const extraIn2BOnly = runSplit([[GSTIN_A, "G-1", 0, 50, 50, 500], [GSTIN_A, "G-2", 0, 50, 50, 500]], [[GSTIN_A, "G-1", 0, 50, 50, 500]]);
  assert(extraIn2BOnly.extraIn2B.length === 1 && extraIn2BOnly.extraIn2B[0].identifier === "G-2", "G-2 exists in 2B but not Books -> Extra in 2B");

  console.log("\n-- Ambiguous keys: amount+tax corroboration still required within a group --\n");

  const ambiguous = runSplit(
    [[GSTIN_A, "DUP-1", 0, 100, 100, 1000], [GSTIN_A, "DUP-1", 0, 200, 200, 2000]],
    [[GSTIN_A, "DUP-1", 0, 150, 150, 1500]] // matches neither
  );
  assert(ambiguous.extraIn2B.length === 2 && ambiguous.extraInBooks.length === 1, "ambiguous identifier where no row's amount corroborates -> all 3 stay Extra, same as the 2A version's behavior");

  console.log("\n-- Fuzzy digit-run fallback (reused primitive, smoke test) --\n");

  const fuzzy = runSplit([[GSTIN_A, "GSTINV/163", 0, 900, 900, 10000]], [[GSTIN_A, "163", 0, 900, 900, 10000]]);
  assert(fuzzy.extraIn2B.length === 0 && fuzzy.extraInBooks.length === 0, "'GSTINV/163' (2B) and '163' (Books) bridge via the fuzzy fallback -- neither side is Extra");

  console.log("\n-- Invoice-number normalization (reused primitive, smoke test) --\n");

  const yearFormat = runSplit([[GSTIN_A, "133/21-22", 0, 900, 900, 10000]], [[GSTIN_A, "133/2021-22", 0, 900, 900, 10000]]);
  assert(yearFormat.extraIn2B.length === 0 && yearFormat.extraInBooks.length === 0, "'133/21-22' vs '133/2021-22' -- year format difference, matching amount+tax -- pairs up");

  const digitTypo = runSplit([[GSTIN_A, "944", 0, 90, 90, 1000]], [[GSTIN_A, "994", 0, 90, 90, 1000]]);
  assert(digitTypo.extraIn2B.length === 1 && digitTypo.extraInBooks.length === 1, "'944' vs '994' -- digit substitution, same amount -- correctly stays unmatched (never merged on amount alone)");

  console.log("\n-- Possible match: blank identifier, 2B-flavored field names and reason text --\n");

  const gstr2bColumnsWithDate = { ...GSTR2B_SPLIT_COLUMNS, dateColumns: [6] };
  const booksColumnsWithDate = { ...BOOKS_COLUMNS, dateColumns: [6] };
  const blankIdentifierResult = detectInvoiceLevelExtrasGstr2b(
    { values: [[...GSTR2B_SPLIT_HEADER, "Date"], [GSTIN_A, "DE1MP2122273354", 0, 0, 12965.95, 72033.05, "2021-11-10"]], headerRowIndex: 0, columns: gstr2bColumnsWithDate },
    { values: [[...BOOKS_HEADER, "Date"], [GSTIN_A, "", 0, 0, 12965.95, 72033.05, "2021-11-15"]], headerRowIndex: 0, columns: booksColumnsWithDate }
  );
  assert(blankIdentifierResult.extraIn2B.length === 0 && blankIdentifierResult.extraInBooks.length === 0, "matched via the possible-match fallback -- neither side reported as confirmed Extra");
  assert(blankIdentifierResult.possibleMatches.length === 1, "surfaced as its own possible-match category");
  assert(blankIdentifierResult.possibleMatches[0].reason === "Books invoice/voucher number is blank", "reason text correctly identifies which side is blank");
  assert(
    blankIdentifierResult.possibleMatches[0].gstr2bIdentifier === "DE1MP2122273354" && blankIdentifierResult.possibleMatches[0].gstr2b.taxableValue === 72033.05,
    "2B-flavored field names (gstr2bIdentifier, gstr2b: {...}) are used, not the 2A version's gstr2aIdentifier/gstr2a"
  );

  console.log("\n-- RCM exclusion, under the renamed option keys --\n");

  const rcmExcluded = runSplit(
    [[GSTIN_A, "RCM-1", 0, 100, 100, 1000], [GSTIN_A, "RCM-2", 0, 200, 200, 2000]],
    [],
    { gstr2bExcludedRowIndices: new Set([1]) }
  );
  assert(rcmExcluded.extraIn2B.length === 1 && rcmExcluded.extraIn2B[0].identifier === "RCM-1", "gstr2bExcludedRowIndices correctly excludes the RCM row from Extra in 2B, leaving the other one reported");

  const rcmExcludedBooks = runSplit([], [[GSTIN_A, "RCM-B1", 0, 100, 100, 1000]], { booksExcludedRowIndices: new Set([0]) });
  assert(rcmExcludedBooks.extraInBooks.length === 0, "booksExcludedRowIndices works the same way, mirrored");

  console.log("\n-- Different GSTINs never cross-match --\n");

  const differentGstins = runSplit([[GSTIN_A, "SAME-NUM", 0, 100, 100, 1000]], [[GSTIN_B, "SAME-NUM", 0, 100, 100, 1000]]);
  assert(differentGstins.extraIn2B.length === 1 && differentGstins.extraInBooks.length === 1, "same invoice number, different GSTINs -> genuinely different invoices, both sides Extra");

  console.log("\n-- COMBINED-TAX mode: the one genuinely new behavior --\n");

  const combinedMatch = runCombined([[GSTIN_A, "INV-C1", 1800, 10000]], [[GSTIN_A, "INV-C1", 0, 900, 900, 10000]]);
  assert(combinedMatch.applicable && combinedMatch.taxComparisonMode === "combined", "combined-tax mode correctly detected from the sheet's own columns");
  assert(combinedMatch.extraIn2B.length === 0 && combinedMatch.extraInBooks.length === 0, "2B's combined Tax Amount (1800) agrees with Books' IGST+CGST+SGST (0+900+900=1800) -> matched, not Extra");

  const combinedAmbiguous = runCombined(
    [[GSTIN_A, "DUP-C", 1800, 10000], [GSTIN_A, "DUP-C", 3600, 20000]], // ambiguous on the 2B side
    [[GSTIN_A, "DUP-C", 0, 1800, 1800, 20000]] // combined tax 3600 -- corroborates only the SECOND 2B row
  );
  assert(
    combinedAmbiguous.extraIn2B.length === 1 && combinedAmbiguous.extraIn2B[0].combinedTax === 1800,
    "within an ambiguous combined-mode group, corroboration is by combinedTax (not fabricated per-head figures) -- the row whose combined tax (1800) does NOT match Books' total (3600) stays Extra"
  );

  console.log("\n-- Sheets without the needed columns --\n");

  const noIdentifierColumn = detectInvoiceLevelExtrasGstr2b(
    { values: [["GSTIN"], [GSTIN_A]], headerRowIndex: 0, columns: { gstin: 0, invoiceNumber: null, voucherNumber: null, igst: null, cgst: null, sgst: null, taxableValue: null, taxAmount: null, placeOfSupply: null, dateColumns: [] } },
    { values: [BOOKS_HEADER, [GSTIN_A, "V-1", 0, 100, 100, 1000]], headerRowIndex: 0, columns: BOOKS_COLUMNS }
  );
  assert(noIdentifierColumn.applicable === false, "2B sheet with no invoice/voucher number column identified -> not applicable, not silently empty");

  console.log("");
}

function runRealFileCheck() {
  console.log("-- Real synthetic demo file: MENTOR_Demo_GSTR2B_vs_Books.xlsx end-to-end --\n");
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
  assert(!!workflow, "the real demo file's GSTR-2B and Books sheets complete the gstr2b_vs_books workflow");
  if (!workflow) return;

  const gstr2bSheet = workflow.sheets.gstr2b;
  const booksSheet = workflow.sheets.purchaseRegister;
  const result = detectInvoiceLevelExtrasGstr2b(
    { values: gstr2bSheet.result.values, headerRowIndex: gstr2bSheet.result.headerRowIndex, columns: gstr2bSheet.result.columns },
    { values: booksSheet.result.values, headerRowIndex: booksSheet.result.headerRowIndex, columns: booksSheet.result.columns }
  );

  console.log("  taxComparisonMode:", result.taxComparisonMode, "| extraIn2B:", result.extraIn2B.length, "| extraInBooks:", result.extraInBooks.length, "| possibleMatches:", result.possibleMatches.length);
  assert(result.applicable, "invoice-level matching is applicable on the real file");
  assert(result.extraIn2B.length + result.extraInBooks.length > 0, "at least one invoice-level extra surfaces, per the file's documented 'Missing in 2B'/'Missing in Books' seeded cases");

  console.log("");
}

function run() {
  runTests();
  runRealFileCheck();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All extra-invoice-detector-2b checks passed.");
  }
}

run();
