/* global Excel */

/*
 * gst-report-writer-2b.js
 * ---------------------------
 * Turns the already-computed GSTR-2B-vs-Books reconciliation pipeline
 * output into real worksheets — the gstr2b_vs_books sibling of gst-report-
 * writer.js. Scope for this phase, per explicit decision: sheet-writing +
 * Summary only. Point-and-click row explanations and Top Issues sidebar
 * integration for these sheets are deferred to the UI-orchestration phase,
 * which needs to build that wiring for BOTH workflows together anyway.
 *
 * Reuse story: four of gst-report-writer.js's sheet-writers (RCM,
 * Ineligible ITC, Duplicate Invoices, Rate Mismatch) were already fully
 * generic — sheet-name-keyed `...BySource` input, zero 2A-specific naming
 * — since the DETECTORS behind them were reused unchanged for GSTR-2B
 * (Phase 5). They're called directly here with "GST2B - ..." sheet names
 * (each now takes an optional trailing sheetName parameter for exactly
 * this). Every other sheet needed real 2B-specific work: 2B-flavored
 * field naming (gstr2b-vs-books-reconciler.js / extra-invoice-detector-
 * 2b.js / cross-sheet-wrong-head-detector-2b.js / finding-verifier-2b.js
 * all use gstr2b-prefixed shapes, not gstr2a's), Step 1's dual split/
 * combined-tax-mode presentation, and — the one place this is genuinely
 * NOT just relabeling — real content-authoring: GSTR-2B is the statement
 * that actually GATES current ITC eligibility (CGST Act Section
 * 16(2)(aa) / Rule 36(4)), unlike 2A which is only a live tracking view,
 * so "Extra in Books" (an invoice not yet in 2B) carries a direct,
 * currently-blocked-credit citation here — not the softer "go check 2B
 * before relying on this" caveat the 2A version's equivalent line has
 * (since for 2A, checking 2B IS the missing step; for 2B itself, there's
 * nothing further to check — the credit isn't supportable yet, today).
 */

const {
  writeReportSheet,
  writeRcmSheet,
  writeIneligibleItcSheet,
  writeDuplicateInvoicesSheet,
  writeRateMismatchSheet,
  getRowAmounts,
  attachTopIssueCandidates,
  getOrCreateCleanSheet,
  applyRupeeNumberFormat,
  toAbsoluteExcelRow,
  buildTaxBreakdown,
  buildStepTwoTotals,
  MATERIALITY_PERCENT,
} = require("./gst-report-writer.js");
const { buildGstSummaryGstr2b } = require("../gst-reconciliation/gst-summary-builder-2b.js");
const { hasSplitTaxColumns } = require("../gst-reconciliation/gstr2b-vs-books-reconciler.js");
const { ROLE_LABELS } = require("../gst-reconciliation/gst-role-recognizer.js");

const GST2B_REPORT_SHEET_NAMES = [
  "GST2B - Extra in Books",
  "GST2B - Extra in 2B",
  "GST2B - Possible Matches",
  "GST2B - Mismatch",
  "GST2B - Wrong Head",
  "GST2B - RCM",
  "GST2B - Ineligible ITC",
  "GST2B - Duplicate Invoices",
  "GST2B - Rate Mismatch",
  "GST2B - Verification Flags",
  "GST2B - Summary",
];

function roundTo2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

function formatTaxHead(head) {
  return String(head).replace(/_/g, "+").toUpperCase();
}

/* ============================================================
   Step 1: Mismatch (vendor-level, split- or combined-tax mode)
   ============================================================ */

const VENDOR_HEADERS_SPLIT = ["GSTIN", "2B Taxable Value", "2B IGST", "2B CGST", "2B SGST", "Books Taxable Value", "Books IGST", "Books CGST", "Books SGST", "Diff IGST (2B − Books)", "Diff CGST (2B − Books)", "Diff SGST (2B − Books)"];
const VENDOR_RUPEE_COLUMNS_SPLIT = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11];
const VENDOR_HEADERS_COMBINED = ["GSTIN", "2B Taxable Value", "2B Combined Tax", "Books Taxable Value", "Books IGST", "Books CGST", "Books SGST", "Books Combined Tax", "Diff Combined Tax (2B − Books)"];
const VENDOR_RUPEE_COLUMNS_COMBINED = [1, 2, 3, 4, 5, 6, 7, 8];

function vendorRowSplit(v) {
  return [v.gstin, v.gstr2b.taxableValue, v.gstr2b.igst, v.gstr2b.cgst, v.gstr2b.sgst, v.books.taxableValue, v.books.igst, v.books.cgst, v.books.sgst, v.differences.igst, v.differences.cgst, v.differences.sgst];
}
function vendorRowCombined(v) {
  return [v.gstin, v.gstr2b.taxableValue, v.gstr2b.combinedTax, v.books.taxableValue, v.books.igst, v.books.cgst, v.books.sgst, v.books.combinedTax, roundTo2(v.gstr2b.combinedTax - v.books.combinedTax)];
}

// comparisonSummary: gstr2b-vs-books-reconciler.js's buildReconciliationSummary()
// output — carries taxComparisonMode ("split"|"combined"), which decides
// the header/row shape below.
async function writeMismatchSheetGstr2b(context, comparisonSummary, sheetNames) {
  const splitTax = comparisonSummary.taxComparisonMode === "split";
  const vendors = comparisonSummary.vendors.filter((v) => v.status === "discrepancy");
  const headers = splitTax ? VENDOR_HEADERS_SPLIT : VENDOR_HEADERS_COMBINED;
  const rupeeColumns = splitTax ? VENDOR_RUPEE_COLUMNS_SPLIT : VENDOR_RUPEE_COLUMNS_COMBINED;
  const vendorRow = splitTax ? vendorRowSplit : vendorRowCombined;

  const explanation = [
    "Vendors present in BOTH '" + sheetNames.gstr2b + "' and '" + sheetNames.books + "', where " +
      (splitTax ? "IGST/CGST/SGST totals differ" : "the combined tax total differs") +
      " by more than ₹" + comparisonSummary.tolerance + " (Taxable Value alone is not a match criterion — see gstr2b-vs-books-reconciler.js).",
    splitTax
      ? "Per-head figures (IGST/CGST/SGST) are shown because '" + sheetNames.gstr2b + "' reports them separately."
      : "'" + sheetNames.gstr2b + "' reports one combined Tax Amount per row, not split by head (the raw government portal export shape) — so this comparison is on the combined total only; it can tell you the total disagrees, not which head.",
    "GSTR-2B is the statement that actually GATES which credit can currently be claimed (CGST Act Section 16(2)(aa) / Rule 36(4)) — a mismatch here is a direct, present-day eligibility question, not just a tracking discrepancy.",
    "The Summary sheet treats the LOWER of the two sides as currently supportable, and reports the gap separately, rather than assuming either side is correct.",
    "Not auto-applied — review each row before adjusting any claim.",
  ];

  const result = await writeReportSheet(context, "GST2B - Mismatch", explanation, headers, vendors.map(vendorRow), [0], rupeeColumns); // key: GSTIN
  const itemMeta = vendors.map((v, i) => ({
    rowSpanStart: i,
    amount: roundTo2(Math.abs(v.gstr2b.combinedTax - v.books.combinedTax)),
    reason: "2B and Books tax totals differ by more than the ₹" + comparisonSummary.tolerance + " tolerance for this GSTIN",
    category: "Mismatch",
    tier: 2,
  }));
  return attachTopIssueCandidates(result, "GST2B - Mismatch", itemMeta);
}

/* ============================================================
   Extra in Books / Extra in 2B / Possible Matches (invoice-level)
   ============================================================ */

const EXTRA_INVOICE_RUPEE_COLUMNS = [3, 4, 5, 6]; // Taxable Value, IGST, CGST, SGST

function extraInvoiceRow(r, headerRowIndex) {
  return [r.gstin, r.identifier, toAbsoluteExcelRow(headerRowIndex, r.rowIndex), r.taxableValue, r.igst, r.cgst, r.sgst];
}

async function writeExtraInBooksSheetGstr2b(context, invoiceLevelExtrasResult, sheetNames, booksHeaderRowIndex) {
  const headers = ["GSTIN", "Invoice/Voucher Number", "Row (in " + sheetNames.books + ")", "Taxable Value", "IGST", "CGST", "SGST"];
  const explanation = [
    "Invoice-level check: invoices present in '" + sheetNames.books + "' with no matching GSTIN + Invoice/Voucher Number in '" + sheetNames.gstr2b + "'.",
    "Unlike the equivalent GSTR-2A check, this is NOT a 'go check 2B' caveat — '" + sheetNames.gstr2b + "' IS the statement that gates current ITC eligibility (CGST Act Section 16(2)(aa) / Rule 36(4)). An invoice missing here means the credit is not currently supportable, full stop, until it appears in a future GSTR-2B.",
    "Matched at the INVOICE level, not by vendor alone — a vendor with some invoices matching '" + sheetNames.gstr2b + "' can still have other invoices genuinely missing.",
    "Not netted into the Summary sheet's supportable figure — review each row and follow up with the supplier before claiming.",
  ];

  let result;
  let itemMeta;
  if (!invoiceLevelExtrasResult.applicable) {
    result = await writeReportSheet(context, "GST2B - Extra in Books", explanation.concat(["Not applicable to this workbook: " + invoiceLevelExtrasResult.reason + "."]), headers, [], [0, 1], EXTRA_INVOICE_RUPEE_COLUMNS);
    itemMeta = [];
  } else {
    const rows = invoiceLevelExtrasResult.extraInBooks.map((r) => extraInvoiceRow(r, booksHeaderRowIndex));
    result = await writeReportSheet(context, "GST2B - Extra in Books", explanation, headers, rows, [0, 1], EXTRA_INVOICE_RUPEE_COLUMNS); // key: GSTIN + Invoice/Voucher Number
    itemMeta = invoiceLevelExtrasResult.extraInBooks.map((r, i) => ({
      rowSpanStart: i,
      amount: roundTo2(r.combinedTax),
      breakdown: buildTaxBreakdown(r.igst, r.cgst, r.sgst),
      reason: "Not currently supportable — not yet reflected in GSTR-2B",
      category: "Extra in Books",
      tier: 1, // more urgent than the 2A equivalent's tier 2 -- this is a CURRENT eligibility block, not a "go verify" prompt
    }));
  }
  return attachTopIssueCandidates(result, "GST2B - Extra in Books", itemMeta);
}

async function writeExtraIn2BSheet(context, invoiceLevelExtrasResult, sheetNames, gstr2bHeaderRowIndex) {
  const headers = ["GSTIN", "Invoice/Voucher Number", "Row (in " + sheetNames.gstr2b + ")", "Taxable Value", "IGST", "CGST", "SGST"];
  const explanation = [
    "Invoice-level check: invoices present in '" + sheetNames.gstr2b + "' with no matching GSTIN + Invoice/Voucher Number in '" + sheetNames.books + "'.",
    "This means '" + sheetNames.books + "' has no record of this invoice under that exact GSTIN + invoice number — it may not have been booked yet, may belong to a different GSTIN/invoice number by mistake, or may not actually be this taxpayer's purchase.",
    "Claiming credit the books don't independently support risks a later reversal (CGST Act Section 16).",
    "Not auto-applied — confirm this is genuinely the taxpayer's purchase and book it before claiming.",
  ];

  let result;
  let itemMeta;
  if (!invoiceLevelExtrasResult.applicable) {
    result = await writeReportSheet(context, "GST2B - Extra in 2B", explanation.concat(["Not applicable to this workbook: " + invoiceLevelExtrasResult.reason + "."]), headers, [], [0, 1], EXTRA_INVOICE_RUPEE_COLUMNS);
    itemMeta = [];
  } else {
    const rows = invoiceLevelExtrasResult.extraIn2B.map((r) => extraInvoiceRow(r, gstr2bHeaderRowIndex));
    result = await writeReportSheet(context, "GST2B - Extra in 2B", explanation, headers, rows, [0, 1], EXTRA_INVOICE_RUPEE_COLUMNS); // key: GSTIN + Invoice/Voucher Number
    itemMeta = invoiceLevelExtrasResult.extraIn2B.map((r, i) => ({
      rowSpanStart: i,
      amount: roundTo2(r.combinedTax),
      breakdown: buildTaxBreakdown(r.igst, r.cgst, r.sgst),
      reason: "In 2B but not booked — not yet recorded, or booked under a different GSTIN/invoice number",
      category: "Extra in 2B",
      tier: 2,
    }));
  }
  return attachTopIssueCandidates(result, "GST2B - Extra in 2B", itemMeta);
}

const POSSIBLE_MATCH_HEADERS_GSTR2B = [
  "GSTIN",
  "2B Identifier",
  "2B Row",
  "Books Identifier",
  "Books Row",
  "2B Taxable Value",
  "2B IGST",
  "2B CGST",
  "2B SGST",
  "Books Taxable Value",
  "Books IGST",
  "Books CGST",
  "Books SGST",
  "Reason",
];
const POSSIBLE_MATCH_RUPEE_COLUMNS_GSTR2B = [5, 6, 7, 8, 9, 10, 11, 12];

function possibleMatchRowGstr2b(m, gstr2bHeaderRowIndex, booksHeaderRowIndex) {
  return [
    m.gstin,
    m.gstr2bIdentifier,
    toAbsoluteExcelRow(gstr2bHeaderRowIndex, m.gstr2bRowIndex),
    m.booksIdentifier,
    toAbsoluteExcelRow(booksHeaderRowIndex, m.booksRowIndex),
    m.gstr2b.taxableValue,
    m.gstr2b.igst,
    m.gstr2b.cgst,
    m.gstr2b.sgst,
    m.books.taxableValue,
    m.books.igst,
    m.books.cgst,
    m.books.sgst,
    m.reason,
  ];
}

async function writePossibleMatchesSheetGstr2b(context, invoiceLevelExtrasResult, sheetNames, gstr2bHeaderRowIndex, booksHeaderRowIndex) {
  const explanation = [
    "Rows that could NOT be matched by invoice/voucher number at all but where the GSTIN, taxable value, and tax fields agree within ₹1, and both dates fall in the same calendar month.",
    "This is a LOW-CONFIDENCE, amount-based pairing — not a confirmed match. It is NOT counted in 'GST2B - Extra in 2B' or 'GST2B - Extra in Books', and NOT netted into the Summary sheet's supportable ITC figure either way.",
    "Only ever surfaced when the pairing is unambiguous — genuinely ambiguous cases are left as ordinary Extra rows instead of being guessed here.",
    "Not auto-applied — the reviewer decides whether this is genuinely the same invoice.",
  ];

  let result;
  let itemMeta;
  if (!invoiceLevelExtrasResult.applicable) {
    result = await writeReportSheet(context, "GST2B - Possible Matches", explanation.concat(["Not applicable to this workbook: " + invoiceLevelExtrasResult.reason + "."]), POSSIBLE_MATCH_HEADERS_GSTR2B, [], [0, 2, 4], POSSIBLE_MATCH_RUPEE_COLUMNS_GSTR2B);
    itemMeta = [];
  } else {
    const rows = invoiceLevelExtrasResult.possibleMatches.map((m) => possibleMatchRowGstr2b(m, gstr2bHeaderRowIndex, booksHeaderRowIndex));
    result = await writeReportSheet(context, "GST2B - Possible Matches", explanation, POSSIBLE_MATCH_HEADERS_GSTR2B, rows, [0, 2, 4], POSSIBLE_MATCH_RUPEE_COLUMNS_GSTR2B); // key: GSTIN + 2B Row + Books Row
    itemMeta = invoiceLevelExtrasResult.possibleMatches.map((m, i) => ({
      rowSpanStart: i,
      amount: roundTo2(m.gstr2b.combinedTax),
      breakdown: buildTaxBreakdown(m.gstr2b.igst, m.gstr2b.cgst, m.gstr2b.sgst),
      reason: "Possible match, needs review — " + m.reason,
      category: "Possible Match",
      tier: 3,
    }));
  }
  return attachTopIssueCandidates(result, "GST2B - Possible Matches", itemMeta);
}

/* ============================================================
   Wrong Head (single-sheet + cross-sheet)
   ============================================================ */

const CROSS_SHEET_WRONG_HEAD_MARKER_GSTR2B = "Cross-sheet check (2B vs Books, same invoice)";
const CROSS_SHEET_WRONG_HEAD_HEADERS_GSTR2B = ["GSTIN", "Invoice/Voucher Number", "2B Row", "Books Row", "2B Head", "Books Head", "Expected Head", "Incorrect Side", "2B IGST", "2B CGST", "2B SGST", "Books IGST", "Books CGST", "Books SGST"];
const CROSS_SHEET_WRONG_HEAD_RUPEE_COLUMNS_GSTR2B = [8, 9, 10, 11, 12, 13];

function formatIncorrectSideGstr2b(incorrectSide, sheetNames) {
  if (incorrectSide === "gstr2b") return sheetNames.gstr2b;
  if (incorrectSide === "books") return sheetNames.books;
  return "Undetermined";
}

function wrongHeadRowGstr2b(f, gstr2bHeaderRowIndex) {
  return [toAbsoluteExcelRow(gstr2bHeaderRowIndex, f.rowIndex), f.gstin, f.invoiceNumber, f.issue, f.expected, f.actual, f.supplierStateCode, f.placeOfSupplyStateCode, f.igst, f.cgst, f.sgst];
}

function crossSheetWrongHeadRowGstr2b(f, gstr2bHeaderRowIndex, booksHeaderRowIndex, sheetNames) {
  return [
    f.gstin,
    f.identifier,
    toAbsoluteExcelRow(gstr2bHeaderRowIndex, f.gstr2bRowIndex),
    toAbsoluteExcelRow(booksHeaderRowIndex, f.booksRowIndex),
    formatTaxHead(f.gstr2bHead),
    formatTaxHead(f.booksHead),
    f.expectedHead ? formatTaxHead(f.expectedHead) : "Undetermined",
    formatIncorrectSideGstr2b(f.incorrectSide, sheetNames),
    f.gstr2b.igst,
    f.gstr2b.cgst,
    f.gstr2b.sgst,
    f.books.igst,
    f.books.cgst,
    f.books.sgst,
  ];
}

// wrongHeadResult: wrong-head-detector-2b.js's output. crossSheetWrongHeadResult:
// cross-sheet-wrong-head-detector-2b.js's output. Both explicitly report
// applicable:false (not silently empty) for a combined-tax 2B sheet — see
// each detector's own docstring — this function just surfaces that reason
// in the explanation text rather than special-casing it further.
async function writeWrongHeadSheetGstr2b(context, wrongHeadResult, crossSheetWrongHeadResult, sheetNames, gstr2bHeaderRowIndex, booksHeaderRowIndex) {
  const headers = ["Row (in " + sheetNames.gstr2b + ")", "GSTIN", "Invoice Number", "Issue", "Expected Head", "Actual Head", "Supplier State", "Place of Supply State", "IGST", "CGST", "SGST"];
  const rupeeColumns = [8, 9, 10];
  const explanation = [
    "Single-sheet check: rows in '" + sheetNames.gstr2b + "' where the tax head charged (IGST vs CGST+SGST) doesn't match what the supplier's state and the invoice's Place of Supply require in law.",
    "Same state as Place of Supply -> CGST+SGST is required (IGST Act Section 8). Different state -> IGST is required (IGST Act Section 7).",
    "This does NOT change the amount of credit available — same rupees, wrong head — so it is reported here for correction, not subtracted anywhere in the Summary sheet.",
    "Only meaningful when '" + sheetNames.gstr2b + "' has split IGST/CGST/SGST — a raw government export reporting one combined Tax Amount has no per-head figure to judge a head from at all (see below if that's this workbook's shape).",
    "Not auto-applied — the correct filing/amendment is the user's call.",
  ];

  let result;
  let singleSheetItemMeta;
  if (!wrongHeadResult.applicable) {
    result = await writeReportSheet(context, "GST2B - Wrong Head", explanation.concat(["Not applicable to this workbook: " + wrongHeadResult.reason + "."]), headers, [], [0], rupeeColumns);
    singleSheetItemMeta = [];
  } else {
    const rows = wrongHeadResult.flagged.map((f) => wrongHeadRowGstr2b(f, gstr2bHeaderRowIndex));
    result = await writeReportSheet(context, "GST2B - Wrong Head", explanation, headers, rows, [0], rupeeColumns); // key: Row (source is always 2B)
    singleSheetItemMeta = wrongHeadResult.flagged.map((f, i) => ({
      rowSpanStart: i,
      amount: roundTo2(f.igst + f.cgst + f.sgst),
      breakdown: buildTaxBreakdown(f.igst, f.cgst, f.sgst),
      reason: "Charged " + formatTaxHead(f.actual) + ", should be " + formatTaxHead(f.expected) + " per Place of Supply",
      category: "Wrong Head",
      tier: 3,
    }));
  }
  const singleSheetResult = attachTopIssueCandidates(result, "GST2B - Wrong Head", singleSheetItemMeta);

  const crossSheetExplanation = [
    "Invoice-level check: matches the SAME invoice between '" + sheetNames.gstr2b + "' and '" + sheetNames.books + "' by GSTIN + Invoice/Voucher Number, and compares the tax head each side actually used for it.",
    "'Incorrect Side' is determined from '" + sheetNames.gstr2b + "'s own state data where resolvable; reported as 'Undetermined' rather than guessed when it can't be.",
    "This does NOT change the amount of credit available — not subtracted anywhere in the Summary sheet.",
    "Not auto-applied — the correct filing/amendment is the user's call.",
  ];

  let crossSheetRows = [];
  let crossSheetItemMeta = [];
  if (!crossSheetWrongHeadResult.applicable) {
    crossSheetExplanation.push("Not applicable to this workbook: " + crossSheetWrongHeadResult.reason + ".");
  } else {
    crossSheetRows = crossSheetWrongHeadResult.flagged.map((f) => crossSheetWrongHeadRowGstr2b(f, gstr2bHeaderRowIndex, booksHeaderRowIndex, sheetNames));
    crossSheetItemMeta = crossSheetWrongHeadResult.flagged.map((f, i) => ({
      rowSpanStart: i,
      amount: roundTo2(f.gstr2b.igst + f.gstr2b.cgst + f.gstr2b.sgst),
      breakdown: buildTaxBreakdown(f.gstr2b.igst, f.gstr2b.cgst, f.gstr2b.sgst),
      reason: "Invoice " + f.identifier + ": " + sheetNames.gstr2b + " shows " + formatTaxHead(f.gstr2bHead) + ", " + sheetNames.books + " shows " + formatTaxHead(f.booksHead) + " (" + formatIncorrectSideGstr2b(f.incorrectSide, sheetNames) + " incorrect)",
      category: "Wrong Head",
      tier: 3,
    }));
  }

  const { appendReportSectionWithReview } = require("./gst-report-writer.js");
  const crossSheetWriteResult = await appendReportSectionWithReview(context, "GST2B - Wrong Head", CROSS_SHEET_WRONG_HEAD_MARKER_GSTR2B, crossSheetExplanation, CROSS_SHEET_WRONG_HEAD_HEADERS_GSTR2B, crossSheetRows, [0, 1], CROSS_SHEET_WRONG_HEAD_RUPEE_COLUMNS_GSTR2B);
  const crossSheetTopIssues = attachTopIssueCandidates(crossSheetWriteResult, "GST2B - Wrong Head", crossSheetItemMeta);

  return {
    sheet: singleSheetResult.sheet,
    reappliedCount: singleSheetResult.reappliedCount + crossSheetTopIssues.reappliedCount,
    orphanedCount: singleSheetResult.orphanedCount + crossSheetTopIssues.orphanedCount,
    topIssueCandidates: singleSheetResult.topIssueCandidates.concat(crossSheetTopIssues.topIssueCandidates),
    crossSheetFlaggedCount: crossSheetWrongHeadResult.applicable ? crossSheetWrongHeadResult.flagged.length : 0,
  };
}

/* ============================================================
   Verification Flags (finding-verifier-2b.js + the reused generic verifiers)
   ============================================================ */

const VERIFICATION_FLAGS_HEADERS_GSTR2B = ["GSTIN", "Finding Type", "What Disagrees", "MENTOR's Proposed Value", "Independent Recheck Value"];
const VERIFICATION_FLAGS_RUPEE_COLUMNS_GSTR2B = [3, 4];
const VERIFICATION_FLAGS_KEY_COLUMNS_GSTR2B = [0, 1, 2];

const VERIFICATION_FIELD_LABELS_GSTR2B = {
  status: "Match Status",
  "gstr2b.taxableValue": "2B Taxable Value",
  "gstr2b.igst": "2B IGST",
  "gstr2b.cgst": "2B CGST",
  "gstr2b.sgst": "2B SGST",
  "gstr2b.combinedTax": "2B Combined Tax",
  "books.taxableValue": "Books Taxable Value",
  "books.igst": "Books IGST",
  "books.cgst": "Books CGST",
  "books.sgst": "Books SGST",
  missing_from_summary: "Vendor missing from the proposed summary entirely",
  dateSpreadDays: "Cluster Date Spread (days)",
  taxableValue: "Taxable Value",
  ratePercent: "Rate (%)",
  expectedTotalTax: "Expected Total Tax",
  actualTotalTax: "Actual Total Tax",
  difference: "Difference",
  missing_from_flagged: "Row exceeds tolerance but was never flagged",
  rowIndex: "Row Reference",
  expected: "Expected Tax Head",
  actual: "Actual Tax Head",
  supplierStateCode: "Supplier State Code",
  placeOfSupplyStateCode: "Place of Supply State Code",
  issue: "Issue Type",
  "gstr2b.gstin": "2B GSTIN",
  "books.gstin": "Books GSTIN",
  gstr2bHead: "2B Tax Head",
  booksHead: "Books Tax Head",
  expectedHead: "Expected Tax Head",
  incorrectSide: "Incorrect Side",
  isRcm: "Is RCM",
  source: "Match Source",
  "matchedCategory.id": "RCM Category",
  gstin: "GSTIN",
};

const VENDOR_MISMATCH_FINDING_TYPE_GSTR2B = "Vendor Mismatch";
const RATE_MISMATCH_FINDING_TYPE_PREFIX = "Rate Mismatch";
const WRONG_HEAD_FINDING_TYPE_GSTR2B = "Wrong Head (single-sheet)";
const CROSS_SHEET_WRONG_HEAD_FINDING_TYPE_GSTR2B = "Wrong Head (cross-sheet)";
const RCM_FINDING_TYPE_PREFIX = "RCM";

function verificationFlagRowsGstr2b(vendorVerification) {
  const rows = [];
  vendorVerification.results.forEach((r) => {
    if (r.status !== "disagreement") return;
    r.disagreements.forEach((d) => {
      if (d.field === "missing_from_summary") {
        rows.push([r.gstin, VENDOR_MISMATCH_FINDING_TYPE_GSTR2B, VERIFICATION_FIELD_LABELS_GSTR2B.missing_from_summary, "(not present in proposed summary)", "2B combined tax ₹" + roundTo2(d.recomputed.gstr2b.combinedTax) + ", Books combined tax ₹" + roundTo2(d.recomputed.books.combinedTax)]);
      } else {
        rows.push([r.gstin, VENDOR_MISMATCH_FINDING_TYPE_GSTR2B, VERIFICATION_FIELD_LABELS_GSTR2B[d.field] || d.field, d.proposed, d.recomputed]);
      }
    });
  });
  return rows;
}

function duplicateClusterVerificationFlagRows(duplicateVerification) {
  const rows = [];
  duplicateVerification.results.forEach((r) => {
    if (r.status !== "disagreement") return;
    const findingType = "Duplicate Cluster (" + r.sheetName + ")";
    r.disagreements.forEach((d) => rows.push([r.gstin, findingType, VERIFICATION_FIELD_LABELS_GSTR2B[d.field] || d.field, d.proposed, d.recomputed]));
  });
  return rows;
}

function rateMismatchVerificationFlagRows(rateMismatchVerification) {
  const rows = [];
  rateMismatchVerification.results.forEach((r) => {
    if (r.status !== "disagreement") return;
    const findingType = RATE_MISMATCH_FINDING_TYPE_PREFIX + " (" + r.sheetName + ")";
    const gstinLabel = r.gstin || "(row " + r.rowIndex + ")";
    r.disagreements.forEach((d) => {
      if (d.field === "missing_from_flagged") {
        rows.push([gstinLabel, findingType, VERIFICATION_FIELD_LABELS_GSTR2B.missing_from_flagged, "(not flagged)", "expected ₹" + d.recomputed.expectedTotalTax + ", actual ₹" + d.recomputed.actualTotalTax + ", diff ₹" + d.recomputed.difference]);
      } else {
        rows.push([gstinLabel, findingType, VERIFICATION_FIELD_LABELS_GSTR2B[d.field] || d.field, d.proposed, d.recomputed]);
      }
    });
  });
  return rows;
}

function wrongHeadVerificationFlagRows(wrongHeadVerification) {
  const rows = [];
  wrongHeadVerification.results.forEach((r) => {
    if (r.status !== "disagreement") return;
    const gstinLabel = r.gstin || "(row " + r.rowIndex + ")";
    r.disagreements.forEach((d) => {
      if (d.field === "missing_from_flagged") {
        rows.push([gstinLabel, WRONG_HEAD_FINDING_TYPE_GSTR2B, VERIFICATION_FIELD_LABELS_GSTR2B.missing_from_flagged, "(not flagged)", "issue " + d.recomputed.issue + ", expected " + d.recomputed.expected + ", actual " + d.recomputed.actual]);
      } else {
        rows.push([gstinLabel, WRONG_HEAD_FINDING_TYPE_GSTR2B, VERIFICATION_FIELD_LABELS_GSTR2B[d.field] || d.field, d.proposed, d.recomputed]);
      }
    });
  });
  return rows;
}

function crossSheetWrongHeadVerificationFlagRows(crossSheetWrongHeadVerification) {
  const rows = [];
  crossSheetWrongHeadVerification.results.forEach((r) => {
    if (r.status !== "disagreement") return;
    const gstinLabel = r.gstin || "(unknown GSTIN)";
    r.disagreements.forEach((d) => rows.push([gstinLabel, CROSS_SHEET_WRONG_HEAD_FINDING_TYPE_GSTR2B, VERIFICATION_FIELD_LABELS_GSTR2B[d.field] || d.field, d.proposed, d.recomputed]));
  });
  return rows;
}

function rcmVerificationFlagRows(rcmVerification) {
  const rows = [];
  rcmVerification.results.forEach((r) => {
    if (r.status !== "disagreement") return;
    const findingType = RCM_FINDING_TYPE_PREFIX + " (" + r.sheetName + ")";
    const gstinLabel = r.gstin || "(row " + r.rowIndex + ")";
    r.disagreements.forEach((d) => {
      if (d.field === "missing_from_flagged") {
        rows.push([gstinLabel, findingType, VERIFICATION_FIELD_LABELS_GSTR2B.missing_from_flagged, "(not flagged)", "source " + d.recomputed.source + (d.recomputed.matchedCategoryId ? ", category " + d.recomputed.matchedCategoryId : "")]);
      } else {
        rows.push([gstinLabel, findingType, VERIFICATION_FIELD_LABELS_GSTR2B[d.field] || d.field, d.proposed, d.recomputed]);
      }
    });
  });
  return rows;
}

async function writeVerificationFlagsSheetGstr2b(context, vendorVerification, duplicateVerification, rateMismatchVerification, wrongHeadVerification, crossSheetWrongHeadVerification, rcmVerification, sheetNames) {
  const explanation = [
    "Independent, deterministic re-check of findings elsewhere in this workbook (see finding-verifier-2b.js) — every figure here is recomputed straight from the raw '" + sheetNames.gstr2b + "'/'" + sheetNames.books + "' rows, using separately written calculations, not by re-running the same detection code.",
    "This sheet should normally be EMPTY. A row here means MENTOR's own proposal and its independent recheck disagree on a fact that should be unambiguous — investigate before trusting either side.",
    "Not auto-resolved — MENTOR does not decide which side is right.",
  ];
  const rows = verificationFlagRowsGstr2b(vendorVerification)
    .concat(duplicateClusterVerificationFlagRows(duplicateVerification))
    .concat(rateMismatchVerificationFlagRows(rateMismatchVerification))
    .concat(wrongHeadVerificationFlagRows(wrongHeadVerification))
    .concat(crossSheetWrongHeadVerificationFlagRows(crossSheetWrongHeadVerification))
    .concat(rcmVerificationFlagRows(rcmVerification));
  const result = await writeReportSheet(context, "GST2B - Verification Flags", explanation, VERIFICATION_FLAGS_HEADERS_GSTR2B, rows, VERIFICATION_FLAGS_KEY_COLUMNS_GSTR2B, VERIFICATION_FLAGS_RUPEE_COLUMNS_GSTR2B);
  return attachTopIssueCandidates(result, "GST2B - Verification Flags", []);
}

/* ============================================================
   Summary sheet
   ============================================================ */

async function writeSummarySheetGstr2b(context, summary, sheetNames, materialityThreshold, classificationNote) {
  const sheet = await getOrCreateCleanSheet(context, "GST2B - Summary");
  const splitTax = summary.taxComparisonMode === "split";

  const rows = [
    ["GSTR-2B vs Books — ITC Reconciliation Summary", ""],
    ["2B sheet", sheetNames.gstr2b],
    ["Books sheet", sheetNames.books],
    ["2B tax comparison mode", splitTax ? "Split (IGST/CGST/SGST reported separately)" : "Combined (single Tax Amount column — raw government export shape)"],
    ["Tolerance applied to tax-field matching", "₹" + summary.tolerance],
    ["", ""],
    ["Vendor match status (Step 1)", ""],
    ["  Matched", summary.vendorCounts.matched],
    ["  Discrepancy (Mismatch)", summary.vendorCounts.discrepancy],
    ["  Missing in Books (Extra in 2B)", summary.vendorCounts.missing_in_books],
    ["  Missing in 2B (Extra in Books)", summary.vendorCounts.missing_in_gstr2b],
    ["  Total GSTINs", summary.totalGstins],
    ["", ""],
    ["Tax figures (combined total — IGST + CGST + SGST, or the raw combined Tax Amount)", ""],
    ["Total tax per 2B", summary.totalTaxPer2B],
    ["Total tax per Books", summary.totalTaxPerBooks],
    ["", ""],
    ["Provisionally supportable base", ""],
    ["  = per vendor, the LOWER of 2B and Books combined tax, summed", summary.provisionallySupportable],
    ["", ""],
    ["Less: Ineligible ITC (Section 17(5) matches, Step 2)", "-" + summary.lessIneligibleItc.amount + "  (" + summary.lessIneligibleItc.rowCount + " row(s) — see 'GST2B - Ineligible ITC')"],
    ["Less: Duplicate invoice over-claims (Books side, Step 2)", "-" + summary.lessDuplicateOverclaim.amount + "  (" + summary.lessDuplicateOverclaim.clusterCount + " cluster(s) — see 'GST2B - Duplicate Invoices')"],
    ["", ""],
    ["NET PROVISIONALLY ELIGIBLE ITC", summary.netProvisionallyEligible],
    ["", ""],
    ["Not netted above — needs investigation before any claim", ""],
    ["  Extra in 2B (not yet in Books)", summary.extraIn2B.amount + "  (" + summary.extraIn2B.count + " invoice(s) — see 'GST2B - Extra in 2B')"],
    ["  Extra in Books (not yet in 2B — NOT currently supportable)", summary.extraInBooks.amount + "  (" + summary.extraInBooks.count + " invoice(s) — see 'GST2B - Extra in Books')"],
    ["  Mismatch gap (2B vs Books, unresolved)", summary.mismatch.unsupportedAmount + "  (" + summary.mismatch.count + " vendor(s) — see 'GST2B - Mismatch')"],
    ["", ""],
    ["Informational only — not netted, doesn't change the ITC amount", ""],
    ["  Wrong Head rows (single-sheet check, correct head, same rupees)", summary.informational.wrongHeadRowCount + "  (see 'GST2B - Wrong Head')"],
    ["  Wrong Head rows (2B vs Books, same invoice, different head)", summary.informational.wrongHeadCrossSheetRowCount + "  (see 'GST2B - Wrong Head', second section)"],
    ["  RCM rows (self-assessed by recipient, separate mechanism)", summary.informational.rcmRowCount + " row(s), ₹" + summary.informational.rcmAmount + " total (see 'GST2B - RCM')"],
    ["  Possible matches (no invoice-number match found, amount+GSTIN only — needs review)", summary.informational.possibleMatchCount + " pair(s), ₹" + summary.informational.possibleMatchAmount + " total (see 'GST2B - Possible Matches')"],
    ["  Rate mismatch rows (taxable value x rate% vs actual tax, sanity-check backstop)", summary.informational.rateMismatchRowCount + " row(s), ₹" + summary.informational.rateMismatchAmount + " total (see 'GST2B - Rate Mismatch')"],
    ["", ""],
  ];

  rows.push(["Priority-1 threshold for RCM / Ineligible ITC (Top Issues ranking, sidebar)", materialityThreshold]);
  const materialityThresholdRowIndex = rows.length - 1;
  rows.push(["  Rule: " + MATERIALITY_PERCENT * 100 + "% of 'Total tax per 2B' (above) — items below this still appear in Top Issues, just not in the default top 5", ""]);
  rows.push(["", ""]);
  rows.push(["This is a PROPOSED reconciliation for review — nothing here has been filed, claimed, or reversed automatically. Every figure traces back to one of the sheets referenced above.", ""]);

  // Audit trail: the user picked this sheet's role via the ambiguous-role
  // prompt despite a structural signal pointing the other way (see
  // mentor-gst-role-interpretation-ui.js's contradiction sanity-check) and
  // chose to proceed anyway. Doesn't change any figure above — purely a
  // record that this classification was a human override, not an
  // auto-recognition, so a later reviewer isn't left to rediscover it.
  if (classificationNote) {
    rows.push(["", ""]);
    rows.push([
      "Classification note: '" + classificationNote.sheetName + "' was classified as " + ROLE_LABELS[classificationNote.chosenRole] + " by user override — " + classificationNote.note + ".",
      "",
    ]);
  }

  const range = sheet.getRangeByIndexes(0, 0, rows.length, 2);
  range.values = rows;
  applyRupeeNumberFormat(sheet, 14, 1, [1]); // Total tax per 2B
  applyRupeeNumberFormat(sheet, 15, 1, [1]); // Total tax per Books
  applyRupeeNumberFormat(sheet, 18, 1, [1]); // Provisionally supportable base
  applyRupeeNumberFormat(sheet, 23, 1, [1]); // NET PROVISIONALLY ELIGIBLE ITC
  applyRupeeNumberFormat(sheet, materialityThresholdRowIndex, 1, [1]);
  sheet.getRange("A1").format.font.bold = true;
  sheet.getRange("A1").format.font.size = 13;
  sheet.getRange("A7").format.font.bold = true;
  sheet.getRange("A14").format.font.bold = true;
  sheet.getRange("A18").format.font.bold = true;
  sheet.getRange("A24:B24").format.font.bold = true;
  sheet.getRange("A24:B24").format.fill.color = "#d4edda";
  sheet.getRange("A26").format.font.bold = true; // "Not netted above..."
  sheet.getRange("A31").format.font.bold = true; // "Informational only..."
  sheet.getUsedRange().format.autofitColumns();
  sheet.freezePanes.freezeRows(1);
  return sheet;
}

/* ============================================================
   Top-level orchestration
   ============================================================ */

// data: {
//   sheetNames: { gstr2b, books },
//   gstr2bHeaderRowIndex, booksHeaderRowIndex,
//   comparisonSummary, invoiceLevelExtrasResult, wrongHeadResult,
//   crossSheetWrongHeadResult, rcmBySource, itcBySource, dupBySource,
//   rateMismatchBySource,
//   vendorVerification, duplicateVerification, rateMismatchVerification,
//   wrongHeadVerification, crossSheetWrongHeadVerification, rcmVerification,
// }
async function writeGstReconciliationReportGstr2b(context, data) {
  const stepTwoTotals = buildStepTwoTotals(data.wrongHeadResult, data.crossSheetWrongHeadResult, data.rcmBySource, data.itcBySource, data.dupBySource, data.rateMismatchBySource);
  const summary = buildGstSummaryGstr2b(data.comparisonSummary, stepTwoTotals, data.invoiceLevelExtrasResult);
  const materialityThreshold = roundTo2(summary.totalTaxPer2B * MATERIALITY_PERCENT);

  const results = [
    await writeExtraInBooksSheetGstr2b(context, data.invoiceLevelExtrasResult, data.sheetNames, data.booksHeaderRowIndex),
    await writeExtraIn2BSheet(context, data.invoiceLevelExtrasResult, data.sheetNames, data.gstr2bHeaderRowIndex),
    await writePossibleMatchesSheetGstr2b(context, data.invoiceLevelExtrasResult, data.sheetNames, data.gstr2bHeaderRowIndex, data.booksHeaderRowIndex),
    await writeMismatchSheetGstr2b(context, data.comparisonSummary, data.sheetNames),
    await writeWrongHeadSheetGstr2b(context, data.wrongHeadResult, data.crossSheetWrongHeadResult, data.sheetNames, data.gstr2bHeaderRowIndex, data.booksHeaderRowIndex),
    await writeRcmSheet(context, data.rcmBySource, materialityThreshold, "GST2B - RCM"),
    await writeIneligibleItcSheet(context, data.itcBySource, materialityThreshold, "GST2B - Ineligible ITC"),
    await writeDuplicateInvoicesSheet(context, data.dupBySource, "GST2B - Duplicate Invoices"),
    await writeRateMismatchSheet(context, data.rateMismatchBySource || [], "GST2B - Rate Mismatch"),
    await writeVerificationFlagsSheetGstr2b(
      context,
      data.vendorVerification,
      data.duplicateVerification,
      data.rateMismatchVerification,
      data.wrongHeadVerification,
      data.crossSheetWrongHeadVerification,
      data.rcmVerification,
      data.sheetNames
    ),
  ];
  await writeSummarySheetGstr2b(context, summary, data.sheetNames, materialityThreshold, data.classificationNote);
  await context.sync();

  const reviewPreservation = results.reduce(
    (acc, r) => ({ reappliedCount: acc.reappliedCount + r.reappliedCount, orphanedCount: acc.orphanedCount + r.orphanedCount }),
    { reappliedCount: 0, orphanedCount: 0 }
  );
  const topIssues = results.flatMap((r) => r.topIssueCandidates).sort((a, b) => a.tier - b.tier || b.amount - a.amount);

  return { summary, reviewPreservation, topIssues, materialityThreshold };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    GST2B_REPORT_SHEET_NAMES,
    writeMismatchSheetGstr2b,
    writeExtraInBooksSheetGstr2b,
    writeExtraIn2BSheet,
    writePossibleMatchesSheetGstr2b,
    writeWrongHeadSheetGstr2b,
    writeVerificationFlagsSheetGstr2b,
    writeSummarySheetGstr2b,
    writeGstReconciliationReportGstr2b,
    // Exported for the "Row" column regression test (gst-report-writer-2b-
    // row-reference-test.js), same reasoning as gst-report-writer.js's own
    // equivalent exports — pure, no Excel dependency, the REAL production
    // row-builders, not a re-derived copy.
    vendorRowSplit,
    vendorRowCombined,
    possibleMatchRowGstr2b,
    wrongHeadRowGstr2b,
    crossSheetWrongHeadRowGstr2b,
  };
}
