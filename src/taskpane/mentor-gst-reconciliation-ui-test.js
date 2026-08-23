/*
 * mentor-gst-reconciliation-ui-test.js
 * -------------------------------------------
 * Unit tests for the Top Issues sidebar's grouping/search logic
 * (groupTopIssuesByCategory, mentorGstIssueMatchesSearch) in
 * mentor-gst-reconciliation-ui.js — pure functions, no Excel/DOM
 * dependency of their own, so testable directly. Requiring this file
 * needs the same window.localStorage shim gst-report-writer-row-
 * reference-test.js already established, since mentor-gst-reconciliation-
 * ui.js transitively requires mentor-sheet-memory-ui.js /
 * mentor-column-memory-ui.js, which construct a BrowserSheetMemoryStore
 * at module load time.
 *
 * Proves:
 *   1. Items are grouped by category, in MENTOR_GST_CATEGORY_ORDER, each
 *      category's own items sorted by amount descending -- not the old
 *      flat tier-then-amount order.
 *   2. NO CAP -- every item in a category is returned, however many there
 *      are (the earlier flat "top 5, then Show all" collapse doesn't
 *      exist in the grouped view at all).
 *   3. originalIndex on each grouped item points back to that item's
 *      position in the UNTOUCHED original flat array -- this is what
 *      keeps click-to-navigate (mentorGstSelectIssue(index)) correct once
 *      items are regrouped/resorted for display.
 *   4. Search matches by formatted amount, raw amount, reason text
 *      (where vendor/GSTIN names live), and sheet name -- case-
 *      insensitively -- and a category with zero matches after filtering
 *      doesn't appear in the output at all.
 *
 * Also proves buildGstReportWriterData() carries every field
 * writeGstReconciliationReport() (gst-report-writer.js) actually reads --
 * the regression guard for a real production bug: five separate commits
 * added six verification fields (vendorVerification,
 * duplicateVerification, rateMismatchVerification, wrongHeadVerification,
 * crossSheetWrongHeadVerification, rcmVerification) to
 * mentorComputeGstReconciliation()'s own return object and to
 * writeGstReconciliationReport()'s own reads, but the inline object
 * literal that used to sit at the ONE call site (inside Excel.run, so
 * untestable in isolation) was never updated to forward them --
 * writeVerificationFlagsSheet() got undefined for all six and crashed on
 * `.results` the first time a real user generated the review sheets.
 * Pulling that mapping into buildGstReportWriterData() makes the same
 * class of gap fail this test, not just surface live in front of a user.
 *
 * All data is synthetic/fictional, constructed to exercise the grouping
 * and search rules — not sourced from any real company or real client
 * file.
 *
 * Run with: node src/taskpane/mentor-gst-reconciliation-ui-test.js
 */

global.window = { localStorage: { getItem: () => null, setItem: () => {} } };

const { extractSheetSignals } = require("../sheet-classifier/signal-extractor.js");
const { recognizeGstRole } = require("../gst-reconciliation/gst-role-recognizer.js");
const {
  groupTopIssuesByCategory,
  mentorGstIssueMatchesSearch,
  MENTOR_GST_CATEGORY_ORDER,
  mentorGstIsCategoryExpanded,
  mentorGstBuildExportHtml,
  mentorGstBuildExportFilename,
  mentorComputeGstReconciliation,
  buildGstReportWriterData,
} = require("./mentor-gst-reconciliation-ui.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function makeIssue(overrides) {
  return Object.assign({ sheetName: "Books", rowIndex: 5, rowSpan: 1, amount: 1000, breakdown: null, reason: "Some finding", category: "Mismatch", tier: 2 }, overrides);
}

function runGroupingAndOrder() {
  console.log("-- Grouping: category order matches MENTOR_GST_CATEGORY_ORDER, amount descending within each category --\n");

  const topIssues = [
    makeIssue({ category: "Wrong Head", amount: 500, reason: "Wrong Head small" }),
    makeIssue({ category: "RCM", amount: 9000, reason: "RCM big" }),
    makeIssue({ category: "Wrong Head", amount: 5000, reason: "Wrong Head big" }),
    makeIssue({ category: "RCM", amount: 200, reason: "RCM small" }),
    makeIssue({ category: "Mismatch", amount: 3000, reason: "Mismatch mid" }),
  ];

  const grouped = groupTopIssuesByCategory(topIssues, "");
  assert(grouped.length === 3, "three distinct categories present in the input produce three groups");

  const categoryNames = grouped.map((g) => g.category);
  const expectedOrder = MENTOR_GST_CATEGORY_ORDER.filter((c) => categoryNames.includes(c));
  assert(JSON.stringify(categoryNames) === JSON.stringify(expectedOrder), "groups appear in MENTOR_GST_CATEGORY_ORDER's order (Mismatch, then Wrong Head, then RCM), not input order or a flat tier/amount order");

  const rcmGroup = grouped.find((g) => g.category === "RCM");
  assert(rcmGroup.items[0].amount === 9000 && rcmGroup.items[1].amount === 200, "within RCM, items are sorted by amount descending");

  const wrongHeadGroup = grouped.find((g) => g.category === "Wrong Head");
  assert(wrongHeadGroup.items[0].amount === 5000 && wrongHeadGroup.items[1].amount === 500, "within Wrong Head, items are sorted by amount descending too, independent of RCM's own ordering");

  console.log("");
}

function runNoCap() {
  console.log("-- No cap: every item in a category is returned, however many there are --\n");

  const manyItems = [];
  for (let i = 0; i < 25; i++) manyItems.push(makeIssue({ category: "Duplicate Invoices", amount: i * 100, reason: "Duplicate " + i }));

  const grouped = groupTopIssuesByCategory(manyItems, "");
  assert(grouped[0].items.length === 25, "all 25 items in a single large category are returned, no cap at 3, 5, or any other fixed number");

  console.log("");
}

function runOriginalIndexPreserved() {
  console.log("-- originalIndex: points back to the item's position in the UNTOUCHED original flat array --\n");

  const topIssues = [
    makeIssue({ category: "Wrong Head", amount: 100 }), // index 0
    makeIssue({ category: "RCM", amount: 9000 }), // index 1
    makeIssue({ category: "Wrong Head", amount: 500 }), // index 2
  ];

  const grouped = groupTopIssuesByCategory(topIssues, "");
  const wrongHeadGroup = grouped.find((g) => g.category === "Wrong Head");
  // Wrong Head's items get resorted (500 before 100), but originalIndex
  // must still point at each item's REAL position in the input array --
  // this is what mentorGstSelectIssue(index) looks up directly.
  assert(wrongHeadGroup.items[0].amount === 500 && wrongHeadGroup.items[0].originalIndex === 2, "the higher-amount Wrong Head item (now shown first) correctly reports originalIndex 2, its real position in the input");
  assert(wrongHeadGroup.items[1].amount === 100 && wrongHeadGroup.items[1].originalIndex === 0, "the lower-amount Wrong Head item (now shown second) correctly reports originalIndex 0");

  assert(topIssues.length === 3 && topIssues[0].amount === 100, "the original topIssues array itself is never mutated or reordered");

  console.log("");
}

function runSearchMatching() {
  console.log("-- Search: matches by formatted amount, raw amount, reason text (vendor names), and sheet name, case-insensitively --\n");

  const issue = makeIssue({ amount: 223020, breakdown: [{ label: "CGST", amount: 111510 }, { label: "SGST", amount: 111510 }], reason: "Ineligible ITC: Motor Vehicle Repairs (29AAAPL2356Q1Z8, Sharma Motors)", sheetName: "Books", category: "Ineligible ITC" });

  assert(mentorGstIssueMatchesSearch(issue, ""), "an empty search term matches everything");
  assert(mentorGstIssueMatchesSearch(issue, "223020"), "matches the raw unformatted amount");
  assert(mentorGstIssueMatchesSearch(issue, "1,11,510"), "matches a component INSIDE the formatted breakdown, not just the total");
  assert(mentorGstIssueMatchesSearch(issue, "sharma motors"), "matches a vendor name embedded in the reason text");
  assert(mentorGstIssueMatchesSearch(issue, "SHARMA"), "matching is case-insensitive");
  assert(mentorGstIssueMatchesSearch(issue, "books"), "matches the sheet name");
  assert(!mentorGstIssueMatchesSearch(issue, "totally unrelated term"), "an unrelated search term does not match");

  const topIssues = [makeIssue({ category: "RCM", amount: 100, reason: "Alpha Vendor" }), makeIssue({ category: "Wrong Head", amount: 200, reason: "Beta Vendor" })];
  const filtered = groupTopIssuesByCategory(topIssues, "alpha");
  assert(filtered.length === 1 && filtered[0].category === "RCM", "a category with zero matching items after filtering does not appear in the grouped output at all");

  console.log("");
}

function runCategoryExpansion() {
  console.log("-- Category expansion: manual toggle state, overridden by an active search --\n");

  const expanded = new Set(["RCM"]);
  assert(mentorGstIsCategoryExpanded("RCM", expanded, false) === true, "a category the user manually expanded stays expanded with no active search");
  assert(mentorGstIsCategoryExpanded("Mismatch", expanded, false) === false, "a category not in the manual set stays collapsed with no active search (collapsed by default)");
  assert(mentorGstIsCategoryExpanded("Mismatch", expanded, true) === true, "an active search force-expands a category even if the user never manually opened it");
  assert(mentorGstIsCategoryExpanded("RCM", new Set(), true) === true, "an active search keeps a category expanded even with an empty manual set");
  assert(mentorGstIsCategoryExpanded("Mismatch", new Set(), false) === false, "no active search and nothing manually expanded stays collapsed");

  console.log("");
}

function runVerificationDisagreementPriority() {
  console.log("-- Verification Disagreement: first in category order, always expanded, never collapsible --\n");

  assert(MENTOR_GST_CATEGORY_ORDER[0] === "Verification Disagreement", "Verification Disagreement sorts ahead of every business category -- it's a flag about MENTOR's own output, not a client-data finding");

  assert(mentorGstIsCategoryExpanded("Verification Disagreement", new Set(), false) === true, "Verification Disagreement is expanded even with nothing manually toggled and no active search");
  assert(mentorGstIsCategoryExpanded("Verification Disagreement", new Set(), true) === true, "still expanded with an active search too");

  const topIssues = [
    makeIssue({ category: "Mismatch", amount: 500 }),
    makeIssue({ category: "Verification Disagreement", amount: 1, reason: "Independent recheck disagrees on gstr2a.igst for GSTIN X" }),
  ];
  const grouped = groupTopIssuesByCategory(topIssues, "");
  assert(grouped[0].category === "Verification Disagreement", "in the actual grouped output, Verification Disagreement appears first even though its own amount (1) is far smaller than Mismatch's (500) -- category order wins over amount here, by design");

  console.log("");
}

function runExportFilenameBuilder() {
  console.log("-- Export filename: sanitized workbook name + date/time, safe for a real filesystem --\n");

  const generatedAt = new Date(2026, 7, 21, 14, 5); // 21 Aug 2026, 14:05 local
  const filename = mentorGstBuildExportFilename("GST_Reco_Sheeet_up_to_Dec.xlsx", generatedAt);
  assert(filename.startsWith("MENTOR-GST-Review-"), "filename starts with the MENTOR-GST-Review- prefix");
  assert(filename.indexOf(".xlsx") === -1, "the source workbook's own .xlsx extension is stripped, not carried into the .html filename");
  assert(filename.endsWith(".html"), "filename ends in .html");
  assert(filename.indexOf("2026-08-21") !== -1, "filename contains the generation date in YYYY-MM-DD form");
  assert(filename.indexOf("1405") !== -1, "filename contains the generation time");
  assert(!/[^a-zA-Z0-9-_.]/.test(filename), "filename contains only characters safe on both Windows and Mac filesystems");

  const messyName = mentorGstBuildExportFilename("Client's Books (Final)!.xlsx", generatedAt);
  assert(!/['"()!]/.test(messyName), "punctuation from a messy workbook name is stripped, not carried into the filename");

  const emptyName = mentorGstBuildExportFilename("", generatedAt);
  assert(emptyName.indexOf("workbook") !== -1, "an empty/missing workbook name falls back to a generic 'workbook' label instead of producing a broken filename");

  console.log("");
}

function runExportHtmlBuilder() {
  console.log("-- Export HTML: self-contained, unfiltered, static (non-interactive) document --\n");

  const topIssues = [
    makeIssue({ category: "RCM", amount: 9000, reason: "RCM big item", sheetName: "Books" }),
    makeIssue({ category: "Wrong Head", amount: 500, reason: "Wrong Head small item", sheetName: "2A" }),
  ];
  const generatedAt = new Date(2026, 7, 21, 14, 5);
  const html = mentorGstBuildExportHtml(topIssues, "GST_Reco_Sheeet_up_to_Dec.xlsx", generatedAt);

  assert(html.startsWith("<!doctype html>"), "produces a complete standalone HTML document, not a fragment");
  assert(html.indexOf("GST_Reco_Sheeet_up_to_Dec.xlsx") !== -1, "the workbook name appears in the document");
  assert(html.indexOf("21 August 2026") !== -1, "the generation date appears in the document, spelled out (not an ambiguous DD/MM numeric date)");
  assert(html.indexOf("RCM") !== -1 && html.indexOf("Wrong Head") !== -1, "both category headings appear");
  assert(html.indexOf("RCM big item") !== -1 && html.indexOf("Wrong Head small item") !== -1, "both item reasons appear");
  assert(html.indexOf("<style>") !== -1, "the document carries its own inline <style> block");
  assert(html.indexOf("fonts.googleapis.com") === -1, "no external Google Fonts CDN reference -- the exported file must render correctly fully offline");
  assert(html.indexOf("onclick='mentorGstSelectIssue") === -1 && html.indexOf('onclick="mentorGstSelectIssue') === -1, "no click-to-navigate handlers -- this is a frozen static snapshot, not a live view into the workbook");
  assert(/point-in-time snapshot/i.test(html), "carries a disclaimer that this is a point-in-time snapshot, not a filed/confirmed record");
  assert(html.indexOf("window.print()") !== -1, "includes a print-to-PDF trigger");

  // Search-state independence: building the export from the SAME topIssues
  // must always include every item, regardless of whatever search term the
  // live sidebar currently has typed in -- the export function itself never
  // even receives a search term parameter, which is the guarantee.
  const manyItems = [];
  for (let i = 0; i < 5; i++) manyItems.push(makeIssue({ category: "Duplicate Invoices", amount: i * 100, reason: "Duplicate item " + i }));
  const fullHtml = mentorGstBuildExportHtml(manyItems, "Books.xlsx", generatedAt);
  for (let i = 0; i < 5; i++) assert(fullHtml.indexOf("Duplicate item " + i) !== -1, "export includes item " + i + " even though no search/filter was ever applied to it");

  const emptyHtml = mentorGstBuildExportHtml([], "Books.xlsx", generatedAt);
  assert(/no issues were found/i.test(emptyHtml), "an empty issue list produces a document that says so, rather than an empty/broken-looking report");

  console.log("");
}

// GSTIN_A matches exactly across both sides; GSTIN_B has a real
// discrepancy -- just enough real content for mentorComputeGstReconciliation
// to run its full pipeline (Step 1 + every Step 2 detector) and produce a
// real, complete proposal object, the same shape a live scan builds.
const REPORT_DATA_GSTIN_A = "29AAAPL2356Q1Z8";
const REPORT_DATA_GSTIN_B = "27AAACT2727Q1ZW";

function buildReportWriterTestProposal() {
  const gstr2aValues = [
    ["GSTIN of Supplier", "Trade/Legal Name", "Invoice Number", "Invoice Date", "Invoice Value", "Taxable Value", "Rate", "Integrated Tax", "Central Tax", "State/UT Tax", "Place of Supply"],
    [REPORT_DATA_GSTIN_A, "Vendor A Pvt Ltd", "INV-001", "2026-05-01", 11800, 10000, 18, 0, 900, 900, "Karnataka"],
    [REPORT_DATA_GSTIN_B, "Vendor B Enterprises", "INV-002", "2026-05-03", 23600, 20000, 18, 3600, 0, 0, "Maharashtra"],
  ];
  const booksValues = [
    ["Date", "Particulars", "Voucher Number", "GSTIN", "Taxable Value", "IGST", "CGST", "SGST"],
    ["2026-05-01", "Vendor A Pvt Ltd", "PV-101", REPORT_DATA_GSTIN_A, 10000, 0, 900, 900],
    ["2026-05-03", "Vendor B Enterprises", "PV-102", REPORT_DATA_GSTIN_B, 20000, 3000, 0, 0], // deliberately understated vs 2A -- a real discrepancy
  ];

  const gstr2aSignals = extractSheetSignals("2A", gstr2aValues);
  const booksSignals = extractSheetSignals("Books", booksValues);
  const gstr2aRole = recognizeGstRole(gstr2aSignals, gstr2aValues, gstr2aSignals.headerRowIndex);
  const booksRole = recognizeGstRole(booksSignals, booksValues, booksSignals.headerRowIndex);

  const gstr2aSheet = { sheetName: "2A", result: { values: gstr2aValues, headerRowIndex: gstr2aSignals.headerRowIndex, columns: gstr2aRole.columns } };
  const booksSheet = { sheetName: "Books", result: { values: booksValues, headerRowIndex: booksSignals.headerRowIndex, columns: booksRole.columns } };

  return mentorComputeGstReconciliation(gstr2aSheet, booksSheet);
}

// Every field name gst-report-writer.js's writeGstReconciliationReport()
// is actually known to read via `data.X` -- see that function's own body.
// Kept as an explicit list here (not derived from buildGstReportWriterData
// itself) so this test can't trivially pass just by mirroring whatever
// buildGstReportWriterData happens to already do; it has to independently
// name the same fields the real consumer needs.
const GST_REPORT_WRITER_REQUIRED_FIELDS = [
  "sheetNames",
  "gstr2aHeaderRowIndex",
  "booksHeaderRowIndex",
  "comparisonSummary",
  "invoiceLevelExtrasResult",
  "wrongHeadResult",
  "crossSheetWrongHeadResult",
  "rcmBySource",
  "itcBySource",
  "dupBySource",
  "rateMismatchBySource",
  "vendorVerification",
  "duplicateVerification",
  "rateMismatchVerification",
  "wrongHeadVerification",
  "crossSheetWrongHeadVerification",
  "rcmVerification",
];

function runBuildGstReportWriterDataCompleteness() {
  console.log("-- buildGstReportWriterData: every field writeGstReconciliationReport needs is present, from a REAL proposal --\n");

  const proposal = buildReportWriterTestProposal();
  assert(proposal.vendorVerification && proposal.rcmVerification, "sanity check: the real proposal itself already carries the verification fields (mentorComputeGstReconciliation was never the bug)");

  const data = buildGstReportWriterData(proposal);
  GST_REPORT_WRITER_REQUIRED_FIELDS.forEach((field) => {
    assert(data[field] !== undefined, `buildGstReportWriterData includes '${field}', not undefined -- this exact gap (a field present on the proposal but never forwarded) caused the real "Cannot read properties of undefined (reading 'results')" crash`);
  });

  ["vendorVerification", "duplicateVerification", "rateMismatchVerification", "wrongHeadVerification", "crossSheetWrongHeadVerification", "rcmVerification"].forEach((field) => {
    assert(typeof data[field].results !== "undefined" && Array.isArray(data[field].results), `'${field}'.results is a real array (not undefined) -- the specific property writeVerificationFlagsSheet's row-builders read first and crashed on`);
  });

  console.log("");
}

function run() {
  runGroupingAndOrder();
  runNoCap();
  runOriginalIndexPreserved();
  runSearchMatching();
  runCategoryExpansion();
  runVerificationDisagreementPriority();
  runExportFilenameBuilder();
  runExportHtmlBuilder();
  runBuildGstReportWriterDataCompleteness();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All mentor-gst-reconciliation-ui (Top Issues grouping/search) checks passed.");
  }
}

run();
