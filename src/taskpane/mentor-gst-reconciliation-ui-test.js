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
 * All data is synthetic/fictional, constructed to exercise the grouping
 * and search rules — not sourced from any real company or real client
 * file.
 *
 * Run with: node src/taskpane/mentor-gst-reconciliation-ui-test.js
 */

global.window = { localStorage: { getItem: () => null, setItem: () => {} } };

const { groupTopIssuesByCategory, mentorGstIssueMatchesSearch, MENTOR_GST_CATEGORY_ORDER } = require("./mentor-gst-reconciliation-ui.js");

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

function run() {
  runGroupingAndOrder();
  runNoCap();
  runOriginalIndexPreserved();
  runSearchMatching();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All mentor-gst-reconciliation-ui (Top Issues grouping/search) checks passed.");
  }
}

run();
