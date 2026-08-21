/*
 * gst-report-writer-explain-reasons-test.js
 * ---------------------------------------------
 * Regression guard for the standardized "why might this differ" reason
 * list (reconciliation-reason-list.js): every explain*Row function that
 * cites possibleReasons must cite VERBATIM entries from the one shared
 * list, never its own one-off phrasing invented on the spot. This is the
 * property that actually enforces standardization going forward — a
 * future rule author who writes a new ad hoc reason string instead of
 * reusing RECONCILIATION_REASONS fails this test.
 *
 * Also proves each rule's subset makes sense: Mismatch (a full two-sided
 * amount comparison) cites all six; Extra in Books/2A (a presence gap,
 * not an amount gap) and Possible Match/Rate Mismatch (narrower,
 * already-partially-matched cases) cite smaller, rule-appropriate
 * subsets — not a blanket copy-paste of the same six everywhere, which
 * would be standardized in wording but not actually meaningful.
 *
 * Pure functions, no Excel dependency — same convention as gst-report-
 * writer-topissue-readback-test.js.
 *
 * Run with: node src/taskpane/gst-report-writer-explain-reasons-test.js
 */

const { explainVendorRow, explainExtraInvoiceRow, explainPossibleMatchRow, explainRateMismatchRow } = require("./gst-report-writer.js");
const { RECONCILIATION_REASONS } = require("../gst-reconciliation/reconciliation-reason-list.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

const CANONICAL_REASONS = Object.values(RECONCILIATION_REASONS);

function assertReasonsAreCanonical(possibleReasons, label) {
  const allCanonical = possibleReasons.every((r) => CANONICAL_REASONS.includes(r));
  assert(allCanonical, `${label}: every possibleReasons entry is a verbatim member of RECONCILIATION_REASONS, not a one-off phrase`);
}

function run() {
  console.log("-- Mismatch: full two-sided amount comparison cites the complete reason set --\n");
  const mismatchRow = ["27ABCDE1234F1Z5", 100000, 18000, 0, 0, 90000, 16000, 0, 0, 100, 0, 0];
  const mismatch = explainVendorRow(mismatchRow);
  assertReasonsAreCanonical(mismatch.possibleReasons, "Mismatch");
  assert(mismatch.possibleReasons.length === CANONICAL_REASONS.length, "Mismatch cites all six canonical reasons -- an unrestricted amount gap could plausibly come from any of them");
  console.log("");

  console.log("-- Extra in Books/2A: a presence gap, not an amount gap -- narrower subset --\n");
  const extraRow = ["27ABCDE1234F1Z5", "INV-100", 5, 10000, 1800, 0, 0, "", ""];
  const extraInBooks = explainExtraInvoiceRow(extraRow, "extraInBooks");
  const extraIn2A = explainExtraInvoiceRow(extraRow, "extraIn2A");
  assertReasonsAreCanonical(extraInBooks.possibleReasons, "Extra in Books");
  assertReasonsAreCanonical(extraIn2A.possibleReasons, "Extra in 2A");
  assert(extraInBooks.possibleReasons.length < CANONICAL_REASONS.length, "Extra in Books cites fewer than all six -- credit/debit-note and duplicate-entry don't explain a one-sided PRESENCE gap the way they explain an amount gap");
  assert(JSON.stringify(extraInBooks.possibleReasons) === JSON.stringify(extraIn2A.possibleReasons), "both directions (Extra in Books, Extra in 2A) cite the identical subset -- the underlying causes are symmetric");
  console.log("");

  console.log("-- Possible Match: amount/date already agree, only the identifier is in question --\n");
  const possibleMatchRow = ["27ABCDE1234F1Z5", "INV-1", 3, "PV-9", 7, 10000, 1800, 0, 0, 10000, 1800, 0, 0, "no invoice number match", "", ""];
  const possibleMatch = explainPossibleMatchRow(possibleMatchRow);
  assertReasonsAreCanonical(possibleMatch.possibleReasons, "Possible Match");
  assert(possibleMatch.possibleReasons.length === 2, "Possible Match cites only the two reasons that could explain a mismatched IDENTIFIER when amount/date already agree");
  console.log("");

  console.log("-- Rate Mismatch: single-sided sanity check, not a cross-sheet comparison --\n");
  const rateMismatchRow = ["2A", 5, "27ABCDE1234F1Z5", "INV-1", 10000, 18, 1800, 1700, 100, "", ""];
  const rateMismatch = explainRateMismatchRow(rateMismatchRow);
  assertReasonsAreCanonical(rateMismatch.possibleReasons, "Rate Mismatch");
  assert(rateMismatch.whichRuleFired.indexOf("possible wrong column pick") === -1, "the old ad hoc phrase is gone from whichRuleFired now that possibleReasons carries this consistently instead");
  console.log("");

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All explain-panel reason-list consistency checks passed.");
  }
}

run();
