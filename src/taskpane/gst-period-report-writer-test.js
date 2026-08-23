/*
 * gst-period-report-writer-test.js
 * --------------------------------------
 * Proves the PURE row-builder functions in gst-period-report-writer.js
 * (periodDifferenceRow, spilloverRow, rcmLiabilityRow) turn a
 * gst-period-rules.js finding into the exact row shape their sheet's
 * headers expect — no Excel dependency, matching this codebase's own
 * established convention (see gst-report-writer-row-reference-test.js)
 * that only the Excel.run-dependent sheet-writing itself goes untested
 * here and needs a live Excel session to verify.
 *
 * Built directly against REAL findings — buildPeriodFindings()/
 * buildRcmFindings() run on the real client file this whole workflow was
 * built for (GST_Reco_Sheeet_up_to_Dec.xlsx, gitignored, not committed) —
 * not hand-constructed finding objects, so a field-name drift between
 * gst-period-rules.js's actual output and what this file expects would
 * surface here, not just in a hand-written fixture that happens to match
 * by construction.
 *
 * Run with: node src/taskpane/gst-period-report-writer-test.js
 */

const fs = require("fs");
const path = require("path");
const {
  DIFFERENCES_EXPLANATION,
  DIFFERENCES_HEADERS,
  SPILLOVER_HEADERS,
  RCM_HEADERS,
  VERIFICATION_FLAGS_HEADERS,
  periodDifferenceRow,
  spilloverRow,
  rcmLiabilityRow,
  periodVerificationFlagRows,
  formatPeriodVerificationValue,
} = require("./gst-period-report-writer.js");
const { buildPeriodFindings, buildRcmFindings } = require("../gst-reconciliation/gst-period-rules.js");
const { computeGstPeriodReconciliation } = require("../gst-reconciliation/gst-period-workflow.js");
const { verifyGstPeriodReconciliation } = require("../gst-reconciliation/finding-verifier.js");
const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");
const { RECONCILIATION_REASONS } = require("../gst-reconciliation/reconciliation-reason-list.js");

const REAL_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runSyntheticRowShapes() {
  console.log("-- Row shape matches header column count and order, on hand-built findings covering every optional field --\n");

  const withRule88c = {
    pairLabel: "GSTR-1 vs GSTR-3B",
    taxHead: "CGST",
    month: "June",
    sideAValue: 1300000,
    sideBValue: 1000000,
    diff: 300000,
    citation: "some citation",
    rule88c: { triggered: true, excess: 300000, threshold: 100000 },
  };
  const rowWith = periodDifferenceRow(withRule88c);
  assert(rowWith.length === DIFFERENCES_HEADERS.length, "periodDifferenceRow produces exactly as many cells as DIFFERENCES_HEADERS has columns");
  assert(rowWith[0] === "GSTR-1 vs GSTR-3B" && rowWith[1] === "CGST" && rowWith[2] === "June", "Pair/Tax Head/Month land in the first three columns, matching DIFFERENCES_HEADERS' order");
  assert(rowWith[6].includes("Yes") && rowWith[6].includes("threshold"), "the Rule 88C column shows the excess/threshold detail when triggered");

  const withoutRule88c = { ...withRule88c, rule88c: undefined };
  const rowWithout = periodDifferenceRow(withoutRule88c);
  assert(rowWithout[6] === "", "the Rule 88C column is blank (not 'undefined' or 'null' as text) when the finding carries no rule88c annotation");

  const spillFinding = { pairLabel: "GSTR-3B vs Books", taxHead: "CGST", months: ["Nov", "Dec"], diffs: [-890692.92, 890690.09], net: -2.83, citation: "spillover citation" };
  const spillRowResult = spilloverRow(spillFinding);
  assert(spillRowResult.length === SPILLOVER_HEADERS.length, "spilloverRow produces exactly as many cells as SPILLOVER_HEADERS has columns");
  assert(spillRowResult[2] === "Nov" && spillRowResult[4] === "Dec", "Month A and Month B land in the correct columns, matching SPILLOVER_HEADERS' order");

  const rcmFinding = { month: "Sept", amount: 13555, tier: 1, citation: "rcm citation" };
  const rcmRowResult = rcmLiabilityRow(rcmFinding);
  assert(rcmRowResult.length === RCM_HEADERS.length, "rcmLiabilityRow produces exactly as many cells as RCM_HEADERS has columns");
  assert(rcmRowResult[2] === "Tier 1 (priority)", "the tier column is a readable label, not a bare number");

  console.log("");
}

function runRealFindings() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping --\n");
    return;
  }

  console.log("-- Real findings from GST_Reco_Sheeet_up_to_Dec.xlsx convert to well-formed rows --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const outwards = sheets.find((s) => s.name === "OUTWARDS");
  const inwards = sheets.find((s) => s.name === "INWARDS");

  // Every real finding this session's other test suites already proved
  // out, run through the actual row-builders (not a re-derived copy).
  const block1Periods = outwards.values.slice(2, 14).map((row) => ({ month: row[0], sideAValue: row[3], sideBValue: row[8] }));
  const block1Findings = buildPeriodFindings("gstr1_vs_gstr3b", "CGST", block1Periods);
  const differenceRows = block1Findings.filter((f) => f.kind === "period_difference").map(periodDifferenceRow);
  assert(differenceRows.length === 1, "the real June credit-note finding produces exactly one row");
  assert(differenceRows[0].every((cell) => cell !== undefined && cell !== null), "no cell in the real row is undefined/null -- every field the finding is supposed to carry is actually populated");
  assert(typeof differenceRows[0][3] === "number" && typeof differenceRows[0][4] === "number", "Side A and Side B are real numbers, not strings, so applyRupeeNumberFormat's target columns actually hold numeric values");

  const inwardsPeriods = inwards.values.slice(3, 15).map((row) => ({ month: row[1], sideAValue: row[3], sideBValue: row[7] }));
  const inwardsFindings = buildPeriodFindings("gstr3b_vs_books", "CGST", inwardsPeriods);
  const spilloverRows = inwardsFindings.filter((f) => f.kind === "timing_spillover").map(spilloverRow);
  assert(spilloverRows.length === 1, "the real Nov/Dec spillover pair produces exactly one row");
  assert(spilloverRows[0][2] === "Nov" && spilloverRows[0][4] === "Dec", "the real row correctly orders November before December");
  assert(Math.abs(spilloverRows[0][6]) < 3, "the real row's Net column reflects the actual near-zero combined difference");

  const rcmPeriods = inwards.values.slice(21, 33).map((row) => ({ month: row[1], amount: row[3] }));
  const rcmRows = buildRcmFindings(rcmPeriods).map(rcmLiabilityRow);
  assert(rcmRows.length === 12, "all 12 real RCM months produce a row each");
  assert(rcmRows.every((r) => typeof r[1] === "number"), "every real RCM row's Liability column is a real number");

  console.log("");
}

function runSharedReasonList() {
  console.log("-- Differences sheet explanation draws from the SAME shared reason list as the 2A-vs-Books explain panel --\n");

  const explanationText = DIFFERENCES_EXPLANATION.join(" ");
  Object.values(RECONCILIATION_REASONS).forEach((reason) => {
    assert(explanationText.includes(reason), `Differences sheet explanation includes the canonical reason verbatim: "${reason}"`);
  });

  console.log("");
}

function runVerificationFlagRowsSyntheticShapes() {
  console.log("-- Verification Flags row shapes (synthetic, planted disagreements) --\n");

  const periodFindingsVerification = {
    results: [
      {
        sheetName: "INWARDS",
        blockIndex: 0,
        pairType: "gstr3b_vs_books",
        taxHead: "CGST",
        findingKey: "diff::Feb",
        status: "disagreement",
        disagreements: [{ field: "diff", proposed: 9999, recomputed: 5000 }],
      },
      {
        sheetName: "INWARDS",
        blockIndex: 0,
        pairType: "gstr3b_vs_books",
        taxHead: "CGST",
        findingKey: "diff::Mar",
        status: "disagreement",
        disagreements: [{ field: "missing_from_findings", proposed: null, recomputed: { kind: "period_difference", month: "Mar", diff: 4200 } }],
      },
    ],
  };
  const rcmFindingsVerification = {
    results: [
      {
        sheetName: "INWARDS",
        blockIndex: 1,
        month: "Jan",
        status: "disagreement",
        disagreements: [{ field: "tier", proposed: 1, recomputed: 3 }],
      },
    ],
  };

  const rows = periodVerificationFlagRows(periodFindingsVerification, rcmFindingsVerification);
  assert(rows.length === 3, "one row per (result, disagreement) pair, flattened across both period and RCM verification");
  assert(rows.every((r) => r.length === VERIFICATION_FLAGS_HEADERS.length), "every row matches VERIFICATION_FLAGS_HEADERS' column count");

  const diffRow = rows.find((r) => r[4] === "Difference");
  assert(!!diffRow && diffRow[0] === "INWARDS" && diffRow[2] === "Period Comparison (gstr3b_vs_books)" && diffRow[5] === 9999 && diffRow[6] === 5000, "a corrupted-field row carries the sheet/finding-type/proposed/recomputed correctly");

  const missingRow = rows.find((r) => r[4] === "Should be flagged but is missing from the findings");
  assert(!!missingRow && String(missingRow[6]).indexOf("Mar") !== -1, "a missing_from_findings row's recomputed value is a readable summary of the missed finding, not a raw object dump");

  const tierRow = rows.find((r) => r[2] === "RCM");
  assert(!!tierRow && tierRow[3] === "Jan" && tierRow[5] === 1 && tierRow[6] === 3, "an RCM tier disagreement row is distinguished by Finding Type='RCM' and uses the month as its Reference");

  console.log("");
}

function runVerificationFlagRowsFormatting() {
  console.log("-- formatPeriodVerificationValue: readable summaries, not raw object dumps --\n");

  assert(formatPeriodVerificationValue(null) === "(none)", "null formats as '(none)'");
  assert(formatPeriodVerificationValue(42) === 42, "a plain number passes through unchanged");
  assert(formatPeriodVerificationValue(true) === true, "a plain boolean passes through unchanged");
  assert(formatPeriodVerificationValue({ kind: "period_difference", month: "Mar", diff: 4200 }).indexOf("Mar") !== -1, "a period_difference object summarizes its month");
  assert(formatPeriodVerificationValue({ kind: "timing_spillover", months: ["Nov", "Dec"], net: 3 }).indexOf("Nov/Dec") !== -1, "a timing_spillover object summarizes its month pair");
  assert(formatPeriodVerificationValue({ kind: "rcm_liability", month: "Jan", amount: 500, tier: 3 }).indexOf("tier 3") !== -1, "an rcm_liability object summarizes its tier");

  console.log("");
}

function runVerificationFlagRowsAgainstRealFile() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping Verification Flags real-file check --\n");
    return;
  }

  console.log("-- Verification Flags rows against the REAL client file: correctly EMPTY (zero real disagreements) --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const proposal = computeGstPeriodReconciliation(sheets);
  const verification = verifyGstPeriodReconciliation(proposal);

  const rows = periodVerificationFlagRows(verification.periodFindingsVerification, verification.rcmFindingsVerification);
  assert(rows.length === 0, "the real workbook's own findings are all independently verified as correct, so the report sheet's rows are correctly empty -- not a placeholder, an actual reflection of zero disagreements");

  console.log("");
}

function run() {
  runSyntheticRowShapes();
  runRealFindings();
  runSharedReasonList();
  runVerificationFlagRowsSyntheticShapes();
  runVerificationFlagRowsFormatting();
  runVerificationFlagRowsAgainstRealFile();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-period-report-writer checks passed.");
  }
}

run();
