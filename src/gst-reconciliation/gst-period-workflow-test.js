/*
 * gst-period-workflow-test.js
 * ---------------------------------
 * Proves computeGstPeriodReconciliation() correctly WIRES segmentation,
 * recognition, extraction, and rules together across a whole workbook —
 * not re-testing each piece's own internal correctness (that's already
 * covered by sheet-block-segmenter-test.js, gst-period-block-recognizer-
 * test.js, gst-period-column-extractor-test.js, gst-period-rules-test.js
 * individually), but proving the COMPOSITION itself: every block on every
 * sheet gets scanned, recognized blocks contribute findings, unrecognized
 * ones are visible in blockSummary without being guessed at, and an
 * unrelated sheet with no GSTR-1/3B/Books-shaped content produces nothing.
 *
 * Run against the REAL client file this whole workflow was built for
 * (GST_Reco_Sheeet_up_to_Dec.xlsx, gitignored, not committed) — the full
 * three-sheet workbook (OUTWARDS, INWARDS, Sheet1), checked end-to-end.
 *
 * Run with: node src/gst-reconciliation/gst-period-workflow-test.js
 */

const fs = require("fs");
const path = require("path");
const { computeGstPeriodReconciliation } = require("./gst-period-workflow.js");
const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");

const REAL_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runEmptyAndNoContentCases() {
  console.log("-- Empty/no-content edge cases --\n");

  const empty = computeGstPeriodReconciliation([]);
  assert(empty.hasContent === false && empty.periodFindings.length === 0 && empty.rcmFindings.length === 0, "an empty workbook produces hasContent: false and no findings, not an error");

  const noContent = computeGstPeriodReconciliation([{ name: "Sheet1", values: [["A", "B"], ["x", "y"]] }]);
  assert(noContent.hasContent === false, "a sheet with no GSTR-1/3B/Books-shaped block produces hasContent: false");
  assert(noContent.blockSummary.length === 1 && noContent.blockSummary[0].role === "unknown", "the sheet's own single block still shows up in blockSummary as 'unknown', not silently dropped");

  const undefinedSheets = computeGstPeriodReconciliation(undefined);
  assert(undefinedSheets.hasContent === false, "undefined sheets input is handled without throwing");

  console.log("");
}

function runRealWholeWorkbook() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping --\n");
    return;
  }

  console.log("-- Real client file: the full three-sheet workbook, scanned end-to-end --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const result = computeGstPeriodReconciliation(sheets);

  assert(result.hasContent === true, "the real workbook produces hasContent: true");
  assert(result.blockSummary.length === 7, "all 7 real blocks are found across OUTWARDS (3), INWARDS (3), and Sheet1 (1)");

  const outwardsBlocks = result.blockSummary.filter((b) => b.sheetName === "OUTWARDS");
  assert(outwardsBlocks.length === 3 && outwardsBlocks.every((b) => b.role === "comparison"), "all three OUTWARDS blocks are recognized as comparisons");
  assert(
    JSON.stringify(outwardsBlocks.map((b) => b.pairType)) === JSON.stringify(["gstr1_vs_gstr3b", "gstr1_vs_books", "gstr3b_vs_books"]),
    "OUTWARDS blocks are recognized as the correct, distinct pairType each"
  );

  const inwardsBlocks = result.blockSummary.filter((b) => b.sheetName === "INWARDS");
  assert(inwardsBlocks.filter((b) => b.role === "comparison").length === 2, "INWARDS has two comparison blocks (both GSTR-3B vs Books, the real file's own two coexisting/conflicting blocks)");
  assert(inwardsBlocks.filter((b) => b.role === "rcm").length === 1, "INWARDS has exactly one RCM block");

  const sheet1Block = result.blockSummary.find((b) => b.sheetName === "Sheet1");
  assert(sheet1Block.role === "unknown", "Sheet1 (the unrelated drill-down evidence ledger) is correctly 'unknown' -- not force-classified as a comparison or RCM block");

  assert(result.periodFindings.some((f) => f.kind === "timing_spillover" && JSON.stringify(f.months) === JSON.stringify(["Nov", "Dec"])), "the real Nov/Dec timing-spillover pair surfaces through the full pipeline, not just in isolation");
  assert(result.periodFindings.some((f) => f.kind === "period_difference" && f.month === "June"), "the real June credit-note difference surfaces through the full pipeline");
  assert(result.rcmFindings.length === 12, "all 12 real RCM months surface through the full pipeline");

  console.log("");
}

function run() {
  runEmptyAndNoContentCases();
  runRealWholeWorkbook();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-period-workflow checks passed.");
  }
}

run();
