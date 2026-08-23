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

  assert(
    result.periodFindings.every((f) => typeof f.sheetName === "string" && typeof f.blockIndex === "number"),
    "every period finding is tagged with the sheetName/blockIndex it came from -- needed to tell INWARDS's two coexisting GSTR-3B-vs-Books blocks apart"
  );
  assert(
    result.rcmFindings.every((f) => typeof f.sheetName === "string" && typeof f.blockIndex === "number"),
    "every RCM finding is likewise tagged with its originating block"
  );

  const inwardsComparisonBlockIndices = new Set(inwardsBlocks.filter((b) => b.role === "comparison").map((b) => b.blockIndex));
  const inwardsGstr3bVsBooksFindingBlockIndices = new Set(
    result.periodFindings.filter((f) => f.sheetName === "INWARDS" && f.pairType === "gstr3b_vs_books").map((f) => f.blockIndex)
  );
  assert(
    inwardsGstr3bVsBooksFindingBlockIndices.size === 2 && [...inwardsGstr3bVsBooksFindingBlockIndices].every((i) => inwardsComparisonBlockIndices.has(i)),
    "findings from INWARDS's two coexisting GSTR-3B-vs-Books blocks carry their own distinct blockIndex, not collapsed into one"
  );

  assert(Array.isArray(result.periodSeriesByBlock) && result.periodSeriesByBlock.length > 0, "periodSeriesByBlock exposes the raw per-block series");
  const outwardsGstr1Vs3bSeries = result.periodSeriesByBlock.find((s) => s.sheetName === "OUTWARDS" && s.pairType === "gstr1_vs_gstr3b" && s.taxHead === "CGST");
  assert(!!outwardsGstr1Vs3bSeries && Array.isArray(outwardsGstr1Vs3bSeries.periods) && outwardsGstr1Vs3bSeries.periods.length === 12, "a real comparison series (OUTWARDS GSTR-1-vs-GSTR-3B CGST) carries all 12 months' raw sideA/sideB values, not just the flagged ones");
  const juneEntry = outwardsGstr1Vs3bSeries.periods.find((p) => p.month === "June");
  assert(!!juneEntry && typeof juneEntry.sideAValue === "number" && typeof juneEntry.sideBValue === "number", "each period entry carries real numeric sideAValue/sideBValue");

  const inwardsRcmSeries = result.periodSeriesByBlock.find((s) => s.sheetName === "INWARDS" && s.kind === "rcm");
  assert(!!inwardsRcmSeries && inwardsRcmSeries.periods.length === 12, "the real RCM series' raw periods (all 12 months) are exposed too");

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
