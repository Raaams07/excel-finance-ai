/*
 * gst-period-column-extractor-test.js
 * -----------------------------------------
 * Proves extractPeriodsFromBlock()/extractRcmPeriodsFromBlock() pull the
 * right numbers out of a recognized block's own columns:
 *   1. Side A/B assignment follows CANONICAL_SIDE_ORDER (which segment is
 *      "A" vs "B"), not physical left-to-right column order -- this is
 *      load-bearing for gst-period-rules.js's directional Rule 88C check.
 *   2. A tax head only produces a periods array when BOTH sides have a
 *      column for it.
 *   3. A totals row (blank Month, or non-numeric side values) is
 *      correctly excluded without needing explicit "is this a totals
 *      row" detection.
 *   4. RCM extraction pulls month+amount from a single-sided block, with
 *      no comparison pair.
 * Then repeats against the REAL client file this was built for
 * (GST_Reco_Sheeet_up_to_Dec.xlsx, gitignored, not committed) — every
 * value checked against the EXACT real figures this session's other test
 * suites already independently confirmed (the Nov/Dec CGST swing, the
 * June credit-note miss, the real RCM series), so a mismatch here would
 * mean the extraction pipeline itself is wrong, not just a fixture that
 * happens to agree with itself.
 *
 * All synthetic data is made-up, constructed to exercise the extraction
 * rules — not sourced from any real company or real client file.
 *
 * Run with: node src/gst-reconciliation/gst-period-column-extractor-test.js
 */

const fs = require("fs");
const path = require("path");
const { extractPeriodsFromBlock, extractRcmPeriodsFromBlock } = require("./gst-period-column-extractor.js");
const { recognizePeriodBlock } = require("./gst-period-block-recognizer.js");
const { segmentSheetIntoBlocks } = require("../sheet-classifier/sheet-block-segmenter.js");
const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");

const REAL_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runSideAssignmentAndTaxHeadCoverage() {
  console.log("-- Side A/B assignment follows the pair type, not physical column order; only shared tax heads produce a series --\n");

  // Deliberately laid out with Books FIRST (left) and GSTR-1 SECOND
  // (right) -- the reverse of gst1_vs_books's canonical A=gstr1, B=books
  // order -- to prove sideA/sideB assignment isn't "whichever comes first
  // physically."
  const values = [
    ["Books", "", "", "GSTR-1", "", ""],
    ["Month", "CGST", "SGST", "Month", "CGST", "SGST"],
    ["April", 900, 900, "April", 1000, 1000],
    ["May", 1800, 1800, "May", 2000, 2000],
  ];
  const blocks = segmentSheetIntoBlocks(values);
  const recognized = recognizePeriodBlock(values, blocks[0]);
  assert(recognized.pairType === "gstr1_vs_books", "sanity check: recognized correctly despite Books appearing first");

  const periods = extractPeriodsFromBlock(values, blocks[0], recognized);
  assert(periods["CGST"][0].sideAValue === 1000 && periods["CGST"][0].sideBValue === 900, "sideA is GSTR-1's value (1000), sideB is Books' value (900) -- correct per CANONICAL_SIDE_ORDER, even though Books physically sits in the LEFT columns");

  // A tax head only one side reports.
  const oneSided = [
    ["GSTR-1", "", "", "GSTR 3B", "", ""],
    ["Month", "CGST", "Cess", "Month", "CGST", "SGST"],
    ["April", 900, 10, "April", 900, 900],
  ];
  const oneSidedBlocks = segmentSheetIntoBlocks(oneSided);
  const oneSidedRecognized = recognizePeriodBlock(oneSided, oneSidedBlocks[0]);
  const oneSidedPeriods = extractPeriodsFromBlock(oneSided, oneSidedBlocks[0], oneSidedRecognized);
  assert(Object.keys(oneSidedPeriods).includes("CGST"), "CGST (present on both sides) produces a periods array");
  assert(!Object.keys(oneSidedPeriods).includes("SGST"), "SGST (only on the GSTR-3B side) does NOT produce a periods array -- nothing to compare");

  console.log("");
}

function runTotalsRowExclusion() {
  console.log("-- A totals row is excluded without explicit detection, via the same 'must have a real month and two real numbers' filter --\n");

  const values = [
    ["GSTR-1", "", "", "GSTR 3B", "", ""],
    ["Month", "CGST", "SGST", "Month", "CGST", "SGST"],
    ["April", 900, 900, "April", 900, 900],
    ["May", 1800, 1800, "May", 1800, 1800],
    ["", "", "", "", 2700, 2700], // a totals row: blank Month, numeric totals only on one side
  ];
  const blocks = segmentSheetIntoBlocks(values);
  const recognized = recognizePeriodBlock(values, blocks[0]);
  const periods = extractPeriodsFromBlock(values, blocks[0], recognized);
  assert(periods["CGST"].length === 2, "only the two real months are extracted -- the totals row (blank Month) is excluded");

  console.log("");
}

function runRcmExtraction() {
  console.log("-- RCM: single-sided extraction, no comparison pair --\n");

  const values = [
    ["Month", "IGST", "CGST", "SGST"],
    ["RCM", "April", "", 2648, 2648],
  ];
  // Note: header row has no group label at all, matching the real RCM shape.
  const rcmValues = [
    ["Month", "CGST", "SGST"],
    ["April", 2648, 2648],
    ["May", 1163, 1163],
  ];
  const blocks = segmentSheetIntoBlocks(rcmValues);
  const recognized = { role: "rcm", pairType: null, columnLabelRowIndex: blocks[0].headerRowIndices[0] };
  const periods = extractRcmPeriodsFromBlock(rcmValues, blocks[0], recognized);
  assert(periods.length === 2, "both real months extracted");
  assert(periods[0].month === "April" && periods[0].amount === 2648, "month+amount correctly paired");

  console.log("");
}

function runRealGstReconFile() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping --\n");
    return;
  }

  console.log("-- Real client file: extracted values match this session's independently-confirmed real figures exactly --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const outwards = sheets.find((s) => s.name === "OUTWARDS");
  const inwards = sheets.find((s) => s.name === "INWARDS");

  const outwardsBlocks = segmentSheetIntoBlocks(outwards.values);
  const block0Recognized = recognizePeriodBlock(outwards.values, outwardsBlocks[0]);
  const block0Periods = extractPeriodsFromBlock(outwards.values, outwardsBlocks[0], block0Recognized);
  assert(
    JSON.stringify(Object.keys(block0Periods).sort()) === JSON.stringify(["CGST", "IGST", "Invoice Value", "SGST", "Taxable Value"].sort()),
    "OUTWARDS Block 0 (GSTR-1 vs GSTR-3B): all five real tax heads extracted"
  );
  assert(block0Periods["CGST"].length === 12, "12 real months extracted for CGST");
  const juneBlock0 = block0Periods["CGST"].find((p) => p.month === "June");
  assert(juneBlock0.sideAValue === 1382052.3 && juneBlock0.sideBValue === 1385697, "June's extracted CGST values match the exact real figures (GSTR-1: 1,382,052.30, GSTR-3B: 1,385,697)");

  const inwardsBlocks = segmentSheetIntoBlocks(inwards.values);
  const inBlock0Recognized = recognizePeriodBlock(inwards.values, inwardsBlocks[0]);
  const inBlock0Periods = extractPeriodsFromBlock(inwards.values, inwardsBlocks[0], inBlock0Recognized);
  const novExtracted = inBlock0Periods["CGST"].find((p) => p.month === "Nov");
  const decExtracted = inBlock0Periods["CGST"].find((p) => p.month === "Dec");
  assert(novExtracted.sideAValue === 3541034 && novExtracted.sideBValue === 4431726.92, "November's extracted CGST values match the exact real Nov/Dec-swing figures (GSTR-3B: 3,541,034, Books: 4,431,726.92)");
  assert(decExtracted.sideAValue === 4074040 && Math.abs(decExtracted.sideBValue - 3183349.91) < 0.01, "December's extracted CGST values match the exact real figures (GSTR-3B: 4,074,040, Books: 3,183,349.91)");

  const rcmBlockRecognized = recognizePeriodBlock(inwards.values, inwardsBlocks[1]);
  const rcmPeriods = extractRcmPeriodsFromBlock(inwards.values, inwardsBlocks[1], rcmBlockRecognized);
  assert(rcmPeriods.length === 12, "all 12 real RCM months extracted");
  const septRcm = rcmPeriods.find((p) => p.month === "Sept");
  assert(septRcm.amount === 13555, "September's extracted RCM amount matches the exact real figure (₹13,555, the largest real RCM month)");

  console.log("");
}

function run() {
  runSideAssignmentAndTaxHeadCoverage();
  runTotalsRowExclusion();
  runRcmExtraction();
  runRealGstReconFile();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-period-column-extractor checks passed.");
  }
}

run();
