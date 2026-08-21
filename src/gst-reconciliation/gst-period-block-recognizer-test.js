/*
 * gst-period-block-recognizer-test.js
 * -----------------------------------------
 * Proves recognizePeriodBlock() identifies a GSTR-1/3B/Books pair (or the
 * standalone RCM block) purely from a block's own header text and column
 * shape:
 *   1. Real-world spelling/spacing variation in the group-label text
 *      ("GSTR-1", "GSTR1", "GSTR  1", "Purchase Register") all resolve
 *      to the same side.
 *   2. "Diff"/"Difference"/"Remarks" group labels are correctly excluded
 *      from segment recognition, not misread as a third side.
 *   3. RCM is only recognized when an actual "RCM" tag is found on a
 *      majority of the block's own data rows -- never assumed just
 *      because no comparison pair was found.
 *   4. NAME/POSITION INDEPENDENCE: the exact same block content,
 *      relocated to a differently-named sheet at a different starting
 *      row, classifies identically -- proving this reads content, not
 *      sheet name or position. Same rigor pattern this codebase already
 *      applies to sheet-recognition-name-independence-test.js for the
 *      GSTR-2A-vs-Books workflow.
 * Then repeats against the REAL client file this was built for
 * (GST_Reco_Sheeet_up_to_Dec.xlsx, gitignored, not committed) -- all six
 * real blocks across OUTWARDS and INWARDS, including INWARDS' two
 * same-pairType GSTR-3B-vs-Books blocks (proving both are recognized
 * independently, neither mistaken for the other or for the RCM block
 * sitting between them) and the standalone RCM block itself.
 *
 * All synthetic data is made-up, constructed to exercise the recognition
 * rules -- not sourced from any real company or real client file.
 *
 * Run with: node src/gst-reconciliation/gst-period-block-recognizer-test.js
 */

const fs = require("fs");
const path = require("path");
const { recognizePeriodBlock, classifySideLabel } = require("./gst-period-block-recognizer.js");
const { segmentSheetIntoBlocks } = require("../sheet-classifier/sheet-block-segmenter.js");
const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");

const REAL_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runSideLabelVariation() {
  console.log("-- Real-world spelling/spacing variation resolves to the same side --\n");

  assert(classifySideLabel("GSTR 1") === "gstr1" && classifySideLabel("GSTR-1") === "gstr1" && classifySideLabel("GSTR1") === "gstr1" && classifySideLabel("GSTR  1") === "gstr1", "GSTR-1 variants all resolve to 'gstr1'");
  assert(classifySideLabel("GSTR 3B") === "gstr3b" && classifySideLabel("GSTR-3B") === "gstr3b" && classifySideLabel("gstr3b") === "gstr3b", "GSTR-3B variants all resolve to 'gstr3b' -- not confused with bare GSTR-1");
  assert(classifySideLabel("Books") === "books" && classifySideLabel("Purchase Register") === "books" && classifySideLabel("Purchase Reg") === "books", "Books / Purchase Register variants all resolve to 'books'");
  assert(classifySideLabel("Diff") === null && classifySideLabel("Difference") === null && classifySideLabel("Remarks") === null, "Diff/Difference/Remarks are correctly NOT recognized as a side");
  assert(classifySideLabel("") === null && classifySideLabel(null) === null, "blank/absent labels resolve to null, not a false match");

  console.log("");
}

function buildComparisonBlockValues(sideALabel, sideBLabel) {
  return [
    [sideALabel, "", "", "", "", sideBLabel, "", "", "", ""],
    ["Month", "Taxable Value", "IGST", "CGST", "SGST", "Month", "Taxable Value", "IGST", "CGST", "SGST"],
    ["April", 100000, 1000, 900, 900, "April", 100000, 1000, 900, 900],
    ["May", 200000, 2000, 1800, 1800, "May", 200000, 2000, 1800, 1800],
  ];
}

function runSyntheticComparisonBlocks() {
  console.log("-- Synthetic two-sided comparison blocks, each pairType --\n");

  const values1v3b = buildComparisonBlockValues("GSTR 1", "GSTR 3B");
  const blocks1v3b = segmentSheetIntoBlocks(values1v3b);
  const result1v3b = recognizePeriodBlock(values1v3b, blocks1v3b[0]);
  assert(result1v3b.pairType === "gstr1_vs_gstr3b" && result1v3b.role === "comparison", "GSTR 1 + GSTR 3B group labels -> gstr1_vs_gstr3b");

  const values1vBooks = buildComparisonBlockValues("GSTR-1", "Purchase Register");
  const blocks1vBooks = segmentSheetIntoBlocks(values1vBooks);
  const result1vBooks = recognizePeriodBlock(values1vBooks, blocks1vBooks[0]);
  assert(result1vBooks.pairType === "gstr1_vs_books" && result1vBooks.role === "comparison", "GSTR-1 + Purchase Register group labels -> gstr1_vs_books");

  const values3bvBooks = buildComparisonBlockValues("GSTR3B", "Books");
  const blocks3bvBooks = segmentSheetIntoBlocks(values3bvBooks);
  const result3bvBooks = recognizePeriodBlock(values3bvBooks, blocks3bvBooks[0]);
  assert(result3bvBooks.pairType === "gstr3b_vs_books" && result3bvBooks.role === "comparison", "GSTR3B + Books group labels -> gstr3b_vs_books");
  assert(
    JSON.stringify(result3bvBooks.segments.map((s) => s.side)) === JSON.stringify(["gstr3b", "books"]),
    "segments are reported in left-to-right column order, matching the actual layout"
  );

  console.log("");
}

function runRcmRecognition() {
  console.log("-- RCM: only recognized with an actual tag on a majority of data rows, never assumed by default --\n");

  const rcmValues = [
    ["Month", "IGST", "CGST", "SGST"],
    ["RCM", "April", 0, 2648],
    ["RCM", "May", 0, 1163],
    ["RCM", "June", 4953, 413],
  ];
  const rcmBlocks = segmentSheetIntoBlocks(rcmValues);
  const rcmResult = recognizePeriodBlock(rcmValues, rcmBlocks[0]);
  assert(rcmResult.role === "rcm" && rcmResult.pairType === null, "a single-sided block with a majority-tagged 'RCM' column is recognized as RCM");

  // A single-sided block that ISN'T RCM-tagged -- must come back
  // "unknown", not be force-classified as RCM just because it lacks a
  // comparison pair.
  const untaggedValues = [
    ["Month", "IGST", "CGST", "SGST"],
    ["April", 0, 2648, 2648],
    ["May", 0, 1163, 1163],
  ];
  const untaggedBlocks = segmentSheetIntoBlocks(untaggedValues);
  const untaggedResult = recognizePeriodBlock(untaggedValues, untaggedBlocks[0]);
  assert(untaggedResult.role === "unknown", "a single-sided block with no RCM tag and no recognized comparison pair is correctly 'unknown', not assumed to be RCM");

  console.log("");
}

function runNameAndPositionIndependence() {
  console.log("-- NAME/POSITION INDEPENDENCE: the same block content classifies identically wherever it sits --\n");

  const values = buildComparisonBlockValues("GSTR 3B", "Books");

  // Same content, but padded with 20 leading blank rows (relocating it to
  // a different starting position) and wrapped in a sheet whose "name"
  // (irrelevant here -- this module never receives a sheet name at all)
  // would suggest something completely different if it mattered.
  const relocated = [];
  for (let i = 0; i < 20; i++) relocated.push(["", "", "", "", "", "", "", "", "", ""]);
  relocated.push(...values);

  const originalBlocks = segmentSheetIntoBlocks(values);
  const relocatedBlocks = segmentSheetIntoBlocks(relocated);

  const originalResult = recognizePeriodBlock(values, originalBlocks[0]);
  const relocatedResult = recognizePeriodBlock(relocated, relocatedBlocks[0]);

  assert(originalResult.pairType === relocatedResult.pairType && originalResult.role === relocatedResult.role, "identical block content classifies identically regardless of its row position -- recognizePeriodBlock() never receives or uses a sheet name at all, only `values` and the block's own row/column indices");

  console.log("");
}

function runRealGstReconFile() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping --\n");
    return;
  }

  console.log("-- Real client file: all six blocks across OUTWARDS and INWARDS --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const outwards = sheets.find((s) => s.name === "OUTWARDS");
  const inwards = sheets.find((s) => s.name === "INWARDS");

  const outwardsBlocks = segmentSheetIntoBlocks(outwards.values);
  const outwardsResults = outwardsBlocks.map((b) => recognizePeriodBlock(outwards.values, b));
  assert(outwardsResults[0].pairType === "gstr1_vs_gstr3b", "OUTWARDS block 0 (rows 0-14) correctly recognized as GSTR-1 vs GSTR-3B, from its own header text alone");
  assert(outwardsResults[1].pairType === "gstr1_vs_books", "OUTWARDS block 1 (rows 18-31) correctly recognized as GSTR-1 vs Books");
  assert(outwardsResults[2].pairType === "gstr3b_vs_books", "OUTWARDS block 2 (rows 34-47) correctly recognized as GSTR-3B vs Books");

  const inwardsBlocks = segmentSheetIntoBlocks(inwards.values);
  const inwardsResults = inwardsBlocks.map((b) => recognizePeriodBlock(inwards.values, b));
  assert(inwardsResults[0].pairType === "gstr3b_vs_books", "INWARDS block 0 (rows 1-19) correctly recognized as GSTR-3B vs Books");
  assert(inwardsResults[1].role === "rcm" && inwardsResults[1].pairType === null, "INWARDS block 1 (rows 20-34, the standalone sub-block with no comparison pair) correctly recognized as RCM from its own 'RCM' tag");
  assert(inwardsResults[2].pairType === "gstr3b_vs_books", "INWARDS block 2 (rows 36-48, the SECOND, numerically-conflicting GSTR-3B-vs-Books block) is ALSO correctly recognized on its own content -- not confused with block 0, and not mistaken for the RCM block sitting between them");

  console.log("");
}

function run() {
  runSideLabelVariation();
  runSyntheticComparisonBlocks();
  runRcmRecognition();
  runNameAndPositionIndependence();
  runRealGstReconFile();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-period-block-recognizer checks passed.");
  }
}

run();
