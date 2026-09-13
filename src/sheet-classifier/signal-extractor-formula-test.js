/*
 * signal-extractor-formula-test.js
 * ------------------------------------
 * Covers extractSheetSignals()'s formula-detection signal
 * (isFormulaDriven / formulaCount per column) — added to distinguish a
 * computed "Difference"/"Variance" column from real raw source data, so
 * column-identification candidates can flag it rather than let a user
 * mistake it for real data (confirmed on a real client workbook where a
 * formula-driven "Difference" column was offered as a CGST candidate).
 *
 * Run with: node src/sheet-classifier/signal-extractor-formula-test.js
 */

const { extractSheetSignals } = require("./signal-extractor.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runFormulaDrivenColumnFlagged() {
  console.log("-- a predominantly-formula column is flagged isFormulaDriven --\n");

  const values = [
    ["GSTIN", "Books CGST", "Difference"],
    ["29AAAPL2356Q1Z8", 900, 0],
    ["29AAAPL2356Q1Z8", 850, 0],
    ["29AAAPL2356Q1Z8", 920, 0],
    ["29AAAPL2356Q1Z8", 900, 0],
  ];
  // Column 1 (Books CGST) is plain values; column 2 (Difference) is a
  // formula in every data row — the shape confirmed on the real file.
  const formulas = [
    [undefined, undefined, undefined],
    [undefined, undefined, "=B2-C2"],
    [undefined, undefined, "=B3-C3"],
    [undefined, undefined, "=B4-C4"],
    [undefined, undefined, "=B5-C5"],
  ];

  const signals = extractSheetSignals("Sheet1", values, { formulas });
  const booksCgstCol = signals.columns[1];
  const differenceCol = signals.columns[2];

  assert(differenceCol.isFormulaDriven === true, `formula column is flagged (formulaCount=${differenceCol.formulaCount})`);
  assert(booksCgstCol.isFormulaDriven === false, "a plain-value column is never flagged, even sitting right next to a formula column");

  console.log("");
}

function runMinorityFormulaNotFlagged() {
  console.log("-- a column with only incidental formula cells is NOT flagged --\n");

  const values = [
    ["GSTIN", "Amount"],
    ["29AAAPL2356Q1Z8", 900],
    ["29AAAPL2356Q1Z8", 850],
    ["29AAAPL2356Q1Z8", 920],
    ["29AAAPL2356Q1Z8", 900],
  ];
  // Only 1 of 4 data rows is a formula (a stray subtotal slipped into the
  // range) — substantially still a raw-value column.
  const formulas = [
    [undefined, undefined],
    [undefined, undefined],
    [undefined, undefined],
    [undefined, undefined],
    [undefined, "=SUM(B2:B4)"],
  ];

  const signals = extractSheetSignals("Sheet1", values, { formulas });
  assert(signals.columns[1].isFormulaDriven === false, "1 formula cell out of 4 data rows does not clear the majority threshold");

  console.log("");
}

function runNoFormulasProvidedIsSafe() {
  console.log("-- omitting formulas entirely never flags anything (backward compatible) --\n");

  const values = [
    ["GSTIN", "Amount"],
    ["29AAAPL2356Q1Z8", 900],
  ];
  const signals = extractSheetSignals("Sheet1", values, {});
  assert(signals.columns[1].isFormulaDriven === false, "no formulas grid provided -> isFormulaDriven stays false, never crashes");
  assert(signals.columns[1].formulaCount === 0, "formulaCount defaults to 0 when no formulas grid is provided");

  console.log("");
}

function run() {
  runFormulaDrivenColumnFlagged();
  runMinorityFormulaNotFlagged();
  runNoFormulasProvidedIsSafe();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All signal-extractor formula-detection checks passed.");
  }
}

run();
