/*
 * gst-load-bearing-column-check-test.js
 * ------------------------------------------
 * Run with: node src/gst-reconciliation/gst-load-bearing-column-check-test.js
 */

const { checkLoadBearingColumnSignal } = require("./gst-load-bearing-column-check.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runMissingColumn() {
  console.log("-- checkLoadBearingColumnSignal: taxableValue is null (zero candidates) --\n");

  const columns = { taxableValue: null };
  const result = checkLoadBearingColumnSignal(columns, [["header"], ["data"]], 0);
  assert(result !== null && result.signal === "missing_taxable_value_column", `fires when taxableValue was never resolved to any column (got ${JSON.stringify(result)})`);

  console.log("");
}

function runEmptyResolvedColumn() {
  console.log("-- checkLoadBearingColumnSignal: taxableValue resolved but data is blank --\n");

  const columns = { taxableValue: 2 };
  const values = [
    ["GSTIN", "Name", "Taxable Value"],
    ["29AAAPL2356Q1Z8", "Vendor A", ""],
    ["29AAAPL2356Q1Z8", "Vendor B", null],
    ["29AAAPL2356Q1Z8", "Vendor C", ""],
    ["29AAAPL2356Q1Z8", "Vendor D", 5000], // one real value out of 4 data rows = 75% blank, below the 95% bar
  ];
  const belowThreshold = checkLoadBearingColumnSignal(columns, values, 0);
  assert(belowThreshold === null, "75% blank does not fire — below the 95% threshold, could be legitimately sparse real data");

  const mostlyBlankValues = values.map((r) => r); // reuse shape, but make it 19/20 blank below
  const nineteenBlankOneReal = [values[0], ...Array(19).fill(["29AAAPL2356Q1Z8", "Vendor X", ""]), ["29AAAPL2356Q1Z8", "Vendor Y", 5000]];
  const aboveThreshold = checkLoadBearingColumnSignal(columns, nineteenBlankOneReal, 0);
  assert(aboveThreshold !== null && aboveThreshold.signal === "empty_taxable_value_column", `95% blank fires (got ${JSON.stringify(aboveThreshold)})`);

  console.log("");
}

function runRealColumnUnaffected() {
  console.log("-- checkLoadBearingColumnSignal: a genuinely populated column never fires --\n");

  const columns = { taxableValue: 2 };
  const values = [
    ["GSTIN", "Name", "Taxable Value"],
    ["29AAAPL2356Q1Z8", "Vendor A", 10000],
    ["29AAAPL2356Q1Z8", "Vendor B", 20000],
    ["29AAAPL2356Q1Z8", "Vendor C", 15000],
  ];
  const result = checkLoadBearingColumnSignal(columns, values, 0);
  assert(result === null, "a fully populated column never fires");

  console.log("");
}

function runNoDataRowsYet() {
  console.log("-- checkLoadBearingColumnSignal: header only, no data rows yet --\n");

  const columns = { taxableValue: 2 };
  const values = [["GSTIN", "Name", "Taxable Value"]];
  const result = checkLoadBearingColumnSignal(columns, values, 0);
  assert(result === null, "no data rows below the header is not this signal's concern (not a blank-data problem, just an empty sheet)");

  console.log("");
}

function run() {
  runMissingColumn();
  runEmptyResolvedColumn();
  runRealColumnUnaffected();
  runNoDataRowsYet();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-load-bearing-column-check checks passed.");
  }
}

run();
