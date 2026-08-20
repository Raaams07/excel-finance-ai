/*
 * sheet-block-segmenter-test.js
 * -----------------------------------
 * Proves segmentSheetIntoBlocks() finds table boundaries purely from
 * shape, with no assumption about how many tables live in a sheet or
 * where they sit:
 *   1. A normal single-table sheet degrades EXACTLY to today's
 *      findHeaderRowIndex() behavior -- one block, same header row. This
 *      is what proves the segmenter is a strict generalization, not a
 *      behavior change, for every sheet MENTOR already handles.
 *   2. A compound (multi-row) header -- a coarse group-label row directly
 *      above the real per-column header row -- is treated as ONE block's
 *      own header, not two separate blocks.
 *   3. Two tables stacked with NO blank row between one table's totals
 *      row and the next table's header row still split correctly.
 *   4. A stray header-shaped row with nothing real after it doesn't
 *      manufacture a phantom empty block.
 *   5. A large trailing blank tail (common in real used ranges) gets
 *      trimmed off the last block's end, not reported as part of it.
 *   6. Empty-sheet and no-header-anywhere edge cases.
 * Then repeats against the REAL client file this feature was built for
 * (GST_Reco_Sheeet_up_to_Dec.xlsx, gitignored, not committed) -- OUTWARDS
 * and INWARDS both have several independently-headed tables stacked in
 * one sheet, no blank separators in places, and INWARDS specifically has
 * a standalone RCM block with only a single-row header and no comparison
 * pair. Sheet1 is a genuine single-table sheet, proving the graceful-
 * degradation path also holds on the real file, not just synthetic data.
 *
 * All synthetic data is made-up, constructed to exercise the boundary
 * rules -- not sourced from any real company or real client file.
 *
 * Run with: node src/sheet-classifier/sheet-block-segmenter-test.js
 */

const fs = require("fs");
const path = require("path");
const { segmentSheetIntoBlocks, MAX_HEADER_RUN_LENGTH } = require("./sheet-block-segmenter.js");
const { findHeaderRowIndex } = require("./signal-extractor.js");
const { readWorkbookSheets } = require("./xlsx-test-helper.js");

const REAL_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runSingleTableGracefulDegradation() {
  console.log("-- A normal single-table sheet degrades exactly to today's findHeaderRowIndex() behavior --\n");

  const values = [
    ["GSTIN", "Taxable Value", "CGST", "SGST"],
    ["29AAAPL2356Q1Z8", 10000, 900, 900],
    ["29AAAPM5678R1Z2", 20000, 1800, 1800],
    ["29AAAPN9012S1Z9", 15000, 1350, 1350],
  ];

  const blocks = segmentSheetIntoBlocks(values);
  assert(blocks.length === 1, "exactly one block for a single-table sheet");
  assert(blocks[0].startRow === 0 && blocks[0].endRow === values.length - 1, "the single block spans the whole sheet");
  assert(blocks[0].headerRowIndices.length === 1 && blocks[0].headerRowIndices[0] === findHeaderRowIndex(values), "the block's header row matches findHeaderRowIndex()'s own result exactly");

  console.log("");
}

function runCompoundHeaderMerging() {
  console.log("-- A group-label row directly above the real column-header row is ONE block's header, not two blocks --\n");

  const values = [
    ["GSTR 1", "", "", "GSTR 3B", "", ""],
    ["Month", "Taxable Value", "IGST", "Taxable Value", "IGST", ""],
    ["April", 21708730.75, 507366.9, 21708730.75, 507366.9, ""],
    ["May", 7704421, 0, 7704427.34, 0, ""],
  ];

  const blocks = segmentSheetIntoBlocks(values);
  assert(blocks.length === 1, "the group-label row and the column-header row merge into a single block, not two");
  assert(JSON.stringify(blocks[0].headerRowIndices) === JSON.stringify([0, 1]), "both header-shaped rows are reported as this one block's header run, in order");
  assert(blocks[0].endRow === 3, "the block's data rows are correctly included after the compound header");

  console.log("");
}

function runNoBlankSeparatorBoundary() {
  console.log("-- Two tables stacked with NO blank row between one table's totals row and the next table's header -- still splits correctly --\n");

  const values = [
    ["Month", "IGST", "CGST"], // table 1 header
    ["April", 100, 50],
    ["May", 200, 60],
    ["", 300, 110], // totals row -- not header-shaped (mostly numeric)
    ["Month", "Books IGST", "Books CGST"], // table 2 header -- starts IMMEDIATELY, no blank row
    ["April", 100, 50],
    ["May", 200, 61],
  ];

  const blocks = segmentSheetIntoBlocks(values);
  assert(blocks.length === 2, "two tables detected even with zero blank rows between them");
  assert(blocks[0].startRow === 0 && blocks[0].endRow === 3, "block 1 correctly ends at its own totals row, not spilling into block 2");
  assert(blocks[1].startRow === 4 && blocks[1].endRow === 6, "block 2 correctly starts at its own header row, immediately after block 1's totals row");

  console.log("");
}

function runStrayAnnotationGuard() {
  console.log("-- A header-shaped row with nothing real after it doesn't manufacture a phantom empty block --\n");

  const values = [
    ["Month", "IGST", "CGST"],
    ["April", 100, 50],
    ["May", 200, 60],
    ["", "", ""],
    ["", "", ""],
    ["Leftover Note", "Draft", "Unused"], // header-shaped by pure row-shape, but nothing real follows it
    ["", "", ""],
    ["", "", ""],
    ["", "", ""],
    ["", "", ""],
    ["", "", ""],
  ];

  const blocks = segmentSheetIntoBlocks(values);
  assert(blocks.length === 1, "the stray trailing annotation is not reported as its own block");
  assert(blocks[0].endRow === 2, "the real block's end is trimmed to its actual last data row, not stretched toward the stray annotation");

  console.log("");
}

function runTextHeavyDataCappedNotSwallowed() {
  console.log("-- Data rows that happen to be mostly textual (a code/name/category-heavy table) don't swallow the whole table as 'header' --\n");

  // Every row here independently satisfies the same >=60%-textual shape
  // test a real header row does -- a known, inherited limitation of the
  // per-row heuristic (see signal-extractor.js's isHeaderShapedRow
  // docstring), not something specific to this module. Without
  // MAX_HEADER_RUN_LENGTH, an unbounded run would swallow all four rows as
  // "header", leaving zero data rows detected at all. This test proves the
  // cap bounds that failure -- NOT that it perfectly picks the one true
  // header row on data this textual; it's a defensive mitigation, not a
  // fix to the underlying per-row heuristic.
  const values = [
    ["SKU", "Item Name", "Category", "Note"],
    ["SKU-0001", "Widget", "Hardware", "In stock"],
    ["SKU-0002", "Gadget", "Hardware", "Backordered"],
    ["SKU-0003", "Gizmo", "Electronics", "Discontinued"],
  ];

  const blocks = segmentSheetIntoBlocks(values);
  assert(blocks.length === 1, "still reported as one block, not silently dropped");
  assert(blocks[0].headerRowIndices.length <= MAX_HEADER_RUN_LENGTH, "the header run never exceeds the cap, however textual the data is");
  assert(blocks[0].endRow === values.length - 1, "every row is still accounted for somewhere in the block's range -- nothing is silently lost");

  console.log("");
}

// The actual real-world failure class this whole redesign exists for: a
// wide, text-heavy invoice-level export (GSTIN, Trade/Legal Name, Invoice
// Number, Invoice Date, Place of Supply -- mostly text, a handful of
// numeric/date columns) where an OPTIONAL trailing column (a "possible
// duplicate GSTIN" flag, say) is populated on some rows and blank on
// others. A single row exposed the bug once (a genuine data row whose
// text ratio happened to tip past a fixed threshold purely because that
// one optional field was filled) -- this builds MANY rows, with the
// optional field on a deterministic-but-irregular subset (not literally
// Math.random(), so a failure is always reproducible), plus a second axis
// of variation this same investigation also turned up as a real hazard:
// invoice numbers that are sometimes purely numeric ("547") and sometimes
// not ("1253/21-22"), which changes classifyCell()'s per-cell type
// verdict for that column row to row on otherwise-identical data.
function buildRealisticInvoiceRows(rowCount) {
  const header = [
    "Month",
    "GSTIN of supplier",
    "Trade/Legal name of the Supplier",
    "Invoice number",
    "Invoice type",
    "Invoice Date",
    "Invoice Value",
    "Place of supply",
    "Taxable Value",
    "IGST",
    "CGST",
    "SGST",
    "Possible Duplicate GSTIN",
  ];
  const rows = [header];
  const vendors = ["36AAFCR7412P2ZV", "36ALCPA0487C1ZO", "36AAACS7062F1ZF", "36AAHCS2501C1ZW"];
  for (let i = 1; i <= rowCount; i++) {
    const taxableValue = 40000 + i * 137; // deterministic, spans into classifyCell's "plausible date serial" numeric range at some i
    const invoiceNumber = i % 4 === 0 ? String(500 + i) : "INV/" + (2100 + i) + "/" + i; // alternates purely-numeric vs not, same real hazard as "547" vs "1253/21-22"
    const row = [
      "June",
      vendors[i % vendors.length],
      "Vendor " + (i % vendors.length),
      invoiceNumber,
      "R",
      "0" + (1 + (i % 9)) + "-06-2026",
      taxableValue * 1.18,
      "Telangana",
      taxableValue,
      0,
      taxableValue * 0.09,
      taxableValue * 0.09,
    ];
    // Deterministic-but-irregular: on roughly a third of rows, not a clean
    // fixed period. A prime-modulus pattern avoids ever lining up with any
    // other cadence already in this data (e.g. the vendor rotation above).
    row.push(i % 7 === 0 || i % 11 === 0 ? vendors[i % vendors.length] : "");
    rows.push(row);
  }
  return rows;
}

function runManyInvoiceRowsWithIrregularBlankOptionalColumn() {
  console.log("-- Many invoice rows, an optional trailing column blank on an irregular subset -- the real failure class, stress-tested at scale, not just the one row that first exposed it --\n");

  for (const rowCount of [20, 100, 500]) {
    const values = buildRealisticInvoiceRows(rowCount);
    const blocks = segmentSheetIntoBlocks(values, { numberFormats: null });
    assert(blocks.length === 1, `${rowCount} rows: still exactly one block, not fragmented by the optional column's irregular blanks`);
    assert(blocks.length === 1 && blocks[0].headerRowIndices.length === 1 && blocks[0].headerRowIndices[0] === 0, `${rowCount} rows: the header is identified as row 0 only, matching findHeaderRowIndex()`);
    assert(blocks.length === 1 && blocks[0].endRow === values.length - 1, `${rowCount} rows: every data row is accounted for through the end of the table`);
  }

  console.log("");
}

function runTrailingBlankTrim() {
  console.log("-- A large trailing blank tail in the used range is trimmed off the last block's end --\n");

  const values = [["Month", "IGST", "CGST"], ["April", 100, 50], ["May", 200, 60]];
  for (let i = 0; i < 40; i++) values.push(["", "", ""]); // simulates a used-range tail with no real content

  const blocks = segmentSheetIntoBlocks(values);
  assert(blocks.length === 1, "still one block");
  assert(blocks[0].endRow === 2, "the block's end is trimmed to the last non-blank row, not the full 43-row used range");

  console.log("");
}

function runEmptyAndNoHeaderCases() {
  console.log("-- Empty sheet and no-header-anywhere edge cases --\n");

  assert(segmentSheetIntoBlocks([]).length === 0, "an empty values array returns zero blocks");
  assert(segmentSheetIntoBlocks(null).length === 0, "a null/undefined values array is handled without throwing");

  const allBlank = [["", "", ""], ["", "", ""]];
  assert(segmentSheetIntoBlocks(allBlank).length === 0, "a non-empty but entirely blank sheet returns zero blocks");

  // No row anywhere is header-shaped (every row is >= 60% numeric) -- pure
  // data, no identifiable header. Mirrors findHeaderRowIndex() returning
  // -1: one block, headerRowIndices: [], not zero blocks and not an error.
  const noHeaderShapedRow = [
    [100, 200, 300],
    [110, 210, 310],
    [120, 220, 320],
  ];
  const blocks = segmentSheetIntoBlocks(noHeaderShapedRow);
  assert(blocks.length === 1, "pure data with no identifiable header anywhere still returns exactly one block");
  assert(blocks[0].headerRowIndices.length === 0, "headerRowIndices is empty, mirroring findHeaderRowIndex()'s own -1 result for the same input");
  assert(blocks[0].startRow === 0 && blocks[0].endRow === noHeaderShapedRow.length - 1, "the single block still spans the whole sheet");

  console.log("");
}

function runRealGstReconFile() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file (GST Reco Sheeet up to Dec.xlsx) not present in this environment -- skipping real-file section --\n");
    return;
  }

  console.log("-- Real client file: OUTWARDS, INWARDS, Sheet1 (GST Reco Sheeet up to Dec.xlsx) --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const outwards = sheets.find((s) => s.name === "OUTWARDS");
  const inwards = sheets.find((s) => s.name === "INWARDS");
  const sheet1 = sheets.find((s) => s.name === "Sheet1");

  const outwardsBlocks = segmentSheetIntoBlocks(outwards.values);
  assert(outwardsBlocks.length === 3, "OUTWARDS: three stacked tables (GSTR-1 vs 3B, GSTR-1 vs Books, GSTR-3B vs Books) detected as three separate blocks");
  assert(JSON.stringify(outwardsBlocks.map((b) => [b.startRow, b.endRow])) === JSON.stringify([[0, 14], [18, 31], [34, 47]]), "OUTWARDS block boundaries match the sheet's actual layout exactly");
  assert(outwardsBlocks.every((b) => b.headerRowIndices.length === 2), "every OUTWARDS block correctly detects its own 2-row compound header (group label + column header)");

  const inwardsBlocks = segmentSheetIntoBlocks(inwards.values);
  assert(inwardsBlocks.length === 3, "INWARDS: GSTR-3B vs Books, standalone RCM, and a second GSTR-3B vs Books block detected as three separate blocks");
  assert(JSON.stringify(inwardsBlocks.map((b) => [b.startRow, b.endRow])) === JSON.stringify([[1, 19], [20, 34], [36, 48]]), "INWARDS block boundaries match the sheet's actual layout exactly");
  assert(inwardsBlocks[1].headerRowIndices.length === 1, "the standalone RCM block has only a single-row header (no group-label row above it), correctly detected as a distinct shape from the other two blocks");
  assert(inwardsBlocks[0].headerRowIndices.length === 2 && inwardsBlocks[2].headerRowIndices.length === 2, "the two GSTR-3B vs Books blocks both correctly detect their own 2-row compound header");

  const sheet1Blocks = segmentSheetIntoBlocks(sheet1.values);
  assert(sheet1Blocks.length === 1, "Sheet1 (the drill-down evidence ledger) is a genuine single-table sheet -- one block, same as any ordinary sheet");

  console.log("");
}

function run() {
  runSingleTableGracefulDegradation();
  runCompoundHeaderMerging();
  runNoBlankSeparatorBoundary();
  runStrayAnnotationGuard();
  runTextHeavyDataCappedNotSwallowed();
  runManyInvoiceRowsWithIrregularBlankOptionalColumn();
  runTrailingBlankTrim();
  runEmptyAndNoHeaderCases();
  runRealGstReconFile();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All sheet-block-segmenter checks passed.");
  }
}

run();
