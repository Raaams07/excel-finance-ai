/*
 * gst-period-block-recognizer.js
 * -----------------------------------
 * Identifies which GSTR-1/3B/Books pair (or the standalone RCM sub-
 * reconciliation) a sheet-block-segmenter.js block actually IS — by
 * reading the block's own header text and column shape, never by which
 * sheet it's in, the sheet's name, or the block's position in the file.
 * This is the content-based classification step
 * sheet-block-segmenter.js's own docstring explicitly reserves for "a
 * separate, later layer" — see that file for why baking any of this into
 * the segmenter itself would reintroduce the exact layout dependency this
 * whole feature exists to remove.
 *
 * HOW: a block's header run (segmentSheetIntoBlocks()'s headerRowIndices)
 * is either one row (no group label — the RCM shape) or several. When
 * there's more than one, the LAST row is treated as the dense per-column
 * label row (Month/Taxable Value/IGST/...); every row ABOVE it is
 * searched for a coarse GROUP label ("GSTR 1", "GSTR 3B", "Books",
 * "Purchase Register", ...) — real files write this as a sparse row with
 * one label sitting above each side's own block of columns (see the real
 * motivating file's own OUTWARDS/INWARDS headers). Each recognized group
 * label marks the START of a column SEGMENT (that label's own side of the
 * comparison) running up to the next recognized label (or the row's end).
 *
 * Two DISTINCT sides recognized -> a genuine two-sided comparison; which
 * pair depends on WHICH two sides ({gstr1, gstr3b}, {gstr1, books}, or
 * {gstr3b, books}). Fewer than two -> not a comparison pair at all; only
 * classified as the standalone RCM block if an actual "RCM" tag is found
 * on a majority of the block's own data rows (never assumed just because
 * no comparison pair was found — an unrelated single-sided block should
 * come back "unknown", not get force-fit into RCM).
 *
 * Label matching is deliberately tolerant of real-world spelling/spacing
 * variation (normalizeHeaderText() already collapses "GSTR  1", "GSTR-1",
 * "GSTR1" to the same normalized text) but still requires a REAL,
 * specific keyword match — "Diff"/"Difference"/"Remarks" group labels
 * (present in the real file, marking the sheet's own pre-computed
 * columns MENTOR never trusts anyway — see gst-period-reconciliation.js's
 * own docstring) correctly match none of the three known sides and are
 * silently excluded from segment recognition, not misread as a side.
 */

const { isBlankCell } = require("../sheet-classifier/signal-extractor.js");
const { normalizeHeaderText } = require("../sheet-classifier/structural-signature.js");

// -> "gstr1" | "gstr3b" | "books" | null
function classifySideLabel(rawLabel) {
  const normalized = normalizeHeaderText(rawLabel);
  if (!normalized) return null;

  // Substring checks, not word-boundary checks -- real headers write this
  // both spaced ("GSTR 3B") and unspaced ("GSTR3B"), and normalizeHeaderText()
  // only inserts spaces where the ORIGINAL text already had punctuation to
  // replace ("GSTR-3B" -> "gstr 3b"), not where two tokens were already
  // jammed together with no separator at all.
  const hasGstr = normalized.includes("gstr");
  if (hasGstr && normalized.includes("3b")) return "gstr3b";
  if (hasGstr) return "gstr1"; // a bare "GSTR" mention (no "3B") is GSTR-1, the outward-supply return

  if (normalized.includes("books")) return "books";
  if (normalized.includes("purchase")) return "books"; // "Purchase Register", "Purchase Reg", or any other abbreviation of the same term

  return null;
}

const PAIR_TYPE_BY_SIDE_PAIR = {
  "gstr1,gstr3b": "gstr1_vs_gstr3b",
  "books,gstr1": "gstr1_vs_books",
  "books,gstr3b": "gstr3b_vs_books",
};

// distinctSides: exactly 2 of "gstr1"/"gstr3b"/"books" -> a known
// pairType, or null if this specific combination isn't one MENTOR
// recognizes (e.g. some future/unexpected pairing).
function classifyPairType(distinctSides) {
  if (distinctSides.length !== 2) return null;
  const key = [...distinctSides].sort().join(",");
  return PAIR_TYPE_BY_SIDE_PAIR[key] || null;
}

// Every non-blank cell in a group-label row marks the start of a new
// column segment, running up to (but not including) the next non-blank
// cell, or the row's end. -> [{ startCol, endCol, rawLabel }, ...]
function findLabelSegments(row) {
  const nonBlankCols = [];
  for (let c = 0; c < row.length; c++) {
    if (!isBlankCell(row[c])) nonBlankCols.push(c);
  }
  return nonBlankCols.map((startCol, i) => ({
    startCol,
    endCol: i + 1 < nonBlankCols.length ? nonBlankCols[i + 1] - 1 : row.length - 1,
    rawLabel: row[startCol],
  }));
}

const RCM_TAG_ROW_FRACTION_THRESHOLD = 0.5; // a MAJORITY of the block's own data rows must carry the tag -- one stray cell elsewhere in the sheet must never falsely tag an unrelated block

function blockHasRcmTag(values, block) {
  const lastHeaderRow = block.headerRowIndices.length > 0 ? Math.max(...block.headerRowIndices) : block.startRow - 1;
  const dataStart = lastHeaderRow + 1;
  if (dataStart > block.endRow) return false;

  let taggedRows = 0;
  let totalRows = 0;
  for (let r = dataStart; r <= block.endRow; r++) {
    const row = values[r];
    if (!row.some((c) => !isBlankCell(c))) continue; // skip blank rows within the block's own range
    totalRows++;
    if (row.some((c) => typeof c === "string" && normalizeHeaderText(c) === "rcm")) taggedRows++;
  }
  return totalRows > 0 && taggedRows / totalRows >= RCM_TAG_ROW_FRACTION_THRESHOLD;
}

// values: the sheet's full raw values (0-indexed rows, matching the block's
// own row indices). block: one entry from segmentSheetIntoBlocks()'s output.
//
// -> { pairType: "gstr1_vs_gstr3b"|"gstr1_vs_books"|"gstr3b_vs_books", role: "comparison",
//      segments: [{ side, startCol, endCol }, ...], columnLabelRowIndex }
//  | { pairType: null, role: "rcm", columnLabelRowIndex }
//  | { pairType: null, role: "unknown", reason }
function recognizePeriodBlock(values, block) {
  if (block.headerRowIndices.length === 0) {
    return { pairType: null, role: "unknown", reason: "no identifiable header row" };
  }

  const columnLabelRowIndex = block.headerRowIndices[block.headerRowIndices.length - 1];
  const groupLabelRowIndices = block.headerRowIndices.slice(0, -1);

  let segments = [];
  for (const r of groupLabelRowIndices) {
    const rowSegments = findLabelSegments(values[r])
      .map((seg) => ({ ...seg, side: classifySideLabel(seg.rawLabel) }))
      .filter((seg) => seg.side !== null);
    segments = segments.concat(rowSegments);
  }

  const distinctSides = [...new Set(segments.map((s) => s.side))];
  if (distinctSides.length === 2) {
    const pairType = classifyPairType(distinctSides);
    if (pairType) {
      // Keep only the segments for the two recognized sides, in the
      // order they appear left-to-right -- a Diff/Remarks-style segment
      // (already excluded above) or a duplicate mention of the same side
      // is never included.
      const relevantSegments = segments.filter((s, i) => segments.findIndex((s2) => s2.side === s.side) === i);
      return { pairType, role: "comparison", segments: relevantSegments, columnLabelRowIndex };
    }
  }

  if (blockHasRcmTag(values, block)) {
    return { pairType: null, role: "rcm", columnLabelRowIndex };
  }

  return { pairType: null, role: "unknown", reason: distinctSides.length === 2 ? "two sides found but not a recognized pairing" : `${distinctSides.length} recognizable side(s) found, no RCM tag either` };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { recognizePeriodBlock, classifySideLabel, classifyPairType, findLabelSegments, blockHasRcmTag };
}
