/*
 * sheet-block-segmenter.js
 * ----------------------------
 * MENTOR "Data Understanding" — finds where each TABLE starts and ends
 * within a sheet's raw values, and nothing else.
 *
 * Every existing piece of MENTOR's sheet-understanding pipeline
 * (signal-extractor.js, structural-signature.js, classifier.js,
 * gst-role-recognizer.js) assumes one sheet == one table == one header
 * row. That held for every file seen so far, but a real client workbook
 * (GST_Reco_Sheeet_up_to_Dec.xlsx) has sheets where several independently-
 * headed tables are stacked in ONE sheet's used range — sometimes with no
 * blank row separating one table's totals row from the next table's
 * header row.
 *
 * This module does not assume that layout either. Different preparers
 * format workbooks differently: some stack everything in one sheet, some
 * split one table per sheet, some mix both. MENTOR can't hard-code a
 * layout convention, so this only ever answers one purely geometric
 * question — "where does each table start and end in THIS sheet's raw
 * values" — for however many tables (zero, one, or several) happen to be
 * there. It has NO notion of what a table's contents mean: not GSTR-1,
 * not RCM, not any GST-legal concept. That's a separate, later layer that
 * reads each table's own headers/columns once this module has told it
 * where the table's boundaries are (see this file's own docstring's final
 * paragraph for why that separation matters).
 *
 * ALGORITHM — CONTEXT, NOT ISOLATION
 * A row is never judged as a header by its own shape alone. A wide, text-
 * heavy real GSTR-2A export (GSTIN, Trade/Legal Name, Invoice Number,
 * Invoice Date, Place of Supply — mostly text, only 1-2 numeric columns)
 * has ordinary DATA rows that are individually just as "textual" as a real
 * header row. An isolated per-row text-ratio test cannot tell them apart,
 * and an earlier version of this module got exactly that wrong: a single
 * optional trailing flag column, populated on some invoice rows and blank
 * on others, was enough to flip a genuine data row's text ratio back and
 * forth across a fixed threshold, manufacturing phantom block boundaries
 * in the middle of one continuous table.
 *
 * The fix: a row only counts as a header candidate if it BREAKS the shape
 * of the rows that follow it, not merely if it looks textual. Concretely,
 * for each row that clears the cheap textual pre-filter
 * (isHeaderShapedRow(), reused from signal-extractor.js's own
 * findHeaderRowIndex() — mostly text, at least two filled cells), this
 * compares that row's per-column TYPE profile (classifyCell() — text /
 * numeric / date / blank, reused from signal-extractor.js) against the
 * MAJORITY type profile of a following window of rows. A genuine header
 * disagrees with that majority in most of its columns (its cells are
 * text; the data below is numeric/date in the same columns). A data row
 * that happens to be individually textual does NOT disagree — its type
 * profile IS the majority, because it's more of the same table.
 *
 * Blank cells are never counted as evidence either way — a data row
 * missing one optional field is not a "different shape" from a data row
 * that has it filled; both are simply absent from that column's
 * comparison. This is what specifically prevents the failure above: an
 * occasional blank in an otherwise-consistent table never looks like a
 * break.
 *
 * The comparison window is always the next FEW actual non-blank rows
 * (NEARBY_NONBLANK_ROWS), never a wide fixed-position slice — a wider net
 * risks pulling in unrelated later content (a stray annotation several
 * rows down, or the next table's own header) and diluting a clean signal.
 * Blank rows in between are skipped over, not counted as part of the
 * window.
 *
 * Type agreement isn't the only signal: a sparse group-label row's few
 * filled cells can coincidentally land on columns that are THEMSELVES
 * textual in the data too (a real observed case — a coarse heading's only
 * content happened to sit directly above a "Month" sub-column, which is
 * text in the header AND in every data row, giving the type comparison
 * nothing to disagree on). Fill DENSITY is the complementary signal: a
 * group-label row is far sparser than the dense rows around it,
 * independent of what type those few cells happen to be. Either signal
 * clearing its own threshold is enough to call a row a genuine break.
 * Density is compared against the comparison window's MAJORITY-derived
 * density, not a raw average of the window's rows — a raw average is
 * skewed low by a single sparse row sharing the window with a normal one
 * (e.g. a totals row pulled in alongside real data), which would make an
 * otherwise ordinary row look like a density outlier for no real reason.
 *
 * A row's own break-or-not verdict is trusted only when there's enough
 * FORWARD evidence to trust it. When there isn't (near the very end of a
 * table, with only a sparse totals row or nothing left after it), this
 * falls back to BACKWARD evidence instead — does the row match the shape
 * already established immediately behind it? An ordinary row deep in an
 * established table matches its own immediate predecessor closely; a
 * genuine header has nothing behind it to match, or clearly differs from
 * it. Only when neither direction offers enough evidence does this fall
 * back to trusting the cheap pre-filter's own verdict.
 *
 * The same "don't decide from one row" principle applies to accepting a
 * detected header run as a genuine new block: the few rows immediately
 * following the run must themselves hold a real, internally consistent
 * shape — not just "some cell somewhere has content" (the old, weaker
 * check) — before the run counts as a real table start rather than a
 * stray annotation.
 *
 * numberFormat is used, but only for NUMBER/date cells, never for string
 * cells — passed through unconditionally, it cuts both ways. It genuinely
 * helps for a plain number whose magnitude happens to fall inside
 * classifyCell()'s "plausible Excel date serial" range (a completely
 * ordinary four/five-figure Rupee amount can otherwise be misread as a
 * date), which is a real hazard for the wide invoice-level tables this
 * module was built to handle correctly. But a real observed case shows
 * the opposite failure for strings: a text cell can inherit a date-
 * looking cell format from a column formatted for dates elsewhere (every
 * value in it a plain month name, formatted as if it were a date) — using
 * that inherited format would override the value's own, more reliable
 * content-based classification for no good reason.
 *
 * Consecutive rows that each independently break the following pattern
 * are treated as ONE block's own (possibly multi-row/compound) header,
 * not separate blocks — real files routinely have a coarse group-label
 * row directly above the actual per-column header row (e.g.
 * "GSTR 1 | | | | GSTR 3B | | | | Diff" sitting above
 * "Month | Taxable Value | IGST | ..."), and both rows belong to the same
 * table. The run length is still capped (MAX_HEADER_RUN_LENGTH) as a
 * cheap, harmless defensive ceiling — real compound headers are 1-3 rows
 * — even though the window-comparison above should no longer be fooled by
 * a longer stretch of merely-textual data the way the old per-row test was.
 *
 * A block's END is trimmed backward from its naive extent (the row before
 * the next block's start, or the end of the sheet) to the last row that
 * isn't entirely blank — real sheets routinely have dozens of unused blank
 * rows left in the used range past the last real table, and those must
 * not be reported as part of a block's data.
 *
 * If NO header-shaped row exists anywhere in a non-empty sheet, this
 * returns a single block spanning the whole sheet with headerRowIndices:
 * [] — the block-level mirror of findHeaderRowIndex() returning -1, so a
 * caller's fallback handling doesn't need a separate code path for "no
 * blocks found" versus "one un-headered block."
 *
 * HONEST LIMIT: a table with NO numeric or date columns at all AND a
 * header row that's just as densely filled as its data rows — every
 * column genuinely textual, header labels and data values alike, same
 * fill pattern throughout (e.g. a bare code/name/category lookup list) —
 * has neither a type nor a density signal left to tell a header row from
 * a data row; text is text, and density is density. No real file in this
 * codebase is shaped that way (every GST/financial table has at least one
 * amount or date column), but it's a genuine, acknowledged ceiling of a
 * domain-agnostic geometric approach, not something this module claims to
 * solve.
 *
 * WHY ROLE/COLUMN IDENTIFICATION DOES NOT LIVE HERE
 * Once a block's boundaries are known, deciding WHAT that table actually
 * is (GSTR-1 vs GSTR-3B, GSTR-1 vs Books, GSTR-3B vs Books, a standalone
 * RCM block, or something else entirely) must be decided by reading THAT
 * block's own columns — its headers, whether it carries Taxable Value and
 * Invoice Value or only IGST/CGST/SGST, whether it's tagged RCM — never by
 * which sheet it came from, the sheet's name, or its position in the
 * file. Baking any of that into this module would silently reintroduce
 * the exact layout dependency this feature exists to remove. Any future
 * wiring of block role/column recognition (extending
 * gst-role-recognizer.js / gst-workflows.js) must key off each block's own
 * structural signature, never off sheetName -- identifyGstWorkflow's
 * current sheetName -> role keying is a known layout-dependent shortcut
 * that predates this module and must not be copied forward when this gets
 * wired up for the new workflow.
 */

const { isBlankCell, isHeaderShapedRow, classifyCell } = require("./signal-extractor.js");

const LOOKAHEAD_ROWS = 5; // same distance findHeaderRowIndex() already uses for its own "hasDataBelow" check

// A real compound header (a coarse group-label row directly above the
// actual per-column header row) is realistically 1-3 rows. Harmless
// defensive ceiling — see this file's docstring for why the window-
// comparison approach shouldn't need it in practice anymore.
const MAX_HEADER_RUN_LENGTH = 3;

// A row is judged to "break the pattern" of a following window when it
// disagrees with that window's majority type in at least this fraction of
// the columns that are actually comparable (non-blank in both). A genuine
// header disagrees almost everywhere real data exists (text vs numeric);
// this threshold only needs to clear routine noise.
const MISMATCH_BREAK_THRESHOLD = 0.25;

// A window of rows is trusted as "a real, internally consistent shape" (as
// opposed to transition noise) only if its own rows agree with the
// window's majority at least this often, on average, across comparable
// columns.
const WINDOW_STABILITY_THRESHOLD = 0.8;

// Below this many comparable (non-blank-in-both) columns, a mismatch
// score is too weak to trust — not enough evidence either way.
const MIN_COMPARABLE_COLUMNS = 1;

// At least this many non-blank rows are needed in a window before
// "stability" is even a meaningful question. Below it (e.g. a table with
// only one data row), fall back to a plain has-content check.
const MIN_ROWS_FOR_STABILITY_CHECK = 2;

// "The next FEW rows", not a wide net — comparisons only ever look at
// this many of the nearest actual non-blank rows following a position,
// never further. A wider window risks diluting a clean signal with
// unrelated later content (a stray annotation several rows down, or the
// next table's own header peeking into a 5-row positional slice) — see
// this file's docstring and the runStrayAnnotationGuard test for the
// exact failure a wider window caused.
const NEARBY_NONBLANK_ROWS = 2;

// A sparse group-label row (a coarse heading sitting above a dense
// column-header row, e.g. one cell per logical group instead of one per
// column) can have ALL of its few filled cells coincidentally land on
// columns that are themselves textual in the data too (a "Month" sub-
// column, say) — leaving the type-mismatch check with zero discriminating
// signal. Fill DENSITY is the complementary signal: a group-label row is
// far sparser than the dense rows around it, independent of what type
// those few cells happen to be. Either signal clearing its own threshold
// is enough to call a row a genuine break.
const DENSITY_BREAK_THRESHOLD = 0.35;

function rowHasContent(row) {
  return row.some((c) => !isBlankCell(c));
}

function rowFillDensity(row) {
  if (row.length === 0) return 0;
  return row.filter((c) => !isBlankCell(c)).length / row.length;
}

// Up to `count` row INDICES after `fromExclusive` that have real content,
// scanning at most `maxScan` positions ahead. Skips blank rows rather than
// treating position N+1 literally as "the next row" -- a totals row
// followed by a couple of blank buffer rows shouldn't count against
// finding the next table's actual data.
function nextNonBlankRowIndices(values, fromExclusive, count, maxScan) {
  const indices = [];
  const limit = Math.min(values.length, fromExclusive + 1 + maxScan);
  for (let r = fromExclusive + 1; r < limit && indices.length < count; r++) {
    if (rowHasContent(values[r])) indices.push(r);
  }
  return indices;
}

// numberFormat is only passed through for non-string cells (real numbers,
// Date objects) -- it genuinely helps there (a plain amount whose
// magnitude happens to fall in classifyCell()'s "plausible Excel date
// serial" range, e.g. a four/five-figure Rupee value, is otherwise
// misclassified as a date). For STRING cells it does the opposite: a text
// cell can inherit a date-looking number format from a column formatted
// for dates elsewhere (a real observed case -- a "Month" text column
// carrying a date-style cell format even though every value in it is a
// plain month name), which would override the value's own, more reliable
// content-based classification for no good reason.
function rowTypeProfile(row, numberFormatRow) {
  return row.map((cell, c) => {
    const format = numberFormatRow && typeof cell !== "string" ? numberFormatRow[c] : undefined;
    return classifyCell(cell, format).type;
  });
}

// Per-column most-common type across a set of row profiles, ignoring
// blanks entirely -- a column that's numeric in most rows and blank in
// one is still "typically numeric", not blank.
function columnMajorityTypes(rowProfiles, columnCount) {
  const majority = [];
  for (let c = 0; c < columnCount; c++) {
    const counts = {};
    for (const profile of rowProfiles) {
      const t = profile[c];
      if (t === undefined || t === "blank") continue;
      counts[t] = (counts[t] || 0) + 1;
    }
    const entries = Object.entries(counts);
    majority.push(entries.length === 0 ? "blank" : entries.sort((a, b) => b[1] - a[1])[0][0]);
  }
  return majority;
}

// -> { score, comparableCount } -- score is the fraction of comparable
// columns where rowProfile disagrees with majorityProfile. A column only
// counts as comparable if NEITHER side is blank there -- a row missing an
// optional field must never look like a mismatch on that account alone.
function mismatchAgainstMajority(rowProfile, majorityProfile) {
  let mismatches = 0;
  let comparable = 0;
  for (let c = 0; c < majorityProfile.length; c++) {
    const rowType = rowProfile[c];
    const majType = majorityProfile[c];
    if (rowType === "blank" || majType === "blank") continue;
    comparable++;
    if (rowType !== majType) mismatches++;
  }
  return { score: comparable === 0 ? 0 : mismatches / comparable, comparableCount: comparable };
}

// Does this set of row profiles hold a real, internally consistent shape?
// Too few non-blank rows to judge -> null (caller decides the fallback).
function windowStability(rowProfiles, columnCount) {
  const nonBlankProfiles = rowProfiles.filter((p) => p.some((t) => t !== "blank"));
  if (nonBlankProfiles.length < MIN_ROWS_FOR_STABILITY_CHECK) return null;

  const majority = columnMajorityTypes(nonBlankProfiles, columnCount);
  let totalScore = 0;
  let scored = 0;
  for (const profile of nonBlankProfiles) {
    const { score, comparableCount } = mismatchAgainstMajority(profile, majority);
    if (comparableCount < MIN_COMPARABLE_COLUMNS) continue;
    totalScore += score;
    scored++;
  }
  if (scored === 0) return null;
  return 1 - totalScore / scored >= WINDOW_STABILITY_THRESHOLD;
}

// Does row `i` match the immediately preceding row closely enough to call
// it "more of the same"? Used as a fallback specifically when there isn't
// enough FORWARD evidence to judge (e.g. the second-to-last row of a long
// table, with only a sparse totals row left after it) -- rather than
// defaulting to "trust the pre-filter" (which would wrongly flag an
// ordinary row deep in an already-established table just because little
// follows it), this checks whether the row is consistent with what's
// already been established immediately behind it.
function matchesPrecedingRow(i, values, profiles) {
  if (i === 0) return false; // nothing before it -- no evidence
  const prevProfile = profiles[i - 1];
  if (!prevProfile.some((t) => t !== "blank")) return false; // preceding row is itself blank -- no evidence

  const densityGap = Math.abs(rowFillDensity(values[i]) - rowFillDensity(values[i - 1]));
  if (densityGap >= DENSITY_BREAK_THRESHOLD) return false;

  const { score, comparableCount } = mismatchAgainstMajority(profiles[i], prevProfile);
  if (comparableCount < MIN_COMPARABLE_COLUMNS) return false;
  return score < MISMATCH_BREAK_THRESHOLD;
}

// Does row `i` genuinely break the shape of the window that follows it?
// Only meaningful for rows that already cleared the cheap textual pre-
// filter (isHeaderShapedRow) -- this is the finer check on TOP of that,
// not a replacement for it. Falls back to trusting the pre-filter (true)
// whenever there isn't enough reliable evidence to say otherwise. Checks
// TWO independent signals -- either is enough to call it a break, since a
// sparse group-label row's few filled cells can coincidentally land on
// columns that are themselves textual in the data too (see
// DENSITY_BREAK_THRESHOLD's own docstring for the real case this covers).
function breaksPatternOfFollowingWindow(i, values, profiles, columnCount) {
  const nearbyIndices = nextNonBlankRowIndices(values, i, NEARBY_NONBLANK_ROWS, LOOKAHEAD_ROWS);
  if (nearbyIndices.length < MIN_ROWS_FOR_STABILITY_CHECK) {
    // Not enough forward evidence (near the very end of a table, or right
    // before a sparse totals row with nothing real after it) -- fall back
    // to backward context instead of guessing from too little forward
    // evidence.
    return !matchesPrecedingRow(i, values, profiles);
  }

  const windowProfiles = nearbyIndices.map((r) => profiles[r]);
  const stable = windowStability(windowProfiles, columnCount);
  if (stable === false) return true; // the nearby rows don't even agree with EACH OTHER -- not enough to overrule the pre-filter

  // Density is compared against the MAJORITY profile's own density, not a
  // raw average of the nearby rows' individual densities -- a raw average
  // is skewed by a sparse row in the window (e.g. a totals row pulled in
  // alongside a normal data row), making an otherwise perfectly ordinary
  // row look like a density outlier relative to a low, diluted average
  // even though it matches the window's REAL (majority) shape exactly.
  // The majority profile already discounts a sparse row's near-total
  // absence correctly (see columnMajorityTypes), so deriving density from
  // it inherits that same correction.
  const majority = columnMajorityTypes(windowProfiles, columnCount);
  const majorityDensity = majority.filter((t) => t !== "blank").length / majority.length;
  if (Math.abs(rowFillDensity(values[i]) - majorityDensity) >= DENSITY_BREAK_THRESHOLD) return true;

  const { score, comparableCount } = mismatchAgainstMajority(profiles[i], majority);
  if (comparableCount < MIN_COMPARABLE_COLUMNS) return true;

  return score >= MISMATCH_BREAK_THRESHOLD;
}

// Is the window right after a detected header run a real table body, not
// just "some cell somewhere has content"? Mirrors breaksPatternOfFollowing
// Window's own "next few non-blank rows, not a wide net" scoping -- a
// stray annotation several rows further down must never count toward
// accepting THIS run. For a table with too few nearby rows to judge
// stability (e.g. a single data row), falls back to the plain has-content
// check rather than rejecting for lack of evidence.
function windowAfterRunIsAcceptable(runEnd, values, profiles, columnCount) {
  const nearbyIndices = nextNonBlankRowIndices(values, runEnd, NEARBY_NONBLANK_ROWS, LOOKAHEAD_ROWS);
  if (nearbyIndices.length === 0) return false; // nothing real follows -- a stray annotation, not a table

  const windowProfiles = nearbyIndices.map((r) => profiles[r]);
  const stable = windowStability(windowProfiles, columnCount);
  if (stable === null) return true; // too few rows to judge -- already know it has content, that's enough
  return stable;
}

// Last row index in [from, to] (inclusive) that isn't entirely blank.
// `from` is always returned as the floor even if the whole range is
// blank -- callers only ever pass a `from` that is itself a detected
// header row, which is by definition non-blank.
function lastNonBlankRowIndex(values, from, to) {
  for (let i = to; i >= from; i--) {
    if (rowHasContent(values[i])) return i;
  }
  return from;
}

function lastNonBlankRowIndexOrMinusOne(values) {
  for (let i = values.length - 1; i >= 0; i--) {
    if (rowHasContent(values[i])) return i;
  }
  return -1;
}

// options.numberFormats: optional, same shape as extractSheetSignals()'s
// own option -- a parallel matrix of Excel number-format strings, used
// only to sharpen classifyCell()'s date/numeric distinction. Segmentation
// still works without it, just slightly less precise on ambiguous cells.
//
// -> [{ startRow, endRow, headerRowIndices }, ...] -- all row indices are
// 0-based and relative to the ORIGINAL `values` array passed in (not
// block-relative), so a caller can slice values.slice(startRow, endRow+1)
// directly. headerRowIndices is the full detected run, in order (e.g.
// [0, 1] for a group-label row plus its column-header row) -- this module
// makes no claim about which one is "the" semantic header; that's for
// whoever consumes the block next.
function segmentSheetIntoBlocks(values, options) {
  if (!values || values.length === 0) return [];
  const numberFormats = (options && options.numberFormats) || null;

  const columnCount = values.reduce((max, row) => Math.max(max, row.length), 0);
  const headerShaped = values.map((row) => isHeaderShapedRow(row));
  const profiles = values.map((row, r) => rowTypeProfile(row, numberFormats ? numberFormats[r] : null));

  const runs = [];
  let i = 0;
  while (i < values.length) {
    if (!headerShaped[i] || !breaksPatternOfFollowingWindow(i, values, profiles, columnCount)) {
      i++;
      continue;
    }

    let runEnd = i;
    while (
      runEnd + 1 < values.length &&
      headerShaped[runEnd + 1] &&
      runEnd + 1 - i < MAX_HEADER_RUN_LENGTH &&
      breaksPatternOfFollowingWindow(runEnd + 1, values, profiles, columnCount)
    ) {
      runEnd++;
    }

    runs.push({ start: i, end: runEnd });

    // Skip past the FULL underlying header-shaped stretch (not just
    // `runEnd`), so a row that stopped the run above -- whether it matched
    // the following data's own shape, or the cap was hit -- is never
    // reconsidered as a fresh run start of its own further down.
    let fullRunEnd = runEnd;
    while (fullRunEnd + 1 < values.length && headerShaped[fullRunEnd + 1]) fullRunEnd++;
    i = fullRunEnd + 1;
  }

  const acceptedRuns = runs.filter((run) => windowAfterRunIsAcceptable(run.end, values, profiles, columnCount));
  // else: a header-shaped run with nothing real (or nothing internally
  // consistent) after it -- a stray annotation, not a table.

  if (acceptedRuns.length === 0) {
    const lastContentRow = lastNonBlankRowIndexOrMinusOne(values);
    if (lastContentRow === -1) return [];
    return [{ startRow: 0, endRow: lastContentRow, headerRowIndices: [] }];
  }

  const blocks = [];
  for (let b = 0; b < acceptedRuns.length; b++) {
    const { start: startRow, end: runEnd } = acceptedRuns[b];

    const headerRowIndices = [];
    for (let r = startRow; r <= runEnd; r++) headerRowIndices.push(r);

    // Bounded by the next run of ANY kind (accepted or rejected) that
    // starts after this one -- not just the next ACCEPTED block. `runs` is
    // already in ascending order and non-overlapping, so the first entry
    // past this run's own end is exactly the next one in sequence.
    const nextRunAfterThis = runs.find((run) => run.start > runEnd);
    const naiveEnd = nextRunAfterThis ? nextRunAfterThis.start - 1 : values.length - 1;
    const endRow = lastNonBlankRowIndex(values, startRow, naiveEnd);

    blocks.push({ startRow, endRow, headerRowIndices });
  }
  return blocks;
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { segmentSheetIntoBlocks, MAX_HEADER_RUN_LENGTH };
}
