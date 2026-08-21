/*
 * finding-verifier.js
 * ---------------------
 * Independent, deterministic re-check of GST reconciliation findings.
 *
 * Every function here recomputes the same key facts (amounts, GSTIN
 * presence) a detector already claims, but from RAW source values only —
 * never by calling into or reusing a detector's own aggregation/compare
 * function. This is a genuinely separate code path, on purpose: a bug in
 * the detector's arithmetic would reproduce identically if the verifier
 * just called that same function again, so this file owns its own
 * toNumber, its own GSTIN normalization, and its own summation loop, and
 * only shares the business-policy tolerance constant and column locations
 * (structural lookup, not the decision logic being verified).
 *
 * Phase 1 scope: vendor-level (GSTIN-aggregate) match/mismatch between
 * 2A and Books only — gstr2a-vs-books-reconciler.js's compareAggregates()
 * output. Other finding types (duplicates, rate mismatch, wrong head, RCM,
 * period reconciliation) are a later phase, not covered here yet.
 *
 * "Propose, don't auto-execute" applies here too, in a specific sense:
 * this module never overrides or discards the original detector's
 * verdict when a disagreement is found. Both sides are kept and surfaced
 * for a human to resolve — see docs/ARCHITECTURE-PRINCIPLES.md and
 * mentor-gst-reconciliation-ui.js's "Verification Disagreement" section.
 */

// Bug-catching tolerance for comparing the SAME figure computed two
// different ways — not the business-policy noise tolerance (that's the
// `tolerance` parameter below, matching gstr2a-vs-books-reconciler.js's
// DEFAULT_TOLERANCE). A real arithmetic bug produces a difference far
// larger than ordinary floating-point rounding; this just absorbs that
// rounding, it does not decide what counts as "noise" for a reviewer.
const AMOUNT_EPSILON = 0.01;
const VENDOR_FIELDS = ["taxableValue", "igst", "cgst", "sgst"];

function toNumberIndependent(value) {
  if (typeof value === "number") return value;
  if (value === "" || value === null || value === undefined) return 0;
  const parsed = parseFloat(String(value).replace(/[,$£€¥%()]/g, ""));
  return Number.isNaN(parsed) ? 0 : parsed;
}

function roundTo2Independent(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

function normalizeGstinIndependent(value) {
  return String(value === null || value === undefined ? "" : value).trim().toUpperCase();
}

function emptyVendorTotal() {
  return { taxableValue: 0, igst: 0, cgst: 0, sgst: 0, rowCount: 0 };
}

// values/headerRowIndex/columns: the same raw shape every detector takes
// (see gstr2a-vs-books-reconciler.js) — but this is a freshly written
// loop, not a call into that file's own aggregateByGstin().
function independentlyAggregateByGstin(values, headerRowIndex, columns) {
  const dataRows = headerRowIndex === -1 ? values : values.slice(headerRowIndex + 1);
  const totals = new Map();

  for (const row of dataRows) {
    const gstinRaw = columns.gstin !== null ? row[columns.gstin] : null;
    const gstin = normalizeGstinIndependent(gstinRaw);
    if (!gstin) continue;

    if (!totals.has(gstin)) totals.set(gstin, emptyVendorTotal());
    const bucket = totals.get(gstin);
    bucket.taxableValue += columns.taxableValue !== null ? toNumberIndependent(row[columns.taxableValue]) : 0;
    bucket.igst += columns.igst !== null ? toNumberIndependent(row[columns.igst]) : 0;
    bucket.cgst += columns.cgst !== null ? toNumberIndependent(row[columns.cgst]) : 0;
    bucket.sgst += columns.sgst !== null ? toNumberIndependent(row[columns.sgst]) : 0;
    bucket.rowCount += 1;
  }

  return totals;
}

function independentVendorStatus(inGstr2a, inBooks, gstr2aTotal, booksTotal, tolerance) {
  if (!inGstr2a) return "missing_in_gstr2a";
  if (!inBooks) return "missing_in_books";
  const withinTolerance =
    Math.abs(roundTo2Independent(gstr2aTotal.igst - booksTotal.igst)) <= tolerance &&
    Math.abs(roundTo2Independent(gstr2aTotal.cgst - booksTotal.cgst)) <= tolerance &&
    Math.abs(roundTo2Independent(gstr2aTotal.sgst - booksTotal.sgst)) <= tolerance;
  return withinTolerance ? "matched" : "discrepancy";
}

// gstin: already-normalized key both sides look up by — a shared key is
// not a computed fact being verified, both paths must agree on WHICH
// vendor they're each independently summing before "independent totals"
// means anything.
// proposed: one entry from compareAggregates()'s output array (the
// detector's claim for this GSTIN) — read from, never recomputed from.
function compareVendorEntry(proposed, gstr2aTotal, booksTotal, inGstr2a, inBooks, tolerance) {
  const recomputedStatus = independentVendorStatus(inGstr2a, inBooks, gstr2aTotal, booksTotal, tolerance);
  const disagreements = [];

  if (recomputedStatus !== proposed.status) {
    disagreements.push({ field: "status", proposed: proposed.status, recomputed: recomputedStatus });
  }

  VENDOR_FIELDS.forEach((field) => {
    const proposedGstr2a = roundTo2Independent(proposed.gstr2a[field]);
    const recomputedGstr2a = roundTo2Independent(gstr2aTotal[field]);
    if (Math.abs(proposedGstr2a - recomputedGstr2a) > AMOUNT_EPSILON) {
      disagreements.push({ field: "gstr2a." + field, proposed: proposedGstr2a, recomputed: recomputedGstr2a });
    }

    const proposedBooks = roundTo2Independent(proposed.books[field]);
    const recomputedBooks = roundTo2Independent(booksTotal[field]);
    if (Math.abs(proposedBooks - recomputedBooks) > AMOUNT_EPSILON) {
      disagreements.push({ field: "books." + field, proposed: proposedBooks, recomputed: recomputedBooks });
    }
  });

  return {
    gstin: proposed.gstin,
    status: disagreements.length === 0 ? "verified" : "disagreement",
    disagreements,
    recomputed: { status: recomputedStatus, gstr2a: gstr2aTotal, books: booksTotal },
  };
}

// gstr2aInput/booksInput: { values, headerRowIndex, columns } — read
// straight from the sheet, never from a detector's already-computed
// output.
// comparisonResults: compareAggregates()'s output array — what's being
// checked, never what's being recomputed FROM.
function verifyVendorReconciliation(gstr2aInput, booksInput, comparisonResults, options) {
  const tolerance = (options && options.tolerance) !== undefined ? options.tolerance : 1; // matches gstr2a-vs-books-reconciler.js's DEFAULT_TOLERANCE — a shared POLICY constant, not shared logic
  const gstr2aTotals = independentlyAggregateByGstin(gstr2aInput.values, gstr2aInput.headerRowIndex, gstr2aInput.columns);
  const booksTotals = independentlyAggregateByGstin(booksInput.values, booksInput.headerRowIndex, booksInput.columns);

  const checkedGstins = new Set(comparisonResults.map((r) => r.gstin));

  const results = comparisonResults.map((proposed) => {
    const inGstr2a = gstr2aTotals.has(proposed.gstin);
    const inBooks = booksTotals.has(proposed.gstin);
    const gstr2aTotal = inGstr2a ? gstr2aTotals.get(proposed.gstin) : emptyVendorTotal();
    const booksTotal = inBooks ? booksTotals.get(proposed.gstin) : emptyVendorTotal();
    return compareVendorEntry(proposed, gstr2aTotal, booksTotal, inGstr2a, inBooks, tolerance);
  });

  // A GSTIN present in the raw source data but entirely absent from the
  // detector's own comparison output would otherwise never be checked at
  // all — this is the disagreement most worth catching (a vendor silently
  // dropped from the reconciliation), so it's folded into the same result
  // list rather than left as a separate, easy-to-ignore side channel.
  const allRawGstins = new Set([...gstr2aTotals.keys(), ...booksTotals.keys()]);
  for (const gstin of allRawGstins) {
    if (checkedGstins.has(gstin)) continue;
    const gstr2aTotal = gstr2aTotals.has(gstin) ? gstr2aTotals.get(gstin) : emptyVendorTotal();
    const booksTotal = booksTotals.has(gstin) ? booksTotals.get(gstin) : emptyVendorTotal();
    results.push({
      gstin,
      status: "disagreement",
      disagreements: [{ field: "missing_from_summary", proposed: null, recomputed: { gstr2a: gstr2aTotal, books: booksTotal } }],
      recomputed: { status: independentVendorStatus(gstr2aTotals.has(gstin), booksTotals.has(gstin), gstr2aTotal, booksTotal, tolerance), gstr2a: gstr2aTotal, books: booksTotal },
    });
  }

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    verifyVendorReconciliation,
    independentlyAggregateByGstin,
    toNumberIndependent,
    normalizeGstinIndependent,
  };
}
