/*
 * finding-verifier-2b.js
 * -------------------------
 * Independent, deterministic re-check of GSTR-2B-vs-Books findings — the
 * gstr2b_vs_books sibling of finding-verifier.js's 2A-specific functions,
 * following the same per-workflow-file convention as extra-invoice-
 * detector-2b.js and cross-sheet-wrong-head-detector-2b.js.
 *
 * Of finding-verifier.js's six verify* functions, only TWO are genuinely
 * 2A-specific (hardcoded field naming AND, for Step 1, the actual
 * comparison logic) and need a sibling here:
 *
 *   - verifyVendorReconciliation (Step 1) hardcodes "gstr2a"-prefixed
 *     field names throughout AND its comparison logic only ever compares
 *     split IGST/CGST/SGST — it has no notion of gstr2b-vs-books-
 *     reconciler.js's combined-tax mode at all. Reimplemented here with
 *     both: 2B-flavored naming, and the same split/combined dual-mode
 *     logic Step 1 itself uses (see that file's own docstring for the two
 *     real-world shapes this covers).
 *   - verifyCrossSheetWrongHeadFindings hardcodes "gstr2a"/"gstr2aHead"/
 *     "gstr2aRowIndex" naming throughout. Reimplemented here with 2B-
 *     flavored naming; no combined-tax-mode handling needed beyond what's
 *     already implicit — cross-sheet-wrong-head-detector-2b.js already
 *     returns an EMPTY flagged list for combined-tax-mode 2B sheets (see
 *     that file's own docstring for why "wrong head" has no coarser
 *     fallback), so this correctly finds nothing to verify in that case
 *     without any special-casing here.
 *
 * The other four (verifyDuplicateClustersBySource, verifyRateMismatchBySource,
 * verifyWrongHeadFindings, verifyRcmBySource) are ALREADY fully generic —
 * sheet-name-keyed, zero "2A"/"gstr2a" naming anywhere in them — because
 * the DETECTORS they verify (duplicate-invoice-detector.js, rate-mismatch-
 * detector.js, wrong-head-detector.js, rcm-detector.js) were themselves
 * reused unchanged for GSTR-2B (Phase 5). They're called directly against
 * 2B source sheets with zero new code — see finding-verifier-2b-test.js
 * for that proof, not a reimplementation here. (rate-mismatch-detector.js
 * DID need a small combined-tax extension in Phase 5; finding-verifier.js's
 * own independentlyComputeRateMismatchRow() got the matching extension
 * directly, since it's shared, reusable logic, not 2B-specific.)
 */

const { DEFAULT_TOLERANCE: VENDOR_TOLERANCE } = require("./gstr2b-vs-books-reconciler.js");
const { stateCodeFromGstin, extractStateCodeFromPlaceOfSupply } = require("./gst-state-codes.js");

const AMOUNT_EPSILON = 0.01; // bug-catching tolerance for the SAME figure computed two ways -- not a business-policy tolerance, see finding-verifier.js's own docstring
const VENDOR_SPLIT_FIELDS = ["taxableValue", "igst", "cgst", "sgst"];
const WRONG_HEAD_TOLERANCE = 1; // ₹1 -- matches wrong-head-detector.js's own TOLERANCE, a shared policy constant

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

/* ============================================================
   Step 1: vendor (GSTIN-aggregate) reconciliation, split + combined mode
   ============================================================ */

function emptyVendorTotal() {
  return { taxableValue: 0, igst: 0, cgst: 0, sgst: 0, combinedTax: 0, rowCount: 0 };
}

// Mirrors gstr2b-vs-books-reconciler.js's own hasSplitTaxColumns() rule --
// independently reimplemented rather than imported, same reasoning as
// every *Independent helper in finding-verifier.js: a bug in the real
// function would otherwise reproduce identically here.
function hasSplitTaxColumnsIndependent(columns) {
  return columns.igst !== null || columns.cgst !== null || columns.sgst !== null;
}

// values/headerRowIndex/columns: the same raw shape gstr2b-vs-books-
// reconciler.js's aggregateByGstin() takes -- but this is a freshly
// written loop, not a call into that file's own function.
function independentlyAggregateByGstinGstr2b(values, headerRowIndex, columns, splitTax) {
  const dataRows = headerRowIndex === -1 ? values : values.slice(headerRowIndex + 1);
  const totals = new Map();

  for (const row of dataRows) {
    const gstinRaw = columns.gstin !== null ? row[columns.gstin] : null;
    const gstin = normalizeGstinIndependent(gstinRaw);
    if (!gstin) continue;

    if (!totals.has(gstin)) totals.set(gstin, emptyVendorTotal());
    const bucket = totals.get(gstin);
    bucket.taxableValue += columns.taxableValue !== null ? toNumberIndependent(row[columns.taxableValue]) : 0;

    if (splitTax) {
      const igst = columns.igst !== null ? toNumberIndependent(row[columns.igst]) : 0;
      const cgst = columns.cgst !== null ? toNumberIndependent(row[columns.cgst]) : 0;
      const sgst = columns.sgst !== null ? toNumberIndependent(row[columns.sgst]) : 0;
      bucket.igst += igst;
      bucket.cgst += cgst;
      bucket.sgst += sgst;
      bucket.combinedTax += igst + cgst + sgst;
    } else {
      bucket.combinedTax += columns.taxAmount != null ? toNumberIndependent(row[columns.taxAmount]) : 0;
    }
    bucket.rowCount += 1;
  }

  return totals;
}

function independentVendorStatusGstr2b(inGstr2b, inBooks, gstr2bTotal, booksTotal, splitTax, tolerance) {
  if (!inGstr2b) return "missing_in_gstr2b";
  if (!inBooks) return "missing_in_books";
  if (splitTax) {
    const withinTolerance =
      Math.abs(roundTo2Independent(gstr2bTotal.igst - booksTotal.igst)) <= tolerance &&
      Math.abs(roundTo2Independent(gstr2bTotal.cgst - booksTotal.cgst)) <= tolerance &&
      Math.abs(roundTo2Independent(gstr2bTotal.sgst - booksTotal.sgst)) <= tolerance;
    return withinTolerance ? "matched" : "discrepancy";
  }
  const withinTolerance = Math.abs(roundTo2Independent(gstr2bTotal.combinedTax - booksTotal.combinedTax)) <= tolerance;
  return withinTolerance ? "matched" : "discrepancy";
}

// proposed: one entry from gstr2b-vs-books-reconciler.js's compareAggregates()
// output array (the detector's claim for this GSTIN) -- read from, never
// recomputed from.
function compareVendorEntryGstr2b(proposed, gstr2bTotal, booksTotal, inGstr2b, inBooks, splitTax, tolerance) {
  const recomputedStatus = independentVendorStatusGstr2b(inGstr2b, inBooks, gstr2bTotal, booksTotal, splitTax, tolerance);
  const disagreements = [];

  if (recomputedStatus !== proposed.status) {
    disagreements.push({ field: "status", proposed: proposed.status, recomputed: recomputedStatus });
  }

  // In combined mode, proposed.gstr2b.igst/cgst/sgst are always 0 (never
  // fabricated -- see gstr2b-vs-books-reconciler.js's own docstring), so
  // comparing them would just be asserting 0 === 0 for every vendor. Only
  // taxableValue and combinedTax are meaningful to compare in that mode;
  // Books' own igst/cgst/sgst ARE still meaningful (Books is always
  // split-tax capable) and are compared regardless of the 2B side's mode.
  const fieldsToCompare = splitTax ? VENDOR_SPLIT_FIELDS : ["taxableValue"];
  fieldsToCompare.forEach((field) => {
    const proposedGstr2b = roundTo2Independent(proposed.gstr2b[field]);
    const recomputedGstr2b = roundTo2Independent(gstr2bTotal[field]);
    if (Math.abs(proposedGstr2b - recomputedGstr2b) > AMOUNT_EPSILON) {
      disagreements.push({ field: "gstr2b." + field, proposed: proposedGstr2b, recomputed: recomputedGstr2b });
    }
  });
  ["taxableValue", "igst", "cgst", "sgst"].forEach((field) => {
    const proposedBooks = roundTo2Independent(proposed.books[field]);
    const recomputedBooks = roundTo2Independent(booksTotal[field]);
    if (Math.abs(proposedBooks - recomputedBooks) > AMOUNT_EPSILON) {
      disagreements.push({ field: "books." + field, proposed: proposedBooks, recomputed: recomputedBooks });
    }
  });
  const proposedCombinedGstr2b = roundTo2Independent(proposed.gstr2b.combinedTax);
  const recomputedCombinedGstr2b = roundTo2Independent(gstr2bTotal.combinedTax);
  if (Math.abs(proposedCombinedGstr2b - recomputedCombinedGstr2b) > AMOUNT_EPSILON) {
    disagreements.push({ field: "gstr2b.combinedTax", proposed: proposedCombinedGstr2b, recomputed: recomputedCombinedGstr2b });
  }

  return {
    gstin: proposed.gstin,
    status: disagreements.length === 0 ? "verified" : "disagreement",
    disagreements,
    recomputed: { status: recomputedStatus, gstr2b: gstr2bTotal, books: booksTotal },
  };
}

// gstr2bInput/booksInput: { values, headerRowIndex, columns } -- read
// straight from the sheets, never from the detector's already-computed
// output. comparisonResults: gstr2b-vs-books-reconciler.js's
// compareAggregates() output array -- what's being checked, never what's
// being recomputed FROM.
function verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, comparisonResults, options) {
  const tolerance = (options && options.tolerance) !== undefined ? options.tolerance : VENDOR_TOLERANCE;
  const splitTax = hasSplitTaxColumnsIndependent(gstr2bInput.columns);
  const gstr2bTotals = independentlyAggregateByGstinGstr2b(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns, splitTax);
  const booksTotals = independentlyAggregateByGstinGstr2b(booksInput.values, booksInput.headerRowIndex, booksInput.columns, true);

  const checkedGstins = new Set(comparisonResults.map((r) => r.gstin));

  const results = comparisonResults.map((proposed) => {
    const inGstr2b = gstr2bTotals.has(proposed.gstin);
    const inBooks = booksTotals.has(proposed.gstin);
    const gstr2bTotal = inGstr2b ? gstr2bTotals.get(proposed.gstin) : emptyVendorTotal();
    const booksTotal = inBooks ? booksTotals.get(proposed.gstin) : emptyVendorTotal();
    return compareVendorEntryGstr2b(proposed, gstr2bTotal, booksTotal, inGstr2b, inBooks, splitTax, tolerance);
  });

  // A GSTIN present in the raw source data but entirely absent from the
  // detector's own comparison output -- the same "silently dropped"
  // concern finding-verifier.js's own Phase 1 check covers.
  const allRawGstins = new Set([...gstr2bTotals.keys(), ...booksTotals.keys()]);
  for (const gstin of allRawGstins) {
    if (checkedGstins.has(gstin)) continue;
    const gstr2bTotal = gstr2bTotals.has(gstin) ? gstr2bTotals.get(gstin) : emptyVendorTotal();
    const booksTotal = booksTotals.has(gstin) ? booksTotals.get(gstin) : emptyVendorTotal();
    results.push({
      gstin,
      status: "disagreement",
      disagreements: [{ field: "missing_from_summary", proposed: null, recomputed: { gstr2b: gstr2bTotal, books: booksTotal } }],
      recomputed: { status: independentVendorStatusGstr2b(gstr2bTotals.has(gstin), booksTotals.has(gstin), gstr2bTotal, booksTotal, splitTax, tolerance), gstr2b: gstr2bTotal, books: booksTotal },
    });
  }

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

/* ============================================================
   Cross-sheet Wrong Head
   ============================================================ */

// Mirrors wrong-head-detector.js's actualTaxHead() rule -- independently
// reimplemented, same reasoning as every *Independent helper above.
function actualTaxHeadIndependent(igst, cgst, sgst) {
  const hasIgst = Math.abs(igst) > WRONG_HEAD_TOLERANCE;
  const hasCgstSgst = Math.abs(cgst) > WRONG_HEAD_TOLERANCE || Math.abs(sgst) > WRONG_HEAD_TOLERANCE;
  if (hasIgst && hasCgstSgst) return "mixed";
  if (hasIgst) return "igst";
  if (hasCgstSgst) return "cgst_sgst";
  return "none";
}

function expectedTaxHeadIndependent(supplierStateCode, placeOfSupplyStateCode) {
  if (!supplierStateCode || !placeOfSupplyStateCode) return null;
  return supplierStateCode === placeOfSupplyStateCode ? "cgst_sgst" : "igst";
}

const CROSS_SHEET_WRONG_HEAD_FIELDS_GSTR2B = ["gstr2bHead", "booksHead", "expectedHead", "incorrectSide"];

// gstr2bInput/booksInput: { values, headerRowIndex, columns } -- read
// straight from the sheets, never from the detector's already-computed
// output. flagged: cross-sheet-wrong-head-detector-2b.js's output.flagged.
// Does NOT re-run the invoice-PAIRING step -- same scope decision as
// finding-verifier.js's own verifyCrossSheetWrongHeadFindings, for the
// same reason (see that file's docstring, Phase 4 section).
function verifyCrossSheetWrongHeadFindingsGstr2b(gstr2bInput, booksInput, flagged) {
  const gstr2bDataRows = gstr2bInput.headerRowIndex === -1 ? gstr2bInput.values : gstr2bInput.values.slice(gstr2bInput.headerRowIndex + 1);
  const booksDataRows = booksInput.headerRowIndex === -1 ? booksInput.values : booksInput.values.slice(booksInput.headerRowIndex + 1);
  const gstr2bColumns = gstr2bInput.columns;
  const booksColumns = booksInput.columns;

  const results = flagged.map((proposed) => {
    const gRow = gstr2bDataRows[proposed.gstr2bRowIndex];
    const bRow = booksDataRows[proposed.booksRowIndex];
    const disagreements = [];

    if (!gRow || !bRow) {
      disagreements.push({
        field: "rowIndex",
        proposed: "gstr2bRowIndex=" + proposed.gstr2bRowIndex + ", booksRowIndex=" + proposed.booksRowIndex,
        recomputed: "row not found at claimed index",
      });
      return { gstin: proposed.gstin, identifier: proposed.identifier, status: "disagreement", disagreements };
    }

    const gGstin = gstr2bColumns.gstin !== null && gstr2bColumns.gstin !== undefined ? normalizeGstinIndependent(gRow[gstr2bColumns.gstin]) : null;
    const bGstin = booksColumns.gstin !== null && booksColumns.gstin !== undefined ? normalizeGstinIndependent(bRow[booksColumns.gstin]) : null;
    if (gGstin !== proposed.gstin) disagreements.push({ field: "gstr2b.gstin", proposed: proposed.gstin, recomputed: gGstin });
    if (bGstin !== proposed.gstin) disagreements.push({ field: "books.gstin", proposed: proposed.gstin, recomputed: bGstin });

    const gIgst = gstr2bColumns.igst !== null && gstr2bColumns.igst !== undefined ? toNumberIndependent(gRow[gstr2bColumns.igst]) : 0;
    const gCgst = gstr2bColumns.cgst !== null && gstr2bColumns.cgst !== undefined ? toNumberIndependent(gRow[gstr2bColumns.cgst]) : 0;
    const gSgst = gstr2bColumns.sgst !== null && gstr2bColumns.sgst !== undefined ? toNumberIndependent(gRow[gstr2bColumns.sgst]) : 0;
    const bIgst = booksColumns.igst !== null && booksColumns.igst !== undefined ? toNumberIndependent(bRow[booksColumns.igst]) : 0;
    const bCgst = booksColumns.cgst !== null && booksColumns.cgst !== undefined ? toNumberIndependent(bRow[booksColumns.cgst]) : 0;
    const bSgst = booksColumns.sgst !== null && booksColumns.sgst !== undefined ? toNumberIndependent(bRow[booksColumns.sgst]) : 0;

    const recomputed = {
      gstr2bHead: actualTaxHeadIndependent(gIgst, gCgst, gSgst),
      booksHead: actualTaxHeadIndependent(bIgst, bCgst, bSgst),
    };

    const placeOfSupplyRaw = gstr2bColumns.placeOfSupply !== null && gstr2bColumns.placeOfSupply !== undefined ? gRow[gstr2bColumns.placeOfSupply] : null;
    const supplierStateCode = gGstin ? stateCodeFromGstin(gGstin) : null;
    const placeOfSupplyStateCode = placeOfSupplyRaw !== null && placeOfSupplyRaw !== undefined ? extractStateCodeFromPlaceOfSupply(placeOfSupplyRaw) : null;
    recomputed.expectedHead = expectedTaxHeadIndependent(supplierStateCode, placeOfSupplyStateCode);

    recomputed.incorrectSide = null;
    if (recomputed.expectedHead) {
      if (recomputed.gstr2bHead === recomputed.expectedHead && recomputed.booksHead !== recomputed.expectedHead) recomputed.incorrectSide = "books";
      else if (recomputed.booksHead === recomputed.expectedHead && recomputed.gstr2bHead !== recomputed.expectedHead) recomputed.incorrectSide = "gstr2b";
    }

    CROSS_SHEET_WRONG_HEAD_FIELDS_GSTR2B.forEach((field) => {
      if (proposed[field] !== recomputed[field]) {
        disagreements.push({ field, proposed: proposed[field], recomputed: recomputed[field] });
      }
    });

    return { gstin: proposed.gstin, identifier: proposed.identifier, status: disagreements.length === 0 ? "verified" : "disagreement", disagreements };
  });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    verifyVendorReconciliationGstr2b,
    hasSplitTaxColumnsIndependent,
    independentlyAggregateByGstinGstr2b,
    verifyCrossSheetWrongHeadFindingsGstr2b,
    actualTaxHeadIndependent,
    expectedTaxHeadIndependent,
  };
}
