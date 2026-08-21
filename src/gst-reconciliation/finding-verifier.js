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
 * Phase 1: vendor-level (GSTIN-aggregate) match/mismatch between 2A and
 * Books — gstr2a-vs-books-reconciler.js's compareAggregates() output.
 *
 * Phase 2: duplicate-invoice clusters — duplicate-invoice-detector.js's
 * findDuplicateInvoices() output. Deliberately NOT a re-run of that
 * detector's clustering/chaining decision (union-find, near-sequential
 * exclusion, "recurs elsewhere" exclusion — see that file's own
 * docstring for how genuinely involved that heuristic is): re-
 * implementing a whole heuristic policy independently wouldn't be an
 * independent CHECK, it would just be a second copy of the same policy,
 * liable to disagree over threshold interpretation rather than real
 * bugs. What's independently checkable without re-deciding policy: given
 * a CLAIMED cluster (these specific rows belong together, for this
 * reason), do the raw facts about those specific rows actually support
 * what's claimed — the right GSTIN, the right identifier/amount implied
 * by the claimed matchReason, the right date spread.
 *
 * Phase 3: rate-mismatch flags — rate-mismatch-detector.js's
 * detectRateMismatch() output. A single-row arithmetic check (unlike
 * Phase 2's clustering), so this one IS a straightforward independent
 * re-derivation: taxable value x rate% vs actual tax picked up, per
 * flagged row, plus a scan for any row that independently exceeds
 * tolerance but was never flagged at all (a false negative, the same
 * "silently dropped" concern Phase 1's missing_from_summary check
 * covers for vendors).
 *
 * Other finding types (wrong head, RCM, period reconciliation) are a
 * later phase, not covered here yet.
 *
 * "Propose, don't auto-execute" applies here too, in a specific sense:
 * this module never overrides or discards the original detector's
 * verdict when a disagreement is found. Both sides are kept and surfaced
 * for a human to resolve — see docs/ARCHITECTURE-PRINCIPLES.md and
 * mentor-gst-reconciliation-ui.js's "Verification Disagreement" section.
 */

const { DEFAULT_AMOUNT_TOLERANCE } = require("./duplicate-invoice-detector.js");
const { TOLERANCE_FLOOR: RATE_MISMATCH_TOLERANCE_FLOOR, TOLERANCE_PERCENT: RATE_MISMATCH_TOLERANCE_PERCENT } = require("./rate-mismatch-detector.js");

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

/* ============================================================
   Phase 2: duplicate-invoice clusters
   ============================================================ */

// Mirrors duplicate-invoice-detector.js's normalizeIdentifier() rule
// (strip leading zeros on a purely-numeric identifier, since "6" and
// "006" are the same invoice number written with different padding) --
// independently reimplemented rather than imported, same reasoning as
// every other *Independent helper in this file: a bug in the original
// would otherwise reproduce identically here.
function normalizeIdentifierIndependent(value) {
  if (value === null || value === undefined) return "";
  const trimmed = String(value).trim().toUpperCase();
  if (/^\d+$/.test(trimmed)) return String(parseInt(trimmed, 10));
  return trimmed;
}

// Mirrors duplicate-invoice-detector.js's parseDateValue() rule (Excel
// serial date, ISO YYYY-MM-DD, DD-MM-YYYY/DD/MM/YYYY, native Date
// fallback) -- independently reimplemented for the same reason as
// normalizeIdentifierIndependent above.
function parseDateIndependent(value) {
  if (value instanceof Date) return isNaN(value.getTime()) ? null : value;
  if (typeof value === "number") {
    const excelEpoch = Date.UTC(1899, 11, 30);
    return new Date(excelEpoch + value * 86400000);
  }
  if (typeof value === "string") {
    const trimmed = value.trim();
    let m = trimmed.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    m = trimmed.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
    const parsed = new Date(trimmed);
    if (!isNaN(parsed.getTime())) return parsed;
  }
  return null;
}

// Independently re-reads one cluster member's raw row (by its claimed
// rowIndex) straight from the source sheet -- never from the cluster's
// own already-computed member fields.
function independentlyReadDuplicateMember(dataRows, columns, identifierCol, dateCol, rowIndex) {
  const row = dataRows[rowIndex];
  if (!row) return { gstin: null, identifier: null, amount: null, date: null };
  return {
    gstin: columns.gstin !== null && columns.gstin !== undefined ? normalizeGstinIndependent(row[columns.gstin]) : null,
    identifier: identifierCol !== null && identifierCol !== undefined ? normalizeIdentifierIndependent(row[identifierCol]) : null,
    amount: columns.taxableValue !== null && columns.taxableValue !== undefined ? toNumberIndependent(row[columns.taxableValue]) : null,
    date: dateCol !== null && dateCol !== undefined ? parseDateIndependent(row[dateCol]) : null,
  };
}

// One cluster from findDuplicateInvoices()'s output -> { gstin,
// matchReason, status, disagreements }. See this file's own docstring
// (Phase 2 section) for exactly what is and isn't independently checked.
function verifyDuplicateCluster(sourceInput, cluster) {
  const dataRows = sourceInput.headerRowIndex === -1 ? sourceInput.values : sourceInput.values.slice(sourceInput.headerRowIndex + 1);
  const columns = sourceInput.columns;
  const identifierCol = columns.invoiceNumber !== null && columns.invoiceNumber !== undefined ? columns.invoiceNumber : columns.voucherNumber;
  const dateCol = columns.dateColumns && columns.dateColumns.length > 0 ? columns.dateColumns[0] : null;

  const disagreements = [];
  const recomputedMembers = cluster.members.map((member) => independentlyReadDuplicateMember(dataRows, columns, identifierCol, dateCol, member.rowIndex));

  // Row-identity check: does the claimed rowIndex actually point at a row
  // whose own GSTIN/identifier/amount match what the cluster already
  // claims for that member? Catches a stale/mismatched rowIndex or a
  // copy bug when the member list was assembled -- independent of
  // whether the CLUSTERING decision itself was right.
  cluster.members.forEach((claimedMember, i) => {
    const rm = recomputedMembers[i];
    if (rm.gstin !== null && rm.gstin !== cluster.gstin) {
      disagreements.push({ field: "member[" + i + "].gstin", proposed: cluster.gstin, recomputed: rm.gstin });
    }
    const claimedIdentifier = claimedMember.identifier || "";
    if (rm.identifier !== null && rm.identifier !== claimedIdentifier) {
      disagreements.push({ field: "member[" + i + "].identifier", proposed: claimedIdentifier, recomputed: rm.identifier });
    }
    if (claimedMember.amount !== null && rm.amount !== null && Math.abs(claimedMember.amount - rm.amount) > AMOUNT_EPSILON) {
      disagreements.push({ field: "member[" + i + "].amount", proposed: roundTo2Independent(claimedMember.amount), recomputed: roundTo2Independent(rm.amount) });
    }
  });

  // Claim-consistency check, gated by the cluster's OWN matchReason: a
  // "same_invoice_number*" claim implies every member's independently-
  // read identifier should be equal; a "same_amount" claim implies every
  // member's independently-read amount should be within the shared
  // policy tolerance. "chained" clusters (see duplicate-invoice-
  // detector.js's determineReason()) make neither claim about EVERY
  // member, so nothing beyond the row-identity check above applies.
  if ((cluster.matchReason === "same_invoice_number" || cluster.matchReason === "same_invoice_number_and_amount") && recomputedMembers.length > 0) {
    const first = recomputedMembers[0];
    recomputedMembers.forEach((rm, i) => {
      if (i === 0) return;
      if (rm.identifier !== first.identifier) {
        disagreements.push({ field: "cluster.sharedIdentifier[" + i + "]", proposed: first.identifier, recomputed: rm.identifier });
      }
    });
  }
  if ((cluster.matchReason === "same_amount" || cluster.matchReason === "same_invoice_number_and_amount") && recomputedMembers.length > 0) {
    const first = recomputedMembers[0];
    recomputedMembers.forEach((rm, i) => {
      if (i === 0) return;
      if (first.amount === null || rm.amount === null || Math.abs(first.amount - rm.amount) > DEFAULT_AMOUNT_TOLERANCE) {
        disagreements.push({ field: "cluster.sharedAmount[" + i + "]", proposed: first.amount === null ? null : roundTo2Independent(first.amount), recomputed: rm.amount === null ? null : roundTo2Independent(rm.amount) });
      }
    });
  }

  // Date-spread consistency -- only asserted when every member's date
  // independently parsed successfully; a parse failure is itself
  // interesting but isn't this check's concern.
  if (recomputedMembers.every((rm) => rm.date)) {
    const times = recomputedMembers.map((rm) => rm.date.getTime());
    const recomputedSpreadDays = Math.round((Math.max(...times) - Math.min(...times)) / 86400000);
    if (recomputedSpreadDays !== cluster.dateSpreadDays) {
      disagreements.push({ field: "dateSpreadDays", proposed: cluster.dateSpreadDays, recomputed: recomputedSpreadDays });
    }
  }

  return {
    gstin: cluster.gstin,
    matchReason: cluster.matchReason,
    status: disagreements.length === 0 ? "verified" : "disagreement",
    disagreements,
  };
}

// sourceInput: { values, headerRowIndex, columns } for ONE sheet -- read
// straight from that sheet, never from the detector's already-computed
// cluster output.
// clusters: findDuplicateInvoices()'s output.clusters for that SAME
// sheet (duplicates are detected within one sheet at a time -- see
// duplicate-invoice-detector.js's own docstring for why 2A and Books
// clusters are never compared against each other).
function verifyDuplicateClusters(sourceInput, clusters) {
  const results = clusters.map((cluster) => verifyDuplicateCluster(sourceInput, cluster));
  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

// dupBySource: the SAME array shape mentorComputeGstReconciliation()
// already builds for the duplicate-invoice detector -- [{ sheetName,
// role, values, headerRowIndex, columns, result: { applicable, clusters } }, ...],
// one entry per source sheet (2A, Books). Combines both sources' checks
// into one result set, tagging each with the sheetName it came from so
// the report layer can label "Duplicate Cluster (2A)" vs "Duplicate
// Cluster (Books)" distinctly.
function verifyDuplicateClustersBySource(dupBySource) {
  const results = [];
  (dupBySource || []).forEach((source) => {
    if (!source.result || !source.result.applicable) return;
    const sourceInput = { values: source.values, headerRowIndex: source.headerRowIndex, columns: source.columns };
    const perSourceResults = verifyDuplicateClusters(sourceInput, source.result.clusters).results;
    perSourceResults.forEach((r) => results.push({ ...r, sheetName: source.sheetName }));
  });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

/* ============================================================
   Phase 3: rate mismatch
   ============================================================ */

const RATE_MISMATCH_FIELDS = ["taxableValue", "ratePercent", "expectedTotalTax", "actualTotalTax", "difference"];

// Mirrors rate-mismatch-detector.js's normalizeRatePercent() rule (a
// value strictly between 0 and 1 is treated as Excel's underlying
// fraction for a %-formatted cell, e.g. 0.18 for "18%") --
// independently reimplemented for the same reason as every other
// *Independent helper in this file.
function normalizeRatePercentIndependent(raw) {
  const n = toNumberIndependent(raw);
  return n > 0 && n < 1 ? n * 100 : n;
}

// Independently re-derives everything detectRateMismatch() computes for
// ONE row, straight from the raw sheet -- never from the detector's
// already-computed flagged-item fields.
function independentlyComputeRateMismatchRow(dataRows, columns, rowIndex) {
  const row = dataRows[rowIndex];
  if (!row) return null;
  const taxableValue = columns.taxableValue !== null && columns.taxableValue !== undefined ? toNumberIndependent(row[columns.taxableValue]) : 0;
  const ratePercent = columns.rate !== null && columns.rate !== undefined ? normalizeRatePercentIndependent(row[columns.rate]) : 0;
  const igst = columns.igst !== null && columns.igst !== undefined ? toNumberIndependent(row[columns.igst]) : 0;
  const cgst = columns.cgst !== null && columns.cgst !== undefined ? toNumberIndependent(row[columns.cgst]) : 0;
  const sgst = columns.sgst !== null && columns.sgst !== undefined ? toNumberIndependent(row[columns.sgst]) : 0;
  const actualTotalTax = roundTo2Independent(igst + cgst + sgst);
  const expectedTotalTax = roundTo2Independent((taxableValue * ratePercent) / 100);
  const difference = roundTo2Independent(actualTotalTax - expectedTotalTax);
  return { taxableValue, ratePercent, expectedTotalTax, actualTotalTax, difference };
}

// Same nil-rated/exempt and tolerance policy as detectRateMismatch()
// (shared POLICY constants, not shared logic) -- used only by the
// false-negative scan below, to decide whether an UNFLAGGED row should
// have been flagged.
function exceedsRateMismatchTolerance(recomputed, toleranceFloor, tolerancePercent) {
  if (recomputed.expectedTotalTax === 0 && recomputed.actualTotalTax === 0) return false; // nil-rated/exempt or a blank row
  const tolerance = Math.max(toleranceFloor, recomputed.expectedTotalTax * tolerancePercent);
  return Math.abs(recomputed.difference) > tolerance;
}

// sourceInput: { values, headerRowIndex, columns } for ONE sheet -- read
// straight from that sheet, never from the detector's already-computed
// output.
// flagged: detectRateMismatch()'s output.flagged for that SAME sheet.
function verifyRateMismatchFindings(sourceInput, flagged, options) {
  const toleranceFloor = (options && options.toleranceFloor) !== undefined ? options.toleranceFloor : RATE_MISMATCH_TOLERANCE_FLOOR;
  const tolerancePercent = (options && options.tolerancePercent) !== undefined ? options.tolerancePercent : RATE_MISMATCH_TOLERANCE_PERCENT;
  const dataRows = sourceInput.headerRowIndex === -1 ? sourceInput.values : sourceInput.values.slice(sourceInput.headerRowIndex + 1);
  const columns = sourceInput.columns;

  const flaggedRowIndices = new Set(flagged.map((f) => f.rowIndex));

  const results = flagged.map((proposed) => {
    const recomputed = independentlyComputeRateMismatchRow(dataRows, columns, proposed.rowIndex);
    const disagreements = [];
    if (!recomputed) {
      disagreements.push({ field: "rowIndex", proposed: proposed.rowIndex, recomputed: "row not found at this index" });
    } else {
      RATE_MISMATCH_FIELDS.forEach((field) => {
        const proposedValue = roundTo2Independent(proposed[field]);
        const recomputedValue = roundTo2Independent(recomputed[field]);
        if (Math.abs(proposedValue - recomputedValue) > AMOUNT_EPSILON) {
          disagreements.push({ field, proposed: proposedValue, recomputed: recomputedValue });
        }
      });
    }
    return { rowIndex: proposed.rowIndex, gstin: proposed.gstin || null, status: disagreements.length === 0 ? "verified" : "disagreement", disagreements };
  });

  // False-negative scan: a row NEVER flagged at all, but whose
  // independently recomputed figures actually exceed tolerance -- the
  // same "silently dropped" concern as Phase 1's missing_from_summary.
  dataRows.forEach((row, rowIndex) => {
    if (flaggedRowIndices.has(rowIndex)) return;
    const recomputed = independentlyComputeRateMismatchRow(dataRows, columns, rowIndex);
    if (!recomputed) return;
    if (exceedsRateMismatchTolerance(recomputed, toleranceFloor, tolerancePercent)) {
      results.push({
        rowIndex,
        gstin: columns.gstin !== null && columns.gstin !== undefined ? row[columns.gstin] || null : null,
        status: "disagreement",
        disagreements: [{ field: "missing_from_flagged", proposed: null, recomputed: { expectedTotalTax: recomputed.expectedTotalTax, actualTotalTax: recomputed.actualTotalTax, difference: recomputed.difference } }],
      });
    }
  });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

// rateMismatchBySource: the SAME array shape mentorComputeGstReconciliation()
// already builds via runStandingValidators() -- [{ sheetName, role,
// values, headerRowIndex, columns, result: { applicable, flagged } }, ...],
// one entry per source sheet.
function verifyRateMismatchBySource(rateMismatchBySource) {
  const results = [];
  (rateMismatchBySource || []).forEach((source) => {
    if (!source.result || !source.result.applicable) return;
    const sourceInput = { values: source.values, headerRowIndex: source.headerRowIndex, columns: source.columns };
    const perSourceResults = verifyRateMismatchFindings(sourceInput, source.result.flagged).results;
    perSourceResults.forEach((r) => results.push({ ...r, sheetName: source.sheetName }));
  });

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
    verifyDuplicateClusters,
    verifyDuplicateClustersBySource,
    normalizeIdentifierIndependent,
    parseDateIndependent,
    verifyRateMismatchFindings,
    verifyRateMismatchBySource,
    normalizeRatePercentIndependent,
  };
}
