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
 * Phase 4: Wrong Head — TWO detectors write to the same "GST - Wrong
 * Head" sheet, verified separately:
 *   - wrong-head-detector.js's detectWrongHead() (single-sheet, 2A's own
 *     supplier-state-vs-Place-of-Supply check): a per-row classification
 *     with no matching/pairing step, so like Phase 3 this gets a full
 *     independent re-derivation plus a false-negative scan.
 *   - cross-sheet-wrong-head-detector.js's detectCrossSheetWrongHead()
 *     (2A vs Books, same invoice): its invoice-pairing step (exact match,
 *     with a fuzzy digit-run fallback for formatting drift) is a
 *     heuristic decision, same category as Phase 2's clustering — NOT
 *     re-run here for the same reason. What IS verified: given a CLAIMED
 *     pairing (these two rows are the same invoice), do the row-identity
 *     facts (GSTIN) and tax-head facts at those specific rowIndexes
 *     actually support what's claimed.
 * Both reuse gst-state-codes.js's stateCodeFromGstin/
 * extractStateCodeFromPlaceOfSupply directly rather than reimplementing
 * them — that's a government reference table (39 state/UT codes), not
 * the decision logic being verified; duplicating it independently would
 * risk a transcription error creating noise, not catching a real bug.
 * The actual tax-head CLASSIFICATION (igst/cgst/sgst amounts -> a head
 * label) is independently reimplemented, same as every other phase.
 *
 * Phase 5: RCM — rcm-detector.js's detectRcmForSheet() output, which
 * combines two independent signals per row: the government's own
 * Reverse Charge flag column (checked in priority, when present and
 * recognizable), falling back to a keyword match against rcm-config.js's
 * notified-category list, but ONLY on a field description-field.js has
 * independently judged to genuinely describe what was purchased (not a
 * vendor-name field in disguise — see that file's own docstring for how
 * involved THAT statistical judgment is: constancy-per-GSTIN across
 * repeat transactions). That genuineness judgment is a heuristic, same
 * category as Phase 2's clustering and Phase 4's fuzzy pairing — NOT
 * re-run here. Instead, the detector's OWN already-computed
 * keywordFallbackAvailable flag is taken as a given precondition
 * (scoping where the keyword-based check legitimately applies), while
 * the flag-based signal (fully deterministic, no heuristic involved) and
 * the keyword-scan-given-a-genuine-field (also fully deterministic — a
 * plain priority-ordered substring scan over rcm-config.js's reference
 * category list, reused directly rather than re-transcribed) are BOTH
 * independently re-derived, including a false-negative scan across every
 * row for each signal.
 *
 * Phase 6: period reconciliation (GSTR-1/3B/Books) — a genuinely
 * different workflow (no 2A/Books pair; scans arbitrary sheets/blocks —
 * see gst-period-workflow.js). Its pipeline has TWO very different kinds
 * of layer:
 *   - segmentSheetIntoBlocks (geometric table-boundary detection) and
 *     recognizePeriodBlock (content-based pairType/RCM classification)
 *     are THE most heuristic part of this whole codebase (window-
 *     comparison, density signals, header-shape scoring — see sheet-
 *     block-segmenter.js's own docstring). Re-running these
 *     independently would mean re-implementing that whole heuristic
 *     policy, same reasoning as every "NOT re-run" heuristic in earlier
 *     phases — so this phase does NOT re-derive which blocks exist or
 *     what they are.
 *   - gst-period-reconciliation.js's tolerance/timing-spillover
 *     classification and gst-period-rules.js's Rule 88C/RCM-tier
 *     thresholding, GIVEN an already-extracted { month, sideAValue,
 *     sideBValue } / { month, amount } series, are plain deterministic
 *     arithmetic — exactly like Phase 1/3/4(single-sheet)'s own core
 *     comparisons. Fully independently reimplemented here (own
 *     tolerance/spillover-pairing/Rule-88C/RCM-tier logic), sharing only
 *     the policy constants (PERIOD_NOISE_FLOOR/PERCENT,
 *     RULE_88C_*_THRESHOLD, RCM_MATERIALITY_PERCENT).
 * The raw per-block series (periodSeriesByBlock) is taken as given input
 * — the "already-extracted facts" this phase recomputes FROM, the same
 * role raw sheet cells play in Phase 1. Compares the independently-
 * rebuilt finding set against the ACTUAL periodFindings/rcmFindings as
 * two SETS (keyed by month or by month-pair), which catches both a
 * wrongly-flagged month (false positive) and a silently-missed one
 * (false negative) in one pass — the two-sided version of every other
 * phase's own false-negative scan.
 *
 * "Propose, don't auto-execute" applies here too, in a specific sense:
 * this module never overrides or discards the original detector's
 * verdict when a disagreement is found. Both sides are kept and surfaced
 * for a human to resolve — see docs/ARCHITECTURE-PRINCIPLES.md and
 * mentor-gst-reconciliation-ui.js's "Verification Disagreement" section.
 */

const { DEFAULT_AMOUNT_TOLERANCE } = require("./duplicate-invoice-detector.js");
const { TOLERANCE_FLOOR: RATE_MISMATCH_TOLERANCE_FLOOR, TOLERANCE_PERCENT: RATE_MISMATCH_TOLERANCE_PERCENT } = require("./rate-mismatch-detector.js");
const { TOLERANCE: WRONG_HEAD_TOLERANCE } = require("./wrong-head-detector.js");
const { stateCodeFromGstin, extractStateCodeFromPlaceOfSupply } = require("./gst-state-codes.js");
const { RCM_CATEGORIES } = require("./rcm-config.js");
const { PERIOD_NOISE_FLOOR, PERIOD_NOISE_PERCENT, RCM_MATERIALITY_PERCENT: PERIOD_RCM_MATERIALITY_PERCENT } = require("./gst-period-reconciliation.js");
const { RULE_88C_FLAT_THRESHOLD, RULE_88C_PERCENT_THRESHOLD } = require("./gst-period-rules.js");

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
//
// Mirrors rate-mismatch-detector.js's own combined-tax-mode extension
// (added when that detector was extended for GSTR-2B's raw-export shape
// -- see gstr2b-vs-books-reconciler.js's docstring for the real shape
// this covers): when no split IGST/CGST/SGST is resolved at all, falls
// back to a combined `taxAmount` column instead of silently reading 0.
// columns.taxAmount is checked with loose == null (not === null), same
// footgun-avoidance as the real detector's own fix -- a columns object
// that simply omits the key (every 2A caller, since taxAmount never
// existed as a field until GSTR-2B needed it) must be treated exactly
// like "not identified", not like "identified with a zero value".
function independentlyComputeRateMismatchRow(dataRows, columns, rowIndex) {
  const row = dataRows[rowIndex];
  if (!row) return null;
  const taxableValue = columns.taxableValue !== null && columns.taxableValue !== undefined ? toNumberIndependent(row[columns.taxableValue]) : 0;
  const ratePercent = columns.rate !== null && columns.rate !== undefined ? normalizeRatePercentIndependent(row[columns.rate]) : 0;
  const igst = columns.igst !== null && columns.igst !== undefined ? toNumberIndependent(row[columns.igst]) : 0;
  const cgst = columns.cgst !== null && columns.cgst !== undefined ? toNumberIndependent(row[columns.cgst]) : 0;
  const sgst = columns.sgst !== null && columns.sgst !== undefined ? toNumberIndependent(row[columns.sgst]) : 0;
  const hasSplitTax = (columns.igst !== null && columns.igst !== undefined) || (columns.cgst !== null && columns.cgst !== undefined) || (columns.sgst !== null && columns.sgst !== undefined);
  const actualTotalTax = hasSplitTax ? roundTo2Independent(igst + cgst + sgst) : roundTo2Independent(columns.taxAmount != null ? toNumberIndependent(row[columns.taxAmount]) : 0);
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

/* ============================================================
   Phase 4: Wrong Head (single-sheet + cross-sheet)
   ============================================================ */

// Mirrors wrong-head-detector.js's actualTaxHead() rule -- independently
// reimplemented, same reasoning as every other *Independent helper in
// this file.
function actualTaxHeadIndependent(igst, cgst, sgst) {
  const hasIgst = Math.abs(igst) > WRONG_HEAD_TOLERANCE;
  const hasCgstSgst = Math.abs(cgst) > WRONG_HEAD_TOLERANCE || Math.abs(sgst) > WRONG_HEAD_TOLERANCE;
  if (hasIgst && hasCgstSgst) return "mixed";
  if (hasIgst) return "igst";
  if (hasCgstSgst) return "cgst_sgst";
  return "none";
}

// Mirrors wrong-head-detector.js's own inline expected-head rule (same
// state as Place of Supply -> CGST+SGST, IGST Act Section 8; different
// state -> IGST, IGST Act Section 7) -- independently reimplemented as
// its own function. Null when either state code can't be resolved,
// same as the original (which simply skips the row in that case).
function expectedTaxHeadIndependent(supplierStateCode, placeOfSupplyStateCode) {
  if (!supplierStateCode || !placeOfSupplyStateCode) return null;
  return supplierStateCode === placeOfSupplyStateCode ? "cgst_sgst" : "igst";
}

// Independently re-derives everything detectWrongHead() computes for ONE
// row, straight from the raw sheet -- never from the detector's already-
// computed flagged-item fields. stateCodeFromGstin/
// extractStateCodeFromPlaceOfSupply are reused directly (see this file's
// own docstring, Phase 4 section, for why a reference table is shared
// rather than re-transcribed).
function independentlyComputeWrongHeadRow(dataRows, columns, rowIndex) {
  const row = dataRows[rowIndex];
  if (!row) return null;
  const gstinRaw = columns.gstin !== null && columns.gstin !== undefined ? row[columns.gstin] : null;
  const gstin = gstinRaw ? normalizeGstinIndependent(gstinRaw) : null;
  const placeOfSupplyRaw = columns.placeOfSupply !== null && columns.placeOfSupply !== undefined ? row[columns.placeOfSupply] : null;
  const supplierStateCode = gstin ? stateCodeFromGstin(gstin) : null;
  const placeOfSupplyStateCode = placeOfSupplyRaw !== null && placeOfSupplyRaw !== undefined ? extractStateCodeFromPlaceOfSupply(placeOfSupplyRaw) : null;
  const igst = columns.igst !== null && columns.igst !== undefined ? toNumberIndependent(row[columns.igst]) : 0;
  const cgst = columns.cgst !== null && columns.cgst !== undefined ? toNumberIndependent(row[columns.cgst]) : 0;
  const sgst = columns.sgst !== null && columns.sgst !== undefined ? toNumberIndependent(row[columns.sgst]) : 0;
  const actual = actualTaxHeadIndependent(igst, cgst, sgst);
  const expected = expectedTaxHeadIndependent(supplierStateCode, placeOfSupplyStateCode);
  return { gstin, supplierStateCode, placeOfSupplyStateCode, igst, cgst, sgst, actual, expected };
}

// Which issue (if any) a row's independently recomputed facts warrant --
// null means "not flagged" (either can't judge, nothing charged, or the
// head is correct), mirroring detectWrongHead()'s own early-return
// conditions exactly.
function wrongHeadIssueForRecomputed(recomputed) {
  if (!recomputed.supplierStateCode || !recomputed.placeOfSupplyStateCode) return null;
  if (recomputed.actual === "none") return null;
  if (recomputed.actual === "mixed") return "mixed_tax_heads";
  if (recomputed.actual !== recomputed.expected) return "wrong_head";
  return null;
}

const WRONG_HEAD_FIELDS = ["gstin", "expected", "actual", "supplierStateCode", "placeOfSupplyStateCode", "igst", "cgst", "sgst"];
const WRONG_HEAD_NUMERIC_FIELDS = new Set(["igst", "cgst", "sgst"]);

// sourceInput: { values, headerRowIndex, columns } -- read straight from
// the sheet, never from the detector's already-computed output.
// flagged: detectWrongHead()'s output.flagged.
function verifyWrongHeadFindings(sourceInput, flagged) {
  const columns = sourceInput.columns;
  if (columns.gstin === null || columns.gstin === undefined || columns.placeOfSupply === null || columns.placeOfSupply === undefined) {
    return { results: [], totalChecked: 0, disagreementCount: 0 }; // not applicable -- same gate detectWrongHead() itself uses
  }

  const dataRows = sourceInput.headerRowIndex === -1 ? sourceInput.values : sourceInput.values.slice(sourceInput.headerRowIndex + 1);
  const flaggedRowIndices = new Set(flagged.map((f) => f.rowIndex));

  const results = flagged.map((proposed) => {
    const recomputed = independentlyComputeWrongHeadRow(dataRows, columns, proposed.rowIndex);
    const disagreements = [];
    if (!recomputed) {
      disagreements.push({ field: "rowIndex", proposed: proposed.rowIndex, recomputed: "row not found at this index" });
    } else {
      WRONG_HEAD_FIELDS.forEach((field) => {
        const proposedValue = WRONG_HEAD_NUMERIC_FIELDS.has(field) ? roundTo2Independent(proposed[field]) : proposed[field];
        const recomputedValue = WRONG_HEAD_NUMERIC_FIELDS.has(field) ? roundTo2Independent(recomputed[field]) : recomputed[field];
        const mismatched = WRONG_HEAD_NUMERIC_FIELDS.has(field) ? Math.abs(proposedValue - recomputedValue) > AMOUNT_EPSILON : proposedValue !== recomputedValue;
        if (mismatched) disagreements.push({ field, proposed: proposedValue, recomputed: recomputedValue });
      });
      const recomputedIssue = wrongHeadIssueForRecomputed(recomputed);
      if (recomputedIssue !== proposed.issue) {
        disagreements.push({ field: "issue", proposed: proposed.issue, recomputed: recomputedIssue });
      }
    }
    return { rowIndex: proposed.rowIndex, gstin: proposed.gstin || null, status: disagreements.length === 0 ? "verified" : "disagreement", disagreements };
  });

  // False-negative scan: a row NEVER flagged at all, but whose
  // independently recomputed facts DO warrant a flag -- the same
  // "silently dropped" concern as Phase 1/3's own false-negative checks.
  dataRows.forEach((row, rowIndex) => {
    if (flaggedRowIndices.has(rowIndex)) return;
    const recomputed = independentlyComputeWrongHeadRow(dataRows, columns, rowIndex);
    if (!recomputed) return;
    const issue = wrongHeadIssueForRecomputed(recomputed);
    if (issue) {
      results.push({
        rowIndex,
        gstin: recomputed.gstin,
        status: "disagreement",
        disagreements: [{ field: "missing_from_flagged", proposed: null, recomputed: { issue, expected: recomputed.expected, actual: recomputed.actual } }],
      });
    }
  });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

const CROSS_SHEET_WRONG_HEAD_FIELDS = ["gstr2aHead", "booksHead", "expectedHead", "incorrectSide"];

// gstr2aInput/booksInput: { values, headerRowIndex, columns } -- read
// straight from the sheets, never from the detector's already-computed
// output.
// flagged: detectCrossSheetWrongHead()'s output.flagged. Does NOT re-run
// the invoice-PAIRING step (exact + fuzzy digit-run matching) -- see
// this file's own docstring, Phase 4 section, for why that's out of
// scope. What's checked: given the CLAIMED pairing (gstr2aRowIndex,
// booksRowIndex), do the row-identity and tax-head facts at those
// specific rows actually support what's claimed.
function verifyCrossSheetWrongHeadFindings(gstr2aInput, booksInput, flagged) {
  const gstr2aDataRows = gstr2aInput.headerRowIndex === -1 ? gstr2aInput.values : gstr2aInput.values.slice(gstr2aInput.headerRowIndex + 1);
  const booksDataRows = booksInput.headerRowIndex === -1 ? booksInput.values : booksInput.values.slice(booksInput.headerRowIndex + 1);
  const gstr2aColumns = gstr2aInput.columns;
  const booksColumns = booksInput.columns;

  const results = flagged.map((proposed) => {
    const gRow = gstr2aDataRows[proposed.gstr2aRowIndex];
    const bRow = booksDataRows[proposed.booksRowIndex];
    const disagreements = [];

    if (!gRow || !bRow) {
      disagreements.push({
        field: "rowIndex",
        proposed: "gstr2aRowIndex=" + proposed.gstr2aRowIndex + ", booksRowIndex=" + proposed.booksRowIndex,
        recomputed: "row not found at claimed index",
      });
      return { gstin: proposed.gstin, identifier: proposed.identifier, status: "disagreement", disagreements };
    }

    // Row identity: does the claimed pairing actually point at rows that
    // both carry the claimed GSTIN? (The identifier itself is NOT
    // asserted for equality -- the fuzzy-match fallback deliberately
    // bridges two differently-formatted identifiers for the SAME
    // invoice, e.g. "GSTINV/163" vs "163", so a raw-text mismatch there
    // is the claim being made, not a bug.)
    const gGstin = gstr2aColumns.gstin !== null && gstr2aColumns.gstin !== undefined ? normalizeGstinIndependent(gRow[gstr2aColumns.gstin]) : null;
    const bGstin = booksColumns.gstin !== null && booksColumns.gstin !== undefined ? normalizeGstinIndependent(bRow[booksColumns.gstin]) : null;
    if (gGstin !== proposed.gstin) disagreements.push({ field: "gstr2a.gstin", proposed: proposed.gstin, recomputed: gGstin });
    if (bGstin !== proposed.gstin) disagreements.push({ field: "books.gstin", proposed: proposed.gstin, recomputed: bGstin });

    const gIgst = gstr2aColumns.igst !== null && gstr2aColumns.igst !== undefined ? toNumberIndependent(gRow[gstr2aColumns.igst]) : 0;
    const gCgst = gstr2aColumns.cgst !== null && gstr2aColumns.cgst !== undefined ? toNumberIndependent(gRow[gstr2aColumns.cgst]) : 0;
    const gSgst = gstr2aColumns.sgst !== null && gstr2aColumns.sgst !== undefined ? toNumberIndependent(gRow[gstr2aColumns.sgst]) : 0;
    const bIgst = booksColumns.igst !== null && booksColumns.igst !== undefined ? toNumberIndependent(bRow[booksColumns.igst]) : 0;
    const bCgst = booksColumns.cgst !== null && booksColumns.cgst !== undefined ? toNumberIndependent(bRow[booksColumns.cgst]) : 0;
    const bSgst = booksColumns.sgst !== null && booksColumns.sgst !== undefined ? toNumberIndependent(bRow[booksColumns.sgst]) : 0;

    const recomputed = {
      gstr2aHead: actualTaxHeadIndependent(gIgst, gCgst, gSgst),
      booksHead: actualTaxHeadIndependent(bIgst, bCgst, bSgst),
    };

    const placeOfSupplyRaw = gstr2aColumns.placeOfSupply !== null && gstr2aColumns.placeOfSupply !== undefined ? gRow[gstr2aColumns.placeOfSupply] : null;
    const supplierStateCode = gGstin ? stateCodeFromGstin(gGstin) : null;
    const placeOfSupplyStateCode = placeOfSupplyRaw !== null && placeOfSupplyRaw !== undefined ? extractStateCodeFromPlaceOfSupply(placeOfSupplyRaw) : null;
    recomputed.expectedHead = expectedTaxHeadIndependent(supplierStateCode, placeOfSupplyStateCode);

    recomputed.incorrectSide = null;
    if (recomputed.expectedHead) {
      if (recomputed.gstr2aHead === recomputed.expectedHead && recomputed.booksHead !== recomputed.expectedHead) recomputed.incorrectSide = "books";
      else if (recomputed.booksHead === recomputed.expectedHead && recomputed.gstr2aHead !== recomputed.expectedHead) recomputed.incorrectSide = "gstr2a";
    }

    CROSS_SHEET_WRONG_HEAD_FIELDS.forEach((field) => {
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

/* ============================================================
   Phase 5: RCM
   ============================================================ */

const RCM_YES_VALUES = new Set(["y", "yes", "true", "1"]);
const RCM_NO_VALUES = new Set(["n", "no", "false", "0"]);

// Mirrors rcm-detector.js's normalizeFlag()/readReverseChargeFlag() rule
// -- independently reimplemented, same reasoning as every other
// *Independent helper in this file.
function readReverseChargeFlagIndependent(row, columns) {
  if (columns.reverseCharge === null || columns.reverseCharge === undefined) return null;
  const raw = String(row[columns.reverseCharge] === null || row[columns.reverseCharge] === undefined ? "" : row[columns.reverseCharge]).trim().toLowerCase();
  if (RCM_YES_VALUES.has(raw)) return true;
  if (RCM_NO_VALUES.has(raw)) return false;
  return null;
}

// Mirrors rcm-detector.js's supplierIsUnregistered() rule.
function supplierIsUnregisteredIndependent(row, columns) {
  if (columns.gstin === null || columns.gstin === undefined) return true;
  const gstinRaw = row[columns.gstin];
  return !gstinRaw || String(gstinRaw).trim() === "";
}

// Mirrors rcm-detector.js's matchRcmKeyword() rule -- a plain, fully
// deterministic priority-ordered substring scan (NOT the statistical
// "is this column a genuine description field" judgment, which is out
// of scope -- see this file's own docstring, Phase 5 section). Reuses
// RCM_CATEGORIES directly rather than re-transcribing it, same
// reasoning as Phase 4 reusing the state-code reference table.
function matchRcmKeywordIndependent(descriptionText, row, columns) {
  if (!descriptionText) return null;
  const text = String(descriptionText).toLowerCase();
  for (const category of RCM_CATEGORIES) {
    if (!category.keywords.some((kw) => text.includes(kw))) continue;
    if (category.requiresUnregisteredSupplier && !supplierIsUnregisteredIndependent(row, columns)) continue;
    return category;
  }
  return null;
}

// Mirrors rcm-detector.js's detectRcmForRow() priority order exactly:
// the flag signal wins outright when present and recognizable (even an
// explicit "N" blocks the keyword fallback); keyword matching only
// applies when the flag is absent/unrecognized.
// descriptionColumnIndex: null means "don't attempt keyword matching for
// this sheet" -- the caller decides this from the detector's OWN
// keywordFallbackAvailable determination (see verifyRcmFindings below).
function independentlyComputeRcmForRow(row, columns, descriptionColumnIndex) {
  const flag = readReverseChargeFlagIndependent(row, columns);
  if (flag !== null) {
    return { isRcm: flag, source: "reverse_charge_flag", matchedCategory: null };
  }
  if (descriptionColumnIndex !== null && descriptionColumnIndex !== undefined) {
    const matchedCategory = matchRcmKeywordIndependent(row[descriptionColumnIndex], row, columns);
    if (matchedCategory) return { isRcm: true, source: "keyword_match", matchedCategory };
  }
  return { isRcm: false, source: "no_signal", matchedCategory: null };
}

function independentlyReadRcmGstin(row, columns) {
  if (columns.gstin === null || columns.gstin === undefined) return null;
  const raw = row[columns.gstin];
  return raw && String(raw).trim() !== "" ? normalizeGstinIndependent(raw) : null;
}

// sourceInput: { values, headerRowIndex, columns } -- read straight from
// the sheet, never from the detector's already-computed output.
// rcmResult: detectRcmForSheet()'s FULL output ({ flagged,
// keywordFallbackAvailable, keywordFallbackReason, flagSignalAvailable })
// -- not just .flagged, since keywordFallbackAvailable is needed as the
// given precondition described in this file's own docstring above.
function verifyRcmFindings(sourceInput, rcmResult) {
  const dataRows = sourceInput.headerRowIndex === -1 ? sourceInput.values : sourceInput.values.slice(sourceInput.headerRowIndex + 1);
  const columns = sourceInput.columns;
  const flagged = (rcmResult && rcmResult.flagged) || [];
  const descriptionColumnIndex = rcmResult && rcmResult.keywordFallbackAvailable && columns.particulars !== null && columns.particulars !== undefined ? columns.particulars : null;

  const flaggedRowIndices = new Set(flagged.map((f) => f.rowIndex));

  const results = flagged.map((proposed) => {
    const row = dataRows[proposed.rowIndex];
    const disagreements = [];
    if (!row) {
      disagreements.push({ field: "rowIndex", proposed: proposed.rowIndex, recomputed: "row not found at this index" });
      return { rowIndex: proposed.rowIndex, gstin: proposed.gstin || null, status: "disagreement", disagreements };
    }

    const recomputed = independentlyComputeRcmForRow(row, columns, descriptionColumnIndex);

    if (!recomputed.isRcm) {
      disagreements.push({ field: "isRcm", proposed: true, recomputed: false });
    } else if (recomputed.source !== proposed.source) {
      disagreements.push({ field: "source", proposed: proposed.source, recomputed: recomputed.source });
    }

    const proposedCategoryId = proposed.matchedCategory ? proposed.matchedCategory.id : null;
    const recomputedCategoryId = recomputed.matchedCategory ? recomputed.matchedCategory.id : null;
    if (proposedCategoryId !== recomputedCategoryId) {
      disagreements.push({ field: "matchedCategory.id", proposed: proposedCategoryId, recomputed: recomputedCategoryId });
    }

    // gstin: null is a MEANINGFUL claimed value here (unregistered
    // supplier), not "missing data" -- see rcm-detector.js's own comment.
    const recomputedGstin = independentlyReadRcmGstin(row, columns);
    if (recomputedGstin !== (proposed.gstin || null)) {
      disagreements.push({ field: "gstin", proposed: proposed.gstin, recomputed: recomputedGstin });
    }

    return { rowIndex: proposed.rowIndex, gstin: proposed.gstin || null, status: disagreements.length === 0 ? "verified" : "disagreement", disagreements };
  });

  // False-negative scan across every unflagged row, for BOTH signals at
  // once (independentlyComputeRcmForRow already encodes the same
  // flag-beats-keyword priority as the real detector) -- the same
  // "silently dropped" concern as every other phase's own scan.
  dataRows.forEach((row, rowIndex) => {
    if (flaggedRowIndices.has(rowIndex)) return;
    const recomputed = independentlyComputeRcmForRow(row, columns, descriptionColumnIndex);
    if (recomputed.isRcm) {
      results.push({
        rowIndex,
        gstin: independentlyReadRcmGstin(row, columns),
        status: "disagreement",
        disagreements: [{ field: "missing_from_flagged", proposed: null, recomputed: { source: recomputed.source, matchedCategoryId: recomputed.matchedCategory ? recomputed.matchedCategory.id : null } }],
      });
    }
  });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

// rcmBySource: the SAME array shape mentorComputeGstReconciliation()
// already builds -- [{ sheetName, role, values, headerRowIndex, columns,
// result: { flagged, keywordFallbackAvailable, ... } }, ...], one entry
// per source sheet.
function verifyRcmBySource(rcmBySource) {
  const results = [];
  (rcmBySource || []).forEach((source) => {
    if (!source.result) return;
    const sourceInput = { values: source.values, headerRowIndex: source.headerRowIndex, columns: source.columns };
    const perSourceResults = verifyRcmFindings(sourceInput, source.result).results;
    perSourceResults.forEach((r) => results.push({ ...r, sheetName: source.sheetName }));
  });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

/* ============================================================
   Phase 6: period reconciliation (GSTR-1/3B/Books)
   ============================================================ */

// Mirrors gst-period-reconciliation.js's toleranceFor()/isWithinTolerance()
// -- independently reimplemented, sharing only the policy constants.
function toleranceForPeriodIndependent(scale) {
  return Math.max(PERIOD_NOISE_FLOOR, Math.abs(scale) * PERIOD_NOISE_PERCENT);
}
function isWithinPeriodToleranceIndependent(amount, scale) {
  return Math.abs(amount) <= toleranceForPeriodIndependent(scale);
}

// Mirrors gst-period-reconciliation.js's comparePeriod().
function comparePeriodIndependent(month, sideAValue, sideBValue) {
  const diff = sideAValue - sideBValue;
  const scale = Math.max(Math.abs(sideAValue), Math.abs(sideBValue));
  return { month, sideAValue, sideBValue, diff, scale, reconciled: isWithinPeriodToleranceIndependent(diff, scale) };
}

// Mirrors gst-period-reconciliation.js's reconcilePeriodSeries() --
// including the adjacent-pair, first-come-first-served spillover-
// claiming logic. This IS independently reimplemented (unlike Phase 2's
// clustering or Phase 4's fuzzy pairing) because it's plain deterministic
// arithmetic+policy, not a statistical/fuzzy judgment call — the exact
// same reasoning that put Rate Mismatch and single-sheet Wrong Head in
// the "fully re-derived" category rather than the "facts only" one.
function reconcilePeriodSeriesIndependent(periods) {
  const comparisons = periods.map((p) => ({ ...comparePeriodIndependent(p.month, p.sideAValue, p.sideBValue), spilloverPairId: null }));

  const spilloverPairs = [];
  for (let i = 0; i < comparisons.length - 1; i++) {
    const a = comparisons[i];
    const b = comparisons[i + 1];
    if (a.spilloverPairId !== null || b.spilloverPairId !== null) continue;
    if (a.reconciled || b.reconciled) continue;
    if (a.diff === 0 || b.diff === 0) continue;
    if (Math.sign(a.diff) === Math.sign(b.diff)) continue;

    const net = a.diff + b.diff;
    const combinedScale = Math.max(a.scale, b.scale);
    if (!isWithinPeriodToleranceIndependent(net, combinedScale)) continue;

    const pairId = spilloverPairs.length;
    spilloverPairs.push({ months: [a.month, b.month], diffs: [a.diff, b.diff], net, pairId });
    a.spilloverPairId = pairId;
    b.spilloverPairId = pairId;
  }

  return { comparisons, spilloverPairs };
}

// Mirrors gst-period-rules.js's checkRule88CThreshold().
function checkRule88CThresholdIndependent(gstr1Liability, gstr3bLiability) {
  const excess = gstr1Liability - gstr3bLiability;
  if (excess <= 0) return { triggered: false };
  const threshold = Math.min(RULE_88C_FLAT_THRESHOLD, Math.abs(gstr3bLiability) * RULE_88C_PERCENT_THRESHOLD);
  return { triggered: excess > threshold, excess, threshold };
}

// Mirrors gst-period-rules.js's buildPeriodFindings() -- same shape,
// minus the citation text (boilerplate legal prose per pairType, not a
// computed fact worth comparing field-by-field).
function buildPeriodFindingsIndependent(pairType, taxHead, periods) {
  const { comparisons, spilloverPairs } = reconcilePeriodSeriesIndependent(periods);
  const findings = [];
  const emittedSpilloverPairIds = new Set();

  for (const c of comparisons) {
    if (c.reconciled) continue;

    if (c.spilloverPairId !== null) {
      if (emittedSpilloverPairIds.has(c.spilloverPairId)) continue;
      emittedSpilloverPairIds.add(c.spilloverPairId);
      const pair = spilloverPairs.find((p) => p.pairId === c.spilloverPairId);
      findings.push({ kind: "timing_spillover", pairType, taxHead, months: pair.months, diffs: pair.diffs, net: pair.net });
      continue;
    }

    const finding = { kind: "period_difference", pairType, taxHead, month: c.month, sideAValue: c.sideAValue, sideBValue: c.sideBValue, diff: c.diff, scale: c.scale };
    if (pairType === "gstr1_vs_gstr3b") {
      const rule88c = checkRule88CThresholdIndependent(c.sideAValue, c.sideBValue);
      if (rule88c.triggered) finding.rule88c = rule88c;
    }
    findings.push(finding);
  }

  return findings;
}

// Mirrors gst-period-reconciliation.js's rankRcmPeriodsByMateriality().
function rankRcmPeriodsByMaterialityIndependent(periods) {
  const annualTotal = periods.reduce((sum, p) => sum + Math.abs(p.amount), 0);
  const threshold = annualTotal * PERIOD_RCM_MATERIALITY_PERCENT;
  return periods.map((p) => ({ month: p.month, amount: p.amount, tier: Math.abs(p.amount) >= threshold ? 1 : 3 }));
}

function buildRcmFindingsIndependent(periods) {
  return rankRcmPeriodsByMaterialityIndependent(periods).map((r) => ({ kind: "rcm_liability", month: r.month, amount: r.amount, tier: r.tier }));
}

function periodFindingKey(f) {
  if (f.kind === "period_difference") return "diff::" + f.month;
  if (f.kind === "timing_spillover") return "spillover::" + f.months.join(",");
  return "unknown::" + JSON.stringify(f);
}

// One comparison-kind entry from periodSeriesByBlock (gst-period-
// workflow.js's own raw-series output — the "already-extracted facts"
// this phase recomputes FROM, same role raw sheet cells play in Phase
// 1) -> { results, totalChecked, disagreementCount } for JUST this
// block/taxHead. claimedFindings: the SUBSET of the real periodFindings
// array sharing this series' (sheetName, blockIndex, taxHead) — the
// caller (verifyPeriodFindings below) does that filtering, since a real
// file can have two different blocks sharing the same pairType/taxHead
// (see gst-period-workflow.js's own docstring).
function verifyPeriodSeriesFindings(series, claimedFindings) {
  const recomputedFindings = buildPeriodFindingsIndependent(series.pairType, series.taxHead, series.periods);
  const claimedByKey = new Map(claimedFindings.map((f) => [periodFindingKey(f), f]));
  const recomputedByKey = new Map(recomputedFindings.map((f) => [periodFindingKey(f), f]));
  const allKeys = new Set([...claimedByKey.keys(), ...recomputedByKey.keys()]);

  const results = [];
  for (const key of allKeys) {
    const claimed = claimedByKey.get(key) || null;
    const recomputed = recomputedByKey.get(key) || null;
    const disagreements = [];

    if (!claimed) {
      // False negative: independently, this month/pair DOES warrant a
      // finding, but it's silently missing from the real output.
      disagreements.push({ field: "missing_from_findings", proposed: null, recomputed });
    } else if (!recomputed) {
      // False positive: claimed as a finding, but independently this
      // month/pair does NOT warrant one (e.g. actually within tolerance).
      disagreements.push({ field: "should_not_be_flagged", proposed: claimed, recomputed: null });
    } else if (claimed.kind === "period_difference") {
      ["sideAValue", "sideBValue", "diff", "scale"].forEach((field) => {
        const proposedValue = roundTo2Independent(claimed[field]);
        const recomputedValue = roundTo2Independent(recomputed[field]);
        if (Math.abs(proposedValue - recomputedValue) > AMOUNT_EPSILON) {
          disagreements.push({ field, proposed: proposedValue, recomputed: recomputedValue });
        }
      });
      const claimedRule88c = !!(claimed.rule88c && claimed.rule88c.triggered);
      const recomputedRule88c = !!(recomputed.rule88c && recomputed.rule88c.triggered);
      if (claimedRule88c !== recomputedRule88c) {
        disagreements.push({ field: "rule88c.triggered", proposed: claimedRule88c, recomputed: recomputedRule88c });
      }
    } else if (claimed.kind === "timing_spillover") {
      const proposedNet = roundTo2Independent(claimed.net);
      const recomputedNet = roundTo2Independent(recomputed.net);
      if (Math.abs(proposedNet - recomputedNet) > AMOUNT_EPSILON) {
        disagreements.push({ field: "net", proposed: proposedNet, recomputed: recomputedNet });
      }
    }

    results.push({
      sheetName: series.sheetName,
      blockIndex: series.blockIndex,
      pairType: series.pairType,
      taxHead: series.taxHead,
      findingKey: key,
      status: disagreements.length === 0 ? "verified" : "disagreement",
      disagreements,
    });
  }

  return results;
}

// periodFindings: gst-period-workflow.js's own periodFindings output
// (each finding already tagged with sheetName/blockIndex).
// periodSeriesByBlock: gst-period-workflow.js's own raw-series output.
function verifyPeriodFindings(periodFindings, periodSeriesByBlock) {
  const claimedByBlockKey = new Map();
  (periodFindings || []).forEach((f) => {
    const key = f.sheetName + "::" + f.blockIndex + "::" + f.taxHead;
    if (!claimedByBlockKey.has(key)) claimedByBlockKey.set(key, []);
    claimedByBlockKey.get(key).push(f);
  });

  const results = [];
  (periodSeriesByBlock || [])
    .filter((s) => s.kind === "comparison")
    .forEach((series) => {
      const key = series.sheetName + "::" + series.blockIndex + "::" + series.taxHead;
      const claimed = claimedByBlockKey.get(key) || [];
      results.push(...verifyPeriodSeriesFindings(series, claimed));
    });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

// rcmFindings: gst-period-workflow.js's own rcmFindings output (each
// finding tagged with sheetName/blockIndex).
// periodSeriesByBlock: gst-period-workflow.js's own raw-series output.
function verifyRcmPeriodFindings(rcmFindings, periodSeriesByBlock) {
  const claimedByBlockKey = new Map();
  (rcmFindings || []).forEach((f) => {
    const key = f.sheetName + "::" + f.blockIndex;
    if (!claimedByBlockKey.has(key)) claimedByBlockKey.set(key, []);
    claimedByBlockKey.get(key).push(f);
  });

  const results = [];
  (periodSeriesByBlock || [])
    .filter((s) => s.kind === "rcm")
    .forEach((series) => {
      const key = series.sheetName + "::" + series.blockIndex;
      const claimed = claimedByBlockKey.get(key) || [];
      const recomputed = buildRcmFindingsIndependent(series.periods);

      const claimedByMonth = new Map(claimed.map((f) => [f.month, f]));
      const recomputedByMonth = new Map(recomputed.map((f) => [f.month, f]));
      const allMonths = new Set([...claimedByMonth.keys(), ...recomputedByMonth.keys()]);

      for (const month of allMonths) {
        const c = claimedByMonth.get(month) || null;
        const r = recomputedByMonth.get(month) || null;
        const disagreements = [];

        if (!c) {
          disagreements.push({ field: "missing_from_findings", proposed: null, recomputed: r });
        } else if (!r) {
          disagreements.push({ field: "should_not_be_flagged", proposed: c, recomputed: null });
        } else {
          const proposedAmount = roundTo2Independent(c.amount);
          const recomputedAmount = roundTo2Independent(r.amount);
          if (Math.abs(proposedAmount - recomputedAmount) > AMOUNT_EPSILON) {
            disagreements.push({ field: "amount", proposed: proposedAmount, recomputed: recomputedAmount });
          }
          if (c.tier !== r.tier) {
            disagreements.push({ field: "tier", proposed: c.tier, recomputed: r.tier });
          }
        }

        results.push({
          sheetName: series.sheetName,
          blockIndex: series.blockIndex,
          month,
          status: disagreements.length === 0 ? "verified" : "disagreement",
          disagreements,
        });
      }
    });

  return {
    results,
    totalChecked: results.length,
    disagreementCount: results.filter((r) => r.status === "disagreement").length,
  };
}

// proposal: gst-period-workflow.js's computeGstPeriodReconciliation()
// output ({ periodFindings, rcmFindings, periodSeriesByBlock, ... }) --
// the same object mentor-gst-period-reconciliation-ui.js already builds.
function verifyGstPeriodReconciliation(proposal) {
  const periodFindingsVerification = verifyPeriodFindings(proposal.periodFindings || [], proposal.periodSeriesByBlock || []);
  const rcmFindingsVerification = verifyRcmPeriodFindings(proposal.rcmFindings || [], proposal.periodSeriesByBlock || []);
  return {
    periodFindingsVerification,
    rcmFindingsVerification,
    totalChecked: periodFindingsVerification.totalChecked + rcmFindingsVerification.totalChecked,
    disagreementCount: periodFindingsVerification.disagreementCount + rcmFindingsVerification.disagreementCount,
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
    verifyWrongHeadFindings,
    verifyCrossSheetWrongHeadFindings,
    actualTaxHeadIndependent,
    expectedTaxHeadIndependent,
    verifyRcmFindings,
    verifyRcmBySource,
    readReverseChargeFlagIndependent,
    matchRcmKeywordIndependent,
    verifyGstPeriodReconciliation,
    verifyPeriodFindings,
    verifyRcmPeriodFindings,
    comparePeriodIndependent,
    reconcilePeriodSeriesIndependent,
    checkRule88CThresholdIndependent,
    buildPeriodFindingsIndependent,
    rankRcmPeriodsByMaterialityIndependent,
  };
}
