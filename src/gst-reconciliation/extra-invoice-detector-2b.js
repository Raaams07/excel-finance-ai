/*
 * extra-invoice-detector-2b.js
 * ---------------------------------------
 * Invoice-level Extra-in-2B / Extra-in-Books detection — the GSTR-2B-vs-
 * Books sibling of extra-invoice-detector.js (2A-vs-Books), following this
 * codebase's own convention of a separate file per workflow rather than
 * parameterizing a shared one for workflow-specific comparison policy (see
 * gstr2a-vs-books-reconciler.js's docstring for why).
 *
 * Reuses, unchanged, the SAME generic matching primitives
 * extra-invoice-detector.js itself reuses from cross-sheet-wrong-head-
 * detector.js (buildInvoiceIndex, buildDigitRunIndex, buildPureNumericIndex,
 * findFuzzyMatchKey — none of which have any 2A/2B-specific behavior baked
 * in) and extra-invoice-detector.js's own resolveMutuallyUniquePairs (the
 * subtle bipartite "never guess when ambiguous" pairing logic). Only the
 * OUTER orchestration — field naming, and the tax-mode-aware corroboration
 * this file needs that the 2A version never had to — is written fresh
 * here. See extra-invoice-detector.js's own docstring for the full
 * rationale behind each matching tier (fuzzy digit-run bridging, the
 * short-identifier tiebreak, invoice-number normalization, possible
 * matches) — all of that reasoning applies identically here; only the
 * naming and the split/combined-tax handling differ.
 *
 * TAX-MODE AWARENESS (the one genuine behavioral difference from the 2A
 * version): whether the 2B side has split IGST/CGST/SGST or only a
 * combined Tax Amount (see gstr2b-vs-books-reconciler.js's own docstring
 * for the two real-world shapes this covers) is decided ONCE per run via
 * hasSplitTaxColumns(), not per row — it's a property of the recognized
 * sheet's columns, not something that varies row to row. Every
 * corroboration check in this file branches on that single flag:
 *   - split mode: compares IGST/CGST/SGST individually (±₹1 each),
 *     byte-identical bar to the 2A version.
 *   - combined mode: compares ONE combined total (±₹1) — 2B's Tax Amount
 *     against IGST+CGST+SGST summed on whichever side has them (Books
 *     always does; 2B does too when in split mode, for consistency).
 * Books itself is ALWAYS treated as split-tax capable (purchase-register
 * role recognition already requires at least one of IGST/CGST/SGST — same
 * assumption gstr2b-vs-books-reconciler.js's Step 1 makes), so its own
 * combinedTax is always derivable regardless of which mode the 2B side is
 * in.
 */

const { buildInvoiceIndex, buildDigitRunIndex, buildPureNumericIndex, findFuzzyMatchKey } = require("./cross-sheet-wrong-head-detector.js");
const { invoiceNumbersMatch } = require("./invoice-number-normalizer.js");
const { parseDateValue } = require("./duplicate-invoice-detector.js");
const { normalizeNumericIdentifier, resolveMutuallyUniquePairs, TIEBREAK_AMOUNT_TOLERANCE, TIEBREAK_DATE_TOLERANCE_DAYS } = require("./extra-invoice-detector.js");
const { hasSplitTaxColumns } = require("./gstr2b-vs-books-reconciler.js");

function toNumber(value) {
  if (typeof value === "number") return value;
  if (value === "" || value === null || value === undefined) return 0;
  const parsed = parseFloat(String(value).replace(/[,$£€¥%()]/g, ""));
  return isNaN(parsed) ? 0 : parsed;
}

// Both signals required — an amount match alone, or a date match alone,
// isn't "confident" on its own for a bare 2-3 digit identifier. Doesn't
// touch tax fields at all, so this is identical in both tax modes —
// duplicated (not imported) since it's small and extra-invoice-
// detector.js doesn't export it separately from its exported pairing
// helper.
function amountAndDateCorroborate(a, b) {
  if (Math.abs(a.taxableValue - b.taxableValue) > TIEBREAK_AMOUNT_TOLERANCE) return false;
  if (!a.date || !b.date) return false;
  return daysBetween(a.date, b.date) <= TIEBREAK_DATE_TOLERANCE_DAYS;
}

function daysBetween(d1, d2) {
  return Math.abs(d1.getTime() - d2.getTime()) / 86400000;
}

// splitTax: whether the 2B-side row in THIS pairing came from a split-tax
// sheet. Books' row always carries real igst/cgst/sgst regardless, so
// combined-mode comparison always has a real total to compare against.
function amountAndTaxCorroborate(a, b, splitTax) {
  if (Math.abs(a.taxableValue - b.taxableValue) > TIEBREAK_AMOUNT_TOLERANCE) return false;
  if (splitTax) {
    return Math.abs(a.igst - b.igst) <= TIEBREAK_AMOUNT_TOLERANCE && Math.abs(a.cgst - b.cgst) <= TIEBREAK_AMOUNT_TOLERANCE && Math.abs(a.sgst - b.sgst) <= TIEBREAK_AMOUNT_TOLERANCE;
  }
  return Math.abs(a.combinedTax - b.combinedTax) <= TIEBREAK_AMOUNT_TOLERANCE;
}

function groupByNormalizedIdentifier(rows) {
  const groups = new Map();
  for (const r of rows) {
    const norm = normalizeNumericIdentifier(r.identifier);
    if (norm === null) continue;
    const groupKey = r.gstin + "::" + norm;
    if (!groups.has(groupKey)) groups.set(groupKey, []);
    groups.get(groupKey).push(r);
  }
  return groups;
}

function resolveShortIdentifierTiebreaksAcrossGroups(extraIn2B, extraInBooks) {
  const gstr2bGroups = groupByNormalizedIdentifier(extraIn2B);
  const booksGroups = groupByNormalizedIdentifier(extraInBooks);

  const resolvedGstr2bRows = new Set();
  const resolvedBooksRows = new Set();
  for (const [groupKey, gstr2bCandidates] of gstr2bGroups) {
    const booksCandidates = booksGroups.get(groupKey);
    if (!booksCandidates) continue;
    const { resolvedA, resolvedB } = resolveMutuallyUniquePairs(gstr2bCandidates, booksCandidates, amountAndDateCorroborate);
    for (const r of resolvedA) resolvedGstr2bRows.add(r);
    for (const r of resolvedB) resolvedBooksRows.add(r);
  }
  return { resolvedGstr2bRows, resolvedBooksRows };
}

function groupByGstin(rows) {
  const groups = new Map();
  for (const r of rows) {
    if (!groups.has(r.gstin)) groups.set(r.gstin, []);
    groups.get(r.gstin).push(r);
  }
  return groups;
}

function resolveInvoiceNumberNormalizationAcrossGroups(extraIn2B, extraInBooks, splitTax) {
  const gstr2bGroups = groupByGstin(extraIn2B);
  const booksGroups = groupByGstin(extraInBooks);

  const resolvedGstr2bRows = new Set();
  const resolvedBooksRows = new Set();
  for (const [gstin, gstr2bCandidates] of gstr2bGroups) {
    const booksCandidates = booksGroups.get(gstin);
    if (!booksCandidates) continue;
    const isMatch = (g, b) => invoiceNumbersMatch(g.identifier, b.identifier) && amountAndTaxCorroborate(g, b, splitTax);
    const { resolvedA, resolvedB } = resolveMutuallyUniquePairs(gstr2bCandidates, booksCandidates, isMatch);
    for (const r of resolvedA) resolvedGstr2bRows.add(r);
    for (const r of resolvedB) resolvedBooksRows.add(r);
  }
  return { resolvedGstr2bRows, resolvedBooksRows };
}

// Every row with a valid GSTIN, regardless of whether it has a usable
// identifier — mirrors extra-invoice-detector.js's collectRowsWithGstin.
// splitTax: whether THIS sheet's own columns are split or combined.
function collectRowsWithGstin(values, headerRowIndex, columns, splitTax) {
  const identifierCol = columns.invoiceNumber !== null ? columns.invoiceNumber : columns.voucherNumber;
  const dateCol = columns.dateColumns && columns.dateColumns.length > 0 ? columns.dateColumns[0] : null;
  const dataRows = headerRowIndex === -1 ? values : values.slice(headerRowIndex + 1);
  const rows = [];
  dataRows.forEach((row, i) => {
    const gstinRaw = row[columns.gstin];
    if (!gstinRaw || String(gstinRaw).trim() === "") return;
    const igst = splitTax && columns.igst !== null ? toNumber(row[columns.igst]) : 0;
    const cgst = splitTax && columns.cgst !== null ? toNumber(row[columns.cgst]) : 0;
    const sgst = splitTax && columns.sgst !== null ? toNumber(row[columns.sgst]) : 0;
    const combinedTax = splitTax ? igst + cgst + sgst : columns.taxAmount !== null ? toNumber(row[columns.taxAmount]) : 0;
    rows.push({
      rowIndex: i,
      gstin: String(gstinRaw).trim().toUpperCase(),
      identifier: identifierCol !== null ? String(row[identifierCol] || "").trim().toUpperCase() : "",
      taxableValue: columns.taxableValue !== null ? toNumber(row[columns.taxableValue]) : 0,
      igst,
      cgst,
      sgst,
      combinedTax,
      date: dateCol !== null ? parseDateValue(row[dateCol]) : null,
    });
  });
  return rows;
}

function sameCalendarMonth(d1, d2) {
  if (!d1 || !d2) return false;
  return d1.getUTCFullYear() === d2.getUTCFullYear() && d1.getUTCMonth() === d2.getUTCMonth();
}

function possibleMatchCorroborate(a, b, splitTax) {
  return amountAndTaxCorroborate(a, b, splitTax) && sameCalendarMonth(a.date, b.date);
}

function possibleMatchReason(g, b) {
  if (!g.identifier && !b.identifier) return "Invoice/voucher number blank on both sides";
  if (!b.identifier) return "Books invoice/voucher number is blank";
  if (!g.identifier) return "2B invoice number is blank";
  return "Invoice numbers don't match ('" + g.identifier + "' vs '" + b.identifier + "')";
}

function resolvePossibleMatchesAcrossGroups(gstr2bCandidates, booksCandidates, splitTax) {
  const gstr2bGroups = groupByGstin(gstr2bCandidates);
  const booksGroups = groupByGstin(booksCandidates);

  const resolvedGstr2bRows = new Set();
  const resolvedBooksRows = new Set();
  const possibleMatches = [];
  for (const [gstin, gCandidates] of gstr2bGroups) {
    const bCandidates = booksGroups.get(gstin);
    if (!bCandidates) continue;
    const isMatch = (g, b) => possibleMatchCorroborate(g, b, splitTax);
    const { resolvedA, resolvedB, pairs } = resolveMutuallyUniquePairs(gCandidates, bCandidates, isMatch);
    for (const r of resolvedA) resolvedGstr2bRows.add(r);
    for (const r of resolvedB) resolvedBooksRows.add(r);
    for (const { a, b } of pairs) {
      possibleMatches.push({
        gstin,
        gstr2bIdentifier: a.identifier,
        gstr2bRowIndex: a.rowIndex,
        gstr2b: { taxableValue: a.taxableValue, igst: a.igst, cgst: a.cgst, sgst: a.sgst, combinedTax: a.combinedTax },
        booksIdentifier: b.identifier,
        booksRowIndex: b.rowIndex,
        books: { taxableValue: b.taxableValue, igst: b.igst, cgst: b.cgst, sgst: b.sgst, combinedTax: b.combinedTax },
        reason: possibleMatchReason(a, b),
      });
    }
  }
  possibleMatches.sort((x, y) => x.gstin.localeCompare(y.gstin) || x.gstr2bRowIndex - y.gstr2bRowIndex);
  return { resolvedGstr2bRows, resolvedBooksRows, possibleMatches };
}

// gstr2bInput/booksInput: { values, headerRowIndex, columns } — same
// identifyGstColumns() shape used throughout the GST pipeline.
// options.gstr2bExcludedRowIndices / options.booksExcludedRowIndices:
// optional Set<number> of 0-based data-row indices (per sheet) already
// classified as RCM this run — same convention/rationale as
// extra-invoice-detector.js's own RCM exclusion.
function detectInvoiceLevelExtrasGstr2b(gstr2bInput, booksInput, options) {
  const opts = options || {};
  const gstr2bExcluded = opts.gstr2bExcludedRowIndices || new Set();
  const booksExcluded = opts.booksExcludedRowIndices || new Set();
  const splitTax = hasSplitTaxColumns(gstr2bInput.columns);

  const gstr2bIndex = buildInvoiceIndex(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns);
  const booksIndex = buildInvoiceIndex(booksInput.values, booksInput.headerRowIndex, booksInput.columns);

  if (!gstr2bIndex || !booksIndex) {
    return { applicable: false, reason: "no GSTIN + Invoice/Voucher Number column identified on both sheets — nothing to match invoices on", taxComparisonMode: splitTax ? "split" : "combined", extraIn2B: [], extraInBooks: [], possibleMatches: [] };
  }

  // buildInvoiceIndex() reads igst/cgst/sgst directly off columns — in
  // combined-tax mode those are all 0 for every 2B row (no split columns
  // to read), so its rows need combinedTax filled in separately here
  // before any corroboration check runs.
  function annotateCombinedTax(index, ownSplitTax, columns, values, headerRowIndex) {
    if (ownSplitTax) {
      for (const rows of index.values()) for (const r of rows) r.combinedTax = r.igst + r.cgst + r.sgst;
      return;
    }
    const dataRows = headerRowIndex === -1 ? values : values.slice(headerRowIndex + 1);
    for (const rows of index.values()) {
      for (const r of rows) {
        r.combinedTax = columns.taxAmount !== null ? toNumber(dataRows[r.rowIndex][columns.taxAmount]) : 0;
      }
    }
  }
  annotateCombinedTax(gstr2bIndex, splitTax, gstr2bInput.columns, gstr2bInput.values, gstr2bInput.headerRowIndex);
  annotateCombinedTax(booksIndex, true, booksInput.columns, booksInput.values, booksInput.headerRowIndex);

  const gstr2bDigitRunIndex = buildDigitRunIndex(gstr2bIndex);
  const gstr2bPureNumericIndex = buildPureNumericIndex(gstr2bIndex);
  const booksDigitRunIndex = buildDigitRunIndex(booksIndex);
  const booksPureNumericIndex = buildPureNumericIndex(booksIndex);

  const extraIn2B = [];
  for (const [key, rows] of gstr2bIndex) {
    const counterpartRows = booksIndex.get(key);
    if (!counterpartRows) {
      if (findFuzzyMatchKey(rows[0].gstin, rows[0].identifier, gstr2bDigitRunIndex, booksDigitRunIndex, booksPureNumericIndex)) continue;
      for (const r of rows) {
        if (gstr2bExcluded.has(r.rowIndex)) continue;
        extraIn2B.push(r);
      }
      continue;
    }
    if (rows.length === 1 && counterpartRows.length === 1) continue;
    for (const r of rows) {
      if (gstr2bExcluded.has(r.rowIndex)) continue;
      if (counterpartRows.some((b) => amountAndTaxCorroborate(r, b, splitTax))) continue;
      extraIn2B.push(r);
    }
  }
  extraIn2B.sort((a, b) => a.gstin.localeCompare(b.gstin) || a.rowIndex - b.rowIndex);

  const extraInBooks = [];
  for (const [key, rows] of booksIndex) {
    const counterpartRows = gstr2bIndex.get(key);
    if (!counterpartRows) {
      if (findFuzzyMatchKey(rows[0].gstin, rows[0].identifier, booksDigitRunIndex, gstr2bDigitRunIndex, gstr2bPureNumericIndex)) continue;
      for (const r of rows) {
        if (booksExcluded.has(r.rowIndex)) continue;
        extraInBooks.push(r);
      }
      continue;
    }
    if (rows.length === 1 && counterpartRows.length === 1) continue;
    for (const r of rows) {
      if (booksExcluded.has(r.rowIndex)) continue;
      if (counterpartRows.some((g) => amountAndTaxCorroborate(r, g, splitTax))) continue;
      extraInBooks.push(r);
    }
  }
  extraInBooks.sort((a, b) => a.gstin.localeCompare(b.gstin) || a.rowIndex - b.rowIndex);

  const shortIdTiebreak = resolveShortIdentifierTiebreaksAcrossGroups(extraIn2B, extraInBooks);
  const afterShortIdTiebreakIn2B = extraIn2B.filter((r) => !shortIdTiebreak.resolvedGstr2bRows.has(r));
  const afterShortIdTiebreakInBooks = extraInBooks.filter((r) => !shortIdTiebreak.resolvedBooksRows.has(r));

  const invoiceNumberNormalization = resolveInvoiceNumberNormalizationAcrossGroups(afterShortIdTiebreakIn2B, afterShortIdTiebreakInBooks, splitTax);
  const finalExtraIn2B = afterShortIdTiebreakIn2B.filter((r) => !invoiceNumberNormalization.resolvedGstr2bRows.has(r));
  const finalExtraInBooks = afterShortIdTiebreakInBooks.filter((r) => !invoiceNumberNormalization.resolvedBooksRows.has(r));

  const blankGstr2bRows = collectRowsWithGstin(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns, splitTax).filter(
    (r) => r.identifier === "" && !gstr2bExcluded.has(r.rowIndex)
  );
  const blankBooksRows = collectRowsWithGstin(booksInput.values, booksInput.headerRowIndex, booksInput.columns, true).filter(
    (r) => r.identifier === "" && !booksExcluded.has(r.rowIndex)
  );
  const possibleMatchResult = resolvePossibleMatchesAcrossGroups(finalExtraIn2B.concat(blankGstr2bRows), finalExtraInBooks.concat(blankBooksRows), splitTax);
  const trulyFinalExtraIn2B = finalExtraIn2B.filter((r) => !possibleMatchResult.resolvedGstr2bRows.has(r));
  const trulyFinalExtraInBooks = finalExtraInBooks.filter((r) => !possibleMatchResult.resolvedBooksRows.has(r));

  return {
    applicable: true,
    taxComparisonMode: splitTax ? "split" : "combined",
    extraIn2B: trulyFinalExtraIn2B,
    extraInBooks: trulyFinalExtraInBooks,
    possibleMatches: possibleMatchResult.possibleMatches,
    gstr2bInvoiceKeyCount: gstr2bIndex.size,
    booksInvoiceKeyCount: booksIndex.size,
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { detectInvoiceLevelExtrasGstr2b };
}
