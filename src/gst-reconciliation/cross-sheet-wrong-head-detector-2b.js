/*
 * cross-sheet-wrong-head-detector-2b.js
 * -----------------------------------------
 * Invoice-level Wrong Head check ACROSS 2B and Books — the gstr2b_vs_books
 * sibling of cross-sheet-wrong-head-detector.js (2A-vs-Books), following
 * the same per-workflow-file convention as extra-invoice-detector-2b.js.
 *
 * Reuses, unchanged, buildInvoiceIndex/buildDigitRunIndex/
 * buildPureNumericIndex/findFuzzyMatchKey (already fully generic — no 2A-
 * specific behavior in any of them) and actualTaxHead from wrong-head-
 * detector.js. Only the outer orchestration is written fresh, for the same
 * two reasons as its Extra-in-2B sibling: 2B-flavored field naming
 * (gstr2bRowIndex, gstr2bHead, incorrectSide: "gstr2b", gstr2b: {...}), and
 * the ONE new requirement neither the 2A version nor row-level Wrong Head's
 * own guard (wrong-head-detector-2b.js) had to handle quite this way — this
 * check compares ACTUAL heads on BOTH sides for the SAME invoice, so it
 * needs the 2B side to have real split IGST/CGST/SGST to mean anything at
 * all. A combined-tax 2B sheet has nothing to compare, full stop (not even
 * a coarser combined-total version makes sense here — "wrong head" is
 * inherently a per-head question), so this returns { applicable: false }
 * up front for that shape, exactly the "explicitly skipped, not silently
 * degraded" requirement from the phase plan.
 *
 * "Which side is wrong" is determined the same way the 2A version
 * determines it — from the 2B sheet's OWN supplier-state-vs-Place-of-
 * Supply data (2B carries Place of Supply; Books never does — see gst-
 * role-recognizer.js). If that can't be resolved, the incorrect side is
 * reported as undetermined rather than guessed.
 */

const { buildInvoiceIndex, buildDigitRunIndex, buildPureNumericIndex, findFuzzyMatchKey } = require("./cross-sheet-wrong-head-detector.js");
const { actualTaxHead } = require("./wrong-head-detector.js");
const { stateCodeFromGstin, extractStateCodeFromPlaceOfSupply } = require("./gst-state-codes.js");
const { hasSplitTaxColumns } = require("./gstr2b-vs-books-reconciler.js");

// gstr2bInput/booksInput: { values, headerRowIndex, columns } — same
// identifyGstColumns() shape used throughout the GST pipeline.
function detectCrossSheetWrongHeadGstr2b(gstr2bInput, booksInput) {
  if (!hasSplitTaxColumns(gstr2bInput.columns)) {
    return {
      applicable: false,
      reason: "GSTR-2B sheet has only a combined Tax Amount column, not split IGST/CGST/SGST — there is no per-head figure on the 2B side to compare against Books",
      flagged: [],
    };
  }

  const gstr2bIndex = buildInvoiceIndex(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns);
  const booksIndex = buildInvoiceIndex(booksInput.values, booksInput.headerRowIndex, booksInput.columns);

  if (!gstr2bIndex || !booksIndex) {
    return { applicable: false, reason: "no GSTIN + Invoice/Voucher Number column identified on both sheets — nothing to match invoices on", flagged: [] };
  }

  const gstr2bDigitRunIndex = buildDigitRunIndex(gstr2bIndex);
  const booksDigitRunIndex = buildDigitRunIndex(booksIndex);
  const booksPureNumericIndex = buildPureNumericIndex(booksIndex);

  const flagged = [];
  let matchedInvoiceCount = 0;
  let ambiguousCount = 0;

  for (const [key, gstr2bRows] of gstr2bIndex) {
    let booksRows = booksIndex.get(key);
    if (!booksRows) {
      const fuzzyKey = findFuzzyMatchKey(gstr2bRows[0].gstin, gstr2bRows[0].identifier, gstr2bDigitRunIndex, booksDigitRunIndex, booksPureNumericIndex);
      booksRows = fuzzyKey ? booksIndex.get(fuzzyKey) : null;
    }
    if (!booksRows) continue; // not present in Books at all — Extra-in-2B territory, not this rule's concern

    if (gstr2bRows.length !== 1 || booksRows.length !== 1) {
      ambiguousCount++;
      continue;
    }
    matchedInvoiceCount++;

    const g = gstr2bRows[0];
    const b = booksRows[0];

    const gstr2bHead = actualTaxHead(g.igst, g.cgst, g.sgst);
    const booksHead = actualTaxHead(b.igst, b.cgst, b.sgst);

    if (gstr2bHead === "none" || booksHead === "none" || gstr2bHead === "mixed" || booksHead === "mixed") continue;
    if (gstr2bHead === booksHead) continue;

    const supplierStateCode = stateCodeFromGstin(g.gstin);
    const placeOfSupplyStateCode = g.placeOfSupply !== null ? extractStateCodeFromPlaceOfSupply(g.placeOfSupply) : null;
    let expectedHead = null;
    let incorrectSide = null;
    if (supplierStateCode && placeOfSupplyStateCode) {
      expectedHead = supplierStateCode === placeOfSupplyStateCode ? "cgst_sgst" : "igst";
      if (gstr2bHead === expectedHead && booksHead !== expectedHead) incorrectSide = "books";
      else if (booksHead === expectedHead && gstr2bHead !== expectedHead) incorrectSide = "gstr2b";
    }

    flagged.push({
      gstin: g.gstin,
      identifier: g.identifier,
      gstr2bRowIndex: g.rowIndex,
      booksRowIndex: b.rowIndex,
      gstr2bHead,
      booksHead,
      expectedHead,
      incorrectSide,
      gstr2b: { igst: g.igst, cgst: g.cgst, sgst: g.sgst },
      books: { igst: b.igst, cgst: b.cgst, sgst: b.sgst },
    });
  }

  return { applicable: true, flagged, matchedInvoiceCount, ambiguousCount };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { detectCrossSheetWrongHeadGstr2b };
}
