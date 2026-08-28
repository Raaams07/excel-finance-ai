/*
 * gst-role-recognizer.js
 * ------------------------
 * Scores a sheet against known GST "roles" — a GSTR-2A-style export
 * (auto-drafted by the government from suppliers' own GSTR-1 filings, per
 * CGST Rule 60) or a purchase-register-style internal bookkeeping record
 * (the account a business is legally required to maintain under CGST Rule
 * 56) — using structural shape and standardized GST/accounting vocabulary,
 * never any file-specific data.
 *
 * Both roles share a lot of surface structure (GSTIN column, tax columns,
 * amounts) since they describe the same underlying purchases. What tells
 * them apart is which SIDE of the paperwork each one is: GSTR-2A is a
 * government report about what SUPPLIERS reported (so it carries
 * supplier-facing concepts — Trade/Legal Name, Place of Supply, Invoice
 * Type, Filing Period — that only make sense in a government e-return, and
 * never carries internal bookkeeping concepts like a Voucher Number, since
 * that's the buyer's own internal reference, not something a supplier's
 * filing would report). A purchase register is the mirror image — it's
 * internal bookkeeping, so it carries Voucher Number/Particulars and never
 * carries the government-report-only fields. Each rule below is grounded
 * in that real distinction, not in any one company's spreadsheet layout.
 *
 * Architected for extension: this file only knows about GST_ROLES named
 * here. A later workflow (e.g. GSTR-1 vs GSTR-3B) adds its own new role
 * names and rule sets alongside these, not a rewrite of this scoring
 * mechanism — see gst-workflows.js for how roles compose into workflows.
 */

const { identifyGstColumns } = require("./gst-column-identifier.js");

const GST_ROLES = ["gstr2a", "gstr2b", "purchase_register"];

const MIN_SCORE_TO_RECOGNIZE = 5;
const MIN_MARGIN_TO_RECOGNIZE = 2;
// Margin required for "high" confidence (below this but still recognized is
// "medium") — pulled out as a named constant because it now does double
// duty: it also draws the line for when a gstr2a/gstr2b result is trusted
// to auto-classify versus routed to the ambiguous-role fallback prompt (see
// ambiguousBetween below) — "both signals required for automatic
// high-confidence classification" means exactly this margin.
const HIGH_CONFIDENCE_MARGIN = 4;

// True for either ordering of the pair — the two roles confirmed, on a real
// client workbook, to score close enough to each other that "medium"
// confidence isn't trustworthy enough to auto-classify without asking (a
// split-tax GSTR-2B reconciliation export scored gstr2a:14 / gstr2b:11 —
// margin 3, comfortably clearing MIN_MARGIN_TO_RECOGNIZE and returning a
// confident-looking but WRONG "gstr2a" result).
function isGstr2aGstr2bPair(roleA, roleB) {
  return (roleA === "gstr2a" && roleB === "gstr2b") || (roleA === "gstr2b" && roleB === "gstr2a");
}

const ROLE_LABELS = {
  gstr2a: "GSTR-2A (auto-drafted supplier data)",
  gstr2b: "GSTR-2B (ITC statement / 2B-reconciliation export)",
  purchase_register: "Purchase Register (Books)",
  unknown: "Not recognized as GST data",
};

const ROLE_RULES = {
  gstr2a: [
    { weight: 3, label: "has a column matching the legal GSTIN format", test: (cols) => cols.gstin !== null },
    { weight: 2, label: "has a Taxable Value column", test: (cols) => cols.taxableValue !== null },
    {
      weight: 3,
      label: "has at least two of IGST/CGST/SGST identified (inter-state vs intra-state tax split required by GST law)",
      test: (cols) => [cols.igst, cols.cgst, cols.sgst].filter((v) => v !== null).length >= 2,
    },
    { weight: 2, label: "has an Invoice Number column", test: (cols) => cols.invoiceNumber !== null },
    { weight: 2, label: "has a Trade/Legal Name column (supplier-reported identity — only meaningful in a government return)", test: (cols) => cols.tradeLegalName !== null },
    {
      weight: 2,
      label: "has a government-return-only column (Place of Supply / Invoice Type / Filing Period)",
      test: (cols) => cols.placeOfSupply !== null || cols.invoiceType !== null || cols.filingPeriod !== null,
    },
    {
      // Negative: these are the buyer's OWN internal bookkeeping reference
      // numbers — a supplier's GSTR-1 filing (which is what 2A is drafted
      // from) has no way to know or report them.
      weight: -5,
      label: "has internal-bookkeeping-only columns (Voucher Number / Particulars) that a government return would never carry",
      test: (cols) => cols.voucherNumber !== null || cols.particulars !== null,
    },
    {
      // Negative: a raw GSTR-2A export never carries a combined Tax Amount
      // column (2A always splits IGST/CGST/SGST) or Get-in/Reconcile-in-
      // period columns (a 2B-reconciliation tool's own timing tracking,
      // not a government-portal field at all) — pulls 2A's score down
      // specifically on 2B-shaped sheets without affecting real 2A files.
      weight: -4,
      label: "has 2B-reconciliation-specific columns (combined Tax Amount, or Get-in-period/Reconcile-in-period) that a raw GSTR-2A export never carries",
      test: (cols) => cols.taxAmount !== null || cols.getInPeriod !== null || cols.reconcileInPeriod !== null,
    },
  ],
  // GSTR-2B: the auto-generated monthly ITC statement (or a reconciliation
  // tool's own 2B-derived export). Shares most vocabulary with GSTR-2A
  // (both are supplier-side, government-return-shaped data — Trade/Legal
  // Name, Place of Supply, Filing Period, never Voucher Number/Particulars)
  // but is told apart by the two structural signals confirmed against real
  // files: a raw portal 2B detail sheet (B2B, B2B-CDNR, ECO, ISD, IMPG,
  // Debit notes) reports ONE combined Tax Amount per row rather than 2A's
  // split IGST/CGST/SGST; a 2B-reconciliation tool's own export instead
  // carries Get-in-period/Reconcile-in-period timing columns that no raw
  // 2A or Books sheet has any reason to carry. Either signal alone is
  // enough — a sheet doesn't need both.
  gstr2b: [
    { weight: 3, label: "has a column matching the legal GSTIN format", test: (cols) => cols.gstin !== null },
    { weight: 2, label: "has a Taxable Value column", test: (cols) => cols.taxableValue !== null },
    {
      weight: 3,
      label: "has a combined Tax Amount column (GSTR-2B's own single-figure tax presentation, unlike 2A/Books' separate IGST/CGST/SGST columns)",
      test: (cols) => cols.taxAmount !== null,
    },
    {
      weight: 3,
      label: "has a Get-in-period or Reconcile-in-period column (GSTR-2B-vs-Books reconciliation-specific timing tracking)",
      test: (cols) => cols.getInPeriod !== null || cols.reconcileInPeriod !== null,
    },
    { weight: 2, label: "has an Invoice Number column", test: (cols) => cols.invoiceNumber !== null },
    { weight: 2, label: "has a Trade/Legal Name column (supplier-reported identity — only meaningful in a government return)", test: (cols) => cols.tradeLegalName !== null },
    {
      weight: 2,
      label: "has a government-return-only column (Place of Supply / Invoice Type / Filing Period)",
      test: (cols) => cols.placeOfSupply !== null || cols.invoiceType !== null || cols.filingPeriod !== null,
    },
    {
      // Negative: same reasoning as gstr2a's own rule — internal
      // bookkeeping references never appear in supplier-sourced data.
      weight: -5,
      label: "has internal-bookkeeping-only columns (Voucher Number / Particulars) that a government-sourced 2B file would never carry",
      test: (cols) => cols.voucherNumber !== null || cols.particulars !== null,
    },
  ],
  purchase_register: [
    { weight: 2, label: "has a date column", test: (cols) => cols.dateColumns.length > 0 },
    { weight: 3, label: "has a Voucher Number column (internal bookkeeping reference)", test: (cols) => cols.voucherNumber !== null },
    { weight: 2, label: "has a Particulars/Narration column (internal bookkeeping)", test: (cols) => cols.particulars !== null },
    { weight: 3, label: "has a column matching the legal GSTIN format", test: (cols) => cols.gstin !== null },
    { weight: 2, label: "has a Taxable Value column", test: (cols) => cols.taxableValue !== null },
    { weight: 1, label: "has at least one of IGST/CGST/SGST identified", test: (cols) => [cols.igst, cols.cgst, cols.sgst].some((v) => v !== null) },
    {
      // Negative: a business's own purchase ledger has no reason to record
      // fields that only exist because a return was filed on the GST portal.
      weight: -4,
      label: "has government-return-only columns (Place of Supply / Invoice Type / Filing Period) that an internal ledger would never carry",
      test: (cols) => cols.placeOfSupply !== null || cols.invoiceType !== null || cols.filingPeriod !== null,
    },
  ],
};

function scoreRole(identifiedColumns, role) {
  const rules = ROLE_RULES[role];
  const matchedRules = [];
  let score = 0;
  for (const rule of rules) {
    if (rule.test(identifiedColumns)) {
      score += rule.weight;
      matchedRules.push({ label: rule.label, weight: rule.weight });
    }
  }
  return { score, matchedRules };
}

// Strong-negative-weight threshold shared with each role's own rule set
// above (-4 and -5 are the two negative weights in use) — a rule at or
// below this isn't just "doesn't help," it's specifically designed to fire
// when a sheet carries a signal that belongs to a DIFFERENT role, so a
// match here is a genuine structural contradiction, not a coin flip.
const CONTRADICTION_WEIGHT_THRESHOLD = -4;

// Used by the ambiguous-role fallback UI AFTER a user picks a role for a
// sheet gst-role-recognizer.js couldn't confidently place itself: does the
// role they picked have its own strong-negative rule actually firing on
// this sheet's real columns? If so, that's the same evidence the recognizer
// itself would have used to argue against that role — worth surfacing back
// to the user before their answer is remembered, not silently accepted.
// Returns the contradicting rule ({label, weight}) or null.
function findContradictingRoleSignal(role, columns) {
  const rules = ROLE_RULES[role] || [];
  for (const rule of rules) {
    if (rule.weight <= CONTRADICTION_WEIGHT_THRESHOLD && rule.test(columns)) {
      return { label: rule.label, weight: rule.weight };
    }
  }
  return null;
}

// A sheet with no GSTIN column at all isn't either role — both a GSTR-2A
// export and a purchase register are, by definition, per-supplier records,
// and the GSTIN is the one field GST law requires to identify a supplier.
function recognizeGstRole(sheetSignals, values, headerRowIndex) {
  const columns = identifyGstColumns(sheetSignals, values, headerRowIndex);

  if (columns.gstin === null) {
    return { role: "unknown", label: ROLE_LABELS.unknown, confidence: "none", scores: {}, matchedRules: [], columns, reason: "no column matches the legal GSTIN format", ambiguousBetween: null };
  }

  const scored = GST_ROLES.map((role) => ({ role, ...scoreRole(columns, role) }));
  scored.sort((a, b) => b.score - a.score);

  const scores = {};
  scored.forEach((s) => (scores[s.role] = Math.round(s.score * 100) / 100));

  const best = scored[0];
  const runnerUp = scored[1];
  const margin = best.score - runnerUp.score;

  // Populated whenever the top two candidates are specifically gstr2a and
  // gstr2b and the margin between them isn't enough for HIGH confidence —
  // covers both the "too close to even call it 'unknown' vs 'recognized'"
  // case AND the case where a role IS confidently (medium) returned below
  // but shouldn't be auto-trusted. Left null for every other situation
  // (fully unrecognized sheets, purchase_register involved, high-confidence
  // gstr2a/gstr2b) so nothing else about this function's behavior changes.
  const ambiguousBetween =
    best.score >= MIN_SCORE_TO_RECOGNIZE && isGstr2aGstr2bPair(best.role, runnerUp.role) && margin < HIGH_CONFIDENCE_MARGIN
      ? [best.role, runnerUp.role]
      : null;

  if (best.score < MIN_SCORE_TO_RECOGNIZE || margin < MIN_MARGIN_TO_RECOGNIZE) {
    return {
      role: "unknown",
      label: ROLE_LABELS.unknown,
      confidence: "none",
      scores,
      matchedRules: [],
      columns,
      reason:
        best.score < MIN_SCORE_TO_RECOGNIZE
          ? `no role scored at least ${MIN_SCORE_TO_RECOGNIZE} (best was ${best.role} at ${scores[best.role]})`
          : `${best.role} (${scores[best.role]}) didn't clear ${runnerUp.role} (${scores[runnerUp.role]}) by the required margin of ${MIN_MARGIN_TO_RECOGNIZE}`,
      ambiguousBetween,
    };
  }

  const confidence = margin >= HIGH_CONFIDENCE_MARGIN ? "high" : "medium";

  return {
    role: best.role,
    label: ROLE_LABELS[best.role],
    confidence,
    scores,
    matchedRules: best.matchedRules,
    columns,
    ambiguousBetween,
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    recognizeGstRole,
    GST_ROLES,
    ROLE_LABELS,
    ROLE_RULES,
    MIN_SCORE_TO_RECOGNIZE,
    MIN_MARGIN_TO_RECOGNIZE,
    HIGH_CONFIDENCE_MARGIN,
    findContradictingRoleSignal,
  };
}
