/*
 * gst-period-reconciliation.js
 * --------------------------------
 * Defines what "reconciled" means for a month x tax-head x source-pair
 * comparison — the GSTR-1-vs-3B / GSTR-1-vs-Books / GSTR-3B-vs-Books
 * comparison grain (see sheet-block-segmenter.js's docstring for why this
 * reconciliation is structurally unlike GSTR-2A-vs-Books: no invoice-level
 * matching, just one row per month with two sides to compare).
 *
 * Two distinct questions, deliberately kept separate:
 *
 * 1. TOLERANCE — is a single month's difference just paise-level float
 *    noise, or a real discrepancy worth a reviewer's attention?
 *    Deliberately does NOT reuse rate-mismatch-detector.js's 1%-of-
 *    expected convention here — that number was tuned for a SINGLE
 *    invoice line's tax, where "the expected value" is one line item.
 *    Applied naively to a MONTHLY AGGREGATE (potentially hundreds of
 *    invoices summed together), 1% of the total is far too loose: on the
 *    real motivating file, 1% of a single month's ~₹1.4M CGST total is
 *    ~₹13,800 — comfortably large enough to swallow the June credit-note
 *    miss (a real, traceable ~₹2,334 tax difference) as if it were noise.
 *    That's not a hypothetical risk; it's what an early version of this
 *    module actually did on this exact file before the gap below was
 *    measured directly.
 *
 *    Instead: tolerance = max(₹PERIOD_NOISE_FLOOR, PERIOD_NOISE_PERCENT of
 *    the larger side) — a small, mostly-FLAT threshold, not a percentage-
 *    dominated one. Measured directly against every real diff across
 *    every block/tax-head in GST_Reco_Sheeet_up_to_Dec.xlsx: genuine
 *    accumulated float/rounding noise never exceeds ~₹9 (many invoices'
 *    paise-level rounding summed together); every genuine, traceable
 *    issue in the same file is ≥~₹2,333 — a ~260x gap with nothing in
 *    between. PERIOD_NOISE_FLOOR sits comfortably inside that gap. The
 *    small percentage term is a defensive safety margin for a much larger
 *    book than this one (more invoices summed could plausibly accumulate
 *    somewhat more float noise), not the dominant term the way
 *    MATERIALITY_PERCENT is at the line-item grain.
 *
 * 2. TIMING SPILLOVER — two ADJACENT months that are each individually
 *    material (fail #1 on their own) but whose difference is opposite in
 *    sign and cancels out almost completely when summed. This is the real
 *    pattern behind a return filed in the wrong period: a supply
 *    genuinely reported a month late shows as a shortfall in the correct
 *    month and an equal-and-opposite excess in the following one. The
 *    real motivating case (GST_Reco_Sheeet_up_to_Dec.xlsx, INWARDS,
 *    GSTR-3B vs Books, CGST/SGST): November is short by ~₹890,693,
 *    December is over by ~₹890,690 — net difference across the two
 *    months together is ~₹2.83, i.e. reconciled. Flagging November and
 *    December as two independent, unrelated ~₹890K discrepancies would be
 *    actively misleading — it's one filing-timing issue, not two data
 *    problems.
 *
 * Deliberately scoped to ADJACENT months only (not scanning further apart)
 * — the far more common real case is a return filed a few days into the
 * next period, right after a deadline. A correction landing 2+ months
 * later is a real possibility this doesn't attempt to catch; expanding
 * the search window is a defensible future addition, not something this
 * first pass claims to solve.
 *
 * Diffs must always be computed here from each side's own raw reported
 * value, never read from a source workbook's own pre-computed "Diff"
 * column — a real file's own diff column was found blank for a month
 * with a genuine, sizeable difference (a spreadsheet formula gap, not a
 * zero), which would have silently hidden a real discrepancy if trusted.
 *
 * No GST-legal-rule tags live here (Section 37/39, Rule 88C/DRC-01B
 * etc.) — this module only decides "does this need a human's attention",
 * not "which law does this cite." That's the next, separate layer, once
 * this tolerance/timing foundation is in place -- consistent with
 * sheet-block-segmenter.js's own "geometry before meaning" sequencing for
 * this same build.
 *
 * 3. RCM (no comparison pair) — "reconciled" doesn't apply at all. The
 *    real motivating file's RCM sub-block (INWARDS, rows 20-33) is
 *    single-sided: a month-by-month reverse-charge liability listing with
 *    no second side stacked alongside it to compare against — see
 *    sheet-block-segmenter.js's own docstring for why this block's shape
 *    is deliberately distinct from the other three (a single-row header,
 *    no group-label row, no comparison-pair columns at all). Forcing a
 *    two-sided tolerance/spillover check onto it would be inventing a
 *    comparison that doesn't exist in the data.
 *
 *    The real question for RCM is MATERIALITY, not reconciliation — is
 *    this month's self-assessed liability large enough to be a priority
 *    review item? This mirrors gst-report-writer.js's own existing RCM
 *    tiering (tier 1 vs tier 3, `writeRcmSheet`) for the GSTR-2A-vs-Books
 *    workflow, reusing that SAME 1% MATERIALITY_PERCENT figure — not
 *    PERIOD_NOISE_PERCENT above, which answers a different question
 *    (distinguishing real signal from float noise). RCM figures are
 *    deliberately, individually reported amounts, never accumulated
 *    rounding noise, so there's nothing to filter out as noise here; the
 *    only question is priority. The reference scale is the RCM series'
 *    own annual total, since no external "whole reconciliation" total is
 *    available at this comparison grain.
 */

// ₹25 — comfortably above the ~₹9 max accumulated float noise actually
// observed across the real motivating file, comfortably below the
// ~₹2,333 smallest genuine issue observed in the same file. See this
// file's own docstring for the measurement and why the LINE-ITEM-grain
// MATERIALITY_PERCENT (1%) is the wrong tool at this aggregate grain.
const PERIOD_NOISE_FLOOR = 25;
// 0.01% — two orders of magnitude tighter than MATERIALITY_PERCENT,
// deliberately: a small proportional safety margin for a much larger book
// than the one this was measured against, not the binding term for a
// typical file (PERIOD_NOISE_FLOOR is expected to dominate in practice).
const PERIOD_NOISE_PERCENT = 0.0001;

// Same 1% figure as gst-report-writer.js's own MATERIALITY_PERCENT — a
// priority/materiality question (RCM), not a noise-tolerance one, so the
// line-item-grain percentage is the right tool here, unlike
// PERIOD_NOISE_PERCENT above.
const RCM_MATERIALITY_PERCENT = 0.01;

function toleranceFor(scale) {
  return Math.max(PERIOD_NOISE_FLOOR, Math.abs(scale) * PERIOD_NOISE_PERCENT);
}

function isWithinTolerance(amount, scale) {
  return Math.abs(amount) <= toleranceFor(scale);
}

// Compares one month's two reported sides for one tax head. Diff is
// always sideA - sideB, computed here directly from the raw values —
// never trust a pre-computed diff column. Retains the raw sideA/sideB
// values (not just diff/scale) because at least one downstream rule
// (Rule 88C — see gst-period-rules.js) needs the absolute GSTR-3B
// liability itself, not just how far apart the two sides are.
// -> { month, sideAValue, sideBValue, diff, scale, reconciled }
function comparePeriod(month, sideAValue, sideBValue) {
  const diff = sideAValue - sideBValue;
  const scale = Math.max(Math.abs(sideAValue), Math.abs(sideBValue));
  return { month, sideAValue, sideBValue, diff, scale, reconciled: isWithinTolerance(diff, scale) };
}

// periods: [{ month, sideAValue, sideBValue }, ...] in chronological
// order, ALL for the same tax head and source pair (e.g. every month's
// CGST, GSTR-3B vs Books) — call once per tax head, not once for a whole
// block's worth of columns at once, since a timing issue in one tax head
// says nothing about another (the real case above affects CGST/SGST but
// not IGST in the same months).
//
// -> { comparisons: [...comparePeriod() output, plus spilloverPairId when
//      part of a detected pair], spilloverPairs: [{ months: [a, b], diffs:
//      [diffA, diffB], net }, ...] }
function reconcilePeriodSeries(periods) {
  const comparisons = periods.map((p) => ({ ...comparePeriod(p.month, p.sideAValue, p.sideBValue), spilloverPairId: null }));

  const spilloverPairs = [];
  for (let i = 0; i < comparisons.length - 1; i++) {
    const a = comparisons[i];
    const b = comparisons[i + 1];
    if (a.spilloverPairId !== null || b.spilloverPairId !== null) continue; // one side already claimed by an earlier adjacent pair -- first-come-first-served, chronological
    if (a.reconciled || b.reconciled) continue; // not both independently material -- nothing to explain away
    if (Math.sign(a.diff) === Math.sign(b.diff)) continue; // same direction -- not offsetting, not a timing pattern
    if (a.diff === 0 || b.diff === 0) continue; // Math.sign(0) === 0 would otherwise trivially "match" either sign above

    const net = a.diff + b.diff;
    const combinedScale = Math.max(a.scale, b.scale);
    if (!isWithinTolerance(net, combinedScale)) continue; // opposite signs, but doesn't actually cancel out -- two real issues, not one timing shift

    const pairId = spilloverPairs.length;
    spilloverPairs.push({ months: [a.month, b.month], diffs: [a.diff, b.diff], net, pairId });
    a.spilloverPairId = pairId;
    b.spilloverPairId = pairId;
  }

  return { comparisons, spilloverPairs };
}

// periods: [{ month, amount }, ...] -- a single-sided RCM liability
// series, no second side to compare against (see this file's own
// docstring section 3). Ranks by MATERIALITY, not reconciled-ness: tier 1
// (priority review) if the month's amount is at least 1% of the series'
// own annual total, tier 3 otherwise -- mirrors gst-report-writer.js's
// existing RCM tiering for the GSTR-2A-vs-Books workflow.
// -> [{ month, amount, tier }, ...]
function rankRcmPeriodsByMateriality(periods) {
  const annualTotal = periods.reduce((sum, p) => sum + Math.abs(p.amount), 0);
  const threshold = annualTotal * RCM_MATERIALITY_PERCENT;
  return periods.map((p) => ({ month: p.month, amount: p.amount, tier: Math.abs(p.amount) >= threshold ? 1 : 3 }));
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    PERIOD_NOISE_FLOOR,
    PERIOD_NOISE_PERCENT,
    RCM_MATERIALITY_PERCENT,
    isWithinTolerance,
    comparePeriod,
    reconcilePeriodSeries,
    rankRcmPeriodsByMateriality,
  };
}
