/*
 * gst-period-rules.js
 * -----------------------
 * Law-tagged findings for the GSTR-1/3B/Books period-comparison grain —
 * turns gst-period-reconciliation.js's pure tolerance/timing-
 * spillover/RCM-materiality results into citation-tagged findings, one
 * per pair type. Mirrors this codebase's existing convention (see
 * rcm-detector.js, ineligible-itc-detector.js, wrong-head-detector.js,
 * and gst-report-writer.js's `legalCitation` field) of attaching a plain-
 * language citation to every flagged item, never a bare number with no
 * explanation of why it matters.
 *
 * Each pair type cites a DIFFERENT legal basis, because they're
 * genuinely different obligations, not interchangeable copies of the
 * same rule:
 *
 * - GSTR-1 vs GSTR-3B: CGST Act Section 37 (GSTR-1 furnishing) and
 *   Section 39 (GSTR-3B furnishing) — both returns must reflect the same
 *   underlying supplies. This is also the ONE pair with its own separate,
 *   legally-DEFINED compliance threshold on top of ordinary materiality:
 *   Rule 88C / Form DRC-01B (CGST Rules, inserted w.e.f. 26-12-2022) —
 *   the GST portal's own automated liability-mismatch check. It only
 *   fires when GSTR-1's declared liability EXCEEDS GSTR-3B's (an under-
 *   payment risk to revenue, not the reverse) by more than the LOWER of
 *   ₹1,00,000 or 20% of the GSTR-3B liability. This is a genuinely
 *   different, stricter, DIRECTIONAL bar than this file's own noise
 *   tolerance (gst-period-reconciliation.js's PERIOD_NOISE_FLOOR/
 *   PERCENT) — a month can be "real, not noise" without yet crossing
 *   Rule 88C's specific threshold, and a month crossing Rule 88C's
 *   threshold means the portal itself may already have auto-issued
 *   DRC-01B and started a 7-day clock before GSTR-1 filing gets blocked.
 *
 * - GSTR-1 vs Books: Section 37 (GSTR-1 furnishing) and Section 35
 *   (accounts and records) — GSTR-1 must be supported by the taxpayer's
 *   own books.
 *
 * - GSTR-3B vs Books: Section 39 (GSTR-3B furnishing) and Section 35
 *   (accounts and records) — same idea, for GSTR-3B.
 *
 * - RCM: Section 9(3)/9(4) CGST Act and Section 5(3)/5(4) IGST Act —
 *   reused VERBATIM from rcm-detector.js's own citation, since RCM's
 *   legal basis doesn't change just because this is a different
 *   workflow. See gst-period-reconciliation.js's own docstring for why
 *   RCM gets materiality tiering here, not a reconciled/mismatched call —
 *   there's no comparison pair to reconcile against.
 *
 * TIMING SPILLOVER gets its own citation angle, independent of pair type:
 * CGST Act Section 39(9) explicitly permits rectifying an omission or
 * incorrect particular in a LATER period's return (subject to interest
 * under Section 50), up to 30 November following the financial year end
 * or the annual return, whichever is earlier — and does NOT apply if the
 * error was first discovered via scrutiny/audit/inspection/enforcement,
 * not the taxpayer's own review. This is exactly the legal shape of "a
 * return filed a period late is a normal, permitted correction, not
 * inherently a violation" — which is why a detected spillover pair is
 * framed as worth confirming with the client, not flagged the same way
 * an unexplained standalone difference is.
 *
 * "Propose, don't auto-execute" (see docs/ARCHITECTURE-PRINCIPLES.md)
 * applies here exactly as it does everywhere else in this codebase: these
 * are findings for a human reviewer, never a determination that
 * something IS a violation, and nothing here writes to the workbook or
 * takes any action on its own.
 */

const { reconcilePeriodSeries, rankRcmPeriodsByMateriality } = require("./gst-period-reconciliation.js");

const PAIR_TYPES = {
  gstr1_vs_gstr3b: {
    label: "GSTR-1 vs GSTR-3B",
    citation: "CGST Act Section 37 (GSTR-1 furnishing) and Section 39 (GSTR-3B furnishing) require these two returns to reflect the same underlying outward supplies.",
  },
  gstr1_vs_books: {
    label: "GSTR-1 vs Books",
    citation: "CGST Act Section 37 (GSTR-1 furnishing) and Section 35 (accounts and records) require GSTR-1 to be supported by the taxpayer's own books.",
  },
  gstr3b_vs_books: {
    label: "GSTR-3B vs Books",
    citation: "CGST Act Section 39 (GSTR-3B furnishing) and Section 35 (accounts and records) require GSTR-3B to be supported by the taxpayer's own books.",
  },
};

const TIMING_SPILLOVER_CITATION =
  "Likely a return filed a period late, not a data error — CGST Act Section 39(9) permits rectifying an omission or incorrect particular in a LATER period's return (subject to interest under Section 50), up to 30 November following the financial year end or the date of filing the annual return, whichever is earlier — but NOT if the error was first identified through scrutiny, audit, inspection, or enforcement rather than the taxpayer's own review. Still worth confirming with the client which period is actually correct, and that the correction window hasn't already closed.";

const RCM_CITATION = "Section 9(3)/9(4) CGST Act, Section 5(3)/5(4) IGST Act (recipient, not supplier, is liable) — same basis as rcm-detector.js's existing GSTR-2A-vs-Books RCM detection.";

// Rule 88C / Form DRC-01B (CGST Rules) — see this file's own docstring.
const RULE_88C_FLAT_THRESHOLD = 100000; // ₹1,00,000
const RULE_88C_PERCENT_THRESHOLD = 0.2; // 20% of the GSTR-3B liability

// Directional: only ever triggers when GSTR-1's liability EXCEEDS
// GSTR-3B's — the reverse (GSTR-3B > GSTR-1) is not what Rule 88C polices.
// -> { triggered, excess, threshold } | { triggered: false }
function checkRule88CThreshold(gstr1Liability, gstr3bLiability) {
  const excess = gstr1Liability - gstr3bLiability;
  if (excess <= 0) return { triggered: false };

  const threshold = Math.min(RULE_88C_FLAT_THRESHOLD, Math.abs(gstr3bLiability) * RULE_88C_PERCENT_THRESHOLD);
  return { triggered: excess > threshold, excess, threshold };
}

// periods: [{ month, sideAValue, sideBValue }, ...], same shape
// reconcilePeriodSeries() already takes — sideA is always the GSTR-1 side
// when pairType is "gstr1_vs_gstr3b" (Rule 88C is specifically about
// GSTR-1 exceeding GSTR-3B, so the caller's side ordering matters here,
// unlike the pair-agnostic tolerance/spillover checks above).
//
// -> [{ kind: "period_difference"|"timing_spillover", pairType, taxHead,
//      ..., citation }, ...] — one finding per unresolved item; a
//      spillover pair emits exactly ONE finding (not two), covering both
//      months.
function buildPeriodFindings(pairType, taxHead, periods) {
  const pairInfo = PAIR_TYPES[pairType];
  if (!pairInfo) throw new Error(`buildPeriodFindings: unknown pairType "${pairType}"`);

  const { comparisons, spilloverPairs } = reconcilePeriodSeries(periods);
  const findings = [];
  const emittedSpilloverPairIds = new Set();

  for (const c of comparisons) {
    if (c.reconciled) continue;

    if (c.spilloverPairId !== null) {
      if (emittedSpilloverPairIds.has(c.spilloverPairId)) continue;
      emittedSpilloverPairIds.add(c.spilloverPairId);
      const pair = spilloverPairs.find((p) => p.pairId === c.spilloverPairId);
      findings.push({
        kind: "timing_spillover",
        pairType,
        pairLabel: pairInfo.label,
        taxHead,
        months: pair.months,
        diffs: pair.diffs,
        net: pair.net,
        citation: TIMING_SPILLOVER_CITATION,
      });
      continue;
    }

    const finding = {
      kind: "period_difference",
      pairType,
      pairLabel: pairInfo.label,
      taxHead,
      month: c.month,
      sideAValue: c.sideAValue,
      sideBValue: c.sideBValue,
      diff: c.diff,
      scale: c.scale,
      citation: pairInfo.citation,
    };

    if (pairType === "gstr1_vs_gstr3b") {
      const rule88c = checkRule88CThreshold(c.sideAValue, c.sideBValue);
      if (rule88c.triggered) {
        finding.rule88c = rule88c;
        finding.citation +=
          " This month also crosses the Rule 88C / Form DRC-01B threshold (GSTR-1 liability exceeds GSTR-3B by more than the lower of ₹1,00,000 or 20% of the GSTR-3B liability) — the GST portal's own system may already have issued an automated intimation, starting a 7-day response window before further GSTR-1/IFF filing gets blocked.";
      }
    }

    findings.push(finding);
  }

  return findings;
}

// periods: [{ month, amount }, ...] — see rankRcmPeriodsByMateriality()'s
// own docstring for why RCM gets materiality tiering, not reconciled-ness.
// -> [{ kind: "rcm_liability", month, amount, tier, citation }, ...] —
// every month, not just flagged ones (RCM liability is always real,
// always worth listing; tier is what changes review priority).
function buildRcmFindings(periods) {
  return rankRcmPeriodsByMateriality(periods).map((r) => ({
    kind: "rcm_liability",
    month: r.month,
    amount: r.amount,
    tier: r.tier,
    citation: RCM_CITATION,
  }));
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    PAIR_TYPES,
    RULE_88C_FLAT_THRESHOLD,
    RULE_88C_PERCENT_THRESHOLD,
    checkRule88CThreshold,
    buildPeriodFindings,
    buildRcmFindings,
  };
}
