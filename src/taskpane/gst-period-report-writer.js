/*
 * gst-period-report-writer.js
 * -------------------------------
 * Writes GSTR-1/3B/Books period-reconciliation findings (gst-period-
 * rules.js's buildPeriodFindings()/buildRcmFindings() output) into real
 * worksheets — the report-writing layer for the same workflow
 * gst-period-reconciliation.js (tolerance/timing-spillover/RCM
 * materiality) and gst-period-rules.js (law-tagged findings) already
 * built. Reuses gst-report-writer.js's own writeReportSheet() engine
 * (review-note preservation across regenerations, Reviewer Status/Note
 * columns, Indian-numbering rupee formatting, a collapsible legal-basis
 * explanation block, freeze panes) rather than duplicating it — see that
 * file's own exports for why writeReportSheet is safe to reuse as-is: it
 * closes over its own private helpers, so importing just the one function
 * is enough.
 *
 * Three sheets, one per finding KIND — mirrors this codebase's existing
 * convention of one sheet per rule category (GST - Wrong Head, GST - RCM,
 * GST - Ineligible ITC are all separate sheets for the 2A-vs-Books
 * workflow, not one combined dump):
 *   - "GST Period - Differences": every standalone period_difference
 *     finding, across all three two-sided pairs (GSTR-1 vs GSTR-3B,
 *     GSTR-1 vs Books, GSTR-3B vs Books) in one sheet, distinguished by a
 *     "Pair" column — not three separate sheets per pair, since a
 *     reviewer's actual question ("what needs my attention this period")
 *     cuts across all three pairs at once.
 *   - "GST Period - Spillover": every timing_spillover finding — a
 *     DIFFERENT kind of finding from an ordinary difference (informational
 *     — "likely a late-filed return, confirm with the client" — not "this
 *     needs fixing"), so it gets its own sheet rather than being mixed
 *     into Differences.
 *   - "GST Period - RCM": the RCM sub-block's materiality-tiered monthly
 *     liability — every month listed (RCM liability is always real, see
 *     gst-period-reconciliation.js's own docstring), not just flagged
 *     ones.
 *
 * PROPOSE, DON'T AUTO-EXECUTE (see docs/ARCHITECTURE-PRINCIPLES.md):
 * exactly like gst-report-writer.js's own writeGstReconciliationReport(),
 * nothing in this file runs until a caller explicitly invokes it — there
 * is no automatic scan-and-write path here. As of this writing there is
 * ALSO no live "scan this workbook, identify which block is which pair,
 * show a proposal" UI wiring yet for the GSTR-1/3B/Books workflow (that
 * bridge — turning a sheet-block-segmenter.js block into role-identified
 * periods arrays — is a separate, not-yet-built piece; see this file's
 * own top-level entry point's docstring for the exact shape a future
 * caller needs to hand in). This file's job starts at "here are already-
 * computed findings" and ends at "they're now real cells in the
 * workbook" — nothing about how those findings get produced live.
 *
 * REMINDER FOR WHOEVER BUILDS THAT UI LAYER: register
 * GST_PERIOD_REPORT_SHEET_NAMES into MENTOR_OWNED_SHEET_NAMES at that
 * module's load time (mirroring mentor-gst-reconciliation-ui.js's own
 * `GST_REPORT_SHEET_NAMES.forEach((name) => MENTOR_OWNED_SHEET_NAMES.add(name))`)
 * — otherwise a fresh-sheet scanner elsewhere in the codebase (sheet-
 * memory, column-memory) will try to classify these MENTOR-written sheets
 * as if they were new client data.
 *
 * VERIFICATION NOTE: the pure row-builder functions below (no Excel
 * dependency) are unit-tested directly, including against every real
 * finding this session's real-data test suites already proved out
 * (gst-period-reconciliation-test.js, gst-period-rules-test.js). The
 * actual Excel.run sheet-writing code (writeGstPeriodReconciliationReport
 * and its three sheet-writers) is syntax-checked and carefully traced
 * against writeReportSheet's documented contract, but — consistent with
 * this codebase's own established convention (gst-report-writer.js's
 * sheet-writing code has never been unit-tested with a mocked Excel
 * object either; see that file's own test files, which only cover pure
 * row-builders) — has NOT been run against a live Excel session. That
 * needs a real Excel add-in run, not something verifiable from here.
 */

const { writeReportSheet } = require("./gst-report-writer.js");
const { RECONCILIATION_REASONS } = require("../gst-reconciliation/reconciliation-reason-list.js");

const GST_PERIOD_REPORT_SHEET_NAMES = ["GST Period - Differences", "GST Period - Spillover", "GST Period - RCM", "GST Period - Verification Flags"];

const DIFFERENCES_HEADERS = ["Pair", "Tax Head", "Month", "Side A", "Side B", "Difference", "Rule 88C", "Legal Basis"];
const DIFFERENCES_RUPEE_COLUMNS = [3, 4, 5];
const DIFFERENCES_KEY_COLUMNS = [0, 1, 2]; // Pair + Tax Head + Month

const SPILLOVER_HEADERS = ["Pair", "Tax Head", "Month A", "Diff A", "Month B", "Diff B", "Net (combined)", "Legal Basis"];
const SPILLOVER_RUPEE_COLUMNS = [3, 5, 6];
const SPILLOVER_KEY_COLUMNS = [0, 1, 2]; // Pair + Tax Head + Month A

const RCM_HEADERS = ["Month", "RCM Liability", "Priority Tier", "Legal Basis"];
const RCM_RUPEE_COLUMNS = [1];
const RCM_KEY_COLUMNS = [0]; // Month

const VERIFICATION_FLAGS_HEADERS = ["Sheet", "Block", "Finding Type", "Reference", "What Disagrees", "Proposed", "Recomputed"];
const VERIFICATION_FLAGS_RUPEE_COLUMNS = [5, 6]; // numeric for amount disagreements; a tier/trigger row holds text here instead, which Excel just displays as-is under a currency format
const VERIFICATION_FLAGS_KEY_COLUMNS = [0, 1, 2, 3]; // Sheet + Block + Finding Type + Reference

const PERIOD_VERIFICATION_FIELD_LABELS = {
  sideAValue: "Side A",
  sideBValue: "Side B",
  diff: "Difference",
  scale: "Scale",
  net: "Net (combined)",
  "rule88c.triggered": "Rule 88C Triggered",
  amount: "RCM Amount",
  tier: "Priority Tier",
  missing_from_findings: "Should be flagged but is missing from the findings",
  should_not_be_flagged: "Flagged, but not supported by the raw series data",
};

function roundTo2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

// finding: one "period_difference"-kind item from buildPeriodFindings().
// -> a plain row array matching DIFFERENCES_HEADERS.
function periodDifferenceRow(finding) {
  const rule88cText = finding.rule88c && finding.rule88c.triggered ? "Yes — excess ₹" + roundTo2(finding.rule88c.excess) + " > threshold ₹" + roundTo2(finding.rule88c.threshold) : "";
  return [finding.pairLabel, finding.taxHead, finding.month, roundTo2(finding.sideAValue), roundTo2(finding.sideBValue), roundTo2(finding.diff), rule88cText, finding.citation];
}

// finding: one "timing_spillover"-kind item from buildPeriodFindings().
// -> a plain row array matching SPILLOVER_HEADERS.
function spilloverRow(finding) {
  return [finding.pairLabel, finding.taxHead, finding.months[0], roundTo2(finding.diffs[0]), finding.months[1], roundTo2(finding.diffs[1]), roundTo2(finding.net), finding.citation];
}

// finding: one item from buildRcmFindings().
// -> a plain row array matching RCM_HEADERS.
function rcmLiabilityRow(finding) {
  const tierLabel = "Tier " + finding.tier + (finding.tier === 1 ? " (priority)" : " (lower priority)");
  return [finding.month, roundTo2(finding.amount), tierLabel, finding.citation];
}

const DIFFERENCES_EXPLANATION = [
  "GST Period - Differences — every month where a GSTR-1 vs GSTR-3B, GSTR-1 vs Books, or GSTR-3B vs Books comparison for one tax head falls outside ordinary rounding tolerance (see gst-period-reconciliation.js: max(₹25, 0.01% of the larger side) — measured directly against real data, not the coarser line-item-grain 1% figure used elsewhere in this codebase, which was found too loose at this monthly-aggregate grain).",
  "Each pair cites a different underlying obligation (CGST Act Section 37 for GSTR-1, Section 39 for GSTR-3B, Section 35 for books/records) — see the Legal Basis column on each row for the specific citation.",
  "The Rule 88C column additionally flags GSTR-1-vs-GSTR-3B months where GSTR-1's declared liability exceeds GSTR-3B's by more than the lower of ₹1,00,000 or 20% of the GSTR-3B liability (CGST Rules Rule 88C / Form DRC-01B) — a separate, stricter, DIRECTIONAL compliance threshold on top of ordinary tolerance; the GST portal's own system may already have issued an automated intimation for a flagged month.",
  // Same shared reason vocabulary as the 2A-vs-Books Mismatch sheet's
  // point-and-explain panel (reconciliation-reason-list.js) — a
  // period-level tax-total gap is the same kind of two-sided comparison
  // gap, so the same full set of causes is plausible here too.
  "Possible reasons a flagged month differs: " + Object.values(RECONCILIATION_REASONS).join("; ") + ".",
  "This is a list for review, not a determination that anything is wrong — confirm each item with the client before treating it as an error.",
];

const SPILLOVER_EXPLANATION = [
  "GST Period - Spillover — pairs of adjacent months where a difference in one month is closely offset by an opposite-signed difference in the very next month (net combined difference within tolerance), consistent with a supply reported a period late rather than a genuine data error.",
  "CGST Act Section 39(9) permits rectifying an omission or incorrect particular in a LATER period's return, subject to interest under Section 50, up to 30 November following the financial year end or the date of filing the annual return, whichever is earlier — it does NOT apply if the error was first identified through scrutiny, audit, inspection, or enforcement rather than the taxpayer's own review.",
  "Still worth confirming with the client which period is actually correct, and that the correction window hasn't already closed — this sheet flags the PATTERN, not a conclusion.",
];

// value: a disagreement's proposed/recomputed side -- either a plain
// scalar (a number or a boolean) or, for missing_from_findings/
// should_not_be_flagged, a whole finding object (finding-verifier.js's
// own recomputed/claimed finding) that needs a readable summary rather
// than a raw object dump.
function formatPeriodVerificationValue(value) {
  if (value === null || value === undefined) return "(none)";
  if (typeof value === "object") {
    if (value.kind === "period_difference") return "period_difference: " + value.month + ", diff ₹" + roundTo2(value.diff);
    if (value.kind === "timing_spillover") return "timing_spillover: " + value.months.join("/") + ", net ₹" + roundTo2(value.net);
    if (value.kind === "rcm_liability") return "rcm_liability: " + value.month + ", ₹" + roundTo2(value.amount) + ", tier " + value.tier;
    return JSON.stringify(value);
  }
  return value;
}

// periodFindingsVerification/rcmFindingsVerification: finding-verifier.js's
// verifyGstPeriodReconciliation() output's own two sub-results.
function periodVerificationFlagRows(periodFindingsVerification, rcmFindingsVerification) {
  const rows = [];
  (periodFindingsVerification.results || []).forEach((r) => {
    if (r.status !== "disagreement") return;
    r.disagreements.forEach((d) => {
      rows.push([
        r.sheetName,
        r.blockIndex,
        "Period Comparison (" + r.pairType + ")",
        r.taxHead + " / " + r.findingKey,
        PERIOD_VERIFICATION_FIELD_LABELS[d.field] || d.field,
        formatPeriodVerificationValue(d.proposed),
        formatPeriodVerificationValue(d.recomputed),
      ]);
    });
  });
  (rcmFindingsVerification.results || []).forEach((r) => {
    if (r.status !== "disagreement") return;
    r.disagreements.forEach((d) => {
      rows.push([r.sheetName, r.blockIndex, "RCM", r.month, PERIOD_VERIFICATION_FIELD_LABELS[d.field] || d.field, formatPeriodVerificationValue(d.proposed), formatPeriodVerificationValue(d.recomputed)]);
    });
  });
  return rows;
}

const RCM_EXPLANATION = [
  "GST Period - RCM — the standalone Reverse Charge Mechanism liability series (no comparison pair exists for this block; see gst-period-reconciliation.js's own docstring for why). Every month is listed, not just large ones — RCM liability is a real, deliberately reported figure, never accumulated rounding noise, so there's nothing here to filter out as noise.",
  "Section 9(3)/9(4) CGST Act, Section 5(3)/5(4) IGST Act — the RECIPIENT (not the supplier) is liable to pay this tax. Same legal basis as this codebase's existing GSTR-2A-vs-Books RCM detection (rcm-detector.js).",
  "Priority Tier ranks each month against the series' own annual total (≥1% of the annual total = Tier 1) — purely a reviewer-time-allocation signal, not a materiality judgment about whether the liability itself is correct.",
];

async function writeGstPeriodDifferencesSheet(context, findings) {
  const differenceFindings = findings.filter((f) => f.kind === "period_difference");
  const explanation = differenceFindings.length === 0 ? DIFFERENCES_EXPLANATION.concat(["No differences outside tolerance found this period."]) : DIFFERENCES_EXPLANATION;
  const rows = differenceFindings.map(periodDifferenceRow);
  return writeReportSheet(context, "GST Period - Differences", explanation, DIFFERENCES_HEADERS, rows, DIFFERENCES_KEY_COLUMNS, DIFFERENCES_RUPEE_COLUMNS);
}

async function writeGstPeriodSpilloverSheet(context, findings) {
  const spilloverFindings = findings.filter((f) => f.kind === "timing_spillover");
  const explanation = spilloverFindings.length === 0 ? SPILLOVER_EXPLANATION.concat(["No timing-spillover pattern found this period."]) : SPILLOVER_EXPLANATION;
  const rows = spilloverFindings.map(spilloverRow);
  return writeReportSheet(context, "GST Period - Spillover", explanation, SPILLOVER_HEADERS, rows, SPILLOVER_KEY_COLUMNS, SPILLOVER_RUPEE_COLUMNS);
}

async function writeGstPeriodRcmSheet(context, rcmFindings) {
  const explanation = rcmFindings.length === 0 ? RCM_EXPLANATION.concat(["No RCM sub-block found in this workbook."]) : RCM_EXPLANATION;
  const rows = rcmFindings.map(rcmLiabilityRow);
  return writeReportSheet(context, "GST Period - RCM", explanation, RCM_HEADERS, rows, RCM_KEY_COLUMNS, RCM_RUPEE_COLUMNS);
}

// verification: finding-verifier.js's verifyGstPeriodReconciliation()
// output ({ periodFindingsVerification, rcmFindingsVerification, ... }).
// Independent, deterministic re-check of the three sheets above — see
// finding-verifier.js's own docstring, Phase 6 section, for exactly what
// is and isn't independently re-derived.
async function writeGstPeriodVerificationFlagsSheet(context, verification) {
  const explanation = [
    "Independent, deterministic re-check of the findings on 'GST Period - Differences', 'GST Period - Spillover', and 'GST Period - RCM' (see finding-verifier.js) — every figure here is recomputed from the same already-extracted monthly series using separately written tolerance/spillover/Rule-88C/RCM-tier logic, not by re-running gst-period-reconciliation.js/gst-period-rules.js themselves.",
    "This sheet should normally be EMPTY. A row here means MENTOR's own proposal and its independent recheck disagree on a fact that should be unambiguous (a difference, a Rule 88C trigger, a spillover net, an RCM tier) — investigate before trusting either side.",
    "Not auto-resolved — MENTOR does not decide which side is right.",
  ];
  const rows = periodVerificationFlagRows(
    (verification && verification.periodFindingsVerification) || { results: [] },
    (verification && verification.rcmFindingsVerification) || { results: [] }
  );
  return writeReportSheet(context, "GST Period - Verification Flags", explanation, VERIFICATION_FLAGS_HEADERS, rows, VERIFICATION_FLAGS_KEY_COLUMNS, VERIFICATION_FLAGS_RUPEE_COLUMNS);
}

// data: { periodFindings, rcmFindings, verification }
// periodFindings: the CONCATENATION of every gst-period-rules.js
// buildPeriodFindings(pairType, taxHead, periods) call the caller has
// already run — once per (pair type x tax head) combination present in
// the workbook (e.g. gstr1_vs_gstr3b/CGST, gstr1_vs_gstr3b/SGST,
// gstr1_vs_books/CGST, ... ). This file does not call buildPeriodFindings
// itself and has no opinion about which blocks/columns exist in a given
// workbook — see mentor-gst-period-reconciliation-ui.js for the live
// scan-and-propose bridge that produces this data.
// rcmFindings: buildRcmFindings(periods) output for the workbook's RCM
// sub-block, or [] if none exists.
// verification: finding-verifier.js's verifyGstPeriodReconciliation()
// output, or undefined/omitted (produces an empty Verification Flags
// sheet rather than throwing).
//
// -> { differences: writeReportSheet()'s result, spillover: ditto, rcm: ditto, verificationFlags: ditto }
async function writeGstPeriodReconciliationReport(context, data) {
  const periodFindings = (data && data.periodFindings) || [];
  const rcmFindings = (data && data.rcmFindings) || [];

  const differences = await writeGstPeriodDifferencesSheet(context, periodFindings);
  const spillover = await writeGstPeriodSpilloverSheet(context, periodFindings);
  const rcm = await writeGstPeriodRcmSheet(context, rcmFindings);
  const verificationFlags = await writeGstPeriodVerificationFlagsSheet(context, data && data.verification);

  return { differences, spillover, rcm, verificationFlags };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    GST_PERIOD_REPORT_SHEET_NAMES,
    DIFFERENCES_EXPLANATION,
    DIFFERENCES_HEADERS,
    SPILLOVER_HEADERS,
    RCM_HEADERS,
    VERIFICATION_FLAGS_HEADERS,
    periodDifferenceRow,
    spilloverRow,
    rcmLiabilityRow,
    periodVerificationFlagRows,
    formatPeriodVerificationValue,
    writeGstPeriodDifferencesSheet,
    writeGstPeriodSpilloverSheet,
    writeGstPeriodRcmSheet,
    writeGstPeriodVerificationFlagsSheet,
    writeGstPeriodReconciliationReport,
  };
}
