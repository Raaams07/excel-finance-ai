/*
 * gst-period-rules-test.js
 * ----------------------------
 * Proves gst-period-rules.js attaches the right law citation to the right
 * kind of finding, and that Rule 88C's own separate, directional
 * compliance threshold is genuinely distinct from ordinary tolerance:
 *   1. Rule 88C threshold — only triggers when GSTR-1 liability EXCEEDS
 *      GSTR-3B's (never the reverse), by more than the LOWER of ₹1,00,000
 *      or 20% of the GSTR-3B liability. A small taxpayer is bound by the
 *      20% leg; a large taxpayer is bound by the flat ₹1,00,000 leg.
 *   2. buildPeriodFindings — each pair type gets its own citation text;
 *      Rule 88C's extra annotation appears ONLY for gstr1_vs_gstr3b, and
 *      only when actually triggered (a real difference in the wrong
 *      direction, or below the Rule 88C bar even if above ordinary
 *      tolerance, must not get the annotation).
 *   3. Timing spillover — exactly ONE finding per pair, carrying Section
 *      39(9)'s citation, not the pair type's ordinary citation.
 *   4. RCM findings — every month listed (RCM liability is always real,
 *      never filtered out as noise), tiered by materiality.
 * Then repeats against the REAL client file this was built for
 * (GST_Reco_Sheeet_up_to_Dec.xlsx, gitignored, not committed): OUTWARDS'
 * actual GSTR-1-vs-GSTR-3B block (confirming Rule 88C correctly stays
 * silent on the real June difference, since GSTR-1 is LOWER there, not
 * higher — the direction Rule 88C doesn't police), INWARDS' real Nov/Dec
 * timing-spillover pair, and the real RCM sub-block.
 *
 * All synthetic amounts are made-up, constructed to exercise the rules —
 * not sourced from any real company.
 *
 * Run with: node src/gst-reconciliation/gst-period-rules-test.js
 */

const fs = require("fs");
const path = require("path");
const { checkRule88CThreshold, buildPeriodFindings, buildRcmFindings, RULE_88C_FLAT_THRESHOLD, RULE_88C_PERCENT_THRESHOLD } = require("./gst-period-rules.js");
const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");

const REAL_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runRule88CThreshold() {
  console.log("-- Rule 88C: directional, and bound by the LOWER of ₹1,00,000 or 20% of GSTR-3B liability --\n");

  assert(checkRule88CThreshold(1000000, 1200000).triggered === false, "GSTR-3B higher than GSTR-1 (the over-payment direction) never triggers Rule 88C -- it only polices under-payment risk");
  assert(checkRule88CThreshold(1000000, 1000000).triggered === false, "identical liabilities -- nothing to trigger");

  // Small taxpayer: 20% of a ₹2,00,000 GSTR-3B liability (₹40,000) is
  // LOWER than the ₹1,00,000 flat cap -- the 20% leg binds.
  const small = checkRule88CThreshold(200000 + 40001, 200000);
  assert(small.threshold === 200000 * RULE_88C_PERCENT_THRESHOLD, "small taxpayer: the 20%-of-GSTR-3B leg (₹40,000) is the binding (lower) threshold, not the flat ₹1,00,000 cap");
  assert(small.triggered === true, "small taxpayer: an excess just over the 20% leg triggers");
  assert(checkRule88CThreshold(200000 + 39999, 200000).triggered === false, "small taxpayer: an excess just under the 20% leg does not trigger");

  // Large taxpayer: 20% of a ₹50,00,000 GSTR-3B liability is ₹10,00,000 --
  // far above the flat ₹1,00,000 cap, so the flat cap binds instead.
  const large = checkRule88CThreshold(5000000 + 100001, 5000000);
  assert(large.threshold === RULE_88C_FLAT_THRESHOLD, "large taxpayer: the flat ₹1,00,000 cap is the binding (lower) threshold, not 20% of a much bigger liability");
  assert(large.triggered === true, "large taxpayer: an excess just over the flat cap triggers");
  assert(checkRule88CThreshold(5000000 + 99999, 5000000).triggered === false, "large taxpayer: an excess just under the flat cap does not trigger");

  console.log("");
}

function runBuildPeriodFindingsCitations() {
  console.log("-- buildPeriodFindings: each pair type gets its own citation, Rule 88C annotation only for GSTR-1 vs GSTR-3B and only when actually triggered --\n");

  // A real, sizeable, wrong-direction-for-Rule-88C difference (GSTR-1
  // LOWER than GSTR-3B) on the gstr1_vs_gstr3b pair type.
  const wrongDirection = buildPeriodFindings("gstr1_vs_gstr3b", "CGST", [{ month: "June", sideAValue: 1000000, sideBValue: 1050000 }]);
  assert(wrongDirection.length === 1 && wrongDirection[0].kind === "period_difference", "a real difference is still flagged as a period_difference");
  assert(wrongDirection[0].rule88c === undefined, "but gets no Rule 88C annotation -- GSTR-1 is lower here, not higher, the direction Rule 88C doesn't police");

  // A real difference, right direction, but below the Rule 88C bar even
  // though it clears ordinary tolerance.
  const belowRule88c = buildPeriodFindings("gstr1_vs_gstr3b", "CGST", [{ month: "June", sideAValue: 1050000, sideBValue: 1000000 }]);
  assert(belowRule88c[0].rule88c === undefined, "a real, right-direction difference that's still below Rule 88C's own threshold gets no annotation -- ordinary tolerance and Rule 88C are genuinely separate bars");

  // Right direction, above Rule 88C's bar.
  const aboveRule88c = buildPeriodFindings("gstr1_vs_gstr3b", "CGST", [{ month: "June", sideAValue: 1300000, sideBValue: 1000000 }]);
  assert(aboveRule88c[0].rule88c && aboveRule88c[0].rule88c.triggered === true, "a right-direction difference that clears Rule 88C's own threshold gets the annotation");
  assert(aboveRule88c[0].citation.includes("DRC-01B"), "the citation text mentions DRC-01B when Rule 88C is triggered");

  const g1vBooks = buildPeriodFindings("gstr1_vs_books", "CGST", [{ month: "June", sideAValue: 1000000, sideBValue: 900000 }]);
  assert(g1vBooks[0].citation.includes("Section 35") && g1vBooks[0].citation.includes("Section 37"), "GSTR-1 vs Books cites Section 35 (accounts/records) and Section 37 (GSTR-1 furnishing), not Section 39");
  assert(g1vBooks[0].rule88c === undefined, "Rule 88C never applies outside the GSTR-1 vs GSTR-3B pair type");

  const g3bvBooks = buildPeriodFindings("gstr3b_vs_books", "CGST", [{ month: "June", sideAValue: 1000000, sideBValue: 900000 }]);
  assert(g3bvBooks[0].citation.includes("Section 35") && g3bvBooks[0].citation.includes("Section 39") && !g3bvBooks[0].citation.includes("Section 37"), "GSTR-3B vs Books cites Section 35 and Section 39, not Section 37 -- it's not a GSTR-1 obligation");

  console.log("");
}

function runTimingSpilloverFinding() {
  console.log("-- Timing spillover: exactly ONE finding per pair, carrying Section 39(9)'s citation --\n");

  const findings = buildPeriodFindings("gstr3b_vs_books", "CGST", [
    { month: "Nov", sideAValue: 3541034, sideBValue: 4431726.92 },
    { month: "Dec", sideAValue: 4074040, sideBValue: 3183349.91 },
  ]);

  assert(findings.length === 1, "one finding covers both months of the pair, not two separate findings");
  assert(findings[0].kind === "timing_spillover", "correctly kind-tagged as a timing spillover, not an ordinary period_difference");
  assert(JSON.stringify(findings[0].months) === JSON.stringify(["Nov", "Dec"]), "the finding names both months");
  assert(findings[0].citation.includes("Section 39(9)"), "cites Section 39(9) -- the rectification-in-a-later-period provision -- not the pair type's ordinary citation");
  assert(!findings[0].citation.includes("Rule 88C"), "does not carry a Rule 88C annotation -- that's a separate, per-month, GSTR-1-vs-3B-specific check, not part of the spillover finding");

  console.log("");
}

function runRcmFindings() {
  console.log("-- RCM findings: every month listed, tiered by materiality, Section 9(3)/9(4) citation --\n");

  const findings = buildRcmFindings([
    { month: "Apr", amount: 50000 },
    { month: "May", amount: 100 },
  ]);
  assert(findings.length === 2, "every month is listed -- RCM liability is always real, never filtered out as noise");
  assert(findings[0].tier === 1 && findings[1].tier === 3, "tiered by materiality against the series' own annual total");
  assert(findings.every((f) => f.kind === "rcm_liability" && f.citation.includes("9(3)")), "every RCM finding carries the Section 9(3)/9(4) CGST Act citation");

  console.log("");
}

function runRealGstReconFile() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping --\n");
    return;
  }

  console.log("-- Real client file: OUTWARDS GSTR-1-vs-GSTR-3B, INWARDS timing spillover, real RCM --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const outwards = sheets.find((s) => s.name === "OUTWARDS");
  const inwards = sheets.find((s) => s.name === "INWARDS");

  // OUTWARDS Block 1 (GSTR-1 vs GSTR-3B), CGST.
  const block1Periods = outwards.values.slice(2, 14).map((row) => ({ month: row[0], sideAValue: row[3], sideBValue: row[8] }));
  const block1Findings = buildPeriodFindings("gstr1_vs_gstr3b", "CGST", block1Periods);
  assert(block1Findings.length === 1 && block1Findings[0].month === "June", "OUTWARDS Block 1: June's real credit-note-driven CGST difference is the only flagged month");
  assert(block1Findings[0].rule88c === undefined, "June's difference has GSTR-1 LOWER than GSTR-3B (not the direction Rule 88C polices) -- correctly no Rule 88C annotation on real data");

  // INWARDS Block 1 (GSTR-3B vs Books), CGST -- the real Nov/Dec pair.
  const inwardsPeriods = inwards.values.slice(3, 15).map((row) => ({ month: row[1], sideAValue: row[3], sideBValue: row[7] }));
  const inwardsFindings = buildPeriodFindings("gstr3b_vs_books", "CGST", inwardsPeriods);
  const spilloverFindings = inwardsFindings.filter((f) => f.kind === "timing_spillover");
  assert(spilloverFindings.length === 1 && JSON.stringify(spilloverFindings[0].months) === JSON.stringify(["Nov", "Dec"]), "INWARDS Block 1: the real Nov/Dec pair produces exactly one timing_spillover finding, not two, and not more");
  const standaloneMonths = inwardsFindings.filter((f) => f.kind === "period_difference").map((f) => f.month);
  assert(standaloneMonths.includes("Aug") && standaloneMonths.includes("Feb"), "August and February still surface as separate, standalone period_difference findings (not swallowed by the spillover pair)");
  assert(!standaloneMonths.includes("Nov") && !standaloneMonths.includes("Dec"), "November and December do NOT also appear as standalone period_difference findings -- they're only represented once, via the spillover finding");

  // Real RCM sub-block.
  const rcmPeriods = inwards.values.slice(21, 33).map((row) => ({ month: row[1], amount: row[3] }));
  const rcmFindings = buildRcmFindings(rcmPeriods);
  assert(rcmFindings.length === 12, "all 12 real RCM months produce a finding");
  assert(rcmFindings.find((f) => f.month === "Sept").tier === 1, "the real file's largest RCM month is correctly tier 1");

  console.log("");
}

function run() {
  runRule88CThreshold();
  runBuildPeriodFindingsCitations();
  runTimingSpilloverFinding();
  runRcmFindings();
  runRealGstReconFile();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-period-rules checks passed.");
  }
}

run();
