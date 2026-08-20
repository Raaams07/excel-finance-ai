/*
 * gst-period-reconciliation-test.js
 * --------------------------------------
 * Proves three things about gst-period-reconciliation.js:
 *   1. Tolerance — a single month's difference is judged noise or real
 *      based on scale (max(₹25, 0.01% of the larger side) — a flat,
 *      mostly-noise-scale floor, deliberately NOT the line-item-grain 1%
 *      MATERIALITY_PERCENT convention, which was measured to be far too
 *      loose at this aggregate grain (see the module's own docstring).
 *   2. Timing spillover — two ADJACENT months that are each individually
 *      material, opposite in sign, and cancel out when summed are flagged
 *      as one timing-shift pattern, not two unrelated discrepancies. Same
 *      direction, non-adjacent, a net that doesn't actually cancel, or a
 *      month already claimed by an earlier adjacent pair must NOT be
 *      treated as spillover.
 *   3. RCM materiality — a single-sided series (no comparison pair) is
 *      ranked by materiality against its own annual total, not judged
 *      reconciled/unreconciled.
 * Then repeats all three against the REAL client file this was built for
 * (GST_Reco_Sheeet_up_to_Dec.xlsx, gitignored, not committed): INWARDS'
 * Nov/Dec CGST/SGST timing swing (the case that motivated this feature),
 * the June credit-note miss across all three OUTWARDS blocks (the case
 * that exposed the original 1%-tolerance was too loose and would have
 * missed it), August's and February's genuine standalone discrepancies in
 * INWARDS (including the one month the source file's own Diff column left
 * blank), and the real RCM sub-block's month-by-month liability.
 *
 * All synthetic amounts are made-up, constructed to exercise the
 * tolerance/spillover rules — not sourced from any real company.
 *
 * Run with: node src/gst-reconciliation/gst-period-reconciliation-test.js
 */

const fs = require("fs");
const path = require("path");
const { isWithinTolerance, comparePeriod, reconcilePeriodSeries, rankRcmPeriodsByMateriality, PERIOD_NOISE_FLOOR, PERIOD_NOISE_PERCENT } = require("./gst-period-reconciliation.js");
const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");

const REAL_FILE = path.join(__dirname, "..", "demo-data", "GST Reco Sheeet up to Dec.xlsx");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function runToleranceBoundary() {
  console.log("-- Tolerance: max(₹25, 0.01% of the larger side) -- a flat, mostly-noise-scale floor, not the line-item-grain 1% --\n");

  assert(isWithinTolerance(0.5, 1000000), "a sub-rupee diff is always noise regardless of scale");
  assert(isWithinTolerance(9, 1400000), "₹9 -- the actual max accumulated float noise observed on the real file -- is within tolerance");
  assert(isWithinTolerance(PERIOD_NOISE_FLOOR, 10), "exactly at the ₹25 floor is still within tolerance");
  assert(!isWithinTolerance(PERIOD_NOISE_FLOOR + 1, 10), "just over the ₹25 floor, on a small-scale comparison, is a real difference");
  assert(!isWithinTolerance(2333, 1400000), "₹2,333 -- the June credit-note-sized real issue -- is correctly OUTSIDE tolerance even against a large monthly scale (the bug this redesign fixes)");

  const scale = 50000000; // a much larger book than the real file's, to exercise the percent term actually binding
  const exactPercent = scale * PERIOD_NOISE_PERCENT;
  assert(exactPercent > PERIOD_NOISE_FLOOR, "sanity check on the test itself: at this scale the percent term, not the flat floor, is the binding constraint");
  assert(isWithinTolerance(exactPercent, scale), "exactly 0.01% of a very large scale is still within tolerance");
  assert(!isWithinTolerance(exactPercent + 1, scale), "just over 0.01% of a very large scale is a real difference");

  const c = comparePeriod("June", 100000, 100010);
  assert(c.diff === -10 && c.scale === 100010 && c.reconciled === true, "comparePeriod computes diff as sideA - sideB and reports reconciled correctly");

  console.log("");
}

function runSpilloverPositiveCase() {
  console.log("-- Two adjacent months, individually material, opposite-signed, net near-zero -> flagged as ONE timing-spillover pair --\n");

  const periods = [
    { month: "Oct", sideAValue: 1000000, sideBValue: 1000010 }, // reconciled on its own
    { month: "Nov", sideAValue: 3541034, sideBValue: 4431726.92 }, // short by ~890,693 -- real Nov/Dec numbers
    { month: "Dec", sideAValue: 4074040, sideBValue: 3183349.91 }, // over by ~890,690
    { month: "Jan", sideAValue: 500000, sideBValue: 500010 }, // reconciled on its own
  ];

  const { comparisons, spilloverPairs } = reconcilePeriodSeries(periods);

  assert(comparisons[0].reconciled === true && comparisons[0].spilloverPairId === null, "October, reconciled on its own, is untouched");
  assert(comparisons[1].reconciled === false, "November is individually material -- not silently reclassified as reconciled");
  assert(comparisons[2].reconciled === false, "December is individually material too");
  assert(comparisons[1].spilloverPairId !== null && comparisons[1].spilloverPairId === comparisons[2].spilloverPairId, "November and December are linked to the SAME spillover pair");
  assert(spilloverPairs.length === 1, "exactly one spillover pair detected");
  assert(Math.abs(spilloverPairs[0].net) < 3, "the pair's combined net is close to zero -- this is what makes it a timing shift, not two real errors");
  assert(comparisons[3].reconciled === true && comparisons[3].spilloverPairId === null, "January, reconciled on its own, is untouched and not swept into the pair");

  console.log("");
}

function runSpilloverNegativeCases() {
  console.log("-- Cases that must NOT be flagged as timing spillover --\n");

  const sameDirection = reconcilePeriodSeries([
    { month: "Nov", sideAValue: 1000000, sideBValue: 1100000 }, // short by 100,000
    { month: "Dec", sideAValue: 1000000, sideBValue: 1090000 }, // also short by 90,000 -- same direction, not offsetting
  ]);
  assert(sameDirection.spilloverPairs.length === 0, "two months short in the SAME direction are two real issues, not a timing pair");

  const opposingButNotCanceling = reconcilePeriodSeries([
    { month: "Nov", sideAValue: 1000000, sideBValue: 1100000 }, // short by 100,000
    { month: "Dec", sideAValue: 1000000, sideBValue: 970000 }, // over by only 30,000 -- opposite sign, but doesn't actually cancel
  ]);
  assert(opposingButNotCanceling.spilloverPairs.length === 0, "opposite signs that don't actually cancel out are still two real issues");

  const oneSideAlreadyReconciled = reconcilePeriodSeries([
    { month: "Nov", sideAValue: 1000000, sideBValue: 1000050 }, // reconciled on its own
    { month: "Dec", sideAValue: 1000000, sideBValue: 900000 }, // genuinely material, unexplained
  ]);
  assert(oneSideAlreadyReconciled.spilloverPairs.length === 0, "a material month next to an already-reconciled one has nothing to pair with -- stays flagged as its own real issue");

  const nonAdjacent = reconcilePeriodSeries([
    { month: "Oct", sideAValue: 3541034, sideBValue: 4431726.92 }, // short by ~890,693
    { month: "Nov", sideAValue: 1000000, sideBValue: 1000050 }, // reconciled, sits in between
    { month: "Dec", sideAValue: 4074040, sideBValue: 3183349.91 }, // over by ~890,690, but NOT adjacent to Oct
  ]);
  assert(nonAdjacent.spilloverPairs.length === 0, "Oct and Dec would cancel out numerically, but they aren't adjacent -- not treated as one timing shift");

  console.log("");
}

function runRealGstReconFile() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file (GST Reco Sheeet up to Dec.xlsx) not present in this environment -- skipping real-file section --\n");
    return;
  }

  console.log("-- Real client file: INWARDS block 1 (GSTR-3B vs Books), CGST and IGST --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const inwards = sheets.find((s) => s.name === "INWARDS");
  // Block 1: header rows 1-2, 12 monthly data rows 3-14. Columns (0-indexed):
  // 1=Month(GSTR3B side), 2=IGST(GSTR3B), 3=CGST(GSTR3B), 4=SGST(GSTR3B),
  // 6=IGST(Books), 7=CGST(Books), 8=SGST(Books).
  const monthRows = inwards.values.slice(3, 15);

  const cgstPeriods = monthRows.map((row) => ({ month: row[1], sideAValue: row[3], sideBValue: row[7] }));
  const igstPeriods = monthRows.map((row) => ({ month: row[1], sideAValue: row[2], sideBValue: row[6] }));

  const cgstResult = reconcilePeriodSeries(cgstPeriods);
  const novIndex = cgstPeriods.findIndex((p) => p.month === "Nov");
  const decIndex = cgstPeriods.findIndex((p) => p.month === "Dec");

  assert(cgstResult.comparisons[novIndex].reconciled === false, "CGST: November is individually material (~₹890,693 short), matching the real file");
  assert(cgstResult.comparisons[decIndex].reconciled === false, "CGST: December is individually material (~₹890,690 over), matching the real file");
  assert(
    cgstResult.comparisons[novIndex].spilloverPairId !== null && cgstResult.comparisons[novIndex].spilloverPairId === cgstResult.comparisons[decIndex].spilloverPairId,
    "CGST: November and December are correctly linked as ONE timing-spillover pair on the real data, not two independent ~₹890K discrepancies"
  );

  const igstResult = reconcilePeriodSeries(igstPeriods);
  assert(
    igstResult.comparisons.every((c) => c.reconciled),
    "IGST: no timing-spillover pattern here (unlike CGST/SGST) -- every month reconciles on its own, correctly left untouched as a same-file negative control"
  );

  console.log("");
}

// The tighter, corrected tolerance's whole reason for existing: real
// traceable issues in the same file that the OLD 1%-of-monthly-total
// tolerance would have silently dismissed as noise. Checked across every
// one of the three OUTWARDS blocks (GSTR-1 vs GSTR-3B, GSTR-1 vs Books,
// GSTR-3B vs Books), not just one, per the standing instruction to keep
// stress-testing against real data broadly rather than the single case
// that motivated a fix.
function runRealGstReconFileOtherFindings() {
  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping --\n");
    return;
  }

  console.log("-- Real client file: the June credit-note miss, and other genuine issues the old tolerance would have missed --\n");

  const sheets = readWorkbookSheets(REAL_FILE);
  const outwards = sheets.find((s) => s.name === "OUTWARDS");
  const inwards = sheets.find((s) => s.name === "INWARDS");

  // OUTWARDS block 2 (GSTR-1 vs Books), rows 20-31: cols 0=Month,
  // 3=CGST(GSTR-1), 8=CGST(Books) -- the block whose Remarks column
  // literally says "Cr Notes Not Considered" for June.
  const block2CgstPeriods = outwards.values.slice(20, 32).map((row) => ({ month: row[0], sideAValue: row[3], sideBValue: row[8] }));
  const block2Result = reconcilePeriodSeries(block2CgstPeriods);
  const juneIndex = block2CgstPeriods.findIndex((p) => p.month === "June");
  assert(block2Result.comparisons[juneIndex].reconciled === false, "OUTWARDS Block 2 (GSTR-1 vs Books) CGST: June's ~₹2,334 credit-note miss is correctly flagged as material -- the old 1%-of-monthly-total tolerance would have dismissed it as noise");
  assert(block2Result.comparisons[juneIndex].spilloverPairId === null, "June's credit-note miss stands alone -- no adjacent month offsets it, so it correctly stays flagged as a standalone issue, not folded into a false timing pair");

  // Same June credit-note effect shows up in OUTWARDS block 1 (GSTR-1 vs
  // GSTR-3B) and block 3 (GSTR-3B vs Books) too -- the missing credit note
  // is upstream of all three comparisons, not specific to one pair.
  const block1CgstPeriods = outwards.values.slice(2, 14).map((row) => ({ month: row[0], sideAValue: row[3], sideBValue: row[8] }));
  const block3CgstPeriods = outwards.values.slice(36, 48).map((row) => ({ month: row[0], sideAValue: row[3], sideBValue: row[8] }));
  assert(reconcilePeriodSeries(block1CgstPeriods).comparisons.find((c) => c.month === "June").reconciled === false, "OUTWARDS Block 1 (GSTR-1 vs GSTR-3B) CGST: June is also flagged material -- same underlying credit-note issue");
  assert(reconcilePeriodSeries(block3CgstPeriods).comparisons.find((c) => c.month === "June").reconciled === false, "OUTWARDS Block 3 (GSTR-3B vs Books) CGST: June is also flagged material -- same underlying credit-note issue");

  // INWARDS block 1 (GSTR-3B vs Books), rows 3-14: August's ~₹87,306
  // CGST/SGST difference -- the exact month the source file's OWN "Diff"
  // column left blank (see this module's docstring) rather than showing
  // the real, sizeable gap.
  const inwardsCgstPeriods = inwards.values.slice(3, 15).map((row) => ({ month: row[1], sideAValue: row[3], sideBValue: row[7] }));
  const inwardsResult = reconcilePeriodSeries(inwardsCgstPeriods);
  const augIndex = inwardsCgstPeriods.findIndex((p) => p.month === "Aug");
  const febIndex = inwardsCgstPeriods.findIndex((p) => p.month === "Feb");
  const marIndex = inwardsCgstPeriods.findIndex((p) => p.month === "Mar");
  assert(inwardsResult.comparisons[augIndex].reconciled === false, "INWARDS Block 1 CGST: August's ~₹87,306 gap is correctly flagged -- the exact month the source file's own Diff column was left blank instead of showing it");
  assert(inwardsResult.comparisons[augIndex].spilloverPairId === null, "August has no adjacent offsetting month (July and September both individually reconcile) -- correctly stays a standalone flagged issue, not a timing pair");
  assert(inwardsResult.comparisons[febIndex].reconciled === false, "INWARDS Block 1 CGST: February's ~₹37,407 gap is correctly flagged as material");
  assert(
    inwardsResult.comparisons[febIndex].spilloverPairId === null && inwardsResult.comparisons[marIndex].spilloverPairId === null,
    "February and March are opposite-signed and adjacent, but their combined net (~₹5,480 against an ~₹8.6M March scale) doesn't actually cancel out -- correctly kept as two separate flagged issues, not swept into a false timing pair the way Nov/Dec correctly are"
  );

  console.log("");
}

function runRcmMateriality() {
  console.log("-- RCM: no comparison pair, so materiality tiering (not reconciled-ness) is what applies --\n");

  const synthetic = rankRcmPeriodsByMateriality([
    { month: "Apr", amount: 50000 }, // dominant month
    { month: "May", amount: 100 }, // tiny sliver of the annual total
  ]);
  assert(synthetic[0].tier === 1, "a month that's most of the annual RCM total is tier 1 (priority)");
  assert(synthetic[1].tier === 3, "a month that's a tiny sliver of the annual total is tier 3 (lower priority)");

  if (!fs.existsSync(REAL_FILE)) {
    console.log("-- Real file not present in this environment -- skipping real RCM section --\n");
    console.log("");
    return;
  }

  const sheets = readWorkbookSheets(REAL_FILE);
  const inwards = sheets.find((s) => s.name === "INWARDS");
  // RCM sub-block: rows 21-32, col 0 tagged "RCM", col 1 = Month, col 3 = CGST.
  const rcmPeriods = inwards.values.slice(21, 33).map((row) => ({ month: row[1], amount: row[3] }));
  const ranked = rankRcmPeriodsByMateriality(rcmPeriods);

  assert(ranked.length === 12, "all 12 real RCM months are ranked");
  const juneRank = ranked.find((r) => r.month === "June");
  assert(juneRank.tier === 3, "the real file's smallest RCM month (June, ₹413) falls below 1% of the annual RCM total -- correctly lower priority, not because it's noise (it's a real, deliberately reported figure) but because it's not where a reviewer's limited time is best spent");
  const septRank = ranked.find((r) => r.month === "Sept");
  assert(septRank.tier === 1, "the real file's largest RCM month (September, ₹13,555) is well above the threshold -- correctly tier 1");

  console.log("");
}

function run() {
  runToleranceBoundary();
  runSpilloverPositiveCase();
  runSpilloverNegativeCases();
  runRealGstReconFile();
  runRealGstReconFileOtherFindings();
  runRcmMateriality();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-period-reconciliation checks passed.");
  }
}

run();
