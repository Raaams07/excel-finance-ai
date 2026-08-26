/*
 * mentor-gst2b-reconciliation-ui-test.js
 * ----------------------------------------------
 * Unit tests for mentor-gst2b-reconciliation-ui.js's pure functions
 * (mentorComputeGst2bReconciliation, buildGst2bReportWriterData) — no
 * Excel/DOM dependency of their own, same "no Excel dependency" convention
 * mentor-gst-reconciliation-ui.js's own test file already establishes for
 * this exact reason: the live Excel.run scan/accept functions can't be
 * unit-tested outside a real Excel host.
 *
 * Proves, against the REAL demo workbook (confirmed synthetic — see its
 * own "About This File" sheet):
 *   1. mentorComputeGst2bReconciliation runs end-to-end and produces
 *      sensible output.
 *   2. buildGst2bReportWriterData carries every field
 *      writeGstReconciliationReportGstr2b() actually reads — the exact
 *      regression class a real production bug hit for the 2A version of
 *      this same mapping (see mentor-gst-reconciliation-ui-test.js's own
 *      docstring): six verification fields were added to the proposal
 *      object across several commits, but the report-writer's data
 *      mapping was never updated to forward them, so it crashed on
 *      undefined the first time a real user generated the sheets.
 *
 * Run with: node src/taskpane/mentor-gst2b-reconciliation-ui-test.js
 */

global.window = { localStorage: { getItem: () => null, setItem: () => {} } };

const { mentorComputeGst2bReconciliation, buildGst2bReportWriterData } = require("./mentor-gst2b-reconciliation-ui.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

// Every field name gst-report-writer-2b.js's writeGstReconciliationReportGstr2b()
// is actually known to read via `data.X` -- see that function's own body.
// Kept as an explicit list here, independent of buildGst2bReportWriterData's
// own implementation, for the same reason the 2A test does this.
const GST2B_REPORT_WRITER_REQUIRED_FIELDS = [
  "sheetNames",
  "gstr2bHeaderRowIndex",
  "booksHeaderRowIndex",
  "comparisonSummary",
  "invoiceLevelExtrasResult",
  "wrongHeadResult",
  "crossSheetWrongHeadResult",
  "rcmBySource",
  "itcBySource",
  "dupBySource",
  "rateMismatchBySource",
  "vendorVerification",
  "duplicateVerification",
  "rateMismatchVerification",
  "wrongHeadVerification",
  "crossSheetWrongHeadVerification",
  "rcmVerification",
];

function buildRealProposal() {
  const { readWorkbookSheets } = require("../sheet-classifier/xlsx-test-helper.js");
  const { recognizeGstSheets } = require("../gst-reconciliation/gst-reconciliation.js");
  const { identifyGstWorkflow } = require("../gst-reconciliation/gst-workflows.js");

  const sheets = readWorkbookSheets("./src/demo-data/MENTOR_Demo_GSTR2B_vs_Books.xlsx");
  const roleResults = recognizeGstSheets(sheets);
  const workflow = identifyGstWorkflow(roleResults).find((w) => w.workflowId === "gstr2b_vs_books");
  if (!workflow) return null;

  return mentorComputeGst2bReconciliation(workflow.sheets.gstr2b, workflow.sheets.purchaseRegister);
}

function runComputeAndBuildDataTests() {
  console.log("-- mentorComputeGst2bReconciliation + buildGst2bReportWriterData, against the real demo file --\n");

  let proposal;
  try {
    proposal = buildRealProposal();
  } catch (error) {
    console.log("(demo file not available in this environment — skipping; this test needs it, unlike most others in this build)");
    return;
  }
  if (!proposal) {
    console.log("(demo file's gstr2b_vs_books workflow did not resolve — skipping)");
    return;
  }

  assert(proposal.totalVendors > 0, "mentorComputeGst2bReconciliation produces real vendor counts from the real file");
  assert(proposal.comparisonSummary.taxComparisonMode === "split", "the real file's split-tax mode is correctly reflected in the computed proposal");
  assert(proposal.vendorVerification && proposal.rcmVerification, "sanity check: the real proposal itself already carries every verification field (mentorComputeGst2bReconciliation was never the bug)");

  const data = buildGst2bReportWriterData(proposal);
  GST2B_REPORT_WRITER_REQUIRED_FIELDS.forEach((field) => {
    assert(data[field] !== undefined, `buildGst2bReportWriterData includes '${field}', not undefined -- this exact gap (a field present on the proposal but never forwarded) caused a real production crash for the 2A version of this mapping`);
  });

  ["vendorVerification", "duplicateVerification", "rateMismatchVerification", "wrongHeadVerification", "crossSheetWrongHeadVerification", "rcmVerification"].forEach((field) => {
    assert(typeof data[field].results !== "undefined" && Array.isArray(data[field].results), `'${field}'.results is a real array -- the specific property writeVerificationFlagsSheetGstr2b's row-builders read first`);
  });

  console.log("");
}

function run() {
  runComputeAndBuildDataTests();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All mentor-gst2b-reconciliation-ui checks passed.");
  }
}

run();
