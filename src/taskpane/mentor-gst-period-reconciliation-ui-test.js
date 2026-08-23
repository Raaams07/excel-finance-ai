/*
 * mentor-gst-period-reconciliation-ui-test.js
 * -----------------------------------------------
 * Unit test for mentorSummarizeGstPeriodProposal() — pure, no Excel
 * dependency of its own, so testable directly. Requiring this file needs
 * the same window.localStorage shim gst-report-writer-row-reference-
 * test.js already established, since mentor-gst-period-reconciliation-
 * ui.js is loaded the same way every other taskpane module in this
 * codebase is.
 *
 * Proves specifically that verificationDisagreementCount (added
 * alongside finding-verifier.js's Phase 6 wiring) is derived correctly
 * from proposal.verification, and degrades to 0 rather than throwing
 * when a proposal has no verification field at all (the shape read-back
 * proposals or older code paths might still produce).
 *
 * Run with: node src/taskpane/mentor-gst-period-reconciliation-ui-test.js
 */

global.window = { localStorage: { getItem: () => null, setItem: () => {} } };

const { mentorSummarizeGstPeriodProposal } = require("./mentor-gst-period-reconciliation-ui.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function baseProposal(overrides) {
  return Object.assign(
    {
      periodFindings: [
        { kind: "period_difference", month: "Feb" },
        { kind: "timing_spillover", months: ["Nov", "Dec"] },
      ],
      rcmFindings: [{ month: "Jan" }],
      blockSummary: [
        { role: "comparison" },
        { role: "rcm" },
        { role: "unknown" },
      ],
    },
    overrides
  );
}

function run() {
  console.log("-- mentorSummarizeGstPeriodProposal: base counts --\n");

  const noVerification = mentorSummarizeGstPeriodProposal(baseProposal({}));
  assert(noVerification.differenceCount === 1 && noVerification.spilloverCount === 1 && noVerification.rcmCount === 1, "difference/spillover/RCM counts derived correctly");
  assert(noVerification.recognizedBlockCount === 2 && noVerification.unknownBlockCount === 1, "recognized/unknown block counts derived correctly");
  assert(noVerification.verificationDisagreementCount === 0, "a proposal with no verification field at all degrades to 0, not undefined or a thrown error");

  console.log("");
  console.log("-- mentorSummarizeGstPeriodProposal: verificationDisagreementCount --\n");

  const clean = mentorSummarizeGstPeriodProposal(baseProposal({ verification: { disagreementCount: 0, totalChecked: 5 } }));
  assert(clean.verificationDisagreementCount === 0, "a clean verification result reports 0 disagreements");

  const withDisagreements = mentorSummarizeGstPeriodProposal(baseProposal({ verification: { disagreementCount: 3, totalChecked: 5 } }));
  assert(withDisagreements.verificationDisagreementCount === 3, "a verification result with real disagreements reports the correct count");

  console.log("");

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All mentor-gst-period-reconciliation-ui checks passed.");
  }
}

run();
