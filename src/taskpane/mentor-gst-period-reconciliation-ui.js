/* global Excel */

/*
 * mentor-gst-period-reconciliation-ui.js
 * -------------------------------------------
 * Live task-pane wiring for the GSTR-1/3B/Books period-reconciliation
 * workflow — the scan-and-propose layer sitting on top of everything
 * else this workflow already has: sheet-block-segmenter.js (find table
 * blocks, purely geometric), gst-period-block-recognizer.js (identify
 * each block's pairType from its own content), gst-period-column-
 * extractor.js (pull out its monthly series), gst-period-rules.js
 * (tolerance/timing-spillover/RCM-materiality law-tagged findings), and
 * gst-period-report-writer.js (write them to real sheets).
 *
 * Mirrors mentor-gst-reconciliation-ui.js's own structure for the GSTR-
 * 2A-vs-Books workflow (scan at workbook open and whenever a sheet is
 * added, hash-based "stay silent if nothing changed since the last
 * generation," a proposal card with Generate/Regenerate + Not now) —
 * DELIBERATELY simpler in scope: no Top Issues ranking sidebar, no
 * point-and-explain, no AI vendor-suggestion feature. Those are mature
 * features specific to the invoice-level workflow; this one starts from
 * "propose, don't auto-execute" and a plain summary card, nothing more,
 * consistent with not building ahead of what's actually been asked for.
 *
 * Unlike the 2A-vs-Books workflow (always exactly one GSTR-2A sheet +
 * one Books sheet), this workflow can recognize any number of blocks
 * across any number of sheets in one scan — so there's no per-pair
 * "handled this session" Set keyed by a sheet-name pair; a single
 * workbook-wide hash and a single boolean cover the whole proposal,
 * since gst-period-workflow.js's computeGstPeriodReconciliation() already
 * produces ONE proposal for everything it found.
 *
 * VERIFICATION NOTE: same honest caveat as gst-period-report-writer.js —
 * the pure compute step this file calls into (computeGstPeriodReconciliation)
 * is thoroughly unit-tested elsewhere against real data. This file's own
 * Excel.run scanning/writing and the HTML it renders are syntax-checked
 * and carefully mirrored against the proven 2A-vs-Books pattern, but not
 * run against a live Excel session — that needs an actual sideload.
 */

const { computeGstPeriodReconciliation } = require("../gst-reconciliation/gst-period-workflow.js");
const { verifyGstPeriodReconciliation } = require("../gst-reconciliation/finding-verifier.js");
const { writeGstPeriodReconciliationReport, GST_PERIOD_REPORT_SHEET_NAMES } = require("./gst-period-report-writer.js");
const { computeGstSourceDataHashForSheets } = require("./gst-source-data-hash.js");
const { MENTOR_OWNED_SHEET_NAMES } = require("./mentor-sheet-memory-ui.js");

// Registered at load time, same pattern mentor-gst-reconciliation-ui.js
// itself uses for GST_REPORT_SHEET_NAMES — so a fresh-sheet scanner
// elsewhere (sheet-memory, column-memory) skips these MENTOR-written
// sheets rather than trying to classify them as new client data.
GST_PERIOD_REPORT_SHEET_NAMES.forEach((name) => MENTOR_OWNED_SHEET_NAMES.add(name));

let mentorGstPeriodLogAction = null;
let mentorGstPeriodAppendAuditLogRow = null;
let mentorPendingGstPeriodProposal = null;
// A single boolean, not a Set keyed by sheet-pair -- this workflow
// produces exactly ONE proposal per scan, covering every recognized
// block across the whole workbook at once (see this file's own
// docstring for why that differs from the 2A-vs-Books workflow).
let mentorGstPeriodHandledThisSession = false;

const MENTOR_GST_PERIOD_DATA_HASH_KEY = "MENTOR_GST_PERIOD_DATA_HASH";

function mentorGstPeriodEscapeHtml(text) {
  return String(text).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

async function mentorGstPeriodReconciliationInit(logAction, appendAuditLogRow) {
  mentorGstPeriodLogAction = logAction;
  mentorGstPeriodAppendAuditLogRow = appendAuditLogRow;

  try {
    await Excel.run(async (context) => {
      context.workbook.worksheets.onAdded.add(mentorScanForGstPeriodReconciliation);
      await context.sync();
    });
  } catch (error) {
    console.error("MENTOR GST period reconciliation: failed to register onAdded listener", error);
  }

  await mentorScanForGstPeriodReconciliation();
}

async function mentorScanForGstPeriodReconciliation() {
  try {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();

      const alreadyGenerated = sheets.items.some((s) => s.name === GST_PERIOD_REPORT_SHEET_NAMES[0]);

      const rawSheets = [];
      for (const s of sheets.items) {
        if (MENTOR_OWNED_SHEET_NAMES.has(s.name)) continue;
        try {
          const usedRange = s.getUsedRangeOrNullObject();
          usedRange.load("values, isNullObject");
          await context.sync();
          if (usedRange.isNullObject) continue;
          rawSheets.push({ name: s.name, values: usedRange.values });
        } catch (sheetError) {
          console.error("MENTOR GST period reconciliation: failed to read sheet '" + s.name + "' — skipping it this scan", sheetError);
        }
      }

      const proposal = computeGstPeriodReconciliation(rawSheets);
      proposal.blockSummary.forEach((b) => {
        console.log(
          "MENTOR GST period reconciliation: '" + b.sheetName + "' block " + b.blockIndex + " (rows " + b.startRow + "-" + b.endRow + ") -> " + b.role + (b.pairType ? " (" + b.pairType + ")" : "")
        );
      });

      // Independent, deterministic re-check of this proposal's own
      // findings (finding-verifier.js's Phase 6) -- computed alongside
      // the proposal itself, before any hasContent/hash short-circuit
      // below, so it's always available on the SAME proposal object
      // whether the card is about to be shown fresh or read back later.
      proposal.verification = verifyGstPeriodReconciliation(proposal);
      if (proposal.verification.disagreementCount > 0) {
        console.error(
          "MENTOR GST period reconciliation: " + proposal.verification.disagreementCount + " independent verification disagreement(s) found -- see 'GST Period - Verification Flags' once generated"
        );
      }

      if (!proposal.hasContent) {
        console.log("MENTOR GST period reconciliation: no GSTR-1/3B/Books-shaped block recognized this scan");
        return;
      }

      if (mentorGstPeriodHandledThisSession) {
        console.log("MENTOR GST period reconciliation: already accepted/dismissed this session — skipping");
        return;
      }

      // Same "stay silent if nothing changed" principle as the 2A-vs-
      // Books workflow, but hashed across every non-MENTOR-owned sheet at
      // once (computeGstSourceDataHashForSheets), not a fixed pair — see
      // gst-source-data-hash.js's own docstring for why that's a
      // deliberately separate function from computeGstSourceDataHash.
      const currentDataHash = computeGstSourceDataHashForSheets(rawSheets.map((s) => s.values));
      const hashSetting = context.workbook.settings.getItemOrNullObject(MENTOR_GST_PERIOD_DATA_HASH_KEY);
      hashSetting.load("value");
      await context.sync();
      const storedDataHash = hashSetting.isNullObject ? null : hashSetting.value;

      if (alreadyGenerated && storedDataHash === currentDataHash) {
        console.log("MENTOR GST period reconciliation: source data unchanged since the last generation — staying silent");
        return;
      }

      proposal.alreadyGenerated = alreadyGenerated;
      proposal.currentDataHash = currentDataHash;
      mentorPendingGstPeriodProposal = proposal;
      mentorShowGstPeriodProposalCard(proposal);
    });
  } catch (error) {
    console.error("MENTOR GST period reconciliation scan error:", error);
  }
}

function mentorSummarizeGstPeriodProposal(proposal) {
  const differenceCount = proposal.periodFindings.filter((f) => f.kind === "period_difference").length;
  const spilloverCount = proposal.periodFindings.filter((f) => f.kind === "timing_spillover").length;
  const rcmCount = proposal.rcmFindings.length;
  const recognizedBlockCount = proposal.blockSummary.filter((b) => b.role === "comparison" || b.role === "rcm").length;
  const unknownBlockCount = proposal.blockSummary.filter((b) => b.role === "unknown").length;
  const verificationDisagreementCount = proposal.verification ? proposal.verification.disagreementCount : 0;
  return { differenceCount, spilloverCount, rcmCount, recognizedBlockCount, unknownBlockCount, verificationDisagreementCount };
}

function mentorShowGstPeriodProposalCard(proposal) {
  const container = document.getElementById("mentor-gst-period-reconciliation-prompt");
  if (!container) return;

  const accent = "#2a9d8f"; // teal — distinct from the 2A-vs-Books workflow's amber, sheet-memory's purple, and the blue P&L-suggestion badge
  const summary = mentorSummarizeGstPeriodProposal(proposal);
  const actionVerb = proposal.alreadyGenerated ? "Regenerate" : "Generate";

  const message =
    "Found " + summary.recognizedBlockCount + " GSTR-1/3B/Books table" + (summary.recognizedBlockCount === 1 ? "" : "s") + " across the workbook: " +
    summary.differenceCount + " difference(s) outside tolerance, " +
    summary.spilloverCount + " likely timing-shift pair(s), " +
    summary.rcmCount + " RCM month(s) tracked" +
    (summary.unknownBlockCount > 0 ? ", and " + summary.unknownBlockCount + " other table(s) MENTOR couldn't confidently identify (left alone, not guessed at)" : "") +
    ".";

  const regenerateNote = proposal.alreadyGenerated
    ? "The 'GST Period - ...' sheets already exist — regenerating replaces them with a fresh run (any manual edits made directly on those sheets will be overwritten, since they're recreated from scratch each time)."
    : "Nothing is filed or claimed — these are proposed for your review.";

  let html = "<div style=\"font-family:'Inter','Segoe UI',sans-serif;background:#FFFFFF;border:1px solid var(--line);border-left:4px solid " + accent + ";padding:10px 10px 10px 12px;border-radius:6px;font-size:12px;line-height:1.5;color:var(--ink);\">";
  // A verification disagreement is a flag about MENTOR's own output, not
  // a client-data finding -- same red-flagged treatment as the 2A-vs-
  // Books workflow's "Verification Disagreement" sidebar section, shown
  // ahead of the ordinary summary line for the same reason.
  if (summary.verificationDisagreementCount > 0) {
    html +=
      "<div style='background:var(--red-bg);border-left:3px solid var(--red);border-radius:4px;padding:6px 8px;margin-bottom:8px;color:var(--red);'>⚠ " +
      summary.verificationDisagreementCount + " independent verification disagreement(s) found — MENTOR's own proposed findings and a separately-coded recheck disagree on a fact that should be unambiguous. See 'GST Period - Verification Flags' once generated.</div>";
  }
  html += "<div style='margin-bottom:8px;'>" + mentorGstPeriodEscapeHtml(message) + "</div>";
  html += "<div style='color:var(--ink-soft);margin-bottom:8px;'>" + actionVerb + " the review sheets (GST Period - Differences, GST Period - Spillover, GST Period - RCM)? " + mentorGstPeriodEscapeHtml(regenerateNote) + "</div>";
  html += "<div>";
  html += "<button onclick='mentorAcceptGstPeriodReconciliation()' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;margin-right:6px;padding:3px 10px;background:var(--green-bg);color:var(--green);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">" + actionVerb + " the sheets</button>";
  html += "<button onclick='mentorDismissGstPeriodReconciliation()' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;padding:3px 10px;background:var(--ink-soft);color:var(--paper);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">Not now</button>";
  html += "</div></div>";

  container.innerHTML = html;
  container.style.display = "block";
}

function mentorHideGstPeriodProposalCard() {
  const container = document.getElementById("mentor-gst-period-reconciliation-prompt");
  if (container) {
    container.style.display = "none";
    container.innerHTML = "";
  }
}

window.mentorAcceptGstPeriodReconciliation = async function () {
  if (!mentorPendingGstPeriodProposal) return;
  const proposal = mentorPendingGstPeriodProposal;
  mentorGstPeriodHandledThisSession = true;

  const actionVerb = proposal.alreadyGenerated ? "Regenerating" : "Generating";
  const container = document.getElementById("mentor-gst-period-reconciliation-prompt");
  if (container) container.innerHTML = "<div style=\"font-family:'Inter','Segoe UI',sans-serif;color:var(--ink-soft);font-size:11px;padding:6px 0;\">" + actionVerb + " the review sheets…</div>";

  try {
    await Excel.run(async (context) => {
      await writeGstPeriodReconciliationReport(context, {
        periodFindings: proposal.periodFindings,
        rcmFindings: proposal.rcmFindings,
        verification: proposal.verification,
      });

      // Only recorded after a SUCCESSFUL write, so a failed generation
      // never gets falsely marked "already processed" — same principle
      // as the 2A-vs-Books workflow's own hash write.
      context.workbook.settings.add(MENTOR_GST_PERIOD_DATA_HASH_KEY, proposal.currentDataHash);
      await context.sync();
    });

    const summary = mentorSummarizeGstPeriodProposal(proposal);
    const description =
      actionVerb.replace("ing", "ed") + " the GSTR-1/3B/Books period-reconciliation review sheets — " +
      summary.differenceCount + " difference(s), " + summary.spilloverCount + " timing-shift pair(s) flagged for review.";

    if (mentorGstPeriodAppendAuditLogRow) {
      try {
        await Excel.run(async (context) => {
          await mentorGstPeriodAppendAuditLogRow(context, "GST Period - Differences", "(whole sheet)", description);
        });
        if (mentorGstPeriodLogAction) mentorGstPeriodLogAction(description);
      } catch (writeError) {
        console.error("MENTOR GST period reconciliation: failed to write Audit Log row", writeError);
        if (mentorGstPeriodLogAction) mentorGstPeriodLogAction(description + " (Audit Log write failed: " + writeError.message + ")");
      }
    } else if (mentorGstPeriodLogAction) {
      mentorGstPeriodLogAction(description);
    }
  } catch (error) {
    console.error("MENTOR GST period reconciliation: failed to write review sheets", error);
    if (container) container.innerHTML = "<div style=\"font-family:'Inter','Segoe UI',sans-serif;color:var(--red);font-size:11px;padding:6px 0;\">Something went wrong writing the review sheets: " + mentorGstPeriodEscapeHtml(error.message) + "</div>";
    return;
  }

  mentorPendingGstPeriodProposal = null;
  mentorHideGstPeriodProposalCard();
};

window.mentorDismissGstPeriodReconciliation = function () {
  mentorGstPeriodHandledThisSession = true;
  mentorPendingGstPeriodProposal = null;
  mentorHideGstPeriodProposalCard();
};

if (typeof module !== "undefined" && module.exports) {
  module.exports = { mentorGstPeriodReconciliationInit, mentorScanForGstPeriodReconciliation, mentorSummarizeGstPeriodProposal };
}
