/* global Excel */

/*
 * mentor-gst2b-reconciliation-ui.js
 * -------------------------------------
 * Live task-pane wiring for the gstr2b_vs_books workflow — the sibling of
 * mentor-gst-reconciliation-ui.js's own 2A wiring, following the same
 * per-workflow-file convention as every other *-2b.js file in this build.
 *
 * SCOPE, per explicit decision: core proposal -> accept -> generate only.
 * This gives a real user a working end-to-end GSTR-2B-vs-Books pipeline —
 * detect, compute, propose, accept, write real "GST2B - ..." sheets, log
 * to the Audit Log — but deliberately does NOT build: a persistent Top
 * Issues summary card, search/category grouping, HTML export, click-to-
 * explain, or the AI vendor-suggestion trigger for GST2B's Ineligible ITC.
 * Those are real, valuable UX polish on top of a working pipeline, not
 * blocking it — left for a follow-up. Concretely this means: when the
 * GST2B sheets already exist and the source data hasn't changed, this
 * stays fully silent (no persistent summary is shown) rather than
 * building the read-back machinery 2A's equivalent has.
 *
 * KNOWN GAP, not silently glossed over: 2A's column-AMBIGUITY resolution
 * (mentor-column-memory-ui.js — the system that specifically prevents the
 * real "Tally CGST bug" class of error, where multiple similarly-named
 * columns exist and the wrong one gets picked silently) was never
 * extended to GSTR-2B anywhere in this 9-phase build; it wasn't scoped as
 * its own phase. This file computes the GSTR-2B reconciliation using
 * whatever identifyGstColumns() resolves on its own (first-match-wins),
 * with no blocking prompt for a genuinely ambiguous column on a 2B or
 * Books sheet. That's the same bug class MENTOR's column-memory system
 * exists to prevent for 2A — reintroduced here for 2B, acknowledged, not
 * fixed in this phase.
 */

const { computeGstSourceDataHash } = require("./gst-source-data-hash.js");
const { reconcileGstr2bVsBooks } = require("../gst-reconciliation/gstr2b-vs-books-reconciler.js");
const { verifyVendorReconciliationGstr2b, verifyCrossSheetWrongHeadFindingsGstr2b } = require("../gst-reconciliation/finding-verifier-2b.js");
const { verifyDuplicateClustersBySource, verifyRateMismatchBySource, verifyWrongHeadFindings, verifyRcmBySource } = require("../gst-reconciliation/finding-verifier.js");
const { detectWrongHeadGstr2b } = require("../gst-reconciliation/wrong-head-detector-2b.js");
const { detectCrossSheetWrongHeadGstr2b } = require("../gst-reconciliation/cross-sheet-wrong-head-detector-2b.js");
const { detectInvoiceLevelExtrasGstr2b } = require("../gst-reconciliation/extra-invoice-detector-2b.js");
const { detectRcmForSheet } = require("../gst-reconciliation/rcm-detector.js");
const { detectIneligibleItcForSheet } = require("../gst-reconciliation/ineligible-itc-detector.js");
const { findDuplicateInvoices } = require("../gst-reconciliation/duplicate-invoice-detector.js");
const { runStandingValidators } = require("../gst-reconciliation/gst-validation.js");
const { writeGstReconciliationReportGstr2b, GST2B_REPORT_SHEET_NAMES } = require("./gst-report-writer-2b.js");
const { buildStepTwoTotals } = require("./gst-report-writer.js");
const { buildGstSummaryGstr2b } = require("../gst-reconciliation/gst-summary-builder-2b.js");
const { checkMidProcessRolePlausibility } = require("../gst-reconciliation/gst-mid-process-plausibility-check.js");
const { mentorShowGstAmbiguousRolePrompt } = require("./mentor-gst-role-interpretation-ui.js");

let mentorGst2bLogAction = null;
let mentorGst2bAppendAuditLogRow = null;
let mentorPendingGst2bProposal = null;
const mentorGst2bHandledThisSession = new Set(); // "gstr2bSheetName::booksSheetName" — accepted or dismissed

function mentorGst2bInit(logAction, appendAuditLogRow) {
  mentorGst2bLogAction = logAction;
  mentorGst2bAppendAuditLogRow = appendAuditLogRow;
}

function mentorGst2bWorkbookKey(gstr2bName, booksName) {
  return gstr2bName + "::" + booksName;
}

function mentorGst2bDataHashSettingKey(gstr2bName, booksName) {
  return "MENTOR_GST2B_DATA_HASH::" + mentorGst2bWorkbookKey(gstr2bName, booksName);
}

function mentorGst2bEscapeHtml(text) {
  return String(text).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

// Pure computation — mirrors mentor-gst-reconciliation-ui.js's own
// mentorComputeGstReconciliation() exactly in shape and ordering, swapped
// to the gstr2b_vs_books pipeline (Phases 2-6 of this build). Nothing here
// touches the workbook.
function mentorComputeGst2bReconciliation(gstr2bSheet, booksSheet) {
  const gstr2bInput = { values: gstr2bSheet.result.values, headerRowIndex: gstr2bSheet.result.headerRowIndex, columns: gstr2bSheet.result.columns };
  const booksInput = { values: booksSheet.result.values, headerRowIndex: booksSheet.result.headerRowIndex, columns: booksSheet.result.columns };

  const comparisonSummary = reconcileGstr2bVsBooks(gstr2bInput, booksInput);
  const vendorVerification = verifyVendorReconciliationGstr2b(gstr2bInput, booksInput, comparisonSummary.vendors);
  const wrongHeadResult = detectWrongHeadGstr2b(gstr2bInput);
  const crossSheetWrongHeadResult = detectCrossSheetWrongHeadGstr2b(gstr2bInput, booksInput);
  const wrongHeadVerification = verifyWrongHeadFindings(gstr2bInput, wrongHeadResult.applicable ? wrongHeadResult.flagged : []);
  const crossSheetWrongHeadVerification = verifyCrossSheetWrongHeadFindingsGstr2b(gstr2bInput, booksInput, crossSheetWrongHeadResult.applicable ? crossSheetWrongHeadResult.flagged : []);

  const rcmBySource = [
    { sheetName: gstr2bSheet.sheetName, role: "gstr2b", ...gstr2bInput, result: detectRcmForSheet(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns) },
    { sheetName: booksSheet.sheetName, role: "purchase_register", ...booksInput, result: detectRcmForSheet(booksInput.values, booksInput.headerRowIndex, booksInput.columns) },
  ];
  const rcmVerification = verifyRcmBySource(rcmBySource);
  const gstr2bRcmRowIndices = new Set(rcmBySource[0].result.flagged.map((f) => f.rowIndex));
  const booksRcmRowIndices = new Set(rcmBySource[1].result.flagged.map((f) => f.rowIndex));

  const invoiceLevelExtrasResult = detectInvoiceLevelExtrasGstr2b(gstr2bInput, booksInput, {
    gstr2bExcludedRowIndices: gstr2bRcmRowIndices,
    booksExcludedRowIndices: booksRcmRowIndices,
  });

  const itcBySource = [
    { sheetName: gstr2bSheet.sheetName, role: "gstr2b", ...gstr2bInput, result: detectIneligibleItcForSheet(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns) },
    { sheetName: booksSheet.sheetName, role: "purchase_register", ...booksInput, result: detectIneligibleItcForSheet(booksInput.values, booksInput.headerRowIndex, booksInput.columns) },
  ];
  const dupBySource = [
    { sheetName: gstr2bSheet.sheetName, role: "gstr2b", ...gstr2bInput, result: findDuplicateInvoices(gstr2bInput.values, gstr2bInput.headerRowIndex, gstr2bInput.columns) },
    { sheetName: booksSheet.sheetName, role: "purchase_register", ...booksInput, result: findDuplicateInvoices(booksInput.values, booksInput.headerRowIndex, booksInput.columns) },
  ];
  const duplicateVerification = verifyDuplicateClustersBySource(dupBySource);

  const { rateMismatch: rateMismatchBySource } = runStandingValidators([
    { sheetName: gstr2bSheet.sheetName, role: "gstr2b", ...gstr2bInput },
    { sheetName: booksSheet.sheetName, role: "purchase_register", ...booksInput },
  ]);
  const rateMismatchVerification = verifyRateMismatchBySource(rateMismatchBySource);

  const hasWrongHeadFindings = (wrongHeadResult.applicable && wrongHeadResult.flagged.length > 0) || (crossSheetWrongHeadResult.applicable && crossSheetWrongHeadResult.flagged.length > 0);
  const hasExtraIn2BFindings = invoiceLevelExtrasResult.applicable && invoiceLevelExtrasResult.extraIn2B.length > 0;
  const hasExtraInBooksFindings = invoiceLevelExtrasResult.applicable && invoiceLevelExtrasResult.extraInBooks.length > 0;
  const hasPossibleMatchFindings = invoiceLevelExtrasResult.applicable && invoiceLevelExtrasResult.possibleMatches.length > 0;

  const categoriesWithFindings = [
    comparisonSummary.counts.discrepancy > 0,
    hasExtraIn2BFindings,
    hasExtraInBooksFindings,
    hasPossibleMatchFindings,
    hasWrongHeadFindings,
    rcmBySource.some((s) => s.result.flagged.length > 0),
    itcBySource.some((s) => s.result.applicable && s.result.flagged.length > 0),
    dupBySource.some((s) => s.result.applicable && s.result.clusters.length > 0),
    rateMismatchBySource.some((s) => s.result.applicable && s.result.flagged.length > 0),
    vendorVerification.disagreementCount > 0,
    duplicateVerification.disagreementCount > 0,
    rateMismatchVerification.disagreementCount > 0,
    wrongHeadVerification.disagreementCount > 0,
    crossSheetWrongHeadVerification.disagreementCount > 0,
    rcmVerification.disagreementCount > 0,
  ].filter(Boolean).length;

  const unresolvedItemCount =
    comparisonSummary.counts.discrepancy +
    (invoiceLevelExtrasResult.applicable ? invoiceLevelExtrasResult.extraIn2B.length : 0) +
    (invoiceLevelExtrasResult.applicable ? invoiceLevelExtrasResult.extraInBooks.length : 0) +
    (invoiceLevelExtrasResult.applicable ? invoiceLevelExtrasResult.possibleMatches.length : 0) +
    (wrongHeadResult.applicable ? wrongHeadResult.flagged.length : 0) +
    (crossSheetWrongHeadResult.applicable ? crossSheetWrongHeadResult.flagged.length : 0) +
    rcmBySource.reduce((sum, s) => sum + s.result.flagged.length, 0) +
    itcBySource.reduce((sum, s) => sum + (s.result.applicable ? s.result.flagged.length : 0), 0) +
    dupBySource.reduce((sum, s) => sum + (s.result.applicable ? s.result.clusters.length : 0), 0) +
    rateMismatchBySource.reduce((sum, s) => sum + (s.result.applicable ? s.result.flagged.length : 0), 0) +
    vendorVerification.disagreementCount +
    duplicateVerification.disagreementCount +
    rateMismatchVerification.disagreementCount +
    wrongHeadVerification.disagreementCount +
    crossSheetWrongHeadVerification.disagreementCount +
    rcmVerification.disagreementCount;

  // Populated only when the user picked gstr2b for THIS sheet via the
  // ambiguous-role prompt despite a structural signal pointing at gstr2a
  // (see mentor-gst-role-interpretation-ui.js's contradiction sanity-check)
  // — an audit trail for the report, not something that changes any
  // reconciliation figure.
  const classificationNote = gstr2bSheet.result.overriddenDespiteContradiction
    ? { sheetName: gstr2bSheet.sheetName, chosenRole: gstr2bSheet.result.role, note: gstr2bSheet.result.contradictionNote }
    : null;

  return {
    key: mentorGst2bWorkbookKey(gstr2bSheet.sheetName, booksSheet.sheetName),
    sheetNames: { gstr2b: gstr2bSheet.sheetName, books: booksSheet.sheetName },
    classificationNote,
    gstr2bHeaderRowIndex: gstr2bInput.headerRowIndex,
    booksHeaderRowIndex: booksInput.headerRowIndex,
    comparisonSummary,
    vendorVerification,
    duplicateVerification,
    rateMismatchVerification,
    wrongHeadVerification,
    crossSheetWrongHeadVerification,
    rcmVerification,
    invoiceLevelExtrasResult,
    wrongHeadResult,
    crossSheetWrongHeadResult,
    rcmBySource,
    itcBySource,
    dupBySource,
    rateMismatchBySource,
    totalVendors: comparisonSummary.totalGstins,
    matchedVendors: comparisonSummary.counts.matched,
    categoriesWithFindings,
    unresolvedItemCount,
  };
}

// proposal -> the exact data shape writeGstReconciliationReportGstr2b()
// reads via `data.X` — mirrors mentor-gst-reconciliation-ui.js's own
// buildGstReportWriterData(), including its own rationale (a real
// production bug happened there when this mapping was left inline).
function buildGst2bReportWriterData(proposal) {
  return {
    sheetNames: proposal.sheetNames,
    classificationNote: proposal.classificationNote,
    gstr2bHeaderRowIndex: proposal.gstr2bHeaderRowIndex,
    booksHeaderRowIndex: proposal.booksHeaderRowIndex,
    comparisonSummary: proposal.comparisonSummary,
    invoiceLevelExtrasResult: proposal.invoiceLevelExtrasResult,
    wrongHeadResult: proposal.wrongHeadResult,
    crossSheetWrongHeadResult: proposal.crossSheetWrongHeadResult,
    rcmBySource: proposal.rcmBySource,
    itcBySource: proposal.itcBySource,
    dupBySource: proposal.dupBySource,
    rateMismatchBySource: proposal.rateMismatchBySource,
    vendorVerification: proposal.vendorVerification,
    duplicateVerification: proposal.duplicateVerification,
    rateMismatchVerification: proposal.rateMismatchVerification,
    wrongHeadVerification: proposal.wrongHeadVerification,
    crossSheetWrongHeadVerification: proposal.crossSheetWrongHeadVerification,
    rcmVerification: proposal.rcmVerification,
  };
}

function mentorShowGst2bProposalCard(proposal) {
  const container = document.getElementById("mentor-gst2b-reconciliation-prompt");
  if (!container) return;

  const accent = "#1F7A6C"; // distinct from the 2A card's amber (#e08e0b), the P&L-suggestion blue, and the sheet-memory purple
  const verb = proposal.alreadyGenerated ? "Re-ran" : "Ran";
  const message =
    "Found GST data: '" + proposal.sheetNames.gstr2b + "' (GSTR-2B) vs '" + proposal.sheetNames.books + "' (Books). " + verb + " reconciliation — " +
    proposal.matchedVendors + " of " + proposal.totalVendors + " vendors matched; " +
    proposal.unresolvedItemCount + " item(s) need attention across " + proposal.categoriesWithFindings + " categor" + (proposal.categoriesWithFindings === 1 ? "y" : "ies") + ".";

  const actionVerb = proposal.alreadyGenerated ? "Regenerate" : "Generate";
  const regenerateNote = proposal.alreadyGenerated
    ? "The 'GST2B - ...' sheets already exist — regenerating replaces them with a fresh run (any manual edits made directly on those sheets will be overwritten, since they're recreated from scratch each time)."
    : "Nothing is filed or claimed — these are proposed for your review.";

  let html = "<div style=\"font-family:'Inter','Segoe UI',sans-serif;background:#FFFFFF;border:1px solid var(--line);border-left:4px solid " + accent + ";padding:10px 10px 10px 12px;border-radius:6px;font-size:12px;line-height:1.5;color:var(--ink);\">";
  html += "<div style='margin-bottom:8px;'>" + mentorGst2bEscapeHtml(message) + "</div>";
  html += "<div style='color:var(--ink-soft);margin-bottom:8px;'>" + actionVerb + " the review sheets (Extra in Books, Extra in 2B, Mismatch, Wrong Head, RCM, Ineligible ITC, Duplicate Invoices, Summary)? " + mentorGst2bEscapeHtml(regenerateNote) + "</div>";
  html += "<div>";
  html += "<button onclick='mentorAcceptGst2bReconciliation()' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;margin-right:6px;padding:3px 10px;background:var(--green-bg);color:var(--green);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">" + actionVerb + " the sheets</button>";
  html += "<button onclick='mentorDismissGst2bReconciliation()' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;padding:3px 10px;background:var(--ink-soft);color:var(--paper);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">Not now</button>";
  html += "</div></div>";

  container.innerHTML = html;
  container.style.display = "block";
}

function mentorHideGst2bProposalCard() {
  const container = document.getElementById("mentor-gst2b-reconciliation-prompt");
  if (container) {
    container.style.display = "none";
    container.innerHTML = "";
  }
}

// sheets: the already-loaded { items: [{name}, ...] } collection from the
// caller's own scan (mentor-gst-reconciliation-ui.js's mentorScanForGstReconciliation)
// — reused rather than reloaded, since the caller already has it.
async function mentorHandleGstr2bWorkflow(context, workflow, sheets, onScanRequested) {
  const gstr2bSheet = workflow.sheets.gstr2b;
  const booksSheet = workflow.sheets.purchaseRegister;
  const key = mentorGst2bWorkbookKey(gstr2bSheet.sheetName, booksSheet.sheetName);
  if (mentorGst2bHandledThisSession.has(key)) {
    console.log("MENTOR GST2B reconciliation: '" + key + "' already accepted/dismissed this session — skipping");
    return;
  }

  const alreadyGenerated = sheets.items.some((s) => s.name === "GST2B - Summary");
  const hashSettingKey = mentorGst2bDataHashSettingKey(gstr2bSheet.sheetName, booksSheet.sheetName);
  const currentDataHash = computeGstSourceDataHash(gstr2bSheet.result.values, booksSheet.result.values);
  const hashSetting = context.workbook.settings.getItemOrNullObject(hashSettingKey);
  hashSetting.load("value");
  await context.sync();
  const storedDataHash = hashSetting.isNullObject ? null : hashSetting.value;

  if (alreadyGenerated && storedDataHash === currentDataHash) {
    // Silent, same "nothing changed since last generation" principle as
    // 2A — minus the persistent summary card, which is out of this
    // phase's scope (see this file's own docstring).
    console.log("MENTOR GST2B reconciliation: '" + key + "' — source data unchanged since the last generation; staying silent");
    return;
  }

  console.log(
    "MENTOR GST2B reconciliation: workflow recognized — 2B='" + gstr2bSheet.sheetName + "', Books='" + booksSheet.sheetName + "'. " +
    (storedDataHash === null ? "No prior generation recorded." : storedDataHash === currentDataHash ? "Data unchanged, but output sheets are missing." : "Source data has changed since the last generation.") +
    " Computing..."
  );

  const proposal = mentorComputeGst2bReconciliation(gstr2bSheet, booksSheet);

  // Same second checkpoint as the 2A workflow (mentor-gst-reconciliation-
  // ui.js) — a sheet that scored confidently for gstr2b can still be
  // wrong, only visible once the actual results look implausible under
  // that assumption. See gst-mid-process-plausibility-check.js and that
  // file's own comment for the full rationale; skipped once the user has
  // already confirmed keeping this role despite a warning.
  if (!gstr2bSheet.result.overriddenDespiteContradiction) {
    const stepTwoTotals = buildStepTwoTotals(proposal.wrongHeadResult, proposal.crossSheetWrongHeadResult, proposal.rcmBySource, proposal.itcBySource, proposal.dupBySource, proposal.rateMismatchBySource);
    const summary = buildGstSummaryGstr2b(proposal.comparisonSummary, stepTwoTotals, proposal.invoiceLevelExtrasResult);
    const plausibility = checkMidProcessRolePlausibility(proposal.comparisonSummary, summary.totalTaxPer2B, summary.totalTaxPerBooks);

    if (plausibility.implausible) {
      const reasonText = plausibility.signals.map((s) => s.detail).join("; ");
      console.log("MENTOR GST2B reconciliation: '" + key + "' — reconciliation results look implausible assuming gstr2b (" + reasonText + "); asking the user to confirm the role before proposing anything");
      mentorShowGstAmbiguousRolePrompt(
        [
          {
            sheetName: gstr2bSheet.sheetName,
            candidates: ["gstr2a", "gstr2b"],
            columns: gstr2bSheet.result.columns,
            seedAsContradiction: { chosenRole: "gstr2b", contradiction: { label: reasonText, kind: "implausible_results" } },
          },
        ],
        onScanRequested
      );
      return;
    }
  }

  proposal.alreadyGenerated = alreadyGenerated;
  proposal.dataHashSettingKey = hashSettingKey;
  proposal.currentDataHash = currentDataHash;
  mentorPendingGst2bProposal = proposal;
  mentorShowGst2bProposalCard(proposal);
}

window.mentorAcceptGst2bReconciliation = async function () {
  if (!mentorPendingGst2bProposal) return;
  const proposal = mentorPendingGst2bProposal;
  mentorGst2bHandledThisSession.add(proposal.key);

  const actionVerb = proposal.alreadyGenerated ? "Regenerating" : "Generating";
  const container = document.getElementById("mentor-gst2b-reconciliation-prompt");
  if (container) container.innerHTML = "<div style=\"font-family:'Inter','Segoe UI',sans-serif;color:var(--ink-soft);font-size:11px;padding:6px 0;\">" + actionVerb + " the review sheets…</div>";

  try {
    let summary = null;
    await Excel.run(async (context) => {
      const result = await writeGstReconciliationReportGstr2b(context, buildGst2bReportWriterData(proposal));
      summary = result.summary;

      if (proposal.dataHashSettingKey) {
        context.workbook.settings.add(proposal.dataHashSettingKey, proposal.currentDataHash);
      }

      if (mentorGst2bAppendAuditLogRow) {
        const description =
          (proposal.alreadyGenerated ? "Re-ran" : "Ran") + " GSTR-2B-vs-Books reconciliation ('" + proposal.sheetNames.gstr2b + "' vs '" + proposal.sheetNames.books + "') — " +
          proposal.matchedVendors + "/" + proposal.totalVendors + " vendors matched, " + proposal.unresolvedItemCount +
          " item(s) flagged across " + proposal.categoriesWithFindings + " categories. Net provisionally eligible ITC: ₹" + summary.netProvisionallyEligible +
          ". " + (proposal.alreadyGenerated ? "Regenerated" : "Generated") + " GST2B review sheets.";
        await mentorGst2bAppendAuditLogRow(context, proposal.sheetNames.gstr2b, "(whole workbook)", description);
      }
    });

    mentorPendingGst2bProposal = null;
    mentorHideGst2bProposalCard();
    if (mentorGst2bLogAction) mentorGst2bLogAction("Generated GSTR-2B-vs-Books reconciliation review sheets");
  } catch (error) {
    console.error("MENTOR GST2B reconciliation: failed to write report sheets", error);
    if (container) {
      container.innerHTML = "<div style=\"font-family:'Inter','Segoe UI',sans-serif;background:#FFFFFF;border:1px solid var(--line);border-left:4px solid var(--red);padding:8px 10px;border-radius:6px;font-size:11px;color:var(--ink-soft);\">Something went wrong generating the review sheets: " + mentorGst2bEscapeHtml(error.message) + "</div>";
    }
  }

  mentorPendingGst2bProposal = null;
};

window.mentorDismissGst2bReconciliation = function () {
  if (mentorPendingGst2bProposal) mentorGst2bHandledThisSession.add(mentorPendingGst2bProposal.key);
  mentorPendingGst2bProposal = null;
  mentorHideGst2bProposalCard();
};

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    mentorGst2bInit,
    mentorHandleGstr2bWorkflow,
    mentorComputeGst2bReconciliation,
    buildGst2bReportWriterData,
    GST2B_REPORT_SHEET_NAMES,
  };
}
