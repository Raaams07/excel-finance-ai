/*
 * gst-reconciliation.js
 * -----------------------
 * Top-level entry point: given a workbook's sheets (as {name, values,
 * numberFormats}), recognizes each sheet's GST role, identifies which
 * registered workflow (if any) the recognized sheets complete, and — for
 * now, only gstr2a_vs_books — runs that workflow's reconciler and returns
 * the proposed summary.
 *
 * Adding a new workflow later means adding one more `if` branch here that
 * calls its own reconciler with its own sheets — not restructuring this
 * function or anything upstream of it.
 */

const { extractSheetSignals } = require("../sheet-classifier/signal-extractor.js");
const { recognizeGstRole } = require("./gst-role-recognizer.js");
const { identifyGstWorkflow } = require("./gst-workflows.js");
const { reconcileGstr2aVsBooks } = require("./gstr2a-vs-books-reconciler.js");

function recognizeGstSheets(sheets) {
  // sheets: [{ name, values, numberFormats?, formulas? }, ...]
  const results = {};
  for (const sheet of sheets) {
    const sheetSignals = extractSheetSignals(sheet.name, sheet.values, { numberFormats: sheet.numberFormats, formulas: sheet.formulas });
    const headerRowIndex = sheetSignals.headerRowIndex;
    const roleResult = recognizeGstRole(sheetSignals, sheet.values, headerRowIndex);
    results[sheet.name] = { ...roleResult, sheetSignals, values: sheet.values, headerRowIndex };
  }
  return results;
}

function summarizeRoleResults(roleResults) {
  const summary = {};
  for (const [sheetName, r] of Object.entries(roleResults)) {
    summary[sheetName] = { role: r.role, label: r.label, confidence: r.confidence, scores: r.scores, reason: r.reason };
  }
  return summary;
}

// Workflow IDs GST_WORKFLOWS has a real reconciler for. Anything registered
// in GST_WORKFLOWS but NOT listed here is deliberately left to hit the
// loud-fail guardrail below, rather than being silently ignored — the
// same "fails loudly instead of silently doing nothing" intent this
// function has always had for a forgotten reconciler wire-up.
const NOT_YET_IMPLEMENTED_WORKFLOW_IDS = new Set(["gstr2b_vs_books"]);

function runGstReconciliation(sheets, options) {
  const roleResults = recognizeGstSheets(sheets);
  const workflows = identifyGstWorkflow(roleResults);

  const gstr2aWorkflow = workflows.find((w) => w.workflowId === "gstr2a_vs_books");
  const otherRecognizedWorkflows = workflows
    .filter((w) => w.workflowId !== "gstr2a_vs_books")
    .map((w) => {
      if (!NOT_YET_IMPLEMENTED_WORKFLOW_IDS.has(w.workflowId)) {
        throw new Error(`Recognized workflow '${w.workflowId}' has no reconciler wired up yet`);
      }
      return { workflowId: w.workflowId, workflowLabel: w.label, status: "not_yet_supported" };
    });

  if (!gstr2aWorkflow) {
    // workflows.length === 0: nothing recognized at all -- identical to
    // this function's original "no_workflow_recognized" outcome.
    // workflows.length > 0: something WAS recognized (e.g. gstr2b_vs_books
    // alone), just nothing this function can reconcile yet -- a distinct
    // status, not "reconciled" with a fake-empty summary.
    return {
      status: workflows.length === 0 ? "no_workflow_recognized" : "no_supported_workflow_reconciled",
      otherRecognizedWorkflows,
      roleResults: summarizeRoleResults(roleResults),
    };
  }

  const gstr2aSheet = gstr2aWorkflow.sheets.gstr2a;
  const booksSheet = gstr2aWorkflow.sheets.purchaseRegister;

  const summary = reconcileGstr2aVsBooks(
    { values: gstr2aSheet.result.values, headerRowIndex: gstr2aSheet.result.headerRowIndex, columns: gstr2aSheet.result.columns },
    { values: booksSheet.result.values, headerRowIndex: booksSheet.result.headerRowIndex, columns: booksSheet.result.columns },
    options
  );

  return {
    status: "reconciled",
    workflowId: gstr2aWorkflow.workflowId,
    workflowLabel: gstr2aWorkflow.label,
    sheets: { gstr2a: gstr2aSheet.sheetName, purchaseRegister: booksSheet.sheetName },
    summary,
    otherRecognizedWorkflows,
    roleResults: summarizeRoleResults(roleResults),
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { recognizeGstSheets, runGstReconciliation };
}
