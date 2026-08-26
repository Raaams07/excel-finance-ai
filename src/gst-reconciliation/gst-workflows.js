/*
 * gst-workflows.js
 * -----------------
 * Registry of known GST reconciliation WORKFLOWS — each one a pair (or
 * set) of roles that, together, describe a specific comparison GST law
 * requires or that standard compliance practice performs.
 *
 * This is the piece that makes "GST reconciliation" more than one
 * hardcoded comparison: sheet recognition answers "what role is this
 * sheet playing," and this registry answers "given the roles present in
 * this workbook, which reconciliation workflow (if any) can actually be
 * run." Adding GSTR-1 vs GSTR-3B later means registering a new entry here
 * plus a new role pair in gst-role-recognizer.js and a new reconciler file
 * — this file and the recognizer never need to change for that addition,
 * and neither does gstr2a-vs-books-reconciler.js.
 */

const GST_WORKFLOWS = {
  gstr2a_vs_books: {
    label: "GSTR-2A vs Books (ITC reconciliation)",
    // GST law requires ITC claimed in a taxpayer's books to be supportable
    // by what suppliers have actually reported (CGST Rule 36(4) / Section
    // 16 conditions for availing input tax credit) — this is the standard
    // first-pass check for that: does the same supplier's GSTIN show the
    // same taxable value and tax in both the government's 2A and the
    // buyer's own purchase register.
    roles: { gstr2a: "gstr2a", purchaseRegister: "purchase_register" },
  },
  gstr2b_vs_books: {
    label: "GSTR-2B vs Books (ITC reconciliation)",
    // GSTR-2B is the auto-generated STATIC ITC statement — unlike 2A (a
    // live tracking view), 2B is what actually gates which credit can
    // currently be claimed (CGST Act Section 16(2)(aa) / Rule 36(4)). Same
    // shape of comparison as gstr2a_vs_books (does the buyer's own
    // purchase register agree with the government-sourced figures), but a
    // genuinely separate workflow — a workbook can have either, both, or
    // neither present, entirely independent of whether a 2A sheet exists.
    roles: { gstr2b: "gstr2b", purchaseRegister: "purchase_register" },
  },
  // Future extension point — NOT implemented yet:
  // gstr1_vs_gstr3b: {
  //   label: "GSTR-1 vs GSTR-3B (outward supply reconciliation)",
  //   roles: { gstr1: "gstr1", gstr3b: "gstr3b" },
  // },
};

// roleResultsBySheet: { sheetName: recognizeGstRole() result, ... }
// Returns an ARRAY of every fully-satisfied workflow — i.e. every role it
// requires is played by exactly one recognized sheet — in GST_WORKFLOWS
// registration order. Empty array if none is complete yet (e.g. only one
// of a workflow's required sheets is present so far). A workbook can
// satisfy more than one workflow at once (e.g. 2A, 2B, and Books all
// recognized together) — every caller MUST handle zero, one, or several
// results, never assume at most one.
function identifyGstWorkflow(roleResultsBySheet) {
  const sheetNamesByRole = {};
  for (const [sheetName, result] of Object.entries(roleResultsBySheet)) {
    if (!result || result.role === "unknown") continue;
    // If two sheets recognize as the same role, prefer whichever scored
    // higher confidence — ambiguous, but a workflow needs exactly one
    // sheet per role to run at all.
    const existing = sheetNamesByRole[result.role];
    if (!existing || (result.confidence === "high" && existing.confidence !== "high")) {
      sheetNamesByRole[result.role] = { sheetName, confidence: result.confidence, result };
    }
  }

  const completedWorkflows = [];
  for (const [workflowId, workflow] of Object.entries(GST_WORKFLOWS)) {
    const requiredRoles = Object.values(workflow.roles);
    const allPresent = requiredRoles.every((role) => sheetNamesByRole[role]);
    if (!allPresent) continue;

    const sheets = {};
    for (const [key, role] of Object.entries(workflow.roles)) {
      sheets[key] = { sheetName: sheetNamesByRole[role].sheetName, result: sheetNamesByRole[role].result };
    }
    completedWorkflows.push({ workflowId, label: workflow.label, sheets });
  }

  return completedWorkflows;
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { GST_WORKFLOWS, identifyGstWorkflow };
}
