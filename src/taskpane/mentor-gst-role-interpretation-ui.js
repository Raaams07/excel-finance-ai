/* global Excel, fetch */

/*
 * mentor-gst-role-interpretation-ui.js
 * -------------------------------------------
 * When a sheet has a GSTIN-shaped column (so it's plausibly GST data at
 * all) but gst-role-recognizer.js still couldn't confidently place it into
 * a known role, this lets the USER describe the sheet in their own words
 * and optionally asks the existing AI-screening proxy (server/anthropic-
 * sheet-role-screening.js — same local proxy, same opt-in-cost pattern as
 * the Ineligible ITC vendor-name suggestion feature) to map that
 * description to the closest role MENTOR actually has reconciliation logic
 * for. User-initiated only: the AI call fires only when the user types a
 * description and clicks the button, never automatically on scan.
 *
 * "Propose, don't auto-execute" applies here exactly as everywhere else in
 * this codebase: an AI-suggested role is shown as something to CONFIRM,
 * never silently applied. Once confirmed, it's written as a per-workbook
 * override (context.workbook.settings, same mechanism this file's sibling
 * UI modules already use for the source-data-hash) keyed by sheet name, so
 * the user is never asked again for that same sheet in that workbook.
 *
 * Deliberately does NOT touch the Tier 1 (cross-client shared) pattern
 * memory the way column/sheet-label memory does — a role mapping is a
 * reconciliation-affecting decision, not a generic display label, so it
 * stays scoped to the one workbook the user actually confirmed it in.
 */

const { GST_ROLES, ROLE_LABELS } = require("../gst-reconciliation/gst-role-recognizer.js");

const SHEET_ROLE_INTERPRETATION_PROXY_URL = "http://localhost:3001/api/sheet-role-interpretation";
const SETTING_KEY_PREFIX = "mentor-gst-role-override::";

// sheetName -> { description, state: "idle"|"loading"|"done"|"error", result: {role, reasoning, mock} | null, error: string | null }
const mentorRoleInterpretationState = new Map();
let mentorRoleInterpretationOnResolved = null;
let mentorRoleInterpretationActiveSheetNames = []; // the fixed list shown for the current scan, set once by mentorShowGstRoleInterpretationPrompt
const mentorDismissedRoleInterpretationThisSession = new Set();

function mentorRoleInterpretationEscapeHtml(value) {
  return String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// -- Per-workbook override persistence (Tier 2 only, this workbook only) --

async function readGstRoleOverride(context, sheetName) {
  const setting = context.workbook.settings.getItemOrNullObject(SETTING_KEY_PREFIX + sheetName);
  setting.load("value");
  await context.sync();
  return setting.isNullObject ? null : setting.value;
}

async function writeGstRoleOverride(context, sheetName, role) {
  context.workbook.settings.add(SETTING_KEY_PREFIX + sheetName, role);
  await context.sync();
}

// roleResultsBySheet: recognizeGstSheets()'s output. Returns a NEW object
// (input untouched) where any sheet with a stored override has its role
// replaced — confidence "manual" so it's visibly distinguishable from an
// auto-recognized result anywhere confidence is surfaced.
async function applyGstRoleOverrides(context, roleResultsBySheet) {
  const result = {};
  for (const [sheetName, roleResult] of Object.entries(roleResultsBySheet)) {
    if (roleResult.role !== "unknown" || roleResult.columns.gstin === null) {
      result[sheetName] = roleResult;
      continue;
    }
    const override = await readGstRoleOverride(context, sheetName);
    result[sheetName] = override ? { ...roleResult, role: override, label: ROLE_LABELS[override], confidence: "manual", overridden: true } : roleResult;
  }
  return result;
}

// Sheets worth prompting about: GSTIN-shaped (so plausibly GST data) but
// still unrecognized after overrides are applied, and not dismissed this
// session. Anything without a GSTIN column is almost certainly unrelated
// data and would just be noise to ask about.
function identifyUnresolvedGstinSheets(roleResultsBySheet) {
  return Object.entries(roleResultsBySheet)
    .filter(([sheetName, r]) => r.role === "unknown" && r.columns.gstin !== null && !mentorDismissedRoleInterpretationThisSession.has(sheetName))
    .map(([sheetName]) => sheetName);
}

function mentorRenderGstRoleInterpretationPrompt(sheetNames) {
  const container = document.getElementById("mentor-gst-role-interpretation-prompt");
  if (!container) return;

  if (sheetNames.length === 0) {
    container.style.display = "none";
    container.innerHTML = "";
    return;
  }

  const knownRoleLabels = GST_ROLES.map((r) => ROLE_LABELS[r]).join(", ");
  let html = "<div style=\"font-family:'Inter','Segoe UI',sans-serif;background:#FFFFFF;border:1px solid var(--line);border-left:4px solid #7A5FD1;padding:10px 10px 10px 12px;border-radius:6px;font-size:12px;line-height:1.5;color:var(--ink);\">";

  sheetNames.forEach((sheetName, index) => {
    if (!mentorRoleInterpretationState.has(sheetName)) mentorRoleInterpretationState.set(sheetName, { description: "", state: "idle", result: null, error: null });
    const s = mentorRoleInterpretationState.get(sheetName);
    const isLast = index === sheetNames.length - 1;

    html += isLast ? "<div>" : "<div style='margin-bottom:10px;padding-bottom:10px;border-bottom:1px solid var(--line);'>";
    html += "<div style='margin-bottom:6px;'>MENTOR found GSTIN-shaped data on <b>'" + mentorRoleInterpretationEscapeHtml(sheetName) + "'</b> but couldn't tell what it is. Known types: " + mentorRoleInterpretationEscapeHtml(knownRoleLabels) + ".</div>";

    if (s.state === "idle" || s.state === "error") {
      html +=
        "<textarea id='mentor-gst-role-desc-" + mentorRoleInterpretationEscapeHtml(sheetName) + "' placeholder=\"Describe this sheet in your own words (e.g. 'my quarterly ITC statement from the portal')\" " +
        "style=\"width:100%;box-sizing:border-box;font-family:'Inter','Segoe UI',sans-serif;font-size:11px;padding:5px 8px;border:1px solid var(--line);border-radius:4px;color:var(--ink);background:var(--paper);resize:vertical;min-height:36px;\">" +
        mentorRoleInterpretationEscapeHtml(s.description) + "</textarea>";
      if (s.state === "error") html += "<div style='color:var(--red);margin-top:4px;'>" + mentorRoleInterpretationEscapeHtml(s.error) + "</div>";
      html += "<div style='margin-top:6px;'>";
      html += "<button onclick='mentorGstFetchSheetRoleInterpretation(" + JSON.stringify(sheetName) + ")' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;margin-right:6px;padding:3px 10px;background:#7A5FD1;color:#FFFFFF;border:none;border-radius:4px;cursor:pointer;font-size:11px;\">Ask MENTOR to match this</button>";
      html += "<button onclick='mentorGstDismissSheetRoleInterpretation(" + JSON.stringify(sheetName) + ")' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;padding:3px 10px;background:var(--ink-soft);color:var(--paper);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">Not now</button>";
      html += "</div>";
    } else if (s.state === "loading") {
      html += "<div style='color:var(--ink-soft);'>Checking against MENTOR's known sheet types…</div>";
    } else if (s.state === "done" && s.result.role !== "unsupported") {
      html +=
        "<div style='color:var(--ink-soft);margin-bottom:4px;'>MENTOR thinks this might be <b>" + mentorRoleInterpretationEscapeHtml(ROLE_LABELS[s.result.role]) + "</b>" +
        (s.result.mock ? " [MOCK — no real LLM call]" : "") + ". " + mentorRoleInterpretationEscapeHtml(s.result.reasoning) + "</div>";
      html += "<button onclick='mentorGstConfirmSheetRoleInterpretation(" + JSON.stringify(sheetName) + ")' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;margin-right:6px;padding:3px 10px;background:var(--green-bg);color:var(--green);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">Confirm — treat as " + mentorRoleInterpretationEscapeHtml(ROLE_LABELS[s.result.role]) + "</button>";
      html += "<button onclick='mentorGstDismissSheetRoleInterpretation(" + JSON.stringify(sheetName) + ")' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;padding:3px 10px;background:var(--ink-soft);color:var(--paper);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">Not this</button>";
    } else if (s.state === "done" && s.result.role === "unsupported") {
      html += "<div style='color:var(--ink-soft);'>This sheet type isn't supported by MENTOR yet — " + mentorRoleInterpretationEscapeHtml(s.result.reasoning) + "</div>";
      html += "<button onclick='mentorGstDismissSheetRoleInterpretation(" + JSON.stringify(sheetName) + ")' style=\"font-family:'Space Grotesk','Segoe UI',sans-serif;font-weight:500;margin-top:6px;padding:3px 10px;background:var(--ink-soft);color:var(--paper);border:none;border-radius:4px;cursor:pointer;font-size:11px;\">OK</button>";
    }

    html += "</div>";
  });

  html += "</div>";

  container.innerHTML = html;
  container.style.display = "block";
}

function mentorRerenderGstRoleInterpretationPrompt() {
  const visible = mentorRoleInterpretationActiveSheetNames.filter((n) => !mentorDismissedRoleInterpretationThisSession.has(n));
  mentorRenderGstRoleInterpretationPrompt(visible);
}

function mentorShowGstRoleInterpretationPrompt(sheetNames, onResolved) {
  mentorRoleInterpretationOnResolved = onResolved;
  mentorRoleInterpretationActiveSheetNames = sheetNames;
  mentorRerenderGstRoleInterpretationPrompt();
}

function mentorHideGstRoleInterpretationPrompt() {
  const container = document.getElementById("mentor-gst-role-interpretation-prompt");
  if (container) {
    container.style.display = "none";
    container.innerHTML = "";
  }
}

window.mentorGstFetchSheetRoleInterpretation = async function (sheetName) {
  const textarea = document.getElementById("mentor-gst-role-desc-" + sheetName);
  const description = textarea ? textarea.value.trim() : "";
  const s = mentorRoleInterpretationState.get(sheetName) || { description: "", state: "idle", result: null, error: null };

  if (!description) {
    s.state = "error";
    s.error = "Type a short description first.";
    mentorRoleInterpretationState.set(sheetName, s);
    mentorRerenderGstRoleInterpretationPrompt();
    return;
  }

  s.description = description;
  s.state = "loading";
  mentorRoleInterpretationState.set(sheetName, s);
  mentorRerenderGstRoleInterpretationPrompt();

  try {
    const response = await fetch(SHEET_ROLE_INTERPRETATION_PROXY_URL, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ sheetName, description }),
    });
    let responseBody = null;
    try {
      responseBody = await response.json();
    } catch (parseError) {
      responseBody = null;
    }
    if (!response.ok || !responseBody || typeof responseBody.role !== "string") {
      throw new Error((responseBody && responseBody.error) || "Sheet-role interpretation server returned status " + response.status);
    }
    s.state = "done";
    s.result = responseBody;
  } catch (error) {
    console.error("MENTOR sheet-role interpretation error:", error);
    s.state = "error";
    s.error = "Couldn't reach MENTOR's local suggestion server. Is it running (npm run gst-suggestions-proxy)?";
  }
  mentorRoleInterpretationState.set(sheetName, s);
  mentorRerenderGstRoleInterpretationPrompt();
};

window.mentorGstConfirmSheetRoleInterpretation = async function (sheetName) {
  const s = mentorRoleInterpretationState.get(sheetName);
  if (!s || s.state !== "done" || !s.result || s.result.role === "unsupported") return;

  await Excel.run(async (context) => {
    await writeGstRoleOverride(context, sheetName, s.result.role);
  });

  mentorRoleInterpretationState.delete(sheetName);
  mentorHideGstRoleInterpretationPrompt();
  if (mentorRoleInterpretationOnResolved) mentorRoleInterpretationOnResolved();
};

window.mentorGstDismissSheetRoleInterpretation = function (sheetName) {
  mentorDismissedRoleInterpretationThisSession.add(sheetName);
  mentorRoleInterpretationState.delete(sheetName);
  mentorRerenderGstRoleInterpretationPrompt();
};

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    applyGstRoleOverrides,
    identifyUnresolvedGstinSheets,
    mentorShowGstRoleInterpretationPrompt,
    mentorHideGstRoleInterpretationPrompt,
    SETTING_KEY_PREFIX,
  };
}
