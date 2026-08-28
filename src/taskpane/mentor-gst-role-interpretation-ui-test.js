/*
 * mentor-gst-role-interpretation-ui-test.js
 * -------------------------------------------------
 * Unit tests for the pure/persistence logic in
 * mentor-gst-role-interpretation-ui.js — identifyUnresolvedGstinSheets()
 * (which sheets are worth prompting about) and applyGstRoleOverrides()
 * (reading back a previously-confirmed per-workbook role override), using
 * a fake Excel context (in-memory settings store, no real Office.js/DOM).
 *
 * Same convention as mentor-gst-reconciliation-ui-test.js: no jsdom, no
 * real Excel context — only the logic that doesn't need either.
 *
 * Run with: node src/taskpane/mentor-gst-role-interpretation-ui-test.js
 */

global.window = { localStorage: { getItem: () => null, setItem: () => {} } };

// Minimal DOM stub — only what mentorShowGstAmbiguousRolePrompt's render
// path touches (getElementById -> .innerHTML / .style.display) — needed to
// cover the mid-process entry point (seedAsContradiction), which renders
// straight into the "Keep X / Switch to Y" stage rather than the initial
// 2-button choice the upfront flow starts at.
let lastRenderedHtml = null;
let lastDisplayValue = null;
global.document = {
  getElementById: (id) => {
    if (id !== "mentor-gst-ambiguous-role-prompt") return null;
    return {
      set innerHTML(v) {
        lastRenderedHtml = v;
      },
      get innerHTML() {
        return lastRenderedHtml;
      },
      style: {
        set display(v) {
          lastDisplayValue = v;
        },
        get display() {
          return lastDisplayValue;
        },
      },
    };
  },
};

const {
  applyGstRoleOverrides,
  identifyUnresolvedGstinSheets,
  SETTING_KEY_PREFIX,
  applyGstAmbiguousRoleOverrides,
  identifyUnresolvedAmbiguousSheets,
  SETTING_KEY_PREFIX_AMBIGUOUS,
  mentorShowGstAmbiguousRolePrompt,
} = require("./mentor-gst-role-interpretation-ui.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function makeFakeContext(initialSettings) {
  const store = { ...(initialSettings || {}) };
  let getCalls = 0;
  return {
    _getCalls: () => getCalls,
    workbook: {
      settings: {
        getItemOrNullObject(key) {
          getCalls++;
          const has = Object.prototype.hasOwnProperty.call(store, key);
          return { isNullObject: !has, value: has ? store[key] : undefined, load() {} };
        },
        add(key, value) {
          store[key] = value;
        },
      },
    },
    sync: async () => {},
  };
}

function fakeRoleResult(role, gstin) {
  return { role, label: role, confidence: role === "unknown" ? "none" : "high", scores: {}, matchedRules: [], columns: { gstin } };
}

function fakeAmbiguousRoleResult(role, ambiguousBetween, columns) {
  return { role, label: role, confidence: "medium", scores: {}, matchedRules: [], columns: columns || { gstin: 0 }, ambiguousBetween };
}

function runIdentifyUnresolvedGstinSheets() {
  console.log("-- identifyUnresolvedGstinSheets: only unrecognized, GSTIN-shaped sheets are worth asking about --\n");

  const roleResults = {
    "2A": fakeRoleResult("gstr2a", 0),
    Mystery: fakeRoleResult("unknown", 2), // unknown, but has a GSTIN column -> worth asking
    "Random Notes": fakeRoleResult("unknown", null), // unknown, no GSTIN column at all -> not worth asking
  };

  const result = identifyUnresolvedGstinSheets(roleResults);
  assert(result.length === 1 && result[0] === "Mystery", "only the GSTIN-shaped unrecognized sheet is offered, not the recognized one or the non-GST one");

  console.log("");
}

async function runApplyGstRoleOverridesWithStoredAnswer() {
  console.log("-- applyGstRoleOverrides: a previously-confirmed override is applied --\n");

  const context = makeFakeContext({ [SETTING_KEY_PREFIX + "Mystery"]: "gstr2b" });
  const roleResults = { "2A": fakeRoleResult("gstr2a", 0), Mystery: fakeRoleResult("unknown", 2) };

  const result = await applyGstRoleOverrides(context, roleResults);
  assert(result.Mystery.role === "gstr2b", "Mystery's role is overridden from the stored answer");
  assert(result.Mystery.overridden === true, "the overridden result is flagged so it's distinguishable from an auto-recognized one");
  assert(result.Mystery.confidence === "manual", "overridden confidence is explicitly 'manual', not inherited from the unknown result");
  assert(result["2A"] === roleResults["2A"], "an already-recognized sheet is passed through completely untouched");

  console.log("");
}

async function runApplyGstRoleOverridesWithNoStoredAnswer() {
  console.log("-- applyGstRoleOverrides: no stored answer -> role stays 'unknown', untouched --\n");

  const context = makeFakeContext({});
  const roleResults = { Mystery: fakeRoleResult("unknown", 2) };

  const result = await applyGstRoleOverrides(context, roleResults);
  assert(result.Mystery.role === "unknown", "with nothing stored, the role is left exactly as recognizeGstRole() produced it");
  assert(!result.Mystery.overridden, "no override flag is set when nothing was stored");

  console.log("");
}

async function runApplyGstRoleOverridesSkipsRecognizedSheets() {
  console.log("-- applyGstRoleOverrides: never bothers checking settings for an already-recognized sheet --\n");

  const context = makeFakeContext({});
  const roleResults = { "2A": fakeRoleResult("gstr2a", 0), Books: fakeRoleResult("purchase_register", 3) };

  await applyGstRoleOverrides(context, roleResults);
  assert(context._getCalls() === 0, "no settings lookup happens at all when every sheet is already recognized");

  console.log("");
}

function runIdentifyUnresolvedAmbiguousSheets() {
  console.log("-- identifyUnresolvedAmbiguousSheets: only sheets still carrying ambiguousBetween are worth asking about --\n");

  const roleResults = {
    "2A": fakeRoleResult("gstr2a", 0), // recognized cleanly, no ambiguousBetween at all
    "GSTR 2B - Data": fakeAmbiguousRoleResult("gstr2a", ["gstr2a", "gstr2b"], { gstin: 0, taxAmount: null }),
  };

  const result = identifyUnresolvedAmbiguousSheets(roleResults);
  assert(result.length === 1 && result[0].sheetName === "GSTR 2B - Data", "only the ambiguous sheet is offered, not the cleanly-recognized one");
  assert(Array.isArray(result[0].candidates) && result[0].candidates.join(",") === "gstr2a,gstr2b", "the two candidate roles are carried through for the prompt to render");
  assert(result[0].columns.gstin === 0, "the sheet's identified columns are carried through for the post-answer contradiction check");

  console.log("");
}

async function runApplyGstAmbiguousRoleOverridesWithStoredAnswer() {
  console.log("-- applyGstAmbiguousRoleOverrides: a previously-confirmed answer is applied, no contradiction --\n");

  const context = makeFakeContext({
    [SETTING_KEY_PREFIX_AMBIGUOUS + "GSTR 2B - Data"]: { role: "gstr2b", overriddenDespiteContradiction: false, contradictionNote: null },
  });
  const roleResults = { "GSTR 2B - Data": fakeAmbiguousRoleResult("gstr2a", ["gstr2a", "gstr2b"]) };

  const result = await applyGstAmbiguousRoleOverrides(context, roleResults);
  assert(result["GSTR 2B - Data"].role === "gstr2b", "role is replaced with the user's confirmed answer");
  assert(result["GSTR 2B - Data"].confidence === "manual", "confidence is explicitly 'manual' once a human has answered");
  assert(result["GSTR 2B - Data"].overridden === true, "flagged as overridden, same convention as the unknown-role flow");
  assert(result["GSTR 2B - Data"].ambiguousBetween === null, "ambiguousBetween is cleared once resolved, so it's never re-prompted");
  assert(result["GSTR 2B - Data"].overriddenDespiteContradiction === false, "no contradiction was raised for this answer");

  console.log("");
}

async function runApplyGstAmbiguousRoleOverridesCarriesContradictionNote() {
  console.log("-- applyGstAmbiguousRoleOverrides: an answer given despite a contradiction carries the note through --\n");

  const context = makeFakeContext({
    [SETTING_KEY_PREFIX_AMBIGUOUS + "GSTR 2B - Data"]: {
      role: "gstr2a",
      overriddenDespiteContradiction: true,
      contradictionNote: "has 2B-reconciliation-specific columns (combined Tax Amount, or Get-in-period/Reconcile-in-period) that a raw GSTR-2A export never carries",
    },
  });
  const roleResults = { "GSTR 2B - Data": fakeAmbiguousRoleResult("gstr2a", ["gstr2a", "gstr2b"]) };

  const result = await applyGstAmbiguousRoleOverrides(context, roleResults);
  assert(result["GSTR 2B - Data"].role === "gstr2a", "the user's original choice is still honored even though they saw a contradiction warning");
  assert(result["GSTR 2B - Data"].overriddenDespiteContradiction === true, "the override-despite-contradiction flag is carried through for the report writer");
  assert(typeof result["GSTR 2B - Data"].contradictionNote === "string" && result["GSTR 2B - Data"].contradictionNote.length > 0, "the human-readable contradiction reason is carried through");

  console.log("");
}

async function runApplyGstAmbiguousRoleOverridesWithNoStoredAnswer() {
  console.log("-- applyGstAmbiguousRoleOverrides: no stored answer -> left untouched, still ambiguous --\n");

  const context = makeFakeContext({});
  const roleResults = { "GSTR 2B - Data": fakeAmbiguousRoleResult("gstr2a", ["gstr2a", "gstr2b"]) };

  const result = await applyGstAmbiguousRoleOverrides(context, roleResults);
  assert(result["GSTR 2B - Data"] === roleResults["GSTR 2B - Data"], "with nothing stored yet, the result is passed through completely untouched, still carrying ambiguousBetween");

  console.log("");
}

async function runApplyGstAmbiguousRoleOverridesSkipsPurchaseRegisterSheets() {
  console.log("-- applyGstAmbiguousRoleOverrides: never bothers checking settings for a purchase_register sheet --\n");

  const context = makeFakeContext({});
  const roleResults = { Books: fakeRoleResult("purchase_register", 3) };

  await applyGstAmbiguousRoleOverrides(context, roleResults);
  assert(context._getCalls() === 0, "no settings lookup happens for a sheet that isn't gstr2a/gstr2b and isn't ambiguous — only that pair can ever have a mid-process-triggered override");

  console.log("");
}

// A confidently-recognized gstr2a/gstr2b sheet (ambiguousBetween null) is
// STILL checked for a stored override — deliberately, not a gap. It covers
// a mid-process-triggered override from a PRIOR scan (see this file's own
// docstring on the ambiguous-role section): the plausibility check found
// the role implausible after the fact, the user answered, and by the NEXT
// scan the sheet scores confidently again — ambiguousBetween is gone, but
// the stored answer still needs to be found and applied.
async function runApplyGstAmbiguousRoleOverridesChecksConfidentGstr2aGstr2bSheetsToo() {
  console.log("-- applyGstAmbiguousRoleOverrides: still checks a confident gstr2a/gstr2b sheet, for a mid-process-triggered override --\n");

  const context = makeFakeContext({ [SETTING_KEY_PREFIX_AMBIGUOUS + "GSTR 2B - Data"]: { role: "gstr2b", overriddenDespiteContradiction: false, contradictionNote: null } });
  const roleResults = { "GSTR 2B - Data": fakeRoleResult("gstr2a", 0) }; // confident, no ambiguousBetween — as if from a prior mid-process resolution

  const result = await applyGstAmbiguousRoleOverrides(context, roleResults);
  assert(result["GSTR 2B - Data"].role === "gstr2b", "the previously mid-process-confirmed answer is found and applied even though the sheet is no longer flagged ambiguous this scan");

  console.log("");
}

// The mid-process plausibility check (gst-mid-process-plausibility-check.js,
// wired in from mentor-gst-reconciliation-ui.js / mentor-gst2b-
// reconciliation-ui.js) enters this SAME prompt directly at the
// "contradiction" stage via seedAsContradiction, since it already has a
// working role assumption to show "Keep X / Switch to Y" against — never
// the initial 2-button choice a blank-slate ambiguity starts at.
function runSeedAsContradictionRendersKeepSwitchStage() {
  console.log("-- mentorShowGstAmbiguousRolePrompt: seedAsContradiction renders straight into Keep/Switch, not the 2-button choice --\n");

  lastRenderedHtml = null;
  lastDisplayValue = null;

  mentorShowGstAmbiguousRolePrompt(
    [
      {
        sheetName: "GSTR 2B - Data",
        candidates: ["gstr2a", "gstr2b"],
        columns: { gstin: 0, taxAmount: null, getInPeriod: null, reconcileInPeriod: null, voucherNumber: null, particulars: null },
        seedAsContradiction: { chosenRole: "gstr2a", contradiction: { label: "only 5.0% of 20 vendors matched", kind: "implausible_results" } },
      },
    ],
    () => {}
  );

  assert(lastDisplayValue === "block", "the prompt container is shown");
  assert(lastRenderedHtml.includes("Keep"), "renders a 'Keep' button for the assumed role, not a blank 2-button choice");
  assert(lastRenderedHtml.includes("Switch to"), "renders a 'Switch to' button for the alternate role");
  assert(lastRenderedHtml.includes("look implausible"), "uses the implausible-results phrasing, not the structural-contradiction wording");

  console.log("");
}

async function run() {
  runIdentifyUnresolvedGstinSheets();
  await runApplyGstRoleOverridesWithStoredAnswer();
  await runApplyGstRoleOverridesWithNoStoredAnswer();
  await runApplyGstRoleOverridesSkipsRecognizedSheets();
  runIdentifyUnresolvedAmbiguousSheets();
  await runApplyGstAmbiguousRoleOverridesWithStoredAnswer();
  await runApplyGstAmbiguousRoleOverridesCarriesContradictionNote();
  await runApplyGstAmbiguousRoleOverridesWithNoStoredAnswer();
  await runApplyGstAmbiguousRoleOverridesSkipsPurchaseRegisterSheets();
  await runApplyGstAmbiguousRoleOverridesChecksConfidentGstr2aGstr2bSheetsToo();
  runSeedAsContradictionRendersKeepSwitchStage();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-role-interpretation-ui checks passed.");
  }
}

run();
