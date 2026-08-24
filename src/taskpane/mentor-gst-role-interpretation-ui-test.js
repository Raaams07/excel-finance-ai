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

const { applyGstRoleOverrides, identifyUnresolvedGstinSheets, SETTING_KEY_PREFIX } = require("./mentor-gst-role-interpretation-ui.js");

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

async function run() {
  runIdentifyUnresolvedGstinSheets();
  await runApplyGstRoleOverridesWithStoredAnswer();
  await runApplyGstRoleOverridesWithNoStoredAnswer();
  await runApplyGstRoleOverridesSkipsRecognizedSheets();

  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All gst-role-interpretation-ui checks passed.");
  }
}

run();
