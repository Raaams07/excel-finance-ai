/*
 * anthropic-sheet-role-screening-test.js
 * -------------------------------------------
 * Unit tests for anthropic-sheet-role-screening.js's prompt-building and
 * response-parsing logic, using a FAKE injected callAnthropic — no real
 * network call, no API key needed or used.
 *
 * IMPORTANT LIMITATION: same as vendor-itc-screening-test.js — this
 * validates the plumbing (prompt shape, request shape, enum-constrained
 * response parsing), NOT that the real model produces good judgments for
 * real free-text descriptions.
 *
 * Run with: node server/anthropic-sheet-role-screening-test.js
 */

const {
  buildScreeningPrompt,
  buildAnthropicRequestBody,
  parseScreeningResponse,
  screenSheetRole,
  buildRoleEnum,
  SCREENING_TOOL,
  ANTHROPIC_MODEL,
  UNSUPPORTED,
} = require("./anthropic-sheet-role-screening.js");
const { GST_ROLES } = require("../src/gst-reconciliation/gst-role-recognizer.js");

let failures = 0;
function assert(condition, description) {
  console.log(`${condition ? "PASS" : "FAIL"}  ${description}`);
  if (!condition) failures++;
}

function fakeToolUseResponse(role, reasoning) {
  return {
    id: "msg_fake",
    type: "message",
    role: "assistant",
    content: [{ type: "tool_use", id: "toolu_fake", name: "report_sheet_role_match", input: { role, reasoning } }],
  };
}

function runTests() {
  console.log("-- Role enum is built from GST_ROLES, not hardcoded --\n");

  const enumValues = buildRoleEnum();
  assert(GST_ROLES.every((r) => enumValues.includes(r)), "every real GST_ROLES entry is offered");
  assert(enumValues.includes(UNSUPPORTED), "'unsupported' is always offered alongside the real roles");
  assert(SCREENING_TOOL.input_schema.properties.role.enum.join(",") === enumValues.join(","), "the tool schema's enum is exactly buildRoleEnum()'s output");

  console.log("\n-- Prompt construction --\n");

  const prompt = buildScreeningPrompt("Sheet3", "this is my quarterly ITC statement I downloaded from the GST portal");
  assert(prompt.includes("Sheet3"), "prompt includes the sheet name");
  assert(prompt.includes("quarterly ITC statement"), "prompt includes the user's own description verbatim");
  assert(GST_ROLES.every((r) => prompt.includes(`"${r}"`)), "prompt lists every known role by name");
  assert(/never invent/i.test(prompt), "prompt explicitly instructs never to invent a category");
  assert(/unsupported/i.test(prompt), "prompt explicitly instructs when to say unsupported rather than force a match");

  const requestBody = buildAnthropicRequestBody("Sheet3", "my Tally purchase ledger");
  assert(requestBody.model === ANTHROPIC_MODEL, "request uses the configured model");
  assert(requestBody.tool_choice.type === "tool" && requestBody.tool_choice.name === SCREENING_TOOL.name, "tool_choice forces the screening tool — no freeform prose response");

  console.log("\n-- Response parsing: well-formed responses --\n");

  const gstr2bParsed = parseScreeningResponse(fakeToolUseResponse("gstr2b", "User's description explicitly says 'ITC statement', which is GSTR-2B."));
  assert(gstr2bParsed.role === "gstr2b", "a real role in the response is passed through");

  const unsupportedParsed = parseScreeningResponse(fakeToolUseResponse("unsupported", "Description says this is a GSTR-1 sales register, which MENTOR doesn't reconcile."));
  assert(unsupportedParsed.role === "unsupported", "an explicit 'unsupported' response is passed through, not forced onto a real role");

  console.log("\n-- The enum guarantee: a response outside the known roles is NEVER accepted as a new category --\n");

  const invented = parseScreeningResponse(fakeToolUseResponse("gstr1_vs_3b_totally_new_thing", "made up"));
  assert(invented.role === "unsupported", "a role string outside GST_ROLES+unsupported is coerced to 'unsupported', never accepted verbatim");
  assert(/unrecognized role/i.test(invented.reasoning), "the coercion is explained in the reasoning, not silent");

  console.log("\n-- Malformed responses handled explicitly, not silently --\n");

  const noToolUse = { content: [{ type: "text", text: "I'll just describe this in prose instead..." }] };
  let threw = false;
  try {
    parseScreeningResponse(noToolUse);
  } catch (e) {
    threw = true;
    assert(/tool_use/.test(e.message), "error message explains the model didn't call the tool");
  }
  assert(threw, "a response with no tool_use block throws instead of returning something malformed");

  console.log("\n-- End-to-end with injected fake callAnthropic (no network) --\n");

  return screenSheetRole("Sheet3", "quarterly ITC statement", async (requestBody) => {
    assert(requestBody.messages[0].content.includes("quarterly ITC statement"), "the injected callAnthropic received the built prompt");
    return fakeToolUseResponse("gstr2b", "Matches GSTR-2B.");
  }).then((result) => {
    assert(result.role === "gstr2b", "screenSheetRole returns the parsed role end-to-end");
  });
}

async function run() {
  await runTests();
  console.log("");
  if (failures > 0) {
    console.log(`${failures} check(s) FAILED.`);
    process.exitCode = 1;
  } else {
    console.log("All sheet-role screening plumbing checks passed.");
    console.log("NOTE: this only validates prompt/request/response plumbing against hand-built fake responses.");
    console.log("It does NOT validate real model judgment quality -- that needs a live call with your own ANTHROPIC_API_KEY.");
  }
}

run();
