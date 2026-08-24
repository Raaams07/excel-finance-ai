/*
 * anthropic-sheet-role-screening.js
 * -------------------------------------
 * Maps a user's own free-text description of a sheet MENTOR couldn't
 * auto-recognize ("this is my quarterly ITC statement from the portal")
 * to the closest role MENTOR actually has reconciliation logic for, or
 * reports that none fits — never a freeform/invented category.
 *
 * The "never invent a new category" guarantee is structural, not just a
 * prompt instruction: SCREENING_TOOL's `role` field is a hard enum built
 * from gst-role-recognizer.js's own GST_ROLES (+ "unsupported") via
 * buildRoleEnum(), and tool_choice forces the model to call this exact
 * tool. Anthropic's tool-use can't return a value outside that enum, so
 * there is no code path that accepts a role this codebase has no
 * reconciliation logic for. Building the enum from GST_ROLES also means a
 * future role (e.g. gstr1) is automatically offered here with zero
 * changes to this file.
 *
 * Same "necessary but not sufficient" spirit as anthropic-vendor-itc-
 * screening.js: screenSheetRole() takes the real API call as an injected
 * function so prompt-building/response-parsing is unit-testable without a
 * live call or API key — see anthropic-sheet-role-screening-test.js.
 *
 * Only ever sends the sheet's NAME and the user's OWN typed description —
 * never sheet data, never actual cell values, never any client-identifying
 * content beyond what the user chose to type.
 */

const https = require("https");
const { GST_ROLES, ROLE_LABELS } = require("../src/gst-reconciliation/gst-role-recognizer.js");

const ANTHROPIC_API_URL = "https://api.anthropic.com/v1/messages";
const ANTHROPIC_MODEL = "claude-sonnet-5";
const ANTHROPIC_API_VERSION = "2023-06-01";

const UNSUPPORTED = "unsupported";

// A short, precise legal/structural definition per role — deliberately
// NOT just ROLE_LABELS' short display label, since the model needs enough
// to actually distinguish "government-filed return" from "own bookkeeping"
// from a user's casual description, not just a name.
const ROLE_DEFINITIONS = {
  gstr2a: "GSTR-2A — the GST portal's auto-drafted report of what the taxpayer's OWN SUPPLIERS have reported selling to them (drafted from suppliers' GSTR-1 filings, per CGST Rule 60). A government return about the supplier side, never the taxpayer's own bookkeeping.",
  gstr2b: "GSTR-2B — the GST portal's auto-generated static ITC statement (or a reconciliation tool's own GSTR-2B-derived export), used to determine what input tax credit can currently be claimed for a period. Distinct from 2A: 2B is the point-in-time statement that actually gates ITC claims, not a live tracking view.",
  purchase_register: "Purchase Register / Books — the taxpayer's OWN internal bookkeeping record of purchases (e.g. a Tally purchase register or similar ledger export), never a government filing.",
};

function buildRoleEnum() {
  return [...GST_ROLES, UNSUPPORTED];
}

const SCREENING_TOOL = {
  name: "report_sheet_role_match",
  description: "Maps a user's free-text description of a spreadsheet to the closest role MENTOR has reconciliation logic for, or reports that none genuinely fits.",
  input_schema: {
    type: "object",
    properties: {
      role: { type: "string", enum: buildRoleEnum(), description: "The single best-matching role, or 'unsupported' if none genuinely fits." },
      reasoning: { type: "string", description: "1-2 sentences explaining the match, or explaining why nothing fits." },
    },
    required: ["role", "reasoning"],
  },
};

function buildScreeningPrompt(sheetName, description) {
  const roleList = GST_ROLES.map((role) => `- "${role}": ${ROLE_DEFINITIONS[role] || ROLE_LABELS[role]}`).join("\n");
  return (
    "A user is trying to reconcile GST data in Excel using MENTOR. MENTOR could not automatically recognize what one of their sheets is from its structure, so the user described it themselves in their own words.\n\n" +
    `Sheet name: "${sheetName}"\n` +
    `User's own description of this sheet: "${description}"\n\n` +
    "MENTOR currently has reconciliation logic for exactly these roles — no others:\n" +
    roleList +
    "\n\n" +
    "Rules:\n" +
    "1. Pick the SINGLE best-matching role above, based on what the user's description says this sheet actually IS — not on wishful thinking about what would be convenient.\n" +
    "2. If the description doesn't genuinely and specifically match one of the roles above — a different return type (e.g. GSTR-1, GSTR-3B, GSTR-9), a sales/output register, a bank statement, or anything else MENTOR doesn't have logic for — set role to \"unsupported\" rather than forcing the closest-sounding option. A wrong forced match is worse than admitting no match.\n" +
    "3. Never invent or describe a category that isn't one of the roles listed above.\n" +
    "4. Base the decision only on the sheet name and the user's description — you have no visibility into the sheet's actual contents."
  );
}

function buildAnthropicRequestBody(sheetName, description) {
  return {
    model: ANTHROPIC_MODEL,
    max_tokens: 1024,
    tools: [SCREENING_TOOL],
    tool_choice: { type: "tool", name: SCREENING_TOOL.name },
    messages: [{ role: "user", content: buildScreeningPrompt(sheetName, description) }],
  };
}

const VALID_ROLES = new Set(buildRoleEnum());

// apiResponse: the parsed JSON body Anthropic's Messages API returned.
// Throws a descriptive Error if the shape isn't what's expected, rather
// than silently returning something malformed to the caller.
function parseScreeningResponse(apiResponse) {
  if (!apiResponse || !Array.isArray(apiResponse.content)) {
    throw new Error("Unexpected Anthropic API response shape (no content array)");
  }
  const toolUseBlock = apiResponse.content.find((block) => block.type === "tool_use" && block.name === SCREENING_TOOL.name);
  if (!toolUseBlock) {
    throw new Error("Anthropic response did not include the expected tool_use block — the model may have replied in prose instead of calling the tool");
  }
  const input = toolUseBlock.input;
  if (!input || typeof input.role !== "string" || typeof input.reasoning !== "string") {
    throw new Error("Tool call's `role`/`reasoning` fields are missing or the wrong type");
  }
  // Belt-and-braces: the tool schema's enum already constrains this, but a
  // malformed/unexpected response is treated as unsupported rather than
  // ever passed through as a role this codebase has no logic for.
  if (!VALID_ROLES.has(input.role)) {
    return { role: UNSUPPORTED, reasoning: `Model returned an unrecognized role ("${input.role}") — treated as unsupported rather than accepted as a new category.` };
  }
  return { role: input.role, reasoning: input.reasoning };
}

// sheetName/description: strings, never sheet data. callAnthropic:
// (requestBody) => Promise<parsedJsonResponse> — injected so this runs the
// same way in tests (fake) and production (callAnthropicApi below).
async function screenSheetRole(sheetName, description, callAnthropic) {
  const requestBody = buildAnthropicRequestBody(sheetName, description);
  const apiResponse = await callAnthropic(requestBody);
  return parseScreeningResponse(apiResponse);
}

// The real network call — same thin Node https wrapper as
// anthropic-vendor-itc-screening.js's callAnthropicApi, not shared between
// them: each screening feature stays self-contained rather than routing
// through a premature shared abstraction for what's a few lines each.
function callAnthropicApi(requestBody, apiKey) {
  return new Promise((resolve, reject) => {
    const payload = JSON.stringify(requestBody);
    const req = https.request(
      ANTHROPIC_API_URL,
      {
        method: "POST",
        headers: {
          "content-type": "application/json",
          "x-api-key": apiKey,
          "anthropic-version": ANTHROPIC_API_VERSION,
          "content-length": Buffer.byteLength(payload),
        },
      },
      (res) => {
        let body = "";
        res.on("data", (chunk) => (body += chunk));
        res.on("end", () => {
          let parsed;
          try {
            parsed = JSON.parse(body);
          } catch (parseError) {
            reject(new Error("Anthropic API returned a non-JSON response (status " + res.statusCode + "): " + body.slice(0, 300)));
            return;
          }
          if (res.statusCode < 200 || res.statusCode >= 300) {
            const message = parsed && parsed.error && parsed.error.message ? parsed.error.message : JSON.stringify(parsed);
            reject(new Error("Anthropic API error (status " + res.statusCode + "): " + message));
            return;
          }
          resolve(parsed);
        });
      }
    );
    req.on("error", reject);
    req.write(payload);
    req.end();
  });
}

module.exports = {
  ANTHROPIC_API_URL,
  ANTHROPIC_MODEL,
  ANTHROPIC_API_VERSION,
  SCREENING_TOOL,
  UNSUPPORTED,
  buildRoleEnum,
  buildScreeningPrompt,
  buildAnthropicRequestBody,
  parseScreeningResponse,
  screenSheetRole,
  callAnthropicApi,
};
