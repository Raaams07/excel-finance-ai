/*
 * mock-sheet-role-screening.js
 * ----------------------------------
 * A deliberately simple, LOCAL, keyword-based stand-in for the real
 * Anthropic sheet-role screening call — used ONLY when
 * mentor-suggestions-proxy.js is running in mock mode (no
 * ANTHROPIC_API_KEY configured, or MENTOR_MOCK_LLM=1 forced explicitly).
 * Not a substitute for the real model's judgment — exists so the
 * surrounding pipeline (client prompt -> HTTP call -> structured response
 * -> role-override UI) can be built and verified end-to-end with zero API
 * cost and zero real network calls.
 *
 * Every result is tagged mock: true and its reasoning is prefixed "[MOCK]"
 * so it can never be mistaken for a real screening result.
 */

const { UNSUPPORTED } = require("./anthropic-sheet-role-screening.js");

const MOCK_RULES = [
  { test: /\b2b\b|itc statement/i, role: "gstr2b", reasoning: "[MOCK] Description mentions '2B' / 'ITC statement'. This is a mock rule, not a real screening." },
  { test: /\b2a\b/i, role: "gstr2a", reasoning: "[MOCK] Description mentions '2A'. This is a mock rule, not a real screening." },
  { test: /purchase register|books|tally|ledger/i, role: "purchase_register", reasoning: "[MOCK] Description mentions internal bookkeeping terms (purchase register/Books/Tally/ledger). This is a mock rule, not a real screening." },
];

function mockScreenSheetRole(sheetName, description) {
  for (const rule of MOCK_RULES) {
    if (rule.test.test(description)) {
      return { role: rule.role, reasoning: rule.reasoning, mock: true };
    }
  }
  return { role: UNSUPPORTED, reasoning: "[MOCK] No keyword match against the mock rule set (2A/2B/purchase register terms) — not a real screening decision.", mock: true };
}

module.exports = { mockScreenSheetRole, MOCK_RULES };
