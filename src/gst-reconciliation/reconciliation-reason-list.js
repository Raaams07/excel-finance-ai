/*
 * reconciliation-reason-list.js
 * --------------------------------
 * ONE canonical set of "why might this differ" possible-cause sentences,
 * shared by every reconciliation rule across every workflow (2A-vs-Books,
 * GSTR-1-vs-3B, GSTR-3B-vs-Books, GSTR-1-vs-Books) — so a reviewer reading
 * two different rule types sees the same vocabulary, not two ad hoc
 * guesses written months apart. Before this file existed, each rule wrote
 * its own one-off phrasing (see gst-report-writer.js's explain*Row
 * functions and gst-period-report-writer.js's *_EXPLANATION blocks prior
 * to this change) with no shared source of truth and no mention of
 * credit/debit notes anywhere.
 *
 * Not every reason applies to every rule — a rule cites whichever SUBSET
 * of these is actually plausible for what it compares (see each call
 * site's own comment for why that subset was chosen), never the full six
 * unconditionally. Rules that aren't a two-sided "why do these differ"
 * comparison in the first place (RCM, Ineligible ITC, Duplicate
 * Invoices, Wrong Head) don't cite this list at all — see their own
 * explain*Row functions.
 *
 * Text-only, by design: this file adds no new detection, no new
 * thresholds, no new matching logic — it only standardizes prose already
 * shown to a reviewer.
 */

const RECONCILIATION_REASONS = {
  TIMING: "Timing difference — the supply was reported in a different period on one side",
  CREDIT_DEBIT_NOTE: "A credit note or debit note has been recorded on one side but not yet reflected on the other",
  CLASSIFICATION_ERROR: "Classification error — wrong tax head, wrong GSTIN, or wrong invoice/voucher reference",
  DUPLICATE_ENTRY: "A duplicate entry on one side is inflating that side's total",
  MISSING_INVOICE: "Missing or unreported invoice — not yet filed or not yet booked",
  DATA_ENTRY_ERROR: "Data-entry error — amount, rate, or the wrong column mapped",
};

module.exports = { RECONCILIATION_REASONS };
