/*
 * gst-period-workflow.js
 * ---------------------------
 * Top-level, pure orchestration for the GSTR-1/3B/Books period-
 * reconciliation workflow — the equivalent of gst-reconciliation.js's
 * runGstReconciliation() for the GSTR-2A-vs-Books workflow, but for this
 * one: given a workbook's raw sheets, finds every table block (sheet-
 * block-segmenter.js), identifies what each one is from its own content
 * (gst-period-block-recognizer.js), extracts its monthly series
 * (gst-period-column-extractor.js), and runs the tolerance/timing-
 * spillover/RCM-materiality rules (gst-period-rules.js) — producing one
 * proposal object ready for a UI layer to render and, on explicit accept,
 * hand to gst-period-report-writer.js.
 *
 * Pure and Excel-independent, like every other compute step in this
 * pipeline: takes already-read {name, values} sheets, returns plain data,
 * touches nothing. A caller inside Excel.run reads the workbook once,
 * calls this, and decides what to show — this file has no opinion about
 * that.
 *
 * Scans EVERY sheet, and — critically — every BLOCK within every sheet,
 * independent of how many blocks a given sheet holds or which sheet they
 * live in. A block whose content is recognized ("comparison" with a known
 * pairType, or "rcm") contributes findings; a block that comes back
 * "unknown" is reported in blockSummary for visibility (so a reviewer can
 * see MENTOR found *something* it couldn't place) but never guessed at.
 *
 * Every finding pushed to periodFindings/rcmFindings is tagged with the
 * sheetName/blockIndex it came from, and periodSeriesByBlock exposes the
 * raw (pre-finding) { month, sideAValue, sideBValue } / { month, amount }
 * series each block produced. Both are additive — existing consumers that
 * only read the fields they already know about are unaffected. They exist
 * because a real file can have two DIFFERENT blocks sharing the same
 * pairType/taxHead (the real motivating file's INWARDS sheet has two
 * coexisting GSTR-3B-vs-Books blocks) — without a block-level tag, two
 * conflicting findings for the same month would be indistinguishable from
 * each other, both in the UI and to finding-verifier.js's own independent
 * recheck (see that file's Phase 6), which needs the raw per-block series
 * to recompute against without re-running this file's own
 * segmentation/recognition/extraction (a content-based heuristic layer,
 * deliberately not re-verified — see finding-verifier.js's own docstring).
 */

const { segmentSheetIntoBlocks } = require("../sheet-classifier/sheet-block-segmenter.js");
const { recognizePeriodBlock } = require("./gst-period-block-recognizer.js");
const { extractPeriodsFromBlock, extractRcmPeriodsFromBlock } = require("./gst-period-column-extractor.js");
const { buildPeriodFindings, buildRcmFindings } = require("./gst-period-rules.js");

// sheets: [{ name, values }, ...] — the whole workbook, already read.
//
// -> {
//      periodFindings: [...buildPeriodFindings() output, concatenated
//        across every recognized comparison block/tax head, each finding
//        additionally tagged with sheetName/blockIndex],
//      rcmFindings: [...buildRcmFindings() output, concatenated across
//        every recognized RCM block, likewise tagged],
//      blockSummary: [{ sheetName, blockIndex, startRow, endRow, role,
//        pairType, taxHeadsCompared }, ...] — every block found on every
//        sheet, recognized or not, for diagnostic visibility,
//      hasContent: bool — true if anything at all was recognized (an
//        empty workbook, or one with no GSTR-1/3B/Books-shaped blocks,
//        correctly produces hasContent: false rather than an empty-but-
//        technically-valid proposal),
//      periodSeriesByBlock: [{ sheetName, blockIndex, kind: "comparison",
//        pairType, taxHead, periods }, ...] and [{ ..., kind: "rcm",
//        periods }, ...] — the raw, pre-finding series each recognized
//        block produced (see this file's own docstring above for why).
//    }
function computeGstPeriodReconciliation(sheets) {
  const periodFindings = [];
  const rcmFindings = [];
  const blockSummary = [];
  const periodSeriesByBlock = [];

  for (const sheet of sheets || []) {
    if (!sheet.values || sheet.values.length === 0) continue;

    const blocks = segmentSheetIntoBlocks(sheet.values);
    blocks.forEach((block, blockIndex) => {
      const recognized = recognizePeriodBlock(sheet.values, block);
      const summaryEntry = {
        sheetName: sheet.name,
        blockIndex,
        startRow: block.startRow,
        endRow: block.endRow,
        role: recognized.role,
        pairType: recognized.pairType,
        taxHeadsCompared: [],
      };

      if (recognized.role === "comparison") {
        const periodsByTaxHead = extractPeriodsFromBlock(sheet.values, block, recognized);
        for (const [taxHead, periods] of Object.entries(periodsByTaxHead)) {
          summaryEntry.taxHeadsCompared.push(taxHead);
          const findings = buildPeriodFindings(recognized.pairType, taxHead, periods);
          findings.forEach((f) => {
            f.sheetName = sheet.name;
            f.blockIndex = blockIndex;
          });
          periodFindings.push(...findings);
          periodSeriesByBlock.push({ sheetName: sheet.name, blockIndex, kind: "comparison", pairType: recognized.pairType, taxHead, periods });
        }
      } else if (recognized.role === "rcm") {
        const rcmPeriods = extractRcmPeriodsFromBlock(sheet.values, block, recognized);
        if (rcmPeriods.length > 0) {
          summaryEntry.taxHeadsCompared.push("RCM liability");
          const findings = buildRcmFindings(rcmPeriods);
          findings.forEach((f) => {
            f.sheetName = sheet.name;
            f.blockIndex = blockIndex;
          });
          rcmFindings.push(...findings);
          periodSeriesByBlock.push({ sheetName: sheet.name, blockIndex, kind: "rcm", periods: rcmPeriods });
        }
      }
      // role === "unknown" -- still recorded in blockSummary above, no
      // findings generated. Never guessed at.

      blockSummary.push(summaryEntry);
    });
  }

  const hasContent = blockSummary.some((b) => b.role === "comparison" || b.role === "rcm");

  return { periodFindings, rcmFindings, blockSummary, hasContent, periodSeriesByBlock };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { computeGstPeriodReconciliation };
}
