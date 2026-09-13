/*
 * xlsx-test-helper.js
 * --------------------
 * Shared by regression-test.js and sheet-memory-test.js: reads a real
 * .xlsx file into the { name, values, numberFormats } shape signal-extractor.js
 * expects, using the `xlsx` (SheetJS) devDependency. Test-only tooling —
 * the live add-in reads sheets via Office.js `range.values`, not this.
 */

const XLSX = require("xlsx");

function readWorkbookSheets(filePath) {
  const wb = XLSX.readFile(filePath, { cellDates: false, cellNF: true });

  return wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const values = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });

    const ref = ws["!ref"];
    let numberFormats = null;
    let formulas = null;
    if (ref) {
      const range = XLSX.utils.decode_range(ref);
      numberFormats = [];
      formulas = [];
      for (let r = range.s.r; r <= range.e.r; r++) {
        const formatRow = [];
        const formulaRow = [];
        for (let c = range.s.c; c <= range.e.c; c++) {
          const cell = ws[XLSX.utils.encode_cell({ r, c })];
          formatRow.push(cell && cell.z ? cell.z : undefined);
          // SheetJS exposes a formula cell's ".f" WITHOUT the leading "=" —
          // prepended here so downstream code (signal-extractor.js's
          // isFormulaCell) can use the same "=" convention Office.js's own
          // range.formulas already uses, regardless of which reader sourced it.
          formulaRow.push(cell && cell.f ? "=" + cell.f : undefined);
        }
        numberFormats.push(formatRow);
        formulas.push(formulaRow);
      }
    }

    return { name, values, numberFormats, formulas };
  });
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { readWorkbookSheets };
}
