/* global Excel, Office */

const { mentorSheetMemoryInit, MENTOR_OWNED_SHEET_NAMES } = require("./mentor-sheet-memory-ui.js");
const { mentorGstReconciliationInit } = require("./mentor-gst-reconciliation-ui.js");
const { mentorGstPeriodReconciliationInit } = require("./mentor-gst-period-reconciliation-ui.js");
const { mentorMemoryReviewInit } = require("./mentor-memory-review-ui.js");

  window.onload = function() {
    document.getElementById("reconcile-btn").onclick = runReconciliation;
  
    if (typeof Office === "undefined") {
      document.getElementById("results").innerHTML = "<p style='color:red;'>Office JS not loaded</p>";
      return;
    }
  
    Office.onReady(function(info) {
      loadSheetNames();
      mentorSheetMemoryInit(mentorLogAction, mentorAppendAuditLogRow);
      mentorGstReconciliationInit(mentorLogAction, mentorAppendAuditLogRow);
      mentorGstPeriodReconciliationInit(mentorLogAction, mentorAppendAuditLogRow);
      mentorMemoryReviewInit();
      mentorRefreshActionCount(); // reflect whatever's already on the Audit Log sheet, not just "0" until the next event
    });
  };
  
  async function loadSheetNames() {
    try {
      await Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
  
        const ledgerSelect = document.getElementById("ledger-select");
        const supplierSelect = document.getElementById("supplier-select");
  
        ledgerSelect.innerHTML = "";
        supplierSelect.innerHTML = "";
  
        sheets.items.forEach(function(sheet) {
          const opt1 = document.createElement("option");
          opt1.value = sheet.name;
          opt1.text = sheet.name;
          ledgerSelect.appendChild(opt1);
  
          const opt2 = document.createElement("option");
          opt2.value = sheet.name;
          opt2.text = sheet.name;
          supplierSelect.appendChild(opt2);
        });
  
        if (sheets.items.length >= 2) {
          supplierSelect.selectedIndex = 1;
        }
      });
    } catch (error) {
      document.getElementById("results").innerHTML = "<p style='color:red;'>Error loading sheets: " + error.message + "</p>";
    }
  }
  
  function levenshtein(a, b) {
    const matrix = [];
    for (let i = 0; i <= b.length; i++) matrix[i] = [i];
    for (let j = 0; j <= a.length; j++) matrix[0][j] = j;
    for (let i = 1; i <= b.length; i++) {
      for (let j = 1; j <= a.length; j++) {
        if (b.charAt(i - 1) === a.charAt(j - 1)) {
          matrix[i][j] = matrix[i - 1][j - 1];
        } else {
          matrix[i][j] = Math.min(
            matrix[i - 1][j - 1] + 1,
            matrix[i][j - 1] + 1,
            matrix[i - 1][j] + 1
          );
        }
      }
    }
    return matrix[b.length][a.length];
  }
  
  function similarityPercent(a, b) {
    const aLower = a.toLowerCase().trim();
    const bLower = b.toLowerCase().trim();
    if (aLower === bLower) return 100;
    const maxLen = Math.max(aLower.length, bLower.length);
    if (maxLen === 0) return 100;
    const dist = levenshtein(aLower, bLower);
    return Math.round((1 - dist / maxLen) * 100);
  }
  
  function findHeaderRow(values) {
    for (let i = 0; i < values.length; i++) {
      const cellValue = String(values[i][0]).toLowerCase().trim();
      if (cellValue.includes("invoice")) return i;
    }
    return 0;
  }
  
  async function runReconciliation() {
    const resultsDiv = document.getElementById("results");
    resultsDiv.innerHTML = "<p style='color:#666;'>Running reconciliation...</p>";
  
    const ledgerName = document.getElementById("ledger-select").value;
    const supplierName = document.getElementById("supplier-select").value;
  
    if (!ledgerName || !supplierName) {
      resultsDiv.innerHTML = "<p style='color:red;'>Please select both sheets first.</p>";
      return;
    }
  
    if (ledgerName === supplierName) {
      resultsDiv.innerHTML = "<p style='color:red;'>Please select two different sheets.</p>";
      return;
    }
  
    try {
      await Excel.run(async (context) => {
  
        const ledgerSheet = context.workbook.worksheets.getItem(ledgerName);
        const supplierSheet = context.workbook.worksheets.getItem(supplierName);
  
        const ledgerRange = ledgerSheet.getUsedRange();
        const supplierRange = supplierSheet.getUsedRange();
  
        ledgerRange.load("values, rowIndex");
        supplierRange.load("values, rowIndex");
  
        await context.sync();
  
        const ledgerValues = ledgerRange.values;
        const supplierValues = supplierRange.values;
  
        const ledgerStartRow = ledgerRange.rowIndex + 1;
        const supplierStartRow = supplierRange.rowIndex + 1;
  
        const ledgerHeaderIdx = findHeaderRow(ledgerValues);
        const supplierHeaderIdx = findHeaderRow(supplierValues);
  
        const ledgerRows = parseRows(ledgerValues, ledgerHeaderIdx);
        const supplierRows = parseRows(supplierValues, supplierHeaderIdx);
  
        const results = reconcile(ledgerRows, supplierRows);
  
        const excelColors = {
          MATCHED:          "#00B050",
          AMOUNT_DIFF:      "#FFC000",
          DATE_DIFF:        "#00B0F0",
          DUPLICATE:        "#FF0000",
          MISSING_SUPPLIER: "#FF6600",
          MISSING_LEDGER:   "#7030A0",
          VAT_ISSUE:        "#FFFF00",
          FUZZY_VENDOR:     "#00CED1"
        };
  
        ledgerSheet.getUsedRange().format.fill.clear();
        supplierSheet.getUsedRange().format.fill.clear();
  
        const ledgerRowMap = {};
        for (let i = ledgerHeaderIdx + 1; i < ledgerValues.length; i++) {
          const invNo = String(ledgerValues[i][0]).trim();
          if (invNo) {
            const excelRowNum = ledgerStartRow + i;
            if (!ledgerRowMap[invNo]) ledgerRowMap[invNo] = excelRowNum;
            if (!ledgerRowMap["all_" + invNo]) ledgerRowMap["all_" + invNo] = [];
            ledgerRowMap["all_" + invNo].push(excelRowNum);
          }
        }
  
        const supplierRowMap = {};
        for (let i = supplierHeaderIdx + 1; i < supplierValues.length; i++) {
          const invNo = String(supplierValues[i][0]).trim();
          if (invNo && !supplierRowMap[invNo]) {
            supplierRowMap[invNo] = supplierStartRow + i;
          }
        }
  
        results.forEach(function(r) {
          const color = excelColors[r.status];
  
          if (r.status === "DUPLICATE") {
            const allRows = ledgerRowMap["all_" + r.invoiceNo];
            if (allRows) {
              allRows.forEach(function(rowNum) {
                ledgerSheet.getRange("A" + rowNum + ":E" + rowNum).format.fill.color = color;
              });
            }
          } else if (r.status === "MISSING_LEDGER") {
            if (supplierRowMap[r.invoiceNo]) {
              const rowNum = supplierRowMap[r.invoiceNo];
              supplierSheet.getRange("A" + rowNum + ":D" + rowNum).format.fill.color = color;
            }
          } else if (r.status === "MISSING_SUPPLIER") {
            if (ledgerRowMap[r.invoiceNo]) {
              const rowNum = ledgerRowMap[r.invoiceNo];
              ledgerSheet.getRange("A" + rowNum + ":E" + rowNum).format.fill.color = color;
            }
          } else {
            if (ledgerRowMap[r.invoiceNo]) {
              const rowNum = ledgerRowMap[r.invoiceNo];
              ledgerSheet.getRange("A" + rowNum + ":E" + rowNum).format.fill.color = color;
            }
            if (supplierRowMap[r.invoiceNo]) {
              const rowNum = supplierRowMap[r.invoiceNo];
              supplierSheet.getRange("A" + rowNum + ":D" + rowNum).format.fill.color = color;
            }
          }
        });
  
        await context.sync();
  
        displayResults(results, resultsDiv);
  
      });
  
    } catch (error) {
      resultsDiv.innerHTML = "<p style='color:red;'>Error: " + error.message + "</p>";
      console.error("MENTOR error:", error);
    }
  }
  
  function parseRows(data, headerIdx) {
    const rows = [];
    for (let i = headerIdx + 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;
  
      let dateVal = row[3];
      if (typeof dateVal === "number") {
        const excelEpoch = new Date(1899, 11, 30);
        const date = new Date(excelEpoch.getTime() + dateVal * 86400000);
        dateVal = date.toLocaleDateString("en-GB");
      } else {
        dateVal = String(dateVal).trim();
      }
  
      rows.push({
        invoiceNo: String(row[0]).trim(),
        supplier: String(row[1]).trim(),
        amount: parseFloat(row[2]),
        date: dateVal
      });
    }
    return rows;
  }
  
  function reconcile(ledger, supplier) {
    const results = [];
    const supplierMatched = new Set();
  
    const ledgerSignatures = {};
    ledger.forEach((row, idx) => {
      const sig = row.supplier.toLowerCase() + "|" + row.amount + "|" + row.date;
      if (!ledgerSignatures[sig]) ledgerSignatures[sig] = [];
      ledgerSignatures[sig].push(idx);
    });
  
    const ledgerInvoiceCount = {};
    ledger.forEach((row, idx) => {
      if (!ledgerInvoiceCount[row.invoiceNo]) ledgerInvoiceCount[row.invoiceNo] = [];
      ledgerInvoiceCount[row.invoiceNo].push(idx);
    });
  
    ledger.forEach((lRow, lIdx) => {
  
      if (ledgerInvoiceCount[lRow.invoiceNo].length > 1 &&
          ledgerInvoiceCount[lRow.invoiceNo][0] !== lIdx) {
        results.push({
          status: "DUPLICATE",
          invoiceNo: lRow.invoiceNo,
          message: lRow.invoiceNo + " appears more than once in your ledger. Check which entry is correct."
        });
        return;
      }
  
      const sig = lRow.supplier.toLowerCase() + "|" + lRow.amount + "|" + lRow.date;
      if (ledgerSignatures[sig].length > 1 && ledgerSignatures[sig][0] !== lIdx) {
        results.push({
          status: "DUPLICATE",
          invoiceNo: lRow.invoiceNo,
          message: lRow.invoiceNo + " — possible duplicate. Same supplier, amount and date as " +
            ledger[ledgerSignatures[sig][0]].invoiceNo + ". Check if this invoice was entered twice."
        });
        return;
      }
  
      const sIdx = supplier.findIndex(s => s.invoiceNo === lRow.invoiceNo);
  
      if (sIdx === -1) {
        const fuzzyMatch = supplier.find(s => {
          const sim = similarityPercent(lRow.supplier, s.supplier);
          return sim >= 80 && sim < 100;
        });
  
        if (fuzzyMatch) {
          const sim = similarityPercent(lRow.supplier, fuzzyMatch.supplier);
          results.push({
            status: "FUZZY_VENDOR",
            invoiceNo: lRow.invoiceNo,
            message: lRow.invoiceNo + " — Vendor name differs slightly. Your ledger says \"" + lRow.supplier + "\". Supplier says \"" + fuzzyMatch.supplier + "\". " + sim + "% match — possible same supplier, please verify."
          });
        } else {
          results.push({
            status: "MISSING_SUPPLIER",
            invoiceNo: lRow.invoiceNo,
            message: lRow.invoiceNo + " (" + lRow.supplier + " GBP " + lRow.amount + ") is in your ledger but not on the supplier statement. Possible overpayment or unconfirmed invoice."
          });
        }
        return;
      }
  
      const sRow = supplier[sIdx];
      supplierMatched.add(sIdx);
  
      const vendorSim = similarityPercent(lRow.supplier, sRow.supplier);
      if (vendorSim < 80) {
        results.push({
          status: "FUZZY_VENDOR",
          invoiceNo: lRow.invoiceNo,
          message: lRow.invoiceNo + " — Invoice matches but vendor names differ. Your ledger says \"" + lRow.supplier + "\". Supplier says \"" + sRow.supplier + "\". " + vendorSim + "% match — please verify."
        });
        return;
      }
  
      const amountDiff = Math.abs(lRow.amount - sRow.amount);
      if (amountDiff > 0.001) {
        const vatCheck = Math.abs(amountDiff / lRow.amount - 0.20);
        if (vatCheck < 0.01) {
          results.push({
            status: "VAT_ISSUE",
            invoiceNo: lRow.invoiceNo,
            message: lRow.invoiceNo + " - Amount differs by exactly 20%. Your ledger: GBP " + lRow.amount + ". Supplier: GBP " + sRow.amount + ". Likely a VAT posting error."
          });
        } else {
          results.push({
            status: "AMOUNT_DIFF",
            invoiceNo: lRow.invoiceNo,
            message: lRow.invoiceNo + " (" + lRow.supplier + ") - Amount mismatch. Your ledger: GBP " + lRow.amount + ". Supplier says: GBP " + sRow.amount + ". Difference: GBP " + amountDiff.toFixed(2) + "."
          });
        }
        return;
      }
  
      if (lRow.date !== sRow.date) {
        results.push({
          status: "DATE_DIFF",
          invoiceNo: lRow.invoiceNo,
          message: lRow.invoiceNo + " (" + lRow.supplier + ") - Dates differ. Your ledger: " + lRow.date + ". Supplier: " + sRow.date + ". Likely a timing difference."
        });
        return;
      }
  
      results.push({
        status: "MATCHED",
        invoiceNo: lRow.invoiceNo,
        message: lRow.invoiceNo + " (" + lRow.supplier + ") - Clean match. Amount and date agree."
      });
    });
  
    supplier.forEach((sRow, sIdx) => {
      if (!supplierMatched.has(sIdx)) {
        results.push({
          status: "MISSING_LEDGER",
          invoiceNo: sRow.invoiceNo,
          message: sRow.invoiceNo + " (" + sRow.supplier + " GBP " + sRow.amount + ") is on the supplier statement but missing from your ledger. Unrecorded liability - action required."
        });
      }
    });
  
    return results;
  }
  
  function displayResults(results, container) {
  
    const cardBg = "#22252b";
  
    const accentColors = {
      MATCHED:          "#00B050",
      AMOUNT_DIFF:      "#FFC000",
      DATE_DIFF:        "#00B0F0",
      DUPLICATE:        "#FF0000",
      MISSING_SUPPLIER: "#FF6600",
      MISSING_LEDGER:   "#7030A0",
      VAT_ISSUE:        "#FFFF00",
      FUZZY_VENDOR:     "#00CED1"
    };
  
    const labels = {
      MATCHED:          "MATCHED",
      AMOUNT_DIFF:      "AMOUNT DIFFERENCE",
      DATE_DIFF:        "DATE DIFFERENCE",
      DUPLICATE:        "DUPLICATE",
      MISSING_SUPPLIER: "MISSING FROM SUPPLIER",
      MISSING_LEDGER:   "UNRECORDED LIABILITY",
      VAT_ISSUE:        "POSSIBLE VAT ISSUE",
      FUZZY_VENDOR:     "VENDOR NAME MISMATCH"
    };
  
    const counts = {};
    results.forEach(function(r) {
      counts[r.status] = (counts[r.status] || 0) + 1;
    });
  
    let summary = "<div style='background:#1a1a2e;padding:10px;border-radius:8px;margin-bottom:12px;'>";
    summary += "<p style='color:white;font-size:11px;font-weight:bold;margin:0 0 8px 0;'>SUMMARY — " + results.length + " items reviewed</p>";
  
    Object.keys(counts).forEach(function(status) {
      const dot = "<span style='display:inline-block;width:8px;height:8px;border-radius:50%;background:" + accentColors[status] + ";margin-right:5px;vertical-align:middle;'></span>";
      summary += "<div style='color:white;font-size:11px;margin:3px 0;'>" + dot + counts[status] + " " + labels[status] + "</div>";
    });
  
    summary += "</div>";
  
    const order = ["DUPLICATE", "VAT_ISSUE", "AMOUNT_DIFF", "DATE_DIFF", "FUZZY_VENDOR", "MISSING_SUPPLIER", "MISSING_LEDGER", "MATCHED"];
  
    const grouped = {};
    order.forEach(function(status) {
      grouped[status] = results.filter(function(r) { return r.status === status; });
    });
  
    let html = summary;
    html += "<h3 style='margin-bottom:6px;font-size:13px;color:#222;'>Results</h3>";
  
    order.forEach(function(status) {
      if (grouped[status].length === 0) return;
  
      grouped[status].forEach(function(r) {
        const globalIdx = results.indexOf(r);
        const dot = "<span style='display:inline-block;width:9px;height:9px;border-radius:50%;background:" + accentColors[status] + ";margin-right:6px;vertical-align:middle;'></span>";
        html += "<div id='item-" + globalIdx + "' style='background:" + cardBg + ";border-left:4px solid " + accentColors[status] + ";padding:10px 10px 10px 12px;margin:6px 0;border-radius:6px;font-size:12px;line-height:1.5;color:#fff;'>";
        html += "<strong style='color:#fff;'>" + dot + labels[status] + "</strong><br/>";
        html += "<span style='color:#cfd2d8;'>" + r.message + "</span><br/>";
        html += "<div style='margin-top:6px;'>";
        html += "<button onclick='acceptItem(" + globalIdx + ")' style='margin-right:6px;padding:3px 10px;background:#28a745;color:white;border:none;border-radius:4px;cursor:pointer;font-size:11px;'>Accept</button>";
        html += "<button onclick='rejectItem(" + globalIdx + ")' style='padding:3px 10px;background:#dc3545;color:white;border:none;border-radius:4px;cursor:pointer;font-size:11px;'>Reject</button>";
        html += "</div></div>";
      });
    });
  
    container.innerHTML = html;
  }
  
  window.acceptItem = function(idx) {
    const item = document.getElementById("item-" + idx);
    if (item) {
      const buttons = item.querySelectorAll("button");
      buttons.forEach(function(b) { b.style.display = "none"; });
      item.style.opacity = "0.6";
      item.innerHTML += "<em style='color:#a8ffb0;font-size:11px;'>Accepted</em>";
    }
  };
  
  window.rejectItem = function(idx) {
    const item = document.getElementById("item-" + idx);
    if (item) {
      const buttons = item.querySelectorAll("button");
      buttons.forEach(function(b) { b.style.display = "none"; });
      item.style.opacity = "0.6";
      item.innerHTML += "<em style='color:#ffb3b8;font-size:11px;'>Rejected</em>";
    }
  };
  
  // FIX: this used to track its own in-memory count (pushed to on every
  // mentorLogAction call), which drifted from reality the moment anything
  // changed the Audit Log sheet without going through mentorLogAction —
  // most concretely, a native Excel Undo that removes rows (or the whole
  // sheet) left the counter showing a stale number forever, since nothing
  // ever told it to re-check. Now there is no separate count to drift:
  // every call re-reads the sheet's actual current row count fresh, so it
  // can't disagree with what Undo (or any other change) actually leaves
  // in the workbook.
  async function mentorRefreshActionCount() {
    const toggle = document.getElementById("mentor-history-toggle");
    const list = document.getElementById("mentor-history-list");
    if (!toggle) return;

    let count = 0;
    try {
      await Excel.run(async (context) => {
        const logSheet = context.workbook.worksheets.getItemOrNullObject("MENTOR Audit Log");
        logSheet.load("isNullObject");
        await context.sync();
        if (logSheet.isNullObject) return; // count stays 0 — sheet doesn't exist (never created, or removed via Undo)

        const usedRange = logSheet.getUsedRangeOrNullObject();
        usedRange.load("isNullObject, rowCount");
        await context.sync();
        if (usedRange.isNullObject) return; // sheet exists but is empty

        count = Math.max(0, usedRange.rowCount - 1); // minus the header row
      });
    } catch (error) {
      console.error("MENTOR: failed to read Audit Log row count", error);
    }

    toggle.textContent = count === 0
      ? "Nothing logged yet"
      : count + " action" + (count === 1 ? "" : "s") + " logged — see 'MENTOR Audit Log' sheet for details";

    if (list) list.innerHTML = "";
  }

  // Kept as the call site every existing "something happened" flow already
  // uses — its job is now just "the display might be stale, go recheck",
  // not to remember the description itself.
  function mentorLogAction(description) {
    mentorRefreshActionCount();
  }
  
  window.mentorToggleHistory = function() {
    const list = document.getElementById("mentor-history-list");
    if (!list) return;
    list.style.display = list.style.display === "none" ? "block" : "none";
  };
  
  // Persistent, permanent record — a real sheet inside the workbook itself,
  // so the audit trail survives closing and reopening the file. Replaces
  // scattering native comments across the working sheet, which gets visually
  // noisy fast once more than a couple of rows have something flagged.
  async function mentorEnsureAuditLogSheet(context) {
    let logSheet = context.workbook.worksheets.getItemOrNullObject("MENTOR Audit Log");
    await context.sync();
    if (logSheet.isNullObject) {
      logSheet = context.workbook.worksheets.add("MENTOR Audit Log");
      logSheet.getRange("A1:D1").values = [["Timestamp", "Sheet", "Cell", "What MENTOR found"]];
      logSheet.getRange("A1:D1").format.font.bold = true;
      await context.sync();
    }
    return logSheet;
  }
  
  async function mentorAppendAuditLogRow(context, sheetName, cellRef, description) {
    const logSheet = await mentorEnsureAuditLogSheet(context);
    const usedRange = logSheet.getUsedRangeOrNullObject();
    usedRange.load("rowCount");
    await context.sync();
    const nextRow = usedRange.isNullObject ? 2 : usedRange.rowCount + 1;
    const timestamp = new Date().toLocaleString([], { dateStyle: "medium", timeStyle: "short" });
    logSheet.getRange("A" + nextRow + ":D" + nextRow).values = [[timestamp, sheetName, cellRef, description]];
    await context.sync();
  }
  