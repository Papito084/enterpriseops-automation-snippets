/**
 * BatchSheetWriter.gs
 * Safe, high-throughput batch updater for Google Sheets using LockService
 * and vectorized getValues() / setValues() calls.
 *
 * Guide: https://sheets.enterpriseops.dev/posts/google-apps-script-batch-update-getvalues-setvalues-performance-optimization/
 */

/**
 * Replaces the full contents of a target sheet with a 2D array in one API call.
 * Uses a script lock to prevent concurrent trigger collisions.
 *
 * @param {string} sheetName - Destination tab name.
 * @param {Array<Array<*>>} rows - Uniform 2D matrix including header row.
 * @param {number} [lockTimeoutMs=10000] - Maximum time to wait for script lock.
 */
function batchReplaceSheet(sheetName, rows, lockTimeoutMs) {
  if (!Array.isArray(rows) || rows.length === 0) {
    throw new Error('batchReplaceSheet: rows must be a non-empty 2D array.');
  }

  const colCount = rows[0].length;
  for (let i = 0; i < rows.length; i++) {
    if (!Array.isArray(rows[i]) || rows[i].length !== colCount) {
      throw new Error(`batchReplaceSheet: row ${i} width mismatch (expected ${colCount}).`);
    }
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(lockTimeoutMs || 10000)) {
    throw new Error('batchReplaceSheet: could not acquire script lock.');
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }

    sheet.clearContents();
    sheet.getRange(1, 1, rows.length, colCount).setValues(rows);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Filters out rows matching a predicate in memory and rewrites the sheet once,
 * avoiding slow deleteRow() loops that trigger Apps Script timeouts.
 *
 * @param {string} sheetName - Target tab name.
 * @param {function(Array<*>): boolean} keepFn - Return true to keep the row.
 */
function batchFilterRows(sheetName, keepFn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('batchFilterRows: could not acquire script lock.');
  }

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sheet) {
      throw new Error(`Sheet "${sheetName}" not found.`);
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return 0;

    const header = data[0];
    const kept = data.slice(1).filter(keepFn);
    const removed = data.length - 1 - kept.length;

    sheet.clearContents();
    const output = [header, ...kept];
    sheet.getRange(1, 1, output.length, header.length).setValues(output);
    SpreadsheetApp.flush();
    return removed;
  } finally {
    lock.releaseLock();
  }
}
