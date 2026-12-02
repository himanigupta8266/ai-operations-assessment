/**
 * Data access layer for Google Sheets.
 * Maps header names to columns dynamically so minor column formatting changes never break logic,
 * and serializes writes via LockService where needed.
 */
const SheetRepository = (function () {
  function getSpreadsheet() {
    return SpreadsheetApp.getActiveSpreadsheet();
  }

  function getSheet(name) {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(name);
    if (!sheet) {
      throw new Error('Required sheet not found: ' + name + '. Run Setup Workbook first.');
    }
    return sheet;
  }

  /**
   * Reads a table starting at headerRow and returns { headers, rows } where each row
   * is an object keyed by header name, plus `_rowNumber` (1-based sheet row).
   */
  function readTable(sheetName, headerRow) {
    const sheet = getSheet(sheetName);
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow <= headerRow || lastCol === 0) {
      const headers = lastCol > 0
        ? sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0].map(String)
        : [];
      return { headers: headers, rows: [] };
    }

    const allValues = sheet.getRange(headerRow, 1, lastRow - headerRow + 1, lastCol).getValues();
    const headers = allValues[0].map(function (h) { return String(h).trim(); });
    const rows = [];

    for (let i = 1; i < allValues.length; i++) {
      const rawRow = allValues[i];
      const isEmpty = rawRow.every(function (cell) { return cell === '' || cell === null; });
      if (isEmpty) continue;

      const record = { _rowNumber: headerRow + i };
      for (let c = 0; c < headers.length; c++) {
        if (headers[c]) {
          record[headers[c]] = rawRow[c];
        }
      }
      rows.push(record);
    }

    return { headers: headers, rows: rows };
  }

  /**
   * Updates specific fields of an existing row identified by `_rowNumber`.
   */
  function updateRowFields(sheetName, headerRow, rowNumber, updates) {
    const sheet = getSheet(sheetName);
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0].map(function (h) {
      return String(h).trim();
    });
    const rowValues = sheet.getRange(rowNumber, 1, 1, lastCol).getValues()[0];

    Object.keys(updates).forEach(function (field) {
      const colIdx = headers.indexOf(field);
      if (colIdx !== -1) {
        rowValues[colIdx] = updates[field];
      }
    });

    sheet.getRange(rowNumber, 1, 1, lastCol).setValues([rowValues]);
  }

  /**
   * Appends a new record object mapped to the sheet's headers.
   */
  function appendRecord(sheetName, headerRow, record) {
    const sheet = getSheet(sheetName);
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0].map(function (h) {
      return String(h).trim();
    });

    const rowValues = headers.map(function (h) {
      return Object.prototype.hasOwnProperty.call(record, h) ? record[h] : '';
    });

    const targetRow = Math.max(sheet.getLastRow(), headerRow) + 1;
    sheet.getRange(targetRow, 1, 1, headers.length).setValues([rowValues]);
    return targetRow;
  }

  /**
   * Appends multiple record objects in a single batch write.
   * Returns { startRow, count }.
   */
  function appendRecords(sheetName, headerRow, records) {
    if (!records || records.length === 0) {
      return { startRow: 0, count: 0 };
    }
    const sheet = getSheet(sheetName);
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0].map(function (h) {
      return String(h).trim();
    });

    const matrix = records.map(function (record) {
      return headers.map(function (h) {
        return Object.prototype.hasOwnProperty.call(record, h) ? record[h] : '';
      });
    });

    const startRow = Math.max(sheet.getLastRow(), headerRow) + 1;
    sheet.getRange(startRow, 1, matrix.length, headers.length).setValues(matrix);
    return { startRow: startRow, count: matrix.length };
  }

  /**
   * Replaces all data rows below headerRow with the provided records.
   */
  function replaceTableRows(sheetName, headerRow, headers, records) {
    const sheet = getSheet(sheetName);
    const startRow = headerRow + 1;
    const maxRows = sheet.getMaxRows();
    if (maxRows >= startRow) {
      const existingRows = Math.max(sheet.getLastRow() - headerRow, 0);
      if (existingRows > 0) {
        sheet.getRange(startRow, 1, existingRows, headers.length).clearContent();
      }
    }
    if (!records || records.length === 0) return;

    const matrix = records.map(function (rec) {
      return headers.map(function (h) {
        return Object.prototype.hasOwnProperty.call(rec, h) ? rec[h] : '';
      });
    });
    sheet.getRange(startRow, 1, matrix.length, headers.length).setValues(matrix);
  }

  /**
   * Deletes specific row numbers (sorted descending internally so indices don't shift).
   */
  function deleteRows(sheetName, rowNumbers) {
    if (!rowNumbers || rowNumbers.length === 0) return;
    const sheet = getSheet(sheetName);
    const sorted = rowNumbers.slice().sort(function (a, b) { return b - a; });
    sorted.forEach(function (r) {
      sheet.deleteRow(r);
    });
  }

  function getSettings() {
    const table = readTable(Config.SHEETS.SETTINGS, Config.LAYOUT.SETTINGS_HEADER_ROW);
    const map = {};
    table.rows.forEach(function (row) {
      const key = String(row['Setting Key'] || '').trim();
      if (key) {
        map[key] = row['Value'];
      }
    });
    return map;
  }

  function setSetting(key, value) {
    const table = readTable(Config.SHEETS.SETTINGS, Config.LAYOUT.SETTINGS_HEADER_ROW);
    const match = table.rows.find(function (r) { return String(r['Setting Key']).trim() === key; });
    if (match) {
      updateRowFields(Config.SHEETS.SETTINGS, Config.LAYOUT.SETTINGS_HEADER_ROW, match._rowNumber, {
        Value: value
      });
    }
  }

  function withScriptLock(fn) {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      return fn();
    } finally {
      lock.releaseLock();
    }
  }

  return {
    getSpreadsheet,
    getSheet,
    readTable,
    updateRowFields,
    appendRecord,
    appendRecords,
    replaceTableRows,
    deleteRows,
    getSettings,
    setSetting,
    withScriptLock
  };
})();
