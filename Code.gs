// ─────────────────────────────────────────────────────────────
//  BudgetApp — Google Apps Script backend
//  Stores all data in a "BudgetData" sheet (key | JSON value)
//
//  SETUP:
//  1. Open your Google Sheet → Extensions → Apps Script
//  2. Paste this entire file, replacing the default code
//  3. Click Deploy → New Deployment
//     • Type: Web app
//     • Execute as: Me
//     • Who has access: Anyone
//  4. Click Deploy → copy the Web App URL
//  5. Paste that URL into index.html as SCRIPT_URL
// ─────────────────────────────────────────────────────────────

const SHEET_NAME = 'BudgetData';

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet) return sheet;
  const newSheet = ss.insertSheet(SHEET_NAME);
  newSheet.getRange('A1:B1').setValues([['key', 'value']]);
  newSheet.getRange('A1:B1').setFontWeight('bold');
  return newSheet;
}

// GET → return all data as JSON
function doGet(e) {
  try {
    const sheet = getSheet();
    const lastRow = sheet.getLastRow();
    const result = {};

    if (lastRow > 1) {
      const data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      data.forEach(([key, val]) => {
        if (!key) return;
        try { result[key] = JSON.parse(val); }
        catch (_) { result[key] = val; }
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// POST → overwrite all data from JSON body
function doPost(e) {
  try {
    const incoming = JSON.parse(e.postData.contents);
    const sheet = getSheet();

    // Keep header row, clear data rows
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, 2).clearContent();

    const rows = Object.entries(incoming).map(([key, val]) => [key, JSON.stringify(val)]);
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, 2).setValues(rows);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
