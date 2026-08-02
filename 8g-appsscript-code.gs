/**
 * 8G — Towards Empowerment
 * Google Apps Script backend for the Trust Ledger web app.
 *
 * SETUP:
 * 1. Create a new Google Sheet (or open an existing one).
 * 2. Rename three tabs exactly: Members | Contributions | Expenses
 * 3. Add header rows exactly as below (row 1 of each tab):
 *
 *    Members tab:        id | name | phone | joined
 *    Contributions tab:  id | memberId | amount | month | date | note
 *    Expenses tab:       id | recipient | purpose | amount | date | approverId | note
 *
 * 4. Extensions menu -> Apps Script. Delete any starter code and paste this file's contents.
 * 5. Click Deploy -> New deployment -> select type "Web app".
 *      - Description: 8G Trust Ledger API
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 6. Click Deploy, authorize when prompted, then copy the "Web app URL"
 *    (it looks like https://script.google.com/macros/s/XXXXXXXX/exec)
 * 7. Paste that URL into the app's Settings -> "Sync" tab and save.
 *
 * NOTE: "Anyone" access means anyone with the URL can read/write this sheet's
 * data (no login required) — same trust model as sharing the sheet link itself.
 * Do not share the Web app URL outside your trust members.
 */

var SHEET_MAP = {
  members: 'Members',
  contributions: 'Contributions',
  expenses: 'Expenses'
};

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var payload = {
    members: sheetToObjects(ss.getSheetByName(SHEET_MAP.members)),
    contributions: sheetToObjects(ss.getSheetByName(SHEET_MAP.contributions)),
    expenses: sheetToObjects(ss.getSheetByName(SHEET_MAP.expenses))
  };
  return jsonOutput(payload);
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var tabName = SHEET_MAP[body.sheet];
    if (!tabName) {
      return jsonOutput({ error: 'Unknown sheet: ' + body.sheet });
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(tabName);
    replaceSheetData(sheet, body.data || []);
    // Respond with the fresh full dataset so the app can re-sync immediately.
    return doGet(e);
  } catch (err) {
    return jsonOutput({ error: String(err) });
  }
}

/** Reads a sheet (row 1 = headers) into an array of plain objects. */
function sheetToObjects(sheet) {
  if (!sheet) return [];
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  var out = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    // Skip fully blank rows
    if (row.join('') === '') continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = row[j];
    }
    out.push(obj);
  }
  return out;
}

/** Clears all data rows (keeps header row) and rewrites from an array of objects. */
function replaceSheetData(sheet, dataArray) {
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
  }
  if (!dataArray.length) return;

  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var rows = dataArray.map(function (obj) {
    return headers.map(function (h) {
      return obj[h] !== undefined ? obj[h] : '';
    });
  });
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
