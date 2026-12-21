/**
 * TSK Diet booking funnel -> Google Sheet
 * Paste this into Extensions > Apps Script of your Google Sheet, then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Each person gets one row, updated as they move through the funnel.
 */
const SHEET_NAME = 'Bookings';
const HEADERS = ['ID', 'Last update', 'Status', 'Name', 'Gender', 'Age', 'Phone', 'WhatsApp',
  'Height (cm)', 'Weight (kg)', 'BMI', 'Main goal', 'Diet attempts', 'What makes them stop',
  'Health', 'Support wanted', 'Budget', 'Start', 'Suggested program', 'Suggested call',
  'Chosen call', 'Preferred time'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    }
    const clean = v => (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; // stop formulas, keep +92 numbers as text
    const row = [d.id, new Date(), d.status, d.name, d.gender, d.age, d.phone, d.wa, d.height, d.weight,
      d.bmi, d.goal, d.tries, d.stops, d.med, d.support, d.budget, d.start, d.program,
      d.suggestedCall, d.call, d.time].map(v => clean(v === undefined ? '' : String(v).slice(0, 500)));
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().flat() : [];
    const i = ids.indexOf(row[0]);
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return ContentService.createTextOutput('{"ok":true}').setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
