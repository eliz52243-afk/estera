// Paste this entire file into Google Apps Script (script.google.com → New project)
// Then: Deploy → New deployment → Web app
//   Execute as: Me
//   Who has access: Anyone
// Copy the web app URL and paste it into index.html where it says APPS_SCRIPT_URL

const SHEET_ID = '1tjzv-4okTkgrK1u0HFg2QkPsZE9oBJyX6fy-uJSPiJ4';

function doGet(e) {
  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getActiveSheet();

    // Add header row if the sheet is empty
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Timestamp', 'Name', 'Contact', 'Preferred Method']);
      sheet.getRange(1, 1, 1, 4).setFontWeight('bold');
    }

    const name    = e.parameter.name    || '';
    const contact = e.parameter.contact || '';
    const method  = e.parameter.method  || '';

    sheet.appendRow([new Date(), name, contact, method]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
