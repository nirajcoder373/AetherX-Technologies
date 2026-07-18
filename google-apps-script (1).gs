/**
 * AetherX platform — Google Sheets form sync
 *
 * SETUP:
 * 1. Create a new Google Sheet.
 * 2. Extensions -> Apps Script. Delete any placeholder code and paste this whole file.
 * 3. Click Deploy -> New deployment -> gear icon -> Web app.
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 4. Click Deploy, authorize the script, and copy the "Web app URL" it gives you.
 * 5. Paste that URL into GOOGLE_SHEET_WEBHOOK_URL near the top of the website's <script> tag.
 *
 * This script routes each form submission to its own tab (auto-created if missing):
 *   - "Contact"  -> Date, Full Name, Email, Message, Company
 *   - "Signups"  -> Date, Full Name, Email, Company   (password is never sent or stored)
 *   - "Logins"   -> Date, Email, Company               (password is never sent or stored)
 */

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = JSON.parse(e.postData.contents);

  var sheetName = data.type === 'signup' ? 'Signups'
                : data.type === 'login'  ? 'Logins'
                : 'Contact';

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (sheetName === 'Contact') {
      sheet.appendRow(['Date', 'Full Name', 'Email', 'Message', 'Company']);
    } else if (sheetName === 'Signups') {
      sheet.appendRow(['Date', 'Full Name', 'Email', 'Company']);
    } else {
      sheet.appendRow(['Date', 'Email', 'Company']);
    }
  }

  if (sheetName === 'Contact') {
    sheet.appendRow([new Date(), data.fullName || '', data.email || '', data.message || '', data.company || '']);
  } else if (sheetName === 'Signups') {
    sheet.appendRow([new Date(), data.fullName || '', data.email || '', data.company || '']);
  } else {
    sheet.appendRow([new Date(), data.email || '', data.company || '']);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ success: true }))
    .setMimeType(ContentService.MimeType.JSON);
}
