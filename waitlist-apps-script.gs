// Fluvio waitlist: Google Apps Script web app that appends sign-ups to the bound Google Sheet.
// Sheet header (row 1): Timestamp | First name | Last name | Email | Language
function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    var email = String(d.email || '').trim();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return out({ok: false});
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    sheet.appendRow([new Date(), String(d.first || '').trim(), String(d.last || '').trim(), email, d.lang || '']);
    return out({ok: true});
  } catch (err) {
    return out({ok: false});
  }
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
