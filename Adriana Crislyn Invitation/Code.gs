/**
 * Adriana Crislyn RSVP collector
 * Paste this code into Extensions > Apps Script from your target Google Sheet.
 */
const SPREADSHEET_ID = '1tj6C8Q-BZoXeSoR5q0tstLF-iNbmo22ilnZU2bdWV2Q';
const SHEET_NAME = 'RSVP Responses';

function doGet() {
  return ContentService
    .createTextOutput('Adriana Crislyn RSVP endpoint is running.')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw) throw new Error('No RSVP data received.');

    const data = JSON.parse(raw);
    const guest = String(data.guest || '').trim().slice(0, 120);
    const attendance = String(data.attendance || '').trim();
    const count = Number(data.count);
    const message = String(data.message || '').trim().slice(0, 500);

    if (!guest) throw new Error('Guest name is required.');
    if (!['Joyfully accepts', 'Regretfully declines'].includes(attendance)) {
      throw new Error('Invalid attendance selection.');
    }
    if (!Number.isInteger(count) || count < 1 || count > 10) {
      throw new Error('Guest count must be between 1 and 10.');
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(['Timestamp', 'Guest Name', 'Attendance', 'Number of Guests', 'Message']);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 5).setFontWeight('bold');
      sheet.autoResizeColumns(1, 5);
    }

    // Prefix user-provided text with an apostrophe to prevent spreadsheet formula injection.
    const safeMessage = message.startsWith('=') ? "'" + message : message;
    const safeGuest = guest.startsWith('=') ? "'" + guest : guest;
    sheet.appendRow([new Date(), safeGuest, attendance, count, safeMessage]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err.message || err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
