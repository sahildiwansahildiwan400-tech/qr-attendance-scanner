/**
 * Google Sheets Auto-Sync Script (Optional - 100% Free Online Excel!)
 * ------------------------------------------------------------------
 * Agar aap chahte hain ki har attendance aapki Google Sheet mein bhi
 * AUTOMATIC save ho (chahe koi alag internet/4G/5G se scan kare):
 *
 * Step 1: Google Sheet (sheets.google.com) kholein aur ek nayi sheet banayein.
 * Step 2: Top menu se Extensions -> Apps Script par click karein.
 * Step 3: Purana code delete karke neeche wala poora code paste karein aur Save karein.
 * Step 4: Right side mein "Deploy" -> "New deployment" par click karein.
 * Step 5: Type mein "Web app" select karein:
 *         - Execute as: Me
 *         - Who has access: Anyone
 * Step 6: Deploy karein -> Web App URL copy karein.
 * Step 7: Attendance Dashboard ke "Settings / Google Sheet" tab mein paste karke Save karein!
 */

const SHEET_NAME = 'Attendance';

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Sr No', 'Name', 'Domain', 'Date', 'Time', 'Status', 'Source', 'Event', 'Submitted At']);
    const headerRange = sheet.getRange(1, 1, 1, 9);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#0f766e');
    headerRange.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    const sheet = getOrCreateSheet();
    const srNo = Math.max(sheet.getLastRow(), 1);
    const now = new Date();

    sheet.appendRow([
      srNo,
      data.name || '',
      data.domain || '',
      data.date || Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      data.time || Utilities.formatDate(now, Session.getScriptTimeZone(), 'hh:mm:ss a'),
      data.status || 'Present',
      data.source || 'QR Scan',
      data.eventName || 'Attendance Sheet',
      data.isoTime || now.toISOString()
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, srNo: srNo }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  const sheet = getOrCreateSheet();
  const values = sheet.getDataRange().getValues();
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: true,
      count: Math.max(values.length - 1, 0),
      message: 'QR Attendance Google Sheet Webhook is active!'
    }))
    .setMimeType(ContentService.MimeType.JSON);
}
