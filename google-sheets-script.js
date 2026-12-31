/**
 * Google Sheets Full Live Database Script (100% Free Forever!)
 * -------------------------------------------------------------
 * Ye script aapki Google Sheet ko QR Attendance Website ka
 * PERMANENT LIVE DATABASE bana deta hai (Add, Read, Edit, Delete, Clear).
 *
 * SETUP STEPS (Sirf 2 Minute):
 * 1. https://sheets.google.com par ek nayi Google Sheet banayein.
 * 2. Top menu se: Extensions -> Apps Script kholein.
 * 3. Purana code hata kar ye POORA code paste karein aur Save (Ctrl+S) karein.
 * 4. Right side mein: Deploy -> New deployment click karein.
 * 5. Gear icon -> "Web app" select karein:
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 6. "Deploy" click karein -> Permission allow karein -> Web App URL copy karein.
 * 7. Wo URL mujhe chat mein bhej dein (ya Vercel Env GOOGLE_SHEET_URL mein add karein)!
 */

const SHEET_NAME = 'Attendance';
const HEADERS = ['ID', 'Sr No', 'Name', 'Domain', 'Date', 'Time', 'Status', 'Source', 'Event', 'Submitted At'];

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#059669');
    headerRange.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.hideColumns(1); // Hide internal UUID column for a clean Excel look
  }
  return sheet;
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readAllRecords(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getDisplayValues();
  const records = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const name = String(r[2] || '').trim();
    const domain = String(r[3] || '').trim();
    if (!name && !domain) continue;
    records.push({
      id: String(r[0] || ('row-' + (i + 2))),
      name: name,
      domain: domain,
      date: String(r[4] || ''),
      time: String(r[5] || ''),
      status: String(r[6] || 'Present'),
      source: String(r[7] || 'QR Scan'),
      eventName: String(r[8] || 'Attendance Sheet'),
      isoTime: String(r[9] || '')
    });
  }
  return records;
}

function renumberRows(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  const nums = [];
  for (let i = 1; i <= lastRow - 1; i++) {
    nums.push([i]);
  }
  sheet.getRange(2, 2, nums.length, 1).setValues(nums);
}

function findRowById(sheet, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1 || !targetId) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(targetId)) {
      return i + 2;
    }
  }
  return -1;
}

function doGet(e) {
  try {
    const sheet = getOrCreateSheet();
    const action = (e && e.parameter && e.parameter.action) || 'list';
    if (action === 'list') {
      const records = readAllRecords(sheet);
      return jsonOutput({ ok: true, records: records, count: records.length });
    }
    return jsonOutput({
      ok: true,
      count: Math.max(sheet.getLastRow() - 1, 0),
      message: 'QR Attendance Google Sheet Live DB is active!'
    });
  } catch (err) {
    return jsonOutput({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action || 'add';
    const sheet = getOrCreateSheet();
    const now = new Date();

    if (action === 'add') {
      const id = body.id || Utilities.getUuid();
      const srNo = Math.max(sheet.getLastRow(), 1);
      sheet.appendRow([
        id,
        srNo,
        body.name || '',
        body.domain || '',
        body.date || Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        body.time || Utilities.formatDate(now, Session.getScriptTimeZone(), 'hh:mm:ss a'),
        body.status || 'Present',
        body.source || 'QR Scan',
        body.eventName || 'Attendance Sheet',
        body.isoTime || now.toISOString()
      ]);
      return jsonOutput({ ok: true, id: id, srNo: srNo });
    }

    if (action === 'update') {
      const rowNum = findRowById(sheet, body.id);
      if (rowNum === -1) return jsonOutput({ ok: false, error: 'Record not found' });
      if (typeof body.name === 'string') sheet.getRange(rowNum, 3).setValue(body.name);
      if (typeof body.domain === 'string') sheet.getRange(rowNum, 4).setValue(body.domain);
      if (typeof body.status === 'string') sheet.getRange(rowNum, 7).setValue(body.status);
      return jsonOutput({ ok: true, id: body.id });
    }

    if (action === 'delete') {
      const rowNum = findRowById(sheet, body.id);
      if (rowNum === -1) return jsonOutput({ ok: false, error: 'Record not found' });
      sheet.deleteRow(rowNum);
      renumberRows(sheet);
      return jsonOutput({ ok: true, deletedId: body.id });
    }

    if (action === 'clear') {
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        sheet.deleteRows(2, lastRow - 1);
      }
      return jsonOutput({ ok: true, cleared: true });
    }

    return jsonOutput({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOutput({ ok: false, error: err.message });
  }
}
