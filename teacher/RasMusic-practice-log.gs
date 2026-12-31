/**
 * RasMusic practice log
 * Receives practice summaries from the RasMusic app and adds them to this spreadsheet.
 * A "This week" tab ranks students by time in the app since Monday.
 *
 * Setup (once):
 *   1. In this spreadsheet: Extensions > Apps Script. Delete what's there and paste this whole file.
 *   2. Click Save, then Deploy > New deployment > Select type: Web app.
 *        Execute as: Me      Who has access: Anyone
 *   3. Click Deploy, allow access when Google asks, and copy the Web app URL (ends in /exec).
 *   4. Send that URL to Claude, which adds it to the app.
 */
const CLASS_CODE = 'GLAA';          // must match the class code students type in the app
const SHEET_NAME = 'Practice';
const HEADERS = ['Date', 'Student', 'Activity', 'Instrument', 'Details', 'Amount', 'Score (%)', 'Minutes', 'Device', 'App version', 'ID'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    if (String(data.code || '').toUpperCase() !== CLASS_CODE) return reply({ ok: false, error: 'class' });
    const sheet = getSheet();
    const recent = recentIds(sheet);
    const rows = (data.rows || []).slice(0, 50)
      .filter(r => r && r.id && !recent.has(String(r.id)))
      .map(r => [
        new Date(r.when || Date.now()),
        clean(r.name, 40), clean(r.activity, 40), clean(r.instrument, 60), clean(r.details, 120), clean(r.amount, 40),
        num(r.score), num(r.minutes), clean(data.device, 12), clean(data.version, 12), clean(r.id, 40),
      ]);
    if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    ensureWeekly();
    return reply({ ok: true, added: rows.length });
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// "This week" tab: total time in the app per student since Monday, highest first
function ensureWeekly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName('This week')) return;
  const sh = ss.insertSheet('This week');
  sh.getRange('A1').setFormula(
    '=QUERY(' + SHEET_NAME + '!A:H, "select B, sum(H), count(B) where C = \'Time in app\' and A >= date \'"&TEXT(TODAY()-WEEKDAY(TODAY(),3),"yyyy-mm-dd")&"\' group by B order by sum(H) desc label B \'Student\', sum(H) \'Minutes in the app this week\', count(B) \'Visits\'", 1)');
  sh.getRange('A1:C1').setFontWeight('bold');
  sh.setColumnWidth(1, 180); sh.setColumnWidth(2, 220);
}

function doGet() {
  return ContentService.createTextOutput('The RasMusic practice log is running.');
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd h:mm am/pm');
  }
  return sheet;
}

// IDs already logged recently, so a session sent twice is only added once
function recentIds(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return new Set();
  const from = Math.max(2, last - 1000);
  return new Set(sheet.getRange(from, HEADERS.length, last - from + 1, 1).getValues().map(r => String(r[0])));
}

// plain text only (no formulas), limited length
function clean(v, max) {
  let s = String(v == null ? '' : v).slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num(v) {
  const n = Number(v);
  return v === '' || v == null || !isFinite(n) ? '' : n;
}
function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
