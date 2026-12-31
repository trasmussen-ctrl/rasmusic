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

// ---------------------------------------------------------------- leaderboard slide
// A Google Slides slide showing the top five students by time in the app this week.
// Set up once from the sheet: RasMusic menu > Set up leaderboard slide. It then refreshes every 5 minutes
// (and any time you choose RasMusic > Update leaderboard slide now).
const DECK_TITLE = 'RasMusic: Top practicers this week';
const BRAND = '#2343c4';
const MEDALS = ['#f5c542', '#d7dde5', '#d99a5b', '#ffffff', '#ffffff'];
const LOGO_URL = 'https://trasmussen-ctrl.github.io/rasmusic/icon-512.png';   // the app's icon

function onOpen() {
  SpreadsheetApp.getUi().createMenu('RasMusic')
    .addItem('Set up leaderboard slide', 'setupLeaderboard')
    .addItem('Update leaderboard slide now', 'updateLeaderboardSlide')
    .addToUi();
}

function setupLeaderboard() {
  const deck = getDeck();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'updateLeaderboardSlide')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('updateLeaderboardSlide').timeBased().everyMinutes(5).create();
  updateLeaderboardSlide();
  const url = 'https://docs.google.com/presentation/d/' + deck.getId() + '/edit';
  SpreadsheetApp.getUi().alert('Your leaderboard slide is ready. It updates every 5 minutes.\n\n' + url +
    '\n\nTip: the link is also saved in cell E1 of the "This week" tab.');
  const week = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('This week');
  week.getRange('E1').setValue('Leaderboard slide:'); week.getRange('F1').setValue(url);
}

function getDeck() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('DECK_ID');
  if (id) { try { return SlidesApp.openById(id); } catch (e) { /* deleted: make a new one */ } }
  const deck = SlidesApp.create(DECK_TITLE);
  props.setProperty('DECK_ID', deck.getId());
  return deck;
}

function topFive() {
  ensureWeekly();
  SpreadsheetApp.flush();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('This week');
  return sheet.getRange('A2:B6').getValues()
    .filter(r => r[0] !== '' && r[0] != null && String(r[0]).charAt(0) !== '#')
    .map(r => ({ name: String(r[0]), minutes: Math.round(Number(r[1]) || 0) }));
}

function updateLeaderboardSlide() {
  const deck = getDeck();
  const slide = deck.getSlides()[0] || deck.appendSlide();
  slide.getPageElements().forEach(e => e.remove());
  const W = deck.getPageWidth(), H = deck.getPageHeight();
  slide.getBackground().setSolidFill(BRAND);
  try { slide.insertImage(LOGO_URL, 24, 16, 52, 52); } catch (e) { /* no logo if it can't be loaded */ }

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const monday = new Date(now.getFullYear(), now.getMonth(), now.getDate() - ((now.getDay() + 6) % 7));
  text(slide, 'Top practicers this week', 90, 18, W - 180, 46, 30, '#ffffff', true, 'CENTER');
  text(slide, 'Time in RasMusic since Monday, ' + Utilities.formatDate(monday, tz, 'MMMM d') +
    '  ·  updated ' + Utilities.formatDate(now, tz, 'EEE h:mm a'), 30, 62, W - 60, 24, 13, '#c9d3ff', false, 'CENTER');

  const rows = topFive();
  const top = 98, rowH = (H - top - 22) / 5, gap = 8, left = 70, width = W - 140;
  for (let i = 0; i < 5; i++) {
    const y = top + i * rowH;
    const r = rows[i];
    const card = slide.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, left, y, width, rowH - gap);
    card.getFill().setSolidFill('#ffffff', i < 3 ? 0.18 : 0.10);
    card.getBorder().setTransparent();
    const badge = slide.insertShape(SlidesApp.ShapeType.ELLIPSE, left + 12, y + (rowH - gap - 34) / 2, 34, 34);
    badge.getFill().setSolidFill(MEDALS[i]);
    badge.getBorder().setTransparent();
    styleText(badge.getText().setText(String(i + 1)), 16, BRAND, true, 'CENTER');
    badge.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
    const nameBox = text(slide, r ? r.name : '—', left + 60, y, width * 0.6, rowH - gap, i === 0 ? 24 : 20, '#ffffff', true, 'START');
    nameBox.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
    const minBox = text(slide, r ? r.minutes + ' min' : '', left + width * 0.6, y, width * 0.4 - 20, rowH - gap, i === 0 ? 24 : 20, '#ffffff', true, 'END');
    minBox.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
  }
}

function text(slide, str, x, y, w, h, size, color, bold, align) {
  const box = slide.insertTextBox(str, x, y, w, h);
  styleText(box.getText(), size, color, bold, align);
  return box;
}
function styleText(range, size, color, bold, align) {
  range.getTextStyle().setFontFamily('Arial').setFontSize(size).setForegroundColor(color).setBold(bold);
  range.getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment[align]);
  return range;
}
