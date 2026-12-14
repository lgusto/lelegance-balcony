/**
 * Activity log for the L'Elegance balcony site.
 *
 * Lives in the Google Sheet that holds the log (Extensions > Apps Script) and is
 * deployed as a web app (Execute as: Me, Who has access: Anyone). The site's
 * pages post each event here and the script adds a row to the "Activity" tab;
 * admin.html posts the password and gets the rows back.
 *
 * The password is NOT in this file. Set it under Project Settings > Script
 * Properties as ADMIN_PASSWORD.
 */
var TAB = 'Activity';
var COLUMNS = ['When', 'Event', 'Page', 'Unit', 'Result', 'Tile', 'Layout', 'Joints', 'Trim', 'Total', 'Device', 'Visitor'];
var FIELDS = ['event', 'page', 'unit', 'result', 'tile', 'layout', 'joints', 'trim', 'total', 'device', 'visitor'];
var EVENTS = ['visit', 'unit entered', 'order form created', 'order form printed'];
var MAX_LIST = 5000;   // newest rows handed to the Admin page

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return reply({ ok: false, error: 'bad request' }); }
  if (req.action === 'list') return list(req);
  if (req.action === 'log') return log(req);
  return reply({ ok: false, error: 'unknown action' });
}

function doGet() {
  return reply({ ok: true, about: "L'Elegance balcony site activity log" });
}

function log(req) {
  if (EVENTS.indexOf(req.event) < 0) return reply({ ok: false, error: 'unknown event' });
  var row = [new Date()].concat(FIELDS.map(function (f) { return clean(req[f]); }));
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { tab().appendRow(row); } finally { lock.releaseLock(); }
  return reply({ ok: true });
}

function list(req) {
  var password = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!password) return reply({ ok: false, error: 'ADMIN_PASSWORD is not set in Script Properties' });
  if (String(req.password || '') !== password) {
    Utilities.sleep(1500);   // slows down guessing
    return reply({ ok: false, error: 'wrong password' });
  }
  var sh = tab(), last = sh.getLastRow();
  var n = Math.min(Math.max(last - 1, 0), MAX_LIST);
  var rows = n ? sh.getRange(last - n + 1, 1, n, COLUMNS.length).getValues() : [];
  rows = rows.map(function (r) {
    r[0] = r[0] instanceof Date ? r[0].toISOString() : String(r[0]);
    return r.map(String);
  });
  return reply({ ok: true, columns: COLUMNS, rows: rows, total: Math.max(last - 1, 0) });
}

function tab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB);
    sh.appendRow(COLUMNS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold');
  }
  return sh;
}

/** Text only, short, and never something Sheets would run as a formula. */
function clean(v) {
  if (v === undefined || v === null) return '';
  var s = String(v).replace(/[\r\n\t]+/g, ' ').slice(0, 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
