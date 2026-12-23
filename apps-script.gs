/**
 * Money Split - backend for a Google Sheet (free, no server).
 *
 * Setup (once, ~5 minutes):
 * 1. Create a new Google Sheet (any name, e.g. "Money Split data").
 * 2. Extensions > Apps Script. Delete what is there and paste this whole file. Save.
 * 3. Deploy > New deployment > type "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 *    Click Deploy, allow the permissions, and copy the Web app URL (ends with /exec).
 * 4. Open the Money Split app and paste that URL when it asks for it.
 *
 * Data is stored as an append-only list of events in the "events" sheet.
 * Anyone with a group's link can add to that group, so only share links with people you trust.
 */

var SHEET = 'events';
var GROUP_RE = /^[A-Za-z0-9_-]{8,40}$/;
var MAX_DATA = 20000;

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['group', 'seq', 'ts', 'type', 'data']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// GET ?group=ID&since=SEQ  ->  { ok, events: [{seq, ts, type, data}] }
function doGet(e) {
  var p = (e && e.parameter) || {};
  var group = String(p.group || '');
  if (!GROUP_RE.test(group)) return json_({ ok: false, error: 'bad group' });
  var since = Number(p.since || 0);
  var rows = sheet_().getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (r[0] === group && Number(r[1]) > since) {
      try { out.push({ seq: Number(r[1]), ts: Number(r[2]), type: String(r[3]), data: JSON.parse(r[4]) }); }
      catch (err) { /* skip a damaged row */ }
    }
  }
  return json_({ ok: true, events: out });
}

// POST body (text/plain JSON): { group, events: [{type, data}] }  ->  { ok, seq }
function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }
  var group = String(body.group || '');
  if (!GROUP_RE.test(group)) return json_({ ok: false, error: 'bad group' });
  var events = Array.isArray(body.events) ? body.events.slice(0, 50) : [];
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_();
    var seq = sh.getLastRow(); // row count is a simple increasing sequence
    var now = Date.now();
    var rows = [];
    events.forEach(function (ev) {
      var type = String(ev.type || '').slice(0, 40);
      var data = JSON.stringify(ev.data || {});
      if (!type || data.length > MAX_DATA) return;
      seq++;
      rows.push([group, seq, now, type, data]);
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
    return json_({ ok: true, seq: seq });
  } finally {
    lock.releaseLock();
  }
}
