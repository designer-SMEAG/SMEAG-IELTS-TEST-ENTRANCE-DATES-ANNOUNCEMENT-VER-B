/**
 * IELTS Test Dates editor -> Google Sheets recorder
 * Paste into Extensions > Apps Script of the spreadsheet you want to use.
 * Then: Project Settings > Script properties > add PASSCODE = your staff passcode.
 *
 * Tabs (created automatically):
 *   Saved dates - one row per saved version (name, when, first/last test date, snapshot).
 *                 The editor's "Saved dates" list reads and loads from this tab.
 *   Records     - history: every test date of every save is appended (never overwritten).
 *   Latest      - the most recently saved table, Sundays highlighted.
 */
const VERSION_COLS = ['id', 'saved', 'name', 'count', 'first', 'last', 'snapshot'];
const RECORD_COLS = ['Saved At', 'Version name', 'Month', 'Test date', 'Day',
  'Entrance (column 1)', 'Entrance (column 2)', 'Entrance (column 3)', 'Weeks (col1/col2/col3)'];

function doGet() { return out_({ ok: true, msg: 'IELTS test dates API is running' }); }

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }

  const pass = PropertiesService.getScriptProperties().getProperty('PASSCODE');
  if (!pass) return out_({ ok: false, error: 'Passcode not set up yet (Apps Script > Project Settings > Script properties > PASSCODE)' });
  if (d.pass !== pass) return out_({ ok: false, error: 'Wrong passcode' });

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (d.action === 'save') return save_(d);
    if (d.action === 'list') return list_();
    if (d.action === 'delete') return delete_(d);
    return out_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function save_(d) {
  const r = d.record;
  if (!r || !r.id) return out_({ ok: false, error: 'Missing record' });
  const snapJson = JSON.stringify(r.snap);
  if (snapJson.length > 45000) return out_({ ok: false, error: 'Saved version is too large for one cell' });

  const stamp = Utilities.formatDate(new Date(r.saved), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  // 1) Saved dates: one row per version (skip if this id is already there)
  const ver = tab_('Saved dates', VERSION_COLS);
  if (findRow_(ver, r.id) < 0) {
    put_(ver, ver.getLastRow() + 1, [[r.id, stamp, r.name, r.count, r.first, r.last, snapJson]]);
  }

  // 2) Records: append history
  const rec = tab_('Records', RECORD_COLS);
  const rows = d.rows || [];
  if (rows.length) {
    put_(rec, rec.getLastRow() + 1, rows.map(function (row) { return [stamp, r.name].concat(row, [d.weeks]); }));
  }

  // 3) Latest: overwrite, Sundays highlighted
  const headers = d.headers || [];
  const lat = tab_('Latest', headers);
  lat.clear();
  if (headers.length) {
    lat.getRange(1, 1, 1, headers.length).setNumberFormat('@').setValues([headers])
      .setBackground('#0a2f7a').setFontColor('#ffffff').setFontWeight('bold');
    if (rows.length) {
      put_(lat, 2, rows);
      rows.forEach(function (row, i) { if (row[2] === 'Sunday') lat.getRange(i + 2, 3).setBackground('#fde32a'); });
    }
    lat.setFrozenRows(1);
    lat.getRange(1, headers.length + 2).setValue('Last saved: ' + stamp);
  }
  return out_({ ok: true, saved: rows.length });
}

function list_() {
  const sh = tab_('Saved dates', VERSION_COLS);
  const n = sh.getLastRow() - 1;
  if (n < 1) return out_({ ok: true, records: [] });
  const records = [];
  sh.getRange(2, 1, n, VERSION_COLS.length).getValues().forEach(function (v) {
    if (!v[0]) return;
    try {
      records.push({ id: String(v[0]), saved: iso_(v[1]), name: String(v[2]), count: Number(v[3]) || 0,
        first: String(v[4]), last: String(v[5]), snap: JSON.parse(v[6]) });
    } catch (err) { /* skip a damaged row */ }
  });
  return out_({ ok: true, records: records });
}

function delete_(d) {
  const sh = tab_('Saved dates', VERSION_COLS);
  const row = findRow_(sh, d.id);
  if (row > 0) sh.deleteRow(row);   // the Records history tab keeps its audit trail
  return out_({ ok: true });
}

// ---- helpers ----
function iso_(s) {   // "2026-12-28 14:30:05" (script time zone) -> ISO string the editor can sort and read
  s = String(s);
  if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(s)) {
    return Utilities.parseDate(s, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss').toISOString();
  }
  return s;   // older rows already stored as ISO
}
function findRow_(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function put_(sh, row, values) {   // plain-text cells so Sheets never turns "2027-01-09" into a date
  sh.getRange(row, 1, values.length, values[0].length).setNumberFormat('@').setValues(values);
}
function tab_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers.length) {
      sh.getRange(1, 1, 1, headers.length).setNumberFormat('@').setValues([headers])
        .setBackground('#0a2f7a').setFontColor('#ffffff').setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
