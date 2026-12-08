/**
 * Culture of Care review feedback -> Google Sheet
 * Paste this into Extensions > Apps Script of a new Google Sheet,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Each comment becomes one row; edits to the same comment update that row.
 */
const SHEET_NAME = 'Feedback';
// Secret for the team view link. Anyone with this key can read all comments, so share the team link only with your team.
const VIEW_KEY = 'PASTE-YOUR-SECRET-KEY-HERE';
const HEADERS = ['Comment ID', 'First saved', 'Last updated', 'Reviewer name', 'Reviewer ID',
                 'Frame', 'Frame title', 'Item', 'Comment'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.action === 'progress') return saveProgress(d);
    const id = String(d.id || '').slice(0, 40);
    if (!id) return out({ ok: false, error: 'missing id' });

    const sh = getSheet();
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const idx = ids.indexOf(id);
    const row = idx >= 0 ? idx + 2 : -1;

    if (d.action === 'delete') {
      if (row > 0) sh.deleteRow(row);
      return out({ ok: true });
    }

    const now = new Date();
    const values = [
      id,
      row > 0 ? sh.getRange(row, 2).getValue() : now,
      now,
      clean(d.name, 80),
      clean(d.reviewer, 40),
      Number(d.frame) || '',
      clean(d.frameTitle, 200),
      clean(d.target, 200),
      clean(d.text, 2000)
    ];
    if (row > 0) sh.getRange(row, 1, 1, values.length).setValues([values]);
    else sh.appendRow(values);
    // Keep the reviewer's name on all of their comments, including ones left before they typed it.
    const name = clean(d.name, 80), rid = clean(d.reviewer, 40);
    if (name && rid) {
      const n = sh.getLastRow() - 1;
      if (n > 0) {
        const rng = sh.getRange(2, 4, n, 2), vals = rng.getValues();
        let changed = false;
        vals.forEach(r => { if (String(r[1]) === rid && r[0] !== name) { r[0] = name; changed = true; } });
        if (changed) rng.setValues(vals);
      }
    }
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.progress !== undefined) return getProgress(e.parameter.progress);
  const key = e && e.parameter && e.parameter.key;
  if (!key) return out({ ok: true, info: 'Culture of Care feedback endpoint is running.' });
  if (key !== VIEW_KEY) return out({ ok: false, error: 'wrong key' });
  const sh = getSheet();
  const last = sh.getLastRow();
  const vals = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
  const rows = vals.map(r => ({
    id: String(r[0]), updated: r[2] instanceof Date ? r[2].toISOString() : String(r[2]),
    name: String(r[3]), frame: Number(r[5]) || 0, frameTitle: String(r[6]),
    target: String(r[7]), text: String(r[8]).replace(/^'/, '')
  }));
  return out({ ok: true, rows: rows });
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

// Keep text as plain text: stop a comment starting with = + - @ from running as a formula.
function clean(v, max) {
  let s = String(v == null ? '' : v).slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- learner progress (save and resume by full name) ---------- */
const PROGRESS_SHEET = 'Progress';

function nameKey(n) {
  return String(n || '').trim().toLowerCase().replace(/\s+/g, ' ').slice(0, 80);
}

function progressSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PROGRESS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PROGRESS_SHEET);
    sh.appendRow(['Name key', 'Full name', 'Last saved', 'Score', 'Current frame', 'Progress data']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 6).setFontWeight('bold');
  }
  return sh;
}

function findProgressRow(sh, key) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const keys = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const i = keys.indexOf(key);
  return i >= 0 ? i + 2 : -1;
}

function saveProgress(d) {
  const key = nameKey(d.name);
  if (!key) return out({ ok: false, error: 'missing name' });
  const sh = progressSheet();
  const row = findProgressRow(sh, key);
  const data = JSON.stringify(d.state || {}).slice(0, 45000);
  const values = [key, clean(d.name, 80), new Date(), Number(d.score) || 0, Number(d.frame) || 1, data];
  if (row > 0) sh.getRange(row, 1, 1, values.length).setValues([values]);
  else sh.appendRow(values);
  return out({ ok: true });
}

function getProgress(name) {
  const key = nameKey(name);
  if (!key) return out({ ok: false, error: 'missing name' });
  const sh = progressSheet();
  const row = findProgressRow(sh, key);
  if (row < 0) return out({ ok: true, found: false });
  const r = sh.getRange(row, 1, 1, 6).getValues()[0];
  let state = {};
  try { state = JSON.parse(r[5]); } catch (err) {}
  return out({ ok: true, found: true, name: String(r[1]), saved: r[2] instanceof Date ? r[2].toISOString() : '', state: state });
}
