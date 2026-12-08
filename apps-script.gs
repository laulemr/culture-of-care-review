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
