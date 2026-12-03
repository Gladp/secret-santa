/**
 * Secret Santa backend for a Google Sheet.
 *
 * Setup: in your Google Sheet, Extensions > Apps Script, paste this file,
 * then Deploy > New deployment > Web app, Execute as "Me",
 * Who has access "Anyone". Copy the web app URL.
 *
 * The "Draw" sheet holds: Name | Match (scrambled) | Opened at.
 * Matches are scrambled so you won't spot them by accident when you look at
 * the opened times. Exclusions are never sent here.
 */

const SHEET = 'Draw';
const props = PropertiesService.getScriptProperties();

function doGet(e) {
  return handle_((e && e.parameter) || {});
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  return handle_(body);
}

function handle_(req) {
  try {
    const action = req.action || 'names';
    if (action === 'names') return out_(names_());
    if (action === 'reveal') return out_(reveal_(String(req.name || '')));
    if (action === 'publish') { checkKey_(req.key, true); return out_(publish_(req)); }
    if (action === 'status') { checkKey_(req.key); return out_(status_()); }
    if (action === 'unlock') { checkKey_(req.key); return out_(unlock_(String(req.name || ''))); }
    return out_({ error: 'Unknown action' });
  } catch (err) {
    return out_({ error: String(err.message || err) });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, 3).setValues([['Name', 'Match (scrambled)', 'Opened at']]).setFontWeight('bold');
  }
  return sh;
}

function rows_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 3).getValues().map((r, i) => ({
    row: i + 2, name: String(r[0]), match: String(r[1]), opened: r[2] ? new Date(r[2]).toISOString() : ''
  }));
}

// The first publish stores the organiser's key; later admin calls must match it.
function checkKey_(key, allowFirst) {
  key = String(key || '');
  if (key.length < 16) throw new Error('Missing admin key');
  const saved = props.getProperty('ADMIN_KEY');
  if (!saved && allowFirst) { props.setProperty('ADMIN_KEY', key); return; }
  if (key !== saved) throw new Error('Wrong admin key');
}

function names_() {
  return {
    names: rows_().map(r => ({ name: r.name, opened: !!r.opened })),
    budget: props.getProperty('BUDGET') || '',
    date: props.getProperty('DATE') || ''
  };
}

function reveal_(name) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const r = rows_().find(x => x.name === name);
    if (!r) return { error: 'Name not found' };
    if (r.opened) return { error: 'already_opened' };
    const now = new Date();
    sheet_().getRange(r.row, 3).setValue(now);
    return { name: r.name, match: unscramble_(r.match),
             budget: props.getProperty('BUDGET') || '', date: props.getProperty('DATE') || '' };
  } finally {
    lock.releaseLock();
  }
}

function publish_(req) {
  const pairs = req.pairs || [];
  if (!pairs.length) throw new Error('No draw sent');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
    sh.getRange(2, 1, pairs.length, 3).setValues(
      pairs.map(p => [String(p.name), scramble_(String(p.match)), '']));
    props.setProperty('BUDGET', String(req.budget || ''));
    props.setProperty('DATE', String(req.date || ''));
    return { ok: true, count: pairs.length };
  } finally {
    lock.releaseLock();
  }
}

function status_() {
  return { names: rows_().map(r => ({ name: r.name, opened: r.opened })) };
}

function unlock_(name) {
  const r = rows_().find(x => x.name === name);
  if (!r) return { error: 'Name not found' };
  sheet_().getRange(r.row, 3).clearContent();
  return { ok: true };
}

// Light scrambling so matches aren't readable at a glance in the sheet.
function scramble_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.newBlob(s).getBytes().map((b, i) => (b & 255) ^ ((0x5a + i) % 256))
    .map(b => b > 127 ? b - 256 : b));
}
function unscramble_(s) {
  const bytes = Utilities.base64DecodeWebSafe(s).map((b, i) => (b & 255) ^ ((0x5a + i) % 256))
    .map(b => b > 127 ? b - 256 : b);
  return Utilities.newBlob(bytes).getDataAsString();
}
