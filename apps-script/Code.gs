/**
 * MirBru Chat - server for the chat and the search page
 *
 * Messages are saved as normal readable text in the Messages tab.
 * The chat and the search page both need the room password.
 *
 * FIRST TIME (or after updating this code): choose "setup" at the top and press Run.
 * FORGOT THE PASSWORD: run "resetPassword". Messages are kept; the next
 * person to open the chat makes a new password.
 */

const SHEET_ID = '1rsQiwvIP1gwLhNyzOSpkInHqYFpfxGSMoeYEJK6vuA0';
const TAB = 'Messages';
const TZ = 'America/Chicago';
const HEADERS = ['ID', 'Date and time', 'From', 'Language', 'Message', 'Translation'];
const MAX_TEXT = 5000;
const FIRST_LOAD = 300;     // messages the chat loads when it opens
const MAX_RESULTS = 500;    // most search results shown at once

/* ---------- one-time setup: builds the sheet ---------- */
function setup() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(TAB);
  if (!sh) sh = ss.insertSheet(TAB, 0);

  // Clear out the earlier scrambled version if it is there
  if (sh.getLastRow() > 0 && String(sh.getRange(1, 3).getValue()) === 'Scrambled message') sh.clear();

  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#1747a6').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  [60, 150, 90, 90, 380, 380].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange('E:F').setWrap(true).setVerticalAlignment('top');
  sh.getRange('A:D').setVerticalAlignment('top');
  sh.getRange('B:B').setNumberFormat('mmm d, yyyy h:mm am/pm');

  const extra = ss.getSheetByName('Sheet1');
  if (extra && extra.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(extra);

  let info = ss.getSheetByName('Read me');
  if (!info) info = ss.insertSheet('Read me');
  info.clear();
  info.getRange('A1:A6').setValues([
    ['MirBru Chat'],
    ['Every chat message is saved on the Messages tab, newest at the bottom.'],
    ['Search page: open the Web app URL from Deploy > Manage deployments.'],
    ['Please do not sort the Messages tab or delete rows in the middle (the chat uses the ID column).'],
    ['Use Data > Create a filter if you want to sort or filter just for viewing.'],
    ['Forgot the room password? Extensions > Apps Script, choose resetPassword, press Run.']
  ]);
  info.getRange('A1').setFontWeight('bold').setFontSize(14);
  info.setColumnWidth(1, 640);
  Logger.log('Setup done. Room password made yet? ' + (getHash_() ? 'yes' : 'no'));
}

/* ---------- forgot the password ---------- */
function resetPassword() {
  PropertiesService.getScriptProperties().deleteProperty('tokenHash');
  Logger.log('Password removed. Messages were kept. The next person to open the chat makes a new password.');
}

/* ---------- search page ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('MirBru Chat Search')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Called from the search page with google.script.run
function searchMessages(token, query, who) {
  if (!checkToken_(token)) return { ok: false, error: 'wrong_password' };
  const sh = sheet_();
  const total = sh.getLastRow() - 1;
  if (total <= 0) return { ok: true, total: 0, items: [] };

  const rows = sh.getRange(2, 1, total, HEADERS.length).getValues();
  const words = norm_(query).split(/\s+/).filter(Boolean);
  const items = [];
  for (let i = rows.length - 1; i >= 0 && items.length < MAX_RESULTS; i--) {
    const r = rows[i];
    if (who && r[2] !== who) continue;
    const hay = norm_(r[4] + ' ' + r[5]);
    if (words.every(w => hay.indexOf(w) !== -1)) items.push(rowOut_(r));
  }
  return { ok: true, total: total, items: items, capped: items.length >= MAX_RESULTS };
}

/* ---------- chat page (POST from GitHub Pages) ---------- */
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return out_({ ok: false, error: 'bad_request' }); }

  const action = String(req.action || '');
  if (action === 'status') return out_({ ok: true, ready: !!getHash_() });

  const token = String(req.token || '');
  if (token.length < 32) return out_({ ok: false, error: 'wrong_password' });

  if (action === 'create') {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (getHash_()) return out_({ ok: false, error: 'already_created' });
      PropertiesService.getScriptProperties().setProperty('tokenHash', hash_(token));
      sheet_();
      return out_({ ok: true });
    } finally { lock.releaseLock(); }
  }

  if (!getHash_()) return out_({ ok: false, error: 'no_room' });
  if (!checkToken_(token)) return out_({ ok: false, error: 'wrong_password' });

  if (action === 'check') return out_({ ok: true });

  if (action === 'list') {
    const sh = sheet_();
    const total = sh.getLastRow() - 1;
    if (total <= 0) return out_({ ok: true, items: [] });
    const after = Math.max(0, Number(req.after) || 0);
    const start = after > 0 ? after + 1 : Math.max(1, total - FIRST_LOAD + 1);
    if (start > total) return out_({ ok: true, items: [] });
    const rows = sh.getRange(start + 1, 1, total - start + 1, HEADERS.length).getValues();
    return out_({ ok: true, items: rows.map(rowOut_) });
  }

  if (action === 'send') {
    const from = String(req.n || '').slice(0, 40);
    const lang = req.l === 'es' ? 'es' : 'en';
    const text = String(req.t || '');
    const tr = String(req.r || '');
    if (!from || !text || text.length > MAX_TEXT || tr.length > MAX_TEXT) return out_({ ok: false, error: 'too_big' });
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = sheet_();
      const id = sh.getLastRow(); // row 2 = ID 1, row 3 = ID 2 ...
      const now = new Date();
      // A leading ' stops Sheets from treating messages like "=hi" as formulas
      const safe = s => /^[=+\-@]/.test(s) ? "'" + s : s;
      sh.appendRow([id, now, from, lang === 'es' ? 'Español' : 'English', safe(text), safe(tr)]);
      return out_({ ok: true, id: id, at: now.toISOString() });
    } finally { lock.releaseLock(); }
  }

  return out_({ ok: false, error: 'unknown_action' });
}

/* ---------- helpers ---------- */
function rowOut_(r) {
  const d = r[1] instanceof Date ? r[1] : new Date(r[1]);
  return {
    id: Number(r[0]),
    at: isNaN(d) ? '' : d.toISOString(),
    when: isNaN(d) ? '' : Utilities.formatDate(d, TZ, 'EEE, MMM d, yyyy h:mm a'),
    n: String(r[2]),
    l: String(r[3]) === 'Español' ? 'es' : 'en',
    t: String(r[4]),
    r: String(r[5])
  };
}
function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(TAB);
  if (!sh || String(sh.getRange(1, 1).getValue()) !== 'ID' || String(sh.getRange(1, 6).getValue()) !== 'Translation') {
    setup(); sh = ss.getSheetByName(TAB);
  }
  return sh;
}
function checkToken_(token) {
  const saved = getHash_();
  return !!saved && String(token || '').length >= 32 && hash_(String(token)) === saved;
}
function getHash_() {
  return PropertiesService.getScriptProperties().getProperty('tokenHash');
}
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function norm_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
