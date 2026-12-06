/**
 * MirBru Chat - private, scrambled chat storage
 *
 * This script only ever stores scrambled (encrypted) messages.
 * It never receives the room password and cannot read any message.
 *
 * FIRST TIME: choose the function "setup" at the top and press Run.
 * FORGOT THE PASSWORD: run "resetRoom". It deletes every message and
 * lets you make a new password. Old messages cannot be recovered.
 */

const SHEET_ID = '1rsQiwvIP1gwLhNyzOSpkInHqYFpfxGSMoeYEJK6vuA0';
const TAB = 'Messages';
const MAX_DATA = 20000;      // biggest scrambled message allowed (characters)
const FIRST_LOAD = 300;      // how many recent messages to send on first open

/* ---------- one-time setup: builds the sheet for you ---------- */
function setup() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(TAB);
  if (!sh) sh = ss.insertSheet(TAB, 0);

  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 3).setValues([['ID', 'Saved at', 'Scrambled message']]);
  }
  sh.getRange(1, 1, 1, 3)
    .setFontWeight('bold').setBackground('#1747a6').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 70);
  sh.setColumnWidth(2, 170);
  sh.setColumnWidth(3, 600);
  sh.getRange('C:C').setWrap(false);

  // Remove the empty default tab if it is still there
  const extra = ss.getSheetByName('Sheet1');
  if (extra && extra.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(extra);

  // A short note so you remember what this is
  let info = ss.getSheetByName('Read me');
  if (!info) {
    info = ss.insertSheet('Read me');
    info.getRange('A1:A5').setValues([
      ['MirBru Chat storage'],
      ['Messages are scrambled on your phones before they get here.'],
      ['Nobody can read them here, including the owner of this sheet.'],
      ['Do not edit or sort the Messages tab.'],
      ['Forgot the password? Open Extensions > Apps Script and run resetRoom.']
    ]);
    info.getRange('A1').setFontWeight('bold').setFontSize(14);
    info.setColumnWidth(1, 520);
  }
  Logger.log('Setup done. Room password set yet? ' + (getHash_() ? 'yes' : 'no'));
}

/* ---------- forgot the password: wipe and start over ---------- */
function resetRoom() {
  PropertiesService.getScriptProperties().deleteProperty('tokenHash');
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB);
  if (sh && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  Logger.log('Room reset. The next person to open the chat will create a new password.');
}

/* ---------- web app ---------- */
function doGet() {
  return out_({ ok: true, app: 'mirbruchat' });
}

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

  const saved = getHash_();
  if (!saved) return out_({ ok: false, error: 'no_room' });
  if (hash_(token) !== saved) return out_({ ok: false, error: 'wrong_password' });

  if (action === 'check') return out_({ ok: true });

  if (action === 'list') {
    const sh = sheet_();
    const last = sh.getLastRow();
    const total = last - 1;
    if (total <= 0) return out_({ ok: true, items: [] });
    const after = Math.max(0, Number(req.after) || 0);
    let start = after > 0 ? after + 1 : Math.max(1, total - FIRST_LOAD + 1);
    if (start > total) return out_({ ok: true, items: [] });
    const rows = sh.getRange(start + 1, 1, total - start + 1, 3).getValues();
    const items = rows.map(r => ({ id: Number(r[0]), at: r[1] instanceof Date ? r[1].toISOString() : String(r[1]), data: String(r[2]) }));
    return out_({ ok: true, items: items });
  }

  if (action === 'send') {
    const data = String(req.data || '');
    if (!data || data.length > MAX_DATA) return out_({ ok: false, error: 'too_big' });
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = sheet_();
      const id = sh.getLastRow(); // row 2 gets ID 1, row 3 gets ID 2 ...
      sh.appendRow([id, new Date(), data]);
      return out_({ ok: true, id: id });
    } finally { lock.releaseLock(); }
  }

  return out_({ ok: false, error: 'unknown_action' });
}

/* ---------- helpers ---------- */
function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(TAB);
  if (!sh) { setup(); sh = ss.getSheetByName(TAB); }
  return sh;
}
function getHash_() {
  return PropertiesService.getScriptProperties().getProperty('tokenHash');
}
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
