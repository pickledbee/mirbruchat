/**
 * BruMir Chat - server for the chat and the search page
 *
 * Messages are saved as readable text on the Messages tab.
 * Photos are saved in a private Google Drive folder called "MirBru Chat Photos".
 * The chat and the search page both need the room password.
 *
 * AFTER PASTING NEW CODE: choose "setup" at the top, press Run, allow access,
 * then Deploy > Manage deployments > pencil > Version: New version > Deploy.
 * FORGOT THE PASSWORD: run "resetPassword". Messages are kept.
 */

const SHEET_ID = '1rsQiwvIP1gwLhNyzOSpkInHqYFpfxGSMoeYEJK6vuA0';
const TAB = 'Messages';
const CHANGES = 'Changes';
const TZ = 'America/Chicago';
const HEADERS = ['ID', 'Date and time', 'From', 'Language', 'Message', 'Translation', 'Photo', 'Hearts', 'Status', 'Voice'];
const C = { id: 1, at: 2, from: 3, lang: 4, text: 5, tr: 6, photo: 7, hearts: 8, status: 9, voice: 10 };
const MAX_TEXT = 5000;
const MAX_PHOTO = 8 * 1024 * 1024;  // base64 characters
const MAX_AUDIO = 12 * 1024 * 1024; // base64 characters (about 3 minutes)
const FIRST_LOAD = 300;
const MAX_RESULTS = 500;
const PEOPLE = ['Bruce', 'Miryam'];
const VERSION = 6;  // the chat page checks this to know the server is up to date

// Phone notifications through the free ntfy app (works even when the chat is closed).
// Each person subscribes to THEIR OWN channel name in the ntfy app. Only a short
// "new message" alert is sent, never the words of the message.
const CHAT_URL = 'https://pickledbee.github.io/mirbruchat/';
const QUIET_GAP_MIN = 5;  // a message after this many quiet minutes gets a loud alert; quicker replies are silent
const NTFY = { Bruce: 'brumir-bruce-1b4f469a5108', Miryam: 'brumir-miryam-2bdab3ef1a4d' };

/* ---------- setup: builds the sheet and the photo folder ---------- */
function setup() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(TAB);
  if (!sh) sh = ss.insertSheet(TAB, 0);
  if (sh.getLastRow() > 0 && String(sh.getRange(1, 3).getValue()) === 'Scrambled message') sh.clear();

  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#1747a6').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  [60, 150, 90, 90, 360, 360, 160, 120, 90, 160].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange('E:F').setWrap(true);
  sh.getRange('A:J').setVerticalAlignment('top');
  sh.getRange('B:B').setNumberFormat('mmm d, yyyy h:mm am/pm');

  let ch = ss.getSheetByName(CHANGES);
  if (!ch) { ch = ss.insertSheet(CHANGES); ch.getRange(1, 1).setValue('Changed message ID (used by the chat, do not edit)'); }
  ch.hideSheet();

  const extra = ss.getSheetByName('Sheet1');
  if (extra && extra.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(extra);

  let info = ss.getSheetByName('Read me');
  if (!info) info = ss.insertSheet('Read me');
  info.clear();
  info.getRange('A1:A7').setValues([
    ['BruMir Chat'],
    ['Every chat message is saved on the Messages tab, newest at the bottom.'],
    ['Photos and voice messages are in your Google Drive folder "MirBru Chat Photos". Click a link in the Photo or Voice column to open one.'],
    ['Search page: open the Web app URL from Deploy > Manage deployments.'],
    ['Please do not sort the Messages tab or delete rows (the chat uses the ID column). Use Data > Create a filter to sort just for viewing.'],
    ['Deleted messages stay as a row marked Deleted, with the words removed.'],
    ['Forgot the room password? Extensions > Apps Script, choose resetPassword, press Run.']
  ]);
  info.getRange('A1').setFontWeight('bold').setFontSize(14);
  info.setColumnWidth(1, 760);

  photoFolder_();
  Logger.log('Setup done. Room password made yet? ' + (getHash_() ? 'yes' : 'no'));
}

function resetPassword() {
  PropertiesService.getScriptProperties().deleteProperty('tokenHash');
  Logger.log('Password removed. Messages were kept. The next person to open the chat makes a new password.');
}

/* ---------- search page ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('BruMir Chat Search')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function searchMessages(token, query, who) {
  if (!checkToken_(token)) return { ok: false, error: 'wrong_password' };
  const sh = sheet_();
  const total = sh.getLastRow() - 1;
  if (total <= 0) return { ok: true, total: 0, items: [] };
  const rows = sh.getRange(2, 1, total, HEADERS.length).getValues();
  const words = norm_(query).split(/\s+/).filter(Boolean);
  const items = [];
  let live = 0;
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (r[C.status - 1] === 'Deleted') continue;
    live++;
    if (items.length >= MAX_RESULTS) continue;
    if (who && r[C.from - 1] !== who) continue;
    const hay = norm_(r[C.text - 1] + ' ' + r[C.tr - 1] + (r[C.photo - 1] ? ' photo foto' : ''));
    if (!words.every(w => hay.indexOf(w) !== -1)) continue;
    const o = rowOut_(r);
    o.photoUrl = String(r[C.photo - 1] || '');
    o.voiceUrl = String(r[C.voice - 1] || '');
    items.push(o);
  }
  return { ok: true, total: live, items: items, capped: items.length >= MAX_RESULTS };
}

/* ---------- chat page ---------- */
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return out_({ ok: false, error: 'bad_request' }); }

  const action = String(req.action || '');
  if (action === 'status') return out_({ ok: true, ready: !!getHash_() });

  const token = String(req.token || '');
  if (token.length < 32) return out_({ ok: false, error: 'wrong_password' });

  if (action === 'create') {
    return locked_(() => {
      if (getHash_()) return out_({ ok: false, error: 'already_created' });
      PropertiesService.getScriptProperties().setProperty('tokenHash', hash_(token));
      sheet_();
      return out_({ ok: true });
    });
  }

  if (!getHash_()) return out_({ ok: false, error: 'no_room' });
  if (!checkToken_(token)) return out_({ ok: false, error: 'wrong_password' });

  const name = PEOPLE.indexOf(String(req.n)) !== -1 ? String(req.n) : '';
  const props = PropertiesService.getScriptProperties();

  switch (action) {
    case 'check':
      return out_({ ok: true });

    case 'list': {
      const sh = sheet_();
      const total = sh.getLastRow() - 1;
      const after = Math.max(0, Number(req.after) || 0);
      let items = [];
      if (total > 0) {
        const start = after > 0 ? after + 1 : Math.max(1, total - FIRST_LOAD + 1);
        if (start <= total) items = sh.getRange(start + 1, 1, total - start + 1, HEADERS.length).getValues().map(rowOut_);
      }
      // Messages changed since the last check (deleted or hearted)
      const ch = changes_();
      const rev = ch.getLastRow() - 1;
      let changed = [];
      const since = Number(req.rev);
      if (since >= 0 && rev > since && after > 0) {
        const ids = {};
        ch.getRange(since + 2, 1, rev - since, 1).getValues().forEach(r => { const id = Number(r[0]); if (id > 0 && id <= after) ids[id] = true; });
        changed = Object.keys(ids).map(id => rowOut_(sh.getRange(Number(id) + 1, 1, 1, HEADERS.length).getValues()[0]));
      }
      // "Seen" marks
      const seenNow = Number(req.seen) || 0;
      if (name && seenNow > Number(props.getProperty('seen_' + name) || 0)) props.setProperty('seen_' + name, String(seenNow));
      const seen = {};
      PEOPLE.forEach(p => seen[p] = Number(props.getProperty('seen_' + p) || 0));
      return out_({ ok: true, version: VERSION, items: items, changed: changed, rev: rev, seen: seen, meet: props.getProperty('meetDate') || '' });
    }

    case 'send': {
      const lang = req.l === 'es' ? 'es' : 'en';
      const text = String(req.t || '');
      const tr = String(req.r || '');
      const photo = String(req.photo || '');
      const audio = String(req.audio || '');
      if (!name || (!text && !photo && !audio) || text.length > MAX_TEXT || tr.length > MAX_TEXT || photo.length > MAX_PHOTO || audio.length > MAX_AUDIO) return out_({ ok: false, error: 'too_big' });
      const result = locked_(() => {
        const sh = sheet_();
        const id = sh.getLastRow();
        const now = new Date();
        // How long since the last message (from either of you)?
        let gapMin = 9999;
        if (id > 1) { const prev = sh.getRange(id, C.at).getValue(); if (prev instanceof Date) gapMin = (now - prev) / 60000; }
        let photoUrl = '';
        if (photo) {
          const type = /^image\/(jpeg|png|webp|gif)$/.test(req.type) ? req.type : 'image/jpeg';
          const blob = Utilities.newBlob(Utilities.base64Decode(photo), type, 'photo-' + id + '-' + name + '.' + type.split('/')[1]);
          photoUrl = photoFolder_().createFile(blob).getUrl();
        }
        let voiceUrl = '';
        if (audio) {
          const at = String(req.audioType || 'audio/webm').split(';')[0];
          const type = /^audio\/(webm|mp4|ogg|mpeg|aac|x-m4a)$/.test(at) ? at : 'audio/webm';
          const ext = { 'audio/webm': 'webm', 'audio/mp4': 'm4a', 'audio/x-m4a': 'm4a', 'audio/ogg': 'ogg', 'audio/mpeg': 'mp3', 'audio/aac': 'aac' }[type];
          const blob = Utilities.newBlob(Utilities.base64Decode(audio), type, 'voice-' + id + '-' + name + '.' + ext);
          voiceUrl = photoFolder_().createFile(blob).getUrl();
        }
        sh.appendRow([id, now, name, lang === 'es' ? 'Español' : 'English', safe_(text), safe_(tr), photoUrl, '', '', voiceUrl]);
        SpreadsheetApp.flush();
        return { ok: true, id: id, at: now.toISOString(), kind: audio ? 'voice' : photo ? 'photo' : 'text', loud: gapMin >= QUIET_GAP_MIN };
      });
      if (result.ok) notifyOther_(name, result.kind, result.loud);
      return out_(result);
    }

    case 'photo': {
      const id = Number(req.id);
      const sh = sheet_();
      if (!(id >= 1 && id <= sh.getLastRow() - 1)) return out_({ ok: false, error: 'not_found' });
      const url = String(sh.getRange(id + 1, req.kind === 'voice' ? C.voice : C.photo).getValue());
      const m = url.match(/[-\w]{25,}/);
      if (!m) return out_({ ok: false, error: 'not_found' });
      const blob = DriveApp.getFileById(m[0]).getBlob();
      return out_({ ok: true, type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) });
    }

    case 'delete': {
      const id = Number(req.id);
      return locked_(() => {
        const sh = sheet_();
        if (!(id >= 1 && id <= sh.getLastRow() - 1)) return out_({ ok: false, error: 'not_found' });
        const row = sh.getRange(id + 1, 1, 1, HEADERS.length).getValues()[0];
        if (row[C.from - 1] !== name) return out_({ ok: false, error: 'not_yours' });
        [row[C.photo - 1], row[C.voice - 1]].forEach(u => {
          const m = String(u || '').match(/[-\w]{25,}/);
          if (m) { try { DriveApp.getFileById(m[0]).setTrashed(true); } catch (err) {} }
        });
        sh.getRange(id + 1, C.text, 1, 6).setValues([['', '', '', '', 'Deleted', '']]);
        changes_().appendRow([id]);
        return out_({ ok: true });
      });
    }

    case 'heart': {
      const id = Number(req.id);
      if (!name) return out_({ ok: false, error: 'bad_request' });
      return locked_(() => {
        const sh = sheet_();
        if (!(id >= 1 && id <= sh.getLastRow() - 1)) return out_({ ok: false, error: 'not_found' });
        const cell = sh.getRange(id + 1, C.hearts);
        let list = String(cell.getValue() || '').split(',').map(s => s.trim()).filter(Boolean);
        list = list.indexOf(name) === -1 ? list.concat(name) : list.filter(p => p !== name);
        cell.setValue(list.join(', '));
        changes_().appendRow([id]);
        return out_({ ok: true, hearts: list });
      });
    }

    case 'setDate': {
      const d = String(req.date || '');
      if (d && !/^\d{4}-\d{2}-\d{2}$/.test(d)) return out_({ ok: false, error: 'bad_date' });
      if (d) props.setProperty('meetDate', d); else props.deleteProperty('meetDate');
      return out_({ ok: true, meet: d });
    }
  }
  return out_({ ok: false, error: 'unknown_action' });
}

/* ---------- helpers ---------- */
function notifyOther_(from, kind, loud) {
  const to = from === 'Bruce' ? 'Miryam' : 'Bruce';
  const topic = NTFY[to];
  if (!topic) return;
  const es = to === 'Miryam';
  const what = kind === 'voice' ? (es ? 'un mensaje de voz' : 'a voice message')
             : kind === 'photo' ? (es ? 'una foto' : 'a photo')
             : (es ? 'un mensaje' : 'a message');
  const body = (es ? from + ' te envió ' : from + ' sent you ') + what + ' 💌';
  // First message after a quiet stretch: pops up with sound. Quick replies after that: silent.
  const title = loud ? (es ? '💌 ' + from + ' te está escribiendo' : '💌 ' + from + ' is writing to you') : 'BruMir Chat';
  try {
    UrlFetchApp.fetch('https://ntfy.sh/' + topic, {
      method: 'post',
      payload: Utilities.newBlob(body, 'text/plain; charset=utf-8').getBytes(),
      headers: { 'Title': title, 'Click': CHAT_URL, 'Tags': loud ? 'love_letter,bell' : 'love_letter', 'Priority': loud ? 'high' : 'low' },
      muteHttpExceptions: true
    });
  } catch (e) { /* a missed alert never stops the message */ }
}

// Run this once from the editor to send yourself a test alert
function testNotification() { notifyOther_('Miryam', 'text', true); }


function rowOut_(r) {
  const d = r[C.at - 1] instanceof Date ? r[C.at - 1] : new Date(r[C.at - 1]);
  const del = r[C.status - 1] === 'Deleted';
  return {
    id: Number(r[C.id - 1]),
    at: isNaN(d) ? '' : d.toISOString(),
    when: isNaN(d) ? '' : Utilities.formatDate(d, TZ, 'EEE, MMM d, yyyy h:mm a'),
    n: String(r[C.from - 1]),
    l: String(r[C.lang - 1]) === 'Español' ? 'es' : 'en',
    t: del ? '' : String(r[C.text - 1]),
    r: del ? '' : String(r[C.tr - 1]),
    p: !del && !!r[C.photo - 1],
    v: !del && !!r[C.voice - 1],
    h: String(r[C.hearts - 1] || '').split(',').map(s => s.trim()).filter(Boolean),
    del: del
  };
}
function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(TAB);
  if (!sh || String(sh.getRange(1, C.voice).getValue()) !== 'Voice' || !ss.getSheetByName(CHANGES)) { setup(); sh = ss.getSheetByName(TAB); }
  return sh;
}
function changes_() {
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName(CHANGES);
}
function photoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('photoFolder');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder('MirBru Chat Photos');
  props.setProperty('photoFolder', f.getId());
  return f;
}
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
function checkToken_(token) {
  const saved = getHash_();
  return !!saved && String(token || '').length >= 32 && hash_(String(token)) === saved;
}
function getHash_() { return PropertiesService.getScriptProperties().getProperty('tokenHash'); }
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function norm_(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, ''); }
function out_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
