// Golden Hour Club: member video profiles (baligoldenhour.com/video-profile).
// Saves each submission to this Google Sheet, stores the member's video in Dropbox,
// and emails admin@levenstein.net with the answers and a link to the video.
//
// How the video upload works: the page sends the file to this script in 4 MB pieces
// (action "start", then "chunk" until done). The script forwards each piece to a Dropbox
// upload session, so files of any normal phone size work. Videos land in DROPBOX_FOLDER below.
// 30 Nov 2026: moved from Google Drive to Dropbox (Adhis: nothing may be stored in Drive).
//
// After pasting a new version: Deploy > Manage deployments > pencil > Version: New version > Deploy.
// The URL stays the same, so the website does not need changing.
// The first time, run testSetup once from the editor and approve the permissions
// (Sheets, Gmail send, external requests). Then do the Dropbox setup below.

const SHEET_NAME = 'Video Profiles';
const NOTIFY = 'admin@levenstein.net';
const SUBJECT = 'Golden Hour Club - new video profile';
const MAX_BYTES = 1024 * 1024 * 1024; // 1 GB per video
const HEADERS = ['Timestamp', 'Name', 'WhatsApp', 'Email', 'Email updates', 'In Bali since', 'What you do',
  'Alter ego', 'Dinner guest', 'Recommendation', 'Most Bali thing', 'Hill you would die on',
  'Building quietly', 'Best spot', 'Want to meet', 'Scooter',
  'Consent publish', 'Consent social', 'Consent contact', 'Consent company',
  'Do not publish', 'Video', 'Video received', 'Published', 'Notes'];
// 'Video' holds the Dropbox link of the uploaded file (Google Drive links in the first test rows only).
// 30 Nov 2026: 'I need' / 'I can offer' renamed to 'Dinner for three' / 'Recommendation' (new questions).
// 30 Nov 2026: 'Dinner for three' renamed to 'Dinner guest' (dinner with one person).
// 30 Nov 2026: 'Email updates' added (opt-in for club news by email). The page now asks only name, WhatsApp, email and consent.
// The last three columns are for the organisers. Missing columns are inserted automatically.

function doPost(e) {
  let p = {};
  try {
    if (e && e.postData && /json|text\/plain/.test(e.postData.type || '')) {
      p = JSON.parse(e.postData.contents || '{}');
    } else {
      p = (e && e.parameter) || {};
    }
  } catch (err) {
    return json_({ ok: false, error: 'Bad request' });
  }
  try {
    if (p.action === 'start') return json_(startUpload_(p));
    if (p.action === 'chunk') return json_(uploadChunk_(p));
    return json_(saveProfile_(p));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doGet() { return ContentService.createTextOutput('ok'); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- video upload (Dropbox) ----------
// Videos go straight into Dropbox, never Google Drive. One-time setup (Adhis):
// 1. Create a Dropbox app (Scoped access, Full Dropbox, permission files.content.write).
// 2. Project Settings > Script properties: add DROPBOX_APP_KEY, DROPBOX_APP_SECRET and DROPBOX_CODE
//    (the code from https://www.dropbox.com/oauth2/authorize?client_id=APP_KEY&token_access_type=offline&response_type=code).
// 3. Select setupDropbox > Run. It swaps the code for a permanent refresh token and deletes the code.

const DROPBOX_FOLDER = '/Adhistie Prianti/agents/Moneypenny/correspondence/golden-hour-club/member-video-profiles';

function setupDropbox() {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('DROPBOX_APP_KEY'), secret = props.getProperty('DROPBOX_APP_SECRET');
  const code = props.getProperty('DROPBOX_CODE');
  if (!key || !secret || !code) throw new Error('Add DROPBOX_APP_KEY, DROPBOX_APP_SECRET and DROPBOX_CODE in Script properties first.');
  const res = UrlFetchApp.fetch('https://api.dropboxapi.com/oauth2/token', {
    method: 'post', muteHttpExceptions: true,
    payload: { code: code, grant_type: 'authorization_code', client_id: key, client_secret: secret }
  });
  const j = JSON.parse(res.getContentText());
  if (!j.refresh_token) throw new Error('Dropbox said: ' + res.getContentText());
  props.setProperty('DROPBOX_REFRESH_TOKEN', j.refresh_token);
  props.deleteProperty('DROPBOX_CODE');
  CacheService.getScriptCache().remove('DBX_TOKEN');
  // Work out the account's root folder (team space) so paths match what Adhis sees in Dropbox.
  const acct = dbx_('https://api.dropboxapi.com/2/users/get_current_account', null, true);
  const root = acct.root_info && acct.root_info.root_namespace_id;
  if (root) props.setProperty('DROPBOX_ROOT_NS', root); else props.deleteProperty('DROPBOX_ROOT_NS');
  const meta = dbx_('https://api.dropboxapi.com/2/files/get_metadata', { path: DROPBOX_FOLDER });
  Logger.log('Connected as ' + acct.email + '. Upload folder found: ' + meta.path_display);
}

function dbxToken_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('DBX_TOKEN');
  if (hit) return hit;
  const props = PropertiesService.getScriptProperties();
  const res = UrlFetchApp.fetch('https://api.dropboxapi.com/oauth2/token', {
    method: 'post', muteHttpExceptions: true,
    payload: {
      grant_type: 'refresh_token',
      refresh_token: props.getProperty('DROPBOX_REFRESH_TOKEN'),
      client_id: props.getProperty('DROPBOX_APP_KEY'),
      client_secret: props.getProperty('DROPBOX_APP_SECRET')
    }
  });
  const j = JSON.parse(res.getContentText());
  if (!j.access_token) throw new Error('Dropbox token refresh failed');
  cache.put('DBX_TOKEN', j.access_token, 3 * 60 * 60);
  return j.access_token;
}

// RPC call (JSON body) or, with bytes, a content-upload call (args in the Dropbox-API-Arg header).
function dbx_(url, args, noRoot, bytes) {
  const headers = { Authorization: 'Bearer ' + dbxToken_() };
  const root = PropertiesService.getScriptProperties().getProperty('DROPBOX_ROOT_NS');
  if (root && !noRoot) headers['Dropbox-API-Path-Root'] = JSON.stringify({ '.tag': 'root', root: root });
  const opt = { method: 'post', headers: headers, muteHttpExceptions: true };
  if (bytes !== undefined) {
    headers['Dropbox-API-Arg'] = JSON.stringify(args || {}).replace(/[\u007f-￿]/g,
      function (c) { return '\\u' + ('000' + c.charCodeAt(0).toString(16)).slice(-4); });
    opt.contentType = 'application/octet-stream';
    opt.payload = bytes;
  } else if (args) {
    opt.contentType = 'application/json';
    opt.payload = JSON.stringify(args);
  }
  const res = UrlFetchApp.fetch(url, opt);
  const text = res.getContentText();
  const j = text ? JSON.parse(text) : {};
  if (res.getResponseCode() !== 200) {
    const e = new Error('Dropbox ' + res.getResponseCode() + ': ' + text.slice(0, 300));
    e.dbx = j;
    throw e;
  }
  return j;
}

function startUpload_(p) {
  const size = Number(p.size);
  if (!(size > 0) || size > MAX_BYTES) return { ok: false, error: 'File too large' };
  const who = String(p.person || 'member').replace(/[^\w\- ]+/g, '').trim().slice(0, 60) || 'member';
  const ext = (String(p.name || '').match(/\.[A-Za-z0-9]{2,5}$/) || ['.mp4'])[0];
  const stamp = Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd HHmm');
  const s = dbx_('https://content.dropboxapi.com/2/files/upload_session/start', { close: false }, false, Utilities.newBlob('').getBytes());
  // Remember where this upload should land; the browser only ever holds the session id.
  CacheService.getScriptCache().put('DBX_PATH_' + s.session_id,
    JSON.stringify({ path: DROPBOX_FOLDER + '/' + stamp + ' ' + who + ext, size: size }), 6 * 60 * 60);
  return { ok: true, session: s.session_id };
}

function uploadChunk_(p) {
  const session = String(p.session || '');
  const info = JSON.parse(CacheService.getScriptCache().get('DBX_PATH_' + session) || 'null');
  if (!info) return { ok: false, error: 'Upload expired, please try again' };
  const start = Number(p.start), total = Number(p.total);
  const bytes = Utilities.base64Decode(String(p.data || ''));
  const end = start + bytes.length;
  const cursor = { session_id: session, offset: start };
  try {
    if (end < total) {
      dbx_('https://content.dropboxapi.com/2/files/upload_session/append_v2', { cursor: cursor, close: false }, false, bytes);
      return { ok: true, next: end };
    }
    const f = dbx_('https://content.dropboxapi.com/2/files/upload_session/finish',
      { cursor: cursor, commit: { path: info.path, mode: 'add', autorename: true, mute: false } }, false, bytes);
    return { ok: true, done: true, id: f.path_display };
  } catch (err) {
    // A retried piece that Dropbox already has: tell the page where to continue.
    const lo = err.dbx && err.dbx.error && err.dbx.error.lookup_failed;
    const off = (err.dbx && err.dbx.error && err.dbx.error.correct_offset) || (lo && lo.correct_offset);
    if (typeof off === 'number') return { ok: true, next: off };
    throw err;
  }
}

// ---------- the form ----------

function saveProfile_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    // never drop a submission silently: a filled spam trap only flags the row for review
    const trap = String(p.ghc_trap_v4 || p._honey || '');
    const now = new Date();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#FBD5B5');
    }
    const have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
    HEADERS.forEach(function (h, i) {
      if (have.indexOf(h) !== -1) return;
      const at = i < have.length ? i + 1 : have.length + 1;
      sh.insertColumnBefore(at);
      sh.getRange(1, at).setValue(h).setFontWeight('bold').setBackground('#FBD5B5');
      have.splice(at - 1, 0, h);
    });

    let video = '';
    const vp = String(p.videoId || '');
    if (vp.indexOf(DROPBOX_FOLDER + '/') === 0) {
      const name = vp.slice(DROPBOX_FOLDER.length + 1);
      video = 'https://www.dropbox.com/home' + encodeURI(DROPBOX_FOLDER) + '?preview=' + encodeURIComponent(name);
    }
    const val = function (h) {
      if (h === 'Video') return video;
      let v = String(p[h] || '').slice(0, 2000);
      if (h === 'Notes' && trap) v = '[CHECK: possible bot, hidden field held: ' + trap.slice(0, 80) + ']';
      return v;
    };
    sh.appendRow(have.map(function (h) {
      if (h === 'Timestamp') return now;
      if (h === 'Video received') return video ? 'Yes' : '';
      if (h === 'Published') return '';
      const v = val(h);
      if (!v) return '';
      return h === 'Video' ? v : "'" + v;     // keep leading 0 in phone numbers, block formulas
    }));

    const when = Utilities.formatDate(now, 'Asia/Makassar', 'd MMM yyyy, HH:mm') + ' (Bali time)';
    const lines = ['Submitted: ' + when]
      .concat(HEADERS.slice(1, 22).map(function (h) { return h + ': ' + (val(h) || '-'); }));
    if (!video) lines.push('', 'No video attached. Ask them to send it on WhatsApp or the Dropbox link.');
    if (trap) lines.push('', 'CHECK: the hidden spam field was filled.');
    MailApp.sendEmail({
      to: NOTIFY,
      subject: SUBJECT + ': ' + (val('Name') || 'unnamed'),
      body: lines.join('\n') + '\n\nAlso saved in the Google Sheet, tab "' + SHEET_NAME + '".',
      replyTo: /@/.test(val('Email')) ? val('Email') : NOTIFY,
      name: 'Golden Hour Club website'
    });
    // Thank-you email to the member (added 30 Nov 2026). Only when the required fields are there.
    const to = val('Email');
    if (!trap && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to) && val('Name') && val('WhatsApp')) {
      try {
        const first = val('Name').split(/\s+/)[0];
        MailApp.sendEmail({
          to: to,
          subject: "Thank you, we've received your video profile",
          body: 'Hi ' + first + ',\n\n' +
            'Thank you for sending your video profile to the Bali Golden Hour Club. We\'ve received it.\n\n' +
            'We\'ll put your video in the members area on baligoldenhour.com. If you\'d like to change anything or take it down, just reply to this email or message Adhis or Gabriella on WhatsApp.\n\n' +
            'See you at golden hour,\nBali Golden Hour Club',
          replyTo: NOTIFY,
          name: 'Bali Golden Hour Club'
        });
      } catch (err) {
        console.error('Thank-you email failed: ' + err);
      }
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// Run once from the editor (select testSetup > Run) to approve permissions.
function testSetup() {
  MailApp.sendEmail(NOTIFY, SUBJECT + ' (test)', 'Test from the Golden Hour Club video-profile script.');
}
