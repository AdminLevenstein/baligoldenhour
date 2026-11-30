// Golden Hour Club: member video profiles (baligoldenhour.com/video-profile).
// Saves each submission to this Google Sheet, stores the member's video in Google Drive,
// and emails admin@levenstein.net with the answers and a link to the video.
//
// How the video upload works: the page sends the file to this script in 4 MB pieces
// (action "start", then "chunk" until done). The script forwards each piece to a Google Drive
// resumable upload, so files of any normal phone size work. Videos land in the Drive folder
// "Golden Hour Club - Member videos" (created on first upload, private to this account).
//
// After pasting a new version: Deploy > Manage deployments > pencil > Version: New version > Deploy.
// The URL stays the same, so the website does not need changing.
// The first time, run testSetup once from the editor and approve the permissions
// (Sheets, Gmail send, Drive, external requests).

const SHEET_NAME = 'Video Profiles';
const NOTIFY = 'admin@levenstein.net';
const SUBJECT = 'Golden Hour Club - new video profile';
const FOLDER_NAME = 'Golden Hour Club - Member videos';
const MAX_BYTES = 1024 * 1024 * 1024; // 1 GB per video
const HEADERS = ['Timestamp', 'Name', 'WhatsApp', 'Email', 'Email updates', 'In Bali since', 'What you do',
  'Alter ego', 'Dinner guest', 'Recommendation', 'Most Bali thing', 'Hill you would die on',
  'Building quietly', 'Best spot', 'Want to meet', 'Scooter',
  'Consent publish', 'Consent social', 'Consent contact', 'Consent company',
  'Do not publish', 'Video', 'Video received', 'Published', 'Notes'];
// 'Video' (added 30 Nov 2026) holds the Google Drive link of the uploaded file.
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

// ---------- video upload ----------

function folderId_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('FOLDER_ID');
  if (id) {
    try { DriveApp.getFolderById(id); return id; } catch (err) { /* folder deleted: make a new one */ }
  }
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  id = folder.getId();
  props.setProperty('FOLDER_ID', id);
  return id;
}

function startUpload_(p) {
  const size = Number(p.size);
  if (!(size > 0) || size > MAX_BYTES) return { ok: false, error: 'File too large' };
  const type = /^video\//.test(String(p.type)) ? String(p.type) : 'video/mp4';
  const who = String(p.person || 'member').replace(/[^\w\- ]+/g, '').trim().slice(0, 60) || 'member';
  const ext = (String(p.name || '').match(/\.[A-Za-z0-9]{2,5}$/) || ['.mp4'])[0];
  const stamp = Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd HHmm');
  const res = UrlFetchApp.fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
      method: 'post',
      contentType: 'application/json; charset=UTF-8',
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
        'X-Upload-Content-Type': type,
        'X-Upload-Content-Length': String(size)
      },
      payload: JSON.stringify({ name: stamp + ' ' + who + ext, mimeType: type, parents: [folderId_()] }),
      muteHttpExceptions: true
    });
  const loc = res.getHeaders().Location || res.getHeaders().location;
  if (res.getResponseCode() !== 200 || !loc) {
    return { ok: false, error: 'Drive refused the upload (' + res.getResponseCode() + ')' };
  }
  return { ok: true, session: loc };
}

function uploadChunk_(p) {
  const session = String(p.session || '');
  if (session.indexOf('https://www.googleapis.com/upload/drive/') !== 0) return { ok: false, error: 'Bad session' };
  const start = Number(p.start), total = Number(p.total);
  const bytes = Utilities.base64Decode(String(p.data || ''));
  const end = start + bytes.length - 1;
  const res = UrlFetchApp.fetch(session, {
    method: 'put',
    contentType: 'application/octet-stream',
    headers: { 'Content-Range': 'bytes ' + start + '-' + end + '/' + total },
    payload: bytes,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code === 308) {
    const range = res.getHeaders().Range || res.getHeaders().range || '';
    const m = range.match(/-(\d+)$/);
    return { ok: true, next: m ? Number(m[1]) + 1 : 0 };
  }
  if (code === 200 || code === 201) {
    const f = JSON.parse(res.getContentText());
    return { ok: true, done: true, id: f.id };
  }
  return { ok: false, error: 'Drive upload failed (' + code + ')' };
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
    if (p.videoId && /^[\w-]{10,}$/.test(String(p.videoId))) {
      video = 'https://drive.google.com/file/d/' + p.videoId + '/view';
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
  Logger.log('Video folder: https://drive.google.com/drive/folders/' + folderId_());
  MailApp.sendEmail(NOTIFY, SUBJECT + ' (test)', 'Test from the Golden Hour Club video-profile script.');
}
