/**
 * Local 2598 "Tell your story" recorder: upload backend.
 *
 * Runs as the Local's Google account. Visitors never sign in; each request
 * must carry the access code saved in Script Properties (key: ACCESS_CODE).
 * Videos go into a Drive folder (one subfolder per storyteller) and every
 * answer is logged as a row in a Google Sheet.
 *
 * Setup (one time): run setup() from the editor, then Deploy > New deployment >
 * Web app, Execute as: Me, Who has access: Anyone. Paste the /exec URL into
 * history/story/index.html (SCRIPT_URL).
 */

const MAX_BYTES = 2 * 1024 * 1024 * 1024; // 2 GB per answer
const FOLDER_NAME = 'Local 2598 Story Recorder';

function setup() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('FOLDER_ID');
  if (!folderId) {
    const folder = DriveApp.createFolder(FOLDER_NAME);
    folderId = folder.getId();
    props.setProperty('FOLDER_ID', folderId);
  }
  let sheetId = props.getProperty('SHEET_ID');
  if (!sheetId) {
    const ss = SpreadsheetApp.create('Local 2598 Story Recorder log');
    ss.getSheets()[0].appendRow(['Received', 'Submission', 'Name', 'Years of service', 'Email', 'Phone',
      'Permission to share', 'Question #', 'Question', 'Kind', 'File', 'Size (MB)']);
    DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(folderId));
    sheetId = ss.getId();
    props.setProperty('SHEET_ID', sheetId);
  }
  if (!props.getProperty('ACCESS_CODE')) props.setProperty('ACCESS_CODE', 'local2598');
  Logger.log('Folder: https://drive.google.com/drive/folders/' + folderId);
  Logger.log('Log sheet: https://docs.google.com/spreadsheets/d/' + sheetId);
  Logger.log('Access code: ' + props.getProperty('ACCESS_CODE') + ' (change it in Project Settings > Script properties)');
}

function doGet() {
  return json({ ok: true, service: 'Local 2598 story recorder' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const props = PropertiesService.getScriptProperties();
    if (!req.code || String(req.code).trim().toLowerCase() !== String(props.getProperty('ACCESS_CODE')).toLowerCase()) {
      return json({ ok: false, error: 'That link is missing its access code. Please use the link the Local sent you.' });
    }
    if (req.website) return json({ ok: true }); // honeypot
    switch (req.action) {
      case 'check': return json({ ok: true });
      case 'resume': return json(resume_(req, props));
      case 'start': return json(start_(req, props));
      case 'chunk': return json(chunk_(req));
      default: return json({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  }
}

function start_(req, props) {
  const size = Number(req.size);
  if (!(size > 0) || size > MAX_BYTES) throw new Error('That recording is too large to send. Please keep each answer under 2 GB.');
  const who = clean_(req.name) || 'Unnamed';
  const sub = clean_(req.submission).slice(0, 40) || Utilities.getUuid().slice(0, 8);
  const parent = DriveApp.getFolderById(props.getProperty('FOLDER_ID'));
  const ckey = contactKey_(req.email || req.phone);
  let folder = ckey ? folderForContact_(ckey, req.email || req.phone, props) : null;
  if (!folder) {
    const folderName = who + ' (' + sub + ')';
    const it = parent.getFoldersByName(folderName);
    if (it.hasNext()) folder = it.next();
    else {
      folder = parent.createFolder(folderName);
      folder.createFile('About ' + who + '.txt', infoText_(req), MimeType.PLAIN_TEXT);
    }
    if (ckey) props.setProperty(ckey, folder.getId());
  }
  const ext = String(req.ext || 'webm').replace(/[^a-z0-9]/gi, '').slice(0, 5) || 'webm';
  const qn = ('0' + (Number(req.qnum) || 0)).slice(-2);
  const fileName = qn + ' ' + clean_(req.qshort || 'Answer').slice(0, 60) + ' - ' + who + '.' + ext;
  const meta = { name: fileName, parents: [folder.getId()], mimeType: req.mime || 'video/webm',
    description: 'Question ' + qn + ': ' + String(req.question || '').slice(0, 900) };
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post', contentType: 'application/json; charset=UTF-8', payload: JSON.stringify(meta),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': meta.mimeType, 'X-Upload-Content-Length': String(size) },
    muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Drive did not accept the upload (' + res.getResponseCode() + ').');
  const location = res.getHeaders()['Location'] || res.getHeaders()['location'];
  const id = Utilities.getUuid();
  CacheService.getScriptCache().put('up_' + id, JSON.stringify({ location: location, size: size, row: {
    sub: sub, name: who, years: req.years || '', email: req.email || '', phone: req.phone || '', permission: req.permission ? 'Yes' : 'No',
    qnum: qn, question: req.question || '', kind: req.kind || '' } }), 21600);
  return { ok: true, id: id };
}

function chunk_(req) {
  const cache = CacheService.getScriptCache();
  const raw = cache.get('up_' + req.id);
  if (!raw) throw new Error('This upload timed out. Please try sending that answer again.');
  const up = JSON.parse(raw);
  const bytes = Utilities.base64Decode(req.data);
  const start = Number(req.offset), end = start + bytes.length - 1;
  const res = UrlFetchApp.fetch(up.location, { method: 'put', payload: bytes, contentType: 'application/octet-stream',
    headers: { 'Content-Range': 'bytes ' + start + '-' + end + '/' + up.size }, muteHttpExceptions: true });
  const code = res.getResponseCode();
  if (code === 308) return { ok: true, done: false };
  if (code === 200 || code === 201) {
    const file = JSON.parse(res.getContentText());
    const r = up.row;
    const sheet = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheets()[0];
    sheet.appendRow([new Date(), r.sub, r.name, r.years, r.email, r.phone, r.permission, r.qnum, r.question, r.kind,
      'https://drive.google.com/file/d/' + file.id + '/view', Math.round(up.size / 1048576 * 10) / 10]);
    cache.remove('up_' + req.id);
    return { ok: true, done: true };
  }
  throw new Error('Drive stopped the upload (' + code + '). Please try that answer again.');
}

// A returning storyteller is matched by the email or phone they typed.
function contactKey_(c) {
  c = String(c || '').trim().toLowerCase();
  if (!c) return '';
  if (c.indexOf('@') < 0) { c = c.replace(/\D/g, ''); if (c.length === 11 && c[0] === '1') c = c.slice(1); }
  if (c.length < 5) return '';
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, c);
  return 'C_' + d.slice(0, 12).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function folderForContact_(ckey, contact, props) {
  const id = props.getProperty(ckey);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  // Answers sent before this matching existed: find them through the log sheet.
  const rows = SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getSheets()[0].getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (contactKey_(rows[i][4]) === ckey || contactKey_(rows[i][5]) === ckey) {
      const it = DriveApp.getFolderById(props.getProperty('FOLDER_ID')).getFoldersByName(clean_(rows[i][2]) + ' (' + rows[i][1] + ')');
      if (it.hasNext()) { const f = it.next(); props.setProperty(ckey, f.getId()); return f; }
    }
  }
  return null;
}

function resume_(req, props) {
  const ckey = contactKey_(req.contact);
  const folder = ckey ? folderForContact_(ckey, req.contact, props) : null;
  if (!folder) return { ok: true, found: false, answered: [] };
  const done = {};
  const files = folder.getFiles();
  while (files.hasNext()) { const m = /^(\d\d) /.exec(files.next().getName()); if (m) done[Number(m[1])] = true; }
  return { ok: true, found: true, answered: Object.keys(done).map(Number).sort(function (a, b) { return a - b; }) };
}

function infoText_(req) {
  return ['Name: ' + (req.name || ''), 'Years of service: ' + (req.years || ''), 'Email: ' + (req.email || ''),
    'Phone: ' + (req.phone || ''), 'Permission for the Local to share: ' + (req.permission ? 'Yes' : 'No'),
    'Submitted: ' + new Date()].join('\n');
}

function clean_(s) { return String(s || '').replace(/[\\/:*?"<>|#%]/g, '').replace(/\s+/g, ' ').trim().slice(0, 80); }

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Keeps Drive scope in the token for the raw upload calls.
function scopeAnchor_() { DriveApp.getRootFolder(); }
