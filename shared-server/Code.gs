/**
 * Legal Flow Studio – shared server
 *
 * Keeps every flow made on the website in one Google Drive folder ("Legal Flow Studio – Shared Files")
 * in the Google account that deploys this script:
 *   <id>.flow.json                         the flow (list of documents, paragraphs, highlights) + the original sheet
 *   <matter> - Flow of Title (<id>).docx  the finished Word file, to open straight from Drive
 *   <matter> - Uploaded sheet (<id>).docx the queries sheet that was uploaded
 *   Legal Flow Studio – Index              a spreadsheet with one row per flow and links to both files
 *
 * Deploy as a web app:  Execute as: Me   ·   Who has access: Anyone
 * Anyone who has the website link can list, open, save and delete flows.
 */

const FOLDER_NAME = 'Legal Flow Studio – Shared Files';

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {}
  }
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const f = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// only letters, digits and - _ in ids, so an id can never reach outside the folder's own files
function cleanId_(id) {
  const v = String(id || '').replace(/[^A-Za-z0-9_-]/g, '');
  if (!v) throw new Error('Missing flow id');
  return v;
}

function findFile_(folder, name) {
  const it = folder.getFilesByName(name);
  return it.hasNext() ? it.next() : null;
}

function findWordFile_(folder, id) {
  const it = folder.getFiles();
  const tag = '(' + id + ').docx';
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().slice(-tag.length) === tag) return f;
  }
  return null;
}

function safeName_(s) {
  return String(s || 'Untitled').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || 'Untitled';
}


// ---------- index spreadsheet: one row per flow, with links to the uploaded sheet and the Word file ----------
const SHEET_NAME = 'Legal Flow Studio – Index';
const HEAD = ['Flow ID', 'Matter / Borrower', 'Uploaded file name', 'Property (village, taluk, district)', 'Survey / search words',
              'Paragraphs', 'Created', 'Last updated', 'Uploaded sheet (link)', 'Generated Word file (link)'];

function sheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) {
    try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return SpreadsheetApp.openById(id).getSheets()[0]; } catch (e) {}
  }
  const folder = folder_();
  const it = folder.getFilesByName(SHEET_NAME);
  let ss;
  if (it.hasNext()) ss = SpreadsheetApp.openById(it.next().getId());
  else {
    ss = SpreadsheetApp.create(SHEET_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(folder);
  }
  const sh = ss.getSheets()[0];
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#f1efe8');
    sh.setFrozenRows(1);
    sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 220); sh.setColumnWidth(4, 260); sh.setColumnWidth(5, 260);
    sh.setColumnWidth(9, 200); sh.setColumnWidth(10, 220);
  }
  props.setProperty('SHEET_ID', ss.getId());
  return sh;
}

function sheetUrl_() { try { return sheet_().getParent().getUrl(); } catch (e) { return ''; } }

function fmtDate_(ms) {
  return ms ? Utilities.formatDate(new Date(Number(ms)), 'Asia/Kolkata', 'dd.MM.yyyy HH:mm') : '';
}
function link_(url, label) {
  return url ? '=HYPERLINK("' + url + '","' + String(label).replace(/"/g, "'") + '")' : '';
}

function indexRow_(sh, id) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function indexPut_(id, meta) {
  const sh = sheet_();
  const row = [id, meta.matter || '', meta.srcName || '', meta.address || '', meta.keywords || '', meta.count || 0,
               fmtDate_(meta.createdAt), fmtDate_(meta.updatedAt),
               link_(meta.srcUrl, 'Open uploaded sheet'), link_(meta.wordUrl, 'Open Word file')];
  const r = indexRow_(sh, id);
  if (r) sh.getRange(r, 1, 1, row.length).setValues([row]);
  else sh.insertRowBefore(2), sh.getRange(2, 1, 1, row.length).setValues([row]);
}

function indexDel_(id) {
  const sh = sheet_();
  const r = indexRow_(sh, id);
  if (r) sh.deleteRow(r);
}

function findTagged_(folder, id, kind) {           // kind: 'Flow of Title' or 'Uploaded sheet'
  const it = folder.getFiles();
  const tag = kind + ' (' + id + ').docx';
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed() && f.getName().slice(-tag.length) === tag) return f;
  }
  return null;
}

// Run this once from the editor (select rebuildIndex, click Run) to rebuild the spreadsheet from the saved flows.
function rebuildIndex() {
  const folder = folder_();
  const sh = sheet_();
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    const name = f.getName();
    if (name.slice(-10) !== '.flow.json' || f.isTrashed()) continue;
    let meta = {};
    try { meta = JSON.parse(f.getDescription() || '{}'); } catch (err) {}
    indexPut_(name.slice(0, -10), meta);
  }
}

// GET ?action=list            → { ok, items: [ {id, matter, srcName, address, count, createdAt, updatedAt, wordUrl} ] }
// GET ?action=get&id=<id>     → { ok, record }
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = p.action || 'list';
    if (action === 'ping') return json_({ ok: true, folder: folder_().getUrl(), sheetUrl: sheetUrl_() });
    const folder = folder_();
    if (action === 'list') {
      const items = [];
      const it = folder.getFiles();
      while (it.hasNext()) {
        const f = it.next();
        const name = f.getName();
        if (name.slice(-10) !== '.flow.json' || f.isTrashed()) continue;
        let meta = {};
        try { meta = JSON.parse(f.getDescription() || '{}'); } catch (err) {}
        meta.id = name.slice(0, -10);
        items.push(meta);
      }
      items.sort(function (a, b) { return (b.updatedAt || 0) - (a.updatedAt || 0); });
      return json_({ ok: true, items: items, sheetUrl: sheetUrl_() });
    }
    if (action === 'get') {
      const id = cleanId_(p.id);
      const f = findFile_(folder, id + '.flow.json');
      if (!f) return json_({ ok: false, error: 'not_found' });
      return json_({ ok: true, record: JSON.parse(f.getBlob().getDataAsString('UTF-8')) });
    }
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// POST {action:"save", id, record, word, wordName}   → { ok, wordUrl }
// POST {action:"delete", id}                         → { ok }
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const folder = folder_();
    const id = cleanId_(body.id);

    if (body.action === 'save') {
      const rec = body.record || {};
      const meta = {
        matter: String(rec.matter || '').slice(0, 200),
        srcName: String(rec.srcName || '').slice(0, 200),
        address: String(rec.address || '').slice(0, 300),
        keywords: String(body.keywords || '').slice(0, 1500),
        count: Number(rec.count || 0),
        createdAt: Number(rec.createdAt || Date.now()),
        updatedAt: Number(rec.updatedAt || Date.now())
      };
      const name = id + '.flow.json';
      const text = JSON.stringify(rec);
      let f = findFile_(folder, name);
      if (f) f.setContent(text);
      else f = folder.createFile(Utilities.newBlob(text, 'application/json', name));

      const base = safeName_(body.wordName || rec.matter || rec.srcName);
      const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

      // the uploaded sheet, as its own Word file (kept once; replaced only if a different sheet is sent)
      let srcUrl = '';
      let srcFile = findTagged_(folder, id, 'Uploaded sheet');
      if (rec.src && (!srcFile || srcFile.getSize() !== Utilities.base64Decode(rec.src).length)) {
        if (srcFile) srcFile.setTrashed(true);
        srcFile = folder.createFile(Utilities.newBlob(Utilities.base64Decode(rec.src), DOCX,
          base + ' - Uploaded sheet (' + id + ').docx'));
      }
      if (srcFile) srcUrl = srcFile.getUrl();

      // the finished Word file, replaced on every save
      let wordUrl = '';
      if (body.word) {
        const old = findTagged_(folder, id, 'Flow of Title');
        if (old) old.setTrashed(true);
        const w = folder.createFile(Utilities.newBlob(Utilities.base64Decode(body.word), DOCX,
          base + ' - Flow of Title (' + id + ').docx'));
        wordUrl = w.getUrl();
      } else {
        const w = findTagged_(folder, id, 'Flow of Title');
        if (w) wordUrl = w.getUrl();
      }
      meta.wordUrl = wordUrl;
      meta.srcUrl = srcUrl;

      let desc = JSON.stringify(meta);
      if (desc.length > 3900) { meta.keywords = meta.keywords.slice(0, Math.max(0, meta.keywords.length - (desc.length - 3900) - 20)); desc = JSON.stringify(meta); }
      f.setDescription(desc);
      try { indexPut_(id, meta); } catch (e) {}
      return json_({ ok: true, wordUrl: wordUrl, srcUrl: srcUrl, sheetUrl: sheetUrl_() });
    }

    if (body.action === 'delete') {
      const f = findFile_(folder, id + '.flow.json');
      if (f) f.setTrashed(true);
      const w = findTagged_(folder, id, 'Flow of Title');
      if (w) w.setTrashed(true);
      const s = findTagged_(folder, id, 'Uploaded sheet');
      if (s) s.setTrashed(true);
      try { indexDel_(id); } catch (e) {}
      return json_({ ok: true });
    }

    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
