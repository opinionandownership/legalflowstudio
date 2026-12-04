/**
 * Legal Flow Studio – shared server
 *
 * The Google Drive folder "Legal Flow Studio – Shared Files" holds only:
 *   <matter> - Uploaded sheet (<id>).docx   the queries sheet uploaded on the website
 *   <matter> - Flow of Title (<id>).docx    the finished Word file
 *   Legal Flow Studio – Index               a spreadsheet with one row for every upload, with links to both files
 * The website's working data for each flow (list of documents, paragraphs, highlights) is kept in a hidden
 * tab of the same spreadsheet, so no data or code files are stored in the folder.
 *
 * Deploy as a web app:  Execute as: Me   ·   Who has access: Anyone
 * Anyone who has the website link can list, open, save and delete flows.
 */

const FOLDER_NAME = 'Legal Flow Studio – Shared Files';
const SHEET_NAME = 'Legal Flow Studio – Index';
const DATA_TAB = 'data (used by the website – do not edit)';
const HEAD = ['Flow ID', 'Matter / Borrower', 'Uploaded file name', 'Property (village, taluk, district)', 'Survey / search words',
              'Paragraphs', 'Uploaded on', 'Last updated', 'Uploaded sheet (link)', 'Generated Word file (link)', 'Status'];
const CHUNK = 40000;           // characters per cell (a cell holds up to 50,000)
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

// ---------- Drive folder and spreadsheet ----------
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

function book_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  let ss = null;
  if (id) {
    try { if (!DriveApp.getFileById(id).isTrashed()) ss = SpreadsheetApp.openById(id); } catch (e) {}
  }
  if (!ss) {
    const folder = folder_();
    const it = folder.getFilesByName(SHEET_NAME);
    if (it.hasNext()) ss = SpreadsheetApp.openById(it.next().getId());
    else {
      ss = SpreadsheetApp.create(SHEET_NAME);
      DriveApp.getFileById(ss.getId()).moveTo(folder);
    }
    props.setProperty('SHEET_ID', ss.getId());
  }
  const idx = ss.getSheets()[0];
  if (idx.getLastRow() === 0) {
    idx.setName('Index');
    idx.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#f1efe8');
    idx.setFrozenRows(1);
    [[2, 260], [3, 220], [4, 260], [5, 300], [9, 180], [10, 200]].forEach(function (w) { idx.setColumnWidth(w[0], w[1]); });
  } else if (idx.getRange(1, 11).getValue() !== 'Status') {
    idx.getRange(1, 11).setValue('Status').setFontWeight('bold').setBackground('#f1efe8');
  }
  let data = ss.getSheetByName(DATA_TAB);
  if (!data) {
    data = ss.insertSheet(DATA_TAB);
    data.getRange(1, 1, 1, 3).setValues([['Flow ID', 'Summary', 'Flow (continues across columns)']]);
    data.hideSheet();
  }
  return { ss: ss, idx: idx, data: data };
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

function safeName_(s) {
  return String(s || 'Untitled').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || 'Untitled';
}

function findTagged_(folder, id, kind) {           // kind: 'Flow of Title' or 'Uploaded sheet'
  const tag = kind + ' (' + id + ').docx';
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed() && f.getName().slice(-tag.length) === tag) return f;
  }
  return null;
}

function rowOf_(sh, id) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function txt_(s) { s = String(s == null ? '' : s); return s ? "'" + s : ''; }   // stored exactly as typed, never read as a number or formula

function fmtDate_(ms) {
  return ms ? Utilities.formatDate(new Date(Number(ms)), 'Asia/Kolkata', 'dd.MM.yyyy HH:mm') : '';
}
function link_(url, label) {
  return url ? '=HYPERLINK("' + url + '","' + label + '")' : '';
}

// ---------- the flow data, in the hidden tab ----------
function dataPut_(b, id, meta, rec) {
  const text = JSON.stringify(rec);
  const cells = [txt_(id), txt_(JSON.stringify(meta))];
  for (let i = 0; i < text.length; i += CHUNK) cells.push("'" + text.slice(i, i + CHUNK));   // leading ' keeps it as plain text
  const sh = b.data;
  if (sh.getMaxColumns() < cells.length) sh.insertColumnsAfter(sh.getMaxColumns(), cells.length - sh.getMaxColumns());
  let r = rowOf_(sh, id);
  if (!r) { r = sh.getLastRow() + 1; }
  else { const w = sh.getLastColumn(); if (w > 0) sh.getRange(r, 1, 1, w).clearContent(); }
  sh.getRange(r, 1, 1, cells.length).setValues([cells]);
}

function dataGet_(b, id) {
  const r = rowOf_(b.data, id);
  if (!r) return null;
  const w = b.data.getLastColumn();
  const v = b.data.getRange(r, 1, 1, w).getValues()[0];
  let text = '';
  for (let i = 2; i < v.length; i++) if (v[i] !== '') text += String(v[i]);
  return text ? JSON.parse(text) : null;
}

function dataDel_(b, id) {
  const r = rowOf_(b.data, id);
  if (r) b.data.deleteRow(r);
}

function dataList_(b) {
  const sh = b.data, n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 2).getValues().map(function (v) {
    let meta = {};
    try { meta = JSON.parse(v[1] || '{}'); } catch (e) {}
    meta.id = String(v[0]);
    return meta;
  }).filter(function (m) { return m.id; });
}

// ---------- the visible index: one row for every upload, kept even after a flow is deleted ----------
function indexPut_(b, id, meta, status) {
  const row = [txt_(id), txt_(meta.matter), txt_(meta.srcName), txt_(meta.address), txt_(meta.keywords), meta.count || 0,
               fmtDate_(meta.createdAt), fmtDate_(meta.updatedAt),
               link_(meta.srcUrl, 'Open uploaded sheet'), link_(meta.wordUrl, 'Open Word file'), status || 'Active'];
  const r = rowOf_(b.idx, id);
  if (r) b.idx.getRange(r, 1, 1, row.length).setValues([row]);
  else { b.idx.insertRowBefore(2); b.idx.getRange(2, 1, 1, row.length).setValues([row]); }
}

function indexStatus_(b, id, status) {
  const r = rowOf_(b.idx, id);
  if (r) b.idx.getRange(r, 11).setValue(status);
}

// ---------- moves flows saved by the earlier version (<id>.flow.json files) out of the folder ----------
function migrate_(b) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIGRATED_V2')) return;
  const folder = folder_();
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    const name = f.getName();
    if (f.isTrashed() || name.slice(-10) !== '.flow.json') continue;
    const id = name.slice(0, -10);
    try {
      const rec = JSON.parse(f.getBlob().getDataAsString('UTF-8'));
      let meta = {};
      try { meta = JSON.parse(f.getDescription() || '{}'); } catch (e) {}
      const src = findTagged_(folder, id, 'Uploaded sheet');
      if (!src && rec.src) {
        const s = folder.createFile(Utilities.newBlob(Utilities.base64Decode(rec.src), DOCX,
          safeName_(rec.matter || rec.srcName) + ' - Uploaded sheet (' + id + ').docx'));
        meta.srcUrl = s.getUrl();
      } else if (src) meta.srcUrl = src.getUrl();
      const w = findTagged_(folder, id, 'Flow of Title');
      if (w) meta.wordUrl = w.getUrl();
      delete rec.src;
      ['matter', 'srcName', 'address', 'count', 'createdAt', 'updatedAt'].forEach(function (k) { if (meta[k] == null) meta[k] = rec[k]; });
      dataPut_(b, id, meta, rec);
      indexPut_(b, id, meta, 'Active');
      f.setTrashed(true);
    } catch (e) {}
  }
  props.setProperty('MIGRATED_V2', '1');
}

function open_() {
  const b = book_();
  migrate_(b);
  return b;
}

// Run this once from the editor (select rebuildIndex, click Run) to rebuild the visible index from the saved flows.
// Rows of deleted flows are kept, marked "Deleted".
function rebuildIndex() {
  const b = open_();
  dataList_(b).forEach(function (m) { indexPut_(b, m.id, m, 'Active'); });
}

// GET ?action=ping            → { ok, folder, sheetUrl }
// GET ?action=list            → { ok, items: [ {id, matter, srcName, address, keywords, count, createdAt, updatedAt, wordUrl, srcUrl} ], sheetUrl }
// GET ?action=get&id=<id>     → { ok, record }   (with the uploaded sheet attached)
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = p.action || 'list';
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let b;
    try { b = open_(); } finally { lock.releaseLock(); }
    if (action === 'ping') return json_({ ok: true, folder: folder_().getUrl(), sheetUrl: b.ss.getUrl() });
    if (action === 'list') {
      const items = dataList_(b);
      items.sort(function (x, y) { return (y.updatedAt || 0) - (x.updatedAt || 0); });
      return json_({ ok: true, items: items, sheetUrl: b.ss.getUrl() });
    }
    if (action === 'get') {
      const id = cleanId_(p.id);
      const rec = dataGet_(b, id);
      if (!rec) return json_({ ok: false, error: 'not_found' });
      const s = findTagged_(folder_(), id, 'Uploaded sheet');
      if (s && s.getSize() < 5000000) rec.src = Utilities.base64Encode(s.getBlob().getBytes());
      return json_({ ok: true, record: rec });
    }
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// POST {action:"save", id, record, word, wordName, keywords}   → { ok, wordUrl, srcUrl, sheetUrl }
// POST {action:"delete", id}                                   → { ok }
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const b = open_();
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
      const base = safeName_(body.wordName || rec.matter || rec.srcName);

      // the uploaded sheet, as its own Word file (replaced only if a different sheet is sent)
      let srcFile = findTagged_(folder, id, 'Uploaded sheet');
      if (rec.src) {
        const bytes = Utilities.base64Decode(rec.src);
        if (!srcFile || srcFile.getSize() !== bytes.length) {
          if (srcFile) srcFile.setTrashed(true);
          srcFile = folder.createFile(Utilities.newBlob(bytes, DOCX, base + ' - Uploaded sheet (' + id + ').docx'));
        }
      }
      meta.srcUrl = srcFile ? srcFile.getUrl() : '';

      // the finished Word file, replaced on every save
      let wordFile = findTagged_(folder, id, 'Flow of Title');
      if (body.word) {
        if (wordFile) wordFile.setTrashed(true);
        wordFile = folder.createFile(Utilities.newBlob(Utilities.base64Decode(body.word), DOCX,
          base + ' - Flow of Title (' + id + ').docx'));
      }
      meta.wordUrl = wordFile ? wordFile.getUrl() : '';

      delete rec.src;                                     // the sheet itself is the Drive file above
      dataPut_(b, id, meta, rec);
      indexPut_(b, id, meta, 'Active');
      return json_({ ok: true, wordUrl: meta.wordUrl, srcUrl: meta.srcUrl, sheetUrl: b.ss.getUrl() });
    }

    if (body.action === 'delete') {
      const w = findTagged_(folder, id, 'Flow of Title');
      if (w) w.setTrashed(true);
      const s = findTagged_(folder, id, 'Uploaded sheet');
      if (s) s.setTrashed(true);
      dataDel_(b, id);
      indexStatus_(b, id, 'Deleted');                    // the row stays in the index as a record of the upload
      return json_({ ok: true });
    }

    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
