/**
 * Legal Flow Studio – shared server
 *
 * Keeps every flow made on the website in one Google Drive folder ("Legal Flow Studio – Shared Files")
 * in the Google account that deploys this script:
 *   <id>.flow.json                         the flow (list of documents, paragraphs, highlights) + the original sheet
 *   <matter> - Flow of Title (<id>).docx  the finished Word file, to open straight from Drive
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

// GET ?action=list            → { ok, items: [ {id, matter, srcName, address, count, createdAt, updatedAt, wordUrl} ] }
// GET ?action=get&id=<id>     → { ok, record }
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = p.action || 'list';
    const folder = folder_();
    if (action === 'list') {
      const items = [];
      const it = folder.getFiles();
      while (it.hasNext()) {
        const f = it.next();
        const name = f.getName();
        if (name.slice(-10) !== '.flow.json') continue;
        let meta = {};
        try { meta = JSON.parse(f.getDescription() || '{}'); } catch (err) {}
        meta.id = name.slice(0, -10);
        items.push(meta);
      }
      items.sort(function (a, b) { return (b.updatedAt || 0) - (a.updatedAt || 0); });
      return json_({ ok: true, items: items });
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
        count: Number(rec.count || 0),
        createdAt: Number(rec.createdAt || Date.now()),
        updatedAt: Number(rec.updatedAt || Date.now())
      };
      const name = id + '.flow.json';
      const text = JSON.stringify(rec);
      let f = findFile_(folder, name);
      if (f) f.setContent(text);
      else f = folder.createFile(name, text, 'application/json');

      // the finished Word file, replaced on every save
      let wordUrl = '';
      if (body.word) {
        const old = findWordFile_(folder, id);
        if (old) old.setTrashed(true);
        const wname = safeName_(body.wordName || rec.matter) + ' - Flow of Title (' + id + ').docx';
        const blob = Utilities.newBlob(Utilities.base64Decode(body.word),
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document', wname);
        const w = folder.createFile(blob);
        wordUrl = w.getUrl();
      } else {
        const w = findWordFile_(folder, id);
        if (w) wordUrl = w.getUrl();
      }
      meta.wordUrl = wordUrl;
      f.setDescription(JSON.stringify(meta).slice(0, 3900));
      return json_({ ok: true, wordUrl: wordUrl });
    }

    if (body.action === 'delete') {
      const f = findFile_(folder, id + '.flow.json');
      if (f) f.setTrashed(true);
      const w = findWordFile_(folder, id);
      if (w) w.setTrashed(true);
      return json_({ ok: true });
    }

    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
