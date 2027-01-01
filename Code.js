// 1. Paste the ID of your main Drive folder (the last part of its URL)
const ROOT_ID = '11dfMOkPeRGXuBfCUpH6cBBoJHlr4gbkt';
const CHUNK = 5 * 1024 * 1024; // must match Index.html
// Keep this comment so Apps Script asks for write access: DriveApp.createFile()

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('File portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// All folders and files under the root
function getTree() {
  return walk_(DriveApp.getFolderById(ROOT_ID));
}

function details_(folderId) {
  const out = {};
  let pageToken;
  do {
    const res = Drive.Files.list({
      q: "'" + folderId + "' in parents and trashed = false",
      fields: 'nextPageToken, files(id,size,modifiedTime,properties,owners(emailAddress))',
      pageSize: 1000,
      pageToken: pageToken,
      supportsAllDrives: true,
      includeItemsFromAllDrives: true
    });
    (res.files || []).forEach(function (f) {
      const uploader = f.properties && f.properties.uploadedBy;
      const owner = f.owners && f.owners[0] && f.owners[0].emailAddress;
      out[f.id] = {
        size: f.size ? Number(f.size) : null,
        modified: f.modifiedTime,
        person: uploader || owner || 'Unknown',
        personLabel: uploader ? 'Uploaded by' : 'Owner'
      };
    });
    pageToken = res.nextPageToken;
  } while (pageToken);
  return out;
}

function walk_(folder) {
  const node = { id: folder.getId(), name: folder.getName(), files: [], folders: [] };
  const details = details_(node.id);
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    const file = { id: f.getId(), name: f.getName(), url: f.getUrl(), type: type_(f.getMimeType()) };
    Object.assign(file, details[f.getId()] || {});
    node.files.push(file);
  }
  const subs = folder.getFolders();
  while (subs.hasNext()) node.folders.push(walk_(subs.next()));
  return node;
}

function type_(m) {
  if (m === 'application/pdf') return 'pdf';
  if (m.startsWith('video/')) return 'video';
  if (m.startsWith('image/')) return 'photo';
  if (/word|google-apps\.document/.test(m)) return 'word';
  return 'other';
}

// Search inside documents (Drive indexes text in Word, PDF, Docs)
function searchContent(q) {
  const safe = String(q).replace(/\\/g, '\\\\').replace(/'/g, "\\'");
  const it = DriveApp.searchFiles("fullText contains '" + safe + "' and trashed = false");
  const ids = [];
  while (it.hasNext() && ids.length < 500) ids.push(it.next().getId());
  return ids; // the page only shows ids that are inside your root folder
}

function contains_(node, id) {
  return node.id === id || node.folders.some(s => contains_(s, id));
}

// Start a resumable upload (works for large videos)
function startUpload(name, mime, folderId) {
  if (!contains_(getTree(), folderId)) throw new Error('Folder not allowed');
  if (!/^(image|video)\/|pdf|word/.test(mime)) throw new Error('File type not allowed');
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': mime },
    payload: JSON.stringify({
      name: name,
      parents: [folderId],
      properties: { uploadedBy: Session.getEffectiveUser().getEmail() }
    })
  });
  const key = Utilities.getUuid();
  const h = res.getHeaders();
  CacheService.getUserCache().put(key, h.Location || h.location, 21600);
  return key;
}

function uploadChunk(key, base64, start, total) {
  const url = CacheService.getUserCache().get(key);
  if (!url) throw new Error('Upload expired, please try again');
  const bytes = Utilities.base64Decode(base64);
  const res = UrlFetchApp.fetch(url, {
    method: 'put',
    headers: { 'Content-Range': 'bytes ' + start + '-' + (start + bytes.length - 1) + '/' + total },
    payload: bytes,
    muteHttpExceptions: true,
    followRedirects: false
  });
  if (![200, 201, 308].includes(res.getResponseCode())) throw new Error(res.getContentText());
}