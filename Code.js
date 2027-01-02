// 1. Paste the ID of your main Drive folder (the last part of its URL)
const ROOT_ID = '11dfMOkPeRGXuBfCUpH6cBBoJHlr4gbkt';
const CHUNK = 5 * 1024 * 1024; // must match Index.html
// Keep this comment so Apps Script asks for write access: DriveApp.createFile()

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('File portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// All folders and files under the root (paginated Drive API v3, excludes trashed)
function getTree() {
  const root = getRootInfo_();
  return buildNode_(root.id, root.name, [], new Set());
}

function escapeQueryValue_(val) {
  return String(val || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

function getRootInfo_() {
  return Drive.Files.get(ROOT_ID, {
    fields: 'id, name, trashed',
    supportsAllDrives: true
  });
}

function listChildren_(folderId) {
  const items = [];
  let pageToken;
  do {
    const params = {
      q: "'" + escapeQueryValue_(folderId) + "' in parents and trashed = false",
      fields: 'nextPageToken, files(id, name, mimeType, webViewLink, webContentLink, size, modifiedTime, properties, owners(emailAddress), trashed)',
      pageSize: 1000,
      supportsAllDrives: true,
      includeItemsFromAllDrives: true
    };
    if (pageToken) params.pageToken = pageToken;
    const res = Drive.Files.list(params);
    if (res.files && res.files.length) {
      items.push.apply(items, res.files);
    }
    pageToken = res.nextPageToken;
  } while (pageToken);
  return items;
}

function compareByName_(a, b) {
  return String(a.name || '').localeCompare(String(b.name || ''), undefined, {
    numeric: true,
    sensitivity: 'base'
  });
}

function buildNode_(folderId, folderName, path, ancestors) {
  const node = { id: folderId, name: folderName, files: [], folders: [] };
  const nextAncestors = new Set(ancestors);
  nextAncestors.add(folderId);

  const items = listChildren_(folderId);
  const subfolders = [];
  const files = [];

  items.forEach(function (f) {
    if (!f || f.trashed) return;
    if (f.mimeType === 'application/vnd.google-apps.folder') {
      subfolders.push(f);
    } else {
      files.push(f);
    }
  });

  files.sort(compareByName_);
  subfolders.sort(compareByName_);

  files.forEach(function (f) {
    const uploader = f.properties && f.properties.uploadedBy;
    const owner = f.owners && f.owners[0] && f.owners[0].emailAddress;
    node.files.push({
      id: f.id,
      name: f.name,
      url: f.webViewLink || '',
      downloadUrl: f.webContentLink || '',
      mimeType: f.mimeType || '',
      type: type_(f.mimeType),
      size: f.size ? Number(f.size) : null,
      modified: f.modifiedTime || null,
      person: uploader || owner || 'Unknown',
      folderId: folderId,
      path: path.slice()
    });
  });

  subfolders.forEach(function (sf) {
    if (nextAncestors.has(sf.id)) return;
    const childPath = path.concat([{ id: sf.id, name: sf.name }]);
    node.folders.push(buildNode_(sf.id, sf.name, childPath, nextAncestors));
  });

  return node;
}

function type_(m) {
  m = m || '';
  if (m === 'application/pdf') return 'pdf';
  if (m.startsWith('video/')) return 'video';
  if (m.startsWith('image/')) return 'photo';
  if (/word|google-apps\.document/.test(m)) return 'word';
  return 'other';
}

// Search inside documents (Drive indexes text in Word, PDF, Docs)
function searchContent(q) {
  const safe = escapeQueryValue_(q);
  const it = DriveApp.searchFiles("fullText contains '" + safe + "' and trashed = false");
  const ids = [];
  while (it.hasNext() && ids.length < 500) ids.push(it.next().getId());
  return ids; // the page only shows ids that are inside your root folder
}

function folderExistsInRoot_(folderId) {
  const id = String(folderId || '').trim();
  if (!id) return false;
  if (id === ROOT_ID) return true;
  const seen = new Set([id]);
  let current = id;
  while (current) {
    let meta;
    try {
      meta = Drive.Files.get(current, {
        fields: 'id, mimeType, trashed, parents',
        supportsAllDrives: true
      });
    } catch (e) {
      return false;
    }
    if (!meta || meta.trashed || meta.mimeType !== 'application/vnd.google-apps.folder') return false;
    const parentId = meta.parents && meta.parents[0];
    if (!parentId) return false;
    if (parentId === ROOT_ID) return true;
    if (seen.has(parentId)) return false;
    seen.add(parentId);
    current = parentId;
  }
  return false;
}

// Live folder path for a file relative to ROOT_ID ([] means directly in root -> UI shows "temp. main")
function getFileLocation(fileId) {
  const id = String(fileId || '').trim();
  if (!id) throw new Error('File ID is required');
  const file = Drive.Files.get(id, {
    fields: 'id, name, trashed, parents',
    supportsAllDrives: true
  });
  if (!file || file.trashed) {
    return { found: false, trashed: true, inRoot: false, folderId: null, path: [] };
  }

  const segments = [];
  const seen = new Set([id]);
  let parentId = file.parents && file.parents[0];
  let reachedRoot = false;
  const immediateFolderId = parentId || null;

  while (parentId && !seen.has(parentId)) {
    seen.add(parentId);
    if (parentId === ROOT_ID) {
      reachedRoot = true;
      break;
    }
    let parent;
    try {
      parent = Drive.Files.get(parentId, {
        fields: 'id, name, trashed, parents',
        supportsAllDrives: true
      });
    } catch (e) {
      break;
    }
    if (!parent || parent.trashed) {
      return { found: false, trashed: true, inRoot: false, folderId: null, path: [] };
    }
    segments.push({ id: parent.id, name: parent.name });
    parentId = parent.parents && parent.parents[0];
  }

  segments.reverse();
  return {
    found: true,
    trashed: false,
    inRoot: reachedRoot,
    folderId: immediateFolderId,
    path: segments
  };
}

// Create a new folder inside the specified real Drive folder ID
function createFolder(name, parentId) {
  const cleanName = String(name || '').trim();
  if (!cleanName) throw new Error('Folder name is required');
  const targetId = String(parentId || '').trim();
  if (!targetId) throw new Error('Please select a destination folder');
  if (!folderExistsInRoot_(targetId)) throw new Error('Folder not found or not allowed');
  const created = Drive.Files.create(
    {
      name: cleanName,
      mimeType: 'application/vnd.google-apps.folder',
      parents: [targetId]
    },
    null,
    {
      fields: 'id, name, parents',
      supportsAllDrives: true
    }
  );
  return { id: created.id, name: created.name, parentId: targetId };
}

function renameFolder(folderId, name) {
  const id = String(folderId || '').trim();
  const cleanName = String(name || '').trim();
  if (!id) throw new Error('Folder ID is required');
  if (!cleanName) throw new Error('Folder name is required');
  if (id === ROOT_ID) throw new Error('The shared drive root cannot be renamed');
  if (!folderExistsInRoot_(id)) throw new Error('Folder not found or not allowed');

  const updated = Drive.Files.update(
    { name: cleanName },
    id,
    null,
    { fields: 'id, name, parents', supportsAllDrives: true }
  );
  return { id: updated.id, name: updated.name, parents: updated.parents || [] };
}

function getFileInRoot_(fileId) {
  const id = String(fileId || '').trim();
  if (!id) throw new Error('File ID is required');
  const file = Drive.Files.get(id, {
    fields: 'id, name, mimeType, trashed, parents',
    supportsAllDrives: true
  });
  if (!file || file.trashed || file.mimeType === 'application/vnd.google-apps.folder') {
    throw new Error('File not found or not allowed');
  }
  const location = getFileLocation(id);
  if (!location.found || !location.inRoot) throw new Error('File not found or not allowed');
  return file;
}

function renameFile(fileId, name) {
  const cleanName = String(name || '').trim();
  if (!cleanName) throw new Error('File name is required');
  const file = getFileInRoot_(fileId);
  const updated = Drive.Files.update(
    { name: cleanName },
    file.id,
    null,
    { fields: 'id, name, parents', supportsAllDrives: true }
  );
  return { id: updated.id, name: updated.name, parents: updated.parents || [] };
}

function moveFile(fileId, destinationFolderId) {
  const targetId = String(destinationFolderId || '').trim();
  if (!targetId || !folderExistsInRoot_(targetId)) throw new Error('Destination folder not found or not allowed');
  const file = getFileInRoot_(fileId);
  const oldParents = file.parents || [];
  if (oldParents.indexOf(targetId) !== -1) {
    return { id: file.id, name: file.name, parentId: targetId, moved: false };
  }
  if (!oldParents.length) throw new Error('File has no current parent folder');

  const updated = Drive.Files.update(
    {},
    file.id,
    null,
    {
      addParents: targetId,
      removeParents: oldParents.join(','),
      fields: 'id, name, parents',
      supportsAllDrives: true
    }
  );
  return { id: updated.id, name: updated.name, parentId: targetId, moved: true };
}

function downloadDriveBlob_(url, fileName) {
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  if (status < 200 || status >= 300) {
    throw new Error('Could not download "' + fileName + '": ' + response.getContentText());
  }
  return response.getBlob();
}

function exportFolderFile_(file) {
  const exportTypes = {
    'application/vnd.google-apps.document': {
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      extension: '.docx'
    },
    'application/vnd.google-apps.spreadsheet': {
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      extension: '.xlsx'
    },
    'application/vnd.google-apps.presentation': {
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      extension: '.pptx'
    },
    'application/vnd.google-apps.drawing': {
      mimeType: 'image/png',
      extension: '.png'
    }
  };
  const mimeType = file.mimeType || '';
  const exportType = exportTypes[mimeType];
  if (exportType) {
    return {
      blob: downloadDriveBlob_(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(file.id) +
          '/export?mimeType=' + encodeURIComponent(exportType.mimeType),
        file.name
      ),
      name: file.name + exportType.extension
    };
  }
  if (mimeType.indexOf('application/vnd.google-apps.') === 0) {
    throw new Error('Cannot include this Google file in the ZIP: ' + file.name);
  }
  return {
    blob: downloadDriveBlob_(
      'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(file.id) +
        '?alt=media&supportsAllDrives=true',
      file.name
    ),
    name: file.name
  };
}

function collectFolderBlobs_(folderId, folderPath, blobs) {
  let hasContent = false;
  listChildren_(folderId).forEach(function (item) {
    if (item.mimeType === 'application/vnd.google-apps.folder') {
      collectFolderBlobs_(item.id, folderPath + item.name + '/', blobs);
    } else {
      const exported = exportFolderFile_(item);
      exported.blob.setName(folderPath + exported.name);
      blobs.push(exported.blob);
    }
    hasContent = true;
  });
  if (!hasContent) {
    blobs.push(Utilities.newBlob('', 'application/octet-stream', folderPath));
  }
  return true;
}

function downloadFolderZip(folderId) {
  const id = String(folderId || '').trim();
  if (!id || !folderExistsInRoot_(id)) throw new Error('Folder not found or not allowed');
  const folder = Drive.Files.get(id, {
    fields: 'id, name, mimeType, trashed',
    supportsAllDrives: true
  });
  if (!folder || folder.trashed || folder.mimeType !== 'application/vnd.google-apps.folder') {
    throw new Error('Folder not found or not allowed');
  }
  const folderName = folder.name;
  const blobs = [];
  collectFolderBlobs_(id, folderName + '/', blobs);
  const zip = Utilities.zip(blobs, folderName + '.zip');
  return {
    name: folderName + '.zip',
    base64: Utilities.base64Encode(zip.getBytes())
  };
}

// Start a resumable upload (works for large videos)
function startUpload(name, mime, folderId) {
  const targetId = String(folderId || '').trim();
  if (!targetId || !folderExistsInRoot_(targetId)) throw new Error('Folder not allowed');
  if (!/^(image|video)\/|pdf|word/.test(mime)) throw new Error('File type not allowed');
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': mime },
    payload: JSON.stringify({
      name: name,
      parents: [targetId],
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
  const bytes = base64 ? Utilities.base64Decode(base64) : [];
  const range = total === 0
    ? 'bytes */0'
    : 'bytes ' + start + '-' + (start + bytes.length - 1) + '/' + total;
  const res = UrlFetchApp.fetch(url, {
    method: 'put',
    headers: { 'Content-Range': range },
    payload: bytes,
    muteHttpExceptions: true,
    followRedirects: false
  });
  if (![200, 201, 308].includes(res.getResponseCode())) throw new Error(res.getContentText());
}