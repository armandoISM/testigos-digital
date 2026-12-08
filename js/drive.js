// Acceso a Google Drive (API REST v3).
import { CONFIG } from './config.js';
import { currentToken } from './auth.js';

export const FOLDER_MIME = 'application/vnd.google-apps.folder';
const FILE_FIELDS = 'id,name,mimeType,createdTime,modifiedTime,parents,size,trashed,imageMediaMetadata(width,height,rotation)';

export class DriveError extends Error {
  constructor(message, status) { super(message); this.status = status; }
}

function q(str) { return String(str).replace(/\\/g, '\\\\').replace(/'/g, "\\'"); }

async function request(url, { method = 'GET', headers = {}, body, auth = true, responseType = 'json' } = {}) {
  const h = Object.assign({}, headers);
  if (auth) {
    const t = currentToken();
    if (!t) throw new DriveError('Tu sesión de Google expiró. Vuelve a iniciar sesión.', 401);
    h.Authorization = 'Bearer ' + t;
  }
  let lastErr;
  for (let attempt = 0; attempt < 4; attempt++) {
    let res;
    try {
      res = await fetch(url, { method, headers: h, body, cache: 'no-store' });
    } catch (e) {
      lastErr = new DriveError('No hay conexión con Google Drive.', 0);
      await sleep(600 * (attempt + 1));
      continue;
    }
    if (res.status === 429 || res.status >= 500) {
      lastErr = new DriveError('Google Drive está ocupado (' + res.status + ').', res.status);
      await sleep(800 * (attempt + 1));
      continue;
    }
    if (!res.ok) {
      let msg = 'Error de Google Drive (' + res.status + ')';
      try { const j = await res.json(); if (j.error && j.error.message) msg += ': ' + j.error.message; } catch { /* sin cuerpo */ }
      throw new DriveError(msg, res.status);
    }
    if (res.status === 204) return null;
    if (responseType === 'blob') return res.blob();
    if (responseType === 'arraybuffer') return res.arrayBuffer();
    if (responseType === 'text') return res.text();
    return res.json();
  }
  throw lastErr;
}

function sleep(ms) { return new Promise((r) => setTimeout(r, ms)); }

function qs(params) {
  return Object.entries(params).filter(([, v]) => v !== undefined && v !== null && v !== '')
    .map(([k, v]) => encodeURIComponent(k) + '=' + encodeURIComponent(v)).join('&');
}

export async function about() {
  return request(CONFIG.DRIVE_API + '/about?' + qs({ fields: 'user(emailAddress,displayName)' }));
}

export async function getFile(id, fields = FILE_FIELDS) {
  return request(CONFIG.DRIVE_API + '/files/' + encodeURIComponent(id) + '?' + qs({ fields }));
}

/** Lista todos los archivos que cumplen la consulta (maneja paginación). */
export async function listQuery(query, fields = FILE_FIELDS) {
  const out = [];
  let pageToken;
  do {
    const r = await request(CONFIG.DRIVE_API + '/files?' + qs({
      q: query, fields: 'nextPageToken,files(' + fields + ')', pageSize: 1000, pageToken,
      supportsAllDrives: 'true', includeItemsFromAllDrives: 'true',
    }));
    out.push(...(r.files || []));
    pageToken = r.nextPageToken;
  } while (pageToken);
  return out;
}

/** Hijos (no borrados) de varias carpetas, en bloques para no exceder el largo de la consulta. */
export async function listChildren(folderIds, fields = FILE_FIELDS) {
  const ids = [...new Set(folderIds.filter(Boolean))];
  const out = [];
  for (let i = 0; i < ids.length; i += 40) {
    const chunk = ids.slice(i, i + 40);
    const parentsQ = chunk.map((id) => "'" + q(id) + "' in parents").join(' or ');
    out.push(...await listQuery('(' + parentsQ + ') and trashed = false', fields));
  }
  return out;
}

export async function findByName(name, parentId, mimeType) {
  let query = "name = '" + q(name) + "' and trashed = false";
  if (parentId) query += " and '" + q(parentId) + "' in parents";
  if (mimeType) query += " and mimeType = '" + q(mimeType) + "'";
  const r = await listQuery(query, 'id,name,mimeType,parents,createdTime');
  return r[0] || null;
}

export async function createFolder(name, parentId) {
  const body = { name, mimeType: FOLDER_MIME };
  if (parentId) body.parents = [parentId];
  return request(CONFIG.DRIVE_API + '/files?' + qs({ fields: 'id,name,parents', supportsAllDrives: 'true' }), {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
  });
}

export async function findOrCreateFolder(name, parentId) {
  const found = await findByName(name, parentId, FOLDER_MIME);
  if (found) return found;
  return createFolder(name, parentId);
}

/** role: 'reader' | 'writer'. Comparte con "cualquier persona con el vínculo". */
export async function shareAnyone(fileId, role) {
  return request(CONFIG.DRIVE_API + '/files/' + encodeURIComponent(fileId) + '/permissions?' + qs({ supportsAllDrives: 'true' }), {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ role, type: 'anyone', allowFileDiscovery: false }),
  });
}

function multipartBody(metadata, blob) {
  const boundary = 'testigos' + Math.random().toString(36).slice(2);
  const body = new Blob([
    '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n',
    JSON.stringify(metadata),
    '\r\n--' + boundary + '\r\nContent-Type: ' + (blob.type || 'application/octet-stream') + '\r\n\r\n',
    blob,
    '\r\n--' + boundary + '--',
  ]);
  return { body, contentType: 'multipart/related; boundary=' + boundary };
}

export async function uploadFile(name, parentId, blob, mimeType) {
  const meta = { name, parents: [parentId] };
  if (mimeType) meta.mimeType = mimeType;
  const typed = mimeType && blob.type !== mimeType ? new Blob([blob], { type: mimeType }) : blob;
  const { body, contentType } = multipartBody(meta, typed);
  return request(CONFIG.UPLOAD_API + '/files?' + qs({ uploadType: 'multipart', fields: 'id,name', supportsAllDrives: 'true' }), {
    method: 'POST', headers: { 'Content-Type': contentType }, body,
  });
}

export async function updateFileContent(fileId, blob, mimeType) {
  return request(CONFIG.UPLOAD_API + '/files/' + encodeURIComponent(fileId) + '?' + qs({ uploadType: 'media', fields: 'id,name,modifiedTime', supportsAllDrives: 'true' }), {
    method: 'PATCH', headers: { 'Content-Type': mimeType || blob.type || 'application/octet-stream' }, body: blob,
  });
}

export async function createJson(name, parentId, obj) {
  return uploadFile(name, parentId, new Blob([JSON.stringify(obj)], { type: 'application/json' }), 'application/json');
}

export async function updateJson(fileId, obj) {
  return updateFileContent(fileId, new Blob([JSON.stringify(obj)], { type: 'application/json' }), 'application/json');
}

export async function downloadJson(fileId) {
  const text = await request(CONFIG.DRIVE_API + '/files/' + encodeURIComponent(fileId) + '?alt=media', { responseType: 'text' });
  return JSON.parse(text);
}

export async function downloadBlob(fileId) {
  return request(CONFIG.DRIVE_API + '/files/' + encodeURIComponent(fileId) + '?alt=media', { responseType: 'blob' });
}

/** Lectura pública (sin iniciar sesión) de un archivo compartido con "cualquier persona con el vínculo". */
export async function downloadJsonPublic(fileId) {
  if (!CONFIG.API_KEY) throw new DriveError('Falta API_KEY en js/config.js.', 0);
  const text = await request(CONFIG.DRIVE_API + '/files/' + encodeURIComponent(fileId) + '?' + qs({ alt: 'media', key: CONFIG.API_KEY }), { auth: false, responseType: 'text' });
  return JSON.parse(text);
}

export async function moveFile(fileId, addParent, removeParent) {
  return request(CONFIG.DRIVE_API + '/files/' + encodeURIComponent(fileId) + '?' + qs({ addParents: addParent, removeParents: removeParent, fields: 'id,parents', supportsAllDrives: 'true' }), {
    method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: '{}',
  });
}

export async function renameFile(fileId, name) {
  return request(CONFIG.DRIVE_API + '/files/' + encodeURIComponent(fileId) + '?' + qs({ fields: 'id,name', supportsAllDrives: 'true' }), {
    method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name }),
  });
}

export function folderUrl(id) { return 'https://drive.google.com/drive/folders/' + id; }
export function fileUrl(id) { return 'https://drive.google.com/file/d/' + id + '/view'; }
export function thumbUrl(id, size = 480) { return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w' + size; }
