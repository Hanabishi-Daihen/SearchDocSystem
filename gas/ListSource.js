/**
 * แหล่งเอกสารแบบ "ไฟล์รายการ" — ใช้เมื่อยังไม่มี App ใน Entra ID และรัน script บนเครื่องไม่ได้
 *
 *   SOURCE     ลิงก์โฟลเดอร์ OneDrive จากแถบที่อยู่ของ browser (มี id=/personal/.../Documents/โฟลเดอร์)
 *              ใช้สร้างลิงก์เปิดดู/ดาวน์โหลด เท่านั้น — ระบบไม่เรียก OneDrive
 *   FILE_LIST  ลิงก์ไฟล์รายการที่สร้างด้วย Excel → Data → Get Data → From SharePoint Folder (หรือ From Folder)
 *              — ไฟล์ .xlsx หรือ Google Sheet ใน Google Drive (เปิดด้วยสิทธิ์ของบัญชีที่ติดตั้ง Script)
 *              — หรือไฟล์ .xlsx ใน OneDrive ที่แชร์แบบ "Anyone with the link · Can view" (ดาวน์โหลดผ่านลิงก์ ไม่ต้อง login)
 *              ดู docs/FILE_LIST_SETUP.md
 *
 * คอลัมน์ที่อ่าน (ชื่อตาม Power Query): Name, Folder Path, Date modified, Extension (ไม่บังคับ), Size (ไม่บังคับ)
 * Folder Path เป็นได้ทั้ง URL ของ SharePoint หรือ path บนเครื่อง (C:\Users\...\OneDrive - ...\Public\3 CONTROL DRAWINGS\...)
 */

const LIST_COLUMNS = {
  name: ['name', 'ชื่อ'],
  folder: ['folder path', 'folderpath', 'path'],
  modified: ['date modified', 'modified', 'datemodified'],
  ext: ['extension'],
  size: ['size', 'attributes.size', 'length'],
};

/** ลิงก์โฟลเดอร์ OneDrive → { webUrl, serverPath, name } โดยไม่เรียก API */
function oneDriveFolderFromUrl_(input) {
  const s = String(input || '').trim();
  const host = (s.match(/^https?:\/\/([^/?#]+)/i) || [])[1];
  const idParam = s.match(/[?&]id=([^&#]+)/);
  let serverPath = '';
  if (host && idParam) {
    try { serverPath = decodeURIComponent(idParam[1].replace(/\+/g, ' ')); } catch (e) { serverPath = ''; }
  } else if (host && /\/(personal|sites|teams)\//i.test(s) && !/\/:[a-z]:\//i.test(s)) {
    try { serverPath = decodeURIComponent(s.replace(/^https?:\/\/[^/]+/i, '').replace(/[?#].*$/, '')); } catch (e) { serverPath = ''; }
  }
  serverPath = serverPath.replace(/\/+$/, '');
  if (!host || serverPath.charAt(0) !== '/') {
    throw new Error('ใช้ลิงก์โฟลเดอร์ OneDrive ที่มี id=/personal/... (คัดลอกจากแถบที่อยู่ของ browser ตอนเปิดโฟลเดอร์ หรือลิงก์ /:f:/r/...onedrive.aspx?id=...) ' +
      'ลิงก์แชร์แบบสั้น /:f:/g/... ใช้กับไฟล์รายการไม่ได้');
  }
  const segs = serverPath.split('/').filter(Boolean);
  return {
    webUrl: `https://${host}/` + segs.map(encodeURIComponent).join('/'),
    serverPath,
    name: segs[segs.length - 1] || '',
  };
}

/** ID ของไฟล์ใน Google Drive จากลิงก์ Google Sheet / ลิงก์ไฟล์ / ID ตรง ๆ */
function parseDriveFileId_(input) {
  const s = String(input || '').trim();
  const m = s.match(/\/(?:spreadsheets\/d|file\/d)\/([-\w]{10,})/) || s.match(/[?&]id=([-\w]{10,})/) || s.match(/^([-\w]{20,})$/);
  return m ? m[1] : '';
}

function describeListSource_() {
  const root = oneDriveFolderFromUrl_(props_().getProperty('SOURCE'));
  const listName = isOneDriveListLink_() ? downloadOneDriveList_().getName() : getListFileMeta_().name;
  return { kind: 'list', name: root.name, listName };
}

/** FILE_LIST เป็นลิงก์ไฟล์ใน OneDrive / SharePoint ไหม */
function isOneDriveListLink_() {
  return /^https:\/\/[^/]+\.sharepoint\.com\//i.test(String(props_().getProperty('FILE_LIST') || '').trim());
}

/**
 * ดาวน์โหลดไฟล์รายการจากลิงก์แชร์ OneDrive แบบ "Anyone with the link" (เติม download=1)
 * ลิงก์แบบ "People in <บริษัท>" ต้อง login → ได้หน้า HTML กลับมา จึงแจ้งให้เปลี่ยนชนิดลิงก์
 */
function downloadOneDriveList_() {
  const link = String(props_().getProperty('FILE_LIST') || '').trim().replace(/#.*$/, '');
  const url = /[?&]download=1\b/.test(link) ? link : link + (link.indexOf('?') < 0 ? '?' : '&') + 'download=1';
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  const headers = res.getHeaders() || {};
  const header = (name) => {
    const k = Object.keys(headers).find((h) => h.toLowerCase() === name);
    return k ? String(headers[k]) : '';
  };
  const type = header('content-type');
  if (res.getResponseCode() !== 200 || /text\/html/i.test(type)) {
    throw new Error(`ดาวน์โหลดไฟล์รายการจาก OneDrive ไม่ได้ (HTTP ${res.getResponseCode()}) — ลิงก์ไฟล์ Excel ต้องแชร์แบบ ` +
      '"Anyone with the link · Can view" (ระบบเปิดลิงก์โดยไม่ login) หรือย้ายไฟล์ไปไว้ใน Google Drive');
  }
  const disp = header('content-disposition');
  let name = 'file-list.xlsx';
  const m = disp.match(/filename\*=UTF-8''([^;]+)/i) || disp.match(/filename="?([^";]+)"?/i);
  if (m) { try { name = decodeURIComponent(m[1]); } catch (e) { name = m[1]; } }
  return res.getBlob().setName(name);
}

function getListFileMeta_() {
  const id = parseDriveFileId_(props_().getProperty('FILE_LIST'));
  if (!id) throw new Error('ลิงก์ไฟล์รายการไม่ถูกต้อง — ใส่ลิงก์ Google Sheet หรือไฟล์ .xlsx ใน Google Drive');
  try {
    return Drive.Files.get(id, { fields: 'id, name, mimeType, modifiedTime', supportsAllDrives: true });
  } catch (err) {
    throw new Error(`เปิดไฟล์รายการใน Google Drive ไม่ได้ — ตรวจว่าบัญชีที่ติดตั้ง Script เปิดไฟล์นี้ได้ (${err.message})`);
  }
}

/** อ่านทุกแถวของ sheet แรกที่มีคอลัมน์ Name + Folder Path (xlsx แปลงเป็น Google Sheet ชั่วคราวก่อน) */
function readListRows_() {
  const oneDrive = isOneDriveListLink_();
  const blob = oneDrive ? downloadOneDriveList_() : null;
  const meta = oneDrive ? { name: blob.getName() } : getListFileMeta_();
  let tmpId = '';
  let ss;
  if (oneDrive) { // แปลง xlsx ที่ดาวน์โหลดมาเป็น Google Sheet ชั่วคราว
    tmpId = Drive.Files.create({ name: '_tmp_file_list', mimeType: 'application/vnd.google-apps.spreadsheet',
      parents: [props_().getProperty('TMP_FOLDER_ID')].filter(Boolean) }, blob).id;
    ss = SpreadsheetApp.openById(tmpId);
  } else if (meta.mimeType === 'application/vnd.google-apps.spreadsheet') {
    ss = SpreadsheetApp.openById(meta.id);
  } else {
    const copy = Drive.Files.copy({ name: '_tmp_file_list', mimeType: 'application/vnd.google-apps.spreadsheet',
      parents: [props_().getProperty('TMP_FOLDER_ID')].filter(Boolean) }, meta.id, { supportsAllDrives: true });
    tmpId = copy.id;
    ss = SpreadsheetApp.openById(tmpId);
  }
  try {
    for (const sheet of ss.getSheets()) {
      const values = sheet.getDataRange().getValues();
      for (let h = 0; h < Math.min(values.length, 5); h++) {
        const col = listColumns_(values[h]);
        if (col.name >= 0 && col.folder >= 0) return { col, rows: values.slice(h + 1), fileName: meta.name };
      }
    }
  } finally {
    if (tmpId) { try { Drive.Files.remove(tmpId); } catch (e) { /* ลบไม่ได้ไม่เป็นไร อยู่ในโฟลเดอร์ tmp */ } }
  }
  throw new Error(`ไฟล์ "${meta.name}" ไม่มีคอลัมน์ Name และ Folder Path — สร้างไฟล์ตาม docs/FILE_LIST_SETUP.md`);
}

function listColumns_(header) {
  const norm = header.map((h) => String(h || '').trim().toLowerCase());
  const out = {};
  Object.keys(LIST_COLUMNS).forEach((k) => { out[k] = norm.findIndex((h) => LIST_COLUMNS[k].includes(h)); });
  return out;
}

/** path ของโฟลเดอร์ (URL หรือ path บนเครื่อง) → path ย่อยใต้โฟลเดอร์ต้นทาง หรือ null ถ้าอยู่นอกโฟลเดอร์ */
function relativeListPath_(folderPath, root) {
  let p = String(folderPath || '').trim().replace(/\\/g, '/');
  if (/^https?:\/\//i.test(p)) {
    p = p.replace(/^https?:\/\/[^/]+/i, '');
    try { p = decodeURIComponent(p); } catch (e) { /* ใช้ค่าเดิม */ }
  }
  const segs = p.split('/').filter(Boolean);
  const rootSegs = root.serverPath.split('/').filter(Boolean).map((s) => s.toLowerCase());
  const lower = segs.map((s) => s.toLowerCase());
  // 1) URL ของ SharePoint: ขึ้นต้นด้วย path ของโฟลเดอร์ต้นทาง
  if (rootSegs.length && rootSegs.every((s, i) => lower[i] === s)) return segs.slice(rootSegs.length).join('/');
  // 2) path บนเครื่อง (OneDrive sync): หาชื่อโฟลเดอร์ต้นทาง ตามด้วย path ย่อย
  const name = root.name.toLowerCase();
  const at = lower.indexOf(name);
  return at >= 0 ? segs.slice(at + 1).join('/') : null;
}

/** id คงที่ของไฟล์จาก path (2 × FNV-1a 32 บิต) — ไฟล์รายการไม่มี id ของ OneDrive */
function listFileId_(key) {
  let a = 0x811c9dc5, b = 0x01000193 ^ key.length;
  for (let i = 0; i < key.length; i++) {
    const c = key.charCodeAt(i);
    a = Math.imul(a ^ c, 0x01000193) >>> 0;
    b = Math.imul(b ^ c, 0x5bd1e995) >>> 0;
  }
  return 'L' + a.toString(16).padStart(8, '0') + b.toString(16).padStart(8, '0');
}

function listFromFileList_() {
  const root = oneDriveFolderFromUrl_(props_().getProperty('SOURCE'));
  props_().setProperty('SOURCE_NAME', root.name);
  props_().setProperty('SOURCE_WEB_URL', root.webUrl);
  const { col, rows } = readListRows_();
  const seen = new Set();
  const out = [];
  rows.forEach((r) => {
    const name = String(r[col.name] || '').trim();
    if (!name) return;
    const rel = relativeListPath_(r[col.folder], root);
    if (rel === null) return; // อยู่นอกโฟลเดอร์ต้นทาง
    const key = (rel ? rel + '/' : '') + name;
    if (seen.has(key.toLowerCase())) return;
    seen.add(key.toLowerCase());
    const m = col.modified >= 0 ? r[col.modified] : '';
    const modified = m instanceof Date ? m.toISOString() : (m && !isNaN(Date.parse(m)) ? new Date(m).toISOString() : '');
    const size = col.size >= 0 ? Number(r[col.size]) || 0 : 0;
    out.push({
      id: listFileId_(key.toLowerCase()),
      name,
      ext: extOf_(name),
      path: rel,
      size,
      modified,
      modifiedBy: '',
      webUrl: root.webUrl + '/' + key.split('/').map(encodeURIComponent).join('/'),
      changeKey: `${modified}|${size}`,
      nameOnly: true,
    });
  });
  return out;
}
