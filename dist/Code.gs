/**
 * SearchDocSystem — ไฟล์นี้สร้างจาก gas/*.js ด้วย `npm run build` ห้ามแก้ไขโดยตรง
 */

// ==================== Config.js ====================

/**
 * ค่าคงที่ โครงสร้างตาราง และค่าตั้งค่าของระบบ
 *
 * Script Properties (ตั้งผ่านเมนู "SearchDocSystem → 2. ตั้งค่า" ใน Google Sheet — ห้ามเขียนลงโค้ด):
 *   SOURCE             แหล่งเอกสาร (ดู Source.js):
 *                        ลิงก์โฟลเดอร์ Google Drive หรือ ID ของโฟลเดอร์ — ไม่ต้องใช้ค่าอื่นเพิ่ม
 *                        ลิงก์แชร์ OneDrive, URL จาก browser (id=/personal/...) หรือ อีเมลเจ้าของ:/path
 *                        — ต้องใช้ TENANT_ID, CLIENT_ID, CLIENT_SECRET ด้วย (Graph.js)
 *   FILE_LIST          (ไม่บังคับ) ไฟล์รายการ Excel/Google Sheet — ใช้แทน App ใน Entra ID (ListSource.js)
 *   TENANT_ID, CLIENT_ID, CLIENT_SECRET   App ใน Microsoft Entra ID (เฉพาะ OneDrive แบบดึงเอง)
 *   SITE_PASSWORD      (ไม่บังคับ) รหัสเข้าหน้าเว็บค้นหา — เว้นว่าง = ใครมีลิงก์เว็บก็ค้นได้
 *   SPREADSHEET_ID, DRIVE_ROOT_ID, TEXT_FOLDER_ID, INDEX_FOLDER_ID, TMP_FOLDER_ID,
 *   SOURCE_DRIVE_ID, SOURCE_ITEM_ID, SOURCE_NAME, SOURCE_WEB_URL, INDEX_MANIFEST, LAST_SYNC,
 *   ACK_SECRET (คีย์ลายเซ็นลิงก์รับทราบคำขอในอีเมล)  — ระบบตั้งให้เอง
 */

const APP_NAME = 'SearchDocSystem';
const MAX_RUNTIME_MS = 4 * 60 * 1000; // GAS ตัดที่ 6 นาที เผื่อเวลาสร้าง index และบันทึกข้อมูล
const MAX_ATTEMPTS = 3;

const SCHEMA = {
  Files: ['id', 'name', 'ext', 'path', 'server_url', 'web_url', 'size', 'modified_at', 'modified_by', 'change_key',
    'status', 'indexed_key', 'text_file_id', 'text_chars', 'attempts', 'last_error', 'first_seen_at', 'indexed_at'],
  Settings: ['key', 'value', 'description'],
  SearchLog: ['time', 'query', 'results'],
  Requests: ['id', 'created_at', 'kind', 'status', 'requester', 'department', 'contact', 'project', 'doc_type', 'rev',
    'urgency', 'need_by', 'detail', 'query', 'handled_by', 'reply', 'file_link', 'updated_at', 'assigned_to'],
  Logs: ['time', 'level', 'message'],
};

const DEFAULT_SETTINGS = [
  ['sync_interval_minutes', '30', 'รอบการ sync อัตโนมัติ (5, 10, 15 หรือ 30 นาที) — รันเมนู "ติดตั้ง / อัปเดตระบบ" ใหม่หลังแก้'],
  ['file_extensions', 'pdf,docx,doc,xlsx,xls,csv,pptx,ppt,txt,gdoc,gsheet,gslides',
    'นามสกุลที่แตกเนื้อหามาค้นหา (gdoc/gsheet/gslides = ไฟล์ Google) ไฟล์อื่นค้นได้จากชื่ออย่างเดียว'],
  ['ocr_language', 'th', 'ภาษาของ OCR สำหรับ PDF'],
  ['max_file_mb', '40', 'ไฟล์ใหญ่กว่านี้ (MB) ไม่แตกเนื้อหา ค้นได้จากชื่อเท่านั้น'],
  ['max_text_chars', '20000', 'จำนวนตัวอักษรของเนื้อหาต่อไฟล์ที่ใส่ใน search index'],
  ['site_title', 'SearchDocSystem', 'ชื่อที่แสดงบนหน้าเว็บค้นหา เช่น Control Drawings'],
  ['onedrive_share_link', '', 'ลิงก์แชร์ของโฟลเดอร์ (Anyone with the link · Can view) — หน้าเว็บเปิดลิงก์นี้ก่อนเปิดไฟล์แรก ผู้ใช้จึงไม่ต้อง login · เว้นว่าง = ใช้ลิงก์ในช่องแหล่งเอกสารถ้าเป็นลิงก์แชร์ (มี share= หรือ /:f:/)'],
  ['request_admins', '', 'อีเมล Admin ที่รับคำขอแบบ (คั่นด้วย ,) — ผู้ขอเลือกส่งถึงคนเดียวหรือทุกคน, Admin ได้อีเมลพร้อมปุ่มรับทราบ · เว้นว่าง = ไม่ส่งอีเมล'],
  ['hidden_folder_prefix', '_', 'โฟลเดอร์ที่ชื่อขึ้นต้นด้วยตัวนี้ (เช่น _DocPortal) ไม่แสดงในหน้าเว็บ — เว้นว่าง = แสดงทุกโฟลเดอร์'],
];

/** สถานะไฟล์ในตาราง Files */
const STATUS = {
  QUEUED: 'queued',    // รอแตกเนื้อหา
  INDEXED: 'indexed',  // แตกเนื้อหาแล้ว
  NAME_ONLY: 'name_only', // ค้นได้จากชื่อเท่านั้น (ชนิดไฟล์ไม่รองรับ / ใหญ่เกิน)
  ERROR: 'error',      // แตกเนื้อหาไม่สำเร็จครบ MAX_ATTEMPTS ครั้ง
  DELETED: 'deleted',  // ไม่พบใน OneDrive แล้ว
};

function props_() {
  return PropertiesService.getScriptProperties();
}

function getSpreadsheet_() {
  const id = props_().getProperty('SPREADSHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('ไม่พบ Google Sheet: เปิด Apps Script จากเมนู ส่วนขยาย → Apps Script ของ Sheet แล้วรัน "ติดตั้ง / อัปเดตระบบ"');
  return ss;
}

let settingsCache_ = null;

function getSettings_() {
  if (settingsCache_) return settingsCache_;
  const raw = {};
  DEFAULT_SETTINGS.forEach(([k, v]) => (raw[k] = v));
  const sheet = getSpreadsheet_().getSheetByName('Settings');
  if (sheet && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
      .forEach(([k, v]) => { if (k && String(v).trim()) raw[String(k).trim()] = String(v).trim(); });
  }
  const interval = Number(raw.sync_interval_minutes);
  settingsCache_ = {
    syncIntervalMinutes: [5, 10, 15, 30].includes(interval) ? interval : 30,
    fileExtensions: (raw.file_extensions === 'pdf,docx,doc,xlsx,xls,csv,pptx,ppt,txt' // ค่าเริ่มต้นรุ่นแรก → เพิ่มไฟล์ Google
      ? DEFAULT_SETTINGS[1][1] : raw.file_extensions).split(',').map((s) => s.trim().toLowerCase().replace(/^\./, '')).filter(Boolean),
    ocrLanguage: raw.ocr_language || 'th',
    maxFileBytes: (Number(raw.max_file_mb) || 40) * 1024 * 1024,
    maxTextChars: Number(raw.max_text_chars) || 20000,
    siteTitle: raw.site_title || APP_NAME,
    shareLink: raw.onedrive_share_link || '',
    hiddenFolderPrefix: raw.hidden_folder_prefix || '',
    requestAdmins: raw.request_admins || raw.request_notify_emails || '', // request_notify_emails = ชื่อเดิม
  };
  return settingsCache_;
}

function nowIso_() {
  return new Date().toISOString();
}

/**
 * ฟังก์ชันที่ชื่อไม่ลงท้ายด้วย _ ถูกเรียกจากหน้าเว็บผ่าน google.script.run ได้
 * ฟังก์ชันสำหรับผู้ดูแล (เมนูใน Sheet / editor) จึงต้องเรียก requireOwner_() ก่อนเสมอ
 */
function requireOwner_() {
  const active = Session.getActiveUser().getEmail();
  if (!active || active !== Session.getEffectiveUser().getEmail()) {
    throw new Error('ฟังก์ชันนี้ใช้ได้จากเมนูใน Google Sheet หรือ Apps Script editor เท่านั้น');
  }
}

/**
 * ทำให้ข้อความค้นหาง่าย: Unicode NFC, ตัวเล็ก, เลขไทย → อารบิก, ตัด zero-width, ยุบช่องว่าง
 * หน้าเว็บใช้ฟังก์ชันเดียวกันนี้ (ui/Index.html) — แก้ต้องแก้ทั้งสองที่
 */
function normalizeText_(s) {
  return String(s || '')
    .normalize('NFC')
    .toLowerCase()
    .replace(/[​-‍﻿]/g, '')
    .replace(/[๐-๙]/g, (d) => String(d.charCodeAt(0) - 0x0e50))
    .replace(/\s+/g, ' ')
    .trim();
}

// ==================== Repo.js ====================

/**
 * ห่อการอ่าน/เขียน Google Sheets: โหลดทั้งตารางครั้งเดียว แก้ใน memory แล้วเขียนกลับเป็นก้อน
 * ทุก cell เก็บเป็นข้อความ (number format '@') เพื่อไม่ให้ Sheets แปลงวันที่/ตัวเลขเอง
 */

class Table {
  constructor(ss, name) {
    this.name = name;
    this.sheet = ss.getSheetByName(name);
    if (!this.sheet) throw new Error(`ไม่พบ sheet "${name}" — รันเมนู "ติดตั้ง / อัปเดตระบบ" ก่อน`);
    this.headers = SCHEMA[name];
    const lastRow = this.sheet.getLastRow();
    const values = lastRow > 1 ? this.sheet.getRange(2, 1, lastRow - 1, this.headers.length).getValues() : [];
    this.rows = values
      .filter((r) => r.some((c) => c !== ''))
      .map((r) => {
        const o = {};
        this.headers.forEach((h, i) => (o[h] = cellToString_(r[i])));
        return o;
      });
    this.dirty = false;
    this.index_ = null;
  }

  get(id) {
    if (!this.index_) this.index_ = new Map(this.rows.map((r) => [r.id, r]));
    return this.index_.get(id) || null;
  }

  filter(fn) {
    return this.rows.filter(fn);
  }

  insert(obj) {
    const row = {};
    this.headers.forEach((h) => (row[h] = obj[h] === undefined || obj[h] === null ? '' : String(obj[h])));
    this.rows.push(row);
    if (this.index_ && row.id) this.index_.set(row.id, row);
    this.dirty = true;
    return row;
  }

  update(row, patch) {
    Object.keys(patch).forEach((k) => {
      if (!this.headers.includes(k)) throw new Error(`${this.name}: ไม่มีคอลัมน์ ${k}`);
      const v = patch[k] === undefined || patch[k] === null ? '' : String(patch[k]);
      if (row[k] !== v) {
        row[k] = v;
        this.dirty = true;
      }
    });
    return row;
  }

  save() {
    if (!this.dirty) return;
    const n = this.headers.length;
    const data = this.rows.map((r) => this.headers.map((h) => r[h]));
    const needed = data.length + 1;
    if (needed > this.sheet.getMaxRows()) this.sheet.insertRowsAfter(this.sheet.getMaxRows(), needed - this.sheet.getMaxRows());
    if (data.length) {
      const range = this.sheet.getRange(2, 1, data.length, n);
      range.setNumberFormat('@');
      range.setValues(data);
    }
    const lastRow = this.sheet.getLastRow();
    if (lastRow > needed) this.sheet.getRange(needed + 1, 1, lastRow - needed, n).clearContent();
    this.dirty = false;
  }
}

function cellToString_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString();
  return String(v);
}

// ---------- Logs ----------

const logBuffer_ = [];

function log_(level, message) {
  console.log(`[${level}] ${message}`);
  logBuffer_.push([nowIso_(), level, String(message).slice(0, 2000)]);
}

function flushLogs_() {
  if (!logBuffer_.length) return;
  const sheet = getSpreadsheet_().getSheetByName('Logs');
  if (!sheet) return;
  appendRows_(sheet, logBuffer_.splice(0), 2000);
}

/** เพิ่มแถวท้าย sheet แล้วตัดแถวเก่าให้เหลือไม่เกิน keep แถว */
function appendRows_(sheet, rows, keep) {
  const range = sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length);
  range.setNumberFormat('@');
  range.setValues(rows);
  const excess = sheet.getLastRow() - 1 - keep;
  if (excess > 0) sheet.deleteRows(2, excess);
}

// ==================== Source.js ====================

/**
 * แหล่งเอกสาร — ระบบดูจากค่า SOURCE เองว่าเป็นแบบไหน
 *   Google Drive : ลิงก์โฟลเดอร์ https://drive.google.com/drive/folders/<ID> หรือ ID ของโฟลเดอร์
 *                  อ่านด้วยสิทธิ์ของบัญชีที่ติดตั้ง Script ไม่ต้องใช้ App จาก IT
 *   OneDrive     : ลิงก์แชร์ OneDrive, URL จาก browser หรือ อีเมล:/path — ต้องมี App ใน Entra ID (Graph.js)
 *   ไฟล์รายการ   : SOURCE = ลิงก์โฟลเดอร์ OneDrive + FILE_LIST = ไฟล์ Excel/Google Sheet ใน Google Drive ที่มีรายการไฟล์
 *                  (สร้างด้วย Excel Power Query) — ไม่ต้องใช้ App จาก IT, ค้นได้จากชื่อไฟล์และโฟลเดอร์ (ListSource.js)
 *
 * ทุกแบบคืนรายการไฟล์ในรูปแบบเดียวกัน:
 *   { id, name, ext, path, size, modified, modifiedBy, webUrl, changeKey }
 */

const GOOGLE_NATIVE_EXT = {
  'application/vnd.google-apps.document': 'gdoc',
  'application/vnd.google-apps.spreadsheet': 'gsheet',
  'application/vnd.google-apps.presentation': 'gslides',
};
const GDRIVE_FIELDS = 'nextPageToken, files(id, name, mimeType, size, modifiedTime, md5Checksum, webViewLink, lastModifyingUser(displayName))';

function getSourceKind_() {
  const input = (props_().getProperty('SOURCE') || '').trim();
  if (parseDriveFolderId_(input)) return 'gdrive';
  return (props_().getProperty('FILE_LIST') || '').trim() ? 'list' : 'onedrive';
}

/** ID ของโฟลเดอร์ Google Drive จากลิงก์หรือ ID ตรง ๆ — ไม่ใช่ Google Drive คืน '' */
function parseDriveFolderId_(input) {
  const s = String(input || '').trim();
  let m = s.match(/^https:\/\/drive\.google\.com\/.*(?:\/folders\/|[?&]id=)([-\w]{10,})/);
  if (m) return m[1];
  m = s.match(/^[-\w]{20,}$/);
  return m ? m[0] : '';
}

function sourceLabel_(kind) {
  return kind === 'gdrive' ? 'Google Drive' : 'OneDrive';
}

/** แหล่งเอกสารนี้แตกเนื้อหาไฟล์ได้ไหม (ไฟล์รายการมีแค่ชื่อ/โฟลเดอร์ ระบบดาวน์โหลดไฟล์ไม่ได้) */
function sourceCanExtract_() {
  return getSourceKind_() !== 'list';
}

/** ข้อมูลโฟลเดอร์ต้นทาง { kind, name } — ตรวจว่าเปิดได้ */
function describeSource_() {
  const kind = getSourceKind_();
  if (kind === 'onedrive') return { kind, name: getSource_().name };
  if (kind === 'list') return describeListSource_();
  const id = parseDriveFolderId_(props_().getProperty('SOURCE'));
  let folder;
  try {
    folder = Drive.Files.get(id, { fields: 'id, name, mimeType', supportsAllDrives: true });
  } catch (err) {
    throw new Error(`เปิดโฟลเดอร์ Google Drive ไม่ได้ — ตรวจว่าบัญชีที่ติดตั้ง Script มีสิทธิ์ดูโฟลเดอร์นี้ (${err.message})`);
  }
  if (folder.mimeType !== 'application/vnd.google-apps.folder') throw new Error(`"${folder.name}" ไม่ใช่โฟลเดอร์`);
  props_().setProperty('SOURCE_NAME', folder.name);
  return { kind, name: folder.name };
}

function listSource_() {
  const kind = getSourceKind_();
  if (kind === 'gdrive') return listDriveFolder_();
  return kind === 'list' ? listFromFileList_() : listOneDrive_();
}

/** แตกข้อความของไฟล์ในแหล่งเอกสาร */
function extractFromSource_(row) {
  if (getSourceKind_() === 'gdrive') {
    if (['gdoc', 'gsheet', 'gslides'].includes(row.ext)) return readGoogleFile_(row.id, row.ext);
    return extractText_(DriveApp.getFileById(row.id).getBlob(), row.ext);
  }
  const source = getSource_();
  return extractText_(downloadItem_(source.driveId, row.id), row.ext);
}

// ---------- Google Drive ----------

function listDriveFolder_() {
  const rootId = parseDriveFolderId_(props_().getProperty('SOURCE'));
  const ownFolder = props_().getProperty('DRIVE_ROOT_ID'); // โฟลเดอร์ของระบบเอง ห้ามนำมา index
  try { // ชื่อโฟลเดอร์ต้นทางสำหรับแสดงบนหน้าเว็บ
    props_().setProperty('SOURCE_NAME', Drive.Files.get(rootId, { fields: 'name', supportsAllDrives: true }).name || '');
  } catch (e) { /* ไม่สำคัญ — รายการไฟล์ด้านล่างจะแจ้ง error จริงถ้าเปิดโฟลเดอร์ไม่ได้ */ }
  const out = [];
  const queue = [{ id: rootId, path: '' }];
  let folders = 0;
  while (queue.length) {
    const { id, path } = queue.shift();
    if (id === ownFolder) continue;
    if (++folders > 5000) throw new Error('โฟลเดอร์ย่อยมากเกิน 5,000 โฟลเดอร์');
    let pageToken;
    do {
      const page = Drive.Files.list({
        q: `'${id}' in parents and trashed = false`,
        fields: GDRIVE_FIELDS,
        pageSize: 1000,
        pageToken,
        supportsAllDrives: true,
        includeItemsFromAllDrives: true,
      });
      (page.files || []).forEach((f) => {
        if (f.mimeType === 'application/vnd.google-apps.folder') {
          queue.push({ id: f.id, path: path ? `${path}/${f.name}` : f.name });
          return;
        }
        if (f.mimeType === 'application/vnd.google-apps.shortcut') return; // ข้าม shortcut กันไฟล์ซ้ำ
        const native = GOOGLE_NATIVE_EXT[f.mimeType];
        out.push({
          id: f.id,
          name: f.name,
          ext: native || extOf_(f.name),
          path,
          size: Number(f.size) || 0,
          modified: f.modifiedTime || '',
          modifiedBy: (f.lastModifyingUser && f.lastModifyingUser.displayName) || '',
          webUrl: f.webViewLink || `https://drive.google.com/file/d/${f.id}/view`,
          changeKey: f.md5Checksum || f.modifiedTime || '',
        });
      });
      pageToken = page.nextPageToken;
    } while (pageToken);
  }
  return out;
}

/** อ่านข้อความจาก Google Docs / Sheets / Slides โดยตรง ไม่ต้องแปลงไฟล์ */
function readGoogleFile_(id, ext) {
  if (ext === 'gdoc') return DocumentApp.openById(id).getBody().getText();
  if (ext === 'gsheet') return sheetText_(SpreadsheetApp.openById(id));
  return slidesText_(SlidesApp.openById(id));
}

// ---------- OneDrive (Graph) ----------

function listOneDrive_() {
  return listAllFiles_(getSource_()).map(({ item, path }) => ({
    id: item.id,
    name: item.name,
    ext: extOf_(item.name),
    path,
    size: Number(item.size) || 0,
    modified: (item.fileSystemInfo && item.fileSystemInfo.lastModifiedDateTime) || '',
    modifiedBy: (item.lastModifiedBy && item.lastModifiedBy.user && item.lastModifiedBy.user.displayName) || '',
    webUrl: item.webUrl || '',
    changeKey: item.cTag || item.eTag || `${item.fileSystemInfo && item.fileSystemInfo.lastModifiedDateTime}|${item.size}`,
  }));
}

function extOf_(name) {
  return (String(name).match(/\.([A-Za-z0-9]{1,6})$/) || ['', ''])[1].toLowerCase();
}

// ==================== ListSource.js ====================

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
 * ดาวน์โหลดไฟล์รายการจากลิงก์แชร์ OneDrive แบบ "Anyone with the link"
 * SharePoint ส่งต่อ (redirect) หลายชั้นและแนบ cookie สิทธิ์ผู้เยี่ยมชมไว้ — UrlFetchApp ไม่ส่ง cookie ต่อให้เอง
 * จึงตาม redirect ด้วยตัวเองพร้อม cookie และลอง 2 รูปแบบ: <ลิงก์>?download=1 และ /_layouts/15/download.aspx?share=<token>
 */
function downloadOneDriveList_() {
  const link = String(props_().getProperty('FILE_LIST') || '').trim().replace(/#.*$/, '');
  const base = link.replace(/[?].*$/, '');
  const urls = [base + '?download=1'];
  const m = base.match(/^(https:\/\/[^/]+)\/:[a-z]:\/[a-z]\/((?:personal|sites|teams)\/[^/]+)\/([^/?#]+)$/i);
  if (m) urls.push(`${m[1]}/${m[2]}/_layouts/15/download.aspx?share=${m[3]}`);
  let fail;
  for (const url of urls) {
    const r = fetchFollowingCookies_(url);
    if (r.code === 200 && !/text\/html/i.test(r.headers['content-type'] || '')) {
      const disp = r.headers['content-disposition'] || '';
      let name = 'file-list.xlsx';
      const n = disp.match(/filename\*=UTF-8''([^;]+)/i) || disp.match(/filename="?([^";]+)"?/i);
      if (n) { try { name = decodeURIComponent(n[1]); } catch (e) { name = n[1]; } }
      return r.res.getBlob().setName(name);
    }
    if (!fail) fail = r;
  }
  const body = fail.res.getContentText ? String(fail.res.getContentText()).slice(0, 20000) : '';
  const needLogin = /login\.microsoftonline\.com|login\.live\.com/i.test(fail.url + ' ' + body);
  const title = (body.match(/<title[^>]*>([^<]*)<\/title>/i) || [])[1] || '';
  throw new Error(needLogin
    ? 'ลิงก์ไฟล์ Excel ต้อง login จึงจะเปิดได้ — เปลี่ยนการแชร์ไฟล์นี้เป็น "Anyone with the link · Can view" ' +
      '(ตรวจได้โดยเปิดลิงก์ในหน้าต่าง Incognito ต้องไม่ถูกถามให้ login) หรือย้ายไฟล์ไปไว้ใน Google Drive'
    : `ดาวน์โหลดไฟล์รายการจาก OneDrive ไม่ได้ — ได้หน้าเว็บแทนไฟล์ (HTTP ${fail.code}, ${fail.url.replace(/[?].*$/, '')}` +
      `${title ? ', "' + title.trim() + '"' : ''}) · ตรวจว่าลิงก์เป็น "Anyone with the link · Can view" หรือย้ายไฟล์ไปไว้ใน Google Drive`);
}

/** GET ที่ตาม redirect เองพร้อมส่ง cookie ที่ได้รับต่อไปทุกชั้น → { res, code, headers (ตัวเล็ก), url } */
function fetchFollowingCookies_(url) {
  const cookies = {};
  for (let hop = 0; hop < 10; hop++) {
    const cookie = Object.keys(cookies).map((k) => `${k}=${cookies[k]}`).join('; ');
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: false, headers: cookie ? { Cookie: cookie } : {} });
    const raw = (res.getAllHeaders ? res.getAllHeaders() : res.getHeaders()) || {};
    const headers = {};
    Object.keys(raw).forEach((k) => { headers[k.toLowerCase()] = raw[k]; });
    [].concat(headers['set-cookie'] || []).forEach((sc) => {
      const c = String(sc).match(/^\s*([^=;\s]+)=([^;]*)/);
      if (c) cookies[c[1]] = c[2];
    });
    const code = res.getResponseCode();
    const location = [].concat(headers.location || [])[0];
    if (code >= 300 && code < 400 && location) {
      url = /^https?:\/\//i.test(location) ? location : url.match(/^https?:\/\/[^/]+/i)[0] + (location.charAt(0) === '/' ? '' : '/') + location;
      continue;
    }
    Object.keys(headers).forEach((k) => { headers[k] = [].concat(headers[k]).join(', '); });
    return { res, code, headers, url };
  }
  throw new Error('ลิงก์ไฟล์รายการ redirect วนหลายชั้นเกินไป');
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

// ==================== Graph.js ====================

/**
 * เชื่อมต่อ OneDrive องค์กรผ่าน Microsoft Graph API ด้วย App ใน Microsoft Entra ID (client credentials)
 * ใช้ Script Properties: TENANT_ID, CLIENT_ID, CLIENT_SECRET, SOURCE
 */

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const ITEM_SELECT = 'id,name,cTag,eTag,file,folder,fileSystemInfo,lastModifiedBy,webUrl,size,parentReference';

function graphToken_(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get('graph_token');
    if (cached) return cached;
  }
  const p = props_();
  const tenant = p.getProperty('TENANT_ID');
  const clientId = p.getProperty('CLIENT_ID');
  const secret = p.getProperty('CLIENT_SECRET');
  if (!tenant || !clientId || !secret) {
    throw new Error('ยังไม่ได้ตั้งค่า Tenant ID / Client ID / Client secret (เมนู 2. ตั้งค่า)');
  }
  const res = UrlFetchApp.fetch(`https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/token`, {
    method: 'post',
    payload: {
      client_id: clientId,
      client_secret: secret,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials',
    },
    muteHttpExceptions: true,
  });
  let body = {};
  try { body = JSON.parse(res.getContentText()); } catch (e) { /* ข้อความไม่ใช่ JSON */ }
  if (res.getResponseCode() !== 200) {
    throw new Error(`ขอ token ไม่สำเร็จ: ${body.error || res.getResponseCode()} — ${String(body.error_description || '').split('\r')[0]}`);
  }
  cache.put('graph_token', body.access_token, Math.max(60, Math.min(body.expires_in - 300, 21600)));
  return body.access_token;
}

/** เรียก Graph พร้อม retry เมื่อโดน throttle (429) หรือ server error */
function graphFetch_(pathOrUrl, options) {
  const url = /^https?:\/\//.test(pathOrUrl) ? pathOrUrl : GRAPH_BASE + pathOrUrl;
  let refreshed = false;
  for (let attempt = 0; attempt < 5; attempt++) {
    const res = UrlFetchApp.fetch(url, Object.assign({
      method: 'get',
      headers: { Authorization: 'Bearer ' + graphToken_(refreshed) },
      muteHttpExceptions: true,
    }, options || {}));
    const code = res.getResponseCode();
    if (code === 401 && !refreshed) {
      refreshed = true;
      continue;
    }
    if (code === 429 || code >= 500) {
      const retryAfter = Number(res.getHeaders()['Retry-After']) || Math.pow(2, attempt);
      Utilities.sleep(Math.min(retryAfter, 30) * 1000);
      continue;
    }
    if (code >= 400) {
      let msg = res.getContentText();
      try { msg = JSON.parse(msg).error.message; } catch (e) { /* ใช้ข้อความดิบ */ }
      throw new Error(`Graph ${code}: ${String(msg).slice(0, 300)}`);
    }
    return res;
  }
  throw new Error(`Graph: ลองใหม่หลายครั้งแล้วไม่สำเร็จ (${url.replace(/\?.*$/, '')})`);
}

function graphJson_(pathOrUrl) {
  return JSON.parse(graphFetch_(pathOrUrl).getContentText());
}

/**
 * แปลงค่า SOURCE เป็นโฟลเดอร์ใน OneDrive รองรับ 3 แบบ
 *   1) ลิงก์แชร์ OneDrive/SharePoint  https://x-my.sharepoint.com/:f:/g/personal/...
 *   2) URL จากแถบที่อยู่ของ browser ตอนเปิดโฟลเดอร์ หรือลิงก์ /:f:/r/…/onedrive.aspx (มี id=/personal/.../Documents/โฟลเดอร์)
 *   3) "อีเมลเจ้าของ:/path/โฟลเดอร์" เช่น user@daihen.co.th:/QA — path นับจาก "My files" (ไม่ต้องใส่ Documents)
 */
function resolveSource_(input) {
  input = String(input || '').trim();
  if (!input) throw new Error('ยังไม่ได้ตั้งค่าโฟลเดอร์ OneDrive (เมนู 2. ตั้งค่า)');
  let item;
  // URL ที่มี id=/personal/.../Documents/โฟลเดอร์ (รวมถึงลิงก์ /:f:/r/.../onedrive.aspx?id=…&share=…) ใช้ path ตรง ๆ
  const idParam = /^https?:\/\//i.test(input) && input.match(/[?&]id=([^&#]+)/);
  const idPath = idParam ? decodeURIComponent(idParam[1].replace(/\+/g, ' ')) : '';
  if (idPath.charAt(0) === '/') {
    item = resolveBrowserUrl_(input, idPath);
  } else if (/^https?:\/\//i.test(input)) {
    const encoded = 'u!' + Utilities.base64EncodeWebSafe(input, Utilities.Charset.UTF_8).replace(/=+$/, '');
    item = graphJson_(`/shares/${encoded}/driveItem?$select=${ITEM_SELECT}`);
  } else {
    const m = input.match(/^([^\s:/]+@[^\s:/]+):(.*)$/);
    if (!m) throw new Error('รูปแบบโฟลเดอร์ไม่ถูกต้อง: ใส่ลิงก์ OneDrive หรือ อีเมล:/path/โฟลเดอร์');
    const path = m[2].replace(/^\/+|\/+$/g, '');
    const upn = encodeURIComponent(m[1]);
    const byPath = (p) => graphJson_(p
      ? `/users/${upn}/drive/root:/${encodePath_(p)}?$select=${ITEM_SELECT}`
      : `/users/${upn}/drive/root?$select=${ITEM_SELECT}`);
    try {
      item = byPath(path);
    } catch (err) {
      // "Documents" คือตัว drive เอง — ถ้าผู้ใช้ใส่มาด้วยแล้วหาไม่เจอ ลองตัดออก
      if (!/^Graph 404/.test(err.message) || !/^Documents(\/|$)/i.test(path)) throw err;
      item = byPath(path.replace(/^Documents\/?/i, ''));
    }
  }
  if (!item.folder) throw new Error(`"${item.name}" ไม่ใช่โฟลเดอร์`);
  return { driveId: item.parentReference && item.parentReference.driveId, itemId: item.id, name: item.name, webUrl: item.webUrl || '' };
}

/**
 * URL จาก browser: id=/personal/user_co_th/Documents/โฟลเดอร์ (และ listurl=ที่อยู่ของ library ถ้ามี)
 * → หา site → หา drive (library) ที่ตรงกัน → หาโฟลเดอร์ตาม path ใน drive
 */
function resolveBrowserUrl_(url, serverPath) {
  const host = url.match(/^https?:\/\/([^/?#]+)/i)[1];
  serverPath = '/' + serverPath.replace(/^\/+|\/+$/g, '');
  const listUrlParam = url.match(/[?&]listurl=([^&#]+)/i);
  let libraryPath;
  if (listUrlParam) {
    libraryPath = decodeURIComponent(listUrlParam[1]).replace(/^https?:\/\/[^/]+/i, '').replace(/\/+$/, '');
  } else {
    const m = serverPath.match(/^\/(?:personal|sites|teams)\/[^/]+\/[^/]+/i);
    if (!m) throw new Error(`อ่าน path ของโฟลเดอร์จากลิงก์ไม่ได้: ${serverPath}`);
    libraryPath = m[0];
  }
  if (serverPath.toLowerCase().indexOf(libraryPath.toLowerCase()) !== 0) {
    throw new Error('ลิงก์ไม่ถูกรูปแบบ: path ของโฟลเดอร์ไม่อยู่ใน library ที่ระบุ');
  }
  const sitePath = libraryPath.replace(/\/[^/]+$/, '');
  const site = graphJson_(`/sites/${host}:${encodePath_(sitePath)}?$select=id`);
  const norm = (u) => decodeURIComponent(String(u || '')).replace(/^https?:\/\/[^/]+/i, '').replace(/\/+$/, '').toLowerCase();
  const drives = graphJson_(`/sites/${site.id}/drives?$select=id,name,webUrl`).value || [];
  const drive = drives.find((d) => norm(d.webUrl) === libraryPath.toLowerCase());
  if (!drive) throw new Error(`ไม่พบ library "${libraryPath}" ในไซต์ — ตรวจสอบลิงก์`);
  const rel = serverPath.slice(libraryPath.length).replace(/^\/+/, '');
  return graphJson_(rel
    ? `/drives/${drive.id}/root:/${encodePath_(rel)}?$select=${ITEM_SELECT}`
    : `/drives/${drive.id}/root?$select=${ITEM_SELECT}`);
}

function encodePath_(path) {
  return path.split('/').map((p) => (p ? encodeURIComponent(p) : p)).join('/');
}

/** โฟลเดอร์ต้นทางที่ resolve แล้ว (เก็บไว้ใน Script Properties ไม่ต้อง resolve ทุกรอบ) */
function getSource_() {
  const p = props_();
  const input = (p.getProperty('SOURCE') || '').trim();
  // SOURCE_WEB_URL เพิ่มทีหลัง — ค่าที่ resolve ไว้ก่อนหน้าไม่มี จึง resolve ใหม่หนึ่งครั้ง
  if (p.getProperty('SOURCE_RESOLVED_FROM') === input && p.getProperty('SOURCE_ITEM_ID') && p.getProperty('SOURCE_WEB_URL') !== null) {
    return { driveId: p.getProperty('SOURCE_DRIVE_ID'), itemId: p.getProperty('SOURCE_ITEM_ID'), name: p.getProperty('SOURCE_NAME'),
      webUrl: p.getProperty('SOURCE_WEB_URL') };
  }
  const s = resolveSource_(input);
  p.setProperty('SOURCE_DRIVE_ID', s.driveId);
  p.setProperty('SOURCE_ITEM_ID', s.itemId);
  p.setProperty('SOURCE_NAME', s.name);
  p.setProperty('SOURCE_WEB_URL', s.webUrl); // ใช้สร้างลิงก์เปิด/ดาวน์โหลดไฟล์ในหน้าเว็บ
  p.setProperty('SOURCE_RESOLVED_FROM', input);
  return s;
}

/** ไฟล์ทั้งหมดใต้โฟลเดอร์ (ไล่โฟลเดอร์ย่อย) → [{ item, path }] */
function listAllFiles_(source) {
  const out = [];
  const queue = [{ id: source.itemId, path: '' }];
  let folders = 0;
  while (queue.length) {
    const { id, path } = queue.shift();
    if (++folders > 5000) throw new Error('โฟลเดอร์ย่อยมากเกิน 5,000 โฟลเดอร์');
    let url = `/drives/${source.driveId}/items/${id}/children?$select=${ITEM_SELECT}&$top=200`;
    while (url) {
      const page = graphJson_(url);
      page.value.forEach((child) => {
        if (child.folder) queue.push({ id: child.id, path: path ? `${path}/${child.name}` : child.name });
        else if (child.file) out.push({ item: child, path });
      });
      url = page['@odata.nextLink'] || null;
    }
  }
  return out;
}

/** ดาวน์โหลดไฟล์: Graph ตอบ 302 ไปยัง URL ที่ยืนยันตัวตนแล้ว จึงตามไปโดยไม่ส่ง token ต่อ */
function downloadItem_(driveId, itemId) {
  const res = graphFetch_(`/drives/${driveId}/items/${itemId}/content`, { followRedirects: false });
  if (res.getResponseCode() === 302) {
    const h = res.getHeaders();
    return UrlFetchApp.fetch(h.Location || h.location).getBlob();
  }
  return res.getBlob();
}

// ==================== Extract.js ====================

/**
 * แตกข้อความจากไฟล์ด้วยการแปลงเป็นไฟล์ Google ชั่วคราว (ต้องเปิด Advanced Service: Drive API v3)
 *   PDF          → Google Docs + OCR (ได้ทั้งไฟล์พิมพ์และไฟล์สแกน)
 *   Word         → Google Docs
 *   Excel / CSV  → Google Sheets
 *   PowerPoint   → Google Slides
 *   txt / md     → อ่านตรง
 * (Google Docs / Sheets / Slides ในโฟลเดอร์ Google Drive อ่านตรงได้เลย — ดู readGoogleFile_ ใน Source.js)
 */

const CONVERT_TARGET = {
  pdf: 'application/vnd.google-apps.document',
  doc: 'application/vnd.google-apps.document',
  docx: 'application/vnd.google-apps.document',
  xls: 'application/vnd.google-apps.spreadsheet',
  xlsx: 'application/vnd.google-apps.spreadsheet',
  csv: 'application/vnd.google-apps.spreadsheet',
  ppt: 'application/vnd.google-apps.presentation',
  pptx: 'application/vnd.google-apps.presentation',
};

function extractText_(blob, ext) {
  if (ext === 'txt' || ext === 'md') return blob.getDataAsString('UTF-8');
  const target = CONVERT_TARGET[ext];
  if (!target) return '';
  const options = ext === 'pdf' ? { ocrLanguage: getSettings_().ocrLanguage } : {};
  const tmp = Drive.Files.create(
    { name: `_tmp_extract.${ext}`, mimeType: target, parents: [props_().getProperty('TMP_FOLDER_ID')] },
    blob,
    options
  );
  try {
    if (target === CONVERT_TARGET.docx) return DocumentApp.openById(tmp.id).getBody().getText();
    if (target === CONVERT_TARGET.xlsx) return sheetText_(SpreadsheetApp.openById(tmp.id));
    return slidesText_(SlidesApp.openById(tmp.id));
  } finally {
    try { Drive.Files.remove(tmp.id); } catch (e) { log_('WARN', `ลบไฟล์ชั่วคราว ${tmp.id} ไม่ได้: ${e.message}`); }
  }
}

function sheetText_(spreadsheet) {
  return spreadsheet.getSheets()
    .map((s) => s.getDataRange().getDisplayValues().map((r) => r.filter(String).join(' ')).filter(Boolean).join('\n'))
    .join('\n');
}

function slidesText_(presentation) {
  return presentation.getSlides()
    .map((slide) => slide.getShapes().map((sh) => {
      try { return sh.getText().asString(); } catch (e) { return ''; }
    }).join('\n'))
    .join('\n');
}

/** บันทึกข้อความลง Drive /text — ใช้ไฟล์เดิมถ้ามี */
function saveText_(fileRow, text) {
  if (fileRow.text_file_id) {
    try {
      const f = DriveApp.getFileById(fileRow.text_file_id);
      if (!f.isTrashed()) {
        f.setContent(text);
        return f.getId();
      }
    } catch (e) { /* ไฟล์ถูกลบไปแล้ว สร้างใหม่ */ }
  }
  const folder = DriveApp.getFolderById(props_().getProperty('TEXT_FOLDER_ID'));
  return folder.createFile(`${fileRow.id}.txt`, text, MimeType.PLAIN_TEXT).getId();
}

function readText_(textFileId) {
  if (!textFileId) return '';
  try {
    return DriveApp.getFileById(textFileId).getBlob().getDataAsString('UTF-8');
  } catch (e) {
    return '';
  }
}

// ==================== Sync.js ====================

/**
 * Sync: เทียบรายการไฟล์ในแหล่งเอกสาร (Google Drive / OneDrive) กับ sheet Files → แตกข้อความไฟล์ใหม่/ที่เปลี่ยน → สร้าง search index
 *   runScheduled(e)  เรียกโดย time trigger
 *   syncNow()        เรียกจากเมนูใน Google Sheet
 * งานที่ทำไม่ทันในรอบเดียว (GAS รันได้ครั้งละ 6 นาที) จะทำต่อในรอบถัดไป
 */

function runScheduled(e) {
  const isTrigger = e && e.triggerUid &&
    ScriptApp.getProjectTriggers().some((t) => t.getUniqueId() === e.triggerUid);
  if (!isTrigger) requireOwner_();
  return runSync_();
}

function syncNow() {
  requireOwner_();
  return runSync_();
}

function runSync_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    log_('INFO', 'ข้ามรอบนี้: มีงาน sync อื่นกำลังทำงานอยู่');
    flushLogs_();
    return { skipped: true };
  }
  const started = Date.now();
  const summary = { total: 0, added: 0, changed: 0, moved: 0, deleted: 0, extracted: 0, failed: 0, remaining: 0 };
  try {
    const files = new Table(getSpreadsheet_(), 'Files');
    const diff = applyListing_(files, listSource_());
    Object.assign(summary, diff);
    files.save();

    const processed = processQueue_(files, started);
    summary.extracted = processed.extracted;
    summary.failed = processed.failed;
    files.save();

    summary.remaining = files.filter((f) => f.status === STATUS.QUEUED).length;
    summary.total = files.filter((f) => f.status !== STATUS.DELETED).length;
    if (diff.added || diff.changed || diff.moved || diff.deleted || processed.extracted || processed.failed ||
        !props_().getProperty('INDEX_MANIFEST')) {
      rebuildSearchIndex_(files);
    }
    props_().setProperty('LAST_SYNC', JSON.stringify({ at: nowIso_(), ok: true, total: summary.total, remaining: summary.remaining }));
    log_('INFO', `sync เสร็จใน ${Math.round((Date.now() - started) / 1000)} วินาที: ${JSON.stringify(summary)}`);
    return summary;
  } catch (err) {
    props_().setProperty('LAST_SYNC', JSON.stringify({ at: nowIso_(), ok: false, error: err.message }));
    log_('ERROR', `sync ล้มเหลว: ${err.message}`);
    throw err;
  } finally {
    flushLogs_();
    lock.releaseLock();
  }
}

/** เทียบรายการไฟล์จากแหล่งเอกสาร (Source.js) กับตาราง Files (แก้ใน memory) */
function applyListing_(files, listing) {
  const settings = getSettings_();
  const result = { added: 0, changed: 0, moved: 0, deleted: 0 };
  const seen = new Set();

  listing.forEach((entry) => {
    seen.add(entry.id);
    const extractable = !entry.nameOnly && settings.fileExtensions.includes(entry.ext) && entry.size <= settings.maxFileBytes;
    const meta = {
      name: entry.name,
      ext: entry.ext,
      path: entry.path,
      web_url: entry.webUrl,
      size: entry.size,
      modified_at: entry.modified,
      modified_by: entry.modifiedBy,
      change_key: entry.changeKey,
    };
    const changeKey = entry.changeKey;

    const row = files.get(entry.id);
    if (!row) {
      files.insert(Object.assign({ id: entry.id, first_seen_at: nowIso_(), attempts: 0 }, meta,
        { status: extractable ? STATUS.QUEUED : STATUS.NAME_ONLY }));
      result.added++;
      return;
    }
    if (row.name !== meta.name || row.path !== meta.path || row.web_url !== meta.web_url) result.moved++;
    const contentChanged = row.indexed_key !== changeKey;
    const metaChanged = row.change_key !== changeKey; // วันที่/ขนาดเปลี่ยน — ไฟล์ที่ค้นได้จากชื่ออย่างเดียวก็ต้องสร้าง index ใหม่
    const wasDeleted = row.status === STATUS.DELETED;
    files.update(row, meta);
    if (!extractable) {
      if (row.status !== STATUS.NAME_ONLY) files.update(row, { status: STATUS.NAME_ONLY });
      if (metaChanged || wasDeleted) result.changed++;
    } else if (contentChanged && row.status !== STATUS.QUEUED) {
      // เนื้อหาเปลี่ยน / ไฟล์กลับมา / เพิ่งรองรับชนิดไฟล์นี้ → แตกข้อความใหม่
      // (ไฟล์ที่ล้มเหลวครบแล้วมี indexed_key = key ตอนล้มเหลว จึงไม่วนลองใหม่จนกว่าไฟล์จะถูกแก้)
      files.update(row, { status: STATUS.QUEUED, attempts: 0, last_error: '' });
      result.changed++;
    } else if (!contentChanged && wasDeleted) {
      files.update(row, { status: row.text_file_id ? STATUS.INDEXED : STATUS.QUEUED });
    }
  });

  files.rows.forEach((row) => {
    if (!seen.has(row.id) && row.status !== STATUS.DELETED) {
      files.update(row, { status: STATUS.DELETED });
      result.deleted++;
    }
  });
  return result;
}

/** แตกข้อความไฟล์ในคิวจนกว่าจะใกล้หมดเวลา */
function processQueue_(files, started) {
  const out = { extracted: 0, failed: 0 };
  const queue = files.filter((f) => f.status === STATUS.QUEUED)
    .sort((a, b) => b.modified_at.localeCompare(a.modified_at)); // ไฟล์ใหม่ก่อน
  for (const row of queue) {
    if (Date.now() - started > MAX_RUNTIME_MS) break;
    const key = row.change_key;
    try {
      const text = extractFromSource_(row).replace(/\r\n?/g, '\n').trim();
      files.update(row, {
        text_file_id: saveText_(row, text),
        text_chars: text.length,
        status: STATUS.INDEXED,
        indexed_key: key,
        indexed_at: nowIso_(),
        attempts: 0,
        last_error: '',
      });
      out.extracted++;
    } catch (err) {
      const attempts = Number(row.attempts || 0) + 1;
      files.update(row, {
        attempts,
        last_error: String(err.message).slice(0, 500),
        status: attempts >= MAX_ATTEMPTS ? STATUS.ERROR : STATUS.QUEUED,
        // ถ้าล้มเหลวครบแล้ว จำ key ไว้ จะไม่ลองใหม่จนกว่าไฟล์จะถูกแก้
        indexed_key: attempts >= MAX_ATTEMPTS ? key : row.indexed_key,
      });
      log_('WARN', `แตกข้อความ "${row.name}" ไม่สำเร็จ (ครั้งที่ ${attempts}): ${err.message}`);
      out.failed++;
    }
  }
  return out;
}

/** เมนู: ให้ไฟล์ที่ล้มเหลวลองใหม่ */
function retryFailed() {
  requireOwner_();
  const files = new Table(getSpreadsheet_(), 'Files');
  let n = 0;
  files.filter((f) => f.status === STATUS.ERROR).forEach((f) => {
    files.update(f, { status: STATUS.QUEUED, attempts: 0, indexed_key: '' });
    n++;
  });
  files.save();
  return n;
}

// ==================== SearchIndex.js ====================

/**
 * Search index: รายการไฟล์ + ข้อความ (normalize แล้ว) แบ่งเป็นชุด บีบอัด gzip เก็บใน Drive /index
 * หน้าเว็บโหลดไปครั้งเดียว (cache ใน IndexedDB ตาม version) แล้วค้นหาใน browser
 *
 * ข้อมูลแต่ละไฟล์: { i: id, n: ชื่อ, e: นามสกุล, p: โฟลเดอร์, s: ขนาด, m: วันที่แก้ไข, b: ผู้แก้ไข, u: ลิงก์ OneDrive,
 *                   k: key ของข้อความ, t: ข้อความ }
 */

const INDEX_CHUNK_CHARS = 3000000; // ขนาด JSON ต่อชุดก่อนบีบอัด (~1 MB หลัง gzip)

function rebuildSearchIndex_(files) {
  const p = props_();
  const maxChars = getSettings_().maxTextChars;
  const oldManifest = getIndexManifest_();
  const oldTexts = loadIndexTexts_(oldManifest);
  let reads = 0;

  const hidden = getSettings_().hiddenFolderPrefix;
  const isHidden = (path) => !!hidden && String(path || '').split('/').some((seg) => seg.indexOf(hidden) === 0);
  const docs = files.filter((f) => f.status !== STATUS.DELETED && !isHidden(f.path))
    .sort((a, b) => b.modified_at.localeCompare(a.modified_at))
    .map((f) => {
      let text = '';
      if (f.status === STATUS.INDEXED && f.text_file_id) {
        const old = oldTexts[f.id];
        if (old && old.k === f.indexed_key) text = old.t;
        else {
          text = normalizeText_(readText_(f.text_file_id)).slice(0, maxChars);
          reads++;
        }
      }
      return {
        i: f.id, n: f.name, e: f.ext, p: f.path, s: Number(f.size) || 0, m: f.modified_at, b: f.modified_by,
        u: f.web_url, k: f.status === STATUS.INDEXED ? f.indexed_key : '', t: text,
      };
    });

  const chunks = [];
  let current = [];
  let size = 0;
  docs.forEach((d) => {
    const len = d.t.length + d.n.length + d.p.length + 200;
    if (current.length && size + len > INDEX_CHUNK_CHARS) {
      chunks.push(current);
      current = [];
      size = 0;
    }
    current.push(d);
    size += len;
  });
  if (current.length || !chunks.length) chunks.push(current);

  const folder = DriveApp.getFolderById(p.getProperty('INDEX_FOLDER_ID'));
  const version = String(Date.now());
  const ids = chunks.map((c, n) => {
    const gz = Utilities.gzip(Utilities.newBlob(JSON.stringify(c), 'application/json'), `index-${version}-${n}.json.gz`);
    return folder.createFile(gz).getId();
  });
  const manifest = { version, builtAt: nowIso_(), count: docs.length, indexed: docs.filter((d) => d.k).length, chunks: ids };
  p.setProperty('INDEX_MANIFEST', JSON.stringify(manifest));
  (oldManifest.chunks || []).forEach((id) => {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* ลบไปแล้ว */ }
  });
  log_('INFO', `สร้าง search index: ${docs.length} ไฟล์, ${ids.length} ชุด (อ่านข้อความใหม่ ${reads} ไฟล์)`);
  return manifest;
}

function getIndexManifest_() {
  try {
    return JSON.parse(props_().getProperty('INDEX_MANIFEST') || '{}');
  } catch (e) {
    return {};
  }
}

function readIndexChunk_(fileId) {
  const blob = DriveApp.getFileById(fileId).getBlob().setContentType('application/x-gzip');
  return JSON.parse(Utilities.ungzip(blob).getDataAsString('UTF-8'));
}

/** ข้อความเดิมจาก index ชุดก่อน → { id: { k, t } } ไม่ต้องอ่านไฟล์ที่ไม่เปลี่ยนจาก Drive ซ้ำ */
function loadIndexTexts_(manifest) {
  const out = {};
  (manifest.chunks || []).forEach((id) => {
    try {
      readIndexChunk_(id).forEach((d) => { if (d.k) out[d.i] = { k: d.k, t: d.t }; });
    } catch (err) {
      log_('WARN', `อ่าน index เดิมไม่ได้ จะอ่านข้อความใหม่: ${err.message}`);
    }
  });
  return out;
}

// ==================== Api.js ====================

/**
 * ฟังก์ชันที่หน้าเว็บเรียกผ่าน google.script.run
 * ถ้าตั้ง SITE_PASSWORD ไว้ ทุกฟังก์ชัน (ยกเว้น getAppInfo / login) ต้องส่ง token ที่ได้จาก login มาด้วย
 */

const SESSION_TTL = 6 * 60 * 60; // วินาที

function getAppInfo() {
  const manifest = getIndexManifest_();
  let lastSync = {};
  try { lastSync = JSON.parse(props_().getProperty('LAST_SYNC') || '{}'); } catch (e) { /* ยังไม่เคย sync */ }
  const kind = getSourceKind_();
  let settings = { siteTitle: APP_NAME };
  try { settings = getSettings_(); } catch (e) { /* ยังไม่ได้ติดตั้ง Sheet — ใช้ค่าเริ่มต้น */ }
  return {
    name: APP_NAME,
    title: settings.siteTitle,
    webAppUrl: webAppUrl_(),
    shareLink: kind !== 'gdrive' ? shareLink_(settings.shareLink) : '', // เปิดก่อนไฟล์แรก = ได้สิทธิ์ดูทั้งโฟลเดอร์โดยไม่ต้อง login
    admins: requestAdminChoices_(), // ชื่อ Admin ให้ผู้ขอเลือกในฟอร์มขอแบบ
    source: sourceLabel_(kind),
    sourceKind: kind,
    sourceName: props_().getProperty('SOURCE_NAME') || '',
    // ลิงก์โฟลเดอร์ต้นทางใน OneDrive — หน้าเว็บใช้สร้างลิงก์เปิดดู/ดาวน์โหลด/ไปที่โฟลเดอร์ (ระบบอ่านอย่างเดียว)
    rootUrl: kind !== 'gdrive' ? props_().getProperty('SOURCE_WEB_URL') || '' : '',
    needCode: !!props_().getProperty('SITE_PASSWORD'),
    indexVersion: manifest.version || '',
    count: manifest.count || 0,
    lastSyncAt: lastSync.at || '',
    lastSyncOk: lastSync.ok !== false,
    remaining: lastSync.remaining || 0,
  };
}

function login(code) {
  const expected = props_().getProperty('SITE_PASSWORD');
  if (!expected) return '';
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('login_fails') || 0);
  if (fails >= 20) throw new Error('ใส่รหัสผิดหลายครั้งเกินไป ลองใหม่ในอีก 10 นาที');
  if (String(code || '') !== expected) {
    cache.put('login_fails', String(fails + 1), 600);
    throw new Error('รหัสไม่ถูกต้อง');
  }
  const token = Utilities.getUuid();
  cache.put('session_' + token, '1', SESSION_TTL);
  return token;
}

function checkAccess_(token) {
  if (!props_().getProperty('SITE_PASSWORD')) return;
  if (!token || !CacheService.getScriptCache().get('session_' + token)) {
    throw new Error('SESSION_EXPIRED');
  }
}

function getIndexMeta(token) {
  checkAccess_(token);
  const m = getIndexManifest_();
  return { version: m.version || '', builtAt: m.builtAt || '', count: m.count || 0, chunks: (m.chunks || []).length };
}

/** ชุดที่ n ของ index เป็น base64 ของ gzip (หน้าเว็บแตกเองด้วย DecompressionStream) หรือ JSON ถ้า plain = true */
function getIndexChunk(token, version, n, plain) {
  checkAccess_(token);
  const m = getIndexManifest_();
  if (m.version !== version) throw new Error('INDEX_CHANGED');
  const id = (m.chunks || [])[n];
  if (!id) throw new Error('ไม่พบ index ชุดที่ ' + n);
  const blob = DriveApp.getFileById(id).getBlob();
  if (plain) return Utilities.ungzip(blob.setContentType('application/x-gzip')).getDataAsString('UTF-8');
  return Utilities.base64Encode(blob.getBytes());
}

/** ข้อความเต็มของไฟล์ (สำหรับแผงพรีวิว) */
function getText(token, fileId) {
  checkAccess_(token);
  const files = new Table(getSpreadsheet_(), 'Files');
  const f = files.get(String(fileId));
  if (!f || f.status === STATUS.DELETED) throw new Error('ไม่พบไฟล์');
  return readText_(f.text_file_id).slice(0, 200000);
}

/** สถิติคำค้น — ไม่เก็บตัวตนผู้ค้น */
function logSearch(token, query, results) {
  checkAccess_(token);
  const q = String(query || '').trim().slice(0, 200);
  if (!q) return;
  const sheet = getSpreadsheet_().getSheetByName('SearchLog');
  if (sheet) appendRows_(sheet, [[nowIso_(), q, String(Number(results) || 0)]], 5000);
}

/** ลิงก์ของเว็บแอป (/exec) สำหรับปุ่ม "คัดลอกลิงก์" — ว่างถ้ายังไม่ได้ Deploy */
function webAppUrl_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

/** ลิงก์แชร์ของโฟลเดอร์ OneDrive: ค่าใน Settings หรือช่องแหล่งเอกสารถ้าเป็นลิงก์แชร์ — เฉพาะ https://*.sharepoint.com */
function shareLink_(fromSettings) {
  const ok = (u) => /^https:\/\/[a-z0-9-]+(-my)?\.sharepoint\.com\//i.test(u);
  const set = String(fromSettings || '').trim();
  if (set) return ok(set) ? set : '';
  const src = String(props_().getProperty('SOURCE') || '').trim();
  return ok(src) && (/[?&]share=/.test(src) || /\/:[a-z]:\//i.test(src)) ? src : '';
}

// ==================== Requests.js ====================

/**
 * คำขอแบบ / แจ้งปัญหาแบบ จากหน้าเว็บ → sheet "Requests" + อีเมลถึง Admin
 *   submitRequest(token, form)   ส่งคำขอ (เลือกส่งถึง Admin คนเดียว หรือทุกคน) → { id }
 *   getMyRequests(token, ids)    สถานะคำขอของผู้ใช้ (หน้าเว็บเก็บเลขคำขอไว้ในเครื่อง)
 *   adminUpdateRequest(...)      Admin เปลี่ยนสถานะจากหน้าที่เปิดจากปุ่มในอีเมล
 *
 * Admin ตั้งใน sheet Settings → request_admins (อีเมลคั่นด้วย ,)
 * อีเมลแต่ละฉบับมีลิงก์ของ Admin คนนั้น (?ack=<id>&a=<ลำดับ admin>&sig=<ลายเซ็น>) — ลายเซ็น HMAC
 * ใช้คีย์ลับใน Script Properties (ACK_SECRET) จึงปลอมลิงก์ไม่ได้ · กดลิงก์ = รับทราบคำขอทันที
 */

const REQUEST_KINDS = { request: 'ขอแบบ', report: 'แจ้งปัญหาแบบ' };
const REQUEST_STATUSES = ['ใหม่', 'รับทราบแล้ว', 'กำลังดำเนินการ', 'เสร็จแล้ว', 'ไม่พบแบบ', 'ยกเลิก'];
const ACK_REPLY = 'Admin ได้รับแจ้งแล้ว จะดำเนินการโดยเร็ว';
const REQUEST_LIMITS = { requester: 80, department: 80, contact: 120, project: 60, doc_type: 80, rev: 30, urgency: 20, need_by: 20, detail: 2000, query: 200, file: 300, to: 10 };

/** Admin ที่รับคำขอ: [{ email, name }] จาก Settings → request_admins */
function requestAdmins_() {
  return String(getSettings_().requestAdmins || '').split(/[,;\s]+/)
    .map((s) => s.trim().toLowerCase()).filter((s) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(s))
    .filter((s, i, a) => a.indexOf(s) === i)
    .map((email) => ({ email, name: email.split('@')[0] }));
}

/** รายชื่อ Admin สำหรับฟอร์มในหน้าเว็บ — ส่งแค่ชื่อ (ส่วนหน้า @) ไม่ส่งอีเมล */
function requestAdminChoices_() {
  try { return requestAdmins_().map((a, i) => ({ id: String(i), name: a.name })); } catch (e) { return []; }
}

function submitRequest(token, form) {
  checkAccess_(token);
  form = form || {};
  const v = {};
  Object.keys(REQUEST_LIMITS).forEach((k) => { v[k] = String(form[k] == null ? '' : form[k]).replace(/\s+/g, ' ').trim().slice(0, REQUEST_LIMITS[k]); });
  v.detail = String(form.detail || '').trim().slice(0, REQUEST_LIMITS.detail); // คงการขึ้นบรรทัดใหม่
  const kind = REQUEST_KINDS[form.kind] ? form.kind : 'request';
  if (!v.requester) throw new Error('กรุณาใส่ชื่อผู้ขอ');
  if (!v.contact) throw new Error('กรุณาใส่ช่องทางติดต่อกลับ (อีเมลหรือเบอร์โทร)');
  if (!v.project && !v.detail) throw new Error('กรุณาใส่เลขงาน/โปรเจกต์ หรือรายละเอียดแบบที่ต้องการ');
  if (v.need_by && !/^\d{4}-\d{2}-\d{2}$/.test(v.need_by)) v.need_by = '';
  const admins = requestAdmins_();
  const pick = /^\d+$/.test(v.to) && admins[Number(v.to)] ? [admins[Number(v.to)]] : admins; // ไม่เลือก / "ทุกคน" = ส่งทุกคน

  // กันส่งรัว: ทั้งระบบไม่เกิน 30 คำขอ / 10 นาที
  const cache = CacheService.getScriptCache();
  const recent = Number(cache.get('req_recent') || 0);
  if (recent >= 30) throw new Error('มีคำขอเข้ามามากเกินไป ลองใหม่ในอีกสักครู่');
  cache.put('req_recent', String(recent + 1), 600);

  const now = new Date();
  const id = 'R' + Utilities.formatDate(now, 'Asia/Bangkok', 'yyMMdd') + '-' +
    Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();
  const row = {
    id, created_at: now.toISOString(), kind: REQUEST_KINDS[kind], status: REQUEST_STATUSES[0],
    requester: v.requester, department: v.department, contact: v.contact, project: v.project, doc_type: v.doc_type,
    rev: v.rev, urgency: v.urgency === 'urgent' ? 'ด่วน' : 'ปกติ', need_by: v.need_by,
    detail: v.detail + (v.file ? `\n[ไฟล์ที่แจ้ง: ${v.file}]` : ''), query: v.query,
    handled_by: '', reply: '', file_link: '', updated_at: now.toISOString(),
    assigned_to: pick.length === admins.length && admins.length > 1 ? 'ทุกคน' : pick.map((a) => a.email).join(', '),
  };
  const sheet = requestsSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet.appendRow(SCHEMA.Requests.map((k) => sheetSafe_(row[k])));
  } finally {
    lock.releaseLock();
  }
  const mail = notifyRequest_(row, pick, admins);
  // บอกหน้าเว็บว่าแจ้ง Admin ทางอีเมลสำเร็จไหม (ไม่ส่งรายละเอียด error ไปหน้าเว็บ — ดูใน sheet Logs)
  return { id, notified: mail.sent, mailFailed: mail.failed.length > 0 || !admins.length };
}

function getMyRequests(token, ids) {
  checkAccess_(token);
  const want = new Set((Array.isArray(ids) ? ids : []).slice(0, 50).map(String));
  if (!want.size) return [];
  return readRequests_().filter((r) => want.has(r.id)).map((r) => ({
    id: r.id, created_at: r.created_at, kind: r.kind, status: r.status || REQUEST_STATUSES[0],
    project: r.project, doc_type: r.doc_type, reply: r.reply,
    file_link: /^https:\/\//i.test(r.file_link) ? r.file_link : '', updated_at: r.updated_at,
  }));
}

function requestsSheet_() {
  const sheet = getSpreadsheet_().getSheetByName('Requests');
  if (!sheet) throw new Error('ยังไม่มี sheet Requests — ผู้ดูแลต้องรันเมนู "1. ติดตั้ง / อัปเดตระบบ" อีกครั้ง');
  return sheet;
}

/** ทุกแถวของ Requests → [{ ...คอลัมน์, _row }] */
function readRequests_() {
  const sheet = requestsSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const cols = SCHEMA.Requests;
  return sheet.getRange(2, 1, last - 1, cols.length).getValues().map((r, i) => {
    const o = { _row: i + 2 };
    cols.forEach((k, j) => { const x = r[j]; o[k] = x instanceof Date ? x.toISOString() : String(x == null ? '' : x); });
    return o;
  });
}

function writeRequest_(req, changes) {
  const sheet = requestsSheet_();
  Object.keys(changes).forEach((k) => {
    const col = SCHEMA.Requests.indexOf(k);
    if (col >= 0) sheet.getRange(req._row, col + 1).setValue(sheetSafe_(changes[k]));
  });
}

/** กันสูตรใน Sheet: ข้อความที่ขึ้นต้นด้วย = + - @ ให้เป็นข้อความธรรมดา */
function sheetSafe_(v) {
  const s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// ---------- ลายเซ็นลิงก์ในอีเมล ----------

function ackSecret_() {
  const p = props_();
  let s = p.getProperty('ACK_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('ACK_SECRET', s); }
  return s;
}

function ackSig_(id, adminIndex) {
  const bytes = Utilities.computeHmacSha256Signature(`${id}|${adminIndex}`, ackSecret_());
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '').slice(0, 32);
}

function ackLink_(id, adminIndex) {
  const base = webAppUrl_();
  return base ? `${base}?ack=${encodeURIComponent(id)}&a=${adminIndex}&sig=${ackSig_(id, adminIndex)}` : '';
}

/** ตรวจลิงก์ → { admin, req } หรือ throw */
function verifyAck_(id, a, sig) {
  const admins = requestAdmins_();
  const admin = admins[Number(a)];
  if (!/^\d+$/.test(String(a)) || !admin || String(sig || '') !== ackSig_(String(id), String(a))) {
    throw new Error('ลิงก์ไม่ถูกต้องหรือหมดอายุ (รายชื่อ Admin อาจถูกแก้ไข) — จัดการคำขอใน sheet Requests แทน');
  }
  const req = readRequests_().find((r) => r.id === String(id));
  if (!req) throw new Error('ไม่พบคำขอ ' + id);
  return { admin, req };
}

/** เปิดจากปุ่มในอีเมล: รับทราบคำขอ (ครั้งแรก) แล้วแสดงหน้าจัดการคำขอ */
function ackPage_(p) {
  let model;
  try {
    const { admin, req } = verifyAck_(p.ack, p.a, p.sig);
    let justAcked = false;
    if (req.status === REQUEST_STATUSES[0]) {
      const changes = { status: 'รับทราบแล้ว', handled_by: admin.email, reply: ACK_REPLY, updated_at: new Date().toISOString() };
      writeRequest_(req, changes);
      Object.assign(req, changes);
      justAcked = true;
      log_('INFO', `คำขอ ${req.id}: ${admin.email} รับทราบจากอีเมล`);
      flushLogs_();
    }
    model = { ok: true, justAcked, admin: admin.name, req, auth: { id: req.id, a: String(p.a), sig: String(p.sig) } };
  } catch (err) {
    model = { ok: false, error: err.message };
  }
  return HtmlService.createHtmlOutput(adminPageHtml_(model))
    .setTitle('คำขอแบบ — ' + (model.req ? model.req.id : ''))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Admin เปลี่ยนสถานะ / ข้อความถึงผู้ขอ / ลิงก์แบบ จากหน้าจัดการคำขอ */
function adminUpdateRequest(auth, update) {
  auth = auth || {};
  update = update || {};
  const { admin, req } = verifyAck_(auth.id, auth.a, auth.sig);
  const status = REQUEST_STATUSES.includes(update.status) ? update.status : req.status;
  const link = String(update.file_link || '').trim();
  if (link && !/^https:\/\//i.test(link)) throw new Error('ลิงก์แบบต้องขึ้นต้นด้วย https://');
  const changes = {
    status, handled_by: admin.email,
    reply: String(update.reply == null ? req.reply : update.reply).trim().slice(0, 1000),
    file_link: link.slice(0, 1000), updated_at: new Date().toISOString(),
  };
  writeRequest_(req, changes);
  log_('INFO', `คำขอ ${req.id}: ${admin.email} เปลี่ยนสถานะเป็น "${status}"`);
  flushLogs_();
  return { status: changes.status, reply: changes.reply, file_link: changes.file_link, handled_by: admin.name };
}

// ---------- อีเมลถึง Admin ----------

/** ส่งอีเมลถึง Admin ที่เลือก → { sent, failed: [{ email, error }] } */
function notifyRequest_(row, to, admins) {
  const result = { sent: 0, failed: [] };
  if (!to.length) {
    log_('WARN', `คำขอ ${row.id}: ยังไม่ได้ตั้ง request_admins ใน Settings — ไม่ได้ส่งอีเมลถึง Admin`);
    flushLogs_();
    return result;
  }
  const title = getSettings_().siteTitle;
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
  const fields = [
    ['เลขงาน / โปรเจกต์', row.project], ['ประเภทแบบ', row.doc_type], ['Rev', row.rev || 'ล่าสุด'],
    ['ความเร่งด่วน', row.urgency + (row.need_by ? ` · ต้องการภายใน ${row.need_by}` : '')],
    ['ผู้ขอ', `${row.requester}${row.department ? ` (${row.department})` : ''}`], ['ติดต่อกลับ', row.contact],
    ['ส่งถึง', row.assigned_to || 'ทุกคน'], ['คำที่ค้นก่อนขอ', row.query],
  ];
  to.forEach((admin) => {
    const i = admins.indexOf(admin);
    const link = ackLink_(row.id, i);
    const text = [`${row.kind} ${row.id}${row.urgency === 'ด่วน' ? ' (ด่วน)' : ''}`, '']
      .concat(fields.map(([k, v]) => `${k}: ${v || '-'}`), ['', row.detail || '', '',
        link ? `รับทราบคำขอ: ${link}` : 'ยังไม่ได้ Deploy เว็บแอป — จัดการคำขอใน sheet Requests']).join('\n');
    const html = `<div style="font-family:Arial,sans-serif;font-size:14px;color:#141413;max-width:560px">
      <p style="margin:0 0 4px;color:#6c6a64">${esc(title)}</p>
      <h2 style="margin:0 0 12px;font-size:20px">${esc(row.kind)} ${esc(row.project || '')}${row.urgency === 'ด่วน' ? ' <span style="color:#c64545">· ด่วน</span>' : ''}</h2>
      <table style="border-collapse:collapse;width:100%">${fields.map(([k, v]) =>
        `<tr><td style="padding:4px 12px 4px 0;color:#6c6a64;white-space:nowrap;vertical-align:top">${esc(k)}</td><td style="padding:4px 0">${esc(v || '-')}</td></tr>`).join('')}</table>
      ${row.detail ? `<p style="white-space:pre-wrap;background:#f5f0e8;border-radius:8px;padding:10px 12px">${esc(row.detail)}</p>` : ''}
      ${link ? `<p style="margin:20px 0"><a href="${esc(link)}" style="background:#a9583e;color:#fff;text-decoration:none;padding:12px 20px;border-radius:8px;display:inline-block;font-weight:bold">รับทราบคำขอ</a></p>
      <p style="color:#6c6a64;font-size:12px">กดแล้วสถานะเปลี่ยนเป็น “รับทราบแล้ว” และผู้ขอเห็นข้อความ “${esc(ACK_REPLY)}” · ในหน้าที่เปิดขึ้นเปลี่ยนสถานะต่อ (กำลังดำเนินการ / เสร็จแล้ว / ไม่พบแบบ) และใส่ลิงก์แบบได้</p>`
        : '<p>ยังไม่ได้ Deploy เว็บแอป — จัดการคำขอใน sheet Requests</p>'}
      <p style="color:#6c6a64;font-size:12px">เลขที่คำขอ ${esc(row.id)}</p></div>`;
    try {
      MailApp.sendEmail({ to: admin.email, subject: `[${title}] ${row.kind}: ${row.project || row.doc_type || row.id}${row.urgency === 'ด่วน' ? ' (ด่วน)' : ''}`,
        body: text, htmlBody: html, name: title });
      result.sent++;
    } catch (err) {
      result.failed.push({ email: admin.email, error: err.message });
      log_('WARN', `ส่งอีเมลแจ้งคำขอ ${row.id} ถึง ${admin.email} ไม่สำเร็จ: ${mailErrorHint_(err.message)}`);
    }
  });
  if (result.sent) log_('INFO', `คำขอ ${row.id}: ส่งอีเมลถึง Admin ${result.sent} คน`);
  flushLogs_();
  return result;
}

/** ข้อความ error ของ MailApp + วิธีแก้ */
function mailErrorHint_(message) {
  const m = String(message || '');
  if (/permission|script\.send_mail|authori[sz]/i.test(m)) {
    return `${m} → Script ยังไม่ได้รับสิทธิ์ส่งอีเมล: วางไฟล์ appsscript.json ใหม่จาก dist/ (มี script.send_mail) ` +
      'แล้วรันเมนู "ทดสอบ → ส่งอีเมลถึง Admin" กดอนุญาต จากนั้น Deploy → Manage deployments → New version';
  }
  if (/limit|quota|too many/i.test(m)) return `${m} → ส่งอีเมลเกินโควตาวันนี้ของบัญชีที่ติดตั้ง Script (Gmail ~100 ผู้รับ/วัน) ลองใหม่พรุ่งนี้`;
  if (/invalid email/i.test(m)) return `${m} → ตรวจอีเมลใน Settings → request_admins`;
  return m;
}

/** เมนู "ทดสอบ → ส่งอีเมลถึง Admin": ส่งอีเมลทดสอบถึง Admin ทุกคน แล้วรายงานผลรายคน (ใช้ขอสิทธิ์ส่งอีเมลครั้งแรกด้วย) */
function testAdminEmail() {
  requireOwner_();
  const admins = requestAdmins_();
  if (!admins.length) throw new Error('ยังไม่ได้ตั้ง Admin: sheet Settings → request_admins ใส่อีเมลคั่นด้วย ,');
  const lines = [];
  let quota = null;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (err) { throw new Error(mailErrorHint_(err.message)); }
  const url = webAppUrl_();
  lines.push(`ส่งอีเมลได้อีก ${quota} ผู้รับวันนี้ · ลิงก์เว็บแอป: ${url || '⚠️ ยังไม่ได้ Deploy (ปุ่มรับทราบในอีเมลจะใช้ไม่ได้)'}`, '');
  const title = getSettings_().siteTitle;
  admins.forEach((a) => {
    try {
      MailApp.sendEmail({ to: a.email, subject: `[${title}] ทดสอบอีเมลแจ้งคำขอแบบ`, name: title,
        body: `อีเมลทดสอบจาก ${title}
ถ้าได้รับอีเมลนี้ แปลว่าระบบส่งคำขอแบบถึงคุณได้แล้ว` + (url ? `

หน้าเว็บ: ${url}` : '') });
      lines.push(`✅ ${a.email}`);
    } catch (err) {
      lines.push(`❌ ${a.email} — ${mailErrorHint_(err.message)}`);
    }
  });
  lines.push('', 'ถ้า ✅ แต่ไม่ได้รับ: ดูในโฟลเดอร์ Junk / Quarantine ของ Outlook หรือให้ IT อนุญาตผู้ส่งนี้');
  return lines.join('\n');
}

// ---------- หน้าจัดการคำขอ (เปิดจากอีเมล) ----------

function adminPageHtml_(m) {
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
  const css = `body{margin:0;background:#faf9f5;color:#141413;font:15px/1.55 Inter,"IBM Plex Sans Thai",-apple-system,"Segoe UI",sans-serif}
    .w{max-width:560px;margin:0 auto;padding:32px 16px}.card{background:#fff;border:1px solid #e6dfd8;border-radius:12px;padding:20px 22px}
    h1{font:400 26px/1.25 Georgia,serif;margin:0 0 6px}.muted{color:#6c6a64;font-size:13px}.ok{background:#e3f1ec;color:#24604f;border-radius:8px;padding:10px 12px;margin:0 0 16px}
    .err{background:#f9e3e3;color:#8a2b2b;border-radius:8px;padding:10px 12px}dl{display:grid;grid-template-columns:120px 1fr;gap:6px 12px;margin:14px 0}dt{color:#6c6a64}dd{margin:0}
    .detail{white-space:pre-wrap;background:#f5f0e8;border-radius:8px;padding:10px 12px;margin:0 0 14px}label{display:block;font-weight:500;font-size:13px;margin:12px 0 6px}
    .st{display:flex;flex-wrap:wrap;gap:6px}.st label{margin:0;font-weight:400}.st input{position:absolute;opacity:0}.st span{display:inline-block;padding:7px 12px;border:1px solid #e6dfd8;border-radius:999px;cursor:pointer}
    .st input:checked+span{background:#141413;color:#fff;border-color:#141413}input[type=text],textarea{width:100%;box-sizing:border-box;border:1px solid #e6dfd8;border-radius:8px;padding:9px 11px;font:inherit}
    textarea{height:80px}button{margin-top:16px;height:42px;padding:0 20px;border:0;border-radius:8px;background:#a9583e;color:#fff;font-family:inherit;font-size:14px;font-weight:500;cursor:pointer}#msg{margin-left:10px;font-size:13px}`;
  if (!m.ok) return `<style>${css}</style><div class="w"><div class="card"><h1>เปิดคำขอไม่ได้</h1><p class="err">${esc(m.error)}</p></div></div>`;
  const r = m.req;
  const rows = [['ประเภท', r.kind], ['เลขงาน', r.project], ['ประเภทแบบ', r.doc_type], ['Rev', r.rev || 'ล่าสุด'],
    ['ความเร่งด่วน', r.urgency + (r.need_by ? ' · ภายใน ' + r.need_by : '')], ['ผู้ขอ', r.requester + (r.department ? ` (${r.department})` : '')],
    ['ติดต่อ', r.contact], ['ส่งเมื่อ', r.created_at.replace('T', ' ').slice(0, 16)]];
  return `<style>${css}</style><div class="w">
    ${m.justAcked ? `<p class="ok">✓ รับทราบคำขอแล้ว — ผู้ขอเห็นสถานะ “รับทราบแล้ว” และข้อความ “${esc(ACK_REPLY)}”</p>`
      : `<p class="muted">สถานะปัจจุบัน: <b>${esc(r.status)}</b>${r.handled_by ? ' · โดย ' + esc(r.handled_by) : ''}</p>`}
    <div class="card"><p class="muted" style="margin:0">${esc(r.id)}</p><h1>${esc(r.kind)} ${esc(r.project)}</h1>
      <dl>${rows.map(([k, v]) => `<dt>${esc(k)}</dt><dd>${esc(v || '-')}</dd>`).join('')}</dl>
      ${r.detail ? `<div class="detail">${esc(r.detail)}</div>` : ''}
      <form id="f">
        <label>เปลี่ยนสถานะ</label><div class="st">${REQUEST_STATUSES.slice(1).map((s) =>
          `<label><input type="radio" name="status" value="${esc(s)}" ${s === r.status ? 'checked' : ''}><span>${esc(s)}</span></label>`).join('')}</div>
        <label for="reply">ข้อความถึงผู้ขอ</label><textarea id="reply" name="reply">${esc(r.reply)}</textarea>
        <label for="link">ลิงก์แบบ (เมื่อเพิ่มเข้าระบบแล้ว)</label><input type="text" id="link" name="file_link" value="${esc(r.file_link)}" placeholder="https://…">
        <button type="submit">บันทึก</button><span id="msg"></span></form></div>
    <p class="muted">ผู้ขอดูสถานะได้ที่หน้าเว็บ → ขอแบบ → คำขอของฉัน</p></div>
    <script>
      const auth = ${JSON.stringify(m.auth).replace(/</g, '\\u003c')};
      document.getElementById('f').onsubmit = (e) => {
        e.preventDefault();
        const d = Object.fromEntries(new FormData(e.target));
        const msg = document.getElementById('msg'); msg.textContent = 'กำลังบันทึก…';
        google.script.run.withSuccessHandler((r) => { msg.textContent = '✓ บันทึกแล้ว: ' + r.status; })
          .withFailureHandler((err) => { msg.textContent = err.message; }).adminUpdateRequest(auth, d);
      };
    </script>`;
}

// ==================== WebApp.js ====================

/**
 * หน้าเว็บ (Deploy → Web app) — ชื่อไฟล์ HTML ใน Apps Script ต้องตรงกับชื่อที่ส่งให้ createHtmlOutputFromFile
 * (ตัวพิมพ์เล็ก/ใหญ่มีผล: ไฟล์ "index.html" → 'index')
 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.ack) return ackPage_(p); // ปุ่ม "รับทราบคำขอ" ในอีเมลถึง Admin (Requests.js)
  let title = APP_NAME;
  try { title = getSettings_().siteTitle; } catch (e) { /* ยังไม่ได้ติดตั้ง */ }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // ให้ฝัง (iframe) ในเว็บอื่นได้ เช่นหน้ารวมโปรแกรมของบริษัท — ลิงก์ ?q=… / ?f=… / ?file=… เปิดหน้าที่ต้องการได้ทันที
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==================== Menu.js ====================

/**
 * เมนู "🔎 SearchDocSystem" ใน Google Sheet — ติดตั้ง ตั้งค่า sync และทดสอบ โดยไม่ต้องเข้า Apps Script editor
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🔎 SearchDocSystem')
    .addItem('1. ติดตั้ง / อัปเดตระบบ', 'menuInstall')
    .addItem('2. ตั้งค่า (แหล่งเอกสาร, รหัสเข้าเว็บ)', 'menuSettings')
    .addItem('3. เปิดหน้าเว็บ', 'menuOpenWebApp')
    .addSeparator()
    .addItem('Sync ตอนนี้', 'menuSync')
    .addItem('ลองแตกข้อความไฟล์ที่ล้มเหลวใหม่', 'menuRetryFailed')
    .addSubMenu(ui.createMenu('ทดสอบ')
      .addItem('เชื่อมต่อแหล่งเอกสาร', 'menuTestConnection')
      .addItem('แตกข้อความ (OCR) ไฟล์แรก', 'menuTestExtract')
      .addItem('ส่งอีเมลถึง Admin', 'menuTestEmail'))
    .addToUi();
}

function runMenu_(title, fn) {
  const ui = SpreadsheetApp.getUi();
  try {
    const message = fn();
    if (message) ui.alert(title, message, ui.ButtonSet.OK);
  } catch (err) {
    ui.alert(`${title}: ไม่สำเร็จ`, err.message, ui.ButtonSet.OK);
  }
}

function menuInstall() { runMenu_('ติดตั้งระบบ', () => setup()); }
function menuTestConnection() { runMenu_('ทดสอบเชื่อมต่อแหล่งเอกสาร', () => testConnection()); }
function menuTestExtract() { runMenu_('ทดสอบแตกข้อความ', () => testExtract()); }
function menuTestEmail() { runMenu_('ทดสอบส่งอีเมลถึง Admin', () => testAdminEmail()); }

function menuSync() {
  runMenu_('Sync', () => {
    const r = syncNow();
    if (r.skipped) return 'มีงาน sync อื่นกำลังทำงานอยู่ ลองใหม่ในอีกสักครู่';
    return `ไฟล์ทั้งหมด ${r.total}\nใหม่ ${r.added} · เปลี่ยนแปลง ${r.changed} · ย้าย/เปลี่ยนชื่อ ${r.moved} · ถูกลบ ${r.deleted}\n` +
      `แตกข้อความแล้ว ${r.extracted} · ล้มเหลว ${r.failed}` +
      (r.remaining ? `\nเหลืออีก ${r.remaining} ไฟล์ — ระบบจะทำต่อในรอบถัดไป` : '');
  });
}

function menuRetryFailed() {
  runMenu_('ลองใหม่', () => `ใส่ ${retryFailed()} ไฟล์กลับเข้าคิวแล้ว — จะแตกข้อความในรอบ sync ถัดไป`);
}

function menuOpenWebApp() {
  runMenu_('หน้าเว็บ', () => {
    const url = ScriptApp.getService().getUrl();
    if (!url) {
      return 'ยังไม่ได้ Deploy หน้าเว็บ\n\nที่ Apps Script: การทำให้ใช้งานได้ → การทำให้ใช้งานได้รายการใหม่ → เว็บแอป\n' +
        'ดำเนินการในฐานะ: ฉัน → ทำให้ใช้งานได้';
    }
    const html = HtmlService.createHtmlOutput(
      `<div style="font-family:sans-serif;font-size:14px;line-height:1.6">
        <p>ลิงก์หน้าเว็บ (ส่งให้ผู้ใช้ได้เลย):</p>
        <p><a href="${url}" target="_blank" style="color:#cc785c;word-break:break-all">${url}</a></p>
      </div>`).setWidth(460).setHeight(150);
    SpreadsheetApp.getUi().showModalDialog(html, 'เปิดหน้าเว็บ');
    return '';
  });
}

// ---------- หน้าต่างตั้งค่า ----------

const CONFIG_FIELDS = [
  { key: 'SOURCE', label: 'แหล่งเอกสาร: ลิงก์โฟลเดอร์ Google Drive (หรือลิงก์ OneDrive)', secret: false },
  { key: 'FILE_LIST', label: 'OneDrive แบบไม่มี App จาก IT — ลิงก์ไฟล์รายการ Excel (OneDrive แบบ Anyone with the link หรือ Google Drive)', secret: false },
  { key: 'SITE_PASSWORD', label: 'รหัสเข้าหน้าเว็บค้นหา (ไม่บังคับ)', secret: true },
  { key: 'TENANT_ID', label: 'OneDrive เท่านั้น — Directory (tenant) ID', secret: false },
  { key: 'CLIENT_ID', label: 'OneDrive เท่านั้น — Application (client) ID', secret: false },
  { key: 'CLIENT_SECRET', label: 'OneDrive เท่านั้น — Client secret (Value)', secret: true },
];

function menuSettings() {
  runMenu_('ตั้งค่า', () => {
    requireOwner_();
    const p = props_();
    const esc = (s) => String(s || '').replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
    const fields = CONFIG_FIELDS.map((f) => {
      const current = p.getProperty(f.key);
      return `<label>${esc(f.label)}
        <input name="${f.key}" type="${f.secret ? 'password' : 'text'}" autocomplete="off"
          value="${f.secret ? '' : esc(current)}" placeholder="${f.secret && current ? 'ตั้งไว้แล้ว — เว้นว่างเพื่อใช้ค่าเดิม' : ''}">
      </label>`;
    }).join('');
    const html = HtmlService.createHtmlOutput(`
      <style>
        body { font-family: sans-serif; font-size: 14px; color: #141413; margin: 0; padding: 4px 2px; }
        label { display: block; margin-bottom: 12px; color: #6c6a64; }
        input { display: block; width: 100%; box-sizing: border-box; height: 36px; margin-top: 4px; padding: 0 10px;
          border: 1px solid #e6dfd8; border-radius: 8px; font-size: 14px; color: #141413; }
        p { color: #6c6a64; font-size: 13px; margin: 0 0 14px; }
        button { height: 36px; padding: 0 18px; border: 0; border-radius: 8px; background: #cc785c; color: #fff; font-size: 14px; cursor: pointer; }
        #msg { margin-left: 10px; font-size: 13px; }
      </style>
      <p>Google Drive: กรอกแค่ช่องแรก · OneDrive + ไฟล์รายการ: กรอกช่องแรก (ลิงก์โฟลเดอร์ OneDrive) และช่องที่ 2 ไม่ต้องกรอก 3 ช่องล่าง ·
        ช่องรหัสที่เว้นว่างจะใช้ค่าเดิม · พิมพ์ - เพื่อลบค่า</p>
      <form id="f">${fields}<button type="submit">บันทึก</button><span id="msg"></span></form>
      <script>
        document.getElementById('f').onsubmit = (e) => {
          e.preventDefault();
          const data = Object.fromEntries(new FormData(e.target));
          document.getElementById('msg').textContent = 'กำลังบันทึก…';
          google.script.run
            .withSuccessHandler(() => google.script.host.close())
            .withFailureHandler((err) => { document.getElementById('msg').textContent = err.message; })
            .saveSettingsFromDialog(data);
        };
      </script>`).setWidth(440).setHeight(560);
    SpreadsheetApp.getUi().showModalDialog(html, 'ตั้งค่า SearchDocSystem');
    return '';
  });
}

/** เรียกจากหน้าต่างตั้งค่า — ช่องที่เว้นว่างจะไม่เปลี่ยนค่าเดิม, "-" = ลบค่า */
function saveSettingsFromDialog(values) {
  requireOwner_();
  const p = props_();
  CONFIG_FIELDS.forEach(({ key }) => {
    const v = String((values && values[key]) || '').trim();
    if (v === '-') p.deleteProperty(key);
    else if (v) p.setProperty(key, v);
  });
  CacheService.getScriptCache().remove('graph_token');
  return true;
}

// ==================== Setup.js ====================

/**
 * ติดตั้งระบบและฟังก์ชันทดสอบ — เรียกจากเมนูใน Google Sheet (Menu.js) หรือจาก Apps Script editor
 *   setup()            สร้าง sheet, โฟลเดอร์ใน Drive และ trigger — รันซ้ำได้ ไม่ลบข้อมูลเดิม
 *   testConnection()   ทดสอบเปิดโฟลเดอร์แหล่งเอกสาร + อ่านรายการไฟล์
 *   testExtract()      ทดสอบแตกข้อความ PDF ไฟล์แรก (หรือไฟล์แรกที่รองรับ)
 */

function setup() {
  requireOwner_();
  const ss = getSpreadsheet_();
  const p = props_();
  if (!p.getProperty('SPREADSHEET_ID')) p.setProperty('SPREADSHEET_ID', ss.getId());

  Object.entries(SCHEMA).forEach(([name, headers]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    const existing = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String) : [];
    const used = existing.filter(Boolean);
    // คอลัมน์ใหม่เพิ่มต่อท้ายได้ (sheet เดิมต้องตรงกับส่วนต้นของหัวคอลัมน์)
    if (used.length && (used.length > headers.length || used.join() !== headers.slice(0, used.length).join())) {
      throw new Error(`sheet "${name}" มีหัวคอลัมน์ไม่ตรงกับระบบ — เปลี่ยนชื่อ sheet เดิมก่อนแล้วรันใหม่`);
    }
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#efe9de');
    sheet.getRange(1, 1, sheet.getMaxRows(), headers.length).setNumberFormat('@');
    sheet.setFrozenRows(1);
  });

  // sheet Requests: ช่อง status เป็นรายการให้เลือก
  const req = ss.getSheetByName('Requests');
  if (req && SpreadsheetApp.newDataValidation) {
    req.getRange(2, SCHEMA.Requests.indexOf('status') + 1, req.getMaxRows() - 1, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(REQUEST_STATUSES, true).build());
  }

  const settings = ss.getSheetByName('Settings');
  const keys = settings.getLastRow() > 1 ? settings.getRange(2, 1, settings.getLastRow() - 1, 1).getValues().map((r) => String(r[0])) : [];
  const missing = DEFAULT_SETTINGS.filter(([k]) => !keys.includes(k));
  if (missing.length) settings.getRange(settings.getLastRow() + 1, 1, missing.length, 3).setValues(missing);

  // ลบ sheet ว่างเริ่มต้น (Sheet1 / ชีต1)
  ss.getSheets().forEach((s) => {
    if (!SCHEMA[s.getName()] && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  const root = ensureFolder_(p.getProperty('DRIVE_ROOT_ID'), null, APP_NAME);
  p.setProperty('DRIVE_ROOT_ID', root.getId());
  [['TEXT_FOLDER_ID', 'text'], ['INDEX_FOLDER_ID', 'index'], ['TMP_FOLDER_ID', 'tmp']].forEach(([key, name]) => {
    p.setProperty(key, ensureFolder_(p.getProperty(key), root, name).getId());
  });

  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'runScheduled')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  settingsCache_ = null;
  const minutes = getSettings_().syncIntervalMinutes;
  ScriptApp.newTrigger('runScheduled').timeBased().everyMinutes(minutes).create();

  log_('INFO', `setup เสร็จ: sync ทุก ${minutes} นาที`);
  flushLogs_();

  const need = getSourceKind_() === 'onedrive' && p.getProperty('SOURCE')
    ? ['TENANT_ID', 'CLIENT_ID', 'CLIENT_SECRET'].filter((k) => !p.getProperty(k))
    : (p.getProperty('SOURCE') ? [] : ['แหล่งเอกสาร (ลิงก์โฟลเดอร์ Google Drive)']);
  return [
    '✅ ติดตั้งเสร็จแล้ว',
    `• sheet: ${Object.keys(SCHEMA).join(', ')}`,
    `• โฟลเดอร์ของระบบใน Google Drive: ${root.getUrl()}`,
    `• Sync อัตโนมัติทุก ${minutes} นาที`,
    need.length ? `\nขั้นต่อไป: เมนู "2. ตั้งค่า" — ยังไม่ได้ใส่ ${need.join(', ')}` : '\nขั้นต่อไป: เมนู "ทดสอบ → เชื่อมต่อแหล่งเอกสาร"',
  ].join('\n');
}

function ensureFolder_(id, parent, name) {
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* ถูกลบไปแล้ว สร้างใหม่ */ }
  }
  return parent ? parent.createFolder(name) : DriveApp.createFolder(name);
}

function testConnection() {
  requireOwner_();
  const lines = [];
  const kind = getSourceKind_();
  if (kind === 'onedrive') {
    graphToken_(true);
    lines.push('✅ ขอ token จาก Microsoft Entra ID สำเร็จ');
  }
  const source = describeSource_();
  if (kind === 'list') lines.push(`✅ อ่านไฟล์รายการ "${source.listName}" ได้ · โฟลเดอร์ OneDrive: "${source.name}"`);
  else lines.push(`✅ เปิดโฟลเดอร์ ${sourceLabel_(kind)} ได้: "${source.name}"`);
  const items = listSource_();
  const exts = getSettings_().fileExtensions;
  const supported = items.filter((f) => !f.nameOnly && exts.includes(f.ext)).length;
  if (kind === 'list' && !items.length) {
    lines.push('⚠️ ไม่พบไฟล์ใต้โฟลเดอร์นี้ในไฟล์รายการ — ตรวจว่าคอลัมน์ Folder Path มีชื่อโฟลเดอร์ "' + source.name + '"');
  }
  lines.push(`พบ ${items.length} ไฟล์ (${kind === 'list' ? 'ค้นจากชื่อไฟล์และโฟลเดอร์' : `อ่านเนื้อหาได้ ${supported} ไฟล์`})` +
    `${items.length > 15 ? ' — แสดง 15 ไฟล์แรก' : ''}:`, '');
  items.slice(0, 15).forEach((f) => lines.push(`• ${f.path ? f.path + '/' : ''}${f.name}`));
  return lines.join('\n');
}

function testExtract() {
  requireOwner_();
  if (!sourceCanExtract_()) throw new Error('แหล่งเอกสารแบบไฟล์รายการค้นได้จากชื่อไฟล์และโฟลเดอร์เท่านั้น ไม่มีการแตกข้อความ');
  const exts = getSettings_().fileExtensions;
  const files = listSource_().filter((f) => exts.includes(f.ext));
  const file = files.find((f) => f.ext === 'pdf') || files[0];
  if (!file) throw new Error('ไม่พบไฟล์ชนิดที่รองรับในโฟลเดอร์');
  const started = Date.now();
  const text = extractFromSource_(file);
  const chars = Array.from(text.replace(/\s/g, ''));
  const thai = chars.filter((c) => /[\u0e00-\u0e7f]/.test(c)).length;
  return [
    `ไฟล์: ${file.name}${file.size ? ` (${(file.size / 1024 / 1024).toFixed(2)} MB)` : ''}`,
    `ใช้เวลา ${((Date.now() - started) / 1000).toFixed(1)} วินาที · ได้ ${text.length.toLocaleString()} ตัวอักษร ` +
      `(ภาษาไทย ${chars.length ? Math.round(thai / chars.length * 100) : 0}%)`,
    '',
    '— ข้อความช่วงต้น —',
    text.slice(0, 600) || '(ไม่มีข้อความ)',
  ].join('\n');
}
