const test = require('node:test');
const assert = require('node:assert');
const zlib = require('node:zlib');
const { createGas } = require('./gas-harness');

const ROOT_LINK = 'https://daihenelectric-my.sharepoint.com/:f:/r/personal/premwit_daihen_co_th/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Fpremwit%5Fdaihen%5Fco%5Fth%2FDocuments%2FPublic%2F3%20CONTROL%20DRAWINGS&share=cgrcABC';
const SP = 'https://daihenelectric-my.sharepoint.com/personal/premwit_daihen_co_th/Documents';

function install(values, mimeType) {
  const g = createGas();
  ['TENANT_ID', 'CLIENT_ID', 'CLIENT_SECRET'].forEach((k) => g.props.delete(k));
  g.props.set('SOURCE', ROOT_LINK);
  g.props.set('FILE_LIST', 'https://drive.google.com/file/d/LISTFILE0123456789/view?usp=sharing');
  g.listSheets.set('LISTFILE0123456789', { name: 'drawings.xlsx', mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', values });
  g.run('setup()');
  return g;
}

function indexDocs(g) {
  const meta = g.run('getIndexMeta("")');
  const docs = [];
  for (let n = 0; n < meta.chunks; n++) {
    const b64 = g.run(`getIndexChunk("", ${JSON.stringify(meta.version)}, ${n})`);
    docs.push(...JSON.parse(zlib.gunzipSync(Buffer.from(b64, 'base64')).toString('utf8')));
  }
  return docs;
}

// ตามที่ Excel Power Query "From SharePoint Folder" ให้มา
const HEADER = ['Content', 'Name', 'Extension', 'Date accessed', 'Date modified', 'Date created', 'Folder Path'];
const row = (name, folder, date) => ['[Binary]', name, '.' + name.split('.').pop(), '', new Date(date), '', folder];

test('ไฟล์รายการจาก Power Query (SharePoint): ไม่ต้องใช้ App จาก IT, สร้างลิงก์ OneDrive จาก path, ข้ามไฟล์นอกโฟลเดอร์', () => {
  const g = install([
    HEADER,
    row('PP24015-E02 Control Schematic Rev.C.pdf', `${SP}/Public/3 CONTROL DRAWINGS/PPxxxxx Projects/PP24015/`, '2026-12-01T03:00:00Z'),
    row('PP24015 BOM.xlsx', `${SP}/Public/3 CONTROL DRAWINGS/PPxxxxx Projects/PP24015/`, '2026-11-01T03:00:00Z'),
    row('Notes.pdf', `${SP}/Public/3 CONTROL DRAWINGS/`, '2026-10-01T03:00:00Z'),
    row('config.json', `${SP}/Public/3 CONTROL DRAWINGS/_DocPortal/`, '2026-10-01T03:00:00Z'),
    row('Private.docx', `${SP}/Private/`, '2026-10-01T03:00:00Z'),
  ]);
  assert.strictEqual(g.run('getSourceKind_()'), 'list');
  assert.match(g.run('testConnection()'), /อ่านไฟล์รายการ "drawings\.xlsx" ได้ · โฟลเดอร์ OneDrive: "3 CONTROL DRAWINGS"[\s\S]*พบ 4 ไฟล์/);

  const r = g.run('syncNow()');
  assert.strictEqual(r.total, 4, 'Private.docx อยู่นอกโฟลเดอร์ ต้องไม่นับ');
  assert.strictEqual(r.extracted, 0);
  assert.strictEqual(g.onedrive.requests.length, 0, 'ต้องไม่เรียก Microsoft Graph');
  assert.strictEqual(g.listCopies.size, 0, 'ลบ Google Sheet ชั่วคราวที่แปลงจาก xlsx แล้ว');

  const docs = indexDocs(g);
  const byName = Object.fromEntries(docs.map((d) => [d.n, d]));
  assert.deepStrictEqual(Object.keys(byName).sort(), ['Notes.pdf', 'PP24015 BOM.xlsx', 'PP24015-E02 Control Schematic Rev.C.pdf']);
  const d = byName['PP24015-E02 Control Schematic Rev.C.pdf'];
  assert.strictEqual(d.p, 'PPxxxxx Projects/PP24015');
  assert.strictEqual(d.m, '2026-12-01T03:00:00.000Z');
  assert.strictEqual(d.u, `${SP}/Public/3%20CONTROL%20DRAWINGS/PPxxxxx%20Projects/PP24015/PP24015-E02%20Control%20Schematic%20Rev.C.pdf`);
  assert.strictEqual(byName['Notes.pdf'].p, '');

  const info = g.run('getAppInfo()');
  assert.strictEqual(info.sourceKind, 'list');
  assert.strictEqual(info.sourceName, '3 CONTROL DRAWINGS');
  assert.strictEqual(info.rootUrl, `${SP}/Public/3%20CONTROL%20DRAWINGS`);
  assert.throws(() => g.run('testExtract()'), /ค้นได้จากชื่อไฟล์และโฟลเดอร์เท่านั้น/);
});

test('ไฟล์รายการ (Google Sheet, path บนเครื่องจาก From Folder): id คงที่, อัปเดตวันที่/ลบไฟล์ได้ในรอบถัดไป', () => {
  const local = 'C:\\Users\\premwit\\OneDrive - DAIHEN\\Public\\3 CONTROL DRAWINGS\\';
  const values = [
    ['Name', 'Extension', 'Date modified', 'Folder Path'],
    ['RP25001-E01 Single Line Diagram Rev.A.pdf', '.pdf', new Date('2026-09-01T00:00:00Z'), local + 'RPxxxxx Projects\\RP25001\\'],
    ['RP25001 Panel.dwg', '.dwg', new Date('2026-09-02T00:00:00Z'), local + 'RPxxxxx Projects\\RP25001\\'],
  ];
  const g = install(values, 'application/vnd.google-apps.spreadsheet');
  g.run('syncNow()');
  const first = indexDocs(g);
  assert.strictEqual(first.length, 2);
  assert.strictEqual(first.find((x) => x.e === 'dwg').p, 'RPxxxxx Projects/RP25001');

  values[2][2] = new Date('2026-12-15T00:00:00Z'); // แก้ไฟล์ DWG
  values.splice(1, 1); // ลบ PDF
  const r = g.run('syncNow()');
  assert.strictEqual(r.changed, 1);
  assert.strictEqual(r.deleted, 1);
  const second = indexDocs(g);
  assert.strictEqual(second.length, 1);
  assert.strictEqual(second[0].i, first.find((x) => x.e === 'dwg').i, 'id ของไฟล์เดิมต้องไม่เปลี่ยน');
  assert.strictEqual(second[0].m, '2026-12-15T00:00:00.000Z');
});

test('ไฟล์รายการ: ลิงก์ OneDrive แบบสั้น /:f:/g/ และไฟล์ที่ไม่มีคอลัมน์ที่ต้องใช้ แจ้งวิธีแก้', () => {
  const g = install([['Name', 'Folder Path']]);
  g.props.set('SOURCE', 'https://daihenelectric-my.sharepoint.com/:f:/g/personal/premwit_daihen_co_th/EabcDEF?e=xyz');
  assert.throws(() => g.run('testConnection()'), /id=\/personal/);

  const h = install([['Title', 'Url'], ['a', 'b']]);
  assert.throws(() => h.run('testConnection()'), /ไม่มีคอลัมน์ Name และ Folder Path/);
});

test('ไฟล์รายการใน OneDrive (Anyone with the link): ตาม redirect พร้อม cookie, ลองแบบ download.aspx, แจ้งเมื่อต้อง login', () => {
  const HOST = 'https://daihenelectric-my.sharepoint.com';
  const LINK = `${HOST}/:x:/g/personal/premwit_daihen_co_th/cQoTpABC?rtime=6QrPRatc30g`;
  const SHORT = `${HOST}/:x:/g/personal/premwit_daihen_co_th/cQoTpABC`;
  const DL = `${HOST}/personal/premwit_daihen_co_th/_layouts/15/download.aspx`;
  const values = [HEADER, row('Control Drawing EDP0259.pdf', `${SP}/Public/3 CONTROL DRAWINGS/EDPxxx Projects/`, '2013-06-28T06:08:00Z')];
  const xlsx = { code: 200, raw: 'LISTJSON:' + JSON.stringify(values),
    headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition': "attachment; filename*=UTF-8''DocumentLoad.xlsx" } };
  const html = (title) => ({ code: 200, raw: `<html><head><title>${title}</title></head></html>`, headers: { 'Content-Type': 'text/html; charset=utf-8' } });
  const g = install([['x']]);
  g.props.set('FILE_LIST', LINK);
  let mode = 'cookie';
  g.onedrive.publicLinks = {
    // ลิงก์แชร์: ตั้ง cookie ผู้เยี่ยมชมแล้ว redirect (path แบบไม่มี host) ไปหน้าดาวน์โหลด
    [SHORT]: () => (mode === 'login'
      ? { code: 302, headers: { Location: 'https://login.microsoftonline.com/common/oauth2/authorize?x=1' } }
      : mode === 'shareonly' ? html('Working...')
      : { code: 302, headers: { 'Set-Cookie': ['FedAuth=guest123; path=/; secure', 'rtFa=xyz; path=/'], Location: '/personal/premwit_daihen_co_th/_layouts/15/download.aspx?UniqueId=1' } }),
    // หน้าดาวน์โหลดให้ไฟล์เฉพาะเมื่อส่ง cookie มาด้วย
    [DL]: (url, opts) => (mode === 'login' ? { code: 302, headers: { Location: 'https://login.microsoftonline.com/common/oauth2/authorize?x=2' } }
      : (opts.headers && /FedAuth=guest123/.test(opts.headers.Cookie || '')) || /share=cQoTpABC/.test(url) ? xlsx : html('Sign in to your account')),
    'https://login.microsoftonline.com/common': () => html('Sign in to your account'),
  };

  assert.match(g.run('testConnection()'), /อ่านไฟล์รายการ "DocumentLoad\.xlsx" ได้[\s\S]*พบ 1 ไฟล์/);
  assert.strictEqual(g.onedrive.publicRequests[0], SHORT + '?download=1', 'ตัด ?rtime=… ออกแล้วเติม download=1');
  assert.strictEqual(g.run('syncNow()').total, 1);
  const doc = indexDocs(g)[0];
  assert.strictEqual(doc.p, 'EDPxxx Projects', 'ไฟล์ที่อยู่ในโฟลเดอร์กลุ่มโดยตรง');
  assert.strictEqual(g.listCopies.size, 0, 'ลบ Google Sheet ชั่วคราวแล้ว');
  assert.strictEqual(g.onedrive.requests.length, 0, 'ไม่เรียก Microsoft Graph');

  mode = 'shareonly'; // ?download=1 ได้หน้าเว็บ → ลอง download.aspx?share=<token>
  assert.strictEqual(g.run('syncNow()').total, 1);
  assert.ok(g.onedrive.publicRequests.includes(`${DL}?share=cQoTpABC`));

  mode = 'login';
  assert.throws(() => g.run('syncNow()'), /ต้อง login[\s\S]*Anyone with the link/);
});

test('ลิงก์แชร์ของโฟลเดอร์สำหรับเปิดไฟล์โดยไม่ต้อง login: จาก Settings หรือช่องแหล่งเอกสาร (เฉพาะ sharepoint.com)', () => {
  const g = install([HEADER]);
  assert.strictEqual(g.run('getAppInfo()').shareLink, ROOT_LINK, 'แหล่งเอกสารเป็นลิงก์แชร์ (share=) → ใช้ลิงก์นี้');
  const s = g.ss.getSheetByName('Settings');
  const setRow = (v) => { for (let r = 2; r <= s.getLastRow(); r++) if (s.cell(r, 1) === 'onedrive_share_link') s.set(r, 2, v); };
  setRow('https://daihenelectric-my.sharepoint.com/:f:/g/personal/premwit_daihen_co_th/EabcXYZ');
  assert.match(g.run('getAppInfo()').shareLink, /\/:f:\/g\/.*EabcXYZ$/, 'ค่าใน Settings มาก่อน');
  setRow('https://evil.example.com/:f:/g/x');
  assert.strictEqual(g.run('getAppInfo()').shareLink, '', 'ไม่ใช่ sharepoint.com → ไม่ส่ง');
  setRow('');
  g.props.set('SOURCE', 'https://daihenelectric-my.sharepoint.com/my?id=%2Fpersonal%2Fpremwit%5Fdaihen%5Fco%5Fth%2FDocuments%2FPublic');
  assert.strictEqual(g.run('getAppInfo()').shareLink, '', 'URL จาก browser ที่ไม่ใช่ลิงก์แชร์ → ไม่มี');
});
