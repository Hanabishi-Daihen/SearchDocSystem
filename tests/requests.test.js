const test = require('node:test');
const assert = require('node:assert');
const { createGas } = require('./gas-harness');

function install() {
  const g = createGas();
  g.run('setup()');
  return g;
}
const requests = (g) => g.run(`new Table(getSpreadsheet_(), 'Requests').rows`);
const setSetting = (g, key, value) => {
  const s = g.ss.getSheetByName('Settings');
  for (let r = 2; r <= s.getLastRow(); r++) if (s.cell(r, 1) === key) s.set(r, 2, value);
};

test('ขอแบบ: บันทึกลง sheet Requests, กันสูตร, ส่งอีเมลแจ้งผู้ดูแล, ผู้ขอดูสถานะได้', () => {
  const g = install();
  assert.ok(g.ss.getSheetByName('Requests'), 'setup สร้าง sheet Requests');
  assert.strictEqual(JSON.stringify(g.ss.getSheetByName('Requests').validation.list.slice(0, 2)), '["ใหม่","กำลังดำเนินการ"]');
  setSetting(g, 'request_notify_emails', 'admin@daihen.co.th');

  const form = { kind: 'request', project: 'PP1062D', doc_type: 'Schematic diagram', rev: 'ล่าสุด', urgency: 'urgent',
    need_by: '2026-12-25', detail: '=HYPERLINK("x")\nบรรทัดสอง', requester: 'สมชาย', department: 'Production',
    contact: 'somchai@daihen.co.th', query: 'pp1062d schematic' };
  const { id } = g.run(`submitRequest('', ${JSON.stringify(form)})`);
  assert.match(id, /^R\d{6}-[0-9A-F]{6}$/);

  const [row] = requests(g);
  assert.strictEqual(row.id, id);
  assert.strictEqual(row.kind, 'ขอแบบ');
  assert.strictEqual(row.status, 'ใหม่');
  assert.strictEqual(row.urgency, 'ด่วน');
  assert.strictEqual(row.project, 'PP1062D');
  assert.ok(row.detail.startsWith("'="), 'ข้อความที่ขึ้นต้นด้วย = ต้องไม่กลายเป็นสูตร');
  assert.match(row.detail, /บรรทัดสอง/);

  assert.strictEqual(g.mails.length, 1);
  assert.strictEqual(g.mails[0].to, 'admin@daihen.co.th');
  assert.match(g.mails[0].subject, /ขอแบบ: PP1062D/);
  assert.match(g.mails[0].body, /สมชาย/);

  // ผู้ดูแลตอบใน sheet → ผู้ขอเห็นสถานะ + ลิงก์
  const sheet = g.ss.getSheetByName('Requests');
  const col = (k) => g.run('SCHEMA.Requests').indexOf(k) + 1;
  sheet.set(2, col('status'), 'เสร็จแล้ว');
  sheet.set(2, col('reply'), 'เพิ่มแบบในระบบแล้ว');
  sheet.set(2, col('file_link'), 'https://daihenelectric-my.sharepoint.com/x.pdf');
  const mine = g.run(`getMyRequests('', ${JSON.stringify([id, 'R000000-NOPE'])})`);
  assert.strictEqual(mine.length, 1);
  assert.strictEqual(mine[0].status, 'เสร็จแล้ว');
  assert.strictEqual(mine[0].file_link, 'https://daihenelectric-my.sharepoint.com/x.pdf');
  assert.ok(!('contact' in mine[0]), 'ไม่ส่งข้อมูลติดต่อกลับไปหน้าเว็บ');
});

test('ขอแบบ: ตรวจข้อมูลที่ต้องใส่ และต้องใช้รหัสเข้าเว็บถ้าตั้งไว้', () => {
  const g = install();
  assert.throws(() => g.run(`submitRequest('', { project: 'PP1', contact: 'x' })`), /ชื่อผู้ขอ/);
  assert.throws(() => g.run(`submitRequest('', { project: 'PP1', requester: 'a' })`), /ช่องทางติดต่อ/);
  assert.throws(() => g.run(`submitRequest('', { requester: 'a', contact: 'b' })`), /เลขงาน/);
  assert.strictEqual(g.mails.length, 0);

  g.props.set('SITE_PASSWORD', '1234');
  assert.throws(() => g.run(`submitRequest('bad', { project: 'PP1', requester: 'a', contact: 'b' })`), /SESSION_EXPIRED/);
  assert.throws(() => g.run(`getMyRequests('bad', ['x'])`), /SESSION_EXPIRED/);
});

test('หน้าเว็บฝังใน iframe ได้ และ getAppInfo ส่งลิงก์เว็บแอปสำหรับปุ่มคัดลอกลิงก์', () => {
  const g = install();
  const out = g.run('doGet({ parameter: {} })');
  assert.strictEqual(out.xframe, 'ALLOWALL');
  assert.strictEqual(g.run('getAppInfo()').webAppUrl, 'https://script.google.com/macros/s/APP/exec');
});
