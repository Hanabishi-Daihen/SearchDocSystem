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
  assert.strictEqual(JSON.stringify(g.ss.getSheetByName('Requests').validation.list.slice(0, 2)), '["ใหม่","รับทราบแล้ว"]');
  setSetting(g, 'request_admins', 'admin@daihen.co.th');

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

test('ขอแบบถึง Admin: เลือกคนเดียว / ทุกคน, อีเมลมีปุ่มรับทราบ, กดแล้วสถานะเปลี่ยน, Admin อัปเดตต่อได้', () => {
  const g = install();
  setSetting(g, 'request_admins', 'a1@daihen.co.th, A2@daihen.co.th; a3@daihen.co.th');
  const info = g.run('getAppInfo()');
  assert.strictEqual(JSON.stringify(info.admins), '[{"id":"0","name":"a1"},{"id":"1","name":"a2"},{"id":"2","name":"a3"}]');
  assert.doesNotMatch(JSON.stringify(info), /@daihen/, 'ไม่ส่งอีเมล Admin ไปหน้าเว็บ');

  const base = { project: 'PP1062D', doc_type: 'Schematic diagram', requester: 'ผู้ขอ', contact: 'x@daihen.co.th' };
  const one = g.run(`submitRequest('', ${JSON.stringify(Object.assign({ to: '1' }, base))})`);
  assert.strictEqual(g.mails.length, 1);
  assert.strictEqual(g.mails[0].to, 'a2@daihen.co.th');
  assert.strictEqual(requests(g)[0].assigned_to, 'a2@daihen.co.th');
  g.run(`submitRequest('', ${JSON.stringify(Object.assign({ to: 'all' }, base))})`);
  assert.deepStrictEqual(g.mails.slice(1).map((m) => m.to), ['a1@daihen.co.th', 'a2@daihen.co.th', 'a3@daihen.co.th']);
  assert.strictEqual(requests(g)[1].assigned_to, 'ทุกคน');

  // ปุ่มรับทราบในอีเมล (ลิงก์ของ a2)
  const link = g.mails[0].htmlBody.match(/href="([^"]*\?ack=[^"]+)"/)[1].replace(/&amp;|&#38;/g, '&');
  const params = Object.fromEntries(link.split('?')[1].split('&').map((kv) => kv.split('=').map(decodeURIComponent)));
  assert.strictEqual(params.ack, one.id);
  const page = g.run(`doGet({ parameter: ${JSON.stringify(params)} })`);
  assert.match(page.html, /รับทราบคำขอแล้ว/);
  let row = requests(g)[0];
  assert.strictEqual(row.status, 'รับทราบแล้ว');
  assert.strictEqual(row.handled_by, 'a2@daihen.co.th');
  assert.strictEqual(row.reply, 'Admin ได้รับแจ้งแล้ว จะดำเนินการโดยเร็ว');
  const mine = g.run(`getMyRequests('', ${JSON.stringify([one.id])})`);
  assert.strictEqual(mine[0].status, 'รับทราบแล้ว');
  assert.match(mine[0].reply, /ได้รับแจ้งแล้ว/);

  // กดซ้ำไม่ทับ · อัปเดตจากหน้าจัดการ
  assert.doesNotMatch(g.run(`doGet({ parameter: ${JSON.stringify(params)} })`).html, /รับทราบคำขอแล้ว/);
  const auth = { id: params.ack, a: params.a, sig: params.sig };
  g.run(`adminUpdateRequest(${JSON.stringify(auth)}, { status: 'เสร็จแล้ว', reply: 'เพิ่มแล้ว', file_link: 'https://x/y.pdf' })`);
  row = requests(g)[0];
  assert.strictEqual(row.status, 'เสร็จแล้ว');
  assert.strictEqual(row.file_link, 'https://x/y.pdf');
  assert.throws(() => g.run(`adminUpdateRequest(${JSON.stringify(auth)}, { status: 'เสร็จแล้ว', file_link: 'javascript:alert(1)' })`), /https/);

  // ลายเซ็นผิด / สลับ admin ไม่ได้
  const bad = g.run(`doGet({ parameter: ${JSON.stringify(Object.assign({}, params, { a: '0' }))} })`);
  assert.match(bad.html, /ลิงก์ไม่ถูกต้อง/);
  assert.throws(() => g.run(`adminUpdateRequest(${JSON.stringify(Object.assign({}, auth, { sig: 'x' }))}, { status: 'ยกเลิก' })`), /ลิงก์ไม่ถูกต้อง/);
});

test('sheet Requests รุ่นเดิม (ไม่มีคอลัมน์ assigned_to) อัปเดตด้วยเมนูติดตั้งได้', () => {
  const g = createGas();
  const old = g.run('SCHEMA.Requests').slice(0, -1);
  const sh = g.ss.insertSheet('Requests');
  old.forEach((h, i) => sh.set(1, i + 1, h));
  g.run('setup()');
  assert.strictEqual(sh.cell(1, old.length + 1), 'assigned_to');
});

test('ส่งอีเมลถึง Admin ไม่สำเร็จ: บอกหน้าเว็บ, บันทึก Logs พร้อมวิธีแก้, เมนูทดสอบรายงานรายคน', () => {
  const g = install();
  const base = { project: 'PP1', doc_type: 'x', requester: 'a', contact: 'b' };
  // ยังไม่ได้ตั้ง Admin
  let r = g.run(`submitRequest('', ${JSON.stringify(base)})`);
  assert.strictEqual(r.mailFailed, true);
  assert.throws(() => g.run('testAdminEmail()'), /request_admins/);

  setSetting(g, 'request_admins', 'a1@daihen.co.th,a2@daihen.co.th');
  r = g.run(`submitRequest('', ${JSON.stringify(base)})`);
  assert.strictEqual(r.notified, 2);
  assert.strictEqual(r.mailFailed, false);
  assert.match(g.run('testAdminEmail()'), /ส่งอีเมลได้อีก 97[\s\S]*✅ a1@daihen\.co\.th[\s\S]*✅ a2@daihen\.co\.th/);

  g.mailError.message = 'You do not have permission to call MailApp.sendEmail. Required permissions: https://www.googleapis.com/auth/script.send_mail';
  r = g.run(`submitRequest('', ${JSON.stringify(base)})`);
  assert.strictEqual(r.mailFailed, true);
  assert.strictEqual(r.notified, 0);
  const logs = g.ss.getSheetByName('Logs').data.map((x) => x.join(' ')).join('\n');
  assert.match(logs, /ไม่สำเร็จ[\s\S]*appsscript\.json/);
  assert.throws(() => g.run('testAdminEmail()'), /appsscript\.json/);
});
