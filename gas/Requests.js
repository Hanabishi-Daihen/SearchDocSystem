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
