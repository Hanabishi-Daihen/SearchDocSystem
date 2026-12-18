/**
 * คำขอแบบ / แจ้งปัญหาแบบ จากหน้าเว็บ → sheet "Requests" (+ อีเมลแจ้งผู้ดูแล ถ้าตั้ง request_notify_emails)
 *   submitRequest(token, form)   ส่งคำขอ → { id }
 *   getMyRequests(token, ids)    สถานะคำขอของผู้ใช้ (หน้าเว็บเก็บเลขคำขอไว้ในเครื่อง)
 * ผู้ดูแลจัดการใน sheet: เปลี่ยน status, ใส่ reply (ข้อความถึงผู้ขอ) และ file_link (ลิงก์แบบที่เพิ่มแล้ว)
 */

const REQUEST_KINDS = { request: 'ขอแบบ', report: 'แจ้งปัญหาแบบ' };
const REQUEST_STATUSES = ['ใหม่', 'กำลังดำเนินการ', 'เสร็จแล้ว', 'ไม่พบแบบ', 'ยกเลิก'];
const REQUEST_LIMITS = { requester: 80, department: 80, contact: 120, project: 60, doc_type: 80, rev: 30, urgency: 20, need_by: 20, detail: 2000, query: 200, file: 300 };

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
  };
  const sheet = requestsSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet.appendRow(SCHEMA.Requests.map((k) => sheetSafe_(row[k])));
  } finally {
    lock.releaseLock();
  }
  notifyRequest_(row);
  return { id };
}

function getMyRequests(token, ids) {
  checkAccess_(token);
  const want = new Set((Array.isArray(ids) ? ids : []).slice(0, 50).map(String));
  if (!want.size) return [];
  const sheet = requestsSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const cols = SCHEMA.Requests;
  const idx = (k) => cols.indexOf(k);
  return sheet.getRange(2, 1, last - 1, cols.length).getValues()
    .filter((r) => want.has(String(r[idx('id')])))
    .map((r) => {
      const get = (k) => { const x = r[idx(k)]; return x instanceof Date ? x.toISOString() : String(x == null ? '' : x); };
      const link = get('file_link');
      return {
        id: get('id'), created_at: get('created_at'), kind: get('kind'), status: get('status') || REQUEST_STATUSES[0],
        project: get('project'), doc_type: get('doc_type'), reply: get('reply'),
        file_link: /^https:\/\//i.test(link) ? link : '', updated_at: get('updated_at'),
      };
    });
}

function requestsSheet_() {
  const sheet = getSpreadsheet_().getSheetByName('Requests');
  if (!sheet) throw new Error('ยังไม่มี sheet Requests — ผู้ดูแลต้องรันเมนู "1. ติดตั้ง / อัปเดตระบบ" อีกครั้ง');
  return sheet;
}

/** กันสูตรใน Sheet: ข้อความที่ขึ้นต้นด้วย = + - @ ให้เป็นข้อความธรรมดา */
function sheetSafe_(v) {
  const s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function notifyRequest_(row) {
  const to = String(getSettings_().requestNotifyEmails || '').trim();
  if (!to) return;
  try {
    const lines = [
      `${row.kind} ${row.id}${row.urgency === 'ด่วน' ? ' (ด่วน)' : ''}`,
      `งาน/โปรเจกต์: ${row.project || '-'}`, `ประเภทแบบ: ${row.doc_type || '-'}`, `Rev: ${row.rev || '-'}`,
      `ต้องการภายใน: ${row.need_by || '-'}`, `ผู้ขอ: ${row.requester} (${row.department || '-'}) · ติดต่อ: ${row.contact}`,
      '', row.detail || '', '', `คำที่ค้นก่อนขอ: ${row.query || '-'}`, '',
      `จัดการคำขอ (เปลี่ยน status / ใส่ reply, file_link): ${getSpreadsheet_().getUrl()}`,
    ];
    MailApp.sendEmail({
      to,
      subject: `[${getSettings_().siteTitle}] ${row.kind}: ${row.project || row.doc_type || row.id}`,
      body: lines.join('\n'),
      name: getSettings_().siteTitle,
    });
  } catch (err) {
    log_('WARN', `ส่งอีเมลแจ้งคำขอ ${row.id} ไม่สำเร็จ: ${err.message}`);
    flushLogs_();
  }
}
