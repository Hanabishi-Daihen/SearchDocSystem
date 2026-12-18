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
