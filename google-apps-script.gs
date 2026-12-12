/**
 * โค้ด Google Apps Script สำหรับรับออเดอร์จากเว็บ "ปลาทะเลสด ปากน้ำ"
 *
 * วิธีติดตั้ง (ทำครั้งเดียว):
 * 1. เปิด Google Sheets ที่ต้องการเก็บรายการออเดอร์
 * 2. กดเมนู ส่วนขยาย (Extensions) -> Apps Script
 * 3. ลบโค้ดเดิมออก แล้ววางโค้ดนี้ทั้งหมดลงไป กดบันทึก
 * 4. กด ทำให้ใช้งานได้ (Deploy) -> การทำให้ใช้งานได้รายการใหม่ (New deployment)
 *    - ประเภท (Type): เว็บแอป (Web app)
 *    - ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *    - ผู้มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 * 5. คัดลอก URL ที่ลงท้ายด้วย /exec ไปวางในไฟล์ src/config/webhook.ts (ที่ตัวแปร DEFAULT_WEBHOOK_URL)
 *    หรือใส่ใน Environment Variable ชื่อ VITE_GAS_WEBHOOK_URL บน Netlify แล้ว Deploy ใหม่
 */

const NOTIFY_EMAIL = 'paknamfreshfish@gmail.com';
const SHEET_NAME = 'Orders';

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow([
        'วันเวลา',
        'เลขที่ออเดอร์',
        'ชื่อลูกค้า',
        'เบอร์โทร',
        'วิธีรับสินค้า',
        'ที่อยู่จัดส่ง',
        'รายการสินค้า',
        'ยอดรวมประเมิน (บาท)',
        'หมายเหตุ',
      ]);
    }

    const timeStr = Utilities.formatDate(
      new Date(),
      'Asia/Bangkok',
      'dd/MM/yyyy HH:mm:ss'
    );

    sheet.appendRow([
      timeStr,
      data.orderNo || '-',
      data.customerName || '-',
      "'" + (data.phone || '-'),
      data.deliveryMethod || '-',
      data.address || '-',
      data.itemsSummary || '-',
      data.estimatedTotal || 0,
      data.note || '-',
    ]);

    const subject =
      '[ออเดอร์ใหม่ ' +
      (data.orderNo || '') +
      '] ' +
      (data.customerName || 'ลูกค้า') +
      ' (~฿' +
      (data.estimatedTotal || 0) +
      ')';

    const body =
      'มีออเดอร์ใหม่จากหน้าเว็บ ปลาทะเลสด ปากน้ำ\n\n' +
      (data.orderText ||
        'เลขที่: ' +
          data.orderNo +
          '\nชื่อ: ' +
          data.customerName +
          '\nโทร: ' +
          data.phone +
          '\nรายการ:\n' +
          data.itemsSummary +
          '\nยอดประเมิน: ~฿' +
          data.estimatedTotal);

    MailApp.sendEmail(NOTIFY_EMAIL, subject, body);

    return ContentService.createTextOutput(
      JSON.stringify({ ok: true, orderNo: data.orderNo })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}
