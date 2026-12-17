const SHEET_NAME = 'Queue_Log';

function doGet() {
  ensureSheetExists();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('ระบบจัดคิวเข้ารับปูนซีเมนต์')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function ensureSheetExists() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = [
      'Queue_ID', 'Queue_Date', 'CheckIn_Time', 'Truck_Plate',
      'Shop_Name', 'Doc_No', 'Product_Type', 'Quantity',
      'Loading_Bay', 'Status', 'Called_Time', 'Completed_Time', 'Note'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1e293b')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatTime(dateObj) {
  return Utilities.formatDate(dateObj, 'Asia/Bangkok', 'HH:mm:ss');
}

function formatDate(dateObj) {
  return Utilities.formatDate(dateObj, 'Asia/Bangkok', 'yyyy-MM-dd');
}

// 1. ดึงข้อมูลคิวทั้งหมดของวันนี้ (ล่าสุดหรือทั้งหมด)
function getQueueList(onlyToday = true) {
  const sheet = ensureSheetExists();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const todayStr = formatDate(new Date());
  const values = sheet.getRange(2, 1, lastRow - 1, 13).getDisplayValues();
  const list = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (onlyToday && r[1] !== todayStr) continue;
    list.push({
      rowIndex: i + 2,
      queueId: r[0],
      queueDate: r[1],
      checkInTime: r[2],
      truckPlate: r[3],
      shopName: r[4],
      docNo: r[5],
      productType: r[6],
      quantity: r[7],
      loadingBay: r[8],
      status: r[9],
      calledTime: r[10],
      completedTime: r[11],
      note: r[12]
    });
  }
  return list;
}

// 2. รปภ. บันทึกคิวใหม่ (ใช้ LockService ป้องกันเลขคิวซ้ำ)
function addQueue(form) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ensureSheetExists();
    const now = new Date();
    const todayStr = formatDate(now);
    const timeStr = formatTime(now);

    const truckPlate = String(form.truckPlate || '').trim();
    const shopName = String(form.shopName || '').trim();
    const docNo = String(form.docNo || '').trim();
    const productType = String(form.productType || '').trim();
    const note = String(form.note || '').trim();

    if (!truckPlate || !shopName || !docNo) {
      return { ok: false, message: 'กรุณากรอกทะเบียนรถ ชื่อร้าน และเลขที่ใบรับสินค้าให้ครบถ้วน' };
    }

    const lastRow = sheet.getLastRow();
    let countToday = 0;
    if (lastRow >= 2) {
      const existing = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
      for (let i = 0; i < existing.length; i++) {
        if (existing[i][1] === todayStr) {
          countToday++;
          const st = existing[i][9];
          if (existing[i][5] === docNo && st !== 'เสร็จสิ้น' && st !== 'ยกเลิก') {
            return { ok: false, message: `เลขที่ใบรับสินค้า "${docNo}" มีอยู่ในคิวปัจจุบันแล้ว (${existing[i][0]})` };
          }
        }
      }
    }

    const nextNo = String(countToday + 1).padStart(3, '0');
    const queueId = `Q-${nextNo}`;

    sheet.appendRow([
      queueId,
      todayStr,
      timeStr,
      truckPlate,
      shopName,
      docNo,
      productType,
      '', // Quantity (พนักงานกรอกหลังเช็ก SAP)
      '', // Loading_Bay
      'รอเรียก',
      '', // Called_Time
      '', // Completed_Time
      note
    ]);

    return { ok: true, queueId, checkInTime: timeStr };
  } catch (err) {
    return { ok: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

// 3. พนักงานอัปเดตข้อมูลคำสั่งซื้อจาก SAP
function updateOrderDetails(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ensureSheetExists();
    const row = findRowByQueueId(sheet, payload.queueId, payload.queueDate);
    if (!row) return { ok: false, message: 'ไม่พบคิวนี้ในระบบ' };

    if (payload.productType !== undefined) sheet.getRange(row, 7).setValue(payload.productType);
    if (payload.quantity !== undefined) sheet.getRange(row, 8).setValue(payload.quantity);
    if (payload.loadingBay !== undefined) sheet.getRange(row, 9).setValue(payload.loadingBay);
    if (payload.note !== undefined) sheet.getRange(row, 13).setValue(payload.note);

    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// 4. เปลี่ยนสถานะ (รอเรียก / กำลังรับสินค้า / เสร็จสิ้น / ยกเลิก)
function updateQueueStatus(queueId, queueDate, newStatus) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ensureSheetExists();
    const row = findRowByQueueId(sheet, queueId, queueDate);
    if (!row) return { ok: false, message: 'ไม่พบคิวนี้ในระบบ' };

    const nowTime = formatTime(new Date());
    sheet.getRange(row, 10).setValue(newStatus);
    if (newStatus === 'กำลังรับสินค้า') {
      sheet.getRange(row, 11).setValue(nowTime);
    } else if (newStatus === 'เสร็จสิ้น') {
      sheet.getRange(row, 12).setValue(nowTime);
    }
    return { ok: true, time: nowTime };
  } finally {
    lock.releaseLock();
  }
}

function findRowByQueueId(sheet, queueId, queueDate) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const data = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i][0] === queueId && (!queueDate || data[i][1] === queueDate)) {
      return i + 2;
    }
  }
  return null;
}
