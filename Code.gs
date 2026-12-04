// ไฟล์ Code.gs สำหรับ Google Apps Script
// ชื่อสเปรดชีตแนะนำ: ระบบบันทึกรายรับ-รายจ่าย

const SHEET_LOG = 'บันทึกรายการ';
const SHEET_SUMMARY = 'สรุปภาพรวม';

function doGet(e) {
  setupSheets();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ระบบบันทึกรายรับ-รายจ่าย')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// สร้างชีต บันทึกรายการ และ สรุปภาพรวม อัตโนมัติหากยังไม่มี
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let logSheet = ss.getSheetByName(SHEET_LOG);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOG);
    const headers = ['รหัสรายการ', 'วันที่', 'ประเภท', 'หมวดหมู่', 'รายละเอียด', 'จำนวนเงิน', 'ช่องทางชำระเงิน', 'เวลาที่บันทึก'];
    logSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    logSheet.setFrozenRows(1);
  }

  let sumSheet = ss.getSheetByName(SHEET_SUMMARY);
  if (!sumSheet) {
    sumSheet = ss.insertSheet(SHEET_SUMMARY);
    sumSheet.getRange('A1:B1').setValues([['รายการสรุปภาพรวม', 'จำนวนเงิน (บาท)']]).setFontWeight('bold');
    sumSheet.getRange('A2:B4').setValues([
      ['รายรับรวมทั้งหมด', '=SUMIF(บันทึกรายการ!C:C, "รายรับ", บันทึกรายการ!F:F)'],
      ['รายจ่ายรวมทั้งหมด', '=SUMIF(บันทึกรายการ!C:C, "รายจ่าย", บันทึกรายการ!F:F)'],
      ['ยอดคงเหลือสุทธิ', '=B2-B3']
    ]);
    sumSheet.getRange('B2:B4').setNumberFormat('#,##0.00');
  }
}

// ดึงข้อมูลทั้งหมดส่งให้หน้าเว็บ
function getTransactions() {
  setupSheets();
  setupCardColumns();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_LOG);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
  return values.map(row => ({
    id: String(row[0]),
    date: toDateText(row[1]),
    type: String(row[2]),
    category: String(row[3]),
    note: String(row[4]),
    amount: Number(row[5]) || 0,
    paymentMethod: String(row[6] || DEFAULT_ACCOUNT),
    status: String(row[8] || ''),
    paidAccount: String(row[9] || ''),
    paidDate: row[10] ? toDateText(row[10]) : '',
    installmentId: String(row[11] || '')
  }));
}

// เพิ่มรายการใหม่ลงชีต บันทึกรายการ
function addTransaction(item) {
  setupSheets();
  setupCardColumns();
  const amount = Number(item.amount);
  if (!(amount > 0)) throw new Error('จำนวนเงินไม่ถูกต้อง');
  const isCard = CARDS.indexOf(item.paymentMethod) !== -1;
  if (isCard && item.type !== 'รายจ่าย') throw new Error('บัตรใช้ได้เฉพาะรายจ่าย');

  withLock(() => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
    sheet.appendRow([
      item.id,
      item.date,
      item.type,
      safeText(item.category),
      safeText(item.note),
      amount,
      item.paymentMethod,
      nowText(),
      isCard ? STATUS_HOLD : '',
      '',
      '',
      ''
    ]);
  });
  return getTransactions();
}

// ลบรายการตามรหัสรายการ
function deleteTransaction(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_LOG);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      break;
    }
  }
  return getTransactions();
}

// ===== บัญชี / บัตรเครดิต / ผ่อนชำระ =====
const SHEET_INSTALL = 'ผ่อนชำระ';
const ACCOUNTS = ['กสิกร', 'กรุงศรี', 'กรุงไทย', 'เงินสด'];
const DEFAULT_ACCOUNT = 'กสิกร';
const CARDS = ['UOB Prefer', 'UOB One', 'KTC 1', 'KTC 2', 'บัตร KBank', 'ShopeePay'];
const STATUS_HOLD = 'ค้างจ่าย';
const STATUS_PAID = 'จ่ายแล้ว';

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function nowText() {
  return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
}

function todayText() {
  return nowText().slice(0, 10);
}

function toDateText(value) {
  return value instanceof Date ? Utilities.formatDate(value, 'Asia/Bangkok', 'yyyy-MM-dd') : String(value);
}

function safeText(value) {
  const text = String(value || '');
  return /^[=+@-]/.test(text) ? "'" + text : text;
}

function assertAccount(account) {
  if (ACCOUNTS.indexOf(account) === -1) throw new Error('ไม่พบบัญชีที่เลือก');
}

function setupCardColumns() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
  if (sheet.getMaxColumns() < 12) sheet.insertColumnsAfter(sheet.getMaxColumns(), 12 - sheet.getMaxColumns());
  const range = sheet.getRange(1, 9, 1, 4);
  if (range.getValues()[0].join('') === '') {
    range.setValues([['สถานะ', 'บัญชีที่ตัดจ่าย', 'วันที่ตัดจ่าย', 'รหัสผ่อน']]).setFontWeight('bold');
  }
}

function getInstallSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_INSTALL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_INSTALL);
    sheet.getRange(1, 1, 1, 10).setValues([['รหัสผ่อน', 'ชื่อรายการ', 'หมวดหมู่', 'บัตร/ผู้ให้ผ่อน', 'ยอดรวม', 'จำนวนงวด', 'ค่างวด', 'วันครบรอบ', 'เดือนเริ่ม', 'จ่ายมาก่อนแล้ว (งวด)']]).setFontWeight('bold');
    sheet.getRange('I:I').setNumberFormat('@');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function toDueDay(value) {
  if (!(value instanceof Date)) return Number(value) || 1;
  const p = Utilities.formatDate(new Date(value.getTime() + 12 * 3600 * 1000), 'Asia/Bangkok', 'yyyy-MM-dd').split('-').map(Number);
  if (p[0] > 1900) return p[2];
  return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
}

function getInstallments() {
  const sheet = getInstallSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const paid = {};
  getTransactions().forEach(t => {
    if (t.installmentId) paid[t.installmentId] = (paid[t.installmentId] || 0) + 1;
  });
  return sheet.getRange(2, 1, lastRow - 1, 10).getValues().map(r => ({
    id: String(r[0]),
    name: String(r[1]),
    category: String(r[2]),
    provider: String(r[3]),
    total: Number(r[4]) || 0,
    months: Number(r[5]) || 0,
    perMonth: Number(r[6]) || 0,
    dueDay: toDueDay(r[7]),
    startMonth: r[8] instanceof Date ? toDateText(r[8]).slice(0, 7) : String(r[8]),
    paidCount: (Number(r[9]) || 0) + (paid[String(r[0])] || 0)
  }));
}

function addInstallment(data) {
  const total = Number(data.total);
  const months = Math.floor(Number(data.months));
  const dueDay = Math.floor(Number(data.dueDay));
  const paidBefore = Math.floor(Number(data.paidBefore) || 0);
  if (!data.name || !(total > 0) || !(months >= 1)) throw new Error('ข้อมูลผ่อนไม่ครบ');
  if (!(dueDay >= 1 && dueDay <= 31)) throw new Error('วันครบรอบต้องอยู่ระหว่าง 1-31');
  if (paidBefore < 0 || paidBefore >= months) throw new Error('จำนวนงวดที่จ่ายแล้วไม่ถูกต้อง');
  const perMonth = Number(data.perMonth) > 0 ? Number(data.perMonth) : Math.round(total * 100 / months) / 100;

  withLock(() => {
    const sheet = getInstallSheet();
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, 10).setValues([[
      'INS-' + Date.now(), safeText(data.name), safeText(data.category), safeText(data.provider),
      total, months, perMonth, dueDay, data.startMonth, paidBefore
    ]]);
  });
  return getInstallments();
}

function payInstallment(id, account, expectedPaidCount) {
  assertAccount(account);
  setupCardColumns();
  withLock(() => {
    const plan = getInstallments().filter(p => p.id === String(id))[0];
    if (!plan) throw new Error('ไม่พบรายการผ่อน');
    if (plan.paidCount !== Number(expectedPaidCount)) throw new Error('ข้อมูลเปลี่ยนแล้ว กรุณารีเฟรช');
    if (plan.paidCount >= plan.months) throw new Error('ผ่อนครบแล้ว');
    const no = plan.paidCount + 1;
    const amount = no === plan.months
      ? Math.round((plan.total - plan.perMonth * (plan.months - 1)) * 100) / 100
      : plan.perMonth;
    const today = todayText();
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG).appendRow([
      'TXN-' + Date.now(), today, 'รายจ่าย', safeText(plan.category),
      safeText('ผ่อน ' + plan.name + ' งวด ' + no + '/' + plan.months),
      amount, account, nowText(), STATUS_PAID, account, today, plan.id
    ]);
  });
  return { transactions: getTransactions(), installments: getInstallments() };
}

function payCardItems(ids, account) {
  assertAccount(account);
  setupCardColumns();
  withLock(() => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const rows = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
    const today = todayText();
    rows.forEach((r, i) => {
      if (ids.indexOf(String(r[0])) !== -1 && r[8] === STATUS_HOLD) {
        sheet.getRange(i + 2, 9, 1, 3).setValues([[STATUS_PAID, account, today]]);
      }
    });
  });
  return getTransactions();
}
