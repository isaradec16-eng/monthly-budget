/**
 * Google Apps Script API สำหรับ "แผนการเงินรายเดือน" (ซิงค์ 2 ทางกับ Google Sheets + สแกนใบเสร็จอัตโนมัติจาก Google Drive)
 *
 * ความสามารถหลัก:
 * 1. ซิงค์ 2 ทางกับแท็บปี ("69", "70", "71", ...) โดยตรวจจับจำนวนแถวรายจ่ายอัตโนมัติ (รองรับทั้ง 12 แถว และ 13+ แถวที่มี "ค่าอาหาร")
 * 2. อ่านไฟล์รูปภาพ/PDF สลิปและใบเสร็จจากโฟลเดอร์ Google Drive อัตโนมัติด้วย Gemini Vision API
 * 3. แจกแจงรายละเอียดลงแท็บ "ใบเสร็จ" พร้อมลิงก์ไฟล์ และบวกยอดเข้าแถว "ค่าอาหาร" / "อื่นๆ" / "ค่าน้ำมัน" ในแท็บปีให้อัตโนมัติ
 * 4. กันการอ่านซ้ำด้วย Drive File ID + Script Lock + ตั้ง Trigger ทำงานอัตโนมัติทุก 10 นาทีได้จากเมนูในชีต
 *
 * วิธีติดตั้ง / อัปเดตใน Google Sheets:
 * 1. เปิด Google Sheet ของคุณ → เมนู ส่วนขยาย (Extensions) → Apps Script
 * 2. วางโค้ดนี้แทนที่โค้ดเดิมทั้งหมด แล้วกดบันทึก (Ctrl+S)
 * 3. รีเฟรชหน้า Google Sheet จะมีเมนู "🧾 ใบเสร็จอัตโนมัติ" ขึ้นมาด้านบน
 *    - กด "🔑 ตั้งค่า Gemini API Key" แล้วใส่ API Key (ขอฟรีได้ที่ https://aistudio.google.com/apikey)
 *    - กด "⏰ เปิดระบบสแกนอัตโนมัติ (ทุก 10 นาที)"
 * 4. กด "ทำให้ใช้งานได้" (Deploy) → "จัดการการทำให้ใช้งานได้" (Manage deployments) → แก้ไขเป็นเวอร์ชันใหม่ (หรือ New deployment)
 *    - ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 */

// จับคู่ปี พ.ศ. กับชื่อแท็บใน Google Sheet ของคุณ (แก้ชื่อแท็บได้ที่นี่)
const YEAR_SHEETS = [
  { year: '2569', sheetName: '69' },
  { year: '2569', sheetName: '69Detal' },
  { year: '2570', sheetName: '70' }
];

// (ไม่บังคับ) ตั้งรหัสผ่าน PIN เพื่อความปลอดภัย เช่น '1234' (ปล่อยว่างไว้หากไม่ต้องการ)
const API_PIN = '';

// รหัส Google Sheet สำรอง (ช่วยให้ Trigger อัตโนมัติเปิดชีตได้เสมอ)
const FALLBACK_SPREADSHEET_ID = '1075Sz1wFQmMm5IXeVJjrHyRV4OHdiOxYw78sIFuR8IU';

// ค่าเริ่มต้นสำหรับระบบสแกนใบเสร็จจาก Google Drive
const DEFAULT_RECEIPT_FOLDER_ID = '1YhxlMWEi4cG42be900g-PNoxNxSoAD9z';
const DEFAULT_RECEIPT_CUTOFF_DAY = 25; // ตัดรอบบัญชีวันที่ 25: ใบเสร็จตั้งแต่วันที่ 25 เป็นต้นไปจะถูกนับเป็นรายจ่ายของเดือนถัดไป
const DEFAULT_GEMINI_MODEL = 'gemini-3.8-flash';
const GEMINI_FALLBACK_MODELS = ['gemini-3.8-flash', 'gemini-3-flash-preview', 'gemini-2.5-flash', 'gemini-2.0-flash'];
const RECEIPT_SHEET_NAME = 'ใบเสร็จ';
const RECEIPT_MAX_FILES_PER_RUN = 8;
const RECEIPT_MAX_BYTES = 15 * 1024 * 1024; // 15 MB
const SUPPORTED_RECEIPT_MIMES = [
  'image/jpeg',
  'image/jpg',
  'image/png',
  'image/webp',
  'image/heic',
  'image/heif',
  'application/pdf'
];

const META_SHEET_NAME = 'AppSyncMeta';
const ESSENTIAL_CONFIG_KEY = 'config_essential';
const RECEIPT_STATUS_KEY = 'receipt_scan_status';
const TIMEZONE = 'Asia/Bangkok';
const PURE_MATH_RE = /^=[0-9+\-*/().\s]+$/;

const THAI_MONTHS = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
];

const THAI_MONTHS_SHORT = [
  'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.',
  'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'
];

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAuthorized(pin) {
  if (!API_PIN) return true;
  return String(pin || '') === String(API_PIN);
}

function parseNumber(val) {
  if (val === '' || val === null || val === undefined) return 0;
  if (typeof val === 'number') return isFinite(val) ? Math.round(val * 100) / 100 : 0;
  const cleaned = String(val).replace(/,/g, '').trim();
  const n = parseFloat(cleaned);
  return isFinite(n) ? Math.round(n * 100) / 100 : 0;
}

function formatAmountForFormula(n) {
  const rounded = Math.round(Number(n) * 100) / 100;
  return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
}

function getTargetSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  if (FALLBACK_SPREADSHEET_ID) return SpreadsheetApp.openById(FALLBACK_SPREADSHEET_ID);
  throw new Error('ไม่สามารถเปิด Google Sheet ได้');
}

/**
 * เมนูใน Google Sheets สำหรับตั้งค่าและรันระบบอ่านใบเสร็จอัตโนมัติ
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('🧾 ใบเสร็จอัตโนมัติ')
      .addItem('🔍 สแกนใบเสร็จใหม่จาก Drive ทันที', 'manualScanFromMenu')
      .addSeparator()
      .addItem('🔑 ตั้งค่า Gemini API Key', 'promptSetGeminiApiKey')
      .addItem('📁 ตั้งค่า Google Drive Folder ID', 'promptSetReceiptFolderId')
      .addItem('📅 ตั้งค่าวันตัดรอบใบเสร็จ (เริ่มต้นวันที่ 25)', 'promptSetReceiptCutoffDay')
      .addSeparator()
      .addItem('⏰ เปิดระบบสแกนอัตโนมัติ (ทุก 10 นาที)', 'setupReceiptTrigger')
      .addItem('⏹️ ปิดระบบสแกนอัตโนมัติ', 'removeReceiptTriggers')
      .addToUi();
  } catch (e) {}
}

function getReceiptConfig() {
  const props = PropertiesService.getScriptProperties();
  const rawCut = parseInt(String(props.getProperty('RECEIPT_CUTOFF_DAY') || ''), 10);
  const cutoffDay = (rawCut >= 1 && rawCut <= 31) ? rawCut : DEFAULT_RECEIPT_CUTOFF_DAY;
  return {
    apiKey: String(props.getProperty('GEMINI_API_KEY') || '').trim(),
    folderId: String(props.getProperty('RECEIPT_FOLDER_ID') || DEFAULT_RECEIPT_FOLDER_ID).trim(),
    model: String(props.getProperty('GEMINI_MODEL') || DEFAULT_GEMINI_MODEL).trim(),
    cutoffDay: cutoffDay
  };
}

function promptSetReceiptCutoffDay() {
  const ui = SpreadsheetApp.getUi();
  const cfg = getReceiptConfig();
  const res = ui.prompt(
    'ตั้งค่าวันตัดรอบใบเสร็จ',
    'กรอกวันที่เริ่มตัดรอบไปเดือนถัดไป (1-31)\nเช่น 25 = ใบเสร็จตั้งแต่วันที่ 25 พ.ย. เป็นต้นไปจะนับเป็นรายจ่ายของเดือน ธ.ค.\nค่าปัจจุบัน: วันที่ ' + cfg.cutoffDay,
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const d = parseInt(String(res.getResponseText() || '').trim(), 10);
  if (!(d >= 1 && d <= 31)) {
    ui.alert('กรุณากรอกตัวเลขวันที่ระหว่าง 1 ถึง 31');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('RECEIPT_CUTOFF_DAY', String(d));
  ui.alert('บันทึกวันตัดรอบใบเสร็จเป็นวันที่ ' + d + ' เรียบร้อยแล้ว');
}

function hasReceiptTrigger() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'scanDriveReceipts') return true;
    }
  } catch (e) {}
  return false;
}

function promptSetGeminiApiKey() {
  const ui = SpreadsheetApp.getUi();
  const cfg = getReceiptConfig();
  const res = ui.prompt(
    'ตั้งค่า Gemini API Key',
    'กรอก Gemini API Key (ขอฟรีได้ที่ https://aistudio.google.com/apikey)\n' +
    (cfg.apiKey ? 'สถานะปัจจุบัน: ตั้งค่าไว้แล้ว (กรอกใหม่เพื่อเปลี่ยน)' : 'สถานะปัจจุบัน: ยังไม่ได้ตั้งค่า'),
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = String(res.getResponseText() || '').trim();
  if (!key) {
    ui.alert('ยกเลิก: ไม่ได้กรอก API Key');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', key);
  ui.alert('บันทึก Gemini API Key เรียบร้อยแล้ว!\nสามารถกด "🔍 สแกนใบเสร็จใหม่จาก Drive ทันที" หรือ "⏰ เปิดระบบสแกนอัตโนมัติ" ได้เลย');
}

function promptSetReceiptFolderId() {
  const ui = SpreadsheetApp.getUi();
  const cfg = getReceiptConfig();
  const res = ui.prompt(
    'ตั้งค่า Google Drive Folder ID',
    'วาง Folder ID หรือ URL โฟลเดอร์ Google Drive ที่เก็บใบเสร็จ\nค่าปัจจุบัน: ' + cfg.folderId,
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  let val = String(res.getResponseText() || '').trim();
  const m = val.match(/folders\/([a-zA-Z0-9_-]+)/);
  if (m) val = m[1];
  if (!val) {
    ui.alert('ยกเลิก: Folder ID ว่างเปล่า');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('RECEIPT_FOLDER_ID', val);
  ui.alert('บันทึก Folder ID ใหม่เรียบร้อยแล้ว:\n' + val);
}

function setupReceiptTrigger() {
  removeReceiptTriggers(true);
  ScriptApp.newTrigger('scanDriveReceipts')
    .timeBased()
    .everyMinutes(10)
    .create();
  try {
    SpreadsheetApp.getUi().alert(
      'เปิดระบบสแกนใบเสร็จอัตโนมัติแล้ว!\n' +
      'ระบบจะตรวจสอบโฟลเดอร์ Drive ทุก 10 นาที หากมีไฟล์รูปภาพหรือ PDF ใหม่ จะอ่านรายละเอียดลงแท็บ "ใบเสร็จ" และอัปเดตแท็บปีให้อัตโนมัติ'
    );
  } catch (e) {}
}

function removeReceiptTriggers(silent) {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scanDriveReceipts') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  if (!silent) {
    try {
      SpreadsheetApp.getUi().alert(
        removed > 0 ? 'ปิดระบบสแกนอัตโนมัติเรียบร้อยแล้ว' : 'ไม่มีระบบสแกนอัตโนมัติที่เปิดอยู่'
      );
    } catch (e) {}
  }
}

function manualScanFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = scanDriveReceipts({ source: 'menu' });
  if (!res.ok) {
    ui.alert('ไม่สามารถสแกนใบเสร็จได้:\n' + res.error);
    return;
  }
  if (res.processedFiles === 0 && res.errors.length === 0) {
    ui.alert('ตรวจสอบโฟลเดอร์แล้ว ไม่พบไฟล์ใบเสร็จใหม่ (ข้ามไฟล์ที่เคยอ่านแล้ว ' + res.skippedFiles + ' ไฟล์)');
    return;
  }
  let msg = 'สแกนใบเสร็จเรียบร้อย!\n' +
    '- ไฟล์ใหม่ที่อ่านสำเร็จ: ' + res.processedFiles + ' ไฟล์\n' +
    '- เพิ่มรายการสินค้า: ' + res.addedItems + ' รายการ\n' +
    '- ยอดรวมที่เพิ่ม: ' + res.totalAdded.toFixed(2) + ' บาท';
  if (res.errors.length > 0) {
    msg += '\n\nพบข้อผิดพลาดบางไฟล์:\n- ' + res.errors.join('\n- ');
  }
  ui.alert(msg);
}

/**
 * หาแท็บปีทั้งหมดในสเปรดชีต (รวมแท็บที่ระบุใน YEAR_SHEETS และแท็บเลขปี 2 หลัก เช่น 71, 72)
 */
function resolveYearSheets(ss) {
  const result = [];
  const seenYears = {};
  const seenNames = {};

  for (let i = 0; i < YEAR_SHEETS.length; i++) {
    const cfg = YEAR_SHEETS[i];
    if (seenYears[cfg.year]) continue;
    const sh = ss.getSheetByName(cfg.sheetName);
    if (sh) {
      result.push({ year: cfg.year, sheetName: cfg.sheetName, sheet: sh });
      seenYears[cfg.year] = true;
      seenNames[cfg.sheetName] = true;
    }
  }

  // ค้นหาแท็บปีเพิ่มเติมอัตโนมัติ เช่น "71", "72"
  const allSheets = ss.getSheets();
  for (let i = 0; i < allSheets.length; i++) {
    const sh = allSheets[i];
    const name = sh.getName().trim();
    if (seenNames[name]) continue;
    const m = name.match(/^(6[89]|7\d|8\d)$/);
    if (m) {
      const yr = '25' + m[1];
      if (!seenYears[yr]) {
        result.push({ year: yr, sheetName: name, sheet: sh });
        seenYears[yr] = true;
        seenNames[name] = true;
      }
    }
  }

  result.sort(function (a, b) { return a.year.localeCompare(b.year); });
  return result;
}

/**
 * ตรวจจับตำแหน่งแถว/คอลัมน์ และจำนวนแถวรายจ่ายของทั้ง 12 เดือนอัตโนมัติ
 * รองรับทั้งแท็บเดิม 12 แถว และแท็บที่เพิ่มแถวใหม่ (เช่น "ค่าอาหาร" เป็น 13+ แถว)
 */
function detectMonthSlots(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 55);
  const colA = sheet.getRange(1, 1, lastRow, 1).getDisplayValues();
  const colCFormulas = sheet.getRange(1, 3, lastRow, 1).getFormulas();
  let block1Row = 1;
  let block2Row = 26;

  for (let r = 0; r < colA.length; r++) {
    const txt = String(colA[r][0] || '').trim();
    if (txt.indexOf('มกราคม') !== -1) block1Row = r + 1;
    if (txt.indexOf('กันยายน') !== -1) block2Row = r + 1;
  }

  function detectBlockExpRange(hdrRow) {
    const defaultStart = hdrRow + 11;
    const defaultCount = 12;
    const sumRowIdx = hdrRow + 7 - 1; // 0-indexed row of "ยอดจ่ายทั้งหมด"
    if (sumRowIdx >= 0 && sumRowIdx < colCFormulas.length) {
      const f = String(colCFormulas[sumRowIdx][0] || '');
      const m = f.match(/A(\d+):A(\d+)/i);
      if (m) {
        const s = parseInt(m[1], 10);
        const e = parseInt(m[2], 10);
        if (s > hdrRow && e >= s && (e - s + 1) <= 30) {
          return { expStartRow: s, expCount: e - s + 1 };
        }
      }
    }
    return { expStartRow: defaultStart, expCount: defaultCount };
  }

  const b1Exp = detectBlockExpRange(block1Row);
  const b2Exp = detectBlockExpRange(block2Row);

  const slots = [];
  for (let m = 0; m < 8; m++) {
    slots.push({
      monthIndex: m,
      hdrRow: block1Row,
      colStart: 1 + m * 3,
      incStartRow: block1Row + 4,
      incCount: 3,
      expStartRow: b1Exp.expStartRow,
      expCount: b1Exp.expCount,
      noteStartRow: b1Exp.expStartRow + b1Exp.expCount,
      noteEndRow: Math.max(b1Exp.expStartRow + b1Exp.expCount, block2Row - 2)
    });
  }
  for (let m = 8; m < 12; m++) {
    slots.push({
      monthIndex: m,
      hdrRow: block2Row,
      colStart: 1 + (m - 8) * 3,
      incStartRow: block2Row + 4,
      incCount: 3,
      expStartRow: b2Exp.expStartRow,
      expCount: b2Exp.expCount,
      noteStartRow: b2Exp.expStartRow + b2Exp.expCount,
      noteEndRow: Math.min(lastRow, b2Exp.expStartRow + b2Exp.expCount + 10)
    });
  }
  return slots;
}

/**
 * จัดการแท็บเสริม AppSyncMeta สำหรับเก็บหมายเหตุ งบตั้งต้น และรายการเพิ่มเติมที่เกินช่องตาราง
 */
function getMetaSheet(ss, createIfMissing) {
  let sh = ss.getSheetByName(META_SHEET_NAME);
  if (!sh && createIfMissing) {
    sh = ss.insertSheet(META_SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([['Key', 'JSON', 'UpdatedAt']]);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
    sh.setFrozenRows(1);
    try { sh.hideSheet(); } catch (e) {}
  }
  return sh;
}

function readMetaMap(ss) {
  const sh = getMetaSheet(ss, false);
  const map = {};
  if (!sh) return map;
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return map;
  const rows = sh.getRange(2, 1, lastRow - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    const raw = String(rows[i][1] || '').trim();
    if (!k || !raw) continue;
    try {
      map[k] = JSON.parse(raw);
    } catch (e) {}
  }
  return map;
}

function writeMetaEntry(ss, key, obj) {
  const sh = getMetaSheet(ss, true);
  const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const payload = JSON.stringify(obj);
  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    const keys = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === key) {
        sh.getRange(i + 2, 2, 1, 2).setValues([[payload, nowStr]]);
        return;
      }
    }
  }
  sh.appendRow([key, payload, nowStr]);
}

function extractSheetNotes(values, slot) {
  const notes = [];
  const startR = slot.noteStartRow - 1;
  const endR = Math.min(values.length - 1, slot.noteEndRow - 1);
  const c = slot.colStart - 1;
  for (let r = startR; r <= endR; r++) {
    const parts = [];
    for (let k = 0; k < 3; k++) {
      const v = values[r] && values[r][c + k] !== undefined ? String(values[r][c + k]).trim() : '';
      if (!v) continue;
      if (/^[\d,]+\.\d{2}$/.test(v) || /^\d+(\.\d+)?$/.test(v)) continue;
      if (v === 'scb' || v === 'thai' || v === 'aomsin') continue;
      parts.push(v);
    }
    const line = parts.join(' ').trim();
    if (line) notes.push(line);
  }
  return notes.join(' / ');
}

/**
 * อ่านข้อมูลทั้ง 12 เดือนของ 1 ปีจาก Google Sheet + รวม Metadata
 */
function readYearData(sheet, year, metaMap) {
  const slots = detectMonthSlots(sheet);
  const maxRow = Math.max(sheet.getLastRow(), slots[11].expStartRow + slots[11].expCount);
  const maxCol = Math.max(sheet.getLastColumn(), 24);
  const values = sheet.getRange(1, 1, maxRow, maxCol).getValues();
  const formulas = sheet.getRange(1, 1, maxRow, maxCol).getFormulas();

  const months = [];
  for (let m = 0; m < 12; m++) {
    const slot = slots[m];
    const metaKey = year + '_' + m;
    const meta = metaMap[metaKey] || {};
    const incMeta = meta.incMeta || {};
    const expMeta = meta.expMeta || {};

    const incomes = [];
    for (let j = 0; j < slot.incCount; j++) {
      const r = slot.incStartRow - 1 + j;
      const c = slot.colStart - 1;
      const chk = values[r][c] === true || String(values[r][c]).toUpperCase() === 'TRUE';
      const name = String(values[r][c + 1] || '').trim().replace(/\.+$/, '');
      const amt = parseNumber(values[r][c + 2]);
      const rawF = String(formulas[r][c + 2] || '').trim();
      const expr = PURE_MATH_RE.test(rawF) ? rawF.slice(1).trim() : '';
      const hasComplexFormula = rawF.startsWith('=') && !expr;
      if (!name && amt === 0 && !chk) continue;
      const im = incMeta[j] || {};
      incomes.push({
        id: year + '_' + m + '_i_' + j,
        slotIndex: j,
        name: name || ('รายรับ ' + (j + 1)),
        checked: chk,
        amount: amt,
        planned: typeof im.planned === 'number' ? im.planned : amt,
        expr: expr,
        hasComplexFormula: hasComplexFormula,
        note: im.note || ''
      });
    }
    if (Array.isArray(meta.extraIncomes)) {
      for (let k = 0; k < meta.extraIncomes.length; k++) {
        incomes.push(meta.extraIncomes[k]);
      }
    }

    const expenses = [];
    for (let j = 0; j < slot.expCount; j++) {
      const r = slot.expStartRow - 1 + j;
      const c = slot.colStart - 1;
      const chk = values[r][c] === true || String(values[r][c]).toUpperCase() === 'TRUE';
      const name = String(values[r][c + 1] || '').trim().replace(/\.+$/, '');
      const amt = parseNumber(values[r][c + 2]);
      const rawF = String(formulas[r][c + 2] || '').trim();
      const expr = PURE_MATH_RE.test(rawF) ? rawF.slice(1).trim() : '';
      const hasComplexFormula = rawF.startsWith('=') && !expr;
      if (!name && amt === 0 && !chk) continue;
      const em = expMeta[j] || {};
      const expItem = {
        id: year + '_' + m + '_e_' + j,
        slotIndex: j,
        name: name || ('รายจ่าย ' + (j + 1)),
        checked: chk,
        amount: amt,
        planned: typeof em.planned === 'number' ? em.planned : amt,
        expr: expr,
        hasComplexFormula: hasComplexFormula,
        note: em.note || ''
      };
      if (typeof em.isEssential === 'boolean') expItem.isEssential = em.isEssential;
      if (typeof em.isSaving === 'boolean') expItem.isSaving = em.isSaving;
      expenses.push(expItem);
    }
    if (Array.isArray(meta.extraExpenses)) {
      for (let k = 0; k < meta.extraExpenses.length; k++) {
        expenses.push(meta.extraExpenses[k]);
      }
    }

    const sheetNotes = extractSheetNotes(values, slot);
    months.push({
      monthIndex: m,
      incomes: incomes,
      expenses: expenses,
      notes: typeof meta.notes === 'string' ? meta.notes : sheetNotes
    });
  }
  return months;
}

/**
 * เขียนข้อมูล 1 เดือนกลับลงตารางใน Google Sheet (ไม่กระทบสูตร SUMIF)
 */
function writeMonthToSheet(ss, sheet, year, monthIndex, monthData) {
  const slots = detectMonthSlots(sheet);
  const slot = slots[monthIndex];
  const metaKey = year + '_' + monthIndex;
  const metaMap = readMetaMap(ss);
  const existingMeta = metaMap[metaKey] || {};

  function writeSection(items, startRow, maxSlots) {
    const metaObj = {};
    const extra = [];
    const currentFormulas = sheet.getRange(startRow, slot.colStart + 2, maxSlots, 1).getFormulas();
    const currentValues = sheet.getRange(startRow, slot.colStart + 2, maxSlots, 1).getValues();

    for (let j = 0; j < maxSlots; j++) {
      const it = items[j];
      const r = startRow + j;
      if (it) {
        sheet.getRange(r, slot.colStart).setValue(Boolean(it.checked));
        sheet.getRange(r, slot.colStart + 1).setValue(String(it.name || ''));

        // คงสูตรอ้างอิงเซลล์เดิมไว้หากยอดไม่ได้ถูกแก้ไข
        const prevFormula = String(currentFormulas[j][0] || '').trim();
        const prevVal = parseNumber(currentValues[j][0]);
        const newAmt = parseNumber(it.amount);
        const newExpr = String(it.expr || '').trim();

        if (prevFormula.startsWith('=') && !PURE_MATH_RE.test(prevFormula) && !newExpr && Math.abs(prevVal - newAmt) < 0.01) {
          // ไม่ทับสูตรซับซ้อนเดิม เช่น =2550+(C5*1.5)
        } else if (newExpr && /^[0-9+\-*/().\s]+$/.test(newExpr)) {
          sheet.getRange(r, slot.colStart + 2).setFormula('=' + newExpr);
        } else {
          sheet.getRange(r, slot.colStart + 2).setValue(newAmt === 0 ? '' : newAmt);
        }

        const entry = {
          planned: typeof it.planned === 'number' ? it.planned : newAmt,
          note: String(it.note || '')
        };
        if (typeof it.isEssential === 'boolean') entry.isEssential = it.isEssential;
        if (typeof it.isSaving === 'boolean') entry.isSaving = it.isSaving;
        metaObj[j] = entry;
      } else {
        // ช่องว่างที่เหลือ (กรณีลบรายการ)
        sheet.getRange(r, slot.colStart).setValue(false);
        sheet.getRange(r, slot.colStart + 1).setValue('');
        sheet.getRange(r, slot.colStart + 2).setValue('');
      }
    }

    // รายการที่เกินจำนวนแถวตารางเก็บใน AppSyncMeta
    for (let j = maxSlots; j < items.length; j++) {
      const it = items[j];
      const extraItem = {
        id: it.id || (year + '_' + monthIndex + '_x_' + j),
        slotIndex: j,
        name: String(it.name || ''),
        checked: Boolean(it.checked),
        amount: parseNumber(it.amount),
        planned: typeof it.planned === 'number' ? it.planned : parseNumber(it.amount),
        expr: String(it.expr || ''),
        note: String(it.note || '')
      };
      if (typeof it.isEssential === 'boolean') extraItem.isEssential = it.isEssential;
      if (typeof it.isSaving === 'boolean') extraItem.isSaving = it.isSaving;
      extra.push(extraItem);
    }
    return { metaObj: metaObj, extra: extra };
  }

  const incRes = writeSection(monthData.incomes || [], slot.incStartRow, slot.incCount);
  const expRes = writeSection(monthData.expenses || [], slot.expStartRow, slot.expCount);

  writeMetaEntry(ss, metaKey, {
    incMeta: incRes.metaObj,
    expMeta: expRes.metaObj,
    extraIncomes: incRes.extra,
    extraExpenses: expRes.extra,
    notes: typeof monthData.notes === 'string' ? monthData.notes : (existingMeta.notes || '')
  });
}

// ==================== ระบบอ่านใบเสร็จอัตโนมัติจาก GOOGLE DRIVE ====================

/**
 * สร้างหรือคืนค่าแท็บ "ใบเสร็จ"
 */
function getOrCreateReceiptSheet(ss) {
  let sh = ss.getSheetByName(RECEIPT_SHEET_NAME);
  if (sh) return sh;

  sh = ss.insertSheet(RECEIPT_SHEET_NAME);
  sh.getRange(1, 1, 4, 13).setValues([
    ['รายการใบเสร็จรับเงิน / สลิปค่าใช้จ่าย (ซิงค์อัตโนมัติจาก Google Drive โฟลเดอร์ "ใบเสร็จ-ค่าใช้จ่าย")', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['จำนวนใบเสร็จ', '=IF(COUNTA(J5:J)=0,0,COUNTA(UNIQUE(FILTER(J5:J,J5:J<>""))))', 'จำนวนรายการ', '=COUNTA(A5:A)', 'รวมค่าอาหาร (จำเป็น)', '=SUMIF(F5:F,"ค่าอาหาร",G5:G)', 'รวมอื่นๆ / ของใช้', '=SUMIF(F5:F,"<>ค่าอาหาร",G5:G)', 'ยอดรวมทั้งหมด', '=SUM(G5:G)', '', '', ''],
    ['', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['วันที่', 'เดือน/ปี (พ.ศ.)', 'ร้านค้า', 'รายละเอียดสินค้า', 'หมวดหมู่ย่อย', 'ลงบัญชีแถว', 'ยอดเงิน (บาท)', 'วิธีชำระเงิน', 'ชื่อไฟล์', 'File ID', 'ลิงก์ไฟล์', 'สถานะลงบัญชี', 'หมายเหตุ']
  ]);
  sh.getRange(1, 1, 1, 13).merge().setBackground('#D96F60').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(12);
  sh.getRange(2, 1, 1, 13).setBackground('#FDF4F2').setFontColor('#4A2C27').setFontWeight('bold');
  sh.getRange(4, 1, 1, 13).setBackground('#F4DDD7').setFontColor('#3A2420').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(2, 6).setNumberFormat('#,##0.00');
  sh.getRange(2, 8).setNumberFormat('#,##0.00');
  sh.getRange(2, 10).setNumberFormat('#,##0.00');
  sh.getRange(5, 7, 995, 1).setNumberFormat('#,##0.00');
  sh.setFrozenRows(4);
  return sh;
}

/**
 * อ่านรายการใบเสร็จทั้งหมดจากแท็บ "ใบเสร็จ" เพื่อส่งให้เว็บแอป monthly-budget
 */
function readReceiptsData(ss) {
  const sh = ss.getSheetByName(RECEIPT_SHEET_NAME);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < 5) return [];

  const rows = sh.getRange(5, 1, lastRow - 4, 13).getDisplayValues();
  const numVals = sh.getRange(5, 7, lastRow - 4, 1).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const dateStr = String(r[0] || '').trim();
    const store = String(r[2] || '').trim();
    const desc = String(r[3] || '').trim();
    if (!dateStr && !store && !desc) continue;
    const fileId = String(r[9] || '').trim();
    list.push({
      rowNum: i + 5,
      date: dateStr,
      monthThai: String(r[1] || '').trim(),
      store: store,
      description: desc,
      subcategory: String(r[4] || '').trim(),
      targetRow: String(r[5] || 'อื่นๆ').trim(),
      amount: parseNumber(numVals[i][0]),
      paymentMethod: String(r[7] || '').trim(),
      fileName: String(r[8] || '').trim(),
      fileId: fileId,
      fileUrl: fileId ? ('https://drive.google.com/file/d/' + fileId + '/view') : '',
      syncStatus: String(r[11] || '').trim(),
      note: String(r[12] || '').trim()
    });
  }
  return list;
}

function getProcessedReceiptIds(receiptSheet) {
  const seen = {};
  const lastRow = receiptSheet.getLastRow();
  if (lastRow < 5) return seen;
  const vals = receiptSheet.getRange(5, 10, lastRow - 4, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    const id = String(vals[i][0] || '').trim();
    if (id) seen[id] = true;
  }
  return seen;
}

function normalizeIsoDate(rawDate, fallbackDate) {
  const s = String(rawDate || '').trim();
  const m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) {
    let yr = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10);
    const da = parseInt(m[3], 10);
    if (yr >= 2400) yr -= 543; // แปลง พ.ศ. -> ค.ศ.
    if (yr >= 2000 && yr <= 2100 && mo >= 1 && mo <= 12 && da >= 1 && da <= 31) {
      return yr + '-' + ('0' + mo).slice(-2) + '-' + ('0' + da).slice(-2);
    }
  }
  const d = fallbackDate || new Date();
  return Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
}

function parseDateParts(isoDate, cutoffDay) {
  const parts = String(isoDate).split('-');
  let yrAD = parseInt(parts[0], 10) || new Date().getFullYear();
  let monthIdx = Math.max(0, Math.min(11, (parseInt(parts[1], 10) || 1) - 1));
  const day = parseInt(parts[2], 10) || 1;
  const cut = (typeof cutoffDay === 'number' && cutoffDay >= 1 && cutoffDay <= 31) ? cutoffDay : DEFAULT_RECEIPT_CUTOFF_DAY;

  // ตัดรอบบัญชีวันที่ 25: หากวันที่ >= cut ให้ปัดเป็นรายจ่ายของเดือนถัดไป (ข้ามปี พ.ศ. ให้อัตโนมัติ)
  let rolledOver = false;
  if (day >= cut) {
    monthIdx += 1;
    if (monthIdx > 11) {
      monthIdx = 0;
      yrAD += 1;
    }
    rolledOver = true;
  }

  const yrBE = yrAD + 543;
  const shortBE = String(yrBE).slice(-2);
  return {
    yearAD: yrAD,
    yearBE: String(yrBE),
    shortBE: shortBE,
    monthIndex: monthIdx,
    monthThai: THAI_MONTHS_SHORT[monthIdx] + ' ' + shortBE,
    day: day,
    rolledOver: rolledOver
  };
}

/**
 * ค้นหาโมเดล Gemini Flash ที่ใช้งานได้จริงจาก ListModels API (ใช้เป็นตัวสำรองอัตโนมัติหากโมเดลเดิมถูกปิดใช้งาน)
 */
function discoverGeminiFlashModels(apiKey) {
  try {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models?key=' + encodeURIComponent(apiKey);
    const resp = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) return [];
    const data = JSON.parse(resp.getContentText() || '{}');
    const models = Array.isArray(data.models) ? data.models : [];
    const flashModels = [];
    for (let i = 0; i < models.length; i++) {
      const m = models[i] || {};
      const methods = Array.isArray(m.supportedGenerationMethods) ? m.supportedGenerationMethods : [];
      if (methods.indexOf('generateContent') === -1) continue;
      const name = String(m.name || '').replace(/^models\//, '');
      if (!/^gemini-/.test(name)) continue;
      if (/embedding|aqa|tts|audio|image|robotics|computer-use/i.test(name)) continue;
      if (/flash/i.test(name)) {
        flashModels.push(name);
      }
    }
    // เรียงรุ่นใหม่สุดขึ้นก่อน และให้รุ่นหลัก (ไม่ใช่ lite/exp) มาก่อน
    flashModels.sort(function (a, b) {
      const score = function (s) {
        const ver = s.match(/gemini-(\d+)(?:\.(\d+))?/i);
        const major = ver ? parseInt(ver[1], 10) : 0;
        const minor = ver && ver[2] ? parseInt(ver[2], 10) : 0;
        const isLite = /lite/i.test(s) ? -1 : 0;
        const isStable = /preview|exp/i.test(s) ? -0.5 : 0;
        return major * 100 + minor * 10 + isLite + isStable;
      };
      return score(b) - score(a);
    });
    return flashModels;
  } catch (e) {
    return [];
  }
}

/**
 * เรียก Gemini generateContent พร้อมระบบเปลี่ยนโมเดลอัตโนมัติเมื่อเจอ HTTP 404 (โมเดลเดิมถูกยกเลิก)
 */
function callGeminiWithFallback(apiKey, preferredModel, reqPayload) {
  const queue = [];
  const tried = {};
  function enqueue(m) {
    const clean = String(m || '').replace(/^models\//, '').trim();
    if (clean && !tried[clean] && queue.indexOf(clean) === -1) {
      queue.push(clean);
    }
  }

  enqueue(preferredModel);
  for (let i = 0; i < GEMINI_FALLBACK_MODELS.length; i++) {
    enqueue(GEMINI_FALLBACK_MODELS[i]);
  }

  let discovered = false;
  let lastError = '';
  let attempts = 0;

  while (queue.length > 0 && attempts < 6) {
    const currentModel = queue.shift();
    if (tried[currentModel]) continue;
    tried[currentModel] = true;
    attempts++;

    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(currentModel) + ':generateContent?key=' + encodeURIComponent(apiKey);

    const resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(reqPayload),
      muteHttpExceptions: true
    });

    const code = resp.getResponseCode();
    const bodyText = resp.getContentText();
    if (code >= 200 && code < 300) {
      if (currentModel !== preferredModel) {
        try {
          PropertiesService.getScriptProperties().setProperty('GEMINI_MODEL', currentModel);
        } catch (e) {}
      }
      return bodyText;
    }

    lastError = 'Gemini API HTTP ' + code + ' (' + currentModel + '): ' + bodyText.slice(0, 220);

    if (code === 404) {
      // ดึงชื่อโมเดลที่ Google แนะนำจากข้อความ 404 (ถ้ามี) มาลองเป็นตัวถัดไปทันที
      const suggested = bodyText.match(/models\/(gemini-[a-zA-Z0-9._-]+)/g) || [];
      for (let s = suggested.length - 1; s >= 0; s--) {
        const cand = suggested[s].replace(/^models\//, '');
        if (!tried[cand]) {
          queue.unshift(cand);
        }
      }
      // หากยังไม่เคยดึงรายชื่อโมเดลจริง ให้ลองค้นหาจาก ListModels API
      if (!discovered) {
        discovered = true;
        const liveModels = discoverGeminiFlashModels(apiKey);
        for (let k = 0; k < liveModels.length; k++) {
          enqueue(liveModels[k]);
        }
      }
      continue;
    }

    // ข้อผิดพลาดอื่น (เช่น 401 คีย์ผิด, 429 โควต้าเต็ม) ให้หยุดและแจ้งทันที
    throw new Error(lastError);
  }

  throw new Error(lastError || 'ไม่พบโมเดล Gemini ที่ใช้งานได้');
}

/**
 * เรียก Gemini API อ่านรูปภาพ/PDF ใบเสร็จและแจกแจงรายการสินค้าเป็น JSON
 */
function extractReceiptWithGemini(file, apiKey, model) {
  const blob = file.getBlob();
  const bytes = blob.getBytes();
  if (bytes.length > RECEIPT_MAX_BYTES) {
    throw new Error('ไฟล์มีขนาดใหญ่เกิน 15 MB');
  }
  const mimeType = file.getMimeType() || blob.getContentType() || 'image/jpeg';
  const base64Data = Utilities.base64Encode(bytes);

  const promptText =
    'คุณคือผู้ช่วยบัญชีส่วนบุคคลภาษาไทย อ่านรูปภาพหรือ PDF ใบเสร็จรับเงิน/สลิปโอนเงินนี้ แล้วแจกแจงข้อมูลทั้งหมดเป็น JSON เท่านั้น\n' +
    'กติกาสำคัญ:\n' +
    '1. แปลงวันที่เป็นรูปแบบ ค.ศ. YYYY-MM-DD (หากในใบเสร็จเป็น พ.ศ. เช่น 2569 ให้ลบ 543 เป็น 2026 หากไม่เห็นวันที่ให้ใส่ "")\n' +
    '2. แจกแจงสินค้าแต่ละรายการใน items[] โดยหักส่วนลด/โปรโมชั่นของแต่ละรายการออกแล้ว เพื่อให้ amount เป็นยอดจ่ายสุทธิจริงของแต่ละรายการ และผลรวม items[].amount เท่ากับ grandTotal พอดี\n' +
    '3. หากเป็นสลิปโอนเงินธนาคารที่ไม่มีรายการสินค้าย่อย ให้ใส่ 1 รายการใน items[] โดยใช้ชื่อผู้รับ/บันทึกช่วยจำ\n' +
    '4. กำหนด targetRow ให้แต่ละรายการเลือกได้เฉพาะ 1 ใน 3 ค่านี้:\n' +
    '   - "ค่าอาหาร" สำหรับอาหาร เครื่องดื่ม ข้าวสาร กับข้าว ขนม น้ำดื่ม เครื่องปรุง อาหารสด/สำเร็จรูป กาแฟ\n' +
    '   - "ค่าน้ำมัน" สำหรับเติมน้ำมันเชื้อเพลิง (ปตท. บางจาก เชลล์ พีที ซัสโก้ คาลเท็กซ์)\n' +
    '   - "อื่นๆ" สำหรับของใช้ในบ้าน น้ำยาล้างจาน ซักผ้า ทิชชู่ อุปกรณ์ช่าง ของแต่งรถ เสื้อผ้า สินค้าทั่วไป\n' +
    '5. ส่งกลับเป็น JSON โครงสร้างนี้เท่านั้น:\n' +
    '{\n' +
    '  "isReceipt": true,\n' +
    '  "date": "YYYY-MM-DD",\n' +
    '  "store": "ชื่อร้านค้าและสาขา",\n' +
    '  "paymentMethod": "QR PromptPay / QR ธนาคาร / เงินสด / บัตรเครดิต",\n' +
    '  "grandTotal": 0,\n' +
    '  "items": [\n' +
    '    {\n' +
    '      "description": "ชื่อสินค้า (×จำนวน)",\n' +
    '      "subcategory": "หมวดหมู่ย่อยสั้นๆ เช่น อาหารสำเร็จรูป, เครื่องดื่ม, ของใช้ในบ้าน, อุปกรณ์ช่าง",\n' +
    '      "targetRow": "ค่าอาหาร",\n' +
    '      "amount": 0,\n' +
    '      "note": "ส่วนลดหรือข้อมูลเพิ่มเติม (ถ้ามี)"\n' +
    '    }\n' +
    '  ]\n' +
    '}';

  const reqPayload = {
    contents: [
      {
        parts: [
          { text: promptText },
          { inlineData: { mimeType: mimeType, data: base64Data } }
        ]
      }
    ],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json'
    }
  };

  const bodyText = callGeminiWithFallback(apiKey, model, reqPayload);
  const parsedResp = JSON.parse(bodyText);
  const textOut = parsedResp &&
    parsedResp.candidates &&
    parsedResp.candidates[0] &&
    parsedResp.candidates[0].content &&
    parsedResp.candidates[0].content.parts &&
    parsedResp.candidates[0].content.parts[0] &&
    parsedResp.candidates[0].content.parts[0].text;

  if (!textOut) {
    throw new Error('Gemini ไม่ได้ส่งข้อความผลลัพธ์กลับมา');
  }

  const cleanJson = String(textOut).replace(/^```json\s*/i, '').replace(/```\s*$/, '').trim();
  return JSON.parse(cleanJson);
}

function normalizeTargetRow(raw) {
  const s = String(raw || '').trim();
  if (/อาหาร/.test(s)) return 'ค่าอาหาร';
  if (/น้ำมัน/.test(s)) return 'ค่าน้ำมัน';
  return 'อื่นๆ';
}

function reconcileReceiptItems(parsed) {
  const grandTotal = parseNumber(parsed.grandTotal);
  const rawItems = Array.isArray(parsed.items) ? parsed.items : [];
  const items = [];

  for (let i = 0; i < rawItems.length; i++) {
    const it = rawItems[i] || {};
    const amt = parseNumber(it.amount);
    if (amt <= 0) continue;
    items.push({
      description: String(it.description || 'รายการสินค้า').trim(),
      subcategory: String(it.subcategory || 'ทั่วไป').trim(),
      targetRow: normalizeTargetRow(it.targetRow),
      amount: amt,
      note: String(it.note || '').trim()
    });
  }

  if (items.length === 0 && grandTotal > 0) {
    items.push({
      description: String(parsed.store || 'ค่าใช้จ่ายจากใบเสร็จ').trim(),
      subcategory: 'ทั่วไป',
      targetRow: 'อื่นๆ',
      amount: grandTotal,
      note: 'สรุปรวมทั้งใบเสร็จ'
    });
  }

  // ปรับยอดส่วนต่างจากส่วนลดท้ายบิลหรือปัดเศษให้ตรงกับ grandTotal
  if (grandTotal > 0 && items.length > 0) {
    let sum = 0;
    for (let i = 0; i < items.length; i++) sum += items[i].amount;
    const diff = Math.round((grandTotal - sum) * 100) / 100;
    if (Math.abs(diff) >= 0.01 && Math.abs(diff) <= grandTotal * 0.5) {
      if (diff < 0) {
        items.push({
          description: 'ส่วนลดท้ายใบเสร็จ/คูปอง',
          subcategory: 'ส่วนลด',
          targetRow: items[items.length - 1].targetRow,
          amount: diff,
          note: 'ปรับยอดให้ตรงกับยอดสุทธิใบเสร็จ'
        });
      } else {
        items.push({
          description: 'ภาษี/ค่าบริการ/ส่วนต่างใบเสร็จ',
          subcategory: 'อื่นๆ',
          targetRow: 'อื่นๆ',
          amount: diff,
          note: 'ปรับยอดให้ตรงกับยอดสุทธิใบเสร็จ'
        });
      }
    }
  }

  return items;
}

/**
 * บวกยอดจากใบเสร็จเข้าช่องรายการในแท็บปี (เช่น 69, 70, 71) แบบรักษาสูตรบวกเดิม
 */
function postReceiptTotalToYearSheet(ss, yearBE, monthIndex, targetRow, addAmount, shortNote) {
  const amt = parseNumber(addAmount);
  if (amt === 0) return { ok: true, status: 'ยอดเป็น 0' };

  const yearSheets = resolveYearSheets(ss);
  const found = yearSheets.filter(function (x) { return x.year === String(yearBE); })[0];
  if (!found) {
    return { ok: false, status: 'ยังไม่มีแท็บปี ' + String(yearBE).slice(-2) };
  }

  const sheet = found.sheet;
  const slots = detectMonthSlots(sheet);
  const slot = slots[monthIndex];
  if (!slot) {
    return { ok: false, status: 'ไม่พบเดือนที่ ' + (monthIndex + 1) };
  }

  const names = sheet.getRange(slot.expStartRow, slot.colStart + 1, slot.expCount, 1).getDisplayValues();
  let matchIdx = -1;

  if (targetRow === 'ค่าอาหาร') {
    for (let j = 0; j < names.length; j++) {
      if (/อาหาร/.test(String(names[j][0] || ''))) { matchIdx = j; break; }
    }
  } else if (targetRow === 'ค่าน้ำมัน') {
    const vals = sheet.getRange(slot.expStartRow, slot.colStart + 2, slot.expCount, 1).getValues();
    let lastFuelIdx = -1;
    for (let j = 0; j < names.length; j++) {
      if (/น้ำมัน/.test(String(names[j][0] || ''))) {
        lastFuelIdx = j;
        if (parseNumber(vals[j][0]) === 0) { matchIdx = j; break; }
      }
    }
    if (matchIdx === -1) matchIdx = lastFuelIdx;
  }

  // Fallback ไปแถว "อื่นๆ" หากยังไม่พบแถวเป้าหมาย
  if (matchIdx === -1) {
    for (let j = 0; j < names.length; j++) {
      if (/อื่นๆ/.test(String(names[j][0] || ''))) { matchIdx = j; break; }
    }
  }
  if (matchIdx === -1) {
    return { ok: false, status: 'ไม่พบแถว "' + targetRow + '" ในแท็บ ' + found.sheetName };
  }

  const r = slot.expStartRow + matchIdx;
  const chkCell = sheet.getRange(r, slot.colStart);
  const valCell = sheet.getRange(r, slot.colStart + 2);
  const curChecked = chkCell.getValue() === true || String(chkCell.getValue()).toUpperCase() === 'TRUE';
  const curFormula = String(valCell.getFormula() || '').trim();
  const curVal = parseNumber(valCell.getValue());
  const amtStr = formatAmountForFormula(Math.abs(amt));
  const op = amt >= 0 ? '+' : '-';

  if (curFormula && curFormula.startsWith('=')) {
    const cleaned = curFormula.replace(/^=\s*\+/, '=');
    valCell.setFormula(cleaned + op + amtStr);
  } else if (curVal !== 0) {
    valCell.setFormula('=' + formatAmountForFormula(curVal) + op + amtStr);
  } else {
    valCell.setValue(amt);
  }

  // หากเดิมช่องว่างอยู่ (ยังไม่มีงบตั้งต้นที่ยังไม่ติ๊ก) ให้ติ๊กจ่ายแล้วอัตโนมัติ
  // แต่หากมีงบตั้งต้นรายเดือนวางไว้และยังไม่ติ๊ก (เช่น ค่าอาหาร 6,000) ให้คงสถานะติ๊กเดิมไว้
  if (curVal === 0 || curChecked) {
    chkCell.setValue(true);
  }

  // บันทึก note ต่อท้ายใน AppSyncMeta เพื่อให้เห็นรายละเอียดในเว็บแอปด้วย
  if (shortNote) {
    const metaKey = yearBE + '_' + monthIndex;
    const metaMap = readMetaMap(ss);
    const meta = metaMap[metaKey] || { incMeta: {}, expMeta: {}, extraIncomes: [], extraExpenses: [], notes: '' };
    if (!meta.expMeta) meta.expMeta = {};
    const em = meta.expMeta[matchIdx] || { planned: curVal + amt, note: '' };
    em.note = em.note ? (em.note + ' | ' + shortNote) : shortNote;
    if (targetRow === 'ค่าอาหาร') em.isEssential = true;
    meta.expMeta[matchIdx] = em;
    writeMetaEntry(ss, metaKey, meta);
  }

  const mShort = THAI_MONTHS_SHORT[monthIndex] + ' ' + String(yearBE).slice(-2);
  return { ok: true, status: 'ลงแท็บ ' + found.sheetName + ' (' + mShort + ') แล้ว' };
}

/**
 * ฟังก์ชันหลักสำหรับสแกนไฟล์ใบเสร็จใหม่ทั้งหมดใน Google Drive (เรียกใช้โดย Trigger อัตโนมัติ, เมนู, หรือเว็บแอป)
 */
function scanDriveReceipts(opts) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(25000)) {
      return { ok: false, error: 'ระบบกำลังสแกนใบเสร็จอยู่ในขณะนี้ กรุณารอสักครู่แล้วลองใหม่' };
    }

    const cfg = getReceiptConfig();
    if (!cfg.apiKey) {
      return {
        ok: false,
        error: 'ยังไม่ได้ตั้งค่า GEMINI_API_KEY กรุณาเปิด Google Sheet → เมนู "🧾 ใบเสร็จอัตโนมัติ" → "🔑 ตั้งค่า Gemini API Key"'
      };
    }

    const ss = getTargetSpreadsheet();
    const receiptSheet = getOrCreateReceiptSheet(ss);
    const seenIds = getProcessedReceiptIds(receiptSheet);

    let folder;
    try {
      folder = DriveApp.getFolderById(cfg.folderId);
    } catch (e) {
      return { ok: false, error: 'ไม่พบโฟลเดอร์ Google Drive (ID: ' + cfg.folderId + ') หรือไม่มีสิทธิ์เข้าถึง' };
    }

    const filesIter = folder.getFiles();
    const candidates = [];
    let skippedFiles = 0;

    while (filesIter.hasNext()) {
      const f = filesIter.next();
      const fid = f.getId();
      if (seenIds[fid]) {
        skippedFiles++;
        continue;
      }
      const mime = String(f.getMimeType() || '').toLowerCase();
      if (SUPPORTED_RECEIPT_MIMES.indexOf(mime) === -1) {
        continue;
      }
      candidates.push(f);
    }

    // เรียงจากไฟล์เก่าไปใหม่เพื่อลงบัญชีตามลำดับเวลา
    candidates.sort(function (a, b) {
      return a.getDateCreated().getTime() - b.getDateCreated().getTime();
    });

    const batch = candidates.slice(0, RECEIPT_MAX_FILES_PER_RUN);
    let processedFiles = 0;
    let addedItems = 0;
    let totalAdded = 0;
    const errors = [];

    for (let i = 0; i < batch.length; i++) {
      const file = batch[i];
      const fileId = file.getId();
      const fileName = file.getName();
      try {
        const parsed = extractReceiptWithGemini(file, cfg.apiKey, cfg.model);
        if (parsed && parsed.isReceipt === false) {
          errors.push(fileName + ': ไม่ใช่ใบเสร็จหรือสลิป');
          continue;
        }

        const isoDate = normalizeIsoDate(parsed.date, file.getDateCreated());
        const dParts = parseDateParts(isoDate, cfg.cutoffDay);
        const store = String(parsed.store || fileName).trim();
        const paymentMethod = String(parsed.paymentMethod || 'ไม่ระบุ').trim();
        const items = reconcileReceiptItems(parsed);

        if (items.length === 0) {
          errors.push(fileName + ': ไม่พบยอดเงินในใบเสร็จ');
          continue;
        }

        // รวมยอดแยกตามแถวเป้าหมาย (ค่าอาหาร / อื่นๆ / ค่าน้ำมัน) เพื่อบวกเข้าแท็บปี
        const groupedTotals = {};
        for (let k = 0; k < items.length; k++) {
          const t = items[k].targetRow;
          groupedTotals[t] = (groupedTotals[t] || 0) + items[k].amount;
        }

        const statusMap = {};
        const groupKeys = Object.keys(groupedTotals);
        for (let g = 0; g < groupKeys.length; g++) {
          const target = groupKeys[g];
          const grpAmt = Math.round(groupedTotals[target] * 100) / 100;
          const noteStr = 'ใบเสร็จ ' + isoDate.slice(8, 10) + '/' + isoDate.slice(5, 7) + ' ' + store + ' (' + formatAmountForFormula(grpAmt) + ' บ.' + (dParts.rolledOver ? ' ตัดรอบวันที่ ' + cfg.cutoffDay : '') + ')';
          const postRes = postReceiptTotalToYearSheet(ss, dParts.yearBE, dParts.monthIndex, target, grpAmt, noteStr);
          statusMap[target] = postRes.status;
        }

        const fileLinkFormula = '=HYPERLINK("https://drive.google.com/file/d/' + fileId + '/view","เปิดใบเสร็จ")';
        const rowsToAppend = [];
        for (let k = 0; k < items.length; k++) {
          const it = items[k];
          rowsToAppend.push([
            isoDate,
            dParts.monthThai,
            store,
            it.description,
            it.subcategory,
            it.targetRow,
            it.amount,
            paymentMethod,
            fileName,
            fileId,
            fileLinkFormula,
            statusMap[it.targetRow] || 'บันทึกแล้ว',
            it.note
          ]);
          totalAdded += it.amount;
        }

        const startRow = Math.max(5, receiptSheet.getLastRow() + 1);
        receiptSheet.getRange(startRow, 1, rowsToAppend.length, 13).setValues(rowsToAppend);
        receiptSheet.getRange(startRow, 7, rowsToAppend.length, 1).setNumberFormat('#,##0.00');

        processedFiles++;
        addedItems += rowsToAppend.length;
      } catch (fileErr) {
        errors.push(fileName + ': ' + fileErr.message);
      }
    }

    const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    totalAdded = Math.round(totalAdded * 100) / 100;
    const summaryText = processedFiles > 0
      ? ('อ่านใหม่ ' + processedFiles + ' ไฟล์ (' + addedItems + ' รายการ, ' + totalAdded.toFixed(2) + ' บ.)' + (errors.length > 0 ? ' · ผิดพลาด ' + errors.length + ' ไฟล์' : ''))
      : (errors.length > 0
          ? ('พบ ' + candidates.length + ' ไฟล์ใหม่ แต่อ่านไม่สำเร็จ (' + errors.length + ' ข้อผิดพลาด)')
          : ('ไม่พบไฟล์ใหม่ (ข้ามแล้ว ' + skippedFiles + ' ไฟล์)'));

    writeMetaEntry(ss, RECEIPT_STATUS_KEY, {
      lastScanTime: nowStr,
      lastScanSummary: summaryText,
      remainingFiles: Math.max(0, candidates.length - batch.length),
      errors: errors
    });

    return {
      ok: true,
      processedFiles: processedFiles,
      skippedFiles: skippedFiles,
      remainingFiles: Math.max(0, candidates.length - batch.length),
      addedItems: addedItems,
      totalAdded: totalAdded,
      errors: errors,
      lastScanTime: nowStr,
      lastScanSummary: summaryText
    };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function buildReceiptStatusPayload(metaMap) {
  const cfg = getReceiptConfig();
  const st = metaMap[RECEIPT_STATUS_KEY] || {};
  return {
    folderId: cfg.folderId,
    folderUrl: 'https://drive.google.com/drive/folders/' + cfg.folderId,
    hasApiKey: Boolean(cfg.apiKey),
    model: cfg.model,
    cutoffDay: cfg.cutoffDay,
    triggerEnabled: hasReceiptTrigger(),
    lastScanTime: st.lastScanTime || '',
    lastScanSummary: st.lastScanSummary || '',
    lastErrors: Array.isArray(st.errors) ? st.errors : []
  };
}

// ==================== WEB APP API (doGet / doPost) ====================

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!isAuthorized(params.pin)) {
      return jsonResponse({ ok: false, error: 'รหัส PIN ไม่ถูกต้อง' });
    }
    const ss = getTargetSpreadsheet();
    const yearSheets = resolveYearSheets(ss);
    if (yearSheets.length === 0) {
      return jsonResponse({ ok: false, error: 'ไม่พบแท็บข้อมูล (ตรวจสอบชื่อแท็บใน YEAR_SHEETS)' });
    }
    const metaMap = readMetaMap(ss);
    const years = {};
    const sheetMap = {};
    for (let i = 0; i < yearSheets.length; i++) {
      const ys = yearSheets[i];
      years[ys.year] = readYearData(ys.sheet, ys.year, metaMap);
      sheetMap[ys.year] = ys.sheetName;
    }
    return jsonResponse({
      ok: true,
      spreadsheetName: ss.getName(),
      sheetMap: sheetMap,
      serverTime: Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
      years: years,
      essentialRules: metaMap[ESSENTIAL_CONFIG_KEY] || null,
      receipts: readReceiptsData(ss),
      receiptStatus: buildReceiptStatusPayload(metaMap)
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!isAuthorized(body.pin)) {
      return jsonResponse({ ok: false, error: 'รหัส PIN ไม่ถูกต้อง' });
    }

    const ss = getTargetSpreadsheet();
    const action = body.action;

    if (action === 'scan_receipts') {
      // ปล่อย lock ก่อนเพื่อให้ scanDriveReceipts จัดการ lock เอง
      lock.releaseLock();
      const scanRes = scanDriveReceipts({ source: 'webapp' });
      const metaMap = readMetaMap(ss);
      const yearSheets = resolveYearSheets(ss);
      const years = {};
      for (let i = 0; i < yearSheets.length; i++) {
        years[yearSheets[i].year] = readYearData(yearSheets[i].sheet, yearSheets[i].year, metaMap);
      }
      return jsonResponse({
        ok: scanRes.ok,
        action: 'scan_receipts',
        error: scanRes.error || '',
        scanResult: scanRes,
        years: years,
        receipts: readReceiptsData(ss),
        receiptStatus: buildReceiptStatusPayload(metaMap),
        serverTime: Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
      });
    }

    if (action === 'save_essential_config') {
      const rules = (body.essentialRules && typeof body.essentialRules === 'object') ? body.essentialRules : {};
      writeMetaEntry(ss, ESSENTIAL_CONFIG_KEY, rules);
      return jsonResponse({
        ok: true,
        action: 'save_essential_config',
        serverTime: Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
      });
    }

    if (action === 'save_month') {
      const year = String(body.year || '');
      const monthIndex = Number(body.monthIndex);
      const yearSheets = resolveYearSheets(ss);
      const found = yearSheets.filter(function (x) { return x.year === year; })[0];
      if (!found) {
        return jsonResponse({ ok: false, error: 'ไม่พบแท็บของปี ' + year });
      }
      writeMonthToSheet(ss, found.sheet, year, monthIndex, body.month || {});
      return jsonResponse({
        ok: true,
        action: 'save_month',
        year: year,
        monthIndex: monthIndex,
        serverTime: Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
      });
    }

    if (action === 'create_year') {
      const newYear = String(body.year || '').trim();
      if (!/^\d{4}$/.test(newYear)) {
        return jsonResponse({ ok: false, error: 'ปี พ.ศ. ไม่ถูกต้อง' });
      }
      const shortYr = newYear.slice(-2);
      let targetSheet = ss.getSheetByName(shortYr);
      if (!targetSheet) {
        const yearSheets = resolveYearSheets(ss);
        const tplEntry = yearSheets[yearSheets.length - 1];
        if (!tplEntry) {
          return jsonResponse({ ok: false, error: 'ไม่พบแท็บต้นแบบสำหรับคัดลอก' });
        }
        targetSheet = tplEntry.sheet.copyTo(ss);
        targetSheet.setName(shortYr);
        // อัปเดตชื่อเดือนและล้างติ๊กทั้งหมดเป็น FALSE
        const slots = detectMonthSlots(targetSheet);
        for (let m = 0; m < 12; m++) {
          const sl = slots[m];
          targetSheet.getRange(sl.hdrRow, sl.colStart).setValue(THAI_MONTHS[m] + ' ' + shortYr);
          targetSheet.getRange(sl.incStartRow, sl.colStart, sl.incCount, 1).setValue(false);
          targetSheet.getRange(sl.expStartRow, sl.colStart, sl.expCount, 1).setValue(false);
        }
      }
      const metaMap = readMetaMap(ss);
      const months = readYearData(targetSheet, newYear, metaMap);
      return jsonResponse({
        ok: true,
        action: 'create_year',
        year: newYear,
        sheetName: shortYr,
        months: months,
        serverTime: Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
      });
    }

    return jsonResponse({ ok: false, error: 'ไม่รู้จักคำสั่ง: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
