/**
 * Google Apps Script API สำหรับ "แผนการเงินรายเดือน" (ซิงค์ 2 ทางกับ Google Sheets)
 *
 * เชื่อมตรงกับชีตเดิมของคุณ ("69Detal" สำหรับปี 2569 และ "70" สำหรับปี 2570 รวมถึงชีตปีใหม่เช่น "71")
 * โดยไม่กระทบสูตรเดิม (=SUMIF, เหลือ, รอเข้า, ยอดจ่ายทั้งหมด, ยอดค้างจ่าย)
 *
 * วิธีติดตั้งใน Google Sheets:
 * 1. เปิด Google Sheet ของคุณ → เมนู ส่วนขยาย (Extensions) → Apps Script
 * 2. ลบโค้ดเดิมทั้งหมด แล้ววางโค้ดนี้ลงไป แล้วกดบันทึก (Ctrl+S)
 * 3. กดปุ่ม "ทำให้ใช้งานได้" (Deploy) มุมขวาบน → "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 * 4. เลือกประเภทเป็น "เว็บแอป" (Web app)
 *    - คำอธิบาย: Monthly Budget 2-Way Sync
 *    - ดำเนินการในฐานะ (Execute as): ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): ทุกคน (Anyone)
 * 5. กด "ทำให้ใช้งานได้" (Deploy) และกดอนุญาตสิทธิ์ (Authorize access)
 * 6. คัดลอก "URL ของเว็บแอป" (ลงท้ายด้วย /exec) ไปวางในเมนู "เชื่อม Sheet" ของเว็บแอป
 */

// จับคู่ปี พ.ศ. กับชื่อแท็บใน Google Sheet ของคุณ (แก้ชื่อแท็บได้ที่นี่)
const YEAR_SHEETS = [
  { year: '2569', sheetName: '69' },
  { year: '2569', sheetName: '69Detal' },
  { year: '2570', sheetName: '70' }
];

// (ไม่บังคับ) ตั้งรหัสผ่าน PIN เพื่อความปลอดภัย เช่น '1234' (ปล่อยว่างไว้หากไม่ต้องการ)
const API_PIN = '';

const META_SHEET_NAME = 'AppSyncMeta';
const ESSENTIAL_CONFIG_KEY = 'config_essential';
const TIMEZONE = 'Asia/Bangkok';
const PURE_MATH_RE = /^=[0-9+\-*/().\s]+$/;

const THAI_MONTHS = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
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
 * ตรวจจับตำแหน่งแถว/คอลัมน์ของทั้ง 12 เดือนในแท็บอัตโนมัติ (รองรับทั้ง 69Detal และ 70)
 */
function detectMonthSlots(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 52);
  const colA = sheet.getRange(1, 1, lastRow, 1).getDisplayValues();
  let block1Row = 1;
  let block2Row = 26;

  for (let r = 0; r < colA.length; r++) {
    const txt = String(colA[r][0] || '').trim();
    if (txt.indexOf('มกราคม') !== -1) block1Row = r + 1;
    if (txt.indexOf('กันยายน') !== -1) block2Row = r + 1;
  }

  const slots = [];
  for (let m = 0; m < 8; m++) {
    slots.push({
      monthIndex: m,
      hdrRow: block1Row,
      colStart: 1 + m * 3,
      incStartRow: block1Row + 4,
      incCount: 3,
      expStartRow: block1Row + 11,
      expCount: 12,
      noteStartRow: block1Row + 23,
      noteEndRow: Math.max(block1Row + 23, block2Row - 2)
    });
  }
  for (let m = 8; m < 12; m++) {
    slots.push({
      monthIndex: m,
      hdrRow: block2Row,
      colStart: 1 + (m - 8) * 3,
      incStartRow: block2Row + 4,
      incCount: 3,
      expStartRow: block2Row + 11,
      expCount: 12,
      noteStartRow: block2Row + 23,
      noteEndRow: Math.min(lastRow, block2Row + 32)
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

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!isAuthorized(params.pin)) {
      return jsonResponse({ ok: false, error: 'รหัส PIN ไม่ถูกต้อง' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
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
      essentialRules: metaMap[ESSENTIAL_CONFIG_KEY] || null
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

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = body.action;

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
    lock.releaseLock();
  }
}
