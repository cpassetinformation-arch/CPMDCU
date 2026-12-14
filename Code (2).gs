/**
 * ระบบทะเบียนสินทรัพย์ — ฝั่งเซิร์ฟเวอร์ (Google Apps Script)
 * ใช้คู่กับไฟล์ index.html
 */

/* ============ ตั้งค่า ============ */
const SHEET_ASSETS = 'Assets';
const SHEET_USERS = 'Users';

// ลำดับคอลัมน์ในชีต Assets (A = 1)
const COL = {
  ASSET_NO: 1,       // A ทะเบียนสินทรัพย์ (ค่าที่อยู่ในบาร์โค้ด)
  SUB_NO: 2,         // B เลขที่ย่อย
  INVENTORY_NO: 3,   // C เลขที่สินค้าคงคลัง
  DESCRIPTION: 4,    // D คำอธิบายสินทรัพย์
  TRANSFER_DATE: 5,  // E วันที่โอนเป็นทุน
  VALUE: 6,          // F มูลค่าการได้มา
  COST_CENTER: 7,    // G คำอธิบายศูนย์ต้นทุน
  USEFUL_LIFE: 8,    // H อายุการใช้งาน
  BRAND: 9,          // I ยี่ห้อ
  MODEL: 10,         // J รุ่น
  SERIAL: 11,        // K หมายเลขเครื่อง
  LOCATION: 12,      // L ที่ตั้ง
  COMPANY: 13,       // M บริษัท
  FUND_CENTER: 14,   // N ศูนย์เงินทุน
  STATUS: 15         // O สถานะการตรวจนับ
};
const ASSET_COLS = 15;

const UNIT_COL = COL.COST_CENTER;    // คอลัมน์ที่ใช้นับสินทรัพย์ของหน่วยงาน (เหมือนโค้ดเดิม: G)
const REPORT_COL = COL.FUND_CENTER;  // คอลัมน์ที่ใช้ค้นหาในหน้ารายงาน (เหมือนโค้ดเดิม: N)

const ALLOWED_STATUSES = ['ใช้งานได้ปกติ', 'ชำรุดรอซ่อม', 'รอจำหน่าย'];
const UNSURVEYED_LABEL = 'ยังไม่ได้ตรวจนับ';
const COUNT_CACHE_SECONDS = 60;
const DASH_CACHE_KEY = 'dashboard_v1';
const NO_UNIT_LABEL = '(ไม่ระบุหน่วยงาน)';

// ผู้ดูแลระบบ: ใส่คำว่า admin ในคอลัมน์ D ของชีต Users ในแถวของผู้ใช้คนนั้น
const USER_ROLE_COL = 4;
const ADMIN_ROLE = 'admin';
const SESSION_HOURS = 12;   // อายุการล็อกอินของผู้ดูแล
const ADMIN_PAGE_SIZE = 30; // จำนวนรายการต่อหน้าในหน้าจัดการ
const MAX_FIELD_LENGTH = 500;

/* ============ หน้าเว็บ ============ */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('ระบบทะเบียนสินทรัพย์')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============ API สำหรับหน้าเว็บที่วางไว้นอก Apps Script ============
   ตั้งแต่ต้นปี 2026 Google ไม่ให้หน้าเว็บที่เปิดจาก script.google.com ใช้กล้องสด (getUserMedia) แล้ว
   จึงต้องวาง index.html ไว้บนโดเมนอื่น (เช่น GitHub Pages) แล้วให้หน้านั้นเรียกฟังก์ชันชุดเดิมผ่าน doPost
   ฟังก์ชันที่เรียกได้ = ชุดเดียวกับที่ google.script.run เรียกได้อยู่แล้ว ไม่ได้เปิดอะไรเพิ่ม
   ต้อง Deploy แบบ "ดำเนินการในฐานะ: ฉัน" และ "ผู้มีสิทธิ์เข้าถึง: ทุกคน" ทุกครั้งที่แก้โค้ดให้ Deploy เวอร์ชันใหม่ */
function apiHandlers_() {
  return {
    verifyLogin: verifyLogin,
    getUnitAssetCount: getUnitAssetCount,
    findAssetByBarcode: findAssetByBarcode,
    updateAssetStatus: updateAssetStatus,
    getDashboard: getDashboard,
    searchAssets: searchAssets,
    adminListAssets: adminListAssets,
    adminGetAsset: adminGetAsset,
    adminSaveAsset: adminSaveAsset,
    adminDeleteAsset: adminDeleteAsset
  };
}

/** รับ { fn: 'ชื่อฟังก์ชัน', args: [...] } คืน { ok: true, result } หรือ { ok: false, error } เป็น JSON */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const name = String(req.fn || '');
    const handlers = apiHandlers_();
    if (!Object.prototype.hasOwnProperty.call(handlers, name)) throw new Error('ไม่รู้จักคำสั่ง: ' + name);
    const args = Array.isArray(req.args) ? req.args : [];
    out = { ok: true, result: handlers[name].apply(null, args) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** เรียก URL */
function getURL() {
  return ScriptApp.getService().getUrl();
}

/** ดึงไฟล์ */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ============ ตัวช่วย ============ */
function clean_(value) {
  return value === null || value === undefined ? '' : String(value).trim();
}

function assetsSheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ASSETS);
}

function countCacheKey_(unit) {
  // ย่อชื่อหน่วยงานเป็นค่าแฮช กันคีย์ยาวเกินที่ CacheService รับได้
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, unit, Utilities.Charset.UTF_8);
  return 'unit_' + Utilities.base64Encode(digest);
}

/* ---------- การเทียบรหัสบาร์โค้ดกับข้อมูลในชีต ---------- */
// ตัวคั่นที่ไม่ถือเป็นส่วนของรหัส: ช่องว่าง อักขระควบคุม ขีด จุด ทับ ดอกจัน ฯลฯ
const CODE_SEPARATORS = /[\s\u0000-\u001F\u007F\u00A0\u200B-\u200D\uFEFF\-_.\/\\*:;,|]+/g;
const MIN_PART_LENGTH = 6;   // ส่วนย่อยของบาร์โค้ดต้องยาวอย่างน้อยเท่านี้จึงนำไปเทียบ
const MIN_AFFIX_LENGTH = 8;  // เทียบแบบ "ขึ้นต้น/ลงท้ายด้วย" เฉพาะเลขที่ยาวอย่างน้อยเท่านี้

/** ค่าจริงในเซลล์เป็นข้อความ (เลข 12 หลักจะไม่กลายเป็น 1.30028E+11 เหมือนค่าที่แสดงในชีต) */
function cellText_(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'number') return isFinite(value) ? String(value) : '';
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  return String(value).trim();
}

/** รหัสในรูปแบบมาตรฐานสำหรับเทียบ: ตัดตัวคั่น ตัวพิมพ์ใหญ่ และตัดเลข 0 นำหน้าถ้าเป็นตัวเลขล้วน */
function codeKey_(value) {
  const key = cellText_(value).toUpperCase().replace(CODE_SEPARATORS, '');
  return /^\d+$/.test(key) ? key.replace(/^0+(?=\d)/, '') : key;
}

/** ส่วนย่อยของบาร์โค้ดที่คั่นด้วยตัวคั่น เช่น "61 130028002258" -> ["130028002258"] */
function codeParts_(code) {
  return cellText_(code).split(CODE_SEPARATORS).map(codeKey_).filter(function (p) {
    return p.length >= MIN_PART_LENGTH;
  });
}

/**
 * หาแถวของสินทรัพย์จากรหัสที่สแกน/พิมพ์  คืน { row, ambiguous }  (row = 0 คือไม่พบ)
 * ลำดับการเทียบ (หยุดที่ระดับแรกที่เจอ):
 *   1) ตรงกับทะเบียนสินทรัพย์ (คอลัมน์ A) โดยไม่สนช่องว่าง/ขีด/เลข 0 นำหน้า
 *   2) ตรงกับ ทะเบียน+เลขที่ย่อย (A+B) หรือ เลขที่สินค้าคงคลัง (คอลัมน์ C)
 *   3) ส่วนใดส่วนหนึ่งของบาร์โค้ดตรงกับทะเบียนหรือเลขที่สินค้าคงคลัง เช่น "61 130028002258"
 *   4) บาร์โค้ดขึ้นต้น/ลงท้ายด้วยทะเบียน หรือทะเบียนลงท้ายด้วยเลขที่พิมพ์ (เลขยาว 8 หลักขึ้นไป)
 * ระดับ 3-4 เป็นการอนุมาน จึงใช้เฉพาะเมื่อชี้ไปที่สินทรัพย์เดียว ถ้ากำกวมจะถือว่าไม่พบ
 */
function findAssetRow_(sheet, code) {
  const raw = cellText_(code);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || !raw) return { row: 0, ambiguous: false };
  const rows = lastRow - 1;

  // ทางลัด: ตรงกันทั้งช่องพอดี (กรณีปกติ เร็วที่สุด)
  const exact = sheet.getRange(2, COL.ASSET_NO, rows, 1).createTextFinder(raw).matchEntireCell(true).findNext();
  if (exact) return { row: exact.getRow(), ambiguous: false };

  const key = codeKey_(raw);
  if (!key) return { row: 0, ambiguous: false };
  const parts = codeParts_(raw).filter(function (p) { return p !== key; });
  const values = sheet.getRange(2, 1, rows, COL.INVENTORY_NO).getValues(); // A:C ค่าจริง ไม่ใช่ค่าที่แสดง

  let best = { level: 99, row: 0, asset: '', ambiguous: false };
  const consider = function (level, index, asset) {
    if (level < best.level) best = { level: level, row: index + 2, asset: asset, ambiguous: false };
    else if (level === best.level && level >= 3 && asset !== best.asset) best.ambiguous = true;
  };

  for (let i = 0; i < rows; i++) {
    const a = codeKey_(values[i][COL.ASSET_NO - 1]);
    const c = codeKey_(values[i][COL.INVENTORY_NO - 1]);
    if (!a && !c) continue;
    if (a && a === key) return { row: i + 2, ambiguous: false }; // ระดับ 1

    if (best.level > 2) {
      const sub = cellText_(values[i][COL.SUB_NO - 1]);
      const rest = a && key.indexOf(a) === 0 ? key.slice(a.length) : null;
      const subMatches = rest !== null && rest !== '' && sub !== '' &&
        (rest === codeKey_(sub) || (/^\d+$/.test(rest) && /^\d+$/.test(sub) && Number(rest) === Number(sub)));
      if (subMatches || (c && c === key)) { consider(2, i, a || c); continue; }
    }
    if (best.level < 3) continue;
    if ((a && parts.indexOf(a) !== -1) || (c && parts.indexOf(c) !== -1)) { consider(3, i, a || c); continue; }
    if (best.level < 4) continue;
    if (a.length >= MIN_AFFIX_LENGTH && key.length > a.length &&
        (key.indexOf(a) === 0 || key.lastIndexOf(a) === key.length - a.length)) { consider(4, i, a); continue; }
    if (key.length >= MIN_AFFIX_LENGTH && a.length > key.length &&
        a.lastIndexOf(key) === a.length - key.length) consider(4, i, a);
  }
  return best.ambiguous ? { row: 0, ambiguous: true } : { row: best.row, ambiguous: false };
}

/** เมื่อไม่พบ: บอกว่าเลขนี้ไปอยู่ตรงไหนของชีต และหน้าตาทะเบียนในคอลัมน์ A เป็นอย่างไร */
function notFoundHints_(sheet, code) {
  const hints = [];
  const rows = sheet.getLastRow() - 1;
  if (rows < 1) return ['ชีต ' + SHEET_ASSETS + ' ยังไม่มีข้อมูลสินทรัพย์'];

  const raw = cellText_(code);
  const words = raw.split(/[\s\u0000-\u001F]+/).filter(function (w) { return w.length >= MIN_PART_LENGTH; });
  if (words.indexOf(raw) === -1) words.push(raw);
  words.sort(function (x, y) { return y.length - x.length; });
  let located = false;
  for (let i = 0; i < words.length && i < 3 && !located; i++) {
    const cell = sheet.createTextFinder(words[i]).findNext(); // ค้นทั้งชีต แบบเป็นส่วนหนึ่งของช่องก็ได้
    if (cell) {
      located = true;
      hints.push('พบ "' + words[i] + '" ที่ช่อง ' + cell.getA1Notation() + ' (ค่าในช่อง: ' + cell.getDisplayValue() +
        ') แต่ระบบค้นจากคอลัมน์ A และ C เท่านั้น');
    }
  }
  if (!located) hints.push('ไม่พบเลขนี้ในชีต ' + SHEET_ASSETS + ' (ตรวจแล้ว ' + rows + ' แถว)');

  const sample = sheet.getRange(2, COL.ASSET_NO, Math.min(rows, 30), 1).getValues()
    .map(function (r) { return cellText_(r[0]); })
    .filter(function (t) { return t !== ''; })
    .slice(0, 2);
  if (sample.length) hints.push('ตัวอย่างทะเบียนในคอลัมน์ A ของชีต: ' + sample.join(' , '));
  return hints;
}

/** อ่านสินทรัพย์ 1 แถว: ใช้ค่าที่แสดงในชีต ยกเว้นเลขรหัสที่ใช้ค่าจริง (กันเลขยาวถูกแสดงเป็น 1.3E+11) */
function readAsset_(sheet, row) {
  const range = sheet.getRange(row, 1, 1, ASSET_COLS);
  const v = range.getDisplayValues()[0];
  const rawValues = range.getValues()[0];
  [COL.ASSET_NO, COL.SUB_NO, COL.INVENTORY_NO].forEach(function (col) {
    if (typeof rawValues[col - 1] === 'number') v[col - 1] = cellText_(rawValues[col - 1]);
  });
  return rowToAsset_(v);
}

/** แปลงแถวข้อมูลเป็นออบเจ็กต์สินทรัพย์ */
function rowToAsset_(v) {
  return {
    assetNumber: v[COL.ASSET_NO - 1],
    subNumber: v[COL.SUB_NO - 1],
    inventoryNumber: v[COL.INVENTORY_NO - 1],
    description: v[COL.DESCRIPTION - 1],
    transferDate: v[COL.TRANSFER_DATE - 1],
    acquisitionValue: v[COL.VALUE - 1],
    costCenter: v[COL.COST_CENTER - 1],
    usefulLife: v[COL.USEFUL_LIFE - 1],
    brand: v[COL.BRAND - 1],
    model: v[COL.MODEL - 1],
    serialNumber: v[COL.SERIAL - 1],
    location: v[COL.LOCATION - 1],
    company: v[COL.COMPANY - 1],
    fundingCenter: v[COL.FUND_CENTER - 1],
    status: clean_(v[COL.STATUS - 1])
  };
}

/* ============ เข้าสู่ระบบ ============ */
/**
 * ตรวจชื่อผู้ใช้/รหัสผ่าน และส่งยอดสินทรัพย์ของหน่วยงานกลับไปพร้อมกัน
 * (ลดการเรียกเซิร์ฟเวอร์จาก 2 รอบเหลือ 1 รอบตอนล็อกอิน)
 */
function verifyLogin(username, password) {
  username = clean_(username);
  password = clean_(password);
  if (!username) return { success: false };

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();

  for (let i = 0; i < data.length; i++) {
    // แปลงเป็นข้อความก่อนเทียบ เพื่อให้รหัสที่เป็นตัวเลขล้วนในชีตล็อกอินได้ด้วย
    if (clean_(data[i][0]) === username && clean_(data[i][1]) === password) {
      const unit = clean_(data[i][2]);
      const role = clean_(data[i][USER_ROLE_COL - 1]).toLowerCase() === ADMIN_ROLE ? ADMIN_ROLE : 'user';
      return {
        success: true,
        unit: unit,
        counts: getUnitAssetCount(unit),
        role: role,
        token: createToken_(username, role) // ใช้ยืนยันสิทธิ์ตอนเรียกฟังก์ชันของผู้ดูแล
      };
    }
  }
  return { success: false };
}

/* ============ ยอดสินทรัพย์ของหน่วยงาน ============ */
function getUnitAssetCount(unit) {
  unit = clean_(unit);
  const cache = CacheService.getScriptCache();
  const cacheKey = countCacheKey_(unit);
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const sheet = assetsSheet_();
  const rows = sheet.getLastRow() - 1; // ไม่นับแถวหัวตาราง
  let totalAssets = 0;
  let checkedAssets = 0;

  if (rows > 0) {
    const units = sheet.getRange(2, UNIT_COL, rows, 1).getValues();
    const statuses = sheet.getRange(2, COL.STATUS, rows, 1).getValues();
    for (let i = 0; i < rows; i++) {
      if (clean_(units[i][0]) === unit) {
        totalAssets++;
        if (clean_(statuses[i][0]) !== '') checkedAssets++;
      }
    }
  }

  const result = {
    totalAssets: totalAssets,
    checkedAssets: checkedAssets,
    remainingAssets: totalAssets - checkedAssets
  };
  cache.put(cacheKey, JSON.stringify(result), COUNT_CACHE_SECONDS);
  return result;
}

/* ============ ค้นหาสินทรัพย์จากบาร์โค้ด ============ */
/**
 * คืนค่า:
 *   { found: false, message, hints }               ไม่พบ
 *   { found: true, alreadyChecked: true,  asset }  พบ และตรวจนับไปแล้ว
 *   { found: true, alreadyChecked: false, asset }  พบ และยังไม่ได้ตรวจนับ
 * การเทียบรหัสยืดหยุ่นตามกติกาใน findAssetRow_  เมื่อไม่พบจะแนบ hints บอกสาเหตุที่เป็นไปได้
 */
function findAssetByBarcode(barcode) {
  barcode = clean_(barcode);
  const sheet = assetsSheet_();
  const hit = findAssetRow_(sheet, barcode);
  if (hit.ambiguous) {
    return {
      found: false,
      message: 'รหัส ' + barcode + ' ตรงกับสินทรัพย์มากกว่าหนึ่งรายการ กรุณาพิมพ์เลขทะเบียนให้ครบทุกหลัก',
      hints: []
    };
  }
  if (!hit.row) {
    return {
      found: false,
      message: 'ไม่พบข้อมูลสินทรัพย์สำหรับรหัส: ' + barcode,
      hints: notFoundHints_(sheet, barcode)
    };
  }
  const asset = readAsset_(sheet, hit.row);
  return { found: true, alreadyChecked: asset.status !== '', asset: asset };
}

/* ============ บันทึกสถานะ ============ */
/**
 * @param {string}  barcode ทะเบียนสินทรัพย์
 * @param {string}  status  หนึ่งในค่า ALLOWED_STATUSES
 * @param {boolean} force   true = เขียนทับสถานะเดิม (ใช้ตอนกด "แก้ไขสถานะ" ของรายการที่เพิ่งบันทึก)
 */
function updateAssetStatus(barcode, status, force) {
  barcode = clean_(barcode);
  status = clean_(status);
  if (ALLOWED_STATUSES.indexOf(status) === -1) {
    return { success: false, message: 'สถานะไม่ถูกต้อง' };
  }

  // กันสองเครื่องบันทึกรายการเดียวกันพร้อมกัน
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'มีผู้ใช้งานพร้อมกันจำนวนมาก กรุณากดอีกครั้ง' };
  }

  try {
    const sheet = assetsSheet_();
    const row = findAssetRow_(sheet, barcode).row; // ใช้กติกาเดียวกับตอนค้นหา จึงได้แถวเดียวกันเสมอ
    if (!row) return { success: false, message: 'ไม่พบ barcode นี้' };

    const values = sheet.getRange(row, 1, 1, ASSET_COLS).getDisplayValues()[0];
    const current = clean_(values[COL.STATUS - 1]);
    if (current !== '' && !force) {
      return {
        success: false,
        alreadyChecked: true,
        currentStatus: current,
        message: 'รายการนี้ถูกตรวจนับแล้ว (' + current + ')'
      };
    }

    sheet.getRange(row, COL.STATUS).setValue(status);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove(DASH_CACHE_KEY); // ให้แดชบอร์ดนับใหม่ในครั้งถัดไป

    // ปรับยอดในแคชแทนการนับใหม่ทั้งชีตทุกครั้งที่สแกน
    const unit = clean_(sheet.getRange(row, UNIT_COL).getValue());
    const cache = CacheService.getScriptCache();
    const cacheKey = countCacheKey_(unit);
    let counts = null;
    const cached = cache.get(cacheKey);
    if (cached) {
      counts = JSON.parse(cached);
      if (current === '') {
        counts.checkedAssets = Math.min(counts.totalAssets, counts.checkedAssets + 1);
        counts.remainingAssets = counts.totalAssets - counts.checkedAssets;
        cache.put(cacheKey, JSON.stringify(counts), COUNT_CACHE_SECONDS);
      }
    }

    return { success: true, message: 'อัปเดตสถานะสำเร็จ', status: status, unit: unit, counts: counts };
  } catch (error) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + error.toString() };
  } finally {
    lock.releaseLock();
  }
}

/* ============ แดชบอร์ด ============ */
function toNumber_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : 0;
  const n = parseFloat(String(value).replace(/[^0-9.\-]/g, ''));
  return isFinite(n) ? n : 0;
}

/**
 * สรุปผลทั้งชีตในรอบเดียว (อ่าน 3 คอลัมน์: หน่วยงาน, สถานะ, มูลค่า) แล้วเก็บแคช 60 วินาที
 * counts / values เรียงตาม ALLOWED_STATUSES และช่องสุดท้าย = สถานะอื่น ๆ ที่ไม่อยู่ในรายการ
 * คืนค่า { statuses, updatedAt, all: {total, checked, value, counts, values}, units: [{name, ...}] }
 */
function getDashboard() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(DASH_CACHE_KEY);
  if (cached) return JSON.parse(cached);

  const n = ALLOWED_STATUSES.length;
  const blank = function () {
    const zeros = [];
    for (let i = 0; i <= n; i++) zeros.push(0);
    return { total: 0, checked: 0, value: 0, counts: zeros.slice(), values: zeros.slice() };
  };
  const all = blank();
  const byUnit = {};

  const sheet = assetsSheet_();
  const rows = sheet.getLastRow() - 1;
  if (rows > 0) {
    const units = sheet.getRange(2, UNIT_COL, rows, 1).getValues();
    const statuses = sheet.getRange(2, COL.STATUS, rows, 1).getValues();
    const values = sheet.getRange(2, COL.VALUE, rows, 1).getValues();
    for (let i = 0; i < rows; i++) {
      const name = clean_(units[i][0]) || NO_UNIT_LABEL;
      const status = clean_(statuses[i][0]);
      const value = toNumber_(values[i][0]);
      const unit = byUnit[name] || (byUnit[name] = blank());
      const targets = [all, unit];
      for (let t = 0; t < targets.length; t++) {
        const sum = targets[t];
        sum.total++;
        sum.value += value;
        if (status !== '') {
          let k = ALLOWED_STATUSES.indexOf(status);
          if (k === -1) k = n;
          sum.checked++;
          sum.counts[k]++;
          sum.values[k] += value;
        }
      }
    }
  }

  const round2 = function (x) { return Math.round(x * 100) / 100; };
  const tidy = function (sum) { sum.value = round2(sum.value); sum.values = sum.values.map(round2); return sum; };
  const result = {
    statuses: ALLOWED_STATUSES,
    updatedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm'),
    all: tidy(all),
    units: Object.keys(byUnit).map(function (name) {
      const sum = tidy(byUnit[name]);
      sum.name = name;
      return sum;
    })
  };
  try {
    cache.put(DASH_CACHE_KEY, JSON.stringify(result), COUNT_CACHE_SECONDS);
  } catch (e) {
    // ข้อมูลใหญ่เกินที่แคชรับได้ (หน่วยงานเยอะมาก) ก็ไม่เป็นไร ครั้งหน้าจะนับใหม่
  }
  return result;
}

/* ============ เซสชันและสิทธิ์ผู้ดูแล ============
   token = ข้อมูลผู้ใช้ + ลายเซ็น HMAC ที่สร้างจากกุญแจลับของสคริปต์
   ฝั่งหน้าเว็บแก้ token เองไม่ได้ เพราะไม่มีกุญแจลับ ฟังก์ชัน admin* ทุกตัวตรวจ token ก่อนทำงาน */
function sessionSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('SESSION_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('SESSION_SECRET', secret);
  }
  return secret;
}

function tokenSignature_(body) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, sessionSecret_()));
}

function createToken_(username, role) {
  const payload = { u: username, r: role, e: Date.now() + SESSION_HOURS * 3600000 };
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(payload), Utilities.Charset.UTF_8);
  return body + '.' + tokenSignature_(body);
}

function readToken_(token) {
  token = clean_(token);
  const dot = token.lastIndexOf('.');
  if (dot < 1) return null;
  const body = token.slice(0, dot);
  if (tokenSignature_(body) !== token.slice(dot + 1)) return null;
  try {
    const payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString());
    return payload && payload.e > Date.now() ? payload : null;
  } catch (e) {
    return null;
  }
}

/** คืน null ถ้าเป็นผู้ดูแลที่ล็อกอินอยู่ ไม่เช่นนั้นคืนผลลัพธ์ปฏิเสธให้ส่งกลับหน้าเว็บ */
function adminDenied_(token) {
  const session = readToken_(token);
  if (!session) return { success: false, auth: true, message: 'หมดเวลาการเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่' };
  if (session.r !== ADMIN_ROLE) return { success: false, auth: true, message: 'บัญชีนี้ไม่มีสิทธิ์ผู้ดูแลระบบ' };
  return null;
}

/* ============ ผู้ดูแล: เพิ่ม / แก้ไข / ลบ ครุภัณฑ์ ============ */
const ASSET_FIELD_COLS = [
  ['assetNumber', COL.ASSET_NO], ['subNumber', COL.SUB_NO], ['inventoryNumber', COL.INVENTORY_NO],
  ['description', COL.DESCRIPTION], ['transferDate', COL.TRANSFER_DATE], ['acquisitionValue', COL.VALUE],
  ['costCenter', COL.COST_CENTER], ['usefulLife', COL.USEFUL_LIFE], ['brand', COL.BRAND], ['model', COL.MODEL],
  ['serialNumber', COL.SERIAL], ['location', COL.LOCATION], ['company', COL.COMPANY],
  ['fundingCenter', COL.FUND_CENTER], ['status', COL.STATUS]
];
const CODE_COLS = [COL.ASSET_NO, COL.SUB_NO, COL.INVENTORY_NO, COL.SERIAL]; // คอลัมน์รหัส ต้องไม่เสียเลข 0 นำหน้า

function subKey_(value) { return codeKey_(value) || '0'; }

/** ข้อความปัจจุบันของแต่ละช่องในแถว (รหัสใช้ค่าจริง อย่างอื่นใช้ค่าที่แสดง) */
function rowTexts_(sheet, row) {
  const range = sheet.getRange(row, 1, 1, ASSET_COLS);
  const shown = range.getDisplayValues()[0];
  const rawValues = range.getValues()[0];
  return shown.map(function (text, i) {
    return typeof rawValues[i] === 'number' && CODE_COLS.indexOf(i + 1) !== -1 ? cellText_(rawValues[i]) : String(text).trim();
  });
}

/** ยืนยันว่าแถวนี้ยังเป็นรายการเดิม (กันแก้/ลบผิดแถวเมื่อมีคนเพิ่ม ลบ หรือเรียงชีตระหว่างนั้น) */
function isSameAsset_(sheet, row, original) {
  row = Number(row);
  if (!original || row !== Math.floor(row) || row < 2 || row > sheet.getLastRow()) return false;
  const v = sheet.getRange(row, 1, 1, COL.SUB_NO).getValues()[0];
  return cellText_(v[COL.ASSET_NO - 1]) === clean_(original.assetNumber) &&
    cellText_(v[COL.SUB_NO - 1]) === clean_(original.subNumber);
}

/** เขียนข้อความลงช่อง: กันสูตร และรักษาเลข 0 นำหน้า/เลขยาวของคอลัมน์รหัส */
function writeCell_(sheet, row, col, text) {
  const cell = sheet.getRange(row, col);
  if (CODE_COLS.indexOf(col) !== -1 && (/^0\d/.test(text) || /^\d{16,}$/.test(text))) cell.setNumberFormat('@');
  cell.setValue(/^[=+]/.test(text) ? "'" + text : text);
}

function clearSummaryCaches_(units) {
  const cache = CacheService.getScriptCache();
  cache.remove(DASH_CACHE_KEY);
  units.forEach(function (unit) { cache.remove(countCacheKey_(clean_(unit))); });
}

/**
 * รายการครุภัณฑ์สำหรับหน้าจัดการ เรียงจากแถวล่าสุดก่อน
 * query ว่าง = ทั้งหมด, ไม่ว่าง = ค้นจากทะเบียน เลขที่สินค้าคงคลัง คำอธิบาย หน่วยงาน
 */
function adminListAssets(token, query, offset) {
  const denied = adminDenied_(token);
  if (denied) return denied;
  query = clean_(query).toLowerCase();
  offset = Math.max(0, Math.floor(Number(offset) || 0));

  const result = { success: true, total: 0, items: [], units: [] };
  const sheet = assetsSheet_();
  const rows = sheet.getLastRow() - 1;
  if (rows < 1) return result;

  const info = sheet.getRange(2, 1, rows, COL.DESCRIPTION).getValues(); // A:D
  const units = sheet.getRange(2, UNIT_COL, rows, 1).getValues();
  const statuses = sheet.getRange(2, COL.STATUS, rows, 1).getValues();
  const queryKey = codeKey_(query);
  const unitSet = {};

  for (let i = rows - 1; i >= 0; i--) {
    const assetNumber = cellText_(info[i][COL.ASSET_NO - 1]);
    const inventory = cellText_(info[i][COL.INVENTORY_NO - 1]);
    const description = cellText_(info[i][COL.DESCRIPTION - 1]);
    const unit = cellText_(units[i][0]);
    if (!assetNumber && !description) continue; // แถวว่าง
    if (unit) unitSet[unit] = true;
    if (query) {
      const text = (assetNumber + ' ' + inventory + ' ' + description + ' ' + unit).toLowerCase();
      const hit = text.indexOf(query) !== -1 ||
        (queryKey.length >= 3 && codeKey_(assetNumber).indexOf(queryKey) !== -1);
      if (!hit) continue;
    }
    if (result.total >= offset && result.items.length < ADMIN_PAGE_SIZE) {
      result.items.push({
        row: i + 2,
        assetNumber: assetNumber,
        subNumber: cellText_(info[i][COL.SUB_NO - 1]),
        description: description,
        unit: unit,
        status: cellText_(statuses[i][0])
      });
    }
    result.total++;
  }
  result.units = Object.keys(unitSet).sort().slice(0, 500); // ใช้เป็นตัวเลือกชื่อหน่วยงานในฟอร์ม
  return result;
}

/** ข้อมูลครบทุกช่องของ 1 รายการ สำหรับเปิดฟอร์มแก้ไข */
function adminGetAsset(token, row, original) {
  const denied = adminDenied_(token);
  if (denied) return denied;
  const sheet = assetsSheet_();
  if (!isSameAsset_(sheet, row, original)) {
    return { success: false, stale: true, message: 'ข้อมูลในชีตเปลี่ยนไปแล้ว กรุณาค้นหารายการนี้ใหม่' };
  }
  return { success: true, row: Number(row), asset: readAsset_(sheet, Number(row)) };
}

/**
 * เพิ่มรายการใหม่ (row = 0) หรือแก้ไขรายการเดิม (row = เลขแถว, original = ทะเบียน/เลขที่ย่อยเดิม)
 * ตอนแก้ไขจะเขียนเฉพาะช่องที่เปลี่ยน ช่องอื่นในแถวไม่ถูกแตะ
 */
function adminSaveAsset(token, row, original, asset) {
  const denied = adminDenied_(token);
  if (denied) return denied;

  asset = asset || {};
  const next = {};
  ASSET_FIELD_COLS.forEach(function (f) { next[f[0]] = clean_(asset[f[0]]).slice(0, MAX_FIELD_LENGTH); });
  if (!next.assetNumber) return { success: false, message: 'กรุณากรอกทะเบียนสินทรัพย์' };
  if (!next.description) return { success: false, message: 'กรุณากรอกคำอธิบายสินทรัพย์' };

  row = Math.floor(Number(row) || 0);
  const isNew = row === 0;

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'มีผู้ใช้งานพร้อมกันจำนวนมาก กรุณากดอีกครั้ง' };
  }

  try {
    const sheet = assetsSheet_();
    let current = null;
    if (!isNew) {
      if (!isSameAsset_(sheet, row, original)) {
        return { success: false, stale: true, message: 'ข้อมูลในชีตเปลี่ยนไปแล้ว กรุณาค้นหารายการนี้ใหม่' };
      }
      current = rowTexts_(sheet, row);
    }
    const currentStatus = current ? current[COL.STATUS - 1] : '';
    if (next.status && ALLOWED_STATUSES.indexOf(next.status) === -1 && next.status !== currentStatus) {
      return { success: false, message: 'สถานะไม่ถูกต้อง' };
    }

    // ทะเบียน + เลขที่ย่อย ต้องไม่ซ้ำกับรายการอื่น
    const keyChanged = isNew || next.assetNumber !== current[COL.ASSET_NO - 1] || next.subNumber !== current[COL.SUB_NO - 1];
    const lastRow = sheet.getLastRow();
    if (keyChanged && lastRow >= 2) {
      const keys = sheet.getRange(2, 1, lastRow - 1, COL.SUB_NO).getValues();
      const wantAsset = codeKey_(next.assetNumber);
      const wantSub = subKey_(next.subNumber);
      for (let i = 0; i < keys.length; i++) {
        if (i + 2 === row) continue;
        if (codeKey_(keys[i][COL.ASSET_NO - 1]) === wantAsset && subKey_(keys[i][COL.SUB_NO - 1]) === wantSub) {
          return {
            success: false,
            message: 'มีทะเบียน ' + next.assetNumber + ' เลขที่ย่อย ' + (next.subNumber || '0') + ' อยู่แล้วที่แถว ' + (i + 2)
          };
        }
      }
    }

    const target = isNew ? Math.max(lastRow, 1) + 1 : row;
    let changed = 0;
    ASSET_FIELD_COLS.forEach(function (f) {
      const col = f[1];
      const text = next[f[0]];
      if (current && text === current[col - 1]) return; // ไม่เปลี่ยน ไม่ต้องเขียน
      if (isNew && text === '') return;
      writeCell_(sheet, target, col, text);
      changed++;
    });
    SpreadsheetApp.flush();
    clearSummaryCaches_([next.costCenter, current ? current[UNIT_COL - 1] : '']);

    return {
      success: true,
      row: target,
      message: isNew ? 'เพิ่มรายการแล้ว' : (changed ? 'บันทึกการแก้ไขแล้ว' : 'ไม่มีข้อมูลที่เปลี่ยนแปลง'),
      asset: readAsset_(sheet, target)
    };
  } catch (error) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + error.toString() };
  } finally {
    lock.releaseLock();
  }
}

/** ลบทั้งแถวออกจากชีต (กู้คืนได้จากประวัติเวอร์ชันของ Google Sheets เท่านั้น) */
function adminDeleteAsset(token, row, original) {
  const denied = adminDenied_(token);
  if (denied) return denied;

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'มีผู้ใช้งานพร้อมกันจำนวนมาก กรุณากดอีกครั้ง' };
  }

  try {
    const sheet = assetsSheet_();
    if (!isSameAsset_(sheet, row, original)) {
      return { success: false, stale: true, message: 'ข้อมูลในชีตเปลี่ยนไปแล้ว กรุณาค้นหารายการนี้ใหม่' };
    }
    row = Number(row);
    const unit = cellText_(sheet.getRange(row, UNIT_COL).getValue());
    sheet.deleteRow(row);
    SpreadsheetApp.flush();
    clearSummaryCaches_([unit]);
    return { success: true, message: 'ลบรายการแล้ว' };
  } catch (error) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + error.toString() };
  } finally {
    lock.releaseLock();
  }
}

/* ============ รายงาน ============ */
/** data แต่ละแถว = [ทะเบียนสินทรัพย์, คำอธิบาย, สถานะ, ตรวจนับแล้วหรือยัง(true/false)] */
function searchAssets(costCenter) {
  costCenter = clean_(costCenter);
  const empty = { total: 0, surveyed: 0, unsurveyed: 0, data: [] };
  if (!costCenter) return empty;

  const sheet = assetsSheet_();
  const rows = sheet.getLastRow() - 1;
  if (rows < 1) return empty;

  const info = sheet.getRange(2, 1, rows, COL.DESCRIPTION).getValues(); // A:D อ่านครั้งเดียว
  const keys = sheet.getRange(2, REPORT_COL, rows, 1).getValues();
  const statuses = sheet.getRange(2, COL.STATUS, rows, 1).getDisplayValues();

  const data = [];
  let surveyed = 0;
  for (let i = 0; i < rows; i++) {
    if (clean_(keys[i][0]) !== costCenter) continue;
    const status = clean_(statuses[i][0]);
    const done = status !== '';
    if (done) surveyed++;
    data.push([cellText_(info[i][COL.ASSET_NO - 1]), cellText_(info[i][COL.DESCRIPTION - 1]), done ? status : UNSURVEYED_LABEL, done]);
  }

  return { total: data.length, surveyed: surveyed, unsurveyed: data.length - surveyed, data: data };
}