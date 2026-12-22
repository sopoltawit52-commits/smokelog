/**
 * SmokeLog Google Apps Script Backend
 * วิธีติดตั้ง:
 * 1. เปิด Google Sheet "SmokeLog Database"
 * 2. เมนู Extensions (ส่วนขยาย) -> Apps Script
 * 3. ลบโค้ดเดิมออกแล้ววางโค้ดนี้ลงไปทั้งหมด จากนั้นกด Save
 * 4. กด Deploy -> New deployment -> เลือกประเภท Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. คัดลอก Web App URL (https://script.google.com/macros/s/.../exec)
 * 6. นำ URL ไปวางในปุ่มตั้งค่า (Settings) บนหน้าเว็บ SmokeLog บน GitHub Pages
 */

const SHEET_BRANDS = 'Brands';
const SHEET_LOGS = 'Logs';

const BRAND_HEADERS = ['id', 'name', 'pricePerPack', 'perPack', 'totalOwned', 'remaining', 'color'];
const LOG_HEADERS = ['id', 'timestamp', 'brandId', 'brandName', 'qty', 'cost', 'note'];

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  }
  return sheet;
}

function sheetToObjects(sheet, headers) {
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row[0]) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      obj[headers[c]] = row[c];
    }
    rows.push(obj);
  }
  return rows;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// ดึงข้อมูลทั้งหมด (GET ?action=getAll)
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const brandsSheet = getOrCreateSheet(ss, SHEET_BRANDS, BRAND_HEADERS);
    const logsSheet = getOrCreateSheet(ss, SHEET_LOGS, LOG_HEADERS);

    const brands = sheetToObjects(brandsSheet, BRAND_HEADERS).map(b => ({
      id: String(b.id),
      name: String(b.name),
      pricePerPack: Number(b.pricePerPack) || 0,
      perPack: Number(b.perPack) || 20,
      totalOwned: Number(b.totalOwned) || 0,
      remaining: Number(b.remaining) || 0,
      color: String(b.color || '#0f766e')
    }));

    const logs = sheetToObjects(logsSheet, LOG_HEADERS).map(l => ({
      id: String(l.id),
      timestamp: l.timestamp instanceof Date ? l.timestamp.toISOString() : String(l.timestamp),
      brandId: String(l.brandId),
      brandName: String(l.brandName),
      qty: Number(l.qty) || 1,
      cost: Number(l.cost) || 0,
      note: String(l.note || '')
    }));

    return jsonResponse({ ok: true, brands, logs });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

// ซิงค์ข้อมูลทั้งหมดกลับไปที่ Google Sheets (POST text/plain JSON)
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const raw = (e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const brandsSheet = getOrCreateSheet(ss, SHEET_BRANDS, BRAND_HEADERS);
    const logsSheet = getOrCreateSheet(ss, SHEET_LOGS, LOG_HEADERS);

    if (data.action === 'syncAll') {
      const brands = Array.isArray(data.brands) ? data.brands : [];
      const logs = Array.isArray(data.logs) ? data.logs : [];

      brandsSheet.clearContents();
      brandsSheet.appendRow(BRAND_HEADERS);
      if (brands.length > 0) {
        const bRows = brands.map(b => [
          b.id, b.name, Number(b.pricePerPack) || 0, Number(b.perPack) || 20,
          Number(b.totalOwned) || 0, Number(b.remaining) || 0, b.color || '#0f766e'
        ]);
        brandsSheet.getRange(2, 1, bRows.length, BRAND_HEADERS.length).setValues(bRows);
      }

      logsSheet.clearContents();
      logsSheet.appendRow(LOG_HEADERS);
      if (logs.length > 0) {
        const lRows = logs.map(l => [
          l.id, l.timestamp, l.brandId, l.brandName,
          Number(l.qty) || 1, Number(l.cost) || 0, l.note || ''
        ]);
        logsSheet.getRange(2, 1, lRows.length, LOG_HEADERS.length).setValues(lRows);
      }

      return jsonResponse({ ok: true, brandsCount: brands.length, logsCount: logs.length });
    }

    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
