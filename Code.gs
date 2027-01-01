/**
 * SmokeLog Google Apps Script Backend (รองรับล็อตการซื้อ / FIFO)
 * วิธีติดตั้ง / อัปเดต:
 * 1. เปิด Google Sheet "SmokeLog Database" -> Extensions -> Apps Script
 * 2. วางโค้ดนี้แทนที่ทั้งหมดใน รหัส.gs แล้วกด Save
 * 3. Deploy -> Manage deployments -> Edit (รูปดินสอ) -> Version: New version -> Deploy
 *    (ใช้ Web App URL เดิมได้ทันที ไม่ต้องเปลี่ยน URL ในเว็บ)
 */

const SHEET_BRANDS = 'Brands';
const SHEET_LOGS = 'Logs';
const SHEET_PURCHASES = 'Purchases';

const BRAND_HEADERS = ['id', 'name', 'pricePerPack', 'perPack', 'totalOwned', 'remaining', 'color'];
const LOG_HEADERS = ['id', 'timestamp', 'brandId', 'brandName', 'qty', 'cost', 'note'];
const PURCHASE_HEADERS = ['id', 'date', 'brandId', 'brandName', 'store', 'packs', 'perPack', 'qtyTotal', 'qtyRemaining', 'pricePerPack', 'totalPaid', 'note'];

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
    const purchasesSheet = getOrCreateSheet(ss, SHEET_PURCHASES, PURCHASE_HEADERS);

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

    const purchases = sheetToObjects(purchasesSheet, PURCHASE_HEADERS).map(p => ({
      id: String(p.id),
      date: p.date instanceof Date ? p.date.toISOString() : String(p.date),
      brandId: String(p.brandId),
      brandName: String(p.brandName),
      store: String(p.store || ''),
      packs: Number(p.packs) || 0,
      perPack: Number(p.perPack) || 20,
      qtyTotal: Number(p.qtyTotal) || 0,
      qtyRemaining: Number(p.qtyRemaining) || 0,
      pricePerPack: Number(p.pricePerPack) || 0,
      totalPaid: Number(p.totalPaid) || 0,
      note: String(p.note || '')
    }));

    return jsonResponse({ ok: true, brands, logs, purchases });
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
    const purchasesSheet = getOrCreateSheet(ss, SHEET_PURCHASES, PURCHASE_HEADERS);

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

      let purchasesCount = 0;
      if (Array.isArray(data.purchases)) {
        const purchases = data.purchases;
        purchasesCount = purchases.length;
        purchasesSheet.clearContents();
        purchasesSheet.appendRow(PURCHASE_HEADERS);
        if (purchases.length > 0) {
          const pRows = purchases.map(p => [
            p.id, p.date, p.brandId, p.brandName, p.store || '',
            Number(p.packs) || 0, Number(p.perPack) || 20,
            Number(p.qtyTotal) || 0, Number(p.qtyRemaining) || 0,
            Number(p.pricePerPack) || 0, Number(p.totalPaid) || 0,
            p.note || ''
          ]);
          purchasesSheet.getRange(2, 1, pRows.length, PURCHASE_HEADERS.length).setValues(pRows);
        }
      }

      return jsonResponse({
        ok: true,
        brandsCount: brands.length,
        logsCount: logs.length,
        purchasesCount
      });
    }

    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
