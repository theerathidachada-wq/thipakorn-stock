/**
 * Google Apps Script Backend สำหรับระบบสต๊อกสินค้า ธิพากร
 * เชื่อมต่อกับ Google Sheet ID: 1vPP5piKt7Y9W4_ynBe6aryytydNvejC3briXqE5oRY4
 * วิธีใช้: คัดลอกโค้ดนี้ไปวางใน Extensions > Apps Script ของ Google Sheet แล้ว Deploy เป็น Web App
 */

const SPREADSHEET_ID = '1vPP5piKt7Y9W4_ynBe6aryytydNvejC3briXqE5oRY4';
const SHEET_PRODUCTS = '📦 ชื่อสินค้า';
const SHEET_TX_OUT = '💰 Transaction ขาย';
const SHEET_TX_IN = '💸 Transaction ซื้อ';
const SHEET_EMPLOYEES = 'ข้อมูลพนักงาน';
const SHEET_STOCK_REPORT = '📊 รายงานสินค้าคงเหลือ';

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAll';
    if (action === 'getAll') {
      return jsonResponse({
        status: 'ok',
        products: getProductsData(),
        employees: getEmployeesData(),
        transactions: getTransactionsData(),
        updatedAt: new Date().toISOString()
      });
    }
    return jsonResponse({ status: 'ok', message: 'Thipakorn Stock API Ready' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    if (action === 'addTxOut') {
      const ws = ss.getSheetByName(SHEET_TX_OUT);
      const d = payload.data;
      const nextNo = Math.max(1, ws.getLastRow());
      ws.appendRow([
        nextNo,
        d.date || formatThaiDate(new Date()),
        d.docNo || '',
        d.sku || '',
        d.productName || '',
        Number(d.unitCost || 0),
        d.unit || '',
        Number(d.reqQty || 0),
        Number(d.issuedQty || 0),
        Number(d.totalCost || 0),
        Number(d.remaining || 0),
        d.location || '',
        d.purpose || '',
        d.requester || '',
        d.team || '',
        d.approver || ''
      ]);
      return jsonResponse({ status: 'ok', message: 'บันทึกการเบิกจ่ายวัสดุลงชีตสำเร็จ' });
    }

    if (action === 'addTxIn') {
      const ws = ss.getSheetByName(SHEET_TX_IN);
      const d = payload.data;
      ws.appendRow([
        d.date || formatThaiDate(new Date()),
        d.productName || '',
        '',
        Number(d.price || 0),
        d.unit || '',
        Number(d.qty || 0),
        Number(d.otherCost || 0),
        Number(d.totalValue || 0),
        d.note || ''
      ]);
      return jsonResponse({ status: 'ok', message: 'บันทึกรับเข้าสต๊อกลงชีตสำเร็จ' });
    }

    if (action === 'addProduct') {
      const ws = ss.getSheetByName(SHEET_PRODUCTS);
      const d = payload.data;
      ws.appendRow([
        d.name || '',
        d.sku || '',
        Number(d.buyPrice || 0),
        d.sellPrice ? Number(d.sellPrice) : '',
        d.unit || '',
        Number(d.minQty || 0)
      ]);
      return jsonResponse({ status: 'ok', message: 'เพิ่มสินค้าใหม่ลงชีตสำเร็จ' });
    }

    if (action === 'updateProduct') {
      const ws = ss.getSheetByName(SHEET_PRODUCTS);
      const d = payload.data;
      const values = ws.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]).trim() === String(d.originalName).trim()) {
          ws.getRange(i + 1, 1, 1, 6).setValues([[
            d.name || '',
            d.sku || '',
            Number(d.buyPrice || 0),
            d.sellPrice ? Number(d.sellPrice) : '',
            d.unit || '',
            Number(d.minQty || 0)
          ]]);
          return jsonResponse({ status: 'ok', message: 'อัปเดตข้อมูลสินค้าสำเร็จ' });
        }
      }
      return jsonResponse({ status: 'error', message: 'ไม่พบสินค้าที่ต้องการแก้ไขในชีต' });
    }

    if (action === 'addEmployee') {
      const ws = ss.getSheetByName(SHEET_EMPLOYEES);
      const d = payload.data;
      const fullDisplay = (d.nickname || '') + ' : ' + (d.firstName || '') + ' ' + (d.lastName || '');
      ws.appendRow([
        fullDisplay.trim(),
        d.nickname || '',
        d.firstName || '',
        d.lastName || '',
        d.team || '',
        ''
      ]);
      return jsonResponse({ status: 'ok', message: 'เพิ่มพนักงานลงชีตสำเร็จ' });
    }

    return jsonResponse({ status: 'error', message: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function getStockBalanceMap(ss) {
  const map = {};
  const ws = ss.getSheetByName(SHEET_STOCK_REPORT);
  if (!ws) return map;
  const rows = ws.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const name = rows[i][0];
    const qty = rows[i][1];
    if (name && String(name).trim() !== '' && qty !== '' && qty !== null && !isNaN(Number(qty))) {
      map[String(name).trim()] = Number(qty);
    }
  }
  return map;
}

function getProductsData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const ws = ss.getSheetByName(SHEET_PRODUCTS);
  if (!ws) return [];
  const stockMap = getStockBalanceMap(ss);
  const rows = ws.getDataRange().getValues();
  const list = [];
  let currentCat = 'ทั่วไป';
  for (let i = 1; i < rows.length; i++) {
    const [name, sku, buyPrice, sellPrice, unit, minQty] = rows[i];
    if (!name || String(name).trim() === '') continue;
    const trimmed = String(name).trim();
    if (!unit && !buyPrice && !minQty) {
      currentCat = trimmed;
    } else {
      const stockVal = (trimmed in stockMap) ? stockMap[trimmed] : 0;
      list.push({
        category: currentCat,
        name: trimmed,
        sku: sku ? String(sku).trim() : '-',
        buyPrice: Number(buyPrice || 0),
        sellPrice: Number(sellPrice || 0),
        unit: unit ? String(unit).trim() : 'ชิ้น',
        minQty: Number(minQty || 0),
        stock: stockVal
      });
    }
  }
  return list;
}

function getEmployeesData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const ws = ss.getSheetByName(SHEET_EMPLOYEES);
  if (!ws) return [];
  const rows = ws.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const [display, nickname, firstName, lastName, team] = rows[i];
    if (!display && !nickname) continue;
    list.push({
      display: String(display || nickname).trim(),
      nickname: String(nickname || '').trim(),
      firstName: String(firstName || '').trim(),
      lastName: String(lastName || '').trim(),
      team: String(team || '').trim()
    });
  }
  return list;
}

function getTransactionsData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const list = [];

  const wsOut = ss.getSheetByName(SHEET_TX_OUT);
  if (wsOut && wsOut.getLastRow() > 1) {
    const last = wsOut.getLastRow();
    const start = Math.max(2, last - 99);
    const rows = wsOut.getRange(start, 1, last - start + 1, 16).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const r = rows[i];
      if (!r[4]) continue;
      list.push({
        id: 'OUT-' + i,
        type: 'OUT',
        date: formatCellDate(r[1]),
        docNo: String(r[2] || ''),
        sku: String(r[3] || '-'),
        productName: String(r[4] || ''),
        unitCost: Number(r[5] || 0),
        unit: String(r[6] || ''),
        reqQty: Number(r[7] || 0),
        qty: Number(r[8] || 0),
        totalValue: Number(r[9] || 0),
        remaining: Number(r[10] || 0),
        location: String(r[11] || ''),
        note: String(r[12] || ''),
        actor: String(r[13] || ''),
        team: String(r[14] || ''),
        approver: String(r[15] || '')
      });
    }
  }

  const wsIn = ss.getSheetByName(SHEET_TX_IN);
  if (wsIn && wsIn.getLastRow() > 1) {
    const last = wsIn.getLastRow();
    const start = Math.max(2, last - 99);
    const rows = wsIn.getRange(start, 1, last - start + 1, 9).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const r = rows[i];
      if (!r[1]) continue;
      list.push({
        id: 'IN-' + i,
        type: 'IN',
        date: formatCellDate(r[0]),
        docNo: 'รับเข้า',
        productName: String(r[1] || ''),
        unitCost: Number(r[3] || 0),
        unit: String(r[4] || ''),
        qty: Number(r[5] || 0),
        totalValue: Number(r[7] || 0),
        note: String(r[8] || ''),
        actor: 'คลังสินค้า',
        team: 'รับเข้าสต๊อก'
      });
    }
  }

  return list;
}

function formatCellDate(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val)) {
    return Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  return String(val);
}

function formatThaiDate(date) {
  const months = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  return date.getDate() + '/' + months[date.getMonth()] + '/' + date.getFullYear();
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
