// ============================================================
// PACK STATION PRO — Code.gs
// ============================================================
// 📌 แผนที่ชีตและคอลัมน์ทั้งหมดในระบบ
//
// ┌─────────────┬──────────────────────────────────────────┐
// │ ชีต         │ คอลัมน์                                  │
// ├─────────────┼──────────────────────────────────────────┤
// │ Database    │ A=รหัสขนส่ง B=วันที่ C=เลขIV            │
// │             │ D=จำนวนชิ้น E=จำนวนกล่อง F=ชื่อขนส่ง   │
// │             │ G=รหัสกล่อง H=สถานะ I=รูปทะเบียน(URL)  │
// ├─────────────┼──────────────────────────────────────────┤
// │ ขนส่ง       │ A=รหัสขนส่ง B=ชื่อขนส่ง                 │
// ├─────────────┼──────────────────────────────────────────┤
// │ StockItems  │ A=ชื่อกล่อง B=คำอธิบาย C=เกณฑ์เขียว    │
// │             │ D=เกณฑ์เหลือง E=หน่วย F=URL รูปภาพ      │
// ├─────────────┼──────────────────────────────────────────┤
// │ Stock       │ A=วันที่ B=ชื่อกล่อง C=นับจริง          │
// │             │ D=รับ/จ่าย E=คงเหลือ                    │
// ├─────────────┼──────────────────────────────────────────┤
// │ StockLog    │ A=วันที่ B=ชื่อกล่อง C=นับจริง          │
// │             │ D=รับ/จ่าย E=คงเหลือ                    │
// └─────────────┴──────────────────────────────────────────┘
//
// ⚠️ วิธีเพิ่ม/ย้ายคอลัมน์ — ต้องแก้ทุกจุดที่มีป้ายกำกับ:
//   [COL-DB]       = ใช้ index ของชีต Database
//   [COL-CARRIER]  = ใช้ index ของชีต ขนส่ง
//   [COL-SKITEM]   = ใช้ index ของชีต StockItems
//   [COL-STOCK]    = ใช้ index ของชีต Stock / StockLog
//   [RANGE-DB]     = getRange ที่กำหนดจำนวนคอลัมน์ของ Database
//   [RANGE-SKITEM] = getRange ที่กำหนดจำนวนคอลัมน์ของ StockItems
//   [RANGE-STOCK]  = getRange ที่กำหนดจำนวนคอลัมน์ของ Stock/StockLog
// ============================================================


// ── Spreadsheet IDs ──────────────────────────────────────────
// เพิ่มลิ้งของปีใหม่ตรงนี้!
const REPORT_SHEET_IDS = {
  '2569': '12g0C5ybF5q1xAPhyvh_MrFp1qn-XeVa75ER3l77E2eM',
};

// ชื่อ tab แต่ละเดือน (เหมือนกันทุกปี)
const MONTH_TABS = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน',
  'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม',
  'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
];

// ── RCOL: index คอลัมน์ในชีต Report (ชีตรายงานยอดขาย) ────────
// ⚠️ [COL-REPORT] ถ้าเพิ่ม/เลื่อนคอลัมน์ในชีต Report → แก้ตรงนี้จุดเดียว
//    แล้วทุก function ที่ใช้ RCOL จะอัปเดตอัตโนมัติ
const RCOL = {
  customerCode: 0,  // Col A — รหัสขนส่ง
  carrier: 1,  // Col B — ชื่อขนส่ง
  iv: 2,  // Col C — เลขที่เอกสาร (IV)
  staff: 3,  // Col D — พนักงานขาย
  custName: 4,  // Col E — ลูกค้า
  date: 5,  // Col F — วันที่
  productCode: 6,  // Col G — รหัสสินค้า
  productName: 7,  // Col H — ชื่อสินค้า
  qty: 8,  // Col I — จำนวน
  unit: 9,  // Col J — หน่วย
  price: 10, // Col K — ราคา/หน่วย
  total: 11, // Col L — จำนวนเงิน
  boxes: 12, // Col M — จำนวนกล่อง
  province: 14, // Col O — จังหวัด (ข้าม Col N)
};


// ============================================================
// doGet / URL Helpers
// ============================================================
function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page : 'index';

  if (page === 'dashboard') {
    return HtmlService.createTemplateFromFile('Dashboard').evaluate()
      .setTitle('Dashboard · Pack Station Pro')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  if (page === 'stockreport') {
    return HtmlService.createTemplateFromFile('StockReport').evaluate()
      .setTitle('Stock Report · Pack Station Pro')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  if (page === 'stock') {
    const boxParam = (e && e.parameter && e.parameter.box) ? e.parameter.box : '';
    const userParam = (e && e.parameter && e.parameter.user) ? e.parameter.user : '';
    return HtmlService.createTemplateFromFile('Stock').evaluate()
      .setTitle('Consumables & Stock · Pack Station Pro')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .append(`<script>window._targetBox = ${JSON.stringify(boxParam)}; window._loggedUser = ${JSON.stringify(userParam)};<\/script>`);
  }

  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Pack Station Pro')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getDashboardUrl() {
  return ScriptApp.getService().getUrl() + '?page=dashboard';
}

function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}

function getStockUrl(userName) {
  const base = ScriptApp.getService().getUrl() + '?page=stock';
  if (userName) return base + '&user=' + encodeURIComponent(String(userName).trim());
  return base;
}

function getStockReportUrl() {
  return ScriptApp.getService().getUrl() + '?page=stockreport';
}


// ============================================================
// getThaiGeoJson — ดึง GeoJSON แผนที่ไทย (ไม่มีการอ่าน/เขียน Sheet)
// ============================================================
function getThaiGeoJson() {
  const cache = CacheService.getScriptCache();
  const KEY1 = 'thai_geo_p1';
  const KEY2 = 'thai_geo_p2';
  const KEY3 = 'thai_geo_p3';

  try {
    const p1 = cache.get(KEY1);
    if (p1) {
      const p2 = cache.get(KEY2) || '';
      const p3 = cache.get(KEY3) || '';
      return JSON.parse(p1 + p2 + p3);
    }
  } catch (e) { }

  const urls = [
    'https://cdn.jsdelivr.net/gh/apisit/thailand.json@master/thailand.json',
    'https://raw.githubusercontent.com/apisit/thailand.json/master/thailand.json',
  ];

  let geo = null;
  for (const url of urls) {
    try {
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      if (res.getResponseCode() === 200) {
        geo = JSON.parse(res.getContentText('UTF-8'));
        break;
      }
    } catch (e) { }
  }

  if (!geo) return null;

  try {
    const str = JSON.stringify(geo);
    const chunk = Math.ceil(str.length / 3);
    cache.put(KEY1, str.slice(0, chunk), 21600);
    cache.put(KEY2, str.slice(chunk, chunk * 2), 21600);
    cache.put(KEY3, str.slice(chunk * 2), 21600);
  } catch (e) { }

  return geo;
}


// ============================================================
// getDashboardData — อ่านชีต Report รายเดือน
// ============================================================
function getDashboardData(yearStr) {
  yearStr = yearStr || '2569';
  const ssId = REPORT_SHEET_IDS[yearStr];
  if (!ssId) return { months: [], error: 'ไม่พบ Spreadsheet ID สำหรับปี ' + yearStr };

  let ss;
  try {
    ss = SpreadsheetApp.openById(ssId);
  } catch (e) {
    return { months: [], error: 'เปิด Spreadsheet ไม่ได้: ' + e.message };
  }

  const result = { months: [] };

  MONTH_TABS.forEach((tabName, monthIdx) => {
    const sheet = ss.getSheetByName(tabName);
    if (!sheet || sheet.getLastRow() < 2) return;

    // ⚠️ [COL-REPORT] อ่านทุกคอลัมน์อัตโนมัติด้วย getDataRange()
    //    ค่า index ใช้ผ่าน RCOL ที่ประกาศด้านบน
    //    ถ้าเพิ่ม/เลื่อนคอลัมน์ในชีต Report → แก้ RCOL ด้านบนจุดเดียว
    const data = sheet.getDataRange().getValues();

    const ordersSet = new Set();
    let pieces = 0, revenue = 0, boxes = 0;
    const carriers = {}, carrierRows = {},
      staffMap = {}, custMap = {}, custRows = {},
      prodMap = {}, provMap = {},
      custNameMap = {},
      provIVSet = {},
      provProdMap = {},
      provCustMap = {},
      provCustIVSet = {};

    // Pass 1: สร้าง ivProvMap
    const ivProvMap = {};
    let lastProv = '';
    for (let i = 1; i < data.length; i++) {
      const iv = String(data[i][RCOL.iv] || '').trim();
      const rawProv = String(data[i][RCOL.province] || '').trim();
      if (rawProv) lastProv = rawProv;
      if (iv && !ivProvMap[iv]) ivProvMap[iv] = lastProv || '';
    }

    // Pass 2: วนนับข้อมูล
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const iv = String(row[RCOL.iv] || '').trim();
      const qty = Number(row[RCOL.qty]) || 0;
      const total = Number(row[RCOL.total]) || 0;
      const numBoxes = Number(row[RCOL.boxes]) || 0;
      const carrier = String(row[RCOL.carrier] || '').trim();
      const staff = String(row[RCOL.staff] || '').trim();
      const custCode = String(row[RCOL.customerCode] || '').trim();
      const custName = String(row[RCOL.custName] || '').trim();
      const pCode = String(row[RCOL.productCode] || '').trim();
      const pName = String(row[RCOL.productName] || '').trim();
      const province = iv ? (ivProvMap[iv] || '') : '';

      pieces += qty;
      revenue += total;
      boxes += numBoxes;

      if (pCode) {
        if (!prodMap[pCode]) prodMap[pCode] = { name: pName, qty: 0, revenue: 0 };
        prodMap[pCode].qty += qty;
        prodMap[pCode].revenue += total;
      }

      if (province) {
        if (!provMap[province]) provMap[province] = { orders: 0, pieces: 0, revenue: 0 };
        provMap[province].pieces += qty;
        provMap[province].revenue += total;
      }

      if (!iv) continue;

      if (!ordersSet.has(iv)) {
        ordersSet.add(iv);
        if (carrier) carriers[carrier] = (carriers[carrier] || 0) + 1;
        if (staff) staffMap[staff] = (staffMap[staff] || 0) + 1;
        if (custCode) {
          custMap[custCode] = (custMap[custCode] || 0) + 1;
          if (custName && !custNameMap[custCode]) custNameMap[custCode] = custName;
        }
      }

      if (province) {
        if (!provIVSet[province]) provIVSet[province] = new Set();
        if (!provIVSet[province].has(iv)) {
          provIVSet[province].add(iv);
          provMap[province].orders += 1;
        }
      }

      if (province && pCode) {
        if (!provProdMap[province]) provProdMap[province] = {};
        if (!provProdMap[province][pCode]) provProdMap[province][pCode] = { name: pName, qty: 0, revenue: 0 };
        provProdMap[province][pCode].qty += qty;
        provProdMap[province][pCode].revenue += total;
      }

      if (province && custCode) {
        const pvKey = province + '||' + custCode;
        if (!provCustIVSet[pvKey]) provCustIVSet[pvKey] = new Set();
        if (!provCustIVSet[pvKey].has(iv)) {
          provCustIVSet[pvKey].add(iv);
          if (!provCustMap[province]) provCustMap[province] = {};
          provCustMap[province][custCode] = (provCustMap[province][custCode] || 0) + 1;
        }
      }

      if (carrier) carrierRows[carrier] = (carrierRows[carrier] || 0) + 1;
      if (custCode) custRows[custCode] = (custRows[custCode] || 0) + 1;
    }

    result.months.push({
      monthIdx,
      monthName: tabName,
      orders: ordersSet.size,
      pieces, revenue, boxes,
      carriers: Object.entries(carriers).map(([name, count]) => ({
        name, count, rowCount: carrierRows[name] || count
      })).sort((a, b) => b.count - a.count),
      staff: Object.entries(staffMap).map(([name, orders]) => ({ name, orders }))
        .sort((a, b) => b.orders - a.orders),
      customers: Object.entries(custMap).map(([code, orders]) => ({
        code, name: custNameMap[code] || '', orders, rowCount: custRows[code] || orders
      })).sort((a, b) => b.orders - a.orders).slice(0, 20),
      products: Object.entries(prodMap).map(([code, v]) => ({
        code, name: v.name, qty: v.qty, revenue: v.revenue
      })).sort((a, b) => b.qty - a.qty).slice(0, 20),
      provinces: Object.entries(provMap).map(([name, v]) => ({
        name, orders: v.orders, pieces: v.pieces, revenue: v.revenue
      })).sort((a, b) => b.orders - a.orders),
      provProducts: Object.entries(provProdMap).reduce((acc, [prov, pMap]) => {
        acc[prov] = Object.entries(pMap).map(([code, v]) => ({
          code, name: v.name, qty: v.qty, revenue: v.revenue
        })).sort((a, b) => b.qty - a.qty).slice(0, 10);
        return acc;
      }, {}),
      provCustomers: Object.entries(provCustMap).reduce((acc, [prov, cMap]) => {
        acc[prov] = Object.entries(cMap).map(([code, orders]) => ({
          code, orders
        })).sort((a, b) => b.orders - a.orders).slice(0, 10);
        return acc;
      }, {}),
      prevOrders: 0, prevPieces: 0, prevRevenue: 0, prevBoxes: 0,
    });
  });

  // เปรียบเทียบปีก่อน
  const prevYear = String(parseInt(yearStr) - 1);
  const prevId = REPORT_SHEET_IDS[prevYear];
  if (prevId) {
    try {
      const prevSS = SpreadsheetApp.openById(prevId);
      result.months.forEach(m => {
        const pSheet = prevSS.getSheetByName(m.monthName);
        if (!pSheet || pSheet.getLastRow() < 2) return;
        const pData = pSheet.getDataRange().getValues();
        const pIVs = new Set();
        let pPieces = 0, pRevenue = 0, pBoxes = 0;
        for (let i = 1; i < pData.length; i++) {
          const iv = String(pData[i][RCOL.iv] || '').trim();
          if (!iv) continue;
          pIVs.add(iv);
          pPieces += Number(pData[i][RCOL.qty]) || 0;
          pRevenue += Number(pData[i][RCOL.total]) || 0;
          pBoxes += Number(pData[i][RCOL.boxes]) || 0;
        }
        m.prevOrders = pIVs.size;
        m.prevPieces = pPieces;
        m.prevRevenue = pRevenue;
        m.prevBoxes = pBoxes;
      });
    } catch (e) { }
  }

  try { result.geoJson = getThaiGeoJson(); } catch (e) { result.geoJson = null; }

  return result;
}


// ============================================================
// saveData — เขียนลงชีต Database
//
// ⚠️ ถ้าต้องการเพิ่มคอลัมน์ใหม่ใน Database ต้องแก้ 4 จุด:
//   1. [DB-HEADER]  — array ชื่อหัวคอลัมน์ + จำนวน
//   2. [DB-ROWS]    — array ข้อมูลแต่ละแถว + index ใหม่
//   3. [DB-RANGE]   — getRange ตัวเลขจำนวนคอลัมน์
//   4. [DB-MERGE]   — array คอลัมน์ที่ merge (ถ้าต้องการ)
//
// 📌 โครงสร้างปัจจุบัน (8 คอลัมน์ A-H):
//   A(1)=รหัสขนส่ง  B(2)=วันที่    C(3)=เลขIV     D(4)=จำนวนชิ้น
//   E(5)=จำนวนกล่อง F(6)=ชื่อขนส่ง G(7)=รหัสกล่อง H(8)=สถานะ
//
// ⚠️ Col I (9) ถูกใช้โดย savePlateImage() สำหรับ URL รูปทะเบียน
//    ถ้าจะเพิ่มคอลัมน์ใหม่ให้เริ่มที่ Col J (10) เป็นต้นไป
// ============================================================
function saveData(formData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Database');
    if (!sheet) sheet = ss.insertSheet('Database');

    if (sheet.getLastRow() === 0) {
      // ── [DB-HEADER] จุดที่ 1: แก้ชื่อ header และจำนวนคอลัมน์ ──
      // ถ้าเพิ่มคอลัมน์ใหม่ → เพิ่มชื่อต่อท้าย array
      //                      → เปลี่ยน 8 เป็นจำนวนคอลัมน์ใหม่
      const hdr = sheet.getRange(1, 1, 1, 8); // [DB-RANGE] ← เปลี่ยน 8 ถ้าเพิ่มคอลัมน์
      hdr.setValues([[
        'รหัสขนส่ง',    // Col A (1)
        'วันที่',        // Col B (2)
        'เลขIV',         // Col C (3)
        'จำนวนทั้งหมด', // Col D (4)
        'จำนวนกล่อง',   // Col E (5)
        'ชื่อขนส่ง',    // Col F (6)
        'รหัสกล่อง',    // Col G (7)
        'สถานะ',         // Col H (8)
        // 'หมายเหตุ',  // Col I (9) ← ตัวอย่างเพิ่มใหม่ (แต่ I ถูกจองโดย savePlateImage แล้ว)
        // 'ข้อมูลเพิ่ม',// Col J (10) ← เพิ่มได้ที่นี่
      ]]);
      hdr.setFontWeight('bold');
      hdr.setBackground('#f2f2f2');
      sheet.setFrozenRows(1);
    }

    const now = new Date();
    const timestamp = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy");
    const qty = Number(formData.qty) || 1;
    const boxes = formData.boxes;
    const customer = formData.customerCode || '';
    const startRow = sheet.getLastRow() + 1;
    const numRows = boxes.length;

    // ── [DB-ROWS] จุดที่ 2: แก้ array ข้อมูล ──
    // แต่ละกล่องได้ 1 แถว — idx===0 คือแถวแรกของ IV นั้น
    // ถ้าเพิ่มคอลัมน์ใหม่ → เพิ่ม element ต่อท้าย array
    // ⚠️ index [0]-[7] ตรงกับ Col A-H ตามลำดับ
    const rows = boxes.map((box, idx) => [
      idx === 0 ? customer : '',  // [0] Col A — รหัสขนส่ง     (แถวแรกของ IV)
      idx === 0 ? timestamp : '',  // [1] Col B — วันที่         (แถวแรกของ IV)
      idx === 0 ? formData.ivNumber : '',  // [2] Col C — เลขIV          (แถวแรกของ IV)
      idx === 0 ? qty : '',  // [3] Col D — จำนวนชิ้น      (แถวแรกของ IV)
      Number(box.count) || 1,                  // [4] Col E — จำนวนกล่อง    (ทุกแถว)
      idx === 0 ? formData.shippingCode : '',  // [5] Col F — ชื่อขนส่ง     (แถวแรกของ IV)
      box.code,                                // [6] Col G — รหัสกล่อง     (ทุกแถว)
      idx === 0 ? 'ยังไม่ได้ส่ง' : '',  // [7] Col H — สถานะ          (แถวแรกของ IV)
      // idx === 0 ? formData.newField  : '',  // [8] Col I — ⚠️ ถูกจองโดย savePlateImage()
      // idx === 0 ? formData.remark    : '',  // [9] Col J — ตัวอย่างเพิ่มได้ที่นี่
    ]);

    // ── [DB-RANGE] จุดที่ 3: แก้จำนวนคอลัมน์ใน getRange ──
    // ปัจจุบัน = 8  ถ้าเพิ่มคอลัมน์ → เปลี่ยนทุก 8 ด้านล่างให้ตรงกัน
    const range = sheet.getRange(startRow, 1, numRows, 8); // [DB-RANGE] ← เปลี่ยน 8
    sheet.getRange(startRow, 1, numRows, 2).setNumberFormat('@'); // Col A-B บันทึกเป็น text
    range.setValues(rows);

    if (numRows > 1) {
      // ── [DB-MERGE] จุดที่ 4: คอลัมน์ที่ merge เมื่อมีหลายกล่องใน 1 IV ──
      // 1=A 2=B 3=C 4=D 6=F 8=H (Col E=5 และ G=7 ไม่ merge เพราะแต่ละแถวต่างกัน)
      // ถ้าเพิ่มคอลัมน์ใหม่ที่ต้องการ merge → เพิ่มเลขคอลัมน์เข้า array นี้
      const mergeCols = [1, 2, 3, 4, 6, 8]; // [DB-MERGE] ← เพิ่มเลขคอลัมน์ใหม่ถ้าต้องการ merge
      mergeCols.forEach(col => {
        sheet.getRange(startRow, col, numRows, 1).merge();
        sheet.getRange(startRow, col, numRows, 1).setVerticalAlignment('middle');
      });
      sheet.getRange(startRow, 1, numRows, 8) // [DB-RANGE] ← เปลี่ยน 8
        .setBorder(true, true, true, true, false, false, '#cccccc', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
      sheet.getRange(startRow, 5, numRows, 1)
        .setBorder(null, null, null, null, null, true, '#dddddd', SpreadsheetApp.BorderStyle.SOLID);
      sheet.getRange(startRow, 7, numRows, 1)
        .setBorder(null, null, null, null, null, true, '#dddddd', SpreadsheetApp.BorderStyle.SOLID);
    } else {
      sheet.getRange(startRow, 1, 1, 8) // [DB-RANGE] ← เปลี่ยน 8
        .setBorder(true, true, true, true, false, false, '#dddddd', SpreadsheetApp.BorderStyle.SOLID);
    }

    const groupColor = (Math.floor((startRow - 2) / 1) % 2 === 0) ? '#ffffff' : '#fafafa';
    sheet.getRange(startRow, 1, numRows, 8).setBackground(groupColor); // [DB-RANGE] ← เปลี่ยน 8

    return "SUCCESS";
  } catch (e) {
    throw new Error("บันทึกไม่สำเร็จ: " + e.message);
  }
}


// ============================================================
// getCarrierSummary — อ่านชีต Database
//
// ⚠️ [COL-DB] ถ้าเลื่อน/เพิ่มคอลัมน์ใน Database → แก้ index ด้านล่าง:
//   data[i][1] = Col B วันที่
//   data[i][2] = Col C เลขIV
//   data[i][3] = Col D จำนวนชิ้น
//   data[i][5] = Col F ชื่อขนส่ง
//   data[i][7] = Col H สถานะ
// ============================================================
function getCarrierSummary(dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  if (!sheet || sheet.getLastRow() < 2) return { stats: {}, totalPieces: 0 };

  if (!dateStr) {
    const now = new Date();
    const pad = n => String(n).padStart(2, '0');
    dateStr = `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()}`;
  }

  // getDataRange() อ่านทุกคอลัมน์อัตโนมัติ ไม่ต้องแก้เมื่อเพิ่มคอลัมน์
  const data = sheet.getDataRange().getValues();
  const stats = {};
  const uniqueIVs = new Set();
  let totalPieces = 0;

  for (let i = 1; i < data.length; i++) {
    const raw = data[i][1]; // [COL-DB] Col B — วันที่
    let rowDate = '';
    if (raw instanceof Date && !isNaN(raw)) {
      const d = raw;
      rowDate = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
    } else {
      rowDate = String(raw).trim();
    }
    if (rowDate !== dateStr) continue;

    const iv = String(data[i][2]).trim(); // [COL-DB] Col C — เลขIV
    const carrier = String(data[i][5]).trim(); // [COL-DB] Col F — ชื่อขนส่ง
    const qty = Number(data[i][3]) || 0;  // [COL-DB] Col D — จำนวนชิ้น

    if (iv && !uniqueIVs.has(iv) && carrier && carrier !== '' && carrier !== '1') {
      stats[carrier] = (stats[carrier] || 0) + 1;
      uniqueIVs.add(iv);
      totalPieces += qty;
    }
  }

  // นับ done per carrier
  const doneStats = {};
  const doneIVs = new Set();
  for (let i = 1; i < data.length; i++) {
    const raw = data[i][1]; // [COL-DB] Col B — วันที่
    let rowDate = '';
    if (raw instanceof Date && !isNaN(raw)) {
      const d = raw;
      rowDate = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
    } else { rowDate = String(raw).trim(); }
    if (rowDate !== dateStr) continue;

    const iv = String(data[i][2]).trim(); // [COL-DB] Col C — เลขIV
    const carrier = String(data[i][5]).trim(); // [COL-DB] Col F — ชื่อขนส่ง
    const status = String(data[i][7] || '').trim(); // [COL-DB] Col H — สถานะ
    if (iv && status === 'ส่งสำเร็จ' && !doneIVs.has(iv) && carrier) {
      doneStats[carrier] = (doneStats[carrier] || 0) + 1;
      doneIVs.add(iv);
    }
  }

  return { stats, totalPieces, doneStats };
}


// ============================================================
// getCarrierOrders — อ่านชีต Database
//
// ⚠️ [COL-DB] ถ้าเลื่อน/เพิ่มคอลัมน์ใน Database → แก้ index ด้านล่าง:
//   data[i][1] = Col B วันที่
//   data[i][5] = Col F ชื่อขนส่ง
//   data[i][2] = Col C เลขIV
//   data[i][0] = Col A รหัสขนส่ง (customer code)
//   data[i][3] = Col D จำนวนชิ้น
//   data[i][6] = Col G รหัสกล่อง
//   data[i][4] = Col E จำนวนกล่อง
// ============================================================
function getCarrierOrders(carrierName, dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const orders = {};
  const orderSeq = [];

  for (let i = 1; i < data.length; i++) {
    const rawDate = data[i][1]; // [COL-DB] Col B — วันที่
    const rawCarrier = String(data[i][5]).trim(); // [COL-DB] Col F — ชื่อขนส่ง

    let rowDate = '';
    if (rawDate instanceof Date && !isNaN(rawDate)) {
      const d = rawDate;
      rowDate = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
    } else {
      rowDate = String(rawDate).trim();
    }

    if (rowDate !== dateStr) continue;
    if (rawCarrier !== carrierName) continue;

    const iv = String(data[i][2]).trim(); // [COL-DB] Col C — เลขIV
    const customer = String(data[i][0]).trim(); // [COL-DB] Col A — รหัสขนส่ง
    const qty = Number(data[i][3]) || 0;  // [COL-DB] Col D — จำนวนชิ้น
    const boxCode = String(data[i][6]).trim(); // [COL-DB] Col G — รหัสกล่อง
    const boxCount = Number(data[i][4]) || 1;  // [COL-DB] Col E — จำนวนกล่อง

    if (!iv) continue;

    if (!orders[iv]) {
      orders[iv] = { customerCode: customer, ivNumber: iv, qty, boxes: [] };
      orderSeq.push(iv);
    }
    if (boxCode) orders[iv].boxes.push({ code: boxCode, count: boxCount });
  }

  return orderSeq.map(iv => orders[iv]);
}


// ============================================================
// getCustomerCarrierMap — อ่านชีต ขนส่ง
//
// ⚠️ [COL-CARRIER] ถ้าเลื่อน/เพิ่มคอลัมน์ในชีต ขนส่ง → แก้ index ด้านล่าง:
//   data[i][0] = Col A รหัสขนส่ง
//   data[i][1] = Col B ชื่อขนส่ง
// ============================================================
function getCustomerCarrierMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('ขนส่ง');
  if (!sheet || sheet.getLastRow() < 2) return {};

  const data = sheet.getDataRange().getValues();
  const result = {};

  const startRow = (String(data[0][0]).trim() === 'รหัสขนส่ง' || String(data[0][0]).trim() === '') ? 1 : 0;

  for (let i = startRow; i < data.length; i++) {
    const custCode = String(data[i][0] || '').trim(); // [COL-CARRIER] Col A — รหัสขนส่ง
    const carrier = String(data[i][1] || '').trim(); // [COL-CARRIER] Col B — ชื่อขนส่ง
    if (!custCode || !carrier) continue;

    if (!result[custCode]) result[custCode] = [];
    if (!result[custCode].includes(carrier)) result[custCode].push(carrier);
  }

  return result;
}


// ============================================================
// markDelivered — เขียน Col H (8) ชีต Database
//
// ⚠️ [COL-DB] ถ้าย้าย Col H (สถานะ) ไปคอลัมน์อื่น:
//   data[i][2]        → แก้ index อ่าน Col C (เลขIV)
//   getRange(i+1, 8)  → เปลี่ยน 8 เป็นหมายเลขคอลัมน์ใหม่
// ============================================================
function markDelivered(ivNumber, dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  if (!sheet || sheet.getLastRow() < 2) return false;

  const data = sheet.getDataRange().getValues();
  let found = false;
  let inBlock = false;

  for (let i = 1; i < data.length; i++) {
    const iv = String(data[i][2] || '').trim(); // [COL-DB] Col C — เลขIV

    if (iv === ivNumber) {
      sheet.getRange(i + 1, 8).setValue('ส่งสำเร็จ'); // [COL-DB] Col H (8) — สถานะ
      found = true;
      inBlock = true;
    } else if (iv === '' && inBlock) {
      sheet.getRange(i + 1, 8).setValue('ส่งสำเร็จ'); // [COL-DB] Col H (8) — แถวกล่องใน IV เดียวกัน
    } else if (iv !== '') {
      inBlock = false;
    }
  }
  return found;
}


// ============================================================
// getDeliveryStatus — อ่านชีต Database
//
// ⚠️ [COL-DB] ถ้าเลื่อน/เพิ่มคอลัมน์ใน Database → แก้ index ด้านล่าง:
//   data[i][1] = Col B วันที่
//   data[i][2] = Col C เลขIV
//   data[i][7] = Col H สถานะ
// ============================================================
function getDeliveryStatus(dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  if (!sheet || sheet.getLastRow() < 2) return {};

  const data = sheet.getDataRange().getValues();
  const result = {};

  for (let i = 1; i < data.length; i++) {
    const raw = data[i][1]; // [COL-DB] Col B — วันที่
    let rowDate = '';
    if (raw instanceof Date && !isNaN(raw)) {
      rowDate = `${String(raw.getDate()).padStart(2, '0')}/${String(raw.getMonth() + 1).padStart(2, '0')}/${raw.getFullYear()}`;
    } else {
      rowDate = String(raw).trim();
    }
    if (rowDate !== dateStr) continue;

    const iv = String(data[i][2] || '').trim(); // [COL-DB] Col C — เลขIV
    const status = String(data[i][7] || '').trim(); // [COL-DB] Col H — สถานะ
    if (iv) result[iv] = status;
  }
  return result;
}


// ============================================================
// markAllDelivered — เขียน Col H (8) ชีต Database
//
// ⚠️ [COL-DB] ถ้าเลื่อน/เพิ่มคอลัมน์ใน Database → แก้ index ด้านล่าง:
//   data[i][2]        = Col C เลขIV
//   data[i][5]        = Col F ชื่อขนส่ง
//   data[i][1]        = Col B วันที่
//   getRange(i+1, 8)  → เปลี่ยน 8 ถ้าย้าย Col H
// ============================================================
function markAllDelivered(carrierName, dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  if (!sheet || sheet.getLastRow() < 2) return 0;

  const data = sheet.getDataRange().getValues();
  const marked = new Set();

  let blockDate = '', blockCarrier = '', blockIV = '';
  const rowsToMark = [];

  for (let i = 1; i < data.length; i++) {
    const iv = String(data[i][2] || '').trim(); // [COL-DB] Col C — เลขIV
    const carrier = String(data[i][5] || '').trim(); // [COL-DB] Col F — ชื่อขนส่ง
    const raw = data[i][1];                      // [COL-DB] Col B — วันที่
    let rowDate = '';
    if (raw instanceof Date && !isNaN(raw)) {
      rowDate = `${String(raw.getDate()).padStart(2, '0')}/${String(raw.getMonth() + 1).padStart(2, '0')}/${raw.getFullYear()}`;
    } else if (raw) {
      rowDate = String(raw).trim();
    }

    if (iv !== '') {
      blockIV = iv;
      blockCarrier = carrier;
      blockDate = rowDate;
    }

    if (blockDate !== dateStr) continue;
    if (blockCarrier !== carrierName) continue;
    if (!blockIV) continue;

    rowsToMark.push(i);
    marked.add(blockIV);
  }

  rowsToMark.forEach(i => {
    sheet.getRange(i + 1, 8).setValue('ส่งสำเร็จ'); // [COL-DB] Col H (8) — สถานะ
  });

  return marked.size;
}


// ============================================================
// getCarrierDetailData — รวม 3 function ส่งกลับพร้อมกัน
// ============================================================
function getCarrierDetailData(carrierName, dateStr) {
  return {
    status: getDeliveryStatus(dateStr),
    orders: getCarrierOrders(carrierName, dateStr),
    plateUrl: getPlateImageUrl(carrierName, dateStr)
  };
}


// ============================================================
// savePlateImage — อัปโหลดรูปทะเบียน เขียน Col I (9) ชีต Database
//
// ⚠️ [COL-DB] Col I (9) ถูกจองสำหรับ URL รูปทะเบียนโดยเฉพาะ
//    ถ้าต้องการย้ายไปคอลัมน์อื่น → แก้ทุก (column 9) และ data[i][8] ด้านล่าง
//    พร้อมกันกับ getPlateImageUrl() ด้วย
//
//    การอ่าน index ใน Database (อ่านแค่ Col A-H = 8 คอลัมน์):
//   data[i][1] = Col B วันที่
//   data[i][5] = Col F ชื่อขนส่ง
//   data[i][2] = Col C เลขIV
// ============================================================
function savePlateImage(payload) {
  const { carrierName, dateStr, base64Data, mimeType } = payload;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Database');
    if (!sheet) return { error: 'NO_SHEET' };

    // สร้าง header Col I ถ้ายังไม่มี
    if (!sheet.getRange(1, 9).getValue()) { // [COL-DB] Col I (9) — รูปทะเบียน
      sheet.getRange(1, 9).setValue('รูปทะเบียน');
      sheet.getRange(1, 9).setFontWeight('bold').setBackground('#f2f2f2');
    }

    // อัปโหลดรูปไป Drive
    const folder = DriveApp.getFolderById('15j8D_s9aP4sUufAgXtn97ETnpPm1w83_');
    const filename = `PLATE_${carrierName}_${dateStr}.jpg`;
    const existing = folder.getFilesByName(filename);
    while (existing.hasNext()) existing.next().setTrashed(true);

    const blob = Utilities.newBlob(
      Utilities.base64Decode(base64Data),
      mimeType || 'image/jpeg',
      filename
    );
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const url = 'https://lh3.googleusercontent.com/d/' + file.getId();

    // หาแถวที่ตรงวันที่ + ขนส่ง แล้วเขียน URL ลง Col I
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      // [DB-RANGE] อ่านแค่ Col A-H (8 คอลัมน์) — Col I เขียนแยกต่างหาก
      const data = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
      for (let i = 0; i < data.length; i++) {
        const rawDate = data[i][1]; // [COL-DB] Col B — วันที่ (index 1)
        let rowDate = '';
        if (rawDate instanceof Date && !isNaN(rawDate)) {
          rowDate = `${String(rawDate.getDate()).padStart(2, '0')}/${String(rawDate.getMonth() + 1).padStart(2, '0')}/${rawDate.getFullYear()}`;
        } else {
          rowDate = String(rawDate || '').trim();
        }
        const rowCarrier = String(data[i][5] || '').trim(); // [COL-DB] Col F — ชื่อขนส่ง
        const rowIV = String(data[i][2] || '').trim(); // [COL-DB] Col C — เลขIV
        if (rowDate === dateStr && rowCarrier === carrierName && rowIV) {
          sheet.getRange(i + 2, 9).setValue(url); // [COL-DB] Col I (9) — URL รูปทะเบียน
        }
      }
    }

    return { success: true, url };
  } catch (e) {
    return { error: e.message };
  }
}


// ============================================================
// getPlateImageUrl — อ่าน Col I (9) ชีต Database
//
// ⚠️ [COL-DB] ถ้าย้าย Col I ไปที่อื่น → แก้พร้อมกับ savePlateImage():
//   getRange(2, 1, ..., 9)  → เปลี่ยน 9 เป็นจำนวนคอลัมน์ที่อ่าน
//   data[i][1] = Col B วันที่
//   data[i][5] = Col F ชื่อขนส่ง
//   data[i][2] = Col C เลขIV
//   data[i][8] = Col I URL รูปทะเบียน ← เปลี่ยน index นี้ถ้าย้าย col
// ============================================================
function getPlateImageUrl(carrierName, dateStr) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
    if (!sheet || sheet.getLastRow() < 2) return null;

    // [DB-RANGE] อ่าน Col A-I (9 คอลัมน์) เพื่อให้ได้ index [8] = Col I
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getValues();
    for (let i = 0; i < data.length; i++) {
      const rawDate = data[i][1]; // [COL-DB] Col B — วันที่
      let rowDate = '';
      if (rawDate instanceof Date && !isNaN(rawDate)) {
        rowDate = `${String(rawDate.getDate()).padStart(2, '0')}/${String(rawDate.getMonth() + 1).padStart(2, '0')}/${rawDate.getFullYear()}`;
      } else {
        rowDate = String(rawDate || '').trim();
      }
      const rowCarrier = String(data[i][5] || '').trim(); // [COL-DB] Col F — ชื่อขนส่ง
      const rowIV = String(data[i][2] || '').trim(); // [COL-DB] Col C — เลขIV
      const url = String(data[i][8] || '').trim(); // [COL-DB] Col I — URL รูปทะเบียน
      if (rowDate === dateStr && rowCarrier === carrierName && rowIV && url) {
        return url;
      }
    }
    return null;
  } catch (e) {
    return null;
  }
}


// ============================================================
// unmarkDelivered — เขียน Col H (8) ชีต Database
//
// ⚠️ [COL-DB] ถ้าย้าย Col H (สถานะ) → แก้ getRange(i+1, 8) เป็นเลขใหม่
//   data[i][2] = Col C เลขIV
// ============================================================
function unmarkDelivered(ivNumber, dateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  if (!sheet || sheet.getLastRow() < 2) return false;

  const data = sheet.getDataRange().getValues();
  let inBlock = false;

  for (let i = 1; i < data.length; i++) {
    const iv = String(data[i][2] || '').trim(); // [COL-DB] Col C — เลขIV

    if (iv === ivNumber) {
      sheet.getRange(i + 1, 8).setValue('ยังไม่ได้ส่ง'); // [COL-DB] Col H (8) — สถานะ
      inBlock = true;
    } else if (iv === '' && inBlock) {
      sheet.getRange(i + 1, 8).setValue('ยังไม่ได้ส่ง'); // [COL-DB] Col H (8) — แถวกล่อง
    } else if (iv !== '') {
      inBlock = false;
    }
  }
  return true;
}


// ============================================================
// saveStockData — อ่าน/เขียนชีต Stock และ StockLog
//
// ⚠️ [COL-STOCK] โครงสร้างชีต Stock และ StockLog เหมือนกันทุกอย่าง:
//   Col A (1) = วันที่
//   Col B (2) = ชื่อกล่อง
//   Col C (3) = นับจริงล่าสุด
//   Col D (4) = รับ/จ่าย (delta)
//   Col E (5) = คงเหลือ
//
//   ถ้าเพิ่มคอลัมน์ใหม่ → แก้ setValues array และ getRange(..., 5)
//   ทั้งใน Stock และ StockLog พร้อมกัน
// ============================================================
function saveStockData(payload) {
  const { rowIndex, boxName, counted, dateStr } = payload;
  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');

  const stockSheet = ss.getSheetByName('Stock');
  const logSheet = ss.getSheetByName('StockLog');
  if (!stockSheet || !logSheet) return { error: 'NO_SHEET' };

  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return { error: 'LOCK_TIMEOUT' }; }

  try {
    let targetRow = rowIndex;

    if (!targetRow) {
      const lastRow = stockSheet.getLastRow();
      let found = -1;
      if (lastRow >= 2) {
        // [COL-STOCK] อ่าน Col B (2) — ชื่อกล่อง
        const names = stockSheet.getRange(2, 2, lastRow - 1, 1).getValues();
        names.forEach((r, i) => {
          if (String(r[0] || '').trim() === boxName) found = i + 2;
        });
      }
      if (found > 0) {
        targetRow = found;
      } else {
        targetRow = stockSheet.getLastRow() + 1;
        stockSheet.getRange(targetRow, 2).setValue(boxName); // [COL-STOCK] Col B — ชื่อกล่อง
      }
    }

    // [COL-STOCK] อ่าน Col E (5) — คงเหลือเดิม
    const prevRemaining = Number(stockSheet.getRange(targetRow, 5).getValue()) || 0;
    const delta = counted - prevRemaining;
    const remaining = counted;

    // ── เขียนลงชีต Stock ──
    // [RANGE-STOCK] ปัจจุบัน 5 คอลัมน์ — ถ้าเพิ่ม → เปลี่ยน 5 และ array
    stockSheet.getRange(targetRow, 1, 1, 5).setValues([[
      dateStr,   // [COL-STOCK] Col A (1) — วันที่
      boxName,   // [COL-STOCK] Col B (2) — ชื่อกล่อง
      counted,   // [COL-STOCK] Col C (3) — นับจริง
      delta,     // [COL-STOCK] Col D (4) — รับ/จ่าย
      remaining, // [COL-STOCK] Col E (5) — คงเหลือ
      // newVal, // [COL-STOCK] Col F (6) ← ตัวอย่างเพิ่มใหม่ (เปลี่ยน 5→6 ด้วย)
    ]]);
    stockSheet.getRange(targetRow, 1).setNumberFormat('@'); // Col A = text

    // ── เขียนลงชีต StockLog ──
    // [RANGE-STOCK] ปัจจุบัน 5 คอลัมน์ — ถ้าเพิ่ม → เปลี่ยน 5 และ array พร้อมกับ Stock
    const newLogRow = logSheet.getLastRow() + 1;
    logSheet.getRange(newLogRow, 1, 1, 5).setValues([[
      dateStr,   // [COL-STOCK] Col A (1) — วันที่
      boxName,   // [COL-STOCK] Col B (2) — ชื่อกล่อง
      counted,   // [COL-STOCK] Col C (3) — นับจริง
      delta,     // [COL-STOCK] Col D (4) — รับ/จ่าย
      remaining, // [COL-STOCK] Col E (5) — คงเหลือ
    ]]);
    logSheet.getRange(newLogRow, 1).setNumberFormat('@'); // Col A = text

    const color = (newLogRow % 2 === 0) ? '#f9fafb' : '#ffffff';
    logSheet.getRange(newLogRow, 1, 1, 5).setBackground(color); // [RANGE-STOCK] ← เปลี่ยน 5

    return { delta, remaining, rowIndex: targetRow };

  } finally {
    lock.releaseLock();
  }
}


// ── Presets สำหรับอัปเดต คำอธิบายสินค้า และ หมวดหมู่ อัตโนมัติในชีต StockItems ──
const STOCK_ITEM_PRESETS = {
  'PKB19-030052': { desc: 'กล่องลูกฟูกฝาชน Size30x52x20 cm 5ชั้น (NO.19)', category: '1. กล่องฝาชนลูกฟูก' },
  'PKB20-025042': { desc: 'กล่องลูกฟูกฝาชน Size25x42x15 cm 5ชั้น (NO.20)', category: '1. กล่องฝาชนลูกฟูก' },
  'PKB21-020032': { desc: 'กล่องลูกฟูกฝาชน Size20x32x15 cm 3ชั้น (NO.21)', category: '1. กล่องฝาชนลูกฟูก' },
  'PKB22-056305': { desc: 'กล่องลูกฟูกแบบห่อ Size56x315 cm 3ชั้น (NO.22)', category: '1. กล่องฝาชนลูกฟูก' },
  'PKB23-044305': { desc: 'กล่องลูกฟูกแบบห่อ Size44x315 cm 3ชั้น (NO.23)', category: '1. กล่องฝาชนลูกฟูก' },
  'PKB24-026305': { desc: 'กล่องลูกฟูกแบบห่อ Size26x315 cm 3ชั้น (NO.24)', category: '1. กล่องฝาชนลูกฟูก' },

  'PKM02-015850': { desc: 'สายรัดพลาสติกแพ็คสินค้า สีดำ กว้าง15 mm. x ยาว 850 M.', category: '2. วัสดุที่ใช้ในการแปะ , ยึด' },
  'PKM02-020100': { desc: 'เทปใส 2" ยาว 100 หลา(45mic)', category: '2. วัสดุที่ใช้ในการแปะ , ยึด' },
  'PKM03-050300': { desc: 'ฟิลม์ยืด กว้าง50cm X ยาว300 M (15mic)', category: '2. วัสดุที่ใช้ในการแปะ , ยึด' },

  'PKP04-055065': { desc: 'ถุงซิบ Size 55x65x0.15mm', category: '3. ถุงซิป & ถุงขยะ' },
  'PKP04-080120': { desc: 'ถุงซิบ Size 80x120x0.15mm', category: '3. ถุงซิป & ถุงขยะ' },
  'PKP04-120170': { desc: 'ถุงซิบ Size 120x170x0.15mm', category: '3. ถุงซิป & ถุงขยะ' },
  'PKP04-160250': { desc: 'ถุงซิบ Size 160x250x0.15mm', category: '3. ถุงซิป & ถุงขยะ' },
  'PKP04-250380': { desc: 'ถุงซิบ Size 250x380x0.15mm', category: '3. ถุงซิป & ถุงขยะ' },
  'PKP04-330510': { desc: 'ถุงซิบ Size 330x510x0.20mm', category: '3. ถุงซิป & ถุงขยะ' },
  'PKP05-091114': { desc: 'ถุงดำ Size 36 x 45 cm.', category: '3. ถุงซิป & ถุงขยะ' },

  'PKP0302': { desc: 'ถุงหลอด PP Size 2"xหนา0.12 mm (สกีน APH สีทอง)', category: '4. ถุงหลอด(สกีน APH สีทอง)' },
  'PKP0303': { desc: 'ถุงหลอด PP Size 3"xหนา0.12 mm (สกีน APH สีทอง)', category: '4. ถุงหลอด(สกีน APH สีทอง)' },
  'PKP0304': { desc: 'ถุงหลอด PP Size 4"xหนา0.12 mm (สกีน APH สีทอง)', category: '4. ถุงหลอด(สกีน APH สีทอง)' },
  'PKP0306': { desc: 'ถุงหลอด PP Size 6"xหนา0.12 mm (สกีน APH สีทอง)', category: '4. ถุงหลอด(สกีน APH สีทอง)' },
  'PKP0308': { desc: 'ถุงหลอด PP Size 8"xหนา0.12 mm (สกีน APH สีทอง)', category: '4. ถุงหลอด(สกีน APH สีทอง)' },

  'PKP0203': { desc: 'ถุงหลอด PP Size 3"xหนา0.12 mm (สกีน Futuerสีแดง)', category: '5. ถุงหลอด(สกีน Futuerสีแดง)' },
  'PKP0204': { desc: 'ถุงหลอด PP Size 4"xหนา0.12 mm (สกีน Futuerสีแดง)', category: '5. ถุงหลอด(สกีน Futuerสีแดง)' },
  'PKP0206': { desc: 'ถุงหลอด PP Size 6"xหนา0.12 mm (สกีน Futuerสีแดง)', category: '5. ถุงหลอด(สกีน Futuerสีแดง)' },
  'PKP0208': { desc: 'ถุงหลอด PP Size 8"xหนา0.12 mm (สกีน Futuerสีแดง)', category: '5. ถุงหลอด(สกีน Futuerสีแดง)' }
};

// ============================================================
// getStockData — อ่านชีต StockItems, Stock
//
// ⚠️ [COL-SKITEM] โครงสร้างชีต StockItems (7 คอลัมน์):
//   Col A (index 0) = ชื่อกล่อง/รหัสกล่อง
//   Col B (index 1) = คำอธิบายสินค้า/ชื่อสินค้า
//   Col C (index 2) = เกณฑ์เขียว
//   Col D (index 3) = เกณฑ์เหลือง
//   Col E (index 4) = หน่วย
//   Col F (index 5) = URL รูปภาพ
//   Col G (index 6) = หมวดสินค้า
// ============================================================
function getStockData() {
  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');

  // ── อ่าน/เตรียม StockItems ──
  const threshMap = {};
  let refSheet = ss.getSheetByName('StockItems');
  if (!refSheet) {
    refSheet = ss.insertSheet('StockItems');
    refSheet.getRange(1, 1, 1, 7).setValues([[
      'รหัสกล่อง', 'คำอธิบาย', 'เกณฑ์เขียว', 'เกณฑ์เหลือง', 'หน่วย', 'URL รูปภาพ', 'หมวด'
    ]]);
    refSheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#f2f2f2');
    refSheet.setFrozenRows(1);
  }

  // ตรวจสอบและตั้งชื่อ Header Col G เป็น "หมวด" ถ้าว่างอยู่
  if (refSheet.getLastColumn() < 7 || String(refSheet.getRange(1, 7).getValue() || '').trim() === '') {
    refSheet.getRange(1, 7).setValue('หมวด').setFontWeight('bold').setBackground('#f2f2f2');
  }

  if (refSheet.getLastRow() >= 2) {
    const refRows = refSheet.getRange(2, 1, refSheet.getLastRow() - 1, 7).getValues();
    refRows.forEach((r, i) => {
      const name = String(r[0] || '').trim();
      if (!name) return;
      
      let desc = String(r[1] || '').trim();
      let category = String(r[6] || '').trim();
      const preset = STOCK_ITEM_PRESETS[name];

      // เติม desc หรือ category อัตโนมัติหากยังว่างอยู่
      if (preset) {
        if (!desc) {
          desc = preset.desc;
          refSheet.getRange(i + 2, 2).setValue(desc);
        }
        if (!category) {
          category = preset.category;
          refSheet.getRange(i + 2, 7).setValue(category);
        }
      }

      threshMap[name] = {
        desc: desc || (preset ? preset.desc : ''),
        green: Number(r[2]) || 500,
        amber: Number(r[3]) || 300,
        unit: String(r[4] || '').trim(),
        imageUrl: String(r[5] || '').trim(),
        category: category || (preset ? preset.category : 'อื่นๆ'),
      };
    });
  }

  // ── สร้างชีต Stock ถ้ายังไม่มี ──
  let stockSheet = ss.getSheetByName('Stock');
  if (!stockSheet) {
    stockSheet = ss.insertSheet('Stock');
    stockSheet.getRange(1, 1, 1, 5).setValues([[
      'วันที่นับล่าสุด', 'รหัสกล่อง', 'นับจริงล่าสุด', 'รับ/จ่าย', 'คงเหลือ'
    ]]);
    stockSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#f2f2f2');
    stockSheet.setFrozenRows(1);
  }

  // ── สร้างชีต StockLog ถ้ายังไม่มี ──
  let logSheet = ss.getSheetByName('StockLog');
  if (!logSheet) {
    logSheet = ss.insertSheet('StockLog');
    logSheet.getRange(1, 1, 1, 5).setValues([[
      'วันที่', 'รหัสกล่อง', 'นับจริง', 'รับ/จ่าย', 'คงเหลือ'
    ]]);
    logSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#e8f4f8');
    logSheet.setFrozenRows(1);
  }

  // ── อ่าน Stock sheet ──
  const stockMap = {};
  if (stockSheet.getLastRow() >= 2) {
    const stockRows = stockSheet.getRange(2, 1, stockSheet.getLastRow() - 1, 5).getValues();
    stockRows.forEach((r, i) => {
      const name = String(r[1] || '').trim();
      if (!name) return;
      stockMap[name] = {
        rowIndex: i + 2,
        updatedAt: r[0] ? (r[0] instanceof Date
          ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'dd/MM/yyyy')
          : String(r[0]).trim()) : '',
        counted: Number(r[2]) || 0,
        delta: Number(r[3]) || 0,
        remaining: Number(r[4]) || 0,
      };
    });
  }

  // วน StockItems เป็นตัวตั้ง
  const stock = [];
  const boxNames = [];

  Object.keys(threshMap).forEach(name => {
    boxNames.push(name);
    const s = stockMap[name] || { rowIndex: null, updatedAt: '', counted: 0, delta: 0, remaining: 0 };
    const thresh = threshMap[name];
    stock.push({
      rowIndex: s.rowIndex,
      updatedAt: s.updatedAt,
      name,
      desc: thresh.desc || '',
      category: thresh.category || 'อื่นๆ',
      counted: s.counted,
      delta: s.delta,
      remaining: s.remaining,
      threshGreen: thresh.green,
      threshAmber: thresh.amber,
      unit: thresh.unit || '',
      imageUrl: thresh.imageUrl || '',
    });
  });

  return { stock, boxNames };
}


// ============================================================
// getStockSummary — อ่านชีต StockItems, StockLog
//
// ⚠️ [COL-SKITEM] อ่าน StockItems Col A-C เท่านั้น:
//   r[0] = Col A ชื่อกล่อง
//   r[1] = Col B เกณฑ์เขียว  ← ⚠️ ตรงนี้ใช้ Col B ไม่ใช่ Col C
//   r[2] = Col C เกณฑ์เหลือง ← ⚠️ ตรงนี้ใช้ Col C ไม่ใช่ Col D
//   (ฟังก์ชันนี้อ่านน้อยกว่า getStockData — ข้าม desc/unit/imageUrl)
//   → ถ้าเพิ่มคอลัมน์ก่อน Col B → index ขยับ ต้องแก้
//
// ⚠️ [COL-STOCK] อ่าน StockLog Col A-E:
//   r[0] = Col A วันที่
//   r[1] = Col B ชื่อกล่อง
//   r[2] = Col C นับจริง
//   r[3] = Col D รับ/จ่าย
//   r[4] = Col E คงเหลือ
// ============================================================
function getStockSummary() {
  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');

  // ── อ่าน StockItems เกณฑ์สี ──
  const threshMap = {};
  const refSheet = ss.getSheetByName('StockItems');
  if (refSheet && refSheet.getLastRow() >= 2) {
    // [RANGE-SKITEM] อ่าน 4 คอลัมน์ (A-D) เพื่อให้ถึงคอลัมน์ D
    const rows = refSheet.getRange(2, 1, refSheet.getLastRow() - 1, 4).getValues();
    rows.forEach(r => {
      const name = String(r[0] || '').trim(); // [COL-SKITEM] Col A — ชื่อกล่อง
      if (!name) return;
      threshMap[name] = {
        green: Number(r[2]) || 500, // [COL-SKITEM] Col C — เกณฑ์เขียว (index 2)
        amber: Number(r[3]) || 300, // [COL-SKITEM] Col D — เกณฑ์เหลือง (index 3)
      };
    });
  }

  // ── อ่าน StockLog ──
  const stockRows = [];
  const logSheet = ss.getSheetByName('StockLog');
  if (logSheet && logSheet.getLastRow() >= 2) {
    // [RANGE-STOCK] อ่าน 5 คอลัมน์ (A-E) — ถ้าเพิ่ม → เปลี่ยน 5
    const rows = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 5).getValues();
    rows.forEach(r => {
      const name = String(r[1] || '').trim(); // [COL-STOCK] Col B (index 1) — ชื่อกล่อง
      if (!name) return;
      const dateRaw = r[0]; // [COL-STOCK] Col A (index 0) — วันที่
      const dateStr = dateRaw instanceof Date
        ? Utilities.formatDate(dateRaw, Session.getScriptTimeZone(), 'dd/MM/yyyy')
        : String(dateRaw || '').trim();
      if (!dateStr) return;
      stockRows.push({
        date: dateStr,
        name,
        counted: Number(r[2]) || 0, // [COL-STOCK] Col C (index 2) — นับจริง
        delta: Number(r[3]) || 0, // [COL-STOCK] Col D (index 3) — รับ/จ่าย
        remaining: Number(r[4]) || 0, // [COL-STOCK] Col E (index 4) — คงเหลือ
      });
    });
  }

  const latestMap = {};
  stockRows.forEach(r => { latestMap[r.name] = r; });

  const allNames = new Set([...Object.keys(threshMap), ...Object.keys(latestMap)]);

  const stock = [...allNames].map(name => {
    const s = latestMap[name] || { remaining: 0, delta: 0, date: '' };
    const t = threshMap[name] || { green: 500, amber: 300 };
    const status = s.remaining < t.amber ? 'red'
      : s.remaining < t.green ? 'amber'
        : 'green';
    return {
      name,
      remaining: s.remaining,
      delta: s.delta,
      updatedAt: s.date,
      status,
      threshGreen: t.green,
      threshAmber: t.amber,
    };
  }).sort((a, b) => a.name.localeCompare(b.name, 'th'));

  const allDates = [...new Set(stockRows.map(r => r.date).filter(Boolean))].sort();

  Logger.log('threshMap size: ' + Object.keys(threshMap).length);
  Logger.log('stockRows size: ' + stockRows.length);
  Logger.log('latestMap size: ' + Object.keys(latestMap).length);
  Logger.log('stock size: ' + stock.length);
  Logger.log('allDates: ' + JSON.stringify(allDates));

  return { stock, stockRows, allDates };
}


// ============================================================
// addStockItem — เขียนชีต StockItems
//
// ⚠️ [COL-SKITEM] เขียนแต่ละ Col แยกกัน:
//   Col A (1) = ชื่อกล่อง
//   Col C (3) = เกณฑ์เขียว   ← ⚠️ ข้าม Col B (desc) ไว้ให้ว่าง
//   Col D (4) = เกณฑ์เหลือง
//   Col E (5) = หน่วย (ถ้ามี)
//   Col F (6) = imageUrl → เขียนโดย saveBoxImageUrl() แยกต่างหาก
//   → ถ้าเพิ่มคอลัมน์ใหม่ → เพิ่ม getRange(newRow, X).setValue(val)
// ============================================================
function addStockItem(payload) {
  const name = payload.name || payload;
  const green = payload.green || 500;
  const amber = payload.amber || 300;
  const unit = payload.unit || '';

  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');
  const sheet = ss.getSheetByName('StockItems');
  if (!sheet) return { error: 'NO_SHEET' };

  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const names = sheet.getRange(2, 1, lastRow - 1, 1).getValues(); // [COL-SKITEM] Col A — ชื่อกล่อง
    if (names.some(r => String(r[0]).trim() === String(name).trim()))
      return { error: 'DUPLICATE' };
  }

  const newRow = lastRow + 1;
  sheet.getRange(newRow, 1).setValue(String(name).trim()); // [COL-SKITEM] Col A (1) — ชื่อกล่อง
  sheet.getRange(newRow, 3).setValue(Number(green) || 500); // [COL-SKITEM] Col C (3) — เกณฑ์เขียว
  sheet.getRange(newRow, 4).setValue(Number(amber) || 300); // [COL-SKITEM] Col D (4) — เกณฑ์เหลือง
  if (unit) sheet.getRange(newRow, 5).setValue(unit);       // [COL-SKITEM] Col E (5) — หน่วย

  return { success: true, row: newRow };
}


// ============================================================
// uploadBoxImage — อัปโหลดรูปกล่องไป Drive (ไม่มีการเขียน Sheet โดยตรง)
// ============================================================
const BOX_IMAGE_FOLDER_ID = '1CtoUa0PUaLRAFR6ogFeiAp1g7a_g7zZE';

function uploadBoxImage(payload) {
  const { boxName, base64Data, mimeType } = payload;
  try {
    const folder = DriveApp.getFolderById(BOX_IMAGE_FOLDER_ID);
    const existing = folder.getFilesByName(boxName + '.jpg');
    while (existing.hasNext()) existing.next().setTrashed(true);

    const blob = Utilities.newBlob(
      Utilities.base64Decode(base64Data),
      mimeType || 'image/jpeg',
      boxName + '.jpg'
    );
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileId = file.getId();
    const url = 'https://lh3.googleusercontent.com/d/' + fileId;

    return { success: true, fileId, url };
  } catch (e) {
    return { error: e.message };
  }
}


// ============================================================
// saveBoxImageUrl — เขียน Col F (6) ชีต StockItems
//
// ⚠️ [COL-SKITEM] ถ้าย้าย Col F (imageUrl) ไปที่อื่น:
//   getRange(2, 1, ..., 1)  → อ่าน Col A หาชื่อกล่อง (ไม่ต้องแก้)
//   getRange(targetRow, 6)  → เปลี่ยน 6 เป็นหมายเลขคอลัมน์ใหม่
// ============================================================
function saveBoxImageUrl(payload) {
  const { boxName, imageUrl } = payload;
  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');
  const sheet = ss.getSheetByName('StockItems');
  if (!sheet) return { error: 'NO_SHEET' };

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { error: 'EMPTY' };

  const names = sheet.getRange(2, 1, lastRow - 1, 1).getValues(); // [COL-SKITEM] Col A — ชื่อกล่อง
  let targetRow = -1;
  names.forEach((r, i) => {
    if (String(r[0]).trim() === boxName.trim()) targetRow = i + 2;
  });

  if (targetRow < 0) return { error: 'NOT_FOUND' };

  sheet.getRange(targetRow, 6).setValue(imageUrl); // [COL-SKITEM] Col F (6) — URL รูปภาพ

  return { success: true };
}


// ============================================================
// getStockReport — อ่านชีต Stock และ StockLog
//
// ⚠️ [COL-STOCK] ถ้าเลื่อน/เพิ่มคอลัมน์ในชีต Stock → แก้ index ด้านล่าง:
//   r[0] = Col A วันที่
//   r[1] = Col B รหัสกล่อง
//   r[2] = Col C นับจริง
//   r[3] = Col D รับ/จ่าย
//   r[4] = Col E คงเหลือ
// ============================================================
function getStockReport() {
  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');
  
  // 1. อ่านเกณฑ์ และ master items (StockItems) สำหรับจุดสั่งซื้อ
  const threshMap = {};
  const masterNames = [];
  const refSheet = ss.getSheetByName('StockItems');
  if (refSheet && refSheet.getLastRow() >= 2) {
    const refs = refSheet.getRange(2, 1, refSheet.getLastRow() - 1, 7).getValues();
    refs.forEach(r => {
      const name = String(r[0] || '').trim();
      if (name) {
        masterNames.push(name);
        const preset = STOCK_ITEM_PRESETS[name];
        threshMap[name] = {
          desc: String(r[1] || '').trim() || (preset ? preset.desc : ''),
          green: Number(r[2]) || 500,
          amber: Number(r[3]) || 300,
          unit: String(r[4] || '').trim() || (preset ? preset.unit : 'ชิ้น'),
          category: String(r[6] || '').trim() || (preset ? preset.category : 'อื่นๆ')
        };
      }
    });
  }

  // 2. อ่านข้อมูลล่าสุด (Stock)
  const stockSheet = ss.getSheetByName('Stock');
  const stockMap = {};
  if (stockSheet && stockSheet.getLastRow() >= 2) {
    const raw = stockSheet.getRange(2, 1, stockSheet.getLastRow() - 1, 5).getValues();
    raw.forEach(r => {
      const name = String(r[1] || '').trim();
      if (!name) return;
      const dateRaw = r[0];
      let dateStr = '';
      if (dateRaw instanceof Date && !isNaN(dateRaw)) {
        dateStr = `${String(dateRaw.getDate()).padStart(2, '0')}/${String(dateRaw.getMonth() + 1).padStart(2, '0')}/${dateRaw.getFullYear()}`;
      } else {
        dateStr = String(dateRaw || '').trim();
      }
      stockMap[name] = {
        date: dateStr,
        name,
        counted: Number(r[2]) || 0,
        delta: Number(r[3]) || 0,
        remaining: Number(r[4]) || 0,
      };
    });
  }

  // รวมรายการทั้งหมดจาก StockItems และ Stock
  const itemNames = new Set([...masterNames, ...Object.keys(stockMap)]);
  const currentRows = Array.from(itemNames).map(name => {
    const t = threshMap[name] || {};
    const s = stockMap[name] || {};
    return {
      date: s.date || '',
      name: name,
      desc: t.desc || '',
      category: t.category || 'อื่นๆ',
      unit: t.unit || 'ชิ้น',
      counted: s.counted || 0,
      delta: s.delta || 0,
      remaining: s.remaining || 0
    };
  });

  // 3. อ่านประวัติการเคลื่อนไหว (StockLog) เพื่อหาค่าเฉลี่ยและ Max Day
  const logSheet = ss.getSheetByName('StockLog');
  let logRows = [];
  if (logSheet && logSheet.getLastRow() >= 2) {
    const rawLogs = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 5).getValues();
    rawLogs.forEach(r => {
      const name = String(r[1] || '').trim();
      if (!name) return;
      const dateRaw = r[0];
      let dateStr = '';
      if (dateRaw instanceof Date && !isNaN(dateRaw)) {
        dateStr = `${String(dateRaw.getDate()).padStart(2, '0')}/${String(dateRaw.getMonth() + 1).padStart(2, '0')}/${dateRaw.getFullYear()}`;
      } else {
        dateStr = String(dateRaw || '').trim();
      }
      logRows.push({
        date: dateStr,
        name,
        delta: Number(r[3]) || 0, // ค่าการใช้ (ติดลบคือเบิกออก)
      });
    });
  }

  return { rows: currentRows, logs: logRows, thresh: threshMap };
}


// ============================================================
// debug helpers
// ============================================================
function debugSheetNames() {
  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');
  const sheets = ss.getSheets();
  sheets.forEach(s => Logger.log(s.getName()));
}

// ============================================================
// LINE Messaging API Configuration & Functions (Broadcast Mode)
// ============================================================
const LINE_CHANNEL_ACCESS_TOKEN = 'prq8PvQ1mtQja5cMO5Qcu0VJ9mZHHjZTieq38Hg7sVuq5FpwDINpnlOyqTBJRI+kS/OIgZUuWJzu51rK2MR4LkteIEmG+EswBa5BC7Od9wciLgPtKxWm7E2eYqUOc5UbN9LsJsZc/3dh5XpkLQh9lwdB04t89/1O/w1cDnyilFU=';

function sendLineMessage(text) {
  if (!LINE_CHANNEL_ACCESS_TOKEN || !text) return null;
  // ใช้ Broadcast API เพื่อส่งหาทุกคนที่แอด LINE OA ทันที
  const url = 'https://api.line.me/v2/bot/message/broadcast';
  const options = {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + LINE_CHANNEL_ACCESS_TOKEN
    },
    payload: JSON.stringify({
      messages: [{ type: 'text', text: text }]
    }),
    muteHttpExceptions: true
  };
  try {
    const res = UrlFetchApp.fetch(url, options);
    Logger.log('LINE Broadcast Response: ' + res.getContentText());
    return JSON.parse(res.getContentText());
  } catch (e) {
    Logger.log('LINE Broadcast Error: ' + e.message);
    return { error: e.message };
  }
}

function testSendLine() {
  const now = new Date();
  const timeStr = now.toLocaleDateString('th-TH') + ' ' + now.toLocaleTimeString('th-TH', {hour:'2-digit', minute:'2-digit'});
  const msg = `🔔 [ทดสอบ Broadcast LINE สำเร็จ!]\n`
            + `📅 เวลาทดสอบ: ${timeStr}\n`
            + `🏢 ระบบ: Pack Station Pro\n`
            + `สถานะ: การเชื่อมต่อ Broadcast สมบูรณ์ สมาชิกทุกคนที่แอด LINE OA จะได้รับข้อความนี้ครับ`;
  const result = sendLineMessage(msg);
  Logger.log('Test result: ' + JSON.stringify(result));
  return result;
}

// ============================================================
// saveBatchStockData — บันทึกสต็อกหลายรายการในคราวเดียว + แจ้งเตือน LINE
// ============================================================
function saveBatchStockData(itemsList) {
  if (!Array.isArray(itemsList) || itemsList.length === 0) return { error: 'EMPTY_PAYLOAD' };

  const ss = SpreadsheetApp.openById('111gm0jrqvqeVO7p1jmWAjvQKqQ2XekEETUaUDJPFs-A');
  const stockSheet = ss.getSheetByName('Stock');
  const logSheet = ss.getSheetByName('StockLog');
  const itemsSheet = ss.getSheetByName('StockItems');
  if (!stockSheet || !logSheet) return { error: 'NO_SHEET' };

  // อ่านข้อมูล Master รายการสินค้าและเกณฑ์
  const threshMap = {};
  if (itemsSheet && itemsSheet.getLastRow() >= 2) {
    const refRows = itemsSheet.getRange(2, 1, itemsSheet.getLastRow() - 1, 7).getValues();
    refRows.forEach(r => {
      const name = String(r[0] || '').trim();
      if (name) {
        threshMap[name] = {
          desc: String(r[1] || '').trim(),
          green: Number(r[2]) || 500,
          amber: Number(r[3]) || 300,
          unit: String(r[4] || '').trim(),
          category: String(r[6] || '').trim() || 'อื่นๆ'
        };
      }
    });
  }

  const lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (e) { return { error: 'LOCK_TIMEOUT' }; }

  const results = [];
  const deliveredItems = [];
  const redItems = [];
  const amberItems = [];
  let timeStampStr = '';

  try {
    const lastStockRow = stockSheet.getLastRow();
    const stockRowMap = {};
    if (lastStockRow >= 2) {
      const stockNames = stockSheet.getRange(2, 2, lastStockRow - 1, 1).getValues();
      stockNames.forEach((r, idx) => {
        const name = String(r[0] || '').trim();
        if (name) stockRowMap[name] = idx + 2;
      });
    }

    itemsList.forEach(item => {
      const { boxName, counted, dateStr } = item;
      if (!boxName) return;

      timeStampStr = dateStr || timeStampStr;
      let targetRow = item.rowIndex || stockRowMap[boxName];

      if (!targetRow) {
        targetRow = stockSheet.getLastRow() + 1;
        stockSheet.getRange(targetRow, 2).setValue(boxName);
        stockRowMap[boxName] = targetRow;
      }

      const prevRemaining = Number(stockSheet.getRange(targetRow, 5).getValue()) || 0;
      const delta = counted - prevRemaining;
      const remaining = counted;
      const t = threshMap[boxName] || { desc: boxName, green: 500, amber: 300, unit: 'ชิ้น' };
      const descText = t.desc || boxName;
      const unitText = t.unit || 'ชิ้น';

      // ── เขียนลงชีต Stock ──
      stockSheet.getRange(targetRow, 1, 1, 5).setValues([[
        dateStr, boxName, counted, delta, remaining
      ]]);
      stockSheet.getRange(targetRow, 1).setNumberFormat('@');

      // ── เขียนลงชีต StockLog ──
      const newLogRow = logSheet.getLastRow() + 1;
      logSheet.getRange(newLogRow, 1, 1, 5).setValues([[
        dateStr, boxName, counted, delta, remaining
      ]]);
      logSheet.getRange(newLogRow, 1).setNumberFormat('@');
      const bgColor = (newLogRow % 2 === 0) ? '#f9fafb' : '#ffffff';
      logSheet.getRange(newLogRow, 1, 1, 5).setBackground(bgColor);

      results.push({ boxName, remaining, delta, rowIndex: targetRow });

      // จำแนกหมวดหมู่สำหรับการแจ้งเตือน LINE
      if (delta > 0) {
        deliveredItems.push({ name: boxName, desc: descText, delta, remaining, unit: unitText });
      }

      if (remaining < t.amber) {
        redItems.push({ name: boxName, desc: descText, remaining, amber: t.amber, green: t.green, unit: unitText });
      } else if (remaining < t.green) {
        amberItems.push({ name: boxName, desc: descText, remaining, green: t.green, unit: unitText });
      }
    });

    // ── สร้างข้อความแจ้งเตือน LINE ──
    const now = new Date();
    const timeDisplay = timeStampStr || (now.toLocaleDateString('th-TH') + ' ' + now.toLocaleTimeString('th-TH', {hour:'2-digit', minute:'2-digit'}));

    let msg = `📦 [บันทึกสต็อกพัสดุสำเร็จ]\n`;
    msg += `📅 วันที่: ${timeDisplay}\n`;
    msg += `📊 บันทึกนับสต๊อกรวม: ${itemsList.length} SKU\n`;
    msg += `=======================\n`;

    let hasAlert = false;

    if (deliveredItems.length > 0) {
      hasAlert = true;
      msg += `\n🚚 [รับสินค้าเข้า / ซัพพลายเออร์มาส่ง]:\n`;
      deliveredItems.forEach((item, i) => {
        msg += `${i + 1}. [${item.name}] ${item.desc}\n   - รับเข้า: +${item.delta.toLocaleString()} ${item.unit} (คงเหลือใหม่: ${item.remaining.toLocaleString()} ${item.unit})\n`;
      });
    }

    if (redItems.length > 0) {
      hasAlert = true;
      msg += `\n🔴 [รายการต้องสั่งด่วน (RED)]:\n`;
      redItems.forEach((item, i) => {
        const suggest = Math.max(0, item.green - item.remaining);
        msg += `${i + 1}. [${item.name}] ${item.desc}\n   - คงเหลือ: ${item.remaining.toLocaleString()} ${item.unit} (แนะนำสั่งเพิ่ม: ~${suggest.toLocaleString()} ${item.unit})\n`;
      });
    }

    if (amberItems.length > 0) {
      hasAlert = true;
      msg += `\n🟡 [รายการใกล้หมด (AMBER)]:\n`;
      amberItems.forEach((item, i) => {
        const suggest = Math.max(0, item.green - item.remaining);
        msg += `${i + 1}. [${item.name}] ${item.desc}\n   - คงเหลือ: ${item.remaining.toLocaleString()} ${item.unit} (แนะนำสั่งเพิ่ม: ~${suggest.toLocaleString()} ${item.unit})\n`;
      });
    }

    if (!hasAlert) {
      msg += `\n✅ รายการที่นับทั้งหมดอยู่ในเกณฑ์ปกติ`;
    }

    msg += `\n=======================\nPack Station Pro`;

    // ส่งข้อความเข้า LINE
    sendLineMessage(msg);

    return { success: true, count: results.length, results };

  } catch (err) {
    return { error: err.message };
  } finally {
    lock.releaseLock();
  }
}


// ============================================================
// getProductCatalog — อ่านข้อมูลสินค้าและตำแหน่งวางจากแท็บ "รหัสสินค้า"
// อ้างอิงทุกคอลัมน์แบบไดนามิกจากแถวหัวตาราง (Row 1)
// ============================================================
const PRODUCT_SHEET_ID = '1Z7oAImwBQqsn1IQSPTwWUB8shgzWaJaIHO2Nyfmpy8g';
const PRODUCT_TAB_NAME = 'รหัสสินค้า';
const PRODUCT_TAB_GID  = 1468163164;

function getProductCatalog() {
  try {
    let ss;
    try {
      ss = SpreadsheetApp.openById(PRODUCT_SHEET_ID);
    } catch (e) {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    }
    if (!ss) return { headers: [], rows: [], error: 'ไม่สามารถเปิดไฟล์ Google Sheet ได้' };

    let sheet = ss.getSheetByName(PRODUCT_TAB_NAME);
    if (!sheet) {
      sheet = ss.getSheets().find(s => s.getSheetId() === PRODUCT_TAB_GID) || null;
    }
    if (!sheet || sheet.getLastRow() < 2) {
      return { headers: [], rows: [], error: 'ไม่พบข้อมูลในแท็บ ' + PRODUCT_TAB_NAME };
    }

    const raw = sheet.getDataRange().getDisplayValues();
    const rawHeaders = raw[0] || [];

    // เก็บเฉพาะคอลัมน์ที่มีหัวตาราง (ไม่ว่าง)
    const activeCols = [];
    const headers = [];
    for (let c = 0; c < rawHeaders.length; c++) {
      const h = String(rawHeaders[c] || '').trim();
      if (h) {
        activeCols.push(c);
        headers.push(h);
      }
    }

    const rows = [];
    for (let r = 1; r < raw.length; r++) {
      const src = raw[r];
      const item = [];
      let hasData = false;
      for (let k = 0; k < activeCols.length; k++) {
        const val = String(src[activeCols[k]] || '').trim();
        if (val) hasData = true;
        item.push(val);
      }
      if (hasData) rows.push(item);
    }

    return { headers, rows, total: rows.length };
  } catch (e) {
    return { headers: [], rows: [], error: 'โหลดข้อมูลไม่สำเร็จ: ' + e.message };
  }
}


// ============================================================
// ระบบบันทึกรอบบิล (แท็บใหม่: รอบบิล)
// โครงสร้างคอลัมน์ (ตรงกับสมุดจดจริง + รายละเอียดแยกสาย/ขนส่ง):
//   A(1)=วันที่            B(2)=รอบที่               C(3)=ขนส่งต่างจังหวัด
//   D(4)=ขนส่งออนไลน์     E(5)=รวมบิล               F(6)=เวลารับ-ส่ง
//   G(7)=ผู้รับ-ส่งเอกสาร   H(8)=หมายเหตุ             I(9)=เวลาบันทึกจริง
//   J(10)=รายละเอียดต่างจังหวัด   K(11)=รายละเอียดออนไลน์
// ============================================================
const BILL_SHEET_NAME = 'รอบบิล';

function _getOrCreateBillSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(BILL_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(BILL_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    const hdr = sheet.getRange(1, 1, 1, 11);
    hdr.setValues([[
      'วันที่',
      'รอบที่',
      'ขนส่งต่างจังหวัด',
      'ขนส่งออนไลน์',
      'รวมบิล',
      'เวลารับ-ส่ง',
      'ผู้รับ-ส่งเอกสาร',
      'หมายเหตุ',
      'เวลาบันทึกจริง',
      'รายละเอียดต่างจังหวัด',
      'รายละเอียดออนไลน์'
    ]]);
    hdr.setFontWeight('bold');
    hdr.setBackground('#fef2f2');
    hdr.setFontColor('#991b1b');
    sheet.setFrozenRows(1);
  } else if (!sheet.getRange(1, 10).getValue()) {
    // อัปเดตหัวคอลัมน์ J-K อัตโนมัติสำหรับชีตที่มี 9 คอลัมน์เดิมอยู่แล้ว
    const extraHdr = sheet.getRange(1, 10, 1, 2);
    extraHdr.setValues([['รายละเอียดต่างจังหวัด', 'รายละเอียดออนไลน์']]);
    extraHdr.setFontWeight('bold');
    extraHdr.setBackground('#fef2f2');
    extraHdr.setFontColor('#991b1b');
  }
  return sheet;
}

function _formatSheetDate(raw) {
  if (raw instanceof Date && !isNaN(raw)) {
    const pad = n => String(n).padStart(2, '0');
    return `${pad(raw.getDate())}/${pad(raw.getMonth() + 1)}/${raw.getFullYear()}`;
  }
  return String(raw || '').trim();
}

function _formatSheetTime(raw) {
  if (raw instanceof Date && !isNaN(raw)) {
    const pad = n => String(n).padStart(2, '0');
    return `${pad(raw.getHours())}:${pad(raw.getMinutes())}`;
  }
  return String(raw || '').trim();
}

function _normalizeDisplayTime(rawStr) {
  const s = String(rawStr || '').trim();
  if (!s) return '';
  // รองรับรูปแบบ "14:32", "14:32:00", "9:05" → แปลงเป็น "HH:mm"
  const m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?/);
  if (m) {
    let h = parseInt(m[1], 10);
    const min = m[2];
    if (/pm$/i.test(s) && h < 12) h += 12;
    if (/am$/i.test(s) && h === 12) h = 0;
    return `${String(h).padStart(2, '0')}:${min}`;
  }
  return s;
}

function getBillRounds(dateStr) {
  try {
    const tz = 'Asia/Bangkok';
    if (!dateStr) {
      dateStr = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(BILL_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) {
      return {
        dateStr, totalRounds: 0, totalProvincial: 0, totalOnline: 0,
        totalBills: 0, latestTime: '—', nextRound: 1, rows: []
      };
    }

    // ใช้ getDisplayValues() เพื่อให้ได้เวลาและวันที่ตรงกับที่แสดงจริงใน Sheet 100% (ไม่เพี้ยนจาก Timezone ของ Apps Script)
    const range = sheet.getDataRange();
    const data = range.getValues();
    const disp = range.getDisplayValues();
    const rows = [];
    let totalProvincial = 0;
    let totalOnline = 0;
    let totalBills = 0;
    let maxRound = 0;

    for (let i = 1; i < data.length; i++) {
      const rowDate = (disp[i][0] || '').trim() || _formatSheetDate(data[i][0]);
      if (rowDate !== dateStr) continue;

      const roundNo = Number(data[i][1]) || (rows.length + 1);
      const provincial = Number(data[i][2]) || 0;
      const online = Number(data[i][3]) || 0;
      const billCount = Number(data[i][4]) || (provincial + online);
      const timeStr = _normalizeDisplayTime(disp[i][5]);
      const receiver = String(disp[i][6] || '').trim();
      const note = String(disp[i][7] || '').trim();
      const savedAt = String(disp[i][8] || '').trim();
      const provDetail = String(disp[i][9] || '').trim();
      const onlineDetail = String(disp[i][10] || '').trim();

      totalProvincial += provincial;
      totalOnline += online;
      totalBills += billCount;
      if (roundNo > maxRound) maxRound = roundNo;

      rows.push({
        rowIndex: i + 1,
        date: rowDate,
        roundNo,
        provincial,
        online,
        billCount,
        time: timeStr,
        receiver,
        note,
        savedAt,
        provDetail,
        onlineDetail
      });
    }

    const latestTime = rows.length > 0 ? (rows[rows.length - 1].time || '—') : '—';
    return {
      dateStr,
      totalRounds: rows.length,
      totalProvincial,
      totalOnline,
      totalBills,
      latestTime,
      nextRound: maxRound + 1,
      rows
    };
  } catch (e) {
    return {
      dateStr: dateStr || '', totalRounds: 0, totalProvincial: 0, totalOnline: 0,
      totalBills: 0, latestTime: '—', nextRound: 1, rows: [], error: e.message
    };
  }
}

function saveBillRound(payload, token) {
  _requireAuthToken(token);
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const tz = 'Asia/Bangkok';
    const now = new Date();
    const dateStr = (payload && payload.dateStr) ? String(payload.dateStr).trim() : Utilities.formatDate(now, tz, 'dd/MM/yyyy');
    const timeStr = (payload && payload.time) ? String(payload.time).trim() : Utilities.formatDate(now, tz, 'HH:mm');
    const provincial = Math.max(0, Number(payload && payload.provincial) || 0);
    const online = Math.max(0, Number(payload && payload.online) || 0);
    const billCount = provincial + online;
    const receiver = String((payload && payload.receiver) || '').trim();
    const note = String((payload && payload.note) || '').trim();
    const provDetail = String((payload && payload.provDetail) || '').trim();
    const onlineDetail = String((payload && payload.onlineDetail) || '').trim();

    if (billCount <= 0) {
      throw new Error('กรุณาระบุจำนวนบิลอย่างน้อย 1 ช่อง (ต่างจังหวัด หรือ ออนไลน์)');
    }

    const sheet = _getOrCreateBillSheet();
    let maxRound = 0;
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const existing = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (let i = 0; i < existing.length; i++) {
        if (_formatSheetDate(existing[i][0]) === dateStr) {
          const rNo = Number(existing[i][1]) || 0;
          if (rNo > maxRound) maxRound = rNo;
        }
      }
    }

    const roundNo = maxRound + 1;
    const savedAt = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss');
    const targetRow = lastRow + 1;

    sheet.getRange(targetRow, 1, 1, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 6, 1, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 9, 1, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, 11).setValues([[
      dateStr,
      roundNo,
      provincial,
      online,
      billCount,
      timeStr,
      receiver,
      note,
      savedAt,
      provDetail,
      onlineDetail
    ]]);

    return {
      success: true,
      roundNo,
      dateStr,
      provincial,
      online,
      billCount,
      time: timeStr,
      receiver,
      note,
      savedAt,
      provDetail,
      onlineDetail
    };
  } catch (e) {
    throw new Error('บันทึกไม่สำเร็จ: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteBillRound(rowIndex, token) {
  const sess = _requireAdminToken(token);
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const idx = Number(rowIndex);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BILL_SHEET_NAME);
    if (!sheet || idx < 2 || idx > sheet.getLastRow()) {
      throw new Error('ไม่พบแถวข้อมูลที่ต้องการลบ');
    }
    sheet.deleteRow(idx);
    _appendUserLog(sess.user, sess.role, 'ลบรอบบิล', '-', 'ลบแถวที่ ' + idx);
    return { success: true };
  } catch (e) {
    throw new Error('ลบข้อมูลไม่สำเร็จ: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}


// ============================================================
// 🔐 ระบบจัดการผู้ใช้งาน & เข้าสู่ระบบ (แท็บ User + UserLog ในไฟล์หลัก)
// โครงสร้างแท็บ "User":
//   A(1)=ชื่อพนักงาน  B(2)=PIN (4 หลัก)  C(3)=สิทธิ์ (ADMIN/STAFF)  D(4)=สถานะ (ใช้งาน/ปิดใช้งาน)
// โครงสร้างแท็บ "UserLog":
//   A(1)=วัน-เวลา  B(2)=ชื่อพนักงาน  C(3)=สิทธิ์  D(4)=การกระทำ  E(5)=อุปกรณ์  F(6)=รายละเอียด
// ============================================================
const USER_TAB_NAME     = 'User';
const USER_LOG_TAB_NAME = 'UserLog';
const USER_CACHE_KEY    = 'psp_users_v1';
const USER_CACHE_TTL    = 300;   // แคชรายชื่อผู้ใช้ 5 นาที (โหลดเร็วมาก)
const SESSION_TTL       = 21600; // อายุ Session 6 ชั่วโมง

function _getOrCreateUserSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(USER_TAB_NAME);
  if (!sheet) {
    sheet = ss.getSheets().find(s => s.getName().toLowerCase() === 'user') || null;
  }
  if (!sheet) sheet = ss.insertSheet(USER_TAB_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 4).setValues([['ชื่อพนักงาน', 'PIN', 'สิทธิ์', 'สถานะ']])
      .setFontWeight('bold').setBackground('#fef2f2').setFontColor('#991b1b');
    sheet.setFrozenRows(1);

    // ข้อมูลพนักงานตั้งต้น (แก้ไข/เพิ่ม/เปลี่ยน PIN ใน Google Sheet แท็บ User ได้เลย)
    const defaults = [
      ['KHUN',  '1234', 'ADMIN', 'ใช้งาน'],
      ['AOY',   '2222', 'STAFF', 'ใช้งาน'],
      ['MATAE', '3333', 'STAFF', 'ใช้งาน']
    ];
    sheet.getRange(2, 2, defaults.length, 1).setNumberFormat('@');
    sheet.getRange(2, 1, defaults.length, 4).setValues(defaults);
  }
  return sheet;
}

function _getOrCreateUserLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(USER_LOG_TAB_NAME);
  if (!sheet) sheet = ss.insertSheet(USER_LOG_TAB_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 6).setValues([[
      'วัน-เวลา', 'ชื่อพนักงาน', 'สิทธิ์', 'การกระทำ', 'อุปกรณ์', 'รายละเอียด'
    ]]).setFontWeight('bold').setBackground('#eff6ff').setFontColor('#1e3a8a');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function _loadUsersMap(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    try {
      const cached = cache.get(USER_CACHE_KEY);
      if (cached) return JSON.parse(cached);
    } catch (e) { }
  }

  const sheet = _getOrCreateUserSheet();
  const data = sheet.getDataRange().getDisplayValues();
  const users = [];

  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim();
    const pin = String(data[i][1] || '').trim();
    const roleRaw = String(data[i][2] || 'STAFF').trim().toUpperCase();
    const role = roleRaw === 'ADMIN' ? 'ADMIN' : 'STAFF';
    const status = String(data[i][3] || 'ใช้งาน').trim();
    if (!name || !pin) continue;
    if (status === 'ปิดใช้งาน' || status.toUpperCase() === 'INACTIVE' || status.toUpperCase() === 'OFF') continue;
    users.push({ name, pin, role });
  }

  try {
    cache.put(USER_CACHE_KEY, JSON.stringify(users), USER_CACHE_TTL);
  } catch (e) { }
  return users;
}

function _appendUserLog(userName, role, action, device, detail) {
  try {
    const sheet = _getOrCreateUserLogSheet();
    const tz = 'Asia/Bangkok';
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss');
    sheet.appendRow([
      "'" + nowStr,
      String(userName || '-'),
      String(role || '-'),
      String(action || '-'),
      String(device || '-'),
      String(detail || '-')
    ]);
  } catch (e) {
    Logger.log('UserLog Error: ' + e.message);
  }
}

function _getSession(token) {
  const clean = String(token || '').trim();
  if (!clean) return null;
  try {
    const raw = CacheService.getScriptCache().get('psp_sess_' + clean);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function _requireAuthToken(token) {
  const sess = _getSession(token);
  if (!sess || !sess.user) {
    throw new Error('UNAUTHORIZED: เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  }
  return sess;
}

function _requireAdminToken(token) {
  const sess = _requireAuthToken(token);
  if (sess.role !== 'ADMIN') {
    throw new Error('FORBIDDEN: เฉพาะ Admin เท่านั้นที่ทำรายการนี้ได้');
  }
  return sess;
}

// ส่งเฉพาะรายชื่อพนักงานไปแสดงให้เลือก (ไม่ส่ง PIN ไปฝั่งหน้าเว็บเด็ดขาด!)
function getLoginUsers(forceRefresh) {
  const users = _loadUsersMap(Boolean(forceRefresh));
  return {
    users: users.map(u => ({ name: u.name, role: u.role }))
  };
}

// ตรวจสอบ ชื่อพนักงาน + PIN 4 หลัก (เร็วมากเพราะใช้ CacheService ไม่เขียน Sheet ตอนตรวจ)
function loginWithPin(userName, pin) {
  const cache = CacheService.getScriptCache();
  const cleanName = String(userName || '').trim();
  const cleanPin = String(pin || '').trim();
  const failKey = 'psp_fail_' + cleanName.toLowerCase();
  const failCount = Number(cache.get(failKey) || 0);

  if (failCount >= 5) {
    return { ok: false, locked: true, error: 'LOCKED' };
  }

  let users = _loadUsersMap(false);
  let found = users.find(u => u.name === cleanName && u.pin === cleanPin);

  // ถ้าไม่เจอ ลองรีเฟรชจาก Sheet 1 ครั้งเผื่อเพิ่งเปลี่ยน PIN ใหม่ใน Sheet
  if (!found) {
    users = _loadUsersMap(true);
    found = users.find(u => u.name === cleanName && u.pin === cleanPin);
  }

  if (!found) {
    const nextFails = failCount + 1;
    cache.put(failKey, String(nextFails), 60);
    return { ok: false, locked: nextFails >= 5, failCount: nextFails, error: 'INVALID_PIN' };
  }

  cache.remove(failKey);
  const token = Utilities.getUuid();
  const sessObj = { user: found.name, role: found.role, loginAt: new Date().toISOString() };
  cache.put('psp_sess_' + token, JSON.stringify(sessObj), SESSION_TTL);

  return { ok: true, token, user: found.name, role: found.role };
}

function validateSession(token) {
  const sess = _getSession(token);
  if (!sess) return { ok: false };
  return { ok: true, user: sess.user, role: sess.role };
}

function logoutSession(token, deviceInfo) {
  const clean = String(token || '').trim();
  const sess = _getSession(clean);
  if (clean) CacheService.getScriptCache().remove('psp_sess_' + clean);
  if (sess) {
    _appendUserLog(sess.user, sess.role, 'ออกจากระบบ', String(deviceInfo || '-').slice(0, 60), 'Session: ' + clean.slice(0, 8));
  }
  return { ok: true };
}

// บันทึก Log เข้า-ออก แบบเบื้องหลัง (ไม่หน่วงตอนเข้าสู่ระบบ)
function logUserActivity(userName, role, action, deviceInfo, detail) {
  _appendUserLog(userName, role, action, String(deviceInfo || '-').slice(0, 60), detail);
  return { ok: true };
}


// ============================================================
// 🧪 ข้อมูลตัวอย่างสำหรับทดสอบระบบ (รันจาก Apps Script Editor ได้เลย)
//   1. กดรัน seedTestBillRounds()  → สร้างข้อมูลตัวอย่างวันนี้ (8 รอบ) + เมื่อวาน (5 รอบ)
//   2. กดรัน clearTestBillRounds() → ลบเฉพาะแถวทดสอบ [TEST] ออกก่อนใช้งานจริง
// ============================================================
function seedTestBillRounds() {
  const sheet = _getOrCreateBillSheet();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
  const yestDate = new Date(now.getTime() - 24 * 60 * 60 * 1000);
  const yestStr = Utilities.formatDate(yestDate, tz, 'dd/MM/yyyy');
  const savedAt = Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss');

  const sampleRows = [
    // ── ข้อมูลตัวอย่าง "เมื่อวาน" (5 รอบ — ไว้ทดสอบเลือกวันที่ย้อนหลัง) ──
    [yestStr, 1, 0,  4,  4,  '08:05', 'Aew', '[TEST] รอบเช้าออนไลน์',      savedAt, '',                         'EMS: 1, Shopee: 2, Lazada: 1'],
    [yestStr, 2, 7,  0,  7,  '10:20', 'Aew', '[TEST]',                     savedAt, 'สาย 2: 3, สาย 3: 4',        ''],
    [yestStr, 3, 12, 2,  14, '13:10', 'ปอ',  '[TEST] รอบบ่ายพีค',          savedAt, 'สาย 2: 4, สาย 4: 5, สาย 5: 3', 'Shopee: 2'],
    [yestStr, 4, 6,  0,  6,  '15:05', 'ปอ',  '[TEST]',                     savedAt, 'สาย 3: 2, สาย 5: 4',        ''],
    [yestStr, 5, 3,  1,  4,  '16:25', 'Aew', '[TEST] รอบปิดวัน',           savedAt, 'สาย 2: 3',                 'EMS: 1'],

    // ── ข้อมูลตัวอย่าง "วันนี้" (8 รอบ — เห็นเส้นกราฟ + จุดพีคชัดเจน) ──
    [todayStr, 1, 0,  5,  5,  '08:00', 'Aew', '[TEST] เปิดเช้าออนไลน์',    savedAt, '',                            'EMS: 2, Shopee: 2, Lazada: 1'],
    [todayStr, 2, 0,  3,  3,  '09:15', 'Aew', '[TEST]',                    savedAt, '',                            'Shopee: 2, TikTok: 1'],
    [todayStr, 3, 9,  0,  9,  '10:30', 'Aew', '[TEST] บิลต่างจังหวัดรอบแรก', savedAt, 'สาย 2: 4, สาย 3: 5',          ''],
    [todayStr, 4, 6,  2,  8,  '11:45', 'ปอ',  '[TEST] มาคู่ทั้ง 2 แบบ',    savedAt, 'สาย 4: 4, สาย 5: 2',          'EMS: 1, Lazada: 1'],
    [todayStr, 5, 15, 3,  18, '13:15', 'Aew', '[TEST] รอบพีคหลังพักเที่ยง', savedAt, 'สาย 2: 5, สาย 3: 4, สาย 4: 3, สาย 5: 3', 'EMS: 1, Shopee: 2'],
    [todayStr, 6, 8,  0,  8,  '14:30', 'ปอ',  '[TEST]',                    savedAt, 'สาย 2: 3, สาย 5: 5',          ''],
    [todayStr, 7, 5,  4,  9,  '15:20', 'ปอ',  '[TEST] รอบบิลด่วน',         savedAt, 'สาย 3: 3, สาย 4: 2',          'Shopee: 2, Lazada: 1, TikTok: 1'],
    [todayStr, 8, 4,  0,  4,  '16:15', 'Aew', '[TEST] รอบสุดท้าย',         savedAt, 'สาย 2: 2, สาย 5: 2',          '']
  ];

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, sampleRows.length, 1).setNumberFormat('@');
  sheet.getRange(startRow, 6, sampleRows.length, 1).setNumberFormat('@');
  sheet.getRange(startRow, 9, sampleRows.length, 1).setNumberFormat('@');
  sheet.getRange(startRow, 1, sampleRows.length, 11).setValues(sampleRows);

  Logger.log('✅ เพิ่มข้อมูลตัวอย่างสำเร็จ ' + sampleRows.length + ' แถว (เมื่อวาน ' + yestStr + ' 5 รอบ, วันนี้ ' + todayStr + ' 8 รอบ)');
  return { success: true, added: sampleRows.length, today: todayStr, yesterday: yestStr };
}

function clearTestBillRounds() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BILL_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return { deleted: 0 };

  const data = sheet.getDataRange().getValues();
  let deleted = 0;
  // ลบจากล่างขึ้นบนเพื่อไม่ให้ index แถวเลื่อน
  for (let i = data.length - 1; i >= 1; i--) {
    const note = String(data[i][7] || '');
    if (note.includes('[TEST]')) {
      sheet.deleteRow(i + 1);
      deleted++;
    }
  }
  Logger.log('🧹 ลบข้อมูลทดสอบ [TEST] ออกแล้ว ' + deleted + ' แถว');
  return { success: true, deleted };
}


// ============================================================
// 📦 ระบบเบิก-จ่ายวัสดุสิ้นเปลือง & นับสต็อกรายสัปดาห์ (Consumables Module)
// ใช้แทนหน้า Stock เดิม เชื่อมต่อไฟล์ฐานข้อมูลวัสดุสิ้นเปลือง
// ============================================================
const CONS_SPREADSHEET_ID       = '1PMn_WzqdoHcL6Ewnply7uP_Oqsgad0b823DDT8AU3xw';
const CONS_REQ_SHEET_NAME       = 'ประวัติการเบิกจ่าย';
const CONS_DATA_SHEET_NAME      = 'Data';
const CONS_STOCK_HIST_NAME      = 'ประวัติการนับสต๊อค';
const CONS_LINE_ACCESS_TOKEN    = '0I/o+PEXRjItsUP4aZcOUL3AkWtlAW2VrJgZ7tA6yZK3MfqjJOXodgoL42uu8th33xnm2VW22Xoh2e2SMEi893u7jTcu9K8vbDXhzLJskzbTlSJvGoQXB7rJ/OTn/EC+VRv95VM9R44qDMuxo+JGKgdB04t89/1O/w1cDnyilFU=';
const CONS_LINE_GROUP_ID        = 'Cf7238e6ce83a6c79853d06c523354347';

function _consGetSpreadsheet() {
  if (CONS_SPREADSHEET_ID) {
    try {
      const ss = SpreadsheetApp.openById(CONS_SPREADSHEET_ID);
      if (ss) return ss;
    } catch (e) {
      Logger.log('cons openById error: ' + e.message);
    }
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function _consGetDataSheet(ss) {
  if (!ss) ss = _consGetSpreadsheet();
  if (!ss) return null;
  let sheet = ss.getSheetByName(CONS_DATA_SHEET_NAME);
  if (!sheet) {
    const sheets = ss.getSheets();
    sheet = sheets.find(s => s.getName().trim().toLowerCase() === CONS_DATA_SHEET_NAME.toLowerCase()) || sheets[0] || null;
  }
  return sheet;
}

function _consGetStockHistorySheet(ss) {
  if (!ss) ss = _consGetSpreadsheet();
  if (!ss) return null;
  let sheet = ss.getSheetByName(CONS_STOCK_HIST_NAME);
  if (!sheet) {
    const sheets = ss.getSheets();
    sheet = sheets.find(s => {
      const n = s.getName().trim().toLowerCase();
      return n === CONS_STOCK_HIST_NAME.toLowerCase() || n === 'ประวัติการนับสต็อก' || n.includes('นับสต๊อค') || n.includes('นับสต็อก');
    }) || null;
  }
  if (!sheet) {
    sheet = ss.insertSheet(CONS_STOCK_HIST_NAME);
    sheet.appendRow([
      'ลำดับ', 'วัน-เวลาที่นับ', 'ผู้ตรวจนับ', 'รหัสสินค้า SKU',
      'ชื่อสินค้า', 'หมวดหมู่', 'ยอดที่นับได้ (คงเหลือจริง)', 'หน่วย', 'สัปดาห์/รอบที่นับ'
    ]);
  }
  return sheet;
}

function _consFormatDriveImg(url) {
  if (!url) return '';
  const str = String(url).trim();
  if (!str) return '';
  let id = '';
  const mD = str.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (mD) id = mD[1];
  else if (str.indexOf('id=') !== -1) {
    const mId = str.match(/id=([a-zA-Z0-9_-]+)/);
    if (mId) id = mId[1];
  }
  return id ? ('https://lh3.googleusercontent.com/d/' + id) : str;
}

function _consParseDate(dateInput) {
  if (!dateInput) return null;
  if (dateInput instanceof Date) {
    if (isNaN(dateInput.getTime())) return null;
    const y = dateInput.getFullYear();
    if (y > 2400) {
      const fixed = new Date(dateInput.getTime());
      fixed.setFullYear(y - 543);
      return fixed;
    }
    return dateInput;
  }
  const str = String(dateInput).trim().replace(/,/g, ' ').replace(/\s+/g, ' ');
  if (!str || str === '-') return null;
  const dmy = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
  if (dmy) {
    let yr = parseInt(dmy[3], 10);
    if (yr < 100) yr += 2000;
    if (yr > 2400) yr -= 543;
    return new Date(yr, parseInt(dmy[2], 10) - 1, parseInt(dmy[1], 10), dmy[4] ? parseInt(dmy[4], 10) : 0, dmy[5] ? parseInt(dmy[5], 10) : 0, dmy[6] ? parseInt(dmy[6], 10) : 0);
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    if (parsed.getFullYear() > 2400) parsed.setFullYear(parsed.getFullYear() - 543);
    return parsed;
  }
  return null;
}

function _consPushLine(text) {
  if (!CONS_LINE_ACCESS_TOKEN || !CONS_LINE_GROUP_ID) return;
  try {
    UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post',
      headers: {
        'Content-Type': 'application/json',
        'Authorization': 'Bearer ' + CONS_LINE_ACCESS_TOKEN
      },
      payload: JSON.stringify({
        to: CONS_LINE_GROUP_ID,
        messages: [{ type: 'text', text: text }]
      }),
      muteHttpExceptions: true
    });
  } catch (err) {
    Logger.log('CONS LINE Push Error: ' + err.message);
  }
}

function getMaterialData() {
  const ss = _consGetSpreadsheet();
  const sheet = _consGetDataSheet(ss);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const lastCol = Math.max(6, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
  const items = [];

  for (let j = 0; j < values.length; j++) {
    const sku = values[j][0] != null ? String(values[j][0]).trim() : '';
    const name = values[j][1] != null ? String(values[j][1]).trim() : '';
    const unit = values[j][2] != null ? String(values[j][2]).trim() : 'ชิ้น';
    const category = values[j][3] != null ? String(values[j][3]).trim() : 'ทั่วไป';
    let rawImg = '';
    if (values[j][5] != null && String(values[j][5]).trim() !== '') rawImg = String(values[j][5]).trim();
    else if (values[j][4] != null && String(values[j][4]).includes('drive.google.com')) rawImg = String(values[j][4]).trim();

    if (sku || name) {
      items.push({ sku, name, unit: unit || 'ชิ้น', category: category || 'ทั่วไป', imageUrl: _consFormatDriveImg(rawImg) });
    }
  }
  return items;
}

function getRequisitionHistory(limit) {
  const ss = _consGetSpreadsheet();
  const sheet = ss ? ss.getSheetByName(CONS_REQ_SHEET_NAME) : null;
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const lastRow = sheet.getLastRow();
  const maxRows = limit || 2000;
  const startRow = Math.max(2, lastRow - maxRows + 1);
  const numRows = lastRow - startRow + 1;
  const values = sheet.getRange(startRow, 1, numRows, 8).getValues();
  const disp = sheet.getRange(startRow, 1, numRows, 1).getDisplayValues();
  const history = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const ts = row[0];
    const dateStr = ts instanceof Date
      ? Utilities.formatDate(ts, 'Asia/Bangkok', 'dd/MM/yyyy, HH:mm:ss')
      : String(disp[i][0] || ts || '-');
    const d = _consParseDate(ts instanceof Date ? ts : dateStr);
    history.push({
      timestamp: dateStr,
      rawTime: d ? d.getTime() : 0,
      empId: String(row[1] || '-'),
      category: String(row[2] || '-'),
      sku: String(row[3] || '-'),
      itemName: String(row[4] || '-'),
      qty: Number(row[5]) || 0,
      unit: String(row[6] || '-'),
      remarks: String(row[7] || '-')
    });
  }

  history.sort((a, b) => (b.rawTime || 0) - (a.rawTime || 0));
  return history;
}

function recordBatchTransactions(batchData) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = _consGetSpreadsheet();
    let sheet = ss.getSheetByName(CONS_REQ_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(CONS_REQ_SHEET_NAME);
      sheet.appendRow([
        'Timestamp (เวลาบันทึก)', 'Employee ID / Name (รหัส/ชื่อผู้เบิก)',
        'Category (หมวดหมู่)', 'SKU Code (รหัสสินค้า)',
        'Item Name (ชื่อสินค้า)', 'Quantity (จำนวน)', 'Unit (หน่วย)', 'Remarks (หมายเหตุ)'
      ]);
    }

    const items = (batchData && batchData.items) ? batchData.items : [];
    if (!items.length) return { status: 'error', message: 'ไม่พบรายการสินค้าที่จะบันทึก' };

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy, HH:mm:ss');
    const empId = String((batchData && batchData.empId) || 'พนักงาน').trim();
    const rowsToAppend = [];
    let totalQty = 0;
    let itemsText = '';

    items.forEach((item, idx) => {
      const qty = Number(item.qty) || 0;
      totalQty += qty;
      const unit = item.unit || '-';
      const rem = item.remarks || '-';
      rowsToAppend.push([
        timestamp, empId, item.category || '-', item.sku || '-',
        item.itemName || '-', qty, unit, rem
      ]);
      itemsText += `${idx + 1}. [${item.sku || '-'}] ${item.itemName || '-'} = ${qty} ${unit !== '-' ? unit : ''}${rem !== '-' ? ` (${rem})` : ''}\n`;
    });

    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToAppend.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 1, rowsToAppend.length, 8).setValues(rowsToAppend);

    const msg =
      `📦 แจ้งเตือนการเบิกวัสดุสิ้นเปลือง!\n` +
      `━━━━━━━━━━━━━━━━━━━━\n` +
      `👤 ผู้ขอเบิก: ${empId}\n` +
      `📅 เวลา: ${timestamp}\n` +
      `📊 สรุปยอด: ${items.length} รายการ (รวม ${totalQty.toLocaleString()} ชิ้น)\n` +
      `━━━━━━━━━━━━━━━━━━━━\n` +
      `${itemsText}` +
      `━━━━━━━━━━━━━━━━━━━━\n` +
      `✅ บันทึกลง Google Sheets เรียบร้อยแล้ว`;
    _consPushLine(msg);

    return { status: 'success', message: `บันทึกรายการเบิก ${rowsToAppend.length} รายการเรียบร้อยแล้ว`, count: rowsToAppend.length };
  } catch (err) {
    return { status: 'error', message: 'บันทึกไม่สำเร็จ: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function getStockCountingData() {
  const ss = _consGetSpreadsheet();
  if (!ss) return { items: [] };
  const dataSheet = _consGetDataSheet(ss);
  if (!dataSheet || dataSheet.getLastRow() <= 1) return { items: [] };

  const lastCol = Math.max(6, dataSheet.getLastColumn());
  const values = dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, lastCol).getValues();

  const latestStockMap = {};
  const histSheet = _consGetStockHistorySheet(ss);
  if (histSheet && histSheet.getLastRow() > 1) {
    const hRows = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 9).getValues();
    const hDisp = histSheet.getRange(2, 2, histSheet.getLastRow() - 1, 1).getDisplayValues();
    for (let h = 0; h < hRows.length; h++) {
      const hSku = hRows[h][3] ? String(hRows[h][3]).trim().toLowerCase() : '';
      if (!hSku) continue;
      latestStockMap[hSku] = {
        counted: (hRows[h][6] !== '' && !isNaN(hRows[h][6])) ? Number(hRows[h][6]) : 0,
        dateStr: String(hDisp[h][0] || hRows[h][1] || '-'),
        countedBy: String(hRows[h][2] || '-')
      };
    }
  }

  const items = [];
  for (let i = 0; i < values.length; i++) {
    const sku = values[i][0] != null ? String(values[i][0]).trim() : '';
    const name = values[i][1] != null ? String(values[i][1]).trim() : '';
    const unit = values[i][2] != null ? String(values[i][2]).trim() : 'ชิ้น';
    const category = values[i][3] != null ? String(values[i][3]).trim() : 'ทั่วไป';
    let rawImg = '';
    if (values[i][5] != null && String(values[i][5]).trim() !== '') rawImg = String(values[i][5]).trim();
    else if (values[i][4] != null && String(values[i][4]).includes('drive.google.com')) rawImg = String(values[i][4]).trim();

    if (sku || name) {
      const info = latestStockMap[sku.toLowerCase()] || { counted: 0, dateStr: '-', countedBy: '-' };
      items.push({
        id: i + 1,
        sku,
        name,
        unit: unit || 'ชิ้น',
        category: category || 'ทั่วไป',
        imageUrl: _consFormatDriveImg(rawImg),
        lastCounted: info.counted,
        lastDateStr: info.dateStr,
        lastCountedBy: info.countedBy
      });
    }
  }
  return { items };
}

function getStockCountingHistory(limit) {
  const ss = _consGetSpreadsheet();
  const sheet = _consGetStockHistorySheet(ss);
  if (!sheet || sheet.getLastRow() <= 1) return [];

  const lastRow = sheet.getLastRow();
  const maxRows = limit || 2000;
  const startRow = Math.max(2, lastRow - maxRows + 1);
  const numRows = lastRow - startRow + 1;
  const values = sheet.getRange(startRow, 1, numRows, 9).getValues();
  const disp = sheet.getRange(startRow, 2, numRows, 1).getDisplayValues();
  const history = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const ts = row[1];
    const dateStr = ts instanceof Date
      ? Utilities.formatDate(ts, 'Asia/Bangkok', 'dd/MM/yyyy, HH:mm:ss')
      : String(disp[i][0] || ts || '-');
    const d = _consParseDate(ts instanceof Date ? ts : dateStr);
    history.push({
      seq: row[0] || (i + 1),
      timestamp: dateStr,
      rawTime: d ? d.getTime() : 0,
      countedBy: String(row[2] || '-'),
      sku: String(row[3] || '-'),
      name: String(row[4] || '-'),
      category: String(row[5] || '-'),
      counted: (row[6] !== '' && !isNaN(row[6])) ? Number(row[6]) : 0,
      unit: String(row[7] || 'ชิ้น'),
      weekCycle: String(row[8] || '-')
    });
  }

  history.sort((a, b) => (b.rawTime || 0) - (a.rawTime || 0));
  return history;
}

function recordBatchStockCounting(stockPayload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = _consGetSpreadsheet();
    const sheet = _consGetStockHistorySheet(ss);
    if (!sheet) return { status: 'error', message: 'ไม่สามารถเข้าถึงชีท ประวัติการนับสต๊อค ได้' };

    const items = (stockPayload && stockPayload.items) ? stockPayload.items : [];
    if (!items.length) return { status: 'error', message: 'กรุณาระบุยอดตรวจนับอย่างน้อย 1 รายการ' };

    const now = new Date();
    const timestamp = Utilities.formatDate(now, 'Asia/Bangkok', 'dd/MM/yyyy, HH:mm:ss');
    const firstDay = new Date(now.getFullYear(), 0, 1);
    const weekNumber = Math.ceil((((now - firstDay) / 86400000) + firstDay.getDay() + 1) / 7);
    const weekCycleStr = `W${weekNumber}/${now.getFullYear()}`;
    const countedBy = String((stockPayload && stockPayload.countedBy) || 'ไม่ระบุผู้ตรวจนับ').trim();

    const startRow = sheet.getLastRow() + 1;
    const startSeq = Math.max(1, sheet.getLastRow());
    const rowsToAppend = [];
    let totalUnits = 0;
    let itemsText = '';

    items.forEach((it, idx) => {
      const cnt = Number(it.counted) || 0;
      totalUnits += cnt;
      const unit = String(it.unit || 'ชิ้น');
      rowsToAppend.push([
        startSeq + idx, timestamp, countedBy, String(it.sku || '-'),
        String(it.name || '-'), String(it.category || '-'), cnt, unit, weekCycleStr
      ]);
      itemsText += `${idx + 1}. [${it.sku || '-'}] ${it.name || '-'} = ${cnt.toLocaleString()} ${unit}\n`;
    });

    sheet.getRange(startRow, 2, rowsToAppend.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 1, rowsToAppend.length, 9).setValues(rowsToAppend);

    const msg =
      `📊 [รายงานตรวจนับสต็อกประจำสัปดาห์]\n` +
      `━━━━━━━━━━━━━━━━━━━━\n` +
      `👤 ผู้ตรวจนับ: ${countedBy}\n` +
      `📅 รอบสัปดาห์: ${weekCycleStr} (${timestamp})\n` +
      `📦 รายการที่นับ: ${items.length} รายการ (รวม ${totalUnits.toLocaleString()} ชิ้น)\n` +
      `━━━━━━━━━━━━━━━━━━━━\n` +
      `${itemsText}` +
      `━━━━━━━━━━━━━━━━━━━━\n` +
      `✅ บันทึกลงชีท 'ประวัติการนับสต๊อค' เรียบร้อยแล้ว`;
    _consPushLine(msg);

    return { status: 'success', message: `บันทึกการตรวจนับสต็อก ${rowsToAppend.length} รายการเรียบร้อยแล้ว`, count: rowsToAppend.length };
  } catch (err) {
    return { status: 'error', message: 'บันทึกไม่สำเร็จ: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}