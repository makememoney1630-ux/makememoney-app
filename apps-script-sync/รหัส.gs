const CONFIG = {
  SPREADSHEET_ID: '1h2vVK4_41L6ElRkbqUYEdMqJed_T4dvFR26AnijwL4c',
  HEADER_ROW: 4,
  DATA_START_ROW: 5,
  SHEETS: {
    sales: 'รายรับรายวัน',
    purchases: 'ซื้อวัตถุดิบ',
    expenses: 'รายจ่ายอื่น',
    stock: 'ตรวจนับสต็อก',
    inventory: 'ทะเบียนวัตถุดิบ',
    categories: 'หมวดหมู่วัตถุดิบ'
  }
};


function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MakeMeMoney')
    .setFaviconUrl('https://raw.githubusercontent.com/makememoney1630-ux/makememoney-app/main/MakeMeMoney.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function db() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  if (ss.getSpreadsheetTimeZone() !== 'Asia/Bangkok') {
    ss.setSpreadsheetTimeZone('Asia/Bangkok');
  }

  return ss;
}

function sheet(key) {
  const name = CONFIG.SHEETS[key];
  if (!name) throw new Error('ไม่รู้จักประเภทข้อมูล: ' + key);

  const sh = db().getSheetByName(name);
  if (!sh) throw new Error('ไม่พบชีต: ' + name);
  return sh;
}

function checkHeaders(key, expected) {
  const sh = sheet(key);
  const actual = sh.getRange(
    CONFIG.HEADER_ROW, 1, 1, expected.length
  ).getDisplayValues()[0].map(x => String(x).trim());

  expected.forEach((h, i) => {
    if (actual[i] !== h) {
      throw new Error(
        'หัวคอลัมน์ชีต ' + sh.getName() +
        ' คอลัมน์ ' + (i + 1) +
        ' ไม่ตรงกัน: คาดว่า "' + h +
        '" แต่พบ "' + actual[i] + '"'
      );
    }
  });
  return sh;
}



// คัดลอกเฉพาะสูตรจากแถวก่อนหน้าไปยังแถวที่เพิ่มใหม่ โดยไม่แตะค่าหรือรูปแบบอื่น
function copyFormulaColumnsToNewRows_(sh, dataStartRow, targetStartRow, rowCount, columns) {
  if (rowCount <= 0) return;
  columns.forEach(column => {
    let sourceRow = 0;
    let sourceFormula = '';
    for (let row = targetStartRow - 1; row >= dataStartRow; row--) {
      const formula = sh.getRange(row, column).getFormula();
      if (!formula) continue;
      if (/^=\s*(ARRAYFORMULA|ARRAY_CONSTRAIN)\s*\(/i.test(formula)) return;
      sourceRow = row;
      sourceFormula = formula;
      break;
    }
    if (!sourceRow || !sourceFormula) return;
    for (let offset = 0; offset < rowCount; offset++) {
      const target = sh.getRange(targetStartRow + offset, column);
      if (target.getFormula()) continue;
      sh.getRange(sourceRow, column).copyTo(
        target, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false
      );
    }
  });
}

function appendRecord(key, headers, values) {
  const sh = checkHeaders(key, headers);

  if (!Array.isArray(values) || values.length !== headers.length) {
    throw new Error('จำนวนข้อมูลไม่ตรงกับจำนวนคอลัมน์');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const startRow = CONFIG.DATA_START_ROW;
    const maxRows = sh.getMaxRows();
    const rowCount = maxRows - startRow + 1;
    const columnCount = headers.length;

    // อ่านข้อมูลและสูตรทั้งหมด
    const range = sh.getRange(
      startRow,
      1,
      rowCount,
      columnCount
    );

    const rows = range.getValues();
    const formulas = range.getFormulas();

    let targetRow = null;

    // ค้นหาแถวว่างแรกจากบนลงล่าง
    for (let r = 0; r < rowCount; r++) {
      let hasData = false;

      for (let c = 0; c < columnCount; c++) {
        // ไม่นับเซลล์ที่มีสูตร
        if (formulas[r][c]) continue;

        const value = rows[r][c];

        if (
          value !== '' &&
          value !== null &&
          String(value).trim() !== ''
        ) {
          hasData = true;
          break;
        }
      }

      // พบแถวที่ยังไม่มีข้อมูลจริง
      if (!hasData) {
        targetRow = startRow + r;
        break;
      }
    }

    // ถ้าไม่มีแถวว่าง ให้เพิ่มแถวใหม่ท้ายชีต
    if (targetRow === null) {
      sh.insertRowAfter(maxRows);
      targetRow = maxRows + 1;
      copyFormulaColumnsToNewRows_(sh, startRow, targetRow, 1,
        Array.from({ length: columnCount }, (_, i) => i + 1));
    }

    // เขียนข้อมูลโดยรักษาสูตรเดิม
    const targetFormulas = sh.getRange(
      targetRow,
      1,
      1,
      columnCount
    ).getFormulas()[0];

    for (let c = 0; c < columnCount; c++) {
      if (!targetFormulas[c]) {
        sh.getRange(targetRow, c + 1).setValue(values[c]);
      }
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      row: targetRow,
      sheet: sh.getName()
    };

  } finally {
    lock.releaseLock();
  }
}




function inspectSalesRows() {
  const sh = db().getSheetByName('รายรับรายวัน');

  const startRow = 510;
  const rowCount = 7;
  const range = sh.getRange(startRow, 1, rowCount, 4);

  const values = range.getDisplayValues();
  const formulas = range.getFormulas();

  for (let i = 0; i < rowCount; i++) {
    Logger.log(
      'แถว ' + (startRow + i) +
      ' | ข้อมูล: ' + JSON.stringify(values[i]) +
      ' | สูตร: ' + JSON.stringify(formulas[i])
    );
  }
}










function parseDate(value) {
  const m = String(value || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('กรุณาระบุวันที่ให้ถูกต้อง');
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (d.getFullYear() !== Number(m[1]) ||
      d.getMonth() !== Number(m[2]) - 1 ||
      d.getDate() !== Number(m[3])) {
    throw new Error('วันที่ไม่มีอยู่จริง');
  }
  return d;
}


function amount(value, label, allowZero) {
  if (
    value === null ||
    value === undefined ||
    String(value).trim() === ''
  ) {
    throw new Error('กรุณากรอก' + label);
  }

  const n = Number(value);

  if (
    !Number.isFinite(n) ||
    n < 0 ||
    (!allowZero && n === 0)
  ) {
    throw new Error(label + ' ไม่ถูกต้อง');
  }

  return n;
}

function getInitData() {
  // อ่านทะเบียนวัตถุดิบ
  const sh = checkHeaders('inventory', [
    'รหัส',
    'ชื่อวัตถุดิบ',
    'หน่วยหลัก',
    'ต้นทุนอ้างอิง/หน่วย (บาท)',
    'ขั้นต่ำแจ้งเตือน',
    'หมายเหตุ',
    'หมวดหมู่'
  ]);

  const last = sh.getLastRow();
  const startRow = CONFIG.DATA_START_ROW;

  const rows = last >= startRow
    ? sh.getRange(
        startRow,
        1,
        last - startRow + 1,
        7
      ).getValues()
    : [];

  const inventory = rows
    .filter(r => r[0] && r[1])
    .map(r => ({
      code: String(r[0]).trim(),
      name: String(r[1]).trim(),
      unit: String(r[2] || ''),
      cost: Number(r[3]) || 0,
      minimum: Number(r[4]) || 0,
      note: String(r[5] || ''),
      category: String(r[6] || '').trim()
    }));

  // อ่านทะเบียนหมวดหมู่วัตถุดิบ
  const categorySheet = checkHeaders('categories', [
    'รหัสหมวดหมู่',
    'ชื่อหมวดหมู่',
    'สถานะ',
    'หมายเหตุ'
  ]);

  const categoryLast = categorySheet.getLastRow();

  const categoryRows = categoryLast >= startRow
    ? categorySheet.getRange(
        startRow,
        1,
        categoryLast - startRow + 1,
        4
      ).getValues()
    : [];

  const categories = categoryRows
    .filter(r => r[0] && r[1])
    .map(r => ({
      code: String(r[0]).trim(),
      name: String(r[1]).trim(),
      status: String(r[2] || '').trim(),
      note: String(r[3] || '').trim()
    }));

  return {
    inventory: inventory,
    categories: categories
  };
}



function saveSales(data) {
  if (!data) {
    throw new Error('ไม่พบข้อมูลรายรับ');
  }

  const date = parseDate(data.date);
  const salesAmount = amount(data.amount, 'ยอดขาย', true);
  const note = String(data.note || '').trim();

  const result = appendRecord('sales', [
    'วันที่',
    'ยอดขายหน้าร้าน',
    'รายรับรวม',
    'หมายเหตุ'
  ], [
    date,
    salesAmount,
    salesAmount,
    note
  ]);

  return 'บันทึกรายรับสำเร็จ แถว ' + result.row;
}






function savePurchase(data) {
  if (!data) throw new Error('ไม่พบข้อมูลการซื้อ');

  const item = findInventory(data.material);
  if (!item) throw new Error('ไม่พบวัตถุดิบในทะเบียน');

  const qty = amount(data.quantity, 'จำนวนซื้อ', false);
  const price = amount(data.price, 'ราคาต่อหน่วย', true);

  // ปัดเศษยอดซื้อรวมให้เหลือทศนิยม 2 ตำแหน่ง
  const total = Math.round(
    (qty * price + Number.EPSILON) * 100
  ) / 100;

  const result = appendRecord('purchases', [
    'วันที่', 'วัตถุดิบ', 'จำนวนซื้อ', 'หน่วย',
    'ราคาต่อหน่วย', 'ยอดซื้อรวม', 'ร้านค้า/ผู้ขาย',
    'หมายเหตุ', 'เวลาบันทึก'
  ], [
    parseDate(data.date),
    item.name,
    qty,
    item.unit,
    price,
    total,
    String(data.vendor || ''),
    String(data.note || ''),
    new Date()
  ]);

  return 'บันทึกการซื้อสำเร็จ แถว ' + result.row;
}



function savePurchaseBatch(data) {
  if (!data || !Array.isArray(data.items) || data.items.length === 0) {
    throw new Error('กรุณาเพิ่มรายการวัตถุดิบอย่างน้อย 1 รายการ');
  }

  const date = parseDate(data.date);

  // ตรวจสอบข้อมูลทุกรายการก่อนเริ่มบันทึก
  const preparedItems = data.items.map((row, index) => {
    const item = findInventory(row.material);

    if (!item) {
      throw new Error('รายการที่ ' + (index + 1) + ': ไม่พบวัตถุดิบในทะเบียน');
    }

    const qty = amount(row.quantity, 'จำนวนซื้อ รายการที่ ' + (index + 1), false);
    const price = amount(row.price, 'ราคาต่อหน่วย รายการที่ ' + (index + 1), true);

    const total = Math.round(
      (qty * price + Number.EPSILON) * 100
    ) / 100;

    return {
      name: item.name,
      unit: item.unit,
      quantity: qty,
      price: price,
      total: total,
      vendor: String(row.vendor || '').trim(),
      note: String(row.note || '').trim()
    };
  });

  const headers = [
    'วันที่', 'วัตถุดิบ', 'จำนวนซื้อ', 'หน่วย',
    'ราคาต่อหน่วย', 'ยอดซื้อรวม', 'ร้านค้า/ผู้ขาย',
    'หมายเหตุ', 'เวลาบันทึก'
  ];

  // เขียนข้อมูลทั้งชุดในครั้งเดียว
  const batchTimestamp = new Date();
  const values = preparedItems.map(item => [
    date, item.name, item.quantity, item.unit,
    item.price, item.total, item.vendor, item.note, batchTimestamp
  ]);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = checkHeaders('purchases', headers);
    const startRow = CONFIG.DATA_START_ROW;
    const maxRows = sh.getMaxRows();
    const rowCount = maxRows - startRow + 1;
    let existingValues = [];
    let existingFormulas = [];

    if (rowCount > 0) {
      const existingRange = sh.getRange(startRow, 1, rowCount, headers.length);
      existingValues = existingRange.getValues();
      existingFormulas = existingRange.getFormulas();
    }

    // หาแถวว่างต่อเนื่องให้พอทั้งชุด โดยไม่นับเซลล์ที่มีสูตรเป็นข้อมูล
    let targetRow = null;
    let emptyRun = 0;
    for (let r = 0; r < rowCount; r++) {
      const hasData = existingValues[r].some((value, c) => {
        if (existingFormulas[r][c]) return false;
        return value !== '' && value !== null && String(value).trim() !== '';
      });
      emptyRun = hasData ? 0 : emptyRun + 1;
      if (emptyRun >= values.length) {
        targetRow = startRow + r - values.length + 1;
        break;
      }
    }

    if (targetRow === null) {
      sh.insertRowsAfter(maxRows, values.length);
      targetRow = maxRows + 1;
      copyFormulaColumnsToNewRows_(sh, startRow, targetRow, values.length,
        Array.from({ length: headers.length }, (_, i) => i + 1));
    }

    // อ่านสูตรจริงของช่วงเป้าหมายอีกครั้ง รวมถึงสูตรที่คัดลอกลงแถวใหม่
    const targetFormulas = sh.getRange(
      targetRow, 1, values.length, headers.length
    ).getFormulas();

    // เขียนเฉพาะเซลล์ที่ไม่มีสูตร
    for (let c = 0; c < headers.length; c++) {
      const hasFormula = targetFormulas.some(row => Boolean(row[c]));
      if (!hasFormula) {
        sh.getRange(targetRow, c + 1, values.length, 1)
          .setValues(values.map(row => [row[c]]));
      } else {
        values.forEach((row, r) => {
          if (!targetFormulas[r][c]) {
            sh.getRange(targetRow + r, c + 1).setValue(row[c]);
          }
        });
      }
    }

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  return 'บันทึกการซื้อสำเร็จ ' + values.length + ' รายการ';
}



function saveExpense(data) {
  if (!data) {
    throw new Error('ไม่พบข้อมูลรายจ่าย');
  }

  const date = parseDate(data.date);
  const category = String(data.category || '').trim();
  const detail = String(data.detail || '').trim();
  const expenseAmount = amount(data.amount, 'จำนวนเงิน', true);
  const method = String(data.method || '').trim();
  const note = String(data.note || '').trim();

  if (!category) {
    throw new Error('กรุณาเลือกหมวดหมู่รายจ่าย');
  }

  const result = appendRecord('expenses', [
    'วันที่', 'หมวดหมู่', 'รายละเอียด',
    'จำนวนเงิน', 'วิธีจ่าย', 'หมายเหตุ'
  ], [
    date,
    category,
    detail,
    expenseAmount,
    method,
    note
  ]);

  return 'บันทึกรายจ่ายสำเร็จ แถว ' + result.row;
}



function saveStock(data) {
  if (!data) throw new Error('ไม่พบข้อมูลตรวจสต็อก');

  const item = findInventory(data.material);
  if (!item) throw new Error('ไม่พบวัตถุดิบในทะเบียน');

  const date = parseDate(data.date);
  const now = new Date();
  const remaining = amount(data.remaining, 'ยอดคงเหลือ', true);

  const headers = [
    'วันที่ตรวจนับ',
    'วัตถุดิบ',
    'ยอดยกมา',
    'ซื้อเข้าระหว่างรอบ',
    'คงเหลือจริง',
    'ใช้ไป/ส่วนต่าง',
    'หน่วย',
    'ต้นทุนอ้างอิง/หน่วย',
    'ต้นทุนใช้ไป',
    'สถานะ',
    'เวลาบันทึก'
  ];

  const sh = checkHeaders('stock', headers);
  const last = sh.getLastRow();

  const currentKey = stockEventKey(date, now);

  const targetDay = Utilities.formatDate(
    date,
    Session.getScriptTimeZone(),
    'yyyyMMdd'
  );

  let opening = 0;
  let previousKey = null;
  let previousRow = -1;
  let hasLaterRecord = false;
  let hasSameDayRecord = false;

  if (last >= CONFIG.DATA_START_ROW) {
    const rows = sh.getRange(
      CONFIG.DATA_START_ROW,
      1,
      last - CONFIG.DATA_START_ROW + 1,
      11
    ).getValues();

    rows.forEach((r, i) => {
      const d = r[0];
      const name = String(r[1] || '').trim();
      const rowNumber = CONFIG.DATA_START_ROW + i;

      if (!(d instanceof Date) || name !== item.name) return;

      const recordDay = Utilities.formatDate(
        d,
        Session.getScriptTimeZone(),
        'yyyyMMdd'
      );

      // ตรวจว่ามีการตรวจนับวัตถุดิบนี้ในวันเดียวกันแล้วหรือไม่
      if (recordDay === targetDay) {
        hasSameDayRecord = true;
      }

      const key = stockEventKey(d, r[10]);

      // ตรวจว่ามีประวัติหลังวันที่กำลังจะตรวจนับหรือไม่
      if (key > currentKey) {
        hasLaterRecord = true;
        return;
      }

      // ค้นหาผลตรวจนับก่อนหน้าล่าสุด
      if (
        previousKey === null ||
        key > previousKey ||
        (key === previousKey && rowNumber > previousRow)
      ) {
        previousKey = key;
        previousRow = rowNumber;
        opening = Number(r[4]) || 0;
      }
    });
  }

  // ป้องกันการตรวจนับวัตถุดิบเดิมซ้ำในวันเดียวกัน
  if (hasSameDayRecord) {
    throw new Error(
      'วัตถุดิบรายการนี้มีการตรวจนับแล้วในวันนี้ ไม่สามารถตรวจนับซ้ำได้'
    );
  }

  // ป้องกันการตรวจนับย้อนหลังที่กระทบข้อมูลรอบถัดไป
  if (hasLaterRecord) {
    throw new Error(
      'ไม่สามารถตรวจนับย้อนหลังได้ เนื่องจากมีประวัติการตรวจนับที่ใหม่กว่าวันที่นี้'
    );
  }

  // ถ้าเป็นการตรวจนับครั้งแรก ให้ใช้ยอดยกมาที่ผู้ใช้กรอก
  if (previousKey === null) {
    opening = amount(data.opening, 'ยอดยกมา', true);
  }

  // รวมยอดซื้อระหว่างรอบ
  const purchases = getPurchasesBetween(
    item.name,
    previousKey,
    currentKey
  );

  const used = opening + purchases - remaining;

  if (used < 0) {
    throw new Error(
      'ยอดใช้ไปติดลบ กรุณาตรวจสอบยอดยกมา ยอดซื้อ และยอดคงเหลือ'
    );
  }

  const status =
    remaining <= item.minimum
      ? 'ต่ำกว่าขั้นต่ำ'
      : 'ปกติ';

  const result = appendRecord('stock', headers, [
    date,
    item.name,
    opening,
    purchases,
    remaining,
    used,
    item.unit,
    item.cost,
    used * item.cost,
    status,
    now
  ]);

  return 'บันทึกตรวจสต็อกสำเร็จ แถว ' + result.row;
}







function getPurchasesBetween(name, fromKey, toKey) {
  const sh = sheet('purchases');
  const last = sh.getLastRow();

  if (last < CONFIG.DATA_START_ROW) return 0;

  const rows = sh.getRange(
    CONFIG.DATA_START_ROW,
    1,
    last - CONFIG.DATA_START_ROW + 1,
    9
  ).getValues();

  const targetName = String(name || '').trim().toLowerCase();

  const fromDate = fromKey === null
    ? null
    : Number(String(fromKey).substring(0, 8));

  const toDate = Number(String(toKey).substring(0, 8));

  return rows.reduce((sum, r) => {
    const date = r[0];
    const material = String(r[1] || '').trim().toLowerCase();

    if (
      !(date instanceof Date) ||
      material !== targetName
    ) {
      return sum;
    }

    const purchaseDate = Number(
      Utilities.formatDate(
        date,
        Session.getScriptTimeZone(),
        'yyyyMMdd'
      )
    );

    const afterPrevious =
      fromDate === null || purchaseDate > fromDate;

    const beforeCurrent = purchaseDate <= toDate;

    if (afterPrevious && beforeCurrent) {
      return sum + (Number(r[2]) || 0);
    }

    return sum;
  }, 0);
}




function stockEventKey(dateValue, timeValue) {
  if (!(dateValue instanceof Date)) {
    throw new Error('ข้อมูลวันที่ไม่ถูกต้อง');
  }

  const day = new Date(
    dateValue.getFullYear(),
    dateValue.getMonth(),
    dateValue.getDate()
  ).getTime();

  let time = 0;

  if (timeValue instanceof Date) {
    time =
      timeValue.getHours() * 3600000 +
      timeValue.getMinutes() * 60000 +
      timeValue.getSeconds() * 1000 +
      timeValue.getMilliseconds();
  }

  return day + time;
}




function findInventory(codeOrName) {
  const target = String(codeOrName || '').trim().toLowerCase();

  return getInitData().inventory.find(
    x =>
      x.code.toLowerCase() === target ||
      x.name.toLowerCase() === target
  );
}



function getStockInfo(codeOrName, selectedDate) {
  const item = findInventory(codeOrName);

  if (!item) {
    throw new Error('ไม่พบวัตถุดิบในทะเบียน');
  }

  if (!selectedDate) {
    throw new Error('กรุณาระบุวันที่ตรวจนับ');
  }

  const headers = [
    'วันที่ตรวจนับ',
    'วัตถุดิบ',
    'ยอดยกมา',
    'ซื้อเข้าระหว่างรอบ',
    'คงเหลือจริง',
    'ใช้ไป/ส่วนต่าง',
    'หน่วย',
    'ต้นทุนอ้างอิง/หน่วย',
    'ต้นทุนใช้ไป',
    'สถานะ',
    'เวลาบันทึก'
  ];

  const sh = checkHeaders('stock', headers);
  const last = sh.getLastRow();

  const targetDate = parseDate(selectedDate);
  const targetDay = Number(
    Utilities.formatDate(
      targetDate,
      Session.getScriptTimeZone(),
      'yyyyMMdd'
    )
  );

  if (last < CONFIG.DATA_START_ROW) {
    return {
      isFirst: true,
      unit: item.unit
    };
  }

  const rows = sh.getRange(
    CONFIG.DATA_START_ROW,
    1,
    last - CONFIG.DATA_START_ROW + 1,
    11
  ).getValues();

  const targetName = item.name.trim().toLowerCase();

  let latest = null;
  let latestDay = null;
  let latestRow = -1;

  rows.forEach((r, i) => {
    const date = r[0];
    const name = String(r[1] || '').trim().toLowerCase();

    if (!(date instanceof Date) || name !== targetName) {
      return;
    }

    const day = Number(
      Utilities.formatDate(
        date,
        Session.getScriptTimeZone(),
        'yyyyMMdd'
      )
    );

    // ใช้เฉพาะผลตรวจนับก่อนวันที่เลือก
    if (day >= targetDay) return;

    const rowNumber = CONFIG.DATA_START_ROW + i;

    if (
      latestDay === null ||
      day > latestDay ||
      (day === latestDay && rowNumber > latestRow)
    ) {
      latest = r;
      latestDay = day;
      latestRow = rowNumber;
    }
  });

  if (!latest) {
    return {
      isFirst: true,
      unit: item.unit
    };
  }

  return {
    isFirst: false,
    lastDate: Utilities.formatDate(
      latest[0],
      Session.getScriptTimeZone(),
      'dd/MM/yyyy'
    ),
    lastRemaining: Number(latest[4]) || 0,
    unit: item.unit
  };
}






function saveInventory(data) {
  if (!data) {
    throw new Error('ไม่พบข้อมูลวัตถุดิบ');
  }

  const name = String(data.name || '').trim();
  const unit = String(data.unit || '').trim();
  const editCode = String(data.code || '').trim();
  const category = String(data.category || '').trim();

  if (!name || !unit) {
    throw new Error('กรุณากรอกชื่อและหน่วยวัตถุดิบ');
  }

  const costValue =
    data.cost === null || data.cost === undefined ||
    String(data.cost).trim() === ''
      ? 0
      : data.cost;

  const minimumValue =
    data.minimum === null || data.minimum === undefined ||
    String(data.minimum).trim() === ''
      ? 0
      : data.minimum;

  const cost = amount(costValue, 'ต้นทุน', true);
  const minimum = amount(minimumValue, 'ขั้นต่ำ', true);

  const headers = [
    'รหัส',
    'ชื่อวัตถุดิบ',
    'หน่วยหลัก',
    'ต้นทุนอ้างอิง/หน่วย (บาท)',
    'ขั้นต่ำแจ้งเตือน',
    'หมายเหตุ',
    'หมวดหมู่'
  ];

  const sh = checkHeaders('inventory', headers);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    // ตรวจสอบหมวดหมู่ที่เลือก
    if (category) {
      const categoryData = getInitData().categories;

      const selectedCategory = categoryData.find(
        item =>
          item.name === category &&
          item.status.toLowerCase() === 'active'
      );

      if (!selectedCategory) {
        throw new Error('ไม่พบหมวดหมู่ที่เลือก หรือหมวดหมู่นี้ไม่ได้เปิดใช้งาน');
      }
    }

    const last = sh.getLastRow();

    const rows = last >= CONFIG.DATA_START_ROW
      ? sh.getRange(
          CONFIG.DATA_START_ROW,
          1,
          last - CONFIG.DATA_START_ROW + 1,
          7
        ).getValues()
      : [];

    let rowNumber = 0;

    if (editCode) {
      const index = rows.findIndex(
        r => String(r[0] || '').trim() === editCode
      );

      if (index < 0) {
        throw new Error('ไม่พบรหัสวัตถุดิบ');
      }

      rowNumber = CONFIG.DATA_START_ROW + index;
    }

    const duplicateName = rows.some((r, i) => {
      const sameName =
        String(r[1] || '').trim().toLowerCase() ===
        name.toLowerCase();

      return sameName &&
        (!rowNumber || CONFIG.DATA_START_ROW + i !== rowNumber);
    });

    if (duplicateName) {
      throw new Error('มีชื่อวัตถุดิบนี้อยู่ในทะเบียนแล้ว');
    }

    const code = editCode || nextCode(rows);

    const duplicateCode = rows.some((r, i) => {
      return String(r[0] || '').trim() === code &&
        (!rowNumber || CONFIG.DATA_START_ROW + i !== rowNumber);
    });

    if (duplicateCode) {
      throw new Error('รหัสวัตถุดิบนี้มีอยู่แล้ว');
    }

    const values = [[
      code,
      name,
      unit,
      cost,
      minimum,
      String(data.note || '').trim(),
      category
    ]];

    if (rowNumber) {
      sh.getRange(rowNumber, 1, 1, 7).setValues(values);

    } else {
      const startRow = CONFIG.DATA_START_ROW;
      const maxRows = sh.getMaxRows();
      const rowCount = maxRows - startRow + 1;

      const existing = sh.getRange(
        startRow,
        1,
        rowCount,
        7
      ).getValues();

      let targetRow = null;

      for (let i = 0; i < existing.length; i++) {
        const hasData = existing[i].some(value =>
          value !== '' &&
          value !== null &&
          String(value).trim() !== ''
        );

        if (!hasData) {
          targetRow = startRow + i;
          break;
        }
      }

      if (targetRow === null) {
        sh.insertRowAfter(maxRows);
        targetRow = maxRows + 1;
      }

      sh.getRange(targetRow, 1, 1, 7).setValues(values);
    }

    SpreadsheetApp.flush();

    return 'บันทึกทะเบียนวัตถุดิบสำเร็จ (' + code + ')';

  } finally {
    lock.releaseLock();
  }
}



function deleteInventory(code) {
  const targetCode = String(code || '').trim();
  if (!targetCode) throw new Error('ไม่พบรหัสวัตถุดิบ');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const inventorySheet = checkHeaders('inventory', [
      'รหัส', 'ชื่อวัตถุดิบ', 'หน่วยหลัก',
      'ต้นทุนอ้างอิง/หน่วย (บาท)', 'ขั้นต่ำแจ้งเตือน', 'หมายเหตุ', 'หมวดหมู่'
    ]);
    const last = inventorySheet.getLastRow();
    if (last < CONFIG.DATA_START_ROW) throw new Error('ไม่พบวัตถุดิบนี้ในทะเบียน');

    const rows = inventorySheet.getRange(
      CONFIG.DATA_START_ROW, 1,
      last - CONFIG.DATA_START_ROW + 1, 7
    ).getValues();
    const index = rows.findIndex(row => String(row[0] || '').trim() === targetCode);
    if (index < 0) throw new Error('ไม่พบรหัสวัตถุดิบนี้');

    const materialName = String(rows[index][1] || '').trim().toLowerCase();

    // รักษาความสัมพันธ์ข้อมูล: ห้ามลบทะเบียนที่มีประวัติซื้อหรือประวัติตรวจสต๊อก
    const purchaseSheet = sheet('purchases');
    const purchaseLast = purchaseSheet.getLastRow();
    if (purchaseLast >= CONFIG.DATA_START_ROW) {
      const purchaseRows = purchaseSheet.getRange(
        CONFIG.DATA_START_ROW, 1,
        purchaseLast - CONFIG.DATA_START_ROW + 1, 9
      ).getValues();
      if (purchaseRows.some(row => String(row[1] || '').trim().toLowerCase() === materialName)) {
        throw new Error('ลบไม่ได้ เนื่องจากวัตถุดิบนี้มีประวัติซื้ออยู่ในระบบ กรุณาเก็บทะเบียนไว้เพื่อรักษาประวัติ');
      }
    }

    const stockSheet = sheet('stock');
    const stockLast = stockSheet.getLastRow();
    if (stockLast >= CONFIG.DATA_START_ROW) {
      const stockRows = stockSheet.getRange(
        CONFIG.DATA_START_ROW, 1,
        stockLast - CONFIG.DATA_START_ROW + 1, 11
      ).getValues();
      if (stockRows.some(row => String(row[1] || '').trim().toLowerCase() === materialName)) {
        throw new Error('ลบไม่ได้ เนื่องจากวัตถุดิบนี้มีประวัติตรวจสต๊อกอยู่ในระบบ กรุณาเก็บทะเบียนไว้เพื่อรักษาประวัติ');
      }
    }

    inventorySheet.getRange(CONFIG.DATA_START_ROW + index, 1, 1, 7).clearContent();
    SpreadsheetApp.flush();
    return 'ลบวัตถุดิบ ' + rows[index][1] + ' เรียบร้อยแล้ว';
  } finally {
    lock.releaseLock();
  }
}




function nextCode(rows) {
  const max = rows.reduce((m, r) => {
    const x = String(r[0] || '').match(/^I(\d+)$/);
    return x ? Math.max(m, Number(x[1])) : m;
  }, 0);
  return 'I' + String(max + 1).padStart(3, '0');
}

function testConnection() {
  const ss = db();
  const required = Object.entries(CONFIG.SHEETS);
  const result = required.map(([key, name]) => {
    const sh = ss.getSheetByName(name);
    return {
      key: key,
      name: name,
      found: Boolean(sh),
      lastRow: sh ? sh.getLastRow() : null
    };
  });
  Logger.log(JSON.stringify({
    spreadsheet: ss.getName(),
    id: ss.getId(),
    sheets: result
  }, null, 2));
  return result;
}



function diagnoseSalesRows() {
  const sh = sheet('sales');

  const result = sh.getRange('A5:D10').getFormulas();
  const values = sh.getRange('A5:D10').getDisplayValues();

  Logger.log('FORMULAS: ' + JSON.stringify(result));
  Logger.log('VALUES: ' + JSON.stringify(values));

  Logger.log('FORMULAS ROW 500-510: ' +
    JSON.stringify(sh.getRange('A500:D510').getFormulas()));

  Logger.log('VALUES ROW 500-510: ' +
    JSON.stringify(sh.getRange('A500:D510').getDisplayValues()));
}





function getDashboardData(selectedYear, selectedMonth) {
  const today = new Date();
  const currentYear = today.getFullYear();
  const currentMonth = today.getMonth() + 1;

  // ถ้าไม่ได้ส่งเดือนมา ให้ใช้เดือนปัจจุบัน
  const noSelection =
    (selectedYear === undefined || selectedYear === null || selectedYear === '') &&
    (selectedMonth === undefined || selectedMonth === null || selectedMonth === '');

  const year = noSelection ? currentYear : Number(selectedYear);
  const monthNumber = noSelection ? currentMonth : Number(selectedMonth);

  if (
    !Number.isInteger(year) ||
    year < 2000 ||
    year > 2100 ||
    !Number.isInteger(monthNumber) ||
    monthNumber < 1 ||
    monthNumber > 12
  ) {
    throw new Error('ปีหรือเดือนที่เลือกไม่ถูกต้อง');
  }

  const isCurrentMonth =
    year === currentYear && monthNumber === currentMonth;

  const month = monthNumber - 1;
  const start = new Date(year, month, 1);
  const end = new Date(year, month + 1, 1);
  const previousStart = new Date(year, month - 1, 1);
  const previousEnd = new Date(year, month, 1);

  function readRows(key, columnCount) {
    const sh = sheet(key);
    const last = sh.getLastRow();

    if (last < CONFIG.DATA_START_ROW) return [];

    return sh.getRange(
      CONFIG.DATA_START_ROW,
      1,
      last - CONFIG.DATA_START_ROW + 1,
      columnCount
    ).getValues();
  }

  function isInMonth(date) {
    return date instanceof Date &&
      date >= start &&
      date < end;
  }

  function isInPreviousMonth(date) {
    return date instanceof Date && date >= previousStart && date < previousEnd;
  }

  function isToday(date) {
    return date instanceof Date &&
      date.getFullYear() === currentYear &&
      date.getMonth() === today.getMonth() &&
      date.getDate() === today.getDate();
  }

  // รายรับ
  const sales = readRows('sales', 4)
    .filter(r => isInMonth(r[0]));

  const salesMonth = sales.reduce(
    (sum, r) => sum + (Number(r[2]) || 0), 0
  );

  const previousSalesMonth = readRows('sales', 4).filter(r => isInPreviousMonth(r[0])).reduce((sum, r) => sum + (Number(r[2]) || 0), 0);

  const salesToday = isCurrentMonth
    ? sales.filter(r => isToday(r[0]))
        .reduce((sum, r) => sum + (Number(r[2]) || 0), 0)
    : null;

  // ซื้อวัตถุดิบ
  const purchases = readRows('purchases', 9)
    .filter(r => isInMonth(r[0]));

  const purchaseMonth = purchases.reduce(
    (sum, r) => sum + (Number(r[5]) || 0), 0
  );

  // รายจ่ายอื่น
  const expenses = readRows('expenses', 6)
    .filter(r => isInMonth(r[0]));

  const expenseMonth = expenses.reduce(
    (sum, r) => sum + (Number(r[3]) || 0), 0
  );

  const previousExpenseMonth = readRows('expenses', 6).filter(r => isInPreviousMonth(r[0])).reduce((sum, r) => sum + (Number(r[3]) || 0), 0);
  const previousPurchaseMonth = readRows('purchases', 9).filter(r => isInPreviousMonth(r[0])).reduce((sum, r) => sum + (Number(r[5]) || 0), 0);

  const expenseToday = isCurrentMonth
    ? expenses.filter(r => isToday(r[0]))
        .reduce((sum, r) => sum + (Number(r[3]) || 0), 0)
    : null;

  // ต้นทุนวัตถุดิบที่ใช้ไป
  const stockAll = readRows('stock', 11);

  const stock = stockAll.filter(r => isInMonth(r[0]));

  const stockCostMonth = stock.reduce(
    (sum, r) => sum + (Number(r[8]) || 0), 0
  );

  const previousStockCostMonth = stockAll.filter(r => isInPreviousMonth(r[0])).reduce((sum, r) => sum + (Number(r[8]) || 0), 0);
  const previousGrossProfit = Math.round((previousSalesMonth - previousStockCostMonth - previousExpenseMonth + Number.EPSILON) * 100) / 100;
  const expenseTotalMonth = expenseMonth + purchaseMonth;
  const previousExpenseTotalMonth = previousExpenseMonth + previousPurchaseMonth;
  const daysInMonth = new Date(year, monthNumber, 0).getDate();
  const dailyTrend = Array.from({ length: daysInMonth }, (_, index) => {
    const dayDate = new Date(year, month, index + 1);
    const dayKey = Utilities.formatDate(dayDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const daySales = sales.filter(r => r[0] instanceof Date && Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') === dayKey).reduce((sum, r) => sum + (Number(r[2]) || 0), 0);
    const dayExpenseOther = expenses.filter(r => r[0] instanceof Date && Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') === dayKey).reduce((sum, r) => sum + (Number(r[3]) || 0), 0);
    const dayPurchases = purchases.filter(r => r[0] instanceof Date && Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') === dayKey).reduce((sum, r) => sum + (Number(r[5]) || 0), 0);
    const dayExpense = dayExpenseOther + dayPurchases;
    return { day: index + 1, sales: daySales, expense: dayExpense };
  });

  // Food Cost (%)
  const foodCostPct = salesMonth > 0
    ? Math.round((stockCostMonth / salesMonth) * 10000) / 100
    : null;

  // กำไรหลังหักต้นทุนวัตถุดิบและรายจ่ายอื่น
  const grossProfit = Math.round(
    (salesMonth - stockCostMonth - expenseMonth + Number.EPSILON) * 100
  ) / 100;

  // ข้อมูลสถานะปัจจุบัน แสดงเฉพาะเดือนปัจจุบัน
  let lowStock = [];
  let stockCountToday = null;
  let stockTotal = null;
  let stockStatus = null;
  let itemCount = null;
  let lastStockDate = null;
  stockAll.forEach(row => { if (row[0] instanceof Date && (!lastStockDate || row[0] > lastStockDate)) lastStockDate = row[0]; });
  lastStockDate = lastStockDate ? Utilities.formatDate(lastStockDate, Session.getScriptTimeZone(), 'dd/MM/yyyy') : '';

  {
    const inventory = getInitData().inventory;
    itemCount = inventory.length;

    // ตรวจสอบผลตรวจนับล่าสุดของวัตถุดิบแต่ละรายการ
    lowStock = inventory.map(item => {
      let latest = null;
      let latestKey = null;
      let latestRow = -1;

      stockAll.forEach((r, i) => {
        const date = r[0];
        const name = String(r[1] || '').trim().toLowerCase();

        if (
          !(date instanceof Date) ||
          name !== item.name.trim().toLowerCase()
        ) return;

        const key = stockEventKey(date, r[10]);

        if (
          latestKey === null ||
          key > latestKey ||
          (key === latestKey && i > latestRow)
        ) {
          latest = r;
          latestKey = key;
          latestRow = i;
        }
      });

      if (
        !latest ||
        item.minimum <= 0 ||
        Number(latest[4]) > item.minimum
      ) {
        return null;
      }

      return {
        name: item.name,
        remaining: Number(latest[4]) || 0,
        unit: item.unit,
        minimum: item.minimum
      };
    }).filter(Boolean);

    const todayStockNames = new Set(
      stockAll
        .filter(r => isToday(r[0]))
        .map(r => String(r[1] || '').trim().toLowerCase())
    );

    stockCountToday = inventory.filter(item =>
      todayStockNames.has(item.name.trim().toLowerCase())
    ).length;

    stockTotal = inventory.length;
    stockStatus = 'ยังไม่ตรวจนับ';

    if (stockTotal > 0 && stockCountToday === stockTotal) {
      stockStatus = 'ตรวจนับครบแล้ว';
    } else if (stockCountToday > 0) {
      stockStatus = 'ตรวจนับแล้วบางส่วน';
    }
  }

  return {
    year: year,
    monthNumber: monthNumber,
    month: Utilities.formatDate(
      start,
      Session.getScriptTimeZone(),
      'MMMM yyyy'
    ),
    isCurrentMonth: isCurrentMonth,
    salesToday,
    salesMonth,
    previousSalesMonth,
    expenseToday,
    expenseMonth,
    previousExpenseMonth,
    expenseTotalMonth,
    previousExpenseTotalMonth,
    previousGrossProfit,
    dailyTrend,
    lastStockDate,
    purchaseMonth,
    stockCostMonth,
    foodCostPct,
    grossProfit,
    lowStock,
    stockCountToday,
    stockTotal,
    stockStatus,
    itemCount
  };
}



/* ค่าว่าง=วันนี้, yyyy-MM-dd=รายวัน, yyyy-MM=รายเดือน */
function historyDateMatches_(dateValue,selectedPeriod,timezone){
 const date=dateValue instanceof Date?dateValue:parseDate(dateValue);
 if(!date||isNaN(date.getTime()))return false;
 const key=Utilities.formatDate(date,timezone,'yyyy-MM-dd');
 const period=String(selectedPeriod||'').trim();
 if(!period)return key===Utilities.formatDate(new Date(),timezone,'yyyy-MM-dd');
 if(/^\d{4}-\d{2}$/.test(period))return key.slice(0,7)===period;
 if(/^\d{4}-\d{2}-\d{2}$/.test(period))return key===period;
 throw new Error('รูปแบบช่วงเวลาประวัติไม่ถูกต้อง');
}

function getTodaySalesHistory(selectedPeriod) {
  const sh = db().getSheetByName(CONFIG.SHEETS.sales);

  if (!sh) {
    throw new Error('ไม่พบชีต ' + CONFIG.SHEETS.sales);
  }

  checkHeaders('sales', ['วันที่', 'ยอดขายหน้าร้าน', 'รายรับรวม', 'หมายเหตุ']);

  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
  const lastRow = sh.getLastRow();

  if (lastRow < CONFIG.DATA_START_ROW) return [];

  const values = sh.getRange(
    CONFIG.DATA_START_ROW,
    1,
    lastRow - CONFIG.DATA_START_ROW + 1,
    4
  ).getValues();

  const result = [];

  values.forEach((row, index) => {
    if (!row[0]) return;

    const parsedDate = row[0] instanceof Date
      ? row[0]
      : parseDate(row[0]);

    const dateKey = Utilities.formatDate(
      parsedDate,
      timezone,
      'yyyy-MM-dd'
    );

    if (!historyDateMatches_(parsedDate, selectedPeriod, timezone)) return;

    result.push({
      row: CONFIG.DATA_START_ROW + index,
      date: dateKey,
      amount: Number(row[1]) || 0,
      total: Number(row[2]) || 0,
      note: row[3] || ''
    });
  });

  return result.reverse();
}



// แก้ไขรายการรับเงินของวันนี้
function updateTodaySales(rowNumber, data) {
  if (!data) throw new Error('ไม่พบข้อมูลที่ต้องการแก้ไข');

  const row = Number(rowNumber);

  if (!Number.isInteger(row) || row < CONFIG.DATA_START_ROW) {
    throw new Error('ตำแหน่งรายการไม่ถูกต้อง');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    checkHeaders('sales', ['วันที่', 'ยอดขายหน้าร้าน', 'รายรับรวม', 'หมายเหตุ']);

    const sh = sheet('sales');

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการนี้');
    }

    const dateValue = sh.getRange(row, 1).getValue();

    if (!dateValue) throw new Error('ไม่พบรายการนี้');

    const recordDate = dateValue instanceof Date
      ? dateValue
      : parseDate(dateValue);

    const timezone = Session.getScriptTimeZone();
    const recordDateKey = Utilities.formatDate(
      recordDate, timezone, 'yyyy-MM-dd'
    );
    const todayKey = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    if (recordDateKey !== todayKey) {
      throw new Error('แก้ไขได้เฉพาะรายการของวันนี้');
    }

    const salesAmount = amount(data.amount, 'ยอดขาย', true);
    const note = String(data.note || '');

    // แก้เฉพาะคอลัมน์ B และ D ไม่แตะสูตรคอลัมน์ C
    sh.getRange(row, 2).setValue(salesAmount);
    sh.getRange(row, 4).setValue(note);

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'แก้ไขรายการรับเงินสำเร็จ'
    };

  } finally {
    lock.releaseLock();
  }
}


// ลบรายการรับเงินของวันนี้
function deleteTodaySales(rowNumber) {
  const row = Number(rowNumber);

  if (!Number.isInteger(row) || row < CONFIG.DATA_START_ROW) {
    throw new Error('ตำแหน่งรายการไม่ถูกต้อง');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    checkHeaders('sales', ['วันที่', 'ยอดขายหน้าร้าน', 'รายรับรวม', 'หมายเหตุ']);

    const sh = sheet('sales');

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการนี้');
    }

    const dateValue = sh.getRange(row, 1).getValue();

    if (!dateValue) throw new Error('ไม่พบรายการนี้');

    const recordDate = dateValue instanceof Date
      ? dateValue
      : parseDate(dateValue);

    const timezone = Session.getScriptTimeZone();
    const recordDateKey = Utilities.formatDate(
      recordDate, timezone, 'yyyy-MM-dd'
    );
    const todayKey = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    if (recordDateKey !== todayKey) {
      throw new Error('ลบได้เฉพาะรายการของวันนี้');
    }

    // ล้างเฉพาะ A, B และ D เพื่อรักษาสูตรใน C
    sh.getRange(row, 1, 1, 2).clearContent();
    sh.getRange(row, 4).clearContent();

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'ลบรายการรับเงินสำเร็จ'
    };

  } finally {
    lock.releaseLock();
  }
}


function getTodayPurchaseHistory(selectedPeriod) {
  const sh = checkHeaders('purchases', [
    'วันที่',
    'วัตถุดิบ',
    'จำนวนซื้อ',
    'หน่วย',
    'ราคาต่อหน่วย',
    'ยอดซื้อรวม',
    'ร้านค้า/ผู้ขาย',
    'หมายเหตุ',
    'เวลาบันทึก'
  ]);

  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(
    new Date(),
    timezone,
    'yyyy-MM-dd'
  );

  const lastRow = sh.getLastRow();

  if (lastRow < CONFIG.DATA_START_ROW) return [];

  const values = sh.getRange(
    CONFIG.DATA_START_ROW,
    1,
    lastRow - CONFIG.DATA_START_ROW + 1,
    9
  ).getValues();

  const result = [];

  values.forEach((row, index) => {
    if (!row[0] || !row[1]) return;

    const parsedDate = row[0] instanceof Date
      ? row[0]
      : parseDate(row[0]);

    const dateKey = Utilities.formatDate(
      parsedDate,
      timezone,
      'yyyy-MM-dd'
    );

    if (!historyDateMatches_(parsedDate, selectedPeriod, timezone)) return;

    const recordedAt = row[8];
    let batchId = '';

    if (recordedAt instanceof Date) {
      batchId = String(recordedAt.getTime());
    } else if (recordedAt) {
      const parsedTimestamp = new Date(recordedAt);

      batchId = !isNaN(parsedTimestamp.getTime())
        ? String(parsedTimestamp.getTime())
        : String(recordedAt);
    }

    // รายการเก่าที่ไม่มีเวลาบันทึก ให้แยกเป็นคนละชุด
    if (!batchId) {
      batchId = 'old-' + (CONFIG.DATA_START_ROW + index);
    }

    result.push({
      row: CONFIG.DATA_START_ROW + index,
      batchId: batchId,
      date: dateKey,
      material: String(row[1] || ''),
      quantity: Number(row[2]) || 0,
      unit: String(row[3] || ''),
      price: Number(row[4]) || 0,
      total: Number(row[5]) || 0,
      vendor: String(row[6] || ''),
      note: String(row[7] || '')
    });
  });

  return result.reverse();
}


function checkPurchaseStockImpact(material, purchaseDate) {
  const sh = checkHeaders('stock', [
    'วันที่ตรวจนับ',
    'วัตถุดิบ',
    'ยอดยกมา',
    'ซื้อเข้าระหว่างรอบ',
    'คงเหลือจริง',
    'ใช้ไป/ส่วนต่าง',
    'หน่วย',
    'ต้นทุนอ้างอิง/หน่วย',
    'ต้นทุนใช้ไป',
    'สถานะ',
    'เวลาบันทึก'
  ]);

  const last = sh.getLastRow();
  if (last < CONFIG.DATA_START_ROW) return;

  const timezone = Session.getScriptTimeZone();

  const purchaseDay = Number(
    Utilities.formatDate(purchaseDate, timezone, 'yyyyMMdd')
  );

  const rows = sh.getRange(
    CONFIG.DATA_START_ROW,
    1,
    last - CONFIG.DATA_START_ROW + 1,
    11
  ).getValues();

  const targetName = String(material).trim().toLowerCase();

  const affected = rows.some(row => {
    const stockDate = row[0];
    const stockName = String(row[1] || '').trim().toLowerCase();

    if (!(stockDate instanceof Date) || stockName !== targetName) {
      return false;
    }

    const stockDay = Number(
      Utilities.formatDate(stockDate, timezone, 'yyyyMMdd')
    );

    return stockDay >= purchaseDay;
  });

  if (affected) {
    throw new Error(
      'ไม่สามารถแก้ไขหรือลบรายการนี้ได้ เนื่องจากมีการตรวจนับสต็อกที่นำรายการซื้อนี้ไปคำนวณแล้ว'
    );
  }
}


// แก้ไขรายการซื้อวัตถุดิบของวันนี้
function updateTodayPurchase(rowNumber, data) {
  if (!data) throw new Error('ไม่พบข้อมูลที่ต้องการแก้ไข');

  const row = Number(rowNumber);

  if (!Number.isInteger(row) || row < CONFIG.DATA_START_ROW) {
    throw new Error('ตำแหน่งรายการไม่ถูกต้อง');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sh = checkHeaders('purchases', [
      'วันที่', 'วัตถุดิบ', 'จำนวนซื้อ', 'หน่วย',
      'ราคาต่อหน่วย', 'ยอดซื้อรวม', 'ร้านค้า/ผู้ขาย',
      'หมายเหตุ', 'เวลาบันทึก'
    ]);

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการนี้');
    }

    const current = sh.getRange(row, 1, 1, 9).getValues()[0];

    if (!current[0] || !current[1]) {
      throw new Error('ไม่พบรายการนี้');
    }

    const purchaseDate = current[0] instanceof Date
      ? current[0]
      : parseDate(current[0]);

    const timezone = Session.getScriptTimeZone();

    const recordDay = Utilities.formatDate(
      purchaseDate, timezone, 'yyyy-MM-dd'
    );

    const today = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    if (recordDay !== today) {
      throw new Error('แก้ไขได้เฉพาะรายการซื้อของวันนี้');
    }

    checkPurchaseStockImpact(current[1], purchaseDate);

    const quantity = amount(data.quantity, 'จำนวนซื้อ', false);
    const price = amount(data.price, 'ราคาต่อหน่วย', true);

    const total = Math.round(
      (quantity * price + Number.EPSILON) * 100
    ) / 100;

    // เขียนเฉพาะเซลล์ที่ไม่มีสูตร เพื่อไม่ทับสูตรที่อาจมีในชีตซื้อวัตถุดิบ
    const editableColumns = [
      [3, quantity],
      [5, price],
      [6, total],
      [7, String(data.vendor || '').trim()],
      [8, String(data.note || '').trim()]
    ];
    editableColumns.forEach(([column, value]) => {
      const cell = sh.getRange(row, column);
      if (!cell.getFormula()) cell.setValue(value);
    });

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'แก้ไขรายการซื้อสำเร็จ'
    };

  } finally {
    lock.releaseLock();
  }
}


// ลบรายการซื้อวัตถุดิบของวันนี้
function deleteTodayPurchase(rowNumber) {
  const row = Number(rowNumber);

  if (!Number.isInteger(row) || row < CONFIG.DATA_START_ROW) {
    throw new Error('ตำแหน่งรายการไม่ถูกต้อง');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sh = checkHeaders('purchases', [
      'วันที่', 'วัตถุดิบ', 'จำนวนซื้อ', 'หน่วย',
      'ราคาต่อหน่วย', 'ยอดซื้อรวม', 'ร้านค้า/ผู้ขาย',
      'หมายเหตุ', 'เวลาบันทึก'
    ]);

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการนี้');
    }

    const current = sh.getRange(row, 1, 1, 9).getValues()[0];

    if (!current[0] || !current[1]) {
      throw new Error('ไม่พบรายการนี้');
    }

    const purchaseDate = current[0] instanceof Date
      ? current[0]
      : parseDate(current[0]);

    const timezone = Session.getScriptTimeZone();

    const recordDay = Utilities.formatDate(
      purchaseDate, timezone, 'yyyy-MM-dd'
    );

    const today = Utilities.formatDate(
      new Date(), timezone, 'yyyy-MM-dd'
    );

    if (recordDay !== today) {
      throw new Error('ลบได้เฉพาะรายการซื้อของวันนี้');
    }

    checkPurchaseStockImpact(current[1], purchaseDate);

    // ล้างเฉพาะเซลล์ที่ไม่มีสูตร เพื่อรักษาสูตรเดิมในแถว
    const targetRange = sh.getRange(row, 1, 1, 9);
    const formulas = targetRange.getFormulas()[0];
    formulas.forEach((formula, index) => {
      if (!formula) sh.getRange(row, index + 1).clearContent();
    });

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'ลบรายการซื้อสำเร็จ'
    };

  } finally {
    lock.releaseLock();
  }
}


// สร้างรหัสชุดจากเวลาบันทึกของรายการซื้อ
function getPurchaseBatchKey_(record, rowNumber) {
  const recordedAt = record[8];

  if (recordedAt instanceof Date) {
    return String(recordedAt.getTime());
  }

  if (recordedAt) {
    const parsed = new Date(recordedAt);
    if (!isNaN(parsed.getTime())) {
      return String(parsed.getTime());
    }
    return String(recordedAt);
  }

  return 'old-' + rowNumber;
}


// แก้ไขรายการซื้อทั้งชุด
function updateTodayPurchaseBatch(data) {
  if (!data || !Array.isArray(data.items) || data.items.length === 0) throw new Error('ไม่พบรายการที่ต้องการแก้ไข');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = checkHeaders('purchases', ['วันที่','วัตถุดิบ','จำนวนซื้อ','หน่วย','ราคาต่อหน่วย','ยอดซื้อรวม','ร้านค้า/ผู้ขาย','หมายเหตุ','เวลาบันทึก']);
    const timezone = Session.getScriptTimeZone();
    const today = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
    const seenRows = new Set();
    const prepared = data.items.map((item, index) => {
      const rowNumber = Number(item.row);
      if (!Number.isInteger(rowNumber) || rowNumber < CONFIG.DATA_START_ROW || rowNumber > sh.getLastRow() || seenRows.has(rowNumber)) throw new Error('ตำแหน่งรายการที่ ' + (index + 1) + ' ไม่ถูกต้อง');
      seenRows.add(rowNumber);
      const current = sh.getRange(rowNumber, 1, 1, 9).getValues()[0];
      if (!current[0] || !current[1]) throw new Error('ไม่พบรายการซื้อบางรายการในชุดนี้');
      if (getPurchaseBatchKey_(current, rowNumber) !== String(data.batchId)) throw new Error('รายการในชุดนี้มีการเปลี่ยนแปลง กรุณาโหลดประวัติใหม่');
      const purchaseDate = current[0] instanceof Date ? current[0] : parseDate(current[0]);
      if (Utilities.formatDate(purchaseDate, timezone, 'yyyy-MM-dd') !== today) throw new Error('แก้ไขได้เฉพาะรายการซื้อของวันนี้');
      checkPurchaseStockImpact(current[1], purchaseDate);
      const quantity = amount(item.quantity, 'จำนวนซื้อ', false);
      const price = amount(item.price, 'ราคาต่อหน่วย', true);
      return { row: rowNumber, quantity, price, total: Math.round((quantity * price + Number.EPSILON) * 100) / 100, vendor: String(item.vendor || '').trim(), note: String(item.note || '').trim() };
    });
    prepared.forEach(item => {
      const formulas = sh.getRange(item.row, 1, 1, 9).getFormulas()[0];
      const updates = {3:item.quantity,5:item.price,6:item.total,7:item.vendor,8:item.note};
      Object.keys(updates).forEach(key => {
        const column = Number(key);
        if (!formulas[column - 1]) sh.getRange(item.row, column).setValue(updates[column]);
      });
    });
    SpreadsheetApp.flush();
    return { success: true, message: 'แก้ไขรายการซื้อทั้งชุดสำเร็จ' };
  } finally { lock.releaseLock(); }
}


// ลบรายการซื้อทั้งชุด
function deleteTodayPurchaseBatch(data) {
  if (!data || !Array.isArray(data.rows) || data.rows.length === 0) throw new Error('ไม่พบรายการที่ต้องการลบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = checkHeaders('purchases', ['วันที่','วัตถุดิบ','จำนวนซื้อ','หน่วย','ราคาต่อหน่วย','ยอดซื้อรวม','ร้านค้า/ผู้ขาย','หมายเหตุ','เวลาบันทึก']);
    const timezone = Session.getScriptTimeZone();
    const today = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
    const seenRows = new Set(), rowsToDelete = [];
    data.rows.forEach(rowValue => {
      const rowNumber = Number(rowValue);
      if (!Number.isInteger(rowNumber) || rowNumber < CONFIG.DATA_START_ROW || rowNumber > sh.getLastRow() || seenRows.has(rowNumber)) throw new Error('ตำแหน่งรายการไม่ถูกต้อง');
      seenRows.add(rowNumber);
      const current = sh.getRange(rowNumber, 1, 1, 9).getValues()[0];
      if (!current[0] || !current[1]) throw new Error('ไม่พบรายการซื้อบางรายการในชุดนี้');
      if (getPurchaseBatchKey_(current, rowNumber) !== String(data.batchId)) throw new Error('รายการในชุดนี้มีการเปลี่ยนแปลง กรุณาโหลดประวัติใหม่');
      const purchaseDate = current[0] instanceof Date ? current[0] : parseDate(current[0]);
      if (Utilities.formatDate(purchaseDate, timezone, 'yyyy-MM-dd') !== today) throw new Error('ลบได้เฉพาะรายการซื้อของวันนี้');
      checkPurchaseStockImpact(current[1], purchaseDate);
      rowsToDelete.push(rowNumber);
    });
    rowsToDelete.forEach(rowNumber => {
      const formulas = sh.getRange(rowNumber, 1, 1, 9).getFormulas()[0];
      for (let column = 1; column <= 9; column++) {
        if (!formulas[column - 1]) sh.getRange(rowNumber, column).clearContent();
      }
    });
    SpreadsheetApp.flush();
    return { success: true, message: 'ลบรายการซื้อทั้งชุดสำเร็จ' };
  } finally { lock.releaseLock(); }
}


function getTodayExpenseHistory(selectedPeriod) {
  const sh = checkHeaders('expenses', [
    'วันที่',
    'หมวดหมู่',
    'รายละเอียด',
    'จำนวนเงิน',
    'วิธีจ่าย',
    'หมายเหตุ'
  ]);

  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(
    new Date(),
    timezone,
    'yyyy-MM-dd'
  );

  const lastRow = sh.getLastRow();

  if (lastRow < CONFIG.DATA_START_ROW) return [];

  const values = sh.getRange(
    CONFIG.DATA_START_ROW,
    1,
    lastRow - CONFIG.DATA_START_ROW + 1,
    6
  ).getValues();

  const result = [];

  values.forEach((row, index) => {
    if (!row[0]) return;

    const parsedDate = row[0] instanceof Date
      ? row[0]
      : parseDate(row[0]);

    const dateKey = Utilities.formatDate(
      parsedDate,
      timezone,
      'yyyy-MM-dd'
    );

    if (!historyDateMatches_(parsedDate, selectedPeriod, timezone)) return;

    result.push({
      row: CONFIG.DATA_START_ROW + index,
      date: dateKey,
      category: String(row[1] || ''),
      detail: String(row[2] || ''),
      amount: Number(row[3]) || 0,
      method: String(row[4] || ''),
      note: String(row[5] || '')
    });
  });

  return result.reverse();
}



function updateTodayExpense(rowNumber, data) {
  if (!Number.isInteger(Number(rowNumber)) ||
      Number(rowNumber) < CONFIG.DATA_START_ROW) {
    throw new Error('เลขแถวไม่ถูกต้อง');
  }

  if (!data) {
    throw new Error('ไม่พบข้อมูลรายจ่าย');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sh = checkHeaders('expenses', [
      'วันที่',
      'หมวดหมู่',
      'รายละเอียด',
      'จำนวนเงิน',
      'วิธีจ่าย',
      'หมายเหตุ'
    ]);

    const row = Number(rowNumber);

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการรายจ่าย');
    }

    const existingDate = sh.getRange(row, 1).getValue();

    if (!existingDate) {
      throw new Error('ไม่พบรายการรายจ่าย');
    }

    const timezone = Session.getScriptTimeZone();
    const today = Utilities.formatDate(
      new Date(),
      timezone,
      'yyyy-MM-dd'
    );

    const parsedDate = existingDate instanceof Date
      ? existingDate
      : parseDate(existingDate);

    const dateKey = Utilities.formatDate(
      parsedDate,
      timezone,
      'yyyy-MM-dd'
    );

    if (dateKey !== today) {
      throw new Error('แก้ไขได้เฉพาะรายการของวันนี้');
    }

    const category = String(data.category || '').trim();

    if (!category) {
      throw new Error('กรุณาระบุหมวดหมู่');
    }

    const expenseAmount = amount(
      data.amount,
      'จำนวนเงิน',
      true
    );

    if (expenseAmount < 0) {
      throw new Error('จำนวนเงินต้องไม่ติดลบ');
    }

    sh.getRange(row, 2, 1, 5).setValues([[
      category,
      String(data.detail || '').trim(),
      expenseAmount,
      String(data.method || '').trim(),
      String(data.note || '').trim()
    ]]);

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'แก้ไขรายการรายจ่ายเรียบร้อยแล้ว'
    };

  } finally {
    lock.releaseLock();
  }
}


function deleteTodayExpense(rowNumber) {
  if (!Number.isInteger(Number(rowNumber)) ||
      Number(rowNumber) < CONFIG.DATA_START_ROW) {
    throw new Error('เลขแถวไม่ถูกต้อง');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sh = checkHeaders('expenses', [
      'วันที่',
      'หมวดหมู่',
      'รายละเอียด',
      'จำนวนเงิน',
      'วิธีจ่าย',
      'หมายเหตุ'
    ]);

    const row = Number(rowNumber);

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการรายจ่าย');
    }

    const existingDate = sh.getRange(row, 1).getValue();

    if (!existingDate) {
      throw new Error('ไม่พบรายการรายจ่าย');
    }

    const timezone = Session.getScriptTimeZone();
    const today = Utilities.formatDate(
      new Date(),
      timezone,
      'yyyy-MM-dd'
    );

    const parsedDate = existingDate instanceof Date
      ? existingDate
      : parseDate(existingDate);

    const dateKey = Utilities.formatDate(
      parsedDate,
      timezone,
      'yyyy-MM-dd'
    );

    if (dateKey !== today) {
      throw new Error('ลบได้เฉพาะรายการของวันนี้');
    }

    sh.getRange(row, 1, 1, 6).clearContent();

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'ลบรายการรายจ่ายเรียบร้อยแล้ว'
    };

  } finally {
    lock.releaseLock();
  }
}



function getTodayStockHistory(selectedPeriod) {
  const sh = checkHeaders('stock', [
    'วันที่ตรวจนับ', 'วัตถุดิบ', 'ยอดยกมา', 'ซื้อเข้าระหว่างรอบ',
    'คงเหลือจริง', 'ใช้ไป/ส่วนต่าง', 'หน่วย',
    'ต้นทุนอ้างอิง/หน่วย', 'ต้นทุนใช้ไป', 'สถานะ', 'เวลาบันทึก'
  ]);
  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
  const lastRow = sh.getLastRow();
  if (lastRow < CONFIG.DATA_START_ROW) return [];

  const values = sh.getRange(
    CONFIG.DATA_START_ROW, 1,
    lastRow - CONFIG.DATA_START_ROW + 1, 11
  ).getValues();

  const result = [];
  values.forEach((row, index) => {
    if (!row[0] || !row[1]) return;
    const date = row[0] instanceof Date ? row[0] : parseDate(row[0]);
    if (!date || isNaN(date.getTime())) return;
    const dateKey = Utilities.formatDate(date, timezone, 'yyyy-MM-dd');
    if (!historyDateMatches_(date, selectedPeriod, timezone)) return;

    const recordedAt = row[10];
    let batchId = '';
    if (recordedAt instanceof Date && !isNaN(recordedAt.getTime())) {
      batchId = String(recordedAt.getTime());
    } else if (recordedAt) {
      const parsed = new Date(recordedAt);
      batchId = !isNaN(parsed.getTime()) ? String(parsed.getTime()) : String(recordedAt);
    }
    if (!batchId) batchId = 'old-' + (CONFIG.DATA_START_ROW + index);

    result.push({
      row: CONFIG.DATA_START_ROW + index,
      batchId: batchId,
      date: dateKey,
      material: String(row[1] || ''),
      opening: Number(row[2]) || 0,
      purchased: Number(row[3]) || 0,
      actual: Number(row[4]) || 0,
      used: Number(row[5]) || 0,
      unit: String(row[6] || ''),
      costPerUnit: Number(row[7]) || 0,
      totalCost: Number(row[8]) || 0,
      status: String(row[9] || '')
    });
  });
  return result.reverse();
}



function updateTodayStock(rowNumber, data) {
  if (!Number.isInteger(Number(rowNumber)) ||
      Number(rowNumber) < CONFIG.DATA_START_ROW) {
    throw new Error('เลขแถวไม่ถูกต้อง');
  }

  if (!data) {
    throw new Error('ไม่พบข้อมูลตรวจนับสต็อก');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const headers = [
      'วันที่ตรวจนับ',
      'วัตถุดิบ',
      'ยอดยกมา',
      'ซื้อเข้าระหว่างรอบ',
      'คงเหลือจริง',
      'ใช้ไป/ส่วนต่าง',
      'หน่วย',
      'ต้นทุนอ้างอิง/หน่วย',
      'ต้นทุนใช้ไป',
      'สถานะ',
      'เวลาบันทึก'
    ];

    const sh = checkHeaders('stock', headers);
    const row = Number(rowNumber);

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการตรวจนับ');
    }

    const current = sh.getRange(row, 1, 1, 11).getValues()[0];

    if (!current[0] || !current[1]) {
      throw new Error('ไม่พบรายการตรวจนับ');
    }

    const timezone = Session.getScriptTimeZone();

    const today = Utilities.formatDate(
      new Date(),
      timezone,
      'yyyy-MM-dd'
    );

    const recordDate = Utilities.formatDate(
      current[0],
      timezone,
      'yyyy-MM-dd'
    );

    if (recordDate !== today) {
      throw new Error('แก้ไขได้เฉพาะรายการตรวจนับของวันนี้');
    }

    const item = findInventory(current[1]);

    if (!item) {
      throw new Error('ไม่พบวัตถุดิบในทะเบียน');
    }

    const remaining = amount(
      data.remaining,
      'ยอดคงเหลือ',
      true
    );

    const currentKey = stockEventKey(current[0], current[10]);

    const last = sh.getLastRow();

    const rows = sh.getRange(
      CONFIG.DATA_START_ROW,
      1,
      last - CONFIG.DATA_START_ROW + 1,
      11
    ).getValues();

    let previousKey = null;
    let previousRow = -1;
    let opening = 0;

    rows.forEach((r, index) => {
      const date = r[0];
      const name = String(r[1] || '').trim();

      if (!(date instanceof Date) || name !== item.name) return;

      const checkRow = CONFIG.DATA_START_ROW + index;

      // ข้ามรายการที่กำลังแก้ไข
      if (checkRow === row) return;

      const key = stockEventKey(date, r[10]);

      if (key > currentKey) {
        throw new Error(
          'ไม่สามารถแก้ไขได้ เนื่องจากมีประวัติการตรวจนับที่ใหม่กว่า'
        );
      }

      if (
        previousKey === null ||
        key > previousKey ||
        (key === previousKey && checkRow > previousRow)
      ) {
        previousKey = key;
        previousRow = checkRow;
        opening = Number(r[4]) || 0;
      }
    });

    // ถ้าไม่มีรอบก่อนหน้า ให้ใช้ยอดยกมาเดิม
    if (previousKey === null) {
      opening = amount(
        current[2],
        'ยอดยกมา',
        true
      );
    }

    const purchases = getPurchasesBetween(
      item.name,
      previousKey,
      currentKey
    );

    const used = opening + purchases - remaining;

    if (used < 0) {
      throw new Error(
        'ยอดใช้ไปติดลบ กรุณาตรวจสอบยอดยกมา ยอดซื้อ และยอดคงเหลือ'
      );
    }

    const status =
      remaining <= item.minimum
        ? 'ต่ำกว่าขั้นต่ำ'
        : 'ปกติ';

    // C, D, F, G, H, I และ J เป็นสูตร จึงแก้เฉพาะยอดคงเหลือจริงใน E
    const actualCell = sh.getRange(row, 5);
    if (!actualCell.getFormula()) actualCell.setValue(remaining);

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'แก้ไขผลตรวจนับสต็อกเรียบร้อยแล้ว'
    };

  } finally {
    lock.releaseLock();
  }
}



function deleteTodayStock(rowNumber) {
  if (!Number.isInteger(Number(rowNumber)) ||
      Number(rowNumber) < CONFIG.DATA_START_ROW) {
    throw new Error('เลขแถวไม่ถูกต้อง');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const headers = [
      'วันที่ตรวจนับ',
      'วัตถุดิบ',
      'ยอดยกมา',
      'ซื้อเข้าระหว่างรอบ',
      'คงเหลือจริง',
      'ใช้ไป/ส่วนต่าง',
      'หน่วย',
      'ต้นทุนอ้างอิง/หน่วย',
      'ต้นทุนใช้ไป',
      'สถานะ',
      'เวลาบันทึก'
    ];

    const sh = checkHeaders('stock', headers);
    const row = Number(rowNumber);

    if (row > sh.getLastRow()) {
      throw new Error('ไม่พบรายการตรวจนับ');
    }

    const current = sh.getRange(row, 1, 1, 11).getValues()[0];

    if (!current[0] || !current[1]) {
      throw new Error('ไม่พบรายการตรวจนับ');
    }

    const timezone = Session.getScriptTimeZone();

    const today = Utilities.formatDate(
      new Date(),
      timezone,
      'yyyy-MM-dd'
    );

    const recordDate = Utilities.formatDate(
      current[0],
      timezone,
      'yyyy-MM-dd'
    );

    if (recordDate !== today) {
      throw new Error('ลบได้เฉพาะรายการตรวจนับของวันนี้');
    }

    const material = String(current[1]).trim();
    const currentKey = stockEventKey(current[0], current[10]);

    const last = sh.getLastRow();

    const rows = sh.getRange(
      CONFIG.DATA_START_ROW,
      1,
      last - CONFIG.DATA_START_ROW + 1,
      11
    ).getValues();

    let hasLaterRecord = false;

    rows.forEach((r, index) => {
      const date = r[0];
      const name = String(r[1] || '').trim();

      if (!(date instanceof Date) || name !== material) return;

      const checkRow = CONFIG.DATA_START_ROW + index;

      if (checkRow === row) return;

      const key = stockEventKey(date, r[10]);

      if (key > currentKey) {
        hasLaterRecord = true;
      }
    });

    if (hasLaterRecord) {
      throw new Error(
        'ไม่สามารถลบได้ เนื่องจากมีประวัติการตรวจนับที่ใหม่กว่า'
      );
    }

    // ล้างเฉพาะ A, B, E และ K เพื่อรักษาสูตร C, D, F, G, H, I และ J
    [1, 2, 5, 11].forEach(column => {
      const cell = sh.getRange(row, column);
      if (!cell.getFormula()) cell.clearContent();
    });

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'ลบผลตรวจนับสต็อกเรียบร้อยแล้ว'
    };

  } finally {
    lock.releaseLock();
  }
}



function saveCategory(data) {
  if (!data) {
    throw new Error('ไม่พบข้อมูลหมวดหมู่');
  }

  const name = String(data.name || '').trim();
  const note = String(data.note || '').trim();

  if (!name) {
    throw new Error('กรุณากรอกชื่อหมวดหมู่');
  }

  const headers = [
    'รหัสหมวดหมู่',
    'ชื่อหมวดหมู่',
    'สถานะ',
    'หมายเหตุ'
  ];

  const sh = checkHeaders('categories', headers);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const startRow = CONFIG.DATA_START_ROW;
    const maxRows = sh.getMaxRows();
    const rowCount = maxRows - startRow + 1;

    const rows = rowCount > 0
      ? sh.getRange(startRow, 1, rowCount, 4).getValues()
      : [];

    // ตรวจสอบชื่อหมวดหมู่ซ้ำ
    const duplicate = rows.some(row =>
      String(row[1] || '').trim().toLowerCase() === name.toLowerCase() &&
      String(row[2] || '').trim().toLowerCase() === 'active'
    );

    if (duplicate) {
      throw new Error('มีหมวดหมู่นี้อยู่แล้ว');
    }

    // สร้างรหัสหมวดหมู่ C001, C002, ...
    let maxCode = 0;

    rows.forEach(row => {
      const code = String(row[0] || '').trim();
      const match = code.match(/^C(\d+)$/i);

      if (match) {
        maxCode = Math.max(maxCode, Number(match[1]));
      }
    });

    const code = 'C' + String(maxCode + 1).padStart(3, '0');

    // หาตำแหน่งแถวว่างแรก
    let targetRow = null;

    for (let i = 0; i < rows.length; i++) {
      const hasData = rows[i].some(value =>
        value !== '' &&
        value !== null &&
        String(value).trim() !== ''
      );

      if (!hasData) {
        targetRow = startRow + i;
        break;
      }
    }

    if (targetRow === null) {
      sh.insertRowAfter(maxRows);
      targetRow = maxRows + 1;
    }

    sh.getRange(targetRow, 1, 1, 4).setValues([[
      code,
      name,
      'Active',
      note
    ]]);

    SpreadsheetApp.flush();

    return 'เพิ่มหมวดหมู่สำเร็จ (' + code + ')';

  } finally {
    lock.releaseLock();
  }
}


function deleteCategory(code) {
  const targetCode = String(code || '').trim();
  if (!targetCode) throw new Error('ไม่พบรหัสหมวดหมู่');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const categorySheet = checkHeaders('categories', [
      'รหัสหมวดหมู่', 'ชื่อหมวดหมู่', 'สถานะ', 'หมายเหตุ'
    ]);
    const startRow = CONFIG.DATA_START_ROW;
    const last = categorySheet.getLastRow();
    if (last < startRow) throw new Error('ไม่พบหมวดหมู่นี้');

    const categoryRows = categorySheet.getRange(
      startRow, 1, last - startRow + 1, 4
    ).getValues();
    const index = categoryRows.findIndex(row =>
      String(row[0] || '').trim() === targetCode
    );
    if (index < 0) throw new Error('ไม่พบหมวดหมู่นี้');

    const categoryName = String(categoryRows[index][1] || '').trim();
    if (String(categoryRows[index][2] || '').trim().toLowerCase() !== 'active') {
      throw new Error('หมวดหมู่นี้ถูกปิดใช้งานแล้ว');
    }

    // ห้ามปิดใช้งานหมวดที่ยังผูกกับวัตถุดิบ เพื่อไม่ให้ข้อมูลทะเบียนขาดความสัมพันธ์
    const inventorySheet = checkHeaders('inventory', [
      'รหัส', 'ชื่อวัตถุดิบ', 'หน่วยหลัก',
      'ต้นทุนอ้างอิง/หน่วย (บาท)', 'ขั้นต่ำแจ้งเตือน', 'หมายเหตุ', 'หมวดหมู่'
    ]);
    const inventoryLast = inventorySheet.getLastRow();
    if (inventoryLast >= startRow) {
      const inventoryRows = inventorySheet.getRange(
        startRow, 1, inventoryLast - startRow + 1, 7
      ).getValues();
      const linkedItems = inventoryRows.filter(row =>
        String(row[0] || '').trim() &&
        String(row[6] || '').trim() === categoryName
      );
      if (linkedItems.length) {
        throw new Error(
          'ยังปิดใช้งานไม่ได้ เนื่องจากมีวัตถุดิบ ' +
          linkedItems.length + ' รายการใช้หมวดหมู่นี้อยู่ กรุณาเปลี่ยนหมวดหมู่ของวัตถุดิบก่อน'
        );
      }
    }

    // Soft delete: เก็บรหัสและชื่อเดิมไว้ แต่เปลี่ยนสถานะ ไม่ลบแถวข้อมูลจริง
    categorySheet.getRange(startRow + index, 3).setValue('Inactive');
    SpreadsheetApp.flush();
    return 'ปิดใช้งานหมวดหมู่ “' + categoryName + '” แล้ว';
  } finally {
    lock.releaseLock();
  }
}


// ========================================
// ตรวจสต๊อกหลายรายการ (Bulk Stock Check)
// ========================================

function getStockCheckData(selectedDate) {
  if (!selectedDate) throw new Error('กรุณาระบุวันที่ตรวจสต๊อก');

  const targetDate = parseDate(selectedDate);
  const now = new Date();
  const targetKey = stockEventKey(targetDate, now);
  const timezone = Session.getScriptTimeZone();
  const targetDay = Utilities.formatDate(targetDate, timezone, 'yyyyMMdd');

  const stockHeaders = [
    'วันที่ตรวจนับ', 'วัตถุดิบ', 'ยอดยกมา', 'ซื้อเข้าระหว่างรอบ',
    'คงเหลือจริง', 'ใช้ไป/ส่วนต่าง', 'หน่วย',
    'ต้นทุนอ้างอิง/หน่วย', 'ต้นทุนใช้ไป', 'สถานะ', 'เวลาบันทึก'
  ];
  const stockSheet = checkHeaders('stock', stockHeaders);
  const stockLast = stockSheet.getLastRow();
  const stockRows = stockLast >= CONFIG.DATA_START_ROW
    ? stockSheet.getRange(CONFIG.DATA_START_ROW, 1, stockLast - CONFIG.DATA_START_ROW + 1, 11).getValues()
    : [];

  const purchaseSheet = sheet('purchases');
  const purchaseLast = purchaseSheet.getLastRow();
  const purchaseRows = purchaseLast >= CONFIG.DATA_START_ROW
    ? purchaseSheet.getRange(CONFIG.DATA_START_ROW, 1, purchaseLast - CONFIG.DATA_START_ROW + 1, 9).getValues()
    : [];

  const materials = getInitData().inventory;

  return materials.map(item => {
    let previous = null;
    let previousKey = null;
    let previousRow = -1;
    let alreadyChecked = false;
    let hasLaterRecord = false;

    stockRows.forEach((row, index) => {
      const recordDate = row[0];
      const recordName = String(row[1] || '').trim().toLowerCase();
      if (!(recordDate instanceof Date) || recordName !== item.name.trim().toLowerCase()) return;

      const recordDay = Utilities.formatDate(recordDate, timezone, 'yyyyMMdd');
      if (recordDay === targetDay) alreadyChecked = true;

      const key = stockEventKey(recordDate, row[10]);
      if (key > targetKey) {
        hasLaterRecord = true;
        return;
      }

      if (recordDay < targetDay && (
        previousKey === null ||
        key > previousKey ||
        (key === previousKey && CONFIG.DATA_START_ROW + index > previousRow)
      )) {
        previous = row;
        previousKey = key;
        previousRow = CONFIG.DATA_START_ROW + index;
      }
    });

    const fromDate = previous
      ? Number(Utilities.formatDate(previous[0], timezone, 'yyyyMMdd'))
      : null;
    const toDate = Number(targetDay);
    const purchased = purchaseRows.reduce((sum, row) => {
      const purchaseDate = row[0];
      const purchaseName = String(row[1] || '').trim().toLowerCase();
      if (!(purchaseDate instanceof Date) || purchaseName !== item.name.trim().toLowerCase()) return sum;
      const purchaseDay = Number(Utilities.formatDate(purchaseDate, timezone, 'yyyyMMdd'));
      const afterPrevious = fromDate === null || purchaseDay > fromDate;
      return afterPrevious && purchaseDay <= toDate ? sum + (Number(row[2]) || 0) : sum;
    }, 0);

    const hasPrevious = !!previous;
    const opening = hasPrevious ? Number(previous[4]) || 0 : null;
    const systemStock = hasPrevious ? opening + purchased : null;

    return {
      code: item.code,
      material: item.name,
      unit: item.unit,
      costPerUnit: item.cost,
      minimum: item.minimum,
      hasPrevious: hasPrevious,
      previousDate: hasPrevious
        ? Utilities.formatDate(previous[0], timezone, 'dd/MM/yyyy')
        : '',
      opening: opening,
      purchased: purchased,
      systemStock: systemStock,
      alreadyChecked: alreadyChecked,
      blockedByLaterRecord: hasLaterRecord
    };
  });
}


function saveStockBatch(data) {
  if (!data || !Array.isArray(data.items) || data.items.length === 0) {
    throw new Error('กรุณากรอกยอดตรวจนับอย่างน้อย 1 รายการ');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const date = parseDate(data.date);
    const now = new Date();
    const currentKey = stockEventKey(date, now);
    const timezone = Session.getScriptTimeZone();
    const targetDay = Utilities.formatDate(date, timezone, 'yyyyMMdd');

    const headers = [
      'วันที่ตรวจนับ', 'วัตถุดิบ', 'ยอดยกมา', 'ซื้อเข้าระหว่างรอบ',
      'คงเหลือจริง', 'ใช้ไป/ส่วนต่าง', 'หน่วย',
      'ต้นทุนอ้างอิง/หน่วย', 'ต้นทุนใช้ไป', 'สถานะ', 'เวลาบันทึก'
    ];
    const sh = checkHeaders('stock', headers);
    const last = sh.getLastRow();
    const existingRows = last >= CONFIG.DATA_START_ROW
      ? sh.getRange(CONFIG.DATA_START_ROW, 1, last - CONFIG.DATA_START_ROW + 1, 11).getValues()
      : [];

    const purchaseSheet = sheet('purchases');
    const purchaseLast = purchaseSheet.getLastRow();
    const purchaseRows = purchaseLast >= CONFIG.DATA_START_ROW
      ? purchaseSheet.getRange(CONFIG.DATA_START_ROW, 1, purchaseLast - CONFIG.DATA_START_ROW + 1, 9).getValues()
      : [];

    const seen = new Set();
    const prepared = data.items.map((row, index) => {
      const item = findInventory(row.material || row.code);
      if (!item) throw new Error('รายการที่ ' + (index + 1) + ': ไม่พบวัตถุดิบในทะเบียน');

      const keyName = item.name.trim().toLowerCase();
      if (seen.has(keyName)) throw new Error('พบวัตถุดิบซ้ำในชุดตรวจนับ: ' + item.name);
      seen.add(keyName);

      let previous = null;
      let previousKey = null;
      let previousRow = -1;
      let sameDay = false;
      let hasLaterRecord = false;

      existingRows.forEach((record, i) => {
        const recordDate = record[0];
        const recordName = String(record[1] || '').trim().toLowerCase();
        if (!(recordDate instanceof Date) || recordName !== keyName) return;

        const recordDay = Utilities.formatDate(recordDate, timezone, 'yyyyMMdd');
        if (recordDay === targetDay) sameDay = true;

        const key = stockEventKey(recordDate, record[10]);
        if (key > currentKey) {
          hasLaterRecord = true;
          return;
        }

        if (recordDay < targetDay && (
          previousKey === null ||
          key > previousKey ||
          (key === previousKey && CONFIG.DATA_START_ROW + i > previousRow)
        )) {
          previous = record;
          previousKey = key;
          previousRow = CONFIG.DATA_START_ROW + i;
        }
      });

      if (sameDay) {
        throw new Error('วัตถุดิบ ' + item.name + ' มีผลตรวจสต๊อกในวันนี้แล้ว ไม่สามารถตรวจซ้ำได้');
      }
      if (hasLaterRecord) {
        throw new Error('ไม่สามารถตรวจย้อนหลัง: ' + item.name + ' มีผลตรวจที่ใหม่กว่าวันที่เลือก');
      }

      const previousDay = previous
        ? Number(Utilities.formatDate(previous[0], timezone, 'yyyyMMdd'))
        : null;
      const purchases = purchaseRows.reduce((sum, purchase) => {
        const purchaseDate = purchase[0];
        const purchaseName = String(purchase[1] || '').trim().toLowerCase();
        if (!(purchaseDate instanceof Date) || purchaseName !== item.name.trim().toLowerCase()) return sum;
        const purchaseDay = Number(Utilities.formatDate(purchaseDate, timezone, 'yyyyMMdd'));
        const afterPrevious = previousDay === null || purchaseDay > previousDay;
        return afterPrevious && purchaseDay <= Number(targetDay)
          ? sum + (Number(purchase[2]) || 0)
          : sum;
      }, 0);
      const opening = previous
        ? Number(previous[4]) || 0
        : amount(row.opening, 'ยอดยกมาของ ' + item.name, true);
      const actual = amount(row.remaining, 'ยอดนับจริงของ ' + item.name, true);
      const expected = opening + purchases;
      const used = expected - actual;
      if (used < 0) {
        throw new Error('ยอดใช้ไปติดลบของ ' + item.name +
          ' กรุณาตรวจสอบยอดยกมา ยอดซื้อ และยอดคงเหลือ');
      }
      const status = actual <= item.minimum ? 'ต่ำกว่าขั้นต่ำ' : 'ปกติ';

      return [
        date,
        item.name,
        opening,
        purchases,
        actual,
        used,
        item.unit,
        item.cost,
        used * item.cost,
        status,
        now
      ];
    });

   
    const firstRow = CONFIG.DATA_START_ROW;
    const maxRows = sh.getMaxRows();
    const rowCount = maxRows - firstRow + 1;

    // คอลัมน์ C, D, F, G, H, I และ J เป็นสูตร
    // ใช้เฉพาะ A, B, E และ K ในการหาแถวว่าง
    const dataA = sh.getRange(firstRow, 1, rowCount, 1).getValues();
    const dataB = sh.getRange(firstRow, 2, rowCount, 1).getValues();
    const dataE = sh.getRange(firstRow, 5, rowCount, 1).getValues();
    const dataK = sh.getRange(firstRow, 11, rowCount, 1).getValues();

    let startRow = -1;
    let emptyCount = 0;

    for (let i = 0; i < rowCount; i++) {
      const emptyA = dataA[i][0] === '' || dataA[i][0] === null;
      const emptyB = dataB[i][0] === '' || dataB[i][0] === null;
      const emptyE = dataE[i][0] === '' || dataE[i][0] === null;
      const emptyK = dataK[i][0] === '' || dataK[i][0] === null;

      if (emptyA && emptyB && emptyE && emptyK) {
        emptyCount++;
        if (emptyCount === prepared.length) {
          startRow = firstRow + i - prepared.length + 1;
          break;
        }
      } else {
        emptyCount = 0;
      }
    }

    // หากไม่มีพื้นที่ว่างต่อเนื่อง ให้เพิ่มแถวใหม่และคัดลอกสูตร
    if (startRow === -1) {
      sh.insertRowsAfter(maxRows, prepared.length);
      startRow = maxRows + 1;
      copyFormulaColumnsToNewRows_(
        sh, firstRow, startRow, prepared.length, [3, 4, 6, 7, 8, 9, 10]
      );
    }

    // เขียนเฉพาะ A, B, E และ K เท่านั้น พร้อมตรวจสูตรซ้ำก่อนเขียน
    const targetFormulas = sh.getRange(
      startRow, 1, prepared.length, 11
    ).getFormulas();

    const writableColumns = [
      { column: 1, valueIndex: 0 },
      { column: 2, valueIndex: 1 },
      { column: 5, valueIndex: 4 },
      { column: 11, valueIndex: 10 }
    ];

    writableColumns.forEach(({ column, valueIndex }) => {
      prepared.forEach((row, index) => {
        if (!targetFormulas[index][column - 1]) {
          sh.getRange(startRow + index, column).setValue(row[valueIndex]);
        }
      });
    });

    SpreadsheetApp.flush();


    return {
      success: true,
      count: prepared.length,
      message: 'บันทึกผลตรวจสต๊อก ' + prepared.length + ' รายการสำเร็จ'
    };
  } finally {
    lock.releaseLock();
  }
}



// ตรวจสอบว่าชุดตรวจสต๊อกยังไม่มีรายการเคลื่อนไหวภายหลัง
function getStockBatchContext(batchId) {
  const sh = checkHeaders('stock', [
    'วันที่ตรวจนับ', 'วัตถุดิบ', 'ยอดยกมา', 'ซื้อเข้าระหว่างรอบ',
    'คงเหลือจริง', 'ใช้ไป/ส่วนต่าง', 'หน่วย',
    'ต้นทุนอ้างอิง/หน่วย', 'ต้นทุนใช้ไป', 'สถานะ', 'เวลาบันทึก'
  ]);
  const last = sh.getLastRow();
  if (last < CONFIG.DATA_START_ROW) throw new Error('ไม่พบชุดตรวจสต๊อกนี้');

  const rows = sh.getRange(
    CONFIG.DATA_START_ROW, 1,
    last - CONFIG.DATA_START_ROW + 1, 11
  ).getValues();

  const targetId = String(batchId || '');
  const batchRows = [];
  rows.forEach((r, i) => {
    if (!(r[0] instanceof Date) || !r[1]) return;
    let id = '';
    if (r[10] instanceof Date) id = String(r[10].getTime());
    else if (r[10]) {
      const parsed = new Date(r[10]);
      id = !isNaN(parsed.getTime()) ? String(parsed.getTime()) : String(r[10]);
    }
    if (!id) id = 'old-' + (CONFIG.DATA_START_ROW + i);
    if (id === targetId) {
      batchRows.push({ row: CONFIG.DATA_START_ROW + i, values: r });
    }
  });
  if (!batchRows.length) throw new Error('ไม่พบชุดตรวจสต๊อกนี้');

  const batchDate = batchRows[0].values[0];
  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
  const dateKey = Utilities.formatDate(batchDate, timezone, 'yyyy-MM-dd');
  if (dateKey !== today) throw new Error('จัดการได้เฉพาะประวัติการตรวจสต๊อกของวันนี้');

  const batchKey = stockEventKey(batchDate, batchRows[0].values[10]);
  const batchRowSet = new Set(batchRows.map(x => x.row));
  const materialNames = new Set(batchRows.map(x => String(x.values[1]).trim().toLowerCase()));

  rows.forEach((r, i) => {
    if (!(r[0] instanceof Date) || !r[1]) return;
    const rowNumber = CONFIG.DATA_START_ROW + i;
    const name = String(r[1]).trim().toLowerCase();
    if (!materialNames.has(name) || batchRowSet.has(rowNumber)) return;
    if (stockEventKey(r[0], r[10]) > batchKey) {
      throw new Error('ไม่สามารถแก้ไขหรือลบชุดนี้ได้ เพราะวัตถุดิบ ' + r[1] + ' มีผลตรวจสต๊อกครั้งถัดไปแล้ว');
    }
  });

  const purchaseSheet = checkHeaders('purchases', [
    'วันที่', 'วัตถุดิบ', 'จำนวนซื้อ', 'หน่วย', 'ราคาต่อหน่วย',
    'ยอดซื้อรวม', 'ร้านค้า/ผู้ขาย', 'หมายเหตุ', 'เวลาบันทึก'
  ]);
  const purchaseLast = purchaseSheet.getLastRow();
  if (purchaseLast >= CONFIG.DATA_START_ROW) {
    const purchases = purchaseSheet.getRange(
      CONFIG.DATA_START_ROW, 1,
      purchaseLast - CONFIG.DATA_START_ROW + 1, 9
    ).getValues();
    purchases.forEach(p => {
      if (!(p[0] instanceof Date)) return;
      const name = String(p[1] || '').trim().toLowerCase();
      if (!materialNames.has(name)) return;
      if (stockEventKey(p[0], p[8]) > batchKey) {
        throw new Error('ไม่สามารถแก้ไขหรือลบชุดนี้ได้ เพราะมีรายการซื้อวัตถุดิบ ' + p[1] + ' ภายหลังการตรวจสต๊อก');
      }
    });
  }
  return { sheet: sh, batchRows: batchRows, batchKey: batchKey };
}

function updateStockBatch(batchId, items) {
  if (!Array.isArray(items) || !items.length) throw new Error('ไม่พบรายการที่ต้องการแก้ไข');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const context = getStockBatchContext(batchId);
    const expectedRows = new Set(context.batchRows.map(x => x.row));
    const submittedRows = new Set();
    const prepared = items.map((item, index) => {
      const row = Number(item.row);
      if (!Number.isInteger(row) || !expectedRows.has(row) || submittedRows.has(row)) {
        throw new Error('ข้อมูลรายการแก้ไขไม่ถูกต้อง');
      }
      submittedRows.add(row);
      const current = context.batchRows.find(x => x.row === row).values;
      const actual = amount(item.actual, 'ยอดนับจริงของ ' + current[1], true);
      const expected = (Number(current[2]) || 0) + (Number(current[3]) || 0);
      const used = expected - actual;
      if (used < 0) throw new Error('ยอดใช้ไปติดลบของ ' + current[1] + ' กรุณาตรวจสอบยอดยกมา ยอดซื้อ และยอดคงเหลือ');
      const material = findInventory(current[1]);
      if (!material) throw new Error('ไม่พบวัตถุดิบในทะเบียน: ' + current[1]);
      const status = actual <= material.minimum ? 'ต่ำกว่าขั้นต่ำ' : 'ปกติ';
      return { row: row, values: [
        Number(current[2]) || 0, Number(current[3]) || 0, actual, used,
        material.unit, material.cost, used * material.cost, status
      ]};
    });
    if (submittedRows.size !== expectedRows.size) {
      throw new Error('กรุณาแก้ไขข้อมูลของทั้งชุด ไม่สามารถบันทึกเพียงบางรายการได้');
    }
    // C, D, F, G, H, I และ J เป็นสูตร จึงแก้เฉพาะยอดนับจริงใน E
    prepared.forEach(x => {
      const cell = context.sheet.getRange(x.row, 5);
      if (!cell.getFormula()) cell.setValue(x.values[2]);
    });
    SpreadsheetApp.flush();
    return { success: true, message: 'แก้ไขชุดตรวจสต๊อกเรียบร้อยแล้ว' };
  } finally {
    lock.releaseLock();
  }
}

function deleteStockBatch(batchId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const context = getStockBatchContext(batchId);
    // ล้างเฉพาะ A, B, E และ K เพื่อรักษาสูตร C, D, F, G, H, I และ J
    context.batchRows.forEach(x => {
      [1, 2, 5, 11].forEach(column => {
        const cell = context.sheet.getRange(x.row, column);
        if (!cell.getFormula()) cell.clearContent();
      });
    });
    SpreadsheetApp.flush();
    return { success: true, count: context.batchRows.length };
  } finally {
    lock.releaseLock();
  }
}

function deleteStockBatchItem(batchId, rowNumber) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const context = getStockBatchContext(batchId);
    const row = Number(rowNumber);
    const target = context.batchRows.find(x => x.row === row);
    if (!target) throw new Error('ไม่พบรายการนี้ในชุดตรวจสต๊อก');
    // ล้างเฉพาะ A, B, E และ K เพื่อรักษาสูตร C, D, F, G, H, I และ J
    [1, 2, 5, 11].forEach(column => {
      const cell = context.sheet.getRange(row, column);
      if (!cell.getFormula()) cell.clearContent();
    });
    SpreadsheetApp.flush();
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}