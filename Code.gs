const MATERIALS = [
  'MMA',
  'MMA聚脂',
  'PMMA粉',
  '2號',
  '3號',
  '4號',
  '氫氧化鈣',
  'ATH',
  '色膏',
  '硬化劑',
];

const RECORD_SHEET_NAME = '庫存紀錄';
const CURRENT_SHEET_NAME = '目前庫存';

const RECORD_HEADERS = [
  '日期',
  '原料名稱',
  '開工庫存kg',
  '初始庫存kg',
  '今日進料kg',
  '今日使用量kg',
  '收工庫存kg',
  '填寫人',
  '備註',
  '建立時間',
];

const CURRENT_HEADERS = [
  '原料名稱',
  '目前庫存kg',
  '最後更新日期',
  '最後填寫人',
  '最後建立時間',
];

function doGet() {
  ensureSheets_();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('每日原料庫存管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getInitialData() {
  ensureSheets_();
  return {
    materials: MATERIALS,
    inventory: getInventory_(),
    today: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
  };
}

function submitBatchInventoryRecords(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    ensureSheets_();

    const batch = normalizeAndValidateBatchPayload_(payload);
    const inventory = getInventory_();
    const rows = [];
    const updates = [];
    const createdAt = new Date();

    MATERIALS.forEach((materialName) => {
      const itemData = batch.itemsByMaterial[materialName];
      const currentItem = inventory[materialName];
      const isFirstRecord = !currentItem || currentItem.currentStockKg === null;

      if (isFirstRecord && itemData.initialStockKg === null) {
        throw new Error(`${materialName} 尚未建立庫存，請輸入初始庫存。`);
      }

      const openingStock = isFirstRecord ? itemData.initialStockKg : currentItem.currentStockKg;
      const closingStock = roundNumber_(openingStock + itemData.inboundKg - itemData.usedKg);

      if (closingStock < 0) {
        throw new Error(`${materialName} 庫存不足，使用量不可大於目前庫存加今日進料。`);
      }

      rows.push([
        batch.date,
        materialName,
        openingStock,
        isFirstRecord ? itemData.initialStockKg : '',
        itemData.inboundKg,
        itemData.usedKg,
        closingStock,
        batch.person,
        batch.note,
        createdAt,
      ]);

      updates.push({
        materialName,
        currentStockKg: closingStock,
        lastDate: batch.date,
        lastPerson: batch.person,
        lastCreatedAt: createdAt,
      });
    });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const recordSheet = ss.getSheetByName(RECORD_SHEET_NAME);
    const currentSheet = ss.getSheetByName(CURRENT_SHEET_NAME);
    const startRow = recordSheet.getLastRow() + 1;

    recordSheet.getRange(startRow, 1, rows.length, RECORD_HEADERS.length).setValues(rows);
    updates.forEach((update) => upsertCurrentInventory_(currentSheet, update));

    return {
      ok: true,
      message: '今日原料庫存已全部送出成功',
      inventory: getInventory_(),
    };
  } finally {
    lock.releaseLock();
  }
}

function submitInventoryRecord(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    ensureSheets_();

    const data = normalizeAndValidateSinglePayload_(payload);
    const inventory = getInventory_();
    const currentItem = inventory[data.materialName];
    const isFirstRecord = !currentItem || currentItem.currentStockKg === null;

    if (isFirstRecord && data.initialStockKg === null) {
      throw new Error('第一次建立此原料時，請輸入初始庫存。');
    }

    const openingStock = isFirstRecord ? data.initialStockKg : currentItem.currentStockKg;
    const closingStock = roundNumber_(openingStock + data.inboundKg - data.usedKg);

    if (closingStock < 0) {
      throw new Error('使用量不可大於目前庫存加今日進料。');
    }

    const createdAt = new Date();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const recordSheet = ss.getSheetByName(RECORD_SHEET_NAME);
    const currentSheet = ss.getSheetByName(CURRENT_SHEET_NAME);

    recordSheet.appendRow([
      data.date,
      data.materialName,
      openingStock,
      isFirstRecord ? data.initialStockKg : '',
      data.inboundKg,
      data.usedKg,
      closingStock,
      data.person,
      data.note,
      createdAt,
    ]);

    upsertCurrentInventory_(currentSheet, {
      materialName: data.materialName,
      currentStockKg: closingStock,
      lastDate: data.date,
      lastPerson: data.person,
      lastCreatedAt: createdAt,
    });

    return {
      ok: true,
      message: '送出成功。',
      inventory: getInventory_(),
    };
  } finally {
    lock.releaseLock();
  }
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = getOrCreateSheet_(ss, RECORD_SHEET_NAME);
  const currentSheet = getOrCreateSheet_(ss, CURRENT_SHEET_NAME);

  ensureHeader_(recordSheet, RECORD_HEADERS);
  ensureHeader_(currentSheet, CURRENT_HEADERS);
  ensureCurrentMaterialRows_(currentSheet);
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function ensureHeader_(sheet, headers) {
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  const existing = headerRange.getValues()[0];
  const needsHeader = headers.some((header, index) => existing[index] !== header);

  if (needsHeader) {
    headerRange.setValues([headers]);
    sheet.setFrozenRows(1);
  }
}

function ensureCurrentMaterialRows_(sheet) {
  const lastRow = sheet.getLastRow();
  const existingNames = lastRow < 2
    ? []
    : sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();

  MATERIALS.forEach((materialName) => {
    if (!existingNames.includes(materialName)) {
      sheet.appendRow([materialName, '', '', '', '']);
    }
  });
}

function getInventory_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CURRENT_SHEET_NAME);
  const lastRow = sheet.getLastRow();
  const inventory = {};

  MATERIALS.forEach((materialName) => {
    inventory[materialName] = {
      materialName,
      currentStockKg: null,
      lastDate: '',
      lastPerson: '',
      lastCreatedAt: '',
    };
  });

  if (lastRow < 2) {
    return inventory;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, CURRENT_HEADERS.length).getValues();
  values.forEach((row) => {
    const materialName = row[0];
    if (!MATERIALS.includes(materialName)) {
      return;
    }

    inventory[materialName] = {
      materialName,
      currentStockKg: row[1] === '' ? null : Number(row[1]),
      lastDate: formatDateValue_(row[2]),
      lastPerson: row[3] || '',
      lastCreatedAt: formatDateTimeValue_(row[4]),
    };
  });

  return inventory;
}

function upsertCurrentInventory_(sheet, data) {
  const lastRow = sheet.getLastRow();
  const values = lastRow < 2
    ? []
    : sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  const rowIndex = values.indexOf(data.materialName);
  const targetRow = rowIndex === -1 ? lastRow + 1 : rowIndex + 2;

  sheet.getRange(targetRow, 1, 1, CURRENT_HEADERS.length).setValues([[
    data.materialName,
    data.currentStockKg,
    data.lastDate,
    data.lastPerson,
    data.lastCreatedAt,
  ]]);
}

function normalizeAndValidateBatchPayload_(payload) {
  const data = payload || {};
  const date = String(data.date || '').trim();
  const person = String(data.person || '').trim();
  const note = String(data.note || '').trim();
  const items = Array.isArray(data.items) ? data.items : [];
  const itemsByMaterial = {};

  if (!date) {
    throw new Error('請選擇日期。');
  }

  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    throw new Error('日期格式不正確。');
  }

  if (!person) {
    throw new Error('請輸入填寫人。');
  }

  items.forEach((item) => {
    const materialName = String((item && item.materialName) || '').trim();
    if (!MATERIALS.includes(materialName)) {
      return;
    }

    itemsByMaterial[materialName] = {
      materialName,
      initialStockKg: parseNullableNonNegativeNumber_(item.initialStockKg, `${materialName} 初始庫存`),
      usedKg: parseOptionalNonNegativeNumber_(item.usedKg, `${materialName} 今日使用量`),
      inboundKg: parseOptionalNonNegativeNumber_(item.inboundKg, `${materialName} 今日進料`),
    };
  });

  MATERIALS.forEach((materialName) => {
    if (!itemsByMaterial[materialName]) {
      itemsByMaterial[materialName] = {
        materialName,
        initialStockKg: null,
        usedKg: 0,
        inboundKg: 0,
      };
    }
  });

  return {
    date,
    person,
    note,
    itemsByMaterial,
  };
}

function normalizeAndValidateSinglePayload_(payload) {
  const data = payload || {};
  const date = String(data.date || '').trim();
  const materialName = String(data.materialName || '').trim();
  const person = String(data.person || '').trim();
  const note = String(data.note || '').trim();
  const usedKg = parseOptionalNonNegativeNumber_(data.usedKg, '今日使用量');
  const inboundKg = parseOptionalNonNegativeNumber_(data.inboundKg, '今日進料');
  const initialStockKg = parseNullableNonNegativeNumber_(data.initialStockKg, '初始庫存');

  if (!date) {
    throw new Error('請選擇日期。');
  }

  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    throw new Error('日期格式不正確。');
  }

  if (!MATERIALS.includes(materialName)) {
    throw new Error('請選擇原料名稱。');
  }

  if (!person) {
    throw new Error('請輸入填寫人。');
  }

  return {
    date,
    materialName,
    person,
    note,
    usedKg,
    inboundKg,
    initialStockKg,
  };
}

function parseOptionalNonNegativeNumber_(value, fieldName) {
  if (value === '' || value === null || value === undefined) {
    return 0;
  }
  return parseNonNegativeNumber_(value, fieldName);
}

function parseNullableNonNegativeNumber_(value, fieldName) {
  if (value === '' || value === null || value === undefined) {
    return null;
  }
  return parseNonNegativeNumber_(value, fieldName);
}

function parseNonNegativeNumber_(value, fieldName) {
  const numberValue = Number(value);
  if (!Number.isFinite(numberValue)) {
    throw new Error(`${fieldName}必須是數字。`);
  }

  if (numberValue < 0) {
    throw new Error(`${fieldName}不可為負數。`);
  }

  return roundNumber_(numberValue);
}

function roundNumber_(value) {
  return Math.round((Number(value) + Number.EPSILON) * 1000) / 1000;
}

function formatDateValue_(value) {
  if (!value) {
    return '';
  }

  if (Object.prototype.toString.call(value) === '[object Date]') {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }

  return String(value);
}

function formatDateTimeValue_(value) {
  if (!value) {
    return '';
  }

  if (Object.prototype.toString.call(value) === '[object Date]') {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }

  return String(value);
}
