/**
 * 00631L 正二存股達標結算日曆 - Google Sheets 資料庫後端 (Google Apps Script)
 *
 * 部署方式：
 * 1. 開啟一個新的 Google 試算表 (https://sheets.new)
 * 2. 點選上方選單「擴充功能」→「Apps Script」
 * 3. 將本檔案程式碼完整貼入編輯器並儲存
 * 4. 點選右上角「部署」→「新增部署作業」
 * 5. 類型選擇「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 6. 點選「部署」並授權後，複製「網頁應用程式網址 (URL)」
 * 7. 回到正二日曆網頁 → 點選右上角 ⚙️ 設定 → 貼上該網址即可自動同步！
 */

const SHEET_SETTINGS = 'Settings';
const SHEET_RECORDS = 'Records';

// 🔐 寫入密碼：請直接在 Google Apps Script 編輯器裡改成你自己的密碼（切勿把真實密碼上傳到公開 GitHub！）
const WRITE_PASSWORD = 'CHANGE_ME_PASSWORD';

/**
 * 確保工作表與標題列存在
 */
function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
    settingsSheet.appendRow(['key', 'value', 'updatedAt']);
    settingsSheet.setFrozenRows(1);
    settingsSheet.getRange('A1:C1').setFontWeight('bold').setBackground('#FEF3C7');
  }

  let recordsSheet = ss.getSheetByName(SHEET_RECORDS);
  if (!recordsSheet) {
    recordsSheet = ss.insertSheet(SHEET_RECORDS);
    recordsSheet.appendRow(['date', 'shares', 'price', 'amount', 'note', 'updatedAt']);
    recordsSheet.setFrozenRows(1);
    recordsSheet.getRange('A1:F1').setFontWeight('bold').setBackground('#FEF3C7');
  }

  return { settingsSheet, recordsSheet };
}

/**
 * 讀取完整資料 (GET) - 需驗證同步密碼
 */
function doGet(e) {
  try {
    const reqPwd = (e && e.parameter && e.parameter.password) ? String(e.parameter.password) : '';
    if (reqPwd !== String(WRITE_PASSWORD)) {
      return jsonResponse_({ ok: false, error: 'UNAUTHORIZED' });
    }
    const { settingsSheet, recordsSheet } = ensureSheets_();
    const data = readAllData_(settingsSheet, recordsSheet);
    return jsonResponse_({ ok: true, data: data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

/**
 * 寫入資料 (POST)
 * 注意：前端使用 text/plain 傳送 JSON 字串以避免 CORS Preflight
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const { settingsSheet, recordsSheet } = ensureSheets_();
    const body = JSON.parse(e.postData.contents || '{}');

    // 🔐 驗證寫入密碼，防止未授權修改試算表
    if (String(body.password || '') !== String(WRITE_PASSWORD)) {
      return jsonResponse_({ ok: false, error: 'UNAUTHORIZED' });
    }

    const action = body.action || 'syncAll';

    if (action === 'syncAll' && body.data) {
      writeSettings_(settingsSheet, body.data);
      writeAllRecords_(recordsSheet, body.data.records || {});
    } else if (action === 'saveSettings' && body.data) {
      writeSettings_(settingsSheet, body.data);
    } else if (action === 'saveRecord' && body.date && body.record) {
      upsertRecord_(recordsSheet, body.date, body.record);
    } else if (action === 'deleteRecord' && body.date) {
      deleteRecord_(recordsSheet, body.date);
    } else {
      return jsonResponse_({ ok: false, error: 'Unsupported action: ' + action });
    }

    const updated = readAllData_(settingsSheet, recordsSheet);
    return jsonResponse_({ ok: true, data: updated });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function readAllData_(settingsSheet, recordsSheet) {
  const settingsValues = settingsSheet.getDataRange().getValues();
  const settingsMap = {};
  for (let i = 1; i < settingsValues.length; i++) {
    const key = String(settingsValues[i][0] || '').trim();
    if (key) {
      settingsMap[key] = settingsValues[i][1];
    }
  }

  const recordsValues = recordsSheet.getDataRange().getValues();
  const records = {};
  for (let i = 1; i < recordsValues.length; i++) {
    const rawDate = recordsValues[i][0];
    if (!rawDate) continue;
    const dateStr = formatDateKey_(rawDate);
    const shares = Number(recordsValues[i][1]);
    const price = Number(recordsValues[i][2]);
    const note = String(recordsValues[i][4] || '');
    if (dateStr && shares > 0) {
      records[dateStr] = {
        shares: shares,
        price: price,
        note: note
      };
    }
  }

  const hasSettings = Object.keys(settingsMap).length > 0;
  return {
    initialized: hasSettings || Object.keys(records).length > 0,
    symbol: settingsMap.symbol !== undefined ? String(settingsMap.symbol) : '00631L',
    symbolName: settingsMap.symbolName !== undefined ? String(settingsMap.symbolName) : '元大台灣50正2',
    baseShares: settingsMap.baseShares !== undefined ? Number(settingsMap.baseShares) : 26000,
    baseAvgPrice: settingsMap.baseAvgPrice !== undefined ? Number(settingsMap.baseAvgPrice) : 34.59,
    targetShares: settingsMap.targetShares !== undefined ? Number(settingsMap.targetShares) : 55000,
    targetDate: settingsMap.targetDate !== undefined ? formatDateKey_(settingsMap.targetDate) : '2028-01-01',
    currentPrice: settingsMap.currentPrice !== undefined ? Number(settingsMap.currentPrice) : 34.59,
    soundEnabled: settingsMap.soundEnabled !== undefined ? String(settingsMap.soundEnabled) !== 'false' : true,
    records: records
  };
}

function writeSettings_(sheet, data) {
  const now = new Date().toISOString();
  const keys = [
    'symbol',
    'symbolName',
    'baseShares',
    'baseAvgPrice',
    'targetShares',
    'targetDate',
    'currentPrice',
    'soundEnabled'
  ];

  const rows = [['key', 'value', 'updatedAt']];
  keys.forEach(function (k) {
    if (data[k] !== undefined) {
      rows.push([k, data[k], now]);
    }
  });

  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  sheet.getRange('A1:C1').setFontWeight('bold').setBackground('#FEF3C7');
}

function writeAllRecords_(sheet, recordsObj) {
  const now = new Date().toISOString();
  const dates = Object.keys(recordsObj || {}).sort();
  const rows = [['date', 'shares', 'price', 'amount', 'note', 'updatedAt']];

  dates.forEach(function (dateKey) {
    const rec = recordsObj[dateKey];
    if (!rec || Number(rec.shares) <= 0) return;
    const shares = Number(rec.shares);
    const price = Number(rec.price);
    const amount = Math.round(shares * price);
    rows.push(["'" + dateKey, shares, price, amount, String(rec.note || ''), now]);
  });

  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 6).setValues(rows);
  sheet.getRange('A1:F1').setFontWeight('bold').setBackground('#FEF3C7');
}

function upsertRecord_(sheet, dateKey, rec) {
  const now = new Date().toISOString();
  const values = sheet.getDataRange().getValues();
  const shares = Number(rec.shares);
  const price = Number(rec.price);
  const amount = Math.round(shares * price);
  const note = String(rec.note || '');

  for (let i = 1; i < values.length; i++) {
    if (formatDateKey_(values[i][0]) === dateKey) {
      sheet.getRange(i + 1, 1, 1, 6).setValues([["'" + dateKey, shares, price, amount, note, now]]);
      return;
    }
  }
  sheet.appendRow(["'" + dateKey, shares, price, amount, note, now]);
}

function deleteRecord_(sheet, dateKey) {
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (formatDateKey_(values[i][0]) === dateKey) {
      sheet.deleteRow(i + 1);
    }
  }
}

function formatDateKey_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val || '').replace(/^'/, '').trim();
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
