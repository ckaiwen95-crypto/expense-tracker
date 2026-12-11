/**
 * 輕記帳 - Google Apps Script 後端 API (Code.gs)
 *
 * 部署步驟：
 * 1. 在 Google 試算表點「擴充功能」→「Apps Script」
 * 2. 貼上本程式並儲存
 * 3. （選用）修改下方 SECRET_TOKEN 為自訂密鑰
 * 4. 點「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 複製部署後的網頁應用程式 URL，貼回「輕記帳」網頁的「試算表設定」中
 */

const SHEET_NAME = 'Expenses';
const SECRET_TOKEN = ''; // 選填：設定自訂密碼可防止未經授權的讀寫，需與網頁端設定相同

const HEADERS = [
  'id',
  'date',
  'item',
  'amount',
  'category',
  'payment',
  'note',
  'createdAt',
  'updatedAt',
];

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!verifyToken_(params.token || '')) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid token' });
    }

    const action = params.action || 'list';
    if (action === 'ping') {
      const sheet = getOrCreateSheet_();
      return jsonResponse_({
        ok: true,
        message: 'Connected',
        sheetName: sheet.getName(),
        count: Math.max(0, sheet.getLastRow() - 1),
      });
    }

    if (action === 'list') {
      const records = readAllRecords_();
      return jsonResponse_({ ok: true, records: records });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    if (!verifyToken_(payload.token || '')) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid token' });
    }

    const action = payload.action || '';

    if (action === 'upsert' && payload.record) {
      upsertRecords_([payload.record]);
      return jsonResponse_({ ok: true, action: 'upsert' });
    }

    if (action === 'delete' && payload.id) {
      deleteRecordsByIds_([String(payload.id)]);
      return jsonResponse_({ ok: true, action: 'delete' });
    }

    if (action === 'batchSync' && Array.isArray(payload.ops)) {
      const upserts = [];
      const deletes = [];
      for (let i = 0; i < payload.ops.length; i++) {
        const op = payload.ops[i];
        if (op.type === 'upsert' && op.record) {
          upserts.push(op.record);
        } else if (op.type === 'delete' && op.id) {
          deletes.push(String(op.id));
        }
      }
      if (upserts.length) upsertRecords_(upserts);
      if (deletes.length) deleteRecordsByIds_(deletes);
      return jsonResponse_({ ok: true, action: 'batchSync', processed: payload.ops.length });
    }

    if (action === 'replaceAll' && Array.isArray(payload.records)) {
      replaceAllRecords_(payload.records);
      return jsonResponse_({ ok: true, action: 'replaceAll', count: payload.records.length });
    }

    return jsonResponse_({ ok: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function verifyToken_(token) {
  if (!SECRET_TOKEN) return true;
  return String(token) === String(SECRET_TOKEN);
}

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#0f766e');
    headerRange.setFontColor('#ffffff');
    sheet.setColumnWidth(1, 170);
    sheet.setColumnWidth(2, 110);
    sheet.setColumnWidth(3, 180);
    sheet.setColumnWidth(4, 100);
    sheet.setColumnWidth(5, 100);
    sheet.setColumnWidth(6, 110);
    sheet.setColumnWidth(7, 180);
    sheet.setColumnWidth(8, 175);
    sheet.setColumnWidth(9, 175);
  }
  return sheet;
}

function normalizeDateCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val || '').slice(0, 10);
}

function readAllRecords_() {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const records = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (!row[0] && !row[2]) continue;
    records.push({
      id: String(row[0]),
      date: normalizeDateCell_(row[1]),
      item: String(row[2] || ''),
      amount: Number(row[3]) || 0,
      category: String(row[4] || '其他'),
      payment: String(row[5] || '現金'),
      note: String(row[6] || ''),
      createdAt: String(row[7] || ''),
      updatedAt: String(row[8] || ''),
    });
  }
  return records;
}

function recordToRow_(rec) {
  return [
    String(rec.id || ''),
    String(rec.date || ''),
    String(rec.item || ''),
    Number(rec.amount) || 0,
    String(rec.category || '其他'),
    String(rec.payment || '現金'),
    String(rec.note || ''),
    String(rec.createdAt || ''),
    String(rec.updatedAt || ''),
  ];
}

function upsertRecords_(records) {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  const idToRowIndex = {};

  if (lastRow > 1) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const id = String(ids[i][0] || '');
      if (id) idToRowIndex[id] = i + 2;
    }
  }

  const rowsToAppend = [];
  for (let i = 0; i < records.length; i++) {
    const rec = records[i];
    const rowValues = recordToRow_(rec);
    const existingRow = idToRowIndex[String(rec.id)];
    if (existingRow) {
      sheet.getRange(existingRow, 1, 1, HEADERS.length).setValues([rowValues]);
    } else {
      rowsToAppend.push(rowValues);
    }
  }

  if (rowsToAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToAppend.length, HEADERS.length).setValues(rowsToAppend);
    sheet.getRange(startRow, 2, rowsToAppend.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 4, rowsToAppend.length, 1).setNumberFormat('#,##0');
  }
}

function deleteRecordsByIds_(idsToDelete) {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  const deleteSet = {};
  for (let i = 0; i < idsToDelete.length; i++) {
    deleteSet[String(idsToDelete[i])] = true;
  }

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  // Delete bottom-up so row indices stay accurate
  for (let i = ids.length - 1; i >= 0; i--) {
    const id = String(ids[i][0] || '');
    if (deleteSet[id]) {
      sheet.deleteRow(i + 2);
    }
  }
}

function replaceAllRecords_(records) {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, HEADERS.length).clearContent();
  }
  if (!records || records.length === 0) return;

  const rows = records.map(recordToRow_);
  sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
  sheet.getRange(2, 2, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 4, rows.length, 1).setNumberFormat('#,##0');
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
