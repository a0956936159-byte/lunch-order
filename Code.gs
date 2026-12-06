/**
 * 辦公室每日午餐訂飯系統：Google Apps Script 後端
 *
 * 部署步驟：
 * 1. 新增一份 Google 試算表 → 擴充功能 → Apps Script，把本檔內容整份貼上並儲存。
 * 2. 右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *      執行身分：我
 *      誰可以存取：任何人
 * 3. 第一次會要求授權，按允許。
 * 4. 複製部署後的網址（https://script.google.com/macros/s/.../exec），
 *    貼到 lunch-order.html 頂部的 const GAS_API_URL = "..."; 即可。
 * 5. 之後修改程式碼要「管理部署作業 → 編輯 → 版本選新版本」才會生效。
 *
 * 試算表會自動建立兩個工作表：
 *   Orders   ：訂單明細（id, time, name, dept, item, price, tags, note, total, status）
 *   Settings ：A1 存設定 JSON（店家清單與各店菜單、截止時間、收款資訊），A2 存 LINE Pay 收款碼圖片
 */

const ORDER_SHEET = 'Orders';
const SETTINGS_SHEET = 'Settings';
const HEADERS = ['id', 'time', 'name', 'dept', 'item', 'price', 'tags', 'note', 'total', 'status'];

/* ---------- GET：讀取設定與全部訂單 ---------- */
function doGet(e) {
  try {
    return json_({ settings: readSettings_(), orders: readOrders_() });
  } catch (err) {
    return json_({ error: String(err) });
  }
}

/* ---------- POST：寫入（前端用 text/plain 送 JSON，避免 CORS 預檢） ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    switch (body.action) {
      case 'addOrder':     appendOrders_([body.order]); break;
      case 'addOrders':    appendOrders_(body.orders || []); break;
      case 'updateStatus': updateStatus_(body.id, body.status); break;
      case 'deleteOrder':  deleteOrder_(body.id); break;
      case 'clearOrders':  clearOrders_(); break;
      case 'saveSettings': saveSettings_(body.settings); break;
      default: throw new Error('未知的 action：' + body.action);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 工具 ---------- */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (name === ORDER_SHEET) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#fed7aa');
    }
  }
  return sh;
}

function readOrders_() {
  const sh = sheet_(ORDER_SHEET);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return rows.filter(r => r[0]).map(r => {
    const o = {};
    HEADERS.forEach((h, i) => o[h] = r[i]);
    o.time = o.time instanceof Date ? o.time.toISOString() : String(o.time);
    o.tags = o.tags ? String(o.tags).split('、').filter(String) : [];
    o.price = Number(o.price) || 0;
    o.total = Number(o.total) || 0;
    return o;
  });
}

function appendOrders_(orders) {
  if (!orders.length) return;
  const sh = sheet_(ORDER_SHEET);
  const rows = orders.map(o => HEADERS.map(h => h === 'tags' ? (o.tags || []).join('、') : (o[h] ?? '')));
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
}

function findRow_(id) {
  const sh = sheet_(ORDER_SHEET);
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const idx = ids.indexOf(String(id));
  return idx === -1 ? -1 : idx + 2;
}

function updateStatus_(id, status) {
  const row = findRow_(id);
  if (row === -1) throw new Error('找不到訂單 ' + id);
  sheet_(ORDER_SHEET).getRange(row, HEADERS.indexOf('status') + 1).setValue(status);
}

function deleteOrder_(id) {
  const row = findRow_(id);
  if (row !== -1) sheet_(ORDER_SHEET).deleteRow(row);
}

function clearOrders_() {
  const sh = sheet_(ORDER_SHEET);
  const last = sh.getLastRow();
  if (last > 1) sh.deleteRows(2, last - 1);
}

function readSettings_() {
  const sh = sheet_(SETTINGS_SHEET);
  const v = sh.getRange('A1').getValue();
  if (!v) return null;
  let settings;
  try { settings = JSON.parse(v); } catch (e) { return null; }
  const img = sh.getRange('A2').getValue();
  if (img) settings.linePayImg = String(img);
  return settings;
}

/** A1：設定 JSON（店家清單、各店菜單、截止時間、收款帳號）；A2：LINE Pay 收款碼圖片 */
function saveSettings_(settings) {
  const copy = Object.assign({}, settings || {});
  const img = copy.linePayImg || '';
  delete copy.linePayImg;
  const text = JSON.stringify(copy);
  if (text.length > 49000) throw new Error('店家與菜單資料過多，請刪掉不用的店家');
  if (img.length > 49000) throw new Error('LINE Pay 圖片太大，請換小一點的圖');
  const sh = sheet_(SETTINGS_SHEET);
  sh.getRange('A1').setValue(text);
  sh.getRange('A2').setValue(img);
}
