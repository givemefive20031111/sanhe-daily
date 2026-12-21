/**
 * 三和日課 模版 - 後端程式 (Code.gs) V1.1
 * 資料存放在綁定的 Google 試算表，僅限本人存取
 */

var SHEET_ITEMS = '項目設定';
var SHEET_LOG = '每日紀錄';
var SHEET_HOME = '首頁設定';
var SHEET_COVER = '封面圖片';

var DEFAULT_ITEMS = [];

var DEFAULT_HOME = {
  appName: '三和日課',
  title: '好好過今天',
  tagline: '規律創造價值 50%・跟隨靈感 50%',
  values: '身體和・關係和・財富和',
  footer: '規律是為了創造價值\n留白是為了讓靈感進來',
  lab: '三和人生實驗室'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('三和日課')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheets_() {
  var ss = getSS_();
  var items = ss.getSheetByName(SHEET_ITEMS);
  if (!items) {
    items = ss.insertSheet(SHEET_ITEMS);
    items.appendRow(['id', 'group', 'name', 'order', 'active']);
    DEFAULT_ITEMS.forEach(function (it, i) {
      items.appendRow([it.id, it.group, it.name, i + 1, true]);
    });
    items.setFrozenRows(1);
  }
  var log = ss.getSheetByName(SHEET_LOG);
  if (!log) {
    log = ss.insertSheet(SHEET_LOG);
    log.appendRow(['date', 'checks', 'goal', 'notes', 'updatedAt']);
    log.setFrozenRows(1);
    log.getRange('A:A').setNumberFormat('@');
  }
  var home = ss.getSheetByName(SHEET_HOME);
  if (!home) {
    home = ss.insertSheet(SHEET_HOME);
    home.appendRow(['key', 'value']);
    Object.keys(DEFAULT_HOME).forEach(function (k) {
      home.appendRow([k, DEFAULT_HOME[k]]);
    });
    home.setFrozenRows(1);
  }
  var cover = ss.getSheetByName(SHEET_COVER);
  if (!cover) {
    cover = ss.insertSheet(SHEET_COVER);
    cover.appendRow(['part', 'data']);
    cover.setFrozenRows(1);
  }
  var def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) {
    ss.deleteSheet(def);
  }
  return { items: items, log: log, home: home, cover: cover };
}

function readItems_() {
  var s = ensureSheets_().items;
  var last = s.getLastRow();
  if (last < 2) return [];
  var rows = s.getRange(2, 1, last - 1, 5).getValues();
  return rows.map(function (r) {
    return {
      id: String(r[0]),
      group: String(r[1]),
      name: String(r[2]),
      order: Number(r[3]) || 0,
      active: r[4] === true || String(r[4]).toLowerCase() === 'true'
    };
  });
}

function findLogRow_(sheet, date) {
  var last = sheet.getLastRow();
  if (last < 2) return -1;
  var dates = sheet.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (var i = 0; i < dates.length; i++) {
    if (String(dates[i][0]) === date) return i + 2;
  }
  return -1;
}

/** 取得目前啟用中的項目（依順序） */
function getActiveItems() {
  var items = readItems_().filter(function (i) { return i.active; });
  items.sort(function (a, b) { return a.order - b.order; });
  return items;
}

/** 讀取某一天的資料。若當天有存檔，項目以當時的快照為準 */
function getDay(date) {
  var sheets = ensureSheets_();
  var row = findLogRow_(sheets.log, date);
  var result = { date: date, exists: false, items: [], checked: [], goal: '', notes: '' };
  if (row > 0) {
    var v = sheets.log.getRange(row, 1, 1, 5).getValues()[0];
    var data = {};
    try { data = JSON.parse(v[1] || '{}'); } catch (e) { data = {}; }
    result.exists = true;
    result.items = data.items || [];
    result.checked = data.checked || [];
    result.goal = String(v[2] || '');
    result.notes = String(v[3] || '');
    if (!result.items.length) result.items = getActiveItems();
  } else {
    result.items = getActiveItems();
  }
  return result;
}

/** 儲存某一天。連同當天的項目名稱一起存成快照 */
function saveDay(payload) {
  var lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    var sheets = ensureSheets_();
    var snapshot = JSON.stringify({
      items: payload.items || [],
      checked: payload.checked || []
    });
    var now = new Date();
    var row = findLogRow_(sheets.log, payload.date);
    var values = [[payload.date, snapshot, payload.goal || '', payload.notes || '', now]];
    if (row > 0) {
      sheets.log.getRange(row, 1, 1, 5).setValues(values);
    } else {
      sheets.log.appendRow(values[0]);
      sheets.log.getRange(sheets.log.getLastRow(), 1).setNumberFormat('@').setValue(payload.date);
    }
    return { ok: true, savedAt: now.getTime() };
  } finally {
    lock.releaseLock();
  }
}

/** 儲存項目設定（新增、改名、刪除、排序）。刪除只是停用，不抹掉歷史 */
function saveItems(list) {
  var lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    var s = ensureSheets_().items;
    var existing = readItems_();
    var seen = {};
    var out = [];
    list.forEach(function (it, idx) {
      var id = it.id || ('it_' + Utilities.getUuid().slice(0, 8));
      seen[id] = true;
      out.push([id, it.group, String(it.name || '').trim(), idx + 1, true]);
    });
    existing.forEach(function (e) {
      if (!seen[e.id]) out.push([e.id, e.group, e.name, 9999, false]);
    });
    var last = s.getLastRow();
    if (last > 1) s.getRange(2, 1, last - 1, 5).clearContent();
    if (out.length) s.getRange(2, 1, out.length, 5).setValues(out);
    return { ok: true, items: getActiveItems() };
  } finally {
    lock.releaseLock();
  }
}

/** 取得有紀錄的日期清單（歷史紀錄用） */
function getHistory() {
  var s = ensureSheets_().log;
  var last = s.getLastRow();
  if (last < 2) return [];
  var rows = s.getRange(2, 1, last - 1, 4).getDisplayValues();
  var out = rows.map(function (r) {
    var data = {};
    try { data = JSON.parse(r[1] || '{}'); } catch (e) {}
    var total = (data.items || []).length;
    var done = (data.checked || []).length;
    return { date: r[0], done: done, total: total, hasGoal: !!r[2], hasNotes: !!r[3] };
  });
  out.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  return out;
}

/** 讀取首頁文字設定 */
function getHome() {
  var s = ensureSheets_().home;
  var result = {};
  Object.keys(DEFAULT_HOME).forEach(function (k) { result[k] = DEFAULT_HOME[k]; });
  var last = s.getLastRow();
  if (last >= 2) {
    s.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
      if (r[0] !== '') result[String(r[0])] = String(r[1]);
    });
  }
  return result;
}

/** 儲存首頁文字設定 */
function saveHome(obj) {
  var lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    var s = ensureSheets_().home;
    var out = [];
    Object.keys(DEFAULT_HOME).forEach(function (k) {
      var v = obj && obj[k] !== undefined ? String(obj[k]) : DEFAULT_HOME[k];
      out.push([k, v]);
    });
    var last = s.getLastRow();
    if (last > 1) s.getRange(2, 1, last - 1, 2).clearContent();
    s.getRange(2, 1, out.length, 2).setNumberFormat('@').setValues(out);
    return { ok: true, home: getHome() };
  } finally {
    lock.releaseLock();
  }
}

/** 讀取封面圖片（回傳完整的圖片文字，沒有封面則回傳空字串） */
function getCover() {
  var s = ensureSheets_().cover;
  var last = s.getLastRow();
  if (last < 2) return '';
  var rows = s.getRange(2, 2, last - 1, 1).getValues();
  return rows.map(function (r) { return String(r[0]); }).join('');
}

/** 儲存封面圖片（前端已先壓縮，這裡切成小段存放） */
function saveCover(dataUrl) {
  var lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    dataUrl = String(dataUrl || '');
    if (dataUrl.length > 480000) throw new Error('圖片太大，請換一張較小的圖片');
    var s = ensureSheets_().cover;
    var last = s.getLastRow();
    if (last > 1) s.getRange(2, 1, last - 1, 2).clearContent();
    var size = 40000, rows = [];
    for (var i = 0; i < dataUrl.length; i += size) {
      rows.push([rows.length + 1, dataUrl.substring(i, i + size)]);
    }
    if (rows.length) s.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** 第一次授權與建立資料表時，在編輯器手動執行這個函式 */
function setup() {
  ensureSheets_();
  Logger.log('完成：已建立所有資料分頁');
}
