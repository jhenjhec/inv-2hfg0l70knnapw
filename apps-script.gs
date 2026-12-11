/**
 * 動產移交點收：雲端同步後端（Google Apps Script 網頁應用程式）
 *
 * 試算表「動產移交點收紀錄」：
 *   items   工作表 = 移交清冊（232 項），網頁開啟時才向這裡讀取，公開網頁本身不含任何清冊資料
 *   records 工作表 = 打勾／備註紀錄
 *
 * 通行密碼：存在「專案設定 → 指令碼屬性」的 ACCESS_KEY。
 *   每個請求都要帶正確的 key，否則回傳 {ok:false,status:403,error:'forbidden'}，不給任何資料。
 *   （Apps Script 網頁應用程式無法改 HTTP 狀態碼，所以 403 寫在 JSON 的 status 欄位。）
 *
 * POST（Content-Type: text/plain，內容為 JSON）
 *   {key, action:'items'}                 → {ok, items:[[…22 欄…], …]}（含尋寶模式的「尋找提示、圖示、類別序」）
 *   {key, action:'records'}               → {ok, now, records:[…]}
 *   {key, action:'upsert', records:[…]}   → 依 key 新增或更新；時間 t 較新的才覆蓋
 *   {key, action:'putItems', items:[…]}   → 整份清冊覆蓋寫入 items 工作表（管理用）
 * GET  ?key=…                             → 同 records（相容用；網頁本身只用 POST，避免密碼出現在網址）
 *
 * ── 部署步驟 ──
 * 1. https://script.google.com → 新專案，貼上本檔，儲存。
 * 2. 執行 setup 一次並授權（會建立試算表）。
 * 3. 左側齒輪「專案設定」→ 最下方「指令碼屬性」→ 新增屬性：ACCESS_KEY = 你的通行密碼 → 儲存。
 * 4. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、誰可以存取「所有人」→ 部署，複製 /exec 網址。
 * 5. 網址放進點收網頁的 sync_url.txt，重新 build。
 * 6. 用 putItems 把清冊寫進 items 工作表（或直接把清冊貼進 items 工作表，第一列為欄名）。
 * 之後修改程式：部署 → 管理部署作業 → 編輯（鉛筆）→ 版本選「新版本」→ 部署，網址不變。
 */

var SHEET_NAME = 'records';
var ITEMS_NAME = 'items';
var HEAD = ['key', 'type', 'no', 'n', 'ticked', 't', 'device', 'how', 'raw', 'actual', 'note', 'updated'];
var ITEM_HEAD = ['頁', '項次', '分類編號', '分號起', '分號迄', '財產名稱', '廠牌', '型式', '會計科目', '年限',
  '數量', '單位', '單價', '總價', '購置日期', '存置地點', '印刷備註', '主任註記', '場所分類',
  '尋找提示', '圖示', '類別序'];
var ITEM_NUM = [0, 1, 3, 4, 9, 10, 12, 13, 21];

function setup() {
  var sh = sheet_();
  Logger.log('試算表：' + sh.getParent().getUrl());
  Logger.log('ACCESS_KEY 已設定：' + !!PropertiesService.getScriptProperties().getProperty('ACCESS_KEY'));
}

function ss_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  var ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('動產移交點收紀錄');
    props.setProperty('SHEET_ID', ss.getId());
  }
  return ss;
}

function sheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets()[0];
    if (sh.getName() === ITEMS_NAME) sh = ss.insertSheet(SHEET_NAME);
    sh.setName(SHEET_NAME);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function itemsSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(ITEMS_NAME);
  if (!sh) {
    sh = ss.insertSheet(ITEMS_NAME);
    sh.getRange(1, 1, 1, ITEM_HEAD.length).setValues([ITEM_HEAD]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(sh, width) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, width).getValues();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function deny_() {
  Utilities.sleep(400);
  return json_({ ok: false, status: 403, error: 'forbidden' });
}

// 比對通行密碼（長度與每個字元都比完，不提早結束）
function authorized_(k) {
  var s = PropertiesService.getScriptProperties().getProperty('ACCESS_KEY');
  if (!s || typeof k !== 'string' || k.length !== s.length) return false;
  var diff = 0;
  for (var i = 0; i < s.length; i++) diff |= s.charCodeAt(i) ^ k.charCodeAt(i);
  return diff === 0;
}

// 避免把條碼字串當成試算表公式
function safe_(v) {
  v = v == null ? '' : String(v).slice(0, 300);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function records_() {
  return rows_(sheet_(), HEAD.length).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return {
      key: String(r[0]), type: String(r[1] || 'unit'), no: Number(r[2]),
      n: r[3] === '' ? null : Number(r[3]),
      ticked: r[4] === true || String(r[4]).toUpperCase() === 'TRUE',
      t: Number(r[5]) || 0, device: String(r[6]), how: String(r[7]), raw: String(r[8]),
      actual: String(r[9]), note: String(r[10])
    };
  });
}

function items_() {
  return rows_(itemsSheet_(), ITEM_HEAD.length).filter(function (r) { return r[1] !== ''; }).map(function (r) {
    return r.map(function (v, i) { return ITEM_NUM.indexOf(i) >= 0 ? (v === '' ? 0 : Number(v)) : String(v); });
  });
}

function putItems_(items) {
  var sh = itemsSheet_();
  sh.clearContents();
  sh.getRange(1, 1, 1, ITEM_HEAD.length).setValues([ITEM_HEAD]);
  if (items.length) {
    var rng = sh.getRange(2, 1, items.length, ITEM_HEAD.length);
    rng.setNumberFormat('@');
    rng.setValues(items.map(function (r) {
      var row = [];
      for (var i = 0; i < ITEM_HEAD.length; i++) row.push(r[i] == null ? '' : String(r[i]));
      return row;
    }));
  }
  return items.length;
}

function upsert_(list) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_();
    var data = rows_(sh, HEAD.length);
    var idx = {};
    data.forEach(function (r, i) { idx[String(r[0])] = i; });
    var results = [];
    list.forEach(function (rec) {
      if (!rec || !rec.key || !/^[un]\d+(_\d+)?$/.test(String(rec.key))) return;
      var t = Number(rec.t) || Date.now();
      var row = [String(rec.key), rec.type === 'note' ? 'note' : 'unit', Number(rec.no) || '',
        rec.n == null ? '' : Number(rec.n), !!rec.ticked, t, safe_(rec.device), safe_(rec.how),
        safe_(rec.raw), safe_(rec.actual), safe_(rec.note), new Date()];
      if (Object.prototype.hasOwnProperty.call(idx, row[0])) {
        var i = idx[row[0]];
        if ((Number(data[i][5]) || 0) > t) { results.push({ key: row[0], kept: 'server' }); return; }
        sh.getRange(i + 2, 1, 1, HEAD.length).setValues([row]);
        data[i] = row;
      } else {
        sh.appendRow(row);
        idx[row[0]] = data.length;
        data.push(row);
      }
      results.push({ key: row[0], ok: true });
    });
    return results;
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  if (!authorized_(e && e.parameter ? e.parameter.key : '')) return deny_();
  return json_({ ok: true, now: Date.now(), records: records_() });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return deny_(); }
  if (!body || !authorized_(body.key)) return deny_();
  var action = body.action || (body.records ? 'upsert' : 'records');
  if (action === 'items') return json_({ ok: true, items: items_() });
  if (action === 'records') return json_({ ok: true, now: Date.now(), records: records_() });
  if (action === 'upsert') {
    var list = Array.isArray(body.records) ? body.records : [];
    return json_({ ok: true, results: upsert_(list) });
  }
  if (action === 'putItems' && Array.isArray(body.items)) return json_({ ok: true, count: putItems_(body.items) });
  return json_({ ok: false, error: 'unknown action' });
}
