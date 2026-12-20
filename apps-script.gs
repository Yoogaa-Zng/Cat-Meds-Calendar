// ── 貓咪餵藥記錄 - Google Apps Script ──────────────────────────────────────
// 貼到 Google Sheets 的 Apps Script 編輯器後，部署為「網頁應用程式」
// 執行身分：我，存取權：所有人
// 更新程式後：部署 → 管理部署作業 → 編輯 → 版本選「新版本」→ 部署（網址不變）

// 欄位：A 日期｜B 早上吃藥｜C 晚上吃藥｜D 嘔吐次數｜E 喘氣｜F 打針時間｜G 早上呼吸｜H 晚上呼吸｜I 備註
var HEADERS   = ['date', 'am', 'pm', 'vomit', 'pant', 'inj', 'brAm', 'brPm', 'note'];
var COL       = { am: 2, pm: 3, vomit: 4, vomitN: 4, pant: 5, inj: 6, brAm: 7, brPm: 8, note: 9 };
var TEXT_COLS = [6, 9];   // 打針時間與備註要存成純文字（不然 08:00 會被 Sheets 自動轉成時間）

function doGet(e) {
  var action   = e.parameter.action;
  var callback = e.parameter.callback; // JSONP 支援（手機瀏覽器用）
  // 只接受合法的函式名稱，避免有人塞入任意程式碼
  if (callback && !/^[A-Za-z_$][\w$.]{0,63}$/.test(callback)) callback = null;
  var data;

  try {
    if (action === 'getAll') data = getAllRecordsData();
    else if (action === 'set') data = setRecordData(
      e.parameter.date,
      e.parameter.period,
      e.parameter.value
    );
    else data = { error: 'Unknown action' };
  } catch (err) {
    data = { error: err.toString() };
  }

  var json = JSON.stringify(data);
  if (callback) {
    // JSONP：包在 callback 函式內，讓手機瀏覽器可跨域讀取
    return ContentService
      .createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

// 把網址送來的文字轉成要寫進試算表的值；格式不對就丟錯誤，不寫垃圾進去
function parseValue(period, raw) {
  raw = raw == null ? '' : String(raw);
  if (period === 'am' || period === 'pm' || period === 'pant') return raw === '1';
  if (period === 'vomit') return raw === '1' ? 1 : 0;   // 舊版 App：有／沒有
  if (period === 'vomitN') {                            // 新版 App：次數
    if (!/^\d{1,2}$/.test(raw)) throw new Error('Invalid vomit count: ' + raw);
    return +raw;
  }
  if (period === 'inj') {
    if (raw !== '' && !/^\d{2}:\d{2}(,\d{2}:\d{2})*$/.test(raw)) throw new Error('Invalid times: ' + raw);
    return raw;
  }
  if (period === 'brAm' || period === 'brPm') {
    if (raw === '') return '';
    if (!/^\d{1,3}$/.test(raw)) throw new Error('Invalid rate: ' + raw);
    return +raw;
  }
  if (period === 'note') {
    var s = raw.slice(0, 500);
    return s.replace(/^=/, '＝');   // 開頭是 = 會被 Sheets 當成公式，換成全形等號
  }
  throw new Error('Unknown period: ' + period);
}

// 取得所有記錄（回傳資料物件）
// 重複列合併：勾選用 OR、次數取最大、打針時間合併、文字取第一個有填的
function getAllRecordsData() {
  var sheet = getSheet();
  var rows  = sheet.getDataRange().getValues();
  var out   = {};

  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    var date = formatDate(r[0]);
    if (!date) continue;
    if (!out[date]) out[date] = { am: false, pm: false, vomit: 0, pant: false, inj: [], brAm: null, brPm: null, note: '' };
    var o = out[date];
    o.am    = o.am    || toBool(r[1]);
    o.pm    = o.pm    || toBool(r[2]);
    o.vomit = Math.max(o.vomit, toCount(r[3]));
    o.pant  = o.pant  || toBool(r[4]);
    var times = cellText(r[5]).split(',');
    for (var t = 0; t < times.length; t++) {
      var hm = times[t].trim();
      if (/^\d{2}:\d{2}$/.test(hm) && o.inj.indexOf(hm) < 0) o.inj.push(hm);
    }
    o.inj.sort();
    o.brAm = o.brAm || toRate(r[6]);
    o.brPm = o.brPm || toRate(r[7]);
    o.note = o.note || cellText(r[8]);
  }
  return out;
}

// 寫入或更新一筆記錄（回傳資料物件）
// 更新所有相同日期的列，防止重複列造成讀寫不一致
function setRecordData(date, period, raw) {
  if (!date || !period) return { error: 'Missing params' };
  if (!isValidDate(date)) return { error: 'Invalid date: ' + date };
  var col = COL[period];
  if (!col) return { error: 'Unknown period: ' + period };
  var value = parseValue(period, raw);

  // 兩支手機同時寫入新的一天時，避免各自新增一列
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet      = getSheet();
    var rows       = sheet.getDataRange().getValues();
    var matchedIdx = [];

    for (var i = 1; i < rows.length; i++) {
      if (formatDate(rows[i][0]) === date) matchedIdx.push(i + 1); // Sheets 從 1 起算
    }

    if (matchedIdx.length === 0) {
      sheet.appendRow([date, false, false, 0, false]);
      matchedIdx.push(sheet.getLastRow());
    }
    // 更新所有找到的列（處理重複列）
    for (var j = 0; j < matchedIdx.length; j++) writeCell(sheet, matchedIdx[j], col, value);
  } finally {
    lock.releaseLock();
  }

  return { ok: true };
}

function writeCell(sheet, row, col, value) {
  var range = sheet.getRange(row, col);
  if (TEXT_COLS.indexOf(col) >= 0) range.setNumberFormat('@');
  range.setValue(value);
}

// ── 工具函式 ──────────────────────────────────────────────────────────────────

function getSheet() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('MedLog');
  if (!sheet) {
    sheet = ss.insertSheet('MedLog');
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 120);
    for (var c = 2; c <= 8; c++) sheet.setColumnWidth(c, 70);
    sheet.setColumnWidth(6, 130);
    sheet.setColumnWidth(9, 260);
    sheet.getRange('F:F').setNumberFormat('@');
    sheet.getRange('I:I').setNumberFormat('@');
  } else if (sheet.getLastColumn() < HEADERS.length) {
    // 舊 Sheet 自動補上新的標題欄
    for (var k = sheet.getLastColumn(); k < HEADERS.length; k++) {
      sheet.getRange(1, k + 1).setValue(HEADERS[k]);
    }
    sheet.getRange('F:F').setNumberFormat('@');
    sheet.getRange('I:I').setNumberFormat('@');
  }
  return sheet;
}

// 必須是真實存在的 YYYY-MM-DD（擋掉 abc、2026-13-45 這類會寫出垃圾列的輸入）
function isValidDate(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
  if (!m) return false;
  var d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  return d.getUTCFullYear() === +m[1] && d.getUTCMonth() === +m[2] - 1 && d.getUTCDate() === +m[3];
}

// Sheets 會用「試算表時區」把 YYYY-MM-DD 轉成 Date，所以轉回字串也要用同一個時區
// （原本用 Script 時區：兩者不同時，日期會差一天）
function sheetTimeZone() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

// Sheets 會把 YYYY-MM-DD 自動轉成 Date 物件，統一用試算表時區轉回字串
function formatDate(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, sheetTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val || '').trim();
  // 處理舊格式字串（如 "Sat May 22 2026 ..."）
  if (s && !/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    var d = new Date(s);
    if (!isNaN(d.getTime())) {
      return Utilities.formatDate(d, sheetTimeZone(), 'yyyy-MM-dd');
    }
  }
  return s;
}

// 文字欄；萬一某格被 Sheets 轉成時間，轉回 HH:mm
function cellText(v) {
  if (v instanceof Date) return Utilities.formatDate(v, sheetTimeZone(), 'HH:mm');
  return String(v == null ? '' : v).trim();
}

function toBool(v) {
  return v === true || v === 'TRUE' || v === 1 || v === '1';
}

// 嘔吐次數：舊資料的 TRUE 算 1 次
function toCount(v) {
  if (toBool(v)) return 1;
  var n = parseInt(v, 10);
  return n > 0 ? n : 0;
}

function toRate(v) {
  var n = parseInt(v, 10);
  return n > 0 ? n : null;
}
