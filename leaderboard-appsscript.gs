/**
 * 節奏大師 名人榜 — Google Apps Script 後端
 *
 * 安裝（大約兩分鐘）：
 * 1. 到 https://script.google.com 建一個新專案，把這個檔的內容整個貼上。
 * 2. 左邊「服務」不用加；專案設定裡把「顯示 appsscript.json」打開可省略。
 * 3. 部署 → 新增部署作業 → 類型選「網頁應用程式」
 *      執行身分：我（你的帳號）
 *      誰可以存取：任何人
 * 4. 第一次會要求授權（試算表權限），按允許。
 * 5. 複製結尾是 /exec 的網址，貼到 game.html 裡的 LB_ENDPOINT。
 *    （第一次寫入時會自動建立一張叫 leaderboard 的試算表在雲端硬碟）
 */

var SHEET_ID = '';          // 留空＝自動建立／使用本專案建立的試算表；也可以填一張試算表的 ID
var DEFAULT_GAME = 'rhythm-master-game';   // 沒帶 game 代號時用的預設值
var SHEET_NAME = 'leaderboard';
var HISTORY_NAME = 'history';   // 每次送出的歷史紀錄（名人榜本身只留最好一次）
var MAX_ROWS = 50;          // 榜單最多回傳幾筆
var MAX_PLAYERS = 500;      // 表最多留幾位玩家

function doGet(e) {
  var p = (e && e.parameter) || {};
  var action = p.action || 'list';
  var cb = p.callback || '';
  var out = { ok: true, rows: [] };
  if (action === 'list') {
    out.game = p.game || DEFAULT_GAME;
    out.rows = topRows_(out.game);
  } else if (action === 'history') {
    out.game = p.game || DEFAULT_GAME;
    if (p.pid) {
      out.rows = historyRows_(out.game, p.pid, '');
      out.code = codeOf_(out.game, p.pid);
    } else if (p.name && p.code) {
      var pid2 = pidByName_(out.game, p.name, p.code);
      if (!pid2) { out.ok = false; out.error = 'bad_code'; out.rows = []; }
      else { out.rows = historyRows_(out.game, pid2, ''); out.code = String(p.code); }
    } else {
      out.ok = false; out.error = 'need_code'; out.rows = [];
    }
  } else if (action === 'check') {
    out.game = p.game || DEFAULT_GAME;
    out.taken = nameTaken_(out.game, p.name, p.pid);
  }
  var body = cb ? cb + '(' + JSON.stringify(out) + ');' : JSON.stringify(out);
  return ContentService.createTextOutput(body)
    .setMimeType(cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { body = {}; }
  var res = { ok: false };
  try {
    if (nameTaken_(clean_(body.game, 40) || DEFAULT_GAME, clean_(body.name, 12), clean_(body.pid, 40))) {
      res.error = 'name_taken';
      return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
    }
    upsert_(body);
    res.ok = true;
    res.game = body.game || DEFAULT_GAME;
    res.rows = topRows_(res.game);
  } catch (err) {
    res.error = String(err);
  }
  return ContentService.createTextOutput(JSON.stringify(res))
    .setMimeType(ContentService.MimeType.JSON);
}

function ss_() {
  if (SHEET_ID) return SpreadsheetApp.openById(SHEET_ID);
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (err) {}
  }
  var ss = SpreadsheetApp.create('節奏大師名人榜');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function sheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['game', 'pid', 'name', 'stars', 'score', 'plays', 'detail', 'best', 'updated', 'code']);
  }
  return sh;
}

function clean_(v, max) {
  var s = String(v == null ? '' : v).replace(/[<>&"]/g, '').replace(/\s+/g, ' ').trim();
  return s.slice(0, max);
}

function num_(v, lo, hi) {
  var n = parseInt(v, 10);
  if (isNaN(n)) n = lo;
  return Math.max(lo, Math.min(hi, n));
}

// 同一個遊戲裡，名字已經被別的裝置（不同 pid）用過就擋下來；同一個 pid 更新自己不受限
function nameTaken_(game, name, pid) {
  var n = clean_(name, 12).toLowerCase();
  if (!n) return false;
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return false;
  var rows = sh.getRange(2, 1, last - 1, 3).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) !== String(game)) continue;
    if (String(rows[i][1]) === String(pid)) continue;
    if (String(rows[i][2]).trim().toLowerCase() === n) return true;
  }
  return false;
}

// 6 碼復原碼：同一個遊戲裡不重複
function newCode_(game) {
  var sh = sheet_();
  var last = sh.getLastRow();
  var used = {};
  if (last > 1) {
    var rows = sh.getRange(2, 1, last - 1, 10).getValues();
    for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === String(game)) used[String(rows[i][9])] = 1;
  }
  for (var t = 0; t < 50; t++) {
    var c = String(Math.floor(100000 + Math.random() * 900000));
    if (!used[c]) return c;
  }
  return String(Math.floor(100000 + Math.random() * 900000));
}

function codeOf_(game, pid) {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return '';
  var rows = sh.getRange(2, 1, last - 1, 10).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(game) && String(rows[i][1]) === String(pid)) return String(rows[i][9] || '');
  }
  return '';
}

// 名字＋復原碼 → 那個玩家的 pid（跨裝置接回用）
function pidByName_(game, name, code) {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return '';
  var rows = sh.getRange(2, 1, last - 1, 10).getValues();
  var n = String(name).trim().toLowerCase();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) !== String(game)) continue;
    if (String(rows[i][2]).trim().toLowerCase() !== n) continue;
    if (String(rows[i][9] || '') === String(code)) return String(rows[i][1]);
  }
  return '';
}

function upsert_(b) {
  var game = clean_(b.game, 40) || DEFAULT_GAME;
  var pid = clean_(b.pid, 40);
  var name = clean_(b.name, 12);
  if (!pid || !name) throw new Error('pid and name are required');
  var sh = sheet_();
  var last = sh.getLastRow();
  var row = 0;
  if (last > 1) {
    var ids = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === game && String(ids[i][1]) === pid) { row = i + 2; break; }
    }
  }
  var code = row ? String(sh.getRange(row, 10).getValue() || '') : '';
  if (!code) code = newCode_(game);
  var vals = [game, pid, name, num_(b.stars, 0, 36), num_(b.score, 0, 1200), num_(b.plays, 0, 100000),
              clean_(b.detail, 60), clean_(b.best, 60), new Date(), code];
  if (row) {
    sh.getRange(row, 1, 1, vals.length).setValues([vals]);
  } else {
    sh.appendRow(vals);
  }
  appendHistory_(game, pid, name, num_(b.stars, 0, 36), num_(b.score, 0, 1200), num_(b.plays, 0, 100000));
  trim_();
}

function trim_() {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last - 1 <= MAX_PLAYERS) return;
  var data = sh.getRange(2, 1, last - 1, 9).getValues();
  data.sort(cmp_);
  sh.getRange(2, 1, data.length, 9).setValues(data);
  sh.deleteRows(2 + MAX_PLAYERS, data.length - MAX_PLAYERS);
}

// 星星多者在前 → 總分高者在前 → 次數少者在前 → 較早達成者在前
function cmp_(a, b) {
  if (b[3] !== a[3]) return b[3] - a[3];      // stars
  if (b[4] !== a[4]) return b[4] - a[4];      // score
  if (a[5] !== b[5]) return a[5] - b[5];      // plays (fewer first)
  return new Date(a[8]) - new Date(b[8]);     // earlier first
}

function topRows_(game) {
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var all = sh.getRange(2, 1, last - 1, 9).getValues();
  var data = all.filter(function (r) { return String(r[0]) === String(game || DEFAULT_GAME); });
  data.sort(cmp_);
  return data.slice(0, MAX_ROWS).map(function (r) {
    return { name: String(r[2]), stars: Number(r[3]) || 0, score: Number(r[4]) || 0,
             plays: Number(r[5]) || 0, updated: r[8] ? new Date(r[8]).toISOString() : '' };
  });
}

/**
 * 一次性設定：試算表只分享給 ylchu@tcmc.org.tw 檢視（不開公開連結）、清空測試資料、印出網址。
 * 在編輯器選 setup 按「執行」，到「執行項目」看記錄裡的 SHEET_URL。
 */
function setup() {
  var ss = ss_();
  var id = ss.getId();
  var url = ss.getUrl();
  var shared = [];
  try { ss.addViewer('ylchu@tcmc.org.tw'); shared.push('viewer:ylchu'); } catch (e) { shared.push('viewer-fail:' + e); }
  // 不開「知道連結者可檢視」：表裡有 history 分頁，公開連結會把每個人的紀錄攤開
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last > 1) { sh.deleteRows(2, last - 1); shared.push('cleared:' + (last - 1)); }
  var hs = historySheet_();
  var hlast = hs.getLastRow();
  if (hlast > 1) { hs.deleteRows(2, hlast - 1); shared.push('cleared-history:' + (hlast - 1)); }

  // 刪掉建立試算表時附的空白預設分頁，只留 leaderboard / history
  var all = ss.getSheets();
  for (var i = all.length - 1; i >= 0; i--) {
    var nm = all[i].getName();
    if (nm === SHEET_NAME || nm === HISTORY_NAME) continue;
    if (all[i].getLastRow() === 0) { ss.deleteSheet(all[i]); shared.push('dropped:' + nm); }
  }
  // 標題列加粗、凍結，leaderboard 排第一個
  var lb = sheet_();
  lb.getRange(1, 1, 1, 10).setFontWeight('bold');
  lb.setFrozenRows(1);
  hs.getRange(1, 1, 1, 7).setFontWeight('bold');
  hs.setFrozenRows(1);
  ss.setActiveSheet(lb);
  ss.moveActiveSheet(1);
  Logger.log('SHEET_URL=' + url);
  Logger.log('SHARE=' + shared.join(' | '));
  return url;
}

// ---------- 歷史紀錄 ----------
function historySheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(HISTORY_NAME);
  if (!sh) {
    sh = ss.insertSheet(HISTORY_NAME);
    sh.appendRow(['game', 'pid', 'name', 'stars', 'score', 'plays', 'at']);
  }
  return sh;
}

function appendHistory_(game, pid, name, stars, score, plays) {
  try { historySheet_().appendRow([game, pid, name, stars, score, plays, new Date()]); } catch (e) {}
}

// 同一個玩家（pid 或名字）的每一次紀錄，新的在前
function historyRows_(game, pid, name) {
  var sh = historySheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, 7).getValues();
  var g = String(game), p = String(pid || ''), n = String(name || '').trim().toLowerCase();
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (String(r[0]) !== g) continue;
    var match = p ? String(r[1]) === p : (n && String(r[2]).trim().toLowerCase() === n);
    if (!match) continue;
    out.push({ at: r[6] ? new Date(r[6]).toISOString() : '', stars: Number(r[3]) || 0, score: Number(r[4]) || 0, plays: Number(r[5]) || 0, name: String(r[2]) });
  }
  out.sort(function (a, b) { return new Date(b.at) - new Date(a.at); });
  return out.slice(0, 60);
}
