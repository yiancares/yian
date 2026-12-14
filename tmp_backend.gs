/**
 * 怡安救護站 班表系統 — Google 後台
 * 資料存在你自己的 Google 雲端硬碟：
 *  - 這份試算表「人員帳號」分頁：所有人的登入帳號（權限：管理者可編輯網站；一般可閱讀、打卡、受訓）
 *  - 這份試算表「打卡紀錄」分頁：上下班打卡（時間以 Google 伺服器為準）
 *  - 這份試算表「站點座標」分頁：各救護站的經緯度，用來判斷打卡位置是否在現場
 *  - 這份試算表「編輯紀錄」分頁：誰在什麼時間儲存
 *  - 這份試算表「完訓紀錄」分頁：教育訓練（training.html）完訓名單，可用證書編號查驗
 *  - 雲端硬碟資料夾「怡安班表系統資料」：網站內容（JSON）與圖片
 */
var FOLDER_NAME = '怡安班表系統資料';
var KEYS = ['south', 'central']; // south = yiansouth（台南），central = yian

function setup() {
  var ss = SpreadsheetApp.getActive();
  var admins = ss.getSheetByName('管理者') || ss.insertSheet('管理者');
  if (admins.getLastRow() === 0) {
    admins.appendRow(['姓名（登入帳號）', '密碼', '備註']);
    admins.setFrozenRows(1);
    admins.getRange('A1:C1').setFontWeight('bold');
    admins.setColumnWidths(1, 3, 180);
  }
  var log = ss.getSheetByName('編輯紀錄') || ss.insertSheet('編輯紀錄');
  if (log.getLastRow() === 0) {
    log.appendRow(['時間', '網站', '編輯者']);
    log.setFrozenRows(1);
    log.getRange('A1:C1').setFontWeight('bold');
    log.setColumnWidths(1, 3, 180);
  }
  var first = ss.getSheets()[0];
  if (first.getName() === '工作表1' || first.getName() === 'Sheet1') {
    if (first.getLastRow() === 0) ss.deleteSheet(first);
  }
  accountSheet_(); punchSheet_(); siteSheet_();
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  getRoot_();
  return '設定完成';
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('救護站系統')
    .addItem('為還沒開通的人產生啟用碼', 'menuMakeCodes')
    .addItem('重設某人的密碼', 'menuResetPin')
    .addToUi();
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'cert') {
    return ContentService.createTextOutput(JSON.stringify(verifyCert_(String(p.cert || '').trim())))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput('怡安班表系統後台運作中');
}

function doPost(e) {
  var res;
  try {
    var req = JSON.parse(e.postData.contents);
    res = handle_(req);
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  var a = req.action;
  if (a === 'login') return login_(req.user, req.pass);
  if (a === 'setPin') return setPin_(req.user, req.code, req.pin);
  if (a === 'trainingRecord') return saveTraining_(req);
  if (a === 'punch') return punch_(req);
  if (a === 'myPunches') { var me = tokenUser_(req.token); if (!me) return { ok: false, error: 'auth' }; return { ok: true, rows: myPunches_(me.name) }; }
  if (a === 'todayPunches') { var ad = tokenUser_(req.token); if (!ad || ad.role !== '管理者') return { ok: false, error: 'auth' }; return { ok: true, rows: todayPunches_() }; }
  var key = req.key;
  if (KEYS.indexOf(key) < 0) throw new Error('未知的網站代號');
  if (a === 'get' || a === 'meta') return getState_(key, a === 'get');
  if (a === 'images') return { ok: true, images: getImages_(key, req.ids || []) };
  if (a === 'history') return { ok: true, rows: getHistory_(key) };

  // 以下需要管理者
  var u = tokenUser_(req.token);
  var who = (u && u.role === '管理者') ? u.name : checkUser_(req.user, req.pass);
  if (!who) return { ok: false, error: 'auth' };
  if (a === 'putImage') { putImage_(key, req.id, req.data); return { ok: true }; }
  if (a === 'save') return saveState_(key, req.stateJson, who);
  throw new Error('未知的動作');
}

/* ---------- 管理者 ---------- */
function checkUser_(user, pass) {
  if (!user || !pass) return null;
  var rows = SpreadsheetApp.getActive().getSheetByName('管理者').getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var n = String(rows[i][0]).trim(), p = String(rows[i][1]);
    if (n && n === String(user).trim() && p && p === String(pass)) return n;
  }
  return null;
}

/* ---------- 雲端硬碟 ---------- */
function getRoot_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('ROOT_ID', f.getId());
  return f;
}
function sub_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function file_(folder, name) {
  var it = folder.getFilesByName(name);
  return it.hasNext() ? it.next() : null;
}

/* ---------- 主資料 ---------- */
function getState_(key, withBody) {
  var props = PropertiesService.getScriptProperties();
  var meta = JSON.parse(props.getProperty('META_' + key) || '{}');
  var out = { ok: true, updatedAt: meta.at || 0, updatedBy: meta.by || '' };
  if (withBody) {
    var f = file_(sub_(getRoot_(), key), 'state.json');
    out.stateJson = f ? f.getBlob().getDataAsString('UTF-8') : '';
  }
  return out;
}
function writeState_(key, stateJson, by, at) {
  var folder = sub_(getRoot_(), key);
  var f = file_(folder, 'state.json');
  if (f) f.setContent(stateJson); else folder.createFile('state.json', stateJson, 'application/json');
  PropertiesService.getScriptProperties().setProperty('META_' + key, JSON.stringify({ by: by, at: at }));
}
function saveState_(key, stateJson, who) {
  if (!stateJson) throw new Error('沒有資料');
  JSON.parse(stateJson); // 確認格式正確
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var now = Date.now();
    var folder = sub_(getRoot_(), key);
    // 留一份備份（每天一份）
    var f = file_(folder, 'state.json');
    if (f) {
      var bk = sub_(folder, '備份');
      var name = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd') + '.json';
      var old = file_(bk, name);
      if (!old) bk.createFile(name, f.getBlob().getDataAsString('UTF-8'), 'application/json');
    }
    writeState_(key, stateJson, who, now);
    SpreadsheetApp.getActive().getSheetByName('編輯紀錄').appendRow([new Date(now), key, who]);
    return { ok: true, updatedAt: now, updatedBy: who };
  } finally { lock.releaseLock(); }
}

/* ---------- 圖片（存成真正的圖片檔，雲端硬碟裡看得到） ---------- */
function putImage_(key, id, dataUri) {
  if (!/^[A-Za-z0-9_-]+$/.test(id || '')) throw new Error('圖片代號錯誤');
  var m = /^data:([^;]+);base64,(.*)$/.exec(dataUri || '');
  if (!m) throw new Error('圖片格式錯誤');
  var folder = sub_(sub_(getRoot_(), key), 'images');
  var ext = (m[1].split('/')[1] || 'bin').replace('jpeg', 'jpg').replace(/[^a-z0-9]/g, '');
  var it = folder.getFiles();
  while (it.hasNext()) { var x = it.next(); if (x.getName().split('.')[0] === id) return; }
  folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], id + '.' + ext));
}
function getImages_(key, ids) {
  var folder = sub_(sub_(getRoot_(), key), 'images');
  var want = {}; ids.forEach(function (i) { want[i] = 1; });
  var out = {}, it = folder.getFiles();
  while (it.hasNext()) {
    var f = it.next(), id = f.getName().split('.')[0];
    if (want[id]) {
      var b = f.getBlob();
      out[id] = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
    }
  }
  return out;
}

/* ---------- 編輯紀錄 ---------- */
function getHistory_(key) {
  var sh = SpreadsheetApp.getActive().getSheetByName('編輯紀錄');
  var n = sh.getLastRow(); if (n < 2) return [];
  var rows = sh.getRange(2, 1, n - 1, 3).getValues();
  var out = [];
  for (var i = rows.length - 1; i >= 0 && out.length < 50; i--) {
    if (rows[i][1] === key) out.push({ by: rows[i][2], at: new Date(rows[i][0]).getTime() });
  }
  return out;
}

/* ---------- 人員帳號 ---------- */
var ACC_HEAD = ['姓名', '所屬據點', '權限', '啟用碼', '狀態', '密碼雜湊（勿改）', '鹽（勿改）', '建立時間'];
function accountSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('人員帳號');
  if (!sh) {
    sh = ss.insertSheet('人員帳號', 0);
    sh.appendRow(ACC_HEAD); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ACC_HEAD.length).setFontWeight('bold').setBackground('#FDF1F0');
    sh.getRange('C2:C1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['一般', '管理者'], true).build());
    sh.setColumnWidths(1, 5, 110); sh.hideColumns(6, 2);
  }
  return sh;
}
function findAccount_(name) {
  name = String(name || '').trim(); if (!name) return null;
  var sh = accountSheet_(), n = sh.getLastRow() - 1; if (n < 1) return null;
  var v = sh.getRange(2, 1, n, 7).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === name) {
    return { row: i + 2, name: name, site: String(v[i][1]), role: String(v[i][2]) === '管理者' ? '管理者' : '一般',
             code: String(v[i][3]).trim(), status: String(v[i][4]), hash: String(v[i][5]), salt: String(v[i][6]) };
  }
  return null;
}
function hash_(salt, pw) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '::' + pw, Utilities.Charset.UTF_8));
}
function sign_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, PropertiesService.getScriptProperties().getProperty('SECRET')));
}
function makeToken_(acc) {
  var days = acc.role === '管理者' ? 7 : 30;
  var p = Utilities.base64EncodeWebSafe(acc.name + '|' + (Date.now() + days * 86400000) + '|' + acc.hash.slice(0, 8), Utilities.Charset.UTF_8);
  return p + '.' + sign_(p);
}
function tokenUser_(token) {
  if (!token || String(token).indexOf('.') < 0) return null;
  var parts = String(token).split('.');
  if (sign_(parts[0]) !== parts[1]) return null;
  var raw = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8').split('|');
  if (Number(raw[1]) < Date.now()) return null;
  var acc = findAccount_(raw[0]);
  if (!acc || acc.status === '停用' || acc.hash.slice(0, 8) !== raw[2]) return null; // 停用或改密碼後舊登入立即失效
  return acc;
}
function login_(user, pass) {
  var acc = findAccount_(user);
  if (!acc) {
    var legacy = checkUser_(user, pass); // 舊的「管理者」分頁仍可用
    if (legacy) return { ok: true, name: legacy, role: '管理者', legacy: true };
    Utilities.sleep(800); return { ok: false, error: '帳號或密碼錯誤' };
  }
  if (acc.status === '停用') return { ok: false, error: '帳號已停用' };
  pass = String(pass || '').trim();
  if (acc.hash && hash_(acc.salt, pass) === acc.hash) {
    return { ok: true, name: acc.name, role: acc.role, site: acc.site, token: makeToken_(acc) };
  }
  if (acc.code && pass === acc.code) return { ok: true, needPin: true, name: acc.name };
  Utilities.sleep(800);
  return { ok: false, error: acc.hash || acc.code ? '帳號或密碼錯誤' : '帳號尚未開通，請向管理者索取啟用碼' };
}
function setPin_(user, code, pin) {
  var acc = findAccount_(user);
  if (!acc || !acc.code || String(code || '').trim() !== acc.code) return { ok: false, error: '啟用碼錯誤' };
  pin = String(pin || '');
  if (!/^\d{4,8}$/.test(pin)) return { ok: false, error: '密碼請設 4～8 位數字' };
  var salt = Utilities.getUuid(), h = hash_(salt, pin);
  accountSheet_().getRange(acc.row, 4, 1, 4).setValues([['', '已開通', h, salt]]);
  acc.hash = h; acc.salt = salt;
  return { ok: true, name: acc.name, role: acc.role, site: acc.site, token: makeToken_(acc) };
}
function makeCode_() { return String(100000 + Math.floor(Math.random() * 900000)); }
function menuMakeCodes() {
  var sh = accountSheet_(), n = sh.getLastRow() - 1, c = 0;
  if (n < 1) return;
  var v = sh.getRange(2, 1, n, 7).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() && !v[i][5] && !String(v[i][3]).trim() && v[i][4] !== '停用') {
      sh.getRange(i + 2, 4, 1, 2).setValues([[makeCode_(), '待開通']]); c++;
    }
  }
  SpreadsheetApp.getUi().alert('已產生 ' + c + ' 組啟用碼（D 欄）。請用 LINE 私訊給本人，第一次登入時用啟用碼當密碼，系統會請他自己設定新密碼。');
}
function menuResetPin() {
  var ui = SpreadsheetApp.getUi(), r = ui.prompt('重設密碼', '請輸入要重設的姓名：', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var acc = findAccount_(r.getResponseText());
  if (!acc) return ui.alert('找不到這個人。');
  var code = makeCode_();
  accountSheet_().getRange(acc.row, 4, 1, 4).setValues([[code, '待開通', '', '']]);
  ui.alert(acc.name + ' 的新啟用碼：' + code + '\n請私訊給本人，他下次登入時會重新設定密碼。');
}

/* ---------- 打卡 ---------- */
var PUNCH_HEAD = ['打卡時間', '日期', '姓名', '所屬據點', '打卡站別', '上班/下班', '緯度', '經度', '定位誤差(公尺)', '距站點(公尺)', '狀態', '網站', '裝置'];
function punchSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('打卡紀錄');
  if (!sh) {
    sh = ss.insertSheet('打卡紀錄', 1);
    sh.appendRow(PUNCH_HEAD); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, PUNCH_HEAD.length).setFontWeight('bold').setBackground('#E6F4F2');
  }
  return sh;
}
function siteSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('站點座標');
  if (!sh) {
    sh = ss.insertSheet('站點座標');
    sh.appendRow(['打卡站別（要跟網站上的救護站名稱一樣）', '緯度', '經度', '允許距離(公尺)']); sh.setFrozenRows(1);
    sh.getRange('A1:D1').setFontWeight('bold'); sh.setColumnWidth(1, 300);
  }
  return sh;
}
function siteCoord_(station) {
  var sh = siteSheet_(), n = sh.getLastRow() - 1; if (n < 1) return null;
  var v = sh.getRange(2, 1, n, 4).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === station && v[i][1] !== '' && v[i][2] !== '')
    return { lat: Number(v[i][1]), lng: Number(v[i][2]), radius: Number(v[i][3]) || 300 };
  return null;
}
function distM_(a, b, c, d) {
  var R = 6371000, r = Math.PI / 180, x = (c - a) * r, y = (d - b) * r;
  var h = Math.sin(x / 2) * Math.sin(x / 2) + Math.cos(a * r) * Math.cos(c * r) * Math.sin(y / 2) * Math.sin(y / 2);
  return Math.round(2 * R * Math.asin(Math.sqrt(h)));
}
function punch_(req) {
  var me = tokenUser_(req.token);
  if (!me) return { ok: false, error: 'auth' };
  var type = req.type === 'out' ? '下班' : '上班';
  var station = String(req.station || '').slice(0, 60);
  var lat = Number(req.lat), lng = Number(req.lng), acc = Math.round(Number(req.acc) || 0);
  var hasGeo = isFinite(lat) && isFinite(lng) && req.lat !== null && req.lat !== undefined && req.lat !== '';
  var dist = '', status;
  if (!hasGeo) status = '未提供定位';
  else {
    var sc = siteCoord_(station);
    if (!sc) status = '正常（站點未設座標）';
    else { dist = distM_(lat, lng, sc.lat, sc.lng); status = dist <= sc.radius + Math.min(acc, 200) ? '正常' : '位置異常'; }
  }
  var now = new Date();
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    punchSheet_().appendRow([now, Utilities.formatDate(now, 'Asia/Taipei', 'yyyy/MM/dd'), me.name, me.site, station, type,
      hasGeo ? lat : '', hasGeo ? lng : '', hasGeo ? acc : '', dist, status, String(req.key || ''), String(req.ua || '').slice(0, 150)]);
  } finally { lock.releaseLock(); }
  return { ok: true, at: now.getTime(), type: type, status: status, dist: dist, name: me.name };
}
function readPunches_(filter, limit) {
  var sh = punchSheet_(), n = sh.getLastRow() - 1; if (n < 1) return [];
  var start = Math.max(2, sh.getLastRow() - 1500), v = sh.getRange(start, 1, sh.getLastRow() - start + 1, 11).getValues(), out = [];
  for (var i = v.length - 1; i >= 0 && out.length < limit; i--) {
    var r = v[i]; if (!filter(r)) continue;
    out.push({ at: new Date(r[0]).getTime(), name: r[2], site: r[3], station: r[4], type: r[5], dist: r[9], status: r[10] });
  }
  return out;
}
function myPunches_(name) { return readPunches_(function (r) { return r[2] === name; }, 10); }
function todayPunches_() {
  var d = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd');
  return readPunches_(function (r) { return String(r[1]) === d || (r[0] instanceof Date && Utilities.formatDate(r[0], 'Asia/Taipei', 'yyyy/MM/dd') === d); }, 300);
}

/* ---------- 一次性：建立人員名單（只用姓名與據點） ---------- */
var STAFF = [];/*STAFF*/
function seedStaff() {
  setup();
  var sh = accountSheet_(), exist = {};
  var n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, 1).getValues().forEach(function (r) { exist[String(r[0]).trim()] = 1; });
  var rows = STAFF.filter(function (p) { return !exist[p[0]]; }).map(function (p) { return [p[0], p[1], p[2], '', '', '', '', new Date()]; });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
  return '新增 ' + rows.length + ' 人';
}

/* ---------- 教育訓練完訓紀錄 ---------- */
var TRAIN_HEAD = ['上傳時間', '證書編號', '姓名', '員工編號/身分證末4碼', '所屬工區', '課程名稱', '時數',
                  '測驗成績', '教材一閱讀秒數', '教材二閱讀秒數', '完訓時間', '裝置資訊'];
function trainSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('完訓紀錄');
  if (!sh) {
    sh = ss.insertSheet('完訓紀錄');
    sh.appendRow(TRAIN_HEAD); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, TRAIN_HEAD.length).setFontWeight('bold');
  }
  return sh;
}
function findCertRow_(sh, no) {
  var n = sh.getLastRow() - 1; if (n < 1) return 0;
  var v = sh.getRange(2, 2, n, 1).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) === no) return i + 2;
  return 0;
}
function saveTraining_(d) {
  var certNo = String(d.certNo || '');
  if (!/^[A-Za-z0-9-]{6,40}$/.test(certNo)) throw new Error('證書編號格式錯誤');
  var clip = function (v, n) { return String(v == null ? '' : v).slice(0, n); };
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = trainSheet_();
    if (findCertRow_(sh, certNo)) return { ok: true, duplicate: true };
    var read = Array.isArray(d.readSeconds) ? d.readSeconds : [];
    sh.appendRow([new Date(), certNo, clip(d.name, 30), "'" + clip(d.id, 20), clip(d.site, 30),
      clip(d.course, 80), Number(d.hours) || '', Number(d.score) || 0,
      Number(read[0]) || '', Number(read[1]) || '',
      d.issuedAt ? new Date(d.issuedAt) : new Date(), clip(d.userAgent, 200)]);
    return { ok: true };
  } finally { lock.releaseLock(); }
}
function verifyCert_(no) {
  if (!no) return { ok: true, found: false };
  var sh = trainSheet_(), r = findCertRow_(sh, no);
  if (!r) return { ok: true, found: false };
  var v = sh.getRange(r, 1, 1, 11).getValues()[0];
  var date = v[10] instanceof Date ? v[10] : v[0];
  var n = String(v[2]);
  var masked = n.length <= 1 ? n : n.length === 2 ? n[0] + '○' : n[0] + new Array(n.length - 1).join('○') + n[n.length - 1];
  return { ok: true, found: true, certNo: v[1], name: masked, course: v[5], score: v[7],
           date: Utilities.formatDate(date, 'Asia/Taipei', 'yyyy/MM/dd') };
}

/* ---------- 一次性：從舊的 Firebase 搬資料（在編輯器執行 importFromFirebase） ---------- */
var FB_PROJECT = 'yian-36d8e', FB_KEY = 'AIzaSyDYkgWftFU_rwb9cEz56KI9ezk_ZhtDFAI';
function fbGet_(path, query) {
  var url = 'https://firestore.googleapis.com/v1/projects/' + FB_PROJECT + '/databases/(default)/documents/' + path + '?key=' + FB_KEY + (query || '');
  return JSON.parse(UrlFetchApp.fetch(url).getContentText());
}
function fbList_(path) {
  var out = [], token = '';
  do {
    var r = fbGet_(path, '&pageSize=20' + (token ? '&pageToken=' + encodeURIComponent(token) : ''));
    (r.documents || []).forEach(function (d) { out.push(d); });
    token = r.nextPageToken || '';
  } while (token);
  return out;
}
function importFromFirebase() {
  setup();
  var report = [];
  KEYS.forEach(function (key) {
    var doc = fbGet_('boards/' + key, '');
    var f = doc.fields || {};
    var stateJson = f.stateJson && f.stateJson.stringValue;
    if (!stateJson) { report.push(key + '：沒有資料'); return; }
    var at = f.updatedAt && f.updatedAt.timestampValue ? new Date(f.updatedAt.timestampValue).getTime() : Date.now();
    var by = f.updatedBy ? f.updatedBy.stringValue : '';
    var imgs = fbList_('boards/' + key + '/images');
    imgs.forEach(function (d) {
      var id = d.name.split('/').pop();
      var data = d.fields && d.fields.data && d.fields.data.stringValue;
      if (data) putImage_(key, id, data);
    });
    var hist = fbList_('boards/' + key + '/history').map(function (d) {
      var hf = d.fields || {};
      return { by: hf.by ? hf.by.stringValue : '', at: hf.at && hf.at.timestampValue ? new Date(hf.at.timestampValue).getTime() : 0 };
    }).filter(function (h) { return h.at; }).sort(function (a, b) { return a.at - b.at; });
    writeState_(key, stateJson, by, at);
    if (hist.length) {
      var sh = SpreadsheetApp.getActive().getSheetByName('編輯紀錄');
      var rows = hist.map(function (h) { return [new Date(h.at), key, h.by]; });
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
    }
    report.push(key + '：主資料 OK、圖片 ' + imgs.length + ' 張、編輯紀錄 ' + hist.length + ' 筆');
  });
  var sh = SpreadsheetApp.getActive().getSheetByName('編輯紀錄');
  if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, 3).sort(1);
  Logger.log(report.join('\n'));
  return report.join('\n');
}
